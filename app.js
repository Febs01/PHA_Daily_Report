
/* PHA Daily Supervision Security Report - Offline app
   - Roles: system_manager, security_manager, supervisor
   - Storage: localStorage (db)
   - Exports: CSV (UTF-8 BOM), Excel (SpreadsheetML 2003 .xls)
   - PDF: Print (Save as PDF)
*/

(function(){
  
const FOLDER_NAME_REQUIRED = "PHA_Security_Reports";
const HANDLE_IDB = "PHA_DSR_FS";
const HANDLE_KEY = "reportsDir";

function idbOpen(){
  return new Promise((resolve,reject)=>{
    const req = indexedDB.open(HANDLE_IDB, 1);
    req.onupgradeneeded = ()=>{ req.result.createObjectStore("kv"); };
    req.onsuccess = ()=>resolve(req.result);
    req.onerror = ()=>reject(req.error);
  });
}
async function idbSet(key, val){
  const db = await idbOpen();
  return new Promise((resolve,reject)=>{
    const tx = db.transaction("kv","readwrite");
    tx.objectStore("kv").put(val, key);
    tx.oncomplete = ()=>resolve(true);
    tx.onerror = ()=>reject(tx.error);
  });
}
async function idbGet(key){
  const db = await idbOpen();
  return new Promise((resolve,reject)=>{
    const tx = db.transaction("kv","readonly");
    const req = tx.objectStore("kv").get(key);
    req.onsuccess = ()=>resolve(req.result || null);
    req.onerror = ()=>reject(req.error);
  });
}

function warnWrongFolder(name){
  toast(`تحذير: يجب اختيار مجلد باسم "${FOLDER_NAME_REQUIRED}". المجلد الذي اخترته: "${name||"-"}"`);
}

async function chooseReportsFolder(){
  if(!window.showDirectoryPicker){
    toast("متصفحك لا يدعم اختيار مجلد. استخدم Chrome/Edge عبر HTTPS أو localhost.");
    return null;
  }
  const dir = await window.showDirectoryPicker({ mode:"readwrite" });
  if(dir && dir.name !== FOLDER_NAME_REQUIRED){
    warnWrongFolder(dir.name);
    return null;
  }
  await idbSet(HANDLE_KEY, dir);
  APP.reportsDir = dir;
  toast(`تم اختيار المجلد: ${dir.name}`);
  return dir;
}

async function getReportsFolder(){
  if(APP.reportsDir) return APP.reportsDir;
  const dir = await idbGet(HANDLE_KEY);
  if(dir){
    if(dir.name !== FOLDER_NAME_REQUIRED){ warnWrongFolder(dir.name); return null; }
    // re-request permission
    const perm = await dir.queryPermission({mode:"readwrite"});
    if(perm !== "granted"){
      const req = await dir.requestPermission({mode:"readwrite"});
      if(req !== "granted"){ toast("لم يتم منح صلاحية الوصول للمجلد."); return null; }
    }
    APP.reportsDir = dir;
    return dir;
  }
  return null;
}

function shiftFolder(shift){
  if(shift==="A") return "Shift(A)";
  if(shift==="B") return "Shift(B)";
  return "Shift(C)";
}
function ymFolder(isoDate){
  // isoDate: YYYY-MM-DD
  return isoDate ? isoDate.slice(0,7) : new Date().toISOString().slice(0,7);
}

async function ensureDir(parent, name){
  return await parent.getDirectoryHandle(name, {create:true});
}

async function writeReportFile(report){
  const dir = await getReportsFolder();
  if(!dir) throw new Error("NO_REPORTS_FOLDER");
  const sdir = await ensureDir(dir, shiftFolder(report.shift));
  const mdir = await ensureDir(sdir, ymFolder(report.date));
  const fname = `${report.refNumber || report.id}.json`;
  const fh = await mdir.getFileHandle(fname, {create:true});
  const w = await fh.createWritable();
  await w.write(JSON.stringify(report, null, 2));
  await w.close();
}

async function readAllReports(){
  const dir = await getReportsFolder();
  if(!dir) return [];
  const out=[];
  for await (const [shiftName, shHandle] of dir.entries()){
    if(shHandle.kind!=="directory") continue;
    for await (const [monthName, mHandle] of shHandle.entries()){
      if(mHandle.kind!=="directory") continue;
      for await (const [fileName, fHandle] of mHandle.entries()){
        if(fHandle.kind!=="file" || !fileName.endsWith(".json")) continue;
        try{
          const file = await fHandle.getFile();
          const txt = await file.text();
          const r = JSON.parse(txt);
          out.push(r);
        }catch(e){}
      }
    }
  }
  return out;
}

async function syncFromFolder(){
  const dir = await getReportsFolder();
  if(!dir){ toast(`اختر المجلد أولاً: ${FOLDER_NAME_REQUIRED}`); return; }
  const arr = await readAllReports();
  // merge by id
  const map = new Map((APP.db.reports||[]).map(r=>[r.id,r]));
  arr.forEach(r=>map.set(r.id,r));
  APP.db.reports = Array.from(map.values());
  saveDB();
  toast(`تمت المزامنة. عدد التقارير: ${APP.db.reports.length}`);
}

const DB_KEY = "PHA_DSSR_DB_V1";
  const SESSION_KEY = "PHA_DSSR_SESSION";
  const APP = {
    db: null,
    me: null,
    currentView: null,
    currentReportId: null,
    timer: null,
  };

  const SHIFT_RULES = {
    normal: {
      A: {label:"A", name:"صباحي", from:"06:00", to:"14:00"},
      B: {label:"B", name:"مسائي", from:"14:00", to:"22:00"},
      C: {label:"C", name:"ليلي",  from:"22:00", to:"06:00"},
    },
    ramadan: {
      A: {label:"A", name:"صباحي", from:"06:00", to:"12:00"},
      B: {label:"B", name:"مسائي", from:"12:00", to:"18:00"},
      C: {label:"C", name:"ليلي",  from:"18:00", to:"00:00"},
      D: {label:"D", name:"فجر",   from:"00:00", to:"06:00"},
    }
  };

  const DEFAULT_DB = () => ({
    settings: {
      ramadanMode: false,
      orgNameAr: "هيئة الصحة العامة (وقاية)",
      orgNameEn: "PUBLIC HEALTH AUTHORITY",
      securityDeptAr: "إدارة الأمن والسلامة",
      printFooterStamp: true,
    },
    users: [
      {id:"u_admin", username:"admin", password:"admin123", role:"system_manager", name:"مدير النظام"},
      {id:"u_mgr", username:"secmgr", password:"1234", role:"security_manager", name:"م.مازن حامد الحربي"},
      {id:"u_gs", username:"general", password:"1234", role:"general_supervisor", name:"فيصل عبدالعزيز العمار"},
      {id:"u_supa", username:"sup_a1", password:"1234", role:"supervisor", name:"مشرف وردية A", shift:"A"},
      {id:"u_supb", username:"sup_b1", password:"1234", role:"supervisor", name:"مشرف وردية B", shift:"B"},
      {id:"u_supc", username:"sup_c1", password:"1234", role:"supervisor", name:"مشرف وردية C", shift:"C"},
    ],
    supervisors: [
      {name:"مشرف وردية A", shift:"A"},
      {name:"مشرف وردية B", shift:"B"},
      {name:"مشرف وردية C", shift:"C"},
      {name:"مشرف وردية D", shift:"D"},
    ],
    notifications: [],
    reports: []
  });

  // ---------- Utilities ----------
  function now(){ return new Date(); }
  function pad(n){ return String(n).padStart(2,'0'); }
  function toISODate(d){ return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`; }
  function toISOTime(d){ return `${pad(d.getHours())}:${pad(d.getMinutes())}`; }
  function formatArDateTime(d){
    const days = ["الأحد","الإثنين","الثلاثاء","الأربعاء","الخميس","الجمعة","السبت"];
    return `${days[d.getDay()]} • ${toISODate(d)} • ${toISOTime(d)}`;
  }
  function uid(prefix="id"){ return prefix+"_"+Math.random().toString(16).slice(2)+Date.now().toString(16); }

  function loadDB(){
    const raw = localStorage.getItem(DB_KEY);
    if(!raw){
      const db = DEFAULT_DB();
      localStorage.setItem(DB_KEY, JSON.stringify(db));
      return db;
    }
    try{ return JSON.parse(raw); } catch(e){
      const db = DEFAULT_DB();
      localStorage.setItem(DB_KEY, JSON.stringify(db));
      return db;
    }
  }
  
function _cloneForSave(db){
  // Create a lightweight clone to avoid storage quota issues from embedded images.
  const c = JSON.parse(JSON.stringify(db || {}));
  // Strip heavy data URLs from reports (keep text only)
  if(Array.isArray(c.reports)){
    c.reports.forEach(r=>{
      if(r?.fields){
        // remove any data-url images under fields
        const walk = (obj)=>{
          if(!obj || typeof obj!=="object") return;
          for(const k of Object.keys(obj)){
            const v = obj[k];
            if(typeof v==="string" && v.startsWith("data:image/")){
              // keep placeholder (do not store big blobs inside DB)
              obj[k] = "";
            }else if(typeof v==="object"){
              walk(v);
            }
          }
        };
        walk(r.fields);
      }
    });
  }
  // Also strip logo/signatures from settings to avoid quota; keep them in separate keys.
  if(c.settings){
    if(typeof c.settings.logoDataUrl==="string" && c.settings.logoDataUrl.startsWith("data:image/")){
      c.settings.logoDataUrl = "";
    }
    if(typeof c.settings.generalSupervisorSigImg==="string" && c.settings.generalSupervisorSigImg.startsWith("data:image/")){
      c.settings.generalSupervisorSigImg = "";
    }
  }
  return c;
}
function saveDB(){
  try{
    // store heavy assets separately (best-effort)
    try{
      if(APP.db?.settings?.logoDataUrl) localStorage.setItem(DB_KEY+"_logo", APP.db.settings.logoDataUrl);
      if(APP.db?.settings?.generalSupervisorSigImg) localStorage.setItem(DB_KEY+"_genSig", APP.db.settings.generalSupervisorSigImg);
    }catch(_){}
    const slim = _cloneForSave(APP.db);
    localStorage.setItem(DB_KEY, JSON.stringify(slim));
    return true;
  }catch(e){
    console.error("saveDB failed", e);
    try{ toast("تعذر حفظ التقرير. افتح F12 > Console وأرسل الخطأ."); }catch(_){ alert("تعذر الحفظ."); }
    return false;
  }
}


  function loadSession(){
    const raw = localStorage.getItem(SESSION_KEY);
    if(!raw) return null;
    try{ return JSON.parse(raw);}catch(e){ return null; }
  }
  function saveSession(me){
    localStorage.setItem(SESSION_KEY, JSON.stringify({userId: me.id, at: Date.now()}));
  }
  function clearSession(){
    localStorage.removeItem(SESSION_KEY);
  }

  function findUserById(id){ return APP.db.users.find(u=>u.id===id); }
  function findUserByUsername(username){ return APP.db.users.find(u=>u.username===username); }

  function pushNotif(toUserId, title, body, refReportId=null){
    APP.db.notifications.unshift({
      id: uid("n"),
      toUserId,
      title, body,
      refReportId,
      createdAt: Date.now(),
      read: false,
    });
    saveDB();
  }
  function markAllNotifsRead(userId){
    APP.db.notifications.forEach(n=>{ if(n.toUserId===userId) n.read = true; });
    saveDB();
  }

  function getShiftMap(){
    return APP.db.settings.ramadanMode ? SHIFT_RULES.ramadan : SHIFT_RULES.normal;
  }
  function shiftLabel(shiftKey){
    const m = getShiftMap()[shiftKey];
    if(!m) return shiftKey;
    return `وردية ${m.label} (${m.from} - ${m.to})`;
  }

  function createRefNumber(dateISO){
    // PHA-SSR-YYYYMMDD-#### (per day)
    const ymd = dateISO.replaceAll("-","");
    const sameDay = APP.db.reports.filter(r=>r.dateISO===dateISO);
    const seq = pad((sameDay.length+1)) + ""; // ensure not empty
    const seq4 = String(sameDay.length+1).padStart(4,'0');
    return `PHA-SSR-${ymd}-${seq4}`;
  }

  function roleAr(role){
    if(role==="system_manager") return "مدير النظام";
    if(role==="security_manager") return "مدير الأمن";
    if(role==="supervisor") return "مشرف وردية";
    return role;
  }

  function canEditReport(me, report){
    if(me.role==="system_manager") return true;
    if(me.role==="supervisor" && report.createdBy===me.id){
      if(report.status==="Draft") return true;
      if(report.status==="Returned"){
        const due = report.returned?.dueAt || 0;
        return Date.now() <= due;
      }
    }
    return false;
  }

  // ---------- Escalations ----------
  function checkDeadlines(){
    const nowMs = Date.now();
    for(const r of APP.db.reports){
      if(r.status==="Returned" && r.returned?.dueAt && !r.returned?.escalated){
        if(nowMs > r.returned.dueAt){
          r.returned.escalated = true;
          const mgr = APP.db.users.find(u=>isGeneralSupervisor(u));
          const sys = APP.db.users.find(u=>u.role==="system_manager");
          if(mgr) pushNotif(mgr.id, "تصعيد: تأخر تعديل التقرير", `تجاوز مشرف الوردية مهلة الساعة لتعديل التقرير (${r.refNumber}).`, r.id);
          if(sys) pushNotif(sys.id, "تصعيد: تأخر تعديل التقرير", `تجاوز مشرف الوردية مهلة الساعة لتعديل التقرير (${r.refNumber}).`, r.id);
        }
      }
    }
    saveDB();
  }

  // ---------- Exports ----------
  function downloadBlob(filename, blob){
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(()=>{ URL.revokeObjectURL(a.href); a.remove(); }, 250);
  }

  function exportCSV(rows, filename){
    const bom = "\uFEFF";
    const esc = (v)=> {
      if(v==null) return "";
      const s = String(v).replaceAll('"','""');
      return `"${s}"`;
    };
    const csv = rows.map(r=>r.map(esc).join(",")).join("\n");
    downloadBlob(filename, new Blob([bom+csv], {type:"text/csv;charset=utf-8"}));
  }

  function exportExcelXML(workbookName, sheets, filename){
    // SpreadsheetML 2003 .xls (opens in Excel, supports Arabic UTF-8)
    const esc = (s)=> String(s??"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/\"/g,"&quot;");
    const header = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:html="http://www.w3.org/TR/REC-html40">
<Styles>
  <Style ss:ID="Default" ss:Name="Normal">
    <Alignment ss:Vertical="Center" ss:Horizontal="Right" ss:ReadingOrder="RightToLeft"/>
    <Font ss:FontName="Tahoma" ss:Size="10"/>
  </Style>
  <Style ss:ID="hdr"><Font ss:Bold="1"/><Interior ss:Color="#EDEFF2" ss:Pattern="Solid"/></Style>
</Styles>`;
    const sheetXML = sheets.map(sh=>{
      const rows = sh.rows || [];
      const cols = sh.cols || Math.max(...rows.map(r=>r.length), 1);
      const rowsXML = rows.map((r, idx)=>{
        const style = idx===0 ? ' ss:StyleID="hdr"' : '';
        const cells = Array.from({length:cols}).map((_,i)=>{
          const v = r[i] ?? "";
          const type = (typeof v === "number") ? "Number" : "String";
          return `<Cell${style}><Data ss:Type="${type}">${esc(v)}</Data></Cell>`;
        }).join("");
        return `<Row>${cells}</Row>`;
      }).join("");
      return `<Worksheet ss:Name="${esc(sh.name)}"><Table>${rowsXML}</Table></Worksheet>`;
    }).join("");
    const footer = `</Workbook>`;
    const xml = header + sheetXML + footer;
    downloadBlob(filename, new Blob([xml], {type:"application/vnd.ms-excel;charset=utf-8"}));
  }

  function reportToFlatRows(r){
    // Summary sheet rows
    const attendanceNotes = (r.fields?.attendanceNotesLines||[]).filter(Boolean).join(" | ");
    const siteNotes = (r.fields?.siteNotesLines||[]).filter(Boolean).join(" | ");
    return [
      ["المرجع","التاريخ","الوردية","الحالة","مشرف الوردية","وقت الإنشاء","وقت الإرسال","وقت الاعتماد","ملاحظات (مختصر)"],
      [
        r.refNumber,
        r.dateISO,
        r.shift,
        r.status,
        r.supervisorName,
        new Date(r.createdAt).toLocaleString(),
        r.submittedAt ? new Date(r.submittedAt).toLocaleString() : "",
        r.approved?.at ? new Date(r.approved.at).toLocaleString() : "",
        (attendanceNotes || siteNotes || "").slice(0,160)
      ]
    ];
  }

  function reportToKeyValueRows(r){
    const f = r.fields || {};
    const yesno = (b)=> b ? "نعم" : "لا";
    const rows = [
      ["الحقل","القيمة"],
      ["المرجع", r.refNumber],
      ["التاريخ", r.dateISO],
      ["الوردية", shiftLabel(r.shift)],
      ["الحالة", r.status],
      ["مشرف الوردية", r.supervisorName],
      ["وقت الإنشاء", new Date(r.createdAt).toLocaleString()],
      ["وقت الإرسال", r.submittedAt ? new Date(r.submittedAt).toLocaleString() : ""],
      ["وقت الاعتماد", r.approved?.at ? new Date(r.approved.at).toLocaleString() : ""],
      ["سبب الرفض", r.rejected?.reason || ""],
      ["ملاحظات الإرجاع", r.returned?.comment || ""],
      ["مهلة الإرجاع", r.returned?.dueAt ? new Date(r.returned.dueAt).toLocaleString() : ""],
      ["ملاحظات الموقع", (f.siteNotesLines||[]).join("\n")],
      ["ملاحظات الحضور", (f.attendanceNotesLines||[]).join("\n")],
      ["العدد الفعلي بالوردية", f.attendanceTable?.totalOnDuty || ""],
      ["الحضور", f.attendanceTable?.present || ""],
      ["الراحة", f.attendanceTable?.rest || ""],
      ["الغياب", f.attendanceTable?.absent || ""],
      ["الانسحاب", f.attendanceTable?.withdrawal || ""],
      ["الحوادث - عنف/اعتداء", yesno(f.incidents?.violence)],
      ["الحوادث - تهديد أمني", yesno(f.incidents?.threat)],
      ["الحوادث - أخرى", yesno(f.incidents?.other)],
      ["ملاحظة الدورية", f.incidents?.patrolNote || ""],
      ["الأداء - متعاون", yesno(f.performance?.cooperative)],
      ["الأداء - منضبط", yesno(f.performance?.disciplined)],
      ["الأداء - جيد", yesno(f.performance?.good)],
      ["الأداء - أخرى", f.performance?.otherText || ""],
      ["إجراءات الدخول - بطاقة العمل", yesno(f.access?.checkWorkCard)],
      ["إجراءات الدخول - تسجيل الزوار", yesno(f.access?.registerVisitors)],
      ["إجراءات الدخول - تسجيل المركبة", yesno(f.access?.registerVehicle)],
      ["إجراءات الدخول - الأجهزة الشخصية", yesno(f.access?.checkPersonalDevices)],
      ["البدلاء", (f.replacementRows||[]).map((x,i)=>`#${i+1} ${x.name||""} | ${x.sign||""} | ${x.approve||""}`).join("\n")],
      ["تفتيش الشاحنات", (f.shipmentsRows||[]).map((x,i)=>`#${i+1} ${x.cargo||""} | ${x.supplier||""} | ${x.time||""} | ${x.docs||""} | ${x.notes||""}`).join("\n")],
      ["العهدة", [
        ["سيارة دورية", f.assets?.items?.patrolCar],
        ["حاسب الكاميرا", f.assets?.items?.cameraPC],
        ["ريموت البوابة", f.assets?.items?.gateRemote],
        ["مفاتيح المكتب", f.assets?.items?.officeKeys],
        ["أجهزة البراق", f.assets?.items?.barriers],
        ["أخرى", f.assets?.items?.other],
      ].map(([name,obj])=>`${name}: ${(obj?.state||"")} | ${(obj?.notes||"")} ${(obj?.text? "("+obj.text+")":"" )}`).join("\n")],
      ["ملاحظات عامة (العهدة)", f.assets?.generalNotes || ""],
      ["مشرف الوردية (الاسم)", f.footer?.shiftSupervisor || ""],
      ["مشرف الوردية (التوقيع)", f.footer?.shiftSupervisorSign || ""],
      ["مشرف الأمن (الاسم)", f.footer?.securitySupervisor || ""],
      ["مشرف الأمن (التوقيع)", f.footer?.securitySupervisorSign || ""],
      ["إطلاع / إدارة الأمن والسلامة", f.footer?.acknowledgedBy || ""],
    ];
    return rows;
  }

  function exportSingleReport(r){
    const summaryRows = reportToFlatRows(r);
    const detailsRows = reportToKeyValueRows(r);

    exportExcelXML("Report", [
      {name:"ملخص", rows: summaryRows},
      {name:"تفاصيل", rows: detailsRows}
    ], `${r.refNumber}.xls`);

    exportCSV(summaryRows, `${r.refNumber}_summary.csv`);
    exportCSV(detailsRows, `${r.refNumber}_details.csv`);
  }

  // ---------- Views ----------
  function setNav(items){
    const nav = document.getElementById("nav");
    nav.innerHTML = "";
    items.forEach(it=>{
      const b = document.createElement("button");
      b.textContent = it.label;
      b.onclick = ()=> it.onClick();
      b.dataset.key = it.key;
      nav.appendChild(b);
    });
  }
  function markNavActive(key){
    document.querySelectorAll("#nav button").forEach(b=>{
      b.classList.toggle("active", b.dataset.key===key);
    });
  }

  function render(){
    const view = document.getElementById("view");
    if(!view) return; // not in app.html
    const me = APP.me;

    document.getElementById("meName").textContent = me.name;
    document.getElementById("meRole").textContent = roleAr(me.role);

    // top clock
    clearInterval(APP.timer);
    APP.timer = setInterval(()=>{
      const el = document.getElementById("now");
      if(el) el.textContent = formatArDateTime(new Date());
      checkDeadlines();
    }, 1000);

    const navItems = [];
    if(me.role==="supervisor"){
      navItems.push({key:"new", label:"➕ إنشاء تقرير يومي", onClick:()=>showNewReport()});
      navItems.push({key:"mine", label:"📄 تقاريري", onClick:()=>showMyReports()});
      navItems.push({key:"search", label:"🔎 بحث", onClick:()=>showSearch()});
      navItems.push({key:"notifs", label:"🔔 الإشعارات", onClick:()=>showNotifs()});
    }else if(me.role==="general_supervisor" || me.role==="general"){
      navItems.push({key:"pending", label:"✅ تقارير بانتظار الإجراء", onClick:()=>showPending()});
      navItems.push({key:"dash", label:"📊 لوحة الإحصائيات", onClick:()=>showDashboard()});
      navItems.push({key:"search", label:"🔎 بحث", onClick:()=>showSearch()});
      navItems.push({key:"notifs", label:"🔔 الإشعارات", onClick:()=>showNotifs()});
    }else if(me.role==="security_manager"){
      navItems.push({key:"pending", label:"✅ تقارير بانتظار الإجراء", onClick:()=>showPending()});
            navItems.push({key:"dash", label:"📊 لوحة الإحصائيات", onClick:()=>showDashboard()});
navItems.push({key:"search", label:"🔎 بحث", onClick:()=>showSearch()});
      navItems.push({key:"notifs", label:"🔔 الإشعارات", onClick:()=>showNotifs()});
    }else if(me.role==="system_manager"){
      navItems.push({key:"users", label:"👤 إدارة المستخدمين", onClick:()=>showUsers()});
      navItems.push({key:"settings", label:"⚙️ الإعدادات (رمضان/شفتات)", onClick:()=>showSettings()});
            navItems.push({key:"dash", label:"📊 لوحة الإحصائيات", onClick:()=>showDashboard()});
navItems.push({key:"search", label:"🔎 بحث", onClick:()=>showSearch()});
      navItems.push({key:"notifs", label:"🔔 الإشعارات", onClick:()=>showNotifs()});
    }
    setNav(navItems);

    // default view
    if(me.role==="supervisor") showNewReport();
    else if(me.role==="security_manager") showPending();
    else showUsers();
  }

  function showNotifs(){
    markNavActive("notifs");
    const me = APP.me;
    const list = APP.db.notifications.filter(n=>n.toUserId===me.id);
    markAllNotifsRead(me.id);
    const html = `
      <div class="card">
        <div class="card-h">
          <div style="font-weight:900">الإشعارات</div>
          <div class="badge">${list.filter(n=>!n.read).length} غير مقروء</div>
        </div>
        <div class="card-b">
          ${list.length? list.map(n=>`
            <div style="padding:10px;border:1px solid #e6e6e6;border-radius:14px;margin-bottom:10px">
              <div style="font-weight:800">${escapeHtml(n.title)}</div>
              <div style="color:#555;margin-top:4px;line-height:1.6">${escapeHtml(n.body)}</div>
              <div style="color:#777;font-size:12px;margin-top:6px">${new Date(n.createdAt).toLocaleString()}</div>
              ${n.refReportId? `<div style="margin-top:8px" class="actions"><button onclick="PHA_APP.openReport('${n.refReportId}')">فتح التقرير</button></div>`:""}
            </div>
          `).join("") : `<div style="color:#666">لا توجد إشعارات.</div>`}
        </div>
      </div>
    `;
    setView(html);
  }

  function showMyReports(){
    markNavActive("mine");
    const me = APP.me;
    const mine = APP.db.reports.filter(r=>r.createdBy===me.id).sort((a,b)=>b.createdAt-a.createdAt);
    const html = `
      <div class="card">
        <div class="card-h">
          <div style="font-weight:900">تقاريري</div>
          <div class="badge">${mine.length} تقرير</div>
        </div>
        <div class="card-b">
          ${mine.length? renderReportList(mine, me): `<div style="color:#666">لا يوجد تقارير بعد.</div>`}
        </div>
      </div>
    `;
    setView(html);
  }

  function showPending(){
    markNavActive("pending");
    const pend = APP.db.reports.filter(r=>{
      if(isGeneralSupervisor(APP.me)) return (r.status==="Submitted"||r.status==="Resubmitted");
      if(isSecurityManager(APP.me)) return (r.status==="GS_Approved");
      return false;
    }).sort((a,b)=>(b.submittedAt||0)-(a.submittedAt||0));
    const html = `
      <div class="card">
        <div class="card-h">
          <div style="font-weight:900">تقارير بانتظار الإجراء</div>
          <div class="badge">${pend.length}</div>
        </div>
        <div class="card-b">
          ${pend.length? renderReportList(pend, APP.me): `<div style="color:#666">لا يوجد تقارير بانتظار الإجراء.</div>`}
        </div>
      </div>
    `;
    setView(html);
  }

  function showSearch(){
    markNavActive("search");
    const html = `
      <div class="card">
        <div class="card-h">
          <div style="font-weight:900">بحث بالتاريخ والوردية</div>
          <div class="badge">يوم / شهر / سنة</div>
        </div>
        <div class="card-b">
          <div class="grid3">
            <div class="field">
              <label>من تاريخ</label>
              <input id="s_from" type="date"/>
            </div>
            <div class="field">
              <label>إلى تاريخ</label>
              <input id="s_to" type="date"/>
            </div>
            <div class="field">
              <label>الوردية</label>
              <select id="s_shift">
                <option value="">الكل</option>
              </select>
            </div>
          </div>
          <div class="grid3" style="margin-top:10px">
            <div class="field">
              <label>الحالة</label>
              <select id="s_status">
                <option value="">الكل</option>
                <option>Draft</option>
                <option>Submitted</option>
                <option>Resubmitted</option>
                <option>Returned</option>
                <option>Approved</option>
                <option>Rejected</option>
              </select>
            </div>
            <div class="field">
              <label>بحث نصي</label>
              <input id="s_q" placeholder="المرجع / الملاحظات / الاسم..."/>
            </div>
            <div class="field">
              <label>&nbsp;</label>
              <button class="primary" id="btnDoSearch">بحث</button>
            </div>
          </div>
          <hr class="sep"/>
          <div id="searchRes" style="min-height:80px;color:#666">أدخل نطاق التاريخ ثم اضغط بحث.</div>
        </div>
      </div>
    `;
    setView(html);

    // fill shift options
    const shiftSel = document.getElementById("s_shift");
    const map = getShiftMap();
    Object.keys(map).forEach(k=>{
      const o = document.createElement("option");
      o.value = k;
      o.textContent = shiftLabel(k);
      shiftSel.appendChild(o);
    });

    // quick defaults: current month
    const d = new Date();
    const first = new Date(d.getFullYear(), d.getMonth(), 1);
    const last = new Date(d.getFullYear(), d.getMonth()+1, 0);
    document.getElementById("s_from").value = toISODate(first);
    document.getElementById("s_to").value = toISODate(last);

    document.getElementById("btnDoSearch").onclick = ()=>{
      const from = document.getElementById("s_from").value;
      const to = document.getElementById("s_to").value;
      const shift = document.getElementById("s_shift").value;
      const status = document.getElementById("s_status").value;
      const q = (document.getElementById("s_q").value||"").trim();

      const res = APP.db.reports.filter(r=>{
        if(from && r.dateISO < from) return false;
        if(to && r.dateISO > to) return false;
        if(shift && r.shift !== shift) return false;
        if(status && r.status !== status) return false;
        if(q){
          const blob = `${r.refNumber} ${r.supervisorName} ${r.status} ${(r.fields?.attendanceNotes||"")} ${(r.fields?.siteNotes||"")}`.toLowerCase();
          if(!blob.includes(q.toLowerCase())) return false;
        }
        // supervisors only see theirs + approved ones
        if(APP.me.role==="supervisor"){
          if(r.createdBy !== APP.me.id && r.status!=="Approved") return false;
        }
        return true;
      }).sort((a,b)=> (b.createdAt||0) - (a.createdAt||0));

      const box = document.getElementById("searchRes");
      if(!res.length){
        box.innerHTML = "لا توجد نتائج مطابقة.";
        return;
      }

      box.innerHTML = `
        <div class="actions" style="margin-bottom:10px">
          <button onclick="PHA_APP.exportSearch('${from}','${to}','${shift}','${status}','${escapeAttr(q)}')">تصدير Excel/CSV</button>
        </div>
        ${renderReportList(res, APP.me)}
      `;
    };
  }

  
  function showDashboard(){
    markNavActive("dash");
    const me = APP.me;
    const ramadanOn = !!APP.db.settings?.ramadanMode;
    const html = `
      <div class="card">
        <div class="card-h">
          <div style="font-weight:900">لوحة الإحصائيات</div>
          <div class="badge">يومي / شهري / سنوي</div>
        </div>
        <div class="card-b">
          <div class="grid3">
            <div class="field">
              <label>نوع التجميع</label>
              <select id="dash_mode">
                <option value="day">يومي</option>
                <option value="month">شهري</option>
                <option value="year">سنوي</option>
              </select>
            </div>
            <div class="field">
              <label>من تاريخ</label>
              <input id="dash_from" type="date"/>
            </div>
            <div class="field">
              <label>إلى تاريخ</label>
              <input id="dash_to" type="date"/>
            </div>
          </div>

          <div class="row" style="gap:10px;margin-top:10px">
            <button class="primary" id="dash_run">عرض</button>
            <button id="dash_export">تصدير CSV</button>
          </div>

          <div id="dash_out" style="margin-top:14px"></div>
          <div style="margin-top:12px;color:#666;line-height:1.7">
            * تشمل الإحصائيات: إجمالي التقارير، المعتمد/المرفوض/المُعاد، نسبة الاعتماد، متوسط زمن الاعتماد، وعدد تقارير تجاوزت مهلة الإرجاع (تصعيد).
          </div>
        </div>
      </div>
    `;
    document.getElementById("view").innerHTML = html;
    // Auto-fill footer names if empty
    r.fields = r.fields || {};
    r.fields.footer = r.fields.footer || {};
    r.fields.footer.shiftSupervisor = r.supervisorName || r.fields.footer.shiftSupervisor || "";
    r.fields.footer.shiftSupervisorSign = lastNameOf(r.fields.footer.shiftSupervisor);
    // pull configured general supervisor / security manager names if set
    if(APP.db.settings?.generalSupervisorName && !r.fields.footer.generalSupervisor) r.fields.footer.generalSupervisor = APP.db.settings.generalSupervisorName;
    if(APP.db.settings?.securityManagerName && !r.fields.footer.securityManager) r.fields.footer.securityManager = APP.db.settings.securityManagerName;

    // Attach signature images for general supervisor (from settings) and security manager (from approval)
    if(APP.db.settings?.generalSupervisorSigImg && !r.fields.footer.generalSupervisorSigImg) r.fields.footer.generalSupervisorSigImg = APP.db.settings.generalSupervisorSigImg;
    if(r.status==="Approved"){
      const approver = APP.db.users.find(u=>u.id===r.approved?.by) || APP.me;
      if(approver?.signatureData) r.fields.footer.securityManagerSigImg = approver.signatureData;
    }

    saveDB();


    // defaults
    const today = new Date();
    const isoToday = today.toISOString().slice(0,10);
    const fromEl = document.getElementById("dash_from");
    const toEl   = document.getElementById("dash_to");
    if(fromEl && !fromEl.value) fromEl.value = isoToday.slice(0,8)+"01";
    if(toEl && !toEl.value) toEl.value = isoToday;

    const run = ()=>{
      const mode = document.getElementById("dash_mode").value;
      const from = document.getElementById("dash_from").value;
      const to   = document.getElementById("dash_to").value;
      const rows = buildDashboard(mode, from, to);
      renderDashboard(rows, mode);
      APP._dash_rows = rows;
      APP._dash_mode = mode;
    };

    document.getElementById("dash_run").onclick = run;
    document.getElementById("dash_export").onclick = ()=>{
      const rows = APP._dash_rows || [];
      if(!rows.length){ alert("لا توجد بيانات للتصدير."); return; }
      exportCSV(rows, `dashboard_${APP._dash_mode||"day"}.csv`);
    };

    run();
  }

  function buildDashboard(mode, fromISO, toISO){
    const from = fromISO ? new Date(fromISO+"T00:00:00") : null;
    const to   = toISO   ? new Date(toISO+"T23:59:59") : null;

    const inRange = (r)=>{
      const d = new Date(r.dateISO+"T12:00:00");
      if(from && d < from) return false;
      if(to && d > to) return false;
      return true;
    };

    const keyOf = (r)=>{
      if(mode==="year") return r.dateISO.slice(0,4);
      if(mode==="month") return r.dateISO.slice(0,7);
      return r.dateISO;
    };

    const groups = new Map();
    const src = (APP.db.reports||[]).filter(inRange);

    src.forEach(r=>{
      const k = keyOf(r);
      if(!groups.has(k)){
        groups.set(k, {key:k,total:0,approved:0,rejected:0,returned:0,submitted:0,late:0,approvalMs:0,approvalN:0});
      }
      const g = groups.get(k);
      g.total++;
      if(r.status==="Submitted"||r.status==="Resubmitted"||r.status==="GS_Approved") g.submitted++;
      if(r.status==="Approved"){ g.approved++; 
        if(r.approved?.at && r.submittedAt){
          g.approvalMs += (r.approved.at - r.submittedAt);
          g.approvalN += 1;
        }
      }
      if(r.status==="Rejected") g.rejected++;
      if(r.status==="Returned") g.returned++;
      if(r.returned?.escalated) g.late++;
    });

    const out = [["الفترة","إجمالي","بانتظار","معتمد","مرفوض","مُعاد","% اعتماد","متوسط زمن الاعتماد (دقائق)","تجاوز مهلة الإرجاع"]];
    [...groups.keys()].sort().forEach(k=>{
      const g = groups.get(k);
      const rate = g.total? Math.round((g.approved/g.total)*100) : 0;
      const avgMin = g.approvalN? Math.round((g.approvalMs/g.approvalN)/60000) : 0;
      out.push([k,String(g.total),String(g.submitted),String(g.approved),String(g.rejected),String(g.returned),String(rate),String(avgMin),String(g.late)]);
    });

    // Overall row
    const sum = {total:0,approved:0,rejected:0,returned:0,submitted:0,late:0,approvalMs:0,approvalN:0};
    [...groups.values()].forEach(g=>{
      sum.total+=g.total; sum.approved+=g.approved; sum.rejected+=g.rejected; sum.returned+=g.returned;
      sum.submitted+=g.submitted; sum.late+=g.late; sum.approvalMs+=g.approvalMs; sum.approvalN+=g.approvalN;
    });
    const sRate = sum.total? Math.round((sum.approved/sum.total)*100) : 0;
    const sAvg  = sum.approvalN? Math.round((sum.approvalMs/sum.approvalN)/60000) : 0;
    out.push(["الإجمالي",String(sum.total),String(sum.submitted),String(sum.approved),String(sum.rejected),String(sum.returned),String(sRate),String(sAvg),String(sum.late)]);

    return out;
  }

  function renderDashboard(rows, mode){
    const out = document.getElementById("dash_out");
    if(!out) return;
    if(rows.length<=1){
      out.innerHTML = `<div style="color:#666">لا توجد بيانات ضمن النطاق.</div>`;
      return;
    }
    const table = `
      <div class="table-wrap">
        <table class="tbl">
          <thead>
            <tr>${rows[0].map(h=>`<th>${escapeHtml(h)}</th>`).join("")}</tr>
          </thead>
          <tbody>
            ${rows.slice(1).map(r=>`
              <tr>${r.map(c=>`<td>${escapeHtml(String(c))}</td>`).join("")}</tr>
            `).join("")}
          </tbody>
        </table>
      </div>
    `;
    out.innerHTML = table;
  }

function showUsers(){
    markNavActive("users");
    const me = APP.me;
    const rows = APP.db.users.map(u=>`
      <tr>
        <td>${escapeHtml(u.name)}</td>
        <td>${escapeHtml(u.username)}</td>
        <td>${escapeHtml(roleAr(u.role))}</td>
        <td>${escapeHtml(u.shift||"")}</td>
        <td class="no-print"><button onclick="PHA_APP.deleteUser('${u.id}')">حذف</button></td>
      </tr>
    `).join("");
    const html = `
      <div class="card">
        <div class="card-h">
          <div style="font-weight:900">إدارة المستخدمين</div>
          <div class="badge">${APP.db.users.length}</div>
        </div>
        <div class="card-b">
          <div class="grid3">
            <div class="field">
              <label>الاسم</label>
              <input id="u_name" placeholder="مثال: مشرف وردية A"/>
            </div>
            <div class="field">
              <label>اسم المستخدم</label>
              <input id="u_user" placeholder="مثال: sup_a2"/>
            </div>
            <div class="field">
              <label>كلمة المرور</label>
              <input id="u_pass" placeholder="••••••••"/>
            </div>
          </div>
          <div class="grid3" style="margin-top:10px">
            <div class="field">
              <label>الدور</label>
              <select id="u_role">
                <option value="supervisor">مشرف وردية</option>
                <option value="security_manager">مدير الأمن</option>
                <option value="system_manager">مدير النظام</option>
              </select>
            </div>
            <div class="field">
              <label>الوردية (للمشرف)</label>
              <select id="u_shift">
                <option value="">—</option>
              </select>
            </div>
            <div class="field">
              <label>&nbsp;</label>
              <button class="primary" id="btnAddUser">إضافة مستخدم</button>
            </div>
          </div>

          <hr class="sep"/>

          <table class="table">
            <thead><tr><th>الاسم</th><th>اسم المستخدم</th><th>الدور</th><th>الوردية</th><th class="no-print">إجراء</th></tr></thead>
            <tbody>${rows}</tbody>
          </table>

          <div id="u_msg" style="margin-top:10px;color:#b01010;font-weight:800"></div>
        </div>
      </div>
    `;
    setView(html);

    const shiftSel = document.getElementById("u_shift");
    const map = getShiftMap();
    Object.keys(map).forEach(k=>{
      const o = document.createElement("option");
      o.value = k;
      o.textContent = shiftLabel(k);
      shiftSel.appendChild(o);
    });

    document.getElementById("btnAddUser").onclick = ()=>{
      const name = (document.getElementById("u_name").value||"").trim();
      const username = (document.getElementById("u_user").value||"").trim();
      const password = (document.getElementById("u_pass").value||"").trim();
      const role = document.getElementById("u_role").value;
      const shift = document.getElementById("u_shift").value;
      const msg = document.getElementById("u_msg");
      msg.textContent = "";

      if(!name||!username||!password){
        msg.textContent = "يرجى تعبئة الاسم واسم المستخدم وكلمة المرور.";
        return;
      }
      if(findUserByUsername(username)){
        msg.textContent = "اسم المستخدم موجود مسبقاً.";
        return;
      }
      const u = {id: uid("u"), name, username, password, role};
      if(role==="supervisor") u.shift = shift || "A";
      APP.db.users.push(u);
      saveDB();
      showUsers();
    };
  }

  function showSettings(){
    markNavActive("settings");
    const s = APP.db.settings;
    const map = getShiftMap();
    const html = `
      <div class="card">
        <div class="card-h">
          <div style="font-weight:900">الإعدادات</div>
          <div class="badge">Shift / Ramadan / Deadlines</div>
        </div>
        <div class="card-b">
          <div class="grid2">
            <div class="field">
              <label>وضع رمضان</label>
              <select id="set_ram">
                <option value="0" ${s.ramadanMode? "":"selected"}>لا</option>
                <option value="1" ${s.ramadanMode? "selected":""}>نعم</option>
              </select>
            </div>
            <div class="field">
              <label>الختم الزمني عند الطباعة</label>
              <select id="set_stamp">
                <option value="1" ${s.printFooterStamp? "selected":""}>مفعل</option>
                <option value="0" ${s.printFooterStamp? "":"selected"}>غير مفعل</option>
              </select>
            </div>
          </div>
          <div class="actions" style="margin-top:10px">
            <button class="primary" id="btnSaveSet">حفظ الإعدادات</button>
          </div>

          <hr class="sep"/>

          <div style="color:#333;line-height:1.8">
            <div style="font-weight:900;margin-bottom:6px">الوردية الحالية:</div>
            <ul style="margin:0;padding-right:18px">
              ${Object.keys(map).map(k=>{
                const x = map[k];
                return `<li>Shift ${x.label}: ${x.from} → ${x.to}</li>`;
              }).join("")}
            </ul>
            <div style="margin-top:10px;color:#666;font-size:12px">
              ملاحظة: عند إعادة تقرير من المدير لمشرف الوردية، تكون مهلة التعديل الافتراضية <b>ساعة واحدة</b>. يمكن لمدير النظام تعديل المهلة داخل تفاصيل التقرير (زر "تمديد المهلة").
            </div>
          </div>
        </div>
      </div>
    `;
    setView(html);
    document.getElementById("btnSaveSet").onclick = ()=>{
      APP.db.settings.ramadanMode = document.getElementById("set_ram").value === "1";
      APP.db.settings.printFooterStamp = document.getElementById("set_stamp").value === "1";
      saveDB();
      showSettings();
    };
  }

  function showNewReport(){
    markNavActive("new");
    const me = APP.me;
    const d = new Date();
    const dateISO = toISODate(d);
    const createdTime = toISOTime(d);

    const shiftMap = getShiftMap();
    const shiftKeys = Object.keys(shiftMap);
    const defaultShift = (me.shift && shiftMap[me.shift]) ? me.shift : shiftKeys[0];

    const ref = createRefNumber(dateISO);

    const report = {
      id: uid("r"),
      refNumber: ref,
      dateISO,
      shift: defaultShift,
      supervisorName: me.name,
      createdBy: me.id,
      createdAt: Date.now(),
      status: "Draft",
      fields: defaultFields(),
      returned: null,
      approved: null,
      rejected: null,
      submittedAt: null,
    };
    APP.currentReportId = report.id;

    const html = `
      <div class="card no-print">
        <div class="card-h">
          <div style="font-weight:900">إنشاء تقرير إشراف يومي</div>
          <div class="badge">${ref}</div>
        </div>
        <div class="card-b">
          <div class="grid3">
            <div class="field">
              <label>التاريخ</label>
              <input id="r_date" type="date" value="${dateISO}"/>
            </div>
            <div class="field">
              <label>الوقت (إنشاء)</label>
              <input id="r_time" value="${createdTime}" disabled/>
            </div>
            <div class="field">
              <label>الوردية</label>
              <select id="r_shift"></select>
            </div>
          </div>
          <div class="actions" style="margin-top:10px">
            <button id="btnSave" class="primary">حفظ</button>
            <button id="btnSubmit" class="primary" disabled>إرسال للمشرف العام</button>
            <button id="btnPrint" disabled>طباعة (حفظ PDF)</button>
            <button id="btnExport" disabled>تصدير CSV/Excel</button>
          </div>
          <div id="r_msg" style="margin-top:10px;color:#0f7c71;font-weight:800"></div>
        </div>
      </div>

      ${renderReportEditor(report, true)}
    `;
    setView(html);

    // shift options
    const sel = document.getElementById("r_shift");
    shiftKeys.forEach(k=>{
      const o = document.createElement("option");
      o.value = k;
      o.textContent = shiftLabel(k);
      if(k===defaultShift) o.selected = true;
      sel.appendChild(o);
    });

    // bind editor -> report object in memory only until saved
    bindEditor(report, {allowEdit:true});

    
    // init signature pad for new draft (not yet saved)
    initSupervisorSigPad(report, {persist:false});
document.getElementById("btnSave").onclick = ()=>{
      // pull date & shift
      report.dateISO = document.getElementById("r_date").value || dateISO;
      report.shift = document.getElementById("r_shift").value || defaultShift;

      // refresh ref if date changed
      report.refNumber = createRefNumber(report.dateISO);

      // sync fields
      APP.currentReportId = report.id; // allow collectEditorFields to target this draft
      report.fields = report.fields || {};
      report.fields.footer = report.fields.footer || {};
      report.fields.footer.shiftSupervisor = me.name;
      report.fields.footer.shiftSupervisorSign = lastNameOf(me.name);

      report.fields = report.fields || {};
      report.fields.footer = report.fields.footer || {};
      report.fields.footer.shiftSupervisor = me.name;
      report.fields.footer.shiftSupervisorSign = lastNameOf(me.name);

      applyFixedNames(report);
      applyFixedNames(report);
      report.fields = report.fields || {};
      report.fields = collectEditorFields();
      report.supervisorName = me.name;

      // upsert in db
      const idx = APP.db.reports.findIndex(x=>x.id===report.id);
      if(idx>=0) APP.db.reports[idx]=report; else APP.db.reports.unshift(report);
      if(!saveDB()){
        document.getElementById("r_msg").textContent = "تعذر حفظ التقرير. تحقق من إعدادات المتصفح أو امسح البيانات."; 
        return;
      }

      // notify + enable submit
      document.getElementById("btnSubmit").disabled = false;
      document.getElementById("btnPrint").disabled = false;
      document.getElementById("btnExport").disabled = false;
      document.getElementById("r_msg").textContent = "تم حفظ التقرير (Draft). الآن يمكنك إرساله لمدير الأمن.";
      // update badge ref in UI
      // re-render to update ref and header shift display
      PHA_APP.openReport(report.id);
    };

    document.getElementById("btnSubmit").onclick = ()=>{
      const saved = APP.db.reports.find(r=>r.id===report.id);
      if(!saved) return;
      if(saved.status!=="Draft" && saved.status!=="Returned") return;

      saved.fields = collectEditorFields();
      saved.shift = document.getElementById("r_shift")?.value || saved.shift;
      saved.dateISO = document.getElementById("r_date")?.value || saved.dateISO;

      saved.status = (saved.status==="Returned") ? "Resubmitted" : "Submitted";
      saved.submittedAt = Date.now();
      saved.returned = null;

      if(!saveDB()){
        document.getElementById("r_msg").textContent = "تعذر إرسال التقرير بسبب مشكلة الحفظ (Storage).";
        return;
      }

      const mgr = APP.db.users.find(u=>isGeneralSupervisor(u));
      if(mgr) pushNotif(mgr.id, "تقرير جديد بانتظار اعتماد المشرف العام", `تم استلام تقرير (${saved.refNumber}) من ${me.name} - ${shiftLabel(saved.shift)}.`, saved.id);

      document.getElementById("r_msg").textContent = "تم إرسال التقرير للمشرف العام ✅ ("+new Date().toLocaleString()+")";
      document.getElementById("btnSubmit").disabled = true;
      PHA_APP.openReport(saved.id);
    };

    document.getElementById("btnPrint").onclick = ()=>{
      window.print();
    };

    document.getElementById("btnExport").onclick = ()=>{
      const saved = APP.db.reports.find(r=>r.id===report.id);
      if(!saved) return;
      exportSingleReport(saved);
    };
  }

  function showReportDetails(rid){
    const r = APP.db.reports.find(x=>x.id===rid);
    if(!r) return;
    APP.currentReportId = rid;

    const me = APP.me;
    const editable = canEditReport(me, r);

    const mgrActions = ((isGeneralSupervisor(me) && (r.status==="Submitted" || r.status==="Resubmitted")) || (me.role==="security_manager" && r.status==="GS_Approved"));

    const sysExtend = (me.role==="system_manager" && r.status==="Returned");

    const returnedBox = r.status==="Returned" ? `
      <div style="padding:10px;border:1px solid #f2d8d8;border-radius:14px;background:#fff5f5;margin-bottom:10px">
        <div style="font-weight:900;color:#b01010">التقرير مُعاد للمشرف</div>
        <div style="margin-top:6px;line-height:1.7"><b>ملاحظات المدير:</b> ${escapeHtml(r.returned?.comment||"")}</div>
        <div style="margin-top:6px"><b>مهلة التعديل:</b> حتى ${r.returned?.dueAt ? new Date(r.returned.dueAt).toLocaleString() : ""}</div>
        ${sysExtend ? `
          <div class="actions" style="margin-top:8px">
            <button onclick="PHA_APP.extendDeadlinePrompt('${r.id}')">تمديد المهلة</button>
          </div>
        `:""}
      </div>
    ` : "";

    const rejectedBox = r.status==="Rejected" ? `
      <div style="padding:10px;border:1px solid #f2d8d8;border-radius:14px;background:#fff5f5;margin-bottom:10px">
        <div style="font-weight:900;color:#b01010">تم رفض التقرير</div>
        <div style="margin-top:6px;line-height:1.7"><b>السبب:</b> ${escapeHtml(r.rejected?.reason||"")}</div>
      </div>
    ` : "";

    const approvedBox = r.status==="Approved" ? `
      <div style="padding:10px;border:1px solid #d7f0e6;border-radius:14px;background:#f2fff9;margin-bottom:10px">
        <div style="font-weight:900;color:#0f7c71">تم اعتماد التقرير</div>
        <div style="margin-top:6px;line-height:1.7">
          <b>اعتمد بواسطة:</b> ${escapeHtml(r.approved?.byName||"")} •
          <b>الوقت:</b> ${r.approved?.at? new Date(r.approved.at).toLocaleString():""}
        </div>
      </div>
    ` : "";

    const html = `
      <div class="card no-print">
        <div class="card-h">
          <div style="font-weight:900">تفاصيل التقرير</div>
          <div class="badge">${escapeHtml(r.refNumber)} • ${escapeHtml(r.status)}</div>
        </div>
        <div class="card-b">
          ${returnedBox}
          ${rejectedBox}
          ${approvedBox}

          <div class="grid3">
            <div class="field">
              <label>التاريخ</label>
              <input id="d_date" type="date" value="${escapeAttr(r.dateISO)}" ${editable?"":"disabled"}/>
            </div>
            <div class="field">
              <label>الوردية</label>
              <select id="d_shift" ${editable?"":"disabled"}></select>
            </div>
            <div class="field">
              <label>مشرف الوردية</label>
              <input value="${escapeAttr(r.supervisorName)}" disabled/>
            </div>
          </div>

          <div class="actions" style="margin-top:10px">
            ${editable? `<button class="primary" id="btnSaveEdit">حفظ التعديلات</button>`:""}
            ${editable && r.status==="Returned" ? `<button class="primary" id="btnResubmit">إعادة الإرسال</button>`:""}
            ${me.role==="supervisor" && r.status==="Draft" ? `<button class="primary" id="btnSubmit2">إرسال للمشرف العام</button>`:""}
            ${(r.status==="Approved") ? `<button id="btnPrint2">طباعة (حفظ PDF)</button>` : `<button id="btnPrint2">طباعة (حفظ PDF)</button>`}
            <button id="btnExport2">تصدير CSV/Excel</button>
          </div>

          ${mgrActions ? `
            <hr class="sep"/>
            <div style="font-weight:900;margin-bottom:8px">${isGeneralSupervisor(APP.me) ? "إجراء المشرف العام" : "إجراء مدير الأمن"}</div>
            <div class="grid2">
              <div class="field">
                <label>ملاحظات / سبب الرفض أو الإرجاع</label>
                <textarea id="mgr_note" placeholder="اكتب السبب أو الملاحظات هنا..."></textarea>
                <div style="margin-top:10px">
                  <label style="font-weight:800;display:block;margin-bottom:6px">توقيع رقمي لمدير الأمن (سيظهر في PDF عند الاعتماد)</label>
                  
                  <div class="row" style="gap:8px;margin-top:8px">
                    <input type="file" id="sigUploadImg" accept="image/*" />
                    <div style="color:#666;font-size:12px;align-self:center">يمكن رفع صورة توقيع وسيتم تحويل خلفيتها لشفافة.</div>
                  </div>
                  <div class="row" style="gap:8px;margin-top:8px">
                    
                    
                    <div style="color:#666;font-size:12px;align-self:center">* يتم حفظ التوقيع محليًا على هذا الجهاز</div>
                  </div>
                </div>
              </div>
              <div style="display:flex;flex-direction:column;gap:8px;justify-content:flex-end">
                <button class="primary" id="btnApprove">اعتماد</button>
                <button class="danger" id="btnReject">رفض</button>
                <button id="btnReturn">إرجاع للمشرف (مهلة ساعة)</button>
              </div>
            </div>
          `:""}
          <div id="d_msg" style="margin-top:10px;color:#0f7c71;font-weight:800"></div>
        </div>
      </div>

      ${renderReportEditor(r, false)}
    `;
    setView(html);

    // fill shift options
    const shiftSel = document.getElementById("d_shift");
    const map = getShiftMap();
    Object.keys(map).forEach(k=>{
      const o = document.createElement("option");
      o.value = k; o.textContent = shiftLabel(k);
      if(k===r.shift) o.selected = true;
      shiftSel.appendChild(o);
    });

    // bind editor
    bindEditor(r, {allowEdit: editable});

    // actions
    const btnPrint = document.getElementById("btnPrint2");
    if(btnPrint) btnPrint.onclick = ()=> window.print();

    const btnExport = document.getElementById("btnExport2");
    if(btnExport) btnExport.onclick = ()=> exportSingleReport(r);

    const btnSaveEdit = document.getElementById("btnSaveEdit");
    if(btnSaveEdit) btnSaveEdit.onclick = ()=>{
      applyFixedNames(r);
      applyFixedNames(r);
      r.fields = collectEditorFields();

      r.fields = collectEditorFields();
      r.dateISO = document.getElementById("d_date").value || r.dateISO;
      r.shift = document.getElementById("d_shift").value || r.shift;
      saveDB();
      document.getElementById("d_msg").textContent = "تم حفظ التعديلات.";
      PHA_APP.openReport(r.id);
      setTimeout(()=>{ try{ showDecisionStamps(r); }catch(e){} }, 50);

    };

    const btnResubmit = document.getElementById("btnResubmit");
if(btnResubmit) btnResubmit.onclick = ()=>{
      r.fields = collectEditorFields();
      

      // Enforce shift supervisor signature before submit
      
      if(r.status!=="Returned") return;
      if(Date.now() > (r.returned?.dueAt||0)){
        document.getElementById("d_msg").textContent = "انتهت مهلة التعديل. راجع مدير النظام.";
        return;
      }
      r.fields = collectEditorFields();
      r.status = "Resubmitted";
      r.submittedAt = Date.now();
      r.returned = null;
      saveDB();
      const mgr = APP.db.users.find(u=>isGeneralSupervisor(u));
      if(mgr) pushNotif(mgr.id, "إعادة إرسال تقرير بعد الإرجاع", `تم إعادة إرسال التقرير (${r.refNumber}) بعد التعديل.`, r.id);
      document.getElementById("d_msg").textContent = "تمت إعادة الإرسال.";
      PHA_APP.openReport(r.id);
      setTimeout(()=>{ try{ showDecisionStamps(r); }catch(e){} }, 50);

    };

    const btnSubmit2 = document.getElementById("btnSubmit2");
    if(btnSubmit2) btnSubmit2.onclick = ()=>{
      r.fields = collectEditorFields();
      // enforce shift supervisor signature
      // Enforce shift supervisor signature before submit
      
      r.fields = collectEditorFields();
      r.dateISO = document.getElementById("d_date").value || r.dateISO;
      r.shift = document.getElementById("d_shift").value || r.shift;
      applyFixedNames(r);
      applyFixedNames(r);
      r.status = "Submitted";
      r.nextRole = "general";
      r.submittedAt = Date.now();
      saveDB();
      const mgr = APP.db.users.find(u=>isGeneralSupervisor(u));
      if(mgr) pushNotif(mgr.id, "تقرير جديد بانتظار الإجراء", `تم استلام تقرير (${r.refNumber}) من ${r.supervisorName}.`, r.id);
      document.getElementById("d_msg").textContent = "تم إرسال التقرير.";
      PHA_APP.openReport(r.id);
      setTimeout(()=>{ try{ showDecisionStamps(r); }catch(e){} }, 50);

    };

    // manager actions
    if(mgrActions){
      const sigUp = document.getElementById("sigUploadImg");
      if(sigUp){
        sigUp.onchange = async (e)=>{
          const file = e.target.files && e.target.files[0];
          if(!file) return;
          const dataUrl = await new Promise((resolve,reject)=>{ const fr=new FileReader(); fr.onload=()=>resolve(fr.result); fr.onerror=reject; fr.readAsDataURL(file); });
          const png = await makeTransparentSignature(String(dataUrl));
          const u = APP.db.users.find(u=>u.id===APP.me?.id);
          if(u) u.signatureData = png;
          if(APP.me) APP.me.signatureData = png;
          saveDB();
          toast("تم حفظ التوقيع بنجاح");
        };
      }

      document.getElementById("btnApprove").onclick = ()=>{
              if(isGeneralSupervisor(APP.me)){
        r.status="GS_Approved";
        r.gsApprovedAt=Date.now();
      }else{
        r.status="Approved";
      }
      r.approved = r.approved || {};
      r.approved.by = APP.me?.id || "";
      r.approved = {byId: APP.me.id, byName: APP.me.name, at: Date.now()};
        saveDB();
        if(r.status==="GS_Approved"){
          const sm = APP.db.users.find(u=>u.role==="security_manager");
          if(sm) pushNotif(sm.id, "تقرير بانتظار الاعتماد النهائي", `تم اعتماد التقرير من المشرف العام (${APP.me.name}) وهو بانتظار اعتمادك النهائي. رقم: ${r.refNumber}`, r.id);
          pushNotif(r.createdBy, "تم اعتماد التقرير من المشرف العام", `تم اعتماد تقريرك (${r.refNumber}) من المشرف العام وهو بانتظار الاعتماد النهائي.`, r.id);
          document.getElementById("d_msg").textContent = "تم اعتماد التقرير من المشرف العام وتم تحويله لمدير الأمن.";
          PHA_APP.openReport(r.id);
          setTimeout(()=>{ try{ showDecisionStamps(r); }catch(e){} }, 50);
          return;
        }
        pushNotif(r.createdBy, "تم اعتماد التقرير", `تم اعتماد تقريرك (${r.refNumber}). يمكنك طباعته كـ PDF.`, r.id);
        document.getElementById("d_msg").textContent = "تم الاعتماد.";
        PHA_APP.openReport(r.id);
      setTimeout(()=>{ try{ showDecisionStamps(r); }catch(e){} }, 50);

      };
      document.getElementById("btnReject").onclick = ()=>{
        const reason = (document.getElementById("mgr_note").value||"").trim();
        if(!reason){ alert("يرجى كتابة سبب الرفض."); return; }
        r.status = "Rejected";
        r.rejected = {byId: APP.me.id, byName: APP.me.name, at: Date.now(), reason};
        saveDB();
        pushNotif(r.createdBy, "تم رفض التقرير", `تم رفض تقريرك (${r.refNumber}). السبب: ${reason}`, r.id);
        document.getElementById("d_msg").textContent = "تم الرفض.";
        PHA_APP.openReport(r.id);
      setTimeout(()=>{ try{ showDecisionStamps(r); }catch(e){} }, 50);

      };
      document.getElementById("btnReturn").onclick = ()=>{
        const comment = (document.getElementById("mgr_note").value||"").trim();
        if(!comment){ alert("يرجى كتابة ملاحظات الإرجاع."); return; }
        r.status = "Returned";
        r.returned = {
          byId: APP.me.id,
          byName: APP.me.name,
          at: Date.now(),
          comment,
          dueAt: Date.now() + 60*60*1000, // 1 hour
          escalated: false
        };
        saveDB();
        pushNotif(r.createdBy, "تم إرجاع التقرير للتعديل", `تم إرجاع التقرير (${r.refNumber}). لديك ساعة واحدة لتعديله وإعادة الإرسال.`, r.id);
        document.getElementById("d_msg").textContent = "تم الإرجاع (مهلة ساعة).";
        PHA_APP.openReport(r.id);
      setTimeout(()=>{ try{ showDecisionStamps(r); }catch(e){} }, 50);

      };
    }
  }

  function renderReportList(list, me){
    return `
      <table class="table">
        <thead>
          <tr>
            <th>المرجع</th>
            <th>التاريخ</th>
            <th>الوردية</th>
            <th>الحالة</th>
            <th>مشرف الوردية</th>
            <th class="no-print">فتح</th>
          </tr>
        </thead>
        <tbody>
          ${list.map(r=>`
            <tr>
              <td>${escapeHtml(r.refNumber)}</td>
              <td>${escapeHtml(r.dateISO)}</td>
              <td>${escapeHtml(shiftLabel(r.shift))}</td>
              <td>${escapeHtml(r.status)}</td>
              <td>${escapeHtml(r.supervisorName)}</td>
              <td class="no-print"><button onclick="PHA_APP.openReport('${r.id}')">عرض</button></td>
            </tr>
          `).join("")}
        </tbody>
      </table>
    `;
  }

  function defaultFields(){
    return {
      siteNotesLines: ["","","","",""],
      attendanceNotesLines: ["","","","",""],
      attendanceTable: {
        totalOnDuty: "",
        present: "",
        rest: "",
        absent: "",
        withdrawal: "",
      },
      replacementRows: [
        {name:"", sign:"", approve:""},
        {name:"", sign:"", approve:""},
        {name:"", sign:"", approve:""},
      ],
      incidents: {
        violence:false, threat:false, other:false,
        patrolNote:""
      },
      performance: {cooperative:false, disciplined:false, good:false, otherText:""},
      access: {
        checkWorkCard:false,
        registerVisitors:false,
        registerVehicle:false,
        checkPersonalDevices:false
      },
      shipmentsRows: [
        {cargo:"", supplier:"", time:"", docs:"", notes:""},
        {cargo:"", supplier:"", time:"", docs:"", notes:""},
        {cargo:"", supplier:"", time:"", docs:"", notes:""},
      ],
      assets: {
        items: {
          patrolCar: {state:"", notes:""},
          cameraPC: {state:"", notes:""},
          gateRemote: {state:"", notes:""},
          officeKeys: {state:"", notes:""},
          barriers: {state:"", notes:""},
          other: {state:"", notes:"", text:""}
        },
        generalNotes:""
      },
      footer: {
        shiftSupervisor: "",
        shiftSupervisorSign: "",
        securitySupervisor: "",
        securitySupervisorSign: "",
        acknowledgedBy: ""
      }
    };
  }

  // ---------- Report editor (Identical layout) ----------
  function renderReportEditor(r, showWatermark){
    const wm = showWatermark ? `<div class="watermark"></div>` : `<div class="watermark" style="opacity:.10"></div>`;
    const shiftMap = getShiftMap();
    const keys = Object.keys(shiftMap);
    const chkHtml = keys.map(k=>{
      const x = shiftMap[k];
      return `
        <label class="chk">
          <input type="radio" name="shiftPick" value="${k}" ${r.shift===k?"checked":""} data-field="shift"/>
          <span>${x.name} (${x.from} - ${x.to})</span>
        </label>
      `;
    }).join("");

    return `
      <div class="report-wrap">
        <div class="report-page" id="reportPage">
          ${wm}
          <div class="content">
            <div class="r-header">
              <div class="box">
                <div>اليوم: <span class="dots-line" id="hdr_day"></span></div>
                <div style="margin-top:6px">التاريخ: <span class="dots-line" id="hdr_date"></span></div>
              </div>
              <div class="box center">
                <div class="logo">
                  <div class="name-ar">وقاية</div>
                  <div class="name-sub-ar">هيئة الصحة العامة</div>
                  <div class="name-en">PUBLIC HEALTH AUTHORITY</div>
                </div>
              </div>
              <div class="box" style="text-align:right">
                <div>الإدارة التنفيذية للمشاريع</div>
                <div>والشؤون الهندسية</div>
                <div style="font-weight:800">إدارة الأمن والسلامة</div>
              </div>
            </div>

            <div class="r-title">تقرير الإشراف الأمني اليومي بهيئة الصحة العامة ( وقاية )</div>

            <div class="shift-row">${chkHtml}</div>

            <div class="r-grid-top">
              <div class="r-box">
                <h4>ملاحظات الموقع:</h4>
                <div class="r-lines">
                  ${[0,1,2,3,4].map(i=>`
                    <div class="line">
                      <input class="r-input" data-path="siteNotesLines.${i}" placeholder=""/>
                      <input type="checkbox" data-path="siteNotesChecks.${i}" style="width:14px;height:14px"/>
                    </div>
                  `).join("")}
                </div>
              </div>

              <div class="r-box">
                <h4>ملاحظات الحضور:</h4>
                <div class="r-lines">
                  ${[0,1,2,3,4].map(i=>`
                    <div class="line">
                      <input class="r-input" data-path="attendanceNotesLines.${i}" placeholder=""/>
                      <input type="checkbox" data-path="attendanceNotesChecks.${i}" style="width:14px;height:14px"/>
                    </div>
                  `).join("")}
                </div>
              </div>

              <div class="r-box" style="padding:0">
                <table class="small-table">
                  <tr>
                    <th colspan="2">تحضير أفراد الحراسات الأمنية</th>
                  </tr>
                  <tr><td>العدد الفعلي بالوردية</td><td class="green-col"><input class="r-input center" data-path="attendanceTable.totalOnDuty"/></td></tr>
                  <tr><td>الحضور</td><td class="green-col"><input class="r-input center" data-path="attendanceTable.present"/></td></tr>
                  <tr><td>الراحة</td><td class="green-col"><input class="r-input center" data-path="attendanceTable.rest"/></td></tr>
                  <tr><td>الغياب</td><td class="green-col"><input class="r-input center" data-path="attendanceTable.absent"/></td></tr>
                  <tr><td>الانسحاب</td><td class="green-col"><input class="r-input center" data-path="attendanceTable.withdrawal"/></td></tr>
                </table>
              </div>
            </div>

            <div class="r-row">
              <div class="row-h">توفير البديل في الحالة الخاصة :</div>
              <div class="row-b">
                <table>
                  <thead>
                    <tr>
                      <th style="width:34%">اسم البديل</th>
                      <th style="width:22%">التوقيع</th>
                      <th>اعتماد المشرف العام</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${[0,1,2].map(i=>`
                      <tr>
                        <td><input class="r-input" data-path="replacementRows.${i}.name"/></td>
                        <td><input class="r-input" data-path="replacementRows.${i}.sign"/></td>
                        <td><input class="r-input" data-path="replacementRows.${i}.approve"/></td>
                      </tr>
                    `).join("")}
                  </tbody>
                </table>
              </div>
            </div>

            <div class="section-split">
              <div class="r-box">
                <div style="display:flex;justify-content:space-between;gap:10px;align-items:flex-start">
                  <div style="flex:1">
                    <div style="color:var(--danger);font-weight:900;margin-bottom:6px">الحوادث الأمنية</div>
                    <div class="chk"><input type="checkbox" data-path="incidents.violence"/> <span>عنف / اعتداء</span></div>
                    <div class="chk"><input type="checkbox" data-path="incidents.threat"/> <span>تهديد أمني</span></div>
                    <div class="chk"><input type="checkbox" data-path="incidents.other"/> <span>أخرى</span></div>
                    <div style="margin-top:8px;font-size:12px">الدورية الأمنية تقوم بمهامها الميدانية داخل وخارج المركز / <input class="r-input" data-path="incidents.patrolNote" style="max-width:260px;display:inline-block"/></div>
                  </div>
                </div>
              </div>
              <div class="r-box">
                <div style="color:var(--danger);font-weight:900;margin-bottom:6px">مستوى أداء أفراد الحراسات الأمنية</div>
                <div class="chk"><input type="checkbox" data-path="performance.cooperative"/> <span>متعاون</span></div>
                <div class="chk"><input type="checkbox" data-path="performance.disciplined"/> <span>منضبط</span></div>
                <div class="chk"><input type="checkbox" data-path="performance.good"/> <span>جيد</span></div>
                <div style="margin-top:6px" class="line"><span>أخرى</span> <input class="r-input" data-path="performance.otherText" style="max-width:200px"/></div>
              </div>
            </div>

            <div class="section-access">
              <h4>تطبيق إجراءات الدخول</h4>
              <div class="chk"><input type="checkbox" data-path="access.checkWorkCard"/> <span>يتم التأكد من بطاقة العمل</span></div>
              <div class="chk"><input type="checkbox" data-path="access.registerVisitors"/> <span>يتم تسجيل الزوار بالسجل المخصص</span></div>
              <div class="chk"><input type="checkbox" data-path="access.registerVehicle"/> <span>تسجيل بيانات المركبة في حال السماح لها بالدخول</span></div>
              <div class="chk"><input type="checkbox" data-path="access.checkPersonalDevices"/> <span>التأكد من الأجهزة الشخصية (لاب توب، كاميرات، أيباد)</span></div>
            </div>

            <div class="ship-table">
              <div class="cap">تفتيش الشاحنات عند بوابة الدخول الرئيسية:</div>
              <table>
                <thead>
                  <tr>
                    <th style="width:18%">نوع الحمولة</th>
                    <th style="width:22%">الشركة الموردة</th>
                    <th style="width:15%">وقت الدخول</th>
                    <th style="width:20%">هل توجد أوراق رسمية</th>
                    <th>ملاحظات</th>
                  </tr>
                </thead>
                <tbody>
                  ${[0,1,2].map(i=>`
                    <tr>
                      <td><input class="r-input" data-path="shipmentsRows.${i}.cargo"/></td>
                      <td><input class="r-input" data-path="shipmentsRows.${i}.supplier"/></td>
                      <td><input class="r-input" data-path="shipmentsRows.${i}.time"/></td>
                      <td>
                        <select class="r-input" data-path="shipmentsRows.${i}.docs">
                          <option value=""></option>
                          <option value="نعم">نعم</option>
                          <option value="لا">لا</option>
                        </select>
                      </td>
                      <td><input class="r-input" data-path="shipmentsRows.${i}.notes"/></td>
                    </tr>
                  `).join("")}
                </tbody>
              </table>
            </div>

            <div class="assets">
              <table>
                <thead>
                  <tr>
                    <th style="width:26%">العهدة</th>
                    <th style="width:26%">حالة العهدة</th>
                    <th>الملاحظات</th>
                  </tr>
                </thead>
                <tbody>
                  ${renderAssetRow("سيارة دورية","assets.items.patrolCar")}
                  ${renderAssetRow("جهاز حاسب الى الكاميرا","assets.items.cameraPC")}
                  ${renderAssetRow("ريموت البوابة","assets.items.gateRemote")}
                  ${renderAssetRow("مفاتيح المكتب","assets.items.officeKeys")}
                  ${renderAssetRow("أجهزة البراق مع الشاحن","assets.items.barriers")}
                  <tr>
                    <td style="vertical-align:top">
                      <div class="items">أخرى: <input class="r-input" data-path="assets.items.other.text" style="max-width:220px"/></div>
                    </td>
                    <td>
                      ${assetStateSelector("assets.items.other.state")}
                    </td>
                    <td><input class="r-input" data-path="assets.items.other.notes"/></td>
                  </tr>
                  <tr>
                    <td colspan="3">
                      <div style="font-weight:800;color:#555;margin-bottom:6px">ملاحظات عامة:</div>
                      <textarea class="r-textarea" data-path="assets.generalNotes"></textarea>
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>

            <div class="note">في حال وجود أي تدخل من جهات أمنية أو وقوع حدث يهدد سلامة الأرواح والممتلكات — يرفع محضر واقعه بصورة عاجلة.</div>

            <div class="footer">
              <div class="sig">
                <div>مشرف الوردية: <span class="dots-line"></span></div>
                <input class="r-input" data-path="footer.shiftSupervisor" placeholder="" disabled/>
                <div>التوقيع (اسم العائلة): <span class="dots-line"></span></div>
                <input class="r-input" data-path="footer.shiftSupervisorSign" placeholder="" disabled/>
                <div style="margin-top:6px;font-weight:800">التوقيع:</div>
                <img class="sig-img" data-path="footer.shiftSupervisorSigImg" alt="Shift Supervisor Signature" />
                

              <div class="sig">
                <div>المشرف العام: <span class="dots-line"></span></div>
                <input class="r-input" data-path="footer.generalSupervisor" disabled/>
                <div>التوقيع (اسم العائلة): <span class="dots-line"></span></div>
                <input class="r-input" data-path="footer.generalSupervisorSign" placeholder="" disabled placeholder=""/>
                <div style="margin-top:6px;font-weight:800">التوقيع:</div>
                <img class="sig-img" data-path="footer.generalSupervisorSigImg" alt="General Supervisor Signature" />
              </div>

              <div class="sig">
                <div>مدير الأمن: <span class="dots-line"></span></div>
                <input class="r-input" data-path="footer.securityManager" disabled/>
                <div>التوقيع (اسم العائلة): <span class="dots-line"></span></div>
                <input class="r-input" data-path="footer.securityManagerSign" placeholder="" disabled placeholder=""/>
                <div style="margin-top:6px;font-weight:800">التوقيع:</div>
                <img class="sig-img" data-path="footer.securityManagerSigImg" alt="Security Manager Signature" />
              </div>
            </div>

            <div class="bottom-strip">
              <div>@ Saudi_PHA</div>
              <div class="diamonds">
                <div class="diamond"></div><div class="diamond"></div><div class="diamond"></div><div class="diamond"></div><div class="diamond"></div>
              </div>
            </div>

            <div style="margin-top:8px;color:#333;font-size:11px;text-align:left" id="printStamp"></div>
          </div>
        </div>
      </div>
    `;
  }

  function renderAssetRow(label, basePath){
    return `
      <tr>
        <td class="items">• ${label}</td>
        <td>${assetStateSelector(`${basePath}.state`)}</td>
        <td><input class="r-input" data-path="${basePath}.notes"/></td>
      </tr>
    `;
  }
  function assetStateSelector(path){
    return `
      <div style="display:flex;gap:10px;align-items:center;justify-content:center;flex-wrap:wrap">
        <label class="chk"><input type="radio" name="${path}" value="سليم" data-path="${path}"/> <span>سليم</span></label>
        <label class="chk"><input type="radio" name="${path}" value="غير سليم" data-path="${path}"/> <span>غير سليم</span></label>
        <label class="chk"><input type="radio" name="${path}" value="لا يوجد" data-path="${path}"/> <span>لا يوجد</span></label>
      </div>
    `;
  }

  // ---------- Binding editor ----------
  function bindEditor(report, opts){
    const allowEdit = !!opts.allowEdit;

    // header day/date
    const d = new Date(report.dateISO+"T00:00:00");
    const days = ["الأحد","الإثنين","الثلاثاء","الأربعاء","الخميس","الجمعة","السبت"];
    const hdrDay = document.getElementById("hdr_day");
    const hdrDate = document.getElementById("hdr_date");
    if(hdrDay) hdrDay.textContent = days[d.getDay()];
    if(hdrDate) hdrDate.textContent = report.dateISO;

    // stamp
    const stamp = document.getElementById("printStamp");
    if(stamp){
      stamp.textContent = APP.db.settings.printFooterStamp ? `تاريخ ووقت الطباعة: ${new Date().toLocaleString()}` : "";
    }

    // shift radios
    document.querySelectorAll('input[name="shiftPick"]').forEach(r=>{
      r.disabled = !allowEdit;
      r.onchange = ()=>{
        if(!allowEdit) return;
        report.shift = r.value;
      };
    });

    // fill fields
    fillByPath(report.fields);

    // disable inputs if not editable
    if(!allowEdit){
      document.querySelectorAll("#reportPage input, #reportPage textarea, #reportPage select").forEach(el=>{
        if(el.name==="shiftPick") return;
        el.disabled = true;
      });
    }else{
      document.querySelectorAll("#reportPage input, #reportPage textarea, #reportPage select").forEach(el=>{
        if(el.dataset.path) el.disabled = false;
      });
    }
  }

  function fillByPath(fields){
    // fill all nodes with data-path
    document.querySelectorAll("[data-path]").forEach(el=>{
      const path = el.dataset.path;
      const val = get(fields, path);
      if(el.tagName==="IMG"){
        if(val){ el.src = val; el.style.display="block"; }
        else{ el.removeAttribute("src"); el.style.display="none"; }
        return;
      }
      if(el.type==="checkbox"){
        el.checked = !!val;
      }else if(el.type==="radio"){
        if(el.value === val) el.checked = true;
      }else{
        if(val==null) return;
        el.value = val;
      }
    });
  }

  function collectEditorFields(){
    // Start from current report's stored fields as base, then overwrite paths
    const rid = APP.currentReportId;
    const r = APP.db.reports.find(x=>x.id===rid) || {fields: defaultFields()};
    const base = deepClone(r.fields || defaultFields());

    document.querySelectorAll("[data-path]").forEach(el=>{
      const path = el.dataset.path;
      if(!path) return;
      if(el.tagName==="IMG"){
        set(base, path, el.getAttribute("src") || "");
        return;
      }
if(el.type==="checkbox"){
        set(base, path, !!el.checked);
      }else if(el.type==="radio"){
        if(el.checked) set(base, path, el.value);
      }else{
        set(base, path, el.value);
      }
    });

    return base;
  }

  function deepClone(x){ return JSON.parse(JSON.stringify(x)); }

  // get/set by dot path (supports arrays)
  function get(obj, path){
    const parts = path.split(".");
    let cur = obj;
    for(const p of parts){
      if(cur==null) return undefined;
      if(/^\d+$/.test(p)) cur = cur[Number(p)];
      else cur = cur[p];
    }
    return cur;
  }
  function set(obj, path, value){
    const parts = path.split(".");
    let cur = obj;
    for(let i=0;i<parts.length;i++){
      const p = parts[i];
      const last = i===parts.length-1;
      const next = parts[i+1];
      const isIndex = /^\d+$/.test(p);
      if(last){
        if(isIndex) cur[Number(p)] = value;
        else cur[p] = value;
        return;
      }
      const key = isIndex ? Number(p) : p;
      if(cur[key]==null){
        cur[key] = /^\d+$/.test(next) ? [] : {};
      }
      cur = cur[key];
    }
  }

  // ---------- Helpers ----------
  function setView(html){
    const view = document.getElementById("view");
    view.innerHTML = html;
    // hide print current button (not used)
  }

  function escapeHtml(s){
    return String(s??"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/\"/g,"&quot;");
  }
  
function lastNameOf(full){
  if(!full) return "";
  const parts = String(full).trim().split(/\s+/).filter(Boolean);
  return parts.length ? parts[parts.length-1] : "";
}

function escapeAttr(s){
    return escapeHtml(s).replace(/'/g,"&#39;");
  }

  // ---------- Public API ----------
  window.PHA_APP = {
    openReport: (rid)=>{ showReportDetails(rid); },
    deleteUser: (uid)=>{ 
      if(!confirm("حذف المستخدم؟")) return;
      APP.db.users = APP.db.users.filter(u=>u.id!==uid);
      saveDB(); showUsers();
    },
    extendDeadlinePrompt: (rid)=>{
      const r = APP.db.reports.find(x=>x.id===rid);
      if(!r || r.status!=="Returned") return;
      const minutes = prompt("أدخل عدد الدقائق لتمديد المهلة (مثال 60):", "60");
      const m = Number(minutes);
      if(!Number.isFinite(m) || m<=0) return;
      r.returned.dueAt = (r.returned.dueAt || Date.now()) + m*60*1000;
      r.returned.escalated = false;
      saveDB();
      pushNotif(r.createdBy, "تم تمديد مهلة تعديل التقرير", `تم تمديد مهلة التقرير (${r.refNumber}) لمدة ${m} دقيقة.`, r.id);
      alert("تم التمديد.");
      showReportDetails(rid);
    },
    exportSearch: (from,to,shift,status,q)=>{
      const res = APP.db.reports.filter(r=>{
        if(from && r.dateISO < from) return false;
        if(to && r.dateISO > to) return false;
        if(shift && r.shift !== shift) return false;
        if(status && r.status !== status) return false;
        if(q){
          const blob = `${r.refNumber} ${r.supervisorName} ${r.status} ${(r.fields?.attendanceNotes||"")} ${(r.fields?.siteNotes||"")}`.toLowerCase();
          if(!blob.includes(q.toLowerCase())) return false;
        }
        if(APP.me.role==="supervisor"){
          if(r.createdBy !== APP.me.id && r.status!=="Approved") return false;
        }
        return true;
      }).sort((a,b)=>b.createdAt-a.createdAt);

      const rows = [
        ["المرجع","التاريخ","الوردية","الحالة","مشرف الوردية","وقت الإنشاء","وقت الاعتماد"],
        ...res.map(r=>[
          r.refNumber,
          r.dateISO,
          r.shift,
          r.status,
          r.supervisorName,
          new Date(r.createdAt).toLocaleString(),
          r.approved?.at ? new Date(r.approved.at).toLocaleString() : ""
        ])
      ];
      exportExcelXML("Search", [{name:"Reports", rows}], `Reports_${from||""}_${to||""}.xls`);
      exportCSV(rows, `Reports_${from||""}_${to||""}.csv`);
    }
  };

  // ---------- Bootstrapping ----------
  function initLoginPage(){
    APP.db = loadDB();
    const btn = document.getElementById("btnLogin");
    if(!btn) return;
    const msg = document.getElementById("loginMsg");

    document.getElementById("btnReset").onclick = ()=>{
      if(!confirm("سيتم إعادة ضبط بيانات الديمو (سيحذف البيانات الحالية).")) return;
      localStorage.removeItem(DB_KEY);
      localStorage.removeItem(SESSION_KEY);
      APP.db = loadDB();
      msg.textContent = "تم إعادة الضبط.";
    };

    btn.onclick = ()=>{
      const username = (document.getElementById("username").value||"").trim();
      const password = (document.getElementById("password").value||"").trim();
      const u = findUserByUsername(username);
      if(!u || u.password !== password){
        msg.textContent = "بيانات الدخول غير صحيحة.";
        return;
      }
      saveSession(u);
      window.location.href = "app.html";
    };

    // auto redirect if session exists
    const sess = loadSession();
    if(sess && findUserById(sess.userId)){
      window.location.href = "app.html";
    }
  }

  function initAppPage(){
    APP.db = loadDB();
    const sess = loadSession();
    if(!sess){
      window.location.href = "index.html";
      return;
    }
    const me = findUserById(sess.userId);
    if(!me){
      clearSession();
      window.location.href = "index.html";
      return;
    }
    APP.me = me;

    const btnLogout = document.getElementById("btnLogout");
    if(btnLogout) btnLogout.onclick = ()=>{
      clearSession();
      window.location.href = "index.html";
    };

    // initial deadline check
    checkDeadlines();

    render();
  }

  // decide which page
  document.addEventListener("DOMContentLoaded", ()=>{
    if(document.getElementById("btnLogin")) initLoginPage();
    if(document.getElementById("nav")) initAppPage();
  });



function applyFixedNames(r){
  r.fields = r.fields || {};
  r.fields.footer = r.fields.footer || {};
  // shift supervisor auto
  if(APP.me && APP.me.role==="supervisor"){
    r.fields.footer.shiftSupervisor = APP.me.name || r.fields.footer.shiftSupervisor || "";
    r.fields.footer.shiftSupervisorSign = lastNameOf(r.fields.footer.shiftSupervisor);
  }
  // fixed general supervisor
  r.fields.footer.generalSupervisor = "فيصل عبدالعزيز العمار";
  r.fields.footer.generalSupervisorSign = lastNameOf("فيصل عبدالعزيز العمار");
  // fixed security manager
  r.fields.footer.securityManager = "م.مازن حامد الحربي";
  r.fields.footer.securityManagerSign = lastNameOf("م.مازن حامد الحربي");
}

})();



/* === Return Countdown + Rejected Stamp + Signature Pad === */
function setupReturnCountdown(r){
  const box = document.getElementById("returnCountdownBox");
  if(!box) return;
  if(r.status!=="Returned" || !r.returned?.dueAt){
    box.style.display="none";
    return;
  }
  box.style.display="block";
  const total = 60*60*1000; // default hour
  const due = r.returned.dueAt;
  const start = r.returned?.at || (due-total);
  const bar = document.getElementById("returnCountdownBar");
  const txt = document.getElementById("returnCountdownText");
  const tick = ()=>{
    const now = Date.now();
    let rem = Math.max(0, due-now);
    const h = Math.floor(rem/3600000); rem-=h*3600000;
    const m = Math.floor(rem/60000); rem-=m*60000;
    const s = Math.floor(rem/1000);
    if(txt) txt.textContent = `${String(h).padStart(2,"0")}:${String(m).padStart(2,"0")}:${String(s).padStart(2,"0")}`;
    const denom = Math.max(1, (due-start));
    const pct = Math.max(0, Math.min(100, ( (due-now) / denom )*100 ));
    if(bar) bar.style.width = pct+"%";
    if(now>=due){
      if(txt) txt.textContent = "انتهت المهلة";
      if(bar) bar.style.width = "0%";
    }
  };
  tick();
  if(APP._countdownTimer) clearInterval(APP._countdownTimer);
  APP._countdownTimer = setInterval(tick, 1000);
}

function showDecisionStamps(r){
  const a = document.getElementById("approvedStamp");
  const rej = document.getElementById("rejectedStamp");
  if(a){
    if(r.status==="GS_Approved" && r.gsApprovedAt){
      const at = new Date(r.gsApprovedAt).toLocaleString();
      a.style.display="block";
      a.innerHTML = `<div style="font-size:22px;letter-spacing:1px;margin-bottom:4px">APPROVED (GS)</div>تم اعتماد التقرير من المشرف العام<br>تاريخ الاعتماد: ${escapeHtml(at)}`;
    }else if(r.status==="Approved" && r.approved?.at){
      const at = new Date(r.approved.at).toLocaleString();
      a.style.display="block";
      a.innerHTML = `<div style="font-size:22px;letter-spacing:1px;margin-bottom:4px">APPROVED</div>Approved by-_ SecurityDepartment_PHA<br>تاريخ الاعتماد: ${escapeHtml(at)}`;
    }else{ a.style.display="none"; a.innerHTML=""; }
  }
  if(rej){
    if(r.status==="Rejected" && r.rejected?.reason){
      const at = r.rejected?.at ? new Date(r.rejected.at).toLocaleString() : "";
      rej.style.display="block";
      rej.innerHTML = `REJECTED ✖<br>${escapeHtml(r.rejected.reason)}<br><span style="font-size:12px">${escapeHtml(at)}</span>`;
    }else{ rej.style.display="none"; rej.innerHTML=""; }
  }
}



function initGeneralSupervisorSigPad(){
  const c = document.getElementById("genSigCanvas");
  if(!c) return;
  const ctx = c.getContext("2d");
  ctx.lineWidth = 2;
  ctx.lineCap = "round";
  let drawing=false, last=null;

  const getPos = (e)=>{
    const r = c.getBoundingClientRect();
    const x = (e.touches? e.touches[0].clientX : e.clientX) - r.left;
    const y = (e.touches? e.touches[0].clientY : e.clientY) - r.top;
    return {x,y};
  };

  const down = (e)=>{ drawing=true; last=getPos(e); e.preventDefault(); };
  const move = (e)=>{
    if(!drawing) return;
    const p=getPos(e);
    ctx.beginPath();
    ctx.moveTo(last.x,last.y);
    ctx.lineTo(p.x,p.y);
    ctx.stroke();
    last=p;
    e.preventDefault();
  };
  const up = (e)=>{ drawing=false; last=null; e.preventDefault(); };

  c.addEventListener("mousedown", down);
  c.addEventListener("mousemove", move);
  window.addEventListener("mouseup", up);
  c.addEventListener("touchstart", down, {passive:false});
  c.addEventListener("touchmove", move, {passive:false});
  window.addEventListener("touchend", up, {passive:false});

  const existing = APP.db.settings?.generalSupervisorSigImg;
  if(existing){
    const img = new Image();
    img.onload=()=>{ ctx.clearRect(0,0,c.width,c.height); ctx.drawImage(img,0,0); };
    img.src = existing;
  }

  const clearBtn = document.getElementById("genSigClear");
  if(clearBtn) clearBtn.onclick = ()=>{ ctx.clearRect(0,0,c.width,c.height); };

  const saveBtn = document.getElementById("genSigSave");
  if(saveBtn) saveBtn.onclick = ()=>{
    const data = c.toDataURL("image/png");
    APP.db.settings = APP.db.settings || {};
    APP.db.settings.generalSupervisorSigImg = data;
    saveDB();
    toast("تم حفظ توقيع المشرف العام.");
  };
}

function initSupervisorSigPad(r, opts={persist:true}){
  const c = document.getElementById("supSigCanvas");
  if(!c) return;
  const ctx = c.getContext("2d");
  ctx.lineWidth = 2;
  ctx.lineCap = "round";
  let drawing=false, last=null;

  const getPos = (e)=>{
    const rect = c.getBoundingClientRect();
    const x = (e.touches? e.touches[0].clientX : e.clientX) - rect.left;
    const y = (e.touches? e.touches[0].clientY : e.clientY) - rect.top;
    return {x,y};
  };

  const down = (e)=>{ drawing=true; last=getPos(e); e.preventDefault(); };
  const move = (e)=>{
    if(!drawing) return;
    const p=getPos(e);
    ctx.beginPath();
    ctx.moveTo(last.x,last.y);
    ctx.lineTo(p.x,p.y);
    ctx.stroke();
    last=p;
    e.preventDefault();
  };
  const up = (e)=>{ drawing=false; last=null; e.preventDefault(); };

  c.addEventListener("mousedown", down);
  c.addEventListener("mousemove", move);
  window.addEventListener("mouseup", up);
  c.addEventListener("touchstart", down, {passive:false});
  c.addEventListener("touchmove", move, {passive:false});
  window.addEventListener("touchend", up, {passive:false});

  // preload existing signature
  const existing = r?.fields?.footer?.shiftSupervisorSigImg;
  if(existing){
    const img = new Image();
    img.onload=()=>{ ctx.clearRect(0,0,c.width,c.height); ctx.drawImage(img,0,0); };
    img.src = existing;
  }

  const clearBtn = document.getElementById("supSigClear");
  if(clearBtn) clearBtn.onclick = ()=>{ ctx.clearRect(0,0,c.width,c.height); };

  const saveBtn = document.getElementById("supSigSave");
  if(saveBtn) saveBtn.onclick = ()=>{
    const data = c.toDataURL("image/png");
    r.fields = r.fields || {};
    r.fields.footer = r.fields.footer || {};
    r.fields.footer.shiftSupervisorSigImg = data;
    if(opts.persist){
      // persist only if report already saved in DB
      const saved = APP.db.reports.find(x=>x.id===r.id);
      if(saved){ saved.fields = r.fields; saveDB(); }
    }
    // reflect in UI
    try{ fillByPath(r.fields); }catch(e){}
    const imgEl = document.querySelector('img[data-path="footer.shiftSupervisorSigImg"]');
    if(imgEl){ imgEl.src = data; imgEl.style.display="block"; }
    toast("تم حفظ توقيع مشرف الوردية.");
  };
}

function initSignaturePad(){
  if(!c) return;
  const ctx = c.getContext("2d");
  ctx.lineWidth = 2;
  ctx.lineCap = "round";
  let drawing=false, last=null;

  const getPos = (e)=>{
    const r = c.getBoundingClientRect();
    const x = (e.touches? e.touches[0].clientX : e.clientX) - r.left;
    const y = (e.touches? e.touches[0].clientY : e.clientY) - r.top;
    return {x,y};
  };

  const down = (e)=>{ drawing=true; last=getPos(e); e.preventDefault(); };
  const move = (e)=>{
    if(!drawing) return;
    const p=getPos(e);
    ctx.beginPath();
    ctx.moveTo(last.x,last.y);
    ctx.lineTo(p.x,p.y);
    ctx.stroke();
    last=p;
    e.preventDefault();
  };
  const up = (e)=>{ drawing=false; last=null; e.preventDefault(); };

  c.addEventListener("mousedown", down);
  c.addEventListener("mousemove", move);
  window.addEventListener("mouseup", up);
  c.addEventListener("touchstart", down, {passive:false});
  c.addEventListener("touchmove", move, {passive:false});
  window.addEventListener("touchend", up, {passive:false});

  // load saved signature
  const me = APP.me;
  if(me && me.signatureData){
    const img = new Image();
    img.onload=()=>{ ctx.clearRect(0,0,c.width,c.height); ctx.drawImage(img,0,0); };
    img.src = me.signatureData;
  }

  if(clearBtn) clearBtn.onclick = ()=>{
    ctx.clearRect(0,0,c.width,c.height);
  };

  if(saveBtn) saveBtn.onclick = ()=>{
    const data = c.toDataURL("image/png");
    APP.me.signatureData = data;
    // persist to db user record
    const u = APP.db.users.find(x=>x.id===APP.me.id);
    if(u) u.signatureData = data;
    saveDB();
    toast("تم حفظ التوقيع.");
  };
}


function showFatalError(err){
  console.error(err);
  let box = document.getElementById("fatalErrorBox");
  if(!box){
    box = document.createElement("div");
    box.id = "fatalErrorBox";
    box.style.position="fixed";
    box.style.inset="12px";
    box.style.zIndex="99999";
    box.style.background="rgba(0,0,0,.65)";
    box.style.display="flex";
    box.style.alignItems="center";
    box.style.justifyContent="center";
    box.innerHTML = `
      <div style="background:#fff;max-width:780px;width:100%;border-radius:16px;padding:16px;box-shadow:0 10px 30px rgba(0,0,0,.25);direction:rtl">
        <div style="font-weight:900;font-size:18px;margin-bottom:8px">حدث خطأ يمنع الحفظ/الإرسال</div>
        <div style="color:#444;line-height:1.7;margin-bottom:10px">انسخ الرسالة أدناه وأرسلها لي.</div>
        <textarea id="fatalErrorTxt" style="width:100%;height:220px;font-family:ui-monospace,Consolas,monospace;border:1px solid #ddd;border-radius:12px;padding:10px"></textarea>
        <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:10px">
          <button id="fatalCopy" class="primary" style="padding:10px 14px">نسخ</button>
          <button id="fatalClose" style="padding:10px 14px">إغلاق</button>
        </div>
      </div>
    `;
    document.body.appendChild(box);
    box.querySelector("#fatalClose").onclick=()=>box.remove();
    box.querySelector("#fatalCopy").onclick=()=>{
      const t = box.querySelector("#fatalErrorTxt");
      t.select(); document.execCommand("copy");
      toast("تم النسخ.");
    };
  }
  const t = box.querySelector("#fatalErrorTxt");
  t.value = (err && err.stack) ? err.stack : String(err);
}
window.addEventListener("error", (e)=>{ showFatalError(e.error || e.message || e); });
window.addEventListener("unhandledrejection", (e)=>{ showFatalError(e.reason || e); });




function isGeneralSupervisor(u){ return u && (u.role==="general" || u.role==="general_supervisor"); }
function isSecurityManager(u){ return u && (u.role==="manager" || u.role==="security_manager"); }

function makeTransparentSignature(dataUrl){
  return new Promise((resolve)=>{
    try{
      const img = new Image();
      img.onload = ()=>{
        const c = document.createElement("canvas");
        c.width = img.width; c.height = img.height;
        const ctx = c.getContext("2d");
        ctx.drawImage(img,0,0);
        const d = ctx.getImageData(0,0,c.width,c.height);
        const p = d.data;
        for(let i=0;i<p.length;i+=4){
          const r=p[i], g=p[i+1], b=p[i+2];
          if(r>240 && g>240 && b>240) p[i+3]=0;
        }
        ctx.putImageData(d,0,0);
        resolve(c.toDataURL("image/png"));
      };
      img.onerror=()=>resolve(dataUrl);
      img.src=dataUrl;
    }catch(e){ resolve(dataUrl); }
  });
}
async function loadImageFileAsPng(file){
  const dataUrl = await new Promise((resolve,reject)=>{
    const fr = new FileReader();
    fr.onload=()=>resolve(fr.result);
    fr.onerror=reject;
    fr.readAsDataURL(file);
  });
  return await makeTransparentSignature(dataUrl);
}
function notify(title, body){
  try{
    if(!("Notification" in window)) return;
    if(Notification.permission === "granted"){
      new Notification(title, { body: body, lang: "ar" });
    }else if(Notification.permission !== "denied"){
      Notification.requestPermission().then(p=>{
        if(p==="granted"){
          new Notification(title, { body: body, lang: "ar" });
        }
      });
    }
  }catch(e){}
}
function toast(msg){
  let t=document.getElementById("toast");
  if(!t){
    t=document.createElement("div");
    t.id="toast";
    t.className="toast";
    document.body.appendChild(t);
  }
  t.textContent=msg;
  t.classList.add("show");
  setTimeout(()=>t.classList.remove("show"), 2400);
}

/* === Notifications + Approved Stamp + Print Fix === */
function notifyNewReport(msg){
  try{
    let audio=document.getElementById("notifySound");
    if(audio){ audio.play().catch(()=>{}); }
    toast(msg);
  }catch(e){}
}

// override print
function safePrintCurrent(){
  const area=document.getElementById("reportArea")||document.body;
  const w=window.open("","_blank");
  w.document.write("<html dir='rtl'><head><meta charset='utf-8'><link rel='stylesheet' href='styles.css'></head><body>"+area.innerHTML+"</body></html>");
  w.document.close();
  setTimeout(()=>{w.print();},500);
}

// approved stamp inject
function injectApprovedStamp(date){
  let s=document.getElementById("approvedStamp");
  if(!s){
    s=document.createElement("div");
    s.id="approvedStamp";
    s.className="approved-stamp";
    document.body.appendChild(s);
  }
  s.innerHTML="Approved by-_ SecurityDepartment_PHA<br>تاريخ الاعتماد: "+date;
  s.style.display="block";
}
