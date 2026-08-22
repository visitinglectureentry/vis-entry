/*************************************************************
 * Visiting Lecturers — Lecture Conduction Register
 * BACKEND (Google Apps Script)  ->  file name: Code.gs
 * Database = the Google Sheet this script is bound to.
 * Tabs created automatically: Entries, Lecturers, Masters, Settings
 *************************************************************/

var SHEET = SpreadsheetApp.getActiveSpreadsheet();

/* ---------- Web entry point ---------- */
function doGet() {
  ensureSetup_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Visiting Lecturers — Lecture Register')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- JSON API entry point (for external hosting, e.g. GitHub Pages) ----------
 * The frontend's google.script.run shim POSTs {fn:'<name>', args:[...]} as
 * text/plain (so the browser skips a CORS preflight). We whitelist which
 * server functions may be called this way and dispatch explicitly below —
 * do NOT use eval/dynamic lookup here, that would let a caller invoke ANY
 * function in this project. */
function doPost(e) {
  ensureSetup_();
  var out;
  try {
    var body = JSON.parse(e.postData.contents);
    var result = callFn_(body.fn, body.args || []);
    out = { result: result };
  } catch (err) {
    out = { error: String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function callFn_(name, a) {
  switch (name) {
    case 'login':          return login(a[0]);
    case 'bootData':       return bootData();
    case 'addEntry':       return addEntry(a[0]);
    case 'getEntries':     return getEntries();
    case 'getLetter':      return getLetter(a[0]);
    case 'deleteEntry':    return deleteEntry(a[0]);
    case 'addSubject':     return addSubject(a[0], a[1], a[2], a[3]);
    case 'removeSubject':  return removeSubject(a[0], a[1], a[2], a[3]);
    case 'listLecturers':  return listLecturers();
    case 'upsertLecturer': return upsertLecturer(a[0], a[1], a[2]);
    case 'removeLecturer': return removeLecturer(a[0]);
    case 'setAdminPass':   return setAdminPass(a[0]);
    case 'getSemester':    return getSemester();
    case 'setSemester':    return setSemester(a[0]);
    default: throw new Error('Function not allowed: ' + name);
  }
}

/* ---------- First-run setup ---------- */
function ensureSetup_() {
  if (!SHEET.getSheetByName('Entries')) {
    var s = SHEET.insertSheet('Entries');
    s.appendRow(['id','date','mode','lecturer','subject','class','batch','from','to','type',
                 'extraReason','permissionBy','letterB64','exchWith','exchSlot','exchReason',
                 'remarks','signLec','signHead','enteredBy','enteredOn','dept']);
    s.setFrozenRows(1);
    // keep date/time columns as plain text so they never get auto-converted
    s.getRange('B:B').setNumberFormat('@');   // date
    s.getRange('H:I').setNumberFormat('@');   // from / to times
    s.getRange('O:O').setNumberFormat('@');   // exchSlot
  }
  if (!SHEET.getSheetByName('Lecturers')) {
    var l = SHEET.insertSheet('Lecturers');
    l.appendRow(['name','password','dept']); l.setFrozenRows(1);
    l.getRange('A:C').setNumberFormat('@');
  }
  if (!SHEET.getSheetByName('Masters')) {
    var m = SHEET.insertSheet('Masters');
    m.appendRow(['dept','mode','class','subject']); m.setFrozenRows(1);
    m.getRange('A:D').setNumberFormat('@');
  }
  if (!SHEET.getSheetByName('Settings')) {
    var st = SHEET.insertSheet('Settings');
    st.appendRow(['key','value']);
    st.appendRow(['adminPass','admin']);
    st.appendRow(['semester', SEMESTER_OPTIONS[0]]);
    st.setFrozenRows(1);
  } else {
    // upgrade path: older sheets won't have a semester row yet
    var rows = sheetData_('Settings');
    var has = rows.some(function(r){ return r.key === 'semester'; });
    if (!has) SHEET.getSheetByName('Settings').appendRow(['semester', SEMESTER_OPTIONS[0]]);
  }
}

/* ---------- Academic Semester/Year (admin-controlled, shown on login page) ---------- */
var SEMESTER_OPTIONS = ['Winter-2026','Summer-2027','Winter-2027','Summer-2028',
                         'Winter-2028','Summer-2029','Winter-2029','Summer-2030'];
function getSemester(){
  ensureSetup_();
  var v = getSetting_('semester');
  return v || SEMESTER_OPTIONS[0];
}
function setSemester(sem){
  ensureSetup_();
  sem = String(sem == null ? '' : sem);
  if (SEMESTER_OPTIONS.indexOf(sem) === -1) throw new Error('Invalid semester value');
  var sh = SHEET.getSheetByName('Settings');
  var data = sh.getDataRange().getValues();
  for (var i=1;i<data.length;i++){
    if (data[i][0] === 'semester'){ sh.getRange(i+1,2).setValue(sem); return { ok:true, semester: sem }; }
  }
  sh.appendRow(['semester', sem]);
  return { ok:true, semester: sem };
}

/* ---------- helpers ---------- */
// Read a sheet as array of objects, every value coerced to a clean string.
function sheetData_(name){
  var sh = SHEET.getSheetByName(name);
  if (!sh) return [];
  var v = sh.getDataRange().getDisplayValues();   // getDisplayValues -> always strings
  var head = v.shift();
  if (!head) return [];
  return v.map(function(r){
    var o={};
    head.forEach(function(h,i){ o[h] = (r[i]==null?'':String(r[i])); });
    return o;
  });
}
function getSetting_(key){
  var rows = sheetData_('Settings');
  for (var i=0;i<rows.length;i++) if(rows[i].key===key) return String(rows[i].value);
  return '';
}

/* ---------- AUTH ---------- */
function login(payload){
  ensureSetup_();
  var norm = function(x){ return String(x==null?'':x).trim(); };
  if (payload.role==='admin'){
    return { ok: norm(payload.pass)===norm(getSetting_('adminPass')), role:'admin' };
  } else {
    var lect = sheetData_('Lecturers');
    var inName = norm(payload.name), inPass = norm(payload.pass);
    for (var i=0;i<lect.length;i++){
      if (norm(lect[i].name).toLowerCase()===inName.toLowerCase() && norm(lect[i].password)===inPass){
        return { ok:true, role:'lecturer', name:lect[i].name };
      }
    }
    return { ok:false };
  }
}

/* ---------- LOAD lists for the UI ---------- */
// Returns lecturers grouped by department and a subjects map keyed "dept|mode|class".
function bootData(){
  ensureSetup_();
  var lect = sheetData_('Lecturers');
  var lecturersByDept = { 'Civil':[], 'Computer':[], 'Electronics':[] };
  lect.forEach(function(r){
    var d = r.dept || '';
    if(!lecturersByDept[d]) lecturersByDept[d]=[];
    if(r.name) lecturersByDept[d].push(r.name);
  });
  var subjects = {};  // "dept|mode|class" -> [subjects]
  sheetData_('Masters').forEach(function(r){
    if(!r.subject) return;
    var k = r.dept + '|' + r.mode + '|' + r['class'];
    (subjects[k] = subjects[k] || []).push(r.subject);
  });
  return { lecturersByDept: lecturersByDept, subjects: subjects,
            semester: getSemester(), semesterOptions: SEMESTER_OPTIONS };
}

/* ---------- ENTRIES ---------- */
function addEntry(e){
  ensureSetup_();
  var sh = SHEET.getSheetByName('Entries');
  var id = sh.getLastRow();  // header is row 1 -> first entry id = 1
  // Force date/time fields to be stored as leading-apostrophe text
  sh.appendRow([id, txt_(e.date), e.mode, e.lecturer, e.subject, e.cls, e.batch,
    txt_(e.from), txt_(e.to), e.type, e.extra_reason, e.extra_head, e.letterB64||'',
    e.exch_with, txt_(e.exch_date), e.exch_reason, e.remarks,
    e.sign_lec||'', e.sign_head||'', e.by, new Date().toISOString(), e.dept||'']);
  return { ok:true, id:id };
}
function txt_(v){ return v==null?'':("'" + String(v)); }  // apostrophe keeps it text

function getEntries(){
  return sheetData_('Entries').map(function(r){
    return {
      id:r.id, date:r.date, mode:r.mode, lecturer:r.lecturer, subject:r.subject,
      cls:r['class'], batch:r.batch, from:r.from, to:r.to, type:r.type,
      extra_reason:r.extraReason, extra_head:r.permissionBy, letter:!!r.letterB64,
      exch_with:r.exchWith, exch_date:r.exchSlot, exch_reason:r.exchReason,
      remarks:r.remarks, sign_lec:r.signLec, sign_head:r.signHead,
      by:r.enteredBy, entered:r.enteredOn, dept:r.dept
    };
  });
}

function getLetter(id){
  var sh = SHEET.getSheetByName('Entries');
  var data = sh.getDataRange().getValues();
  for (var i=1;i<data.length;i++) if(String(data[i][0])===String(id)) return data[i][12];
  return '';
}

function deleteEntry(id){
  var sh = SHEET.getSheetByName('Entries');
  var data = sh.getDataRange().getValues();
  for (var i=1;i<data.length;i++){
    if(String(data[i][0])===String(id)){ sh.deleteRow(i+1); return {ok:true}; }
  }
  return {ok:false};
}

/* ---------- MASTERS / SUBJECTS (admin) ---------- */
// Add a subject under a specific dept + mode + class.
function addSubject(dept, mode, cls, subject){
  var sh = SHEET.getSheetByName('Masters');
  var rows = sheetData_('Masters');
  for (var i=0;i<rows.length;i++)
    if(rows[i].dept===dept && rows[i].mode===mode && rows[i]['class']===cls && rows[i].subject===subject)
      return bootData();
  sh.appendRow([dept, mode, cls, subject]);
  return bootData();
}
function removeSubject(dept, mode, cls, subject){
  var sh = SHEET.getSheetByName('Masters');
  var data = sh.getDataRange().getValues();
  for (var i=data.length-1;i>=1;i--){
    if(data[i][0]===dept && data[i][1]===mode && data[i][2]===cls && data[i][3]===subject){ sh.deleteRow(i+1); }
  }
  return bootData();
}

/* ---------- LECTURERS + per-lecturer password + dept (admin) ---------- */
function listLecturers(){ return sheetData_('Lecturers'); }
function upsertLecturer(name, password, dept){
  var sh = SHEET.getSheetByName('Lecturers');
  var data = sh.getDataRange().getValues();
  for (var i=1;i<data.length;i++){
    if(String(data[i][0])===name){
      sh.getRange(i+1,2).setValue("'"+password);
      sh.getRange(i+1,3).setValue("'"+(dept||''));
      return listLecturers();
    }
  }
  sh.appendRow(["'"+name, "'"+password, "'"+(dept||'')]);
  return listLecturers();
}
function removeLecturer(name){
  var sh = SHEET.getSheetByName('Lecturers');
  var data = sh.getDataRange().getValues();
  for (var i=data.length-1;i>=1;i--) if(String(data[i][0])===name) sh.deleteRow(i+1);
  return listLecturers();
}

/* ---------- Admin password ---------- */
function setAdminPass(p){
  var sh = SHEET.getSheetByName('Settings');
  var data = sh.getDataRange().getValues();
  for (var i=1;i<data.length;i++) if(data[i][0]==='adminPass'){ sh.getRange(i+1,2).setValue("'"+p); return {ok:true}; }
  sh.appendRow(['adminPass',"'"+p]); return {ok:true};
}
