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
    case 'bootData':       return bootData(a[0]);
    case 'addEntry':       return addEntry(a[0]);                          // a[0].token carries the session
    case 'getEntries':     return getEntries();
    case 'getLetter':      return getLetter(a[0]);
    case 'deleteEntry':    return deleteEntry(a[0], a[1]);
    case 'addSubject':     return addSubject(a[0], a[1], a[2], a[3], a[4], a[5]);
    case 'removeSubject':  return removeSubject(a[0], a[1], a[2], a[3], a[4], a[5]);
    case 'listAssignments':  return listAssignments(a[0]);
    case 'assignSubject':    return assignSubject(a[0], a[1], a[2], a[3], a[4], a[5], a[6]);
    case 'unassignSubject':  return unassignSubject(a[0], a[1], a[2], a[3], a[4], a[5], a[6]);
    case 'listLecturers':  return listLecturers();
    case 'upsertLecturer': return upsertLecturer(a[0], a[1], a[2], a[3]);
    case 'removeLecturer': return removeLecturer(a[0], a[1]);
    case 'setAdminPass':   return setAdminPass(a[0], a[1]);
    case 'getSemester':    return getSemester();
    case 'setSemester':    return setSemester(a[0], a[1]);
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
    m.appendRow(['dept','mode','class','subject','semester']); m.setFrozenRows(1);
    m.getRange('A:E').setNumberFormat('@');
  } else {
    // upgrade path: older sheets won't have the semester column yet
    var msh = SHEET.getSheetByName('Masters');
    var mHead = msh.getRange(1,1,1,msh.getLastColumn()).getValues()[0];
    if (mHead.indexOf('semester') === -1) {
      var newCol = mHead.length + 1;
      msh.getRange(1, newCol).setValue('semester');
      msh.getRange(1, newCol, Math.max(msh.getLastRow(),1), 1).setNumberFormat('@');
    }
  }
  if (!SHEET.getSheetByName('Assignments')) {
    var asn = SHEET.insertSheet('Assignments');
    asn.appendRow(['lecturer','dept','mode','class','subject','semester']);
    asn.setFrozenRows(1);
    asn.getRange('A:F').setNumberFormat('@');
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
function setSemester(sem, token){
  requireAdmin_(token);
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

/* ---------- SESSION TOKENS ----------
 * doPost is stateless (it's a plain JSON API, possibly called from a
 * totally different origin like GitHub Pages), so we can't rely on
 * server-side session storage or cookies. Instead, login() hands back a
 * signed token (claims + HMAC-SHA256 signature, keyed off a secret that
 * never leaves the server). Every write call must present that token.
 * Because the signature is server-generated, nothing the client sends —
 * a different name, a different role, a tampered expiry — can be made to
 * verify unless it was actually issued by login(). This is what lets
 * addEntry() trust "who is submitting this" without trusting the payload. */
var SESSION_TTL_MS = 12 * 60 * 60 * 1000; // 12 hours

function sessionSecret_(){
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('SESSION_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('SESSION_SECRET', s); }
  return s;
}
function b64url_(bytes){ return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/,''); }
function sign_(str){ return b64url_(Utilities.computeHmacSha256Signature(str, sessionSecret_())); }

// Build a signed token carrying `claims` (e.g. {role, name, dept}).
function issueToken_(claims){
  var payload = {};
  for (var k in claims) payload[k] = claims[k];
  payload.iat = Date.now();
  payload.exp = Date.now() + SESSION_TTL_MS;
  var payloadB64 = b64url_(Utilities.newBlob(JSON.stringify(payload)).getBytes());
  return payloadB64 + '.' + sign_(payloadB64);
}

// Verify a token's signature + expiry and return its claims. Throws on
// anything forged, malformed, or expired — never trust a token that
// doesn't pass this.
function verifyToken_(token){
  var parts = String(token || '').split('.');
  if (parts.length !== 2 || !parts[0] || !parts[1]) throw new Error('Please log in again.');
  var payloadB64 = parts[0], sig = parts[1];
  if (sign_(payloadB64) !== sig) throw new Error('Please log in again.');
  var claims;
  try { claims = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(payloadB64)).getDataAsString()); }
  catch (err) { throw new Error('Please log in again.'); }
  if (!claims.exp || Date.now() > claims.exp) throw new Error('Session expired — please log in again.');
  return claims;
}
function requireAdmin_(token){
  var claims = verifyToken_(token);
  if (claims.role !== 'admin') throw new Error('Admin login required.');
  return claims;
}

/* ---------- AUTH ---------- */
function login(payload){
  ensureSetup_();
  var norm = function(x){ return String(x==null?'':x).trim(); };
  if (payload.role==='admin'){
    if (norm(payload.pass)!==norm(getSetting_('adminPass'))) return { ok:false };
    return { ok:true, role:'admin', token: issueToken_({ role:'admin' }) };
  } else {
    var lect = sheetData_('Lecturers');
    var inName = norm(payload.name), inPass = norm(payload.pass);
    for (var i=0;i<lect.length;i++){
      if (norm(lect[i].name).toLowerCase()===inName.toLowerCase() && norm(lect[i].password)===inPass){
        var dept = lect[i].dept || '';
        // The lecturer's name/dept are baked into the signed token here,
        // at the one point we actually verified credentials. Every later
        // call re-derives identity from this token, never from the form.
        return { ok:true, role:'lecturer', name:lect[i].name, dept:dept,
                 token: issueToken_({ role:'lecturer', name:lect[i].name, dept:dept }) };
      }
    }
    return { ok:false };
  }
}

/* ---------- LOAD lists for the UI ---------- */
// Returns lecturers grouped by department and a subjects map keyed "dept|mode|class".
function bootData(token){
  ensureSetup_();
  var lect = sheetData_('Lecturers');
  var lecturersByDept = { 'Civil':[], 'Computer':[], 'Electronics':[] };
  lect.forEach(function(r){
    var d = r.dept || '';
    if(!lecturersByDept[d]) lecturersByDept[d]=[];
    if(r.name) lecturersByDept[d].push(r.name);
  });
  var currentSemester = getSemester();

  // "dept|mode|class|semester" -> [subjects]. This is the full catalog of
  // subjects the admin has defined in Master Lists, across every semester.
  // It's used by the admin's Subjects/Assignment screens to know what
  // exists to pick from -- it is NOT what drives a lecturer's own subject
  // dropdown (see mySubjects below).
  var subjects = {};
  sheetData_('Masters').forEach(function(r){
    if(!r.subject) return;
    var sem = (r.semester||'').trim();
    var k = r.dept + '|' + r.mode + '|' + r['class'] + '|' + sem;
    (subjects[k] = subjects[k] || []).push(r.subject);
  });

  // "dept|mode|class" -> [subjects] that THIS lecturer has actually been
  // assigned by the admin, for the currently active semester only. Which
  // lecturer "this" is comes solely from the verified session token, never
  // from anything the client claims -- so a lecturer can only ever see the
  // subjects an admin explicitly gave them, not the whole catalog above.
  var mySubjects = {};
  var claims = null;
  try { claims = token ? verifyToken_(token) : null; } catch (e) { claims = null; }
  if (claims && claims.role === 'lecturer') {
    sheetData_('Assignments').forEach(function(r){
      if (!r.subject) return;
      if (r.lecturer !== claims.name) return;
      if ((r.semester||'').trim() !== currentSemester) return;
      var k2 = r.dept + '|' + r.mode + '|' + r['class'];
      (mySubjects[k2] = mySubjects[k2] || []).push(r.subject);
    });
  }

  return { lecturersByDept: lecturersByDept, subjects: subjects, mySubjects: mySubjects,
            semester: currentSemester, semesterOptions: SEMESTER_OPTIONS };
}

/* ---------- ENTRIES ---------- */
function addEntry(e){
  ensureSetup_();
  var claims = verifyToken_(e.token);   // throws if not logged in / forged / expired

  var lecturer, dept, by;
  if (claims.role === 'lecturer') {
    // Identity comes ONLY from the signed token created at login, never
    // from the submitted form. A lecturer can edit the DOM, disable the
    // dropdown, or hand-craft the network request all they like — the
    // name recorded here is always the one they actually logged in as.
    lecturer = claims.name;
    dept = claims.dept;
    by = claims.name;
  } else if (claims.role === 'admin') {
    // Admin is the one role allowed to log an entry on a lecturer's
    // behalf, so here (and only here) the submitted lecturer/dept are
    // trusted — the caller already proved admin identity via the token.
    lecturer = String(e.lecturer || '').trim();
    dept = String(e.dept || '').trim();
    by = 'Admin';
    if (!lecturer) throw new Error('Lecturer is required.');
  } else {
    throw new Error('Not authorized.');
  }

  // The conduction date is always "today", measured on the server. The
  // client's system clock and whatever it sent in the payload are never
  // trusted for this — there is no way to submit an entry backdated or
  // postdated by tampering with the request.
  var tz = SHEET.getSpreadsheetTimeZone();
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  var sh = SHEET.getSheetByName('Entries');
  var id = sh.getLastRow();  // header is row 1 -> first entry id = 1
  // Force date/time fields to be stored as leading-apostrophe text
  sh.appendRow([id, txt_(today), e.mode, lecturer, e.subject, e.cls, e.batch,
    txt_(e.from), txt_(e.to), e.type, e.extra_reason, e.extra_head, e.letterB64||'',
    e.exch_with, txt_(e.exch_date), e.exch_reason, e.remarks,
    e.sign_lec||'', e.sign_head||'', by, new Date().toISOString(), dept]);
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

function deleteEntry(id, token){
  requireAdmin_(token);
  var sh = SHEET.getSheetByName('Entries');
  var data = sh.getDataRange().getValues();
  for (var i=1;i<data.length;i++){
    if(String(data[i][0])===String(id)){ sh.deleteRow(i+1); return {ok:true}; }
  }
  return {ok:false};
}

/* ---------- MASTERS / SUBJECTS (admin) ---------- */
// Add a subject under a specific dept + mode + class + semester. Admin
// picks the semester explicitly, so subjects can be prepped ahead of
// time for a future session without showing up until it goes active.
function addSubject(dept, mode, cls, subject, semester, token){
  requireAdmin_(token);
  semester = String(semester||'').trim();
  if (SEMESTER_OPTIONS.indexOf(semester) === -1) throw new Error('Choose a valid semester.');
  var sh = SHEET.getSheetByName('Masters');
  var rows = sheetData_('Masters');
  for (var i=0;i<rows.length;i++)
    if(rows[i].dept===dept && rows[i].mode===mode && rows[i]['class']===cls && rows[i].subject===subject && (rows[i].semester||'').trim()===semester)
      return bootData(token);
  sh.appendRow([dept, mode, cls, subject, semester]);
  return bootData(token);
}
function removeSubject(dept, mode, cls, subject, semester, token){
  requireAdmin_(token);
  semester = String(semester||'').trim();
  var sh = SHEET.getSheetByName('Masters');
  var data = sh.getDataRange().getValues();
  for (var i=data.length-1;i>=1;i--){
    if(data[i][0]===dept && data[i][1]===mode && data[i][2]===cls && data[i][3]===subject && String(data[i][4]||'').trim()===semester){ sh.deleteRow(i+1); }
  }
  // A subject removed from the catalog can no longer be a valid
  // assignment either -- drop any lecturer assignments that pointed at it.
  var ash = SHEET.getSheetByName('Assignments');
  var adata = ash.getDataRange().getValues();
  for (var j=adata.length-1;j>=1;j--){
    if(adata[j][1]===dept && adata[j][2]===mode && adata[j][3]===cls && adata[j][4]===subject && String(adata[j][5]||'').trim()===semester){ ash.deleteRow(j+1); }
  }
  return bootData(token);
}

/* ---------- LECTURER <-> SUBJECT ASSIGNMENTS (admin) ----------
 * A lecturer only ever sees the subjects assigned to them here (see
 * bootData's mySubjects) -- never the full catalog above. */
function listAssignments(token){
  requireAdmin_(token);
  return sheetData_('Assignments');
}
function assignSubject(lecturer, dept, mode, cls, subject, semester, token){
  requireAdmin_(token);
  semester = String(semester||'').trim();
  if (SEMESTER_OPTIONS.indexOf(semester) === -1) throw new Error('Choose a valid semester.');
  lecturer = String(lecturer||'').trim();
  if (!lecturer) throw new Error('Choose a lecturer.');
  var sh = SHEET.getSheetByName('Assignments');
  var rows = sheetData_('Assignments');
  for (var i=0;i<rows.length;i++)
    if(rows[i].lecturer===lecturer && rows[i].dept===dept && rows[i].mode===mode && rows[i]['class']===cls && rows[i].subject===subject && (rows[i].semester||'').trim()===semester)
      return listAssignments(token);
  sh.appendRow([lecturer, dept, mode, cls, subject, semester]);
  return listAssignments(token);
}
function unassignSubject(lecturer, dept, mode, cls, subject, semester, token){
  requireAdmin_(token);
  semester = String(semester||'').trim();
  var sh = SHEET.getSheetByName('Assignments');
  var data = sh.getDataRange().getValues();
  for (var i=data.length-1;i>=1;i--){
    if(data[i][0]===lecturer && data[i][1]===dept && data[i][2]===mode && data[i][3]===cls && data[i][4]===subject && String(data[i][5]||'').trim()===semester){ sh.deleteRow(i+1); }
  }
  return listAssignments(token);
}

/* ---------- LECTURERS + per-lecturer password + dept (admin) ---------- */
function listLecturers(){ return sheetData_('Lecturers'); }
function upsertLecturer(name, password, dept, token){
  requireAdmin_(token);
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
function removeLecturer(name, token){
  requireAdmin_(token);
  var sh = SHEET.getSheetByName('Lecturers');
  var data = sh.getDataRange().getValues();
  for (var i=data.length-1;i>=1;i--) if(String(data[i][0])===name) sh.deleteRow(i+1);
  // A removed lecturer shouldn't leave behind orphaned assignments.
  var ash = SHEET.getSheetByName('Assignments');
  var adata = ash.getDataRange().getValues();
  for (var j=adata.length-1;j>=1;j--) if(String(adata[j][0])===name) ash.deleteRow(j+1);
  return listLecturers();
}

/* ---------- Admin password ---------- */
function setAdminPass(p, token){
  requireAdmin_(token);
  var sh = SHEET.getSheetByName('Settings');
  var data = sh.getDataRange().getValues();
  for (var i=1;i<data.length;i++) if(data[i][0]==='adminPass'){ sh.getRange(i+1,2).setValue("'"+p); return {ok:true}; }
  sh.appendRow(['adminPass',"'"+p]); return {ok:true};
}
