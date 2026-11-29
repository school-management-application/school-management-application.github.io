/**
 * SCHOOL ADMIN SYSTEM - BACKEND FOUNDATION (Google Apps Script)
 * One spreadsheet per school = isolated data (important for POPIA).
 *
 * SETUP (once per school):
 * 1. Create a new Google Sheet, open Extensions > Apps Script, paste this file.
 * 2. Run setup()  -> creates every module's sheet with headers.
 * 3. Edit the email/password in createAdmin(), run it, then change the password.
 * 4. Deploy > New deployment > Web app > Execute as: Me, Access: Anyone.
 * 5. Front end POSTs JSON as text/plain to the web app URL.
 */

// ---------- 1. SCHEMA: every module, every table ----------
const SCHEMA = {
  Schools: ['id','name','emisNo','district','province','phone','email','address','year','terms'],
  Users: ['id','name','email','role','passHash','salt','active','created'],
  AuditLog: ['id','time','user','action','table','recordId'],

  // Learners & parents
  Learners: ['id','learnerNo','idNo','firstName','surname','gender','dob','grade','classId','homeLanguage','address','status','admitted','previousSchool','medicalNotes','yearsInGrade','yearsInPhase'],
  Parents: ['id','learnerId','name','relationship','phone','email','workPhone','address','isPrimary'],
  Classes: ['id','name','grade','teacherId','year'],
  Subjects: ['id','name','grade','category','isHomeLanguage'],
  ClassSubjects: ['id','classId','subjectId','teacherId'],

  // Attendance
  Attendance: ['id','date','learnerId','classId','status','reason','recordedBy'],
  StaffAttendance: ['id','date','staffId','status','reason','recordedBy'],

  // Assessment / SBA
  Tasks: ['id','classId','subjectId','term','title','date','totalMark','termWeight','inSBA','sbaWeight','formal'],
  Marks: ['id','taskId','learnerId','mark','comment','recordedBy','time'],
  Reports: ['id','learnerId','year','term','subjectId','termMark','level','comment'],
  Promotion: ['id','learnerId','year','code','deviationComment','condoned'],

  // Staff & leave
  Staff: ['id','persalNo','idNo','firstName','surname','post','department','phone','email','startDate','qualification','status'],
  LeaveTypes: ['id','name','daysPerYear','requiresDoc'],
  LeaveBalances: ['id','staffId','typeId','year','entitled','taken'],
  LeaveRequests: ['id','staffId','typeId','from','to','days','reason','status','approvedBy','decisionDate','doc'],

  // Budget & finance
  Budgets: ['id','year','name','total','approvedBy'],
  BudgetLines: ['id','budgetId','category','allocated'],
  Expenses: ['id','budgetLineId','date','description','supplier','amount','invoiceNo','approvedBy'],
  FeeStructures: ['id','year','grade','name','amount','dueDate'],
  Invoices: ['id','learnerId','feeId','date','amount','status'],
  Payments: ['id','invoiceId','learnerId','date','amount','method','reference'],

  // Daily school operations
  Timetable: ['id','classId','day','period','subjectId','teacherId','room'],
  Incidents: ['id','date','learnerId','type','description','action','reportedBy','parentNotified'],
  Assets: ['id','name','category','serialNo','location','purchaseDate','cost','condition'],
  Library: ['id','title','author','isbn','copies','available'],
  LibraryLoans: ['id','bookId','borrowerType','borrowerId','issued','due','returned'],
  Communications: ['id','date','audience','subject','message','sentBy'],
  Calendar: ['id','date','endDate','title','type','notes'],
  Documents: ['id','ownerType','ownerId','name','url','uploaded']
};

// ---------- 2. PERMISSIONS ----------
const MGMT = ['admin','principal','deputy'];
const WRITE = {
  Schools: MGMT, Users: ['admin'], Learners: MGMT.concat(['clerk']), Parents: MGMT.concat(['clerk']),
  Classes: MGMT, Subjects: MGMT, ClassSubjects: MGMT,
  Attendance: MGMT.concat(['teacher','clerk']), StaffAttendance: MGMT.concat(['clerk']),
  Tasks: MGMT.concat(['hod','teacher']), Marks: MGMT.concat(['hod','teacher']),
  Reports: MGMT.concat(['hod']), Promotion: MGMT,
  Staff: MGMT.concat(['clerk']), LeaveTypes: MGMT, LeaveBalances: MGMT, LeaveRequests: MGMT.concat(['hod','teacher','clerk']),
  Budgets: MGMT.concat(['finance']), BudgetLines: MGMT.concat(['finance']), Expenses: MGMT.concat(['finance']),
  FeeStructures: MGMT.concat(['finance']), Invoices: MGMT.concat(['finance']), Payments: MGMT.concat(['finance']),
  Timetable: MGMT, Incidents: MGMT.concat(['teacher','hod']), Assets: MGMT.concat(['clerk']),
  Library: MGMT.concat(['clerk']), LibraryLoans: MGMT.concat(['clerk']),
  Communications: MGMT.concat(['clerk']), Calendar: MGMT, Documents: MGMT.concat(['clerk'])
};
// Tables only these roles may read
const READ_RESTRICTED = {
  Users: ['admin'], AuditLog: ['admin','principal'],
  Budgets: MGMT.concat(['finance']), BudgetLines: MGMT.concat(['finance']), Expenses: MGMT.concat(['finance']),
  FeeStructures: MGMT.concat(['finance']), Invoices: MGMT.concat(['finance']), Payments: MGMT.concat(['finance'])
};

// ---------- 3. SETUP ----------
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SCHEMA).forEach(function (name) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    const h = SCHEMA[name];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const d = ss.getSheetByName('Sheet1');
  if (d && ss.getSheets().length > 1) ss.deleteSheet(d);
}

function createAdmin() {
  // EDIT THESE, run once, then change the password inside the system
  addUser_('School Admin', 'admin@school.co.za', 'ChangeMe-123', 'admin');
}

function addUser_(name, email, pass, role) {
  const salt = Utilities.getUuid();
  appendRow_('Users', {
    id: Utilities.getUuid(), name: name, email: email.toLowerCase(), role: role,
    passHash: hash_(pass, salt), salt: salt, active: true, created: new Date()
  });
}

// ---------- 4. API ----------
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    out = { ok: true, data: route_(q) };
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function route_(q) {
  if (q.action === 'login') return login_(q.email, q.password);
  const user = auth_(q.token);
  const t = q.table;
  if (q.action !== 'me' && !SCHEMA[t]) throw new Error('Unknown table');
  switch (q.action) {
    case 'me': return user;
    case 'list':
      if (READ_RESTRICTED[t] && READ_RESTRICTED[t].indexOf(user.role) < 0) throw new Error('Not allowed');
      return rows_(t).map(function (r) { if (t === 'Users') { delete r.passHash; delete r.salt; } return r; });
    case 'save': return save_(t, q.record, user);
    case 'remove': return remove_(t, q.id, user);
    default: throw new Error('Unknown action');
  }
}

// ---------- 5. AUTH ----------
function login_(email, password) {
  const cache = CacheService.getScriptCache();
  const key = 'fail_' + String(email).toLowerCase();
  if (Number(cache.get(key) || 0) >= 5) throw new Error('Too many attempts. Try again in 15 minutes.');
  const u = rows_('Users').filter(function (r) { return r.email === String(email).toLowerCase() && r.active === true; })[0];
  if (!u || hash_(password, u.salt) !== u.passHash) {
    cache.put(key, String(Number(cache.get(key) || 0) + 1), 900);
    throw new Error('Wrong email or password');
  }
  cache.remove(key);
  const token = Utilities.getUuid();
  const user = { id: u.id, name: u.name, email: u.email, role: u.role };
  cache.put('tok_' + token, JSON.stringify(user), 21600); // 6 hours
  audit_(user, 'login', 'Users', u.id);
  return { token: token, user: user };
}

function auth_(token) {
  const s = CacheService.getScriptCache().get('tok_' + token);
  if (!s) throw new Error('Session expired. Please log in again.');
  return JSON.parse(s);
}

function hash_(p, salt) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + p));
}

// ---------- 6. DATA ----------
function save_(t, rec, user) {
  if (WRITE[t].indexOf(user.role) < 0) throw new Error('Not allowed');
  if (t === 'Users' && rec.password) { // admin sets/changes password
    rec.salt = Utilities.getUuid(); rec.passHash = hash_(rec.password, rec.salt); delete rec.password;
  }
  validate_(t, rec);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(t);
    const v = sh.getDataRange().getValues();
    const h = v[0];
    if (rec.id) {
      for (let i = 1; i < v.length; i++) {
        if (v[i][0] === rec.id) {
          const row = h.map(function (k, c) { return rec.hasOwnProperty(k) ? rec[k] : v[i][c]; });
          sh.getRange(i + 1, 1, 1, h.length).setValues([row]);
          audit_(user, 'update', t, rec.id);
          return rec.id;
        }
      }
      throw new Error('Record not found');
    }
    rec.id = Utilities.getUuid();
    if (t === 'Marks') { rec.recordedBy = user.id; rec.time = new Date(); }
    appendRow_(t, rec);
    audit_(user, 'create', t, rec.id);
    return rec.id;
  } finally { lock.releaseLock(); }
}

function remove_(t, id, user) {
  if (['admin','principal'].indexOf(user.role) < 0) throw new Error('Only admin or principal can delete');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(t);
    const v = sh.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (v[i][0] === id) { sh.deleteRow(i + 1); audit_(user, 'delete', t, id); return true; }
    }
    throw new Error('Record not found');
  } finally { lock.releaseLock(); }
}

// ---------- 7. VALIDATION (fixes the SA-SAMS pain points) ----------
function validate_(t, r) {
  if (t === 'Marks') {
    const task = rows_('Tasks').filter(function (x) { return x.id === r.taskId; })[0];
    if (!task) throw new Error('Task not found');
    const m = Number(r.mark);
    if (isNaN(m) || m < 0) throw new Error('Mark must be a number, 0 or more');
    if (m > Number(task.totalMark)) throw new Error('Mark ' + m + ' is higher than the task total of ' + task.totalMark);
    // one mark per learner per task (prevents duplicate-key errors)
    const dup = rows_('Marks').filter(function (x) { return x.taskId === r.taskId && x.learnerId === r.learnerId && x.id !== r.id; });
    if (dup.length) throw new Error('This learner already has a mark for this task');
  }
  if (t === 'Tasks') {
    if (Number(r.totalMark) <= 0) throw new Error('Total mark must be more than 0');
    const sba = rows_('Tasks').filter(function (x) { return x.id !== r.id && x.classId === r.classId && x.subjectId === r.subjectId && String(x.inSBA) === 'true'; });
    const sum = sba.reduce(function (a, x) { return a + Number(x.sbaWeight || 0); }, 0) + (String(r.inSBA) === 'true' ? Number(r.sbaWeight || 0) : 0);
    if (sum > 100) throw new Error('SBA weights for this subject total ' + sum + '%. They cannot exceed 100%.');
  }
  if (t === 'Learners' && r.idNo) {
    const dup = rows_('Learners').filter(function (x) { return String(x.idNo) === String(r.idNo) && x.id !== r.id; });
    if (dup.length) throw new Error('A learner with this ID number already exists');
  }
  if (t === 'LeaveRequests' && new Date(r.to) < new Date(r.from)) throw new Error('Leave end date is before the start date');
}

// ---------- 8. HELPERS ----------
function rows_(t) {
  const v = SpreadsheetApp.getActive().getSheetByName(t).getDataRange().getValues();
  const h = v.shift();
  return v.map(function (r) { const o = {}; h.forEach(function (k, i) { o[k] = r[i]; }); return o; });
}

function appendRow_(t, rec) {
  const sh = SpreadsheetApp.getActive().getSheetByName(t);
  const h = SCHEMA[t];
  sh.appendRow(h.map(function (k) { return rec.hasOwnProperty(k) ? rec[k] : ''; }));
}

function audit_(user, action, t, id) {
  appendRow_('AuditLog', { id: Utilities.getUuid(), time: new Date(), user: user.id, action: action, table: t, recordId: id });
}
