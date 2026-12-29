/**
 * Mana Accounts Academy - backend (Google Apps Script)
 * Paste this into script.google.com, run setup() once, then deploy as a Web app.
 * No passwords are stored in this file.
 */

var TABLES = {
  Students: ['id', 'name', 'email', 'mobile', 'courses', 'status', 'salt', 'hash', 'created', 'details'],
  Exams:    ['id', 'title', 'course', 'duration', 'start', 'end', 'students', 'questions', 'calId'],
  Results:  ['id', 'examId', 'studentId', 'started', 'submitted', 'answers', 'score', 'total'],
  Materials:['id', 'title', 'course', 'fileId', 'fileName', 'mime', 'uploaded'],
  Events:   ['id', 'type', 'title', 'start', 'duration', 'notes', 'students', 'calId', 'examId']
};
// Password reset links always point here (never to an address sent by the browser).
var PORTAL_URL = 'https://manaaccountsacadamytelugu.github.io/Mana-Accounts-Academy/student.html';
var SESSION_SECONDS = 21600;          // 6 hours
var MAX_FILE_BYTES = 8 * 1024 * 1024; // 8 MB per material

/* ---------- one-time setup ---------- */
function setup() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SHEET_ID')) {
    props.setProperty('SHEET_ID', SpreadsheetApp.create('MAA Portal Data').getId());
  }
  var ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  Object.keys(TABLES).forEach(function (name) {
    if (!ss.getSheetByName(name)) ss.insertSheet(name).appendRow(TABLES[name]);
  });
  if (!props.getProperty('FOLDER_ID')) {
    props.setProperty('FOLDER_ID', DriveApp.createFolder('MAA Portal Materials').getId());
  }
  if (!props.getProperty('ADMIN_HASH')) resetAdminPassword();
  CalendarApp.getDefaultCalendar(); // asks for Calendar permission now
  MailApp.getRemainingDailyQuota(); // asks for Mail permission now
}

/** Run this if you forget the admin password. The new one appears in the execution log. */
function resetAdminPassword() {
  var password = randomPassword_();
  var salt = Utilities.getUuid();
  var props = PropertiesService.getScriptProperties();
  props.setProperty('ADMIN_SALT', salt);
  props.setProperty('ADMIN_HASH', hash_(password, salt));
  Logger.log('ADMIN USERNAME: admin');
  Logger.log('ADMIN PASSWORD: ' + password);
}

/* ---------- web entry ---------- */
function doGet() { return json_({ ok: true, data: 'MAA portal is running' }); }

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    return json_({ ok: true, data: route_(req) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function route_(req) {
  var open = { register: register_, login: login_, forgot: forgot_, resetPassword: resetPassword_ };
  if (open.hasOwnProperty(req.action)) return locked_(function () { return open[req.action](req); });

  var session = session_(req.token);
  var admin = {
    listStudents: listStudents_, saveStudent: saveStudent_, approve: approve_, deleteStudent: deleteStudent_,
    saveExam: saveExam_, listExams: listExams_, deleteExam: deleteExam_,
    upload: upload_, deleteMaterial: deleteMaterial_,
    saveEvent: saveEvent_, deleteEvent: deleteEvent_, report: report_
  };
  var student = { profile: profile_, changePassword: changePassword_, myExams: myExams_, startExam: startExam_, submitExam: submitExam_, review: review_ };
  var both = { materials: materials_, download: download_, events: events_ };

  var fn = both.hasOwnProperty(req.action) ? both[req.action]
    : session.role === 'admin' && admin.hasOwnProperty(req.action) ? admin[req.action]
    : session.role === 'student' && student.hasOwnProperty(req.action) ? student[req.action]
    : null;
  if (!fn) throw new Error('Not allowed');
  if (session.role === 'student' && mustChange_(session.id) && req.action !== 'changePassword') {
    throw new Error('Set your new password first');
  }
  var reads = ['profile', 'listStudents', 'listExams', 'report', 'myExams', 'review', 'materials', 'download', 'events'];
  if (reads.indexOf(req.action) >= 0) return fn(req, session);
  return locked_(function () { return fn(req, session); });
}

function locked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- sheet helpers ---------- */
function sheet_(name) {
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName(name);
}
function rows_(name) {
  var values = sheet_(name).getDataRange().getValues();
  values.shift();
  return values.map(function (v, i) {
    var o = { _row: i + 2 };
    TABLES[name].forEach(function (h, j) { o[h] = v[j] === undefined ? '' : String(v[j]); });
    return o;
  });
}
// The leading apostrophe keeps every value as plain text (no formulas, no auto dates).
function cells_(name, o) {
  return TABLES[name].map(function (h) { return "'" + (o[h] === undefined ? '' : String(o[h])); });
}
function insert_(name, o) { sheet_(name).appendRow(cells_(name, o)); }
function update_(name, o) {
  sheet_(name).getRange(o._row, 1, 1, TABLES[name].length).setValues([cells_(name, o)]);
}
function remove_(name, o) { sheet_(name).deleteRow(o._row); }
function find_(name, id) {
  var found = rows_(name).filter(function (r) { return r.id === String(id); })[0];
  if (!found) throw new Error('Record not found');
  return found;
}

/* ---------- security ---------- */
function hash_(password, salt) {
  var h = salt + password;
  for (var i = 0; i < 500; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  }
  return h;
}
function randomPassword_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }

function login_(req) {
  var user = String(req.user || '').trim().toLowerCase();
  var cache = CacheService.getScriptCache();
  var failKey = 'fail:' + req.role + ':' + user;
  var fails = Number(cache.get(failKey) || 0);
  if (fails >= 5) throw new Error('Too many wrong attempts. Try again after 15 minutes.');
  var session = null;
  if (req.role === 'admin') {
    var p = PropertiesService.getScriptProperties();
    if (user === 'admin' && hash_(String(req.password), p.getProperty('ADMIN_SALT')) === p.getProperty('ADMIN_HASH')) {
      session = { role: 'admin', id: 'admin', name: 'Admin' };
    }
  } else {
    var s = rows_('Students').filter(function (r) { return r.email === user && r.status === 'active'; })[0];
    if (s && hash_(String(req.password), s.salt) === s.hash) session = { role: 'student', id: s.id, name: s.name, salt: s.salt };
  }
  if (!session) {
    cache.put(failKey, String(fails + 1), 900);
    throw new Error('Wrong username or password');
  }
  cache.remove(failKey);
  var token = Utilities.getUuid() + Utilities.getUuid();
  cache.put('s:' + token, JSON.stringify(session), SESSION_SECONDS);
  return { token: token, name: session.name, mustChange: session.role === 'student' && mustChange_(session.id) };
}
function session_(token) {
  var raw = token && CacheService.getScriptCache().get('s:' + token);
  if (!raw) throw new Error('SESSION_EXPIRED');
  var s = JSON.parse(raw);
  if (s.role === 'student') {
    var still = rows_('Students').some(function (r) { return r.id === s.id && r.status === 'active' && r.salt === s.salt; });
    if (!still) throw new Error('SESSION_EXPIRED');
  }
  return s;
}

/* ---------- students ---------- */
function coursesFrom_(text) {
  var t = String(text || '');
  if (/all|bundle/i.test(t)) return 'AP,AR,R2R';
  var out = [];
  if (/\bAP\b/.test(t)) out.push('AP');
  if (/\bAR\b/.test(t)) out.push('AR');
  if (/\bR2R\b/.test(t)) out.push('R2R');
  return out.join(',');
}
function cleanEmail_(email) {
  var e = String(email || '').trim().toLowerCase();
  if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(e)) throw new Error('Enter a valid email address');
  return e;
}
function register_(req) {
  var email = cleanEmail_(req.email);
  var all = rows_('Students');
  if (all.length >= 2000) throw new Error('Registration is closed');
  if (all.some(function (r) { return r.email === email; })) return 'already registered';
  insert_('Students', {
    id: Utilities.getUuid(), name: String(req.name || '').slice(0, 80), email: email,
    mobile: String(req.mobile || '').slice(0, 20), courses: coursesFrom_(req.course),
    status: 'pending', created: new Date().toISOString(), details: details_(req)
  });
  return 'registered';
}
function listStudents_() {
  return rows_('Students').map(function (s) {
    return { id: s.id, name: s.name, email: s.email, mobile: s.mobile, courses: s.courses, status: s.status };
  });
}
/** Admin adds a student directly. */
function saveStudent_(req) {
  var email = cleanEmail_(req.email);
  if (rows_('Students').some(function (r) { return r.email === email; })) throw new Error('This email already exists');
  var id = Utilities.getUuid();
  insert_('Students', {
    id: id, name: String(req.name || '').slice(0, 80), email: email, mobile: req.mobile,
    courses: coursesFrom_(req.courses), status: 'pending', created: new Date().toISOString()
  });
  return approve_({ id: id, portalUrl: req.portalUrl });
}
/** Activates a student and emails a new password. Also used to reset a password. */
function approve_(req) {
  var s = find_('Students', req.id);
  var password = randomPassword_();
  s.salt = Utilities.getUuid();
  s.hash = hash_(password, s.salt);
  s.status = 'active';
  PropertiesService.getScriptProperties().setProperty('must:' + s.id, '1');
  MailApp.sendEmail(s.email, 'Mana Accounts Academy - Your student login',
    'Hello ' + s.name + ',\n\nYour student login is ready.\n\nLogin page: ' + String(req.portalUrl || '') +
    '\nEmail: ' + s.email + '\nPassword: ' + password + '\n\nMana Accounts Academy');
  update_('Students', s);
  return 'sent';
}
function deleteStudent_(req) {
  PropertiesService.getScriptProperties().deleteProperty('must:' + req.id);
  remove_('Students', find_('Students', req.id));
  return 'deleted';
}

/* ---------- passwords and profile ---------- */
function mustChange_(id) { return !!PropertiesService.getScriptProperties().getProperty('must:' + id); }
function checkNewPassword_(p) {
  p = String(p || '');
  if (p.length < 8) throw new Error('Password must be at least 8 characters');
  return p;
}
function setPassword_(s, password) {
  s.salt = Utilities.getUuid();
  s.hash = hash_(password, s.salt);
  update_('Students', s);
  PropertiesService.getScriptProperties().deleteProperty('must:' + s.id);
}
function changePassword_(req, session) {
  var s = find_('Students', session.id), password = checkNewPassword_(req.password);
  if (!mustChange_(s.id) && hash_(String(req.current), s.salt) !== s.hash) throw new Error('Current password is wrong');
  if (hash_(password, s.salt) === s.hash) throw new Error('Choose a password different from the old one');
  setPassword_(s, password);
  session.salt = s.salt; // keep this device logged in
  CacheService.getScriptCache().put('s:' + req.token, JSON.stringify(session), SESSION_SECONDS);
  return 'changed';
}
function forgot_(req) {
  var email = cleanEmail_(req.email), cache = CacheService.getScriptCache();
  var s = rows_('Students').filter(function (r) { return r.email === email && r.status === 'active'; })[0];
  if (s && !cache.get('asked:' + email) && MailApp.getRemainingDailyQuota() > 0) {
    var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    cache.put('reset:' + token, s.id, 1800);
    cache.put('asked:' + email, '1', 120);
    MailApp.sendEmail(s.email, 'Mana Accounts Academy - Change your password',
      'Hello ' + s.name + ',\n\nOpen this link to set a new password (valid for 30 minutes, one time):\n' +
      PORTAL_URL + '#reset=' + token + '\n\nIf you did not ask for this, ignore this email.\n\nMana Accounts Academy');
  }
  return 'ok'; // same answer for every email, so nobody can find out who is registered
}
function resetPassword_(req) {
  var cache = CacheService.getScriptCache(), key = 'reset:' + String(req.reset || '');
  var id = cache.get(key);
  if (!id) throw new Error('This link has expired. Use Forgot password again.');
  var password = checkNewPassword_(req.password), s = find_('Students', id);
  if (s.status !== 'active') throw new Error('Account is not active');
  setPassword_(s, password);
  cache.remove(key);
  cache.remove('fail:student:' + s.email);
  return 'changed';
}
function details_(req) {
  var out = {};
  ['dob', 'qual', 'exp', 'batch', 'mode', 'city'].forEach(function (k) { out[k] = String(req[k] || '').slice(0, 80); });
  return JSON.stringify(out);
}
function profile_(req, session) {
  var s = find_('Students', session.id), d = {};
  try { d = JSON.parse(s.details || '{}'); } catch (e) {}
  var done = rows_('Results').filter(function (r) { return r.studentId === s.id && r.submitted; });
  var average = done.length ? Math.round(done.reduce(function (t, r) { return t + Number(r.score) / Number(r.total); }, 0) / done.length * 100) : null;
  return { name: s.name, email: s.email, mobile: s.mobile, courses: s.courses, joined: s.created,
           details: d, examsWritten: done.length, average: average };
}

/* ---------- calendar ---------- */
function emailsOf_(ids) {
  return rows_('Students').filter(function (s) { return ids.indexOf(s.id) >= 0 && s.status === 'active'; })
    .map(function (s) { return s.email; });
}
function addEvent_(type, title, startIso, duration, notes, ids, examId) {
  var start = new Date(startIso);
  if (isNaN(start.getTime())) throw new Error('Choose a valid date and time');
  if (!ids || !ids.length) throw new Error('Select at least one student');
  var emails = emailsOf_(ids);
  if (!emails.length) throw new Error('Selected students are not active');
  if (MailApp.getRemainingDailyQuota() < emails.length) throw new Error('Daily Gmail limit reached. Try tomorrow.');
  var minutes = Number(duration) || 60;
  var cal = CalendarApp.getDefaultCalendar().createEvent(
    (type === 'exam' ? 'Exam: ' : 'Class: ') + title, start, new Date(start.getTime() + minutes * 60000),
    { description: String(notes || ''), guests: emails.join(','), sendInvites: true });
  cal.setGuestsCanSeeGuests(false);
  insert_('Events', {
    id: Utilities.getUuid(), type: type, title: title, start: start.toISOString(), duration: minutes,
    notes: notes, students: ids.join(','), calId: cal.getId(), examId: examId || ''
  });
}
function dropEvent_(ev) {
  var cal = CalendarApp.getDefaultCalendar().getEventById(ev.calId);
  if (cal) cal.deleteEvent();
  if (new Date(ev.start) > new Date()) {
    var emails = emailsOf_(ev.students.split(','));
    if (emails.length && MailApp.getRemainingDailyQuota() >= emails.length) {
      emails.forEach(function (to) {
        MailApp.sendEmail(to, 'Cancelled: ' + ev.title,
          '"' + ev.title + '" scheduled on ' + Utilities.formatDate(new Date(ev.start), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a') +
          ' IST is cancelled.\n\nMana Accounts Academy');
      });
    }
  }
  remove_('Events', ev);
}
function saveEvent_(req) {
  if (!String(req.title || '').trim()) throw new Error('Enter a title');
  addEvent_(req.type === 'exam' ? 'exam' : 'class', String(req.title).slice(0, 120), req.start,
    req.duration, String(req.notes || '').slice(0, 1000), req.students, '');
  return 'scheduled';
}
function deleteEvent_(req) {
  var ev = find_('Events', req.id);
  if (ev.examId) throw new Error('This belongs to an exam. Delete it from the Exams tab.');
  dropEvent_(ev);
  return 'deleted';
}
function events_(req, session) {
  return rows_('Events').filter(function (e) {
    return session.role === 'admin' || e.students.split(',').indexOf(session.id) >= 0;
  }).map(function (e) {
    return { id: e.id, type: e.type, title: e.title, start: e.start, duration: Number(e.duration),
             notes: e.notes, examId: e.examId, count: session.role === 'admin' ? e.students.split(',').length : undefined };
  });
}

/* ---------- exams ---------- */
function saveExam_(req) {
  var title = String(req.title || '').trim().slice(0, 120);
  var start = new Date(req.start), end = new Date(req.end), duration = Number(req.duration);
  if (!title) throw new Error('Enter the exam title');
  if (!(end > start)) throw new Error('End time must be after start time');
  if (!(duration > 0)) throw new Error('Enter the duration in minutes');
  if (!req.questions || !req.questions.length) throw new Error('Add at least one question');
  req.questions.forEach(function (q, i) {
    if (!q.q || !q.options || q.options.length !== 4 || q.options.some(function (o) { return !o; }) ||
        !(q.answer >= 0 && q.answer < 4)) throw new Error('Question ' + (i + 1) + ' is incomplete');
  });
  var questions = JSON.stringify(req.questions);
  if (questions.length > 45000) throw new Error('Paper is too long. Split it into two exams.');
  var id = Utilities.getUuid();
  // Calendar invite first: if it fails, no half-saved exam is left behind.
  addEvent_('exam', title, req.start, duration,
    'Exam window closes: ' + Utilities.formatDate(end, 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a') + ' IST. Login to your student page to write it.',
    req.students, id);
  insert_('Exams', {
    id: id, title: title, course: req.course, duration: duration, start: start.toISOString(),
    end: end.toISOString(), students: req.students.join(','), questions: questions
  });
  return 'posted';
}
function listExams_() {
  var results = rows_('Results');
  return rows_('Exams').map(function (e) {
    return { id: e.id, title: e.title, course: e.course, start: e.start, end: e.end, duration: Number(e.duration),
             count: e.students.split(',').length,
             done: results.filter(function (r) { return r.examId === e.id && r.submitted; }).length };
  });
}
function deleteExam_(req) {
  var exam = find_('Exams', req.id);
  rows_('Events').filter(function (e) { return e.examId === exam.id; }).reverse().forEach(dropEvent_);
  rows_('Results').filter(function (r) { return r.examId === exam.id; }).reverse()
    .forEach(function (r) { remove_('Results', r); });
  remove_('Exams', exam);
  return 'deleted';
}
function attempt_(examId, studentId) {
  return rows_('Results').filter(function (r) { return r.examId === examId && r.studentId === studentId; })[0];
}
function assigned_(examId, session) {
  var exam = find_('Exams', examId);
  if (exam.students.split(',').indexOf(session.id) < 0) throw new Error('This exam is not assigned to you');
  return exam;
}
function myExams_(req, session) {
  var results = rows_('Results').filter(function (r) { return r.studentId === session.id; });
  return rows_('Exams').filter(function (e) { return e.students.split(',').indexOf(session.id) >= 0; })
    .map(function (e) {
      var r = results.filter(function (x) { return x.examId === e.id; })[0];
      return { id: e.id, title: e.title, course: e.course, start: e.start, end: e.end, duration: Number(e.duration),
               submitted: !!(r && r.submitted), score: r && r.submitted ? Number(r.score) : null,
               total: r && r.submitted ? Number(r.total) : null };
    });
}
function startExam_(req, session) {
  var exam = assigned_(req.id, session), now = new Date();
  if (now < new Date(exam.start)) throw new Error('Exam has not started yet');
  if (now > new Date(exam.end)) throw new Error('Exam is closed');
  var r = attempt_(exam.id, session.id);
  if (r && r.submitted) throw new Error('You already submitted this exam');
  var started = r ? new Date(r.started) : now;
  if (!r) insert_('Results', { id: Utilities.getUuid(), examId: exam.id, studentId: session.id, started: now.toISOString() });
  var deadline = Math.min(started.getTime() + Number(exam.duration) * 60000, new Date(exam.end).getTime());
  if (now.getTime() >= deadline) throw new Error('Your exam time is over');
  return {
    id: exam.id, title: exam.title, secondsLeft: Math.floor((deadline - now.getTime()) / 1000),
    questions: JSON.parse(exam.questions).map(function (q) { return { q: q.q, options: q.options }; }) // no answers
  };
}
function submitExam_(req, session) {
  var exam = assigned_(req.id, session);
  var r = attempt_(exam.id, session.id);
  if (!r) throw new Error('Start the exam first');
  if (r.submitted) throw new Error('You already submitted this exam');
  var deadline = Math.min(new Date(r.started).getTime() + Number(exam.duration) * 60000, new Date(exam.end).getTime());
  if (Date.now() > deadline + 120000) throw new Error('Time is over. Contact the admin.');
  var questions = JSON.parse(exam.questions);
  var answers = questions.map(function (q, i) {
    var a = req.answers && req.answers[i];
    return a === 0 || a === 1 || a === 2 || a === 3 ? a : -1;
  });
  r.submitted = new Date().toISOString();
  r.answers = JSON.stringify(answers);
  r.score = questions.filter(function (q, i) { return q.answer === answers[i]; }).length;
  r.total = questions.length;
  update_('Results', r);
  return paper_(exam, r);
}
function paper_(exam, r) {
  var answers = JSON.parse(r.answers);
  return {
    title: exam.title, score: Number(r.score), total: Number(r.total),
    questions: JSON.parse(exam.questions).map(function (q, i) {
      return { q: q.q, options: q.options, answer: q.answer, yours: answers[i] };
    })
  };
}
function review_(req, session) {
  var exam = assigned_(req.id, session), r = attempt_(exam.id, session.id);
  if (!r || !r.submitted) throw new Error('No result yet');
  return paper_(exam, r);
}
/** All submitted results, for the admin progress report. */
function report_() {
  var exams = {};
  rows_('Exams').forEach(function (e) { exams[e.id] = e; });
  return rows_('Results').filter(function (r) { return r.submitted && exams[r.examId]; }).map(function (r) {
    return { studentId: r.studentId, exam: exams[r.examId].title, course: exams[r.examId].course,
             date: r.submitted, score: Number(r.score), total: Number(r.total) };
  });
}

/* ---------- study materials ---------- */
function upload_(req) {
  if (!req.title || !req.data) throw new Error('Choose a title and a file');
  var bytes = Utilities.base64Decode(req.data);
  if (bytes.length > MAX_FILE_BYTES) throw new Error('File must be under 8 MB');
  var mime = req.mime || 'application/octet-stream';
  var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
  var file = folder.createFile(Utilities.newBlob(bytes, mime, req.fileName));
  insert_('Materials', {
    id: Utilities.getUuid(), title: String(req.title).slice(0, 120), course: req.course, fileId: file.getId(),
    fileName: req.fileName, mime: mime, uploaded: new Date().toISOString()
  });
  return 'uploaded';
}
function canSee_(material, session) {
  if (session.role === 'admin' || material.course === 'ALL') return true;
  return find_('Students', session.id).courses.split(',').indexOf(material.course) >= 0;
}
function materials_(req, session) {
  return rows_('Materials').filter(function (m) { return canSee_(m, session); }).map(function (m) {
    return { id: m.id, title: m.title, course: m.course, fileName: m.fileName, uploaded: m.uploaded };
  });
}
function download_(req, session) {
  var m = find_('Materials', req.id);
  if (!canSee_(m, session)) throw new Error('Not allowed');
  return { fileName: m.fileName, mime: m.mime,
           data: Utilities.base64Encode(DriveApp.getFileById(m.fileId).getBlob().getBytes()) };
}
function deleteMaterial_(req) {
  var m = find_('Materials', req.id);
  DriveApp.getFileById(m.fileId).setTrashed(true);
  remove_('Materials', m);
  return 'deleted';
}
