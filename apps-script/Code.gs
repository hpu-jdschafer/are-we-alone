/**
 * PH3020 final activity: "Are we alone?" anonymous two-question poll.
 * Google Apps Script backend, bound to a private Google Sheet.
 *
 * Public (no passcode):  GET  ?action=config     -> current session ID
 *                        POST {action:'answer1'}  -> Question 1 (written answer)
 *                        POST {action:'answer2'}  -> Question 2 (yes/no)
 * Instructor (passcode): POST {action:'verify' | 'status' | 'results' | 'export' | 'reset'}
 *
 * The instructor passcode lives ONLY in Script Properties (INSTRUCTOR_PASSCODE).
 * It is never stored in this file or in the public GitHub repository.
 * No names, emails, or device details are collected. Each phone gets a random ID
 * so that a retry after a weak connection is counted once and answers can't be changed.
 */

var SHEET_RESPONSES = 'Responses';
var SHEET_ARCHIVE = 'Archive';
var HEADER = ['session_id', 'submission_id', 'q1_received_hst', 'q1_answer', 'q2_received_hst', 'q2_answer'];
var MAX_SUBMISSIONS_PER_SESSION = 300;
var MAX_Q1_CHARS = 1500;
var MAX_FAILED_PASSCODES = 10;           // per 10 minutes, then instructor actions pause
var TIMEZONE = 'Pacific/Honolulu';

/* ---------- One-time setup (run from the Apps Script editor) ---------- */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  [SHEET_RESPONSES, SHEET_ARCHIVE].forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(HEADER);
    sh.setFrozenRows(1);
  });
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SESSION_ID')) props.setProperty('SESSION_ID', Utilities.getUuid());
  Logger.log('Setup complete. Session ID: ' + props.getProperty('SESSION_ID'));
  Logger.log(props.getProperty('INSTRUCTOR_PASSCODE')
    ? 'Instructor passcode is set.'
    : 'Instructor passcode is NOT set yet. Add INSTRUCTOR_PASSCODE in Project Settings > Script properties.');
}

/* ---------- Web app entry points ---------- */

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || '';
  if (action === 'config') return json_({ ok: true, sessionId: sessionId_() });
  return json_({ ok: true, service: 'ph3020-are-we-alone' });
}

function doPost(e) {
  var body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad_request', message: 'Request body was not valid JSON.' });
  }
  try {
    switch (body.action) {
      case 'answer1': return json_(answer1_(body));
      case 'answer2': return json_(answer2_(body));
      case 'verify':  requireInstructor_(body); return json_({ ok: true, sessionId: sessionId_() });
      case 'status':  requireInstructor_(body); return json_(status_());
      case 'results': requireInstructor_(body); return json_(results_());
      case 'export':  requireInstructor_(body); return json_(export_());
      case 'reset':   requireInstructor_(body); return json_(reset_(body));
      default:        return json_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return json_({ ok: false, error: err.code || 'server_error', message: String(err.message || err) });
  }
}

/* ---------- Student answers ---------- */

function answer1_(b) {
  checkIds_(b);
  var text = cleanText_(b.text);
  if (text.length < 2) throw err_('invalid', 'Please write an answer before submitting.');
  if (text.length > MAX_Q1_CHARS) throw err_('invalid', 'Answers are limited to ' + MAX_Q1_CHARS + ' characters.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var current = sessionId_();
    if (b.sessionId !== current) return { ok: false, error: 'session_changed', sessionId: current };
    var rows = sessionRows_();
    for (var i = 0; i < rows.length; i++) {
      // First answer wins: a retry or a second tap can never replace it.
      if (rows[i].data[1] === b.submissionId) return { ok: true, duplicate: true };
    }
    if (rows.length >= MAX_SUBMISSIONS_PER_SESSION) {
      return { ok: false, error: 'session_full', message: 'This session has reached its limit.' };
    }
    sheet_(SHEET_RESPONSES).appendRow([current, b.submissionId, new Date(), safeCell_(text), '', '']);
    return { ok: true, duplicate: false };
  } finally {
    lock.releaseLock();
  }
}

function answer2_(b) {
  checkIds_(b);
  if (b.answer !== 'yes' && b.answer !== 'no') throw err_('invalid', 'Choose Yes or No.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var current = sessionId_();
    if (b.sessionId !== current) return { ok: false, error: 'session_changed', sessionId: current };
    var rows = sessionRows_();
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].data[1] !== b.submissionId) continue;
      if (rows[i].data[5] === 'yes' || rows[i].data[5] === 'no') return { ok: true, duplicate: true };
      sheet_(SHEET_RESPONSES).getRange(rows[i].row, 5, 1, 2).setValues([[new Date(), b.answer]]);
      return { ok: true, duplicate: false };
    }
    // Question 2 only opens after Question 1 is saved.
    return { ok: false, error: 'no_q1', message: 'Question 1 was not found for this phone.' };
  } finally {
    lock.releaseLock();
  }
}

function checkIds_(b) {
  if (typeof b.sessionId !== 'string' || !b.sessionId) throw err_('invalid', 'Missing session ID.');
  if (typeof b.submissionId !== 'string' || !/^[A-Za-z0-9-]{8,64}$/.test(b.submissionId)) {
    throw err_('invalid', 'Missing or malformed submission ID.');
  }
}

/* ---------- Instructor actions ---------- */

function status_() {
  var rows = sessionRows_();
  var q2 = rows.filter(function (r) { return r.data[5] === 'yes' || r.data[5] === 'no'; }).length;
  return { ok: true, sessionId: sessionId_(), q1: rows.length, q2: q2 };
}

function results_() {
  var rows = sessionRows_();
  var yes = 0, no = 0;
  var answers = rows.map(function (r) {
    if (r.data[5] === 'yes') yes++;
    if (r.data[5] === 'no') no++;
    return { key: shuffleKey_(r.data[1]), text: readCell_(r.data[3]) };
  });
  // Shuffled (not submission order), and the same order every time results are loaded.
  answers.sort(function (a, b) { return a.key < b.key ? -1 : a.key > b.key ? 1 : 0; });
  return {
    ok: true, sessionId: sessionId_(), q1: rows.length, q2: yes + no,
    yes: yes, no: no,
    answers: answers.map(function (a) { return a.text; })
  };
}

function export_() {
  var lines = [['q1_received_hst', 'q1_answer', 'q2_received_hst', 'q2_answer'].map(csvCell_).join(',')];
  sessionRows_().forEach(function (r) {
    var d = r.data;
    lines.push([fmt_(d[2]), readCell_(d[3]), fmt_(d[4]), d[5]].map(csvCell_).join(','));
  });
  return { ok: true, csv: lines.join('\r\n') };
}

function reset_(b) {
  if (b.confirm !== 'RESET') throw err_('confirm_required', 'Type RESET to confirm.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(SHEET_RESPONSES);
    var last = sh.getLastRow();
    var width = HEADER.length;
    var archived = 0;
    if (last > 1) {
      var data = sh.getRange(2, 1, last - 1, width).getValues();
      var arch = sheet_(SHEET_ARCHIVE);
      arch.getRange(arch.getLastRow() + 1, 1, data.length, width).setValues(data);
      // clearContent (not deleteRows): Sheets refuses to delete every non-frozen row.
      sh.getRange(2, 1, last - 1, width).clearContent();
      archived = data.length;
    }
    var newId = Utilities.getUuid();
    PropertiesService.getScriptProperties().setProperty('SESSION_ID', newId);
    return { ok: true, sessionId: newId, archived: archived };
  } finally {
    lock.releaseLock();
  }
}

function requireInstructor_(b) {
  var props = PropertiesService.getScriptProperties();
  var pass = props.getProperty('INSTRUCTOR_PASSCODE');
  if (!pass) throw err_('not_configured', 'The instructor passcode has not been set in Script Properties.');
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('failed_passcodes') || 0);
  if (fails >= MAX_FAILED_PASSCODES) {
    throw err_('locked', 'Too many incorrect passcodes. Wait 10 minutes and try again.');
  }
  if (typeof b.passcode !== 'string' || !timingSafeEqual_(b.passcode, pass)) {
    cache.put('failed_passcodes', String(fails + 1), 600);
    Utilities.sleep(1000);
    throw err_('bad_passcode', 'Incorrect passcode.');
  }
}

/* ---------- Helpers ---------- */

function sheet_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw err_('not_configured', 'Run setup() first: the "' + name + '" sheet is missing.');
  return sh;
}

// Current-session rows, each with its sheet row number (for updating Question 2).
function sessionRows_() {
  var sh = sheet_(SHEET_RESPONSES);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var current = sessionId_();
  var vals = sh.getRange(2, 1, last - 1, HEADER.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    if (vals[i][0] === current) out.push({ row: i + 2, data: vals[i] });
  }
  return out;
}

function sessionId_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SESSION_ID');
  if (!id) { id = Utilities.getUuid(); props.setProperty('SESSION_ID', id); }
  return id;
}

function cleanText_(s) {
  if (typeof s !== 'string') return '';
  // Drop control characters except line breaks and tabs; collapse runs of blank lines.
  return s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '')
    .replace(/\r\n?/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

// A leading = + - @ would make Sheets treat the answer as a formula; the apostrophe keeps it as text.
function safeCell_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }
function readCell_(v) { var s = String(v === null || v === undefined ? '' : v); return /^'[=+\-@]/.test(s) ? s.slice(1) : s; }

function shuffleKey_(id) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sessionId_() + ':' + id);
  return bytes.slice(0, 8).map(function (x) { return ((x + 256) % 256 + 256).toString(16).slice(1); }).join('');
}

function fmt_(d) { return d instanceof Date ? Utilities.formatDate(d, TIMEZONE, "yyyy-MM-dd'T'HH:mm:ss") : (d || ''); }

function timingSafeEqual_(a, b) {
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function csvCell_(v) {
  var s = v === null || v === undefined ? '' : String(v);
  if (/^[=+\-@]/.test(s)) s = "'" + s;   // keep spreadsheet apps from running it as a formula
  return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

function err_(code, message) { var e = new Error(message); e.code = code; return e; }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
