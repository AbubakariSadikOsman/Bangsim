/**
 * Baŋsim learner database + app host (Google Sheets + Apps Script)
 * -----------------------------------------------------------------
 * SET-UP (once, about 10 minutes)
 * 1. script.google.com → New project. Paste this file into Code.gs.
 * 2. Choose the function  setup  in the toolbar → Run → allow the permissions.
 *    Open the Execution log and copy the SCHOOL KEY and TEACHER KEY.
 * 3. Deploy → New deployment → type: Web app
 *      Execute as: Me      Who has access: Anyone      → Deploy. Copy the Web app URL (ends in /exec).
 * 4. Where the app lives – pick one:
 *    a) Netlify (or any website): put the /exec URL and SCHOOL KEY into DB_DEFAULT in index.html
 *       and publish it. Every learner who opens the site is saved automatically.
 *    b) Apps Script itself: File (+) → HTML → name it  index  → paste the whole of index.html.
 *       The /exec link then IS the app – no URL or key needs to be put in index.html.
 * 5. On the teacher's computer: open the app → Teacher → enter the TEACHER KEY → Save & test.
 *
 * After changing this file: Deploy → Manage deployments → ✏ → Version: New version → Deploy
 * (the /exec link stays the same).
 *
 * Where the data goes
 *  • Sheet "Learners" (in the spreadsheet "Baŋsim – Learners" in your Drive): one summary row per
 *    learner – a class register you can sort, filter and download.
 *  • Drive folder "Baŋsim learner data": the full record of each learner (progress, saved files,
 *    flyer, journal, marks) as one JSON file.
 */
var SHEET_NAME = 'Learners';
var FOLDER_NAME = 'Baŋsim learner data';
var HEAD = ['Learner ID', 'Name', 'Class', 'Level', 'Progress %', 'Activities done', 'Start confidence (1-5)',
  'Diagnostic', 'Check-up 1', 'Check-up 2', 'Final quiz', 'Label game', 'Typing best (wpm)', 'Flyer submitted',
  'Flyer formatting features', 'Flyer facts', 'Teacher mark /20', 'Teacher comment', 'Peer reviews given',
  'Feedback received', 'Badges', 'Reflection confidence (1-5)', 'First seen', 'Last active', 'Record file ID'];
var WRITES = { upsert: 1, feedback: 1, mark: 1 };
var SCORE_COLS = [7, 8, 9, 10, 11]; // Diagnostic … Label game: "8/8" scores Sheets would turn into dates

/* ---------- one-time setup (also runs by itself on the first request) ---------- */
function setup() {
  ensure_();
  var p = PropertiesService.getScriptProperties();
  Logger.log('Sheet:        ' + SpreadsheetApp.openById(p.getProperty('SHEET_ID')).getUrl());
  Logger.log('TEACHER KEY:  ' + p.getProperty('TEACHER_KEY') + '   (only on the teacher\'s computer)');
  Logger.log('SCHOOL KEY:   ' + p.getProperty('SCHOOL_KEY') + '   (only needed for a copy of the app hosted outside this script)');
}
function ensure_() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('SHEET_ID') && p.getProperty('FOLDER_ID') && p.getProperty('TEACHER_KEY')) return;
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss;
    if (p.getProperty('SHEET_ID')) ss = SpreadsheetApp.openById(p.getProperty('SHEET_ID'));
    else { ss = SpreadsheetApp.create('Baŋsim – Learners'); p.setProperty('SHEET_ID', ss.getId()); }
    var sh = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0].setName(SHEET_NAME);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#0b6b43').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, SCORE_COLS[0] + 1, sh.getMaxRows() - 1, SCORE_COLS.length).setNumberFormat('@');
    if (!p.getProperty('FOLDER_ID')) p.setProperty('FOLDER_ID', DriveApp.createFolder(FOLDER_NAME).getId());
    if (!p.getProperty('SCHOOL_KEY')) p.setProperty('SCHOOL_KEY', key_(6));
    if (!p.getProperty('TEACHER_KEY')) p.setProperty('TEACHER_KEY', key_(10));
  } finally { lock.releaseLock(); }
}
function key_(n) { var c = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', s = ''; for (var i = 0; i < n; i++) s += c[Math.floor(Math.random() * c.length)]; return s; }

/* ---------- web endpoints ---------- */
// Opening the /exec link serves the app itself. /exec?ping=1 answers a health check.
function doGet(e) {
  var status = out_({ ok: true, app: 'bansim-db', time: new Date().toISOString() });
  if (e && e.parameter && e.parameter.ping) return status;
  try {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Baŋsim – Lessons')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) { return status; } // no "index" file: the app is hosted elsewhere (e.g. Netlify)
}
// Called by the app served above (google.script.run.api). Takes and returns a JSON string.
function api(json) {
  var req;
  try { req = JSON.parse(json); } catch (err) { return JSON.stringify({ ok: false, error: 'bad request' }); }
  return JSON.stringify(handle_(req, true));
}
// Called by a copy of the app hosted elsewhere (fetch POST with the SCHOOL KEY).
function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad request' }); }
  return out_(handle_(req, false));
}
function handle_(req, fromApp) {
  try {
    ensure_();
    var p = PropertiesService.getScriptProperties();
    // The app served by this script is trusted like a lab computer with the school key.
    var school = fromApp || (req.key && (req.key === p.getProperty('SCHOOL_KEY') || req.key === p.getProperty('TEACHER_KEY')));
    var teacher = !!(req.tkey && req.tkey === p.getProperty('TEACHER_KEY'));
    var deny = { ok: false, error: 'not allowed – check the key' };
    var lock = null;
    if (WRITES[req.action]) { lock = LockService.getScriptLock(); lock.waitLock(25000); }
    try {
      switch (req.action) {
        case 'ping': return { ok: !!school, teacher: teacher, error: school ? '' : 'wrong school key' };
        case 'find': if (!school) return deny; return { ok: true, user: find_(req.name, req.cls) };
        case 'upsert': if (!school) return deny; return { ok: true, user: upsert_(req.user) };
        case 'feedback': if (!school) return deny; return { ok: true, done: feedback_(req.to, req.review) };
        case 'flyers': if (!school) return deny; return { ok: true, flyers: flyers_(req.level, req.except) };
        case 'all': if (!teacher) return deny; return { ok: true, learners: all_() };
        case 'get': if (!teacher) return deny; return { ok: true, user: load_(req.id) };
        case 'mark': if (!teacher) return deny; return { ok: true, user: mark_(req.id, req.mark) };
        default: return { ok: false, error: 'unknown action' };
      }
    } finally { if (lock) try { lock.releaseLock(); } catch (e2) {} }
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- storage ---------- */
function sheet_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName(SHEET_NAME); }
function folder_() { return DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID')); }
function rows_() { var sh = sheet_(), n = sh.getLastRow(); return n < 2 ? [] : sh.getRange(2, 1, n - 1, HEAD.length).getValues(); }
function rowIndex_(id, r) { r = r || rows_(); for (var i = 0; i < r.length; i++) if (String(r[i][0]) === String(id)) return i + 2; return -1; }
function cell_(v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v; } // stop names being read as formulas
function text_(v) { return v === '' || v == null ? '' : String(v); } // score cells are formatted as Plain text in store_
// A score that Sheets already turned into a date (e.g. 8/8 → 8 Aug) back into "8/8".
function scoreFromDate_(d) {
  var ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  var monthFirst = /^en_US|^en_PH|^fil/i.test(ss.getSpreadsheetLocale() || '');
  return Utilities.formatDate(d, ss.getSpreadsheetTimeZone(), monthFirst ? 'M/d' : 'd/M');
}
function load_(id) {
  if (!id) return null;
  var r = rows_(), i = rowIndex_(id, r); if (i < 0) return null;
  return loadFile_(r[i - 2][HEAD.length - 1]);
}
function loadFile_(fid) { try { return JSON.parse(DriveApp.getFileById(fid).getBlob().getDataAsString()); } catch (e) { return null; } }
function store_(u) {
  var sh = sheet_(), i = rowIndex_(u.id), json = JSON.stringify(u), fid = '';
  if (i > 0) fid = sh.getRange(i, HEAD.length).getValue();
  if (fid) { try { DriveApp.getFileById(fid).setContent(json); } catch (e) { fid = ''; } }
  if (!fid) fid = folder_().createFile(u.id + '.json', json, 'application/json').getId();
  var s = u.summary || {};
  var row = [u.id, cell_(u.name), cell_(u.cls), s.level || '', s.pct || 0, s.done || 0, s.startConf || '', text_(s.diag), text_(s.q1), text_(s.q2), text_(s.final),
    text_(s.label), s.typing || 0, u.flyer ? new Date(u.flyer.at) : '', u.flyer ? u.flyer.features : '', u.flyer ? u.flyer.facts : '',
    u.mark ? u.mark.total : '', u.mark ? cell_(u.mark.comment || '') : '', (u.reviews || []).length, (u.received || []).length,
    Object.keys(u.badges || {}).length, u.journal ? u.journal.conf : '', new Date(u.created || Date.now()), new Date(), fid];
  var at = i > 0 ? i : sh.getLastRow() + 1; // new learners go on the next empty row (no appendRow: it re-parses "8/8" as a date)
  sh.getRange(at, SCORE_COLS[0] + 1, 1, SCORE_COLS.length).setNumberFormat('@'); // Plain text, so scores stay "8/8"
  sh.getRange(at, 1, 1, HEAD.length).setValues([row]);
}
function find_(name, cls) {
  var n = String(name || '').trim().toLowerCase(), c = String(cls || '').trim(), r = rows_();
  for (var i = 0; i < r.length; i++) {
    var rn = String(r[i][1]).replace(/^'/, '').trim().toLowerCase(), rc = String(r[i][2]).replace(/^'/, '').trim();
    if (rn === n && rc === c) return loadFile_(r[i][HEAD.length - 1]);
  }
  return null;
}
function upsert_(u) {
  if (!u || !u.id || !u.name) throw new Error('missing learner');
  var cur = load_(u.id);
  if (!cur) { var same = find_(u.name, u.cls); if (same) { cur = same; u.id = same.id; } }
  var m = cur ? merge_(cur, u) : u;
  m.summary = u.summary || m.summary;
  store_(m); return m;
}
function feedback_(to, review) { var u = load_(to); if (!u || !review) return false; u.received = u.received || []; if (!u.received.some(function (r) { return r.at === review.at && r.from === review.from; })) u.received.push(review); store_(u); return true; }
function flyers_(level, except) {
  return rows_().filter(function (r) { return r[13] && r[0] !== except && (!level || r[3] == level); })
    .map(function (r) { var u = loadFile_(r[HEAD.length - 1]); return u && u.flyer ? { id: u.id, name: u.name, cls: u.cls, flyer: { html: u.flyer.html } } : null; })
    .filter(function (x) { return x; });
}
function all_() {
  return rows_().map(function (r) {
    var o = {};
    HEAD.forEach(function (h, i) {
      var v = r[i];
      if (v instanceof Date) o[h] = SCORE_COLS.indexOf(i) >= 0 ? scoreFromDate_(v) : v.toISOString();
      else o[h] = typeof v === 'string' ? v.replace(/^'/, '') : v;
    });
    return o;
  });
}
// Run once from the editor after updating: rewrites every row from the learners' saved records.
function repair() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var n = 0, sh = sheet_();
    sh.getRange(2, SCORE_COLS[0] + 1, sh.getMaxRows() - 1, SCORE_COLS.length).setNumberFormat('@'); // whole score columns → Plain text
    rows_().forEach(function (r) { var u = loadFile_(r[HEAD.length - 1]); if (u) { store_(u); n++; } });
    Logger.log('Repaired ' + n + ' learner row(s).');
  } finally { lock.releaseLock(); }
}
function mark_(id, mark) { var u = load_(id); if (!u) throw new Error('learner not found'); u.mark = mark; store_(u); return u; }

/* ---------- merge two copies of a learner (from different computers) ---------- */
function merge_(a, b) {
  var m = JSON.parse(JSON.stringify(a)), k;
  m.name = b.name || a.name; m.cls = b.cls || a.cls; m.created = Math.min(a.created || Date.now(), b.created || Date.now());
  m.done = m.done || {}; for (k in (b.done || {})) m.done[k] = m.done[k] ? Math.min(m.done[k], b.done[k]) : b.done[k];
  m.badges = m.badges || {}; for (k in (b.badges || {})) m.badges[k] = m.badges[k] || b.badges[k];
  m.quiz = m.quiz || {}; for (k in (b.quiz || {})) { var x = m.quiz[k], y = b.quiz[k];
    if (!x) m.quiz[k] = y; else { var newer = (y.at || 0) > (x.at || 0) ? y : x; m.quiz[k] = JSON.parse(JSON.stringify(newer)); m.quiz[k].best = Math.max(x.best || 0, y.best || 0); m.quiz[k].attempts = Math.max(x.attempts || 0, y.attempts || 0); } }
  m.files = m.files || {}; for (k in (b.files || {})) if (!m.files[k] || (b.files[k].at || 0) > (m.files[k].at || 0)) m.files[k] = b.files[k];
  ['flyer', 'journal', 'mark'].forEach(function (f) { if (b[f] && (!m[f] || (b[f].at || 0) > (m[f].at || 0))) m[f] = b[f]; });
  var t = b.typing || {}; m.typing = m.typing || {}; m.typing.best = Math.max(m.typing.best || 0, t.best || 0); m.typing.good = Math.max(m.typing.good || 0, t.good || 0); m.typing.rounds = Math.max(m.typing.rounds || 0, t.rounds || 0);
  ['reviews', 'received'].forEach(function (f) { var seen = {}; m[f] = (a[f] || []).concat(b[f] || []).filter(function (r) { var id = (r.at || '') + '|' + (r.from || r.to || ''); if (seen[id]) return false; seen[id] = 1; return true; }); });
  ['t1', 't2'].forEach(function (f) { if (b[f]) { m[f] = m[f] || {}; for (var q in b[f]) m[f][q] = m[f][q] || b[f][q]; } });
  return m;
}
