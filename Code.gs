/**
 * Time Register — Apps Script API (Google Sheets as database).
 * Bound to the spreadsheet: Extensions > Apps Script. Run setup() once, type the admin's password in the Employees sheet,
 * then deploy as a web app (Execute as: Me, Access: Anyone). The page lives on GitHub Pages.
 * Every action except login needs a signed session token.
 */
const TZ = 'Europe/Copenhagen';
const SH = { LOG: 'Attendance Logs', EMP: 'Employees', AUD: 'Audit Log', HOL: 'Holidays', CASH: 'Cash Closures', TASK: 'Tasks', SCH: 'Schedule', PAY: 'Payments', SET: 'Settings' };
const LOG_HEAD = ['Record ID', 'Employee Name', 'Event Date', 'Event Time', 'Event Type', 'Entry Source', 'Created At', 'Employee Email', 'Instant (UTC)', 'Status'];
const EMP_HEAD = ['Employee ID', 'Employee Name', 'Login Identifier', 'Role', 'Active', 'Password'];
const HOL_HEAD = ['Holiday ID', 'Date', 'Employee', 'Label', 'Created By', 'Created At', 'Status'];
// Denominations in øre, highest first: notes 1000/500/200/100/50 kr, coins 20/10/5/2/1 kr and 50 øre.
const DENOMS = [100000, 50000, 20000, 10000, 5000, 2000, 1000, 500, 200, 100, 50];
const CASH_HEAD = ['Closure ID', 'Closure Date', 'Closure Time', 'Instant (UTC)', 'Recorded By', 'Employee Email',
  '1000 kr', '500 kr', '200 kr', '100 kr', '50 kr', '20 kr', '10 kr', '5 kr', '2 kr', '1 kr', '50 øre',
  'Total (DKK)', 'Notes', 'Created At', 'Status'];
const PAY_HEAD = ['Payment ID', 'Employee', 'From Date', 'To Date', 'Hours', 'Per Hour (DKK)', 'Amount (DKK)', 'Status of Payment', 'Paid On', 'Created By', 'Created At', 'Updated At'];
const SET_HEAD = ['Key', 'Value'];
const DEFAULT_RATE = 80;
const TASK_HEAD = ['Task ID', 'Name', 'Color', 'Created By', 'Created At', 'Status'];
const SCH_HEAD = ['Entry ID', 'Employee Email', 'Employee', 'Date', 'Start', 'End', 'Task ID', 'Notes', 'Created By', 'Created At', 'Updated At', 'Status'];
const AUD_HEAD = ['Audit ID', 'Record ID', 'Employee Affected', 'Action', 'Previous Value', 'Updated Value', 'Changed By', 'Changed At', 'Reason'];

/* ---------- Setup ---------- */

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this script from inside the spreadsheet (Extensions > Apps Script).');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());
  if (!props.getProperty('SECRET')) props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  ensureSheet_(ss, SH.LOG, LOG_HEAD);
  ensureSheet_(ss, SH.EMP, EMP_HEAD);
  ensureSheet_(ss, SH.AUD, AUD_HEAD);
  ensureSheet_(ss, SH.HOL, HOL_HEAD);
  cashSheet_();
  lazy_(SH.TASK, TASK_HEAD);
  lazy_(SH.SCH, SCH_HEAD);
  const emp = ss.getSheetByName(SH.EMP);
  if (emp.getMaxColumns() >= 7) emp.getRange(1, 7, emp.getMaxRows(), 1).clearContent(); // old PIN Salt column
  if (emp.getLastRow() < 2) {
    emp.getRange(2, 1, 1, 6).setValues([['E001', 'Admin', 'admin', 'Administrator', 'Yes', '']]);
  }
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
}

function ensureSheet_(ss, name, head) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  sh.setFrozenRows(1);
  // Plain text, so Sheets never turns 011026 into 11026 or 08:45 into a time value.
  sh.getRange(2, 1, sh.getMaxRows() - 1, head.length).setNumberFormat('@');
}

/* ---------- Web endpoint ---------- */

const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function doGet() { return json_({ ok: true, data: 'Time Register API is running.' }); }

function doPost(e) {
  try {
    const p = JSON.parse((e.postData && e.postData.contents) || '{}');
    const handler = ACTIONS_[p.action];
    if (!handler) throw new Error('Unknown action.');
    if (p.action !== 'login') {
      const u = userKey_(userFromToken_(p.token));
      const row = employeeRows_().find(x => x.username === u);
      if (!row || !row.active) throw new Error('SESSION');
      CTX_ME = publicUser_(row);
    }
    return json_({ ok: true, data: handler(p) });
  } catch (err) {
    if (err.message === 'SESSION') return json_({ ok: false, code: 'SESSION', error: 'Your session has expired. Sign in again.' });
    return json_({ ok: false, error: err.message });
  }
}

const ACTIONS_ = {
  login: p => api_login(p),
  bootstrap: () => api_bootstrap(),
  status: () => api_status(),
  punch: p => api_punch(p.type),
  dayEvents: p => api_dayEvents(p.email, p.ymd),
  saveManual: p => api_saveManual(p),
  saveBulk: p => api_saveBulk(p),
  listHolidays: p => api_listHolidays(p),
  saveHolidays: p => api_saveHolidays(p),
  removeHolidays: p => api_removeHolidays(p),
  saveCash: p => api_saveCash(p),
  listTasks: p => api_listTasks(p),
  saveTask: p => api_saveTask(p),
  schedule: p => api_schedule(p),
  saveScheduleEntry: p => api_saveScheduleEntry(p),
  deleteScheduleEntry: p => api_deleteScheduleEntry(p),
  scheduleToTime: p => api_scheduleToTime(p),
  listCash: p => api_listCash(p),
  voidCash: p => api_voidCash(p),
  updateEvent: p => api_updateEvent(p),
  deleteEvent: p => api_deleteEvent(p),
  report: p => api_report(p),
  saveRate: p => api_saveRate(p),
  listPayments: () => api_listPayments(),
  previewPayment: p => api_previewPayment(p),
  savePayment: p => api_savePayment(p),
  changePin: p => api_changePin(p),
  listEmployees: () => api_listEmployees(),
  addEmployee: p => api_addEmployee(p),
  setPin: p => api_setPin(p),
  setActive: p => api_setActive(p)
};

/* ---------- Helpers ---------- */

function sheet_(name) {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Setup has not been run. Run setup() once from the Apps Script editor.');
  const sh = SpreadsheetApp.openById(id).getSheetByName(name);
  if (!sh) throw new Error('Missing sheet: ' + name);
  return sh;
}

function values_(name, cols) {
  const sh = sheet_(name);
  const n = sh.getLastRow() - 1;
  return n < 1 ? [] : sh.getRange(2, 1, n, cols).getValues();
}

function appendRows_(name, rows) {
  const sh = sheet_(name);
  const start = sh.getLastRow() + 1;
  const last = start + rows.length - 1;
  if (last > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), last - sh.getMaxRows() + 200);
  const rg = sh.getRange(start, 1, rows.length, rows[0].length);
  rg.setNumberFormat('@');
  rg.setValues(rows);
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

const fmtDate_ = d => Utilities.formatDate(d, TZ, 'ddMMyy');
const fmtTime_ = d => Utilities.formatDate(d, TZ, 'HH:mm');
const ymd_ = t => Utilities.formatDate(new Date(t), TZ, 'yyyy-MM-dd');
const dmy_ = ymd => ymd.slice(8, 10) + '/' + ymd.slice(5, 7) + '/' + ymd.slice(0, 4);
const when_ = e => Utilities.formatDate(new Date(e.t), TZ, 'dd/MM HH:mm');
const cmp_ = (a, b) => a.t - b.t || (a.type === b.type ? 0 : (a.type === 'Check In' ? -1 : 1));

function fmtDur_(ms) {
  const m = Math.round(ms / 60000);
  return Math.floor(m / 60) + 'h ' + ('0' + (m % 60)).slice(-2) + 'm';
}

/** Local Copenhagen date + time -> Date. Handles daylight saving; rejects times that do not exist. */
function parseLocal_(ymd, hm) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ymd || '') || !/^\d{2}:\d{2}$/.test(hm || '')) throw new Error('Enter a valid date and time.');
  const d = Utilities.parseDate(ymd + ' ' + hm, TZ, 'yyyy-MM-dd HH:mm');
  if (Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm') !== ymd + ' ' + hm) {
    throw new Error(hm + ' on ' + dmy_(ymd) + ' does not exist (clocks change that night). Pick another time.');
  }
  return d;
}

function noFuture_(d) {
  if (d.getTime() > Date.now() + 60000) throw new Error('You cannot register a time in the future.');
}

function need_(reason) {
  const r = String(reason || '').trim();
  if (!r) throw new Error('Enter a reason for the correction.');
  return r;
}

/* ---------- Identity: username + PIN, signed session token ---------- */

const SESSION_DAYS = 7, MAX_FAILS = 5, LOCK_SECONDS = 900;
let CTX_ME = null;

const userKey_ = u => String(u || '').trim().toLowerCase();

function checkPinFormat_(pin) {
  const v = String(pin || '').trim();
  if (v.length < 4 || v.length > 40) throw new Error('A password must be 4 to 40 characters.');
}

function sign_(s) {
  const secret = PropertiesService.getScriptProperties().getProperty('SECRET');
  if (!secret) throw new Error('Setup has not been run. Run setup() once from the Apps Script editor.');
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, secret));
}

function makeToken_(username) {
  const b = Utilities.base64EncodeWebSafe(username + '|' + (Date.now() + SESSION_DAYS * 86400000));
  return b + '.' + sign_(b);
}

function userFromToken_(tok) {
  const parts = String(tok || '').split('.');
  if (parts.length !== 2 || sign_(parts[0]) !== parts[1]) throw new Error('SESSION');
  const bits = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString().split('|');
  if (Date.now() > Number(bits[1])) throw new Error('SESSION');
  return bits[0];
}

function employeeRows_() {
  const sh = sheet_(SH.EMP);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 6).getValues().map((r, i) => ({
    row: i + 2, id: r[0], name: r[1], username: userKey_(r[2]), role: String(r[3]).trim(),
    active: String(r[4]).trim().toLowerCase() === 'yes', pin: String(r[5]).trim()
  }));
}

const publicUser_ = e => ({ id: e.id, name: e.name, email: e.username, admin: e.role.toLowerCase() === 'administrator' });

function me_() {
  if (!CTX_ME) throw new Error('SESSION');
  return CTX_ME;
}

function employees_() {
  return employeeRows_().filter(e => e.active).map(e => ({ id: e.id, name: e.name, email: e.username }));
}

function api_login(p) {
  const u = userKey_(p.username);
  const cache = CacheService.getScriptCache();
  const key = 'fail:' + u;
  if (Number(cache.get(key) || 0) >= MAX_FAILS) throw new Error('Too many wrong attempts. Try again in 15 minutes.');
  const e = employeeRows_().find(x => x.username === u);
  const ok = e && e.active && e.pin && String(p.pin || '').trim() === e.pin;
  if (!ok) {
    cache.put(key, String(Number(cache.get(key) || 0) + 1), LOCK_SECONDS);
    throw new Error('Wrong username or password.');
  }
  cache.remove(key);
  return { token: makeToken_(u), user: publicUser_(e) };
}

function requireAdmin_() {
  const me = me_();
  if (!me.admin) throw new Error('Only administrators can do this.');
  return me;
}

function writePin_(row, pin) {
  const cell = sheet_(SH.EMP).getRange(row, 6);
  cell.setNumberFormat('@');
  cell.setValue(String(pin).trim());
}

function addEmployee_(name, username, role, pin, allowExisting) {
  const u = userKey_(username);
  if (!String(name || '').trim()) throw new Error('Enter a name.');
  if (!/^[a-z0-9._@+-]{2,60}$/.test(u)) throw new Error('Username: 2 to 60 characters, using letters, digits and . _ @ + -');
  checkPinFormat_(pin);
  const r = String(role).toLowerCase() === 'administrator' ? 'Administrator' : 'Employee';
  const ex = employeeRows_().find(x => x.username === u);
  if (ex) {
    if (!allowExisting) throw new Error('That username is already in use.');
    sheet_(SH.EMP).getRange(ex.row, 2, 1, 5).setValues([[String(name).trim(), u, r, 'Yes', String(pin).trim()]]);
    return;
  }
  const n = employeeRows_().length + 1;
  appendRows_(SH.EMP, [['E' + ('00' + n).slice(-3), String(name).trim(), u, r, 'Yes', String(pin).trim()]]);
}

function api_changePin(p) {
  const me = me_();
  checkPinFormat_(p.newPin);
  return locked_(() => {
    const e = employeeRows_().find(x => x.username === me.email);
    if (!e || String(p.oldPin || '').trim() !== e.pin) throw new Error('Your current password is wrong.');
    writePin_(e.row, p.newPin);
    return 'Password changed.';
  });
}

function api_listEmployees() {
  requireAdmin_();
  return employeeRows_().map(e => ({ id: e.id, name: e.name, email: e.username, role: e.role, active: e.active, hasPin: !!e.pin }));
}

function api_addEmployee(p) {
  requireAdmin_();
  return locked_(() => { addEmployee_(p.name, p.email, p.role, p.pin, false); return 'Employee added.'; });
}

function api_setPin(p) {
  requireAdmin_();
  checkPinFormat_(p.pin);
  return locked_(() => {
    const e = employeeRows_().find(x => x.username === userKey_(p.email));
    if (!e) throw new Error('Unknown employee.');
    writePin_(e.row, p.pin);
    return 'Password reset for ' + e.name + '.';
  });
}

function api_setActive(p) {
  const me = requireAdmin_();
  return locked_(() => {
    const e = employeeRows_().find(x => x.username === userKey_(p.email));
    if (!e) throw new Error('Unknown employee.');
    if (e.username === me.email && !p.active) throw new Error('You cannot deactivate your own account.');
    sheet_(SH.EMP).getRange(e.row, 5).setValue(p.active ? 'Yes' : 'No');
    return e.name + (p.active ? ' is active.' : ' is deactivated.');
  });
}

function assertOwn_(me, email) {
  if (!me.admin && email !== me.email) throw new Error('You can only change your own records.');
}

function target_(me, email) {
  const e = String(email || me.email).trim().toLowerCase();
  assertOwn_(me, e);
  const t = employees_().find(x => x.email === e);
  if (!t) throw new Error('Unknown employee.');
  return t;
}

/* ---------- Data access ---------- */

function events_() {
  const sh = sheet_(SH.LOG);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 10).getValues().map((r, i) => ({
    row: i + 2, id: r[0], name: r[1], date: r[2], time: r[3], type: r[4], source: r[5],
    email: String(r[7]).toLowerCase(), t: new Date(r[8]).getTime(), status: r[9]
  })).filter(e => e.status === 'Active' && !isNaN(e.t));
}

function newEvent_(person, type, d, source) {
  return { id: 'EV-' + Utilities.getUuid().slice(0, 8).toUpperCase(), name: person.name, email: person.email, type: type, d: d, source: source };
}

function writeEvents_(list) {
  const created = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  appendRows_(SH.LOG, list.map(e => [e.id, e.name, fmtDate_(e.d), fmtTime_(e.d), e.type, e.source, created, e.email, e.d.toISOString(), 'Active']));
}

function audit_(recordId, name, action, prev, upd, by, reason) {
  appendRows_(SH.AUD, [[
    'AU-' + Utilities.getUuid().slice(0, 8).toUpperCase(), recordId, name, action, prev, upd, by,
    Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), reason
  ]]);
}

/** After adding/moving events, every changed event must sit next to events of the opposite type. */
function checkSequence_(all, email, news, ignoreIds) {
  const list = all.filter(e => e.email === email && ignoreIds.indexOf(e.id) < 0)
    .map(e => ({ id: e.id, type: e.type, t: e.t, isNew: false }));
  news.forEach(n => list.push({ id: n.id, type: n.type, t: n.t, isNew: true }));
  list.sort(cmp_);
  list.forEach((cur, i) => {
    if (!cur.isNew) return;
    [list[i - 1], list[i + 1]].forEach(nb => {
      if (nb && nb.type === cur.type) {
        throw new Error('There is already a ' + cur.type + ' next to ' + Utilities.formatDate(new Date(nb.t), TZ, 'dd/MM HH:mm') +
          '. Entries must alternate between check-in and check-out.');
      }
    });
  });
}

function status_(email) {
  const mine = events_().filter(e => e.email === email).sort(cmp_);
  const last = mine[mine.length - 1];
  if (!last) return { state: 'none', todayMs: 0 };
  const today = ymd_(Date.now());
  let todayMs = 0, open = null;
  mine.forEach(e => {
    if (e.type === 'Check In') open = e;
    else if (open) { if (ymd_(open.t) === today) todayMs += e.t - open.t; open = null; }
  });
  return {
    state: last.type === 'Check In' ? 'in' : 'out', lastType: last.type,
    lastDate: Utilities.formatDate(new Date(last.t), TZ, 'dd/MM/yyyy'), lastTime: fmtTime_(new Date(last.t)),
    sinceMs: last.t, todayMs: todayMs
  };
}

/* ---------- API (called from the page) ---------- */

function api_bootstrap() {
  const me = me_();
  return {
    user: me, nowMs: Date.now(), status: status_(me.email),
    employees: me.admin ? employees_() : []
  };
}

function api_status() {
  const me = me_();
  return { nowMs: Date.now(), status: status_(me.email) };
}

function api_punch(type) {
  if (type !== 'Check In' && type !== 'Check Out') throw new Error('Unknown action.');
  const me = me_();
  return locked_(() => {
    const now = new Date(Math.floor(Date.now() / 60000) * 60000);
    const mine = events_().filter(e => e.email === me.email).sort(cmp_);
    const last = mine[mine.length - 1];
    if (type === 'Check In' && last && last.type === 'Check In') {
      throw new Error('You have been checked in since ' + when_(last) + '. Check out first, or add the missing check-out under Manual entry.');
    }
    if (type === 'Check Out' && (!last || last.type === 'Check Out')) {
      throw new Error('You are not checked in. Check in first, or add the missing check-in under Manual entry.');
    }
    if (last && now.getTime() < last.t) throw new Error('A later registration already exists. Correct it under Manual entry.');
    writeEvents_([newEvent_(me, type, now, 'Automatic')]);
    SpreadsheetApp.flush();
    return {
      message: 'You checked ' + (type === 'Check In' ? 'in' : 'out') + ' successfully at ' + fmtTime_(now) + '.',
      status: status_(me.email)
    };
  });
}

function api_dayEvents(email, ymd) {
  const me = me_();
  const t = target_(me, email);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ymd || '')) throw new Error('Choose a valid date.');
  return events_().filter(e => e.email === t.email && ymd_(e.t) === ymd).sort(cmp_)
    .map(e => ({ id: e.id, type: e.type, ymd: ymd_(e.t), time: fmtTime_(new Date(e.t)), source: e.source }));
}

/** Add a missed check-in and/or check-out (each optional). */
function api_saveManual(p) {
  const me = me_();
  const t = target_(me, p.email);
  const reason = need_(p.reason);
  return locked_(() => {
    const news = [];
    if (p.inTime) news.push(newEvent_(t, 'Check In', parseLocal_(p.inDate, p.inTime), 'Manual'));
    if (p.outTime) news.push(newEvent_(t, 'Check Out', parseLocal_(p.outDate, p.outTime), 'Manual'));
    if (!news.length) throw new Error('Enter a check-in time, a check-out time, or both.');
    if (news.length === 2 && news[1].d.getTime() <= news[0].d.getTime()) throw new Error('Check-out must be after check-in.');
    news.forEach(n => noFuture_(n.d));
    checkSequence_(events_(), t.email, news.map(n => ({ id: n.id, type: n.type, t: n.d.getTime() })), []);
    writeEvents_(news);
    news.forEach(n => audit_(n.id, t.name, 'Add', '', n.type + ' ' + fmtDate_(n.d) + ' ' + fmtTime_(n.d), me.email, reason));
    SpreadsheetApp.flush();
    return 'Saved ' + news.length + (news.length === 1 ? ' entry.' : ' entries.');
  });
}

function api_updateEvent(p) {
  const me = me_();
  const reason = need_(p.reason);
  return locked_(() => {
    const all = events_();
    const ev = all.find(e => e.id === p.id);
    if (!ev) throw new Error('Record not found.');
    assertOwn_(me, ev.email);
    const d = parseLocal_(p.date, p.time);
    noFuture_(d);
    if (d.getTime() === ev.t) throw new Error('Nothing changed.');
    checkSequence_(all, ev.email, [{ id: ev.id, type: ev.type, t: d.getTime() }], [ev.id]);
    const sh = sheet_(SH.LOG);
    sh.getRange(ev.row, 3, 1, 4).setValues([[fmtDate_(d), fmtTime_(d), ev.type, ev.source === 'Automatic' ? 'Edited' : ev.source]]);
    sh.getRange(ev.row, 9).setValue(d.toISOString());
    audit_(ev.id, ev.name, 'Edit', ev.type + ' ' + ev.date + ' ' + ev.time, ev.type + ' ' + fmtDate_(d) + ' ' + fmtTime_(d), me.email, reason);
    SpreadsheetApp.flush();
    return 'Entry updated.';
  });
}

function api_deleteEvent(p) {
  const me = me_();
  const reason = need_(p.reason);
  return locked_(() => {
    const ev = events_().find(e => e.id === p.id);
    if (!ev) throw new Error('Record not found.');
    assertOwn_(me, ev.email);
    sheet_(SH.LOG).getRange(ev.row, 10).setValue('Deleted');
    audit_(ev.id, ev.name, 'Delete', ev.type + ' ' + ev.date + ' ' + ev.time, '', me.email, reason);
    SpreadsheetApp.flush();
    return 'Entry deleted. The original stays in the sheet marked Deleted.';
  });
}


/* ---------- Several days at once ---------- */

/** rows: [{ ymd, inTime, outTime }]. All-or-nothing: if one day is invalid nothing is saved. */
function api_saveBulk(p) {
  const me = me_();
  const t = target_(me, p.email);
  const reason = need_(p.reason);
  const rows = Array.isArray(p.rows) ? p.rows : [];
  if (!rows.length) throw new Error('Add at least one day.');
  if (rows.length > 62) throw new Error('You can save up to 62 days at a time.');
  return locked_(() => {
    const all = events_();
    const seen = {}, news = [];
    let skipped = 0;
    rows.forEach(r => {
      const ymd = String(r.ymd || '');
      if (seen[ymd]) throw new Error('The date ' + dmy_(ymd) + ' appears twice.');
      seen[ymd] = true;
      if (!r.inTime || !r.outTime) throw new Error('Enter a start and an end time for ' + dmy_(ymd) + '.');
      const a = parseLocal_(ymd, r.inTime), b = parseLocal_(ymd, r.outTime);
      if (b.getTime() <= a.getTime()) throw new Error('The end time must be after the start time on ' + dmy_(ymd) + '.');
      noFuture_(a); noFuture_(b);
      if (p.skipExisting && all.some(e => e.email === t.email && ymd_(e.t) === ymd)) { skipped++; return; }
      news.push(newEvent_(t, 'Check In', a, 'Manual'), newEvent_(t, 'Check Out', b, 'Manual'));
    });
    if (!news.length) throw new Error('Nothing to save: every selected day already has entries.');
    checkSequence_(all, t.email, news.map(n => ({ id: n.id, type: n.type, t: n.d.getTime() })), []);
    writeEvents_(news);
    news.forEach(n => audit_(n.id, t.name, 'Add', '', n.type + ' ' + fmtDate_(n.d) + ' ' + fmtTime_(n.d), me.email, reason + ' (several days)'));
    SpreadsheetApp.flush();
    const days = news.length / 2;
    return 'Saved ' + days + (days === 1 ? ' day.' : ' days.') + (skipped ? ' Skipped ' + skipped + (skipped === 1 ? ' day that already had entries.' : ' days that already had entries.') : '');
  });
}

/* ---------- Holidays ---------- */

function holSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Setup has not been run. Run setup() once from the Apps Script editor.');
  const ss = SpreadsheetApp.openById(id);
  if (!ss.getSheetByName(SH.HOL)) ensureSheet_(ss, SH.HOL, HOL_HEAD); // created on first use, no need to re-run setup
  return ss.getSheetByName(SH.HOL);
}

function holidays_() {
  const sh = holSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 7).getValues().map((r, i) => ({
    row: i + 2, id: r[0], ymd: r[1] instanceof Date ? Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd') : String(r[1]).trim(),
    scope: String(r[2]).trim().toLowerCase(), label: String(r[3]), status: r[6]
  })).filter(h => h.status === 'Active' && /^\d{4}-\d{2}-\d{2}$/.test(h.ymd));
}

function api_listHolidays(p) {
  const me = me_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(p.from || '') || !/^\d{4}-\d{2}-\d{2}$/.test(p.to || '')) throw new Error('Choose a valid From and To date.');
  const names = {};
  employees_().forEach(e => names[e.email] = e.name);
  return holidays_().filter(h => h.ymd >= p.from && h.ymd <= p.to && (me.admin || h.scope === 'all' || h.scope === me.email))
    .sort((a, b) => a.ymd < b.ymd ? -1 : a.ymd > b.ymd ? 1 : 0)
    .map(h => ({ id: h.id, ymd: h.ymd, date: dmy_(h.ymd), scope: h.scope, scopeName: h.scope === 'all' ? 'All employees' : (names[h.scope] || h.scope), label: h.label }));
}

function api_saveHolidays(p) {
  const me = requireAdmin_();
  const dates = Array.isArray(p.dates) ? p.dates : [];
  if (!dates.length) throw new Error('Select at least one day.');
  if (dates.length > 366) throw new Error('You can mark up to 366 days at a time.');
  const scope = String(p.scope || 'all').trim().toLowerCase();
  const person = scope === 'all' ? null : employees_().find(e => e.email === scope);
  if (scope !== 'all' && !person) throw new Error('Unknown employee.');
  const label = String(p.label || 'Holiday').trim().slice(0, 60) || 'Holiday';
  return locked_(() => {
    const have = holidays_();
    const created = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    const rows = [];
    let dup = 0;
    Array.from(new Set(dates.map(String))).forEach(ymd => {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(ymd)) throw new Error('Invalid date: ' + ymd);
      if (have.some(h => h.ymd === ymd && (h.scope === 'all' || h.scope === scope))) { dup++; return; }
      rows.push(['HD-' + Utilities.getUuid().slice(0, 8).toUpperCase(), ymd, scope, label, me.email, created, 'Active']);
    });
    if (!rows.length) throw new Error('Those days are already marked as holidays.');
    holSheet_();
    appendRows_(SH.HOL, rows);
    rows.forEach(r => audit_(r[0], scope === 'all' ? 'All employees' : person.name, 'Holiday add', '', r[1] + ' ' + label, me.email, 'Marked as holiday'));
    SpreadsheetApp.flush();
    return 'Marked ' + rows.length + (rows.length === 1 ? ' day' : ' days') + ' as holiday' + (dup ? ' (' + dup + ' already marked).' : '.');
  });
}

function api_removeHolidays(p) {
  const me = requireAdmin_();
  const ids = Array.isArray(p.ids) ? p.ids.map(String) : [];
  if (!ids.length) throw new Error('Nothing to remove.');
  return locked_(() => {
    const hits = holidays_().filter(h => ids.indexOf(h.id) >= 0);
    if (!hits.length) throw new Error('Holiday not found.');
    const sh = holSheet_();
    hits.forEach(h => {
      sh.getRange(h.row, 7).setValue('Removed');
      audit_(h.id, h.scope, 'Holiday remove', h.ymd + ' ' + h.label, '', me.email, 'Holiday removed');
    });
    SpreadsheetApp.flush();
    return 'Removed ' + hits.length + (hits.length === 1 ? ' holiday.' : ' holidays.');
  });
}


/* ---------- Cash closure ---------- */

function cashSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Setup has not been run. Run setup() once from the Apps Script editor.');
  const ss = SpreadsheetApp.openById(id);
  let sh = ss.getSheetByName(SH.CASH);
  if (!sh) { // created on first use, no need to re-run setup
    sh = ss.insertSheet(SH.CASH);
    sh.getRange(1, 1, 1, CASH_HEAD.length).setValues([CASH_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    const n = Math.max(1, sh.getMaxRows() - 1);
    sh.getRange(2, 1, n, 6).setNumberFormat('@');                // id, date, time, instant, names stay text
    sh.getRange(2, 18, n, 1).setNumberFormat('#,##0.00');        // total stays a real number
    sh.getRange(2, 19, n, 3).setNumberFormat('@');
  }
  return sh;
}

function cashRows_() {
  const sh = cashSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, CASH_HEAD.length).getValues().map((r, i) => ({
    row: i + 2, id: r[0],
    ymd: r[1] instanceof Date ? Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd') : String(r[1]).trim(),
    time: r[2] instanceof Date ? Utilities.formatDate(r[2], TZ, 'HH:mm') : String(r[2]).trim(),
    by: r[4], email: String(r[5]).toLowerCase(),
    counts: DENOMS.map((d, k) => Number(r[6 + k]) || 0),
    totalOre: DENOMS.reduce((s, d, k) => s + (Number(r[6 + k]) || 0) * d, 0),
    notes: String(r[18] || ''), status: String(r[20])
  })).filter(c => c.id && /^\d{4}-\d{2}-\d{2}$/.test(c.ymd));
}

const koreText_ = ore => (ore / 100).toFixed(2).replace('.', ',') + ' kr';

/** counts = number of 1000, 500, 200, 100, 50, 20, 10, 5, 2, 1 kr and 50 øre pieces (same order as DENOMS). */
function api_saveCash(p) {
  const me = me_();
  const counts = Array.isArray(p.counts) ? p.counts : [];
  if (counts.length !== DENOMS.length) throw new Error('Enter the number of each note and coin.');
  const n = counts.map(c => {
    const v = Number(c === '' || c == null ? 0 : c);
    if (!isFinite(v) || v < 0 || Math.floor(v) !== v || v > 100000) throw new Error('Counts must be whole numbers from 0 to 100000.');
    return v;
  });
  const totalOre = n.reduce((s, c, k) => s + c * DENOMS[k], 0);
  if (totalOre <= 0) throw new Error('Enter at least one note or coin.');
  const d = parseLocal_(p.date, p.time);
  noFuture_(d);
  return locked_(() => {
    const dup = cashRows_().find(c => c.status === 'Active' && c.ymd === p.date);
    if (dup) throw new Error('A cash closure for ' + dmy_(p.date) + ' already exists (' + koreText_(dup.totalOre) + ', recorded by ' + dup.by + '). Void it first if it was wrong.');
    const sh = cashSheet_();
    const id = 'CC-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    const row = [id, p.date, fmtTime_(d), d.toISOString(), me.name, me.email].concat(n)
      .concat([totalOre / 100, String(p.notes || '').slice(0, 500), Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), 'Active']);
    const r = sh.getLastRow() + 1;
    if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
    sh.getRange(r, 1, 1, row.length).setValues([row]);
    audit_(id, me.name, 'Cash closure add', '', dmy_(p.date) + ' ' + fmtTime_(d) + ' total ' + koreText_(totalOre), me.email, 'Cash closure');
    SpreadsheetApp.flush();
    return 'Cash closure saved. Closing cash balance: ' + koreText_(totalOre) + '.';
  });
}

function api_listCash(p) {
  const me = me_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(p.from || '') || !/^\d{4}-\d{2}-\d{2}$/.test(p.to || '')) throw new Error('Choose a valid From and To date.');
  return cashRows_().filter(c => c.status === 'Active' && c.ymd >= p.from && c.ymd <= p.to && (me.admin || c.email === me.email))
    .sort((a, b) => (a.ymd + a.time) < (b.ymd + b.time) ? 1 : -1)
    .map(c => ({ id: c.id, ymd: c.ymd, date: dmy_(c.ymd), time: c.time, by: c.by, counts: c.counts, totalOre: c.totalOre, notes: c.notes }));
}

function api_voidCash(p) {
  const me = me_();
  const reason = need_(p.reason);
  return locked_(() => {
    const c = cashRows_().find(x => x.id === p.id && x.status === 'Active');
    if (!c) throw new Error('Cash closure not found.');
    if (!me.admin && c.email !== me.email) throw new Error('You can only void your own cash closures.');
    cashSheet_().getRange(c.row, 21).setValue('Voided');
    audit_(c.id, c.by, 'Cash closure void', dmy_(c.ymd) + ' ' + c.time + ' total ' + koreText_(c.totalOre), '', me.email, reason);
    SpreadsheetApp.flush();
    return 'Cash closure voided. The original stays in the sheet marked Voided.';
  });
}


/* ---------- Upcoming schedule: tasks + planned hours ---------- */

/** Sheet that is created on first use (all cells plain text), so setup() does not have to be re-run. */
function lazy_(name, head) {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Setup has not been run. Run setup() once from the Apps Script editor.');
  const ss = SpreadsheetApp.openById(id);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), head.length).setNumberFormat('@');
  }
  return sh;
}
function rowsOf_(name, head) {
  const sh = lazy_(name, head);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, head.length).getValues().map((r, i) => {
    const o = { _row: i + 2 };
    head.forEach((h, k) => o[h] = String(r[k] == null ? '' : r[k]).trim());
    return o;
  });
}
function appendLazy_(name, head, row) {
  const sh = lazy_(name, head);
  const r = sh.getLastRow() + 1;
  if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
  sh.getRange(r, 1, 1, row.length).setValues([row]);
}
const hmMin_ = x => Number(x.slice(0, 2)) * 60 + Number(x.slice(3, 5));
const nowTxt_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');

function api_listTasks() {
  me_();
  return rowsOf_(SH.TASK, TASK_HEAD).filter(t => t.Status === 'Active')
    .map(t => ({ id: t['Task ID'], name: t.Name, color: Number(t.Color) || 0 }))
    .sort((a, b) => a.name.toLowerCase() < b.name.toLowerCase() ? -1 : 1);
}

/** Creates a task (or returns the existing one with the same name). */
function api_saveTask(p) {
  const me = me_();
  const name = String(p.name || '').trim().slice(0, 60);
  if (!name) throw new Error('Enter a task name.');
  return locked_(() => {
    const all = rowsOf_(SH.TASK, TASK_HEAD);
    const ex = all.find(t => t.Status === 'Active' && t.Name.toLowerCase() === name.toLowerCase());
    if (ex) return { id: ex['Task ID'], name: ex.Name, color: Number(ex.Color) || 0 };
    const id = 'TK-' + Utilities.getUuid().slice(0, 8).toUpperCase(), color = all.length % 8;
    appendLazy_(SH.TASK, TASK_HEAD, [id, name, String(color), me.email, nowTxt_(), 'Active']);
    audit_(id, name, 'Task add', '', name, me.email, 'Schedule');
    SpreadsheetApp.flush();
    return { id: id, name: name, color: color };
  });
}

/** Planned entries and holidays for one employee between from and to (administrators can pick the employee). */
function api_schedule(p) {
  const me = me_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(p.from || '') || !/^\d{4}-\d{2}-\d{2}$/.test(p.to || '')) throw new Error('Choose a valid date range.');
  const email = me.admin ? String(p.email || me.email).trim().toLowerCase() : me.email;
  const entries = rowsOf_(SH.SCH, SCH_HEAD)
    .filter(e => e.Status !== 'Deleted' && e['Employee Email'].toLowerCase() === email && e.Date >= p.from && e.Date <= p.to)
    .map(e => ({ id: e['Entry ID'], email: email, ymd: e.Date, start: e.Start, end: e.End, taskId: e['Task ID'], notes: e.Notes, status: e.Status }));
  const holidays = holidays_().filter(h => h.ymd >= p.from && h.ymd <= p.to && (h.scope === 'all' || h.scope === email))
    .map(h => ({ ymd: h.ymd, label: h.label }));
  return { entries: entries, holidays: holidays };
}

/** Create (no id) or update (id) a planned entry. Planned entries of one person may not overlap. */
function api_saveScheduleEntry(p) {
  const me = me_();
  const t = target_(me, p.email);
  const ymd = String(p.ymd || ''), s = String(p.start || ''), e = String(p.end || '');
  const okTime = x => /^([01]\d|2[0-3]):[0-5]\d$/.test(x);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ymd)) throw new Error('Choose a valid date.');
  if (!okTime(s) || !okTime(e)) throw new Error('Enter a valid start and end time.');
  if (hmMin_(e) <= hmMin_(s)) throw new Error('The end time must be after the start time.');
  const taskId = String(p.taskId || '').trim(), notes = String(p.notes || '').slice(0, 300);
  return locked_(() => {
    if (taskId && !rowsOf_(SH.TASK, TASK_HEAD).some(x => x['Task ID'] === taskId && x.Status === 'Active')) throw new Error('That task no longer exists.');
    const all = rowsOf_(SH.SCH, SCH_HEAD);
    let cur = null;
    if (p.id) {
      cur = all.find(x => x['Entry ID'] === p.id && x.Status !== 'Deleted');
      if (!cur) throw new Error('Entry not found.');
      if (!me.admin && cur['Employee Email'].toLowerCase() !== me.email) throw new Error('You can only change your own schedule.');
      if (cur.Status === 'Registered') throw new Error('This entry is already registered as worked time. Change the time entries instead.');
    }
    const owner = cur ? cur['Employee Email'].toLowerCase() : t.email;
    const clash = all.find(x => x.Status !== 'Deleted' && x['Employee Email'].toLowerCase() === owner && x.Date === ymd &&
      x['Entry ID'] !== p.id && hmMin_(x.Start) < hmMin_(e) && hmMin_(x.End) > hmMin_(s));
    if (clash) throw new Error('This overlaps with ' + clash.Start + '–' + clash.End + ' on ' + dmy_(ymd) + '. Change the times or edit that entry.');
    if (cur) {
      const sh = lazy_(SH.SCH, SCH_HEAD);
      sh.getRange(cur._row, 4, 1, 5).setValues([[ymd, s, e, taskId, notes]]);
      sh.getRange(cur._row, 11).setValue(nowTxt_());
      audit_(cur['Entry ID'], cur.Employee, 'Schedule edit', cur.Date + ' ' + cur.Start + '-' + cur.End, ymd + ' ' + s + '-' + e, me.email, 'Schedule');
    } else {
      const id = 'SC-' + Utilities.getUuid().slice(0, 8).toUpperCase();
      appendLazy_(SH.SCH, SCH_HEAD, [id, t.email, t.name, ymd, s, e, taskId, notes, me.email, nowTxt_(), '', 'Planned']);
      audit_(id, t.name, 'Schedule add', '', ymd + ' ' + s + '-' + e, me.email, 'Schedule');
    }
    SpreadsheetApp.flush();
    return 'Saved ' + dmy_(ymd) + ' ' + s + '–' + e + '.';
  });
}

function api_deleteScheduleEntry(p) {
  const me = me_();
  return locked_(() => {
    const cur = rowsOf_(SH.SCH, SCH_HEAD).find(x => x['Entry ID'] === p.id && x.Status !== 'Deleted');
    if (!cur) throw new Error('Entry not found.');
    if (!me.admin && cur['Employee Email'].toLowerCase() !== me.email) throw new Error('You can only delete your own schedule entries.');
    if (cur.Status === 'Registered') throw new Error('This entry is registered as worked time and cannot be deleted here.');
    const sh = lazy_(SH.SCH, SCH_HEAD);
    sh.getRange(cur._row, 11).setValue(nowTxt_());
    sh.getRange(cur._row, 12).setValue('Deleted');
    audit_(cur['Entry ID'], cur.Employee, 'Schedule delete', cur.Date + ' ' + cur.Start + '-' + cur.End, '', me.email, 'Schedule');
    SpreadsheetApp.flush();
    return 'Entry deleted.';
  });
}

/** Turns a planned entry whose time has passed into real Check In / Check Out events (Manual), so Working Hours includes it. */
function api_scheduleToTime(p) {
  const me = me_();
  return locked_(() => {
    const cur = rowsOf_(SH.SCH, SCH_HEAD).find(x => x['Entry ID'] === p.id && x.Status !== 'Deleted');
    if (!cur) throw new Error('Entry not found.');
    if (!me.admin && cur['Employee Email'].toLowerCase() !== me.email) throw new Error('You can only register your own entries.');
    if (cur.Status === 'Registered') throw new Error('This entry is already registered.');
    const t = target_(me, cur['Employee Email']);
    const a = parseLocal_(cur.Date, cur.Start), b = parseLocal_(cur.Date, cur.End);
    noFuture_(b);
    const all = events_();
    const news = [newEvent_(t, 'Check In', a, 'Manual'), newEvent_(t, 'Check Out', b, 'Manual')];
    checkSequence_(all, t.email, news.map(n => ({ id: n.id, type: n.type, t: n.d.getTime() })), []);
    writeEvents_(news);
    const task = rowsOf_(SH.TASK, TASK_HEAD).find(x => x['Task ID'] === cur['Task ID']);
    news.forEach(n => audit_(n.id, t.name, 'Add', '', n.type + ' ' + fmtDate_(n.d) + ' ' + fmtTime_(n.d), me.email, 'Registered from schedule' + (task ? ' (' + task.Name + ')' : '')));
    const sh = lazy_(SH.SCH, SCH_HEAD);
    sh.getRange(cur._row, 11).setValue(nowTxt_());
    sh.getRange(cur._row, 12).setValue('Registered');
    SpreadsheetApp.flush();
    return 'Registered ' + dmy_(cur.Date) + ' ' + cur.Start + '–' + cur.End + ' as worked time.';
  });
}

/** Pairs check-ins with check-outs and totals real elapsed time per day. */
function api_report(p) {
  const me = me_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(p.from || '') || !/^\d{4}-\d{2}-\d{2}$/.test(p.to || '')) throw new Error('Choose a valid From and To date.');
  if (p.from > p.to) throw new Error('The From date must be on or before the To date.');
  const all = events_();
  let emails;
  if (me.admin) {
    emails = p.email && p.email !== 'all' ? [String(p.email).toLowerCase()]
      : Array.from(new Set(all.map(e => e.email)));
  } else {
    emails = [me.email];
  }

  const days = {};
  let incomplete = 0;

  emails.forEach(email => {
    const evs = all.filter(e => e.email === email).sort(cmp_);
    const items = [];
    let open = null;
    evs.forEach(e => {
      if (e.type === 'Check In') {
        if (open) items.push({ k: 'noOut', inE: open });
        open = e;
      } else if (open) {
        items.push({ k: 'ok', inE: open, outE: e });
        open = null;
      } else {
        items.push({ k: 'noIn', outE: e });
      }
    });
    if (open) items.push({ k: Date.now() - open.t < 20 * 3600000 ? 'live' : 'noOut', inE: open });

    items.forEach(it => {
      const base = it.inE || it.outE;
      const ymd = ymd_(base.t);
      if (ymd < p.from || ymd > p.to) return;
      const key = email + '|' + ymd;
      const d = days[key] || (days[key] = { ymd: ymd, email: email, name: base.name, ms: 0, inT: null, outT: null, flags: {}, sessions: [], manual: false });
      if (it.k === 'noOut' || it.k === 'noIn') { d.flags.incomplete = true; incomplete++; }
      if (it.k === 'live') d.flags.live = true;
      const s = { k: it.k };
      if (it.inE) {
        s.inId = it.inE.id; s.inTime = fmtTime_(new Date(it.inE.t));
        if (d.inT === null || it.inE.t < d.inT) d.inT = it.inE.t;
        if (it.inE.source !== 'Automatic') d.manual = true;
      }
      if (it.outE) {
        s.outId = it.outE.id; s.outTime = fmtTime_(new Date(it.outE.t));
        if (ymd_(it.outE.t) !== ymd) s.outTime += ' (+1 day)';
        if (d.outT === null || it.outE.t > d.outT) d.outT = it.outE.t;
        if (it.outE.source !== 'Automatic') d.manual = true;
      }
      if (it.k === 'ok') { const ms = it.outE.t - it.inE.t; d.ms += ms; s.hours = fmtDur_(ms); }
      d.sessions.push(s);
    });
  });

  // Holidays: add a "Holiday" day for each person who has no entries, and tag days that were worked anyway.
  const people = me.admin
    ? (p.email && p.email !== 'all' ? employees_().filter(e => e.email === String(p.email).toLowerCase()) : employees_())
    : employees_().filter(e => e.email === me.email);
  holidays_().filter(h => h.ymd >= p.from && h.ymd <= p.to).forEach(h => {
    people.forEach(pe => {
      if (h.scope !== 'all' && h.scope !== pe.email) return;
      const key = pe.email + '|' + h.ymd;
      const d = days[key] || (days[key] = { ymd: h.ymd, email: pe.email, name: pe.name, ms: 0, inT: null, outT: null, flags: {}, sessions: [], manual: false });
      if (!d.holiday) { d.holiday = h.label; d.holidayId = h.id; d.holidayScope = h.scope; }
    });
  });

  let totalMs = 0, worked = 0;
  const rows = Object.keys(days).map(k => days[k]).sort((a, b) => a.ymd < b.ymd ? -1 : a.ymd > b.ymd ? 1 : a.name.localeCompare(b.name))
    .map(d => {
      totalMs += d.ms;
      if (d.ms > 0) worked++;
      let out = '—';
      if (d.outT !== null) out = fmtTime_(new Date(d.outT)) + (ymd_(d.outT) !== d.ymd ? ' (+1 day)' : '');
      return {
        ymd: d.ymd, date: dmy_(d.ymd), email: d.email, name: d.name,
        checkIn: d.inT !== null ? fmtTime_(new Date(d.inT)) : '—', checkOut: out,
        hours: fmtDur_(d.ms), manual: d.manual, sessions: d.sessions,
        holiday: d.holiday || '', holidayId: d.holidayId || '', holidayScope: d.holidayScope || '',
        status: d.flags.incomplete ? 'Incomplete' : d.flags.live ? 'In progress' : (d.holiday && !d.sessions.length) ? 'Holiday' : 'Complete'
      };
    });

  return {
    days: rows,
    rate: rate_(),
    summary: {
      totalMs: totalMs, total: fmtDur_(totalMs), daysWorked: worked,
      average: worked ? fmtDur_(totalMs / worked) : '0h 00m', incomplete: incomplete, holidays: rows.filter(r => r.status === 'Holiday').length
    }
  };
}

/* ---------- Hourly price and payment details ---------- */

const round2_ = x => Math.round((x + Number.EPSILON) * 100) / 100;

function rate_() {
  const row = rowsOf_(SH.SET, SET_HEAD).find(r => r.Key === 'hourlyRate');
  const v = row ? Number(row.Value) : NaN;
  return isFinite(v) && v >= 0 ? v : DEFAULT_RATE;
}

function checkRate_(x) {
  const v = Number(String(x == null ? '' : x).trim().replace(',', '.'));
  if (String(x == null ? '' : x).trim() === '' || !isFinite(v) || v < 0 || v > 100000) throw new Error('Enter an hourly price from 0 to 100000.');
  return round2_(v);
}

function api_saveRate(p) {
  const me = requireAdmin_();
  const v = checkRate_(p.rate);
  return locked_(() => {
    const old = rate_();
    const row = rowsOf_(SH.SET, SET_HEAD).find(r => r.Key === 'hourlyRate');
    if (row) lazy_(SH.SET, SET_HEAD).getRange(row._row, 2).setValue(String(v));
    else appendLazy_(SH.SET, SET_HEAD, ['hourlyRate', String(v)]);
    audit_('hourlyRate', 'All employees', 'Hourly price', String(old), String(v), me.email, 'Hourly price changed');
    SpreadsheetApp.flush();
    return { rate: v };
  });
}

/** Completed check-in/check-out time, counted on the check-in day (same rule as the Working Hours report). */
function periodHours_(all, scope, from, to) {
  const emails = scope === 'all' ? Array.from(new Set(all.map(e => e.email))) : [scope];
  let ms = 0, incomplete = 0;
  const inRange = t => ymd_(t) >= from && ymd_(t) <= to;
  emails.forEach(email => {
    let open = null;
    all.filter(e => e.email === email).sort(cmp_).forEach(e => {
      if (e.type === 'Check In') {
        if (open && inRange(open.t)) incomplete++;
        open = e;
      } else if (open) {
        if (inRange(open.t)) ms += e.t - open.t;
        open = null;
      } else if (inRange(e.t)) incomplete++;
    });
    if (open && inRange(open.t) && Date.now() - open.t >= 20 * 3600000) incomplete++;
  });
  return { hours: round2_(ms / 3600000), incomplete: incomplete };
}

function payPeriod_(p) {
  const from = String(p.from || ''), to = String(p.to || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to)) throw new Error('Choose a From date and a To date.');
  if (from > to) throw new Error('The From date must be on or before the To date.');
  const scope = String(p.email || 'all').trim().toLowerCase();
  if (scope !== 'all' && !employeeRows_().some(e => e.username === scope)) throw new Error('Unknown employee.');
  return { from: from, to: to, scope: scope };
}

const sheetYmd_ = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '').trim();

function payments_() {
  const sh = lazy_(SH.PAY, PAY_HEAD);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, PAY_HEAD.length).getValues().map((r, i) => ({
    row: i + 2, id: String(r[0]), email: String(r[1]).trim().toLowerCase(), from: sheetYmd_(r[2]), to: sheetYmd_(r[3]),
    hours: Number(r[4]) || 0, rate: Number(r[5]) || 0, amount: Number(r[6]) || 0,
    status: String(r[7]) === 'PAID' ? 'PAID' : 'OUTSTANDING', paidOn: sheetYmd_(r[8]),
    createdBy: String(r[9]), createdAt: String(r[10])
  })).filter(x => x.id);
}

function payView_(x, all) {
  const now = periodHours_(all, x.email, x.from, x.to);
  return { id: x.id, email: x.email, from: x.from, to: x.to, hours: x.hours, rate: x.rate, amount: x.amount,
    status: x.status, paidOn: x.paidOn, currentHours: now.hours, incomplete: now.incomplete };
}

function api_listPayments() {
  requireAdmin_();
  const all = events_();
  return { rate: rate_(), rows: payments_().sort((a, b) => a.from < b.from ? -1 : a.from > b.from ? 1 : 0).map(x => payView_(x, all)) };
}

function api_previewPayment(p) {
  requireAdmin_();
  const q = payPeriod_(p);
  return periodHours_(events_(), q.scope, q.from, q.to);
}

/** Hours and amount are always calculated here. A saved row keeps its hours unless the period changes or refresh is asked for. */
function api_savePayment(p) {
  const me = requireAdmin_();
  const q = payPeriod_(p);
  const rate = checkRate_(p.rate);
  const status = p.status === 'PAID' ? 'PAID' : 'OUTSTANDING';
  const paidOn = String(p.paidOn || '');
  if (paidOn && !/^\d{4}-\d{2}-\d{2}$/.test(paidOn)) throw new Error('Choose a valid Paid on date.');
  return locked_(() => {
    const rows = payments_();
    const cur = p.id ? rows.find(x => x.id === p.id) : null;
    if (p.id && !cur) throw new Error('Payment line not found. Reload the page.');
    const all = events_();
    const keep = cur && !p.refresh && cur.email === q.scope && cur.from === q.from && cur.to === q.to;
    const hours = keep ? cur.hours : periodHours_(all, q.scope, q.from, q.to).hours;
    const amount = round2_(hours * rate);
    const stamp = nowTxt_();
    const id = cur ? cur.id : 'PY-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    const row = [id, q.scope, q.from, q.to, hours, rate, amount, status, paidOn,
      cur ? cur.createdBy : me.email, cur ? cur.createdAt : stamp, cur ? stamp : ''];
    const sh = lazy_(SH.PAY, PAY_HEAD);
    const r = cur ? cur.row : sh.getLastRow() + 1;
    if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
    const rg = sh.getRange(r, 1, 1, row.length);
    rg.setNumberFormats([row.map((v, k) => k >= 4 && k <= 6 ? '0.00' : '@')]);
    rg.setValues([row]);
    const text = x => x.from + ' to ' + x.to + ', ' + x.hours + ' h x ' + x.rate + ' = ' + x.amount + ' DKK, ' + x.status + (x.paidOn ? ' ' + x.paidOn : '');
    audit_(id, q.scope, cur ? 'Payment edit' : 'Payment add', cur ? text(cur) : '',
      text({ from: q.from, to: q.to, hours: hours, rate: rate, amount: amount, status: status, paidOn: paidOn }), me.email, 'Payment details');
    SpreadsheetApp.flush();
    const overlap = rows.some(x => x.id !== id && (x.email === q.scope || x.email === 'all' || q.scope === 'all') && x.from <= q.to && x.to >= q.from);
    return {
      message: 'Payment line saved.' + (overlap ? ' Note: this period overlaps another line, so check that no hours are paid twice.' : ''),
      row: payView_({ id: id, email: q.scope, from: q.from, to: q.to, hours: hours, rate: rate, amount: amount, status: status, paidOn: paidOn }, all)
    };
  });
}
