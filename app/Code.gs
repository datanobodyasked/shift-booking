// Driver shift booking v2 - no login (test with made-up drivers only)
var TZ = 'Europe/London';
var GUARANTEED_HOURS = 12;
var TABLES = {
  Drivers: ['id', 'name', 'email', 'active'],
  Availability: ['driverId', 'date', 'state', 'notBefore'],
  Shifts: ['id', 'driverId', 'start', 'status', 'end', 'restHours', 'paidHours', 'extraHours', 'note'],
  Log: ['time', 'action', 'details']
};

/** Run once from the editor. */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABLES).forEach(function (n) {
    var sh = ss.getSheetByName(n) || ss.insertSheet(n);
    sh.getRange(1, 1, sh.getMaxRows(), TABLES[n].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, TABLES[n].length).setValues([TABLES[n]]);
  });
}
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Work calendar')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ---------- helpers ----------
function sheet_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function rows_(n) {
  var values = sheet_(n).getDataRange().getDisplayValues();
  var head = values.shift();
  return values.map(function (v, i) {
    var o = { _row: i + 2 };
    head.forEach(function (h, j) { o[h] = v[j]; });
    return o;
  });
}
function write_(n, row, obj) {
  var r = sheet_(n).getRange(row, 1, 1, TABLES[n].length);
  r.setNumberFormat('@');
  r.setValues([TABLES[n].map(function (c) {
    var s = obj[c] === undefined ? '' : String(obj[c]);
    return /^[=+\-@]/.test(s) ? "'" + s : s; // no formulas from user input
  })]);
}
function add_(n, obj) { write_(n, sheet_(n).getLastRow() + 1, obj); }
function locked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
}
function newId_() { return 'i' + Utilities.getUuid().slice(0, 8); }
function now_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm"); }
function time_(s) { return Utilities.parseDate(s, TZ, "yyyy-MM-dd'T'HH:mm").getTime(); }
function isStamp_(s) { return /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(String(s)); }
function log_(action, details) { add_('Log', { time: now_(), action: action, details: details }); }
function driver_(id) {
  var d = rows_('Drivers').filter(function (x) { return x.id === id && x.active === 'yes'; })[0];
  if (!d) throw new Error('Pick a driver.');
  return d;
}
function shift_(id) {
  var s = rows_('Shifts').filter(function (x) { return x.id === id; })[0];
  if (!s) throw new Error('Shift not found.');
  return s;
}
function mail_(to, subject) {
  try { MailApp.sendEmail(to, subject, subject + '\n\n' + ScriptApp.getService().getUrl()); }
  catch (e) { log_('email failed', e.message); }
}

// ---------- read (emails never leave the server) ----------
function getData() {
  return {
    today: now_().slice(0, 10),
    drivers: rows_('Drivers').map(function (d) { return { id: d.id, name: d.name, active: d.active }; }),
    availability: rows_('Availability'),
    shifts: rows_('Shifts')
  };
}

// ---------- driver ----------
function setAvailability(driverId, date, state, notBefore) {
  driver_(driverId);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Bad date.');
  return locked_(function () {
    var old = rows_('Availability').filter(function (a) { return a.driverId === driverId && a.date === date; })[0];
    if (!state) { if (old) sheet_('Availability').deleteRow(old._row); return; }
    var rec = { driverId: driverId, date: date, state: state === 'no' ? 'no' : 'yes', notBefore: notBefore || '' };
    if (old) write_('Availability', old._row, rec); else add_('Availability', rec);
  });
}
/** First come, first served: the lock lets only one driver win. */
function bookShift(id, driverId) {
  var d = driver_(driverId);
  return locked_(function () {
    var s = shift_(id);
    if (s.status !== 'open') throw new Error('Sorry, someone else got this shift first.');
    s.driverId = d.id; s.status = 'confirmed';
    write_('Shifts', s._row, s);
    log_('booked', id + ' ' + d.name);
  });
}
function respond(id, driverId, accept) {
  var d = driver_(driverId);
  return locked_(function () {
    var s = shift_(id);
    if (s.driverId !== d.id || s.status !== 'sent') throw new Error('This shift has changed. Refresh.');
    if (accept) s.status = 'confirmed';
    else { s.driverId = ''; s.status = 'open'; } // declined: goes back to the pool
    write_('Shifts', s._row, s);
    log_(accept ? 'confirmed' : 'declined', id + ' ' + d.name);
  });
}
function finishShift(id, driverId, end, restHours) {
  var rest = Number(restHours);
  if (!isStamp_(end)) throw new Error('Enter the finish date and time.');
  if (restHours === '' || !(rest >= 0 && rest <= 999)) throw new Error('Enter your rest in hours.');
  return locked_(function () {
    var s = shift_(id);
    if (s.driverId !== driverId || (s.status !== 'confirmed' && s.status !== 'completed')) throw new Error('Not your shift.');
    var h = (time_(end) - time_(s.start)) / 3600000;
    if (!(h > 0 && h <= 48)) throw new Error('Check the finish date and time.');
    s.end = end; s.restHours = String(rest); s.status = 'completed';
    s.paidHours = String(Math.round(Math.max(GUARANTEED_HOURS, h) * 100) / 100);
    s.extraHours = String(Math.round(Math.max(0, h - GUARANTEED_HOURS) * 100) / 100);
    write_('Shifts', s._row, s);
    log_('finished', id);
  });
}

// ---------- planner ----------
/** driverId empty = open shift(s); otherwise allocated to that driver. */
function addShift(start, note, driverId, count) {
  if (!isStamp_(start)) throw new Error('Pick date and time.');
  var d = driverId ? driver_(driverId) : null;
  var n = d ? 1 : Math.min(Math.max(parseInt(count, 10) || 1, 1), 20);
  locked_(function () {
    for (var i = 0; i < n; i++) {
      add_('Shifts', { id: newId_(), driverId: d ? d.id : '', start: start, status: d ? 'sent' : 'open',
        note: String(note || '').slice(0, 200) });
    }
    log_('added', n + ' x ' + start + (d ? ' for ' + d.name : ' open'));
  });
  if (d && d.email) mail_(d.email, 'New shift: ' + start.replace('T', ' '));
}
function cancelShift(id) {
  return locked_(function () {
    var s = shift_(id);
    if (s.status === 'completed') throw new Error('Shift already completed.');
    var d = s.driverId && rows_('Drivers').filter(function (x) { return x.id === s.driverId; })[0];
    s.status = 'cancelled';
    write_('Shifts', s._row, s);
    log_('cancelled', id);
    if (d && d.email) mail_(d.email, 'Shift cancelled: ' + s.start.replace('T', ' '));
  });
}
function addDriver(name, email) {
  name = String(name).trim();
  if (!name) throw new Error('Enter a name.');
  return locked_(function () { add_('Drivers', { id: newId_(), name: name, email: String(email).trim(), active: 'yes' }); });
}
function removeDriver(id) {
  return locked_(function () {
    var d = driver_(id);
    d.active = 'no'; // kept for history
    write_('Drivers', d._row, d);
  });
}
