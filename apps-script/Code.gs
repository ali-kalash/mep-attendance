/**
 * MEP Attendance – Apps Script backend
 * Works on the Google Sheet "Attendance Log Schedule" (opened by its id).
 *
 * Sheets used:
 *   Tiara, Sara      live month sheets (already exist, one per employee)
 *   Employees        Name | Token | Sheet | Link            (created by setup)
 *   Devices          Registered | Employee | Device code | Device key | Phone info | Status   (created by setup)
 *   Config           Key | Value                            (created by setup)
 *   Log              every tap, raw, never edited           (created by setup, hidden)
 *
 * Run setup() once from the editor. Then deploy as Web app:
 *   Execute as: Me    Who has access: Anyone
 */

var STEPS = [
  { key: 'in',   col: 3, label: 'In' },          // column C
  { key: 'bout', col: 4, label: 'Break out' },   // column D
  { key: 'bin',  col: 5, label: 'Break in' },    // column E
  { key: 'out',  col: 6, label: 'Out' }          // column F
];
var TZ = 'Asia/Muscat';
var SHEET_ID = '1IzS5lLmXCAfabcoM-L_-EciZDbV-dmy7bPlgfjwPxBM'; // Attendance Log Schedule

/** Opens the sheet by id, so the code works whether or not it is attached to the sheet. */
var _ss = null;
function ss_() { return _ss || (_ss = SpreadsheetApp.openById(SHEET_ID)); }  // opened once per request
var FIRST_ROW = 3;        // row of day 1
var STATUS_COL = 8;       // column H

/* ------------------------------------------------------------------ */
/* Setup                                                               */
/* ------------------------------------------------------------------ */

function setup() {
  var ss = ss_();
  ss.setSpreadsheetTimeZone(TZ);

  var cfg = getOrCreate_(ss, 'Config', ['Key', 'Value', 'Notes']);
  if (cfg.getLastRow() < 2) {
    cfg.getRange(2, 1, 5, 3).setValues([
      ['OfficeLat', 23.560116, 'Office location (from Google Maps pin)'],
      ['OfficeLng', 58.402705, ''],
      ['RadiusMeters', 150, 'Taps further than this from the office are refused'],
      ['PageUrl', '', 'Paste the GitHub Pages address here, e.g. https://ali-kalash.github.io/mep-attendance/'],
      ['NotifyEmail', Session.getEffectiveUser().getEmail(), 'Gets an email when a new phone asks for approval']
    ]);
  }

  // A practice sheet so the system can be tried without touching real records.
  if (!ss.getSheetByName('Test')) {
    var test = ss.getSheetByName('Sara').copyTo(ss).setName('Test');
    test.getRange('C3:G33').clearContent();
    test.getRange('I3:J33').clearContent();
    test.getRange('M8').clearContent();
  }

  var emp = getOrCreate_(ss, 'Employees', ['Name', 'Token', 'Sheet', 'Personal link (send to the employee)']);
  if (emp.getLastRow() < 2) {
    var people = [['Tiara', 'Tiara'], ['Sara', 'Sara'], ['Ali (test)', 'Test']];
    people.forEach(function (p, i) {
      var r = i + 2;
      emp.getRange(r, 1, 1, 3).setValues([[p[0], newToken_(), p[1]]]);
      emp.getRange(r, 4).setFormula('=IF(Config!$B$5="","",Config!$B$5&"?k="&B' + r + ')');
    });
  }

  var dev = getOrCreate_(ss, 'Devices', ['Registered', 'Employee', 'Device code', 'Device key', 'Phone info', 'Status']);
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(['Pending', 'Approved', 'Rejected'], true).build();
  dev.getRange('F2:F500').setDataValidation(rule);

  var log = getOrCreate_(ss, 'Log', ['Server time', 'Employee', 'Action', 'Result', 'Latitude', 'Longitude', 'Accuracy (m)', 'Distance (m)', 'Device code', 'Map', 'Server ms']);
  log.hideSheet();

  // Daily check that moves each employee sheet to the new month.
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'monthlyRollover') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('monthlyRollover').timeBased().everyDays(1).atHour(0).nearMinute(5).inTimezone(TZ).create();
}

function getOrCreate_(ss, name, header) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function newToken_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 16);
}

/* ------------------------------------------------------------------ */
/* Web entry points                                                    */
/* ------------------------------------------------------------------ */

function doGet() {
  return json_({ ok: true, service: 'mep-attendance' });
}

function doPost(e) {
  var t0 = Date.now();
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }
  try {
    var ctx = context_(req);
    if (ctx.error) return json_({ ok: false, error: ctx.error, code: ctx.code });
    var out;
    if (req.action === 'state') {
      out = state_(ctx, readMonth_(ctx));
    } else if (req.action === 'punch') {
      // Only taps need the lock (two taps at the same moment must not overwrite each other).
      var lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try { out = punch_(ctx, req, t0); } finally { lock.releaseLock(); }
    } else {
      out = { ok: false, error: 'bad_request' };
    }
    out.ms = Date.now() - t0;
    return json_(out);
  } catch (err) {
    return json_({ ok: false, error: 'server', message: String(err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ------------------------------------------------------------------ */
/* Fast lookups (kept in memory by Google for 10 minutes)              */
/* ------------------------------------------------------------------ */

var CACHE_SECONDS = 600;

/** token -> {name, sheet}. Re-read from the Employees tab at most every 10 minutes. */
function employees_() {
  var c = CacheService.getScriptCache();
  var hit = c.get('employees');
  if (hit) return JSON.parse(hit);
  var v = ss_().getSheetByName('Employees').getDataRange().getValues();
  var map = {};
  for (var i = 1; i < v.length; i++) {
    if (v[i][1]) map[String(v[i][1])] = { name: String(v[i][0]), sheet: String(v[i][2]) };
  }
  c.put('employees', JSON.stringify(map), CACHE_SECONDS);
  return map;
}

var _cfg = null;
function configValue_(key) {
  if (!_cfg) {
    var c = CacheService.getScriptCache();
    var hit = c.get('config');
    if (hit) { _cfg = JSON.parse(hit); }
    else {
      _cfg = {};
      var v = ss_().getSheetByName('Config').getDataRange().getValues();
      for (var i = 1; i < v.length; i++) _cfg[String(v[i][0])] = v[i][1];
      c.put('config', JSON.stringify(_cfg), CACHE_SECONDS);
    }
  }
  return _cfg[key] === undefined ? '' : _cfg[key];
}

/** Run this from the editor after editing Employees, Devices or Config, to apply changes at once. */
function clearCache() {
  CacheService.getScriptCache().removeAll(['employees', 'config']);
}

/* ------------------------------------------------------------------ */
/* Who is calling, and is this phone approved?                         */
/* ------------------------------------------------------------------ */

function context_(req) {
  var token = String(req.token || '');
  var device = String(req.device || '');
  if (!token || !/^[A-Za-z0-9-]{16,64}$/.test(device)) return { error: 'bad_request' };

  var person = employees_()[token];
  if (!person) { clearCache(); person = employees_()[token]; }   // a new employee added in the last 10 minutes
  if (!person) return { error: 'unknown_link' };

  var code = device.replace(/-/g, '').slice(0, 6).toUpperCase();
  var c = CacheService.getScriptCache();
  var devKey = 'dev:' + token + ':' + device;
  var status = c.get(devKey);   // only "Approved" is cached, for 10 minutes

  if (!status) {
    var devSh = ss_().getSheetByName('Devices');
    var devs = devSh.getDataRange().getValues();
    status = null;
    for (var j = 1; j < devs.length; j++) {
      if (String(devs[j][1]) === person.name && String(devs[j][3]) === device) { status = String(devs[j][5] || 'Pending'); break; }
    }
    if (status === null) {
      devSh.appendRow([new Date(), person.name, code, device, String(req.ua || '').slice(0, 200), 'Pending']);
      log_(person.name, 'register', 'pending', null, code, null);
      notify_(person.name, code);
      status = 'Pending';
    }
    if (status === 'Approved') c.put(devKey, 'Approved', CACHE_SECONDS);
  }
  if (status === 'Rejected') return { error: 'device_rejected', code: code };
  if (status !== 'Approved') return { error: 'device_pending', code: code };

  person.code = code;
  return person;
}

function notify_(name, code) {
  try {
    var to = configValue_('NotifyEmail');
    if (!to) return;
    MailApp.sendEmail(to, 'Attendance: new phone for ' + name,
      name + ' opened the attendance page on a new phone.\n\nDevice code: ' + code +
      '\n\nTo allow it, open the sheet "Attendance Log Schedule", tab Devices, and set its Status to Approved.' +
      '\nIf she already had an approved phone, set the old one to Rejected.');
  } catch (err) { /* email is optional */ }
}

/* ------------------------------------------------------------------ */
/* Read the whole month in ONE call                                    */
/* ------------------------------------------------------------------ */

function readMonth_(ctx) {
  var sh = ss_().getSheetByName(ctx.sheet);
  if (!sh) throw new Error('Sheet not found: ' + ctx.sheet);
  var now = new Date();
  var ym = Utilities.formatDate(now, TZ, 'yyyy-MM');
  var c = CacheService.getScriptCache();
  if (c.get('month:' + ctx.sheet) !== ym) {
    rolloverIfNeeded_(ss_(), sh);
    c.put('month:' + ctx.sheet, ym, 21600);
  }
  return { sh: sh, now: now, grid: sh.getRange('A1:M33').getDisplayValues() };
}

function state_(ctx, m) {
  var now = m.now, g = m.grid;
  var day = Number(Utilities.formatDate(now, TZ, 'd'));
  var r = g[FIRST_ROW - 1 + day - 1];
  var times = STEPS.map(function (s) { return r[s.col - 1]; });
  var next = nextStep_(times);
  return {
    ok: true,
    name: ctx.name,
    today: Utilities.formatDate(now, TZ, 'EEEE d MMMM yyyy'),
    date: Utilities.formatDate(now, TZ, 'yyyy-MM-dd'),
    serverTime: Utilities.formatDate(now, TZ, 'h:mm a'),
    steps: STEPS.map(function (s, i) { return { key: s.key, label: s.label, time: times[i] }; }),
    next: next === -1 ? null : STEPS[next].key,
    status: r[STATUS_COL - 1],
    settings: { in: g[2][12], bout: g[4][12], bin: g[5][12], out: g[6][12] },
    week: week_(g, now)
  };
}

function nextStep_(times) {
  for (var i = 0; i < times.length; i++) if (!times[i]) return i;
  return -1;
}

function week_(g, now) {
  var y = Number(Utilities.formatDate(now, TZ, 'yyyy'));
  var mo = Number(Utilities.formatDate(now, TZ, 'M')) - 1;
  var d = Number(Utilities.formatDate(now, TZ, 'd'));
  var dow = new Date(y, mo, d).getDay(); // 0 = Sunday
  var out = [];
  for (var k = 0; k < 7; k++) {
    var dt = new Date(y, mo, d - dow + k);
    var r = dt.getMonth() === mo ? g[FIRST_ROW - 1 + dt.getDate() - 1] : null;
    out.push({
      day: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][dt.getDay()],
      date: dt.getDate() + ' ' + ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][dt.getMonth()],
      t: r ? [r[2], r[3], r[4], r[5]] : ['', '', '', ''],
      status: r ? r[7] : '',
      today: k === dow
    });
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* Record a tap                                                        */
/* ------------------------------------------------------------------ */

function punch_(ctx, req, t0) {
  var lat = Number(req.lat), lng = Number(req.lng), acc = Number(req.acc);
  if (!isFinite(lat) || !isFinite(lng)) {
    log_(ctx.name, req.step, 'no_location', null, ctx.code, t0);
    return { ok: false, error: 'no_location' };
  }
  var dist = distanceMeters_(lat, lng, Number(configValue_('OfficeLat')), Number(configValue_('OfficeLng')));
  var radius = Number(configValue_('RadiusMeters')) || 150;
  var geo = { lat: lat, lng: lng, acc: acc, dist: Math.round(dist) };

  // Only "In" must be done at the office. The other buttons work anywhere,
  // but their location is still required and saved in the Log.
  if (req.step === 'in') {
    if (!(acc > 0) || acc > 300) {
      log_(ctx.name, req.step, 'location_not_precise', geo, ctx.code, t0);
      return { ok: false, error: 'location_not_precise', accuracy: Math.round(acc) };
    }
    if (dist > radius + Math.min(acc, 50)) {
      log_(ctx.name, req.step, 'outside_office', geo, ctx.code, t0);
      return { ok: false, error: 'outside_office', distance: Math.round(dist) };
    }
  }

  var m = readMonth_(ctx);
  var day = Number(Utilities.formatDate(m.now, TZ, 'd'));
  var row = FIRST_ROW + day - 1;
  var times = STEPS.map(function (s) { return m.grid[row - 1][s.col - 1]; });
  var next = nextStep_(times);
  if (next === -1 || STEPS[next].key !== req.step) {
    log_(ctx.name, req.step, 'out_of_order', geo, ctx.code, t0);
    return { ok: false, error: 'out_of_order', state: state_(ctx, m) };
  }

  var h = Number(Utilities.formatDate(m.now, TZ, 'H'));
  var mi = Number(Utilities.formatDate(m.now, TZ, 'm'));
  var se = Number(Utilities.formatDate(m.now, TZ, 's'));
  m.sh.getRange(row, STEPS[next].col).setNumberFormat('h:mm am/pm').setValue((h * 3600 + mi * 60 + se) / 86400);
  SpreadsheetApp.flush();

  // Re-read only today's row (the status formula has recalculated).
  m.grid[row - 1] = m.sh.getRange(row, 1, 1, 13).getDisplayValues()[0];
  log_(ctx.name, req.step, 'recorded', geo, ctx.code, t0);
  var st = state_(ctx, m);
  st.recorded = STEPS[next].label;
  return st;
}

function distanceMeters_(lat1, lng1, lat2, lng2) {
  var R = 6371000, rad = Math.PI / 180;
  var dLat = (lat2 - lat1) * rad, dLng = (lng2 - lng1) * rad;
  var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
          Math.cos(lat1 * rad) * Math.cos(lat2 * rad) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return 2 * R * Math.asin(Math.sqrt(a));
}

function log_(name, action, result, geo, code, t0) {
  ss_().getSheetByName('Log').appendRow([
    Utilities.formatDate(new Date(), TZ, 'dd-MM-yyyy HH:mm:ss'), name, action, result,
    geo ? geo.lat : '', geo ? geo.lng : '', geo ? Math.round(geo.acc) : '', geo ? geo.dist : '', code || '',
    geo ? 'https://maps.google.com/?q=' + geo.lat + ',' + geo.lng : '',
    t0 ? Date.now() - t0 : ''
  ]);
}

/* ------------------------------------------------------------------ */
/* Month handling                                                      */
/* ------------------------------------------------------------------ */

/** Runs every night (trigger made by setup). */
function monthlyRollover() {
  var ss = ss_();
  var emp = ss.getSheetByName('Employees').getDataRange().getValues();
  for (var i = 1; i < emp.length; i++) {
    var sh = ss.getSheetByName(String(emp[i][2]));
    if (sh) rolloverIfNeeded_(ss, sh);
  }
}

/**
 * If the sheet's month (A1) is before the current month:
 * 1. keep a copy named e.g. "Sara 2026-12" with values only (a frozen record),
 * 2. clear the entered times, leave, approved-in and notes in the live sheet,
 * 3. set A1 to the first day of the current month. Dates, days and statuses recalculate.
 */
function rolloverIfNeeded_(ss, sh) {
  var a1 = sh.getRange('A1').getValue();
  if (!(a1 instanceof Date)) return;
  var now = new Date();
  var cy = Number(Utilities.formatDate(now, TZ, 'yyyy'));
  var cm = Number(Utilities.formatDate(now, TZ, 'M'));
  var sy = Number(Utilities.formatDate(a1, TZ, 'yyyy'));
  var sm = Number(Utilities.formatDate(a1, TZ, 'M'));
  if (sy * 12 + sm >= cy * 12 + cm) return;

  var archiveName = sh.getName() + ' ' + sy + '-' + (sm < 10 ? '0' : '') + sm;
  if (!ss.getSheetByName(archiveName)) {
    var copy = sh.copyTo(ss).setName(archiveName);
    var rng = copy.getDataRange();
    rng.copyTo(rng, { contentsOnly: true });   // freeze formulas as values
    copy.clearConditionalFormatRules();
    // keep status colours readable in the archive
    sh.getConditionalFormatRules().forEach(function (r) {
      var b = r.getBooleanCondition();
      if (b && b.getCriteriaType() === SpreadsheetApp.BooleanCriteria.TEXT_EQUAL_TO) {
        copy.setConditionalFormatRules(copy.getConditionalFormatRules().concat([
          r.copy().setRanges([copy.getRange('H3:H33')]).build()
        ]));
      }
    });
  }

  sh.getRange('C3:G33').clearContent();
  sh.getRange('I3:J33').clearContent();
  sh.getRange('A1').setValue(new Date(cy, cm - 1, 1));
}
