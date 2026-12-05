/**
 * MaaMadurai Clocking: staff clock in / clock out
 *
 * The app screens are hosted on GitHub Pages (docs/index.html → APP_URL below).
 * This script is the backend: it stores everything in the Google Sheet, sends
 * the emails and answers the app's requests through doPost.
 * Google Apps Script web app, bound to a Google Sheet.
 *
 * Paste this file into Extensions → Apps Script → Code.gs of your Google Sheet,
 * then Deploy → New deployment → Web app. See README.md for step-by-step setup.
 */

// ---------------------------------------------------------------------------
// Sheet layout
// ---------------------------------------------------------------------------

const SHEET = {
  SETTINGS: 'Settings',
  STAFF: 'Staff',
  SHIFTS: 'Shifts',
  EVENTS: 'Events',
  TIMESHEETS: 'Timesheets',
  AUDIT: 'Audit log',
  ROSTER: 'Roster',
};

const HEADERS = {
  'Settings': ['Setting', 'Value', 'Notes'],
  'Staff': ['Staff ID', 'Name', 'Email', 'Hourly rate', 'Role', 'Active', 'Sign-in token', 'Added'],
  'Shifts': ['Shift ID', 'Staff ID', 'Name', 'Email', 'Date', 'Week start', 'Clock in', 'Clock out',
    'Break minutes', 'On break since', 'Worked hours', 'Hourly rate', 'Pay', 'In location',
    'In distance (m)', 'Out location', 'Out distance (m)', 'Status', 'Approval', 'Approval reason',
    'Staff note', 'Manager note', 'Week approved', 'Updated', 'Breaks'],
  'Events': ['Time', 'Staff ID', 'Name', 'Action', 'Latitude', 'Longitude', 'Accuracy (m)',
    'Distance (m)', 'Location', 'Note', 'Shift ID'],
  'Timesheets': ['Week start', 'Staff ID', 'Name', 'Email', 'Shifts', 'Hours', 'Pay',
    'Approved by', 'Approved at', 'Pay fortnight start'],
  'Audit log': ['Time', 'By', 'Shift ID', 'Change', 'Old value', 'New value'],
  'Roster': ['Roster ID', 'Date', 'Staff ID', 'Name', 'Start', 'End', 'Note', 'Updated'],
};

const SETTING = {
  NAME: 'Business name',
  ADDRESS: 'Restaurant address',
  LAT: 'Restaurant latitude',
  LNG: 'Restaurant longitude',
  RADIUS: 'Allowed radius (metres)',
  CURRENCY: 'Currency',
  FORTNIGHT: 'Pay fortnight starts',
  MISSING_HOUR: 'Missing clock-out hour',
  GRACE: 'Late / early grace (minutes)',
  REMIND_AFTER: 'Clock-out reminder (minutes after finish)',
  CLOSING: 'Closing time (for staff without a roster)',
};

const STATUS = { OPEN: 'Open', BREAK: 'On break', DONE: 'Complete', MISSING: 'Missing clock-out' };
const APPROVAL = { AUTO: 'Auto-approved', NEEDS: 'Needs approval', OK: 'Approved', REJECTED: 'Rejected' };
const LOC = { ON: 'On site', OFF: 'Off site', NONE: 'No location', UNSET: 'Restaurant location not set', MANUAL: 'Manual entry' };
const MAX_SHIFT_HOURS = 16;
const RECENT_ROWS = 400; // staff screens only look at the newest rows of the Shifts tab

/** Where the app screens live (GitHub Pages). Leave '' to link to this script instead. */
const APP_URL = 'https://navktrowdy.github.io/clocking/';
const DEFAULT_ADDRESS = '19 Aurelia St, Toongabbie NSW 2146, Australia (Portico Plaza)';

function idx_(name) {
  const m = {};
  HEADERS[name].forEach(function (h, i) { m[h] = i; });
  return m;
}
const ST = idx_('Staff');
const SH = idx_('Shifts');
const RO = idx_('Roster');
const SCHEMA_VERSION = '3'; // bump when sheets / settings / triggers change

// ---------------------------------------------------------------------------
// Web app entry point
// ---------------------------------------------------------------------------

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!isSetUp_()) {
    const owner = setup();
    return page_('Setup complete',
      'Your manager sign-in link has been emailed to <b>' + esc_(owner) + '</b>. Open that email on your phone to continue.');
  }
  // Old links that point at this script: send people to the app.
  const token = /^[a-f0-9]{32}$/.test(p.t || '') ? p.t : '';
  let url = APP_URL || '';
  if (token) url += '?t=' + token;
  return page_('MaaMadurai Clock',
    url ? '<a target="_top" href="' + esc_(url) + '" style="background:#b91c1c;color:#fff;padding:14px 20px;border-radius:10px;text-decoration:none;display:inline-block">Open the clock app</a>'
      : 'The app link is not configured (APP_URL in Code.gs).');
}

/** JSON API used by the app (docs/index.html). Body: {"fn": "getState", "args": [...]} */
function doPost(e) {
  const api = {
    requestLink: requestLink, getState: getState, punch: punch,
    mgrGetWeek: mgrGetWeek, mgrUpdateShift: mgrUpdateShift, mgrAddShift: mgrAddShift,
    mgrApproveWeek: mgrApproveWeek, mgrListStaff: mgrListStaff, mgrSaveStaff: mgrSaveStaff,
    mgrSendLink: mgrSendLink, mgrGetSettings: mgrGetSettings, mgrSaveSettings: mgrSaveSettings,
    mgrGeocode: mgrGeocode,
    mgrGetRoster: mgrGetRoster, mgrSaveRoster: mgrSaveRoster, mgrDeleteRoster: mgrDeleteRoster,
    mgrCopyRoster: mgrCopyRoster, mgrEmailRoster: mgrEmailRoster,
  };
  let out;
  try {
    if (!isSetUp_()) throw new Error('The app is not set up yet. Open the script web app link once first.');
    ensureUpgraded_();
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = api[req.fn];
    if (!fn) throw new Error('Unknown request.');
    const args = Array.isArray(req.args) ? req.args.slice(0, 5) : [];
    out = { ok: true, result: fn.apply(null, args) };
  } catch (err) {
    out = { ok: false, error: (err && err.message) || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function page_(title, html) {
  return HtmlService.createHtmlOutput(
    '<div style="font-family:system-ui,sans-serif;max-width:480px;margin:40px auto;padding:0 16px">' +
    '<h2>' + esc_(title) + '</h2><p style="font-size:17px;line-height:1.5">' + html + '</p></div>')
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ---------------------------------------------------------------------------
// One-time setup (runs automatically the first time the web app is opened)
// ---------------------------------------------------------------------------

function setup() {
  const ss = ss_();
  const tz = Session.getScriptTimeZone() || 'Australia/Sydney';
  ss.setSpreadsheetTimeZone(tz);

  ensureSheets_();

  // Owner becomes the first manager
  const owner = Session.getEffectiveUser().getEmail();
  if (!readStaff_().some(function (s) { return s.email === owner.toLowerCase(); })) {
    appendRow_(SHEET.STAFF, [newId_('S'), 'Owner', owner, 0, 'Manager', 'Yes', newToken_(), new Date()]);
    clearCache_();
  }
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  try { geocodeAddress_(); } catch (err) { console.warn('Geocoding failed: ' + err); }

  clearCache_();
  installTriggers_();
  PropertiesService.getScriptProperties().setProperties({ SETUP_DONE: 'yes', SCHEMA: SCHEMA_VERSION });

  const me = readStaff_().filter(function (s) { return s.email === owner.toLowerCase(); })[0];
  if (me) sendSignInLink_(me);
  return owner;
}

/** Creates any missing tabs, column formats and settings rows. Safe to run again. */
function ensureSheets_() {
  const ss = ss_();
  Object.keys(HEADERS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); if (MEMO_.sheets) delete MEMO_.sheets[name]; }
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    } else {
      // add header cells for columns introduced by newer versions
      const head = sh.getRange(1, 1, 1, HEADERS[name].length).getValues()[0];
      if (head.some(function (h, i) { return String(h) !== HEADERS[name][i]; })) {
        sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]).setFontWeight('bold');
      }
    }
  });
  // Text columns (stop Sheets turning dates / times / tokens into other types)
  sheet_(SHEET.SHIFTS).getRange('A:F').setNumberFormat('@');
  sheet_(SHEET.SHIFTS).getRange('G:H').setNumberFormat('yyyy-mm-dd hh:mm');
  sheet_(SHEET.SHIFTS).getRange('J:J').setNumberFormat('yyyy-mm-dd hh:mm');
  sheet_(SHEET.STAFF).getRange('A:C').setNumberFormat('@');
  sheet_(SHEET.STAFF).getRange('E:G').setNumberFormat('@');
  sheet_(SHEET.TIMESHEETS).getRange('A:D').setNumberFormat('@');
  sheet_(SHEET.TIMESHEETS).getRange('J:J').setNumberFormat('@');
  sheet_(SHEET.ROSTER).getRange('A:G').setNumberFormat('@');
  sheet_(SHEET.SETTINGS).getRange('B:B').setNumberFormat('@');

  const defaults = [
    [SETTING.NAME, 'MaaMadurai', ''],
    [SETTING.ADDRESS, DEFAULT_ADDRESS, 'Used to find the restaurant GPS position if it has not been set from a phone'],
    [SETTING.LAT, '', 'Set from the app: Manager → Settings → Use my current location (stand inside the restaurant)'],
    [SETTING.LNG, '', ''],
    [SETTING.RADIUS, '150', 'Clock-ins further than this from the restaurant need manager approval'],
    [SETTING.CURRENCY, 'AUD', ''],
    [SETTING.FORTNIGHT, weekStartOf_(ymd_(new Date())), 'Any Monday that starts a pay fortnight (yyyy-mm-dd)'],
    [SETTING.MISSING_HOUR, '4', 'Shifts still open after this hour the next morning are flagged "Missing clock-out"'],
    [SETTING.GRACE, '5', 'Clocking in this many minutes after the rostered start (or out this much before the end) is flagged'],
    [SETTING.REMIND_AFTER, '60', 'Email staff who are still clocked in this long after their rostered finish. 0 = off'],
    [SETTING.CLOSING, '', 'e.g. 22:30. Used for the clock-out reminder when someone has no roster entry. Blank = only rostered staff are reminded'],
  ];
  const have = {};
  rows_(SHEET.SETTINGS).forEach(function (r) { have[String(r[0])] = true; });
  const missing = defaults.filter(function (d) { return !have[d[0]]; });
  if (missing.length) {
    const set = sheet_(SHEET.SETTINGS);
    set.getRange(set.getLastRow() + 1, 1, missing.length, 3).setValues(missing);
    set.autoResizeColumns(1, 3);
  }
  clearCache_();
}

/** Upgrades an existing install (new tabs, settings, triggers) the first time new code runs. */
function ensureUpgraded_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SCHEMA') === SCHEMA_VERSION) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (props.getProperty('SCHEMA') === SCHEMA_VERSION) return;
    ensureSheets_();
    installTriggers_();
    props.setProperty('SCHEMA', SCHEMA_VERSION);
  } finally {
    lock.releaseLock();
  }
}

function isSetUp_() {
  return PropertiesService.getScriptProperties().getProperty('SETUP_DONE') === 'yes' && !!sheet_(SHEET.STAFF);
}

function installTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['dailyCheck', 'weeklyReminder', 'clockOutReminder'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('clockOutReminder').timeBased().everyMinutes(30).create();
  ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).atHour(4).create();
  ScriptApp.newTrigger('weeklyReminder').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).create();
}

/** Run from the Apps Script editor if you lose your manager link. */
function resendMyManagerLink() {
  const owner = Session.getEffectiveUser().getEmail().toLowerCase();
  const me = readStaff_().filter(function (s) { return s.email === owner; })[0];
  if (!me) throw new Error('Owner is not in the Staff sheet');
  sendSignInLink_(me);
}

// ---------------------------------------------------------------------------
// Staff API (called from Index.html via google.script.run)
// ---------------------------------------------------------------------------

/** Email a sign-in link to a registered staff email. Never reveals whether the email exists. */
function requestLink(email) {
  email = String(email || '').trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Please enter a valid email address.');
  const cache = CacheService.getScriptCache();
  if (cache.get('link:' + email)) return 'If that email is registered, a sign-in link has been sent. Check your inbox.';
  cache.put('link:' + email, '1', 120);
  const s = readStaff_().filter(function (x) { return x.email === email && x.active; })[0];
  if (s) sendSignInLink_(s);
  return 'If that email is registered, a sign-in link has been sent. Check your inbox.';
}

function getState(token) {
  const user = auth_(token);
  return buildState_(user, settings_(), readShifts_(RECENT_ROWS));
}

function buildState_(user, s, shifts) {
  const today = ymd_(new Date());
  const upcoming = readRoster_(today, addDays_(today, 13))
    .filter(function (r) { return r.staffId === user.id; })
    .slice(0, 8)
    .map(function (r) { return { day: niceDate_(r.date), date: r.date, start: r.start, end: r.end, note: r.note, today: r.date === today }; });
  const open = openShiftFor_(shifts, user.id);
  const week = weekStartOf_(ymd_(new Date()));
  const mine = shifts.filter(function (x) { return x.staffId === user.id && x.weekStart === week; });
  let hours = 0;
  mine.forEach(function (x) { if (x.approval !== APPROVAL.REJECTED) hours += num_(x.hours); });
  return {
    name: user.name,
    role: user.role,
    appName: s[SETTING.NAME] || 'MaaMadurai',
    currency: s[SETTING.CURRENCY] || 'AUD',
    locationReady: !isNaN(parseFloat(s[SETTING.LAT])),
    open: open ? {
      status: open.status,
      clockIn: hm_(open.clockIn),
      clockInMs: open.clockIn instanceof Date ? open.clockIn.getTime() : null,
      clockInDay: niceDate_(open.date),
      breakMin: num_(open.breakMin),
      onBreakSince: hm_(open.onBreakSince),
      onBreakSinceMs: open.onBreakSince instanceof Date ? open.onBreakSince.getTime() : null,
      inLocation: open.inLocation,
    } : null,
    roster: upcoming,
    week: {
      label: weekLabel_(week),
      shifts: mine.map(staffShiftView_), // pay & rate are never sent to staff screens
      hours: round2_(hours),
    },
  };
}

/**
 * action: IN | OUT | BREAK_START | BREAK_END; loc: {lat,lng,acc} or {error} or null
 * opts: {breakMins} planned break length (BREAK_START)
 */
function punch(token, action, loc, note, opts) {
  opts = opts || {};
  const user = auth_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = new Date();
    const s = settings_();
    const where = evalLocation_(loc, s);
    note = String(note || '').slice(0, 300);
    const shifts = readShifts_(RECENT_ROWS);
    let open = openShiftFor_(shifts, user.id);
    if (open && action === 'IN') {
      markMissing_([open]); // forgot to clock out last time?
      if (open.status === STATUS.MISSING) open = null;
    }
    let msg = '';

    if (action === 'IN') {
      if (open) throw new Error('You are already clocked in (since ' + hm_(open.clockIn) + ').');
      const date = ymd_(now);
      open = {
        id: newId_('SH'), staffId: user.id, name: user.name, email: user.email, date: date,
        weekStart: weekStartOf_(date), clockIn: now, clockOut: '', breakMin: 0, onBreakSince: '',
        hours: '', rate: num_(user.rate), pay: '', inLocation: where.status, inDistance: where.distance,
        outLocation: '', outDistance: '', status: STATUS.OPEN, approval: '', reason: '',
        staffNote: note, managerNote: '', weekApproved: '', updated: now, breaks: [],
      };
      if (where.status !== LOC.ON) { open.approval = APPROVAL.NEEDS; open.reason = 'Clock-in: ' + locText_(where.status, where.distance); }
      appendRow_(SHEET.SHIFTS, shiftToRow_(open));
      shifts.push(open);
      msg = 'Clocked in at ' + hm_(now) + '.';
    } else {
      if (!open) throw new Error('You are not clocked in.');
      if (action === 'BREAK_START') {
        if (open.status === STATUS.BREAK) throw new Error('You are already on a break.');
        open.onBreakSince = now;
        open.status = STATUS.BREAK;
        const plan = Math.round(Number(opts.breakMins) || 0);
        open.breaks = (open.breaks || []).concat([{ start: now.getTime(), end: '', outLoc: where.status, outDist: where.distance,
          backLoc: '', backDist: '', plan: plan > 0 && plan <= 240 ? plan : 0 }]);
        msg = 'Break started at ' + hm_(now) + '.';
      } else if (action === 'BREAK_END') {
        if (open.status !== STATUS.BREAK) throw new Error('You are not on a break.');
        endBreak_(open, now, where);
        msg = 'Back from break at ' + hm_(now) + '. Total break today: ' + open.breakMin + ' min.';
      } else if (action === 'OUT') {
        if (open.status === STATUS.BREAK) endBreak_(open, now, where);
        open.clockOut = now;
        open.outLocation = where.status;
        open.outDistance = where.distance;
        open.status = STATUS.DONE;
        const reasons = locationReasons_(open);
        open.approval = reasons.length ? APPROVAL.NEEDS : APPROVAL.AUTO;
        open.reason = reasons.join('; ');
        recompute_(open);
        msg = 'Clocked out at ' + hm_(now) + '. ' + open.hours + ' hours worked.';
      } else {
        throw new Error('Unknown action');
      }
      if (action === 'BREAK_START' || action === 'BREAK_END') {
        const reasons = locationReasons_(open);
        if (reasons.length) { open.approval = APPROVAL.NEEDS; open.reason = reasons.join('; '); }
      }
      if (note) open.staffNote = open.staffNote ? open.staffNote + ' | ' + note : note;
      open.updated = now;
      writeShift_(open);
    }

    appendRow_(SHEET.EVENTS, [now, user.id, user.name, action,
      loc && isFinite(loc.lat) ? Number(loc.lat) : '', loc && isFinite(loc.lng) ? Number(loc.lng) : '',
      loc && isFinite(loc.acc) ? Math.round(loc.acc) : '', where.distance, where.status,
      note || (loc && loc.error ? 'GPS error: ' + String(loc.error).slice(0, 100) : ''), open.id]);

    if (where.status !== LOC.ON) {
      msg += where.status === LOC.OFF
        ? ' You are ' + fmtDist_(where.distance) + ' from the restaurant, so the manager will check this shift.'
        : ' Your location was "' + where.status + '", so the manager will check this shift.';
    }
    return { message: msg, state: buildState_(user, s, shifts) };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// Manager API
// ---------------------------------------------------------------------------

function mgrGetWeek(token, weekStart) {
  auth_(token, true);
  const s = settings_();
  const thisWeek = weekStartOf_(ymd_(new Date()));
  if (!/^\d{4}-\d{2}-\d{2}$/.test(weekStart || '')) weekStart = thisWeek;
  weekStart = weekStartOf_(weekStart);

  const staff = readStaff_();
  const shifts = readShifts_();
  markMissing_(shifts);
  const inWeek = shifts.filter(function (x) { return x.weekStart === weekStart; });
  const rosterCheck = compareRoster_(inWeek, readRoster_(weekStart, addDays_(weekStart, 6)), s);
  const byStaff = {};
  staff.forEach(function (p) { byStaff[p.id] = { id: p.id, name: p.name, active: p.active, shifts: [], hours: 0, pay: 0 }; });
  inWeek.forEach(function (x) {
    if (!byStaff[x.staffId]) byStaff[x.staffId] = { id: x.staffId, name: x.name, active: false, shifts: [], hours: 0, pay: 0 };
    const b = byStaff[x.staffId];
    const v = shiftView_(x);
    v.flags = x.approval === APPROVAL.REJECTED ? [] :
      (rosterCheck.flags[x.id] || []).concat(breakFlags_(x, Math.max(0, parseInt(s[SETTING.GRACE], 10) || 5)));
    v.rostered = rosterCheck.rostered[x.id] || '';
    b.shifts.push(v);
    if (x.approval !== APPROVAL.REJECTED) { b.hours += num_(x.hours); b.pay += num_(x.pay); }
  });
  const list = Object.keys(byStaff).map(function (k) { return byStaff[k]; })
    .filter(function (b) { return b.active || b.shifts.length; })
    .map(function (b) {
      b.noShows = rosterCheck.noShows[b.id] || [];
      b.shifts.sort(function (a, c) { return a.sortKey - c.sortKey; });
      b.hours = round2_(b.hours); b.pay = round2_(b.pay);
      return b;
    });

  const blocking = inWeek.filter(isBlocking_).length;
  const approvedRows = rows_(SHEET.TIMESHEETS).filter(function (r) { return String(r[0]) === weekStart; });
  const otherWeeks = {};
  shifts.forEach(function (x) {
    if (x.weekStart !== weekStart && isBlocking_(x) && x.weekStart < thisWeek) otherWeeks[x.weekStart] = true;
  });

  return {
    weekStart: weekStart,
    label: weekLabel_(weekStart),
    isCurrentOrFuture: weekStart >= thisWeek,
    fortnight: fortnightInfo_(weekStart, s),
    staff: list,
    totalHours: round2_(list.reduce(function (a, b) { return a + b.hours; }, 0)),
    totalPay: round2_(list.reduce(function (a, b) { return a + b.pay; }, 0)),
    blocking: blocking,
    approvedAt: approvedRows.length ? fmt_(approvedRows[0][8], 'EEE d MMM HH:mm') : '',
    approvedBy: approvedRows.length ? String(approvedRows[0][7]) : '',
    otherPendingWeeks: Object.keys(otherWeeks).sort().map(function (w) { return { weekStart: w, label: weekLabel_(w) }; }),
    currency: s[SETTING.CURRENCY] || 'AUD',
  };
}

/**
 * Edit a shift. data: {date:'yyyy-MM-dd', clockIn:'HH:mm', clockOut:'HH:mm'|'', breakMin, managerNote, decision:'approve'|'reject'|'save'}
 * If clock-out time is earlier than clock-in time the shift is treated as finishing the next day.
 */
function mgrUpdateShift(token, shiftId, data) {
  const mgr = auth_(token, true);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const shifts = readShifts_();
    const sh = shifts.filter(function (x) { return x.id === shiftId; })[0];
    if (!sh) throw new Error('Shift not found.');
    const before = { 'Clock in': fmtDT_(sh.clockIn), 'Clock out': fmtDT_(sh.clockOut), 'Break minutes': String(num_(sh.breakMin)), 'Approval': sh.approval, 'Manager note': sh.managerNote };

    applyTimes_(sh, data);
    sh.managerNote = String(data.managerNote || '').slice(0, 300);
    if (sh.clockOut instanceof Date && (sh.status === STATUS.MISSING || sh.status === STATUS.OPEN || sh.status === STATUS.BREAK)) {
      const b = lastOpenBreak_(sh);
      if (b) { b.end = Math.max(b.start, sh.clockOut.getTime()); b.backLoc = LOC.MANUAL; b.backDist = ''; }
      sh.status = STATUS.DONE;
      sh.onBreakSince = '';
    }
    if (data.decision === 'approve') {
      if (!(sh.clockOut instanceof Date)) throw new Error('Enter a clock-out time before approving.');
      sh.approval = APPROVAL.OK;
    } else if (data.decision === 'reject') {
      sh.approval = APPROVAL.REJECTED;
      sh.status = STATUS.DONE; // closes open / missing shifts so they no longer block
      sh.onBreakSince = '';
      const ob = lastOpenBreak_(sh);
      if (ob) { ob.end = ob.start; ob.backLoc = LOC.MANUAL; }
    }
    recompute_(sh);
    sh.updated = new Date();
    writeShift_(sh);

    const after = { 'Clock in': fmtDT_(sh.clockIn), 'Clock out': fmtDT_(sh.clockOut), 'Break minutes': String(num_(sh.breakMin)), 'Approval': sh.approval, 'Manager note': sh.managerNote };
    Object.keys(before).forEach(function (k) {
      if (before[k] !== after[k]) appendRow_(SHEET.AUDIT, [new Date(), mgr.email, sh.id, k, before[k], after[k]]);
    });
    return mgrGetWeek(token, sh.weekStart);
  } finally {
    lock.releaseLock();
  }
}

/** Manager adds a shift that the staff member forgot to record. */
function mgrAddShift(token, staffId, data) {
  const mgr = auth_(token, true);
  const p = readStaff_().filter(function (x) { return x.id === staffId; })[0];
  if (!p) throw new Error('Staff member not found.');
  if (!data.clockOut) throw new Error('Enter both clock-in and clock-out times.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = {
      id: newId_('SH'), staffId: p.id, name: p.name, email: p.email, date: '', weekStart: '',
      clockIn: '', clockOut: '', breakMin: 0, onBreakSince: '', hours: '', rate: num_(p.rate), pay: '',
      inLocation: LOC.MANUAL, inDistance: '', outLocation: LOC.MANUAL, outDistance: '',
      status: STATUS.DONE, approval: APPROVAL.OK, reason: 'Added by manager',
      staffNote: '', managerNote: String(data.managerNote || '').slice(0, 300), weekApproved: '', updated: new Date(),
    };
    applyTimes_(sh, data);
    recompute_(sh);
    appendRow_(SHEET.SHIFTS, shiftToRow_(sh));
    appendRow_(SHEET.AUDIT, [new Date(), mgr.email, sh.id, 'Shift added', '', fmtDT_(sh.clockIn) + ' → ' + fmtDT_(sh.clockOut)]);
    return mgrGetWeek(token, sh.weekStart);
  } finally {
    lock.releaseLock();
  }
}

/** Approve the week, save totals to the Timesheets tab and email everyone. */
function mgrApproveWeek(token, weekStart) {
  const mgr = auth_(token, true);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let result;
  try {
    weekStart = weekStartOf_(weekStart);
    const shifts = readShifts_();
    markMissing_(shifts);
    const inWeek = shifts.filter(function (x) { return x.weekStart === weekStart; });
    const blocking = inWeek.filter(isBlocking_);
    if (blocking.length) throw new Error(blocking.length + ' shift(s) still need approval or a clock-out time.');
    if (!inWeek.length) throw new Error('There are no shifts in this week.');

    const s = settings_();
    const fn = fortnightInfo_(weekStart, s);
    const now = new Date();
    const staff = readStaff_();
    const summary = summarise_(shifts, weekStart, fn);

    // Upsert Timesheets rows for this week
    const tsSheet = sheet_(SHEET.TIMESHEETS);
    const existing = rows_(SHEET.TIMESHEETS);
    for (let i = existing.length - 1; i >= 0; i--) {
      if (String(existing[i][0]) === weekStart) tsSheet.deleteRow(i + 2);
    }
    summary.people.forEach(function (p) {
      appendRow_(SHEET.TIMESHEETS, [weekStart, p.id, p.name, p.email, p.count, p.hours, p.pay, mgr.email, now, fn.start]);
    });
    inWeek.forEach(function (x) { x.weekApproved = 'Yes'; writeShift_(x); });
    result = { summary: summary, staff: staff, fn: fn, s: s };
  } finally {
    lock.releaseLock();
  }

  // Emails (outside the lock)
  const cur = result.s[SETTING.CURRENCY] || 'AUD';
  const biz = result.s[SETTING.NAME] || 'MaaMadurai';
  let sent = 0;
  result.summary.people.forEach(function (p) {
    if (!p.email) return;
    MailApp.sendEmail({
      to: p.email,
      subject: biz + ': your hours for ' + weekLabel_(weekStart) + ' (' + p.hours + ' h)',
      htmlBody: staffEmailHtml_(p, weekStart, result.fn, cur, biz),
      name: biz + ' Clocking',
    });
    sent++;
  });
  managers_(result.staff).forEach(function (m) {
    MailApp.sendEmail({
      to: m.email,
      subject: biz + ': approved timesheet ' + weekLabel_(weekStart) + ' (' + result.summary.hours + ' h, ' + money_(result.summary.pay, cur) + ')',
      htmlBody: managerEmailHtml_(result.summary, weekStart, result.fn, cur, biz, link_(m.token)),
      name: biz + ' Clocking',
    });
  });
  const week = mgrGetWeek(token, weekStart);
  week.message = 'Week approved. Summary emailed to ' + sent + ' staff and the manager.';
  return week;
}

function mgrListStaff(token) {
  auth_(token, true);
  return readStaff_().map(function (p) {
    return { id: p.id, name: p.name, email: p.email, rate: num_(p.rate), role: p.role, active: p.active };
  });
}

/** data: {id?, name, email, rate, role, active} */
function mgrSaveStaff(token, data) {
  const mgr = auth_(token, true);
  const name = String(data.name || '').trim();
  const email = String(data.email || '').trim().toLowerCase();
  const rate = Number(data.rate);
  if (!name) throw new Error('Enter a name.');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Enter a valid email.');
  if (!(rate >= 0)) throw new Error('Enter an hourly rate (e.g. 28.50).');
  const role = data.role === 'Manager' ? 'Manager' : 'Staff';
  const active = data.active === false ? 'No' : 'Yes';

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const staff = readStaff_(true);
    if (staff.some(function (p) { return p.email === email && p.id !== data.id; })) throw new Error('That email is already used by another staff member.');
    let p;
    if (data.id) {
      p = staff.filter(function (x) { return x.id === data.id; })[0];
      if (!p) throw new Error('Staff member not found.');
      if (p.email === mgr.email && (role !== 'Manager' || active !== 'Yes')) throw new Error('You cannot remove your own manager access.');
      sheet_(SHEET.STAFF).getRange(p.row, 2, 1, 5).setValues([[name, email, rate, role, active]]);
      clearCache_();
      return { staff: mgrListStaff(token), message: 'Saved ' + name + '.' };
    }
    p = { id: newId_('S'), name: name, email: email, rate: rate, role: role, active: true, token: newToken_() };
    appendRow_(SHEET.STAFF, [p.id, name, email, rate, role, active, p.token, new Date()]);
    clearCache_();
    sendSignInLink_(p);
    return { staff: mgrListStaff(token), message: 'Added ' + name + ' and emailed their sign-in link to ' + email + '.' };
  } finally {
    lock.releaseLock();
  }
}

/** Email a staff member their sign-in link. reset=true creates a new link (old one stops working). */
function mgrSendLink(token, staffId, reset) {
  auth_(token, true);
  const p = readStaff_(true).filter(function (x) { return x.id === staffId; })[0];
  if (!p) throw new Error('Staff member not found.');
  if (reset) {
    p.token = newToken_();
    sheet_(SHEET.STAFF).getRange(p.row, ST['Sign-in token'] + 1).setValue(p.token);
    clearCache_();
  }
  sendSignInLink_(p);
  return (reset ? 'New link created and emailed to ' : 'Sign-in link emailed to ') + p.email + '.';
}

function mgrGetSettings(token) {
  auth_(token, true);
  const s = settings_();
  return {
    name: s[SETTING.NAME], address: s[SETTING.ADDRESS] || DEFAULT_ADDRESS, lat: s[SETTING.LAT], lng: s[SETTING.LNG], radius: s[SETTING.RADIUS],
    currency: s[SETTING.CURRENCY], fortnight: s[SETTING.FORTNIGHT], sheetUrl: ss_().getUrl(),
    grace: s[SETTING.GRACE] || '5', remindAfter: s[SETTING.REMIND_AFTER] || '60', closing: s[SETTING.CLOSING] || '',
  };
}

/** data: {lat, lng, radius, fortnight, name} */
function mgrSaveSettings(token, data) {
  auth_(token, true);
  const upd = {};
  if (data.lat !== undefined && data.lat !== '') {
    const lat = Number(data.lat), lng = Number(data.lng);
    if (!(lat >= -90 && lat <= 90 && lng >= -180 && lng <= 180)) throw new Error('Invalid location.');
    upd[SETTING.LAT] = lat.toFixed(6);
    upd[SETTING.LNG] = lng.toFixed(6);
  }
  if (data.radius !== undefined) {
    const r = Number(data.radius);
    if (!(r >= 20 && r <= 5000)) throw new Error('Radius must be between 20 and 5000 metres.');
    upd[SETTING.RADIUS] = String(Math.round(r));
  }
  if (data.fortnight) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(data.fortnight)) throw new Error('Fortnight start must be a date.');
    upd[SETTING.FORTNIGHT] = weekStartOf_(data.fortnight);
  }
  if (data.name) upd[SETTING.NAME] = String(data.name).slice(0, 60);
  if (data.grace !== undefined && data.grace !== '') {
    const g = Number(data.grace);
    if (!(g >= 0 && g <= 120)) throw new Error('Grace must be 0–120 minutes.');
    upd[SETTING.GRACE] = String(Math.round(g));
  }
  if (data.remindAfter !== undefined && data.remindAfter !== '') {
    const m = Number(data.remindAfter);
    if (!(m >= 0 && m <= 720)) throw new Error('Reminder must be 0–720 minutes (0 = off).');
    upd[SETTING.REMIND_AFTER] = String(Math.round(m));
  }
  if (data.closing !== undefined) {
    if (data.closing && !/^([01]?\d|2[0-3]):[0-5]\d$/.test(data.closing)) throw new Error('Closing time must look like 22:30.');
    upd[SETTING.CLOSING] = data.closing ? hmText_(data.closing) : '';
  }
  saveSettings_(upd);
  return mgrGetSettings(token);
}

function saveSettings_(upd) {
  clearCache_();
  const sh = sheet_(SHEET.SETTINGS);
  const rows = rows_(SHEET.SETTINGS);
  Object.keys(upd).forEach(function (k) {
    const i = rows.findIndex(function (r) { return r[0] === k; });
    if (i >= 0) sh.getRange(i + 2, 2).setValue(upd[k]);
    else appendRow_(SHEET.SETTINGS, [k, upd[k], '']);
  });
  clearCache_();
}

// ---------------------------------------------------------------------------
// Scheduled jobs
// ---------------------------------------------------------------------------

/** Every day ~4am: flag shifts where staff forgot to clock out. */
function dailyCheck() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { markMissing_(); } finally { lock.releaseLock(); }
}

/** Every Monday ~7am: send the manager last week's timesheet to approve. */
function weeklyReminder() {
  dailyCheck();
  const s = settings_();
  const biz = s[SETTING.NAME] || 'MaaMadurai';
  const cur = s[SETTING.CURRENCY] || 'AUD';
  const week = addDays_(weekStartOf_(ymd_(new Date())), -7);
  const shifts = readShifts_();
  const inWeek = shifts.filter(function (x) { return x.weekStart === week; });
  if (!inWeek.length) return;
  const blocking = inWeek.filter(isBlocking_).length;
  const summary = summarise_(shifts, week, fortnightInfo_(week, s));
  managers_(readStaff_()).forEach(function (m) {
    const url = link_(m.token) + '&page=week&week=' + week;
    MailApp.sendEmail({
      to: m.email,
      subject: biz + ': timesheet ready to approve (' + weekLabel_(week) + ')' + (blocking ? ', ' + blocking + ' need attention' : ''),
      htmlBody:
        '<div style="font-family:Arial,sans-serif;font-size:15px">' +
        '<p>The timesheet for <b>' + weekLabel_(week) + '</b> is ready.</p>' +
        (blocking ? '<p style="color:#b45309"><b>' + blocking + ' shift(s) need your approval</b> (off-site clock-ins or missing clock-outs).</p>' : '<p>All shifts were recorded on site.</p>') +
        summaryTable_(summary.people, cur, false) +
        '<p><a href="' + url + '" style="background:#b91c1c;color:#fff;padding:12px 18px;border-radius:8px;text-decoration:none;display:inline-block">Review &amp; approve</a></p>' +
        '<p style="color:#666;font-size:13px">After you approve, each staff member is emailed their hours and pay.</p></div>',
      name: biz + ' Clocking',
    });
  });
}

/** Flags open shifts that were never clocked out. Pass shifts to reuse an existing read. */
function markMissing_(shifts) {
  const s = settings_();
  const cutoff = parseInt(s[SETTING.MISSING_HOUR], 10);
  const now = new Date();
  const today = ymd_(now);
  const hour = parseInt(fmt_(now, 'H'), 10);
  (shifts || readShifts_()).forEach(function (x) {
    if (x.status !== STATUS.OPEN && x.status !== STATUS.BREAK) return;
    const ageH = x.clockIn instanceof Date ? (now - x.clockIn) / 3600000 : 99;
    const pastCutoff = x.date < today && hour >= (isNaN(cutoff) ? 4 : cutoff);
    if (ageH > MAX_SHIFT_HOURS || pastCutoff) {
      x.status = STATUS.MISSING;
      x.approval = APPROVAL.NEEDS;
      x.reason = x.reason ? x.reason + '; No clock-out' : 'No clock-out';
      x.updated = now;
      writeShift_(x);
    }
  });
}

// ---------------------------------------------------------------------------
// Roster
// ---------------------------------------------------------------------------

/** 75 → "1 h 15 min" */
function fmtMin_(n) {
  n = Math.round(n);
  return n < 60 ? n + ' min' : Math.floor(n / 60) + ' h' + (n % 60 ? ' ' + (n % 60) + ' min' : '');
}

/** Roster entries with fromYmd <= date <= toYmd, sorted by date and start. */
function readRoster_(fromYmd, toYmd) {
  const sh = sheet_(SHEET.ROSTER);
  if (!sh) return [];
  const out = [];
  rows_(SHEET.ROSTER).forEach(function (r, i) {
    const date = r[RO['Date']] instanceof Date ? ymd_(r[RO['Date']]) : String(r[RO['Date']]).trim();
    if (!r[RO['Roster ID']] || date < fromYmd || date > toYmd) return;
    out.push({
      row: i + 2, id: String(r[RO['Roster ID']]), date: date, staffId: String(r[RO['Staff ID']]),
      name: String(r[RO['Name']]), start: hmText_(r[RO['Start']]), end: hmText_(r[RO['End']]), note: String(r[RO['Note']] || ''),
    });
  });
  return out.sort(function (a, b) { return (a.date + a.start) < (b.date + b.start) ? -1 : 1; });
}

/** Accepts "9:30", "09:30" or a time value typed straight into the sheet. */
function hmText_(v) {
  if (v instanceof Date) return fmt_(v, 'HH:mm');
  const m = String(v || '').trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}

/** Start / end Date objects of a roster entry (end on the next day if it is earlier than start). */
function rosterTimes_(r) {
  if (!r.start || !r.end) return null;
  const start = parseLocal_(r.date, r.start);
  let end = parseLocal_(r.date, r.end);
  if (end <= start) end = parseLocal_(addDays_(r.date, 1), r.end);
  return { start: start, end: end };
}

function rosterView_(r) {
  const t = rosterTimes_(r);
  return { id: r.id, date: r.date, day: niceDate_(r.date), staffId: r.staffId, name: r.name, start: r.start, end: r.end,
    note: r.note, hours: t ? round2_((t.end - t.start) / 3600000) : 0, nextDay: !!(t && ymd_(t.end) !== r.date) };
}

/**
 * Compares worked shifts with the roster.
 * flags[shiftId]   e.g. ['Late 12 min', 'Left early 20 min'] or ['Not rostered']
 * rostered[shiftId] e.g. '10:00–15:00'
 * noShows[staffId] rostered shifts in the past with no matching worked shift
 */
function compareRoster_(shifts, roster, s) {
  const grace = Math.max(0, parseInt(s[SETTING.GRACE], 10) || 5);
  const used = {}, flags = {}, rostered = {}, noShows = {};
  const now = new Date();
  shifts.slice().sort(function (a, b) { return a.clockIn - b.clockIn; }).forEach(function (x) {
    if (x.approval === APPROVAL.REJECTED || !(x.clockIn instanceof Date)) return;
    const options = roster.filter(function (r) { return r.staffId === x.staffId && r.date === x.date && !used[r.id] && rosterTimes_(r); });
    if (!options.length) { flags[x.id] = ['Not rostered']; return; }
    options.sort(function (a, b) { return Math.abs(rosterTimes_(a).start - x.clockIn) - Math.abs(rosterTimes_(b).start - x.clockIn); });
    const r = options[0], t = rosterTimes_(r);
    used[r.id] = true;
    rostered[x.id] = r.start + '–' + r.end;
    const f = [];
    const lateMin = Math.round((x.clockIn - t.start) / 60000);
    if (lateMin > grace) f.push('Late ' + fmtMin_(lateMin));
    if (x.clockOut instanceof Date) {
      const earlyMin = Math.round((t.end - x.clockOut) / 60000);
      if (earlyMin > grace) f.push('Left early ' + fmtMin_(earlyMin));
    }
    flags[x.id] = f;
  });
  roster.forEach(function (r) {
    const t = rosterTimes_(r);
    if (used[r.id] || !t || t.start > now) return;
    (noShows[r.staffId] = noShows[r.staffId] || []).push({ day: niceDate_(r.date), start: r.start, end: r.end });
  });
  return { flags: flags, rostered: rostered, noShows: noShows };
}

function mgrGetRoster(token, weekStart) {
  auth_(token, true);
  const s = settings_();
  const thisWeek = weekStartOf_(ymd_(new Date()));
  weekStart = /^\d{4}-\d{2}-\d{2}$/.test(weekStart || '') ? weekStartOf_(weekStart) : thisWeek;
  const entries = readRoster_(weekStart, addDays_(weekStart, 6)).map(rosterView_);
  const staff = readStaff_().filter(function (p) { return p.active; });
  const totals = {};
  entries.forEach(function (e) { totals[e.staffId] = (totals[e.staffId] || 0) + e.hours; });
  return {
    weekStart: weekStart,
    label: weekLabel_(weekStart),
    days: [0, 1, 2, 3, 4, 5, 6].map(function (i) {
      const d = addDays_(weekStart, i);
      return { date: d, day: niceDate_(d), entries: entries.filter(function (e) { return e.date === d; }) };
    }),
    staff: staff.map(function (p) {
      const h = round2_(totals[p.id] || 0);
      return { id: p.id, name: p.name, hours: h, cost: round2_(h * num_(p.rate)) };
    }),
    totalHours: round2_(entries.reduce(function (a, e) { return a + e.hours; }, 0)),
    totalCost: round2_(staff.reduce(function (a, p) { return a + (totals[p.id] || 0) * num_(p.rate); }, 0)),
    currency: s[SETTING.CURRENCY] || 'AUD',
  };
}

/** data: {id?, staffId, date, start, end, note} */
function mgrSaveRoster(token, data) {
  const mgr = auth_(token, true);
  const p = readStaff_().filter(function (x) { return x.id === data.staffId; })[0];
  if (!p) throw new Error('Choose a staff member.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(data.date || '')) throw new Error('Choose a date.');
  const hmRe = /^([01]?\d|2[0-3]):[0-5]\d$/;
  if (!hmRe.test(data.start || '') || !hmRe.test(data.end || '')) throw new Error('Enter start and finish times like 10:00.');
  const start = hmText_(data.start), end = hmText_(data.end);
  if (start === end) throw new Error('Start and finish cannot be the same time.');
  const note = String(data.note || '').slice(0, 200);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET.ROSTER);
    if (data.id) {
      const r = readRoster_('0000-00-00', '9999-12-31').filter(function (x) { return x.id === data.id; })[0];
      if (!r) throw new Error('Roster entry not found.');
      sh.getRange(r.row, 1, 1, 8).setValues([[r.id, data.date, p.id, p.name, start, end, note, new Date()]]);
    } else {
      appendRow_(SHEET.ROSTER, [newId_('R'), data.date, p.id, p.name, start, end, note, new Date()]);
    }
  } finally {
    lock.releaseLock();
  }
  const out = mgrGetRoster(token, data.date);
  out.message = 'Saved ' + p.name + ' ' + niceDate_(data.date) + ' ' + start + '–' + end + '.';
  return out;
}

function mgrDeleteRoster(token, id) {
  auth_(token, true);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let date;
  try {
    const r = readRoster_('0000-00-00', '9999-12-31').filter(function (x) { return x.id === id; })[0];
    if (!r) throw new Error('Roster entry not found.');
    date = r.date;
    sheet_(SHEET.ROSTER).deleteRow(r.row);
  } finally {
    lock.releaseLock();
  }
  const out = mgrGetRoster(token, date);
  out.message = 'Removed.';
  return out;
}

/** Copies the previous week's roster into weekStart (skips entries that already exist). */
function mgrCopyRoster(token, weekStart) {
  auth_(token, true);
  weekStart = weekStartOf_(weekStart);
  const from = addDays_(weekStart, -7);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let added = 0;
  try {
    const existing = readRoster_(weekStart, addDays_(weekStart, 6));
    const key = function (e) { return e.staffId + '|' + e.date + '|' + e.start; };
    const have = {};
    existing.forEach(function (e) { have[key(e)] = true; });
    const active = {};
    readStaff_().forEach(function (p) { if (p.active) active[p.id] = p; });
    const rows = [];
    readRoster_(from, addDays_(from, 6)).forEach(function (e) {
      const copy = { staffId: e.staffId, date: addDays_(e.date, 7), start: e.start };
      if (have[key(copy)] || !active[e.staffId]) return;
      rows.push([newId_('R'), copy.date, e.staffId, active[e.staffId].name, e.start, e.end, e.note, new Date()]);
    });
    if (rows.length) {
      const sh = sheet_(SHEET.ROSTER);
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
    }
    added = rows.length;
  } finally {
    lock.releaseLock();
  }
  const out = mgrGetRoster(token, weekStart);
  out.message = added ? 'Copied ' + added + ' shift(s) from the previous week.' : 'Nothing to copy (previous week is empty or already copied).';
  return out;
}

/** Emails each staff member their shifts for the week. */
function mgrEmailRoster(token, weekStart) {
  auth_(token, true);
  weekStart = weekStartOf_(weekStart);
  const s = settings_();
  const biz = s[SETTING.NAME] || 'MaaMadurai';
  const entries = readRoster_(weekStart, addDays_(weekStart, 6));
  let sent = 0;
  readStaff_().forEach(function (p) {
    if (!p.active || !p.email) return;
    const mine = entries.filter(function (e) { return e.staffId === p.id; });
    if (!mine.length) return;
    const td = 'style="padding:6px 10px;border-bottom:1px solid #eee"';
    const rows = mine.map(function (e) {
      return '<tr><td ' + td + '>' + niceDate_(e.date) + '</td><td ' + td + '><b>' + e.start + '–' + e.end + '</b></td><td ' + td + '>' + esc_(e.note) + '</td></tr>';
    }).join('');
    MailApp.sendEmail({
      to: p.email,
      subject: biz + ': your roster for ' + weekLabel_(weekStart),
      body: 'Hi ' + p.name + ',\n\nYour shifts for ' + weekLabel_(weekStart) + ':\n' +
        mine.map(function (e) { return '- ' + niceDate_(e.date) + ' ' + e.start + '–' + e.end + (e.note ? ' (' + e.note + ')' : ''); }).join('\n') +
        '\n\nOpen the app: ' + link_(p.token),
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:15px"><p>Hi ' + esc_(p.name) + ',</p>' +
        '<p>Your shifts for <b>' + weekLabel_(weekStart) + '</b>:</p><table style="border-collapse:collapse;font-size:14px">' + rows + '</table>' +
        '<p><a href="' + link_(p.token) + '">Open the clock app</a> to see your roster any time.</p>' +
        '<p>Thanks,<br>' + esc_(biz) + '</p></div>',
      name: biz + ' Clocking',
    });
    sent++;
  });
  return sent ? 'Roster emailed to ' + sent + ' staff.' : 'No one is rostered that week.';
}

// ---------------------------------------------------------------------------
// Clock-out reminder (runs every 30 minutes)
// ---------------------------------------------------------------------------

function clockOutReminder() {
  const s = settings_();
  const after = parseInt(s[SETTING.REMIND_AFTER], 10);
  if (!(after > 0)) return;
  const closing = hmText_(s[SETTING.CLOSING]);
  const now = new Date();
  const open = readShifts_(RECENT_ROWS).filter(function (x) {
    return (x.status === STATUS.OPEN || x.status === STATUS.BREAK) && x.clockIn instanceof Date;
  });
  if (!open.length) return;
  const today = ymd_(now);
  const roster = readRoster_(addDays_(today, -2), today);
  const staff = readStaff_();
  const cache = CacheService.getScriptCache();
  const biz = s[SETTING.NAME] || 'MaaMadurai';

  open.forEach(function (x) {
    if (cache.get('remind:' + x.id)) return;
    let finish = null, why = '';
    roster.filter(function (r) { return r.staffId === x.staffId && r.date === x.date; }).forEach(function (r) {
      const t = rosterTimes_(r);
      if (t && t.end > x.clockIn && (!finish || t.end > finish)) { finish = t.end; why = 'you were rostered until ' + r.end; }
    });
    if (!finish && closing) {
      finish = parseLocal_(x.date, closing);
      if (finish <= x.clockIn) finish = parseLocal_(addDays_(x.date, 1), closing);
      why = 'closing time is ' + closing;
    }
    if (!finish || now - finish < after * 60000) return;
    const p = staff.filter(function (q) { return q.id === x.staffId; })[0];
    if (!p || !p.email || !p.active) return;

    const url = link_(p.token);
    MailApp.sendEmail({
      to: p.email,
      subject: biz + ': you are still clocked in',
      body: 'Hi ' + p.name + ',\n\nYou are still clocked in since ' + hm_(x.clockIn) + ' (' + why + ').\n' +
        'If you have finished, please clock out now: ' + url + '\n\nIf you forgot and left earlier, tell your manager what time you finished.',
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:15px"><p>Hi ' + esc_(p.name) + ',</p>' +
        '<p>You are <b>still clocked in</b> since ' + hm_(x.clockIn) + ' (' + esc_(why) + ').</p>' +
        '<p><a href="' + url + '" style="background:#b91c1c;color:#fff;padding:12px 18px;border-radius:8px;text-decoration:none;display:inline-block">Clock out now</a></p>' +
        '<p>If you forgot and left earlier, tell your manager what time you finished so they can fix it.</p>' +
        '<p style="color:#666;font-size:13px">If the button does not work: ' + url + '</p></div>',
      name: biz + ' Clocking',
    });
    cache.put('remind:' + x.id, '1', 21600); // at most one reminder every 6 hours per shift
    appendRow_(SHEET.EVENTS, [now, p.id, p.name, 'REMINDER', '', '', '', '', '', 'Clock-out reminder emailed (' + why + ')', x.id]);
  });
}

// ---------------------------------------------------------------------------
// Emails
// ---------------------------------------------------------------------------

function sendSignInLink_(p) {
  const s = settings_();
  const biz = s[SETTING.NAME] || 'MaaMadurai';
  const url = link_(p.token);
  if (!url) throw new Error('Deploy the web app first (Deploy → New deployment → Web app).');
  MailApp.sendEmail({
    to: p.email,
    subject: biz + ': your clock in / clock out link',
    body: 'Hi ' + p.name + ',\n\nYour personal clock in / clock out link for ' + biz + ':\n' + url + '\n\nOpen it on your phone and add it to your home screen. Do not share this link.',
    htmlBody:
      '<div style="font-family:Arial,sans-serif;font-size:15px">' +
      '<p>Hi ' + esc_(p.name) + ',</p>' +
      '<p>This is your personal link for clocking in and out at ' + esc_(biz) + (p.role === 'Manager' ? ' (manager access)' : '') + '.</p>' +
      '<p><a href="' + url + '" style="background:#b91c1c;color:#fff;padding:12px 18px;border-radius:8px;text-decoration:none;display:inline-block">Open my clock</a></p>' +
      '<p>If the button does not work, copy this link into your browser:<br><a href="' + url + '">' + url + '</a></p>' +
      '<p><b>Tip:</b> open the link on your phone, then use <i>Share → Add to Home Screen</i> (iPhone) or <i>⋮ → Add to Home screen</i> (Android) so it works like an app.</p>' +
      '<p style="color:#666;font-size:13px">Do not share this link. It signs in as you. If you lose it, open the app and request a new link with this email address.</p></div>',
    name: biz + ' Clocking',
  });
}

function summarise_(shifts, weekStart, fn) {
  const people = {};
  let hours = 0, pay = 0;
  shifts.forEach(function (x) {
    if (x.approval === APPROVAL.REJECTED) return;
    const inThisWeek = x.weekStart === weekStart;
    const inFortnight = fn.isSecondWeek && (x.weekStart === fn.start || x.weekStart === weekStart);
    if (!inThisWeek && !inFortnight) return;
    if (!people[x.staffId]) people[x.staffId] = { id: x.staffId, name: x.name, email: x.email, count: 0, hours: 0, pay: 0, fnHours: 0, fnPay: 0, shifts: [] };
    const p = people[x.staffId];
    if (inThisWeek) {
      p.count++; p.hours += num_(x.hours); p.pay += num_(x.pay); p.shifts.push(x);
      hours += num_(x.hours); pay += num_(x.pay);
    }
    if (inFortnight) { p.fnHours += num_(x.hours); p.fnPay += num_(x.pay); }
  });
  const list = Object.keys(people).map(function (k) {
    const p = people[k];
    p.hours = round2_(p.hours); p.pay = round2_(p.pay); p.fnHours = round2_(p.fnHours); p.fnPay = round2_(p.fnPay);
    p.shifts.sort(function (a, b) { return a.clockIn - b.clockIn; });
    return p;
  }).filter(function (p) { return p.count > 0; }).sort(function (a, b) { return a.name < b.name ? -1 : 1; });
  return { people: list, hours: round2_(hours), pay: round2_(pay), fn: fn };
}

function summaryTable_(people, cur, withFortnight) {
  const th = 'style="text-align:left;padding:6px 10px;border-bottom:2px solid #ddd"';
  const td = 'style="padding:6px 10px;border-bottom:1px solid #eee"';
  let h = '<table style="border-collapse:collapse;font-size:14px"><tr><th ' + th + '>Staff</th><th ' + th + '>Shifts</th><th ' + th + '>Hours</th><th ' + th + '>Pay</th>' +
    (withFortnight ? '<th ' + th + '>Fortnight hours</th><th ' + th + '>Fortnight pay</th>' : '') + '</tr>';
  let th_ = 0, tp = 0, fh = 0, fp = 0;
  people.forEach(function (p) {
    th_ += p.hours; tp += p.pay; fh += p.fnHours; fp += p.fnPay;
    h += '<tr><td ' + td + '>' + esc_(p.name) + '</td><td ' + td + '>' + p.count + '</td><td ' + td + '>' + p.hours + '</td><td ' + td + '>' + money_(p.pay, cur) + '</td>' +
      (withFortnight ? '<td ' + td + '>' + p.fnHours + '</td><td ' + td + '>' + money_(p.fnPay, cur) + '</td>' : '') + '</tr>';
  });
  h += '<tr><td ' + td + '><b>Total</b></td><td ' + td + '></td><td ' + td + '><b>' + round2_(th_) + '</b></td><td ' + td + '><b>' + money_(tp, cur) + '</b></td>' +
    (withFortnight ? '<td ' + td + '><b>' + round2_(fh) + '</b></td><td ' + td + '><b>' + money_(fp, cur) + '</b></td>' : '') + '</tr></table>';
  return h;
}

function staffEmailHtml_(p, weekStart, fn, cur, biz) {
  // Hours only. Pay amounts are shown to managers only.
  const td = 'style="padding:6px 10px;border-bottom:1px solid #eee"';
  const th = 'style="text-align:left;padding:6px 10px;border-bottom:2px solid #ddd"';
  let rows = '';
  p.shifts.forEach(function (x) {
    rows += '<tr><td ' + td + '>' + niceDate_(x.date) + '</td><td ' + td + '>' + hm_(x.clockIn) + '–' + hm_(x.clockOut) + '</td><td ' + td + '>' + num_(x.breakMin) + ' min' + breaksView_(x).filter(function (b) { return b.end; }).map(function (b) { return '<br><span style="color:#666;font-size:12px">' + b.start + '–' + b.end + '</span>'; }).join('') + '</td><td ' + td + '>' + x.hours + '</td></tr>';
  });
  return '<div style="font-family:Arial,sans-serif;font-size:15px">' +
    '<p>Hi ' + esc_(p.name) + ',</p>' +
    '<p>Your timesheet for <b>' + weekLabel_(weekStart) + '</b> has been approved.</p>' +
    '<table style="border-collapse:collapse;font-size:14px"><tr><th ' + th + '>Day</th><th ' + th + '>Time</th><th ' + th + '>Break</th><th ' + th + '>Hours</th></tr>' + rows +
    '<tr><td ' + td + '><b>Total</b></td><td ' + td + '></td><td ' + td + '></td><td ' + td + '><b>' + p.hours + '</b></td></tr></table>' +
    (fn.isSecondWeek
      ? '<p><b>Pay fortnight ' + fortnightLabel_(fn) + ':</b> ' + p.fnHours + ' hours in total.</p>'
      : '<p style="color:#666">This is week 1 of the pay fortnight ' + fortnightLabel_(fn) + '.</p>') +
    '<p style="color:#666;font-size:13px">If any times look wrong, please speak to your manager.</p>' +
    '<p>Thanks,<br>' + esc_(biz) + '</p></div>';
}

function managerEmailHtml_(summary, weekStart, fn, cur, biz, url) {
  return '<div style="font-family:Arial,sans-serif;font-size:15px">' +
    '<p>Timesheet for <b>' + weekLabel_(weekStart) + '</b> approved.</p>' +
    summaryTable_(summary.people, cur, fn.isSecondWeek) +
    (fn.isSecondWeek ? '<p><b>This completes the pay fortnight ' + fortnightLabel_(fn) + '.</b> Use the fortnight columns for payroll.</p>'
      : '<p style="color:#666">Week 1 of pay fortnight ' + fortnightLabel_(fn) + '.</p>') +
    '<p style="color:#666;font-size:13px">Gross pay before tax and super. Details are in the Timesheets and Shifts tabs of the Google Sheet.' +
    (url ? ' <a href="' + url + '">Open the app</a>.' : '') + '</p></div>';
}

// ---------------------------------------------------------------------------
// Data access
// ---------------------------------------------------------------------------

// Per-request memo (cleared automatically: each request is a fresh execution)
const MEMO_ = {};
const CACHE_TTL_ = 600; // seconds that Staff / Settings stay in CacheService

function ss_() {
  if (MEMO_.ss) return MEMO_.ss;
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
    if (!id) throw new Error('This script must be created from the Google Sheet (Extensions → Apps Script).');
    ss = SpreadsheetApp.openById(id);
  }
  return (MEMO_.ss = ss);
}
function sheet_(name) {
  MEMO_.sheets = MEMO_.sheets || {};
  return MEMO_.sheets[name] || (MEMO_.sheets[name] = ss_().getSheetByName(name));
}
function cacheGet_(key) {
  try { const v = CacheService.getScriptCache().get(key); return v ? JSON.parse(v) : null; } catch (e) { return null; }
}
function cachePut_(key, val) {
  try { CacheService.getScriptCache().put(key, JSON.stringify(val), CACHE_TTL_); } catch (e) { /* too big etc. */ }
}
/** Call after anything changes the Staff or Settings tab. */
function clearCache_() {
  delete MEMO_.staff; delete MEMO_.settings;
  try { CacheService.getScriptCache().removeAll(['staff', 'settings']); } catch (e) { /* ignore */ }
}
/** Run from the Apps Script editor after editing the Staff or Settings tab by hand (otherwise it updates within 10 minutes). */
function refreshCache() { clearCache_(); }

function rows_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS[name].length).getValues();
}

function appendRow_(name, row) {
  const sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
}

function settings_() {
  if (MEMO_.settings) return MEMO_.settings;
  let o = cacheGet_('settings');
  if (!o) {
    o = {};
    rows_(SHEET.SETTINGS).forEach(function (r) { if (r[0]) o[String(r[0])] = r[1] instanceof Date ? ymd_(r[1]) : String(r[1]); });
    cachePut_('settings', o);
  }
  return (MEMO_.settings = o);
}

/** Reads staff and fills in any missing ID / token / defaults (so the manager can add staff straight into the sheet). */
function readStaff_(fresh) {
  if (!fresh) {
    if (MEMO_.staff) return MEMO_.staff;
    const cached = cacheGet_('staff');
    if (cached) return (MEMO_.staff = cached);
  }
  const sh = sheet_(SHEET.STAFF);
  const rows = rows_(SHEET.STAFF);
  const out = [];
  rows.forEach(function (r, i) {
    if (!r[ST['Email']] && !r[ST['Name']]) return;
    let dirty = false;
    if (!r[ST['Staff ID']]) { r[ST['Staff ID']] = newId_('S'); dirty = true; }
    if (!r[ST['Sign-in token']]) { r[ST['Sign-in token']] = newToken_(); dirty = true; }
    if (!r[ST['Role']]) { r[ST['Role']] = 'Staff'; dirty = true; }
    if (!r[ST['Active']]) { r[ST['Active']] = 'Yes'; dirty = true; }
    if (!r[ST['Added']]) { r[ST['Added']] = new Date(); dirty = true; }
    if (dirty) sh.getRange(i + 2, 1, 1, r.length).setValues([r]);
    out.push({
      row: i + 2,
      id: String(r[ST['Staff ID']]),
      name: String(r[ST['Name']]).trim(),
      email: String(r[ST['Email']]).trim().toLowerCase(),
      rate: num_(r[ST['Hourly rate']]),
      role: /^manager$/i.test(String(r[ST['Role']]).trim()) ? 'Manager' : 'Staff',
      active: !/^(no|n|false|0)$/i.test(String(r[ST['Active']]).trim()),
      token: String(r[ST['Sign-in token']]),
    });
  });
  cachePut_('staff', out);
  return (MEMO_.staff = out);
}

function findStaffByToken_(token) {
  return readStaff_().filter(function (s) { return s.token === token && s.active; })[0] || null;
}

function auth_(token, managerOnly) {
  const u = /^[a-f0-9]{32}$/.test(token || '') ? findStaffByToken_(token) : null;
  if (!u) throw new Error('Your sign-in link is not valid any more. Please request a new one.');
  if (managerOnly && u.role !== 'Manager') throw new Error('Manager access only.');
  return u;
}

function managers_(staff) {
  return staff.filter(function (s) { return s.role === 'Manager' && s.active && s.email; });
}

/** recent: only read the last N rows (enough for staff screens; much faster as the sheet grows). */
function readShifts_(recent) {
  const sh = sheet_(SHEET.SHIFTS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const first = recent ? Math.max(2, last - recent + 1) : 2;
  const values = sh.getRange(first, 1, last - first + 1, HEADERS[SHEET.SHIFTS].length).getValues();
  return values.map(function (r, i) {
    return {
      row: first + i,
      id: String(r[SH['Shift ID']]),
      staffId: String(r[SH['Staff ID']]),
      name: String(r[SH['Name']]),
      email: String(r[SH['Email']]),
      date: r[SH['Date']] instanceof Date ? ymd_(r[SH['Date']]) : String(r[SH['Date']]),
      weekStart: r[SH['Week start']] instanceof Date ? ymd_(r[SH['Week start']]) : String(r[SH['Week start']]),
      clockIn: r[SH['Clock in']],
      clockOut: r[SH['Clock out']],
      breakMin: r[SH['Break minutes']],
      onBreakSince: r[SH['On break since']],
      hours: r[SH['Worked hours']],
      rate: r[SH['Hourly rate']],
      pay: r[SH['Pay']],
      inLocation: String(r[SH['In location']]),
      inDistance: r[SH['In distance (m)']],
      outLocation: String(r[SH['Out location']]),
      outDistance: r[SH['Out distance (m)']],
      status: String(r[SH['Status']]),
      approval: String(r[SH['Approval']]),
      reason: String(r[SH['Approval reason']]),
      staffNote: String(r[SH['Staff note']]),
      managerNote: String(r[SH['Manager note']]),
      weekApproved: String(r[SH['Week approved']]),
      updated: r[SH['Updated']],
      breaks: parseBreaks_(r[SH['Breaks']]),
    };
  }).filter(function (x) { return x.id; });
}

function shiftToRow_(x) {
  return [x.id, x.staffId, x.name, x.email, x.date, x.weekStart, x.clockIn, x.clockOut, x.breakMin,
    x.onBreakSince, x.hours, x.rate, x.pay, x.inLocation, x.inDistance, x.outLocation, x.outDistance,
    x.status, x.approval, x.reason, x.staffNote, x.managerNote, x.weekApproved, x.updated,
    x.breaks && x.breaks.length ? JSON.stringify(x.breaks) : ''];
}

function writeShift_(x) {
  if (!x.row) throw new Error('Shift has no row');
  const row = shiftToRow_(x);
  sheet_(SHEET.SHIFTS).getRange(x.row, 1, 1, row.length).setValues([row]);
}

function openShiftFor_(shifts, staffId) {
  return shifts.filter(function (x) {
    return x.staffId === staffId && (x.status === STATUS.OPEN || x.status === STATUS.BREAK);
  })[0] || null;
}

function isBlocking_(x) {
  if (x.approval === APPROVAL.REJECTED) return false;
  return x.approval === APPROVAL.NEEDS || x.status === STATUS.MISSING ||
    x.status === STATUS.OPEN || x.status === STATUS.BREAK;
}

// ---------------------------------------------------------------------------
// Calculations
// ---------------------------------------------------------------------------

function endBreak_(sh, now, where) {
  if (sh.onBreakSince instanceof Date) {
    sh.breakMin = num_(sh.breakMin) + Math.max(0, Math.round((now - sh.onBreakSince) / 60000));
  }
  const b = lastOpenBreak_(sh);
  if (b) {
    b.end = now.getTime();
    b.backLoc = where ? where.status : LOC.MANUAL;
    b.backDist = where ? where.distance : '';
  }
  sh.onBreakSince = '';
  sh.status = STATUS.OPEN;
}

/**
 * Breaks are stored as JSON in the Breaks column:
 * [{start: ms, end: ms|'', outLoc, outDist, backLoc, backDist, plan: minutes}]
 */
function parseBreaks_(v) {
  if (!v) return [];
  try { const a = JSON.parse(String(v)); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}
function lastOpenBreak_(sh) {
  const list = sh.breaks || [];
  const b = list[list.length - 1];
  return b && !b.end ? b : null;
}

/** All location problems on a shift: clock-in, each break out / back, clock-out. */
function locationReasons_(sh) {
  const r = [];
  if (sh.inLocation && sh.inLocation !== LOC.ON && sh.inLocation !== LOC.MANUAL) r.push('Clock-in: ' + locText_(sh.inLocation, sh.inDistance));
  (sh.breaks || []).forEach(function (b) {
    const at = hm_(new Date(b.start));
    if (b.outLoc && b.outLoc !== LOC.ON && b.outLoc !== LOC.MANUAL) r.push('Break out ' + at + ': ' + locText_(b.outLoc, b.outDist));
    if (b.end && b.backLoc && b.backLoc !== LOC.ON && b.backLoc !== LOC.MANUAL) r.push('Back from break ' + hm_(new Date(b.end)) + ': ' + locText_(b.backLoc, b.backDist));
  });
  if (sh.outLocation && sh.outLocation !== LOC.ON && sh.outLocation !== LOC.MANUAL) r.push('Clock-out: ' + locText_(sh.outLocation, sh.outDistance));
  return r;
}

/** e.g. ['Long break +12 min'] when a break ran over the length the staff member chose. */
function breakFlags_(sh, grace) {
  const f = [];
  (sh.breaks || []).forEach(function (b) {
    if (!b.end || !b.plan || b.backLoc === LOC.MANUAL) return; // breaks closed by the manager are not judged
    const over = Math.round((b.end - b.start) / 60000) - b.plan;
    if (over > grace) f.push('Long break +' + fmtMin_(over));
  });
  return f;
}

function breaksView_(sh) {
  return (sh.breaks || []).map(function (b) {
    return {
      start: hm_(new Date(b.start)), end: b.end ? hm_(new Date(b.end)) : '',
      mins: b.end ? Math.round((b.end - b.start) / 60000) : null, plan: b.plan || null,
      outLoc: b.outLoc || '', outDist: b.outDist === '' || b.outDist == null ? '' : num_(b.outDist),
      backLoc: b.backLoc || '', backDist: b.backDist === '' || b.backDist == null ? '' : num_(b.backDist),
    };
  });
}

function recompute_(sh) {
  if (sh.clockIn instanceof Date && sh.clockOut instanceof Date) {
    const mins = Math.max(0, (sh.clockOut - sh.clockIn) / 60000 - num_(sh.breakMin));
    sh.hours = round2_(mins / 60);
    sh.pay = round2_(sh.hours * num_(sh.rate));
  } else {
    sh.hours = '';
    sh.pay = '';
  }
}

/** Apply manager-entered date / times to a shift. */
function applyTimes_(sh, data) {
  const date = /^\d{4}-\d{2}-\d{2}$/.test(data.date || '') ? data.date : sh.date;
  if (!date) throw new Error('Enter a date.');
  const hmRe = /^([01]?\d|2[0-3]):[0-5]\d$/;
  const inT = data.clockIn || (sh.clockIn instanceof Date ? hm_(sh.clockIn) : '');
  if (!hmRe.test(inT)) throw new Error('Enter a clock-in time like 09:30.');
  const inD = parseLocal_(date, inT);
  let outD = '';
  if (data.clockOut) {
    if (!hmRe.test(data.clockOut)) throw new Error('Enter a clock-out time like 17:00.');
    outD = parseLocal_(date, data.clockOut);
    if (outD <= inD) outD = parseLocal_(addDays_(date, 1), data.clockOut); // overnight
    if ((outD - inD) / 3600000 > 24) throw new Error('Shift cannot be longer than 24 hours.');
  }
  const br = Number(data.breakMin === undefined || data.breakMin === '' ? num_(sh.breakMin) : data.breakMin);
  if (!(br >= 0 && br <= 600)) throw new Error('Break minutes must be between 0 and 600.');
  sh.date = date;
  sh.weekStart = weekStartOf_(date);
  sh.clockIn = inD;
  sh.clockOut = outD;
  sh.breakMin = Math.round(br);
}

/**
 * Look up the restaurant address with Google Maps and save its GPS position.
 * Only fills the position if it is empty, unless force is true.
 */
function geocodeAddress_(force) {
  const s = settings_();
  if (!force && !isNaN(parseFloat(s[SETTING.LAT]))) return null;
  const address = (s[SETTING.ADDRESS] || DEFAULT_ADDRESS).replace(/\(.*?\)/g, '').trim();
  const res = Maps.newGeocoder().setRegion('au').geocode(address);
  if (!res || res.status !== 'OK' || !res.results.length) throw new Error('Address not found: ' + address);
  const g = res.results[0].geometry.location;
  saveSettings_({ [SETTING.LAT]: Number(g.lat).toFixed(6), [SETTING.LNG]: Number(g.lng).toFixed(6) });
  return { lat: g.lat, lng: g.lng, formatted: res.results[0].formatted_address };
}

/** Manager: re-find the restaurant position from the address. */
function mgrGeocode(token, address) {
  auth_(token, true);
  if (address) saveSettings_({ [SETTING.ADDRESS]: String(address).slice(0, 200) });
  const r = geocodeAddress_(true);
  const out = mgrGetSettings(token);
  out.message = 'Location found: ' + r.formatted + '. For best accuracy, also tap "Use my current location" while standing inside the restaurant.';
  return out;
}

function evalLocation_(loc, s) {
  if (!loc || !isFinite(loc.lat) || !isFinite(loc.lng)) return { status: LOC.NONE, distance: '' };
  const lat = parseFloat(s[SETTING.LAT]), lng = parseFloat(s[SETTING.LNG]);
  if (isNaN(lat) || isNaN(lng)) return { status: LOC.UNSET, distance: '' };
  const radius = parseFloat(s[SETTING.RADIUS]) || 150;
  const d = Math.round(distanceM_(lat, lng, Number(loc.lat), Number(loc.lng)));
  const slack = Math.min(Math.max(Number(loc.acc) || 0, 0), 50); // allow for GPS accuracy, up to 50 m
  return { status: d <= radius + slack ? LOC.ON : LOC.OFF, distance: d };
}

function fmtDist_(m) {
  m = Number(m);
  if (!isFinite(m) || m < 0) return '';
  return m < 1000 ? Math.round(m) + ' m' : (m / 1000).toFixed(m < 10000 ? 1 : 0) + ' km';
}
/** e.g. "Off site (2.4 km away)" */
function locText_(status, distance) {
  return status === LOC.OFF && distance !== '' && distance != null ? status + ' (' + fmtDist_(distance) + ' away)' : status;
}

function distanceM_(lat1, lng1, lat2, lng2) {
  const R = 6371000, rad = Math.PI / 180;
  const dLat = (lat2 - lat1) * rad, dLng = (lng2 - lng1) * rad;
  const a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(lat1 * rad) * Math.cos(lat2 * rad) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return 2 * R * Math.asin(Math.sqrt(a));
}

function fortnightInfo_(weekStart, s) {
  const anchor = /^\d{4}-\d{2}-\d{2}$/.test(s[SETTING.FORTNIGHT] || '') ? weekStartOf_(s[SETTING.FORTNIGHT]) : weekStart;
  const weeks = Math.round(daysBetween_(anchor, weekStart) / 7);
  const isSecondWeek = ((weeks % 2) + 2) % 2 === 1;
  const start = isSecondWeek ? addDays_(weekStart, -7) : weekStart;
  return { start: start, end: addDays_(start, 13), isSecondWeek: isSecondWeek };
}

// ---------------------------------------------------------------------------
// Small helpers
// ---------------------------------------------------------------------------

function tz_() { return Session.getScriptTimeZone() || 'Australia/Sydney'; }
function fmt_(d, f) { return d instanceof Date ? Utilities.formatDate(d, tz_(), f) : ''; }
function ymd_(d) { return fmt_(d, 'yyyy-MM-dd'); }
function hm_(d) { return fmt_(d, 'HH:mm'); }
function fmtDT_(d) { return fmt_(d, 'yyyy-MM-dd HH:mm'); }
function parseLocal_(ymd, hm) { return Utilities.parseDate(ymd + ' ' + hm, tz_(), 'yyyy-MM-dd HH:mm'); }

function ymdParts_(ymd) { const p = String(ymd).split('-').map(Number); return Date.UTC(p[0], p[1] - 1, p[2]); }
function addDays_(ymd, n) { return new Date(ymdParts_(ymd) + n * 86400000).toISOString().slice(0, 10); }
function daysBetween_(a, b) { return Math.round((ymdParts_(b) - ymdParts_(a)) / 86400000); }
function weekStartOf_(ymd) {
  const dow = new Date(ymdParts_(ymd)).getUTCDay(); // 0 = Sunday
  return addDays_(ymd, -((dow + 6) % 7));
}

const MONTHS_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const DAYS_ = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
function niceDate_(ymd) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ymd)) return String(ymd);
  const d = new Date(ymdParts_(ymd));
  return DAYS_[d.getUTCDay()] + ' ' + d.getUTCDate() + ' ' + MONTHS_[d.getUTCMonth()];
}
function shortDate_(ymd) { const d = new Date(ymdParts_(ymd)); return d.getUTCDate() + ' ' + MONTHS_[d.getUTCMonth()]; }
function weekLabel_(ws) { return 'Mon ' + shortDate_(ws) + ' – Sun ' + shortDate_(addDays_(ws, 6)) + ' ' + addDays_(ws, 6).slice(0, 4); }
function fortnightLabel_(fn) { return shortDate_(fn.start) + ' – ' + shortDate_(fn.end); }

function shiftView_(x) {
  return {
    id: x.id, staffId: x.staffId, name: x.name, date: x.date, day: niceDate_(x.date),
    clockIn: hm_(x.clockIn), clockOut: hm_(x.clockOut),
    nextDay: x.clockIn instanceof Date && x.clockOut instanceof Date && ymd_(x.clockOut) !== ymd_(x.clockIn),
    breakMin: num_(x.breakMin), hours: x.hours === '' ? '' : num_(x.hours), pay: x.pay === '' ? '' : num_(x.pay),
    rate: num_(x.rate), status: x.status, approval: x.approval, reason: x.reason,
    inLocation: x.inLocation, inDistance: x.inDistance === '' ? '' : num_(x.inDistance),
    outLocation: x.outLocation, outDistance: x.outDistance === '' ? '' : num_(x.outDistance),
    staffNote: x.staffNote, managerNote: x.managerNote,
    breaks: breaksView_(x),
    blocking: isBlocking_(x),
    sortKey: x.clockIn instanceof Date ? x.clockIn.getTime() : 0,
  };
}

/** Shift view for the staff screen: no pay or hourly rate. */
function staffShiftView_(x) {
  const v = shiftView_(x);
  delete v.pay;
  delete v.rate;
  return v;
}

function link_(token) {
  const url = APP_URL || ScriptApp.getService().getUrl();
  return url ? url + '?t=' + token : '';
}
function newToken_() { return Utilities.getUuid().replace(/-/g, '').toLowerCase(); }
function newId_(prefix) { return prefix + '-' + Utilities.getUuid().slice(0, 8).toUpperCase(); }
function num_(v) { const n = parseFloat(v); return isNaN(n) ? 0 : n; }
function round2_(n) { return Math.round((Number(n) + Number.EPSILON) * 100) / 100; }
function money_(n, cur) { return (cur === 'AUD' || !cur ? '$' : cur + ' ') + round2_(n).toFixed(2); }
function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
