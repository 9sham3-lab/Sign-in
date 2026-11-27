/**
 * Staff & Visitor Sign-In — Google Apps Script backend.
 *
 * Lives inside a Google Sheet (Extensions > Apps Script). The sheet holds:
 *   Staff        – who can sign in, their PIN and shift times (HR edits this)
 *   Staff Log    – one row per sign-in, with sign-out, lateness and hours
 *   Visitor Log  – one row per visitor
 *   Settings     – company name, grace period, admin PIN, etc.
 *
 * Run `setup` once (or use the "Sign-In" menu) to create these tabs.
 */

const SHEET = {
  STAFF: 'Staff',
  LOG: 'Staff Log',
  VISITORS: 'Visitor Log',
  SETTINGS: 'Settings',
};

const STAFF_HEADERS = ['Staff ID', 'Name', 'Department', 'PIN', 'Shift Start', 'Shift End', 'Work Days', 'Active'];
const LOG_HEADERS = ['Date', 'Staff ID', 'Name', 'Department', 'Sign In', 'Sign Out', 'Shift Start', 'Shift End',
  'Status', 'Minutes Late', 'Minutes Left Early', 'Hours Worked', 'Notes'];
const VISITOR_HEADERS = ['Date', 'Badge', 'Visitor Name', 'Company', 'Visiting', 'Reason', 'Phone', 'Car Reg',
  'Sign In', 'Sign Out'];

const SETTINGS_DEFAULTS = [
  ['Company Name', 'Our Company', 'Shown at the top of the sign-in screen.'],
  ['Require Staff PIN', 'Yes', 'Yes = staff enter their PIN after tapping their name. No = tapping the name is enough.'],
  ['Grace Minutes', '5', 'Minutes after shift start before a sign-in counts as Late. Also used for leaving early.'],
  ['Default Shift Start', '09:00', 'Used when a staff member has no Shift Start of their own (24-hour, HH:MM).'],
  ['Default Shift End', '17:00', 'Used when a staff member has no Shift End of their own (24-hour, HH:MM).'],
  ['Default Work Days', 'Mon-Fri', 'Used when a staff member has no Work Days. e.g. Mon-Fri, Mon,Wed,Fri, Every day'],
  ['Admin PIN', '0000', 'Needed to open the "On site now" list. CHANGE THIS.'],
];

const LOG = indexOf_(LOG_HEADERS);
const VIS = indexOf_(VISITOR_HEADERS);

/** Only the most recent rows are scanned; plenty for "who is signed in right now". */
const SCAN_ROWS = 3000;
/** A sign-in with no sign-out older than this is treated as a missed sign-out, not "on site". */
const OPEN_HOURS = 18;
const MAX_PIN_TRIES = 5;
const PIN_LOCK_SECONDS = 300;

// ---------------------------------------------------------------------------
// Spreadsheet setup & web app entry point
// ---------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Sign-In')
    .addItem('Set up / repair sheets', 'setup')
    .addToUi();
}

/** Creates any missing tabs, headers and formats. Safe to run again at any time. */
function setup() {
  const ss = SpreadsheetApp.getActive();

  const staff = ensureSheet_(ss, SHEET.STAFF, STAFF_HEADERS);
  // Keep IDs, PINs (e.g. "0123") and shift times as plain text so Sheets doesn't reformat them.
  [1, 4, 5, 6].forEach(function (col) {
    staff.getRange(2, col, staff.getMaxRows() - 1, 1).setNumberFormat('@');
  });
  if (staff.getLastRow() < 2) {
    staff.getRange(2, 1, 1, STAFF_HEADERS.length).setValues([
      ['S001', 'Sample Person', 'Reception', '1234', '09:00', '17:00', 'Mon-Fri', 'Yes'],
    ]);
  }

  ensureSheet_(ss, SHEET.LOG, LOG_HEADERS);
  ensureSheet_(ss, SHEET.VISITORS, VISITOR_HEADERS);

  const settings = ensureSheet_(ss, SHEET.SETTINGS, ['Setting', 'Value', 'Notes']);
  settings.getRange(2, 2, settings.getMaxRows() - 1, 1).setNumberFormat('@');
  const existing = settings.getLastRow() > 1
    ? settings.getRange(2, 1, settings.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim(); })
    : [];
  const missing = SETTINGS_DEFAULTS.filter(function (row) { return existing.indexOf(row[0]) === -1; });
  if (missing.length) {
    settings.getRange(settings.getLastRow() + 1, 1, missing.length, 3).setValues(missing);
  }
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Sign In')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

// ---------------------------------------------------------------------------
// Functions called from the sign-in screen (google.script.run)
// ---------------------------------------------------------------------------

/** Everything the screen needs to draw itself. Never includes PINs. */
function getInitData() {
  const s = settings_();
  const inIds = {};
  openRows_(sheet_(SHEET.LOG), LOG_HEADERS.length, LOG['Sign In'], LOG['Sign Out']).forEach(function (o) {
    inIds[String(o.row[LOG['Staff ID']]).trim()] = true;
  });
  const staff = staffList_()
    .map(function (p) { return { id: p.id, name: p.name, dept: p.dept, in: !!inIds[p.id] }; })
    .sort(function (a, b) { return a.name.localeCompare(b.name); });
  return { company: s.company, requirePin: s.requirePin, staff: staff };
}

/** Signs a staff member in, or out if they are currently signed in. */
function staffSignInOut(staffId, pin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = settings_();
    const id = String(staffId || '').trim();
    const person = staffList_().filter(function (p) { return p.id === id; })[0];
    if (!person) throw new Error('We could not find you on the staff list. Please see reception.');
    if (s.requirePin) checkPin_('staff_' + person.id, person.pin, pin, 'No PIN has been set for you yet. Please see HR.');

    const sh = sheet_(SHEET.LOG);
    const now = new Date();
    const today = dayKey_(now);
    const recent = recentRows_(sh, LOG_HEADERS.length);
    let openIndex = -1;
    let signedInToday = false;

    recent.rows.forEach(function (r, i) {
      if (String(r[LOG['Staff ID']]).trim() !== person.id) return;
      const signIn = r[LOG['Sign In']];
      if (!(signIn instanceof Date)) return;
      if (dayKey_(signIn) === today) signedInToday = true;
      if (!isBlank_(r[LOG['Sign Out']])) return;
      if (now - signIn <= OPEN_HOURS * 3600 * 1000) {
        openIndex = i;
      } else if (isBlank_(r[LOG['Notes']])) {
        sh.getRange(recent.start + i, LOG['Notes'] + 1).setValue('Missed sign-out');
      }
    });

    if (openIndex >= 0) {
      const openSince = recent.rows[openIndex][LOG['Sign In']];
      if (now - openSince < 60 * 1000) {
        // A double tap: don't sign straight back out again.
        return { action: 'in', name: person.name, time: fmt_(openSince, 'HH:mm'), already: true };
      }
      return signOut_(sh, recent.start + openIndex, recent.rows[openIndex], person, now, s);
    }
    return signIn_(sh, person, now, s, signedInToday);
  } finally {
    lock.releaseLock();
  }
}

function signIn_(sh, person, now, s, signedInToday) {
  const sched = scheduleFor_(person, now, s);
  let status;
  let late = '';
  if (signedInToday) {
    status = 'Returned';
  } else if (!sched) {
    status = 'Unscheduled';
  } else {
    const diff = clockDiff_(minuteOfDay_(now), parseTime_(sched.start));
    if (diff > s.grace) {
      status = 'Late';
      late = diff;
    } else {
      status = 'On time';
    }
  }

  const row = [];
  row[LOG['Date']] = midnight_(now);
  row[LOG['Staff ID']] = person.id;
  row[LOG['Name']] = person.name;
  row[LOG['Department']] = person.dept;
  row[LOG['Sign In']] = now;
  row[LOG['Sign Out']] = '';
  row[LOG['Shift Start']] = sched ? sched.start : '';
  row[LOG['Shift End']] = sched ? sched.end : '';
  row[LOG['Status']] = status;
  row[LOG['Minutes Late']] = late;
  row[LOG['Minutes Left Early']] = '';
  row[LOG['Hours Worked']] = '';
  row[LOG['Notes']] = '';

  const formats = LOG_HEADERS.map(function () { return '@'; });
  formats[LOG['Date']] = 'yyyy-mm-dd';
  formats[LOG['Sign In']] = 'HH:mm';
  formats[LOG['Sign Out']] = 'HH:mm';
  formats[LOG['Minutes Late']] = '0';
  formats[LOG['Minutes Left Early']] = '0';
  formats[LOG['Hours Worked']] = '0.00';
  writeRow_(sh, row, formats);

  return { action: 'in', name: person.name, time: fmt_(now, 'HH:mm'), status: status };
}

function signOut_(sh, rowNum, r, person, now, s) {
  const signIn = r[LOG['Sign In']];
  const hours = Math.round((now - signIn) / 36000) / 100;
  let early = '';
  const endMin = parseTime_(r[LOG['Shift End']]);
  if (endMin !== null && r[LOG['Status']] !== 'Returned') {
    const diff = clockDiff_(endMin, minuteOfDay_(now));
    if (diff > s.grace) early = diff;
  }
  sh.getRange(rowNum, LOG['Sign Out'] + 1).setValue(now);
  sh.getRange(rowNum, LOG['Minutes Left Early'] + 1, 1, 2).setValues([[early, hours]]);
  return { action: 'out', name: person.name, time: fmt_(now, 'HH:mm'), hours: hours };
}

function visitorSignIn(form) {
  form = form || {};
  const field = function (k) { return String(form[k] || '').replace(/\s+/g, ' ').trim().slice(0, 200); };
  const v = {
    name: field('name'), company: field('company'), visiting: field('visiting'),
    reason: field('reason'), phone: field('phone'), car: field('car'),
  };
  if (!v.name) throw new Error('Please enter your name.');
  if (!v.visiting) throw new Error('Please tell us who you are visiting.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET.VISITORS);
    const now = new Date();
    const badge = nextBadge_();
    const row = [];
    row[VIS['Date']] = midnight_(now);
    row[VIS['Badge']] = badge;
    row[VIS['Visitor Name']] = safeText_(v.name);
    row[VIS['Company']] = safeText_(v.company);
    row[VIS['Visiting']] = safeText_(v.visiting);
    row[VIS['Reason']] = safeText_(v.reason);
    row[VIS['Phone']] = safeText_(v.phone);
    row[VIS['Car Reg']] = safeText_(v.car);
    row[VIS['Sign In']] = now;
    row[VIS['Sign Out']] = '';
    const formats = VISITOR_HEADERS.map(function () { return '@'; });
    formats[VIS['Date']] = 'yyyy-mm-dd';
    formats[VIS['Sign In']] = 'HH:mm';
    formats[VIS['Sign Out']] = 'HH:mm';
    writeRow_(sh, row, formats);
    return { badge: badge, name: v.name, time: fmt_(now, 'HH:mm') };
  } finally {
    lock.releaseLock();
  }
}

/** Visitors currently signed in, for the visitor sign-out list. */
function getVisitorsOnSite() {
  return openRows_(sheet_(SHEET.VISITORS), VISITOR_HEADERS.length, VIS['Sign In'], VIS['Sign Out'])
    .map(function (o) {
      return {
        badge: String(o.row[VIS['Badge']]),
        name: String(o.row[VIS['Visitor Name']]),
        company: String(o.row[VIS['Company']]),
        since: fmt_(o.row[VIS['Sign In']], 'HH:mm'),
      };
    });
}

function visitorSignOut(badge) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET.VISITORS);
    const open = openRows_(sh, VISITOR_HEADERS.length, VIS['Sign In'], VIS['Sign Out'])
      .filter(function (o) { return String(o.row[VIS['Badge']]) === String(badge); })[0];
    if (!open) throw new Error('That visitor is already signed out.');
    const now = new Date();
    sh.getRange(open.rowNum, VIS['Sign Out'] + 1).setValue(now);
    return { name: String(open.row[VIS['Visitor Name']]), time: fmt_(now, 'HH:mm') };
  } finally {
    lock.releaseLock();
  }
}

/** Everyone currently on site (staff and visitors). Protected by the Admin PIN. */
function getOnSite(adminPin) {
  const s = settings_();
  checkPin_('admin', s.adminPin, adminPin, 'No Admin PIN is set in the Settings tab.');
  const staffById = {};
  staffList_().forEach(function (p) { staffById[p.id] = p; });

  const staff = openRows_(sheet_(SHEET.LOG), LOG_HEADERS.length, LOG['Sign In'], LOG['Sign Out'])
    .map(function (o) {
      const r = o.row;
      return {
        name: String(r[LOG['Name']]),
        dept: String(r[LOG['Department']]),
        since: fmt_(r[LOG['Sign In']], 'HH:mm'),
        status: String(r[LOG['Status']]),
      };
    })
    .sort(function (a, b) { return a.name.localeCompare(b.name); });

  const visitors = openRows_(sheet_(SHEET.VISITORS), VISITOR_HEADERS.length, VIS['Sign In'], VIS['Sign Out'])
    .map(function (o) {
      const r = o.row;
      return {
        badge: String(r[VIS['Badge']]),
        name: String(r[VIS['Visitor Name']]),
        company: String(r[VIS['Company']]),
        visiting: String(r[VIS['Visiting']]),
        phone: String(r[VIS['Phone']]),
        since: fmt_(r[VIS['Sign In']], 'HH:mm'),
      };
    });

  return { generated: fmt_(new Date(), 'EEE d MMM yyyy, HH:mm'), staff: staff, visitors: visitors };
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function indexOf_(headers) {
  const m = {};
  headers.forEach(function (h, i) { m[h] = i; });
  return m;
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('The "' + name + '" tab is missing. Open the sheet and choose Sign-In > Set up / repair sheets.');
  return sh;
}

function settings_() {
  const sh = sheet_(SHEET.SETTINGS);
  const m = {};
  SETTINGS_DEFAULTS.forEach(function (r) { m[r[0]] = r[1]; });
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      const key = String(r[0]).trim();
      if (key) m[key] = r[1];
    });
  }
  const grace = Number(m['Grace Minutes']);
  return {
    company: String(m['Company Name'] || ''),
    requirePin: !/^(no|n|false|0)$/i.test(String(m['Require Staff PIN']).trim()),
    grace: isFinite(grace) && grace >= 0 ? grace : 0,
    defStart: m['Default Shift Start'],
    defEnd: m['Default Shift End'],
    defDays: m['Default Work Days'],
    adminPin: String(m['Admin PIN'] === undefined ? '' : m['Admin PIN']).trim(),
  };
}

function staffList_() {
  const sh = sheet_(SHEET.STAFF);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, STAFF_HEADERS.length).getValues()
    .map(function (r) {
      return {
        id: String(r[0]).trim(),
        name: String(r[1]).trim(),
        dept: String(r[2]).trim(),
        pin: String(r[3]).trim(),
        start: r[4],
        end: r[5],
        days: r[6],
        active: !/^(no|n|false|0)$/i.test(String(r[7]).trim()),
      };
    })
    .filter(function (p) { return p.id && p.name && p.active; });
}

function checkPin_(key, expected, given, missingMessage) {
  if (!expected) throw new Error(missingMessage);
  const cache = CacheService.getScriptCache();
  const cacheKey = 'pinfail_' + key;
  const fails = Number(cache.get(cacheKey) || 0);
  if (fails >= MAX_PIN_TRIES) throw new Error('Too many wrong PINs. Please wait 5 minutes or see reception.');
  if (String(given || '').trim() !== String(expected)) {
    cache.put(cacheKey, String(fails + 1), PIN_LOCK_SECONDS);
    throw new Error('Incorrect PIN. Please try again.');
  }
  cache.remove(cacheKey);
}

/** The shift that applies to this person today, or null if today is not one of their work days. */
function scheduleFor_(person, now, s) {
  const days = parseDays_(isBlank_(person.days) ? s.defDays : person.days);
  const dow = Number(fmt_(now, 'u')); // 1 = Monday ... 7 = Sunday
  if (!days[dow]) return null;
  const start = parseTime_(isBlank_(person.start) ? s.defStart : person.start);
  const end = parseTime_(isBlank_(person.end) ? s.defEnd : person.end);
  if (start === null) return null;
  return { start: hhmm_(start), end: end === null ? '' : hhmm_(end) };
}

const DAY_NAMES = ['mon', 'tue', 'wed', 'thu', 'fri', 'sat', 'sun'];

/** "Mon-Fri", "Mon,Wed,Fri", "Sat-Sun", "Every day" -> {1:true, ... } (1 = Monday). */
function parseDays_(text) {
  const s = String(text || '').toLowerCase().trim();
  const out = {};
  if (!s || /every|all|daily/.test(s)) {
    for (let d = 1; d <= 7; d++) out[d] = true;
    return out;
  }
  const dayNum = function (word) { return DAY_NAMES.indexOf(word.slice(0, 3)) + 1; };
  s.replace(/\s*(-|to)\s*/g, '-').split(/[\s,;/&]+/).forEach(function (part) {
    if (!part) return;
    const ends = part.split('-');
    const a = dayNum(ends[0]);
    const b = ends.length > 1 ? dayNum(ends[1]) : a;
    if (!a || !b) return;
    for (let d = a, guard = 0; guard < 7; guard++) {
      out[d] = true;
      if (d === b) break;
      d = d === 7 ? 1 : d + 1;
    }
  });
  return out;
}

/** "09:00", "9:00", "9", "9am", "5.30pm" or a time cell -> minutes after midnight, or null. */
function parseTime_(v) {
  if (v instanceof Date) v = fmt_(v, 'HH:mm');
  const m = String(v === null || v === undefined ? '' : v).trim().toLowerCase()
    .match(/^(\d{1,2})(?:[:.](\d{2}))?\s*(am|pm)?$/);
  if (!m) return null;
  let h = Number(m[1]);
  const min = Number(m[2] || 0);
  if (m[3] === 'pm' && h < 12) h += 12;
  if (m[3] === 'am' && h === 12) h = 0;
  if (h > 23 || min > 59) return null;
  return h * 60 + min;
}

function hhmm_(minutes) {
  const h = Math.floor(minutes / 60);
  const m = minutes % 60;
  return (h < 10 ? '0' : '') + h + ':' + (m < 10 ? '0' : '') + m;
}

/** a - b in minutes on a 24-hour clock, wrapped into -720..719 so night shifts work. */
function clockDiff_(a, b) {
  return ((((a - b) % 1440) + 1440 + 720) % 1440) - 720;
}

function tz_() {
  return SpreadsheetApp.getActive().getSpreadsheetTimeZone();
}

function fmt_(d, pattern) {
  return Utilities.formatDate(d, tz_(), pattern);
}

function dayKey_(d) {
  return fmt_(d, 'yyyy-MM-dd');
}

function minuteOfDay_(d) {
  return Number(fmt_(d, 'H')) * 60 + Number(fmt_(d, 'm'));
}

/** Start of the day (in the spreadsheet's time zone) containing d. */
function midnight_(d) {
  const secs = minuteOfDay_(d) * 60 + Number(fmt_(d, 's'));
  return new Date(d.getTime() - secs * 1000 - d.getMilliseconds());
}

function isBlank_(v) {
  return v === '' || v === null || v === undefined;
}

/** Stops typed text such as "=HYPERLINK(...)" being treated as a formula. */
function safeText_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function nextBadge_() {
  const props = PropertiesService.getScriptProperties();
  const n = Number(props.getProperty('visitorBadge') || 0) + 1;
  props.setProperty('visitorBadge', String(n));
  return 'V' + ('000' + n).slice(-4);
}

function writeRow_(sh, row, formats) {
  const range = sh.getRange(sh.getLastRow() + 1, 1, 1, row.length);
  range.setNumberFormats([formats]);
  range.setValues([row]);
}

function recentRows_(sh, width) {
  const last = sh.getLastRow();
  if (last < 2) return { start: 2, rows: [] };
  const start = Math.max(2, last - SCAN_ROWS + 1);
  return { start: start, rows: sh.getRange(start, 1, last - start + 1, width).getValues() };
}

/** Rows signed in within OPEN_HOURS with no sign-out yet. */
function openRows_(sh, width, inCol, outCol) {
  const now = new Date();
  const recent = recentRows_(sh, width);
  const out = [];
  recent.rows.forEach(function (r, i) {
    const signIn = r[inCol];
    if (signIn instanceof Date && isBlank_(r[outCol]) && now - signIn <= OPEN_HOURS * 3600 * 1000) {
      out.push({ rowNum: recent.start + i, row: r });
    }
  });
  return out;
}
