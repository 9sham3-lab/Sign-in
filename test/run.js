// Run with: node test/run.js
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');
const makeGas = require('./gas-mock');

const code = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8');

function load(timeZone) {
  const gas = makeGas({ timeZone: timeZone });
  const clock = { now: Date.parse('2026-11-26T08:00:00Z') };
  const RealDate = Date;
  class FakeDate extends RealDate {
    constructor(...a) { if (a.length) super(...a); else super(clock.now); }
    static now() { return clock.now; }
  }
  const ctx = Object.assign({ Date: FakeDate, console: console }, gas);
  vm.createContext(ctx);
  vm.runInContext(code, ctx);
  ctx.setTime = function (iso) { clock.now = RealDate.parse(iso); };
  ctx.gas = gas;
  return ctx;
}

const tests = [];
function test(name, fn) { tests.push({ name: name, fn: fn }); }

function freshApp() {
  const g = load('Europe/London');
  g.setup();
  const staff = g.gas.sheets['Staff'];
  staff.getRange(3, 1, 3, 8).setValues([
    ['S002', 'Alex Day', 'Accounts', '0420', '09:00', '17:00', 'Mon-Fri', 'Yes'],
    ['S003', 'Nia Knight', 'Security', '7777', '22:00', '06:00', 'Every day', ''],
    ['S004', 'Old Leaver', 'Sales', '1111', '', '', '', 'No'],
  ]);
  return g;
}

function logRows(g) {
  const sh = g.gas.sheets['Staff Log'];
  const hdr = sh.data[0];
  return sh.data.slice(1).map(function (r) {
    const o = {};
    hdr.forEach(function (h, i) { o[h] = r[i]; });
    return o;
  });
}

test('setup creates all tabs and is safe to rerun', function () {
  const g = load('Europe/London');
  g.setup();
  g.setup();
  ['Staff', 'Staff Log', 'Visitor Log', 'Settings'].forEach(function (n) { assert.ok(g.gas.sheets[n], n); });
  assert.strictEqual(g.gas.sheets['Staff'].getLastRow(), 2);
  assert.strictEqual(g.gas.sheets['Settings'].getLastRow(), 8);
});

test('init data lists active staff only, sorted, with no PINs', function () {
  const g = freshApp();
  const d = g.getInitData();
  assert.deepStrictEqual(d.staff.map(function (p) { return p.id; }), ['S002', 'S003', 'S001']);
  assert.ok(!JSON.stringify(d).includes('0420'));
  assert.strictEqual(d.requirePin, true);
  assert.strictEqual(d.company, 'Our Company');
});

test('on-time sign in, late sign in, double tap, sign out with left early', function () {
  const g = freshApp();
  g.setTime('2026-11-26T08:58:00Z'); // Thursday, London = UTC in November
  let r = g.staffSignInOut('S002', '0420');
  assert.strictEqual(r.action, 'in');
  assert.strictEqual(r.time, '08:58');

  g.setTime('2026-11-26T09:12:00Z');
  r = g.staffSignInOut('S001', '1234');
  assert.strictEqual(r.status, 'Late');
  g.setTime('2026-11-26T09:12:30Z');
  r = g.staffSignInOut('S001', '1234');
  assert.strictEqual(r.already, true, 'double tap should not sign out');

  let rows = logRows(g);
  assert.strictEqual(rows.length, 2);
  assert.strictEqual(rows[0].Status, 'On time');
  assert.strictEqual(rows[0]['Shift Start'], '09:00');
  assert.strictEqual(rows[1].Status, 'Late');
  assert.strictEqual(rows[1]['Minutes Late'], 12);

  assert.deepStrictEqual(g.getInitData().staff.filter(function (p) { return p.in; }).map(function (p) { return p.id; }).sort(), ['S001', 'S002']);

  g.setTime('2026-11-26T16:30:00Z');
  r = g.staffSignInOut('S002', '0420');
  assert.strictEqual(r.action, 'out');
  assert.strictEqual(r.hours, 7.53);
  rows = logRows(g);
  assert.strictEqual(rows[0]['Minutes Left Early'], 30);
  assert.strictEqual(rows[0]['Hours Worked'], 7.53);

  g.setTime('2026-11-26T16:45:00Z');
  r = g.staffSignInOut('S002', '0420');
  assert.strictEqual(r.status, 'Returned');
});

test('within grace period counts as on time; leaving on time is not flagged', function () {
  const g = freshApp();
  g.setTime('2026-11-26T09:05:00Z');
  g.staffSignInOut('S002', '0420');
  g.setTime('2026-11-26T16:57:00Z');
  g.staffSignInOut('S002', '0420');
  const row = logRows(g)[0];
  assert.strictEqual(row.Status, 'On time');
  assert.strictEqual(row['Minutes Left Early'], '');
});

test('wrong PIN is refused and locks after 5 tries', function () {
  const g = freshApp();
  for (let i = 0; i < 5; i++) assert.throws(function () { g.staffSignInOut('S002', '9999'); }, /Incorrect PIN/);
  assert.throws(function () { g.staffSignInOut('S002', '0420'); }, /Too many/);
  assert.strictEqual(logRows(g).length, 0);
});

test('inactive and unknown staff are refused', function () {
  const g = freshApp();
  assert.throws(function () { g.staffSignInOut('S004', '1111'); }, /could not find/);
  assert.throws(function () { g.staffSignInOut('NOPE', '1'); }, /could not find/);
});

test('PIN can be switched off in Settings', function () {
  const g = freshApp();
  const st = g.gas.sheets['Settings'];
  const row = st.data.findIndex(function (r) { return r[0] === 'Require Staff PIN'; });
  st.data[row][1] = 'No';
  assert.strictEqual(g.getInitData().requirePin, false);
  assert.strictEqual(g.staffSignInOut('S002').action, 'in');
});

test('night shift arriving after midnight is late; day off is Unscheduled', function () {
  const g = freshApp();
  g.setTime('2026-11-27T00:10:00Z'); // 22:00 shift, arrived 00:10
  let r = g.staffSignInOut('S003', '7777');
  assert.strictEqual(r.status, 'Late');
  assert.strictEqual(logRows(g)[0]['Minutes Late'], 130);
  g.setTime('2026-11-27T06:00:00Z');
  r = g.staffSignInOut('S003', '7777');
  assert.strictEqual(r.action, 'out');
  assert.strictEqual(logRows(g)[0]['Minutes Left Early'], '');

  g.setTime('2026-11-28T10:00:00Z'); // Saturday
  r = g.staffSignInOut('S002', '0420');
  assert.strictEqual(r.status, 'Unscheduled');
});

test('forgotten sign-out is flagged and the next day starts fresh', function () {
  const g = freshApp();
  g.setTime('2026-11-26T08:50:00Z');
  g.staffSignInOut('S002', '0420');
  g.setTime('2026-11-27T08:55:00Z');
  const r = g.staffSignInOut('S002', '0420');
  assert.strictEqual(r.action, 'in');
  const rows = logRows(g);
  assert.strictEqual(rows[0].Notes, 'Missed sign-out');
  assert.strictEqual(rows[1].Status, 'On time');
  g.setTime('2026-11-27T09:00:00Z');
  assert.strictEqual(g.getOnSite('0000').staff.length, 1);
});

test('visitor sign in, sign out, formula text neutralised', function () {
  const g = freshApp();
  g.setTime('2026-11-26T10:00:00Z');
  assert.throws(function () { g.visitorSignIn({ name: ' ', visiting: 'Alex' }); }, /name/);
  assert.throws(function () { g.visitorSignIn({ name: 'Jo' }); }, /visiting/);
  const a = g.visitorSignIn({ name: 'Jo Bloggs', company: '=HYPERLINK("x")', visiting: 'Alex Day', phone: '+44 7700 900000' });
  const b = g.visitorSignIn({ name: 'Sam Lee', visiting: 'Nia Knight' });
  assert.strictEqual(a.badge, 'V0001');
  assert.strictEqual(b.badge, 'V0002');
  const vis = g.gas.sheets['Visitor Log'].data;
  assert.strictEqual(vis[1][3], "'=HYPERLINK(\"x\")");
  assert.strictEqual(vis[1][6], "'+44 7700 900000");

  assert.strictEqual(g.getVisitorsOnSite().length, 2);
  g.setTime('2026-11-26T11:30:00Z');
  assert.strictEqual(g.visitorSignOut('V0001').name, 'Jo Bloggs');
  assert.throws(function () { g.visitorSignOut('V0001'); }, /already signed out/);
  assert.strictEqual(g.getVisitorsOnSite().map(function (v) { return v.badge; }).join(), 'V0002');
});

test('on-site list needs the admin PIN and shows staff + visitors', function () {
  const g = freshApp();
  g.setTime('2026-11-26T09:00:00Z');
  g.staffSignInOut('S002', '0420');
  g.visitorSignIn({ name: 'Jo Bloggs', visiting: 'Alex Day', phone: '07700 900000' });
  assert.throws(function () { g.getOnSite('1234'); }, /Incorrect PIN/);
  const d = g.getOnSite('0000');
  assert.strictEqual(d.staff.length, 1);
  assert.strictEqual(d.staff[0].name, 'Alex Day');
  assert.strictEqual(d.visitors.length, 1);
  assert.strictEqual(d.visitors[0].phone, '07700 900000');
});

test('time zone is taken from the spreadsheet', function () {
  const g = load('America/New_York');
  g.setup();
  g.setTime('2026-11-26T14:03:00Z'); // 09:03 in New York
  const r = g.staffSignInOut('S001', '1234');
  assert.strictEqual(r.time, '09:03');
  assert.strictEqual(r.status, 'On time');
});

test('day and time parsing', function () {
  const g = load('Europe/London');
  const days = function (s) { return Object.keys(g.parseDays_(s)).map(Number).sort().join(''); };
  assert.strictEqual(days('Mon-Fri'), '12345');
  assert.strictEqual(days('mon, wed , fri'), '135');
  assert.strictEqual(days('Monday to Thursday'), '1234');
  assert.strictEqual(days('Fri-Mon'), '1567');
  assert.strictEqual(days('Every day'), '1234567');
  assert.strictEqual(g.parseTime_('9'), 540);
  assert.strictEqual(g.parseTime_('09:30'), 570);
  assert.strictEqual(g.parseTime_('5.30pm'), 1050);
  assert.strictEqual(g.parseTime_('12am'), 0);
  assert.strictEqual(g.parseTime_('25:00'), null);
  assert.strictEqual(g.parseTime_(''), null);
});

let failed = 0;
tests.forEach(function (t) {
  try { t.fn(); console.log('  ok   ' + t.name); } catch (e) { failed++; console.log('  FAIL ' + t.name + '\n       ' + e.message); }
});
console.log('\n' + (tests.length - failed) + '/' + tests.length + ' passed');
process.exit(failed ? 1 : 0);
