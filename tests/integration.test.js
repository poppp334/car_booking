/**
 * Integration tests: run Code.gs end-to-end against an in-memory fake of the
 * Google Apps Script services (SpreadsheetApp, Session, MailApp, ...).
 *
 * This is not a GAS emulator — it implements only the surface the app uses, so
 * it catches wiring bugs in the server flow (booking -> approval -> assignment
 * -> trip completion, permissions, reports, QR) without a Google account.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');

/* ----------------------------- fake sheets ----------------------------- */
class FakeSheet {
  constructor(name) {
    this.name = name;
    this.rows = [];
    this.frozenRows = 0;
    this.widths = {};
  }
  getName() { return this.name; }
  getLastColumn() { return this.rows.reduce((m, r) => Math.max(m, r.length), 0); }
  getLastRow() { return this.rows.length; }
  getMaxRows() { return Math.max(1000, this.rows.length); }
  getMaxColumns() { return Math.max(26, this.getLastColumn()); }
  getDataRange() {
    return new FakeRange(this, 1, 1, Math.max(1, this.rows.length), Math.max(1, this.getLastColumn()));
  }
  getRange(r, c, nr, nc) { return new FakeRange(this, r, c, nr || 1, nc || 1); }
  appendRow(values) { this.rows.push(values.slice()); }
  deleteRow(r) { this.rows.splice(r - 1, 1); }
  setFrozenRows(n) { this.frozenRows = n; }
  setRowHeight() {}
  setColumnWidth(c, w) { this.widths[c] = w; }
  insertColumnsAfter() {}
}

class FakeRange {
  constructor(sheet, row, col, numRows, numCols) {
    this.sheet = sheet; this.row = row; this.col = col;
    this.numRows = numRows; this.numCols = numCols;
  }
  getValues() {
    const out = [];
    for (let i = 0; i < this.numRows; i++) {
      const src = this.sheet.rows[this.row - 1 + i] || [];
      const line = [];
      for (let j = 0; j < this.numCols; j++) {
        const v = src[this.col - 1 + j];
        line.push(v === undefined || v === null ? '' : v);
      }
      out.push(line);
    }
    return out;
  }
  setValues(values) {
    for (let i = 0; i < values.length; i++) {
      const r = this.row - 1 + i;
      if (!this.sheet.rows[r]) this.sheet.rows[r] = [];
      for (let j = 0; j < values[i].length; j++) {
        this.sheet.rows[r][this.col - 1 + j] = values[i][j];
      }
    }
    return this;
  }
  setValue(v) {
    const r = this.row - 1;
    if (!this.sheet.rows[r]) this.sheet.rows[r] = [];
    this.sheet.rows[r][this.col - 1] = v;
    return this;
  }
  setNumberFormat() { return this; }
  setDataValidation() { return this; }
  setFontWeight() { return this; }
  setFontColor() { return this; }
  setBackground() { return this; }
  setHorizontalAlignment() { return this; }
  setVerticalAlignment() { return this; }
  setWrap() { return this; }
}

/* ------------------------------- fake GAS ------------------------------ */
function createEnv(email) {
  const state = {
    currentUser: email || 'deployer@example.com',
    effectiveUser: email || 'deployer@example.com',
    props: {},
    sheets: new Map(),
    mails: [],
    triggers: [],
    lineCalls: []
  };

  const spreadsheet = {
    getId: () => 'SHEET_TEST_1',
    getUrl: () => 'https://docs.google.com/spreadsheets/d/SHEET_TEST_1',
    getSheetByName: (n) => state.sheets.get(n) || null,
    insertSheet: (n) => {
      const s = new FakeSheet(n);
      state.sheets.set(n, s);
      return s;
    },
    getSheets: () => Array.from(state.sheets.values())
  };

  const sandbox = {
    console,
    require,
    module: { exports: {} },
    exports: {},
    SpreadsheetApp: {
      openById: () => spreadsheet,
      getActiveSpreadsheet: () => spreadsheet,
      flush: () => {},
      newDataValidation: () => {
        const rule = {
          requireValueInList: () => rule,
          setAllowInvalid: () => rule,
          build: () => ({})
        };
        return rule;
      }
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (Object.prototype.hasOwnProperty.call(state.props, k) ? state.props[k] : null),
        setProperty: (k, v) => { state.props[k] = String(v); },
        deleteProperty: (k) => { delete state.props[k]; }
      })
    },
    CacheService: {
      getScriptCache: () => ({
        get: () => null,
        put: () => {},
        remove: () => {}
      })
    },
    LockService: {
      getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} })
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => state.currentUser }),
      getEffectiveUser: () => ({ getEmail: () => state.effectiveUser })
    },
    Utilities: {
      formatDate: (date, tz, fmt) => {
        const d = date instanceof Date ? date : new Date(date);
        const p = (n) => String(n).padStart(2, '0');
        const map = {
          yyyy: d.getFullYear(), MM: p(d.getMonth() + 1), dd: p(d.getDate()),
          HH: p(d.getHours()), mm: p(d.getMinutes()), ss: p(d.getSeconds())
        };
        return fmt.replace(/yyyy|MM|dd|HH|mm|ss/g, (t) => map[t]);
      },
      base64Decode: (s) => Buffer.from(s, 'base64'),
      getUuid: () => crypto.randomUUID(),
      computeHmacSha256Signature: (text, secret) =>
        Array.from(crypto.createHmac('sha256', secret).update(text).digest())
    },
    MailApp: {
      sendEmail: (opts) => { state.mails.push(opts); }
    },
    DriveApp: {
      getFolderById: () => ({
        getFoldersByName: () => ({ hasNext: () => false }),
        createFolder: () => ({ createFile: () => ({ getUrl: () => 'https://drive.test/file' }) }),
        createFile: () => ({ getUrl: () => 'https://drive.test/file' }),
        getFiles: () => ({ hasNext: () => false })
      }),
      getFileById: () => ({
        makeCopy: () => ({
          getName: () => 'Backup_test',
          getDateCreated: () => new Date(),
          setTrashed: () => {}
        })
      })
    },
    ContentService: {
      MimeType: { JAVASCRIPT: 'application/javascript' },
      createTextOutput: (text) => {
        const out = { text: String(text), setMimeType: () => out, getContent: () => out.text };
        return out;
      }
    },
    UrlFetchApp: {
      fetch: (url, opts) => { state.lineCalls.push({ url: url, opts: opts }); return {}; }
    },
    ScriptApp: {
      getService: () => ({ getUrl: () => 'https://script.google.com/macros/s/TEST/exec' }),
      getProjectTriggers: () => [],
      newTrigger: () => {
        const t = {
          timeBased: () => t, everyHours: () => t, everyDays: () => t, atHour: () => t,
          create: () => { state.triggers.push({}); return t; }
        };
        return t;
      },
      deleteTrigger: () => {}
    }
  };
  sandbox.globalThis = sandbox;
  sandbox.setUser = (e) => { state.currentUser = e; };
  sandbox.state = state;
  return sandbox;
}

const source = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');

/** Boot an isolated copy of the app with its own fake Google services. */
function loadApp(email) {
  const sandbox = createEnv(email);
  vm.createContext(sandbox);
  vm.runInContext(source, sandbox, { filename: 'Code.gs' });
  return { env: sandbox, R: sandbox.module.exports };
}

const shared = loadApp();
const env = shared.env;
const R = shared.R;

function futureDate(days) {
  const d = new Date();
  d.setDate(d.getDate() + days);
  return d.toISOString().slice(0, 10);
}

function payload(overrides) {
  const start = futureDate(20);
  return Object.assign({
    RequestDate: futureDate(1),
    Requester: 'วิชัย ขับดี',
    Department: 'ฝ่ายไอที',
    Phone: '081-234-5678',
    Purpose: 'ประชุมลูกค้า',
    Destination: 'สำนักงานใหญ่',
    Province: 'กรุงเทพมหานคร',
    StartDate: start,
    StartTime: '08:00',
    EndDate: start,
    EndTime: '17:00',
    Passengers: 3,
    VehicleType: 'รถเก๋ง',
    Notes: ''
  }, overrides || {});
}

/* -------------------------------- tests -------------------------------- */
test('setupSpreadsheet creates the schema, seeds data and is idempotent', () => {
  const msg = R.setupSpreadsheet();
  assert.match(msg, /ติดตั้งโครงสร้างชีต/);
  assert.equal(env.state.sheets.size >= 6, true);
  assert.equal(env.state.triggers.length, 2);

  env.setUser('deployer@example.com');
  const session = R.getSession();
  assert.equal(session.ok, true);
  assert.equal(session.user.Role, 'Admin');
  assert.equal(R.listUsers().length, 7);
  assert.equal(R.listVehicles().length, 4);

  R.setupSpreadsheet();
  assert.equal(R.listUsers().length, 7, 'second run must not duplicate seed users');
});

test('booking -> manager approval -> auto assignment -> driver completion', () => {
  env.setUser('user.it@example.com');
  const detail = R.saveBooking(payload());
  const id = detail.booking.BookingID;
  assert.match(id, /^BK-\d{6}-\d{4}$/);
  assert.equal(detail.booking.Status, 'Pending');

  // A normal user cannot approve.
  assert.throws(() => R.approveBooking(id), /ไม่มีสิทธิ์/);

  env.setUser('manager.it@example.com');
  const approved = R.approveBooking(id);
  assert.equal(approved.rejected, false);
  const after = R.getBookingDetail(id);
  assert.equal(after.booking.Status, 'Approved');
  assert.equal(after.booking.VehicleID, 'V002', 'only รถเก๋ง available');
  assert.ok(after.booking.DriverID);
  assert.ok(after.booking.ApprovedAt);
  assert.ok(env.state.mails.length > 0, 'approval email sent');

  // Manager of another department cannot approve.
  env.setUser('manager.hr@example.com');
  assert.throws(() => R.approveBooking(id), /ไม่ได้อยู่ในสถานะ|หน่วยงาน/);

  // Driver completes the trip.
  env.setUser('driver1@example.com');
  assert.equal(R.getSession().user.Role, 'Driver');
  R.startTrip(id);
  assert.equal(R.getBookingDetail(id).booking.Status, 'InProgress');
  R.completeTrip(id);
  assert.equal(R.getBookingDetail(id).booking.Status, 'Completed');
});

test('overlapping approval auto-rejects; back-to-back is accepted', () => {
  const start = futureDate(20);
  env.setUser('user.it@example.com');
  const first = R.saveBooking(payload({ StartDate: start, EndDate: start, StartTime: '08:00', EndTime: '17:00' }));
  const second = R.saveBooking(payload({ StartDate: start, EndDate: start, StartTime: '09:00', EndTime: '12:00' }));
  const third = R.saveBooking(payload({ StartDate: start, EndDate: start, StartTime: '17:00', EndTime: '19:00' }));

  env.setUser('manager.it@example.com');
  R.approveBooking(first.booking.BookingID);
  const rejected = R.approveBooking(second.booking.BookingID);
  assert.equal(rejected.rejected, true);
  assert.match(rejected.reason, /ไม่มีรถหรือพนักงานขับรถว่าง/);
  assert.equal(R.getBookingDetail(second.booking.BookingID).booking.Status, 'Rejected');

  const backToBack = R.approveBooking(third.booking.BookingID);
  assert.equal(backToBack.rejected, false, '17:00 start is allowed after a 17:00 end');
});

test('visibility, reports, dashboard and QR status work', () => {
  env.setUser('user.it@example.com');
  const mine = R.listBookings({});
  assert.equal(mine.every((b) => b.CreatedBy === 'user.it@example.com'), true);

  env.setUser('manager.hr@example.com');
  const dept = R.listBookings({});
  assert.equal(dept.every((b) => b.Department === 'ฝ่ายบุคคล'), true);

  env.setUser('deployer@example.com');
  const dashboard = R.getDashboard();
  assert.ok(dashboard.counts.total >= 3);
  assert.equal(dashboard.monthly.length, 6);

  const report = R.getReport('monthly', futureDate(-30), futureDate(60));
  assert.ok(report.rows.length >= 1);
  assert.ok(report.columns.length >= 3);

  const all = R.listBookings({});
  const target = all[0].BookingID;
  const token = R.signToken(target, R.getQrSecret_());
  const status = R.getStatusByToken(token);
  assert.equal(status.BookingID, target);
  assert.equal(status.Phone, undefined, 'status payload must not leak phone');
  assert.throws(() => R.getStatusByToken(token + 'x'), /ไม่ถูกต้อง/);
});

test('user management guards the last admin and permissions', () => {
  env.setUser('deployer@example.com');
  const admins = R.listUsers().filter((u) => u.Role === 'Admin');
  assert.equal(admins.length, 1);
  const admin = admins[0];
  assert.throws(() => R.saveUser({
    UserID: admin.UserID, Name: admin.Name, Email: admin.Email,
    Role: 'User', Department: admin.Department, Phone: admin.Phone, Status: 'Active'
  }), /ผู้ดูแลระบบ/);
  assert.throws(() => R.deleteUser(admin.UserID), /ตนเอง/);

  env.setUser('user.it@example.com');
  assert.throws(() => R.listUsers(), /ไม่มีสิทธิ์/);
  assert.throws(() => R.getSettingsAdmin(), /ไม่มีสิทธิ์/);
});

test('setupSpreadsheet hands the imported demo workbook to the deploying account', () => {
  const app = loadApp('momf08338@gmail.com');

  // An imported workbook already has a Users sheet whose only admin is the
  // demo placeholder, so the seed step is skipped and nobody real can log in.
  const users = new FakeSheet('Users');
  users.rows.push(['UserID', 'Name', 'Email', 'Role', 'Department', 'Phone', 'Status']);
  users.rows.push(['U001', 'ผู้ดูแลระบบ', 'admin@example.com', 'Admin', 'ฝ่ายบริหาร', '080-000-0001', 'Active']);
  users.rows.push(['U004', 'วิชัย ขับดี', 'user.it@example.com', 'User', 'ฝ่ายไอที', '080-000-0004', 'Active']);
  app.env.state.sheets.set('Users', users);

  app.R.setupSpreadsheet();

  app.env.setUser('momf08338@gmail.com');
  const session = app.R.getSession();
  assert.equal(session.ok, true, 'the deploying account must be allowed after setup');
  assert.equal(session.user.Role, 'Admin', 'first real account is the admin');

  const all = app.R.listUsers();
  assert.equal(
    all.some((u) => String(u.Email).toLowerCase() === 'admin@example.com'),
    false,
    'demo placeholder must be replaced, not left as a log-in trap'
  );
  assert.equal(all.some((u) => u.Email === 'momf08338@gmail.com' && u.Role === 'Admin'), true);
  assert.equal(all.some((u) => u.Email === 'user.it@example.com'), true, 'real rows are kept');
});

test('demo data is internally consistent: a completed trip cannot start in the future', () => {
  const app = loadApp('deployer@example.com');
  app.R.setupSpreadsheet();
  app.R.seedExamples();

  const today = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Bangkok' }).format(new Date());
  const impossible = app.R.listBookings({})
    .filter((b) => b.Status === 'Completed' && String(b.StartDate) > today)
    .map((b) => b.BookingID + ' starts ' + b.StartDate);

  assert.equal(impossible.length, 0, impossible.join(' | '));
});

test('seedExamples fills the workbook with a demonstrable dataset once', () => {
  const app = loadApp('deployer@example.com');
  app.R.setupSpreadsheet();
  const before = app.R.listBookings({}).length;

  const message = app.R.seedExamples();
  assert.match(message, /ตัวอย่าง/);

  const after = app.R.listBookings({});
  assert.ok(after.length >= before + 12, 'expected a full demo month of bookings');
  const statuses = after.map((b) => b.Status);
  ['Pending', 'Approved', 'InProgress', 'Completed', 'Rejected', 'Cancelled']
    .forEach((s) => assert.ok(statuses.includes(s), 'missing demo status ' + s));

  assert.ok(app.R.listVehicles().length >= 8, 'more vehicles so assignment has room');
  assert.ok(app.R.listDrivers().length >= 6, 'more drivers so assignment has room');

  // Every demo booking must still satisfy the same rules the app enforces.
  after.filter((b) => b.Status === 'Approved' || b.Status === 'InProgress').forEach((b) => {
    assert.ok(b.VehicleID, b.BookingID + ' approved without a vehicle');
    assert.ok(b.DriverID, b.BookingID + ' approved without a driver');
  });

  const again = app.R.seedExamples();
  assert.match(again, /แล้ว/);
  assert.equal(app.R.listBookings({}).length, after.length, 'seeding must be idempotent');
});

test('public API is declared outside the module wrapper so Apps Script can run it', () => {
  // Apps Script lists only top-level function declarations in the Run dropdown
  // and can only bind time-based triggers to those names. Functions nested in
  // the IIFE are invisible to the editor even though they exist at runtime.
  const marker = "})(typeof globalThis !== 'undefined' ? globalThis : this);";
  const idx = source.lastIndexOf(marker);
  assert.ok(idx > 0, 'module wrapper must exist');
  const tail = source.slice(idx + marker.length);

  const mustBeRunnable = [
    'doGet', 'api', 'setupSpreadsheet', 'setupTriggers', 'dailyBackup', 'hourlyReminder'
  ];
  const missing = mustBeRunnable.filter((name) =>
    !new RegExp('^function ' + name + '\\s*\\(', 'm').test(tail)
  );
  assert.deepEqual(missing, [], 'these are not visible to the Apps Script editor');
});

test('every global entry point is wired into the private API object', () => {
  // A wrapper at global scope is useless if its name is missing from
  // PUBLIC_API — that is exactly how seedExamples failed on the live app.
  const marker = "})(typeof globalThis !== 'undefined' ? globalThis : this);";
  const tail = source.slice(source.lastIndexOf(marker) + marker.length);
  const wrappers = Array.from(tail.matchAll(/^function ([A-Za-z0-9_]+)\s*\(/gm)).map((m) => m[1]);
  assert.ok(wrappers.length >= 5, 'expected the entry points to be declared');
  const missing = wrappers.filter((name) => typeof env.__VBS_API__[name] !== 'function');
  assert.deepEqual(missing, [], 'wrapper delegates to a name absent from PUBLIC_API');
});

test('only the API gateway is reachable from the client', () => {
  assert.equal(typeof env.api, 'function');
  assert.equal(typeof env.doGet, 'function');
  assert.equal(typeof env.setupSpreadsheet, 'function');
  ['getSession', 'listBookings', 'readObjects_', 'getSpreadsheet_', 'seedDemoData_', 'requireRole_']
    .forEach((name) => assert.equal(typeof env[name], 'undefined', name + ' must not be global'));
});

test('settings, vehicles and audit log round-trip', () => {
  env.setUser('deployer@example.com');
  const saved = R.saveSettings({ SYSTEM_NAME: 'ระบบทดสอบ' });
  assert.equal(saved.SYSTEM_NAME, 'ระบบทดสอบ');

  const created = R.saveVehicle({
    LicensePlate: '9XX-9999', VehicleType: 'รถตู้', Capacity: 9, Status: 'Available', Notes: 'test'
  });
  assert.ok(created.VehicleID);
  const list = R.listVehicles();
  assert.ok(list.some((v) => v.LicensePlate === '9XX-9999'));
  R.deleteVehicle(created.VehicleID);
  assert.equal(R.listVehicles().some((v) => v.VehicleID === created.VehicleID), false);

  const audit = R.listAudit(50);
  assert.ok(audit.length > 0);
  assert.ok(audit.some((a) => a.Action === 'SETTINGS_UPDATE'));
});

/* ------------------------- authentication & access ------------------------ */
function authApp() {
  const app = loadApp('deployer@example.com');
  const msg = app.R.setupSpreadsheet();
  return { app, msg };
}

test('registration is pending until an admin approves it', () => {
  const { app } = authApp();

  const reg = app.R.authRegister_({
    Username: 'somchai', Password: 'secret123', Name: 'สมชาย ใหม่',
    Email: 'somchai@example.com', Department: 'ฝ่ายไอที', Phone: '0810000000'
  });
  assert.equal(reg.state, 'pending');

  const row = app.R.listPendingUsers()[0];
  assert.equal(row.Username, 'somchai');
  assert.equal(row.Status, 'Pending');

  // Pending accounts can authenticate but are refused with a clear message.
  assert.throws(() => app.R.authLogin_('somchai', 'secret123'), /รอการอนุมัติ/);

  app.R.approveUser(row.UserID, 'User', 'ฝ่ายไอที');
  const session = app.R.authLogin_('somchai', 'secret123');
  assert.equal(session.user.Role, 'User');
  assert.equal(session.user.Username, 'somchai');

  // The approved user's token opens the gateway but not admin actions.
  const ok = app.R.api('listBookings', [{}], session.token);
  assert.equal(ok.ok, true);
  const denied = app.R.api('listUsers', [{}], session.token);
  assert.equal(denied.ok, false);
  assert.match(denied.error, /ไม่มีสิทธิ์/);
});

test('login rejects bad credentials, duplicates and weak passwords', () => {
  const { app } = authApp();
  app.R.authRegister_({ Username: 'worker', Password: 'goodpass1', Name: 'Worker', Department: 'ฝ่ายไอที' });

  assert.throws(() => app.R.authLogin_('worker', 'wrongpass'), /ไม่ถูกต้อง/);
  assert.throws(() => app.R.authLogin_('nobody', 'whatever'), /ไม่ถูกต้อง/);
  assert.throws(() => app.R.authRegister_({
    Username: 'WORKER', Password: 'another1', Name: 'Dup', Department: 'ฝ่ายไอที'
  }), /ถูกใช้แล้ว/);
  assert.throws(() => app.R.authRegister_({
    Username: 'shorty', Password: 'abc', Name: 'Weak', Department: 'ฝ่ายไอที'
  }), /อย่างน้อย/);
});

test('the gateway refuses calls without a valid token and hides internals', () => {
  const { app, msg } = authApp();
  const password = /รหัสผ่าน: (\S+)/.exec(msg)[1];

  const anonymous = app.R.api('listBookings', [{}], '');
  assert.equal(anonymous.ok, false);
  assert.match(anonymous.error, /เข้าสู่ระบบ/);

  const tampered = app.R.api('listBookings', [{}], 'U001|9999999999999|deadbeef');
  assert.equal(tampered.ok, false);

  const hidden = app.R.api('readObjects_', ['Users'], '');
  assert.match(hidden.error, /ไม่พบคำสั่ง/);

  const login = app.R.authLogin_('admin', password);
  assert.equal(login.user.Role, 'Admin');
  assert.equal(app.R.api('listUsers', [{}], login.token).ok, true);

  // A token dies the moment the account is deactivated.
  const created = app.R.saveUser({
    Name: 'ชั่วคราว', Email: 'temp@example.com', Role: 'User', Department: 'ฝ่ายไอที',
    Phone: '', Status: 'Active', Username: 'temp', Password: 'temppass1'
  });
  const tempSession = app.R.authLogin_('temp', 'temppass1');
  assert.equal(app.R.api('listBookings', [{}], tempSession.token).ok, true);
  app.R.saveUser({
    UserID: created.UserID, Name: 'ชั่วคราว', Email: 'temp@example.com', Role: 'User',
    Department: 'ฝ่ายไอที', Phone: '', Status: 'Inactive', Username: 'temp'
  });
  assert.equal(app.R.api('listBookings', [{}], tempSession.token).ok, false);
});

test('a signed-in user can change their own password', () => {
  const { app } = authApp();
  app.R.authRegister_({ Username: 'rotate', Password: 'firstpass1', Name: 'Rotate', Department: 'ฝ่ายไอที' });
  const pending = app.R.listPendingUsers()[0];
  app.R.approveUser(pending.UserID, 'User', 'ฝ่ายไอที');
  const session = app.R.authLogin_('rotate', 'firstpass1');

  app.R.api('changePassword', ['wrongpass', 'secondpass1'], session.token);
  const denied = app.R.api('changePassword', ['wrongpass', 'secondpass1'], session.token);
  assert.equal(denied.ok, false);

  const rotated = app.R.api('changePassword', ['firstpass1', 'secondpass1'], session.token);
  assert.equal(rotated.ok, true);
  assert.throws(() => app.R.authLogin_('rotate', 'firstpass1'), /ไม่ถูกต้อง/);
  assert.equal(app.R.authLogin_('rotate', 'secondpass1').user.Username, 'rotate');
});

test('password reset is editor-only and yields a working password', () => {
  const { app } = authApp();

  // An anonymous web caller has no Google identity -> refused.
  app.env.setUser('');
  assert.throws(() => app.R.resetAdminPassword(), /หน้าแก้ไขสคริปต์/);

  // A non-admin Google account is refused too.
  app.env.setUser('user.it@example.com');
  assert.throws(() => app.R.resetAdminPassword(), /ผู้ดูแลระบบ/);

  // The admin running it from the editor gets a usable password.
  app.env.setUser('deployer@example.com');
  const out = app.R.resetAdminPassword();
  const password = /รหัสผ่าน: (\S+)/.exec(out)[1];
  assert.equal(app.R.authLogin_('admin', password).user.Role, 'Admin');
  assert.throws(() => app.R.authLogin_('admin', 'vb1a2b3c4'), /ไม่ถูกต้อง/);
});

test('the JSONP transport wraps the gateway for cross-origin clients', () => {
  const { app } = authApp();
  const out = app.R.jsonp_({ action: 'authState', callback: 'cb', args: '[]', token: '' });
  const body = out.getContent();
  assert.ok(body.startsWith('cb('), 'must be a script callback');
  const payload = JSON.parse(body.slice(3, -1));
  assert.equal(payload.ok, true);
  assert.equal(payload.data.user, null);

  // A hostile callback name is replaced, never echoed into the script.
  const evil = app.R.jsonp_({ action: 'authState', callback: 'alert(1);//', args: '[]', token: '' });
  assert.ok(evil.getContent().startsWith('callback('));
});

/* ------------------------- admin edit & status override ------------------------ */
function adminApp() {
  const app = loadApp('deployer@example.com');
  const msg = app.R.setupSpreadsheet();
  const password = /รหัสผ่าน: (\S+)/.exec(msg)[1];
  return { app, password };
}

test('admin can correct a booking in any status; nobody else can', () => {
  const { app, password } = adminApp();
  const adminToken = app.R.authLogin_('admin', password).token;

  // Pick the seeded Approved and Completed rows.
  const all = app.R.listBookings({});
  const approved = all.filter((b) => b.Status === 'Approved')[0];
  const completed = all.filter((b) => b.Status === 'Completed')[0];
  assert.ok(approved && completed, 'seed must include approved and completed rows');

  const payload = (b, over) => Object.assign({
    BookingID: b.BookingID, RequestDate: b.RequestDate, Requester: b.Requester,
    Department: b.Department, Phone: b.Phone, Purpose: b.Purpose,
    Destination: b.Destination, Province: b.Province,
    StartDate: b.StartDate, StartTime: b.StartTime, EndDate: b.EndDate, EndTime: b.EndTime,
    Passengers: b.Passengers, VehicleType: b.VehicleType, Notes: b.Notes || ''
  }, over || {});

  // Owner of an Approved booking still cannot edit it.
  const owner = app.R.api('authLogin', ['admin', password]).data;
  assert.ok(owner.token);

  // The owner is a normal user, not an admin: still locked once Approved.
  app.env.setUser('user.it@example.com');
  assert.throws(() => app.R.saveBooking(payload(approved, { Destination: 'แก้โดยเจ้าของ' })),
    /แก้ไขได้เฉพาะ|ไม่มีสิทธิ์/);

  // Admin edits an Approved booking -> dates move, assignment is re-checked.
  const edited = app.R.api('saveBooking',
    [payload(approved, { Destination: 'ศาลากลางจังหวัด', StartDate: approved.StartDate })], adminToken);
  assert.equal(edited.ok, true, edited.error);
  assert.equal(edited.data.booking.Destination, 'ศาลากลางจังหวัด');
  assert.ok(edited.data.booking.VehicleID, 'approved booking must keep a vehicle');
  assert.ok(edited.data.booking.DriverID, 'approved booking must keep a driver');

  // Admin edits a Completed booking.
  const done = app.R.api('saveBooking',
    [payload(completed, { Destination: 'แก้ย้อนหลังได้' })], adminToken);
  assert.equal(done.ok, true, done.error);
  assert.equal(done.data.booking.Destination, 'แก้ย้อนหลังได้');
});

test('admin can override a booking status, with side effects', () => {
  const { app, password } = adminApp();
  const adminToken = app.R.authLogin_('admin', password).token;
  const pending = app.R.listBookings({ status: 'Pending' })[0];

  // A normal user token cannot do it.
  app.R.authRegister_({ Username: 'norm', Password: 'normpass1', Name: 'Norm', Department: 'ฝ่ายไอที' });
  const pendingUser = app.R.listPendingUsers()[0];
  app.R.approveUser(pendingUser.UserID, 'User', 'ฝ่ายไอที');
  const userToken = app.R.authLogin_('norm', 'normpass1').token;
  const denied = app.R.api('setBookingStatus', [pending.BookingID, 'Approved'], userToken);
  assert.equal(denied.ok, false);

  // Admin: Pending -> Approved assigns vehicle + driver.
  const approved = app.R.api('setBookingStatus', [pending.BookingID, 'Approved'], adminToken);
  assert.equal(approved.ok, true, approved.error);
  const detail = app.R.getBookingDetail(pending.BookingID);
  assert.equal(detail.booking.Status, 'Approved');
  assert.ok(detail.booking.VehicleID && detail.booking.DriverID);

  // Admin: -> Completed stamps CompletedAt.
  const completed = app.R.api('setBookingStatus', [pending.BookingID, 'Completed'], adminToken);
  assert.equal(completed.ok, true, completed.error);
  assert.ok(app.R.getBookingDetail(pending.BookingID).booking.CompletedAt);

  // Invalid status and missing reject reason are refused.
  assert.equal(app.R.api('setBookingStatus', [pending.BookingID, 'Nonsense'], adminToken).ok, false);
  const other = app.R.listBookings({})[0];
  assert.equal(app.R.api('setBookingStatus', [other.BookingID, 'Rejected'], adminToken).ok, false);
});
