/**
 * ระบบจองยานพาหนะออนไลน์ (Vehicle Booking System)
 * ==================================================
 * Google Apps Script backend for a single-page Bootstrap web app.
 *
 * Sections
 *  1. Constants & schema
 *  2. Spreadsheet helpers
 *  3. Settings & audit
 *  4. Authentication / authorization
 *  5. Pure business rules (Node-testable, no GAS globals)
 *  6. Booking services
 *  7. Master data services (vehicles / drivers / users)
 *  8. Dashboard, calendar, reports
 *  9. Notifications (email + LINE stub)
 * 10. QR status tokens
 * 11. Backup & triggers
 * 12. Web app entry point
 * 13. Spreadsheet bootstrap
 * 14. Node export bridge
 */

(function (global) {
'use strict';

/* =========================================================================
 * 1. Constants & schema
 * ========================================================================= */

var APP = {
  version: '1.0.0',
  timezone: 'Asia/Bangkok',
  title: 'ระบบจองยานพาหนะออนไลน์',
  defaultDepartments: 'ฝ่ายบริหาร,ฝ่ายบุคคล,ฝ่ายไอที,ฝ่ายการเงิน,ฝ่ายปฏิบัติการ',
  maxAttachmentBytes: 20 * 1024 * 1024,
  backupKeep: 30,
  settingsCacheSeconds: 300
};

var SHEETS = {
  USERS: 'Users',
  VEHICLES: 'Vehicles',
  DRIVERS: 'Drivers',
  BOOKINGS: 'Bookings',
  SETTINGS: 'Settings',
  AUDIT: 'AuditLog'
};

var HEADERS = {
  Users: ['UserID', 'Name', 'Email', 'Role', 'Department', 'Phone', 'Status', 'Username', 'PasswordHash', 'Salt'],
  Vehicles: ['VehicleID', 'LicensePlate', 'VehicleType', 'Capacity', 'Status', 'PhotoURL', 'Notes'],
  Drivers: ['DriverID', 'DriverName', 'Phone', 'LicenseType', 'Status', 'Email'],
  Bookings: [
    'BookingID', 'RequestDate', 'Requester', 'Department', 'Phone', 'Purpose',
    'Destination', 'Province', 'StartDate', 'StartTime', 'EndDate', 'EndTime',
    'Passengers', 'VehicleType', 'AttachmentURL', 'Notes', 'Status',
    'VehicleID', 'DriverID', 'ApprovedBy', 'ApprovedAt', 'RejectReason',
    'AssignedAt', 'CompletedAt', 'CreatedBy'
  ],
  Settings: ['Key', 'Value', 'Description'],
  AuditLog: ['Timestamp', 'Email', 'Role', 'Action', 'Entity', 'EntityID', 'Details']
};

var ENUMS = {
  ROLES: ['Admin', 'Manager', 'User', 'Driver'],
  USER_STATUS: ['Active', 'Inactive', 'Pending'],
  VEHICLE_TYPES: ['รถเก๋ง', 'รถตู้', 'รถกระบะ', 'รถบัส', 'รถบรรทุก'],
  VEHICLE_STATUS: ['Available', 'Unavailable', 'Maintenance'],
  DRIVER_STATUS: ['Available', 'Unavailable', 'OnLeave'],
  LICENSE_TYPES: ['ทั่วไป', 'รถส่วนบุคคล', 'รถโดยสาร', 'รถบรรทุก'],
  BOOKING_STATUS: ['Pending', 'Approved', 'InProgress', 'Completed', 'Rejected', 'Cancelled']
};

var STATUS = {
  PENDING: 'Pending',
  APPROVED: 'Approved',
  IN_PROGRESS: 'InProgress',
  COMPLETED: 'Completed',
  REJECTED: 'Rejected',
  CANCELLED: 'Cancelled'
};

var ACTIVE_STATUSES = [STATUS.PENDING, STATUS.APPROVED, STATUS.IN_PROGRESS];

var DEFAULT_SETTINGS = {
  SYSTEM_NAME: 'ระบบจองยานพาหนะออนไลน์',
  TIMEZONE: 'Asia/Bangkok',
  BOOKING_PREFIX: 'BK',
  DEPARTMENTS: 'ฝ่ายบริหาร,ฝ่ายบุคคล,ฝ่ายไอที,ฝ่ายการเงิน,ฝ่ายปฏิบัติการ',
  DRIVE_ROOT_FOLDER_ID: '',
  BACKUP_FOLDER_ID: '',
  BACKUP_TIME: '01:00',
  REMINDER_HOURS: '24,2',
  EMAIL_SENDER_NAME: 'ระบบจองรถ',
  LINE_ENABLED: 'FALSE',
  LINE_CHANNEL_TOKEN: '',
  QR_MODE: 'signed_login'
};

/* =========================================================================
 * 2. Spreadsheet helpers
 * ========================================================================= */

function getSpreadsheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    props.setProperty('SPREADSHEET_ID', active.getId());
    return active;
  }
  throw new Error('ไม่พบ Spreadsheet กรุณารัน setupSpreadsheet() จากโปรเจกต์ที่ผูกกับชีต');
}

function getSheet_(name) {
  return getSpreadsheet_().getSheetByName(name);
}

function readObjects_(name) {
  var sh = getSheet_(name);
  if (!sh) return [];
  var values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0].map(function (h) { return String(h); });
  var out = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var empty = true;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      if (headers[j] === '') continue;
      obj[headers[j]] = row[j];
      if (row[j] !== '' && row[j] !== null && row[j] !== undefined) empty = false;
    }
    if (!empty) out.push(obj);
  }
  return out;
}

function appendObject_(name, obj) {
  var sh = getSheet_(name);
  if (!sh) throw new Error('ไม่พบชีต ' + name);
  var headers = HEADERS[name] || sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  var row = headers.map(function (h) {
    return obj[h] === undefined || obj[h] === null ? '' : obj[h];
  });
  sh.appendRow(row);
  SpreadsheetApp.flush();
  return obj;
}

function findObject_(name, idColumn, idValue) {
  var rows = readObjects_(name);
  var target = String(idValue);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][idColumn]) === target) return rows[i];
  }
  return null;
}

function updateObject_(name, idColumn, idValue, patch) {
  var sh = getSheet_(name);
  if (!sh) throw new Error('ไม่พบชีต ' + name);
  var values = sh.getDataRange().getValues();
  if (values.length < 2) throw new Error('ไม่พบข้อมูลที่ต้องการแก้ไข');
  var headers = values[0].map(function (h) { return String(h); });
  var idIndex = headers.indexOf(idColumn);
  if (idIndex < 0) throw new Error('ไม่พบคอลัมน์ ' + idColumn);
  var target = String(idValue);
  for (var r = 1; r < values.length; r++) {
    if (String(values[r][idIndex]) !== target) continue;
    Object.keys(patch).forEach(function (key) {
      var c = headers.indexOf(key);
      if (c >= 0) sh.getRange(r + 1, c + 1).setValue(patch[key]);
    });
    SpreadsheetApp.flush();
    return true;
  }
  throw new Error('ไม่พบข้อมูล ' + idValue);
}

function nextSequenceId_(name, idColumn, prefix, width) {
  var rows = readObjects_(name);
  var max = 0;
  var re = new RegExp('^' + prefix + '(\\d+)$', 'i');
  rows.forEach(function (row) {
    var m = re.exec(String(row[idColumn] || ''));
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  var next = String(max + 1);
  while (next.length < (width || 3)) next = '0' + next;
  return prefix + next;
}

function dateText_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, APP.timezone, 'yyyy-MM-dd');
  }
  if (value === null || value === undefined) return '';
  var s = String(value).trim();
  var m = /^(\d{4}-\d{2}-\d{2})/.exec(s);
  if (m) return m[1];
  var d = new Date(s);
  if (!isNaN(d.getTime())) return Utilities.formatDate(d, APP.timezone, 'yyyy-MM-dd');
  return s;
}

function timeText_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, APP.timezone, 'HH:mm');
  }
  if (value === null || value === undefined) return '';
  var s = String(value).trim();
  var m = /^(\d{1,2}):(\d{2})/.exec(s);
  if (m) return ('0' + m[1]).slice(-2) + ':' + m[2];
  return s;
}

function nowStamp_() {
  return Utilities.formatDate(new Date(), APP.timezone, 'yyyy-MM-dd HH:mm:ss');
}

function todayText_() {
  return Utilities.formatDate(new Date(), APP.timezone, 'yyyy-MM-dd');
}

function colLetter_(n) {
  var s = '';
  while (n > 0) {
    var rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function normalizeBooking_(row) {
  var b = {};
  Object.keys(row).forEach(function (k) { b[k] = row[k]; });
  b.BookingID = String(b.BookingID || '');
  b.RequestDate = dateText_(b.RequestDate);
  b.StartDate = dateText_(b.StartDate);
  b.EndDate = dateText_(b.EndDate);
  b.StartTime = timeText_(b.StartTime);
  b.EndTime = timeText_(b.EndTime);
  b.Passengers = Number(b.Passengers || 0);
  b.Status = String(b.Status || '');
  return b;
}

/* =========================================================================
 * 3. Settings & audit
 * ========================================================================= */

function readSettings_() {
  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e) { cache = null; }
  if (cache) {
    var hit = cache.get('vbs_settings');
    if (hit) {
      try { return JSON.parse(hit); } catch (e2) {}
    }
  }
  var out = {};
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { out[k] = DEFAULT_SETTINGS[k]; });
  readObjects_(SHEETS.SETTINGS).forEach(function (row) {
    if (!row.Key) return;
    var key = String(row.Key);
    if (row.Value !== '' && row.Value !== null && row.Value !== undefined) {
      out[key] = String(row.Value);
    }
  });
  if (cache) {
    try { cache.put('vbs_settings', JSON.stringify(out), APP.settingsCacheSeconds); } catch (e3) {}
  }
  return out;
}

function clearSettingsCache_() {
  try { CacheService.getScriptCache().remove('vbs_settings'); } catch (e) {}
}

function getSettingsAdmin() {
  requireRole_(['Admin']);
  return readSettings_();
}

function saveSettings(patch) {
  var session = requireRole_(['Admin']);
  if (!patch || typeof patch !== 'object') throw new Error('ข้อมูลการตั้งค่าไม่ถูกต้อง');
  var sh = getSheet_(SHEETS.SETTINGS);
  if (!sh) throw new Error('ไม่พบชีต Settings');
  var values = sh.getDataRange().getValues();
  var headers = values[0].map(String);
  var keyIdx = headers.indexOf('Key');
  var valIdx = headers.indexOf('Value');
  var existing = {};
  for (var r = 1; r < values.length; r++) existing[String(values[r][keyIdx])] = r + 1;
  Object.keys(patch).forEach(function (key) {
    var value = patch[key] === null || patch[key] === undefined ? '' : String(patch[key]);
    if (existing[key]) {
      sh.getRange(existing[key], valIdx + 1).setValue(value);
    } else {
      sh.appendRow([key, value, '']);
    }
  });
  SpreadsheetApp.flush();
  clearSettingsCache_();
  logAudit_(session.user.Email, session.user.Role, 'SETTINGS_UPDATE', 'Settings', '-', Object.keys(patch).join(', '));
  return readSettings_();
}

function logAudit_(actor, role, action, entity, entityId, details) {
  try {
    appendObject_(SHEETS.AUDIT, {
      Timestamp: nowStamp_(),
      Email: actor || 'system',
      Role: role || 'System',
      Action: action || '',
      Entity: entity || '',
      EntityID: entityId || '',
      Details: details || ''
    });
  } catch (e) {
    console.error('audit failed: ' + e.message);
  }
}

function listAudit(limit) {
  requireRole_(['Admin']);
  var rows = readObjects_(SHEETS.AUDIT);
  rows.reverse();
  var max = Math.max(1, Math.min(Number(limit) || 200, 1000));
  return rows.slice(0, max);
}

/* =========================================================================
 * 4. Authentication / authorization
 * ========================================================================= */

function currentEmail_() {
  return String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
}

function publicUser_(u) {
  return {
    UserID: String(u.UserID || ''),
    Name: String(u.Name || ''),
    Email: String(u.Email || '').toLowerCase(),
    Role: String(u.Role || ''),
    Department: String(u.Department || ''),
    Phone: String(u.Phone || ''),
    Status: String(u.Status || ''),
    Username: String(u.Username || '')
  };
}

function getUserByEmail_(email) {
  var target = String(email || '').toLowerCase();
  var users = readObjects_(SHEETS.USERS);
  for (var i = 0; i < users.length; i++) {
    if (String(users[i].Email || '').toLowerCase() === target) return users[i];
  }
  return null;
}

function getSession() {
  var email = currentEmail_();
  if (!email) {
    return {
      ok: false,
      error: 'NO_EMAIL',
      message: 'ไม่พบอีเมลผู้ใช้ กรุณาเข้าสู่ระบบด้วยบัญชี Google'
    };
  }
  var user = getUserByEmail_(email);
  if (!user || String(user.Status) !== 'Active') {
    return {
      ok: false,
      error: 'NOT_ALLOWED',
      email: email,
      message: 'บัญชี ' + email + ' ไม่ได้รับอนุญาตให้ใช้งาน กรุณาติดต่อผู้ดูแลระบบ'
    };
  }
  var settings = readSettings_();
  var url = '';
  try { url = ScriptApp.getService().getUrl(); } catch (e) {}
  return {
    ok: true,
    user: publicUser_(user),
    settings: {
      systemName: settings.SYSTEM_NAME,
      departments: splitList_(settings.DEPARTMENTS),
      vehicleTypes: ENUMS.VEHICLE_TYPES.slice(),
      lineEnabled: settings.LINE_ENABLED === 'TRUE',
      webAppUrl: url,
      timezone: settings.TIMEZONE || APP.timezone
    }
  };
}

function requireSession_() {
  if (REQUEST_SESSION_) return REQUEST_SESSION_;
  // Legacy Google-identity path: used by the editor, triggers and the Node tests.
  // Web clients go through api() and always carry a signed session token.
  var s = getSession();
  if (!s.ok) throw new Error('กรุณาเข้าสู่ระบบ');
  return s;
}

function requireRole_(roles) {
  var s = requireSession_();
  if (roles.indexOf(s.user.Role) < 0) {
    throw new Error('ไม่มีสิทธิ์ดำเนินการนี้');
  }
  return s;
}

function splitList_(text) {
  return String(text || '')
    .split(',')
    .map(function (s) { return s.trim(); })
    .filter(function (s) { return s !== ''; });
}

/** Demo accounts shipped in the template workbook, e.g. admin@example.com. */
function isPlaceholderEmail_(email) {
  return /@example\.com$/i.test(String(email || ''));
}

/** A real admin is an active Admin whose address is not template demo data. */
function hasRealAdmin_(users) {
  return (users || []).some(function (u) {
    return String(u.Role) === 'Admin' &&
      String(u.Status) === 'Active' &&
      !isPlaceholderEmail_(u.Email);
  });
}

/**
 * Guard for global maintenance functions (setup/backup/triggers).
 * Allowed when called by a trigger/editor (no active email), before the Users
 * sheet exists, or while the workbook still only holds the template's demo
 * admin (bootstrap). Once a real Admin exists only that Admin may call them.
 */
function requireAdminOrSystem_() {
  var email = currentEmail_();
  if (!email) return;
  var users = readObjects_(SHEETS.USERS);
  if (!users.length) return;
  if (!hasRealAdmin_(users)) return;
  var user = getUserByEmail_(email);
  if (!user || String(user.Role) !== 'Admin' || String(user.Status) !== 'Active') {
    throw new Error('ไม่มีสิทธิ์ดำเนินการนี้');
  }
}

/**
 * Make the deploying account usable. An imported template already has a Users
 * sheet, so seeding is skipped and the demo admin would otherwise be the only
 * Admin — leaving the deploying account locked out.
 */
function ensureDeployerAdmin_() {
  var email = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (!email) return;
  var users = readObjects_(SHEETS.USERS);
  if (users.some(function (u) { return String(u.Email).toLowerCase() === email; })) return;

  var placeholder = users.filter(function (u) { return isPlaceholderEmail_(u.Email); })[0];
  if (placeholder) {
    updateObject_(SHEETS.USERS, 'UserID', placeholder.UserID, {
      Email: email,
      Role: 'Admin',
      Status: 'Active'
    });
    return;
  }
  if (hasRealAdmin_(users)) return;

  appendObject_(SHEETS.USERS, {
    UserID: nextSequenceId_(SHEETS.USERS, 'UserID', 'U', 3),
    Name: 'ผู้ดูแลระบบ',
    Email: email,
    Role: 'Admin',
    Department: splitList_(DEFAULT_SETTINGS.DEPARTMENTS)[0],
    Phone: '',
    Status: 'Active'
  });
}

/* =========================================================================
 * 5. Pure business rules — no SpreadsheetApp / Session / Utilities calls
 *    (Utilities is only used by the token helper, with a Node fallback)
 * ========================================================================= */

/** Convert a YYYY-MM-DD + HH:MM pair to epoch milliseconds (UTC-based, tz-safe). */
function toMillis_(dateStr, timeStr) {
  var d = String(dateStr || '').slice(0, 10);
  var t = String(timeStr || '00:00').slice(0, 5);
  var dp = d.split('-').map(Number);
  var tp = t.split(':').map(Number);
  if (dp.length !== 3 || !dp[0] || isNaN(dp[1]) || isNaN(dp[2])) return NaN;
  var hh = isNaN(tp[0]) ? 0 : tp[0];
  var mm = isNaN(tp[1]) ? 0 : tp[1];
  return Date.UTC(dp[0], dp[1] - 1, dp[2], hh, mm, 0, 0);
}

/** True when [aStart, aEnd) and [bStart, bEnd) overlap. Touching ends do not. */
function overlaps(aStart, aEnd, bStart, bEnd) {
  if ([aStart, aEnd, bStart, bEnd].some(function (n) { return typeof n !== 'number' || isNaN(n); })) {
    return false;
  }
  return aStart < bEnd && bStart < aEnd;
}

function bookingStartMs_(b) {
  return toMillis_(b.StartDate, b.StartTime);
}

function bookingEndMs_(b) {
  return toMillis_(b.EndDate, b.EndTime);
}

/** True when a resource already has an active trip overlapping the window. */
function hasConflict_(bookings, key, id, startMs, endMs, excludeId) {
  var target = String(id || '');
  if (!target) return true;
  return (bookings || []).some(function (b) {
    if (String(b.BookingID || '') === String(excludeId || '')) return false;
    if (ACTIVE_STATUSES.indexOf(String(b.Status)) < 0) return false;
    if (String(b[key] || '') !== target) return false;
    return overlaps(startMs, endMs, bookingStartMs_(b), bookingEndMs_(b));
  });
}

/** Next BK-YYYYMM-#### id for the request month. */
function generateBookingId(requestDate, existingIds, prefix) {
  var pk = String(prefix || 'BK');
  var ym = String(requestDate || '').slice(0, 7).replace('-', '');
  if (!/^\d{6}$/.test(ym)) throw new Error('รูปแบบวันที่ไม่ถูกต้อง: ' + requestDate);
  var re = new RegExp('^' + pk + '-' + ym + '-(\\d{4})$');
  var max = 0;
  (existingIds || []).forEach(function (id) {
    var m = re.exec(String(id || ''));
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  var seq = String(max + 1);
  while (seq.length < 4) seq = '0' + seq;
  return pk + '-' + ym + '-' + seq;
}

/**
 * Pick the smallest-capacity available vehicle of the requested type that fits
 * the passenger count and has no conflict. Returns null when none is free.
 */
function pickVehicle(vehicles, bookings, req, excludeId) {
  var start = toMillis_(req.StartDate, req.StartTime);
  var end = toMillis_(req.EndDate, req.EndTime);
  var pax = parseInt(req.Passengers, 10) || 0;
  var candidates = (vehicles || []).filter(function (v) {
    if (String(v.Status) !== 'Available') return false;
    if (String(v.VehicleType) !== String(req.VehicleType)) return false;
    if ((parseInt(v.Capacity, 10) || 0) < pax) return false;
    return !hasConflict_(bookings, 'VehicleID', v.VehicleID, start, end, excludeId);
  });
  candidates.sort(function (a, b) {
    var d = (parseInt(a.Capacity, 10) || 0) - (parseInt(b.Capacity, 10) || 0);
    if (d !== 0) return d;
    return String(a.VehicleID).localeCompare(String(b.VehicleID));
  });
  return candidates.length ? candidates[0] : null;
}

/** Pick the lowest-ID available driver with no conflict. */
function pickDriver(drivers, bookings, req, excludeId) {
  var start = toMillis_(req.StartDate, req.StartTime);
  var end = toMillis_(req.EndDate, req.EndTime);
  var candidates = (drivers || []).filter(function (d) {
    if (String(d.Status) !== 'Available') return false;
    return !hasConflict_(bookings, 'DriverID', d.DriverID, start, end, excludeId);
  });
  candidates.sort(function (a, b) {
    return String(a.DriverID).localeCompare(String(b.DriverID));
  });
  return candidates.length ? candidates[0] : null;
}

var FIELD_LABELS = {
  RequestDate: 'วันที่ยื่นคำขอ',
  Requester: 'ชื่อผู้ขอใช้รถ',
  Department: 'กลุ่มงาน / ฝ่าย',
  Phone: 'เบอร์โทรศัพท์',
  Purpose: 'วัตถุประสงค์การเดินทาง',
  Destination: 'สถานที่ปลายทาง',
  Province: 'จังหวัด',
  StartDate: 'วันที่เดินทาง',
  StartTime: 'เวลาออกเดินทาง',
  EndDate: 'วันที่กลับ',
  EndTime: 'เวลากลับ',
  Passengers: 'จำนวนผู้โดยสาร',
  VehicleType: 'ประเภทรถที่ต้องการ'
};

/** Returns an array of Thai validation messages (empty = valid). */
function validateBooking(input, opts) {
  opts = opts || {};
  var data = input || {};
  var errors = [];
  Object.keys(FIELD_LABELS).forEach(function (key) {
    var v = data[key];
    if (v === undefined || v === null || String(v).trim() === '') {
      errors.push('กรุณากรอก' + FIELD_LABELS[key]);
    }
  });
  var pax = parseInt(data.Passengers, 10);
  if (!(pax >= 1)) errors.push('จำนวนผู้โดยสารต้องอย่างน้อย 1 คน');
  if (data.StartDate && data.StartTime && data.EndDate && data.EndTime) {
    var start = toMillis_(data.StartDate, data.StartTime);
    var end = toMillis_(data.EndDate, data.EndTime);
    if (!isNaN(start) && !isNaN(end) && start >= end) {
      errors.push('วันและเวลาสิ้นสุดต้องอยู่หลังวันและเวลาเริ่มต้น');
    }
  }
  if (opts.today && data.StartDate && String(data.StartDate).slice(0, 10) < String(opts.today)) {
    errors.push('ไม่สามารถจองย้อนหลังได้');
  }
  if (opts.departments && opts.departments.length && data.Department &&
      opts.departments.indexOf(String(data.Department)) < 0) {
    errors.push('หน่วยงานไม่อยู่ในรายการที่กำหนด');
  }
  if (data.VehicleType && ENUMS.VEHICLE_TYPES.indexOf(String(data.VehicleType)) < 0) {
    errors.push('ประเภทรถไม่ถูกต้อง');
  }
  return errors;
}

/** Legal status transitions, independent of department scoping. */
function canTransition(from, to, role, ctx) {
  ctx = ctx || {};
  if (!from || !to || from === to) return false;
  if (from === STATUS.PENDING) {
    if (to === STATUS.APPROVED || to === STATUS.REJECTED) {
      return role === 'Admin' || role === 'Manager';
    }
    if (to === STATUS.CANCELLED) {
      return role === 'Admin' || !!ctx.isOwner;
    }
    return false;
  }
  if (from === STATUS.APPROVED) {
    if (to === STATUS.IN_PROGRESS) {
      return role === 'Admin' || !!ctx.isAssignedDriver;
    }
    if (to === STATUS.CANCELLED) {
      return role === 'Admin' || (!!ctx.isOwner && !!ctx.beforeStart);
    }
    return false;
  }
  if (from === STATUS.IN_PROGRESS) {
    if (to === STATUS.COMPLETED) {
      return role === 'Admin' || !!ctx.isAssignedDriver;
    }
    if (to === STATUS.CANCELLED) {
      return role === 'Admin';
    }
    return false;
  }
  return false;
}

/** Editing is allowed only while Pending, by owner / dept manager / admin. */
function canEdit(status, role, isOwner, inScope) {
  // Admins correct any record; everyone else only while it is still Pending.
  if (role === 'Admin') return true;
  if (status !== STATUS.PENDING) return false;
  if (role === 'Manager' && inScope) return true;
  return !!isOwner;
}

/** Cancellation rules. startMs/nowMs are epoch millis. */
function canCancel(status, role, isOwner, startMs, nowMs) {
  if (status === STATUS.COMPLETED || status === STATUS.REJECTED || status === STATUS.CANCELLED) {
    return false;
  }
  if (role === 'Admin') return true;
  if (status !== STATUS.PENDING && status !== STATUS.APPROVED) return false;
  if (!isOwner) return false;
  return nowMs < startMs;
}

/** Visibility: admin all, manager department, driver assigned, user own. */
function canViewBooking_(user, booking, driverIdForEmail) {
  if (!user || !booking) return false;
  if (user.Role === 'Admin') return true;
  if (user.Role === 'Manager') return String(booking.Department) === String(user.Department);
  if (user.Role === 'Driver') return String(booking.DriverID) === String(driverIdForEmail || '');
  return String(booking.CreatedBy || '').toLowerCase() === String(user.Email || '').toLowerCase();
}

/** HMAC-SHA256 hex; uses Apps Script Utilities when present, Node crypto otherwise. */
function hmacHex_(text, secret) {
  if (typeof Utilities !== 'undefined' && Utilities.computeHmacSha256Signature) {
    var bytes = Utilities.computeHmacSha256Signature(String(text), String(secret));
    return bytes.map(function (b) {
      return ((b & 0xff) + 0x100).toString(16).slice(1);
    }).join('');
  }
  var crypto = require('crypto');
  return crypto.createHmac('sha256', String(secret)).update(String(text)).digest('hex');
}

function signToken(bookingId, secret) {
  return String(bookingId) + '.' + hmacHex_(String(bookingId), String(secret));
}

/** Returns the booking id when the signature is valid, otherwise null. */
function verifyToken(token, secret) {
  var parts = String(token || '').split('.');
  if (parts.length !== 2) return null;
  var expected = hmacHex_(parts[0], String(secret));
  if (expected !== parts[1]) return null;
  return parts[0];
}

/* =========================================================================
 * 6. Booking services
 * ========================================================================= */

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function driverIdForEmail_(email) {
  var target = String(email || '').toLowerCase();
  var drivers = readObjects_(SHEETS.DRIVERS);
  for (var i = 0; i < drivers.length; i++) {
    if (String(drivers[i].Email || '').toLowerCase() === target) return String(drivers[i].DriverID || '');
  }
  return '';
}

function scopedBookings_(user, bookings) {
  return bookings.filter(function (b) {
    return canViewBooking_(user, b, user.Role === 'Driver' ? driverIdForEmail_(user.Email) : '');
  });
}

function listBookings(filters) {
  var session = requireSession_();
  var f = filters || {};
  var rows = readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_);
  rows = scopedBookings_(session.user, rows);
  if (f.status) rows = rows.filter(function (b) { return b.Status === f.status; });
  if (f.department) rows = rows.filter(function (b) { return b.Department === f.department; });
  if (f.from) rows = rows.filter(function (b) { return b.StartDate >= f.from; });
  if (f.to) rows = rows.filter(function (b) { return b.StartDate <= f.to; });
  if (f.q) {
    var q = String(f.q).toLowerCase();
    rows = rows.filter(function (b) {
      return [b.BookingID, b.Requester, b.Destination, b.Purpose, b.Department]
        .join(' ').toLowerCase().indexOf(q) >= 0;
    });
  }
  rows.sort(function (a, b) {
    if (a.RequestDate !== b.RequestDate) return a.RequestDate < b.RequestDate ? 1 : -1;
    return String(b.BookingID).localeCompare(String(a.BookingID));
  });
  return rows;
}

function bookingContext_(session, booking) {
  var role = session.user.Role;
  var isOwner = String(booking.CreatedBy || '').toLowerCase() === String(session.user.Email || '').toLowerCase();
  var inScope = role === 'Admin' || (role === 'Manager' && booking.Department === session.user.Department);
  var isAssignedDriver = role === 'Driver' && driverIdForEmail_(session.user.Email) === String(booking.DriverID);
  var beforeStart = Date.now() < bookingStartMs_(booking);
  return {
    role: role,
    isOwner: isOwner,
    inScope: inScope,
    isAssignedDriver: isAssignedDriver,
    beforeStart: beforeStart
  };
}

function getBookingDetail(id) {
  var session = requireSession_();
  var row = findObject_(SHEETS.BOOKINGS, 'BookingID', id);
  if (!row) throw new Error('ไม่พบรายการจอง ' + id);
  var booking = normalizeBooking_(row);
  if (!canViewBooking_(session.user, booking, driverIdForEmail_(session.user.Email))) {
    throw new Error('ไม่มีสิทธิ์ดูรายการนี้');
  }
  var ctx = bookingContext_(session, booking);
  var vehicle = booking.VehicleID ? findObject_(SHEETS.VEHICLES, 'VehicleID', booking.VehicleID) : null;
  var driver = booking.DriverID ? findObject_(SHEETS.DRIVERS, 'DriverID', booking.DriverID) : null;
  var statusUrl = '';
  if (booking.Status !== STATUS.PENDING) {
    try {
      var token = signToken(booking.BookingID, getQrSecret_());
      statusUrl = ScriptApp.getService().getUrl() + '?token=' + encodeURIComponent(token);
    } catch (e) {}
  }
  return {
    booking: booking,
    vehicle: vehicle,
    driver: driver,
    permissions: {
      edit: canEdit(booking.Status, ctx.role, ctx.isOwner, ctx.inScope),
      approve: (ctx.role === 'Admin' || ctx.inScope) && booking.Status === STATUS.PENDING,
      reject: (ctx.role === 'Admin' || ctx.inScope) && booking.Status === STATUS.PENDING,
      cancel: canCancel(booking.Status, ctx.role, ctx.isOwner, bookingStartMs_(booking), Date.now()),
      start: (ctx.role === 'Admin' || ctx.isAssignedDriver) && booking.Status === STATUS.APPROVED,
      complete: (ctx.role === 'Admin' || ctx.isAssignedDriver) && booking.Status === STATUS.IN_PROGRESS,
      reassign: ctx.role === 'Admin' && (booking.Status === STATUS.APPROVED || booking.Status === STATUS.IN_PROGRESS)
    },
    statusUrl: statusUrl
  };
}


/**
 * Admin-only status override. Applies the same side effects as the normal flow
 * (assignment on approval, timestamp on completion, reason on rejection) so a
 * hand-edited record cannot end up in an impossible state.
 */
function setBookingStatus(id, status, reason) {
  var session = requireRole_(['Admin']);
  var next = String(status || '');
  if (ENUMS.BOOKING_STATUS.indexOf(next) < 0) throw new Error('สถานะไม่ถูกต้อง');

  return withLock_(function () {
    var existing = readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_);
    var current = existing.filter(function (b) { return b.BookingID === String(id); })[0];
    if (!current) throw new Error('ไม่พบรายการจอง ' + id);
    var patch = { Status: next };

    if (next === STATUS.PENDING) {
      patch.VehicleID = ''; patch.DriverID = ''; patch.ApprovedBy = '';
      patch.ApprovedAt = ''; patch.RejectReason = ''; patch.AssignedAt = ''; patch.CompletedAt = '';
    } else if (next === STATUS.APPROVED) {
      var req = {
        VehicleType: current.VehicleType, Passengers: current.Passengers,
        StartDate: current.StartDate, StartTime: current.StartTime,
        EndDate: current.EndDate, EndTime: current.EndTime
      };
      var others = existing.filter(function (b) { return b.BookingID !== current.BookingID; });
      var vehicle = current.VehicleID
        ? { VehicleID: current.VehicleID }
        : pickVehicle(readObjects_(SHEETS.VEHICLES), others, req);
      var driver = current.DriverID
        ? { DriverID: current.DriverID }
        : pickDriver(readObjects_(SHEETS.DRIVERS), others, req);
      if (!vehicle || !driver) throw new Error('ไม่มีรถหรือพนักงานขับรถว่างในช่วงเวลาที่ขอ');
      patch.VehicleID = vehicle.VehicleID;
      patch.DriverID = driver.DriverID;
      patch.ApprovedBy = session.user.Email || session.user.Username;
      patch.ApprovedAt = nowStamp_();
      patch.AssignedAt = nowStamp_();
      patch.RejectReason = '';
      patch.CompletedAt = '';
    } else if (next === STATUS.REJECTED) {
      if (!String(reason || '').trim()) throw new Error('กรุณาระบุเหตุผลที่ไม่อนุมัติ');
      patch.RejectReason = String(reason).trim();
      patch.VehicleID = ''; patch.DriverID = ''; patch.AssignedAt = '';
    } else if (next === STATUS.COMPLETED) {
      patch.CompletedAt = nowStamp_();
    }

    updateObject_(SHEETS.BOOKINGS, 'BookingID', current.BookingID, patch);
    logAudit_(session.user.Email, session.user.Role, 'STATUS_OVERRIDE', 'Booking', current.BookingID,
      current.Status + ' -> ' + next);
    return getBookingDetail(current.BookingID);
  });
}

function saveBooking(payload) {
  var session = requireSession_();
  if (session.user.Role === 'Driver') throw new Error('พนักงานขับรถไม่สามารถสร้างหรือแก้ไขคำขอจอง');
  var data = payload || {};
  var settings = readSettings_();
  var departments = splitList_(settings.DEPARTMENTS);
  var prefix = settings.BOOKING_PREFIX || 'BK';
  var isEdit = !!data.BookingID;
  var errors = validateBooking(data, {
    today: isEdit ? '' : todayText_(),
    departments: departments
  });
  if (errors.length) throw new Error(errors.join('\n'));

  return withLock_(function () {
    var existing = readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_);
    if (isEdit) {
      var current = existing.filter(function (b) { return b.BookingID === data.BookingID; })[0];
      if (!current) throw new Error('ไม่พบรายการจอง ' + data.BookingID);
      var ctx = bookingContext_(session, current);
      if (!canEdit(current.Status, ctx.role, ctx.isOwner, ctx.inScope)) {
        throw new Error('แก้ไขได้เฉพาะรายการที่รออนุมัติ (ผู้ดูแลระบบแก้ไขได้ทุกสถานะ)');
      }
      if (session.user.Role === 'Manager' && current.Department !== session.user.Department) {
        throw new Error('ไม่สามารถแก้ไขรายการของหน่วยงานอื่น');
      }
      var patch = {
        RequestDate: dateText_(data.RequestDate || current.RequestDate),
        Requester: data.Requester,
        Department: data.Department,
        Phone: data.Phone,
        Purpose: data.Purpose,
        Destination: data.Destination,
        Province: data.Province,
        StartDate: dateText_(data.StartDate),
        StartTime: timeText_(data.StartTime),
        EndDate: dateText_(data.EndDate),
        EndTime: timeText_(data.EndTime),
        Passengers: parseInt(data.Passengers, 10) || 0,
        VehicleType: data.VehicleType,
        Notes: data.Notes || ''
      };
      if (data.Attachment && data.Attachment.data) {
        patch.AttachmentURL = uploadAttachment_(current.BookingID, data.Attachment);
      }

      // If the trip window, vehicle type or headcount moved on an already
      // assigned booking, the old vehicle/driver may no longer fit. Re-run the
      // same rules the approval path uses instead of leaving a broken pairing.
      var reassign = String(current.VehicleType) !== String(patch.VehicleType) ||
        Number(current.Passengers) !== Number(patch.Passengers) ||
        bookingStartMs_(current) !== toMillis_(patch.StartDate, patch.StartTime) ||
        bookingEndMs_(current) !== toMillis_(patch.EndDate, patch.EndTime);
      if (reassign && (current.Status === STATUS.APPROVED || current.Status === STATUS.IN_PROGRESS)) {
        var reassignReq = {
          VehicleType: patch.VehicleType, Passengers: patch.Passengers,
          StartDate: patch.StartDate, StartTime: patch.StartTime,
          EndDate: patch.EndDate, EndTime: patch.EndTime
        };
        var others = existing.filter(function (b) { return b.BookingID !== current.BookingID; });
        var newVehicle = pickVehicle(readObjects_(SHEETS.VEHICLES), others, reassignReq);
        var newDriver = pickDriver(readObjects_(SHEETS.DRIVERS), others, reassignReq);
        if (!newVehicle || !newDriver) {
          throw new Error('ไม่มีรถหรือพนักงานขับรถว่างในช่วงเวลาใหม่ กรุณาเลือกช่วงอื่น');
        }
        patch.VehicleID = newVehicle.VehicleID;
        patch.DriverID = newDriver.DriverID;
        patch.AssignedAt = nowStamp_();
      }
      updateObject_(SHEETS.BOOKINGS, 'BookingID', current.BookingID, patch);
      logAudit_(session.user.Email, session.user.Role, 'EDIT_BOOKING', 'Booking', current.BookingID, '');
      return getBookingDetail(current.BookingID);
    }

    var bookingId = generateBookingId(
      dateText_(data.RequestDate || todayText_()),
      existing.map(function (b) { return b.BookingID; }),
      prefix
    );
    if (session.user.Role === 'Manager' && data.Department !== session.user.Department) {
      throw new Error('ผู้จัดการฝ่ายสามารถสร้างคำขอของหน่วยงานตนเองเท่านั้น');
    }
    var record = {
      BookingID: bookingId,
      RequestDate: dateText_(data.RequestDate || todayText_()),
      Requester: data.Requester,
      Department: data.Department,
      Phone: data.Phone,
      Purpose: data.Purpose,
      Destination: data.Destination,
      Province: data.Province,
      StartDate: dateText_(data.StartDate),
      StartTime: timeText_(data.StartTime),
      EndDate: dateText_(data.EndDate),
      EndTime: timeText_(data.EndTime),
      Passengers: parseInt(data.Passengers, 10) || 0,
      VehicleType: data.VehicleType,
      AttachmentURL: '',
      Notes: data.Notes || '',
      Status: STATUS.PENDING,
      VehicleID: '',
      DriverID: '',
      ApprovedBy: '',
      ApprovedAt: '',
      RejectReason: '',
      AssignedAt: '',
      CompletedAt: '',
      CreatedBy: session.user.Email
    };
    if (data.Attachment && data.Attachment.data) {
      record.AttachmentURL = uploadAttachment_(bookingId, data.Attachment);
    }
    appendObject_(SHEETS.BOOKINGS, record);
    logAudit_(session.user.Email, session.user.Role, 'CREATE_BOOKING', 'Booking', bookingId,
      data.Department + ' / ' + data.Destination);
    notifyNewBooking_(normalizeBooking_(record));
    return getBookingDetail(bookingId);
  });
}

function approveBooking(id) {
  var session = requireSession_();
  if (session.user.Role !== 'Admin' && session.user.Role !== 'Manager') {
    throw new Error('ไม่มีสิทธิ์อนุมัติ');
  }
  return withLock_(function () {
    var bookings = readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_);
    var booking = bookings.filter(function (b) { return b.BookingID === id; })[0];
    if (!booking) throw new Error('ไม่พบรายการจอง ' + id);
    if (booking.Status !== STATUS.PENDING) throw new Error('รายการนี้ไม่ได้อยู่ในสถานะรออนุมัติ');
    if (session.user.Role === 'Manager' && booking.Department !== session.user.Department) {
      throw new Error('ผู้จัดการฝ่ายอนุมัติได้เฉพาะคำขอของหน่วยงานตนเอง');
    }
    var vehicles = readObjects_(SHEETS.VEHICLES);
    var drivers = readObjects_(SHEETS.DRIVERS);
    var vehicle = pickVehicle(vehicles, bookings, booking, booking.BookingID);
    var driver = pickDriver(drivers, bookings, booking, booking.BookingID);
    var stamp = nowStamp_();
    if (!vehicle || !driver) {
      var reason = 'ไม่มีรถหรือพนักงานขับรถว่างในช่วงเวลาที่ขอ';
      updateObject_(SHEETS.BOOKINGS, 'BookingID', id, {
        Status: STATUS.REJECTED,
        ApprovedBy: session.user.Email,
        ApprovedAt: stamp,
        RejectReason: reason
      });
      logAudit_(session.user.Email, session.user.Role, 'AUTO_REJECT', 'Booking', id, reason);
      notifyBookingUpdate_(id, 'REJECTED', reason);
      return { ok: true, rejected: true, reason: reason };
    }
    updateObject_(SHEETS.BOOKINGS, 'BookingID', id, {
      Status: STATUS.APPROVED,
      VehicleID: vehicle.VehicleID,
      DriverID: driver.DriverID,
      ApprovedBy: session.user.Email,
      ApprovedAt: stamp,
      AssignedAt: stamp,
      RejectReason: ''
    });
    logAudit_(session.user.Email, session.user.Role, 'APPROVE', 'Booking', id,
      vehicle.VehicleID + ' / ' + driver.DriverID);
    logAudit_('system', 'System', 'AUTO_ASSIGN', 'Booking', id,
      vehicle.VehicleID + ' / ' + driver.DriverID);
    notifyBookingUpdate_(id, 'APPROVED', '');
    return { ok: true, rejected: false, vehicle: vehicle, driver: driver };
  });
}

function rejectBooking(id, reason) {
  var session = requireRole_(['Admin', 'Manager']);
  var why = String(reason || '').trim();
  if (!why) throw new Error('กรุณาระบุเหตุผลที่ไม่อนุมัติ');
  return withLock_(function () {
    var row = findObject_(SHEETS.BOOKINGS, 'BookingID', id);
    if (!row) throw new Error('ไม่พบรายการจอง ' + id);
    var booking = normalizeBooking_(row);
    if (booking.Status !== STATUS.PENDING) throw new Error('รายการนี้ไม่ได้อยู่ในสถานะรออนุมัติ');
    if (session.user.Role === 'Manager' && booking.Department !== session.user.Department) {
      throw new Error('ผู้จัดการฝ่ายอนุมัติได้เฉพาะคำขอของหน่วยงานตนเอง');
    }
    updateObject_(SHEETS.BOOKINGS, 'BookingID', id, {
      Status: STATUS.REJECTED,
      ApprovedBy: session.user.Email,
      ApprovedAt: nowStamp_(),
      RejectReason: why
    });
    logAudit_(session.user.Email, session.user.Role, 'REJECT', 'Booking', id, why);
    notifyBookingUpdate_(id, 'REJECTED', why);
    return { ok: true };
  });
}

function cancelBooking(id) {
  var session = requireSession_();
  return withLock_(function () {
    var row = findObject_(SHEETS.BOOKINGS, 'BookingID', id);
    if (!row) throw new Error('ไม่พบรายการจอง ' + id);
    var booking = normalizeBooking_(row);
    var ctx = bookingContext_(session, booking);
    if (!canCancel(booking.Status, ctx.role, ctx.isOwner, bookingStartMs_(booking), Date.now())) {
      throw new Error('ไม่สามารถยกเลิกรายการนี้ได้ (อาจเลยเวลาเดินทางหรือสถานะสุดท้ายแล้ว)');
    }
    if (ctx.role === 'Driver') throw new Error('ไม่มีสิทธิ์ยกเลิก');
    updateObject_(SHEETS.BOOKINGS, 'BookingID', id, { Status: STATUS.CANCELLED });
    logAudit_(session.user.Email, session.user.Role, 'CANCEL', 'Booking', id, '');
    notifyBookingUpdate_(id, 'CANCELLED', '');
    return { ok: true };
  });
}

function startTrip(id) {
  var session = requireSession_();
  return withLock_(function () {
    var row = findObject_(SHEETS.BOOKINGS, 'BookingID', id);
    if (!row) throw new Error('ไม่พบรายการจอง ' + id);
    var booking = normalizeBooking_(row);
    var ctx = bookingContext_(session, booking);
    if (!canTransition(booking.Status, STATUS.IN_PROGRESS, ctx.role, ctx)) {
      throw new Error('ไม่สามารถเริ่มเดินทางได้ในสถานะนี้');
    }
    updateObject_(SHEETS.BOOKINGS, 'BookingID', id, { Status: STATUS.IN_PROGRESS });
    logAudit_(session.user.Email, session.user.Role, 'START_TRIP', 'Booking', id, '');
    notifyBookingUpdate_(id, 'IN_PROGRESS', '');
    return { ok: true };
  });
}

function completeTrip(id) {
  var session = requireSession_();
  return withLock_(function () {
    var row = findObject_(SHEETS.BOOKINGS, 'BookingID', id);
    if (!row) throw new Error('ไม่พบรายการจอง ' + id);
    var booking = normalizeBooking_(row);
    var ctx = bookingContext_(session, booking);
    if (!canTransition(booking.Status, STATUS.COMPLETED, ctx.role, ctx)) {
      throw new Error('ไม่สามารถปิดงานได้ในสถานะนี้');
    }
    updateObject_(SHEETS.BOOKINGS, 'BookingID', id, {
      Status: STATUS.COMPLETED,
      CompletedAt: nowStamp_()
    });
    logAudit_(session.user.Email, session.user.Role, 'COMPLETE_TRIP', 'Booking', id, '');
    notifyBookingUpdate_(id, 'COMPLETED', '');
    return { ok: true };
  });
}

function reassignBooking(id, vehicleId, driverId) {
  var session = requireRole_(['Admin']);
  return withLock_(function () {
    var bookings = readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_);
    var booking = bookings.filter(function (b) { return b.BookingID === id; })[0];
    if (!booking) throw new Error('ไม่พบรายการจอง ' + id);
    if (booking.Status !== STATUS.APPROVED && booking.Status !== STATUS.IN_PROGRESS) {
      throw new Error('มอบหมายใหม่ได้เฉพาะรายการที่อนุมัติแล้ว');
    }
    var vehicle = findObject_(SHEETS.VEHICLES, 'VehicleID', vehicleId);
    var driver = findObject_(SHEETS.DRIVERS, 'DriverID', driverId);
    if (!vehicle) throw new Error('ไม่พบรถ ' + vehicleId);
    if (!driver) throw new Error('ไม่พบพนักงานขับรถ ' + driverId);
    if (hasConflict_(bookings, 'VehicleID', vehicleId, bookingStartMs_(booking), bookingEndMs_(booking), id)) {
      throw new Error('รถคันนี้ถูกใช้งานในช่วงเวลาดังกล่าว');
    }
    if (hasConflict_(bookings, 'DriverID', driverId, bookingStartMs_(booking), bookingEndMs_(booking), id)) {
      throw new Error('พนักงานขับรถคนนี้ถูกใช้งานในช่วงเวลาดังกล่าว');
    }
    updateObject_(SHEETS.BOOKINGS, 'BookingID', id, {
      VehicleID: vehicleId,
      DriverID: driverId,
      AssignedAt: nowStamp_()
    });
    logAudit_(session.user.Email, session.user.Role, 'REASSIGN', 'Booking', id, vehicleId + ' / ' + driverId);
    return { ok: true };
  });
}

function uploadAttachment_(bookingId, file) {
  if (!file || !file.data) return '';
  var settings = readSettings_();
  if (!settings.DRIVE_ROOT_FOLDER_ID) throw new Error('ยังไม่ได้ตั้งค่า DRIVE_ROOT_FOLDER_ID ใน Settings');
  var allowed = ['application/pdf', 'image/jpeg', 'image/png'];
  if (allowed.indexOf(String(file.mimeType)) < 0) throw new Error('รับเฉพาะไฟล์ PDF, JPG หรือ PNG');
  var bytes = Utilities.base64Decode(String(file.data));
  if (bytes.length > APP.maxAttachmentBytes) throw new Error('ไฟล์ต้องมีขนาดไม่เกิน 20MB');
  var root = DriveApp.getFolderById(settings.DRIVE_ROOT_FOLDER_ID);
  var folder = getOrCreateFolder_(root, String(bookingId));
  var blob = Utilities.newBlob(bytes, String(file.mimeType), String(file.name || 'attachment'));
  var created = folder.createFile(blob);
  return created.getUrl();
}

function getOrCreateFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent.createFolder(name);
}

/* =========================================================================
 * 7. Master data services
 * ========================================================================= */

function listVehicles() {
  requireSession_();
  return readObjects_(SHEETS.VEHICLES).map(function (v) {
    return {
      VehicleID: String(v.VehicleID || ''),
      LicensePlate: String(v.LicensePlate || ''),
      VehicleType: String(v.VehicleType || ''),
      Capacity: Number(v.Capacity || 0),
      Status: String(v.Status || ''),
      PhotoURL: String(v.PhotoURL || ''),
      Notes: String(v.Notes || '')
    };
  });
}

function saveVehicle(vehicle) {
  var session = requireRole_(['Admin']);
  var v = vehicle || {};
  var errors = [];
  if (!v.LicensePlate) errors.push('กรุณากรอกทะเบียนรถ');
  if (ENUMS.VEHICLE_TYPES.indexOf(String(v.VehicleType)) < 0) errors.push('ประเภทรถไม่ถูกต้อง');
  if (!(parseInt(v.Capacity, 10) >= 1)) errors.push('จำนวนที่นั่งต้องอย่างน้อย 1');
  if (ENUMS.VEHICLE_STATUS.indexOf(String(v.Status)) < 0) errors.push('สถานะรถไม่ถูกต้อง');
  if (errors.length) throw new Error(errors.join('\n'));
  var id = String(v.VehicleID || '').trim();
  if (id) {
    if (!findObject_(SHEETS.VEHICLES, 'VehicleID', id)) throw new Error('ไม่พบรถ ' + id);
    updateObject_(SHEETS.VEHICLES, 'VehicleID', id, {
      LicensePlate: v.LicensePlate,
      VehicleType: v.VehicleType,
      Capacity: parseInt(v.Capacity, 10),
      Status: v.Status,
      PhotoURL: v.PhotoURL || '',
      Notes: v.Notes || ''
    });
    logAudit_(session.user.Email, session.user.Role, 'VEHICLE_UPDATE', 'Vehicle', id, v.LicensePlate);
    return { ok: true, VehicleID: id };
  }
  return withLock_(function () {
    id = nextSequenceId_(SHEETS.VEHICLES, 'VehicleID', 'V', 3);
    appendObject_(SHEETS.VEHICLES, {
      VehicleID: id,
      LicensePlate: v.LicensePlate,
      VehicleType: v.VehicleType,
      Capacity: parseInt(v.Capacity, 10),
      Status: v.Status,
      PhotoURL: v.PhotoURL || '',
      Notes: v.Notes || ''
    });
    logAudit_(session.user.Email, session.user.Role, 'VEHICLE_CREATE', 'Vehicle', id, v.LicensePlate);
    return { ok: true, VehicleID: id };
  });
}

function deleteVehicle(id) {
  var session = requireRole_(['Admin']);
  var active = readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_).filter(function (b) {
    return String(b.VehicleID) === String(id) && ACTIVE_STATUSES.indexOf(String(b.Status)) >= 0;
  });
  if (active.length) throw new Error('ลบไม่ได้: รถคันนี้มีรายการจองที่ยังไม่เสร็จสิ้น');
  deleteRow_(SHEETS.VEHICLES, 'VehicleID', id);
  logAudit_(session.user.Email, session.user.Role, 'VEHICLE_DELETE', 'Vehicle', id, '');
  return { ok: true };
}

function listDrivers() {
  requireRole_(['Admin', 'Manager']);
  return readObjects_(SHEETS.DRIVERS).map(function (d) {
    return {
      DriverID: String(d.DriverID || ''),
      DriverName: String(d.DriverName || ''),
      Phone: String(d.Phone || ''),
      LicenseType: String(d.LicenseType || ''),
      Status: String(d.Status || ''),
      Email: String(d.Email || '')
    };
  });
}

function saveDriver(driver) {
  var session = requireRole_(['Admin']);
  var d = driver || {};
  var errors = [];
  if (!d.DriverName) errors.push('กรุณากรอกชื่อพนักงานขับรถ');
  if (ENUMS.DRIVER_STATUS.indexOf(String(d.Status)) < 0) errors.push('สถานะพนักงานขับรถไม่ถูกต้อง');
  if (d.Email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(d.Email))) errors.push('อีเมลไม่ถูกต้อง');
  if (errors.length) throw new Error(errors.join('\n'));
  var id = String(d.DriverID || '').trim();
  if (id) {
    if (!findObject_(SHEETS.DRIVERS, 'DriverID', id)) throw new Error('ไม่พบพนักงานขับรถ ' + id);
    updateObject_(SHEETS.DRIVERS, 'DriverID', id, {
      DriverName: d.DriverName,
      Phone: d.Phone || '',
      LicenseType: d.LicenseType || '',
      Status: d.Status,
      Email: String(d.Email || '').toLowerCase()
    });
    logAudit_(session.user.Email, session.user.Role, 'DRIVER_UPDATE', 'Driver', id, d.DriverName);
    return { ok: true, DriverID: id };
  }
  return withLock_(function () {
    id = nextSequenceId_(SHEETS.DRIVERS, 'DriverID', 'D', 3);
    appendObject_(SHEETS.DRIVERS, {
      DriverID: id,
      DriverName: d.DriverName,
      Phone: d.Phone || '',
      LicenseType: d.LicenseType || '',
      Status: d.Status,
      Email: String(d.Email || '').toLowerCase()
    });
    logAudit_(session.user.Email, session.user.Role, 'DRIVER_CREATE', 'Driver', id, d.DriverName);
    return { ok: true, DriverID: id };
  });
}

function deleteDriver(id) {
  var session = requireRole_(['Admin']);
  var active = readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_).filter(function (b) {
    return String(b.DriverID) === String(id) && ACTIVE_STATUSES.indexOf(String(b.Status)) >= 0;
  });
  if (active.length) throw new Error('ลบไม่ได้: พนักงานขับรถคนนี้มีรายการจองที่ยังไม่เสร็จสิ้น');
  deleteRow_(SHEETS.DRIVERS, 'DriverID', id);
  logAudit_(session.user.Email, session.user.Role, 'DRIVER_DELETE', 'Driver', id, '');
  return { ok: true };
}

function listUsers() {
  requireRole_(['Admin']);
  return readObjects_(SHEETS.USERS).map(publicUser_);
}

function saveUser(user) {
  var session = requireRole_(['Admin']);
  var u = user || {};
  var email = String(u.Email || '').trim().toLowerCase();
  var errors = [];
  if (!u.Name) errors.push('กรุณากรอกชื่อ');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) errors.push('อีเมลไม่ถูกต้อง');
  if (ENUMS.ROLES.indexOf(String(u.Role)) < 0) errors.push('สิทธิ์ไม่ถูกต้อง');
  if (ENUMS.USER_STATUS.indexOf(String(u.Status)) < 0) errors.push('สถานะไม่ถูกต้อง');
  if (errors.length) throw new Error(errors.join('\n'));

  var existing = readObjects_(SHEETS.USERS);
  var id = String(u.UserID || '').trim();
  var duplicate = existing.filter(function (row) {
    return String(row.Email || '').toLowerCase() === email && String(row.UserID) !== id;
  });
  if (duplicate.length) throw new Error('อีเมลนี้มีอยู่ในระบบแล้ว');

  var username = String(u.Username || '').trim().toLowerCase();
  if (username && !AUTH.USERNAME_RE.test(username)) {
    throw new Error('ชื่อผู้ใช้ต้องเป็น a-z 0-9 . _ - ยาว 3-32 ตัว');
  }
  if (username && existing.some(function (row) {
    return String(row.Username || '').toLowerCase() === username && String(row.UserID) !== id;
  })) throw new Error('ชื่อผู้ใช้นี้ถูกใช้แล้ว');
  if (!id && !username) throw new Error('กรุณาตั้งชื่อผู้ใช้สำหรับเข้าสู่ระบบ');
  if (!id && !u.Password) throw new Error('กรุณาตั้งรหัสผ่านสำหรับเข้าสู่ระบบ');
  if (u.Password && String(u.Password).length < AUTH.MIN_PASSWORD) {
    throw new Error('รหัสผ่านต้องมีอย่างน้อย ' + AUTH.MIN_PASSWORD + ' ตัวอักษร');
  }

  if (id) {
    var current = existing.filter(function (row) { return String(row.UserID) === id; })[0];
    if (!current) throw new Error('ไม่พบผู้ใช้ ' + id);
    if (String(current.Role) === 'Admin' && String(u.Role) !== 'Admin' && countActiveAdmins_(existing, id) === 0) {
      throw new Error('ต้องมีผู้ดูแลระบบที่ใช้งานได้อย่างน้อย 1 คน');
    }
    if (id === String(session.user.UserID) && String(u.Status) !== 'Active') {
      throw new Error('ไม่สามารถปิดการใช้งานบัญชีของตนเองได้');
    }
    var patch = {
      Name: u.Name,
      Email: email,
      Role: u.Role,
      Department: u.Department || '',
      Phone: u.Phone || '',
      Status: u.Status
    };
    if (username) patch.Username = username;
    if (u.Password) {
      var patchSalt = randomHex_(16);
      patch.Salt = patchSalt;
      patch.PasswordHash = hashPassword_(String(u.Password), patchSalt);
    }
    updateObject_(SHEETS.USERS, 'UserID', id, patch);
    logAudit_(session.user.Email, session.user.Role, 'USER_UPDATE', 'User', id, email);
    return { ok: true, UserID: id };
  }
  return withLock_(function () {
    id = nextSequenceId_(SHEETS.USERS, 'UserID', 'U', 3);
    var createSalt = randomHex_(16);
    appendObject_(SHEETS.USERS, {
      UserID: id,
      Name: u.Name,
      Email: email,
      Role: u.Role,
      Department: u.Department || '',
      Phone: u.Phone || '',
      Status: u.Status,
      Username: username,
      PasswordHash: hashPassword_(String(u.Password), createSalt),
      Salt: createSalt
    });
    logAudit_(session.user.Email, session.user.Role, 'USER_CREATE', 'User', id, email);
    return { ok: true, UserID: id };
  });
}

function deleteUser(id) {
  var session = requireRole_(['Admin']);
  var users = readObjects_(SHEETS.USERS);
  var current = users.filter(function (u) { return String(u.UserID) === String(id); })[0];
  if (!current) throw new Error('ไม่พบผู้ใช้ ' + id);
  if (String(current.UserID) === String(session.user.UserID)) throw new Error('ไม่สามารถลบบัญชีของตนเองได้');
  if (String(current.Role) === 'Admin' && countActiveAdmins_(users, id) === 0) {
    throw new Error('ต้องมีผู้ดูแลระบบที่ใช้งานได้อย่างน้อย 1 คน');
  }
  deleteRow_(SHEETS.USERS, 'UserID', id);
  logAudit_(session.user.Email, session.user.Role, 'USER_DELETE', 'User', id, String(current.Email));
  return { ok: true };
}

function countActiveAdmins_(users, excludeId) {
  return users.filter(function (u) {
    return String(u.Role) === 'Admin' && String(u.Status) === 'Active' && String(u.UserID) !== String(excludeId);
  }).length;
}

function deleteRow_(sheetName, idColumn, idValue) {
  var sh = getSheet_(sheetName);
  if (!sh) throw new Error('ไม่พบชีต ' + sheetName);
  var values = sh.getDataRange().getValues();
  var headers = values[0].map(String);
  var idIndex = headers.indexOf(idColumn);
  for (var r = 1; r < values.length; r++) {
    if (String(values[r][idIndex]) === String(idValue)) {
      sh.deleteRow(r + 1);
      SpreadsheetApp.flush();
      return true;
    }
  }
  throw new Error('ไม่พบข้อมูล ' + idValue);
}

/* =========================================================================
 * 8. Dashboard, calendar, reports
 * ========================================================================= */

var THAI_MONTHS = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];

function lastMonths_(count) {
  var out = [];
  var now = new Date();
  for (var i = count - 1; i >= 0; i--) {
    var d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    out.push(d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2));
  }
  return out;
}

function monthLabel_(ym) {
  var parts = String(ym).split('-');
  var m = parseInt(parts[1], 10);
  return THAI_MONTHS[Math.max(0, m - 1)] + ' ' + String(parts[0]).slice(2);
}

function tripDays_(b) {
  var diff = bookingEndMs_(b) - bookingStartMs_(b);
  if (!(diff > 0)) return 1;
  return Math.max(1, Math.ceil(diff / 86400000));
}

function getDashboard() {
  var session = requireSession_();
  var bookings = scopedBookings_(session.user, readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_));
  var vehicles = readObjects_(SHEETS.VEHICLES);
  var drivers = readObjects_(SHEETS.DRIVERS);
  var byStatus = function (st) {
    return bookings.filter(function (b) { return b.Status === st; }).length;
  };
  var counts = {
    total: bookings.length,
    pending: byStatus(STATUS.PENDING),
    approved: byStatus(STATUS.APPROVED),
    inProgress: byStatus(STATUS.IN_PROGRESS),
    completed: byStatus(STATUS.COMPLETED),
    rejected: byStatus(STATUS.REJECTED),
    cancelled: byStatus(STATUS.CANCELLED),
    vehicles: vehicles.length,
    availableVehicles: vehicles.filter(function (v) { return String(v.Status) === 'Available'; }).length,
    drivers: drivers.length,
    availableDrivers: drivers.filter(function (d) { return String(d.Status) === 'Available'; }).length
  };
  var monthly = lastMonths_(6).map(function (ym) {
    return {
      key: ym,
      label: monthLabel_(ym),
      count: bookings.filter(function (b) { return String(b.StartDate).slice(0, 7) === ym; }).length
    };
  });
  var deptMap = {};
  bookings.forEach(function (b) {
    var d = b.Department || 'ไม่ระบุ';
    deptMap[d] = (deptMap[d] || 0) + 1;
  });
  var byDepartment = Object.keys(deptMap).sort(function (a, b) { return deptMap[b] - deptMap[a]; })
    .map(function (d) { return { label: d, count: deptMap[d] }; });
  var vehicleMap = {};
  var plate = {};
  vehicles.forEach(function (v) { plate[String(v.VehicleID)] = String(v.LicensePlate || v.VehicleID); });
  bookings.forEach(function (b) {
    if (!b.VehicleID) return;
    vehicleMap[b.VehicleID] = (vehicleMap[b.VehicleID] || 0) + 1;
  });
  var byVehicle = Object.keys(vehicleMap).sort(function (a, b) { return vehicleMap[b] - vehicleMap[a]; })
    .map(function (id) { return { label: plate[id] || id, count: vehicleMap[id] }; });
  return { counts: counts, monthly: monthly, byDepartment: byDepartment, byVehicle: byVehicle };
}

function getCalendarEvents() {
  var session = requireSession_();
  var colors = {
    Pending: '#f0ad4e',
    Approved: '#2e75b6',
    InProgress: '#8e44ad',
    Completed: '#2e8b57',
    Rejected: '#c0392b',
    Cancelled: '#7f8c8d'
  };
  var rows = scopedBookings_(session.user, readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_));
  return rows.map(function (b) {
    return {
      id: b.BookingID,
      title: b.BookingID + ' · ' + (b.Destination || '-'),
      start: b.StartDate + 'T' + (b.StartTime || '00:00'),
      end: b.EndDate + 'T' + (b.EndTime || '23:59'),
      backgroundColor: colors[b.Status] || '#2e75b6',
      borderColor: colors[b.Status] || '#2e75b6',
      textColor: '#ffffff',
      extendedProps: {
        status: b.Status,
        requester: b.Requester,
        department: b.Department,
        vehicleId: b.VehicleID,
        driverId: b.DriverID
      }
    };
  });
}

function filterByRange_(bookings, from, to) {
  return bookings.filter(function (b) {
    if (from && b.StartDate < from) return false;
    if (to && b.StartDate > to) return false;
    return true;
  });
}

function getReport(type, from, to) {
  var session = requireRole_(['Admin', 'Manager']);
  var rows = filterByRange_(scopedBookings_(session.user, readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_)), from, to);
  var kind = String(type || 'monthly');
  var vehicles = readObjects_(SHEETS.VEHICLES);
  var drivers = readObjects_(SHEETS.DRIVERS);
  var plate = {};
  vehicles.forEach(function (v) { plate[String(v.VehicleID)] = String(v.LicensePlate || v.VehicleID); });
  var driverName = {};
  drivers.forEach(function (d) { driverName[String(d.DriverID)] = String(d.DriverName || d.DriverID); });

  if (kind === 'department') {
    var map = {};
    rows.forEach(function (b) {
      var k = b.Department || 'ไม่ระบุ';
      if (!map[k]) map[k] = { department: k, trips: 0, passengers: 0, completed: 0, rejected: 0 };
      map[k].trips++;
      map[k].passengers += Number(b.Passengers || 0);
      if (b.Status === STATUS.COMPLETED) map[k].completed++;
      if (b.Status === STATUS.REJECTED) map[k].rejected++;
    });
    var data = Object.keys(map).map(function (k) { return map[k]; })
      .sort(function (a, b) { return b.trips - a.trips; });
    return {
      title: 'รายงานตามหน่วยงาน',
      columns: [
        { key: 'department', label: 'หน่วยงาน' },
        { key: 'trips', label: 'จำนวนเที่ยว' },
        { key: 'passengers', label: 'ผู้โดยสารรวม' },
        { key: 'completed', label: 'เสร็จสิ้น' },
        { key: 'rejected', label: 'ไม่อนุมัติ' }
      ],
      rows: data,
      summary: { trips: data.reduce(function (s, r) { return s + r.trips; }, 0) }
    };
  }

  if (kind === 'vehicle') {
    var vmap = {};
    rows.forEach(function (b) {
      if (!b.VehicleID) return;
      var k = String(b.VehicleID);
      if (!vmap[k]) vmap[k] = { vehicle: plate[k] || k, trips: 0, passengers: 0, days: 0 };
      vmap[k].trips++;
      vmap[k].passengers += Number(b.Passengers || 0);
      vmap[k].days += tripDays_(b);
    });
    var vdata = Object.keys(vmap).map(function (k) { return vmap[k]; })
      .sort(function (a, b) { return b.trips - a.trips; });
    return {
      title: 'รายงานตามรถแต่ละคัน',
      columns: [
        { key: 'vehicle', label: 'รถ' },
        { key: 'trips', label: 'จำนวนเที่ยว' },
        { key: 'passengers', label: 'ผู้โดยสารรวม' },
        { key: 'days', label: 'จำนวนวัน' }
      ],
      rows: vdata,
      summary: { trips: vdata.reduce(function (s, r) { return s + r.trips; }, 0) }
    };
  }

  if (kind === 'driver') {
    var dmap = {};
    rows.forEach(function (b) {
      if (!b.DriverID) return;
      var k = String(b.DriverID);
      if (!dmap[k]) dmap[k] = { driver: driverName[k] || k, trips: 0, passengers: 0, days: 0 };
      dmap[k].trips++;
      dmap[k].passengers += Number(b.Passengers || 0);
      dmap[k].days += tripDays_(b);
    });
    var ddata = Object.keys(dmap).map(function (k) { return dmap[k]; })
      .sort(function (a, b) { return b.trips - a.trips; });
    return {
      title: 'รายงานตามพนักงานขับรถ',
      columns: [
        { key: 'driver', label: 'พนักงานขับรถ' },
        { key: 'trips', label: 'จำนวนเที่ยว' },
        { key: 'passengers', label: 'ผู้โดยสารรวม' },
        { key: 'days', label: 'จำนวนวัน' }
      ],
      rows: ddata,
      summary: { trips: ddata.reduce(function (s, r) { return s + r.trips; }, 0) }
    };
  }

  var mmap = {};
  rows.forEach(function (b) {
    var k = String(b.StartDate).slice(0, 7);
    if (!mmap[k]) mmap[k] = { month: monthLabel_(k), trips: 0, passengers: 0, days: 0 };
    mmap[k].trips++;
    mmap[k].passengers += Number(b.Passengers || 0);
    mmap[k].days += tripDays_(b);
  });
  var mdata = Object.keys(mmap).sort().map(function (k) { return mmap[k]; });
  return {
    title: 'รายงานการใช้รถรายเดือน',
    columns: [
      { key: 'month', label: 'เดือน' },
      { key: 'trips', label: 'จำนวนเที่ยว' },
      { key: 'passengers', label: 'ผู้โดยสารรวม' },
      { key: 'days', label: 'จำนวนวัน' }
    ],
    rows: mdata,
    summary: { trips: mdata.reduce(function (s, r) { return s + r.trips; }, 0) }
  };
}

/* =========================================================================
 * 9. Notifications (email + LINE stub)
 * ========================================================================= */

function escapeHtml_(value) {
  return String(value === undefined || value === null ? '' : value).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

function activeUsers_(role, department) {
  return readObjects_(SHEETS.USERS).filter(function (u) {
    if (String(u.Status) !== 'Active') return false;
    if (role && String(u.Role) !== role) return false;
    if (department && String(u.Department) !== String(department)) return false;
    return !!u.Email;
  });
}

function uniqueEmails_(list) {
  var seen = {};
  return (list || []).map(function (e) { return String(e || '').trim().toLowerCase(); })
    .filter(function (e) {
      if (!e || seen[e]) return false;
      seen[e] = true;
      return true;
    });
}

function sendMail_(to, subject, htmlBody) {
  var recipients = uniqueEmails_(to);
  if (!recipients.length) return;
  try {
    var settings = readSettings_();
    MailApp.sendEmail({
      to: recipients.join(','),
      subject: subject,
      htmlBody: htmlBody,
      name: settings.EMAIL_SENDER_NAME || APP.title
    });
  } catch (e) {
    console.error('sendMail failed: ' + e.message);
  }
}

function sendLine_(text) {
  try {
    var settings = readSettings_();
    if (settings.LINE_ENABLED !== 'TRUE' || !settings.LINE_CHANNEL_TOKEN) return;
    UrlFetchApp.fetch('https://api.line.me/v2/bot/message/broadcast', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + settings.LINE_CHANNEL_TOKEN },
      payload: JSON.stringify({ messages: [{ type: 'text', text: String(text) }] }),
      muteHttpExceptions: true
    });
  } catch (e) {
    console.error('sendLine failed: ' + e.message);
  }
}

function mailLayout_(title, rows) {
  var body = rows.map(function (r) {
    return '<tr><td style="padding:6px 10px;color:#555;white-space:nowrap">' + escapeHtml_(r[0]) +
      '</td><td style="padding:6px 10px;color:#111;font-weight:600">' + escapeHtml_(r[1]) + '</td></tr>';
  }).join('');
  return '<div style="font-family:Segoe UI,Tahoma,sans-serif;max-width:560px">' +
    '<h2 style="color:#1f4e79;margin:0 0 12px">' + escapeHtml_(title) + '</h2>' +
    '<table style="border-collapse:collapse;background:#f7f9fc;border:1px solid #ddebf7;border-radius:8px">' +
    body + '</table>' +
    '<p style="color:#888;font-size:12px;margin-top:16px">อีเมลนี้ส่งโดยอัตโนมัติจาก ' + escapeHtml_(APP.title) + '</p></div>';
}

function bookingRows_(b) {
  return [
    ['เลขที่จอง', b.BookingID],
    ['ผู้ขอใช้รถ', b.Requester + ' (' + b.Department + ')'],
    ['เส้นทาง', b.Destination + ' จ.' + b.Province],
    ['วันที่เดินทาง', b.StartDate + ' ' + b.StartTime + ' - ' + b.EndDate + ' ' + b.EndTime],
    ['จำนวนผู้โดยสาร', b.Passengers + ' คน'],
    ['ประเภทรถ', b.VehicleType],
    ['สถานะ', b.Status]
  ];
}

function notifyNewBooking_(b) {
  var recipients = [b.CreatedBy]
    .concat(activeUsers_('Admin').map(function (u) { return u.Email; }))
    .concat(activeUsers_('Manager', b.Department).map(function (u) { return u.Email; }));
  sendMail_(recipients, '[จองรถ] คำขอใหม่ ' + b.BookingID, mailLayout_('มีคำขอจองรถใหม่', bookingRows_(b)));
  sendLine_('คำขอจองใหม่ ' + b.BookingID + ' · ' + b.Destination + ' · ' + b.StartDate + ' ' + b.StartTime);
}

function notifyBookingUpdate_(id, event, reason) {
  var row = findObject_(SHEETS.BOOKINGS, 'BookingID', id);
  if (!row) return;
  var b = normalizeBooking_(row);
  var requester = [b.CreatedBy];
  var admins = activeUsers_('Admin').map(function (u) { return u.Email; });
  var driver = b.DriverID ? readObjects_(SHEETS.DRIVERS).filter(function (d) {
    return String(d.DriverID) === String(b.DriverID);
  })[0] : null;
  var driverEmail = driver && driver.Email ? [driver.Email] : [];
  var subject;
  var recipients;
  if (event === 'APPROVED') {
    subject = '[จองรถ] อนุมัติแล้ว ' + b.BookingID;
    recipients = requester.concat(driverEmail);
  } else if (event === 'REJECTED') {
    subject = '[จองรถ] ไม่อนุมัติ ' + b.BookingID;
    recipients = requester;
  } else if (event === 'CANCELLED') {
    subject = '[จองรถ] ยกเลิก ' + b.BookingID;
    recipients = requester.concat(admins).concat(driverEmail);
  } else if (event === 'IN_PROGRESS') {
    subject = '[จองรถ] เริ่มเดินทาง ' + b.BookingID;
    recipients = requester.concat(admins);
  } else if (event === 'COMPLETED') {
    subject = '[จองรถ] เสร็จสิ้นภารกิจ ' + b.BookingID;
    recipients = requester.concat(admins);
  } else {
    subject = '[จองรถ] อัปเดต ' + b.BookingID;
    recipients = requester;
  }
  var label = {
    APPROVED: 'คำขอได้รับอนุมัติ',
    REJECTED: 'คำขอไม่ได้รับอนุมัติ',
    CANCELLED: 'รายการถูกยกเลิก',
    IN_PROGRESS: 'เริ่มเดินทางแล้ว',
    COMPLETED: 'เสร็จสิ้นภารกิจ'
  }[event] || event;
  var rows = bookingRows_(b);
  if (reason) rows.push(['เหตุผล', reason]);
  if (driver) rows.push(['พนักงานขับรถ', driver.DriverName]);
  if (b.VehicleID) {
    var vehicle = findObject_(SHEETS.VEHICLES, 'VehicleID', b.VehicleID);
    if (vehicle) rows.push(['รถ', vehicle.LicensePlate]);
  }
  sendMail_(recipients, subject, mailLayout_(label, rows));
  sendLine_(label + ' ' + b.BookingID + ' · ' + b.Destination);
}

/* =========================================================================
 * 10. QR status tokens
 * ========================================================================= */

function getQrSecret_() {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('QR_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('QR_SECRET', secret);
  }
  return secret;
}

function getStatusByToken(token) {
  requireSession_();
  var id = verifyToken(token, getQrSecret_());
  if (!id) throw new Error('ลิงก์สถานะไม่ถูกต้องหรือถูกแก้ไข');
  var row = findObject_(SHEETS.BOOKINGS, 'BookingID', id);
  if (!row) throw new Error('ไม่พบรายการจอง');
  var b = normalizeBooking_(row);
  var vehicle = b.VehicleID ? findObject_(SHEETS.VEHICLES, 'VehicleID', b.VehicleID) : null;
  var driver = b.DriverID ? findObject_(SHEETS.DRIVERS, 'DriverID', b.DriverID) : null;
  return {
    BookingID: b.BookingID,
    Requester: b.Requester,
    Department: b.Department,
    Destination: b.Destination,
    Province: b.Province,
    StartDate: b.StartDate,
    StartTime: b.StartTime,
    EndDate: b.EndDate,
    EndTime: b.EndTime,
    Passengers: b.Passengers,
    VehicleType: b.VehicleType,
    Status: b.Status,
    Vehicle: vehicle ? vehicle.LicensePlate : '',
    Driver: driver ? driver.DriverName : '',
    ApprovedAt: b.ApprovedAt,
    CompletedAt: b.CompletedAt,
    RejectReason: b.RejectReason
  };
}

/* =========================================================================
 * 11. Backup & triggers
 * ========================================================================= */

function dailyBackup() {
  requireAdminOrSystem_();
  var settings = readSettings_();
  if (!settings.BACKUP_FOLDER_ID) {
    console.log('dailyBackup skipped: BACKUP_FOLDER_ID not configured');
    return;
  }
  var root = DriveApp.getFolderById(settings.BACKUP_FOLDER_ID);
  var ss = getSpreadsheet_();
  var name = 'Backup_' + Utilities.formatDate(new Date(), APP.timezone, 'yyyyMMdd_HHmm');
  DriveApp.getFileById(ss.getId()).makeCopy(name, root);
  var files = root.getFiles();
  var backups = [];
  while (files.hasNext()) {
    var f = files.next();
    if (f.getName().indexOf('Backup_') === 0) backups.push(f);
  }
  backups.sort(function (a, b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });
  backups.slice(APP.backupKeep).forEach(function (f) { f.setTrashed(true); });
  logAudit_('system', 'System', 'BACKUP', 'Spreadsheet', ss.getId(), name);
}

function hourlyReminder() {
  var settings = readSettings_();
  var windows = splitList_(settings.REMINDER_HOURS).map(Number).filter(function (n) { return n > 0; });
  if (!windows.length) return;
  var bookings = readObjects_(SHEETS.BOOKINGS).map(normalizeBooking_)
    .filter(function (b) { return b.Status === STATUS.APPROVED || b.Status === STATUS.IN_PROGRESS; });
  var audit = readObjects_(SHEETS.AUDIT);
  var sent = {};
  audit.forEach(function (a) {
    if (String(a.Action).indexOf('REMINDER_') === 0) {
      sent[String(a.Action) + ':' + String(a.EntityID)] = true;
    }
  });
  var now = Date.now();
  bookings.forEach(function (b) {
    var start = bookingStartMs_(b);
    if (isNaN(start) || start <= now) return;
    var applicable = windows.filter(function (hours) {
      return now >= start - hours * 3600000;
    }).sort(function (a, b2) { return a - b2; });
    if (!applicable.length) return;
    var hours = applicable[0];
    var key = 'REMINDER_' + hours + 'H';
    if (sent[key + ':' + b.BookingID]) return;
    var driver = b.DriverID ? readObjects_(SHEETS.DRIVERS).filter(function (d) {
      return String(d.DriverID) === String(b.DriverID);
    })[0] : null;
    var recipients = [b.CreatedBy]
      .concat(activeUsers_('Admin').map(function (u) { return u.Email; }))
      .concat(driver && driver.Email ? [driver.Email] : []);
    sendMail_(recipients, '[จองรถ] แจ้งเตือนก่อนเดินทาง ' + b.BookingID,
      mailLayout_('อีก ' + hours + ' ชั่วโมงจะถึงเวลาเดินทาง', bookingRows_(b)));
    sendLine_('แจ้งเตือน: ' + b.BookingID + ' ออกเดินทาง ' + b.StartDate + ' ' + b.StartTime);
    logAudit_('system', 'System', key, 'Booking', b.BookingID, 'reminder sent');
  });
}

function setupTriggers() {
  requireAdminOrSystem_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['hourlyReminder', 'dailyBackup'].indexOf(t.getHandlerFunction()) >= 0) {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('hourlyReminder').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('dailyBackup').timeBased().atHour(1).everyDays(1).create();
  return 'ติดตั้ง trigger: hourlyReminder (ทุกชั่วโมง), dailyBackup (01:00)';
}

/* =========================================================================
 * 12. Web app entry point
 * ========================================================================= */

function doGet(e) {
  var p = (e && e.parameter) || {};
  // JSONP transport: the static site on GitHub Pages has no way to read a
  // cross-origin fetch from Apps Script, but a <script> tag works everywhere.
  if (p.action) return jsonp_(p);

  var template = HtmlService.createTemplateFromFile('Index');
  template.query = p;
  return template.evaluate()
    .setTitle(APP.title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Wrap api() in a callback so any origin can consume it via <script src>. */
function jsonp_(p) {
  var callback = String(p.callback || 'callback');
  if (!/^[A-Za-z_$][A-Za-z0-9_$]{0,64}$/.test(callback)) callback = 'callback';
  var args = [];
  try { args = JSON.parse(String(p.args || '[]')); } catch (err) { args = []; }
  var result = api(String(p.action), args, String(p.token || ''));
  return ContentService.createTextOutput(callback + '(' + JSON.stringify(result) + ')')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

/* =========================================================================
 * 13. Spreadsheet bootstrap
 * ========================================================================= */

var COLUMN_WIDTHS = {
  Users: [10, 22, 30, 12, 18, 16, 10, 18, 12, 12],
  Vehicles: [12, 16, 16, 10, 14, 34, 24],
  Drivers: [12, 24, 16, 18, 14, 30],
  Bookings: [17, 12, 18, 14, 15, 24, 22, 16, 12, 10, 12, 10, 11, 14, 30, 22, 13, 11, 11, 28, 18, 26, 18, 18, 28],
  Settings: [28, 46, 52],
  AuditLog: [22, 30, 12, 20, 16, 14, 46]
};

function ensureSheet_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  var headers = HEADERS[name];
  var lastCol = sh.getLastColumn();
  var current = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
  if (current.join('|') !== headers.join('|')) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  var headerRange = sh.getRange(1, 1, 1, headers.length);
  headerRange.setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f4e79')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.setFrozenRows(1);
  sh.setRowHeight(1, 32);
  var widths = COLUMN_WIDTHS[name] || [];
  widths.forEach(function (w, i) {
    if (i < headers.length) sh.setColumnWidth(i + 1, w);
  });
  if (sh.getMaxColumns() < headers.length) sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  return sh;
}

function applyValidation_(sh, colIndex, values) {
  var rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(values, true)
    .setAllowInvalid(false)
    .build();
  sh.getRange(2, colIndex, Math.max(sh.getMaxRows() - 1, 1), 1).setDataValidation(rule);
}

function setupSpreadsheet() {
  requireAdminOrSystem_();
  var ss = getSpreadsheet_();
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());

  var users = ensureSheet_(ss, SHEETS.USERS);
  var vehicles = ensureSheet_(ss, SHEETS.VEHICLES);
  var drivers = ensureSheet_(ss, SHEETS.DRIVERS);
  var bookings = ensureSheet_(ss, SHEETS.BOOKINGS);
  var settingsSheet = ensureSheet_(ss, SHEETS.SETTINGS);
  ensureSheet_(ss, SHEETS.AUDIT);

  applyValidation_(users, 4, ENUMS.ROLES);
  applyValidation_(users, 5, splitList_(DEFAULT_SETTINGS.DEPARTMENTS));
  applyValidation_(users, 7, ENUMS.USER_STATUS);
  applyValidation_(vehicles, 3, ENUMS.VEHICLE_TYPES);
  applyValidation_(vehicles, 5, ENUMS.VEHICLE_STATUS);
  applyValidation_(drivers, 4, ENUMS.LICENSE_TYPES);
  applyValidation_(drivers, 5, ENUMS.DRIVER_STATUS);
  applyValidation_(bookings, 14, ENUMS.VEHICLE_TYPES);
  applyValidation_(bookings, 17, ENUMS.BOOKING_STATUS);

  bookings.getRange(2, 2, Math.max(bookings.getMaxRows() - 1, 1), 1).setNumberFormat('@');
  [9, 11].forEach(function (c) {
    bookings.getRange(2, c, Math.max(bookings.getMaxRows() - 1, 1), 1).setNumberFormat('@');
  });
  [10, 12].forEach(function (c) {
    bookings.getRange(2, c, Math.max(bookings.getMaxRows() - 1, 1), 1).setNumberFormat('@');
  });

  var existingKeys = {};
  readObjects_(SHEETS.SETTINGS).forEach(function (row) { existingKeys[String(row.Key)] = true; });
  Object.keys(DEFAULT_SETTINGS).forEach(function (key) {
    if (!existingKeys[key]) settingsSheet.appendRow([key, DEFAULT_SETTINGS[key], '']);
  });

  seedDemoData_();
  ensureDeployerAdmin_();
  var credentials = null;
  try { credentials = ensureAdminCredentials_(); } catch (e) { credentials = null; }

  clearSettingsCache_();
  logAudit_('system', 'System', 'SYSTEM_INIT', 'Spreadsheet', ss.getId(), 'setupSpreadsheet completed');
  var triggerMessage = '';
  try { triggerMessage = setupTriggers(); } catch (e) { triggerMessage = 'trigger setup skipped: ' + e.message; }
  SpreadsheetApp.flush();
  var credentialMessage = credentials
    ? '\n\nชื่อผู้ใช้: ' + credentials.username + '\nรหัสผ่าน: ' + credentials.password +
      '\nกรุณาเข้าสู่ระบบแล้วเปลี่ยนรหัสผ่านทันที'
    : '';
  return 'ติดตั้งโครงสร้างชีตเรียบร้อย: ' + ss.getUrl() + '\n' + triggerMessage + credentialMessage;
}

/** Shift today by N days, formatted for the bookings sheet. */
function exampleDate_(offsetDays) {
  var d = new Date();
  d.setDate(d.getDate() + offsetDays);
  return Utilities.formatDate(d, APP.timezone, 'yyyy-MM-dd');
}

/**
 * Keep demo data believable. The template workbook ships a row marked
 * Completed while dated in the future, which reads as a bug on screen. Any
 * completed trip that has not started yet is pulled back to two days ago.
 * Idempotent; returns how many rows it touched.
 */
function repairDemoBookings_() {
  var today = todayText_();
  var pastStart = exampleDate_(-2);
  var changed = 0;
  readObjects_(SHEETS.BOOKINGS).forEach(function (b) {
    if (String(b.Status) !== 'Completed') return;
    if (dateText_(b.StartDate) <= today) return;
    updateObject_(SHEETS.BOOKINGS, 'BookingID', b.BookingID, {
      StartDate: pastStart,
      EndDate: pastStart,
      CompletedAt: pastStart + ' ' + (timeText_(b.EndTime) || '17:00')
    });
    changed++;
  });
  return changed;
}

/**
 * Optional demo dataset for a proof of concept / stakeholder walkthrough.
 * Adds extra vehicles and drivers, then a full month of bookings covering every
 * status. Idempotent: guarded by the EXAMPLES_SEEDED script property.
 */
function seedExamples() {
  var session = requireRole_(['Admin']);
  var props = PropertiesService.getScriptProperties();
  var repaired = repairDemoBookings_();
  if (props.getProperty('EXAMPLES_SEEDED') === '1') {
    return repaired
      ? 'ปรับข้อมูลตัวอย่างให้สอดคล้องแล้ว ' + repaired + ' รายการ'
      : 'มีข้อมูลตัวอย่างอยู่แล้ว';
  }

  [
    ['V005', '5จจ-7890', 'รถบัส', 40, 'Available', '', 'รถบัสสำหรับคณะใหญ่'],
    ['V006', '6ฉฉ-2345', 'รถตู้', 9, 'Available', '', 'รถตู้ VIP'],
    ['V007', '7ชช-6789', 'รถเก๋ง', 5, 'Available', '', ''],
    ['V008', '8ซซ-1234', 'รถกระบะ', 6, 'Available', '', 'มีหลังคา']
  ].forEach(function (row) { appendObject_(SHEETS.VEHICLES, rowToObject_(HEADERS.Vehicles, row)); });

  [
    ['D004', 'สมศักดิ์ ทางตรง', '089-777-8888', 'รถโดยสาร', 'Available', 'driver4@example.com'],
    ['D005', 'วีระ ปลอดภัย', '089-999-0000', 'ทั่วไป', 'Available', 'driver5@example.com'],
    ['D006', 'ปัญญา เร่งรีบ', '086-111-2222', 'รถบรรทุก', 'Available', 'driver6@example.com'],
    ['D007', 'อรุณ พักร้อน', '086-333-4444', 'ทั่วไป', 'OnLeave', 'driver7@example.com']
  ].forEach(function (row) { appendObject_(SHEETS.DRIVERS, rowToObject_(HEADERS.Drivers, row)); });

  var demo = [
    /* --- finished trips: give the dashboard and reports real history --- */
    { off: -75, days: 0, start: '08:00', end: '17:00', dept: 'ฝ่ายไอที', who: 'วิชัย ขับดี', phone: '081-234-5678',
      purpose: 'อบรมระบบสารสนเทศ', dest: 'ศูนย์ประชุมขอนแก่น', prov: 'ขอนแก่น', pax: 4, type: 'รถเก๋ง',
      status: 'Completed', vehicle: 'V002', driver: 'D002', owner: 'user.it@example.com' },
    { off: -45, days: 1, start: '07:00', end: '18:00', dept: 'ฝ่ายบุคคล', who: 'นภา ใสใจ', phone: '082-345-6789',
      purpose: 'รับสมัครพนักงานต่างจังหวัด', dest: 'มหาวิทยาลัยเชียงใหม่', prov: 'เชียงใหม่', pax: 6, type: 'รถตู้',
      status: 'Completed', vehicle: 'V001', driver: 'D001', owner: 'user.hr@example.com' },
    { off: -18, days: 0, start: '09:00', end: '16:00', dept: 'ฝ่ายไอที', who: 'วิชัย ขับดี', phone: '081-234-5678',
      purpose: 'ติดตั้งระบบที่สาขา', dest: 'สาขาระยอง', prov: 'ระยอง', pax: 3, type: 'รถเก๋ง',
      status: 'Completed', vehicle: 'V002', driver: 'D002', owner: 'user.it@example.com' },
    { off: -3, days: 0, start: '06:30', end: '15:00', dept: 'ฝ่ายบุคคล', who: 'นภา ใสใจ', phone: '082-345-6789',
      purpose: 'ส่งเอกสารราชการ', dest: 'ศาลากลางจังหวัด', prov: 'ปทุมธานี', pax: 2, type: 'รถกระบะ',
      status: 'Completed', vehicle: 'V003', driver: 'D001', owner: 'user.hr@example.com' },

    /* --- happening right now --- */
    { off: 0, days: 0, start: '08:00', end: '18:00', dept: 'ฝ่ายไอที', who: 'วิชัย ขับดี', phone: '081-234-5678',
      purpose: 'ประชุมผู้บริหาร', dest: 'สำนักงานใหญ่', prov: 'กรุงเทพมหานคร', pax: 8, type: 'รถตู้',
      status: 'InProgress', vehicle: 'V001', driver: 'D001', owner: 'user.it@example.com' },

    /* --- approved and assigned, waiting to leave --- */
    { off: 1, days: 0, start: '09:00', end: '16:00', dept: 'ฝ่ายไอที', who: 'วิชัย ขับดี', phone: '081-234-5678',
      purpose: 'สำรวจหน้างาน', dest: 'นิคมอมตะนคร', prov: 'ชลบุรี', pax: 4, type: 'รถเก๋ง',
      status: 'Approved', vehicle: 'V002', driver: 'D002', owner: 'user.it@example.com' },
    { off: 4, days: 0, start: '07:00', end: '19:00', dept: 'ฝ่ายบริหาร', who: 'สมชาย ใจดี', phone: '080-000-0002',
      purpose: 'ดูงานต่างจังหวัด', dest: 'จังหวัดนครราชสีมา', prov: 'นครราชสีมา', pax: 30, type: 'รถบัส',
      status: 'Approved', vehicle: 'V005', driver: 'D004', owner: 'manager.it@example.com' },
    { off: 11, days: 1, start: '07:00', end: '18:00', dept: 'ฝ่ายบุคคล', who: 'นภา ใสใจ', phone: '082-345-6789',
      purpose: 'สัมมนาประจำปี', dest: 'รีสอร์ทหัวหิน', prov: 'ประจวบคีรีขันธ์', pax: 5, type: 'รถกระบะ',
      status: 'Approved', vehicle: 'V003', driver: 'D002', owner: 'user.hr@example.com' },

    /* --- waiting for approval --- */
    { off: 7, days: 0, start: '08:30', end: '17:30', dept: 'ฝ่ายบุคคล', who: 'นภา ใสใจ', phone: '082-345-6789',
      purpose: 'พนักงานใหม่ดูงาน', dest: 'โรงงานนวนคร', prov: 'ปทุมธานี', pax: 8, type: 'รถตู้',
      status: 'Pending', vehicle: '', driver: '', owner: 'user.hr@example.com' },
    { off: 8, days: 0, start: '13:00', end: '18:00', dept: 'ฝ่ายการเงิน', who: 'สมหญิง รักงาน', phone: '080-000-0003',
      purpose: 'ติดต่อธนาคาร', dest: 'เขตสาทร', prov: 'กรุงเทพมหานคร', pax: 2, type: 'รถเก๋ง',
      status: 'Pending', vehicle: '', driver: '', owner: 'user.it@example.com' },
    { off: 9, days: 0, start: '06:00', end: '20:00', dept: 'ฝ่ายบริหาร', who: 'สมชาย ใจดี', phone: '080-000-0002',
      purpose: 'ศึกษาดูงาน', dest: 'จังหวัดขอนแก่น', prov: 'ขอนแก่น', pax: 35, type: 'รถบัส',
      status: 'Pending', vehicle: '', driver: '', owner: 'manager.it@example.com' },
    { off: 14, days: 0, start: '10:00', end: '15:00', dept: 'ฝ่ายไอที', who: 'วิชัย ขับดี', phone: '081-234-5678',
      purpose: 'ส่งอุปกรณ์', dest: 'คลังสินค้าบางนา', prov: 'กรุงเทพมหานคร', pax: 1, type: 'รถกระบะ',
      status: 'Pending', vehicle: '', driver: '', owner: 'user.it@example.com' },

    /* --- rejected and cancelled, so those badges and filters are visible --- */
    { off: 3, days: 0, start: '08:00', end: '20:00', dept: 'ฝ่ายบริหาร', who: 'สมชาย ใจดี', phone: '080-000-0002',
      purpose: 'ดูงานใหญ่', dest: 'จังหวัดภูเก็ต', prov: 'ภูเก็ต', pax: 45, type: 'รถบัส',
      status: 'Rejected', vehicle: '', driver: '', owner: 'manager.it@example.com',
      reject: 'ไม่มีรถหรือพนักงานขับรถว่างในช่วงเวลาที่ขอ' },
    { off: 2, days: 0, start: '10:00', end: '12:00', dept: 'ฝ่ายบุคคล', who: 'นภา ใสใจ', phone: '082-345-6789',
      purpose: 'รับเอกสาร', dest: 'สำนักงานเขต', prov: 'กรุงเทพมหานคร', pax: 2, type: 'รถเก๋ง',
      status: 'Cancelled', vehicle: '', driver: '', owner: 'user.hr@example.com',
      note: 'ผู้ขอยกเลิกเนื่องจากเปลี่ยนกำหนดการ' }
  ];

  var existing = readObjects_(SHEETS.BOOKINGS).map(function (b) { return String(b.BookingID); });
  var prefix = readSettings_().BOOKING_PREFIX || 'BK';
  var managerOf = { 'ฝ่ายไอที': 'manager.it@example.com', 'ฝ่ายบุคคล': 'manager.hr@example.com' };

  demo.forEach(function (b) {
    var startDate = exampleDate_(b.off);
    var endDate = exampleDate_(b.off + b.days);
    var requestDate = exampleDate_(b.off - 5);
    var assigned = b.status === 'Approved' || b.status === 'InProgress' || b.status === 'Completed';
    var approver = managerOf[b.dept] || '';
    var id = generateBookingId(requestDate, existing, prefix);
    existing.push(id);
    appendObject_(SHEETS.BOOKINGS, {
      BookingID: id,
      RequestDate: requestDate,
      Requester: b.who,
      Department: b.dept,
      Phone: b.phone,
      Purpose: b.purpose,
      Destination: b.dest,
      Province: b.prov,
      StartDate: startDate,
      StartTime: b.start,
      EndDate: endDate,
      EndTime: b.end,
      Passengers: b.pax,
      VehicleType: b.type,
      AttachmentURL: '',
      Notes: b.note || '',
      Status: b.status,
      VehicleID: assigned ? b.vehicle : '',
      DriverID: assigned ? b.driver : '',
      ApprovedBy: assigned || b.status === 'Rejected' ? approver : '',
      ApprovedAt: assigned || b.status === 'Rejected' ? requestDate + ' 10:00' : '',
      RejectReason: b.reject || '',
      AssignedAt: assigned ? requestDate + ' 10:00' : '',
      CompletedAt: b.status === 'Completed' ? endDate + ' ' + b.end : '',
      CreatedBy: b.owner
    });
  });

  props.setProperty('EXAMPLES_SEEDED', '1');
  logAudit_(session.user.Email, session.user.Role, 'EXAMPLES_SEED', 'Bookings', '', demo.length + ' demo bookings');
  return 'เพิ่มข้อมูลตัวอย่างเรียบร้อย ' + demo.length + ' รายการ';
}

function seedDemoData_() {
  if (!readObjects_(SHEETS.USERS).length) {
    var deployEmail = String(Session.getEffectiveUser().getEmail() || '').toLowerCase() || 'admin@example.com';
    var seedUsers = [
      ['U001', 'ผู้ดูแลระบบ', deployEmail, 'Admin', 'ฝ่ายบริหาร', '080-000-0001', 'Active'],
      ['U002', 'สมชาย ใจดี', 'manager.it@example.com', 'Manager', 'ฝ่ายไอที', '080-000-0002', 'Active'],
      ['U003', 'สมหญิง รักงาน', 'manager.hr@example.com', 'Manager', 'ฝ่ายบุคคล', '080-000-0003', 'Active'],
      ['U004', 'วิชัย ขับดี', 'user.it@example.com', 'User', 'ฝ่ายไอที', '080-000-0004', 'Active'],
      ['U005', 'นภา ใสใจ', 'user.hr@example.com', 'User', 'ฝ่ายบุคคล', '080-000-0005', 'Active'],
      ['U006', 'ประเสริฐ ขับเก่ง', 'driver1@example.com', 'Driver', 'ฝ่ายบริหาร', '089-111-2222', 'Active'],
      ['U007', 'อารีย์ ขับมั่น', 'driver2@example.com', 'Driver', 'ฝ่ายบริหาร', '089-333-4444', 'Active']
    ];
    seedUsers.forEach(function (row) { appendObject_(SHEETS.USERS, rowToObject_(HEADERS.Users, row)); });
  }
  if (!readObjects_(SHEETS.VEHICLES).length) {
    [
      ['V001', '1กก-1234', 'รถตู้', 12, 'Available', '', 'รถตู้ส่วนกลาง'],
      ['V002', '2ขข-5678', 'รถเก๋ง', 4, 'Available', '', ''],
      ['V003', '3คค-9012', 'รถกระบะ', 5, 'Available', '', 'ใช้ขนของได้'],
      ['V004', '4งง-3456', 'รถบัส', 40, 'Maintenance', '', 'เข้าศูนย์ 12/2026']
    ].forEach(function (row) { appendObject_(SHEETS.VEHICLES, rowToObject_(HEADERS.Vehicles, row)); });
  }
  if (!readObjects_(SHEETS.DRIVERS).length) {
    [
      ['D001', 'ประเสริฐ ขับเก่ง', '089-111-2222', 'ทั่วไป', 'Available', 'driver1@example.com'],
      ['D002', 'อารีย์ ขับมั่น', '089-333-4444', 'รถโดยสาร', 'Available', 'driver2@example.com'],
      ['D003', 'มานะ ขับดี', '089-555-6666', 'รถบรรทุก', 'Unavailable', 'driver3@example.com']
    ].forEach(function (row) { appendObject_(SHEETS.DRIVERS, rowToObject_(HEADERS.Drivers, row)); });
  }
  if (!readObjects_(SHEETS.BOOKINGS).length) {
    [
      ['BK-202612-0001', '2026-12-01', 'วิชัย ขับดี', 'ฝ่ายไอที', '081-234-5678',
        'ประชุมลูกค้า', 'สำนักงานใหญ่', 'กรุงเทพมหานคร', '2026-12-10', '08:00',
        '2026-12-10', '17:00', 3, 'รถเก๋ง', '', '', 'Completed', 'V002', 'D001',
        'manager.it@example.com', '2026-12-02 09:15', '', '2026-12-02 09:15',
        '2026-12-10 17:30', 'user.it@example.com'],
      ['BK-202612-0002', '2026-12-03', 'นภา ใสใจ', 'ฝ่ายบุคคล', '082-345-6789',
        'สัมภาษณ์งาน', 'โรงงานนวนคร', 'ปทุมธานี', '2026-12-15', '09:00',
        '2026-12-15', '15:00', 6, 'รถตู้', '', 'ต้องการรถพร้อมคนขับ', 'Pending', '', '',
        '', '', '', '', '', 'user.hr@example.com'],
      ['BK-202612-0003', '2026-12-04', 'วิชัย ขับดี', 'ฝ่ายไอที', '081-234-5678',
        'ติดตั้งระบบ', 'สาขาชลบุรี', 'ชลบุรี', '2026-12-18', '07:30',
        '2026-12-19', '18:00', 4, 'รถกระบะ', '', '', 'Approved', 'V003', 'D002',
        'manager.it@example.com', '2026-12-04 10:00', '', '2026-12-04 10:00',
        '', 'user.it@example.com']
    ].forEach(function (row) { appendObject_(SHEETS.BOOKINGS, rowToObject_(HEADERS.Bookings, row)); });
  }
}

function rowToObject_(headers, row) {
  var obj = {};
  headers.forEach(function (h, i) { obj[h] = row[i] === undefined ? '' : row[i]; });
  return obj;
}

/* =========================================================================
 * 14. Node export bridge (ignored by Apps Script)
 * ========================================================================= */

/* =========================================================================
 * 11. Authentication & access control (username + password)
 *
 * The web app is deployed anonymously, so identity comes from this layer, not
 * from Google. Passwords are stored as salted iterated SHA-256; sessions are
 * HMAC-signed tokens carrying UserID + expiry, and every call is re-checked
 * against the Users sheet so a role change or deactivation takes effect at once.
 * ========================================================================= */

var AUTH = {
  ITERATIONS: 600,
  SESSION_HOURS: 12,
  MIN_PASSWORD: 8,
  USERNAME_RE: /^[a-z0-9._-]{3,32}$/
};

/** Session of the request currently being served (set by api()). */
var REQUEST_SESSION_ = null;

var OPEN_ACTIONS = { authState: 1, authLogin: 1, authRegister: 1 };

function randomHex_(bytes) {
  var s = '';
  while (s.length < bytes * 2) s += Utilities.getUuid().replace(/-/g, '');
  return s.slice(0, bytes * 2);
}

function sha256Hex_(text) {
  if (typeof Utilities !== 'undefined' && Utilities.computeDigest) {
    var bytes = Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
    return bytes.map(function (b) { return ((b & 0xff) + 0x100).toString(16).slice(1); }).join('');
  }
  return require('crypto').createHash('sha256').update(String(text), 'utf8').digest('hex');
}

function hashPassword_(password, salt) {
  var h = sha256Hex_(salt + '|' + password);
  for (var i = 0; i < AUTH.ITERATIONS; i++) h = sha256Hex_(h + salt);
  return h;
}

function getSessionSecret_() {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('SESSION_SECRET');
  if (!secret) {
    secret = randomHex_(32);
    props.setProperty('SESSION_SECRET', secret);
  }
  return secret;
}

/** Token = "UserID|expiryMs|hmac". Stateless: nothing to evict or clean up. */
function issueSession_(user) {
  var body = String(user.UserID) + '|' + (Date.now() + AUTH.SESSION_HOURS * 3600000);
  return body + '|' + hmacHex_(body, getSessionSecret_());
}

function readSession_(token) {
  var parts = String(token || '').split('|');
  if (parts.length !== 3) return null;
  var body = parts[0] + '|' + parts[1];
  if (hmacHex_(body, getSessionSecret_()) !== parts[2]) return null;
  if (Number(parts[1]) < Date.now()) return null;
  var row = readObjects_(SHEETS.USERS).filter(function (u) {
    return String(u.UserID) === parts[0];
  })[0];
  if (!row || String(row.Status) !== 'Active') return null;
  return { user: publicUser_(row), settings: sessionSettings_() };
}

function sessionSettings_() {
  var settings = readSettings_();
  var url = '';
  try { url = ScriptApp.getService().getUrl(); } catch (e) {}
  return {
    systemName: settings.SYSTEM_NAME,
    departments: splitList_(settings.DEPARTMENTS),
    vehicleTypes: ENUMS.VEHICLE_TYPES.slice(),
    lineEnabled: settings.LINE_ENABLED === 'TRUE',
    webAppUrl: url,
    timezone: settings.TIMEZONE || APP.timezone
  };
}

function findUserByUsername_(username) {
  var name = String(username || '').trim().toLowerCase();
  if (!name) return null;
  return readObjects_(SHEETS.USERS).filter(function (u) {
    return String(u.Username || '').trim().toLowerCase() === name;
  })[0] || null;
}

function authState_(token) {
  var session = readSession_(token);
  return session || { user: null, settings: sessionSettings_() };
}

function authLogin_(username, password) {
  var user = findUserByUsername_(username);
  if (!user) throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
  if (!user.PasswordHash) throw new Error('บัญชีนี้ยังไม่ได้ตั้งรหัสผ่าน กรุณาติดต่อผู้ดูแลระบบ');
  var expected = hashPassword_(String(password || ''), String(user.Salt || ''));
  if (expected !== String(user.PasswordHash)) throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
  if (String(user.Status) === 'Pending') throw new Error('บัญชีของคุณอยู่ระหว่างรอการอนุมัติ');
  if (String(user.Status) !== 'Active') throw new Error('บัญชีนี้ถูกระงับการใช้งาน');

  logAudit_(String(user.Email || user.Username), String(user.Role), 'LOGIN', 'User', String(user.UserID), '');
  return {
    token: issueSession_(user),
    user: publicUser_(user),
    settings: sessionSettings_()
  };
}

function authRegister_(payload) {
  var p = payload || {};
  var username = String(p.Username || '').trim().toLowerCase();
  var email = String(p.Email || '').trim().toLowerCase();
  var password = String(p.Password || '');
  var errors = [];
  if (!AUTH.USERNAME_RE.test(username)) errors.push('ชื่อผู้ใช้ต้องเป็น a-z 0-9 . _ - ยาว 3-32 ตัว');
  if (password.length < AUTH.MIN_PASSWORD) errors.push('รหัสผ่านต้องมีอย่างน้อย ' + AUTH.MIN_PASSWORD + ' ตัวอักษร');
  if (!String(p.Name || '').trim()) errors.push('กรุณากรอกชื่อ-นามสกุล');
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) errors.push('อีเมลไม่ถูกต้อง');
  if (String(p.Department || '').trim() === '') errors.push('กรุณาเลือกหน่วยงาน');
  if (errors.length) throw new Error(errors.join('\n'));

  return withLock_(function () {
    var users = readObjects_(SHEETS.USERS);
    if (users.some(function (u) { return String(u.Username || '').toLowerCase() === username; })) {
      throw new Error('ชื่อผู้ใช้นี้ถูกใช้แล้ว');
    }
    if (email && users.some(function (u) { return String(u.Email || '').toLowerCase() === email; })) {
      throw new Error('อีเมลนี้มีอยู่ในระบบแล้ว');
    }
    var salt = randomHex_(16);
    var id = nextSequenceId_(SHEETS.USERS, 'UserID', 'U', 3);
    appendObject_(SHEETS.USERS, {
      UserID: id,
      Name: String(p.Name).trim(),
      Email: email,
      Role: 'User',
      Department: String(p.Department).trim(),
      Phone: String(p.Phone || '').trim(),
      Status: 'Pending',
      Username: username,
      PasswordHash: hashPassword_(password, salt),
      Salt: salt
    });
    logAudit_(username, 'User', 'USER_REGISTER', 'User', id, 'รอการอนุมัติ');
    return { ok: true, state: 'pending', message: 'ส่งคำขอลงทะเบียนแล้ว รอผู้ดูแลระบบอนุมัติ' };
  });
}

function changePassword_(oldPassword, newPassword) {
  var session = requireSession_();
  var row = readObjects_(SHEETS.USERS).filter(function (u) {
    return String(u.UserID) === String(session.user.UserID);
  })[0];
  if (!row) throw new Error('ไม่พบผู้ใช้');
  if (hashPassword_(String(oldPassword || ''), String(row.Salt || '')) !== String(row.PasswordHash)) {
    throw new Error('รหัสผ่านเดิมไม่ถูกต้อง');
  }
  if (String(newPassword || '').length < AUTH.MIN_PASSWORD) {
    throw new Error('รหัสผ่านใหม่ต้องมีอย่างน้อย ' + AUTH.MIN_PASSWORD + ' ตัวอักษร');
  }
  var salt = randomHex_(16);
  updateObject_(SHEETS.USERS, 'UserID', row.UserID, {
    Salt: salt,
    PasswordHash: hashPassword_(String(newPassword), salt)
  });
  logAudit_(session.user.Email || session.user.Username, session.user.Role, 'PASSWORD_CHANGE', 'User', row.UserID, '');
  return { ok: true };
}

/** Admin: grant access to a registration request. */
function approveUser(userId, role, department) {
  var session = requireRole_(['Admin']);
  var row = readObjects_(SHEETS.USERS).filter(function (u) {
    return String(u.UserID) === String(userId);
  })[0];
  if (!row) throw new Error('ไม่พบผู้ใช้ ' + userId);
  var nextRole = String(role || row.Role || 'User');
  if (ENUMS.ROLES.indexOf(nextRole) < 0) throw new Error('สิทธิ์ไม่ถูกต้อง');
  updateObject_(SHEETS.USERS, 'UserID', row.UserID, {
    Role: nextRole,
    Department: String(department || row.Department || ''),
    Status: 'Active'
  });
  logAudit_(session.user.Email || session.user.Username, session.user.Role, 'USER_APPROVE', 'User', row.UserID, nextRole);
  return { ok: true };
}

/** Admin: refuse a registration request. */
function rejectUser(userId) {
  var session = requireRole_(['Admin']);
  updateObject_(SHEETS.USERS, 'UserID', String(userId), { Status: 'Inactive' });
  logAudit_(session.user.Email || session.user.Username, session.user.Role, 'USER_REJECT', 'User', String(userId), '');
  return { ok: true };
}

function listPendingUsers() {
  requireRole_(['Admin']);
  return readObjects_(SHEETS.USERS).filter(function (u) {
    return String(u.Status) === 'Pending';
  }).map(publicUser_);
}

/**
 * Give the deploying account a way in the first time: if no account has a
 * password yet, create one for the admin and return it so setup can print it.
 */
function ensureAdminCredentials_() {
  var users = readObjects_(SHEETS.USERS);
  if (users.some(function (u) { return String(u.PasswordHash || '') !== ''; })) return null;

  var email = currentEmail_();
  var target = users.filter(function (u) {
    return String(u.Role) === 'Admin' &&
      (!email || String(u.Email || '').toLowerCase() === email);
  })[0] || users.filter(function (u) { return String(u.Role) === 'Admin'; })[0];
  if (!target) return null;

  var username = 'admin';
  var taken = {};
  users.forEach(function (u) { taken[String(u.Username || '').toLowerCase()] = true; });
  while (taken[username]) username += '1';

  var password = 'vb' + randomHex_(4);
  var salt = randomHex_(16);
  updateObject_(SHEETS.USERS, 'UserID', target.UserID, {
    Username: username,
    Salt: salt,
    PasswordHash: hashPassword_(password, salt)
  });
  // Printed so the operator can read it in the execution log.
  try { console.log('ชื่อผู้ใช้: ' + username + '\nรหัสผ่าน: ' + password); } catch (e) {}
  return { username: username, password: password };
}

/**
 * Reset an admin password and print the new one to the execution log.
 *
 * Editor-only on purpose: every top-level function is callable from
 * google.script.run, so this refuses any caller that has no Google identity —
 * an anonymous web visitor can never trigger it. It also refuses a signed-in
 * Google account that is not an Admin in the sheet.
 */
function resetAdminPassword() {
  var email = String(currentEmail_() || '').trim().toLowerCase();
  if (!email) {
    throw new Error('คำสั่งนี้ใช้ได้จากหน้าแก้ไขสคริปต์เท่านั้น (ไม่พบตัวตนผู้เรียก)');
  }
  var users = readObjects_(SHEETS.USERS);
  var caller = users.filter(function (u) {
    return String(u.Email || '').toLowerCase() === email;
  })[0];
  if (!caller || String(caller.Role) !== 'Admin') {
    throw new Error('เฉพาะผู้ดูแลระบบเท่านั้น');
  }

  var username = String(caller.Username || '').trim().toLowerCase();
  if (!username) {
    username = 'admin';
    var taken = {};
    users.forEach(function (u) { taken[String(u.Username || '').toLowerCase()] = true; });
    while (taken[username]) username += '1';
  }
  var password = 'vb' + randomHex_(4);
  var salt = randomHex_(16);
  updateObject_(SHEETS.USERS, 'UserID', caller.UserID, {
    Username: username,
    Salt: salt,
    PasswordHash: hashPassword_(password, salt),
    Status: 'Active'
  });
  logAudit_(email, 'Admin', 'PASSWORD_RESET', 'User', caller.UserID, 'reset by editor');
  var out = 'รีเซ็ตรหัสผ่านแล้ว\nชื่อผู้ใช้: ' + username + '\nรหัสผ่าน: ' + password;
  try { console.log(out); } catch (e) {}
  return out;
}

/**
 * Single gateway for every browser call. Actions that need a session are listed
 * in ACTIONS; anything else is unreachable from google.script.run.
 */
function api(action, args, token) {
  try {
    var name = String(action || '');
    var fn = ACTIONS[name];
    if (!fn) throw new Error('ไม่พบคำสั่ง: ' + name);
    if (!OPEN_ACTIONS[name]) {
      REQUEST_SESSION_ = readSession_(token);
      if (!REQUEST_SESSION_) throw new Error('กรุณาเข้าสู่ระบบ');
    }
    var data = fn.apply(null, args || []);
    return { ok: true, data: data };
  } catch (e) {
    return { ok: false, error: (e && e.message) ? e.message : String(e), code: e && e.code };
  } finally {
    REQUEST_SESSION_ = null;
  }
}

var ACTIONS = {
  authState: authState_,
  authLogin: authLogin_,
  authRegister: authRegister_,
  authLogout: function () { return { ok: true }; },
  changePassword: changePassword_,
  getSession: getSession,
  saveBooking: saveBooking,
  listBookings: listBookings,
  getBookingDetail: getBookingDetail,
  approveBooking: approveBooking,
  rejectBooking: rejectBooking,
  cancelBooking: cancelBooking,
  startTrip: startTrip,
  completeTrip: completeTrip,
  reassignBooking: reassignBooking,
  getDashboard: getDashboard,
  getCalendarEvents: getCalendarEvents,
  getReport: getReport,
  getStatusByToken: getStatusByToken,
  listVehicles: listVehicles,
  saveVehicle: saveVehicle,
  deleteVehicle: deleteVehicle,
  listDrivers: listDrivers,
  saveDriver: saveDriver,
  deleteDriver: deleteDriver,
  listUsers: listUsers,
  listPendingUsers: listPendingUsers,
  saveUser: saveUser,
  deleteUser: deleteUser,
  approveUser: approveUser,
  rejectUser: rejectUser,
  getSettingsAdmin: getSettingsAdmin,
  saveSettings: saveSettings,
  listAudit: listAudit,
  seedExamples: seedExamples,
  setBookingStatus: setBookingStatus,
  setupSpreadsheet: function () { requireRole_(['Admin']); return setupSpreadsheet(); },
  setupTriggers: function () { requireRole_(['Admin']); return setupTriggers(); },
  dailyBackup: function () { requireRole_(['Admin']); return dailyBackup(); }
};

/* Node test bridge: expose internals to node:test, never to Apps Script. */
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    APP: APP,
    SHEETS: SHEETS,
    HEADERS: HEADERS,
    ENUMS: ENUMS,
    STATUS: STATUS,
    DEFAULT_SETTINGS: DEFAULT_SETTINGS,
    toMillis_: toMillis_,
    overlaps: overlaps,
    hasConflict_: hasConflict_,
    generateBookingId: generateBookingId,
    pickVehicle: pickVehicle,
    pickDriver: pickDriver,
    validateBooking: validateBooking,
    canTransition: canTransition,
    canEdit: canEdit,
    canCancel: canCancel,
    canViewBooking_: canViewBooking_,
    signToken: signToken,
    verifyToken: verifyToken,
    setupSpreadsheet: setupSpreadsheet,
    getSession: getSession,
    saveBooking: saveBooking,
    listBookings: listBookings,
    getBookingDetail: getBookingDetail,
    approveBooking: approveBooking,
    rejectBooking: rejectBooking,
    cancelBooking: cancelBooking,
    startTrip: startTrip,
    completeTrip: completeTrip,
    reassignBooking: reassignBooking,
    getDashboard: getDashboard,
    getCalendarEvents: getCalendarEvents,
    getReport: getReport,
    getStatusByToken: getStatusByToken,
    listVehicles: listVehicles,
    saveVehicle: saveVehicle,
    deleteVehicle: deleteVehicle,
    listDrivers: listDrivers,
    saveDriver: saveDriver,
    deleteDriver: deleteDriver,
    listUsers: listUsers,
    saveUser: saveUser,
    deleteUser: deleteUser,
    getSettingsAdmin: getSettingsAdmin,
    saveSettings: saveSettings,
    listAudit: listAudit,
    seedExamples: seedExamples,
    getQrSecret_: getQrSecret_,
    api: api,
    authState_: authState_,
    authLogin_: authLogin_,
    authRegister_: authRegister_,
    changePassword_: changePassword_,
    approveUser: approveUser,
    rejectUser: rejectUser,
    listPendingUsers: listPendingUsers,
    ensureAdminCredentials_: ensureAdminCredentials_,
    resetAdminPassword: resetAdminPassword,
    setBookingStatus: setBookingStatus,
    readSession_: readSession_,
    jsonp_: jsonp_,
    hashPassword_: hashPassword_
  };
}

/* Public API: the only names reachable from google.script.run / triggers. */
var PUBLIC_API = {
  doGet: doGet,
  api: api,
  setupSpreadsheet: setupSpreadsheet,
  setupTriggers: setupTriggers,
  dailyBackup: dailyBackup,
  hourlyReminder: hourlyReminder,
  resetAdminPassword: resetAdminPassword
};

global.__VBS_API__ = PUBLIC_API;

})(typeof globalThis !== 'undefined' ? globalThis : this);

/* =========================================================================
 * Public entry points.
 *
 * Apps Script can only run top-level declarations, and a web app can only call
 * what these expose. `api` is the single gateway for the browser: it verifies
 * the session token and dispatches to an action. Maintenance entry points stay
 * separate because the triggers call them without a browser session.
 * ========================================================================= */
function doGet(e) { return __VBS_API__.doGet.apply(null, arguments); }
function api() { return __VBS_API__.api.apply(null, arguments); }
function setupSpreadsheet() { return __VBS_API__.setupSpreadsheet.apply(null, arguments); }
function setupTriggers() { return __VBS_API__.setupTriggers.apply(null, arguments); }
function dailyBackup() { return __VBS_API__.dailyBackup.apply(null, arguments); }
function hourlyReminder() { return __VBS_API__.hourlyReminder.apply(null, arguments); }
function resetAdminPassword() { return __VBS_API__.resetAdminPassword.apply(null, arguments); }
