/**
 * Unit tests for the pure business rules in Code.gs.
 * Run: node --test tests/
 *
 * Code.gs has no Node dependencies; we load it in a VM so `.gs` never has to be
 * a requireable extension, and expose the `module.exports` bridge at its bottom.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');
const sandbox = {
  module: { exports: {} },
  exports: {},
  require,
  console,
  Date,
  Math,
  JSON,
  String,
  Number,
  Boolean,
  Array,
  Object,
  RegExp,
  parseInt,
  parseFloat,
  isNaN,
  Error
};
vm.createContext(sandbox);
vm.runInContext(source, sandbox, { filename: 'Code.gs' });
const R = sandbox.module.exports;

const STATUS = R.STATUS;

function vehicle(id, type, capacity, status) {
  return { VehicleID: id, VehicleType: type, Capacity: capacity, Status: status || 'Available' };
}
function driver(id, status) {
  return { DriverID: id, Status: status || 'Available', DriverName: id, Email: id + '@example.com' };
}
function booking(id, vehicleId, driverId, start, startTime, end, endTime, status) {
  return {
    BookingID: id,
    VehicleID: vehicleId || '',
    DriverID: driverId || '',
    StartDate: start,
    StartTime: startTime,
    EndDate: end,
    EndTime: endTime,
    Status: status || 'Approved',
    Department: 'ฝ่ายไอที',
    CreatedBy: id + '@example.com'
  };
}
const req = {
  VehicleType: 'รถตู้',
  Passengers: 3,
  StartDate: '2026-12-10',
  StartTime: '08:00',
  EndDate: '2026-12-10',
  EndTime: '17:00'
};

/* ------------------------------------------------------------------ */
test('generateBookingId starts at 0001 and increments within the month', () => {
  assert.equal(R.generateBookingId('2026-12-01', []), 'BK-202612-0001');
  assert.equal(
    R.generateBookingId('2026-12-05', ['BK-202612-0001', 'BK-202612-0007']),
    'BK-202612-0008'
  );
});

test('generateBookingId ignores other months and prefixes', () => {
  assert.equal(
    R.generateBookingId('2026-12-05', ['BK-202611-0009', 'BK-202612-0002', 'RUN-202612-0050']),
    'BK-202612-0003'
  );
  assert.equal(R.generateBookingId('2026-01-01', [], 'RUN'), 'RUN-202601-0001');
});

test('generateBookingId pads to four digits and survives month rollover', () => {
  assert.equal(R.generateBookingId('2027-01-01', ['BK-202612-0099']), 'BK-202701-0001');
  assert.equal(R.generateBookingId('2026-12-01', ['BK-202612-9999']), 'BK-202612-10000');
});

test('generateBookingId rejects a bad date', () => {
  assert.throws(() => R.generateBookingId('10/12/2026', []));
});

/* ------------------------------------------------------------------ */
test('overlaps handles touching, nested, identical and disjoint windows', () => {
  const h = 3600000;
  assert.equal(R.overlaps(0, 2 * h, 2 * h, 4 * h), false, 'back-to-back allowed');
  assert.equal(R.overlaps(0, 4 * h, h, 2 * h), true, 'nested');
  assert.equal(R.overlaps(0, 4 * h, 0, 4 * h), true, 'identical');
  assert.equal(R.overlaps(0, h, 2 * h, 3 * h), false, 'disjoint');
  assert.equal(R.overlaps(0, h, NaN, h), false, 'invalid input');
});

test('toMillis_ is timezone-stable', () => {
  assert.equal(R.toMillis_('2026-12-10', '08:00'), Date.UTC(2026, 11, 10, 8, 0));
  assert.equal(R.toMillis_('2026-12-10', '08:00'), R.toMillis_('2026-12-10', '08:00'));
});

test('hasConflict_ ignores non-active and excluded bookings', () => {
  const rows = [booking('BK-1', 'V001', 'D001', '2026-12-10', '09:00', '2026-12-10', '12:00', 'Approved')];
  const start = R.toMillis_('2026-12-10', '10:00');
  const end = R.toMillis_('2026-12-10', '11:00');
  assert.equal(R.hasConflict_(rows, 'VehicleID', 'V001', start, end), true);
  assert.equal(R.hasConflict_(rows, 'VehicleID', 'V001', start, end, 'BK-1'), false);
  rows[0].Status = 'Completed';
  assert.equal(R.hasConflict_(rows, 'VehicleID', 'V001', start, end), false);
});

/* ------------------------------------------------------------------ */
test('validateBooking accepts a complete payload', () => {
  const errors = R.validateBooking({
    RequestDate: '2026-12-01',
    Requester: 'วิชัย',
    Department: 'ฝ่ายไอที',
    Phone: '0812345678',
    Purpose: 'ประชุม',
    Destination: 'สำนักงานใหญ่',
    Province: 'กรุงเทพมหานคร',
    StartDate: '2026-12-10',
    StartTime: '08:00',
    EndDate: '2026-12-10',
    EndTime: '17:00',
    Passengers: 3,
    VehicleType: 'รถเก๋ง'
  }, { today: '2026-12-01', departments: ['ฝ่ายไอที'] });
  assert.equal(errors.length, 0, errors.join(' | '));
});

test('validateBooking reports missing fields and bad ranges', () => {
  const errors = R.validateBooking({}, {});
  assert.ok(errors.length >= 10);
  const bad = R.validateBooking({
    RequestDate: '2026-12-01', Requester: 'x', Department: 'ฝ่ายไอที', Phone: '1',
    Purpose: 'p', Destination: 'd', Province: 'p',
    StartDate: '2026-12-10', StartTime: '18:00', EndDate: '2026-12-10', EndTime: '08:00',
    Passengers: 0, VehicleType: 'รถเก๋ง'
  }, {});
  assert.ok(bad.some(e => e.includes('สิ้นสุด')));
  assert.ok(bad.some(e => e.includes('ผู้โดยสาร')));
});

test('validateBooking blocks past dates and foreign departments when scoped', () => {
  const base = {
    RequestDate: '2026-12-01', Requester: 'x', Department: 'ฝ่ายการเงิน', Phone: '1',
    Purpose: 'p', Destination: 'd', Province: 'p',
    StartDate: '2020-01-01', StartTime: '08:00', EndDate: '2020-01-01', EndTime: '09:00',
    Passengers: 2, VehicleType: 'รถเก๋ง'
  };
  const errors = R.validateBooking(base, { today: '2026-12-01', departments: ['ฝ่ายไอที'] });
  assert.ok(errors.some(e => e.includes('ย้อนหลัง')));
  assert.ok(errors.some(e => e.includes('หน่วยงาน')));
});

/* ------------------------------------------------------------------ */
test('pickVehicle chooses the smallest fitting free vehicle', () => {
  const vehicles = [
    vehicle('V001', 'รถตู้', 12),
    vehicle('V002', 'รถตู้', 6),
    vehicle('V003', 'รถตู้', 4),
    vehicle('V004', 'รถเก๋ง', 4),
    vehicle('V005', 'รถตู้', 20, 'Maintenance')
  ];
  const picked = R.pickVehicle(vehicles, [], req);
  assert.equal(picked.VehicleID, 'V003');
});

test('pickVehicle skips conflicts but allows back-to-back', () => {
  const vehicles = [vehicle('V001', 'รถตู้', 6), vehicle('V002', 'รถตู้', 12)];
  const overlapping = [booking('BK-9', 'V001', '', '2026-12-10', '09:00', '2026-12-10', '10:00')];
  assert.equal(R.pickVehicle(vehicles, overlapping, req).VehicleID, 'V002');

  const backToBack = [booking('BK-9', 'V001', '', '2026-12-10', '06:00', '2026-12-10', '08:00')];
  assert.equal(R.pickVehicle(vehicles, backToBack, req).VehicleID, 'V001');
});

test('pickVehicle returns null when capacity or type cannot be met', () => {
  const vehicles = [vehicle('V001', 'รถเก๋ง', 4)];
  assert.equal(R.pickVehicle(vehicles, [], req), null);
  assert.equal(R.pickVehicle([vehicle('V001', 'รถตู้', 2)], [], req), null);
});

test('pickDriver chooses the lowest available id and honours conflicts', () => {
  const drivers = [driver('D002'), driver('D001'), driver('D003', 'OnLeave')];
  assert.equal(R.pickDriver(drivers, [], req).DriverID, 'D001');
  const busy = [booking('BK-1', '', 'D001', '2026-12-10', '09:00', '2026-12-10', '12:00')];
  assert.equal(R.pickDriver(drivers, busy, req).DriverID, 'D002');
  assert.equal(R.pickDriver([driver('D001', 'OnLeave')], [], req), null);
});

/* ------------------------------------------------------------------ */
test('canTransition encodes the approval and trip lifecycle', () => {
  assert.equal(R.canTransition('Pending', 'Approved', 'Admin'), true);
  assert.equal(R.canTransition('Pending', 'Approved', 'Manager'), true);
  assert.equal(R.canTransition('Pending', 'Approved', 'User'), false);
  assert.equal(R.canTransition('Pending', 'Cancelled', 'User', { isOwner: true }), true);
  assert.equal(R.canTransition('Pending', 'Cancelled', 'User', { isOwner: false }), false);
  assert.equal(R.canTransition('Approved', 'InProgress', 'Driver', { isAssignedDriver: true }), true);
  assert.equal(R.canTransition('Approved', 'InProgress', 'Driver', { isAssignedDriver: false }), false);
  assert.equal(R.canTransition('Approved', 'InProgress', 'Admin'), true);
  assert.equal(R.canTransition('InProgress', 'Completed', 'Driver', { isAssignedDriver: true }), true);
  assert.equal(R.canTransition('InProgress', 'Completed', 'User'), false);
  assert.equal(R.canTransition('Approved', 'Cancelled', 'User', { isOwner: true, beforeStart: true }), true);
  assert.equal(R.canTransition('Approved', 'Cancelled', 'User', { isOwner: true, beforeStart: false }), false);
  assert.equal(R.canTransition('Completed', 'Cancelled', 'Admin'), false);
  assert.equal(R.canTransition('Rejected', 'Approved', 'Admin'), false);
  assert.equal(R.canTransition('Pending', 'Pending', 'Admin'), false);
});

test('canEdit: admin may correct any booking, everyone else only Pending', () => {
  assert.equal(R.canEdit('Pending', 'User', true), true);
  assert.equal(R.canEdit('Pending', 'User', false), false);
  assert.equal(R.canEdit('Pending', 'Manager', false, true), true);
  assert.equal(R.canEdit('Pending', 'Manager', false, false), false);

  ['Approved', 'InProgress', 'Completed', 'Rejected', 'Cancelled'].forEach((status) => {
    assert.equal(R.canEdit(status, 'Admin', false), true, 'admin must fix ' + status);
    assert.equal(R.canEdit(status, 'User', true), false, 'owner must not edit ' + status);
    assert.equal(R.canEdit(status, 'Manager', false, true), false, 'manager must not edit ' + status);
  });
});

test('canCancel respects ownership and trip start', () => {
  const start = 1000;
  assert.equal(R.canCancel('Pending', 'User', true, start, 0), true);
  assert.equal(R.canCancel('Pending', 'User', false, start, 0), false);
  assert.equal(R.canCancel('Approved', 'User', true, start, 999), true);
  assert.equal(R.canCancel('Approved', 'User', true, start, 1000), false, 'cannot cancel at start');
  assert.equal(R.canCancel('Approved', 'Admin', false, start, 999), true);
  assert.equal(R.canCancel('Completed', 'Admin', true, start, 0), false);
  assert.equal(R.canCancel('Rejected', 'Admin', true, start, 0), false);
});

test('canViewBooking_ scopes visibility by role', () => {
  const b = { Department: 'ฝ่ายไอที', CreatedBy: 'user@example.com', DriverID: 'D001' };
  assert.equal(R.canViewBooking_({ Role: 'Admin' }, b), true);
  assert.equal(R.canViewBooking_({ Role: 'Manager', Department: 'ฝ่ายไอที' }, b), true);
  assert.equal(R.canViewBooking_({ Role: 'Manager', Department: 'ฝ่ายบุคคล' }, b), false);
  assert.equal(R.canViewBooking_({ Role: 'Driver', Email: 'd@example.com' }, b, 'D001'), true);
  assert.equal(R.canViewBooking_({ Role: 'Driver', Email: 'd@example.com' }, b, 'D002'), false);
  assert.equal(R.canViewBooking_({ Role: 'User', Email: 'user@example.com' }, b), true);
  assert.equal(R.canViewBooking_({ Role: 'User', Email: 'other@example.com' }, b), false);
});

/* ------------------------------------------------------------------ */
test('signToken / verifyToken round-trip and reject tampering', () => {
  const secret = 'test-secret';
  const token = R.signToken('BK-202612-0001', secret);
  assert.equal(R.verifyToken(token, secret), 'BK-202612-0001');
  assert.equal(R.verifyToken(token, 'wrong-secret'), null);
  assert.equal(R.verifyToken('BK-202612-0001.deadbeef', secret), null);
  assert.equal(R.verifyToken('garbage', secret), null);
  assert.equal(R.verifyToken(null, secret), null);
});
