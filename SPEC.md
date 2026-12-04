# SPEC — ระบบจองยานพาหนะออนไลน์ (Vehicle Booking System)

Status: **Approved** (breakpoint closed 2026-12-04)
Source: 6 photographed spec pages in `images/` + breakpoint decisions
Deliverable: a deployable Google Apps Script Web App backed by Google Sheets.

---

## 1. Overview

An internal web application for requesting, approving, assigning and tracking
official vehicle trips. Built with Google Apps Script, Google Sheets as the
database, and a single-page Bootstrap UI. Thai interface, English schema and
code identifiers.

### Goals
- Replace paper/chat vehicle requests with a traceable digital flow.
- Automatic, collision-free assignment of vehicle + driver.
- One dashboard for counts, charts and reports.
- Works on desktop and mobile, light and dark.

### Non-goals (v1)
- No native mobile app.
- No GPS tracking.
- No payroll/fuel-cost accounting.
- No multi-tenant / multi-organization support.

---

## 2. Architecture

```
Browser (Bootstrap 5 SPA)
   │  google.script.run  (JSON in / JSON out)
   ▼
Code.gs  ──►  Google Sheets (Users, Vehicles, Drivers, Bookings, Settings, AuditLog)
   ├──────►  Google Drive (attachments, daily backups)
   ├──────►  MailApp (email notifications)
   └──────►  LINE Messaging API (stubbed, config-gated)
```

- Web App: execute as **Me**, access **Anyone with Google account**.
- Timezone: **Asia/Bangkok** (all date/time logic).
- Identity: `Session.getActiveUser().getEmail()`; authorization comes from the
  `Users` sheet allow-list, not from the Google domain.
- Dates stored as `YYYY-MM-DD` text, times as `HH:MM` text (no timezone drift).
- Secrets (QR signing key, LINE token) live in Script Properties, never sheets.

### Source layout (decided: all-in-one)

| File | Contents |
|---|---|
| `Code.gs` | All server code: config, adapters, pure rules, services, triggers, `doGet`, `setupSpreadsheet()`. Ends with a `module.exports` guard so Node can load the pure rules. |
| `Index.html` | Single-page app: inline `<style>`, inline `<script>`, all views (login, dashboard, bookings, approval, vehicles, drivers, users, calendar, reports, status, settings). |
| `appsscript.json` | Manifest (webapp access, timezone, scopes). |
| `README.md` | Setup + deploy instructions. |
| `tests/rules.test.js` | Node `node:test` suite for the pure rules. |
| `tests/integration.test.js` | End-to-end server flow against an in-memory fake of the GAS services. |
| `VehicleBooking_System.xlsx` | Default spreadsheet (schema + seed + settings + sheet dashboard). |

Rationale: the user chose a single Code.gs + single Index.html. Readability is
preserved with section banners; the Node export guard keeps the rules testable.

---

## 3. Roles & authentication

| Role | Capabilities |
|---|---|
| **Admin** | Everything: approve/reject any department, assign, cancel anytime, manage vehicles/drivers/users/settings, reports, backup, audit. |
| **Manager** | Approve/reject bookings **of their own department** only; create/view/edit own bookings. Cannot override other departments. |
| **User** | Create bookings, view/edit/cancel own bookings (edit while Pending). |
| **Driver** | Log in, view **only assigned** trips, mark start (`InProgress`) and complete (`Completed`). No booking creation. |

Rules:
- Email not present in `Users` (or `Status != Active`) → access-denied screen.
- Role `Driver` is linked to a `Drivers` row by matching `Email`.
- First Admin: the account that deploys the Web App is auto-added as `Admin` on
  first `setupSpreadsheet()` run if no Admin exists.
- If a department has **no Manager**, its new bookings escalate to all Admins.
- Users with `Role=Manager` and a `Department` approve that department.
- Admin can approve any department (override).
- Role/department changes take effect on the next request (session re-read).

---

## 4. Data model

Header order below is canonical. `setupSpreadsheet()` creates exactly this.

### Users
| Column | Type | Notes |
|---|---|---|
| UserID | text | `U001` |
| Name | text | |
| Email | text | unique, lowercase |
| Role | enum | `Admin, Manager, User, Driver` |
| Department | text | from Settings `DEPARTMENTS` |
| Phone | text | |
| Status | enum | `Active, Inactive` |

### Vehicles
| Column | Type | Notes |
|---|---|---|
| VehicleID | text | `V001` |
| LicensePlate | text | |
| VehicleType | enum | `รถเก๋ง, รถตู้, รถกระบะ, รถบัส, รถบรรทุก` |
| Capacity | int | seats |
| Status | enum | `Available, Unavailable, Maintenance` |
| PhotoURL | text | Drive link |
| Notes | text | |

### Drivers
| Column | Type | Notes |
|---|---|---|
| DriverID | text | `D001` |
| DriverName | text | |
| Phone | text | |
| LicenseType | text | |
| Status | enum | `Available, Unavailable, OnLeave` |
| Email | text | links to Users |

### Bookings
| # | Column | Type | Notes |
|---|---|---|---|
| A | BookingID | text | `BK-YYYYMM-####`, generated |
| B | RequestDate | date text | |
| C | Requester | text | |
| D | Department | text | |
| E | Phone | text | |
| F | Purpose | text | |
| G | Destination | text | |
| H | Province | text | |
| I | StartDate | date text | |
| J | StartTime | time text | |
| K | EndDate | date text | |
| L | EndTime | time text | |
| M | Passengers | int | |
| N | VehicleType | enum | requested type |
| O | AttachmentURL | text | Drive link |
| P | Notes | text | |
| Q | Status | enum | see state machine |
| R | VehicleID | text | assigned |
| S | DriverID | text | assigned |
| T | ApprovedBy | email | |
| U | ApprovedAt | datetime text | |
| V | RejectReason | text | |
| W | AssignedAt | datetime text | |
| X | CompletedAt | datetime text | |
| Y | CreatedBy | email | |

### Settings
`Key | Value | Description` — keys: `SYSTEM_NAME`, `TIMEZONE`, `BOOKING_PREFIX`,
`DEPARTMENTS`, `DRIVE_ROOT_FOLDER_ID`, `BACKUP_FOLDER_ID`, `BACKUP_TIME`,
`REMINDER_HOURS`, `EMAIL_SENDER_NAME`, `LINE_ENABLED`, `LINE_CHANNEL_TOKEN`,
`QR_MODE`.

### AuditLog
`Timestamp | Email | Role | Action | Entity | EntityID | Details`

### Enums (canonical stored values)

| Domain | Values |
|---|---|
| Role | `Admin, Manager, User, Driver` |
| User status | `Active, Inactive` |
| Vehicle status | `Available, Unavailable, Maintenance` |
| Driver status | `Available, Unavailable, OnLeave` |
| Booking status | `Pending, Approved, InProgress, Completed, Rejected, Cancelled` |

Thai labels: Pending=รออนุมัติ, Approved=อนุมัติแล้ว, InProgress=กำลังเดินทาง,
Completed=เสร็จสิ้นภารกิจ, Rejected=ไม่อนุมัติ, Cancelled=ยกเลิก.
`Cancelled` is required by the spec's own cancellation-notification requirement.

---

## 5. Business rules

### 5.1 Booking number
`BK-YYYYMM-####`, where `YYYYMM` is the **request date**, and `####` is the next
zero-padded sequence within that month (max existing +1, starting `0001`).
Generation must be safe against concurrent creates: re-read the month's IDs
immediately before writing and retry once on collision.

### 5.2 Validation
Required: RequestDate, Requester, Department, Phone, Purpose, Destination,
Province, StartDate, StartTime, EndDate, EndTime, Passengers, VehicleType.
- `Passengers ≥ 1`.
- `StartDateTime < EndDateTime`.
- `StartDate ≥ today` on create (admins may back-date with a warning — v1: block,
  keep it simple).
- `Department` must exist in Settings `DEPARTMENTS`.
- Attachment ≤ 20 MB, PDF/JPG/PNG only.

### 5.3 Conflict detection
Two trips conflict when their `[start, end)` datetime intervals overlap:
```
overlap = startA < endB && startB < endA
```
Back-to-back (`endA == startB`) is allowed. A resource is free only if it is
`Available` **and** has no overlapping trip in `Pending`/`Approved`/`InProgress`.
One shared rule applies to both `VehicleID` and `DriverID`.

### 5.4 Automatic assignment (on approval)
Given a booking and its window:
1. Vehicles: `Status=Available`, `VehicleType == booking.VehicleType`,
   `Capacity ≥ Passengers`, no conflict.
2. Pick the **smallest capacity** (tie: lowest `VehicleID`).
3. Drivers: `Status=Available`, no conflict; pick lowest `DriverID`.
4. Write `VehicleID`, `DriverID`, `AssignedAt`, status `Approved`,
   `ApprovedBy`, `ApprovedAt`.

No capacity/type match or no free driver ⇒ **auto-reject** (5.5).

### 5.5 Auto-reject
Resource check runs **only when a manager/admin clicks Approve**.
If no valid vehicle or driver exists:
- Status ⇒ `Rejected`
- `RejectReason` ⇒ `ไม่มีรถหรือพนักงานขับรถว่างในช่วงเวลาที่ขอ`
- `ApprovedBy`/`ApprovedAt` record the actor and time
- requester notified; the booking may be cloned/rebooked later.

Manual reject: same outcome with the manager's own reason (required).

### 5.6 State machine
```
Pending ──approve+assign──► Approved ──driver start──► InProgress ──complete──► Completed
   │                           │
   ├──reject / auto-reject────► Rejected
   └──cancel──► Cancelled ◄────┘ (requester before start, admin anytime)
```
- `InProgress → Completed` by assigned Driver or Admin.
- No transition out of `Completed`, `Rejected`, `Cancelled`.
- Every transition writes an audit row and sends the matching email.

### 5.7 Edit / cancel / visibility
- Edit allowed only while `Pending`, by owner, dept Manager, or Admin.
- Cancel: owner while `Pending` or `Approved` **and before StartDateTime**;
  Admin at any non-terminal status.
- Visibility: User=own; Manager=own department; Admin=all; Driver=assigned only.
  Calendar and reports obey the same scope.

---

## 6. Functional modules

| ID | Module | Requirements |
|---|---|---|
| M1 | Login | Auto-detect Google email; allow-list check; friendly denied screen; role badge in header. |
| M2 | Booking form | All fields from §4; auto number on save; department/type dropdowns; attachment upload; client+server validation; SweetAlert2 confirmations. |
| M3 | Booking list | DataTables (search, sort, page, status filter, date range, department filter); role-scoped; row actions edit/cancel/approve/reject/start/complete per role+status. |
| M4 | Approval | Manager sees own-dept Pending queue; Admin sees all; approve with auto-assign result or explicit reject reason; shows why a request was auto-rejected. |
| M5 | Vehicles | CRUD; photo upload; status badges; cannot delete a vehicle with active trips (block with message). |
| M6 | Drivers | CRUD; email link; status; cannot delete with active trips. |
| M7 | Assignment | Fully automatic per §5.4; Admin may manually reassign an Approved trip (conflict-checked) — needed for ops exceptions. |
| M8 | Calendar | FullCalendar day/week/month; events colored by status; click → booking detail; role-scoped. |
| M9 | Dashboard | Counts: total, Pending, Approved, InProgress, Completed, Rejected/Cancelled, vehicles, free vehicles, free drivers. Charts: monthly usage, by department, per vehicle. |
| M10 | Notifications | Email on create/approve/reject/cancel/start/complete; reminders at 24h and 2h before StartDateTime. LINE behind `LINE_ENABLED`. |
| M11 | Reports | Monthly, by department, per vehicle, per driver; date-range picker; export PDF (HtmlService print view) and Excel (SheetJS). |
| M12 | QR status | QR on booking detail → signed URL → read-only status page; requires Google login; token = HMAC-SHA256(BookingID + secret). |
| M13 | Users/Settings | Admin CRUD for users (role, department, status) and Settings; guard: cannot demote/delete the last active Admin or self-deactivate. |
| M14 | Audit/Backup | Every mutation logs to AuditLog; daily 01:00 copy to backup folder, keep last 30; `setupSpreadsheet()` seeds headers/validations/defaults. |

---

## 7. Notifications

| Event | Recipients |
|---|---|
| New booking | Requester + all Admins + department Manager(s)¹ |
| Approved | Requester + assigned Driver |
| Rejected (manual/auto) | Requester |
| Cancelled | Requester + Admins + assigned Driver (if any) |
| Started / Completed | Requester + Admins |
| Reminder 24h / 2h | Requester + assigned Driver + Admins |

¹ Ruling: the department Manager is added to new-booking mail because they are
the approver; without it the approval queue is invisible. Admin is also copied.

- Sender display name from `EMAIL_SENDER_NAME`; send as the deploying account.
- Failures are logged, never block the state transition.
- LINE messages are implemented but short-circuited when `LINE_ENABLED=FALSE`.

---

## 8. UI / UX

- Bootstrap 5, SweetAlert2, DataTables, Chart.js, Font Awesome, FullCalendar,
  SheetJS, QRCode.js — loaded from pinned CDNs.
- Thai labels and validation messages; English field names in code.
- Light theme default, dark-mode toggle persisted in `localStorage`.
- Responsive: sidebar collapses to a drawer under 992px; tables scroll.
- Status color system: Pending=amber, Approved=blue, InProgress=purple,
  Completed=green, Rejected=red, Cancelled=grey.
- Loading states on every `google.script.run` call; errors surface as toasts.
- Accessible: labels bound to inputs, focus-visible styles, ≥4.5:1 contrast,
  keyboard-operable dialogs.

---

## 9. Non-functional

- Batch sheet reads (read a range once per request); cache Settings in
  `PropertiesService` for 5 minutes.
- No secrets in the sheet or client; token signing key in Script Properties.
- Every server function validates role server-side (never trust the client).
- Email quota awareness: batch recipients, skip duplicates.
- All user-supplied text escaped before rendering (XSS).
- File uploads restricted by type/size and stored only in the configured folder.

---

## 10. Acceptance criteria

- **AC-01** An email absent from `Users` cannot enter the app and sees a denied screen.
- **AC-02** A `Driver` sees only trips assigned to them, and only those appear in their calendar.
- **AC-03** A `Manager` sees/approves only their department; a booking from another department is not in their queue.
- **AC-04** `Admin` can approve any department's booking.
- **AC-05** Creating a booking produces the next `BK-YYYYMM-####` and status `Pending`.
- **AC-06** Two overlapping bookings cannot both hold the same vehicle; the second approval auto-rejects.
- **AC-07** Back-to-back trips (`end == next start`) are allowed for the same vehicle.
- **AC-08** Approval auto-picks the smallest vehicle of the requested type with enough capacity.
- **AC-09** If no vehicle/driver is free, approval auto-rejects with the standard reason and notifies the requester.
- **AC-10** Rejection requires a reason (manual) and records `ApprovedBy`/`ApprovedAt`.
- **AC-11** Only `Pending` bookings are editable; approved bookings offer cancel/rebook instead.
- **AC-12** Requester cannot cancel after `StartDateTime`; Admin can cancel any non-terminal trip.
- **AC-13** Driver can move `Approved → InProgress → Completed`; invalid transitions are refused server-side.
- **AC-14** Dashboard counts match the sheet after create/approve/reject/complete.
- **AC-15** Calendar renders day/week/month and colors events by status.
- **AC-16** Reports export valid PDF and Excel for a chosen date range.
- **AC-17** QR opens the read-only status page after Google login and refuses a tampered token.
- **AC-18** Every mutation appears in `AuditLog` with actor, action, entity, timestamp.
- **AC-19** `setupSpreadsheet()` on an empty file creates all sheets, headers, validations and seed data without error, and is idempotent.
- **AC-20** Daily backup creates a dated copy and keeps at most 30.
- **AC-21** A department with no Manager notifies Admins instead of dead-ending.
- **AC-22** All UI text is Thai; all code/schema identifiers are English.
- **AC-23** Dark-mode preference survives reload; layout works at 375px width.
- **AC-24** Node rule tests pass with `node --test tests/`.
- **AC-25** `README.md` lets a new operator deploy from zero to a working Web App.

---

## 11. Tickets (build order)

| # | Ticket | Depends on | Verification |
|---|---|---|---|
| T1 | Scaffold: `appsscript.json`, `.clasp.json.example`, `Code.gs` skeleton, `Index.html` shell, `tests/` harness, `README.md` | — | `node --test` runs (0 tests), clasp push dry-run structure valid |
| T2 | Sheet layer: `setupSpreadsheet()`, `seedDemoData()`, read/write adapters, Settings cache | T1 | AC-19 on a copy; unit test adapters with fake sheet |
| T3 | Auth/session/roles + denied screen + header | T2 | AC-01..04 manual, server guard tests |
| T4 | Pure rules: number, validation, overlap, assign, transitions, token signing | T1 | AC-05..13 + AC-17 unit tests |
| T5 | Booking create/list/edit/cancel API + UI | T3,T4 | AC-05, AC-11, AC-12 |
| T6 | Approval + auto-assign/reject UI | T5 | AC-06..10 |
| T7 | Vehicles + Drivers CRUD | T3 | AC-24 area, manual CRUD |
| T8 | Users + Settings admin UI | T3 | last-admin guard test |
| T9 | Dashboard + charts | T5 | AC-14 |
| T10 | Calendar | T5 | AC-15 |
| T11 | Email notifications + reminders + LINE stub | T5,T6 | mail dry-run log, trigger install |
| T12 | Reports + PDF/Excel export | T5 | AC-16 |
| T13 | QR status page | T5 | AC-17 |
| T14 | Audit log + daily backup | T5 | AC-18, AC-20 |
| T15 | Polish: dark mode, responsive, filters, toasts, a11y | T5..T14 | AC-22, AC-23 |
| T16 | Deployment docs + final end-to-end verification | all | AC-25 |

"Everything in one pass" = all T1–T16 complete before calling the project done;
they are still built in this dependency order.

---

## 12. Test plan

Pure functions in `Code.gs` are exported for Node:

```js
if (typeof module !== "undefined") {
  module.exports = { generateBookingId, overlaps, pickVehicle, pickDriver,
                     validateBooking, canTransition, canEdit, signToken, verifyToken };
}
```

`node --test tests/rules.test.js tests/integration.test.js` covers:
- booking-number sequence, month rollover, gap handling, collision retry
- overlap: touching, nested, identical, zero-length (rejected)
- vehicle pick: type filter, capacity, smallest fit, tie-break, unavailable
- driver pick: status, conflict, lowest ID
- status transitions: every legal/illegal pair per role
- edit/cancel permissions per role and time
- validation: required fields, date order, passenger count
- token sign/verify + tamper rejection
- full server flow against an in-memory fake of the GAS services
  (`setupSpreadsheet` → create → approve → auto-assign → start → complete,
  auto-reject, reports, dashboard, permissions, settings, audit)
- the public API surface: helpers such as `readObjects_` are not exposed

GAS-only glue (SpreadsheetApp, MailApp, DriveApp, triggers) is verified manually
in the deployed app using a scripted checklist per ticket.

---

## 13. Deployment

1. Create a Google Sheet (or import `VehicleBooking_System.xlsx`).
2. Extensions → Apps Script; add `appsscript.json`, `Code.gs`, `Index.html`.
3. Run `setupSpreadsheet()` once, authorize; it seeds sheets + first Admin.
4. Replace `example.com` seed emails with real Google accounts.
5. Set `DRIVE_ROOT_FOLDER_ID` and `BACKUP_FOLDER_ID` in Settings.
6. Deploy → Web App → execute as **Me**, access **Anyone with Google account**.
7. Install triggers: `dailyBackup`, `hourlyReminder` (created by `setupTriggers()`).
8. Open the URL, sign in with an Admin account, verify dashboard.

`clasp` is optional but supported: copy `.clasp.json.example` to `.clasp.json`,
set the script ID, then `clasp push`.

---

## 14. Decisions log

| # | Decision | Value |
|---|---|---|
| D1 | Stack | Google Apps Script + Sheets |
| D2 | Scope | All modules in one pass |
| D3 | Source shape | `Code.gs` + `Index.html` only (SPA) |
| D4 | Testing | Pure rules + Node `node:test`; export bridge in Code.gs |
| D5 | Login | Google account email, Users allow-list (mixed Gmail) |
| D6 | Web App access | Execute as Me / Anyone with Google account |
| D7 | Approval | Dept Manager; Admin override; escalate to Admin if no manager |
| D8 | Assignment | Fully automatic at approval |
| D9 | No resource | Auto-reject at approval attempt |
| D10 | Pick rule | Smallest fitting vehicle; lowest-ID free driver |
| D11 | Statuses | Pending/Approved/InProgress/Completed/Rejected/**Cancelled** |
| D12 | Booking no. | `BK-YYYYMM-####` |
| D13 | Conflict | Overlap blocked; back-to-back allowed |
| D14 | Edit | Pending only |
| D15 | Cancel | Owner before start; Admin anytime non-terminal |
| D16 | Visibility | User own / Manager dept / Admin all / Driver assigned |
| D17 | Attachments | Drive folder per booking |
| D18 | Notifications | Email now; LINE config-gated |
| D19 | Reminders | 24h and 2h before |
| D20 | QR | Signed token, Google login required |
| D21 | Extras | Audit, daily backup, seed data |
| D22 | First admin | Deploying account |
| D23 | Language | Thai UI, English schema |
| D24 | Departments | Managed list in Settings, dropdown in UI |
| D25 | Users UI | Admin-only User Management page added |
| D26 | Calendar | FullCalendar via CDN |

### Rulings (agent decisions, reversible)
- `Cancelled` added to the status enum — required by the spec's cancellation email.
- New-booking email also goes to the department Manager — required for approval to function.
- Emails for approve/reject go to requester; driver is copied on approval and reminders.
- No license-class enforcement (e.g. bus license for bus) in v1.
- Back-dated bookings blocked on create in v1.
- Admin manual reassignment allowed on Approved trips (ops exception).
- IDs are `U###`, `V###`, `D###`; booking sequence resets monthly.

---

## 15. Open items (need user input at deploy time)

- Real Google account emails for the first Admin, managers, users, drivers.
- Drive root folder ID and backup folder ID.
- LINE channel access token (only if LINE is enabled).
- Confirm the department list (`ฝ่ายบริหาร, ฝ่ายบุคคล, ฝ่ายไอที, ฝ่ายการเงิน, ฝ่ายปฏิบัติการ`).
