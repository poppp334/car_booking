# ระบบจองยานพาหนะออนไลน์ — Vehicle Booking System

Two deployables live in this repo:

| Path | What | Where |
|---|---|---|
| `docs/` | Static SPA (login, user area, admin area) — **use this** | GitHub Pages |
| `Code.gs` | Apps Script backend + Google Sheets as the database | Apps Script Web App |
| `Index.html` | Legacy all-in-one Apps Script UI | Apps Script Web App |

The static site talks to the backend through a JSONP `doGet` endpoint
(`?action=...&args=[...]&token=...&callback=...`), because Apps Script sends no
CORS headers. Set the backend URL in `docs/assets/config.js`.


Web application for requesting, approving, assigning and tracking official
vehicle trips. Built with **Google Apps Script + Google Sheets**, a single-page
**Bootstrap 5** UI, Thai interface, and English schema/code.

- `SPEC.md` — approved requirements, rules, acceptance criteria, tickets.
- `Code.gs` — all server logic + pure rules (Node-testable).
- `Index.html` — the whole SPA (inline CSS/JS, client-side routing).
- `VehicleBooking_System.xlsx` — default spreadsheet (schema + seed + settings).
- `tests/rules.test.js` — unit tests for booking/conflict/assignment rules.
- `tests/integration.test.js` — end-to-end server flow against an in-memory
  fake of the Google Apps Script services.

---

## Quick start (deployed Web App)

1. **Create the spreadsheet**
   - Import `VehicleBooking_System.xlsx` into Google Drive and open it with
     Google Sheets, **or** create a blank Sheet (the next step builds it).
2. **Open the script editor**
   - From the Sheet: `Extensions → Apps Script`.
3. **Add the files**
   - Replace the default `Code.gs` with this repo's `Code.gs`.
   - Create an HTML file named `Index` and paste `Index.html`.
   - Replace `appsscript.json` (enable `Project Settings → Show "appsscript.json"`).
4. **Run `setupSpreadsheet()` once**
   - Authorize the requested scopes.
   - It creates all sheets/headers/validations, writes default settings,
     seeds demo data, installs triggers, makes the deploying account the first
     Admin, and **prints the first username/password** (username `admin`).
   - Copy that password from the execution log — it is stored hashed and cannot
     be recovered later.
5. **Set Drive folders**
   - Run the web app, open `ตั้งค่าระบบ`, and set:
     - `DRIVE_ROOT_FOLDER_ID` — folder for booking attachments.
     - `BACKUP_FOLDER_ID` — folder for daily backups.
6. **Replace demo emails**
   - In `ผู้ใช้งาน`, replace every `@example.com` with real Google accounts.
7. **Deploy**
   - `Deploy → New deployment → Web app`
   - Execute as: **Me**
   - Who has access: **Anyone with Google account**
8. **Open the URL** and sign in with an Admin account.

### Optional: clasp

```bash
npm i -g @google/clasp
cp .clasp.json.example .clasp.json   # then paste your script ID
clasp login
clasp push
clasp open
```

`.claspignore` only pushes `appsscript.json`, `Code.gs`, `Index.html`.

---

## Roles

| Role | Can do |
|---|---|
| **Admin** | Everything; approves any department; manages vehicles, drivers, users, settings; backup/audit. |
| **Manager** | Approves bookings of their own department; creates/edits/cancels own requests. |
| **User** | Creates requests; edits while Pending; cancels own before departure. |
| **Driver** | Sees only assigned trips; starts and completes them. |

Access uses **username + password**, stored in the `Users` sheet as a salted,
iterated SHA-256 hash. New people register from the login screen and land in the
sheet with status `Pending` until an Admin approves them (role + department).
Sessions are HMAC-signed tokens that expire after 12 hours and are re-validated
against the sheet on every call, so deactivating an account takes effect at once.

---

## Core rules

- Booking number: `BK-YYYYMM-####` (monthly sequence, generated server-side).
- Approval: Manager (own department) or Admin → system auto-picks the
  **smallest fitting vehicle** of the requested type and the **lowest-ID free
  driver**.
- No free vehicle/driver at approval → **auto-reject** with reason
  `ไม่มีรถหรือพนักงานขับรถว่างในช่วงเวลาที่ขอ`.
- Conflict: `[start, end)` overlap is blocked; back-to-back is allowed.
- Status flow: `Pending → Approved → InProgress → Completed`,
  plus `Rejected` and `Cancelled`.
- Edit only while `Pending`. Cancel: owner before departure, Admin anytime
  non-terminal.
- Visibility: user own / manager department / admin all / driver assigned.
- Attachments: PDF/JPG/PNG ≤ 20 MB, one folder per booking under the configured
  Drive root.
- Email on create/approve/reject/cancel/start/complete + reminders 24 h and 2 h
  before departure. LINE is config-gated (`LINE_ENABLED`).

---

## Sheets

`Users`, `Vehicles`, `Drivers`, `Bookings`, `Settings`, `AuditLog`
(plus `README` and `Dashboard` in the xlsx import).

`setupSpreadsheet()` is idempotent: it creates missing sheets, writes canonical
headers, applies dropdown validations and adds missing settings keys without
deleting existing rows.

### Settings keys

| Key | Purpose |
|---|---|
| `SYSTEM_NAME` | Title in the UI |
| `TIMEZONE` | `Asia/Bangkok` |
| `BOOKING_PREFIX` | `BK` |
| `DEPARTMENTS` | Comma-separated department list |
| `DRIVE_ROOT_FOLDER_ID` | Attachments folder |
| `BACKUP_FOLDER_ID` | Backup folder |
| `BACKUP_TIME` | Daily backup hour |
| `REMINDER_HOURS` | `24,2` |
| `EMAIL_SENDER_NAME` | Email display name |
| `LINE_ENABLED` | `TRUE` / `FALSE` |
| `LINE_CHANNEL_TOKEN` | LINE Messaging API token |
| `QR_MODE` | `signed_login` |

---

## Tests

```bash
npm test
# or
node --test tests/rules.test.js tests/integration.test.js
```

25 tests cover booking-number generation, overlap/back-to-back, validation,
vehicle/driver selection, status transitions, edit/cancel/visibility
permissions, QR token signing, and a full server flow (setup → create →
approve → auto-assign → start → complete, auto-reject, reports, dashboard,
permissions, settings, audit). The suites load `Code.gs` in a VM; the
integration suite supplies an in-memory fake of SpreadsheetApp, Session,
MailApp, DriveApp, ScriptApp and friends, so no Google account is needed.

Apps Script-only glue (Sheets, Drive, Mail, triggers) is tested manually in the
deployed Web App.

---

## Security notes

- Every browser call goes through a single `api()` gateway that verifies the
  session token before dispatching; only `auth*` actions are open. No other
  server function is reachable from `google.script.run`.
- Authorization is enforced **server-side** in every mutating function; the UI
  only hides buttons. A hidden menu item is not the protection.
- QR links carry an HMAC-SHA256 signature (secret in Script Properties) and
  still require a Google login.
- No secrets in the spreadsheet or client; the LINE token and QR secret stay in
  Script Properties / Settings (Admin-only UI).
- The Web App is reachable anonymously at the URL, but nothing runs before a
  valid session token is presented; passwords are never stored in plain text.
- Choose a strong first password: the bootstrap password is printed once by
  `setupSpreadsheet()` and should be changed from the key icon in the top bar.

---

## Known setup caveats

- The deploying account becomes the first Admin; replace `@example.com` seeds
  before inviting real users.
- `DRIVE_ROOT_FOLDER_ID` must be set before uploading attachments.
- Email quota depends on the Google account tier.
- `ScriptApp.getService().getUrl()` is only meaningful after the first deploy.
- The bundled `VehicleBooking_System.xlsx` is a local file; import it into Drive
  to get a native Google Sheet (or let `setupSpreadsheet()` build a blank one).
