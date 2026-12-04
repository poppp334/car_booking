'use strict';

const api = window.VBS.api;

/* ============================== helpers ============================== */
const $ = (sel, root) => (root || document).querySelector(sel);
const $$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));
const esc = (v) => String(v === null || v === undefined ? '' : v).replace(/[&<>"']/g, (c) => ({
  '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
}[c]));

const STATUS_LABEL = {
  Pending: 'รออนุมัติ', Approved: 'อนุมัติแล้ว', InProgress: 'กำลังเดินทาง',
  Completed: 'เสร็จสิ้นภารกิจ', Rejected: 'ไม่อนุมัติ', Cancelled: 'ยกเลิก'
};
const ROLE_LABEL = { Admin: 'ผู้ดูแลระบบ', Manager: 'ผู้จัดการฝ่าย', User: 'ผู้ใช้งาน', Driver: 'พนักงานขับรถ' };
const VEHICLE_TYPES = ['รถเก๋ง', 'รถตู้', 'รถกระบะ', 'รถบัส', 'รถบรรทุก'];

const PAGE_TITLE = {
  dashboard: 'แดชบอร์ด', 'new-booking': 'จองรถ', my: 'การจองของฉัน', trips: 'งานของฉัน',
  calendar: 'ปฏิทินการใช้งาน', approvals: 'คำขอรออนุมัติ', bookings: 'การจองทั้งหมด',
  vehicles: 'จัดการรถ', drivers: 'พนักงานขับรถ', users: 'ผู้ใช้และสิทธิ์',
  reports: 'รายงาน', settings: 'ตั้งค่าระบบ', audit: 'บันทึกการใช้งาน', status: 'สถานะการจอง'
};

/* Menu is grouped so each role lands in its own area, not one admin screen. */
const NAV = [
  {
    section: 'ของฉัน',
    items: [
      { id: 'dashboard', icon: 'fa-gauge-high', label: 'แดชบอร์ด', roles: ['Admin', 'Manager', 'User', 'Driver'] },
      { id: 'new-booking', icon: 'fa-square-plus', label: 'จองรถ', roles: ['Admin', 'Manager', 'User'] },
      { id: 'my', icon: 'fa-list-check', label: 'การจองของฉัน', roles: ['Admin', 'Manager', 'User'] },
      { id: 'trips', icon: 'fa-route', label: 'งานของฉัน', roles: ['Driver', 'Admin'] },
      { id: 'calendar', icon: 'fa-calendar-days', label: 'ปฏิทิน', roles: ['Admin', 'Manager', 'User', 'Driver'] }
    ]
  },
  {
    section: 'อนุมัติ',
    items: [
      { id: 'approvals', icon: 'fa-stamp', label: 'คำขอรออนุมัติ', roles: ['Admin', 'Manager'] },
      { id: 'reports', icon: 'fa-chart-column', label: 'รายงาน', roles: ['Admin', 'Manager'] }
    ]
  },
  {
    section: 'ผู้ดูแลระบบ',
    items: [
      { id: 'bookings', icon: 'fa-table-list', label: 'การจองทั้งหมด', roles: ['Admin'] },
      { id: 'vehicles', icon: 'fa-van-shuttle', label: 'รถ', roles: ['Admin'] },
      { id: 'drivers', icon: 'fa-id-card', label: 'พนักงานขับรถ', roles: ['Admin'] },
      { id: 'users', icon: 'fa-users-gear', label: 'ผู้ใช้และสิทธิ์', roles: ['Admin'] },
      { id: 'settings', icon: 'fa-sliders', label: 'ตั้งค่า', roles: ['Admin'] },
      { id: 'audit', icon: 'fa-clock-rotate-left', label: 'บันทึกการใช้งาน', roles: ['Admin'] }
    ]
  }
];

const state = {
  session: null,
  settings: {},
  page: 'dashboard',
  dt: null,
  charts: [],
  calendar: null,
  qrToken: null,
  report: null
};

function role() { return (state.session && state.session.user && state.session.user.Role) || ''; }
function me() { return (state.session && state.session.user) || {}; }

function toast(icon, title) {
  Swal.fire({ toast: true, position: 'top-end', timer: 2600, showConfirmButton: false, icon: icon, title: title });
}
function fail(err) {
  Swal.fire({
    icon: 'error', title: 'เกิดข้อผิดพลาด',
    text: (err && err.message) ? err.message : String(err || 'ไม่ทราบสาเหตุ'),
    confirmButtonColor: '#2e75b6'
  });
}
async function confirmAction(title, text, confirmText) {
  const result = await Swal.fire({
    icon: 'question', title: title, text: text || '', showCancelButton: true,
    confirmButtonText: confirmText || 'ยืนยัน', cancelButtonText: 'ยกเลิก',
    confirmButtonColor: '#2e75b6', cancelButtonColor: '#85929e'
  });
  return result.isConfirmed;
}
function statusBadge(status) {
  return '<span class="badge-status st-' + esc(status) + '">' + esc(STATUS_LABEL[status] || status) + '</span>';
}
function today() {
  const d = new Date();
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}
function firstOfMonth() { return today().slice(0, 8) + '01'; }
function bookingTrip(b) {
  return esc(b.StartDate + ' ' + b.StartTime) + ' <i class="fa-solid fa-arrow-right fa-xs mx-1"></i> ' +
    esc(b.EndDate + ' ' + b.EndTime);
}
function loadingHtml(text) {
  return '<div class="view-loading"><div class="text-center"><div class="spinner-border" style="color:var(--brand-2)"></div>' +
    '<div class="mt-3">' + esc(text || 'กำลังโหลด…') + '</div></div></div>';
}
function applyTheme(theme) {
  document.documentElement.setAttribute('data-bs-theme', theme);
  try { localStorage.setItem('vbs-theme', theme); } catch (e) { /* ignore */ }
}
function openModal(inner, size) {
  const host = $('#modalHost');
  host.innerHTML = '<div class="modal fade" tabindex="-1"><div class="modal-dialog modal-dialog-centered ' +
    (size || 'modal-lg') + '"><div class="modal-content">' + inner + '</div></div></div>';
  const el = host.firstElementChild;
  const modal = new bootstrap.Modal(el);
  modal.show();
  el.addEventListener('hidden.bs.modal', function () { host.innerHTML = ''; });
  return { el: el, modal: modal };
}
function readFileAsAttachment(file) {
  return new Promise((resolve, reject) => {
    if (!file) return resolve(null);
    if (file.size > 20 * 1024 * 1024) return reject(new Error('ไฟล์ต้องมีขนาดไม่เกิน 20MB'));
    if (['application/pdf', 'image/jpeg', 'image/png'].indexOf(file.type) < 0) {
      return reject(new Error('รับเฉพาะไฟล์ PDF, JPG หรือ PNG'));
    }
    const reader = new FileReader();
    reader.onload = () => resolve({ name: file.name, mimeType: file.type, data: String(reader.result).split(',')[1] });
    reader.onerror = () => reject(new Error('อ่านไฟล์ไม่สำเร็จ'));
    reader.readAsDataURL(file);
  });
}

/* ============================== boot ============================== */
document.addEventListener('DOMContentLoaded', boot);

async function boot() {
  applyTheme((localStorage.getItem('vbs-theme') || 'light'));
  state.qrToken = new URLSearchParams(window.location.search).get('token');
  try {
    const auth = await api('authState');
    state.settings = auth.settings || {};
    if (!auth.user) {
      state.session = null;
      return renderAuth('login');
    }
    state.session = auth;
    afterLogin();
  } catch (err) {
    renderFatal(err);
  }
}

function afterLogin() {
  renderShell();
  window.addEventListener('hashchange', route);
  if (state.qrToken) {
    $('#pageTitle').textContent = PAGE_TITLE.status;
    return renderStatus();
  }
  route();
}

/* ============================== auth screens ============================== */
function authShell(inner) {
  const name = (state.settings && state.settings.systemName) || 'ระบบจองยานพาหนะออนไลน์';
  $('#app').className = '';
  $('#app').innerHTML =
    '<div class="auth-wrap"><div class="auth-card">' +
    '<div class="auth-side">' +
    '<div class="brand-badge" style="width:56px;height:56px;font-size:26px"><i class="fa-solid fa-van-shuttle"></i></div>' +
    '<h2>' + esc(name) + '</h2>' +
    '<p>ขออนุมัติ จัดสรรรถและพนักงานขับรถอัตโนมัติ พร้อมติดตามสถานะการเดินทาง</p>' +
    '<ul class="auth-points">' +
    '<li><i class="fa-solid fa-shield-halved"></i> เข้าใช้งานด้วยชื่อผู้ใช้และรหัสผ่าน</li>' +
    '<li><i class="fa-solid fa-user-check"></i> บัญชีใหม่ต้องได้รับการอนุมัติจากผู้ดูแลระบบ</li>' +
    '<li><i class="fa-solid fa-clock-rotate-left"></i> ทุกการใช้งานถูกบันทึกใน Audit Log</li>' +
    '</ul></div>' +
    '<div class="auth-form">' + inner + '</div></div>' +
    '<div class="auth-foot">Vehicle Booking System · Google Sheets backend</div></div>';
}

function authError(message) {
  const box = $('#authError');
  if (!box) return;
  box.textContent = message;
  box.classList.toggle('d-none', !message);
}

function renderAuth(mode) {
  if (mode === 'register') return renderRegister();
  authShell(
    '<h3>เข้าสู่ระบบ</h3>' +
    '<p class="auth-sub">สำหรับผู้ที่ได้รับอนุมัติแล้วเท่านั้น</p>' +
    '<div id="authError" class="auth-error d-none"></div>' +
    '<form id="loginForm" novalidate>' +
    '<label class="form-label" for="loginUser">ชื่อผู้ใช้</label>' +
    '<input class="form-control mb-3" id="loginUser" autocomplete="username" required>' +
    '<label class="form-label" for="loginPass">รหัสผ่าน</label>' +
    '<input class="form-control mb-4" id="loginPass" type="password" autocomplete="current-password" required>' +
    '<button class="btn btn-brand w-100" type="submit" id="loginBtn">เข้าสู่ระบบ</button>' +
    '</form>' +
    '<div class="auth-switch">ยังไม่มีบัญชี? <a href="#" id="toRegister">ลงทะเบียนขอใช้งาน</a></div>'
  );
  $('#toRegister').addEventListener('click', (e) => { e.preventDefault(); renderRegister(); });
  $('#loginForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const btn = $('#loginBtn');
    btn.disabled = true;
    authError('');
    try {
      const res = await api('authLogin', $('#loginUser').value.trim(), $('#loginPass').value);
      window.VBS.setToken(res.token);
      state.session = res;
      state.settings = res.settings || {};
      afterLogin();
    } catch (err) {
      authError(err.message);
      btn.disabled = false;
    }
  });
}

function renderRegister() {
  const depts = (state.settings && state.settings.departments) || [];
  authShell(
    '<h3>ลงทะเบียนขอใช้งาน</h3>' +
    '<p class="auth-sub">ผู้ดูแลระบบจะกำหนดสิทธิ์ให้หลังตรวจสอบคำขอ</p>' +
    '<div id="authError" class="auth-error d-none"></div>' +
    '<form id="registerForm" novalidate><div class="row g-2">' +
    '<div class="col-12"><label class="form-label" for="regName">ชื่อ-นามสกุล</label>' +
    '<input class="form-control" id="regName" required></div>' +
    '<div class="col-6"><label class="form-label" for="regUser">ชื่อผู้ใช้</label>' +
    '<input class="form-control" id="regUser" autocomplete="username" required></div>' +
    '<div class="col-6"><label class="form-label" for="regPhone">เบอร์โทร</label><input class="form-control" id="regPhone"></div>' +
    '<div class="col-6"><label class="form-label" for="regPass">รหัสผ่าน</label>' +
    '<input class="form-control" id="regPass" type="password" autocomplete="new-password" required></div>' +
    '<div class="col-6"><label class="form-label" for="regPass2">ยืนยันรหัสผ่าน</label>' +
    '<input class="form-control" id="regPass2" type="password" autocomplete="new-password" required></div>' +
    '<div class="col-12"><label class="form-label" for="regDept">หน่วยงาน</label><select class="form-select" id="regDept">' +
    depts.map((d) => '<option>' + esc(d) + '</option>').join('') + '</select></div>' +
    '<div class="col-12"><label class="form-label" for="regEmail">อีเมล (รับแจ้งเตือน)</label>' +
    '<input class="form-control" id="regEmail" type="email"></div>' +
    '</div><button class="btn btn-brand w-100 mt-3" type="submit" id="regBtn">ส่งคำขอลงทะเบียน</button></form>' +
    '<div class="auth-switch">มีบัญชีแล้ว? <a href="#" id="toLogin">เข้าสู่ระบบ</a></div>'
  );
  $('#toLogin').addEventListener('click', (e) => { e.preventDefault(); renderAuth('login'); });
  $('#registerForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    authError('');
    if ($('#regPass').value !== $('#regPass2').value) return authError('รหัสผ่านทั้งสองช่องไม่ตรงกัน');
    const btn = $('#regBtn');
    btn.disabled = true;
    try {
      const res = await api('authRegister', {
        Name: $('#regName').value.trim(),
        Username: $('#regUser').value.trim(),
        Password: $('#regPass').value,
        Department: $('#regDept').value,
        Phone: $('#regPhone').value.trim(),
        Email: $('#regEmail').value.trim()
      });
      renderPending(res.message);
    } catch (err) {
      authError(err.message);
      btn.disabled = false;
    }
  });
}

function renderPending(message) {
  authShell(
    '<div class="text-center py-3"><div class="auth-pending"><i class="fa-solid fa-hourglass-half"></i></div>' +
    '<h3>ส่งคำขอแล้ว</h3><p class="auth-sub">' + esc(message || 'รอผู้ดูแลระบบอนุมัติบัญชีของคุณ') + '</p>' +
    '<button class="btn btn-outline-secondary mt-2" id="backToLogin">กลับไปหน้าเข้าสู่ระบบ</button></div>'
  );
  $('#backToLogin').addEventListener('click', () => renderAuth('login'));
}

function renderFatal(err) {
  $('#app').className = '';
  $('#app').innerHTML =
    '<div class="app-boot"><div class="card card-pad" style="max-width:620px">' +
    '<h4 style="color:#e74c3c"><i class="fa-solid fa-triangle-exclamation"></i> เปิดระบบไม่สำเร็จ</h4>' +
    '<p style="color:var(--muted)">' + esc((err && err.message) ? err.message : err) + '</p>' +
    '<p class="small text-muted">ตรวจสอบ URL ของ backend ใน <code>assets/config.js</code> และว่าปล่อย Web App เป็นเวอร์ชันล่าสุดแล้ว</p>' +
    '<button class="btn btn-brand btn-sm mt-2" onclick="location.reload()">ลองใหม่</button>' +
    '</div></div>';
}

/* ============================== shell & router ============================== */
function allowedPage(id) {
  if (id === 'status') return true;
  for (const group of NAV) {
    for (const item of group.items) {
      if (item.id === id) return item.roles.indexOf(role()) >= 0;
    }
  }
  return false;
}

function renderShell() {
  const user = me();
  const navHtml = NAV.map((group) => {
    const items = group.items.filter((i) => i.roles.indexOf(user.Role) >= 0);
    if (!items.length) return '';
    return '<div class="nav-section">' + esc(group.section) + '</div>' +
      items.map((item) =>
        '<button class="nav-link-item" data-nav="' + item.id + '">' +
        '<i class="fa-solid ' + item.icon + '"></i><span>' + esc(item.label) + '</span></button>'
      ).join('');
  }).join('');

  $('#app').className = '';
  $('#app').innerHTML =
    '<div class="layout">' +
    '<aside class="sidebar" id="sidebar">' +
    '<div class="brand"><div class="brand-badge"><i class="fa-solid fa-van-shuttle"></i></div>' +
    '<div><div class="brand-title">' + esc(state.settings.systemName || 'ระบบจองรถ') + '</div>' +
    '<div class="brand-sub">Vehicle Booking System</div></div></div>' +
    '<nav class="nav-list">' + navHtml + '</nav>' +
    '<div class="sidebar-foot">v2.0 · Google Sheets backend</div></aside>' +
    '<div class="main"><header class="topbar">' +
    '<button class="icon-btn d-lg-none" id="btnMenu" aria-label="เปิดเมนู"><i class="fa-solid fa-bars"></i></button>' +
    '<h1 id="pageTitle">แดชบอร์ด</h1><div class="spacer"></div>' +
    '<button class="icon-btn" id="btnTheme" title="สลับธีม" aria-label="สลับธีม"><i class="fa-solid fa-moon"></i></button>' +
    '<button class="icon-btn" id="btnPassword" title="เปลี่ยนรหัสผ่าน" aria-label="เปลี่ยนรหัสผ่าน"><i class="fa-solid fa-key"></i></button>' +
    '<button class="icon-btn" id="btnLogout" title="ออกจากระบบ" aria-label="ออกจากระบบ"><i class="fa-solid fa-right-from-bracket"></i></button>' +
    '<div class="user-chip"><div class="avatar">' + esc((user.Name || 'U').slice(0, 1)) + '</div>' +
    '<div><div class="u-name">' + esc(user.Name) + '</div>' +
    '<div class="u-role">' + esc(ROLE_LABEL[user.Role] || user.Role) + '</div></div></div>' +
    '</header><main class="view" id="view"></main></div></div>';

  $$('[data-nav]').forEach((b) => b.addEventListener('click', () => {
    window.location.hash = '#/' + b.getAttribute('data-nav');
    $('#sidebar').classList.remove('open');
  }));
  $('#btnTheme').addEventListener('click', () => {
    applyTheme(document.documentElement.getAttribute('data-bs-theme') === 'dark' ? 'light' : 'dark');
  });
  $('#btnMenu').addEventListener('click', () => $('#sidebar').classList.toggle('open'));
  $('#btnLogout').addEventListener('click', async () => {
    if (!(await confirmAction('ออกจากระบบ?', '', 'ออกจากระบบ'))) return;
    try { await api('authLogout'); } catch (e) { /* ignore */ }
    window.VBS.setToken('');
    state.session = null;
    renderAuth('login');
  });
  $('#btnPassword').addEventListener('click', openPasswordModal);
  setActive('dashboard');
  $('#pageTitle').textContent = PAGE_TITLE.dashboard;
}

function setActive(page) {
  $$('[data-nav]').forEach((b) => b.classList.toggle('active', b.getAttribute('data-nav') === page));
}

async function route() {
  const raw = (window.location.hash || '').replace(/^#\/?/, '');
  const parts = raw.split('?');
  let page = parts[0] || 'dashboard';
  const qs = new URLSearchParams(parts[1] || '');
  if (!allowedPage(page)) page = 'dashboard';
  state.page = page;
  setActive(page);
  const titleEl = $('#pageTitle');
  if (titleEl) titleEl.textContent = PAGE_TITLE[page] || 'ระบบ';
  const view = $('#view');
  if (!view) return;
  view.innerHTML = loadingHtml();
  try {
    if (page === 'status') await renderStatus();
    else await views[page](qs);
  } catch (err) {
    view.innerHTML = '';
    fail(err);
  }
}

async function refresh() { await route(); }

/* ============================== table & chart helpers ============================== */
const views = {};

function destroyCharts() {
  state.charts.forEach((c) => { try { c.destroy(); } catch (e) { /* ignore */ } });
  state.charts = [];
}
function makeChart(canvasId, config) {
  const el = document.getElementById(canvasId);
  if (!el) return;
  state.charts.push(new Chart(el, config));
}
function destroyDataTable() {
  if (state.dt) { try { state.dt.destroy(); } catch (e) { /* ignore */ } state.dt = null; }
}
function initTable(selector, overrides) {
  destroyDataTable();
  const el = document.querySelector(selector);
  if (!el) return;
  state.dt = new DataTable(selector, Object.assign({
    pageLength: 10,
    lengthMenu: [10, 25, 50, 100],
    order: [],
    language: {
      search: 'ค้นหา:', lengthMenu: 'แสดง _MENU_ รายการ',
      info: 'แสดง _START_ ถึง _END_ จาก _TOTAL_ รายการ',
      infoEmpty: 'ไม่มีข้อมูล', zeroRecords: 'ไม่พบข้อมูลที่ตรงกัน',
      paginate: { first: 'แรก', last: 'สุดท้าย', next: 'ถัดไป', previous: 'ก่อนหน้า' }
    }
  }, overrides || {}));
}
function statCard(icon, colorClass, num, label, href) {
  const inner = '<div class="card stat"><div class="ico ' + colorClass + '"><i class="fa-solid ' + icon + '"></i></div>' +
    '<div><div class="num">' + esc(num) + '</div><div class="lbl">' + esc(label) + '</div></div></div>';
  return href ? '<a class="stat-link" href="' + href + '">' + inner + '</a>' : inner;
}

/* ============================== dashboard ============================== */
views.dashboard = async function () {
  destroyCharts();
  destroyDataTable();
  const user = me();
  const d = await api('getDashboard');
  const c = d.counts;
  const staff = user.Role === 'Admin' || user.Role === 'Manager';
  const actions =
    '<div class="hero-actions mb-3">' +
    (user.Role !== 'Driver' ? '<a class="btn btn-brand" href="#/new-booking"><i class="fa-solid fa-plus me-1"></i> ขอใช้รถ</a>' : '') +
    (staff ? '<a class="btn btn-outline-secondary" href="#/approvals"><i class="fa-solid fa-stamp me-1"></i> คำขอรออนุมัติ</a>' : '') +
    (user.Role === 'Driver' ? '<a class="btn btn-outline-secondary" href="#/trips"><i class="fa-solid fa-route me-1"></i> งานของฉัน</a>' : '') +
    '<a class="btn btn-outline-secondary" href="#/calendar"><i class="fa-solid fa-calendar-days me-1"></i> ปฏิทิน</a>' +
    '</div>';

  $('#view').innerHTML = actions +
    '<div class="grid stats mb-3">' +
    statCard('fa-ticket', 'bg-1', c.total, 'คำขอที่มองเห็น', null) +
    statCard('fa-hourglass-half', 'bg-2', c.pending, 'รออนุมัติ', staff ? '#/approvals' : '#/my') +
    statCard('fa-circle-check', 'bg-1', c.approved, 'อนุมัติแล้ว', null) +
    statCard('fa-route', 'bg-4', c.inProgress, 'กำลังเดินทาง', null) +
    statCard('fa-flag-checkered', 'bg-3', c.completed, 'เสร็จสิ้น', null) +
    (staff
      ? statCard('fa-van-shuttle', 'bg-6', c.availableVehicles + '/' + c.vehicles, 'รถว่าง / ทั้งหมด', null) +
        statCard('fa-id-card', 'bg-6', c.availableDrivers + '/' + c.drivers, 'คนขับว่าง / ทั้งหมด', null)
      : '') +
    '</div>' +
    (staff
      ? '<div class="grid two">' +
        '<div class="card"><div class="card-head"><i class="fa-solid fa-chart-column"></i> การใช้รถรายเดือน</div>' +
        '<div class="card-body-pad"><canvas id="chMonthly" height="230"></canvas></div></div>' +
        '<div class="card"><div class="card-head"><i class="fa-solid fa-building"></i> สถิติตามหน่วยงาน</div>' +
        '<div class="card-body-pad"><canvas id="chDept" height="230"></canvas></div></div>' +
        '<div class="card" style="grid-column:1/-1"><div class="card-head"><i class="fa-solid fa-van-shuttle"></i> สถิติการใช้รถแต่ละคัน</div>' +
        '<div class="card-body-pad"><canvas id="chVehicle" height="200"></canvas></div></div></div>'
      : '<div id="recentWrap"></div>');

  if (staff) {
    makeChart('chMonthly', {
      type: 'bar',
      data: { labels: d.monthly.map((x) => x.label), datasets: [{ label: 'จำนวนเที่ยว', data: d.monthly.map((x) => x.count), backgroundColor: '#2e75b6', borderRadius: 8 }] },
      options: { plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true, ticks: { precision: 0 } } } }
    });
    makeChart('chDept', {
      type: 'doughnut',
      data: { labels: d.byDepartment.map((x) => x.label), datasets: [{ data: d.byDepartment.map((x) => x.count), backgroundColor: ['#2e75b6', '#2ecc71', '#f0ad4e', '#9b59b6', '#e74c3c', '#85929e'] }] },
      options: { plugins: { legend: { position: 'bottom' } } }
    });
    makeChart('chVehicle', {
      type: 'bar',
      data: { labels: d.byVehicle.map((x) => x.label), datasets: [{ label: 'จำนวนเที่ยว', data: d.byVehicle.map((x) => x.count), backgroundColor: '#1f4e79', borderRadius: 8 }] },
      options: { indexAxis: 'y', plugins: { legend: { display: false } }, scales: { x: { beginAtZero: true, ticks: { precision: 0 } } } }
    });
  } else {
    const rows = await api('listBookings', {});
    const recent = rows.slice().sort((a, b) => String(b.StartDate).localeCompare(String(a.StartDate))).slice(0, 6);
    $('#recentWrap').innerHTML =
      '<div class="card"><div class="card-head"><i class="fa-solid fa-clock-rotate-left"></i> การจองล่าสุด</div>' +
      (recent.length
        ? '<div class="table-responsive"><table class="table align-middle mb-0"><thead><tr><th>เลขที่</th><th>วันเดินทาง</th><th>ปลายทาง</th><th>สถานะ</th></tr></thead><tbody>' +
          recent.map((b) => '<tr><td><a href="#/my">' + esc(b.BookingID) + '</a></td><td>' + bookingTrip(b) + '</td>' +
            '<td>' + esc(b.Destination) + '</td><td>' + statusBadge(b.Status) + '</td></tr>').join('') +
          '</tbody></table></div>'
        : '<div class="empty-state"><i class="fa-solid fa-inbox"></i>ยังไม่มีการจอง</div>') +
      '</div>';
  }
};

/* ============================== booking actions ============================== */
function bookingRowActions(b) {
  const r = role();
  const mine = String(b.CreatedBy || '').toLowerCase() === String(me().Email || '').toLowerCase();
  let html = '<div class="d-flex gap-1">';
  html += '<button class="btn btn-sm btn-outline-secondary btn-icon" data-view="' + esc(b.BookingID) + '" title="รายละเอียด"><i class="fa-solid fa-eye"></i></button>';
  if (r === 'Admin' || (b.Status === 'Pending' && mine)) {
    html += '<button class="btn btn-sm btn-outline-primary btn-icon" data-edit="' + esc(b.BookingID) + '" title="แก้ไข"><i class="fa-solid fa-pen"></i></button>';
  }
  if (r === 'Admin') {
    html += '<button class="btn btn-sm btn-outline-dark btn-icon" data-status="' + esc(b.BookingID) + '" title="เปลี่ยนสถานะ"><i class="fa-solid fa-shuffle"></i></button>';
  }
  if (b.Status === 'Pending' && (r === 'Admin' || r === 'Manager')) {
    html += '<button class="btn btn-sm btn-outline-success btn-icon" data-approve="' + esc(b.BookingID) + '" title="อนุมัติ"><i class="fa-solid fa-check"></i></button>';
    html += '<button class="btn btn-sm btn-outline-danger btn-icon" data-reject="' + esc(b.BookingID) + '" title="ไม่อนุมัติ"><i class="fa-solid fa-xmark"></i></button>';
  }
  if ((b.Status === 'Pending' || b.Status === 'Approved') && (r === 'Admin' || mine)) {
    html += '<button class="btn btn-sm btn-outline-warning btn-icon" data-cancel="' + esc(b.BookingID) + '" title="ยกเลิก"><i class="fa-solid fa-ban"></i></button>';
  }
  if (b.Status === 'Approved' && (r === 'Admin' || r === 'Driver')) {
    html += '<button class="btn btn-sm btn-outline-success btn-icon" data-start="' + esc(b.BookingID) + '" title="เริ่มเดินทาง"><i class="fa-solid fa-play"></i></button>';
  }
  if (b.Status === 'InProgress' && (r === 'Admin' || r === 'Driver')) {
    html += '<button class="btn btn-sm btn-outline-success btn-icon" data-complete="' + esc(b.BookingID) + '" title="เสร็จสิ้น"><i class="fa-solid fa-flag-checkered"></i></button>';
  }
  return html + '</div>';
}

function bindBookingRowActions(root) {
  root.querySelectorAll('[data-view]').forEach((b) => b.addEventListener('click', () => openBooking(b.getAttribute('data-view'))));
  root.querySelectorAll('[data-edit]').forEach((b) => b.addEventListener('click', () => {
    window.location.hash = '#/new-booking?id=' + encodeURIComponent(b.getAttribute('data-edit'));
  }));
  root.querySelectorAll('[data-approve]').forEach((b) => b.addEventListener('click', () => doApprove(b.getAttribute('data-approve'))));
  root.querySelectorAll('[data-reject]').forEach((b) => b.addEventListener('click', () => doReject(b.getAttribute('data-reject'))));
  root.querySelectorAll('[data-cancel]').forEach((b) => b.addEventListener('click', () => doCancel(b.getAttribute('data-cancel'))));
  root.querySelectorAll('[data-status]').forEach((b) => b.addEventListener('click', () => openStatusModal(b.getAttribute('data-status'))));
  root.querySelectorAll('[data-start]').forEach((b) => b.addEventListener('click', () => doStart(b.getAttribute('data-start'))));
  root.querySelectorAll('[data-complete]').forEach((b) => b.addEventListener('click', () => doComplete(b.getAttribute('data-complete'))));
}

function bookingTable(rows, emptyText) {
  if (!rows.length) {
    return '<div class="card"><div class="empty-state"><i class="fa-solid fa-inbox"></i>' + esc(emptyText) + '</div></div>';
  }
  return '<div class="card table-card"><table class="table table-hover align-middle w-100 js-bookings"><thead><tr>' +
    '<th>เลขที่จอง</th><th>วันเดินทาง</th><th>ผู้ขอ</th><th>หน่วยงาน</th><th>ปลายทาง</th><th>รถ</th><th>คนขับ</th><th>สถานะ</th><th class="no-print">จัดการ</th>' +
    '</tr></thead><tbody>' + rows.map((b) =>
      '<tr><td><strong>' + esc(b.BookingID) + '</strong></td>' +
      '<td>' + bookingTrip(b) + '</td><td>' + esc(b.Requester) + '</td>' +
      '<td>' + esc(b.Department) + '</td><td>' + esc(b.Destination) + '</td>' +
      '<td>' + esc(b.VehicleID || '-') + '</td><td>' + esc(b.DriverID || '-') + '</td>' +
      '<td>' + statusBadge(b.Status) + '</td>' +
      '<td class="no-print">' + bookingRowActions(b) + '</td></tr>').join('') +
    '</tbody></table></div>';
}

async function openBooking(id) {
  const d = await api('getBookingDetail', id);
  const b = d.booking;
  const p = d.permissions;
  const rows = [
    ['เลขที่จอง', b.BookingID],
    ['สถานะ', statusBadge(b.Status)],
    ['วันที่ยื่นคำขอ', b.RequestDate],
    ['ผู้ขอใช้รถ', b.Requester + ' · ' + b.Department],
    ['เบอร์โทรศัพท์', b.Phone],
    ['วัตถุประสงค์', b.Purpose],
    ['ปลายทาง', b.Destination + ' จ.' + b.Province],
    ['วันเดินทาง', b.StartDate + ' ' + b.StartTime],
    ['วันกลับ', b.EndDate + ' ' + b.EndTime],
    ['จำนวนผู้โดยสาร', b.Passengers + ' คน'],
    ['ประเภทรถ', b.VehicleType],
    ['รถที่จัดให้', d.vehicle ? d.vehicle.LicensePlate + ' (' + d.vehicle.VehicleType + ')' : '-'],
    ['พนักงานขับรถ', d.driver ? d.driver.DriverName + ' · ' + d.driver.Phone : '-'],
    ['หมายเหตุ', b.Notes || '-']
  ];
  if (b.RejectReason) rows.push(['เหตุผลที่ไม่อนุมัติ', b.RejectReason]);
  if (b.ApprovedBy) rows.push(['อนุมัติโดย', b.ApprovedBy + ' · ' + (b.ApprovedAt || '')]);
  if (b.CompletedAt) rows.push(['เสร็จสิ้นเมื่อ', b.CompletedAt]);

  const actions = [];
  if (p.edit) actions.push('<button class="btn btn-outline-primary btn-sm" data-act="edit"><i class="fa-solid fa-pen me-1"></i> แก้ไข</button>');
  if (p.approve) actions.push('<button class="btn btn-success btn-sm" data-act="approve"><i class="fa-solid fa-check me-1"></i> อนุมัติ</button>');
  if (p.reject) actions.push('<button class="btn btn-outline-danger btn-sm" data-act="reject"><i class="fa-solid fa-xmark me-1"></i> ไม่อนุมัติ</button>');
  if (p.start) actions.push('<button class="btn btn-success btn-sm" data-act="start"><i class="fa-solid fa-play me-1"></i> เริ่มเดินทาง</button>');
  if (p.complete) actions.push('<button class="btn btn-success btn-sm" data-act="complete"><i class="fa-solid fa-flag-checkered me-1"></i> เสร็จสิ้น</button>');
  if (p.cancel) actions.push('<button class="btn btn-outline-warning btn-sm" data-act="cancel"><i class="fa-solid fa-ban me-1"></i> ยกเลิก</button>');
  if (p.reassign) actions.push('<button class="btn btn-outline-secondary btn-sm" data-act="reassign"><i class="fa-solid fa-arrows-rotate me-1"></i> มอบหมายใหม่</button>');

  const modal = openModal(
    '<div class="modal-header"><h5 class="modal-title">รายละเอียด ' + esc(b.BookingID) + '</h5>' +
    '<button type="button" class="btn-close" data-bs-dismiss="modal"></button></div>' +
    '<div class="modal-body"><div class="detail-grid">' +
    rows.map((r) => '<div class="k">' + esc(r[0]) + '</div><div class="v">' + (r[0] === 'สถานะ' ? r[1] : esc(r[1])) + '</div>').join('') +
    '</div>' +
    (d.statusUrl ? '<div class="mt-4 text-center"><div class="hint mb-2">QR ตรวจสอบสถานะ</div><div class="qr-box" id="qrBox"></div></div>' : '') +
    (b.AttachmentURL ? '<div class="mt-3"><a href="' + esc(b.AttachmentURL) + '" target="_blank" rel="noopener"><i class="fa-solid fa-paperclip me-1"></i> เอกสารแนบ</a></div>' : '') +
    '</div>' +
    '<div class="modal-footer flex-wrap gap-2">' + actions.join('') +
    '<button type="button" class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">ปิด</button></div>'
  );

  if (d.statusUrl && $('#qrBox')) {
    try { new QRCode($('#qrBox'), { text: d.statusUrl, width: 168, height: 168 }); } catch (e) { /* ignore */ }
  }
  modal.el.querySelectorAll('[data-act]').forEach((btn) => btn.addEventListener('click', async () => {
    const act = btn.getAttribute('data-act');
    if (act === 'edit') {
      modal.modal.hide();
      window.location.hash = '#/new-booking?id=' + encodeURIComponent(b.BookingID);
    } else if (act === 'approve') { modal.modal.hide(); await doApprove(b.BookingID); }
    else if (act === 'reject') { modal.modal.hide(); await doReject(b.BookingID); }
    else if (act === 'start') { modal.modal.hide(); await doStart(b.BookingID); }
    else if (act === 'complete') { modal.modal.hide(); await doComplete(b.BookingID); }
    else if (act === 'cancel') { modal.modal.hide(); await doCancel(b.BookingID); }
    else if (act === 'reassign') { modal.modal.hide(); await openReassign(b); }
  }));
}

async function openStatusModal(id) {
  const detail = await api('getBookingDetail', id);
  const b = detail.booking;
  const options = Object.keys(STATUS_LABEL).map((s) =>
    '<option value="' + s + '"' + (s === b.Status ? ' selected' : '') + '>' + esc(STATUS_LABEL[s]) + '</option>').join('');
  const modal = openModal(
    '<div class="modal-header"><h5 class="modal-title">เปลี่ยนสถานะ ' + esc(b.BookingID) + '</h5>' +
    '<button type="button" class="btn-close" data-bs-dismiss="modal"></button></div>' +
    '<div class="modal-body"><div class="hint mb-3">ปัจจุบัน: ' + statusBadge(b.Status) + '</div>' +
    '<div class="mb-3"><label class="form-label">สถานะใหม่</label>' +
    '<select class="form-select" id="stStatus">' + options + '</select></div>' +
    '<div class="mb-2 d-none" id="stReasonWrap"><label class="form-label">เหตุผลที่ไม่อนุมัติ</label>' +
    '<textarea class="form-control" id="stReason" rows="2"></textarea></div>' +
    '<div class="hint">การเปลี่ยนสถานะมีผลจริง: อนุมัติ = จัดรถให้อัตโนมัติ, เสร็จสิ้น = บันทึกเวลา, ไม่อนุมัติ = ต้องมีเหตุผล</div>' +
    '<div id="stError" class="auth-error d-none mt-3"></div></div>' +
    '<div class="modal-footer"><button class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">ยกเลิก</button>' +
    '<button class="btn btn-brand btn-sm" id="stSave">บันทึกสถานะ</button></div>', 'modal-md'
  );
  const sel = modal.el.querySelector('#stStatus');
  const reasonWrap = modal.el.querySelector('#stReasonWrap');
  const syncReason = () => reasonWrap.classList.toggle('d-none', sel.value !== 'Rejected');
  sel.addEventListener('change', syncReason);
  syncReason();
  modal.el.querySelector('#stSave').addEventListener('click', async () => {
    const err = modal.el.querySelector('#stError');
    const show = (m) => { err.textContent = m; err.classList.remove('d-none'); };
    try {
      await api('setBookingStatus', b.BookingID, sel.value, modal.el.querySelector('#stReason').value.trim());
      toast('success', 'เปลี่ยนสถานะแล้ว');
      modal.modal.hide();
      await refresh();
    } catch (e) { show(e.message); }
  });
}

async function doApprove(id) {
  if (!(await confirmAction('อนุมัติคำขอ?', 'ระบบจะจัดรถและพนักงานขับรถที่ว่างให้อัตโนมัติ'))) return;
  try {
    const res = await api('approveBooking', id);
    if (res.rejected) Swal.fire({ icon: 'warning', title: 'ไม่อนุมัติอัตโนมัติ', text: res.reason, confirmButtonColor: '#2e75b6' });
    else toast('success', 'อนุมัติและจัดรถเรียบร้อย');
    await refresh();
  } catch (err) { fail(err); }
}

async function doReject(id) {
  const res = await Swal.fire({
    icon: 'warning', title: 'ระบุเหตุผลที่ไม่อนุมัติ', input: 'textarea',
    inputPlaceholder: 'เช่น รถไม่ว่างในช่วงเวลาที่ขอ', showCancelButton: true,
    confirmButtonText: 'ไม่อนุมัติ', cancelButtonText: 'ยกเลิก', confirmButtonColor: '#c0392b',
    inputValidator: (v) => (!v || !v.trim()) ? 'กรุณาระบุเหตุผล' : null
  });
  if (!res.isConfirmed) return;
  try { await api('rejectBooking', id, res.value.trim()); toast('success', 'บันทึกผลไม่อนุมัติแล้ว'); await refresh(); }
  catch (err) { fail(err); }
}

async function doCancel(id) {
  if (!(await confirmAction('ยกเลิกคำขอ?', 'รายการนี้จะถูกยกเลิกและไม่สามารถย้อนกลับได้', 'ยกเลิกคำขอ'))) return;
  try { await api('cancelBooking', id); toast('success', 'ยกเลิกแล้ว'); await refresh(); }
  catch (err) { fail(err); }
}

async function doStart(id) {
  if (!(await confirmAction('เริ่มเดินทาง?', 'สถานะจะเปลี่ยนเป็นกำลังเดินทาง'))) return;
  try { await api('startTrip', id); toast('success', 'เริ่มเดินทางแล้ว'); await refresh(); }
  catch (err) { fail(err); }
}

async function doComplete(id) {
  if (!(await confirmAction('ปิดงาน?', 'ยืนยันว่าเดินทางเสร็จสิ้นแล้ว'))) return;
  try { await api('completeTrip', id); toast('success', 'เสร็จสิ้นภารกิจ'); await refresh(); }
  catch (err) { fail(err); }
}

async function openReassign(b) {
  const [vehicles, drivers] = await Promise.all([api('listVehicles'), api('listDrivers')]);
  const modal = openModal(
    '<div class="modal-header"><h5 class="modal-title">มอบหมายรถ / คนขับใหม่</h5>' +
    '<button type="button" class="btn-close" data-bs-dismiss="modal"></button></div>' +
    '<div class="modal-body"><div class="mb-3"><label class="form-label">รถ</label><select class="form-select" id="rVehicle">' +
    vehicles.map((v) => '<option value="' + esc(v.VehicleID) + '"' + (v.VehicleID === b.VehicleID ? ' selected' : '') + '>' +
      esc(v.LicensePlate + ' · ' + v.VehicleType + ' (' + v.Capacity + ' ที่นั่ง) · ' + v.Status) + '</option>').join('') +
    '</select></div><div class="mb-2"><label class="form-label">พนักงานขับรถ</label><select class="form-select" id="rDriver">' +
    drivers.map((d) => '<option value="' + esc(d.DriverID) + '"' + (d.DriverID === b.DriverID ? ' selected' : '') + '>' +
      esc(d.DriverName + ' · ' + d.Status) + '</option>').join('') +
    '</select></div><div class="hint">ระบบจะตรวจสอบการชนกันของเวลาให้อัตโนมัติ</div></div>' +
    '<div class="modal-footer"><button class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">ยกเลิก</button>' +
    '<button class="btn btn-brand btn-sm" id="rSave">บันทึก</button></div>', 'modal-md'
  );
  modal.el.querySelector('#rSave').addEventListener('click', async () => {
    try {
      await api('reassignBooking', b.BookingID,
        modal.el.querySelector('#rVehicle').value, modal.el.querySelector('#rDriver').value);
      toast('success', 'มอบหมายใหม่แล้ว'); modal.modal.hide(); await refresh();
    } catch (err) { fail(err); }
  });
}

/* ============================== booking form ============================== */
function field(name, label, type, value, required) {
  return '<div><label class="form-label' + (required ? ' req' : '') + '" for="f' + name + '">' + esc(label) + '</label>' +
    '<input class="form-control" id="f' + name + '" type="' + type + '" value="' + esc(value || '') + '"' +
    (required ? ' required' : '') + (type === 'number' ? ' min="1"' : '') + '></div>';
}

views['new-booking'] = async function (qs) {
  const id = qs.get('id');
  let booking = null;
  if (id) {
    const detail = await api('getBookingDetail', id);
    if (!detail.permissions.edit) throw new Error('รายการนี้ไม่สามารถแก้ไขได้');
    booking = detail.booking;
  }
  const user = me();
  const b = booking || {};
  const depts = state.settings.departments || [];
  const deptOptions = depts.map((d) => '<option' + (b.Department === d ? ' selected' : '') + '>' + esc(d) + '</option>').join('');
  const typeOptions = VEHICLE_TYPES.map((t) => '<option' + (b.VehicleType === t ? ' selected' : '') + '>' + esc(t) + '</option>').join('');

  $('#view').innerHTML =
    '<form id="bookingForm" class="card form-card" novalidate>' +
    '<div class="d-flex justify-content-between align-items-center mb-3">' +
    '<h5 class="mb-0">' + (id ? 'แก้ไขคำขอ ' + esc(id) : 'สร้างคำขอจองรถ') +
    (id && role() === 'Admin' ? ' <span class="role-pill">ผู้ดูแลระบบ: แก้ได้ทุกสถานะ</span>' : '') + '</h5>' +
    '<button type="button" class="btn btn-outline-secondary btn-sm" id="btnBack"><i class="fa-solid fa-arrow-left me-1"></i> กลับ</button></div>' +
    '<div class="grid two">' +
    field('RequestDate', 'วันที่ยื่นคำขอ', 'date', b.RequestDate || today(), true) +
    field('Requester', 'ชื่อผู้ขอใช้รถ', 'text', b.Requester || user.Name, true) +
    '<div><label class="form-label req" for="fDepartment">กลุ่มงาน / ฝ่าย</label>' +
    '<select class="form-select" id="fDepartment" required>' + deptOptions + '</select></div>' +
    field('Phone', 'เบอร์โทรศัพท์', 'text', b.Phone || user.Phone, true) +
    field('Purpose', 'วัตถุประสงค์การเดินทาง', 'text', b.Purpose || '', true) +
    field('Destination', 'สถานที่ปลายทาง', 'text', b.Destination || '', true) +
    field('Province', 'จังหวัด', 'text', b.Province || '', true) +
    field('Passengers', 'จำนวนผู้โดยสาร', 'number', b.Passengers || 1, true) +
    field('StartDate', 'วันที่เดินทาง', 'date', b.StartDate || today(), true) +
    field('StartTime', 'เวลาออกเดินทาง', 'time', b.StartTime || '08:00', true) +
    field('EndDate', 'วันที่กลับ', 'date', b.EndDate || today(), true) +
    field('EndTime', 'เวลากลับ', 'time', b.EndTime || '17:00', true) +
    '<div><label class="form-label req" for="fVehicleType">ประเภทรถที่ต้องการ</label>' +
    '<select class="form-select" id="fVehicleType" required>' + typeOptions + '</select></div>' +
    '<div><label class="form-label" for="fAttachment">เอกสารประกอบ (PDF / รูปภาพ)</label>' +
    '<input class="form-control" type="file" id="fAttachment" accept=".pdf,.jpg,.jpeg,.png">' +
    (b.AttachmentURL ? '<div class="hint"><a href="' + esc(b.AttachmentURL) + '" target="_blank" rel="noopener">ไฟล์แนบปัจจุบัน</a></div>' : '<div class="hint">ไม่เกิน 20MB</div>') +
    '</div></div>' +
    '<div class="mt-3"><label class="form-label" for="fNotes">หมายเหตุเพิ่มเติม</label>' +
    '<textarea class="form-control" id="fNotes" rows="3">' + esc(b.Notes || '') + '</textarea></div>' +
    '<div class="d-flex gap-2 mt-4"><button type="submit" class="btn btn-brand" id="btnSave">' +
    '<i class="fa-solid fa-floppy-disk me-1"></i> บันทึกคำขอ</button>' +
    '<button type="button" class="btn btn-outline-secondary" id="btnCancelForm">ยกเลิก</button></div></form>';

  $('#btnBack').addEventListener('click', () => { window.location.hash = '#/my'; });
  $('#btnCancelForm').addEventListener('click', () => { window.location.hash = '#/my'; });
  $('#bookingForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const btn = $('#btnSave');
    btn.disabled = true;
    try {
      const payload = {
        BookingID: id || '',
        RequestDate: $('#fRequestDate').value,
        Requester: $('#fRequester').value.trim(),
        Department: $('#fDepartment').value,
        Phone: $('#fPhone').value.trim(),
        Purpose: $('#fPurpose').value.trim(),
        Destination: $('#fDestination').value.trim(),
        Province: $('#fProvince').value.trim(),
        StartDate: $('#fStartDate').value,
        StartTime: $('#fStartTime').value,
        EndDate: $('#fEndDate').value,
        EndTime: $('#fEndTime').value,
        Passengers: $('#fPassengers').value,
        VehicleType: $('#fVehicleType').value,
        Notes: $('#fNotes').value.trim()
      };
      const file = $('#fAttachment').files[0];
      if (file) payload.Attachment = await readFileAsAttachment(file);
      await api('saveBooking', payload);
      toast('success', 'บันทึกคำขอเรียบร้อย');
      window.location.hash = '#/my';
    } catch (err) {
      fail(err);
      btn.disabled = false;
    }
  });
};

/* ============================== my bookings / trips ============================== */
views.my = async function () {
  const rows = await api('listBookings', {});
  const mine = rows.filter((b) => String(b.CreatedBy || '').toLowerCase() === String(me().Email || '').toLowerCase());
  const pending = mine.filter((b) => b.Status === 'Pending').length;
  $('#view').innerHTML =
    '<div class="page-head"><div><h2>การจองของฉัน</h2>' +
    '<div class="sub">ทั้งหมด ' + mine.length + ' รายการ · รออนุมัติ ' + pending + ' รายการ</div></div>' +
    '<div class="ms-auto"><a class="btn btn-brand btn-sm" href="#/new-booking"><i class="fa-solid fa-plus me-1"></i> ขอใช้รถ</a></div></div>' +
    bookingTable(mine, 'คุณยังไม่มีการจอง');
  initTable('.js-bookings');
  bindBookingRowActions(document);
};

views.trips = async function () {
  const rows = (await api('listBookings', {})).filter((b) => b.Status === 'Approved' || b.Status === 'InProgress');
  $('#view').innerHTML =
    '<div class="page-head"><div><h2>งานของฉัน</h2><div class="sub">เที่ยวที่ได้รับมอบหมายและยังไม่ปิดงาน</div></div></div>' +
    bookingTable(rows, 'ยังไม่มีงานที่ได้รับมอบหมาย');
  initTable('.js-bookings');
  bindBookingRowActions(document);
};

/* ============================== calendar ============================== */
views.calendar = async function () {
  destroyDataTable();
  const events = await api('getCalendarEvents');
  $('#view').innerHTML = '<div class="card card-body-pad"><div id="calendar"></div></div>';
  if (state.calendar) { try { state.calendar.destroy(); } catch (e) { /* ignore */ } }
  state.calendar = new FullCalendar.Calendar($('#calendar'), {
    initialView: 'dayGridMonth',
    height: 'auto',
    locale: 'th',
    headerToolbar: { left: 'prev,next today', center: 'title', right: 'dayGridMonth,timeGridWeek,listMonth' },
    buttonText: { today: 'วันนี้', month: 'เดือน', week: 'สัปดาห์', list: 'รายการ' },
    events: events,
    eventClick: (info) => { info.jsEvent.preventDefault(); openBooking(info.event.id); },
    eventTimeFormat: { hour: '2-digit', minute: '2-digit', hour12: false }
  });
  state.calendar.render();
};

/* ============================== approvals ============================== */
views.approvals = async function () {
  const rows = await api('listBookings', { status: 'Pending' });
  $('#view').innerHTML =
    '<div class="page-head"><div><h2>คำขอรออนุมัติ</h2>' +
    '<div class="sub">' + rows.length + ' รายการ · อนุมัติแล้วระบบจะจัดรถให้อัตโนมัติ</div></div></div>' +
    (rows.length
      ? '<div class="card table-card"><table class="table table-hover align-middle w-100 js-approvals"><thead><tr>' +
        '<th>เลขที่จอง</th><th>ผู้ขอ</th><th>หน่วยงาน</th><th>เส้นทาง</th><th>วันเดินทาง</th><th>ผู้โดยสาร</th><th>จัดการ</th>' +
        '</tr></thead><tbody>' + rows.map((b) =>
          '<tr><td><strong>' + esc(b.BookingID) + '</strong></td><td>' + esc(b.Requester) + '</td>' +
          '<td>' + esc(b.Department) + '</td><td>' + esc(b.Destination) + '</td>' +
          '<td>' + bookingTrip(b) + '</td><td>' + esc(b.Passengers) + '</td>' +
          '<td><div class="d-flex gap-1">' +
          '<button class="btn btn-sm btn-success btn-icon" data-approve="' + esc(b.BookingID) + '"><i class="fa-solid fa-check me-1"></i>อนุมัติ</button>' +
          '<button class="btn btn-sm btn-outline-danger btn-icon" data-reject="' + esc(b.BookingID) + '"><i class="fa-solid fa-xmark me-1"></i>ไม่อนุมัติ</button>' +
          '<button class="btn btn-sm btn-outline-secondary btn-icon" data-view="' + esc(b.BookingID) + '"><i class="fa-solid fa-eye"></i></button>' +
          '</div></td></tr>').join('') + '</tbody></table></div>'
      : '<div class="card"><div class="empty-state"><i class="fa-solid fa-circle-check"></i>ไม่มีคำขอรออนุมัติ</div></div>');
  if (rows.length) initTable('.js-approvals');
  bindBookingRowActions(document);
};

/* ============================== all bookings (admin) ============================== */
views.bookings = async function () {
  const depts = state.settings.departments || [];
  $('#view').innerHTML =
    '<div class="page-head"><div><h2>การจองทั้งหมด</h2><div class="sub">ทุกหน่วยงาน ทุกสถานะ</div></div></div>' +
    '<div class="toolbar">' +
    '<select class="form-select" id="fStatus" style="max-width:190px"><option value="">ทุกสถานะ</option>' +
    Object.keys(STATUS_LABEL).map((k) => '<option value="' + k + '">' + STATUS_LABEL[k] + '</option>').join('') + '</select>' +
    '<select class="form-select" id="fDept" style="max-width:200px"><option value="">ทุกหน่วยงาน</option>' +
    depts.map((d) => '<option>' + esc(d) + '</option>').join('') + '</select>' +
    '<input class="form-control" id="fQ" placeholder="ค้นหาเลขที่ / ผู้ขอ / ปลายทาง" style="max-width:280px">' +
    '<button class="btn btn-outline-secondary" id="btnSearch"><i class="fa-solid fa-magnifying-glass"></i></button></div>' +
    '<div id="rowsWrap"></div>';

  const load = async () => {
    const rows = await api('listBookings', {
      status: $('#fStatus').value,
      department: $('#fDept').value,
      q: $('#fQ').value.trim()
    });
    $('#rowsWrap').innerHTML = bookingTable(rows, 'ไม่พบรายการจอง');
    initTable('.js-bookings');
    bindBookingRowActions(document);
  };
  $('#btnSearch').addEventListener('click', () => load().catch(fail));
  $('#fQ').addEventListener('keydown', (e) => { if (e.key === 'Enter') load().catch(fail); });
  $('#fStatus').addEventListener('change', () => load().catch(fail));
  $('#fDept').addEventListener('change', () => load().catch(fail));
  await load();
};

/* ============================== master data ============================== */
function options(values, selected) {
  return values.map((v) => '<option' + (String(v) === String(selected) ? ' selected' : '') + '>' + esc(v) + '</option>').join('');
}
function masterStatusBadge(status) {
  const map = { Available: 'success', Unavailable: 'secondary', Maintenance: 'warning', OnLeave: 'danger', Active: 'success', Inactive: 'secondary', Pending: 'warning' };
  const label = { Available: 'พร้อมใช้งาน', Unavailable: 'ไม่พร้อม', Maintenance: 'ซ่อมบำรุง', OnLeave: 'ลา', Active: 'ใช้งาน', Inactive: 'ปิด', Pending: 'รออนุมัติ' };
  return '<span class="badge text-bg-' + (map[status] || 'secondary') + '">' + esc(label[status] || status) + '</span>';
}

views.vehicles = async function () {
  const rows = await api('listVehicles');
  $('#view').innerHTML =
    '<div class="page-head"><div><h2>รถ</h2><div class="sub">' + rows.length + ' คัน</div></div>' +
    '<div class="ms-auto"><button class="btn btn-brand btn-sm" id="btnAddVehicle"><i class="fa-solid fa-plus me-1"></i> เพิ่มรถ</button></div></div>' +
    '<div class="card table-card"><table id="vehicleTable" class="table table-hover align-middle w-100"><thead><tr>' +
    '<th>รหัส</th><th>ทะเบียน</th><th>ประเภท</th><th>ที่นั่ง</th><th>สถานะ</th><th>หมายเหตุ</th><th class="no-print">จัดการ</th>' +
    '</tr></thead><tbody>' + (rows.length ? rows.map((v) =>
      '<tr><td>' + esc(v.VehicleID) + '</td><td><strong>' + esc(v.LicensePlate) + '</strong></td>' +
      '<td>' + esc(v.VehicleType) + '</td><td>' + esc(v.Capacity) + '</td><td>' + masterStatusBadge(v.Status) + '</td>' +
      '<td>' + esc(v.Notes || '-') + '</td>' +
      '<td class="no-print"><div class="d-flex gap-1">' +
      '<button class="btn btn-sm btn-outline-primary btn-icon" data-edit-vehicle="' + esc(v.VehicleID) + '"><i class="fa-solid fa-pen"></i></button>' +
      '<button class="btn btn-sm btn-outline-danger btn-icon" data-del-vehicle="' + esc(v.VehicleID) + '"><i class="fa-solid fa-trash"></i></button>' +
      '</div></td></tr>').join('') : '<tr><td colspan="7"><div class="empty-state"><i class="fa-solid fa-van-shuttle"></i>ยังไม่มีข้อมูลรถ</div></td></tr>') +
    '</tbody></table></div>';
  initTable('#vehicleTable');
  $('#btnAddVehicle').addEventListener('click', () => vehicleModal(null));
  $$('[data-edit-vehicle]').forEach((b) => b.addEventListener('click', () => {
    vehicleModal(rows.filter((r) => r.VehicleID === b.getAttribute('data-edit-vehicle'))[0]);
  }));
  $$('[data-del-vehicle]').forEach((b) => b.addEventListener('click', async () => {
    if (!(await confirmAction('ลบรถ?', 'ลบ ' + b.getAttribute('data-del-vehicle') + ' ออกจากระบบ', 'ลบ'))) return;
    try { await api('deleteVehicle', b.getAttribute('data-del-vehicle')); toast('success', 'ลบแล้ว'); await refresh(); }
    catch (err) { fail(err); }
  }));
};

function vehicleModal(v) {
  const item = v || { VehicleID: '', LicensePlate: '', VehicleType: 'รถเก๋ง', Capacity: 4, Status: 'Available', PhotoURL: '', Notes: '' };
  const modal = openModal(
    '<div class="modal-header"><h5 class="modal-title">' + (v ? 'แก้ไขรถ' : 'เพิ่มรถ') + '</h5>' +
    '<button type="button" class="btn-close" data-bs-dismiss="modal"></button></div>' +
    '<div class="modal-body"><div class="grid two">' +
    '<div><label class="form-label req">ทะเบียนรถ</label><input class="form-control" id="vPlate" value="' + esc(item.LicensePlate) + '"></div>' +
    '<div><label class="form-label req">ประเภทรถ</label><select class="form-select" id="vType">' + options(VEHICLE_TYPES, item.VehicleType) + '</select></div>' +
    '<div><label class="form-label req">จำนวนที่นั่ง</label><input type="number" min="1" class="form-control" id="vCap" value="' + esc(item.Capacity) + '"></div>' +
    '<div><label class="form-label req">สถานะ</label><select class="form-select" id="vStatus">' + options(['Available', 'Unavailable', 'Maintenance'], item.Status) + '</select></div>' +
    '</div><div class="mt-3"><label class="form-label">ลิงก์รูปภาพ</label><input class="form-control" id="vPhoto" value="' + esc(item.PhotoURL) + '"></div>' +
    '<div class="mt-3"><label class="form-label">หมายเหตุ</label><textarea class="form-control" id="vNotes" rows="2">' + esc(item.Notes) + '</textarea></div></div>' +
    '<div class="modal-footer"><button class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">ยกเลิก</button>' +
    '<button class="btn btn-brand btn-sm" id="vSave">บันทึก</button></div>', 'modal-md'
  );
  modal.el.querySelector('#vSave').addEventListener('click', async () => {
    try {
      await api('saveVehicle', {
        VehicleID: item.VehicleID,
        LicensePlate: modal.el.querySelector('#vPlate').value.trim(),
        VehicleType: modal.el.querySelector('#vType').value,
        Capacity: modal.el.querySelector('#vCap').value,
        Status: modal.el.querySelector('#vStatus').value,
        PhotoURL: modal.el.querySelector('#vPhoto').value.trim(),
        Notes: modal.el.querySelector('#vNotes').value.trim()
      });
      toast('success', 'บันทึกแล้ว'); modal.modal.hide(); await refresh();
    } catch (err) { fail(err); }
  });
}

views.drivers = async function () {
  const rows = await api('listDrivers');
  $('#view').innerHTML =
    '<div class="page-head"><div><h2>พนักงานขับรถ</h2><div class="sub">' + rows.length + ' คน</div></div>' +
    '<div class="ms-auto"><button class="btn btn-brand btn-sm" id="btnAddDriver"><i class="fa-solid fa-plus me-1"></i> เพิ่มพนักงานขับรถ</button></div></div>' +
    '<div class="card table-card"><table id="driverTable" class="table table-hover align-middle w-100"><thead><tr>' +
    '<th>รหัส</th><th>ชื่อ-นามสกุล</th><th>เบอร์โทร</th><th>ใบอนุญาต</th><th>สถานะ</th><th>อีเมล</th><th class="no-print">จัดการ</th>' +
    '</tr></thead><tbody>' + (rows.length ? rows.map((d) =>
      '<tr><td>' + esc(d.DriverID) + '</td><td><strong>' + esc(d.DriverName) + '</strong></td>' +
      '<td>' + esc(d.Phone || '-') + '</td><td>' + esc(d.LicenseType || '-') + '</td>' +
      '<td>' + masterStatusBadge(d.Status) + '</td><td>' + esc(d.Email || '-') + '</td>' +
      '<td class="no-print"><div class="d-flex gap-1">' +
      '<button class="btn btn-sm btn-outline-primary btn-icon" data-edit-driver="' + esc(d.DriverID) + '"><i class="fa-solid fa-pen"></i></button>' +
      '<button class="btn btn-sm btn-outline-danger btn-icon" data-del-driver="' + esc(d.DriverID) + '"><i class="fa-solid fa-trash"></i></button>' +
      '</div></td></tr>').join('') : '<tr><td colspan="7"><div class="empty-state"><i class="fa-solid fa-id-card"></i>ยังไม่มีข้อมูล</div></td></tr>') +
    '</tbody></table></div>';
  initTable('#driverTable');
  $('#btnAddDriver').addEventListener('click', () => driverModal(null));
  $$('[data-edit-driver]').forEach((b) => b.addEventListener('click', () => {
    driverModal(rows.filter((r) => r.DriverID === b.getAttribute('data-edit-driver'))[0]);
  }));
  $$('[data-del-driver]').forEach((b) => b.addEventListener('click', async () => {
    if (!(await confirmAction('ลบพนักงานขับรถ?', 'ลบ ' + b.getAttribute('data-del-driver'), 'ลบ'))) return;
    try { await api('deleteDriver', b.getAttribute('data-del-driver')); toast('success', 'ลบแล้ว'); await refresh(); }
    catch (err) { fail(err); }
  }));
};

function driverModal(d) {
  const item = d || { DriverID: '', DriverName: '', Phone: '', LicenseType: 'ทั่วไป', Status: 'Available', Email: '' };
  const modal = openModal(
    '<div class="modal-header"><h5 class="modal-title">' + (d ? 'แก้ไขพนักงานขับรถ' : 'เพิ่มพนักงานขับรถ') + '</h5>' +
    '<button type="button" class="btn-close" data-bs-dismiss="modal"></button></div>' +
    '<div class="modal-body"><div class="grid two">' +
    '<div><label class="form-label req">ชื่อ-นามสกุล</label><input class="form-control" id="dName" value="' + esc(item.DriverName) + '"></div>' +
    '<div><label class="form-label">เบอร์โทร</label><input class="form-control" id="dPhone" value="' + esc(item.Phone) + '"></div>' +
    '<div><label class="form-label">ประเภทใบอนุญาต</label><select class="form-select" id="dLicense">' + options(['ทั่วไป', 'รถส่วนบุคคล', 'รถโดยสาร', 'รถบรรทุก'], item.LicenseType) + '</select></div>' +
    '<div><label class="form-label req">สถานะ</label><select class="form-select" id="dStatus">' + options(['Available', 'Unavailable', 'OnLeave'], item.Status) + '</select></div>' +
    '<div><label class="form-label">อีเมล</label><input type="email" class="form-control" id="dEmail" value="' + esc(item.Email) + '"></div>' +
    '</div></div><div class="modal-footer"><button class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">ยกเลิก</button>' +
    '<button class="btn btn-brand btn-sm" id="dSave">บันทึก</button></div>', 'modal-md'
  );
  modal.el.querySelector('#dSave').addEventListener('click', async () => {
    try {
      await api('saveDriver', {
        DriverID: item.DriverID,
        DriverName: modal.el.querySelector('#dName').value.trim(),
        Phone: modal.el.querySelector('#dPhone').value.trim(),
        LicenseType: modal.el.querySelector('#dLicense').value,
        Status: modal.el.querySelector('#dStatus').value,
        Email: modal.el.querySelector('#dEmail').value.trim()
      });
      toast('success', 'บันทึกแล้ว'); modal.modal.hide(); await refresh();
    } catch (err) { fail(err); }
  });
}

/* ============================== users & access ============================== */
views.users = async function () {
  const [rows, pending] = await Promise.all([api('listUsers'), api('listPendingUsers')]);
  const pendingHtml = pending.length
    ? '<div class="card mb-3"><div class="card-head"><i class="fa-solid fa-user-clock"></i> คำขอเข้าใช้งาน (' + pending.length + ')</div>' +
      '<div class="table-responsive"><table class="table align-middle mb-0"><thead><tr>' +
      '<th>ชื่อ</th><th>ชื่อผู้ใช้</th><th>หน่วยงาน</th><th>อีเมล</th><th>เบอร์โทร</th><th class="text-end">ดำเนินการ</th>' +
      '</tr></thead><tbody>' + pending.map((u) =>
        '<tr><td><strong>' + esc(u.Name) + '</strong></td><td>' + esc(u.Username) + '</td>' +
        '<td>' + esc(u.Department || '-') + '</td><td>' + esc(u.Email || '-') + '</td><td>' + esc(u.Phone || '-') + '</td>' +
        '<td class="text-end"><div class="d-flex gap-1 justify-content-end">' +
        '<button class="btn btn-sm btn-success btn-icon" data-approve-user="' + esc(u.UserID) + '"><i class="fa-solid fa-check me-1"></i>อนุมัติ</button>' +
        '<button class="btn btn-sm btn-outline-danger btn-icon" data-reject-user="' + esc(u.UserID) + '"><i class="fa-solid fa-xmark me-1"></i>ปฏิเสธ</button>' +
        '</div></td></tr>').join('') + '</tbody></table></div></div>'
    : '';

  $('#view').innerHTML = pendingHtml +
    '<div class="page-head"><div><h2>ผู้ใช้และสิทธิ์</h2>' +
    '<div class="sub">' + rows.length + ' บัญชี · ลงทะเบียนใหม่ต้องอนุมัติก่อนใช้งาน</div></div>' +
    '<div class="ms-auto"><button class="btn btn-brand btn-sm" id="btnAddUser"><i class="fa-solid fa-plus me-1"></i> เพิ่มผู้ใช้</button></div></div>' +
    '<div class="card table-card"><table id="userTable" class="table table-hover align-middle w-100"><thead><tr>' +
    '<th>รหัส</th><th>ชื่อ</th><th>ชื่อผู้ใช้</th><th>อีเมล</th><th>สิทธิ์</th><th>หน่วยงาน</th><th>สถานะ</th><th class="no-print">จัดการ</th>' +
    '</tr></thead><tbody>' + (rows.length ? rows.map((u) =>
      '<tr><td>' + esc(u.UserID) + '</td><td><strong>' + esc(u.Name) + '</strong></td>' +
      '<td>' + esc(u.Username || '-') + '</td><td>' + esc(u.Email || '-') + '</td>' +
      '<td>' + esc(ROLE_LABEL[u.Role] || u.Role) + '</td><td>' + esc(u.Department || '-') + '</td>' +
      '<td>' + masterStatusBadge(u.Status) + '</td>' +
      '<td class="no-print"><div class="d-flex gap-1">' +
      '<button class="btn btn-sm btn-outline-primary btn-icon" data-edit-user="' + esc(u.UserID) + '" title="แก้ไข"><i class="fa-solid fa-pen"></i></button>' +
      '<button class="btn btn-sm btn-outline-danger btn-icon" data-del-user="' + esc(u.UserID) + '" title="ลบ"><i class="fa-solid fa-trash"></i></button>' +
      '</div></td></tr>').join('') : '<tr><td colspan="8"><div class="empty-state"><i class="fa-solid fa-users"></i>ยังไม่มีผู้ใช้</div></td></tr>') +
    '</tbody></table></div>';

  initTable('#userTable');
  $('#btnAddUser').addEventListener('click', () => userModal(null));
  $$('[data-edit-user]').forEach((b) => b.addEventListener('click', () => {
    userModal(rows.filter((r) => r.UserID === b.getAttribute('data-edit-user'))[0]);
  }));
  $$('[data-del-user]').forEach((b) => b.addEventListener('click', async () => {
    if (!(await confirmAction('ลบผู้ใช้?', 'ลบ ' + b.getAttribute('data-del-user'), 'ลบ'))) return;
    try { await api('deleteUser', b.getAttribute('data-del-user')); toast('success', 'ลบแล้ว'); await refresh(); }
    catch (err) { fail(err); }
  }));
  $$('[data-approve-user]').forEach((b) => b.addEventListener('click', () => approveUserModal(
    pending.filter((u) => u.UserID === b.getAttribute('data-approve-user'))[0]
  )));
  $$('[data-reject-user]').forEach((b) => b.addEventListener('click', async () => {
    if (!(await confirmAction('ปฏิเสธคำขอ?', 'บัญชีนี้จะไม่สามารถเข้าใช้งานได้', 'ปฏิเสธ'))) return;
    try { await api('rejectUser', b.getAttribute('data-reject-user')); toast('success', 'ปฏิเสธแล้ว'); await refresh(); }
    catch (err) { fail(err); }
  }));
};

function approveUserModal(pendingUser) {
  const depts = state.settings.departments || [];
  const modal = openModal(
    '<div class="modal-header"><h5 class="modal-title">อนุมัติผู้ใช้ ' + esc(pendingUser.Name) + '</h5>' +
    '<button type="button" class="btn-close" data-bs-dismiss="modal"></button></div>' +
    '<div class="modal-body"><div class="mb-3"><label class="form-label">สิทธิ์</label>' +
    '<select class="form-select" id="aRole">' + options(['User', 'Manager', 'Driver', 'Admin'], 'User') + '</select></div>' +
    '<div class="mb-2"><label class="form-label">หน่วยงาน</label>' +
    '<select class="form-select" id="aDept">' + options(depts, pendingUser.Department) + '</select></div>' +
    '<div class="hint">ผู้ใช้จะเข้าสู่ระบบได้ทันทีหลังอนุมัติ</div></div>' +
    '<div class="modal-footer"><button class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">ยกเลิก</button>' +
    '<button class="btn btn-brand btn-sm" id="aSave">อนุมัติ</button></div>', 'modal-md'
  );
  modal.el.querySelector('#aSave').addEventListener('click', async () => {
    try {
      await api('approveUser', pendingUser.UserID,
        modal.el.querySelector('#aRole').value, modal.el.querySelector('#aDept').value);
      toast('success', 'อนุมัติแล้ว'); modal.modal.hide(); await refresh();
    } catch (err) { fail(err); }
  });
}

function userModal(u) {
  const depts = state.settings.departments || [];
  const item = u || { UserID: '', Name: '', Email: '', Role: 'User', Department: depts[0] || '', Phone: '', Status: 'Active', Username: '' };
  const modal = openModal(
    '<div class="modal-header"><h5 class="modal-title">' + (u ? 'แก้ไขผู้ใช้' : 'เพิ่มผู้ใช้') + '</h5>' +
    '<button type="button" class="btn-close" data-bs-dismiss="modal"></button></div>' +
    '<div class="modal-body"><div class="grid two">' +
    '<div><label class="form-label req">ชื่อ</label><input class="form-control" id="uName" value="' + esc(item.Name) + '"></div>' +
    '<div><label class="form-label req">ชื่อผู้ใช้</label><input class="form-control" id="uUsername" value="' + esc(item.Username || '') + '"></div>' +
    '<div><label class="form-label">อีเมล (แจ้งเตือน)</label><input type="email" class="form-control" id="uEmail" value="' + esc(item.Email) + '"></div>' +
    '<div><label class="form-label' + (u ? '' : ' req') + '">รหัสผ่าน' + (u ? ' (เว้นว่าง = ไม่เปลี่ยน)' : '') + '</label>' +
    '<input type="password" class="form-control" id="uPassword" autocomplete="new-password"></div>' +
    '<div><label class="form-label req">สิทธิ์</label><select class="form-select" id="uRole">' + options(['Admin', 'Manager', 'User', 'Driver'], item.Role) + '</select></div>' +
    '<div><label class="form-label">หน่วยงาน</label><select class="form-select" id="uDept"><option value="">-</option>' + options(depts, item.Department) + '</select></div>' +
    '<div><label class="form-label">เบอร์โทร</label><input class="form-control" id="uPhone" value="' + esc(item.Phone) + '"></div>' +
    '<div><label class="form-label req">สถานะ</label><select class="form-select" id="uStatus">' + options(['Active', 'Inactive', 'Pending'], item.Status) + '</select></div>' +
    '</div><div id="uError" class="auth-error d-none mt-3"></div></div>' +
    '<div class="modal-footer"><button class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">ยกเลิก</button>' +
    '<button class="btn btn-brand btn-sm" id="uSave">บันทึก</button></div>', 'modal-lg'
  );
  modal.el.querySelector('#uSave').addEventListener('click', async () => {
    const err = modal.el.querySelector('#uError');
    const show = (m) => { err.textContent = m; err.classList.remove('d-none'); };
    try {
      await api('saveUser', {
        UserID: item.UserID,
        Name: modal.el.querySelector('#uName').value.trim(),
        Username: modal.el.querySelector('#uUsername').value.trim(),
        Email: modal.el.querySelector('#uEmail').value.trim(),
        Password: modal.el.querySelector('#uPassword').value,
        Role: modal.el.querySelector('#uRole').value,
        Department: modal.el.querySelector('#uDept').value,
        Phone: modal.el.querySelector('#uPhone').value.trim(),
        Status: modal.el.querySelector('#uStatus').value
      });
      toast('success', 'บันทึกแล้ว'); modal.modal.hide(); await refresh();
    } catch (e) { show(e.message); }
  });
}

/* ============================== reports ============================== */
views.reports = async function () {
  destroyDataTable();
  $('#view').innerHTML =
    '<div class="page-head"><div><h2>รายงาน</h2><div class="sub">สรุปการใช้รถตามช่วงเวลา</div></div></div>' +
    '<div class="card card-pad mb-3"><div class="report-controls">' +
    '<div><label class="form-label">ประเภทรายงาน</label><select class="form-select" id="rType">' +
    '<option value="monthly">การใช้รถรายเดือน</option><option value="department">ตามหน่วยงาน</option>' +
    '<option value="vehicle">ตามรถแต่ละคัน</option><option value="driver">ตามพนักงานขับรถ</option></select></div>' +
    '<div><label class="form-label">จากวันที่</label><input type="date" class="form-control" id="rFrom" value="' + firstOfMonth() + '"></div>' +
    '<div><label class="form-label">ถึงวันที่</label><input type="date" class="form-control" id="rTo" value="' + today() + '"></div>' +
    '<button class="btn btn-brand" id="rRun"><i class="fa-solid fa-play me-1"></i> แสดงรายงาน</button>' +
    '<button class="btn btn-outline-success" id="rExcel"><i class="fa-solid fa-file-excel me-1"></i> Excel</button>' +
    '<button class="btn btn-outline-danger" id="rPdf"><i class="fa-solid fa-file-pdf me-1"></i> PDF</button></div></div>' +
    '<div id="reportArea"></div>';

  const run = async () => {
    const data = await api('getReport', $('#rType').value, $('#rFrom').value, $('#rTo').value);
    state.report = data;
    $('#reportArea').innerHTML = '<div class="card card-pad"><h5>' + esc(data.title) + '</h5>' +
      '<div class="hint mb-2">ช่วง ' + esc($('#rFrom').value) + ' ถึง ' + esc($('#rTo').value) +
      ' · รวม ' + esc(data.summary.trips) + ' เที่ยว</div>' +
      '<div style="overflow:auto"><table class="report-table" id="reportTable"><thead><tr>' +
      data.columns.map((c) => '<th>' + esc(c.label) + '</th>').join('') + '</tr></thead><tbody>' +
      (data.rows.length ? data.rows.map((row) => '<tr>' + data.columns.map((c) => '<td>' + esc(row[c.key]) + '</td>').join('') + '</tr>').join('')
        : '<tr><td colspan="' + data.columns.length + '">ไม่มีข้อมูลในช่วงที่เลือก</td></tr>') +
      '</tbody></table></div></div>';
    if (data.rows.length) initTable('#reportTable', { paging: false, info: false });
    else destroyDataTable();
  };

  $('#rRun').addEventListener('click', () => run().catch(fail));
  $('#rExcel').addEventListener('click', () => {
    if (!state.report) return toast('warning', 'กรุณาแสดงรายงานก่อน');
    const data = state.report;
    const aoa = [[data.title], data.columns.map((c) => c.label)]
      .concat(data.rows.map((r) => data.columns.map((c) => r[c.key])));
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Report');
    XLSX.writeFile(wb, 'report-' + $('#rType').value + '-' + today() + '.xlsx');
  });
  $('#rPdf').addEventListener('click', () => {
    if (!state.report) return toast('warning', 'กรุณาแสดงรายงานก่อน');
    const data = state.report;
    const html = '<html><head><meta charset="utf-8"><title>' + esc(data.title) + '</title>' +
      '<style>body{font-family:Sarabun,Tahoma,sans-serif;padding:24px}h2{color:#1f4e79}table{width:100%;border-collapse:collapse}' +
      'th,td{border:1px solid #ccc;padding:8px 10px;font-size:13px}th{background:#eaf2fb;text-align:left}</style></head><body>' +
      '<h2>' + esc(data.title) + '</h2><p>ช่วง ' + esc($('#rFrom').value) + ' ถึง ' + esc($('#rTo').value) + '</p>' +
      '<table><thead><tr>' + data.columns.map((c) => '<th>' + esc(c.label) + '</th>').join('') + '</tr></thead><tbody>' +
      data.rows.map((r) => '<tr>' + data.columns.map((c) => '<td>' + esc(r[c.key]) + '</td>').join('') + '</tr>').join('') +
      '</tbody></table></body></html>';
    const w = window.open('', '_blank');
    if (!w) return toast('warning', 'กรุณาอนุญาตป๊อปอัปเพื่อพิมพ์ PDF');
    w.document.write(html); w.document.close(); w.focus();
    setTimeout(() => w.print(), 300);
  });
  await run();
};

/* ============================== settings ============================== */
views.settings = async function () {
  const s = await api('getSettingsAdmin');
  const text = (key, label, type) => '<div><label class="form-label">' + esc(label) + '</label>' +
    '<input class="form-control" id="s_' + key + '" type="' + (type || 'text') + '" value="' + esc(s[key] || '') + '"></div>';
  $('#view').innerHTML =
    '<div class="page-head"><div><h2>ตั้งค่าระบบ</h2><div class="sub">มีผลกับคำขอถัดไปทันที</div></div></div>' +
    '<div class="card card-pad"><div class="grid two">' +
    text('SYSTEM_NAME', 'ชื่อระบบ') + text('BOOKING_PREFIX', 'คำนำหน้าเลขที่จอง') +
    text('TIMEZONE', 'เขตเวลา') + text('EMAIL_SENDER_NAME', 'ชื่อผู้ส่งอีเมล') +
    text('DRIVE_ROOT_FOLDER_ID', 'Drive Folder ID (ไฟล์แนบ)') + text('BACKUP_FOLDER_ID', 'Drive Folder ID (สำรอง)') +
    text('BACKUP_TIME', 'เวลาสำรองข้อมูล') + text('REMINDER_HOURS', 'แจ้งเตือนก่อนเดินทาง (ชั่วโมง)') +
    text('LINE_CHANNEL_TOKEN', 'LINE Channel Token', 'password') +
    '<div><label class="form-label">เปิดใช้ LINE</label><select class="form-select" id="s_LINE_ENABLED">' +
    '<option value="FALSE"' + (s.LINE_ENABLED !== 'TRUE' ? ' selected' : '') + '>ปิด</option>' +
    '<option value="TRUE"' + (s.LINE_ENABLED === 'TRUE' ? ' selected' : '') + '>เปิด</option></select></div>' +
    '</div><div class="mt-3"><label class="form-label">รายชื่อหน่วยงาน (คั่นด้วย ,)</label>' +
    '<textarea class="form-control" id="s_DEPARTMENTS" rows="2">' + esc(s.DEPARTMENTS || '') + '</textarea></div>' +
    '<div class="d-flex flex-wrap gap-2 mt-4">' +
    '<button class="btn btn-brand" id="sSave"><i class="fa-solid fa-floppy-disk me-1"></i> บันทึก</button>' +
    '<button class="btn btn-outline-secondary" id="sBackup"><i class="fa-solid fa-database me-1"></i> สำรองข้อมูลตอนนี้</button>' +
    '<button class="btn btn-outline-secondary" id="sSeed"><i class="fa-solid fa-flask me-1"></i> เพิ่มข้อมูลตัวอย่าง</button>' +
    '<button class="btn btn-outline-secondary" id="sTriggers"><i class="fa-solid fa-clock me-1"></i> ติดตั้ง Trigger</button></div>' +
    '<div class="hint mt-2">การตั้งค่าไดรฟ์/ไลน์มีผลกับคำขอถัดไปทันที</div></div>';

  $('#sSave').addEventListener('click', async () => {
    try {
      await api('saveSettings', {
        SYSTEM_NAME: $('#s_SYSTEM_NAME').value, BOOKING_PREFIX: $('#s_BOOKING_PREFIX').value,
        TIMEZONE: $('#s_TIMEZONE').value, EMAIL_SENDER_NAME: $('#s_EMAIL_SENDER_NAME').value,
        DRIVE_ROOT_FOLDER_ID: $('#s_DRIVE_ROOT_FOLDER_ID').value.trim(),
        BACKUP_FOLDER_ID: $('#s_BACKUP_FOLDER_ID').value.trim(),
        BACKUP_TIME: $('#s_BACKUP_TIME').value, REMINDER_HOURS: $('#s_REMINDER_HOURS').value,
        LINE_ENABLED: $('#s_LINE_ENABLED').value, LINE_CHANNEL_TOKEN: $('#s_LINE_CHANNEL_TOKEN').value,
        DEPARTMENTS: $('#s_DEPARTMENTS').value
      });
      toast('success', 'บันทึกการตั้งค่าแล้ว'); await refresh();
    } catch (err) { fail(err); }
  });
  $('#sBackup').addEventListener('click', async () => {
    if (!(await confirmAction('สำรองข้อมูลตอนนี้?', 'ระบบจะคัดลอกสเปรดชีตไปยังโฟลเดอร์สำรอง'))) return;
    try { await api('dailyBackup'); toast('success', 'สำรองข้อมูลแล้ว'); } catch (err) { fail(err); }
  });
  $('#sSeed').addEventListener('click', async () => {
    if (!(await confirmAction('เพิ่มข้อมูลตัวอย่าง?', 'เพิ่มรถ คนขับ และการจองตัวอย่าง (ทำครั้งเดียว)'))) return;
    try { toast('success', await api('seedExamples')); } catch (err) { fail(err); }
  });
  $('#sTriggers').addEventListener('click', async () => {
    try { toast('success', await api('setupTriggers')); } catch (err) { fail(err); }
  });
};

/* ============================== audit ============================== */
views.audit = async function () {
  destroyDataTable();
  const rows = await api('listAudit', 300);
  const cell = (v) => esc(v === null || v === undefined ? '' : String(v));
  $('#view').innerHTML =
    '<div class="page-head"><div><h2>บันทึกการใช้งาน</h2>' +
    '<div class="sub">' + rows.length + ' รายการล่าสุด</div></div></div>' +
    '<div class="card table-card"><table id="auditTable" class="table table-sm table-hover align-middle w-100"><thead><tr>' +
    '<th>เวลา</th><th>ผู้ใช้</th><th>สิทธิ์</th><th>การกระทำ</th><th>ประเภท</th><th>รหัสอ้างอิง</th><th>รายละเอียด</th>' +
    '</tr></thead><tbody>' + (rows.length ? rows.map((a) =>
      '<tr><td class="text-nowrap">' + cell(a.Timestamp) + '</td><td>' + cell(a.Email) + '</td>' +
      '<td>' + cell(a.Role) + '</td><td><strong>' + cell(a.Action) + '</strong></td>' +
      '<td>' + cell(a.Entity) + '</td><td>' + cell(a.EntityID) + '</td><td>' + cell(a.Details) + '</td></tr>').join('')
      : '<tr><td colspan="7"><div class="empty-state"><i class="fa-solid fa-clock-rotate-left"></i>ยังไม่มีบันทึก</div></td></tr>') +
    '</tbody></table></div>';
  if (rows.length) initTable('#auditTable');
};

/* ============================== password & status ============================== */
function openPasswordModal() {
  const modal = openModal(
    '<div class="modal-header"><h5 class="modal-title">เปลี่ยนรหัสผ่าน</h5>' +
    '<button type="button" class="btn-close" data-bs-dismiss="modal"></button></div>' +
    '<div class="modal-body"><div id="pwError" class="auth-error d-none"></div>' +
    '<div class="mb-3"><label class="form-label">รหัสผ่านเดิม</label><input type="password" class="form-control" id="pwOld"></div>' +
    '<div class="mb-3"><label class="form-label">รหัสผ่านใหม่ (อย่างน้อย 8 ตัวอักษร)</label><input type="password" class="form-control" id="pwNew"></div>' +
    '<div class="mb-2"><label class="form-label">ยืนยันรหัสผ่านใหม่</label><input type="password" class="form-control" id="pwNew2"></div>' +
    '</div><div class="modal-footer"><button class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">ยกเลิก</button>' +
    '<button class="btn btn-brand btn-sm" id="pwSave">บันทึก</button></div>', 'modal-md'
  );
  modal.el.querySelector('#pwSave').addEventListener('click', async () => {
    const err = modal.el.querySelector('#pwError');
    const show = (m) => { err.textContent = m; err.classList.remove('d-none'); };
    if (modal.el.querySelector('#pwNew').value !== modal.el.querySelector('#pwNew2').value) {
      return show('รหัสผ่านใหม่ทั้งสองช่องไม่ตรงกัน');
    }
    try {
      await api('changePassword', modal.el.querySelector('#pwOld').value, modal.el.querySelector('#pwNew').value);
      toast('success', 'เปลี่ยนรหัสผ่านแล้ว'); modal.modal.hide();
    } catch (e) { show(e.message); }
  });
}

const STATUS_BG = {
  Pending: '#d68910', Approved: '#2e75b6', InProgress: '#6c3483',
  Completed: '#1e8449', Rejected: '#b03a2e', Cancelled: '#5d6d7e'
};

async function renderStatus() {
  if (!state.qrToken) {
    $('#view').innerHTML = '<div class="empty-state"><i class="fa-solid fa-qrcode"></i>ไม่พบรหัสสถานะในลิงก์</div>';
    return;
  }
  try {
    const s = await api('getStatusByToken', state.qrToken);
    $('#view').innerHTML =
      '<div class="status-hero"><div class="banner" style="background:' + (STATUS_BG[s.Status] || '#2e75b6') + '">' +
      '<h2>' + esc(s.BookingID) + '</h2><p>' + esc(STATUS_LABEL[s.Status] || s.Status) + '</p></div>' +
      '<div class="body"><div class="detail-grid">' +
      [['ผู้ขอ', s.Requester + ' · ' + s.Department], ['เส้นทาง', s.Destination + ' จ.' + s.Province],
       ['วันเดินทาง', s.StartDate + ' ' + s.StartTime], ['วันกลับ', s.EndDate + ' ' + s.EndTime],
       ['ผู้โดยสาร', s.Passengers + ' คน'], ['ประเภทรถ', s.VehicleType],
       ['รถ', s.Vehicle || '-'], ['พนักงานขับรถ', s.Driver || '-']]
        .map((r) => '<div class="k">' + esc(r[0]) + '</div><div class="v">' + esc(r[1]) + '</div>').join('') +
      (s.RejectReason ? '<div class="k">เหตุผล</div><div class="v">' + esc(s.RejectReason) + '</div>' : '') +
      '</div><div class="mt-4"><a class="btn btn-brand btn-sm" href="#/dashboard"><i class="fa-solid fa-house me-1"></i> เปิดในระบบ</a></div></div></div>';
  } catch (err) {
    $('#view').innerHTML = '<div class="empty-state"><i class="fa-solid fa-link-slash"></i>' + esc(err.message || 'ลิงก์ไม่ถูกต้อง') + '</div>';
  }
}
