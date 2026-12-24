/* llv-cal.js — màn hình lịch làm việc dạng tháng cho công nhân.
 * Vuốt trái/phải đổi tháng · chọn năm/tháng/ngày · nút "Hôm nay" · thông báo thay đổi lịch. */
(function (root) {
'use strict';
const pad = n => String(n).padStart(2, '0');
const E = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const daysIn = (y, m) => new Date(y, m, 0).getDate();
const mkey = (y, m) => y + '-' + pad(m);
const dstr = (y, m, d) => mkey(y, m) + '-' + pad(d);
const WD_LONG = ['Chủ nhật', 'Thứ hai', 'Thứ ba', 'Thứ tư', 'Thứ năm', 'Thứ sáu', 'Thứ bảy'];
const HOL = { WEEKLY_OFF: 'Nghỉ tuần', LEGAL_HOLIDAY: 'Lễ/Tết', COMPANY_OFF: 'Nghỉ CTY', COMPANY_WORKDAY: 'Làm bù', ANNUAL_LEAVE: 'Nghỉ phép' };
const REST = { OFF: 1, AL: 1, LE: 1, TS: 1 };

/** Lưới tháng, tuần bắt đầu từ thứ Hai. */
function buildMonth(y, m) {
  const off = (new Date(y, m - 1, 1).getDay() + 6) % 7, nd = daysIn(y, m), cells = [];
  for (let i = 0; i < off; i++) cells.push(null);
  for (let d = 1; d <= nd; d++) cells.push(d);
  while (cells.length % 7) cells.push(null);
  return cells;
}
const hm = t => { const x = String(t || '').match(/^(\d{1,2}):(\d{2})/); return x ? [+x[1], +x[2]] : null; };
function shortT(t) { const x = hm(t); if (!x) return ''; return x[0] + (x[1] ? 'h' + pad(x[1]) : 'h'); }
function hours(s) { const a = hm(s.start), b = hm(s.end); if (!a || !b) return 0; let d = (b[0] * 60 + b[1]) - (a[0] * 60 + a[1]); if (d <= 0) d += 1440; return d / 60; }
function isWork(s) { return !!s && !REST[String(s.code).toUpperCase()] && hours(s) > 0 && !(s.start === s.end); }
/** Quyết định vuốt: 1 = sang tháng sau (vuốt trái), -1 = tháng trước (vuốt phải), 0 = bỏ qua. */
function swipeDir(dx, dy) { if (Math.abs(dx) < 50 || Math.abs(dx) < Math.abs(dy) * 1.5) return 0; return dx < 0 ? 1 : -1; }
const addM = (y, m, d) => { const t = new Date(y, m - 1 + d, 1); return { y: t.getFullYear(), m: t.getMonth() + 1 }; };

if (typeof module === 'object' && module.exports) module.exports = { buildMonth, shortT, hours, isWork, swipeDir, addM };
if (typeof document === 'undefined') return;

/* ===================== Ứng dụng ===================== */
const $ = id => document.getElementById(id), LS = root.localStorage, CFG = root.LLV_CONFIG || {};
const lsGet = k => { try { return LS.getItem(k) } catch (e) { return null } }, lsSet = (k, v) => { try { LS.setItem(k, v) } catch (e) { } }, lsDel = k => { try { LS.removeItem(k) } catch (e) { } };
const now0 = new Date(), TODAY = { y: now0.getFullYear(), m: now0.getMonth() + 1, d: now0.getDate() };
const S = { me: null, mode: 'none', other: null, view: { y: TODAY.y, m: TODAY.m }, sel: dstr(TODAY.y, TODAY.m, TODAY.d), cache: {}, cal: {}, shifts: [], changes: [], pub: {}, pushAvail: false };
try { S.me = JSON.parse(lsGet('llv_me') || 'null') } catch (e) { }
const subId = () => lsGet('llv_sub') || '';
const isToday = (y, m, d) => y === TODAY.y && m === TODAY.m && d === TODAY.d;
const shiftOf = code => S.shifts.find(s => String(s.code).toLowerCase() === String(code).toLowerCase());
async function api(body) { const r = await fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body) }); return r.json(); }

/* ---------- Dữ liệu ---------- */
async function ensure(months) {
  const need = months.filter(m => !(m in S.cache)); if (!need.length) return;
  if (S.mode === 'me') {
    const j = await api({ action: 'my_schedule', subId: subId(), months: need });
    if (j.status !== 'success') { if (j.code === 'NO_SUB') { signOut(true); } throw Error(j.message || 'Không tải được lịch'); }
    Object.assign(S.cache, j.schedule); Object.assign(S.cal, j.calendarDays || {}); S.shifts = j.shifts || S.shifts;
  } else if (S.mode === 'other') {
    const j = await (await fetch(API + '?action=schedule_person&months=' + need.join(',') + '&key=' + encodeURIComponent(S.other.key))).json();
    if (j.status !== 'success') throw Error(j.message || 'Không tải được lịch');
    Object.assign(S.cache, j.schedule); Object.assign(S.cal, j.calendarDays || {}); S.shifts = j.shifts || S.shifts;
  }
}
async function loadAround() {
  const { y, m } = S.view, ms = [mkey(y, m), (p => mkey(p.y, p.m))(addM(y, m, -1)), (p => mkey(p.y, p.m))(addM(y, m, 1))];
  $('status').textContent = 'Đang tải…';
  try { await ensure(ms); $('status').textContent = ''; } catch (e) { $('status').textContent = '⚠ ' + e.message; }
}
async function loadChanges() {
  if (S.mode !== 'me') return;
  try { const j = await api({ action: 'my_changes', subId: subId() }); if (j.status === 'success') { S.changes = j.changes || []; S.pushAvail = !!j.pushAvailable; S.me = Object.assign(S.me || {}, j.employee); } } catch (e) { }
}

/* ---------- Vẽ ---------- */
const seen = () => lsGet('llv_seen') || '';
const ts = v => { const t = new Date(v || 0).getTime(); return isNaN(t) ? 0 : t; };
const isNew = c => ts(c.time) > ts(seen());
const unseen = () => S.changes.filter(isNew);
function chipHtml(code) {
  const s = shiftOf(code), up = String(code).toUpperCase();
  if (up === 'OFF') return '<span class="chip off">Nghỉ</span>';
  return `<span class="chip" style="background:${E((s && s.color) || '#e2e8f0')}">${E(code)}</span>`;
}
function renderTop() {
  const who = S.mode === 'me' ? S.me : S.mode === 'other' ? S.other : null;
  $('who').textContent = who ? who.name : 'Lịch làm việc';
  $('sub').textContent = S.mode === 'other' ? 'Đang xem lịch người khác' : S.mode === 'me' ? 'Lịch của tôi' : '';
  const u = unseen();
  $('banner').innerHTML = (S.mode === 'me' && u.length) ? `<button data-act="changes">🔔 Lịch của bạn có ${u.length} thay đổi mới — bấm để xem</button>` : '';
}
function render(dir) {
  renderTop();
  $('welcome').style.display = S.mode === 'none' ? 'block' : 'none';
  $('calSec').style.display = S.mode === 'none' ? 'none' : 'block';
  $('monthBtn').textContent = 'Tháng ' + S.view.m + ' / ' + S.view.y + ' ▾';
  $('today').className = (S.view.y === TODAY.y && S.view.m === TODAY.m && S.sel === dstr(TODAY.y, TODAY.m, TODAY.d)) ? 'on' : '';
  if (S.mode === 'none') return;
  const { y, m } = S.view, data = S.cache[mkey(y, m)] || {}, ch = new Set(unseen().map(c => c.date)), cells = buildMonth(y, m);
  let h = '';
  cells.forEach((d, i) => {
    if (!d) { h += '<div class="d blank"></div>'; return; }
    const ds = dstr(y, m, d), code = data[ds] || '', cal = S.cal[ds], hol = cal && (cal.type === 'LEGAL_HOLIDAY' || cal.type === 'COMPANY_OFF'), s = code ? shiftOf(code) : null;
    h += `<button class="d${i % 7 === 6 ? ' we' : ''}${isToday(y, m, d) ? ' today' : ''}${S.sel === ds ? ' sel' : ''}${hol ? ' hol' : ''}" data-d="${d}"><span class="n">${d}</span>${code ? chipHtml(code) : ''}${s && isWork(s) ? `<span class="tm">${shortT(s.start)}–${shortT(s.end)}</span>` : ''}${hol ? `<span class="lab">${E(HOL[cal.type])}</span>` : ''}${ch.has(ds) ? '<span class="dot"></span>' : ''}</button>`;
  });
  const g = $('grid'); g.innerHTML = h; g.className = dir ? (dir > 0 ? 'inR' : 'inL') : '';
  // tóm tắt tháng
  const cnt = {}; let work = 0;
  Object.keys(data).forEach(k => { if (k.slice(0, 7) === mkey(y, m)) { cnt[data[k]] = (cnt[data[k]] || 0) + 1; if (isWork(shiftOf(data[k]))) work++; } });
  const codes = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a]);
  $('chips').innerHTML = codes.length ? `<span class="c"><b>${work}</b> ngày làm</span>` + codes.map(c => `<span class="c">${chipHtml(c)} × ${cnt[c]}</span>`).join('') : '<span>Tháng này chưa có lịch.</span>';
  renderDetail();
}
function renderDetail() {
  const ds = S.sel; if (!ds) { $('detail').innerHTML = ''; return; }
  const y = +ds.slice(0, 4), m = +ds.slice(5, 7), d = +ds.slice(8), data = S.cache[mkey(y, m)] || {}, code = data[ds] || '', s = code ? shiftOf(code) : null, cal = S.cal[ds];
  const wd = WD_LONG[new Date(y, m - 1, d).getDay()];
  let h = `<h3>${wd}, ${pad(d)}/${pad(m)}/${y}${isToday(y, m, d) ? ' · Hôm nay' : ''}</h3>`;
  if (!code) h += '<div class="big" style="color:var(--mut)">Chưa có ca trong lịch</div>';
  else h += `<div class="big">${chipHtml(code)}<div><b>${E(s ? s.name : code)}</b>${s && isWork(s) ? `<div style="font-size:13px;color:var(--mut)">${E(s.start)} – ${E(s.end)} · ${Math.round(hours(s) * 10) / 10} giờ</div>` : ''}</div></div>`;
  if (cal && cal.type !== 'NORMAL' && cal.type !== 'WEEKLY_OFF') h += `<div class="note">${E(HOL[cal.type] || '')}${cal.name ? ': ' + E(cal.name) : ''}</div>`;
  const hist = S.changes.filter(c => c.date === ds).slice(0, 3);
  if (hist.length) h += hist.map(c => `<div class="hist">Đã đổi: ${E(c.oldV || 'không có ca')} → <b>${E(c.newV || 'bỏ ca')}</b> (${E(new Date(c.time).toLocaleDateString('vi-VN'))})</div>`).join('');
  $('detail').innerHTML = h;
}

/* ---------- Điều hướng ---------- */
async function setView(y, m, dir, sel) {
  S.view = { y, m };
  if (sel) S.sel = sel; else { const od = +S.sel.slice(8) || 1; S.sel = dstr(y, m, Math.min(od, daysIn(y, m))); }
  if (y === TODAY.y && m === TODAY.m && !sel && !dir) S.sel = dstr(TODAY.y, TODAY.m, TODAY.d);
  render(dir || 0); await loadAround(); render(0);
}
const go = d => { const n = addM(S.view.y, S.view.m, d); return setView(n.y, n.m, d); };
const goToday = () => setView(TODAY.y, TODAY.m, 0, dstr(TODAY.y, TODAY.m, TODAY.d));

/* ---------- Bảng chọn (sheet) ---------- */
function sheet(html) { $('sheetBody').innerHTML = html; $('sheet').classList.remove('hidden'); }
function closeSheet() { $('sheet').classList.add('hidden'); }
let pickYear = TODAY.y;
function pickerHtml() {
  let ms = ''; for (let m = 1; m <= 12; m++) ms += `<button data-act="pm" data-m="${m}" class="${pickYear === S.view.y && m === S.view.m ? 'cur' : (pickYear === TODAY.y && m === TODAY.m ? 'now' : '')}">Tháng ${m}</button>`;
  return `<h3>Chọn thời gian</h3><div class="yr"><button data-act="py" data-d="-1">‹</button><b>${pickYear}</b><button data-act="py" data-d="1">›</button></div><div class="mg">${ms}</div>
  <div style="margin-top:14px"><label style="font-size:13px;color:var(--mut)">Hoặc chọn ngày cụ thể</label><input type="date" id="pickDate" value="${S.sel}"></div><button class="btn" data-act="pickToday">Hôm nay</button><button class="btn alt" data-act="close">Đóng</button>`;
}
function changesHtml() {
  const list = S.changes.slice(0, 40).map(c => {
    const t = new Date(c.time), when = isNaN(t) ? '' : t.toLocaleString('vi-VN', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' });
    const txt = c.newV === 'LỊCH MỚI' ? 'Đã công bố lịch tháng ' + E(c.month.slice(5) + '/' + c.month.slice(0, 4)) : `Ngày <b>${E(c.date.slice(8) + '/' + c.date.slice(5, 7))}</b>: ${E(c.oldV || 'không có ca')} → <b>${E(c.newV || 'bỏ ca')}</b>`;
    return `<div class="li ${isNew(c) ? 'new' : ''}" ${c.date ? `data-act="goDay" data-ds="${E(c.date)}"` : ''}><small>${E(when)}</small><br>${txt}</div>`;
  }).join('');
  return `<h3>Thay đổi lịch gần đây</h3>${list || '<p style="color:var(--mut)">Chưa có thay đổi nào trong 45 ngày qua.</p>'}<button class="btn" data-act="seen">Đánh dấu đã xem tất cả</button><button class="btn alt" data-act="close">Đóng</button>`;
}
function settingsHtml() {
  const pushOn = lsGet('llv_push') === '1' && root.Notification && Notification.permission === 'granted';
  const iosHint = /iphone|ipad|ipod/i.test(navigator.userAgent) && !(matchMedia('(display-mode: standalone)').matches || navigator.standalone);
  let h = '<h3>Cài đặt</h3>';
  if (S.me) h += `<div class="li"><b>${E(S.me.name)}</b><br><small>Mã ${E(S.me.maChamCong || S.me.id || '')}</small></div>`;
  if (S.mode === 'me') {
    if (pushOn) h += '<div class="li">🔔 Đã bật thông báo trên thiết bị này</div>';
    else if (iosHint) h += '<div class="li" style="color:#92400e">Trên iPhone/iPad: bấm Chia sẻ → “Thêm vào Màn hình chính”, mở từ biểu tượng đó rồi bật thông báo (iOS 16.4+).</div>';
    else if (S.pushAvail && pushOk()) h += '<button class="row" data-act="push">🔔 Bật thông báo khi lịch thay đổi</button>';
    else h += '<div class="li"><small>Thông báo đẩy chưa được bật ở máy chủ — thay đổi vẫn hiện khi bạn mở trang.</small></div>';
    h += '<button class="row" data-act="changes">📋 Thay đổi lịch gần đây</button>';
  }
  if (S.me && S.mode !== 'me') h += '<button class="row" data-act="mine">👤 Về lịch của tôi</button>';
  h += '<button class="row" data-act="other">🔍 Xem lịch người khác</button><a class="row" href="bang.html" style="color:inherit;text-decoration:none">📊 Bảng lịch cả bộ phận</a>';
  if (S.me) h += '<button class="row" style="color:#dc2626" data-act="out">Ngừng theo dõi / đăng xuất</button>';
  return h + '<button class="btn alt" data-act="close">Đóng</button><div id="shErr" class="err"></div>';
}
function otherHtml(list) {
  return `<h3>Xem lịch người khác</h3><input id="srch" placeholder="Gõ tên hoặc mã nhân viên" autocomplete="off"><div id="srRes">${list || '<p style="color:var(--mut);font-size:14px">Gõ ít nhất 2 ký tự.</p>'}</div><button class="btn alt" data-act="close">Đóng</button>`;
}
const peopleReq = {};
function loadPeople(m) {
  return peopleReq[m] || (peopleReq[m] = fetch(API + '?action=schedule_people&month=' + m).then(r => r.json()).then(j => { if (j.status !== 'success') throw Error(j.message); S.pub[m] = j.employees; }).catch(e => { delete peopleReq[m]; throw e; }));
}
async function searchPeople(q) {
  const m = mkey(S.view.y, S.view.m);
  if (!S.pub[m]) { $('srRes').innerHTML = '<p style="color:var(--mut)">Đang tải danh sách…</p>'; try { await loadPeople(m); } catch (e) { $('srRes').innerHTML = '<p class="err">Không tải được danh sách.</p>'; return; } q = $('srch') ? $('srch').value : q; }
  const nk = x => String(x || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').toLowerCase(), k = nk(q).trim();
  if (k.length < 2) { $('srRes').innerHTML = '<p style="color:var(--mut);font-size:14px">Gõ ít nhất 2 ký tự.</p>'; return; }
  const hit = S.pub[m].filter(e => nk([e.name, e.id, e.maChamCong].join(' ')).includes(k)).slice(0, 30);
  $('srRes').innerHTML = hit.length ? hit.map(e => `<button class="row" data-act="pick" data-k="${E(e.maChamCong || e.id || e.name)}" data-n="${E(e.name)}">${E(e.name)}<small>${E(e.maChamCong || e.id)} · ${E(e.section || e.dept || '')}</small></button>`).join('') : '<p style="color:var(--mut)">Không tìm thấy.</p>';
}

/* ---------- Đăng ký / thông báo ---------- */
const pushOk = () => ('serviceWorker' in navigator) && ('PushManager' in root) && ('Notification' in root) && CFG.FIREBASE && CFG.FIREBASE.projectId && CFG.VAPID_KEY;
async function register() {
  try {
    $('meErr').textContent = '';
    const j = await api({ action: 'sub_register', code: $('meCode').value.trim(), last4: $('meLast4').value.trim(), subId: subId(), device: navigator.userAgent.slice(0, 100) });
    if (j.status !== 'success') throw Error(j.message);
    lsSet('llv_sub', j.subId); lsSet('llv_me', JSON.stringify(j.employee)); lsSet('llv_seen', new Date().toISOString());
    S.me = j.employee; S.mode = 'me'; S.cache = {}; S.changes = [];
    await setView(TODAY.y, TODAY.m, 0, dstr(TODAY.y, TODAY.m, TODAY.d)); await loadChanges(); render(0);
    if (pushOk() && S.pushAvail && !/iphone|ipad|ipod/i.test(navigator.userAgent) && confirm('Bật thông báo để nhận tin ngay khi lịch của bạn thay đổi?')) enablePush();
  } catch (e) { $('meErr').textContent = e.message; }
}
function signOut(silent) {
  if (!silent && !confirm('Ngừng theo dõi và tắt thông báo trên thiết bị này?')) return;
  if (!silent) api({ action: 'sub_unregister', subId: subId() }).catch(() => { });
  ['llv_sub', 'llv_me', 'llv_push', 'llv_seen'].forEach(lsDel); S.me = null; S.mode = 'none'; S.cache = {}; S.changes = []; closeSheet(); render(0);
}
const loadScript = src => new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(Error('Không tải được ' + src)); document.head.appendChild(s); });
async function enablePush() {
  const err = t => { const e = $('shErr'); if (e) e.textContent = t; else alert(t); };
  try {
    if (!pushOk()) throw Error('Trình duyệt này chưa hỗ trợ thông báo đẩy.');
    if (await Notification.requestPermission() !== 'granted') throw Error('Bạn chưa cho phép thông báo. Hãy bật quyền thông báo cho trang này trong cài đặt trình duyệt.');
    const reg = await navigator.serviceWorker.register('sw.js'); await navigator.serviceWorker.ready;
    if (!root.firebase) { await loadScript('https://www.gstatic.com/firebasejs/10.12.2/firebase-app-compat.js'); await loadScript('https://www.gstatic.com/firebasejs/10.12.2/firebase-messaging-compat.js'); }
    if (!firebase.apps.length) firebase.initializeApp(CFG.FIREBASE);
    const token = await firebase.messaging().getToken({ vapidKey: CFG.VAPID_KEY, serviceWorkerRegistration: reg });
    if (!token) throw Error('Không lấy được mã thiết bị.');
    const j = await api({ action: 'sub_token', subId: subId(), token, device: navigator.userAgent.slice(0, 100) });
    if (j.status !== 'success') throw Error(j.message);
    lsSet('llv_push', '1'); sheet(settingsHtml());
  } catch (e) { err(e.message); }
}

/* ---------- Sự kiện ---------- */
function bind() {
  $('prev').onclick = () => go(-1); $('next').onclick = () => go(1); $('today').onclick = goToday;
  $('monthBtn').onclick = () => { pickYear = S.view.y; sheet(pickerHtml()); };
  $('gear').onclick = () => sheet(settingsHtml());
  $('banner').onclick = ev => { if (ev.target.closest('[data-act="changes"]')) sheet(changesHtml()); };
  $('grid').onclick = ev => { const b = ev.target.closest('[data-d]'); if (!b) return; S.sel = dstr(S.view.y, S.view.m, +b.dataset.d); render(0); };
  $('meGo').onclick = register; $('otherBtn').onclick = () => { sheet(otherHtml()); const i = $('srch'); i.oninput = () => searchPeople(i.value); i.focus(); loadPeople(mkey(S.view.y, S.view.m)).catch(() => { }); };
  $('sheet').onclick = async ev => {
    if (ev.target === $('sheet')) return closeSheet();
    const b = ev.target.closest('[data-act]'); if (!b) return; const a = b.dataset.act;
    if (a === 'close') closeSheet();
    else if (a === 'py') { pickYear += +b.dataset.d; sheet(pickerHtml()); }
    else if (a === 'pm') { closeSheet(); await setView(pickYear, +b.dataset.m, pickYear * 12 + +b.dataset.m > S.view.y * 12 + S.view.m ? 1 : -1); }
    else if (a === 'pickToday') { closeSheet(); await goToday(); }
    else if (a === 'changes') sheet(changesHtml());
    else if (a === 'seen') { lsSet('llv_seen', new Date().toISOString()); closeSheet(); render(0); }
    else if (a === 'goDay') { const ds = b.dataset.ds; closeSheet(); await setView(+ds.slice(0, 4), +ds.slice(5, 7), 0, ds); }
    else if (a === 'push') enablePush();
    else if (a === 'out') signOut(false);
    else if (a === 'mine') { S.mode = 'me'; S.cache = {}; S.other = null; closeSheet(); await setView(TODAY.y, TODAY.m, 0, dstr(TODAY.y, TODAY.m, TODAY.d)); }
    else if (a === 'other') { sheet(otherHtml()); const i = $('srch'); i.oninput = () => searchPeople(i.value); i.focus(); loadPeople(mkey(S.view.y, S.view.m)).catch(() => { }); }
    else if (a === 'pick') { S.mode = 'other'; S.other = { key: b.dataset.k, name: b.dataset.n }; S.cache = {}; closeSheet(); await setView(S.view.y, S.view.m, 0); }
  };
  $('sheet').onchange = async ev => { if (ev.target.id === 'pickDate' && ev.target.value) { const ds = ev.target.value; closeSheet(); await setView(+ds.slice(0, 4), +ds.slice(5, 7), 0, ds); } };
  // vuốt trái/phải để đổi tháng
  let sx = 0, sy = 0, tracking = false; const w = $('calWrap');
  w.addEventListener('touchstart', e => { const t = e.touches[0]; sx = t.clientX; sy = t.clientY; tracking = true; }, { passive: true });
  w.addEventListener('touchend', e => { if (!tracking) return; tracking = false; const t = e.changedTouches[0], d = swipeDir(t.clientX - sx, t.clientY - sy); if (d) go(d); }, { passive: true });
  document.addEventListener('keydown', e => { if (!$('sheet').classList.contains('hidden')) { if (e.key === 'Escape') closeSheet(); return; } if (e.key === 'ArrowLeft') go(-1); else if (e.key === 'ArrowRight') go(1); else if (e.key === 't' || e.key === 'T') goToday(); });
}
async function boot() {
  bind();
  const q = new URLSearchParams(location.search), pm = q.get('month'), pd = q.get('day');
  if (pm && /^\d{4}-\d{2}$/.test(pm)) { S.view = { y: +pm.slice(0, 4), m: +pm.slice(5, 7) }; S.sel = pd ? dstr(S.view.y, S.view.m, +pd) : dstr(S.view.y, S.view.m, 1); }
  if (S.me && subId()) { S.mode = 'me'; render(0); await loadAround(); await loadChanges(); render(0); } else render(0);
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('sw.js').catch(() => { });
}
document.addEventListener('DOMContentLoaded', boot);
})(typeof self !== 'undefined' ? self : this);
