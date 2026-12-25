const API='https://script.google.com/macros/s/AKfycbzn4ymnmgcmSqrFS3wX0pmYmclCA31G4QCVw290QnrbHJfN0K71xvUOtsPskHLmxP9R/exec';
const $ = id => document.getElementById(id), pad = n => String(n).padStart(2, '0');
let employees = [], shifts = [], calendarDays = {}, months = [];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const vi = (a, b) => String(a || '').localeCompare(String(b || ''), 'vi');
const DT = { WEEKLY_OFF: 'Nghỉ tuần', LEGAL_HOLIDAY: 'Lễ/Tết', COMPANY_OFF: 'Nghỉ CTY', COMPANY_WORKDAY: 'Làm bù', ANNUAL_LEAVE: 'Phép' };
const shiftOf = v => shifts.find(s => [s.code, s.name].some(x => String(x).toLowerCase() === String(v).toLowerCase()));
const shiftAdd = (m, k) => { const [y, mo] = m.split('-').map(Number), d = new Date(y, mo - 1 + k, 1); return d.getFullYear() + '-' + pad(d.getMonth() + 1); };
const daysOf = m => { const [y, mo] = m.split('-').map(Number); return Array.from({ length: new Date(y, mo, 0).getDate() }, (_, i) => `${m}-${pad(i + 1)}`); };
const label = m => m.slice(5) + '/' + m.slice(0, 4);

async function load() {
  const base = $('month').value; if (!base) return alert('Chọn tháng.');
  const want = $('range').value.split(',').map(k => shiftAdd(base, +k));
  let done = 0, t = 0; const bar = () => window.LLVP && LLVP.show(`Đang tải lịch (${done}/${want.length} tháng)`, (done + t) / want.length * 100);
  const timer = setInterval(() => { t += (0.9 - t) * 0.06; bar(); }, 300);
  $('load').disabled = true; $('loadState').textContent = 'Đang tải…'; bar();
  try {
    const res = [];
    for (const m of want) {
      const j = await (await fetch(API + '?action=schedule_get&month=' + m)).json();
      if (j.status !== 'success') throw Error(j.message || 'API lỗi');
      res.push(j); done++; t = 0;
    }
    const map = {}; calendarDays = {};
    res.forEach(j => { Object.assign(calendarDays, j.calendarDays); shifts = j.shifts || []; (j.employees || []).forEach(e => { const k = e.maChamCong || e.id || e.name, o = map[k] || (map[k] = { shifts: {} }), s = Object.assign(o.shifts, e.shifts); Object.assign(o, e, { shifts: s }); }); });
    employees = Object.values(map); months = want;
    const secs = [...new Set(employees.map(e => e.section).filter(Boolean))].sort(vi), old = $('dept').value;
    $('dept').innerHTML = '<option value="">Tất cả bộ phận</option>' + secs.map(d => `<option>${esc(d)}</option>`).join('');
    $('dept').value = secs.includes(old) ? old : '';
    window.render(); $('loadState').textContent = 'Đã tải';
  } catch (e) { $('loadState').textContent = 'Lỗi API'; alert('Không tải được lịch: ' + e.message); }
  finally { clearInterval(timer); window.LLVP && LLVP.hide(); $('load').disabled = false; }
}
function filtered() {
  const q = $('q').value.trim().toLocaleLowerCase('vi'), dep = $('dept').value;
  return employees.filter(e => (!dep || e.section === dep) && [e.id, e.maChamCong, e.name, e.dept, e.section, e.position].join(' ').toLocaleLowerCase('vi').includes(q))
    .sort((a, b) => vi(a.dept, b.dept) || vi(a.section, b.section) || (a.rank || 999) - (b.rank || 999) || vi(a.name, b.name));
}
/* Dòng đang xem (tôn trọng "Chỉ hiện lịch của tôi") và các ca chúng dùng trong một tháng. */
function visible() { const hidden = new Set([...$('table').querySelectorAll('tbody tr')].filter(r => r.style.display === 'none').map(r => r.dataset.k)); return filtered().filter(e => !hidden.has(String(e.maChamCong || e.id))); }
const usedIn = (rows, ds) => { const u = new Set(rows.flatMap(e => ds.map(d => e.shifts[d]).filter(Boolean).map(v => shiftOf(v)?.code))); return shifts.filter(s => u.has(s.code)); };
const workCount = (e, ds) => ds.filter(d => { const s = shiftOf(e.shifts[d]); return e.shifts[d] && (!s || String(s.start) !== String(s.end)); }).length;
const chip = v => { const s = shiftOf(v); return `<span class="shift" ${s ? `title="${esc(s.name)} · ${esc(s.start)}–${esc(s.end)}" style="background:${esc(s.color || '#e2e8f0')}"` : ''}>${esc(s ? s.code : v)}</span>`; };
const type = d => (calendarDays[d]?.type || 'NORMAL').toLowerCase();

function render() {
  const rows = filtered(), ds = months.flatMap(daysOf);
  $('title').textContent = 'Lịch làm việc tháng ' + months.map(label).join(' · ');
  $('legend').innerHTML = shifts.map(s => `<span class="legend-item">${chip(s.code)}<span><b>${esc(s.name)}</b> ${esc(s.start)}–${esc(s.end)}</span></span>`).join('');
  $('nEmp').textContent = rows.length; $('nShift').textContent = rows.reduce((a, e) => a + ds.filter(d => e.shifts[d]).length, 0);
  $('table').innerHTML = '<thead><tr><th class="left">Nhân viên / Bộ phận</th><th>Mã chấm công</th>' + ds.map(d => `<th class="dayhead day-${type(d)}" title="${esc(calendarDays[d]?.name)}">${+d.slice(8)}${months.length > 1 ? '/' + +d.slice(5, 7) : ''}<small>${DT[calendarDays[d]?.type] || ''}</small></th>`).join('') + '</tr></thead><tbody>' +
    rows.map(e => `<tr data-k="${esc(e.maChamCong || e.id)}"><td class="left"><b>${esc(e.name)}</b><div class="text-xs text-slate-500">${esc(e.id)} · ${esc(e.section || e.dept)}</div></td><td>${esc(e.maChamCong)}</td>` + ds.map(d => `<td class="day-${type(d)}">${e.shifts[d] ? chip(e.shifts[d]) : '—'}</td>`).join('') + '</tr>').join('') + '</tbody>';
}
const grouped = rows => { const g = []; let last; rows.forEach(e => { const k = [e.dept, e.section].filter(Boolean).join(' › '); if (k !== last) g.push({ head: last = k }); g.push({ e }); }); return g; };
const scopeName = () => $('dept').value || 'Tất cả bộ phận';

async function exportX() {
  const rows = visible(); if (!rows.length) return alert('Không có nhân viên để xuất.');
  if (!window.ExcelJS) await new Promise((ok, no) => { const c = document.createElement('script'); c.src = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js'; c.onload = ok; c.onerror = () => no(alert('Không tải được thư viện Excel.')); document.head.appendChild(c); });
  const wb = new ExcelJS.Workbook(), thin = { style: 'thin' }, box = { top: thin, left: thin, bottom: thin, right: thin };
  const fill = c => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: /^#[0-9a-f]{6}$/i.test(c) ? 'FF' + c.slice(1) : 'FFE2E8F0' } });
  for (const m of months) {
    const ds = daysOf(m), n = 7 + ds.length;
    const ws = wb.addWorksheet('LICH ' + m, { pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '3:4', margins: { left: .2, right: .2, top: .3, bottom: .3, header: 0, footer: 0 } } });
    ws.addRow([`LỊCH LÀM VIỆC ${scopeName().toUpperCase()} — THÁNG ${label(m)}`]).font = { bold: true, size: 14 }; ws.addRow([]);
    const border = r => { for (let c = 1; c <= n; c++) r.getCell(c).border = box; return r; };
    border(ws.addRow(['', '', '', '', '', ...ds.map(d => ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'][new Date(d + 'T00:00').getDay()])]));
    border(ws.addRow(['Mã NV', 'Mã CC', 'Họ tên', 'Chức vụ', 'Tổ trưởng', ...ds.map(d => +d.slice(8)), 'Có ca', 'Không ca'])).font = { bold: true };
    grouped(rows).forEach(({ head, e }) => {
      if (!e) { const r = border(ws.addRow([head])); r.font = { bold: true }; for (let c = 1; c <= n; c++) r.getCell(c).fill = fill('#cbd5e1'); return; }
      const w = workCount(e, ds), r = border(ws.addRow([e.id, e.maChamCong, e.name, e.position, e.leader || '', ...ds.map(d => shiftOf(e.shifts[d])?.code || e.shifts[d] || ''), w, ds.length - w]));
      ds.forEach((d, i) => { const s = shiftOf(e.shifts[d]); if (s) r.getCell(6 + i).fill = fill(s.color); });
    });
    ws.addRow([]); ws.addRow(['Chú thích ca']).font = { bold: true };
    usedIn(rows, ds).forEach(s => { const r = ws.addRow([s.code, '', `${s.name} (${s.start}–${s.end})`]); r.getCell(1).fill = fill(s.color); });
    ws.addRow([]);
    const sign = ws.addRow([]); sign.getCell(3).value = 'NGƯỜI LẬP BẢNG'; sign.getCell(n - 12).value = 'NGƯỜI DUYỆT'; sign.font = { bold: true };
    const hint = ws.addRow([]); hint.getCell(3).value = hint.getCell(n - 12).value = '(Ký, ghi rõ họ tên)';
    [8, 7, 26, 14, 14, ...ds.map(() => 5.5), 6, 8].forEach((w, i) => ws.getColumn(i + 1).width = w);
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([await wb.xlsx.writeBuffer()]));
  a.download = `Lich_${scopeName().replace(/[\\/:*?"<>|\s]+/g, '_')}_${months.join('_')}.xlsx`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
function buildPrint() {
  const rows = visible();
  $('printArea').innerHTML = months.map(m => { const ds = daysOf(m);
    return `<section><h2>LỊCH LÀM VIỆC ${esc(scopeName().toUpperCase())} — THÁNG ${label(m)}</h2><table><colgroup><col style="width:15%"><col style="width:5%">${ds.map(() => '<col>').join('')}<col style="width:3%"></colgroup><thead><tr><th>Họ tên</th><th>Mã CC</th>${ds.map(d => `<th>${+d.slice(8)}</th>`).join('')}<th>Ca</th></tr></thead><tbody>` +
      grouped(rows).map(({ head, e }) => e ? `<tr><td class="l">${esc(e.name)}</td><td>${esc(e.maChamCong)}</td>${ds.map(d => { const s = shiftOf(e.shifts[d]); return `<td style="background:${esc(s?.color || '')}">${esc(s?.code || e.shifts[d] || '')}</td>`; }).join('')}<td>${workCount(e, ds)}</td></tr>` : `<tr><th class="l" colspan="${ds.length + 3}">${esc(head)}</th></tr>`).join('') +
      `</tbody></table><p><b>Chú thích:</b> ${usedIn(rows, ds).map(s => `<b>${esc(s.code)}</b> ${esc(s.name)} (${esc(s.start)}–${esc(s.end)})`).join(' · ')}</p><div class="sign"><div><b>NGƯỜI LẬP BẢNG</b><br>(Ký, ghi rõ họ tên)</div><div><b>NGƯỜI DUYỆT</b><br>(Ký, ghi rõ họ tên)</div></div></section>`; }).join('');
}
const d0 = new Date(); $('month').value = d0.getFullYear() + '-' + pad(d0.getMonth() + 1);
const showLegend = on => { $('legend').style.display = on ? '' : 'none'; $('legendBtn').textContent = on ? '▾ Ẩn chú thích ca' : '▸ Hiện chú thích ca'; try { localStorage.llvLegend = on ? '1' : ''; } catch (e) { } };
$('legendBtn').onclick = () => showLegend($('legend').style.display === 'none');
try { showLegend(!!localStorage.llvLegend); } catch (e) { showLegend(false); }
$('load').onclick = load; $('range').onchange = load; $('q').oninput = () => window.render(); $('dept').onchange = () => window.render();
$('export').onclick = exportX; $('print').onclick = () => print(); addEventListener('beforeprint', buildPrint);
addEventListener('DOMContentLoaded', load);
