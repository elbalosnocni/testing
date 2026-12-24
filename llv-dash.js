/* Admin: ai chưa có lịch, nhắc qua thông báo đẩy hoặc chép tin nhắn. */
addEventListener('DOMContentLoaded', () => {
  const box = document.createElement('div'); box.className = 'bg-white rounded-xl p-5 space-y-3';
  box.innerHTML = '<h2 class="font-bold text-lg">Theo dõi chưa có lịch</h2><input type="month" id="dbMonth" class="border rounded-lg p-2"> <select id="dbBy" class="border rounded-lg p-2"><option value="section">Theo bộ phận</option><option value="dept">Theo phòng ban</option><option value="name">Theo nhân viên</option></select> <button type="button" id="dbLoad" class="border rounded-lg px-4 py-2">Xem</button><div id="dbSum"></div><div id="dbList" class="overflow-auto max-h-96 text-sm"></div>';
  $('adminPanel').prepend(box);
  const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const d = new Date(); $('dbMonth').value = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
  let data, groups = [];
  const text = g => `Nhắc gửi lịch làm việc tháng ${data.month.slice(5)}/${data.month.slice(0, 4)} — ${g.title}: còn ${g.list.length} người chưa có lịch (${g.list.map(e => e.name).join(', ')}). Vui lòng gửi lịch sớm.`;
  function draw() {
    const by = $('dbBy').value, map = {};
    data.missing.forEach(e => { const k = by === 'name' ? e.key : e[by] || '(trống)'; (map[k] = map[k] || { title: by === 'name' ? e.name : k, list: [] }).list.push(e); });
    groups = Object.values(map).sort((a, b) => b.list.length - a.list.length);
    $('dbSum').textContent = `${data.missing.length}/${data.total} người chưa có lịch tháng ${data.month}.`;
    $('dbList').innerHTML = groups.map((g, i) => `<div class="border-b py-2"><b>${esc(g.title)}</b> — ${g.list.length} người · Người lên lịch: ${esc([...new Set(g.list.flatMap(e => e.schedulers))].join(', ') || 'chưa phân quyền')}<br><span class="text-slate-500">${esc(g.list.map(e => e.name).join(', '))}</span><br><button type="button" data-i="${i}" data-a="push" class="border rounded px-2">🔔 Gửi thông báo</button> <button type="button" data-i="${i}" data-a="copy" class="border rounded px-2">📋 Chép tin nhắn</button></div>`).join('');
  }
  const call = async body => { const j = await post(Object.assign({ adminPassword, month: $('dbMonth').value }, body)); if (j.status !== 'success') throw Error(j.message); return j; };
  $('dbLoad').onclick = async () => { try { data = await call({ action: 'admin_missing' }); draw(); } catch (e) { msg(e.message, true); } };
  $('dbBy').onchange = () => data && draw();
  $('dbList').onclick = async ev => {
    const b = ev.target.closest('button'); if (!b) return; const g = groups[b.dataset.i];
    try {
      if (b.dataset.a === 'copy') { await navigator.clipboard.writeText(text(g)); return msg('Đã chép tin nhắn, dán vào Zalo/email.'); }
      if (!confirm('Gửi thông báo nhắc cho: ' + g.title + '?')) return;
      b.disabled = true; msg((await call({ action: 'admin_remind', keys: g.list.map(e => e.key) })).message);
    } catch (e) { msg(e.message, true); } finally { b.disabled = false; }
  };
});
