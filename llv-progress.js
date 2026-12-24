/* Thanh tiến trình đầu trang, chặn bấm lặp, tự thử lại khi hệ thống bận. Phần trăm khi chờ máy chủ là ước tính. */
(function () {
  const css = document.createElement('style');
  css.textContent = '#llvp{position:fixed;inset:0 0 auto;z-index:9999;background:#fff;color:#0f172a;box-shadow:0 2px 10px #0003;padding:10px 14px;font:14px system-ui;display:none}#llvp i{display:block;height:6px;background:#059669;border-radius:3px;width:0;margin-top:6px}#llvp button{float:right;border:1px solid #cbd5e1;border-radius:6px;padding:2px 10px;background:#fff;color:#0f172a}#llvb{position:fixed;inset:0;z-index:9998;display:none;cursor:wait}#msg:not(:empty),#status:not(:empty){position:fixed;top:64px;left:8px;right:8px;z-index:9997;background:#fff;color:#0f172a;padding:8px;border-radius:8px;box-shadow:0 2px 10px #0003;cursor:pointer}#msg.text-red-700{color:#b91c1c}';
  document.head.appendChild(css);
  document.addEventListener('click', e => { if (e.target.id === 'msg' || e.target.id === 'status') e.target.textContent = ''; });
  let box, block;
  function show(label, pct, cancel, lock) {
    if (!box) { box = document.createElement('div'); box.id = 'llvp'; block = document.createElement('div'); block.id = 'llvb'; document.body.append(block, box); }
    box.innerHTML = '<span></span><i></i>'; box.style.display = 'block'; block.style.display = lock ? 'block' : 'none';
    set(label, pct);
    if (cancel) { const b = document.createElement('button'); b.textContent = 'Hủy'; b.onclick = cancel; box.prepend(b); }
  }
  function set(label, pct) { box.querySelector('span').textContent = label + ' · ' + Math.round(pct) + '%'; box.querySelector('i').style.width = pct + '%'; }
  function hide() { if (box) box.style.display = block.style.display = 'none'; }
  window.LLVP = { show, hide };

  // [nhãn, số giây ước tính, cho hủy, khóa màn hình]
  const A = {
    schedule_submit: ['Đang kiểm tra & so sánh', 15, 1, 1], department_approve: ['Đang công bố (không đóng trang)', 25, 0, 1],
    publish_undo: ['Đang hoàn tác', 20, 0, 1], mapping_save: ['Đang lưu quy đổi', 8, 0, 1], sched_context: ['Đang tải bảng lịch', 10, 1, 1],
    admin_save_account: ['Đang lưu phân quyền', 8, 0, 1], admin_delete_account: ['Đang xóa tài khoản', 6, 0, 1],
    admin_save_department: ['Đang lưu bộ phận', 6, 0, 1], admin_save_shifts: ['Đang lưu ca', 6, 0, 1], admin_save_calendar: ['Đang lưu ngày', 8, 0, 1],
    admin_import_employees: ['Đang nhập nhân viên', 20, 0, 1], schedule_person: ['Đang tải lịch', 6, 0, 0], my_schedule: ['Đang tải lịch', 6, 0, 0]
  };
  const real = window.fetch.bind(window), busy = new Map(), wait = ms => new Promise(r => setTimeout(r, ms));
  window.fetch = function (url, opt) {
    let act = (String(url).match(/action=(\w+)/) || [])[1];
    try { act = act || JSON.parse(opt.body).action; } catch (e) { }
    const a = A[act]; if (!a) return real(url, opt);
    const key = url + ((opt && opt.body) || '');
    if (!busy.has(key)) busy.set(key, run(url, opt, a).finally(() => busy.delete(key)));
    return busy.get(key).then(r => r.clone());
  };
  async function run(url, opt, [label, sec, canCancel, lock]) {
    const ctl = new AbortController(), t0 = Date.now();
    show(label, 0, canCancel && (() => ctl.abort()), lock);
    const timer = setInterval(() => set(label, 95 * (1 - Math.exp(-(Date.now() - t0) / 1000 / (sec / 2)))), 300);
    try {
      for (let i = 0; ; i++) {
        const r = await real(url, Object.assign({}, opt, { signal: ctl.signal }));
        const j = await r.clone().json().catch(() => ({}));
        if (j.code !== 'BUSY' || i >= 2) return r;
        await wait(4000);
      }
    } catch (e) { throw ctl.signal.aborted ? Error('Đã hủy. Lịch công bố không thay đổi.') : e; }
    finally { clearInterval(timer); hide(); }
  }
})();
