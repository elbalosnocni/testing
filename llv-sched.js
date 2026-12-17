/* llv-sched.js — logic thuần cho bảng lịch nhiều tháng: gán hàng loạt, ghép Excel vào bảng, kiểm tra xuyên tháng.
 * Chạy trên trình duyệt (window.LLVS) và Node để kiểm thử. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.LLVS = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function nameKey(s) { return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase().replace(/[^a-z0-9 ]/g, '').replace(/\s+/g, ' ').trim(); }
  function normCode(v) { var s = String(v == null ? '' : v).replace(/\s+/g, '').toUpperCase(); if (/^\d+$/.test(s)) s = s.replace(/^0+(?=\d)/, ''); return s; }
  function daysIn(ym) { return new Date(+ym.slice(0, 4), +ym.slice(5, 7), 0).getDate(); }
  function addMonth(ym, d) { var t = new Date(+ym.slice(0, 4), +ym.slice(5, 7) - 1 + d, 1); return t.getFullYear() + '-' + pad(t.getMonth() + 1); }
  function dstr(ym, d) { return ym + '-' + pad(d); }
  function dow(ds) { return new Date(Date.UTC(+ds.slice(0, 4), +ds.slice(5, 7) - 1, +ds.slice(8, 10))).getUTCDay(); } // 0=CN
  function fmtDM(ds) { return ds.slice(8, 10) + '/' + ds.slice(5, 7); }

  /* ----- Thông tin ca: giờ, nghỉ hay làm ----- */
  var REST = { OFF: 1, AL: 1, LE: 1, TS: 1 };
  function mins(t) { var m = String(t || '').match(/^(\d{1,2}):(\d{2})/); return m ? +m[1] * 60 + +m[2] : null; }
  function catalogInfo(catalog) {
    var out = {};
    catalog.forEach(function (s) {
      var a = mins(s.start), b = mins(s.end), hasH = a != null && b != null && a !== b;
      var kind = REST[String(s.code).toUpperCase()] ? 'rest' : (hasH ? 'work' : (String(s.code).toUpperCase() === 'WFH' ? 'workNoHours' : 'rest'));
      out[s.code] = { code: s.code, name: s.name, color: s.color || '', kind: kind, start: hasH ? a : null, end: hasH ? b : null, overnight: hasH && b < a, startTxt: s.start, endTxt: s.end };
    });
    return out;
  }

  /* ----- Chọn ngày ----- */
  function parseDayList(txt, max) {
    var out = {}, parts = String(txt || '').split(/[,;\s]+/);
    parts.forEach(function (p) {
      var m = p.match(/^(\d{1,2})(?:-(\d{1,2}))?$/); if (!m) return;
      var a = +m[1], b = m[2] ? +m[2] : a; if (a > b) { var t = a; a = b; b = t; }
      for (var d = a; d <= b; d++) if (d >= 1 && d <= max) out[d] = 1;
    });
    return Object.keys(out).map(Number).sort(function (x, y) { return x - y; });
  }
  /** opt: {kind:'all'|'weekdays'|'range'|'list', days:[0..6], from, to, list} */
  function pickDates(ym, opt) {
    var nd = daysIn(ym), res = [];
    for (var d = 1; d <= nd; d++) {
      var ds = dstr(ym, d), ok = false;
      if (opt.kind === 'all') ok = true;
      else if (opt.kind === 'weekdays') ok = (opt.days || []).indexOf(dow(ds)) >= 0;
      else if (opt.kind === 'range') ok = d >= (opt.from || 1) && d <= (opt.to || nd);
      else if (opt.kind === 'list') ok = parseDayList(opt.list, nd).indexOf(d) >= 0;
      if (ok) res.push(ds);
    }
    return res;
  }

  /* ----- Gán ca hàng loạt ----- */
  function applyBulk(draft, keys, dates, code, opt) {
    opt = opt || {}; var n = 0;
    keys.forEach(function (k) {
      var row = draft[k] || (draft[k] = {});
      dates.forEach(function (d) {
        var cur = row[d] || '';
        if (opt.onlyEmpty && cur) return;
        if (cur === (code || '')) return;
        if (code) row[d] = code; else delete row[d];
        n++;
      });
    });
    return n;
  }
  /** Chọn nhân viên theo cấp: level = person|leader|section|dept|filter, values = danh sách giá trị (key hoặc tên nhóm). */
  function selectTargets(emps, level, values, filteredKeys) {
    if (level === 'filter') return filteredKeys.slice();
    var set = {}; values.forEach(function (v) { set[level === 'person' ? v : nameKey(v)] = 1; });
    return emps.filter(function (e) { return level === 'person' ? set[e.key] : set[nameKey(e[level])]; }).map(function (e) { return e.key; });
  }

  /* ----- Ghép dòng Excel với danh sách nhân viên ----- */
  function buildIndex(emps) {
    var byCode = {}, byName = {};
    emps.forEach(function (e) {
      [e.id, e.maChamCong].forEach(function (c) { var k = normCode(c); if (k) (byCode[k] = byCode[k] || []).push(e); });
      var nk = nameKey(e.name); (byName[nk] = byName[nk] || []).push(e);
    });
    return { byCode: byCode, byName: byName };
  }
  function matchRow(idx, row) {
    var codes = [row.id, row.clock, row.maChamCong];
    for (var i = 0; i < codes.length; i++) { var k = normCode(codes[i]); if (k && idx.byCode[k]) { var h = idx.byCode[k], same = h.filter(function (e) { return nameKey(e.name) === nameKey(row.name); }); return same[0] || h[0]; } }
    var n = idx.byName[nameKey(row.name)] || [];
    return n.length === 1 ? n[0] : null;
  }
  /** Đưa các dòng Excel (ký hiệu đã quy đổi) vào bản nháp.
   *  rows: [{name,id,clock,group,position,cells:{day:symbolKey}}]; symToCode: {symbolKey:code|''}.
   *  allowExtra: cho phép thêm người ngoài danh sách (tài khoản bộ phận kiểu cũ). */
  function overlayExcel(draft, emps, rows, ym, symToCode, allowExtra) {
    var idx = buildIndex(emps), applied = 0, extra = 0, skipped = [], cells = 0, dup = 0, seen = {};
    rows.forEach(function (r) {
      var e = matchRow(idx, r);
      if (!e) {
        if (!allowExtra) { skipped.push(r.name); return; }
        var key = String(r.clock || r.id || r.name).trim();
        e = { key: key, id: r.id || '', maChamCong: r.clock || '', name: r.name, position: r.position || '', dept: r.group || '', section: '', leader: '', inMaster: false, extra: true };
        emps.push(e); idx = buildIndex(emps); extra++;
      }
      var row = {};
      Object.keys(r.cells).forEach(function (d) { var code = symToCode[r.cells[d]]; if (code) { row[dstr(ym, +d)] = code; cells++; } });
      if (seen[e.key] && !Object.keys(row).length) { dup++; return; }
      seen[e.key] = 1; draft[e.key] = row; applied++;
    });
    return { applied: applied, extra: extra, skipped: skipped, cells: cells, dup: dup };
  }

  /* ----- Kiểm tra xuyên tháng ----- */
  /** args: {ym, sched:{prev,cur,next} (mỗi tháng {key:{date:code}}), emps, info, minRestH, maxStreak, checkGaps} */
  function computeChecks(a) {
    var ym = a.ym, mp = addMonth(ym, -1), mn = addMonth(ym, 1), info = a.info, minRest = (a.minRestH == null ? 11 : a.minRestH) * 60, maxS = a.maxStreak || 6;
    var names = {}; a.emps.forEach(function (e) { names[e.key] = e; });
    var keys = {}; [a.sched.prev, a.sched.cur, a.sched.next].forEach(function (m) { Object.keys(m || {}).forEach(function (k) { keys[k] = 1; }); });
    var days = [];
    [[mp, a.sched.prev], [ym, a.sched.cur], [mn, a.sched.next]].forEach(function (p) { for (var d = 1; d <= daysIn(p[0]); d++) days.push({ ds: dstr(p[0], d), m: p[0], bucket: p[1] || {} }); });
    var issues = [];
    Object.keys(keys).forEach(function (k) {
      var e = names[k] || { name: k }, who = e.name + (e.maChamCong || e.id ? ' (' + (e.maChamCong || e.id) + ')' : '');
      var seq = days.map(function (x) { var code = ((x.bucket[k]) || {})[x.ds] || ''; return { ds: x.ds, m: x.m, code: code, i: info[code] || null }; });
      // 1) nghỉ giữa ca
      for (var i = 0; i + 1 < seq.length; i++) {
        var A = seq[i], B = seq[i + 1];
        if (!A.i || !B.i || A.i.kind !== 'work' || B.i.kind !== 'work') continue;
        if (A.m !== ym && B.m !== ym) continue;
        var endAbs = A.i.overnight ? 1440 + A.i.end : A.i.end, startAbs = 1440 + B.i.start, rest = startAbs - endAbs;
        if (rest < minRest) issues.push({ key: k, name: who, type: 'rest', date: B.m === ym ? B.ds : A.ds, text: fmtDM(A.ds) + ' ' + A.code + ' (' + A.i.endTxt + ') → ' + fmtDM(B.ds) + ' ' + B.code + ' (' + B.i.startTxt + '): ' + (rest <= 0 ? 'chồng/liền ca' : 'nghỉ chỉ ' + Math.round(rest / 6) / 10 + ' giờ') });
      }
      // 2) làm liên tục quá số ngày
      var s = -1;
      for (var j = 0; j <= seq.length; j++) {
        var w = j < seq.length && seq[j].i && (seq[j].i.kind === 'work' || seq[j].i.kind === 'workNoHours');
        if (w && s < 0) s = j;
        if (!w && s >= 0) {
          var len = j - s, touches = seq.slice(s, j).some(function (x) { return x.m === ym; });
          if (len > maxS && touches) { var cross = seq[s].m !== ym || seq[j - 1].m !== ym; issues.push({ key: k, name: who, type: 'streak', date: seq[s].m === ym ? seq[s].ds : dstr(ym, 1), text: 'Làm liên tục ' + len + ' ngày (' + fmtDM(seq[s].ds) + ' → ' + fmtDM(seq[j - 1].ds) + ')' + (cross ? ' — tính cả tháng liền kề' : '') }); }
          s = -1;
        }
      }
      // 3) ngày chưa xếp ca
      if (a.checkGaps !== false) {
        var cur = seq.filter(function (x) { return x.m === ym; }), has = cur.some(function (x) { return x.code; });
        if (has) { var gaps = cur.filter(function (x) { return !x.code; }).map(function (x) { return +x.ds.slice(8); }); if (gaps.length) issues.push({ key: k, name: who, type: 'gap', date: dstr(ym, gaps[0]), text: 'Chưa xếp ca ' + gaps.length + ' ngày: ' + gaps.slice(0, 8).join(', ') + (gaps.length > 8 ? '…' : '') }); }
      }
    });
    var order = { rest: 0, streak: 1, gap: 2 };
    issues.sort(function (x, y) { return order[x.type] - order[y.type] || (x.name < y.name ? -1 : x.name > y.name ? 1 : 0) || (x.date < y.date ? -1 : 1); });
    return issues;
  }
  return { pad: pad, nameKey: nameKey, normCode: normCode, daysIn: daysIn, addMonth: addMonth, dstr: dstr, dow: dow, fmtDM: fmtDM, catalogInfo: catalogInfo, parseDayList: parseDayList, pickDates: pickDates, applyBulk: applyBulk, selectTargets: selectTargets, buildIndex: buildIndex, matchRow: matchRow, overlayExcel: overlayExcel, computeChecks: computeChecks };
});
