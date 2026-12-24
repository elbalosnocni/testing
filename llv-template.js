/* Tạo mẫu Excel: droplist mã ca, màu theo CA_KIP, sheet XEM_GIO, đếm ngày có/không có ca. */
(function (root) {
  const col = n => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
  const argb = c => /^#[0-9a-f]{6}$/i.test(c) ? 'FF' + c.slice(1).toUpperCase() : 'FFE2E8F0';
  const fill = c => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: c }, bgColor: { argb: c } });
  const isOff = s => String(s.start) === String(s.end);
  root.LLV_TEMPLATE = function (ExcelJS, { label, y, m, employees, shifts }) {
    const wb = new ExcelJS.Workbook(), nd = new Date(y, m, 0).getDate(), dow = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];
    const ws = wb.addWorksheet('LICH', { views: [{ state: 'frozen', xSplit: 3, ySplit: 4 }] });
    const ref = wb.addWorksheet('MA_CA'), view = wb.addWorksheet('XEM_GIO', { views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }] });
    const days = Array.from({ length: nd }, (_, i) => i + 1), list = [], vi = (a, b) => String(a || '').localeCompare(String(b || ''), 'vi');
    const dn = e => e.dept || '(chưa có phòng ban)', sn = e => e.section || '';
    const sorted = employees.slice().sort((a, b) => vi(dn(a), dn(b)) || vi(sn(a), sn(b)) || (a.rank || 999) - (b.rank || 999) || vi(a.name, b.name));
    sorted.forEach((e, i) => {
      const p = sorted[i - 1], newDept = !p || dn(p) !== dn(e);
      if (newDept) list.push({ header: `${dn(e)} (${sorted.filter(x => dn(x) === dn(e)).length} người)`, level: 0 });
      if (sn(e) && (newDept || sn(p) !== sn(e))) list.push({ header: `    ${sn(e)} (${sorted.filter(x => dn(x) === dn(e) && sn(x) === sn(e)).length} người)`, level: 1 });
      list.push(Object.assign({ level: sn(e) ? 2 : 1 }, e));
    });
    list.push(...Array(5).fill({ spare: true }));
    ws.properties.outlineLevelRow = view.properties.outlineLevelRow = 2;
    ws.properties.outlineProperties = { summaryBelow: false, summaryRight: false }
    const first = 'F', last = col(5 + nd), end = 4 + list.length, n = shifts.length + 1;
    ws.addRow([`LỊCH LÀM VIỆC ${label.toUpperCase()} — THÁNG ${m}/${y} (chọn mã ca trong danh sách; xem giờ ở sheet XEM_GIO)`]); ws.addRow([]);
    ws.addRow(['', '', '', '', '', ...days.map(d => dow[new Date(y, m - 1, d).getDay()])]);
    ws.addRow(['Mã NV', 'Mã chấm công', 'Họ tên', 'Chức vụ', 'Tổ trưởng', ...days, 'Có ca', 'Không ca']);
    ref.addRow(['Mã ca', 'Tên ca', 'Bắt đầu', 'Kết thúc']);
    shifts.forEach(s => ref.addRow([s.code, s.name, s.start, s.end]).eachCell(c => c.fill = fill(argb(s.color))));
    view.addRow(['Người xem', ...days.map(d => 'Ng' + d)]);
    const off = shifts.filter(isOff).map(s => `"${String(s.code).replace(/"/g, '""')}"`);
    list.forEach((e, i) => {
      const r = 5 + i, row = ws.getRow(r), rg = `${first}${r}:${last}${r}`;
      if (e.header) {
        row.values = [e.header]; row.font = { bold: true };
        for (let c = 1; c <= 7 + nd; c++) row.getCell(c).fill = fill(e.level ? 'FFE2E8F0' : 'FFCBD5E1');
        view.addRow([e.header]).font = { bold: true };
        if (e.level) row.outlineLevel = view.lastRow.outlineLevel = e.level;
        return;
      }
      row.values = [e.id || '', e.maChamCong || '', e.name || '', e.position || '', e.leader || ''];
      if (!e.spare) row.outlineLevel = e.level;
      days.forEach(d => { row.getCell(5 + d).dataValidation = { type: 'list', allowBlank: true, formulae: [`MA_CA!$A$2:$A$${n}`], showErrorMessage: true, errorTitle: 'Sai mã ca', error: 'Chọn mã trong danh sách.' }; });
      const work = `COUNTA(${rg})` + (off.length ? `-SUMPRODUCT(COUNTIF(${rg},{${off.join(',')}}))` : '');
      row.getCell(6 + nd).value = { formula: `IF(C${r}="","",${work})` };
      row.getCell(7 + nd).value = { formula: `IF(C${r}="","",${nd}-(${work}))` };
      view.addRow([{ formula: `IF(LICH!C${r}="","",LICH!C${r})` }, ...days.map(d => { const a = `LICH!${col(5 + d)}${r}`; return { formula: `IF(${a}="","",IFERROR(${a}&" "&VLOOKUP(${a},MA_CA!$A$2:$D$${n},3,FALSE)&"-"&VLOOKUP(${a},MA_CA!$A$2:$D$${n},4,FALSE),${a}))` }; })]);
      if (!e.spare) view.lastRow.outlineLevel = e.level;
    });
    view.properties.outlineProperties = { summaryBelow: false, summaryRight: false };
    const paint = (sheet, range, test) => sheet.addConditionalFormatting({ ref: range, rules: shifts.map((s, i) => ({ type: 'expression', priority: i + 1, formulae: [test(String(s.code).replace(/"/g, '""'))], style: { fill: fill(argb(s.color)) } })) });
    paint(ws, `${first}5:${last}${end}`, c => `F5="${c}"`);
    paint(view, `B2:${col(1 + nd)}${1 + list.length}`, c => `LICH!F5="${c}"`);
    [10, 13, 28, 22, 22].forEach((w, i) => ws.getColumn(i + 1).width = w);
    days.forEach(d => { ws.getColumn(5 + d).width = 7; view.getColumn(1 + d).width = 17; });
    view.getColumn(1).width = 28; [10, 30, 9, 9].forEach((w, i) => ref.getColumn(i + 1).width = w);
    ws.getRow(4).font = ref.getRow(1).font = view.getRow(1).font = { bold: true };
    return wb;
  };
})(typeof window !== 'undefined' ? window : globalThis);
