/**
 * HE THONG TONG HOP DIEU DONG HO TRO BO PHAN
 * Nguon: cac file Excel trong thu muc Google Drive
 * Tu dong quet moi 5 phut; file moi/cap nhat se duoc nap lai theo file ID.
 *
 * LAN DAU:
 * 1) Tao project Apps Script tai https://script.google.com
 * 2) Dan toan bo ma nay vao Code.gs
 * 3) Trong Services (+) them "Drive API" (Advanced Google service), version v3.
 * 4) Chay setupHeThong() va cap quyen.
 *
 * Luu y: file Excel goc khong bi sua/xoa. File chuyen doi tam se duoc dua vao thung rac.
 */

const CFG = {
  SOURCE_FOLDER_ID: '18r6diU0vUszwddertQpN1KI3dAYt3DC6',
  OUTPUT_SPREADSHEET_NAME: 'TONG HOP DIEU DONG HO TRO BO PHAN',
  SCAN_EVERY_MINUTES: 5,
  DETAIL_SHEET_CANDIDATES: ['Bảng chi tiết', 'Bang chi tiet'],
  HEADER_ROW: 5,
  DATA_START_ROW: 6,
  OUTPUT_SHEETS: {
    detail: 'CHI_TIET_DIEU_DONG',
    monthly: 'TONG_HOP_THANG',
    yearly: 'TONG_HOP_NAM',
    dept: 'THEO_BO_PHAN',
    employee: 'THEO_NHAN_VIEN',
    log: 'FILE_DA_XU_LY'
  }
};

const HEADERS = [
  'Năm','Tháng','Ngày điều động','Mã số NV','Họ tên',
  'Bộ phận hiện tại','Bộ phận hỗ trợ','Ngày công hỗ trợ',
  'Tên file nguồn','File ID nguồn','Cập nhật lúc'
];

function setupHeThong() {
  const props = PropertiesService.getScriptProperties();
  let outputId = props.getProperty('OUTPUT_SPREADSHEET_ID');
  let ss;
  if (outputId) {
    try { ss = SpreadsheetApp.openById(outputId); } catch (e) { outputId = ''; }
  }
  if (!outputId) {
    const folder = DriveApp.getFolderById(CFG.SOURCE_FOLDER_ID);
    ss = SpreadsheetApp.create(CFG.OUTPUT_SPREADSHEET_NAME);
    const f = DriveApp.getFileById(ss.getId());
    folder.addFile(f);
    DriveApp.getRootFolder().removeFile(f);
    props.setProperty('OUTPUT_SPREADSHEET_ID', ss.getId());
  }
  initializeSheets_(ss);
  installScanTrigger_();
  scanFolderNow();
  SpreadsheetApp.flush();
  Logger.log('Hoan tat. Spreadsheet: ' + ss.getUrl());
  return ss.getUrl();
}

function scanFolderNow() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return;
  try {
    const folder = DriveApp.getFolderById(CFG.SOURCE_FOLDER_ID);
    const files = folder.getFiles();
    const ss = SpreadsheetApp.openById(
      PropertiesService.getScriptProperties().getProperty('OUTPUT_SPREADSHEET_ID')
    );
    initializeSheets_(ss);

    const processed = getProcessedMap_(ss);
    const detail = ss.getSheetByName(CFG.OUTPUT_SHEETS.detail);
    let allRows = getExistingDetailRows_(detail);
    const now = new Date();
    const logs = [];

    while (files.hasNext()) {
      const file = files.next();
      const name = file.getName();
      if (!/\.xlsx?$/i.test(name) || name.charAt(0) === '~') continue;
      const id = file.getId();
      const modified = file.getLastUpdated().getTime();
      const old = processed[id];
      if (old && Number(old.modified) === modified && old.status === 'OK') continue;

      // Chi thay dong cu sau khi file moi doc thanh cong; neu loi thi giu du lieu cu.
      try {
        const convertedId = convertExcelToGoogleSheet_(file);
        try {
          const tempSs = SpreadsheetApp.openById(convertedId);
          const sourceSheet = findDetailSheet_(tempSs);
          if (!sourceSheet) throw new Error('Khong tim thay sheet Bang chi tiet');
          const rows = extractDetailRows_(sourceSheet, name, id, now);
          allRows = allRows.filter(r => String(r[9]) !== id).concat(rows);
          logs.push([name,id,new Date(modified),'OK',rows.length,'Da cap nhat']);
          processed[id] = {modified: modified, status:'OK', count:rows.length};
        } finally {
          DriveApp.getFileById(convertedId).setTrashed(true);
        }
      } catch (err) {
        logs.push([name,id,new Date(modified),'LOI',0,String(err.message || err)]);
        processed[id] = {modified: modified, status:'ERROR', count:0};
      }
    }

    allRows.sort((a,b) =>
      (Number(a[0])-Number(b[0])) ||
      (Number(a[1])-Number(b[1])) ||
      (new Date(a[2])-new Date(b[2])) ||
      String(a[4]).localeCompare(String(b[4]),'vi')
    );
    writeTable_(detail, HEADERS, allRows);
    rebuildSummaries_(ss, allRows);

    const logSheet = ss.getSheetByName(CFG.OUTPUT_SHEETS.log);
    const oldLogs = logSheet.getLastRow() > 1
      ? logSheet.getRange(2,1,logSheet.getLastRow()-1,6).getValues() : [];
    const latestById = {};
    oldLogs.forEach(r => { latestById[String(r[1])] = r; });
    logs.forEach(r => { latestById[String(r[1])] = r; });
    const logRows = Object.keys(latestById).map(k => latestById[k])
      .sort((a,b) => String(a[0]).localeCompare(String(b[0]),'vi'));
    writeTable_(logSheet,
      ['Tên file','File ID','Ngày sửa nguồn','Trạng thái','Số dòng nhập','Ghi chú'], logRows);

    PropertiesService.getScriptProperties().setProperty('PROCESSED_FILES', JSON.stringify(processed));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function convertExcelToGoogleSheet_(file) {
  // Yeu cau bat buoc: Advanced Google service "Drive API" v3.
  const blob = file.getBlob();
  const resource = {
    name: 'TMP_IMPORT_' + file.getName(),
    mimeType: 'application/vnd.google-apps.spreadsheet'
  };
  const converted = Drive.Files.create(resource, blob, {fields:'id'});
  if (!converted || !converted.id) throw new Error('Drive API khong tao duoc ban chuyen doi');
  return converted.id;
}

function findDetailSheet_(ss) {
  for (const wanted of CFG.DETAIL_SHEET_CANDIDATES) {
    const found = ss.getSheets().find(s =>
      normalize_(s.getName()).indexOf(normalize_(wanted)) >= 0
    );
    if (found) return found;
  }
  // Du phong: tim sheet co header "HO TEN" va "NGAY DIEU DONG".
  for (const sh of ss.getSheets()) {
    const vals = sh.getRange(1,1,Math.min(10,sh.getLastRow()),Math.min(10,sh.getLastColumn())).getDisplayValues();
    if (vals.some(row => row.some(v => normalize_(v)==='HO TEN') &&
      row.some(v => normalize_(v)==='NGAY DIEU DONG'))) return sh;
  }
  return null;
}

function extractDetailRows_(sh, fileName, fileId, importedAt) {
  const lastRow = sh.getLastRow();
  const lastCol = Math.max(sh.getLastColumn(), 8);
  if (lastRow < CFG.DATA_START_ROW) return [];
  const values = sh.getRange(CFG.HEADER_ROW,1,lastRow-CFG.HEADER_ROW+1,lastCol).getValues();
  const header = values[0].map(v => normalize_(v));
  const idx = {
    name: findHeader_(header,['HO TEN','HO VA TEN']),
    code: findHeader_(header,['MA SO NV','MSNV','MA NHAN VIEN']),
    dept: findHeader_(header,['BO PHAN HIEN TAI','BO PHAN']),
    date: findHeader_(header,['NGAY DIEU DONG','NGAY HO TRO','NGAY']),
    ruoc: findHeader_(header,['RUOC']),
    spice: findHeader_(header,['GIA VI']),
    powder: findHeader_(header,['KHO BOT'])
  };
  if ([idx.name,idx.code,idx.date].some(i => i < 0)) {
    throw new Error('Header khong dung mau: can Ho ten, Ma so NV, Ngay dieu dong');
  }
  const out = [];
  for (let i=1; i<values.length; i++) {
    const r = values[i];
    const name = String(r[idx.name] || '').trim();
    const code = String(r[idx.code] || '').trim();
    const date = parseDate_(r[idx.date]);
    if (!name || !code || !date) continue;
    const dept = idx.dept >= 0 ? String(r[idx.dept] || '').trim() : '';
    const targets = [
      ['RUOC',idx.ruoc],['GIA VI',idx.spice],['KHO BOT',idx.powder]
    ];
    targets.forEach(([target,col]) => {
      if (col < 0) return;
      const days = numeric_(r[col]);
      if (days > 0) out.push([
        date.getFullYear(),date.getMonth()+1,date,code,name,dept,target,days,
        fileName,fileId,importedAt
      ]);
    });
  }
  return out;
}

function rebuildSummaries_(ss, rows) {
  const monthly = {};
  const yearly = {};
  const dept = {};
  const employee = {};
  rows.forEach(r => {
    const [y,m,date,code,name,from,to,days] = r;
    const mk = [y,m,code,name,from,to].join('|');
    monthly[mk] = (monthly[mk] || 0) + Number(days || 0);
    const yk = [y,code,name,from,to].join('|');
    yearly[yk] = (yearly[yk] || 0) + Number(days || 0);
    const dk = [y,m,to].join('|');
    dept[dk] = (dept[dk] || 0) + Number(days || 0);
    const ek = [code,name,y,m,from,to].join('|');
    employee[ek] = (employee[ek] || 0) + Number(days || 0);
  });
  const toRows = (obj, keys) => Object.keys(obj).sort().map(k => k.split('|').concat(obj[k]));
  writeTable_(ss.getSheetByName(CFG.OUTPUT_SHEETS.monthly),
    ['Năm','Tháng','Mã NV','Họ tên','Bộ phận hiện tại','Bộ phận hỗ trợ','Ngày công'],toRows(monthly));
  writeTable_(ss.getSheetByName(CFG.OUTPUT_SHEETS.yearly),
    ['Năm','Mã NV','Họ tên','Bộ phận hiện tại','Bộ phận hỗ trợ','Ngày công'],toRows(yearly));
  writeTable_(ss.getSheetByName(CFG.OUTPUT_SHEETS.dept),
    ['Năm','Tháng','Bộ phận hỗ trợ','Ngày công'],toRows(dept));
  writeTable_(ss.getSheetByName(CFG.OUTPUT_SHEETS.employee),
    ['Mã NV','Họ tên','Năm','Tháng','Bộ phận hiện tại','Bộ phận hỗ trợ','Ngày công'],toRows(employee));
}

function initializeSheets_(ss) {
  const names = Object.values(CFG.OUTPUT_SHEETS);
  names.forEach(n => { if (!ss.getSheetByName(n)) ss.insertSheet(n); });
  const first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' && first.getLastRow() === 0) ss.deleteSheet(first);
  const headers = {
    [CFG.OUTPUT_SHEETS.detail]: HEADERS,
    [CFG.OUTPUT_SHEETS.monthly]: ['Năm','Tháng','Mã NV','Họ tên','Bộ phận hiện tại','Bộ phận hỗ trợ','Ngày công'],
    [CFG.OUTPUT_SHEETS.yearly]: ['Năm','Mã NV','Họ tên','Bộ phận hiện tại','Bộ phận hỗ trợ','Ngày công'],
    [CFG.OUTPUT_SHEETS.dept]: ['Năm','Tháng','Bộ phận hỗ trợ','Ngày công'],
    [CFG.OUTPUT_SHEETS.employee]: ['Mã NV','Họ tên','Năm','Tháng','Bộ phận hiện tại','Bộ phận hỗ trợ','Ngày công'],
    [CFG.OUTPUT_SHEETS.log]: ['Tên file','File ID','Ngày sửa nguồn','Trạng thái','Số dòng nhập','Ghi chú']
  };
  Object.keys(headers).forEach(n => {
    const sh = ss.getSheetByName(n);
    if (sh.getLastRow() === 0) sh.getRange(1,1,1,headers[n].length).setValues([headers[n]]);
    sh.setFrozenRows(1);
  });
}

function writeTable_(sh, headers, rows) {
  sh.clearContents();
  const data = [headers].concat(rows);
  if (data.length) sh.getRange(1,1,data.length,headers.length).setValues(data);
  sh.setFrozenRows(1);
  sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#d9ead3');
  if (sh.getLastRow() > 1) sh.getRange(2,1,sh.getLastRow()-1,headers.length).setVerticalAlignment('middle');
  sh.autoResizeColumns(1,headers.length);
}

function getExistingDetailRows_(sh) {
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,HEADERS.length).getValues();
}

function getProcessedMap_(ss) {
  try {
    return JSON.parse(PropertiesService.getScriptProperties().getProperty('PROCESSED_FILES') || '{}');
  } catch(e) { return {}; }
}

function installScanTrigger_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction()==='scanFolderNow')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('scanFolderNow').timeBased().everyMinutes(CFG.SCAN_EVERY_MINUTES).create();
}

function findHeader_(headers, candidates) {
  for (const c of candidates) {
    const i = headers.indexOf(normalize_(c));
    if (i >= 0) return i;
  }
  return -1;
}

function normalize_(v) {
  return String(v || '').normalize('NFD').replace(/[\u0300-\u036f]/g,'')
    .replace(/đ/g,'d').replace(/Đ/g,'D').toUpperCase().replace(/\s+/g,' ').trim();
}

function parseDate_(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number' && v > 20000) return new Date(Date.UTC(1899,11,30) + v*86400000);
  const s = String(v || '').trim();
  if (!s) return null;
  let m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (m) return new Date(Number(m[3]),Number(m[2])-1,Number(m[1]));
  const d = new Date(s);
  return isNaN(d) ? null : d;
}

function numeric_(v) {
  if (typeof v === 'number') return v;
  const s = String(v || '').trim().replace(',','.');
  const n = Number(s);
  return isNaN(n) ? 0 : n;
}

function onOpen() {
  const id = PropertiesService.getScriptProperties().getProperty('OUTPUT_SPREADSHEET_ID');
  if (!id) return;
  try {
    SpreadsheetApp.openById(id).addMenu('ĐIỀU ĐỘNG', [
      {name:'Đồng bộ ngay',functionName:'scanFolderNow'},
      {name:'Mở thư mục nguồn',functionName:'showSourceFolder'}
    ]);
  } catch(e) {}
}

function showSourceFolder() {
  const url = 'https://drive.google.com/drive/folders/' + CFG.SOURCE_FOLDER_ID;
  Logger.log(url);
}
