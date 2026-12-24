/* llv-ui.js — bảng lịch nhiều tháng, gán hàng loạt, kiểm tra xuyên tháng, nhập từ Excel + tiện ích Admin.
 * Dùng các biến toàn cục của admin.html: $, post, msg, dept, password, adminPassword, API. */
(function(){
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const S={buf:null,sheets:[],parsed:{},catalog:[],saved:{},emps:[],symbols:{},legend:{},ym:null,submitted:false,mode:'dept'};
const ok=(t)=>msg(t,false),bad=(t)=>{if(window.LLVP)LLVP.hide();msg(t,true)};
const skey=k=>LLV.strip(k);
function ym(){const m=$('month').value;if(!/^\d{4}-\d{2}$/.test(m))throw Error('Chọn tháng.');return {y:+m.slice(0,4),m:+m.slice(5,7),s:m};}

async function loadCatalogAndMapping(){
  const j=await post(Object.assign({action:'mapping_get'},AUTH()));
  if(j.status!=='success')throw Error(j.message);
  S.catalog=j.shifts;S.saved=j.mappings||{};
}
function pad(n){return String(n).padStart(2,'0')}

/* ---- 1. Chọn file → liệt kê sheet ---- */
async function onFile(reuse){
  const f=$('file').files[0];if(!f&&!(reuse===true&&S.buf))return;
  try{
    const t=ym();
    if(reuse!==true)S.buf=await f.arrayBuffer();
    const wb=XLSX.read(S.buf,{type:'array',bookSheets:true});
    const hidden=(wb.Workbook&&wb.Workbook.Sheets)||[];
    S.sheets=wb.SheetNames.map((n,i)=>({name:n,hidden:!!(hidden[i]&&hidden[i].Hidden),score:LLV.sheetScore(n,t.y,t.m)}));
    const vis=S.sheets.filter(x=>!x.hidden);
    let pick=vis.filter(x=>x.score>0);
    if(pick.length){const top=Math.max(...pick.map(x=>x.score));pick=pick.filter(x=>x.score===top);}
    else pick=vis.slice(0,12); // không có sheet theo tháng → thử các sheet đang hiện
    S.sheets.forEach(x=>x.use=pick.includes(x));
    $('sheetBox').innerHTML='<div class="text-sm font-semibold mb-1">Sheet dùng để đọc lịch (tích chọn lại nếu cần):</div><div class="flex flex-wrap gap-x-4 gap-y-1">'+S.sheets.map((x,i)=>`<label class="text-sm ${x.hidden?'text-slate-400':''}"><input type="checkbox" data-i="${i}" ${x.use?'checked':''}> ${esc(x.name.trim())}${x.hidden?' (ẩn)':''}${x.score?' ✓tháng':''}</label>`).join('')+'</div><button id="reparse" class="mt-2 border rounded-lg px-3 py-1 text-sm">Phân tích lại</button>';
    $('sheetBox').querySelectorAll('input').forEach(c=>c.onchange=()=>{S.sheets[+c.dataset.i].use=c.checked});
    $('reparse').onclick=()=>parseSelected().catch(e=>bad(e.message));
    await parseSelected();
  }catch(e){bad('Không đọc được file: '+e.message)}
}

/* ---- 2. Phân tích sheet đã chọn ---- */
async function parseSelected(){
  const t=ym(),names=S.sheets.filter(x=>x.use).map(x=>x.name);
  if(!names.length)throw Error('Chưa chọn sheet nào.');
  ok('Đang đọc '+names.length+' sheet…');await new Promise(r=>setTimeout(r,30));
  const wb=XLSX.read(S.buf,{type:'array',sheets:names});
  S.parsed={};const notes=[];
  let done=0;for(const n of names){LLVP.show('Đang đọc sheet '+n.trim(),done++/names.length*100);await new Promise(r=>setTimeout(r,20));
    const ws=wb.Sheets[n];if(!ws)continue;
    const rows=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:null,blankrows:true});
    const r=LLV.parseSheet(rows,t.y,t.m,S.parsed[n]&&S.parsed[n].override);
    if(r){r.rows=rows;S.parsed[n]=r;}else notes.push(n.trim());
  }
  LLVP.hide();
  if(!Object.keys(S.parsed).length)throw Error('Không nhận dạng được bảng lịch trong các sheet đã chọn (cần dòng tiêu đề có các ngày 1…31 và cột Họ tên).');
  renderColumns(notes);
  await loadCatalogAndMapping();
  collect();renderMapping();
}
function colOptions(r,sel,allowNone){
  const o=allowNone?['<option value="-1">(không có)</option>']:[];
  for(let c=0;c<r.grid.firstCol;c++){const lab=(r.labels[c]||'').split(' / ').pop();o.push(`<option value="${c}" ${c===sel?'selected':''}>${LLV_col(c)}: ${esc(lab.slice(0,22)||'(không tên)')}</option>`)}
  return o.join('');
}
function LLV_col(c){let s='',n=c+1;while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s}
function renderColumns(notes){
  const rows=Object.entries(S.parsed).map(([n,r])=>`<tr class="border-b" data-sheet="${esc(n)}"><td class="p-1 font-medium">${esc(n.trim())}</td><td class="p-1">${r.employees.length} NV</td>
  <td class="p-1"><select class="cs border rounded p-1" data-k="name">${colOptions(r,r.cols.name,false)}</select></td>
  <td class="p-1"><select class="cs border rounded p-1" data-k="id">${colOptions(r,r.cols.id,true)}</select></td>
  <td class="p-1"><select class="cs border rounded p-1" data-k="clock">${colOptions(r,r.cols.clock,true)}</select></td>
  <td class="p-1"><select class="cs border rounded p-1" data-k="pos">${colOptions(r,r.cols.pos,true)}</select></td>
  <td class="p-1"><select class="cs border rounded p-1" data-k="group">${colOptions(r,r.cols.group,true)}</select></td></tr>`).join('');
  $('colBox').innerHTML=`<div class="text-sm font-semibold mb-1">Cột thông tin (tự nhận dạng — sửa nếu sai):</div><div class="overflow-auto"><table class="text-sm"><thead><tr class="text-left border-b"><th class="p-1">Sheet</th><th class="p-1">Đọc được</th><th class="p-1">Họ tên</th><th class="p-1">Mã NV</th><th class="p-1">Mã chấm công</th><th class="p-1">Chức vụ</th><th class="p-1">Tổ/Nhóm</th></tr></thead><tbody>${rows}</tbody></table></div>`+(notes.length?`<div class="text-xs text-amber-700 mt-1">Không nhận dạng được bảng lịch: ${esc(notes.join(', '))}</div>`:'');
  $('colBox').querySelectorAll('select').forEach(sel=>sel.onchange=()=>{
    const n=sel.closest('tr').dataset.sheet,r=S.parsed[n],ov=Object.assign({},r.cols);
    sel.closest('tr').querySelectorAll('select').forEach(s=>ov[s.dataset.k]=+s.value);
    const t=ym(),np=LLV.parseSheet(r.rows,t.y,t.m,ov);if(np){np.rows=r.rows;np.override=ov;S.parsed[n]=np;sel.closest('tr').children[1].textContent=np.employees.length+' NV';collect();renderMapping();}
  });
}

/* ---- 3. Gộp nhân viên + ký hiệu ---- */
function collect(){
  const t=ym(),emps=[];S.symbols={};S.legend={};
  Object.entries(S.parsed).forEach(([n,r])=>{
    r.employees.forEach(e=>emps.push({row:e.row,sheet:n,name:e.name,id:e.id,clock:e.clock,maChamCong:e.clock,group:e.group,cells:e.cells,dept:e.group,position:e.position,
      shifts:Object.fromEntries(Object.entries(e.cells).map(([d,k])=>[`${t.s}-${pad(d)}`,k]))}));
    Object.entries(r.symbols).forEach(([k,v])=>{(S.symbols[k]=S.symbols[k]||{raw:v.raw,count:0}).count+=v.count});
    Object.assign(S.legend,r.legend);
  });
  S.xrows=emps;S.sug=LLV.suggestMapping(S.symbols,S.legend,S.catalog);
  const warn=[];
  if(LLV.looksLegacyFont(emps.map(e=>e.name)))warn.push('Tên nhân viên có vẻ dùng font VNI/TCVN cũ (ký tự lạ). Nên chuyển sang Unicode trước khi gửi.');
  const nodays=emps.filter(e=>!Object.keys(e.shifts).length).length;if(nodays)warn.push(nodays+' dòng không có ca nào.');
  $('preview').innerHTML=`Đã đọc <b>${emps.length}</b> nhân viên, <b>${Object.keys(S.symbols).length}</b> ký hiệu ca khác nhau cho tháng ${t.s}. Bộ phận đăng nhập: <b>${esc(LABEL())}</b>.`+warn.map(w=>`<div class="text-amber-700">⚠ ${esc(w)}</div>`).join('');
}

/* ---- 4. Bảng quy đổi ký hiệu → mã ca chung ---- */
function codeOptions(selected,sug){
  let o='<option value="">— chọn mã ca —</option>';
  if(sug&&sug.code==='__NEW__'){const h=sug.newShift.split('-'),c=hourCode(sug.newShift);o+=`<option value="__NEW__" ${selected==='__NEW__'?'selected':''}>➕ Tạo ca chung mới ${h[0]}–${h[1]} (mã ${c})</option>`}
  o+=S.catalog.map(s=>{const h=s.start&&!(s.start==='00:00'&&s.end==='00:00')?` ${s.start}–${s.end}`:'';return `<option value="${esc(s.code)}" ${selected===s.code?'selected':''}>${esc(s.code)} · ${esc(s.name)}${h}</option>`}).join('');
  return o+`<option value="__IGNORE__" ${selected==='__IGNORE__'?'selected':''}>⊘ Bỏ qua (để trống ô này)</option>`;
}
function hourCode(h){const m=h.match(/^(\d{2}):(\d{2})-(\d{2}):(\d{2})$/);if(!m)return h;const f=(x,y)=>(+x)+'h'+(y==='00'?'':y);return f(m[1],m[2])+'-'+f(m[3],m[4])}
function renderMapping(){
  const keys=Object.keys(S.symbols).sort((a,b)=>S.symbols[b].count-S.symbols[a].count);
  const rows=keys.map(k=>{
    const sv=S.saved[skey(k)],sug=S.sug[k],lg=S.legend[k];
    let sel='',tag='',cls='';
    if(sv){sel=sv.code;tag='<span class="text-emerald-700">đã lưu</span>'}
    else if(sug){sel=sug.code;tag=`<span class="${sug.conf==='low'?'text-amber-700':'text-blue-700'}">gợi ý: ${esc(sug.why)}</span>`;cls=sug.conf==='low'?'bg-amber-50':'bg-blue-50'}
    else{tag='<span class="text-red-700">chưa rõ — hãy chọn</span>';cls='bg-red-50'}
    const hint=lg?`<div class="text-xs text-slate-500">chú thích trong file: ${esc((lg.hours?lg.hours.replace('-','–')+' · ':'')+lg.text.slice(0,40))}</div>`:'';
    return `<tr class="border-b ${cls}" data-key="${esc(k)}"><td class="p-2 font-mono font-bold">${esc(S.symbols[k].raw)}</td><td class="p-2 text-right">${S.symbols[k].count}</td><td class="p-2"><select class="ms border rounded p-1 max-w-xs">${codeOptions(sel,sug)}</select>${hint}</td><td class="p-2 text-xs">${tag}</td></tr>`;
  }).join('');
  $('mapBox').innerHTML=`<div class="text-sm font-semibold mb-1">Quy đổi ký hiệu của bộ phận → mã ca chung</div><p class="text-xs text-slate-600 mb-2">Lần đầu hãy kiểm tra từng dòng. Quy đổi được lưu cho bộ phận ${esc(LABEL())}; các tháng sau tự áp dụng, chỉ hỏi lại ký hiệu mới.</p><div class="overflow-auto" style="max-height:340px"><table class="w-full text-sm"><thead class="sticky top-0 bg-white"><tr class="text-left border-b"><th class="p-2">Ký hiệu trong file</th><th class="p-2 text-right">Số ô</th><th class="p-2">Mã ca chung</th><th class="p-2">Nguồn</th></tr></thead><tbody>${rows}</tbody></table></div>`;
}
function readMapping(){
  const items=[],missing=[];
  $('mapBox').querySelectorAll('tbody tr').forEach(tr=>{
    const k=tr.dataset.key,code=tr.querySelector('select').value;
    if(!code){missing.push(S.symbols[k].raw);return}
    const sv=S.saved[skey(k)],sug=S.sug[k];
    if(sv&&sv.code===code)return; // không đổi
    items.push({key:k,raw:S.symbols[k].raw,code,newShift:code==='__NEW__'?sug.newShift:undefined});
  });
  return {items,missing};
}

/* ---- So sánh ---- */
function renderDiff(j){
  const d=j.diff,s=d.stats,nm=x=>x||'—';
  const rows=d.sample.map(c=>`<tr class="border-b"><td class="p-1">${esc(c.name)}</td><td class="p-1 text-slate-500">${esc(c.code)}</td><td class="p-1">${esc(c.date.slice(8)+'/'+c.date.slice(5,7))}</td><td class="p-1">${esc(nm(c.oldV))} → <b>${esc(c.newV||'bỏ ca')}</b></td></tr>`).join('');
  $('diffBox').innerHTML=`<div class="border rounded-lg p-3 bg-slate-50 space-y-2"><div class="font-semibold">So sánh với lịch đang công bố</div>
  <div class="text-sm">${s.newEmployees?`<b>${s.newEmployees}</b> NV có lịch mới · `:''}<b>${s.changed}</b> ô đổi ca · <b>${s.added}</b> ô thêm · <b>${s.removedCells}</b> ô bỏ · ${s.same} ô giữ nguyên${s.removedEmployees?` · <span class="text-red-700"><b>${s.removedEmployees}</b> NV sẽ bị gỡ khỏi lịch tháng (chế độ thay toàn bộ)</span>`:''}</div>
  ${(j.warnings||[]).map(w=>`<div class="text-xs text-amber-700">⚠ ${esc(w)}</div>`).join('')}
  ${rows?`<div class="overflow-auto" style="max-height:240px"><table class="text-sm w-full"><thead><tr class="text-left border-b"><th class="p-1">Nhân viên</th><th class="p-1">Mã</th><th class="p-1">Ngày</th><th class="p-1">Thay đổi</th></tr></thead><tbody>${rows}</tbody></table></div>${d.moreChanges?`<div class="text-xs text-slate-500">…và ${d.moreChanges} thay đổi khác.</div>`:''}`:'<div class="text-sm text-slate-500">Không có thay đổi ca nào so với lịch đang công bố.</div>'}
  <div class="text-xs text-slate-500">Khớp danh sách nhân viên: ${j.matched}/${j.matched+j.unmatched}. Chỉ người đã bật thông báo và có thay đổi từ hôm nay trở đi mới được báo.</div></div>`;
}
/* ---- Mẫu Excel chung ---- */
async function downloadTemplate(){
  try{
    const t=ym(),j=await post(Object.assign({action:'dept_employees',month:t.s},AUTH()));
    if(j.status!=='success')throw Error(j.message);
    const nd=LLV.daysIn(t.y,t.m),dow=['CN','T2','T3','T4','T5','T6','T7'];
    const head=['Mã NV','Mã chấm công','Họ tên','Chức vụ','Nhóm',...Array.from({length:nd},(_,i)=>i+1)];
    const wk=['','','','','',...Array.from({length:nd},(_,i)=>dow[new Date(t.y,t.m-1,i+1).getDay()])];
    const data=[[`LỊCH LÀM VIỆC ${LABEL().toUpperCase()} — THÁNG ${pad(t.m)}/${t.y} (điền MÃ CA CHUNG ở sheet MA_CA, để trống nếu không làm)`],[],wk,head];
    (j.employees.length?j.employees:[{}]).forEach(e=>data.push([e.id||'',e.maChamCong||'',e.name||'',e.position||'',e.group||'']));
    const ws=XLSX.utils.aoa_to_sheet(data);ws['!cols']=[{wch:10},{wch:13},{wch:28},{wch:16},{wch:12},...Array(nd).fill({wch:5})];ws['!freeze']={xSplit:3,ySplit:4};
    const ref=XLSX.utils.aoa_to_sheet([['Mã ca','Tên ca','Bắt đầu','Kết thúc'],...j.shifts.map(s=>[s.code,s.name,s.start,s.end])]);ref['!cols']=[{wch:10},{wch:26},{wch:9},{wch:9}];
    const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'LICH');XLSX.utils.book_append_sheet(wb,ref,'MA_CA');
    XLSX.writeFile(wb,`Mau_lich_${LABEL().replace(/\s+/g,'_')}_${t.s}.xlsx`);ok('Đã tạo mẫu với '+j.employees.length+' nhân viên của bộ phận.');
  }catch(e){bad(e.message)}
}

/* ---- Admin: nhập danh sách nhân viên & thử thông báo ---- */
async function importEmployees(){
  try{
    const f=$('empFile').files[0];if(!f)throw Error('Chọn file danh sách nhân viên (xlsx/csv).');
    const wb=XLSX.read(await f.arrayBuffer(),{type:'array'}),ws=wb.Sheets[wb.SheetNames[0]];
    const rows=XLSX.utils.sheet_to_json(ws,{header:1,raw:false,defval:''}),H=LLV.strip;
    const hi=rows.findIndex(r=>r.some(x=>/ho ?ten|full ?name/.test(H(x))));
    const head=rows[hi<0?0:hi].map(x=>H(x).replace(/[^a-z0-9]/g,''));
    const col=(...n)=>head.findIndex(h=>n.includes(h));
    const ix={Hoten:col('hoten','hovaten','fullname','name'),MaNV:col('manv','msnv','manhanvien','employeeid'),Machacong:col('machacong','machamcong','mavantay','mvt'),SoCancuoc:col('socancuoc','cccd','socmnd','cancuoc'),Phongban:col('phongban','dept','department'),Bophan:col('bophan','section'),Chucvu:col('chucvu','position'),Totruong:col('totruong','leader')};
    if(ix.Hoten<0)throw Error('Không thấy cột Hoten/Họ tên.');
    const out=rows.slice((hi<0?0:hi)+1).map(r=>Object.fromEntries(Object.entries(ix).map(([k,i])=>[k,i>=0?r[i]:''])));
    const j=await post({action:'admin_import_employees',adminPassword,rows:out});if(j.status!=='success')throw Error(j.message);ok(j.message);
  }catch(e){bad(e.message)}
}
async function pushTest(){try{const j=await post({action:'admin_push_test',adminPassword,key:$('pushKey').value});j.status==='success'?ok(j.message):bad(j.message)}catch(e){bad(e.message)}}

function setMode(m){S.mode=m;$('modeNote').textContent=m==='dept'?'Tải đúng file Excel bộ phận đang dùng (mọi bố cục). Hệ thống tự tìm bảng, cột và ký hiệu ca.':'Dùng mẫu Excel chung: điền mã ca chung (xem sheet MA_CA). Hệ thống đọc trực tiếp, không cần quy đổi.';$('tplBtn').style.display=m==='common'?'inline-block':'none';$('modeDept').className='px-3 py-1 rounded-lg border '+(m==='dept'?'bg-slate-800 text-white':'');$('modeCommon').className='px-3 py-1 rounded-lg border '+(m==='common'?'bg-slate-800 text-white':'')}
/* ===== V3.1: bảng lịch nhiều tháng · gán hàng loạt · kiểm tra xuyên tháng ===== */
const AUTH=()=>window.LLV_AUTH||{};
const LABEL=()=>(S.ctx&&S.ctx.account.label)||window.LLV_LABEL||'';
const sig=o=>Object.keys(o||{}).sort().map(k=>k+'='+o[k]).join('|');
const WD=['CN','T2','T3','T4','T5','T6','T7'];
Object.assign(S,{ctx:null,month:null,emps:[],draft:{},base:{prev:{},cur:{},next:{}},info:{},filter:{q:'',g:''},showNb:true,xrows:[]});

function dirtyKeys(){return S.emps.map(e=>e.key).filter(k=>sig(S.draft[k])!==sig(S.base.cur[k]));}
async function loadCtx(mo){
  const j=await post(Object.assign({action:'sched_context',month:mo},AUTH()));
  if(j.status!=='success')throw Error(j.message);
  S.ctx=j;S.month=mo;S.catalog=j.shifts;S.info=LLVS.catalogInfo(j.shifts);S.emps=j.employees.slice();
  S.base={prev:j.schedule[j.months.prev]||{},cur:j.schedule[mo]||{},next:j.schedule[j.months.next]||{}};
  S.draft=JSON.parse(JSON.stringify(S.base.cur));S.emps.forEach(e=>{if(!S.draft[e.key])S.draft[e.key]={}});
  S.submitted=false;$('publish').disabled=true;$('diffBox').innerHTML='';
  $('acctInfo').innerHTML=`Tài khoản: <b>${esc(j.account.label)}</b> · phạm vi <b>${S.emps.length}</b> nhân viên`+(j.masterCount?'':' · <span class="text-amber-700">chưa có danh sách nhân viên (tab NHAN VIEN)</span>');
  renderFilters();renderBulk();renderGrid();runChecks();
}
async function goMonth(mo){
  if(!/^\d{4}-\d{2}$/.test(mo))return;
  if(S.ctx&&dirtyKeys().length&&!confirm('Bảng lịch đang có '+dirtyKeys().length+' người chỉnh sửa chưa công bố. Chuyển tháng sẽ bỏ các chỉnh sửa này. Tiếp tục?')){$('month').value=S.month;return}
  try{$('month').value=mo;ok('Đang tải lịch…');await loadCtx(mo);ok('Đã tải tháng '+mo+'.');if(S.buf)await onFile(true)}catch(e){bad(e.message)}
}
function shiftMo(d){return LLVS.addMonth($('month').value,d)}

/* ---- Lọc ---- */
function renderFilters(){
  const vals=f=>[...new Set(S.emps.map(e=>e[f]).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'vi'));
  const grp=(lv,lab)=>{const v=vals(lv);return v.length?`<optgroup label="${lab}">${v.map(x=>`<option value="${lv}::${esc(x)}">${esc(x)}</option>`).join('')}</optgroup>`:''};
  $('gFilter').innerHTML='<option value="">Tất cả nhân viên</option>'+grp('dept','Phòng ban')+grp('section','Bộ phận')+grp('leader','Tổ trưởng');
  $('gFilter').value=S.filter.g;
}
function visible(){
  const q=LLVS.nameKey(S.filter.q),g=S.filter.g;
  return S.emps.map((e,i)=>({e,i})).filter(({e})=>{
    if(g){const p=g.indexOf('::'),lv=g.slice(0,p),val=g.slice(p+2);if(LLVS.nameKey(e[lv])!==LLVS.nameKey(val))return false}
    if(q&&!LLVS.nameKey(e.name+' '+e.id+' '+e.maChamCong).includes(q))return false;return true});
}

/* ---- Bảng lịch ---- */
function cellHtml(code,cls,attrs){
  const f=S.info[code],st=f&&f.color?` style="background:${esc(f.color)}"`:'';
  const tip=f?` title="${esc(f.name)}${f.startTxt&&f.kind==='work'?' '+esc(f.startTxt)+'–'+esc(f.endTxt):''}"`:'';
  return `<td class="${cls}${code&&!f?' bad':''}"${attrs||''}${st}${tip}>${esc(code||'')}</td>`;
}
function renderGrid(){
  if(!S.ctx){$('gridBox').innerHTML='';return}
  const ym=S.month,nd=LLVS.daysIn(ym),NB=S.showNb?7:0,pm=LLVS.addMonth(ym,-1),nm=LLVS.addMonth(ym,1),pd=LLVS.daysIn(pm);
  const hd=(m,d,ro)=>{const ds=LLVS.dstr(m,d),w=LLVS.dow(ds);return `<th class="${ro?'ro':''} ${w===0||w===6?'we':''}">${d}<br><span>${WD[w]}</span></th>`};
  let h1='<tr><th class="n" rowspan="2">Nhân viên</th>';
  if(NB)h1+=`<th colspan="${NB}" class="ro">${pm.slice(5)}/${pm.slice(0,4)} ◀</th>`;
  h1+=`<th colspan="${nd}" class="cur">THÁNG ${ym.slice(5)}/${ym.slice(0,4)}</th>`;
  if(NB)h1+=`<th colspan="${NB}" class="ro">▶ ${nm.slice(5)}/${nm.slice(0,4)}</th>`;
  h1+='</tr><tr>';
  if(NB)for(let d=pd-NB+1;d<=pd;d++)h1+=hd(pm,d,true);
  for(let d=1;d<=nd;d++)h1+=hd(ym,d,false);
  if(NB)for(let d=1;d<=NB;d++)h1+=hd(nm,d,true);
  h1+='</tr>';
  const rows=visible();let body='';
  rows.forEach(({e,i})=>{
    const dr=S.draft[e.key]||{},bs=S.base.cur[e.key]||{},bp=S.base.prev[e.key]||{},bn=S.base.next[e.key]||{};
    body+=`<tr><td class="n" title="${esc([e.section,e.leader].filter(Boolean).join(' · '))}"><b>${esc(e.name)}</b> <span class="text-slate-400">${esc(e.maChamCong||e.id)}</span>${e.extra?' <span class="text-amber-600">(ngoài DS)</span>':''}</td>`;
    if(NB)for(let d=pd-NB+1;d<=pd;d++)body+=cellHtml(bp[LLVS.dstr(pm,d)],'ro');
    for(let d=1;d<=nd;d++){const ds=LLVS.dstr(ym,d),c=dr[ds]||'',w=LLVS.dow(ds);body+=cellHtml(c,'c'+(c!==(bs[ds]||'')?' chg':'')+(w===0||w===6?' we':''),` data-i="${i}" data-d="${d}"`)}
    if(NB)for(let d=1;d<=NB;d++)body+=cellHtml(bn[LLVS.dstr(nm,d)],'ro');
    body+='</tr>';
  });
  $('gridBox').innerHTML=`<table class="lg"><thead>${h1}</thead><tbody>${body}</tbody></table>`;
  $('gridInfo').textContent=`Hiển thị ${rows.length}/${S.emps.length} nhân viên · ${dirtyKeys().length} người đã chỉnh sửa (ô viền cam = khác lịch đã công bố)`;
  const used=new Set();Object.values(S.draft).forEach(r=>Object.values(r).forEach(c=>used.add(c)));
  $('legendBox').innerHTML=S.catalog.filter(s=>used.has(s.code)).map(s=>`<span class="inline-flex items-center gap-1 mr-3"><span style="background:${esc(s.color||'#e2e8f0')};padding:0 6px;border:1px solid #cbd5e1">${esc(s.code)}</span>${esc(s.name)}${S.info[s.code].kind==='work'?' '+esc(s.start)+'–'+esc(s.end):''}</span>`).join('');
}
function closeEditor(){const s=$('cellEd');if(s)s.remove()}
function openEditor(td){
  closeEditor();const e=S.emps[+td.dataset.i],ds=LLVS.dstr(S.month,+td.dataset.d),cur=(S.draft[e.key]||{})[ds]||'';
  const sel=document.createElement('select');sel.id='cellEd';sel.size=Math.min(12,S.catalog.length+1);
  sel.innerHTML='<option value="">(trống — không có ca)</option>'+S.catalog.map(s=>`<option value="${esc(s.code)}">${esc(s.code)} · ${esc(s.name)}${S.info[s.code].kind==='work'?' '+esc(s.start)+'–'+esc(s.end):''}</option>`).join('');
  sel.value=cur;const r=td.getBoundingClientRect();
  sel.style.cssText=`position:fixed;left:${Math.max(4,Math.min(r.left,innerWidth-230))}px;top:${Math.max(4,Math.min(r.bottom,innerHeight-sel.size*20-20))}px;z-index:60;min-width:210px;border:2px solid #334155;border-radius:8px;background:#fff;font-size:13px`;
  sel.onchange=()=>{LLVS.applyBulk(S.draft,[e.key],[ds],sel.value,{});closeEditor();renderGrid();scheduleChecks()};
  sel.onkeydown=ev=>{if(ev.key==='Escape')closeEditor()};sel.onblur=()=>setTimeout(closeEditor,150);
  document.body.appendChild(sel);sel.focus();
}

/* ---- Gán hàng loạt ---- */
const LV_LABEL={person:'Cá nhân (chọn tên)',leader:'Tổ trưởng',section:'Bộ phận',dept:'Phòng ban',filter:'Các dòng đang hiển thị (theo bộ lọc)'};
function renderBulk(){
  const lv=(S.ctx&&S.ctx.account.levels)||{person:true};
  const opts=['person','leader','section','dept'].filter(x=>lv[x]).concat(['filter']);
  const cur=$('bkLevel').value;
  $('bkLevel').innerHTML=opts.map(x=>`<option value="${x}">${LV_LABEL[x]}</option>`).join('');if(opts.includes(cur))$('bkLevel').value=cur;
  $('bkCode').innerHTML='<option value="">(xóa ca)</option>'+S.catalog.map(s=>`<option value="${esc(s.code)}">${esc(s.code)} · ${esc(s.name)}${S.info[s.code]&&S.info[s.code].kind==='work'?' '+esc(s.start)+'–'+esc(s.end):''}</option>`).join('');
  fillBulkValues();showBulkDates();
}
function fillBulkValues(){
  const lv=$('bkLevel').value;$('bkValsWrap').style.display=lv==='filter'?'none':'block';
  let items=[];
  if(lv==='person')items=S.emps.map(e=>({v:e.key,t:`${e.name} (${e.maChamCong||e.id})`}));
  else if(lv!=='filter'){const c={};S.emps.forEach(e=>{if(e[lv])c[e[lv]]=(c[e[lv]]||0)+1});items=Object.keys(c).sort((a,b)=>a.localeCompare(b,'vi')).map(k=>({v:k,t:`${k} — ${c[k]} NV`}))}
  $('bkVals').innerHTML=items.map(x=>`<option value="${esc(x.v)}">${esc(x.t)}</option>`).join('');
}
function showBulkDates(){const k=$('bkDates').value;$('bkWeek').style.display=k==='weekdays'?'flex':'none';$('bkRange').style.display=k==='range'?'flex':'none';$('bkList').style.display=k==='list'?'block':'none'}
function applyBulkUi(){
  try{
    if(!S.ctx)throw Error('Chưa tải bảng lịch.');
    const lv=$('bkLevel').value,vals=[...$('bkVals').selectedOptions].map(o=>o.value);
    if(lv!=='filter'&&!vals.length)throw Error('Chọn ít nhất một '+LV_LABEL[lv].toLowerCase()+'.');
    const keys=LLVS.selectTargets(S.emps,lv,vals,visible().map(x=>x.e.key));
    if(!keys.length)throw Error('Không có nhân viên nào phù hợp.');
    const kind=$('bkDates').value,opt={kind,days:[...$('bkWeek').querySelectorAll('input:checked')].map(i=>+i.value),from:+$('bkFrom').value||1,to:+$('bkTo').value||31,list:$('bkListTxt').value};
    const dates=LLVS.pickDates(S.month,opt);if(!dates.length)throw Error('Chưa chọn ngày nào.');
    const n=LLVS.applyBulk(S.draft,keys,dates,$('bkCode').value,{onlyEmpty:$('bkEmpty').checked});
    renderGrid();scheduleChecks();ok(`Đã gán cho ${keys.length} nhân viên × ${dates.length} ngày: ${n} ô thay đổi. Chưa công bố — bấm “Kiểm tra & so sánh” khi xong.`);
  }catch(e){bad(e.message)}
}

/* ---- Kiểm tra xuyên tháng ---- */
let chkTimer=null;function scheduleChecks(){clearTimeout(chkTimer);chkTimer=setTimeout(runChecks,350)}
function runChecks(){
  if(!S.ctx)return;
  const is=LLVS.computeChecks({ym:S.month,sched:{prev:S.base.prev,cur:S.draft,next:S.base.next},emps:S.emps,info:S.info,minRestH:+$('ckRest').value||11,maxStreak:+$('ckStreak').value||6,checkGaps:$('ckGap').checked});
  const n=t=>is.filter(x=>x.type===t).length,lab={rest:'⏱ Nghỉ giữa ca',streak:'📅 Làm liên tục',gap:'▫ Chưa xếp ca'};
  $('ckSummary').innerHTML=is.length?`<b>${is.length}</b> cảnh báo: nghỉ giữa ca ${n('rest')} · làm liên tục ${n('streak')} · chưa xếp ca ${n('gap')}`:'<span class="text-emerald-700">Không có cảnh báo (đã tính cả tháng trước và tháng sau).</span>';
  $('ckList').innerHTML=is.slice(0,120).map(x=>`<li class="py-0.5 border-b"><span class="text-xs text-slate-500">${lab[x.type]}</span> <b>${esc(x.name)}</b> — ${esc(x.text)}</li>`).join('')+(is.length>120?`<li class="text-xs text-slate-500">…và ${is.length-120} cảnh báo khác</li>`:'');
}

/* ---- Đưa Excel vào bảng ---- */
async function applyExcel(){
  try{
    if(!S.ctx)throw Error('Chưa tải bảng lịch.');if(!S.xrows.length)throw Error('Chưa đọc file Excel.');
    const m=readMapping();if(m.missing.length)throw Error('Còn ký hiệu chưa chọn mã ca: '+m.missing.slice(0,8).join(', '));
    if(m.items.length){const j=await post(Object.assign({action:'mapping_save',items:m.items},AUTH()));if(j.status!=='success')throw Error(j.message)}
    await loadCatalogAndMapping();S.info=LLVS.catalogInfo(S.catalog);S.ctx.shifts=S.catalog;
    const s2c={};Object.keys(S.symbols).forEach(k=>{const sv=S.saved[skey(k)];s2c[k]=sv&&sv.code!=='__IGNORE__'?sv.code:''});
    const r=LLVS.overlayExcel(S.draft,S.emps,S.xrows,S.month,s2c,S.ctx.account.legacy);
    renderBulk();renderGrid();runChecks();
    ok(`Đã đưa ${r.applied} nhân viên (${r.cells} ô) từ Excel vào bảng lịch tháng ${S.month}.`+(r.extra?` ${r.extra} người ngoài danh sách được thêm.`:'')+(r.skipped.length?` ⛔ ${r.skipped.length} người NGOÀI PHẠM VI/không tìm thấy nên bị bỏ: ${r.skipped.slice(0,4).join(', ')}${r.skipped.length>4?'…':''}.`:'')+' Xem bảng bên dưới, chỉnh nếu cần rồi bấm “Kiểm tra & so sánh”.');
    $('gridBox').scrollIntoView({behavior:'smooth',block:'start'});
  }catch(e){bad(e.message)}
}

/* ---- Gửi so sánh & công bố ---- */
async function submitDraft(){
  try{
    if(!S.ctx)throw Error('Chưa tải bảng lịch.');
    const mode=$('updMode').value,dk=new Set(dirtyKeys());
    const send=S.emps.filter(e=>mode==='replace'?(Object.keys(S.draft[e.key]||{}).length||Object.keys(S.base.cur[e.key]||{}).length):dk.has(e.key));
    if(!send.length)throw Error(mode==='replace'?'Bảng lịch đang trống.':'Chưa có thay đổi nào so với lịch đã công bố.');
    const employees=send.map((e,i)=>({row:i+1,name:e.name,id:e.id,maChamCong:e.maChamCong,dept:e.dept,position:e.position,shifts:Object.assign({},S.draft[e.key])}));
    const j=await post(Object.assign({action:'schedule_submit',month:S.month,employees,mode,codes:true},AUTH()));
    if(j.status!=='success')throw Error(j.message);
    S.submitted=true;S.lastDiff=j.diff;$('publish').disabled=false;renderDiff(j);ok(j.message);
  }catch(e){bad(e.message)}
}
async function publishDraft(){
  try{
    if(!S.submitted)throw Error('Hãy bấm “Kiểm tra & so sánh” trước.');
    const rm=S.lastDiff.stats.removedEmployees;
    if(rm&&!confirm(`Chế độ “thay toàn bộ” sẽ GỠ ${rm} nhân viên (trong phạm vi quyền) không có trong bảng khỏi lịch tháng này. Tiếp tục?`))return;
    if(!confirm('Công bố lịch này cho nhân viên xem và gửi thông báo cho người có thay đổi?'))return;
    $('publish').disabled=true;
    const j=await post(Object.assign({action:'department_approve',month:S.month},AUTH()));
    if(j.status!=='success'){$('publish').disabled=false;throw Error(j.message)}
    ok(j.message);await loadCtx(S.month);
  }catch(e){bad(e.message)}
}

async function undoPublish(){
  try{
    if(!confirm('Khôi phục lịch tháng '+S.month+' về trước lần công bố gần nhất của bạn?'))return;
    const j=await post(Object.assign({action:'publish_undo',month:S.month},AUTH()));
    if(j.status!=='success')throw Error(j.message);await loadCtx(S.month);ok(j.message);
  }catch(e){bad(e.message)}
}

function bindV31(){
  const u=document.createElement('button');u.type='button';u.className='border rounded-lg px-4 py-2';u.textContent='↶ Hoàn tác công bố';u.onclick=undoPublish;$('publish').after(u);
  $('month').onchange=()=>goMonth($('month').value);
  $('mPrev').onclick=()=>goMonth(shiftMo(-1));$('mNext').onclick=()=>goMonth(shiftMo(1));
  $('gFilter').onchange=()=>{S.filter.g=$('gFilter').value;renderGrid()};
  $('gSearch').oninput=()=>{S.filter.q=$('gSearch').value;clearTimeout(S._ft);S._ft=setTimeout(renderGrid,200)};
  $('gNb').onchange=()=>{S.showNb=$('gNb').checked;renderGrid()};
  $('gridBox').onclick=ev=>{const td=ev.target.closest('td.c');if(td)openEditor(td)};
  $('bkLevel').onchange=fillBulkValues;$('bkDates').onchange=showBulkDates;$('bkApply').onclick=applyBulkUi;
  $('ckRun').onclick=runChecks;['ckRest','ckStreak','ckGap'].forEach(i=>$(i).onchange=runChecks);
  $('applyX').onclick=applyExcel;$('check').onclick=submitDraft;$('publish').onclick=publishDraft;
  $('resetDraft').onclick=()=>{if(S.ctx&&(!dirtyKeys().length||confirm('Bỏ mọi chỉnh sửa và quay về lịch đã công bố?'))){S.draft=JSON.parse(JSON.stringify(S.base.cur));S.emps.forEach(e=>{if(!S.draft[e.key])S.draft[e.key]={}});S.emps=S.emps.filter(e=>!e.extra);renderGrid();runChecks()}};
}
window.LLV_START=async function(){
  try{const t=$('month').value;S.mode&&0;await loadCtx(t)}catch(e){bad(e.message)}
};

window.addEventListener('DOMContentLoaded',()=>{
  $('file').onchange=()=>onFile();$('tplBtn').onclick=downloadTemplate;bindV31();
  $('modeDept').onclick=()=>setMode('dept');$('modeCommon').onclick=()=>setMode('common');setMode('dept');
  if($('empImport'))$('empImport').onclick=importEmployees;if($('pushTestBtn'))$('pushTestBtn').onclick=pushTest;
  const st=document.createElement('style');st.textContent='.lg{border-collapse:collapse;font-size:11px}.lg th,.lg td{border:1px solid #e2e8f0;padding:1px 3px;text-align:center;white-space:nowrap;min-width:26px}.lg th{background:#f1f5f9;position:sticky;top:0;z-index:3}.lg th span{font-weight:400;color:#64748b}.lg th.n,.lg td.n{position:sticky;left:0;text-align:left;min-width:190px;background:#fff;z-index:4}.lg th.n{background:#f1f5f9;z-index:5}.lg td.ro,.lg th.ro{background:#f1f5f9;color:#94a3b8}.lg td.c{cursor:pointer}.lg td.c:hover{outline:2px solid #3b82f6;outline-offset:-2px}.lg td.chg{outline:2px solid #f59e0b;outline-offset:-2px}.lg td.we:not([style]){background:#fefce8}.lg td.bad{background:#fecaca}.lg th.cur{background:#dbeafe}';document.head.appendChild(st);
});
})();
