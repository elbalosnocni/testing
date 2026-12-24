/* llv-admin.js — Admin: tạo tài khoản lên lịch và phân quyền theo cá nhân / tổ trưởng / bộ phận / phòng ban. */
(function(){
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
let opts={depts:[],sections:[],leaders:[]},accounts=[];
const TYPE_LABEL={dept:'Phòng ban',section:'Bộ phận',leader:'Tổ trưởng',person:'Cá nhân'};
function fillSelect(id,list,selected){
  const opt=(o,extra)=>`<option value="${esc(o.value)}" data-d="${esc(Object.keys(o.depts||{}).join('|'))}" ${selected.includes(o.value)?'selected':''}>${esc(o.value)} ${extra||'('+o.count+')'}</option>`;
  if(id==='scDept'){$(id).innerHTML=list.map(o=>opt(o)).join('');return;}
  /* Tên có ở nhiều phòng ban được lưu dạng "Phòng » Bộ phận" để chỉ cấp đúng phòng đã chọn. */
  const groups={},names=new Set(list.filter(o=>o.depts).map(o=>o.value));
  list.forEach(o=>{
    const ds=Object.entries(o.depts||{});
    if(!ds.length){if(!names.has(o.value)&&!list.some(x=>Object.keys(x.depts||{}).some(d=>o.value===d+' » '+x.value)))(groups['Khác']=groups['Khác']||[]).push(opt(o));return;}
    ds.forEach(([d,n])=>{const v=ds.length>1?d+' » '+o.value:o.value,on=selected.includes(v)||selected.includes(o.value)||selected.includes(d+' » '+o.value);
      (groups[d]=groups[d]||[]).push(`<option value="${esc(v)}" data-d="${esc(d)}" ${on?'selected':''}>${esc(o.value)} (${n})</option>`);});
  });
  $(id).innerHTML=Object.keys(groups).sort((x,y)=>x.localeCompare(y,'vi')).map(d=>`<optgroup label="${esc(d)}">${groups[d].join('')}</optgroup>`).join('');
}
/* Ô lọc chỉ để xem, không cấp quyền; mục đã chọn vẫn được giữ khi bị ẩn. */
function deptFilter(){
  let f=$('scFilter');
  if(!f){f=document.createElement('select');f.id='scFilter';f.className='block border rounded-lg p-2 mb-2';$('scDept').closest('.grid').before(f);f.onchange=applyDeptFilter;}
  const cur=f.value;f.innerHTML='<option value="">Xem bộ phận, tổ trưởng của: tất cả phòng ban</option>'+opts.depts.map(o=>`<option value="${esc(o.value)}">Chỉ xem phòng ban: ${esc(o.value)}</option>`).join('');f.value=cur;applyDeptFilter();
}
function applyDeptFilter(){
  const d=$('scFilter').value;
  ['scSection','scLeader'].forEach(id=>$(id).querySelectorAll('optgroup').forEach(g=>{let shown=0;g.querySelectorAll('option').forEach(o=>{o.hidden=!!d&&!o.dataset.d.split('|').includes(d);if(!o.hidden)shown++;});g.hidden=!shown;}));
}
function scopeVals(a,t){const s=(a.scopes||[]).find(x=>x.type===t);return s?s.values:[]}
function fillForm(a){
  a=a||{username:'',name:'',mapGroup:'',scopes:[],active:true};
  $('acUser').value=a.username;$('acUser').disabled=!!a.username;$('acName').value=a.name;$('acPw').value='';$('acGroup').value=a.mapGroup&&a.mapGroup!==a.username?a.mapGroup:'';$('acActive').checked=a.active!==false;
  const known=(t,list)=>{const v=scopeVals(a,t),have=new Set(list.map(x=>x.value));return list.concat(v.filter(x=>!have.has(x)).map(x=>({value:x,count:0})))};
  fillSelect('scDept',known('dept',opts.depts),scopeVals(a,'dept'));fillSelect('scSection',known('section',opts.sections),scopeVals(a,'section'));fillSelect('scLeader',known('leader',opts.leaders),scopeVals(a,'leader'));
  deptFilter();
  $('scPerson').value=scopeVals(a,'person').join('\n');
  $('acFormTitle').textContent=a.username?'Sửa tài khoản '+a.username:'Tạo tài khoản mới';
}
function renderList(){
  $('acList').innerHTML=accounts.length?`<table class="w-full text-sm"><thead><tr class="text-left border-b"><th class="p-1">Tài khoản</th><th class="p-1">Họ tên</th><th class="p-1">Phạm vi được lên lịch</th><th class="p-1">Nhóm quy đổi</th><th></th></tr></thead><tbody>${accounts.map((a,i)=>`<tr class="border-b ${a.active?'':'opacity-50'}"><td class="p-1 font-mono">${esc(a.username)}${a.active?'':' (tắt)'}</td><td class="p-1">${esc(a.name)}</td><td class="p-1">${a.scopes.map(s=>`<span class="inline-block bg-slate-100 rounded px-2 py-0.5 mr-1 mb-1"><b>${TYPE_LABEL[s.type]}</b>: ${esc(s.values.slice(0,3).join(', '))}${s.values.length>3?' +'+(s.values.length-3):''}</span>`).join('')}</td><td class="p-1">${esc(a.mapGroup)}</td><td class="p-1 whitespace-nowrap"><button data-e="${i}" class="text-blue-700 mr-2">Sửa</button><button data-d="${i}" class="text-red-700">Xóa</button></td></tr>`).join('')}</tbody></table>`:'<div class="text-sm text-slate-500">Chưa có tài khoản nào. Bộ phận đăng nhập bằng mật khẩu bộ phận (cách cũ) vẫn dùng được.</div>';
  $('acList').querySelectorAll('[data-e]').forEach(b=>b.onclick=()=>{fillForm(accounts[+b.dataset.e]);$('acUser').scrollIntoView({block:'center'})});
  $('acList').querySelectorAll('[data-d]').forEach(b=>b.onclick=async()=>{const a=accounts[+b.dataset.d];if(!confirm('Xóa tài khoản '+a.username+'?'))return;try{const j=await post({action:'admin_delete_account',adminPassword,username:a.username});if(j.status!=='success')throw Error(j.message);msg(j.message);await load()}catch(e){msg(e.message,true)}});
}
async function load(){
  try{
    const [o,l]=await Promise.all([post({action:'admin_scope_options',adminPassword}),post({action:'admin_list_accounts',adminPassword})]);
    if(o.status==='success'){opts=o;$('acOptNote').textContent=o.total?`Danh sách nhân viên có ${o.total} người: ${o.depts.length} phòng ban, ${o.sections.length} bộ phận, ${o.leaders.length} tổ trưởng.`:'Chưa có danh sách nhân viên — hãy nhập danh sách ở mục bên dưới trước khi phân quyền theo phòng ban/bộ phận/tổ trưởng.'}
    if(l.status==='success')accounts=l.accounts;
    renderList();fillForm();
  }catch(e){msg(e.message,true)}
}
async function save(){
  try{
    const pick=id=>[...$(id).selectedOptions].map(o=>o.value);
    const scopes=[{type:'dept',values:pick('scDept')},{type:'section',values:pick('scSection')},{type:'leader',values:pick('scLeader')},{type:'person',values:$('scPerson').value.split(/[\s,;]+/).filter(Boolean)}].filter(s=>s.values.length);
    const j=await post({action:'admin_save_account',adminPassword,username:$('acUser').value.trim(),name:$('acName').value.trim(),password:$('acPw').value,mapGroup:$('acGroup').value.trim(),active:$('acActive').checked,scopes});
    if(j.status!=='success')throw Error(j.message);msg(j.message);await load();
  }catch(e){msg(e.message,true)}
}
window.addEventListener('DOMContentLoaded',()=>{$('acSave').onclick=save;$('acNew').onclick=()=>fillForm()});
window.LLVA={load};
})();
