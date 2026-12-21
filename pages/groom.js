'use strict';
const el=id=>document.getElementById(id),msg=t=>el('status').textContent=t;
let token='',rows=[],busy=false;
const date=v=>new Date(v).toLocaleString('ar-SA-u-ca-gregory-nu-latn',{timeZone:'Asia/Riyadh'});
function render(){ 
const q=el('search').value.trim().toLowerCase(),f=el('filter').value; 
const list=el('list');list.replaceChildren(); 
for(const r of rows){ 
if(!(r.guest+' '+r.note).toLowerCase().includes(q)||f==='yes'&&!r.attending||f==='no'&&r.attending||f==='note'&&!r.note.trim())continue; 
const card=document.createElement('article'),head=document.createElement('div'); 
const add=(parent,tag,str)=>{const obj=document.createElement(tag);obj.textContent=str;parent.append(obj);return obj}; 
card.append(head);add(head,'strong',r.guest);add(head,'small',r.attending?'✓ أكّد الحضور':'دون تأكيد حضور'); 
add(card,'p',r.note||'تأكيد حضور فقط');const foot=document.createElement('div');card.append(foot);add(foot,'small',date(r.created)); 
add(foot,'button','حذف').onclick=()=>{if(confirm('حذف رد '+r.guest+' نهائيًا؟'))run(()=>manage('delete',{id:r.id}))};list.append(card) 
} 
if(!list.children.length)list.textContent='لا توجد ردود مطابقة.';
}
async function run(fn){if(busy)return;busy=true;msg('جارٍ التنفيذ…');try{msg(await fn()||'')}catch(e){msg(/[ء-ي]/.test(e.message)?e.message:'تعذّر إتمام العملية. تحقق من الاتصال والبيانات.')}finally{busy=false}}
async function manage(op='list',payload={}){ 
const data=await kaloRPC('manage',{op,payload},token); 
const old=rows.length;rows=data.rows;el('day').value=data.event.date;el('clock').value=data.event.time; 
el('total').textContent=rows.length;el('yes').textContent=rows.filter(x=>x.attending).length;el('notes').textContent=rows.filter(x=>x.note.trim()).length; 
el('login').hidden=true;el('board').hidden=false;render(); 
return op==='import'?'عدد الردود المضافة '+(rows.length-old):op==='event'?'تم حفظ الموعد':op==='delete'?'تم حذف الرد':'';
}
el('auth').onsubmit=e=>{e.preventDefault();run(async()=>{ 
const auth=await kaloRequest('/auth/v1/token?grant_type=password',{email:el('email').value.trim().toLowerCase()+'@kalo-groom.invalid',password:el('pass').value}); 
el('pass').value='';token=auth.access_token;return manage()
})};
el('out').onclick=()=>{const t=token;token='';rows=[];el('board').hidden=true;el('list').replaceChildren();kaloRequest('/auth/v1/logout?scope=local',{},t).catch(()=>{}).finally(()=>location.reload())};
el('refresh').onclick=()=>run(()=>manage());el('search').oninput=el('filter').onchange=render;
el('eventForm').onsubmit=e=>{e.preventDefault();run(()=>manage('event',{date:el('day').value,time:el('clock').value}))};
el('upload').onchange=e=>{const file=e.target.files[0];e.target.value='';if(file)run(async()=>{ 
const data=JSON.parse(await file.text());if(!Array.isArray(data)||!data.every(x=>x.id&&typeof x.name==='string'&&typeof x.message==='string'&&[0,1].includes(x.attending)&&Number.isInteger(x.created)))throw Error('اختر ملف الردود الأصلي.'); 
if(confirm('استيراد '+data.length+' ردًا إلى حساب العريس مع تجاهل المكرر؟'))return manage('import',{rows:data})
})};
el('excel').onclick=()=>{ 
const esc=v=>String(v).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;'); 
const table=[['الاسم','التهنئة','تأكيد الحضور','التاريخ بتوقيت السعودية'],...rows.map(r=>[r.guest,r.note,r.attending?'مؤكد':'غير مؤكد',date(r.created)])]; 
const xml='<?xml version="1.0" encoding="UTF-8"?><?mso-application progid="Excel.Sheet"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="التهاني"><Table><Column ss:Width="160"/><Column ss:Width="400"/><Column ss:Width="100"/><Column ss:Width="190"/>'+table.map(line=>'<Row>'+line.map(v=>'<Cell><Data ss:Type="String">'+esc(v)+'</Data></Cell>').join('')+'</Row>').join('')+'</Table></Worksheet></Workbook>'; 
const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([xml],{type:'application/xml'}));a.download='Kalo-Excel.xml';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
};
