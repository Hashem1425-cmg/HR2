<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>نظام HR - مكتب رئيس المصلحة</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
*{box-sizing:border-box;font-family:'Segoe UI',Tahoma}body{margin:0;background:#EEF2F7;padding:12px}
.header{background:#1F3864;color:#fff;padding:20px;border-radius:14px;text-align:center}.header h1{margin:0;font-size:22px}.header p{margin:6px 0 0;opacity:.85;font-size:13px}
.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:14px 0}.stat{background:#fff;padding:14px;border-radius:12px;text-align:center}.stat b{font-size:24px;display:block}
.card{background:#fff;padding:16px;border-radius:14px;margin-bottom:12px}h3{margin:0 0 12px;color:#1F3864;border-bottom:2px solid #EEF2F7;padding-bottom:8px}
input,select,textarea{width:100%;padding:11px;margin:5px 0;border:1px solid #D9DEE6;border-radius:9px}.row{display:grid;grid-template-columns:1fr 1fr;gap:8px}.row3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px}
.searchRow{display:flex;gap:8px}.searchRow input{flex:1}.searchRow button{width:110px;flex:none}
.btn{border:0;padding:12px;border-radius:9px;color:#fff;cursor:pointer;font-weight:bold;width:100%;font-size:13px}.btn-blue{background:#1F3864}.btn-green{background:#107C41}.btn-red{background:#C00000}.btn-orange{background:#ED7D31}.btn-teal{background:#0E7C7B}.btn-combo{background:linear-gradient(135deg,#7030A0,#1F3864)}
.filebox{border:2px dashed #1F3864;border-radius:12px;padding:16px;text-align:center;background:#F0F4FF;margin:8px 0;cursor:pointer}.filebox b{color:#1F3864}
table{width:100%;border-collapse:collapse}th{background:#1F3864;color:#fff;padding:10px;font-size:13px}td{padding:10px;border-bottom:1px solid #EEF2F7;text-align:center;font-size:13px}
.badge{padding:4px 10px;border-radius:20px;font-size:12px;font-weight:bold}.غائب{background:#FEE2E2;color:#C00000}.حاضر{background:#D1FAE5;color:#065F46}.تأخر{background:#FEF3C7;color:#92400E}
.ok{color:#107C41;font-weight:bold;text-align:center;display:none;margin-top:8px}.searchInfo{font-size:13px;color:#1F3864;font-weight:bold;margin:6px 0;display:none}
#copyBox{display:none;background:#FFF3CD;padding:12px;border-radius:10px;margin-top:10px}
#printArea{display:none}
@media print{body *{visibility:hidden}#printArea,#printArea *{visibility:visible}#printArea{display:block;position:absolute;top:0;left:0;width:100%;padding:20px;background:#fff}}
.print-head{text-align:center;border-bottom:3px double #1F3864;padding-bottom:12px}.print-head h2{margin:0;color:#1F3864}
.print-table{width:100%;border-collapse:collapse;margin:15px 0}.print-table th,.print-table td{border:1px solid #333;padding:12px;text-align:center}.print-table td.notes{width:32%;height:38px}
.sign{display:flex;justify-content:space-between;margin-top:70px;text-align:center}.sign div{width:30%}.sign .line{border-top:1px solid #000;margin-top:55px;padding-top:8px;font-weight:bold}.stamp{width:125px;height:125px;border:2px dashed #999;border-radius:50%;display:flex;align-items:center;justify-content:center;color:#999;font-size:13px;margin:10px auto 0}
</style>
</head>
<body>
<div id="app">
<div class="header"><h1>🏛️ نظام إدارة الموظفين</h1><p>مكتب رئيس المصلحة | حضور وغياب وكشوفات رسمية</p><p id="today" style="font-size:12px"></p></div>
<div class="stats"><div class="stat"><b id="tTotal">0</b><span>إجمالي</span></div><div class="stat"><b id="tPresent" style="color:#107C41">0</b><span>حاضرين</span></div><div class="stat"><b id="tAbsent" style="color:#C00000">0</b><span>غائبين</span></div><div class="stat"><b id="tLate" style="color:#ED7D31">0</b><span>متأخرين</span></div></div>

<div class="card"><h3>✅ تسجيل الحضور والغياب</h3><div class="row"><select id="sel"></select><select id="st"><option>حاضر</option><option>غائب</option><option>تأخر</option><option>إجازة</option></select></div><button class="btn btn-blue" onclick="addAtt()">تسجيل الحالة</button></div>

<div class="card"><h3>🔍 بحث عن موظف - اضغط Enter أو زر بحث</h3>
<div class="searchRow">
<input id="search" placeholder="اكتب الاسم هنا... مثال: علي" onkeydown="if(event.key==='Enter'){doSearch();}">
<button class="btn btn-blue" onclick="doSearch()">🔍 بحث</button>
<button class="btn btn-orange" onclick="clearSearch()" style="width:90px">مسح ✖</button>
</div>
<p id="searchInfo" class="searchInfo"></p>
<p style="font-size:12px;color:#666">اكتب الاسم واضغط <b>Enter</b> من الكيبورد أو اضغط زر <b>بحث</b></p>
</div>

<div class="card"><h3>📂 استيراد ملف Excel القديم</h3>
<label class="filebox" for="excelFile"><b>📂 اضغط هنا لاختيار ملف Excel</b><br><span style="font-size:12px;color:#666">ملفك يبقى في جهازك</span><br><span id="fileName" style="font-size:12px;color:#107C41;font-weight:bold"></span></label>
<input type="file" id="excelFile" accept=".xlsx,.xls,.csv" style="display:none" onchange="handleExcel(event)">
<div class="row"><button class="btn btn-green" onclick="document.getElementById('excelFile').click()">📂 استيراد ملف Excel</button><button class="btn btn-purple" style="background:#7030A0" onclick="importPaste()">➕ إضافة من النسخ واللصق</button></div>
<textarea id="paste" placeholder="أو الصق هنا: الاسم , القسم , الوظيفة" style="height:70px"></textarea>
<p id="importMsg" class="ok"></p>
</div>

<div class="card"><h3>📋 الكشوفات - حفظ + تصدير معاً</h3>
<div class="row3" style="margin-bottom:8px"><button class="btn btn-red" onclick="printList('غائب')">🖨️ طباعة الغائبين</button><button class="btn btn-teal" onclick="printList('حاضر')">🖨️ طباعة الحاضرين</button><button class="btn btn-orange" onclick="printList('تأخر')">🖨️ طباعة المتأخرين</button></div>
<div class="row3"><button class="btn btn-combo" onclick="saveAndExport('غائب')">💾📥 حفظ + تصدير - الغائبين</button><button class="btn btn-combo" onclick="saveAndExport('حاضر')">💾📥 حفظ + تصدير - الحاضرين</button><button class="btn btn-combo" onclick="saveAndExport('تأخر')">💾📥 حفظ + تصدير - المتأخرين</button></div>
<div style="margin-top:10px"><button class="btn btn-combo" onclick="saveAndExport('الكل')">💾📥 حفظ + تصدير - كل الموظفين</button></div>
<p id="msg" class="ok"></p>
<div id="copyBox"><b>إذا ما نزل الملف - انسخ من هنا:</b><textarea id="copyText" readonly style="height:110px"></textarea><button class="btn btn-green" onclick="copyNow()">📋 نسخ الكشف الآن</button></div>
<div style="overflow-x:auto;margin-top:12px"><table><thead><tr><th>#</th><th>الاسم</th><th>القسم</th><th>الوظيفة</th><th>حالة اليوم</th><th>حفظ + تصدير</th><th>حذف</th></tr></thead><tbody id="list"></tbody></table></div>
<button class="btn btn-orange" onclick="clearToday()" style="margin-top:10px">تصفير اليوم</button>
</div>
</div>

<div id="printArea"><div class="print-head"><h2>🏛️ مكتب رئيس المصلحة</h2><p id="printTitle" style="font-size:18px;font-weight:bold"></p><p id="printDate"></p><p>إجمالي: <b id="printCount"></b> موظف</p></div><table class="print-table"><thead><tr><th>م</th><th>الاسم</th><th>القسم</th><th>الوظيفة</th><th>الحالة</th><th id="printNotesHead" style="width:32%">ملاحظات</th></tr></thead><tbody id="printList"></tbody></table><p>حرر بتاريخ <span id="printDate2"></span></p><div class="sign"><div><p>مدير المكتب</p><p>الاسم: ............................</p><div class="line">التوقيع</div></div><div><div class="stamp">الختم الرسمي</div></div><div><p>رئيس المصلحة</p><p>الاسم: ............................</p><div class="line">التوقيع</div></div></div></div>

<script>
let emps=JSON.parse(localStorage.getItem('hr_final9')||JSON.stringify([{n:"عبدالله الهملي",d:"مكتب رئيس المصلحة",j:"مدير المكتب"},{n:"همدان النوباني",d:"مكتب رئيس المصلحة",j:"نائب مدير المكتب"},{n:"علي البحري",d:"مكتب رئيس المصلحة",j:"مدير المتابعة"},{n:"علي عشيش",d:"مكتب رئيس المصلحة",j:"مراسل"},{n:"عبد القادر العطنة",d:"مكتب رئيس المصلحة",j:"اداري"}]));
let atts=JSON.parse(localStorage.getItem('hr_final9_att')||'[]');
let savedFiles=JSON.parse(localStorage.getItem('hr_saved4')||'[]');
let currentSearch='';
document.getElementById('today').textContent='التاريخ: '+new Date().toLocaleDateString('ar-YE',{weekday:'long',year:'numeric',month:'long',day:'numeric'});
function save(){localStorage.setItem('hr_final9',JSON.stringify(emps));localStorage.setItem('hr_final9_att',JSON.stringify(atts));localStorage.setItem('hr_saved4',JSON.stringify(savedFiles));render();}
function showMsg(t){let m=document.getElementById('msg');m.style.display='block';m.textContent=t;setTimeout(()=>m.style.display='none',4000);}
function showImport(t){let m=document.getElementById('importMsg');m.style.display='block';m.textContent=t;}

// *** البحث - مفعل بـ Enter + زر بحث ***
function doSearch(){
currentSearch=document.getElementById('search').value.trim();
render();
let info=document.getElementById('searchInfo');
let count=emps.filter(e=>!currentSearch||e.n.includes(currentSearch)).length;
if(currentSearch){
info.style.display='block';
if(count>0){info.textContent='🔍 نتيجة البحث عن "'+currentSearch+'" : وجدنا '+count+' موظف';info.style.color='#107C41';}
else{info.textContent='❌ لا يوجد موظف باسم "'+currentSearch+'"';info.style.color='#C00000';}
document.getElementById('list').scrollIntoView({behavior:'smooth'});
}else{info.style.display='none';}
}
function clearSearch(){document.getElementById('search').value='';currentSearch='';document.getElementById('searchInfo').style.display='none';render();document.getElementById('search').focus();}

function handleExcel(e){let file=e.target.files[0];if(!file)return;document.getElementById('fileName').textContent='الملف المختار: '+file.name;let reader=new FileReader();reader.onload=function(ev){try{let data=new Uint8Array(ev.target.result);let wb=XLSX.read(data,{type:'array'});let ws=wb.Sheets[wb.SheetNames[0]];let rows=XLSX.utils.sheet_to_json(ws,{header:1});let c=0,skipped=0;rows.forEach(r=>{if(!r||!r[0])return;let name=String(r[0]).trim();if(!name||name.includes('الاسم'))return;if(emps.some(x=>x.n===name)){skipped++;return;}emps.push({n:name,d:String(r[1]||'مكتب رئيس المصلحة').trim(),j:String(r[2]||'-').trim()});c++;});save();showImport('✅ تم استيراد '+c+' موظف - صار عندك '+emps.length);alert('✅ تم استيراد '+c+' موظف\nصار عندك '+emps.length);}catch(err){alert('تعذر قراءة الملف - استخدم النسخ واللصق');}};reader.readAsArrayBuffer(file);e.target.value='';}
function importPaste(){let t=document.getElementById('paste').value.trim();if(!t)return alert('الصق الأسماء أولاً');let c=0;t.split('\n').forEach(l=>{let p=l.split(/[,\t;]+/);if(p[0]&&p[0].trim()&&!emps.some(x=>x.n===p[0].trim())){emps.push({n:p[0].trim(),d:(p[1]||'مكتب رئيس المصلحة').trim(),j:(p[2]||'-').trim()});c++;}});document.getElementById('paste').value='';save();showImport('✅ تم إضافة '+c+' - صار عندك '+emps.length);alert('تم إضافة '+c);}
function addAtt(){let n=document.getElementById('sel').value;let s=document.getElementById('st').value;atts=atts.filter(a=>a.n!==n);atts.push({n,s,date:new Date().toLocaleDateString('ar')});save();}
function clearToday(){if(confirm('تصفير اليوم؟')){atts=[];save();}}
function delEmp(i){if(confirm('حذف؟')){let n=emps[i].n;emps.splice(i,1);atts=atts.filter(a=>a.n!==n);save();}}
function buildCSV(type){let d=new Date().toLocaleDateString('ar-YE',{weekday:'long',year:'numeric',month:'long',day:'numeric'});let title=type==='الكل'?'الملف الشخصي - كل الموظفين':type==='غائب'?'كشف الغائبين اليومي':type==='حاضر'?'كشف الحاضرين اليومي':'كشف المتأخرين اليومي';let noteHead=type==='غائب'?'ملاحظات / سبب الغياب':type==='حاضر'?'ملاحظات / وقت الحضور':type==='تأخر'?'ملاحظات / مدة التأخير':'ملاحظات';let rows=type==='الكل'?emps.map((e,i)=>{let a=atts.find(x=>x.n===e.n);return (i+1)+','+e.n+','+e.d+','+e.j+','+(a?a.s:'-')+','}).join('\n'):atts.filter(x=>x.s===type).map((x,i)=>{let e=emps.find(y=>y.n===x.n)||{d:'-',j:'-'};return (i+1)+','+x.n+','+e.d+','+e.j+','+type+','}).join('\n');let count=type==='الكل'?emps.length:atts.filter(x=>x.s===type).length;let csv='مكتب رئيس المصلحة\n'+title+'\nالتاريخ,'+d+'\nإجمالي,'+count+' موظف\n\nم,الاسم,القسم,الوظيفة,الحالة,'+noteHead+'\n'+rows+'\n\n\nمدير المكتب,,,,\nالاسم: ............................,,,,\nالتوقيع: ............................,,,,\n\nالختم الرسمي,,,,\n\nرئيس المصلحة,,,,\nالاسم: ............................,,,,\nالتوقيع: ............................,,,,';return {csv,title};}
function copyNow(){let t=document.getElementById('copyText');t.select();document.execCommand('copy');alert('تم النسخ ✅');}
function saveAndExport(type){if(type!=='الكل' && !atts.filter(x=>x.s===type).length) return alert('لا يوجد '+type+' اليوم');let {csv,title}=buildCSV(type);savedFiles.push({title,date:new Date().toLocaleDateString('ar'),content:csv});save();try{let blob=new Blob(['\ufeff'+csv],{type:'text/csv;charset=utf-8'});let url=URL.createObjectURL(blob);let a=document.createElement('a');a.href=url;a.download='الملف_الشخصي_'+title+'.csv';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);showMsg('✅ تم حفظ الملف + تصديره Excel');}catch(e){showMsg('⚠️ انسخ من المربع الأصفر');}document.getElementById('copyBox').style.display='block';document.getElementById('copyText').value=csv;}
function saveAndExportOne(i){let e=emps[i];let a=atts.find(x=>x.n===e.n);let d=new Date().toLocaleDateString('ar');let csv='مكتب رئيس المصلحة\nالملف الشخصي للموظف\n\nالاسم,'+e.n+'\nالقسم,'+e.d+'\nالوظيفة,'+e.j+'\nالتاريخ,'+d+'\nحالة اليوم,'+(a?a.s:'-')+'\n\nملاحظات,\nالاسم: ............................\nالتوقيع: ............................\nالختم الرسمي';savedFiles.push({title:'الملف الشخصي - '+e.n,date:d,content:csv});save();try{let blob=new Blob(['\ufeff'+csv],{type:'text/csv'});let url=URL.createObjectURL(blob);let a2=document.createElement('a');a2.href=url;a2.download='الملف_الشخصي_'+e.n+'.csv';document.body.appendChild(a2);a2.click();a2.remove();}catch(e){}document.getElementById('copyBox').style.display='block';document.getElementById('copyText').value=csv;showMsg('✅ تم حفظ + تصدير ملف '+e.n);}
function printList(type){let a=atts.filter(x=>x.s===type);if(!a.length)return alert('لا يوجد '+type+' اليوم');let d=new Date().toLocaleDateString('ar-YE',{weekday:'long',year:'numeric',month:'long',day:'numeric'});document.getElementById('printTitle').textContent=type==='غائب'?'كشف الغائبين اليومي':type==='حاضر'?'كشف الحاضرين اليومي':'كشف المتأخرين اليومي';document.getElementById('printNotesHead').textContent=type==='غائب'?'ملاحظات / سبب الغياب':type==='حاضر'?'ملاحظات / وقت الحضور':'ملاحظات / مدة التأخير';document.getElementById('printDate').textContent='التاريخ: '+d;document.getElementById('printDate2').textContent=d;document.getElementById('printCount').textContent=a.length;document.getElementById('printList').innerHTML=a.map((x,i)=>{let e=emps.find(y=>y.n===x.n)||{d:'-',j:'-'};return `<tr><td>${i+1}</td><td>${x.n}</td><td>${e.d}</td><td>${e.j}</td><td>${type}</td><td class="notes"></td></tr>`}).join('');window.print();}
function render(){document.getElementById('tTotal').textContent=emps.length;document.getElementById('tPresent').textContent=atts.filter(a=>a.s==='حاضر').length;document.getElementById('tAbsent').textContent=atts.filter(a=>a.s==='غائب').length;document.getElementById('tLate').textContent=atts.filter(a=>a.s==='تأخر').length;document.getElementById('sel').innerHTML=emps.map(e=>`<option>${e.n}</option>`).join('');let show=emps.filter(e=>!currentSearch||e.n.includes(currentSearch));document.getElementById('list').innerHTML=show.map((e,i)=>{let a=atts.find(x=>x.n===e.n);let idx=emps.indexOf(e);return `<tr><td>${i+1}</td><td><b>${e.n}</b></td><td>${e.d}</td><td>${e.j}</td><td>${a?`<span class="badge ${a.s}">${a.s}</span>`:'-'}</td><td><button onclick="saveAndExportOne(${idx})" style="background:linear-gradient(135deg,#7030A0,#1F3864);color:#fff;border:0;padding:7px 10px;border-radius:7px;cursor:pointer;font-weight:bold">💾📥 حفظ + تصدير</button></td><td><button onclick="delEmp(${idx})" style="background:#fee;color:#c00;border:0;padding:5px 10px;border-radius:6px">حذف</button></td></tr>`}).join('')||'<tr><td colspan="7">لا توجد نتائج</td></tr>';}
render();
</script>
</body>
</html>
