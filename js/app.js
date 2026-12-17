const state={mk:[],nilai:[],bank:[]}, labels={mk:'List Mata Kuliah AoL',nilai:'Data Nilai Mentah',bank:'Bank Data LO'};
const required={mk:['Program Studi','Course Code','Course Name','Jenjang'],nilai:['Periode','Binusian','Binusian ID','Student ID','Student Name','Jenjang','Academic Program','Program Description','Course Code','Course Name','Class Number','Class','Lecturer ID','Lecturer Name'],bank:['Course Code','Course Name','Komponen','Bobot']};
let lastReport=[];let lastPivotRows=[];let validatedBooks=null;
function esc(s){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
function render(k){const el=document.getElementById(k+'Files');if(!state[k].length){el.innerHTML='<span class="tag">Belum diunggah</span> <span class="hint">Belum ada file</span>';return}el.innerHTML=state[k].map((f,i)=>`<div class="fileline"><span class="tag ok">Dipilih</span><span class="filename">${esc(f.name)}</span><button class="mini del" title="Hapus file" aria-label="Hapus ${esc(f.name)}" onclick="removeFile('${k}',${i})">×</button></div>`).join('')+`<button class="mini del clear" onclick="clearFiles('${k}')">Hapus semua</button>`}
function removeFile(k,i){state[k].splice(i,1);render(k);resetAfterInputChange()}function clearFiles(k){state[k]=[];render(k);resetAfterInputChange()}
['mk','nilai','bank'].forEach(k=>document.getElementById(k).addEventListener('change',e=>{const incoming=Array.from(e.target.files);state[k]=incoming;render(k);resetAfterInputChange();e.target.value=''}));
function resetAfterInputChange(){step2Summary=[];step2Issues=[];step2Warnings=[];step2Meta={};document.getElementById('s2').textContent='Data berubah. Jalankan kembali Analisa dan Validasi.';document.getElementById('s2').className='message';document.getElementById('validationDetails').classList.add('hidden');['s3','s4','s5','s6','s7'].forEach((id,i)=>document.getElementById(id).textContent=['Menunggu Step 2: analisa dan validasi data harus berhasil terlebih dahulu.','Menunggu hasil Pivot di Step 3.','Menunggu LO Mapping di Step 4.','Menunggu hasil Attainment di Step 5.','Menunggu seluruh hasil pengolahan selesai.'][i]);['b3','b4','b5','b6','b7'].forEach((id,i)=>{document.getElementById(id).textContent=i===0?'Menunggu validasi':'Terkunci';document.getElementById(id).className='badge'});validatedBooks=null;document.getElementById('pivotStartArea').classList.add('hidden');document.getElementById('pivot').classList.add('hidden');document.getElementById('pivotDownloadArea').classList.add('hidden');document.getElementById('continueLOArea').classList.add('hidden');document.getElementById('downloadArea').classList.add('hidden');document.getElementById('showChartArea').classList.add('hidden');document.getElementById('chartResults').innerHTML='';document.getElementById('chartPagination').classList.add('hidden');document.getElementById('attainmentPagination').classList.add('hidden');coursePageState.attainment=0;coursePageState.chart=0;document.getElementById('chartDownloadArea').classList.add('hidden');document.getElementById('chartActionArea').classList.add('hidden');lastReport=[];lastPivotRows=[]}
async function loadBook(file){if(file.size>50*1024*1024)throw Error(file.name+' melebihi batas 50 MB');const ab=await file.arrayBuffer();const wb=XLSX.read(ab,{type:'array',cellDates:false});if(!wb.SheetNames.length)throw Error(file.name+' tidak memiliki sheet');const sheet=wb.Sheets[wb.SheetNames[0]];const rows=XLSX.utils.sheet_to_json(sheet,{header:1,defval:null,raw:true});if(!rows.length)throw Error(file.name+' sheet pertama kosong');const headers=rows[0].map(v=>String(v??'').trim());return {file,headers,rows,sheetName:wb.SheetNames[0]}}
function missingHeaders(book,requiredHeaders){return requiredHeaders.filter(h=>!book.headers.includes(h))}
function nonempty(v){return v!==null&&v!==undefined&&String(v).trim()!==''}

function norm(v){return v===null||v===undefined?'':String(v).normalize('NFKC').replace(/\u00A0/g,' ').replace(/\s+/g,' ').trim()}
function matchText(v){return norm(v).toLocaleUpperCase('en-US').replace(/\s*\*+$/,'').trim()}
function courseKey(code,name){return matchText(code)+'\\u001f'+matchText(name)}
function toNumber(v){
 if(v===null||v===undefined||String(v).trim()==='')return null;
 if(typeof v==='number')return Number.isFinite(v)?v:null;
 let s=String(v).trim().replace(/\s/g,'');
 if(s.includes(',')&&!s.includes('.'))s=s.replace(',','.');
 else if(s.includes(',')&&s.includes('.'))s=s.replace(/\./g,'').replace(',','.');
 const n=Number(s);return Number.isFinite(n)?n:null;
}
function avg(values){const a=values.filter(v=>v!==null&&v!==undefined&&Number.isFinite(v));return a.length?a.reduce((x,y)=>x+y,0)/a.length:null}
function buildPivot(books){
 const mk=books.mk, dataBooks=books.nilai, bank=books.bank;
 const mkIdx=Object.fromEntries(mk.headers.map((h,i)=>[h,i]));
 const mkMap=new Map();
 mk.rows.slice(1).filter(r=>r.some(v=>v!==null&&v!==undefined&&String(v).trim()!=='')).forEach(r=>{
  const code=norm(r[mkIdx['Course Code']]),name=norm(r[mkIdx['Course Name']]),level=norm(r[mkIdx['Jenjang']]),program=norm(r[mkIdx['Program Studi']]);
  if(!code||!name||!program)return;
  const key=courseKey(code,name);if(!mkMap.has(key))mkMap.set(key,[]);
  mkMap.get(key).push({level,program});
 });
 const bankIdx=Object.fromEntries(bank.headers.map((h,i)=>[h,i]));
 const bankComponents=[...new Set(bank.rows.slice(1).map(r=>norm(r[bankIdx['Komponen']])).filter(Boolean))]
  .filter(c=>!['ATT','FOD'].includes(c.toUpperCase()));
 const raw=[];
 const mappingProblems=new Map();
 dataBooks.forEach(book=>{
  const ix=Object.fromEntries(book.headers.map((h,i)=>[h,i]));
  const identityHeaders=new Set(['Periode','Binusian','Binusian ID','Student ID','Student Name','Jenjang','Academic Program','Program Description','Program Studi','Course Code','Course Name','Class Number','Class Number','Class Number','Class','Lecturer ID','Lecturer Name','Institution','Academic Career','Grade']);
  const componentHeaders=book.headers.filter(h=>!identityHeaders.has(h) && h.trim()!=='' && bankComponents.includes(h));
  // Keep other numeric score fields (for example FIN, Result, LAB) that are present in the raw data.
  book.headers.forEach(h=>{if(!identityHeaders.has(h) && h.trim()!=='' && !componentHeaders.includes(h) && (/^Rerata\s+/i.test(h)||['FIN','RESULT','LAB','ATT','FOD'].includes(h.toUpperCase())))componentHeaders.push(h)});
  book.rows.slice(1).forEach(r=>{
   if(!r.some(v=>v!==null&&v!==undefined&&String(v).trim()!==''))return;
   const code=norm(r[ix['Course Code']]),name=norm(r[ix['Course Name']]),level=norm(r[ix['Jenjang']]);
   const matches=mkMap.get(courseKey(code,name))||[];
   const levelMatches=matches.filter(x=>!x.level||x.level===level);
   const programs=[...new Set((levelMatches.length?levelMatches:matches).map(x=>x.program))];
   // Program Studi on List Mata Kuliah is the authoritative grouping reference.
   // Ambiguous/missing course mapping is not guessed from raw Data Nilai.
   const program=programs.length===1?programs[0]:'';
   if(!matches.length){
     const key=courseKey(code,name);
     if(!mappingProblems.has(key))mappingProblems.set(key,{message:`Mata kuliah tidak ditemukan pada List Mata Kuliah AoL: ${code} - ${name}`,count:0,periods:new Set(),rows:[]});
     const issue=mappingProblems.get(key);issue.count++;issue.periods.add(norm(r[ix['Periode']]));issue.rows.push(raw.length+2);
     return;
    }
   if(programs.length!==1){
     const key=courseKey(code,name)+'|'+matchText(level);
     if(!mappingProblems.has(key))mappingProblems.set(key,{message:`Program Studi tidak dapat ditentukan dari List Mata Kuliah AoL: ${code} - ${name} (Jenjang ${level})`,count:0,periods:new Set(),rows:[]});
     const issue=mappingProblems.get(key);issue.count++;issue.periods.add(norm(r[ix['Periode']]));issue.rows.push(raw.length+2);
     return;
    }
   const item={
    period:norm(r[ix['Periode']]),binusian:norm(r[ix['Binusian']]),program,
    level,code,name,student:norm(r[ix['Student ID']]),
    institution:ix['Institution']!==undefined?norm(r[ix['Institution']]):'',
    career:ix['Academic Career']!==undefined?norm(r[ix['Academic Career']]):'',
    components:{}
   };
   componentHeaders.forEach(c=>{item.components[c]=toNumber(r[ix[c]])});
   raw.push(item);
  });
 });
 if(mappingProblems.size){const details=[...mappingProblems.values()].map(x=>({message:`${x.message}. Ditemukan pada ${x.count} baris data; periode ${[...x.periods].filter(Boolean).join(', ')||'-'}; contoh nomor baris ${x.rows.slice(0,8).join(', ')}${x.rows.length>8?' dan seterusnya':''}.`,count:x.count}));throw new Error(details.map(x=>x.message).join(' '));}
 const components=[...new Set(raw.flatMap(x=>Object.keys(x.components)))];
 const groupKeys=['binusian','program','level','code','name'];
 const groups=new Map();
 raw.forEach(x=>{
  const key=[x.period,...groupKeys.map(k=>x[k])].join('\u001f');
  if(!groups.has(key))groups.set(key,{period:x.period,binusian:x.binusian,program:x.program,level:x.level,code:x.code,name:x.name,institution:x.institution,career:x.career,students:new Map()});
  const g=groups.get(key);
  if(!x.student)return;
  if(!g.students.has(x.student))g.students.set(x.student,{});
  const student=g.students.get(x.student);
  Object.entries(x.components).forEach(([c,v])=>{
   if(v===null)return;
   if(!student[c])student[c]=[];
   student[c].push(v);
  });
 });
 function makePeriodRow(g){
  const row={
   'Institution':g.institution,'Academic Career':g.career,'Periode Perkuliahan':g.period,
   'Binusian':g.binusian,'Program Studi':g.program,'Jenjang':g.level,
   'Course Code':g.code,'Course Name':g.name,'Jumlah Mahasiswa':g.students.size
  };
  components.forEach(c=>{
   const studentAverages=[...g.students.values()].map(s=>avg(s[c]||[])).filter(v=>v!==null);
   row['RATA² '+c.replace(/^Rerata\s*/i,'')]=avg(studentAverages);
  });
  return row;
 }
 const periodGroups=[...groups.values()];
 const periodRows=new Map(periodGroups.map(g=>[[...groupKeys.map(k=>g[k]),g.period].join('\u001f'),makePeriodRow(g)]));
 // Combined row: group the same course/program/cohort across periods.
 // Keep each combined row directly below the period rows for that same course grouping.
 const combinedMap=new Map();
 const combinedRows=new Map();
 periodGroups.forEach(g=>{
  const key=groupKeys.map(k=>g[k]).join('\u001f');
  if(!combinedMap.has(key))combinedMap.set(key,[]);
  combinedMap.get(key).push(g);
 });
 combinedMap.forEach((gs,key)=>{
  const periods=[...new Set(gs.map(g=>g.period).filter(Boolean))];
  if(periods.length<2)return;
  // Baris gabungan mengikuti template SER: rata-rata sederhana dari
  // nilai Pivot tiap periode. Jumlah mahasiswa dijumlahkan antarperiode.
  const first=gs[0];
  const combined={
   'Institution':first.institution,'Academic Career':first.career,
   'Periode Perkuliahan':periods.sort().join(';'),
   'Binusian':first.binusian,'Program Studi':first.program,'Jenjang':first.level,
   'Course Code':first.code,'Course Name':first.name,
   'Jumlah Mahasiswa':gs.reduce((total,g)=>total+g.students.size,0)
  };
  components.forEach(c=>{
   const field='RATA² '+c.replace(/^Rerata\s*/i,'');
   const periodValues=gs.map(g=>{
    const row=periodRows.get([...groupKeys.map(k=>g[k]),g.period].join('\u001f'));
    return row?row[field]:null;
   }).filter(v=>v!==null&&v!==undefined&&Number.isFinite(Number(v)));
   combined[field]=periodValues.length?avg(periodValues):null;
  });
  combinedRows.set(key,combined);
 });
 const output=[];
 const emitted=new Set();
 periodGroups.forEach(g=>{
  const key=groupKeys.map(k=>g[k]).join('\u001f');
  if(emitted.has(key))return;
  emitted.add(key);
  const sameCoursePeriods=periodGroups
   .filter(x=>groupKeys.every(k=>x[k]===g[k]))
   .sort((a,b)=>String(a.period).localeCompare(String(b.period),undefined,{numeric:true}));
  sameCoursePeriods.forEach(x=>{
   const rowKey=[...groupKeys.map(k=>x[k]),x.period].join('\u001f');
   if(periodRows.has(rowKey))output.push(periodRows.get(rowKey));
  });
  if(combinedRows.has(key))output.push(combinedRows.get(key));
 });
 return output;
}
function renderPivot(rows){
 lastPivotRows=rows;
 const host=document.getElementById('pivot');
 host.classList.remove('hidden');
 if(!rows.length){host.innerHTML='<p>Tidak ada baris data yang dapat dipivot.</p>';return}
 const cols=Object.keys(rows[0]);
 host.innerHTML='<div class="table-wrap"><table class="result-table"><thead><tr>'+cols.map(c=>'<th>'+esc(c)+'</th>').join('')+'</tr></thead><tbody>'+
 rows.slice(0,300).map(r=>'<tr>'+cols.map(c=>'<td>'+esc(r[c]===null||r[c]===undefined?'':typeof r[c]==='number'?(c==='Jumlah Mahasiswa'?String(Math.round(r[c])):r[c].toFixed(2)):r[c])+'</td>').join('')+'</tr>').join('')+
 '</tbody></table></div><p class="hint">Menampilkan maksimal 300 baris. File Excel memuat seluruh hasil Pivot.</p>';
 document.getElementById('pivotDownloadArea').classList.remove('hidden');
}

function retryUpload(){
 // Only clear files explicitly named in the validation errors. Keep all valid uploads.
 const issues=[...(step2Issues||[])].map(x=>String(x));
 const keys=['mk','nilai','bank'];
 const invalidKeys=new Set();
 keys.forEach(k=>{
  (state[k]||[]).forEach(file=>{
   if(issues.some(issue=>issue.includes(file.name)))invalidKeys.add(k);
  });
 });
 if(!invalidKeys.size){
  document.getElementById('s2').className='message bad';
  document.getElementById('s2').textContent='File yang perlu diperbaiki belum dapat ditentukan. Periksa tab Validasi Data untuk melihat nama file yang bermasalah.';
  document.querySelector('[data-tab="validation"]')?.click();
  return;
 }
 const inputs=[...invalidKeys].map(k=>document.getElementById(k)).filter(Boolean);
 invalidKeys.forEach(k=>{
  state[k]=[];
  const input=document.getElementById(k);if(input)input.value='';
  render(k);
 });
 resetAfterInputChange();
 document.getElementById('s2').className='message';
 const labels={mk:'List Mata Kuliah AoL',nilai:'Data Nilai Mentah',bank:'Bank Data LO'};
 document.getElementById('s2').textContent='Pilih file pengganti untuk: '+[...invalidKeys].map(k=>labels[k]).join(', ')+'. File lainnya tetap tersimpan.';
 document.querySelector('.section').scrollIntoView({behavior:'smooth',block:'start'});
 // Open the operating system file picker for the invalid upload field(s).
 if(inputs.length===1) inputs[0].click();
 else if(inputs.length>1) inputs[0].click();
}
let step2Summary=[],step2Issues=[],step2Warnings=[],step2Meta={};
function renderStep2Tabs(){
 const detail=document.getElementById('validationDetails');
 const analysis=document.getElementById('analysisTab');
 const validation=document.getElementById('validationTab');
 const meta=step2Meta||{};
 const metrics=[
  ['Total Baris',meta.totalRows??'-'],['Mahasiswa unik',meta.uniqueStudents??'-'],
  ['Mata kuliah',meta.courseCount??'-'],['Program studi',meta.programCount??'-'],
  ['Periode',meta.periods||'-'],['Jumlah kolom',meta.columnCount??'-'],['Kolom nilai',meta.scoreCount??'-']
 ];
 const requiredNames=required.nilai;
 const requiredHtml=requiredNames.map((name,i)=>`<div class="required-item"><span>${i+1}. ${esc(name)}</span><span class="status-pill ${meta.missingHeaders?.includes(name)?'missing':''}">${meta.missingHeaders?.includes(name)?'Tidak ada':'Ada'}</span></div>`).join('');
 const scoreHtml=(meta.scoreColumns||[]).map(x=>`<span class="score-tag">${esc(x)}</span>`).join('');
 analysis.innerHTML=`<div class="step2-shell">
  <div class="step2-metrics">${metrics.map(([k,v])=>`<div><span class="metric">${esc(k)}</span><b>${esc(v)}</b></div>`).join('')}</div>
  <div class="required-title">14 Kolom Wajib <span class="metric">Status kolom ditemukan di file. Pengecekan isi kolom ada di tab Validasi Data.</span></div>
  <div class="required-grid">${requiredHtml}</div>
  <div class="required-title">Komponen nilai terdeteksi (dinamis)</div>
  <div class="score-tags">${scoreHtml||'<span class="score-tag">Belum terdeteksi</span>'}</div>
  <div class="validation-block"><b>Ringkasan analisa (read-only)</b><ul>${step2Summary.map(x=>`<li>${esc(x)}</li>`).join('')}</ul></div>
 </div>`;
 let content='';
 if(step2Issues.length){
  content=`<div class="issue-card"><b>${step2Issues.length} masalah validasi ditemukan.</b> Pivot belum bisa dijalankan sampai kesalahan diperbaiki.</div>
  <div class="validation-block"><b>Detail kesalahan</b><ul>${step2Issues.map(x=>`<li>${esc(x)}</li>`).join('')}</ul></div>`;
 }else content='<div class="validation-block"><b class="validation-ok">Validasi berhasil: tidak ditemukan kesalahan.</b></div>';
 if(step2Warnings.length)content+=`<div class="validation-block"><b>Peringatan</b><ul>${step2Warnings.map(x=>`<li>${esc(x)}</li>`).join('')}</ul></div>`;
 validation.innerHTML=content;
 detail.classList.remove('hidden');
}
document.addEventListener('click',e=>{
 const btn=e.target.closest('[data-tab]');if(!btn)return;
 const key=btn.dataset.tab;
 document.querySelectorAll('.analysis-tabs button').forEach(b=>b.classList.toggle('active',b===btn));
 document.getElementById('analysisTab').classList.toggle('active',key==='analysis');
 document.getElementById('validationTab').classList.toggle('active',key==='validation');
});
document.getElementById('validate').onclick=async()=>{
 const s2=document.getElementById('s2'),detail=document.getElementById('validationDetails');detail.classList.add('hidden');
 if(state.mk.length!==1||!state.nilai.length||state.bank.length!==1){s2.className='message bad';s2.innerHTML='Unggahan belum lengkap: pilih satu file List Mata Kuliah, satu file Data Nilai, dan satu file Bank Data.<br><button class="retry-upload" onclick="retryUpload()">Unggah Ulang</button>';return}
 s2.className='message';s2.textContent='Memeriksa struktur header dan kelengkapan data…';
 try{
  const books={mk:await loadBook(state.mk[0]),nilai:[],bank:await loadBook(state.bank[0])};for(const f of state.nilai)books.nilai.push(await loadBook(f));
  const issues=[],warnings=[],summary=[];
  for(const k of ['mk','bank']){const miss=missingHeaders(books[k],required[k]);if(miss.length)issues.push(`${labels[k]} (${books[k].file.name}): header wajib tidak ditemukan: ${miss.join(', ')}`);summary.push(`${labels[k]}: ${books[k].headers.length} kolom header terbaca.`)}
  books.nilai.forEach(b=>{const miss=missingHeaders(b,required.nilai);if(miss.length)issues.push(`${labels.nilai} (${b.file.name}): header wajib tidak ditemukan: ${miss.join(', ')}`);summary.push(`${labels.nilai} (${b.file.name}): ${b.headers.length} kolom header terbaca.`)});
  // Bank Data LO columns are dynamic; at least one LO column must be present.
  const loHeaders=books.bank.headers.filter(h=>/^LO[- ]?\d+$/i.test(h));if(!loHeaders.length)issues.push('Bank Data LO: tidak ditemukan kolom mapping LO (contoh: LO-1, LO-2).');
  // Required identity fields that must not be blank in raw data.
  const bankIdx=Object.fromEntries(books.bank.headers.map((h,i)=>[h,i]));
  const blankFields=['Student ID','Course Code','Course Name','Class Number','Class','Lecturer ID','Lecturer Name'];
  books.nilai.forEach(b=>{const index=Object.fromEntries(b.headers.map((h,i)=>[h,i]));b.rows.slice(1).forEach((r,ri)=>blankFields.forEach(field=>{if(index[field]!==undefined&&!nonempty(r[index[field]]))issues.push(`${b.file.name}: ${field} kosong pada baris ${ri+2}.`)}))});
   // Score components are only required when at least one student with the same period and Course Code has a value.
   // If the entire component is blank for that course/class, it is not an error. Numeric 0 is valid.
   const bankComponentNames=[...new Set(books.bank.rows.slice(1).map(r=>norm(r[bankIdx['Komponen']])).filter(Boolean))];
   const scoreFieldNames=[...new Set([
    ...bankComponentNames,
    ...books.nilai.flatMap(b=>b.headers.filter(h=>/^(ATT|FOD|LPS\d*|Rerata LPS|LPRP|LPRT\.?\d*|Rerata LPRT|LTS\d*|Rerata LTS|LAB|PAS\d*|Rerata PAS|QIZ|QZ\d*|Rerata QIZ|TAS\d*|Rerata TAS|FIN|Result|Grade)$/i.test(h.trim())))
   ])].filter(h=>!['ATT','FOD'].includes(h.toUpperCase()));
   const blankScoreIssues=new Map();
   books.nilai.forEach(b=>{
    const index=Object.fromEntries(b.headers.map((h,i)=>[h,i]));
    const fields=scoreFieldNames.filter(h=>index[h]!==undefined);
    const groups=new Map();
    b.rows.slice(1).forEach((r,ri)=>{
     if(!r.some(v=>nonempty(v)))return;
     const period=norm(r[index['Periode']]),code=norm(r[index['Course Code']]),name=norm(r[index['Course Name']]);
     const groupKey=[period,code,name].join('\u001f');
     if(!groups.has(groupKey))groups.set(groupKey,{period,code,name,rows:[]});
     groups.get(groupKey).rows.push({row:r,rowNumber:ri+2});
    });
    groups.forEach(group=>{
     fields.forEach(field=>{
      const filled=group.rows.filter(x=>nonempty(x.row[index[field]]));
      // No value anywhere in this period/course-code/component: this component is not used here.
      if(!filled.length)return;
      group.rows.filter(x=>!nonempty(x.row[index[field]])).forEach(x=>{
       const key=[field,group.period,group.code,group.name,b.file.name].join('\u001f');
       if(!blankScoreIssues.has(key))blankScoreIssues.set(key,{field,file:b.file.name,period:group.period,code:group.code,name:group.name,count:0,rows:[]});
       const issue=blankScoreIssues.get(key);issue.count++;if(issue.rows.length<8)issue.rows.push(x.rowNumber);
      });
     });
    });
   });
   blankScoreIssues.forEach(x=>issues.push(`${x.file}: komponen nilai "${x.field}" kosong pada ${x.count} baris untuk Course Code ${x.code} (${x.name}), periode ${x.period} (contoh baris ${x.rows.join(', ')}${x.count>x.rows.length?', dan seterusnya':''}). Komponen yang kosong untuk seluruh Course Code pada periode tersebut tidak dianggap kesalahan; nilai 0 tetap valid.`));
  // Validate list course key rows and Bank Data course keys/component/weight presence.
  const checkRows=(book,fields,label)=>{const idx=Object.fromEntries(book.headers.map((h,i)=>[h,i]));book.rows.slice(1).forEach((r,ri)=>fields.forEach(f=>{if(idx[f]!==undefined&&!nonempty(r[idx[f]]))issues.push(`${label} (${book.file.name}): ${f} kosong pada baris ${ri+2}.`)}))};
  checkRows(books.mk,['Program Studi','Course Code','Course Name','Jenjang'],'List Mata Kuliah');
  checkRows(books.bank,['Course Code','Course Name','Komponen','Bobot'],'Bank Data LO');
  // Compare component headers to bank component names, excluding ATT/FOD per handoff rules.
  const valueHeaders=new Set(books.nilai.flatMap(b=>b.headers));const componentSet=new Set(books.bank.rows.slice(1).map(r=>String(r[bankIdx['Komponen']]??'').trim()).filter(Boolean));
  componentSet.forEach(c=>{if(!valueHeaders.has(c)&&!['ATT','FOD'].includes(c.toUpperCase()))warnings.push(`Komponen Bank Data "${c}" tidak ditemukan sebagai header pada Data Nilai.`)});
  const rawBooks=books.nilai;
  const rawRows=rawBooks.flatMap(b=>b.rows.slice(1).filter(r=>r.some(v=>nonempty(v))));
  const allHeaders=rawBooks.flatMap(b=>b.headers);
  const studentSet=new Set(),courseSet=new Set(),programSet=new Set(),periodSet=new Set();
  rawBooks.forEach(b=>{
   const ix=Object.fromEntries(b.headers.map((h,i)=>[h,i]));
   b.rows.slice(1).forEach(r=>{
    if(!r.some(v=>nonempty(v)))return;
    if(ix['Student ID']!==undefined&&nonempty(r[ix['Student ID']]))studentSet.add(norm(r[ix['Student ID']]));
    if(ix['Course Code']!==undefined&&ix['Course Name']!==undefined)courseSet.add(courseKey(r[ix['Course Code']],r[ix['Course Name']]));
    if(ix['Program Description']!==undefined&&nonempty(r[ix['Program Description']]))programSet.add(norm(r[ix['Program Description']]));
    if(ix['Periode']!==undefined&&nonempty(r[ix['Periode']]))periodSet.add(norm(r[ix['Periode']]));
   });
  });
  const scoreColumns=[...new Set(allHeaders.filter(h=>h&&!required.nilai.includes(h)&&(/^(ATT$|FOD$|LPS\d*$|Rerata\\s+LPS$|LPRP$|LPRT\.?\d*$|Rerata\\s+LPRT$|LTS\d*$|Rerata\\s+LTS$|LAB$|PAS\d*$|Rerata\\s+PAS$|QIZ$|QZ\d*$|Rerata\\s+QIZ$|TAS\d*$|Rerata\\s+TAS$|FIN$|RESULT$|GRADE$)/i.test(h))))];
  const missingRaw=[...new Set(rawBooks.flatMap(b=>missingHeaders(b,required.nilai)))];
  step2Meta={totalRows:rawRows.length,uniqueStudents:studentSet.size,courseCount:courseSet.size,programCount:programSet.size,periods:[...periodSet].sort().join(', '),columnCount:[...new Set(allHeaders)].length,scoreCount:scoreColumns.length,scoreColumns,missingHeaders:missingRaw};
  step2Summary=summary.slice();step2Issues=issues.slice();step2Warnings=warnings.slice();
  renderStep2Tabs();lastReport=[['Kategori','Detail'],...summary.map(x=>['Ringkasan',x]),...issues.map(x=>['Kesalahan',x]),...warnings.map(x=>['Peringatan',x])];
  if(issues.length){s2.className='message bad';s2.innerHTML=`Validasi gagal: ditemukan ${issues.length} kesalahan. Perbaiki data lalu unggah ulang.<br><button class="retry-upload" onclick="retryUpload()">Unggah Ulang</button>`;document.getElementById('s3').textContent='Pivot tidak dapat dijalankan karena validasi belum berhasil.'}
  else{
   validatedBooks=books;
   s2.className='message good';
   s2.textContent='Validasi struktur berhasil. Data siap diproses. Periksa hasil analisa dan validasi sebelum memulai Pivot.';
   document.getElementById('s3').className='message wait';
   document.getElementById('s3').textContent='Validasi berhasil. Tekan tombol Mulai Pivot untuk menghitung dan menampilkan hasil Pivot.';
   document.getElementById('b3').textContent='Siap Diproses';document.getElementById('b3').className='badge';
   document.getElementById('pivotStartArea').classList.remove('hidden');
   document.getElementById('pivot').classList.add('hidden');
   document.getElementById('pivotDownloadArea').classList.add('hidden');
   document.getElementById('downloadArea').classList.remove('hidden');
  }
 }catch(e){
  s2.className='message bad';s2.innerHTML='Validasi gagal: ditemukan kesalahan. Perbaiki data lalu unggah ulang.<br><button class="retry-upload" onclick="retryUpload()">Unggah Ulang</button>';
  step2Issues=[...step2Issues,e.message||'Terjadi kesalahan saat analisa dan validasi.'];
  renderStep2Tabs();
  document.querySelector('[data-tab="validation"]').click();
  lastReport=[['Kategori','Detail'],...step2Summary.map(x=>['Ringkasan',x]),...step2Issues.map(x=>['Kesalahan',x]),...step2Warnings.map(x=>['Peringatan',x])];
  document.getElementById('s3').textContent='Pivot tidak dapat dijalankan karena validasi belum berhasil.';
 }
};
document.getElementById('startPivot').onclick=()=>{
 if(!validatedBooks){
  document.getElementById('s3').className='message bad';
  document.getElementById('s3').textContent='Jalankan Analisa dan Validasi di Step 2 terlebih dahulu.';
  return;
 }
 const s3=document.getElementById('s3');
 try{
  s3.className='message';s3.textContent='Sedang menghitung Pivot berdasarkan Student ID unik…';
  const pivotRows=buildPivot(validatedBooks);renderPivot(pivotRows);
  s3.className='message good';
  s3.textContent=`Pivot berhasil dihitung: ${pivotRows.length} baris. Program Studi mengacu pada List Mata Kuliah; mahasiswa didistinct berdasarkan Student ID dan nilai gabungan dihitung dari seluruh mahasiswa unik.`;
  document.getElementById('b3').textContent='Selesai';document.getElementById('b3').className='badge done';
  document.getElementById('pivot').classList.remove('hidden');
  document.getElementById('pivotDownloadArea').classList.remove('hidden');
  document.getElementById('continueLOArea').classList.remove('hidden');
  s3.scrollIntoView({behavior:'smooth',block:'start'});
 }catch(e){
  s3.className='message bad';s3.textContent='Pivot gagal diproses. Periksa kembali data yang telah divalidasi.';
  step2Issues=[...step2Issues,e.message||'Terjadi kesalahan saat menghitung Pivot.'];
  renderStep2Tabs();
 }
};
document.getElementById('reset').onclick=()=>{['mk','nilai','bank'].forEach(k=>{state[k]=[];render(k)});resetAfterInputChange();document.getElementById('s2').textContent='Unggah ketiga jenis file di Step 1 untuk memulai analisa.'};

function loTruth(value){
 const v=String(value??'').trim().toUpperCase();
 return ['1','TRUE','YES','Y','✓','✔','V','X'].includes(v);
}
function renderLOMapping(){
 if(!validatedBooks||!lastPivotRows.length)return;
 const bank=validatedBooks.bank, headers=bank.headers;
 const courses=[],seen=new Set();
 lastPivotRows.forEach(r=>{
  const code=String(r['Course Code']??'').trim(),name=String(r['Course Name']??'').trim();
  const key=courseKey(code,name);
  if(code&&name&&!seen.has(key)){seen.add(key);courses.push({key,code,name});}
 });
 const select=document.getElementById('loCourseSelect');
 const previous=select.value;
 select.innerHTML='<option value="">Pilih Course Code dan Course Name</option>'+courses.map(c=>`<option value="${esc(c.key)}">${esc(c.code)} – ${esc(c.name)}</option>`).join('');
 if(previous&&courses.some(c=>c.key===previous))select.value=previous;
 else if(courses.length)select.value=courses[0].key;
 drawLOMappingTable();
}
function drawLOMappingTable(){
 if(!validatedBooks)return;
 const bank=validatedBooks.bank,headers=bank.headers;
 const idx=Object.fromEntries(headers.map((h,i)=>[h,i]));
 const selected=document.getElementById('loCourseSelect').value;
 if(!selected){document.getElementById('loMappingTable').innerHTML='<p class="lo-muted">Pilih mata kuliah untuk melihat mapping LO.</p>';return;}
 const selectedOption=document.getElementById('loCourseSelect').selectedOptions[0];
 const courseLabel=selectedOption?.textContent||selected;
 const rows=bank.rows.slice(1).filter(r=>courseKey(r[idx['Course Code']],r[idx['Course Name']])===selected&&String(r[idx['Komponen']]??'').trim()!=='');
 const calculateButton=document.getElementById('calculateAttainment');
 if(!rows.length){
  document.getElementById('loMappingTable').innerHTML=`<div class="lo-missing-message">Mapping untuk <strong>${esc(courseLabel)}</strong> tidak ditemukan di Bank Data. Mapping tidak dibuat otomatis, jadi Attainment mata kuliah ini belum bisa dihitung. Periksa Course Code dan Course Name di Bank Data.</div>`;
  calculateButton.disabled=false;
  document.getElementById('attainmentResults').classList.add('hidden');
  document.getElementById('attainmentResults').innerHTML='';document.getElementById('showChartArea').classList.add('hidden');document.getElementById('chartResults').innerHTML='';
  document.getElementById('s5').className='message';
  document.getElementById('s5').textContent='Attainment tidak tersedia: mapping belum ada.';
  document.getElementById('b5').textContent='Belum tersedia';document.getElementById('b5').className='badge';
  document.getElementById('showChartArea').classList.add('hidden');document.getElementById('chartActionArea').classList.remove('hidden');
  document.getElementById('chartResults').innerHTML='';
  document.getElementById('s6').className='message';
  document.getElementById('s6').textContent='Chart tidak tersedia: mapping belum ada.';
  document.getElementById('b6').textContent='Belum tersedia';document.getElementById('b6').className='badge';
  return;
 }
 calculateButton.disabled=false;
 const loHeadersAll=headers.filter(h=>/^LO[- ]?\d+$/i.test(h));
 const loHeaders=loHeadersAll.filter(h=>rows.some(r=>loTruth(r[idx[h]])));
 // Binusian diambil dari hasil Pivot (yang bersumber dari Data Nilai),
 // bukan dari Bank Data LO karena Bank Data hanya menyimpan bobot dan mapping komponen.
 const binusianValues=[...new Set(lastPivotRows
  .filter(p=>String(p['Course Code']??'').trim()===String(rows[0][idx['Course Code']]??'').trim()
   &&String(p['Course Name']??'').trim()===String(rows[0][idx['Course Name']]??'').trim())
  .map(p=>String(p['Binusian']??'').trim()).filter(Boolean))]
  .sort((a,b)=>a.localeCompare(b,undefined,{numeric:true}));
 const displayBinusian=binusianValues.length?binusianValues:['-'];
 const body=displayBinusian.flatMap(binusian=>rows.map(r=>{
  const comp=String(r[idx['Komponen']]??'').trim(),excluded=['ATT','FOD'].includes(comp.toUpperCase());
  const weight=r[idx['Bobot']];
  const weightNumber=typeof weight==='number'?weight:Number(String(weight??'').replace('%','').replace(',','.').trim());
  const weightDisplay=excluded?'—':(weight===undefined||weight===null||String(weight).trim()===''?'—':
   (Number.isFinite(weightNumber)?(String(weight).includes('%')?weightNumber+'%':(weightNumber<=1?weightNumber*100:weightNumber)+'%'):String(weight)));
  const mapped=loHeaders.some(h=>loTruth(r[idx[h]]));
  const cells=loHeaders.map(h=>`<td class="center">${excluded?'<span class="lo-muted">—</span>':`<input type="checkbox" ${loTruth(r[idx[h]])?'checked':''} disabled aria-label="${esc(h)}">`}</td>`).join('');
  return `<tr><td>${esc(binusian)}</td><td>${esc(comp)}</td><td>${esc(weightDisplay)}</td>${cells}<td><span class="lo-status">${excluded?'Tidak dihitung dalam attainment':mapped?'Ditemukan':'Belum dimapping'}</span></td></tr>`;
 })).join('');
 document.getElementById('loMappingTable').innerHTML=`<div class="lo-table-wrap"><table class="lo-table"><thead><tr><th>Binusian</th><th>Komponen</th><th>Bobot</th>${loHeaders.map(h=>`<th class="center">${esc(h)}</th>`).join('')}<th>Status Mapping</th></tr></thead><tbody>${body}</tbody></table></div>`;
}
document.getElementById('continueLO').onclick=()=>{
 if(!lastPivotRows.length)return;
 const s4=document.getElementById('s4');
 s4.className='message good';
 s4.textContent='Pilih mata kuliah untuk melihat Learning Outcome Mapping dari Bank Data LO.';
 document.getElementById('b4').textContent='Siap Diproses';
 document.getElementById('b4').className='badge done';
 document.getElementById('loMappingArea').classList.remove('hidden');
 renderLOMapping();
 document.querySelectorAll('.section')[4].scrollIntoView({behavior:'smooth',block:'start'});
};
document.getElementById('loCourseSelect').addEventListener('change',drawLOMappingTable);

function componentPivotField(component){
 const c=String(component||'').trim().toUpperCase();
 const aliases={
  'PERSONAL ASSIGNMENT':'PAS','PAS':'PAS','RERATA PAS':'PAS',
  'TEAM ASSIGNMENT':'TAS','TAS':'TAS','RERATA TAS':'TAS',
  'QUIZ':'QIZ','QUIZ (QIZ)':'QIZ','QIZ':'QIZ','RERATA QIZ':'QIZ','RERATA QUIZ':'QIZ',
  'FINAL EXAM':'FIN','FINAL EXAMINATION':'FIN','FIN':'FIN','RERATA FIN':'FIN',
  'LPS':'LPS','RERATA LPS':'LPS','LTS':'LTS','RERATA LTS':'LTS',
  'LPRT':'LPRT','RERATA LPRT':'LPRT','LPRP':'LPRP','RERATA LPRP':'LPRP'
 };
 const key=aliases[c]||c;
 return 'RATA² '+key;
}
function calcAttainmentForCourse(courseKeyValue){
 const bank=validatedBooks.bank, h=bank.headers, ix=Object.fromEntries(h.map((x,i)=>[x,i]));
 const mapping=bank.rows.slice(1).filter(r=>courseKey(r[ix['Course Code']],r[ix['Course Name']])===courseKeyValue&&String(r[ix['Komponen']]??'').trim()!=='');
 if(!mapping.length)throw new Error('Mapping mata kuliah ini tidak ditemukan di Bank Data LO. Attainment tidak dapat dihitung.');
 const loHeaders=h.filter(x=>/^LO[- ]?\d+$/i.test(x)&&mapping.some(r=>loTruth(r[ix[x]])));
 const pivot=lastPivotRows.filter(r=>courseKey(r['Course Code'],r['Course Name'])===courseKeyValue);
 const eligible=mapping.filter(r=>!['ATT','FOD','ATTENDANCE','DISCUSSION FORUM ACTIVITY'].includes(String(r[ix['Komponen']]||'').trim().toUpperCase()));
 const results=pivot.map(p=>{
  const loValues={};
  loHeaders.forEach(lo=>{
   let numerator=0,denominator=0;
   eligible.forEach(m=>{
    if(!loTruth(m[ix[lo]]))return;
    const field=componentPivotField(m[ix['Komponen']]);
    const value=Number(p[field]);
    let w=m[ix['Bobot']];
    w=typeof w==='number'?w:Number(String(w??'').replace('%','').replace(',','.').trim());
    if(Number.isFinite(value)&&Number.isFinite(w)&&w>0){numerator+=value*w;denominator+=w;}
   });
   loValues[lo]=denominator?numerator/denominator:null;
  });
  const vals=loHeaders.map(x=>loValues[x]).filter(x=>Number.isFinite(x));
  const overall=vals.length?vals.reduce((a,b)=>a+b,0)/vals.length:null;
  return {period:String(p['Periode Perkuliahan']),loValues,overall,program:p['Program Studi'],binusian:p['Binusian'],level:p['Jenjang'],students:p['Jumlah Mahasiswa']};
 });
 return {loHeaders,results};
}
const PAGE_COURSE_COUNT=2;
const coursePageState={attainment:0,chart:0};
function paginateCourseCards(hostId,paginationId,stateKey){
 const host=document.getElementById(hostId),bar=document.getElementById(paginationId);
 const cards=[...host.children].filter(el=>el.classList.contains(stateKey==='attainment'?'attainment-course':'chart-course'));
 const total=cards.length,pages=Math.max(1,Math.ceil(total/PAGE_COURSE_COUNT));
 coursePageState[stateKey]=Math.min(Math.max(0,coursePageState[stateKey]),pages-1);
 const start=coursePageState[stateKey]*PAGE_COURSE_COUNT,end=Math.min(start+PAGE_COURSE_COUNT,total);
 cards.forEach((card,i)=>card.style.display=(i>=start&&i<end)?'':'none');
 if(total<=PAGE_COURSE_COUNT){bar.classList.add('hidden');bar.innerHTML='';return;}
 bar.classList.remove('hidden');
 bar.innerHTML=`<span>Menampilkan ${end-start} dari ${total} ${stateKey==='attainment'?'mata kuliah':'chart'} (urutan ${start+1}–${end})</span><div class="page-actions"><button type="button" data-page-prev ${coursePageState[stateKey]===0?'disabled':''}>Sebelumnya</button><button type="button" data-page-next ${coursePageState[stateKey]>=pages-1?'disabled':''}>Lihat Selanjutnya</button></div>`;
 bar.querySelector('[data-page-prev]')?.addEventListener('click',()=>{coursePageState[stateKey]--;paginateCourseCards(hostId,paginationId,stateKey);});
 bar.querySelector('[data-page-next]')?.addEventListener('click',()=>{coursePageState[stateKey]++;paginateCourseCards(hostId,paginationId,stateKey);});
}
function renderAttainment(){
 const select=document.getElementById('loCourseSelect');
 const course=select.value;
 const courseLabel=select.options[select.selectedIndex]?.textContent||course;
 const {loHeaders,results}=calcAttainmentForCourse(course);
 const host=document.getElementById('attainmentResults');
 if(!results.length){host.innerHTML='<p>Data Pivot untuk mata kuliah ini tidak ditemukan.</p>';return;}
 const groups=new Map();
 results.forEach(r=>{
  const k=[r.program,r.level,r.binusian].join('|');
  if(!groups.has(k))groups.set(k,[]);
  groups.get(k).push(r);
 });
 host.innerHTML=[...groups.values()].map(rows=>{
  const first=rows[0];
  const periodRank=period=>{const p=String(period).replace(/\s/g,'');return p==='2421'?0:p==='2422'?1:(p==='2421;2422'||p==='2421:2422'||p==='2421+2422'||p==='2421,2422')?2:3;};
  const sorted=rows.sort((a,b)=>periodRank(a.period)-periodRank(b.period)||String(a.period).localeCompare(String(b.period),undefined,{numeric:true}));
  const tableRows=sorted.map(r=>{const p=String(r.period).replace(/\s/g,'');const label=(p==='2421;2422'||p==='2421:2422'||p==='2421+2422'||p==='2421,2422')?'2421:2422':r.period;return `<tr><td>${esc(label)}</td>${loHeaders.map(lo=>`<td>${r.loValues[lo]===null?'—':r.loValues[lo].toFixed(2).replace('.',',')}</td>`).join('')}<td>${r.overall===null?'—':r.overall.toFixed(2).replace('.',',')}</td><td>75</td></tr>`;}).join('');
  return `<div class="attainment-course"><h3>${esc(courseLabel)}</h3><div class="attainment-meta">${esc(first.program)} · ${esc(first.level)} · Binusian ${esc(first.binusian)}</div><div class="table-wrap"><table class="result-table"><thead><tr><th>Periode</th>${loHeaders.map(lo=>`<th>${esc(lo.replace(/[- ]/,'-'))}</th>`).join('')}<th>Attainment</th><th>Limit</th></tr></thead><tbody>${tableRows}</tbody></table></div></div>`;
 }).join('');
 host.classList.remove('hidden');
 coursePageState.attainment=0;paginateCourseCards('attainmentResults','attainmentPagination','attainment');
 document.getElementById('showChartArea').classList.add('hidden');document.getElementById('chartActionArea').classList.remove('hidden');
 document.getElementById('chartResults').innerHTML='';
 document.getElementById('s5').className='message good';
 document.getElementById('s5').textContent='Attainment berhasil dihitung berdasarkan mapping LO dan bobot dari Bank Data.';
 document.getElementById('b5').textContent='Selesai';document.getElementById('b5').className='badge done';
 document.getElementById('s6').className='message wait';document.getElementById('s6').textContent='Klik Tampilkan Chart untuk melihat perbandingan attainment gabungan dengan limit.';
 document.getElementById('b6').textContent='Siap Diproses';document.getElementById('b6').className='badge';document.getElementById('s7').className='message good';document.getElementById('s7').textContent='Output siap diunduh.';document.getElementById('b7').textContent='Siap Diunduh';document.getElementById('b7').className='badge done';document.getElementById('downloadArea').classList.remove('hidden');
}
function buildAttainmentChart(title, loHeaders, values){
 const valid=loHeaders.map(lo=>({lo,value:values[lo]})).filter(x=>Number.isFinite(x.value));
 if(!valid.length)return '';
 const minValue=Math.min(...valid.map(x=>x.value),75);
 const yMin=Math.max(0,Math.min(55,Math.floor((minValue-5)/5)*5));
 const yMax=100, W=Math.max(640,valid.length*125+150), H=450;
 // Sisakan ruang khusus di kiri dan bawah agar judul sumbu berada di luar area plot.
 const left=92,right=24,top=28,bottom=112,plotW=W-left-right,plotH=H-top-bottom;
 const y=v=>top+(yMax-v)/(yMax-yMin)*plotH;
 const ticks=[];for(let t=Math.ceil(yMin/5)*5;t<=100;t+=10)ticks.push(t);if(!ticks.includes(100))ticks.push(100);
 const step=plotW/valid.length,barW=Math.min(34,step*.24),gap=7;
 let svg=`<svg class="chart-svg" viewBox="0 0 ${W} ${H}" role="img" aria-label="Chart attainment gabungan dan limit untuk ${esc(title)}">`;
 ticks.forEach(t=>{const yy=y(t);svg+=`<line x1="${left}" y1="${yy}" x2="${W-right}" y2="${yy}" stroke="#c7ceda" stroke-dasharray="3 3"/><text class="chart-tick" x="${left-10}" y="${yy+4}" text-anchor="end">${t}</text>`;});
 svg+=`<line x1="${left}" y1="${top}" x2="${left}" y2="${top+plotH}" stroke="#64748b"/><line x1="${left}" y1="${top+plotH}" x2="${W-right}" y2="${top+plotH}" stroke="#64748b"/>`;
 valid.forEach((item,i)=>{const cx=left+step*(i+.5), ax=cx-barW-gap/2, lx=cx+gap/2;const ay=y(item.value),ly=y(75),base=y(yMin);const ah=Math.max(0,base-ay),lh=Math.max(0,base-ly);svg+=`<rect x="${ax}" y="${ay}" width="${barW}" height="${ah}" rx="2" fill="#6f91b4"/><rect x="${lx}" y="${ly}" width="${barW}" height="${lh}" rx="2" fill="#f0a04b"/><text class="chart-bar-value" x="${ax+barW/2}" y="${Math.max(top+12,ay-7)}" text-anchor="middle">${item.value.toFixed(1).replace('.',',')}</text><text class="chart-bar-value" x="${lx+barW/2}" y="${Math.max(top+12,ly-7)}" text-anchor="middle">75</text><text class="chart-x-label" x="${cx}" y="${top+plotH+23}" text-anchor="middle">${esc(item.lo.replace(/[- ]/,'-'))}</text>`;});
 const legendY=H-42;svg+=`<rect x="${left+30}" y="${legendY-10}" width="12" height="12" fill="#6f91b4"/><text class="chart-legend" x="${left+48}" y="${legendY}">LO Attainment (Gabungan)</text><rect x="${left+245}" y="${legendY-10}" width="12" height="12" fill="#f0a04b"/><text class="chart-legend" x="${left+263}" y="${legendY}">Limit</text><text class="chart-axis-label" x="${W/2}" y="${H-7}" text-anchor="middle">LO</text><text class="chart-axis-label" transform="translate(22 ${top+plotH/2}) rotate(-90)" text-anchor="middle">Attainment</text></svg>`;
 return `<div class="chart-course"><h3>${esc(title)}</h3>${svg}</div>`;
}
function showAttainmentCharts(){
 const host=document.getElementById('chartResults');
 const cards=[...document.querySelectorAll('#attainmentResults .attainment-course')];
 if(!cards.length){document.getElementById('s6').className='message';document.getElementById('s6').textContent='Chart tidak tersedia: mapping belum ada.';document.getElementById('b6').textContent='Belum tersedia';document.getElementById('b6').className='badge';host.innerHTML='';return;}
 const charts=[];
 cards.forEach(card=>{
  const table=card.querySelector('table');if(!table)return;
  const headers=[...table.querySelectorAll('thead th')].map(th=>th.textContent.trim());
  const loHeaders=headers.filter(h=>/^LO[- ]?\d+$/i.test(h));
  const rows=[...table.querySelectorAll('tbody tr')];
  const combined=rows.find(row=>/^2421\s*[:;+]\s*2422$/.test(row.cells[0]?.textContent.trim()));
  if(!combined)return;
  const values={};loHeaders.forEach(lo=>{const idx=headers.indexOf(lo);const raw=combined.cells[idx]?.textContent.trim().replace(',','.');values[lo]=raw&&raw!=='—'?Number(raw):null;});
  const title=card.querySelector('h3')?.textContent||'Attainment';
  charts.push(buildAttainmentChart(title,loHeaders,values));
 });
 host.innerHTML=charts.filter(Boolean).join('')||'';
 coursePageState.chart=0;paginateCourseCards('chartResults','chartPagination','chart');
 if(!host.innerHTML){document.getElementById('s6').className='message';document.getElementById('s6').textContent='Chart tidak tersedia: mapping atau nilai attainment gabungan 2421:2422 belum ada.';document.getElementById('b6').textContent='Belum tersedia';document.getElementById('b6').className='badge';document.getElementById('chartDownloadArea').classList.add('hidden');document.getElementById('chartActionArea').classList.remove('hidden');return;}
 document.getElementById('s6').className='message good';document.getElementById('s6').textContent='Chart berhasil ditampilkan menggunakan nilai attainment gabungan 2421:2422.';
 document.getElementById('b6').textContent='Selesai';document.getElementById('b6').className='badge done';document.getElementById('chartDownloadArea').classList.remove('hidden');document.getElementById('chartActionArea').classList.add('hidden');document.getElementById('s7').className='message good';document.getElementById('s7').textContent='Seluruh output tersedia untuk diunduh.';document.getElementById('b7').textContent='Siap Diunduh';document.getElementById('b7').className='badge done';document.getElementById('downloadArea').classList.remove('hidden');
 document.getElementById('s6').scrollIntoView({behavior:'smooth',block:'center'});
}
function downloadBlob(blob, filename){const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=filename;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1200);}
function getAttainmentExportRows(){
 const loSet=new Set();
 const records=[];
 const toNumber=value=>{const clean=String(value??'').trim().replace(/\./g,'').replace(',','.');const n=Number(clean);return clean!==''&&Number.isFinite(n)?n:(value??'');};
 document.querySelectorAll('#attainmentResults .attainment-course').forEach(card=>{
  const title=card.querySelector('h3')?.textContent.trim()||'';
  const meta=card.querySelector('.attainment-meta')?.textContent.trim()||'';
  const table=card.querySelector('table');if(!table)return;
  const headers=[...table.querySelectorAll('thead th')].map(x=>x.textContent.trim());
  const loHeaders=headers.filter(h=>/^LO[- ]?\d+$/i.test(h));loHeaders.forEach(h=>loSet.add(h.replace(/\s+/g,'-')));
  [...table.querySelectorAll('tbody tr')].forEach(tr=>{
   const vals=[...tr.cells].map(td=>td.textContent.trim());
   const item={course:title,program:meta,period:vals[0]||''};
   loHeaders.forEach((h,i)=>item[h.replace(/\s+/g,'-')]=toNumber(vals[i+1]));
   const offset=1+loHeaders.length;
   item.attainment=toNumber(vals[offset]??'');item.limit=toNumber(vals[offset+1]??'');
   records.push(item);
  });
 });
 const loHeaders=[...loSet].sort((a,b)=>Number(a.match(/\d+/)?.[0]||0)-Number(b.match(/\d+/)?.[0]||0));
 const headers=['Course','Program / Jenjang / Binusian','Periode',...loHeaders,'Attainment','Limit'];
 const rows=records.map(r=>[r.course,r.program,r.period,...loHeaders.map(h=>r[h]??''),r.attainment,r.limit]);
 return {headers,rows};
}
function downloadExcelOutput(){
 if(typeof XLSX==='undefined'){alert('Library Excel belum tersedia. Periksa koneksi internet lalu coba lagi.');return;}
 const wb=XLSX.utils.book_new();
 if(lastPivotRows.length){
  const pivotRows=lastPivotRows;
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(pivotRows),'Pivot Score');
  const countRows=pivotRows.map(r=>Object.fromEntries(Object.entries(r).filter(([k])=>/Institution|Academic Career|Periode|Binusian|Program|Jenjang|Course Code|Course Name|Jumlah Mahasiswa/i.test(k))));
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(countRows),'Pivot Student Count');
 }
 const attData=getAttainmentExportRows();
 if(attData.rows.length){
  const ws=XLSX.utils.aoa_to_sheet([attData.headers,...attData.rows]);
  ws['!cols']=[{wch:34},{wch:38},{wch:15},...attData.headers.slice(3,-2).map(()=>({wch:12})),{wch:15},{wch:12}];
  // Merge Course and Program/Jenjang/Binusian cells across their consecutive period rows.
  // This keeps the metadata readable instead of repeating the same text on every period.
  ws['!merges']=[];
  for(let col=0;col<2;col++){
   let start=1;
   while(start<=attData.rows.length){
    const value=attData.rows[start-1]?.[col];let end=start;
    while(end<attData.rows.length && attData.rows[end]?.[col]===value)end++;
    if(value!=='' && end-start>1)ws['!merges'].push({s:{r:start,c:col},e:{r:end-1,c:col}});
    start=end+1;
   }
  }
  ws['!freeze']={xSplit:2,ySplit:1,topLeftCell:'C2',activePane:'bottomRight',state:'frozen'};
  ws['!autofilter']={ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:attData.rows.length,c:attData.headers.length-1}})};
  XLSX.utils.book_append_sheet(wb,ws,'LO Attainment');
 }
 if(!wb.SheetNames.length){alert('Belum ada data yang dapat diunduh.');return;}
 const blob=XLSX.write(wb,{bookType:'xlsx',type:'array'});
 return new Blob([blob],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
function canvasBlobFromSvg(svg){
 return new Promise((resolve,reject)=>{
  const clone=svg.cloneNode(true);clone.setAttribute('xmlns','http://www.w3.org/2000/svg');
  const source=new XMLSerializer().serializeToString(clone);const svgBlob=new Blob([source],{type:'image/svg+xml;charset=utf-8'});
  const url=URL.createObjectURL(svgBlob);const img=new Image();
  img.onload=()=>{const vb=(svg.getAttribute('viewBox')||'0 0 800 450').split(/\s+/).map(Number);const canvas=document.createElement('canvas');canvas.width=vb[2]*2;canvas.height=vb[3]*2;const ctx=canvas.getContext('2d');ctx.fillStyle='#e8edf7';ctx.fillRect(0,0,canvas.width,canvas.height);ctx.drawImage(img,0,0,canvas.width,canvas.height);canvas.toBlob(png=>{URL.revokeObjectURL(url);png?resolve(png):reject(new Error('Gagal membuat PNG'));},'image/png');};
  img.onerror=()=>{URL.revokeObjectURL(url);reject(new Error('Gagal memproses chart'));};img.src=url;
 });
}
async function getChartFiles(){
 const svgs=[...document.querySelectorAll('#chartResults svg.chart-svg')];
 if(!svgs.length)throw new Error('Chart tidak tersedia: mapping atau nilai attainment gabungan belum ada.');
 const files=[];for(let i=0;i<svgs.length;i++){const blob=await canvasBlobFromSvg(svgs[i]);files.push({name:`Chart_Attainment_${i+1}.png`,blob});}return files;
}
async function downloadChartImages(){
 try{const files=await getChartFiles();files.forEach((f,i)=>setTimeout(()=>downloadBlob(f.blob,f.name),i*250));}
 catch(e){alert(e.message);}
}
async function downloadExcelOnly(){
 if(typeof XLSX==='undefined'){alert('Library Excel belum tersedia. Periksa koneksi internet lalu coba lagi.');return;}
 const blob=downloadExcelOutput();if(blob)downloadBlob(blob,'Output_Evaluasi_CO_CPL.xlsx');
}
document.getElementById('downloadChartStep6').onclick=downloadChartImages;
document.getElementById('downloadExcelOutput').onclick=downloadExcelOnly;
document.getElementById('downloadChartOutput').onclick=downloadChartImages;
document.getElementById('downloadAllOutput').onclick=async()=>{
 try{
  if(typeof XLSX==='undefined'||typeof JSZip==='undefined')throw new Error('Library download belum tersedia. Periksa koneksi internet lalu coba lagi.');
  const excelBlob=downloadExcelOutput();if(!excelBlob)throw new Error('Data Excel belum tersedia untuk diunduh.');
  const chartFiles=await getChartFiles();const zip=new JSZip();zip.file('Output_Evaluasi_CO_CPL.xlsx',excelBlob);
  const chartsFolder=zip.folder('Charts');chartFiles.forEach(f=>chartsFolder.file(f.name,f.blob));
  const zipBlob=await zip.generateAsync({type:'blob'});downloadBlob(zipBlob,'Output_Lengkap_Evaluasi_CO_CPL.zip');
 }catch(e){alert(e.message);}
};

document.getElementById('calculateAttainment').onclick=()=>{
 if(!validatedBooks||!lastPivotRows.length||!document.getElementById('loCourseSelect').value)return;
 const bank=validatedBooks.bank,ix=Object.fromEntries(bank.headers.map((x,i)=>[x,i])),selected=document.getElementById('loCourseSelect').value;
 const hasMapping=bank.rows.slice(1).some(r=>courseKey(r[ix['Course Code']],r[ix['Course Name']])===selected&&String(r[ix['Komponen']]??'').trim()!=='');
 if(!hasMapping){
  drawLOMappingTable();
  document.getElementById('attainmentResults').classList.add('hidden');
  document.getElementById('s5').className='message';document.getElementById('s5').textContent='Attainment tidak tersedia: mapping belum ada.';
  document.getElementById('b5').textContent='Belum tersedia';document.getElementById('b5').className='badge';
  document.getElementById('showChartArea').classList.add('hidden');document.getElementById('chartActionArea').classList.remove('hidden');
  document.getElementById('chartResults').innerHTML='';
  document.getElementById('s6').className='message';document.getElementById('s6').textContent='Chart tidak tersedia: mapping belum ada.';
  document.getElementById('b6').textContent='Belum tersedia';document.getElementById('b6').className='badge';document.getElementById('chartDownloadArea').classList.add('hidden');document.getElementById('chartActionArea').classList.remove('hidden');document.getElementById('s7').className='message';document.getElementById('s7').textContent='Pivot tersedia untuk diunduh. File attainment atau chart hanya tersedia jika mapping ditemukan.';document.getElementById('b7').textContent='Sebagian Output';document.getElementById('b7').className='badge';document.getElementById('downloadArea').classList.remove('hidden');
  document.getElementById('s5').scrollIntoView({behavior:'smooth',block:'start'});return;
 }
 try{renderAttainment();document.getElementById('attainmentResults').scrollIntoView({behavior:'smooth',block:'start'});}
 catch(err){document.getElementById('s5').className='message bad';document.getElementById('s5').textContent='Attainment gagal dihitung: '+err.message;}
};


function renderAllAttainment(){
 if(!validatedBooks||!lastPivotRows.length)return;
 const courses=[],seen=new Set();
 lastPivotRows.forEach(r=>{const code=String(r['Course Code']??'').trim(),name=String(r['Course Name']??'').trim(),key=courseKey(code,name);if(code&&name&&!seen.has(key)){seen.add(key);courses.push({key,code,name});}});
 const host=document.getElementById('attainmentResults');
 const bank=validatedBooks.bank,ix=Object.fromEntries(bank.headers.map((x,i)=>[x,i]));
 const sections=[];let calculated=0,missing=0;
 courses.forEach(course=>{
  const mapping=bank.rows.slice(1).filter(r=>courseKey(r[ix['Course Code']],r[ix['Course Name']])===course.key&&String(r[ix['Komponen']]??'').trim()!=='');
  const label=`${course.code} – ${course.name}`;
  if(!mapping.length){missing++;sections.push(`<div class="attainment-course"><h3>${esc(label)}</h3><div class="lo-missing-message">Attainment tidak tersedia: mapping untuk mata kuliah ini tidak ditemukan di Bank Data LO.</div></div>`);return;}
  const {loHeaders,results}=calcAttainmentForCourse(course.key);
  if(!results.length){missing++;sections.push(`<div class="attainment-course"><h3>${esc(label)}</h3><div class="lo-missing-message">Attainment tidak tersedia: data Pivot tidak ditemukan.</div></div>`);return;}
  calculated++;
  const groups=new Map();results.forEach(r=>{const k=[r.program,r.level,r.binusian].join('|');if(!groups.has(k))groups.set(k,[]);groups.get(k).push(r);});
  groups.forEach(rows=>{
   const first=rows[0];
   const rank=period=>{const v=String(period).replace(/\s/g,'');return v==='2421'?0:v==='2422'?1:(v==='2421;2422'||v==='2421:2422'||v==='2421+2422'||v==='2421,2422')?2:3;};
   rows.sort((a,b)=>rank(a.period)-rank(b.period)||String(a.period).localeCompare(String(b.period),undefined,{numeric:true}));
   const trs=rows.map(r=>{const v=String(r.period).replace(/\s/g,'');const period=(v==='2421;2422'||v==='2421:2422'||v==='2421+2422'||v==='2421,2422')?'2421:2422':r.period;return `<tr><td>${esc(period)}</td>${loHeaders.map(lo=>`<td>${r.loValues[lo]===null?'—':r.loValues[lo].toFixed(2).replace('.',',')}</td>`).join('')}<td>${r.overall===null?'—':r.overall.toFixed(2).replace('.',',')}</td><td>75</td></tr>`;}).join('');
   sections.push(`<div class="attainment-course"><h3>${esc(label)}</h3><div class="attainment-meta">${esc(first.program)} · ${esc(first.level)} · Binusian ${esc(first.binusian)}</div><div class="table-wrap"><table class="result-table"><thead><tr><th>Periode</th>${loHeaders.map(lo=>`<th>${esc(lo.replace(/[- ]/,'-'))}</th>`).join('')}<th>Attainment</th><th>Limit</th></tr></thead><tbody>${trs}</tbody></table></div></div>`);
  });
 });
 host.innerHTML=sections.join('');host.classList.remove('hidden');coursePageState.attainment=0;paginateCourseCards('attainmentResults','attainmentPagination','attainment');
 document.getElementById('chartResults').innerHTML='';document.getElementById('chartPagination').classList.add('hidden');document.getElementById('attainmentPagination').classList.add('hidden');coursePageState.attainment=0;coursePageState.chart=0;document.getElementById('chartDownloadArea').classList.add('hidden');document.getElementById('chartActionArea').classList.remove('hidden');
 document.getElementById('s5').className=calculated?'message good':'message';
 document.getElementById('s5').textContent=`Proses selesai: ${calculated} mata kuliah berhasil dihitung${missing?`, ${missing} mata kuliah tidak memiliki mapping atau data yang sesuai`:''}.`;
 document.getElementById('b5').textContent=calculated?'Selesai':'Belum tersedia';document.getElementById('b5').className=calculated?'badge done':'badge';
 document.getElementById('s6').className='message wait';document.getElementById('s6').textContent='Klik Tampilkan Chart untuk menampilkan chart seluruh mata kuliah yang memiliki mapping dan data gabungan.';
 document.getElementById('b6').textContent='Siap Diproses';document.getElementById('b6').className='badge';
 document.getElementById('s7').className='message good';document.getElementById('s7').textContent='Output seluruh mata kuliah siap diunduh.';document.getElementById('b7').textContent='Siap Diunduh';document.getElementById('b7').className='badge done';document.getElementById('downloadArea').classList.remove('hidden');
 host.scrollIntoView({behavior:'smooth',block:'start'});
}
document.getElementById('calculateAllAttainment').onclick=renderAllAttainment;

document.getElementById('downloadPivot').onclick=()=>{
 if(!lastPivotRows.length)return;
 try{
  const ws=XLSX.utils.json_to_sheet(lastPivotRows);
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,'Hasil Pivot');
  XLSX.writeFile(wb,'Hasil_Pivot_CO_CPL.xlsx');
  document.getElementById('pivotDownloadNotice').classList.add('show');
 }catch(err){
  alert('Pivot gagal diunduh. Silakan coba kembali.');
 }
};
const closePivotDownloadNotice=()=>document.getElementById('pivotDownloadNotice').classList.remove('show');
document.getElementById('closePivotDownloadNotice').addEventListener('click',closePivotDownloadNotice);
document.getElementById('pivotDownloadNotice').addEventListener('click',e=>{if(e.target.id==='pivotDownloadNotice')closePivotDownloadNotice()});

document.getElementById('download').onclick=()=>{const csv=lastReport.map(r=>r.map(v=>'"'+String(v).replaceAll('"','""')+'"').join(',')).join('\r\n');const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8'}));a.download='laporan_validasi_cocpl.csv';a.click();URL.revokeObjectURL(a.href)};
