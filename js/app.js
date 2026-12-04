/* DocuFlow — advanced, layout-aware frontend conversion engine */
pdfjsLib.GlobalWorkerOptions.workerSrc='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
const $=id=>document.getElementById(id);
const modes={
 'pdf-excel':{title:'Convert PDF to Excel',kicker:'PDF CONVERTER',desc:'Upload a PDF and turn its tables into an editable Excel workbook.',badge:'PDF → XLSX',accept:'.pdf,application/pdf',rules:'PDF files · Multiple files supported · Up to 30 MB each',ocr:true},
 'docx-excel':{title:'Convert Word to Excel',kicker:'WORD CONVERTER',desc:'Extract Word tables and document content into an editable Excel workbook.',badge:'DOCX → XLSX',accept:'.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document',rules:'DOCX files · Multiple files supported · Up to 30 MB each',ocr:false},
 'excel-pdf':{title:'Convert Excel to PDF',kicker:'EXCEL CONVERTER',desc:'Turn your Excel worksheets into a clean, printable PDF document.',badge:'XLSX → PDF',accept:'.xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel',rules:'XLSX or XLS files · Multiple files supported · Up to 30 MB each',ocr:false}
};
let mode='pdf-excel',files=[],outputs=[];
const input=$('file-input'),drop=$('dropzone');
function esc(v){return String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
function setMode(next){mode=next;const m=modes[mode];document.querySelectorAll('.tool-tab').forEach(t=>t.classList.toggle('active',t.dataset.mode===mode));$('mode-title').textContent=m.title;$('mode-kicker').textContent=m.kicker;$('mode-description').textContent=m.desc;$('format-badge').textContent=m.badge;$('file-rules').textContent=m.rules;input.accept=m.accept;$('ocr-option').style.display=m.ocr?'flex':'none';files=[];outputs=[];renderQueue();hideResult();$('error-message').classList.remove('show');$('progress-panel').classList.remove('show')}
document.querySelectorAll('.tool-tab').forEach(t=>t.addEventListener('click',()=>setMode(t.dataset.mode)));
function addFiles(list){const allowed={'pdf-excel':['.pdf'],'docx-excel':['.docx'],'excel-pdf':['.xlsx','.xls']}[mode];for(const f of list){const ext='.'+f.name.split('.').pop().toLowerCase();if(!allowed.includes(ext)){showError(`"${f.name}" is not supported. Please select ${allowed.join(' or ')}.`);continue}if(f.size>30*1024*1024){showError(`${f.name} is larger than 30 MB.`);continue}if(!files.some(x=>x.name===f.name&&x.size===f.size))files.push(f)}renderQueue();hideResult()}
function renderQueue(){$('file-queue').innerHTML=files.map((f,i)=>`<div class="queued-file"><div class="q-icon">${esc(f.name.split('.').pop().toUpperCase())}</div><div class="q-meta"><b>${esc(f.name)}</b><small>${(f.size/1024/1024).toFixed(2)} MB · Ready to preview</small></div><button class="q-preview" data-preview="${i}">Preview</button><button class="q-remove" data-remove="${i}">×</button></div>`).join('');$('convert-btn').disabled=!files.length;$('file-queue').querySelectorAll('[data-preview]').forEach(b=>b.onclick=()=>previewSource(+b.dataset.preview));$('file-queue').querySelectorAll('[data-remove]').forEach(b=>b.onclick=()=>{files.splice(+b.dataset.remove,1);renderQueue()})}
input.addEventListener('change',e=>{addFiles(e.target.files);input.value=''});drop.addEventListener('click',e=>{if(!e.target.closest('label'))input.click()});drop.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();input.click()}});drop.addEventListener('dragover',e=>{e.preventDefault();drop.classList.add('dragover')});drop.addEventListener('dragleave',()=>drop.classList.remove('dragover'));drop.addEventListener('drop',e=>{e.preventDefault();drop.classList.remove('dragover');addFiles(e.dataTransfer.files)});
function showError(msg){$('error-message').textContent=msg;$('error-message').classList.add('show')}
function progress(msg,pct){$('progress-panel').classList.add('show');$('progress-label').textContent=msg;$('progress-percent').textContent=pct+'%';$('progress-fill').style.width=pct+'%'}
function openModal(id){$(id).classList.add('open');$(id).setAttribute('aria-hidden','false')}
function closeModal(id){$(id).classList.remove('open');$(id).setAttribute('aria-hidden','true')}
document.querySelectorAll('[data-close]').forEach(b=>b.addEventListener('click',()=>closeModal(b.dataset.close)));document.querySelectorAll('.modal-backdrop').forEach(m=>m.addEventListener('click',e=>{if(e.target===m)closeModal(m.id)}));document.addEventListener('keydown',e=>{if(e.key==='Escape')document.querySelectorAll('.modal-backdrop.open').forEach(m=>closeModal(m.id))});
async function previewSource(i){const f=files[i];$('preview-title').textContent='Source preview · '+f.name;const ext=f.name.split('.').pop().toLowerCase(),url=URL.createObjectURL(f);let html='';if(ext==='pdf')html=`<iframe title="PDF preview" src="${url}"></iframe>`;else if(ext==='docx'){try{const res=await mammoth.convertToHtml({arrayBuffer:await f.arrayBuffer()});html=`<div class="docx-preview">${res.value}</div>`}catch(e){html='<p>Unable to preview this Word file.</p>'}}else{try{const wb=XLSX.read(await f.arrayBuffer(),{type:'array'});html=sheetPreview(wb,0)}catch(e){html='<p>Unable to preview this Excel file.</p>'}}$('preview-content').innerHTML=html;openModal('preview-modal')}
function sheetPreview(wb,index){const name=wb.SheetNames[index]||wb.SheetNames[0];if(!name)return '<p>No worksheet found.</p>';const data=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,defval:''}).slice(0,100);return `<div style="font-size:10px;color:#818ba0;margin-bottom:10px">Worksheet: ${esc(name)} · first ${data.length} rows</div><div style="overflow:auto"><table><tbody>${data.map((r,i)=>'<tr>'+r.map(c=>i===0?`<th>${esc(c)}</th>`:`<td>${esc(c)}</td>`).join('')+'</tr>').join('')}</tbody></table></div>`}

/* PDF geometry engine:
   - reads text item positions, not just extracted strings
   - estimates the true table columns from date/data rows
   - maps header words to those same column centres
   - keeps title lines, multi-line headings, daily rows and summary rows separate
*/
function getLineGroups(items){
 const arr=items.filter(it=>it.str&&it.str.trim()).map(it=>({text:it.str.trim(),x:Number(it.transform?.[4]||0),y:Number(it.transform?.[5]||0),w:Number(it.width||0),h:Number(it.height||0)})).sort((a,b)=>b.y-a.y||a.x-b.x);
 const lines=[];
 for(const it of arr){let line=lines.find(l=>Math.abs(l.y-it.y)<=3.4);if(!line)lines.push(line={y:it.y,items:[]});line.items.push(it)}
 lines.forEach(line=>{line.items=dedupePositionedItems(line.items)});
 return lines.sort((a,b)=>b.y-a.y).map(l=>({...l,items:l.items.sort((a,b)=>a.x-b.x)}));
}
function normalizeDateText(s){
 const raw=String(s||'').trim();
 let m=raw.match(/^(\d{1,2})[\s./-]+(\d{1,2})[\s./-]+(\d{4})$/);
 if(!m){
  const digits=raw.replace(/\D/g,'');
  if(digits.length!==8)return null;
  m=[null,digits.slice(0,2),digits.slice(2,4),digits.slice(4)];
 }
 const day=Number(m[1]),month=Number(m[2]),year=Number(m[3]);
 const check=new Date(Date.UTC(year,month-1,day));
 if(check.getUTCFullYear()!==year||check.getUTCMonth()!==month-1||check.getUTCDate()!==day)return null;
 return `${String(day).padStart(2,'0')}.${String(month).padStart(2,'0')}.${year}`;
}
function dateFromLine(line){
 const direct=line.items.map(it=>({x:it.x,date:normalizeDateText(it.text)})).filter(x=>x.date).sort((a,b)=>a.x-b.x)[0];
 if(direct)return direct.date;
 // Fallback for PDFs that split a date into adjacent text fragments such as "13", "06", "2020".
 const joined=line.items.slice().sort((a,b)=>a.x-b.x).slice(0,8).map(it=>it.text).join(' ');
 const match=joined.match(/(?:^|[^\d])(\d{1,2})[\s./-]+(\d{1,2})[\s./-]+(\d{4})(?!\d)/);
 if(match)return normalizeDateText(`${match[1]} ${match[2]} ${match[3]}`);
 const nums=joined.match(/\d+/g)||[];
 for(let i=0;i<nums.length-2;i++){
  const candidate=normalizeDateText(`${nums[i]} ${nums[i+1]} ${nums[i+2]}`);
  if(candidate)return candidate;
 }
 return null;
}
function isDateText(s){return !!normalizeDateText(s)}
function isDateLine(line){return !!dateFromLine(line)}
function canonicalItemText(s){
 const d=normalizeDateText(s);if(d)return `date:${d}`;
 const compact=String(s||'').toLowerCase().replace(/[^a-z0-9]/g,'');
 return compact==='na'?'na':compact;
}
function itemPreference(it){
 const s=String(it.text||'');
 let score=s.length;
 if(/\d{1,2}\.\d{1,2}\.\d{4}/.test(s))score+=20;
 if(/^N\s*\.\s*A\.?$/i.test(s))score+=10;
 return score;
}
function dedupePositionedItems(items){
 const out=[];
 for(const it of items){
  const key=canonicalItemText(it.text);
  const old=out.find(x=>canonicalItemText(x.text)===key&&Math.abs(x.x-it.x)<=2.6&&Math.abs(x.y-it.y)<=3.4);
  if(!old){out.push(it);continue}
  if(itemPreference(it)>itemPreference(old)){const idx=out.indexOf(old);out[idx]=it}
 }
 return out;
}
function median(a){if(!a.length)return 0;const b=[...a].sort((x,y)=>x-y);return b[Math.floor(b.length/2)]}
function splitRunToWords(it){
 // Only split long text runs when positioning header fragments; data rows keep their source-cell runs intact.
 const d=normalizeDateText(it.text);
 if(d)return [{...it,text:d}];
 const parts=it.text.match(/\S+/g)||[it.text];if(parts.length<=1)return [it];
 const total=parts.reduce((n,p)=>n+p.length,0)+Math.max(0,parts.length-1);
 let cursor=it.x;
 return parts.map((word,i)=>{const width=it.w*(word.length/total);const o={...it,text:word,x:cursor,w:width};cursor+=width+it.w/total;return o});
}
function expandLine(line){return line.items.flatMap(splitRunToWords).sort((a,b)=>a.x-b.x)}
function buildDataAnchors(lines){
 const dateLines=lines.filter(isDateLine);
 if(!dateLines.length)return [];
 const clusters=[];
 dateLines.forEach((line,rowIndex)=>{
  const rowSeen=new Set();
  line.items.forEach(it=>{
   const x=it.x;
   let g=clusters.find(c=>Math.abs(c.center-x)<15);
   if(!g)clusters.push(g={values:[],rows:new Set(),center:x});
   if(!rowSeen.has(g)){g.values.push(x);g.rows.add(rowIndex);g.center=median(g.values);rowSeen.add(g)}
  });
 });
 const minRows=Math.max(2,Math.ceil(dateLines.length*.05));
 let stable=clusters.filter(g=>g.rows.size>=minRows);
 if(stable.length<3)stable=clusters;
 return stable.sort((a,b)=>a.center-b.center).map(g=>g.center);
}
function canonicalCellText(s){
 const raw=String(s||'').replace(/\s+/g,' ').trim();
 if(/^N\s*\.?\s*A\s*\.?$/i.test(raw))return 'N.A.';
 const d=normalizeDateText(raw);if(d)return d;
 return raw;
}
function assignByAnchors(line,anchors,splitWords=true){
 const cells=Array.from({length:anchors.length},()=>[]);
 const source=splitWords?expandLine(line):line.items;
 source.forEach(it=>{
  const point=it.x+Math.min((it.w||0)/2,10);
  let best=0,dist=Infinity;
  anchors.forEach((a,i)=>{const d=Math.abs(point-a);if(d<dist){dist=d;best=i}});
  cells[best].push({x:it.x,text:it.text});
 });
 return cells.map(parts=>{
  parts.sort((a,b)=>a.x-b.x);
  const values=[],seen=new Set();
  parts.forEach(p=>{
   const value=canonicalCellText(p.text);if(!value)return;
   const key=canonicalItemText(value);
   if(seen.has(key))return;
   seen.add(key);values.push(value);
  });
  return values.join(' ').replace(/\s+/g,' ').trim();
 });
}
function cleanHeader(s){return s.replace(/\s+/g,' ').replace(/^[|:;,\s]+|[|:;,\s]+$/g,'').trim()}
function summaryLabel(line){
 const s=line.items.slice().sort((a,b)=>a.x-b.x).map(i=>i.text).join(' ').replace(/\s+/g,' ').trim();
 const m=s.match(/^(14\s*\(\s*Days\s*\)|Max(?:imum)?\.?|Min(?:imum)?\.?|Average|Avg\.?)(?=\s|$)/i);
 return m?m[1].replace(/\s+/g,' ').trim():null;
}
function looksLikeSummary(line){return !!summaryLabel(line)}
function countHorizontalRuns(items){
 const sorted=[...items].sort((a,b)=>a.x-b.x);
 if(!sorted.length)return 0;
 const font=median(sorted.map(i=>i.h||0).filter(Boolean))||8;
 const breakGap=Math.max(9,font*1.25);
 let runs=1,prev=sorted[0];
 for(let i=1;i<sorted.length;i++){
  const gap=sorted[i].x-(prev.x+(prev.w||0));
  if(gap>breakGap)runs++;
  prev=sorted[i];
 }
 return runs;
}
function isTitleLine(line,pageWidth){
 if(!line.items.length)return false;
 const left=Math.min(...line.items.map(i=>i.x)),right=Math.max(...line.items.map(i=>i.x+i.w));
 const center=(left+right)/2,span=right-left;
 const runs=countHorizontalRuns(line.items);
 // Table header bands have several horizontally separated cell groups even though they span the page.
 // True page titles are one continuous text run centred across the page.
 return runs<=1&&(Math.abs(center-pageWidth/2)<=pageWidth*.075||span>=pageWidth*.62);
}
function buildPriceTable(lines){
 const anchors=buildDataAnchors(lines);if(anchors.length<3)return null;
 const firstDate=lines.findIndex(isDateLine);if(firstDate<0)return null;
 const dataLines=lines.slice(firstDate).filter(l=>isDateLine(l)||looksLikeSummary(l));
 if(!dataLines.length)return null;
 const pageWidth=Math.max(...lines.flatMap(l=>l.items.map(i=>i.x+i.w)),0);
 const preceding=lines.slice(0,firstDate);
 const titleLines=preceding.filter(l=>isTitleLine(l,pageWidth));
 const headerLines=preceding.filter(l=>!isTitleLine(l,pageWidth));
 const headerParts=Array.from({length:anchors.length},()=>[]);
 headerLines.forEach(line=>{
  const assigned=assignByAnchors(line,anchors,true);
  assigned.forEach((value,i)=>{const v=cleanHeader(value);if(v&&!headerParts[i].includes(v))headerParts[i].push(v)});
 });
 const rows=[];
 titleLines.forEach(line=>{
  const text=line.items.slice().sort((a,b)=>a.x-b.x).map(i=>i.text).join(' ').replace(/\s+/g,' ').trim();
  if(text)rows.push({kind:'title',cells:[text]});
 });
 let headers=headerParts.map((parts,i)=>cleanHeader(parts.join(' ')));
 headers=headers.map((h,i)=>h||(i===0?'Date':''));
 rows.push({kind:'header',cells:headers});
 // Keep one output row per physical PDF baseline. Do not globally deduplicate by date:
 // some valid reports can contain repeated dates in separate table sections.
 const priorDateRows=[];
 dataLines.forEach(line=>{
  const date=dateFromLine(line);
  if(date){
   if(priorDateRows.some(r=>r.date===date&&Math.abs(r.y-line.y)<=4.5))return;
   priorDateRows.push({date,y:line.y});
   const cells=assignByAnchors(line,anchors,false);
   cells[0]=date;
   rows.push({kind:'data',cells});
   return;
  }
  const label=summaryLabel(line);
  if(label){
   const cells=assignByAnchors(line,anchors,false);
   cells[0]=label;
   rows.push({kind:'summary',cells});
  }
 });
 return {rows,columns:anchors.length,dailyRows:rows.filter(r=>r.kind==='data').length,summaryRows:rows.filter(r=>r.kind==='summary').length};
}
async function ocrPdfPage(page){const vp=page.getViewport({scale:2}),canvas=document.createElement('canvas'),ctx=canvas.getContext('2d');canvas.width=vp.width;canvas.height=vp.height;await page.render({canvasContext:ctx,viewport:vp}).promise;const r=await Tesseract.recognize(canvas,'eng');return r.data.text.split(/\r?\n/).filter(x=>x.trim()).map(x=>x.trim().split(/\s{2,}|\t+/))}
async function convertPdf(file,index,total){
 const pdf=await pdfjsLib.getDocument({data:await file.arrayBuffer()}).promise;const sheets=[];
 for(let p=1;p<=pdf.numPages;p++){
  progress(`Analysing PDF layout · page ${p} of ${pdf.numPages}`,Math.min(85,Math.round(((index+(p-1)/pdf.numPages)/total)*85)));
  const page=await pdf.getPage(p),content=await page.getTextContent(),lines=getLineGroups(content.items);
  let parsed=buildPriceTable(lines);
  if(!parsed&&$('ocr-enabled').checked&&content.items.map(x=>x.str).join('').trim().length<15){
   const ocrRows=await ocrPdfPage(page);parsed={rows:ocrRows.map((r,i)=>({kind:i===0?'header':'data',cells:r})),columns:Math.max(...ocrRows.map(r=>r.length))};
  }
  if(parsed){if(sheets.length) sheets.push({kind:'pagebreak',rows:[[]]});sheets.push({kind:'table',rows:parsed.rows})}
  else{
   // Fallback still preserves separate text runs and reading order; it does not fabricate column names.
   const rows=lines.map(l=>({kind:'data',cells:expandLine(l).map(x=>x.text)})).filter(r=>r.cells.length);
   if(rows.length){if(sheets.length)sheets.push({kind:'pagebreak',rows:[[]]});sheets.push({kind:'table',rows})}
  }
 }
 return sheets.flatMap(s=>s.rows);
}
async function convertDocx(file,index,total){progress(`Reading Word content · ${file.name}`,Math.round((index/total)*85));const res=await mammoth.convertToHtml({arrayBuffer:await file.arrayBuffer()}),doc=new DOMParser().parseFromString(res.value,'text/html'),rows=[];doc.querySelectorAll('h1,h2,h3,h4,p,table').forEach(el=>{if(el.tagName==='TABLE')el.querySelectorAll('tr').forEach(tr=>rows.push(Array.from(tr.querySelectorAll('th,td')).map(c=>c.innerText.trim())));else{const txt=el.innerText.trim();if(txt)rows.push([txt])}});return rows}
async function convertExcel(file,index,total){progress(`Reading workbook · ${file.name}`,Math.round((index/total)*85));return XLSX.read(await file.arrayBuffer(),{type:'array'})}
function rowsToSheet(rows){const max=Math.max(1,...rows.map(r=>r.cells?r.cells.length:r.length));return rows.map(r=>{const cells=r.cells||r;return {kind:r.kind||'data',cells:Array.from({length:max},(_,i)=>cells[i]??'')}})}
async function createOutput(){outputs=[];for(let i=0;i<files.length;i++){const f=files[i];if(mode==='pdf-excel'){const rows=await convertPdf(f,i,files.length);if(rows.length)outputs.push({name:f.name.replace(/\.pdf$/i,''),rows:rowsToSheet(rows)})}else if(mode==='docx-excel'){const rows=await convertDocx(f,i,files.length);if(rows.length)outputs.push({name:f.name.replace(/\.docx$/i,''),rows:rows.map(r=>({kind:'data',cells:r}))})}else outputs.push({name:f.name.replace(/\.(xlsx|xls)$/i,''),workbook:await convertExcel(f,i,files.length)})}}
function buildWorkbook(sheets){
 const wb=XLSX.utils.book_new();
 sheets.forEach((s,i)=>{
  const rows=s.rows,aoa=rows.map(r=>r.cells),ws=XLSX.utils.aoa_to_sheet(aoa),cols=Math.max(1,...aoa.map(r=>r.length));
  ws['!cols']=Array.from({length:cols},(_,c)=>({wch:c===0?22:21}));
  const merges=[];
  rows.forEach((r,ri)=>{
   if(r.kind==='title'&&r.cells[0]){merges.push({s:{r:ri,c:0},e:{r:ri,c:cols-1}});ws['!rows']=ws['!rows']||[];ws['!rows'][ri]={hpt:25}}
   if(r.kind==='header'){ws['!rows']=ws['!rows']||[];ws['!rows'][ri]={hpt:42}}
   r.cells.forEach((v,ci)=>{
    const a=XLSX.utils.encode_cell({r:ri,c:ci});if(!ws[a])ws[a]={t:'s',v:String(v??'')};
    if(r.kind==='title')ws[a].s={font:{bold:true,color:{rgb:'FFFFFF'},sz:13},fill:{fgColor:{rgb:'2859A5'}},alignment:{horizontal:'center',vertical:'center',wrapText:true}};
    else if(r.kind==='header')ws[a].s={font:{bold:true,color:{rgb:'FFFFFF'},sz:10},fill:{fgColor:{rgb:'3978D7'}},alignment:{horizontal:'center',vertical:'center',wrapText:true},border:{top:{style:'thin',color:{rgb:'B9C9E8'}},bottom:{style:'thin',color:{rgb:'B9C9E8'}}}};
    else if(r.kind==='summary')ws[a].s={font:{bold:true},fill:{fgColor:{rgb:'EAF1FB'}},alignment:{horizontal:ci===0?'left':'center',vertical:'center'}};
    else if(r.kind==='data')ws[a].s={alignment:{horizontal:ci===0?'center':'center',vertical:'center'}};
   });
  });
  ws['!merges']=merges;
  XLSX.utils.book_append_sheet(wb,ws,(s.name||`Sheet${i+1}`).slice(0,31));
 });
 return wb;
}
$('convert-btn').addEventListener('click',async()=>{if(!files.length)return;$('convert-btn').disabled=true;$('error-message').classList.remove('show');hideResult();try{await createOutput();if(!outputs.length)throw new Error('No readable content was found in the selected document.');progress('Preparing your converted document…',96);await new Promise(r=>setTimeout(r,200));progress('Conversion complete · Ready to preview',100);showResult()}catch(e){showError(e.message||'Something went wrong while converting this file.');progress('Conversion could not be completed',0)}finally{$('convert-btn').disabled=!files.length}});
function hideResult(){$('result-card').classList.remove('show');}
function showResult(){const isPdf=mode==='excel-pdf',ext=isPdf?'pdf':'xlsx';$('result-file-icon').textContent=ext.toUpperCase();$('result-file-name').textContent=files.length===1?files[0].name.replace(/\.[^.]+$/,'.'+ext):`docuflow_converted.${ext}`;$('result-file-detail').textContent=`${outputs.length} file(s) · ${ext.toUpperCase()} · Ready to download`;if(mode==='pdf-excel'){const all=outputs.flatMap(o=>o.rows||[]),daily=all.filter(r=>r.kind==='data').length,summary=all.filter(r=>r.kind==='summary').length;$('result-summary').textContent=`Detected ${daily} date rows and ${summary} summary rows. Preview the extracted rows before downloading.`}else $('result-summary').textContent=isPdf?'Your worksheets are ready to preview as a printable PDF.':'Your extracted document content is ready as an Excel workbook.';$('result-card').classList.add('show');$('result-card').scrollIntoView({behavior:'smooth',block:'nearest'})}
function makePdfFromWorkbook(wb){const {jsPDF}=window.jspdf,doc=new jsPDF({orientation:'landscape',unit:'pt',format:'a4'});wb.SheetNames.forEach((name,i)=>{if(i)doc.addPage();const data=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,defval:''});doc.setFontSize(14);doc.text(name,40,35);doc.autoTable({head:data.length?[data[0].map(String)]:[],body:data.slice(1).map(r=>r.map(v=>String(v??''))),startY:48,margin:35,styles:{fontSize:7,cellPadding:4,overflow:'linebreak'},headStyles:{fillColor:[83,103,230]},theme:'grid'})});return doc}
function outputPreviewHtml(){if(mode==='excel-pdf'){const wb=outputs[0].workbook;return wb.SheetNames.map((name,i)=>`<h4 style="font:700 12px Manrope;margin:16px 0 8px">${esc(name)}</h4>${sheetPreview(wb,i)}`).join('')}const rows=outputs[0].rows.slice(0,100),cols=Math.max(1,...rows.map(r=>r.cells.length));return `<div style="font-size:10px;color:#818ba0;margin-bottom:10px">Excel preview · first ${rows.length} rows</div><div style="overflow:auto"><table><tbody>${rows.map(r=>'<tr>'+Array.from({length:cols},(_,i)=>r.kind==='header'?`<th>${esc(r.cells[i])}</th>`:`<td>${esc(r.cells[i])}</td>`).join('')+'</tr>').join('')}</tbody></table></div>`}
$('preview-output-btn').onclick=()=>{$('preview-title').textContent='Converted output preview';$('preview-content').innerHTML=outputPreviewHtml();openModal('preview-modal')};
$('download-btn').onclick=()=>{try{if(mode==='excel-pdf'){makePdfFromWorkbook(outputs[0].workbook).save(files.length===1?files[0].name.replace(/\.(xlsx|xls)$/i,'.pdf'):'docuflow_converted.pdf')}else{const wb=buildWorkbook(outputs.map(o=>({name:o.name,rows:o.rows})));XLSX.writeFile(wb,files.length===1?files[0].name.replace(/\.(pdf|docx)$/i,'.xlsx'):'docuflow_converted.xlsx')}openModal('thanks-modal')}catch(e){showError('Download failed: '+e.message)}};
$('another-btn').onclick=()=>{closeModal('thanks-modal');files=[];outputs=[];renderQueue();hideResult();$('progress-panel').classList.remove('show');$('error-message').classList.remove('show');window.scrollTo({top:$('workspace').offsetTop-80,behavior:'smooth'})};
