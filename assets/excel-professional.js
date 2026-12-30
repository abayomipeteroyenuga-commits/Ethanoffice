/* Ethan Excel Professional v24 */
(function(){
'use strict';
const $=s=>document.querySelector(s), $$=s=>Array.from(document.querySelectorAll(s));
const book=()=>window.ethanGetState&&window.ethanGetState().sheets.find(x=>x.id===window.ethanGetCurrentSheet());
const letters='ABCDEFGHIJKLMNOPQRST'.split('');
let rangeStart=null,rangeEnd=null;
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const pos=()=>window.getXlCell?window.getXlCell():{r:0,c:0};
const addr=(r,c)=>letters[c]+(r+1);
function ensure(b){
 if(!b)return;
 if(!Array.isArray(b.worksheets)||!b.worksheets.length){b.worksheets=[{id:'ws-'+Date.now(),name:'Sheet1',grid:b.grid||[],styles:b.styles||{},formats:{},rules:[]}];b.activeWorksheetId=b.worksheets[0].id}
 const w=b.worksheets.find(x=>x.id===b.activeWorksheetId)||b.worksheets[0];b.activeWorksheetId=w.id;b.grid=w.grid||b.grid;b.grid=Array.from({length:60},(_,r)=>{const row=Array.isArray(b.grid[r])?b.grid[r]:[];return Array.from({length:20},(_,c)=>row[c]??'')});w.grid=b.grid;w.styles=w.styles||{};w.formats=w.formats||{};w.rules=w.rules||[];b.styles=w.styles;b.formats=w.formats;b.rules=w.rules;
}
function persist(){const b=book();if(!b)return;ensure(b);const w=b.worksheets.find(x=>x.id===b.activeWorksheetId);Object.assign(w,{grid:b.grid,styles:b.styles,formats:b.formats,rules:b.rules});b.updated=Date.now();window.ethanSave()}
function renderTabs(){
 const b=book(),host=$('#ethanWorksheetTabs');if(!b||!host)return;ensure(b);
 host.innerHTML=b.worksheets.map(w=>'<button class="eo-tab '+(w.id===b.activeWorksheetId?'active':'')+'" onclick="ethanSwitchSheet(\''+w.id+'\')">'+esc(w.name)+'</button>').join('')+'<button class="eo-tab-add" onclick="ethanAddSheet()">＋</button>';
}
window.ethanSwitchSheet=id=>{const b=book();if(!b)return;persist();const w=b.worksheets.find(x=>x.id===id);if(!w)return;b.activeWorksheetId=id;b.grid=w.grid;b.styles=w.styles||{};b.formats=w.formats||{};b.rules=w.rules||[];window.drawGrid(b);renderTabs()};
window.ethanAddSheet=()=>{const b=book();if(!b)return;ensure(b);persist();const w={id:'ws-'+Date.now(),name:'Sheet'+(b.worksheets.length+1),grid:Array.from({length:60},()=>Array(20).fill('')),styles:{},formats:{},rules:[]};b.worksheets.push(w);ethanSwitchSheet(w.id)};
window.ethanRenameSheet=()=>{const b=book();if(!b)return;const w=b.worksheets.find(x=>x.id===b.activeWorksheetId),n=prompt('Worksheet name',w.name);if(!n||!n.trim())return;if(b.worksheets.some(x=>x.id!==w.id&&x.name.toLowerCase()===n.trim().toLowerCase()))return toast('That worksheet name already exists');w.name=n.trim().slice(0,31);persist();renderTabs()};
window.ethanDuplicateSheet=()=>{const b=book();if(!b)return;const w=b.worksheets.find(x=>x.id===b.activeWorksheetId),copy=JSON.parse(JSON.stringify(w));copy.id='ws-'+Date.now();copy.name=(w.name+' copy').slice(0,31);b.worksheets.push(copy);ethanSwitchSheet(copy.id)};
window.ethanDeleteSheet=()=>{const b=book();if(!b||b.worksheets.length<2)return toast('Keep at least one worksheet');const w=b.worksheets.find(x=>x.id===b.activeWorksheetId);if(!confirm('Delete '+w.name+'?'))return;b.worksheets=b.worksheets.filter(x=>x.id!==w.id);b.activeWorksheetId=b.worksheets[0].id;const n=b.worksheets[0];Object.assign(b,{grid:n.grid,styles:n.styles||{},formats:n.formats||{},rules:n.rules||[]});persist();window.drawGrid(b);renderTabs()};
window.ethanMoveSheet=d=>{const b=book();if(!b)return;const i=b.worksheets.findIndex(x=>x.id===b.activeWorksheetId),j=Math.max(0,Math.min(b.worksheets.length-1,i+d));if(i===j)return;[b.worksheets[i],b.worksheets[j]]=[b.worksheets[j],b.worksheets[i]];persist();renderTabs()};
function selected(){const a=rangeStart||pos(),z=rangeEnd||a,out=[];for(let r=Math.min(a.r,z.r);r<=Math.max(a.r,z.r);r++)for(let c=Math.min(a.c,z.c);c<=Math.max(a.c,z.c);c++)out.push({r,c});return out}
function inject(){
 const ribbon=$('#excelRibbonBody');if(ribbon&&!$('#eoV20')){
 const html='<div id="eoV20" class="eo-tools"><div><b>WORKSHEETS</b><button onclick="ethanAddSheet()">＋ Sheet</button><button onclick="ethanRenameSheet()">Rename</button><button onclick="ethanDuplicateSheet()">Duplicate</button><button onclick="ethanDeleteSheet()">Delete</button><button onclick="ethanMoveSheet(-1)">◀</button><button onclick="ethanMoveSheet(1)">▶</button></div><div><b>FORMATTING</b><button onclick="ethanCellFormat(\'bold\')"><strong>B</strong></button><button onclick="ethanCellFormat(\'italic\')"><i>I</i></button><button onclick="ethanCellFormat(\'underline\')"><u>U</u></button><button onclick="ethanCellFormat(\'currency\')">₦</button><button onclick="ethanCellFormat(\'percent\')">%</button><button onclick="ethanApplyNumberFormat(\'number\')">Number</button><button onclick="ethanApplyNumberFormat(\'date\')">Date</button><button onclick="ethanApplyNumberFormat(\'accounting\')">Accounting</button><button onclick="ethanApplyNumberFormat(\'general\')">General</button><button onclick="ethanCellFormat(\'clear\')">Clear</button></div><div><b>DATA & ANALYSIS</b><button onclick="ethanSort(\'asc\')">Sort A–Z</button><button onclick="ethanSort(\'desc\')">Sort Z–A</button><button onclick="ethanFilter()">Filter</button><button onclick="ethanConditional()">Conditional format</button><button onclick="ethanChart()">Chart</button><button onclick="ethanFill()">Fill range</button></div><div><b>WORKBOOK FILES</b><button onclick="ethanXlsxExport()">Export XLSX</button><label class="eo-upload">Import XLSX<input type="file" accept=".xlsx,.xls" hidden onchange="ethanXlsxImport(event)"></label><button onclick="ethanBackup()">Backup JSON</button><button onclick="ethanSetValidation()">Validate range</button><button onclick="ethanClearValidation()">Clear validation</button><button onclick="ethanFindNext()">Find</button><button onclick="ethanFindNextMatch()">Next match</button><button onclick="ethanReplaceAll()">Replace all</button></div></div>';
 ribbon.insertAdjacentHTML('beforeend',html);
 }
 const grid=$('#sheetGrid');if(grid&&!$('#ethanWorksheetTabs')){const tabs=document.createElement('div');tabs.id='ethanWorksheetTabs';tabs.className='eo-tabs';grid.insertAdjacentElement('afterend',tabs)}
 if(!$('#eoV20Style')){const st=document.createElement('style');st.id='eoV20Style';st.textContent='.eo-tools{display:flex;gap:8px;flex-wrap:wrap;padding:8px 0}.eo-tools>div{display:flex;gap:5px;align-items:center;flex-wrap:wrap;border-right:1px solid #dbe3ed;padding:4px 9px}.eo-tools b{width:100%;font-size:10px;color:#52657b}.eo-tools button,.eo-upload{border:1px solid #d5deea;background:white;border-radius:5px;padding:6px 8px;font-size:11px;cursor:pointer}.eo-tabs{display:flex;gap:5px;padding:8px;background:#f2f6fa;overflow:auto}.eo-tab,.eo-tab-add{border:1px solid #d5deea;background:#e8eef5;padding:7px 13px;border-radius:5px;white-space:nowrap}.eo-tab.active{background:white;color:#174d88;border-bottom:2px solid #174d88;font-weight:bold}.sheet td.sel{outline:2px solid #1769aa!important;background:#eaf3ff!important}.sheet td.rangeSelected{background:#dcecff!important}.sheet td.eo-bold{font-weight:bold}.sheet td.eo-italic{font-style:italic}.sheet td.eo-underline{text-decoration:underline}.sheet td.eo-good{background:#dcf5e5!important}.sheet td.eo-alert{background:#ffe1e1!important}';document.head.appendChild(st)}
}
window.ethanCellFormat=kind=>{const b=book();if(!b)return;ensure(b);b.styles=b.styles||{};selected().forEach(p=>{const k=p.r+','+p.c;if(kind==='clear'){delete b.styles[k];return}const cl='eo-'+kind,old=(b.styles[k]||'').split(/\s+/).filter(Boolean).filter(x=>x!==cl);old.push(cl);b.styles[k]=old.join(' ')});persist();window.drawGrid(b)};
window.ethanSort=direction=>{const b=book();if(!b)return;const col=pos().c,rows=b.grid.filter(r=>r.some(v=>String(v??'').trim()!==''));rows.sort((a,z)=>{const x=a[col]??'',y=z[col]??'',nx=Number(x),ny=Number(y),d=Number.isFinite(nx)&&Number.isFinite(ny)?nx-ny:String(x).localeCompare(String(y),undefined,{numeric:true,sensitivity:'base'});return direction==='asc'?d:-d});b.grid=rows.concat(Array.from({length:Math.max(0,60-rows.length)},()=>Array(20).fill(''))).slice(0,60);persist();window.drawGrid(b);toast('Sorted by '+letters[col])};
window.ethanFilter=()=>{const b=book();if(!b)return;let bar=$('#eoFilterBar');if(bar){bar.remove();return}bar=document.createElement('div');bar.id='eoFilterBar';bar.style.cssText='padding:8px;background:#f2f6fa;display:flex;gap:8px;flex-wrap:wrap';bar.innerHTML=(b.grid[0]||[]).map((v,i)=>{if(!String(v||'').trim())return'';const vals=[...new Set(b.grid.slice(1).map(r=>String(r[i]??'')).filter(Boolean))];return '<label>'+esc(v)+' <select data-col="'+i+'" onchange="ethanApplyFilter(this)"><option value="">All</option>'+vals.map(x=>'<option>'+esc(x)+'</option>').join('')+'</select></label>'}).join('')||'Add headings in row 1 to enable filters';$('#sheetGrid').insertAdjacentElement('beforebegin',bar)};
window.ethanApplyFilter=el=>{const b=book(),c=+el.dataset.col,v=el.value;$$('#sheetGrid tbody tr').forEach((tr,i)=>tr.style.display=!v||i===0||String(b.grid[i]?.[c]??'')===v?'':'none')};
window.ethanConditional=()=>{const b=book();if(!b)return;const op=prompt('Rule: greater, less, or contains','greater');if(!op)return;const limit=prompt('Value to compare','0');if(limit===null)return;selected().forEach(p=>{const x=b.grid[p.r]?.[p.c]??'',ok=op==='greater'?Number(x)>Number(limit):op==='less'?Number(x)<Number(limit):String(x).toLowerCase().includes(limit.toLowerCase()),k=p.r+','+p.c;b.styles=b.styles||{};b.styles[k]=(b.styles[k]||'').replace(/eo-(good|alert)/g,'').trim()+(ok?' eo-good':' eo-alert')});persist();window.drawGrid(b);toast('Conditional formatting applied')};
window.ethanFill=()=>{const b=book();if(!b)return;const ps=selected();if(ps.length<2)return toast('Select a source cell and destination range');const top=Math.min(...ps.map(p=>p.r)),left=Math.min(...ps.map(p=>p.c)),v=b.grid[top][left];ps.forEach(p=>{if(p.r!==top||p.c!==left)b.grid[p.r][p.c]=v});persist();window.drawGrid(b)};
window.ethanChart=()=>{const b=book();if(!b)return;const ps=selected();if(ps.length<2)return toast('Select at least two cells');const labels=ps.map(p=>addr(p.r,p.c)),values=ps.map(p=>Number(b.grid[p.r]?.[p.c])||0),box=document.createElement('div');box.style.cssText='position:fixed;inset:5%;z-index:99999;background:white;padding:20px;border:1px solid #ccd;box-shadow:0 10px 50px #0004;overflow:auto';box.innerHTML='<button style="float:right" onclick="this.parentNode.remove()">Close</button><h2>Ethan Excel Chart</h2><canvas id="eoChart" width="1000" height="420" style="max-width:100%"></canvas>';document.body.appendChild(box);const c=$('#eoChart'),ctx=c.getContext('2d'),max=Math.max(1,...values);values.forEach((v,i)=>{const x=55+i*900/values.length,y=370-v/max*320;ctx.fillStyle='#1769aa';ctx.fillRect(x,y,45,370-y);ctx.fillStyle='#334';ctx.fillText(labels[i],x,395)})};
function xlsx(){if(window.XLSX)return Promise.resolve();return new Promise((resolve,reject)=>{if(window._ethanXlsxLoading){window._ethanXlsxLoading.then(resolve,reject);return}window._ethanXlsxLoading=new Promise((ok,no)=>{const s=document.createElement('script');s.src='https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';s.onload=ok;s.onerror=no;document.head.appendChild(s)});window._ethanXlsxLoading.then(resolve,reject)})}
window.ethanXlsxExport=async()=>{const b=book();if(!b)return;try{await xlsx();ensure(b);const w=XLSX.utils.book_new();b.worksheets.forEach((s,i)=>{const rows=Array.from({length:60},(_,r)=>Array.from({length:20},(_,c)=>{const raw=s.grid?.[r]?.[c]??'';if(typeof raw==='string'&&raw.startsWith('=')){const cached=window.ethanAdvancedFormulaEvaluate?.(raw,s.grid);const cell={t:typeof cached==='number'?'n':'s',v:cached===undefined?'':cached};cell.f=raw.slice(1);return cell}return raw}));const ws=XLSX.utils.aoa_to_sheet(rows);const base=(s.name||'Sheet'+(i+1)).replace(/[\\\\/?*\\[\\]:]/g,' ').trim().slice(0,31)||'Sheet'+(i+1);let name=base,n=2;while(w.SheetNames.includes(name))name=(base.slice(0,26)+' '+n++).slice(0,31);XLSX.utils.book_append_sheet(w,ws,name)});XLSX.writeFile(w,(b.title||'Ethan-Workbook').replace(/[\\/:*?"<>|]/g,'-')+'.xlsx');toast('Workbook exported with formulas')}catch(e){toast('XLSX export failed: '+(e?.message||'Check connection'))}};
window.ethanXlsxImport=async e=>{const f=e.target.files?.[0],b=book();if(!f||!b)return;try{if(!/\\.(xlsx|xls)$/i.test(f.name))throw new Error('Choose an Excel .xlsx or .xls workbook');await xlsx();const w=XLSX.read(await f.arrayBuffer(),{type:'array',cellDates:false,raw:true});if(!w.SheetNames?.length)throw new Error('The workbook contains no worksheets');const stamp=Date.now();b.worksheets=w.SheetNames.map((n,i)=>{const ws=w.Sheets[n],ref=ws?.['!ref'],range=ref?XLSX.utils.decode_range(ref):{s:{r:0,c:0},e:{r:-1,c:-1}};const grid=Array.from({length:60},(_,r)=>Array.from({length:20},(_,c)=>{if(r<range.s.r||r>range.e.r||c<range.s.c||c>range.e.c)return'';const cell=ws[XLSX.utils.encode_cell({r,c})];if(!cell)return'';if(cell.f)return'='+cell.f;return cell.w??(cell.v instanceof Date?cell.v.toISOString():cell.v??'')}));return{id:'import-'+stamp+'-'+i,name:String(n||'Sheet'+(i+1)).slice(0,31),grid,styles:{},formats:{},rules:[],validation:{}}});b.activeWorksheetId=b.worksheets[0].id;const active=b.worksheets[0];Object.assign(b,{grid:active.grid,styles:active.styles,formats:active.formats,rules:active.rules});persist();window.drawGrid(b);renderTabs();toast('Imported '+w.SheetNames.length+' worksheet(s); formulas retained')}catch(err){toast('Could not import XLSX: '+(err?.message||'Invalid workbook'))}finally{e.target.value=''}};
window.ethanBackup=()=>{const b=book();if(!b)return;ensure(b);persist();const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([JSON.stringify(b,null,2)],{type:'application/json'}));a.download=(b.title||'Workbook')+'.json';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000)};
let copied='';
function bindGrid(){const g=$('#sheetGrid');if(!g||g.dataset.eoBound)return;g.dataset.eoBound='1';g.addEventListener('click',e=>{const td=e.target.closest('td[data-r]');if(!td)return;const p={r:+td.dataset.r,c:+td.dataset.c};if(e.shiftKey){rangeStart=rangeStart||pos();rangeEnd=p}else{rangeStart=p;rangeEnd=p}setTimeout(()=>{selected().forEach(x=>{const t=$('#sheetGrid td[data-r="'+x.r+'"][data-c="'+x.c+'"]');if(t)t.classList.add(x.r===p.r&&x.c===p.c?'sel':'rangeSelected')})},0)});g.addEventListener('paste',e=>{if(!e.target.closest('td[data-r]'))return;e.preventDefault();paste(e.clipboardData.getData('text/plain'))});g.addEventListener('keydown',e=>{if(!(e.ctrlKey||e.metaKey))return;if(e.key.toLowerCase()==='c'){const b=book();copied=selected().map(p=>b.grid[p.r]?.[p.c]??'').join('\\t');e.preventDefault();navigator.clipboard?.writeText(copied).catch(()=>{})}if(e.key.toLowerCase()==='v'){e.preventDefault();navigator.clipboard?.readText().then(paste).catch(()=>paste(copied))}})}
function paste(t){const b=book();if(!b)return;const a=pos(),rows=String(t).replace(/\\r/g,'').split('\\n').map(x=>x.split('\\t'));rows.forEach((row,ri)=>row.forEach((v,ci)=>{if(a.r+ri<60&&a.c+ci<20)b.grid[a.r+ri][a.c+ci]=v}));persist();window.drawGrid(b);toast('Range pasted')}

 /* Professional validation rules for selected cells/ranges. */
 window.ethanSetValidation=()=>{
  const b=book();if(!b)return;ensure(b);
  const type=(prompt('Validation type: list, whole, decimal, date, textlength','list')||'').trim().toLowerCase();if(!type)return;
  let rule={type};
  if(type==='list'){const raw=prompt('Allowed values, separated by commas','Yes,No,Pending');if(raw===null)return;rule.values=raw.split(',').map(x=>x.trim()).filter(Boolean);if(!rule.values.length)return toast('Enter at least one allowed value')}
  else if(type==='whole'||type==='decimal'||type==='textlength'){const min=prompt('Minimum value or length','0');if(min===null)return;const max=prompt('Maximum value or length','100');if(max===null)return;rule.min=Number(min);rule.max=Number(max);if(!Number.isFinite(rule.min)||!Number.isFinite(rule.max)||rule.min>rule.max)return toast('Enter a valid minimum and maximum');if(type==='textlength'&&(!Number.isInteger(rule.min)||!Number.isInteger(rule.max)||rule.min<0))return toast('Enter valid character limits')}
  else if(type==='date'){const min=prompt('Earliest date (YYYY-MM-DD)','2026-01-01');if(min===null)return;const max=prompt('Latest date (YYYY-MM-DD)','2030-12-31');if(max===null)return;if(Number.isNaN(Date.parse(min))||Number.isNaN(Date.parse(max))||min>max)return toast('Enter valid date boundaries');rule.min=min;rule.max=max}
  else return toast('Choose list, whole, decimal, date, or textlength');
  b.validation=b.validation||{};const cells=selected();cells.forEach(pos=>{b.validation[pos.r+','+pos.c]=rule});persist();window.drawGrid(b);toast('Validation applied to '+cells.length+' cell(s)')
 };
 window.ethanClearValidation=()=>{const b=book();if(!b)return;selected().forEach(pos=>delete b.validation?.[pos.r+','+pos.c]);persist();window.drawGrid(b);toast('Validation cleared')};
 window.ethanChooseValidated=td=>{const b=book();if(!b||!td)return;const rule=b.validation?.[td.dataset.r+','+td.dataset.c];if(!rule||rule.type!=='list')return;const vals=rule.values||[];const answer=prompt('Choose an allowed value:\n'+vals.map((v,i)=>(i+1)+'. '+v).join('\n'),'1');if(answer===null)return;const n=Number(answer),value=Number.isInteger(n)&&n>=1&&n<=vals.length?vals[n-1]:answer;if(!vals.includes(value))return toast('Choose one of the listed values');b.grid[+td.dataset.r][+td.dataset.c]=value;persist();window.drawGrid(b)};
 window.ethanValidateValue=(value,rule)=>{if(!rule)return true;const v=String(value??'');if(!v.trim())return true;switch(rule.type){case'list':return(rule.values||[]).includes(v);case'whole':return /^[-+]?\\d+$/.test(v)&&Number(v)>=rule.min&&Number(v)<=rule.max;case'decimal':return v.trim()!==''&&Number.isFinite(Number(v))&&Number(v)>=rule.min&&Number(v)<=rule.max;case'textlength':return v.length>=rule.min&&v.length<=rule.max;case'date':return /^\\d{4}-\\d{2}-\\d{2}$/.test(v)&&v>=rule.min&&v<=rule.max;default:return true}};
 const validationStyle=document.createElement('style');validationStyle.textContent='.sheet td.validatedCell{box-shadow:inset 0 -2px 0 #2b78c5}.sheet td.validationError{background:#ffe1e1!important;outline:2px solid #c62828!important}';document.head.appendChild(validationStyle);
 const previousDraw=window.drawGrid;
 window.drawGrid=function(b){previousDraw(b);const grid=$('#sheetGrid');if(!grid)return;grid.querySelectorAll('td[data-r][data-c]').forEach(td=>{const rule=b.validation?.[td.dataset.r+','+td.dataset.c];if(!rule)return;td.classList.add('validatedCell');td.dataset.validationType=rule.type;td.title=rule.type==='list'?'Allowed: '+(rule.values||[]).join(', '):'Validation: '+rule.type+' ('+rule.min+' to '+rule.max+')'})};
 const grid=$('#sheetGrid');if(grid&&!grid.dataset.validationV2){grid.dataset.validationV2='1';grid.addEventListener('focusin',e=>{const td=e.target.closest('td[data-r][data-c]');if(td)td.dataset.validationOriginal=book()?.grid?.[+td.dataset.r]?.[+td.dataset.c]??''});grid.addEventListener('focusout',e=>{const td=e.target.closest('td[data-r][data-c]');if(!td)return;const b=book(),rule=b?.validation?.[td.dataset.r+','+td.dataset.c];if(!rule)return;const value=td.dataset.raw!==undefined?td.dataset.raw:td.innerText;if(!window.ethanValidateValue(value,rule)){b.grid[+td.dataset.r][+td.dataset.c]=td.dataset.validationOriginal??'';delete td.dataset.raw;persist();window.drawGrid(b);toast('Invalid entry. Value must meet the cell validation rule.')}},true);grid.addEventListener('dblclick',e=>{const td=e.target.closest('td[data-r][data-c]');if(td&&book()?.validation?.[td.dataset.r+','+td.dataset.c]?.type==='list'){e.preventDefault();window.ethanChooseValidated(td)}})}
window.ethanFormulaLibrary=()=>{const f=['=SUM(A1:A10)','=AVERAGE(B2:B20)','=COUNT(A1:A20)','=COUNTA(A1:A20)','=IF(B2>=50,"Pass","Fail")','=ROUND(C2*1.075,2)','=MIN(D2:D20)','=MAX(D2:D20)','=PRODUCT(A1:A5)','=ABS(B2)','=LEN(A2)','=LEFT(A2,3)','=RIGHT(A2,4)','=CONCAT(A2," ",B2)','=COUNTIF(C2:C20,">=50")','=SUMIF(A2:A20,"Sales",B2:B20)'];const html=f.map(x=>'<div class="item"><code>'+esc(x)+'</code><button class="btn sm" onclick="document.getElementById(\'formulaBar\').value='+JSON.stringify(x)+';applyFormula();closeModal()">Insert</button></div>').join('');window.modal('Ethan Excel Formula Library',html,window.closeModal);$('#modalSave').textContent='Close'};
function install(){const b=book();if(b)ensure(b);inject();if(b)renderTabs();bindGrid()}

/* v20.1: additional function calculations, structural edits and local version snapshots. */
(function(){
 const $=s=>document.querySelector(s);
 const orig=window.displayCell;
 const esc=s=>String(s??'').replace(/^["']|["']$/g,'');
 function split(s){let a=[],v='',d=0,q='';for(let i=0;i<s.length;i++){let c=s[i];if(q){v+=c;if(c===q&&s[i-1]!=='\\')q='';continue}if(c==='"'||c==="'"){q=c;v+=c}else if(c==='('){d++;v+=c}else if(c===')'){d--;v+=c}else if(c===','&&!d){a.push(v.trim());v=''}else v+=c}if(v.trim())a.push(v.trim());return a}
 function refs(s){const m=/^([A-T])(\d+):([A-T])(\d+)$/i.exec(s.trim());if(!m)return[];let out=[],c1=m[1].toUpperCase().charCodeAt(0)-65,c2=m[3].toUpperCase().charCodeAt(0)-65,r1=+m[2]-1,r2=+m[4]-1;for(let r=Math.min(r1,r2);r<=Math.max(r1,r2);r++)for(let c=Math.min(c1,c2);c<=Math.max(c1,c2);c++)out.push({r,c});return out}
 function val(v){if(typeof v==='string'&&v[0]==='=')return Number(orig(v,window.ethanGetState().sheets.find(x=>x.id===window.ethanGetCurrentSheet())?.grid)||0);return v}
 window.displayCell=function(raw,g){
  if(typeof raw!=='string'||raw[0]!=='=')return orig(raw,g);
  const f=raw.slice(1).trim(),m=/^(PRODUCT|ABS|LEN|LEFT|RIGHT|CONCAT|COUNTIF|SUMIF)\((.*)\)$/i.exec(f);
  if(!m)return orig(raw,g);
  const fn=m[1].toUpperCase(),a=split(m[2]),getRange=x=>refs(x).map(p=>g?.[p.r]?.[p.c]??'');
  try{
   if(fn==='PRODUCT'){const n=getRange(a[0]).map(Number).filter(Number.isFinite);return n.reduce((x,y)=>x*y,1)}
   if(fn==='ABS')return Math.abs(Number(a[0].replace(/[A-T]\d+/gi,x=>g?.[+x.match(/\d+/)[0]-1]?.[x.charCodeAt(0)-65]??0)));
   if(fn==='LEN')return esc(a[0]).length;
   if(fn==='LEFT'||fn==='RIGHT'){const v=esc(a[0]).replace(/^([A-T]\d+)$/i,(_,x)=>String(g?.[+x.match(/\d+/)[0]-1]?.[x.charCodeAt(0)-65]??''));const n=Math.max(0,Number(a[1]||1));return fn==='LEFT'?v.slice(0,n):v.slice(-n)}
   if(fn==='CONCAT')return a.map(x=>{const z=/^([A-T])(\d+)$/i.exec(x);return z?String(g?.[+z[2]-1]?.[z[1].toUpperCase().charCodeAt(0)-65]??''):esc(x)}).join('');
   if(fn==='COUNTIF'||fn==='SUMIF'){const r=getRange(a[0]),crit=esc(a[1]),sum=fn==='SUMIF'?getRange(a[2]):r;const match=v=>{const q=/^(>=|<=|<>|>|<|=)(.*)$/.exec(crit);if(!q)return String(v).toLowerCase()===crit.toLowerCase();const n=Number(v),t=Number(q[2]);return q[1]==='>'?n>t:q[1]==='<'?n<t:q[1]==='>='?n>=t:q[1]==='<='?n<=t:q[1]==='<>'?String(v)!==q[2]:String(v)===q[2]};const yes=r.map(match);return fn==='COUNTIF'?yes.filter(Boolean).length:sum.reduce((n,v,i)=>n+(yes[i]?Number(v)||0:0),0)}
  }catch(e){return '#ERR!'}return orig(raw,g)
 };
 function b(){return window.ethanGetState().sheets.find(x=>x.id===window.ethanGetCurrentSheet())}
 function persist(){window.ethanSave()}
 window.ethanInsertRow=()=>{const x=b();if(!x)return;const r=window.getXlCell().r;x.grid.splice(r,0,Array(20).fill(''));x.grid.length=60;persist();window.drawGrid(x)};
 window.ethanDeleteRow=()=>{const x=b();if(!x)return;const r=window.getXlCell().r;if(!confirm('Delete row '+(r+1)+'?'))return;x.grid.splice(r,1);x.grid.push(Array(20).fill(''));persist();window.drawGrid(x)};
 window.ethanInsertColumn=()=>{const x=b();if(!x)return;const c=window.getXlCell().c;x.grid.forEach(row=>{row.splice(c,0,'');row.length=20});persist();window.drawGrid(x)};
 window.ethanDeleteColumn=()=>{const x=b();if(!x)return;const c=window.getXlCell().c;if(!confirm('Delete column '+String.fromCharCode(65+c)+'?'))return;x.grid.forEach(row=>{row.splice(c,1);row.push('')});persist();window.drawGrid(x)};
 window.ethanSaveVersion=()=>{const x=b();if(!x)return;x.versions=x.versions||[];x.versions.unshift({time:Date.now(),grid:JSON.parse(JSON.stringify(x.grid)),worksheets:JSON.parse(JSON.stringify(x.worksheets||[]))});x.versions=x.versions.slice(0,10);persist();toast('Workbook version saved')};
 window.ethanVersionHistory=()=>{const x=b();if(!x)return;const vs=x.versions||[];const html=vs.length?vs.map((v,i)=>'<div class="item"><span class="grow">'+new Date(v.time).toLocaleString()+'</span><button class="btn sm" onclick="ethanRestoreVersion('+i+')">Restore</button></div>').join(''):'<p>No saved versions yet. Use Save Version to create a restore point.</p>';window.modal('Workbook version history',html,window.closeModal);$('#modalSave').textContent='Close'};
 window.ethanRestoreVersion=i=>{const x=b(),v=x?.versions?.[i];if(!v||!confirm('Restore this saved workbook version?'))return;x.grid=JSON.parse(JSON.stringify(v.grid));if(v.worksheets?.length)x.worksheets=JSON.parse(JSON.stringify(v.worksheets));persist();window.drawGrid(x);window.closeModal();toast('Workbook restored')};
 const old=window.excelTab;window.excelTab=function(tab,btn){old?.(tab,btn);const host=$('#excelRibbonBody');if(host&&!$('#eoStructureTools'))host.insertAdjacentHTML('beforeend','<div id="eoStructureTools" class="eo-pro-group"><b>Rows & columns</b><button onclick="ethanInsertRow()">Insert row</button><button onclick="ethanDeleteRow()">Delete row</button><button onclick="ethanInsertColumn()">Insert column</button><button onclick="ethanDeleteColumn()">Delete column</button><button onclick="ethanSaveVersion()">Save version</button><button onclick="ethanVersionHistory()">Version history</button></div>')};
})();

const oldExcelTab=window.excelTab;window.excelTab=function(tab,btn){oldExcelTab?.(tab,btn);inject()};
const oldDraw=window.drawGrid;window.drawGrid=function(b){oldDraw(b);install()};
const oldOpen=window.openSheet;window.openSheet=function(id){oldOpen(id);install()};
const oldSave=window.saveSheet;window.saveSheet=function(){oldSave();persist()};
document.addEventListener('DOMContentLoaded',install);setTimeout(install,0);

/* v27: practical number formats and reliable validation event delegation. */
window.ethanApplyNumberFormat=(kind)=>{
 const b=book();if(!b)return;ensure(b);b.formats=b.formats||{};
 const formats={general:null,number:'number',currency:'currency',percent:'percent',date:'date',accounting:'accounting'};
 if(!(kind in formats))return;
 selected().forEach(p=>{const k=p.r+','+p.c;if(formats[kind]===null)delete b.formats[k];else b.formats[k]=formats[kind]});
 persist();window.drawGrid(b);toast(kind==='general'?'General format applied':kind+' format applied')
};
window.ethanCellFormat=(kind)=>{
 if(['currency','percent'].includes(kind))return window.ethanApplyNumberFormat(kind);
 const b=book();if(!b)return;ensure(b);b.styles=b.styles||{};
 selected().forEach(p=>{const k=p.r+','+p.c;if(kind==='clear'){delete b.styles[k];delete b.formats?.[k];return}const cl='eo-'+kind,old=(b.styles[k]||'').split(/\\s+/).filter(Boolean).filter(x=>x!==cl);old.push(cl);b.styles[k]=old.join(' ')});
 persist();window.drawGrid(b)
};
function formatExcelValue(raw,kind){
 if(raw==null||raw==='')return '';
 if(typeof raw==='string'&&raw.startsWith('='))raw=window.displayCell(raw,book()?.grid);
 if(kind==='date'){
  const d=raw instanceof Date?raw:new Date(raw);
  return Number.isNaN(d.getTime())?String(raw):d.toLocaleDateString(undefined,{year:'numeric',month:'2-digit',day:'2-digit'});
 }
 const n=typeof raw==='number'?raw:(String(raw).trim()===''?NaN:Number(String(raw).replace(/,/g,'')));
 if(!Number.isFinite(n))return String(raw);
 if(kind==='currency'||kind==='accounting')return new Intl.NumberFormat('en-NG',{style:'currency',currency:'NGN',minimumFractionDigits:2,maximumFractionDigits:2}).format(n);
 if(kind==='percent')return new Intl.NumberFormat('en-NG',{style:'percent',minimumFractionDigits:0,maximumFractionDigits:2}).format(n);
 if(kind==='number')return new Intl.NumberFormat('en-NG',{minimumFractionDigits:2,maximumFractionDigits:2}).format(n);
 return String(raw);
}
const priorDrawFormats=window.drawGrid;
window.drawGrid=function(b){priorDrawFormats(b);if(!b)return;const grid=$('#sheetGrid');if(!grid)return;grid.querySelectorAll('td[data-r][data-c]').forEach(td=>{const k=td.dataset.r+','+td.dataset.c,kind=b.formats?.[k];if(kind){td.dataset.numberFormat=kind;td.textContent=formatExcelValue(b.grid?.[+td.dataset.r]?.[+td.dataset.c]??'',kind);td.title=(td.title?td.title+' · ':'')+'Number format: '+kind}})};
document.addEventListener('focusin',e=>{const td=e.target.closest?.('#sheetGrid td[data-r][data-c]');if(!td)return;const b=book(),k=td.dataset.r+','+td.dataset.c;if(b?.formats?.[k]){td.textContent=String(b.grid?.[+td.dataset.r]?.[+td.dataset.c]??'');td.dataset.raw=td.textContent}});
document.addEventListener('focusout',e=>{const td=e.target.closest?.('#sheetGrid td[data-r][data-c]');if(!td)return;const b=book();if(!b)return;const k=td.dataset.r+','+td.dataset.c;if(b.formats?.[k]&&td.dataset.raw!==undefined){b.grid[+td.dataset.r][+td.dataset.c]=String(td.dataset.raw).trim();delete td.dataset.raw;persist();setTimeout(()=>window.drawGrid(b),0)}},true);


/* v28: worksheet search and replace tools. */
let ethanFindState={term:'',matches:[],index:-1};
window.ethanFindNext=()=>{
 const b=book();if(!b)return;
 const term=prompt('Find in this worksheet','');if(term===null||!term)return;
 const needle=term.toLocaleLowerCase(),matches=[];
 for(let r=0;r<60;r++)for(let col=0;col<20;col++){
  const value=String(b.grid?.[r]?.[col]??'');
  if(value.toLocaleLowerCase().includes(needle))matches.push({r,c:col,value});
 }
 if(!matches.length){ethanFindState={term,matches:[],index:-1};return toast('No matches found')}
 ethanFindState={term,matches,index:0};
 const p=matches[0],td=$('#sheetGrid td[data-r="'+p.r+'"][data-c="'+p.c+'"]');
 if(td){td.scrollIntoView({block:'center',inline:'center'});td.click();td.focus()}
 toast('Match 1 of '+matches.length+' · '+addr(p.r,p.c));
};
window.ethanFindNextMatch=()=>{
 const s=ethanFindState;if(!s.matches.length)return window.ethanFindNext();
 s.index=(s.index+1)%s.matches.length;const p=s.matches[s.index],td=$('#sheetGrid td[data-r="'+p.r+'"][data-c="'+p.c+'"]');
 if(td){td.scrollIntoView({block:'center',inline:'center'});td.click();td.focus()}
 toast('Match '+(s.index+1)+' of '+s.matches.length+' · '+addr(p.r,p.c))
};
window.ethanReplaceAll=()=>{
 const b=book();if(!b)return;ensure(b);
 const term=prompt('Find what?','');if(term===null||!term)return;
 const replacement=prompt('Replace with?','');if(replacement===null)return;
 const needle=term.toLocaleLowerCase();let count=0;
 for(let r=0;r<60;r++)for(let col=0;col<20;col++){
  const value=b.grid?.[r]?.[col];if(value===undefined||value===null)continue;
  const raw=String(value);if(!raw.toLocaleLowerCase().includes(needle))continue;
  const updated=raw.toLocaleLowerCase().split(needle).join(replacement);
  const updated=raw.replace(new RegExp(escaped,'gi'),()=>replacement);
  if(updated!==raw){b.grid[r][col]=updated;count++}
 }
 if(!count)return toast('No matching cells found');
 persist();window.drawGrid(b);toast('Replaced text in '+count+' cell(s)')
};

const timer=setInterval(()=>{const b=book();if(b&&!$('#sheetWorkspace')?.classList.contains('hidden'))persist()},20000);
try{const v=$('.versionPill');if(v)v.textContent='Executive Suite v23'}catch{}
})();