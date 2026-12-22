/* Ethan AI — private, browser-based assistant. No provider API key or server required. */
(()=>{
'use strict';
const MODEL_HINTS=['Qwen2-0.5B-Instruct-q4f16_1-MLC','Qwen2.5-0.5B-Instruct-q4f16_1-MLC'];
let engine=null, loading=false, busy=false, history=[];
const $=s=>document.querySelector(s);
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
function activePage(){return document.querySelector('.page.active')?.id||'page-home'}
function getContext(){
 const page=activePage();
 if(page==='page-word'){const e=$('#wordEditor');return e?.innerText?.trim().slice(0,10000)||''}
 if(page==='page-excel'){
  const book=window.ethanGetState?.().sheets.find(x=>x.id===window.ethanGetCurrentSheet());
  const grid=book?.grid||[];
  const rows=grid.slice(0,30).filter(r=>r.some(v=>String(v??'').trim())).map(r=>r.slice(0,12).join(' | ')).join('\\n');
  return 'Workbook: '+(book?.title||'')+'\\nSelected cell: '+($('#cellName')?.textContent||'')+'\\nFormula/value: '+($('#formulaBar')?.value||'')+'\\nVisible data sample (rows):\\n'+rows;
 }
 if(page==='page-presentation'){return 'Presentation slide title: '+($('#slideLiveTitle')?.innerText||$('#slideTitle')?.value||'')+'\nSlide content: '+($('#slideLiveBody')?.innerText||$('#slideBody')?.value||'')}
 return '';
}
function mount(){
 if($('#ethanAiLauncher'))return;
 const css=document.createElement('style');css.textContent=`
 #ethanAiLauncher{position:fixed;right:22px;bottom:22px;z-index:9998;border:0;border-radius:999px;background:#0b3a78;color:#fff;padding:13px 19px;font-weight:800;box-shadow:0 8px 28px #08264c44;cursor:pointer}
 #ethanAiPanel{position:fixed;z-index:9999;right:20px;bottom:82px;width:min(430px,calc(100vw - 28px));height:min(690px,calc(100vh - 115px));background:#fff;color:#172033;border:1px solid #dbe3ee;border-radius:18px;box-shadow:0 18px 60px #0b1c3540;display:none;overflow:hidden;font:14px/1.45 system-ui,sans-serif}
 #ethanAiPanel.open{display:flex;flex-direction:column}#ethanAiPanel *{box-sizing:border-box}
 .eai-head{padding:15px 17px;background:#0b3a78;color:white;display:flex;align-items:center;justify-content:space-between}
 .eai-head b{font-size:16px}.eai-head small{display:block;opacity:.8;font-size:11px}
 .eai-close{background:transparent;color:white;border:0;font-size:23px;cursor:pointer}
 .eai-tools{padding:12px 14px;border-bottom:1px solid #e7edf4;background:#f8fafc}
 .eai-tools select,.eai-tools button{border:1px solid #d5dfeb;background:#fff;border-radius:8px;padding:8px;font:inherit}
 .eai-tools select{width:100%;margin-bottom:7px}.eai-row{display:flex;gap:7px;align-items:center}.eai-row button{cursor:pointer}
 #eaiStatus{font-size:11px;color:#52647a;margin-top:7px;min-height:16px}
 #eaiProgress{width:100%;height:5px;accent-color:#0b3a78}
 #eaiMessages{padding:14px;overflow:auto;flex:1;background:#f5f8fc}
 .eai-msg{padding:10px 12px;border-radius:12px;margin:0 0 10px;white-space:pre-wrap;overflow-wrap:anywhere;max-width:95%}
 .eai-msg.user{background:#e0edff;margin-left:auto}.eai-msg.assistant{background:white;border:1px solid #e3eaf2}
 .eai-compose{padding:12px;border-top:1px solid #e4eaf1;background:white}
 #eaiInput{width:100%;min-height:74px;resize:vertical;border:1px solid #d5dfeb;border-radius:10px;padding:10px;font:inherit}
 .eai-actions{display:flex;gap:7px;justify-content:space-between;margin-top:8px;flex-wrap:wrap}
 .eai-actions button{border:0;border-radius:8px;padding:9px 12px;cursor:pointer;font-weight:700}
 #eaiSend{background:#0b3a78;color:white}#eaiUse{background:#e8f1ff;color:#0b3a78}#eaiClear{background:#f1f4f8;color:#39465a}
 .eai-shortcuts{display:flex;gap:6px;flex-wrap:wrap;margin-top:8px}.eai-shortcuts button{font-size:11px;padding:6px 8px}
 @media(max-width:560px){#ethanAiLauncher{right:12px;bottom:12px}#ethanAiPanel{right:8px;bottom:68px;width:calc(100vw - 16px);height:calc(100vh - 85px)}}
 `;
 document.head.appendChild(css);
 const launch=document.createElement('button');launch.id='ethanAiLauncher';launch.textContent='✦ Ethan AI';launch.setAttribute('aria-label','Open Ethan AI assistant');
 launch.onclick=()=>$('#ethanAiPanel').classList.toggle('open');
 const openAssistant=()=>{panel.classList.add('open');$('#eaiInput')?.focus()};
 $('#ethanAiNav')?.addEventListener('click',openAssistant);
 $('#ethanAiHome')?.addEventListener('click',openAssistant);
 const panel=document.createElement('section');panel.id='ethanAiPanel';panel.setAttribute('aria-label','Ethan AI Assistant');
 panel.innerHTML=`<div class="eai-head"><div><b>✦ Ethan AI</b><small>Private browser-based intelligence</small></div><button class="eai-close" id="eaiClose" aria-label="Close">×</button></div>
 <div class="eai-tools"><select id="eaiModel"><option value="auto">Recommended lightweight model (Qwen 0.5B)</option></select><div class="eai-row"><button id="eaiLoad">Load browser AI</button><button id="eaiContext">Use current document</button></div><div class="eai-row" style="margin-top:7px"><button id="eaiUploadBtn" type="button">＋ Upload document</button><input id="eaiUpload" type="file" accept=".pdf,.docx,.xlsx,.xls,.pptx,.txt,.csv" multiple hidden></div><div id="eaiUploadStatus" style="font-size:11px;color:#52647a;margin-top:6px">Add PDF, Word, Excel, PowerPoint, TXT or CSV files for analysis (up to 15 MB each).</div><div id="eaiStatus">Not loaded. First-time setup downloads model files to this browser.</div><progress id="eaiProgress" max="1" value="0" hidden></progress></div>
 <div id="eaiMessages"><div class="eai-msg assistant">Hello! I can help draft, rewrite, summarize, proofread, explain formulas and plan presentations. Load the browser model to begin. Your prompts and documents stay on this device during AI processing.</div></div>
 <div class="eai-compose"><textarea id="eaiInput" placeholder="Ask Ethan AI to write, explain, summarize or improve something..."></textarea><div class="eai-shortcuts"><button data-prompt="Rewrite the selected text in a clear, professional tone.">Rewrite</button><button data-prompt="Proofread this text and list corrections, then provide a corrected version.">Proofread</button><button data-prompt="Summarize this content into key points.">Summarize</button><button data-prompt="Create a professional presentation about the following topic. Return 6 to 8 slides using exactly this format for every slide: SLIDE: Title\\nCONTENT: concise bullet points. No introduction or conclusion outside the slides. Topic: ">Slide outline</button><button data-prompt="Suggest an Excel formula for this task: ">Excel formula</button><button data-prompt="Draft a formal professional business letter using the details I provide. Include date, recipient, subject, salutation, clear paragraphs, appropriate closing and placeholders for missing details. Do not invent names, dates or facts. Details: ">Draft letter</button><button data-prompt="Create a structured professional report from the details I provide. Include title, executive summary, background, objectives, findings, analysis, recommendations and conclusion where relevant. Use clear headings and tables when useful. Do not invent data. Report details: ">Create report</button><button data-prompt="Prepare a polished business proposal from the information I provide. Include executive summary, problem or opportunity, proposed solution, scope, deliverables, timeline, budget assumptions, benefits, terms and next steps. Clearly mark unknowns as placeholders. Proposal details: ">Business proposal</button><button data-prompt="Turn the details I provide into professional meeting minutes. Include meeting title, date, attendees, agenda, discussion summary, decisions, action items with owners and deadlines, and next meeting. Do not invent missing information. Meeting details: ">Meeting minutes</button><button data-prompt="Write a concise, professional email with a clear subject, greeting, purpose, key details, action requested and appropriate sign-off. Do not invent facts. Email details: ">Professional email</button></div><div class="eai-actions"><button id="eaiClear">Clear chat</button><div><button id="eaiUse">Insert into active document</button> <button id="eaiMakeSlides">Create slides</button> <button id="eaiSend">Send ↑</button></div></div></div>`;
 document.body.append(launch,panel);
 $('#eaiClose').onclick=()=>panel.classList.remove('open');
 $('#eaiLoad').onclick=loadModel;
 $('#eaiUploadBtn').onclick=()=>$('#eaiUpload').click();
 $('#eaiUpload').addEventListener('change',handleUploads);
 $('#eaiSend').onclick=send;
 $('#eaiInput').addEventListener('keydown',e=>{if(e.key==='Enter'&&!e.shiftKey){e.preventDefault();send()}});
 $('#eaiContext').onclick=()=>{const c=getContext();if(!c){status('No active document text found. Open Word, Excel or Presentation first.');return}$('#eaiInput').value=($('#eaiInput').value+'\n\n[Document context]\n'+c).trim();status('Current document context added to your prompt.')};
 $('#eaiUse').onclick=insertResult;
 $('#eaiMakeSlides').onclick=createSlidesFromResponse;
 $('#eaiClear').onclick=()=>{history=[];$('#eaiMessages').innerHTML='';status('Chat cleared.')};
 panel.querySelectorAll('[data-prompt]').forEach(b=>b.onclick=()=>{$('#eaiInput').value=b.dataset.prompt+'\n\n'+getContext();$('#eaiInput').focus()});
}
async function handleUploads(event){
 const files=[...(event.target.files||[])];if(!files.length)return;
 const statusEl=$('#eaiUploadStatus');statusEl.textContent='Reading '+files.length+' file(s)…';
 const parts=[];
 for(const file of files){
  try{
   if(file.size>15*1024*1024)throw new Error('File exceeds the 15 MB limit.');
   const ext=file.name.split('.').pop().toLowerCase();let extracted='';
   if(ext==='txt'||ext==='csv'){extracted=await file.text()}
   else if(ext==='pdf'){
    const pdfjs=await import('https://esm.sh/pdfjs-dist@4.10.38/legacy/build/pdf.mjs');
    pdfjs.GlobalWorkerOptions.workerSrc='https://unpkg.com/pdfjs-dist@4.10.38/legacy/build/pdf.worker.mjs';
    const pdf=await pdfjs.getDocument({data:await file.arrayBuffer()}).promise;const pages=[];
    for(let p=1;p<=Math.min(pdf.numPages,60);p++){const page=await pdf.getPage(p);const content=await page.getTextContent();pages.push(content.items.map(x=>x.str||'').join(' '))}
    extracted=pages.join('\n\n');
   }else if(ext==='docx'){
    const mammoth=await import('https://esm.sh/mammoth@1.9.0/mammoth.browser');
    const result=await mammoth.extractRawText({arrayBuffer:await file.arrayBuffer()});extracted=result.value||'';
   }else if(ext==='xlsx'||ext==='xls'){
    const XLSX=await import('https://esm.sh/xlsx@0.18.5');
    const book=XLSX.read(await file.arrayBuffer(),{type:'array'});extracted=book.SheetNames.map(name=>'SHEET: '+name+'\n'+XLSX.utils.sheet_to_csv(book.Sheets[name])).join('\n\n');
   }else if(ext==='pptx'){
    const JSZip=(await import('https://esm.sh/jszip@3.10.1')).default;
    const zip=await JSZip.loadAsync(await file.arrayBuffer());const names=Object.keys(zip.files).filter(n=>/^ppt\/slides\/slide\d+\.xml$/.test(n)).sort((a,b)=>Number(a.match(/slide(\d+)/)[1])-Number(b.match(/slide(\d+)/)[1]));
    const slides=[];
    for(const name of names){const xml=await zip.file(name).async('text');const doc=new DOMParser().parseFromString(xml,'application/xml');slides.push([...doc.getElementsByTagName('a:t')].map(n=>n.textContent).join(' '))}
    extracted=slides.map((s,i)=>'SLIDE '+(i+1)+':\n'+s).join('\n\n');
   }else throw new Error('Unsupported file type.');
   if(!extracted.trim())throw new Error('No readable text was found. This may be a scanned or image-only file.');
   parts.push('FILE: '+file.name+'\n'+extracted.slice(0,50000));
  }catch(err){parts.push('FILE: '+file.name+'\n[Could not extract: '+(err?.message||String(err))+']')}
 }
 const combined=parts.join('\n\n---\n\n').slice(0,100000);
 $('#eaiInput').value=($('#eaiInput').value?$('#eaiInput').value+'\n\n':'')+'[Uploaded document content for analysis]\n'+combined+'\n\n[End uploaded document content]\n\nPlease analyse the uploaded content and answer my next instruction.';
 statusEl.textContent=files.length+' file(s) processed. Extracted text added to your prompt. Press Send to analyse.';
 $('#eaiInput').focus();event.target.value='';
}
function status(t){$('#eaiStatus').textContent=t}
function addMsg(role,content){const d=document.createElement('div');d.className='eai-msg '+role;d.textContent=content;$('#eaiMessages').appendChild(d);$('#eaiMessages').scrollTop=$('#eaiMessages').scrollHeight;return d}
async function loadModel(){
 if(engine||loading)return;loading=true;$('#eaiLoad').disabled=true;$('#eaiProgress').hidden=false;
 try{
  if(!('gpu' in navigator)){throw new Error('This browser does not expose WebGPU. Try an up-to-date Chrome or Edge browser with supported graphics hardware.')}
  status('Loading browser AI engine…');
  const webllm=await import('https://esm.run/@mlc-ai/web-llm');
  const list=webllm.prebuiltAppConfig?.model_list||[];
  const model=list.find(x=>MODEL_HINTS.includes(x.model_id))||list.find(x=>/Qwen2.*0\.5B.*Instruct.*q4f16_1-MLC/i.test(x.model_id))||list.find(x=>/Qwen2.*0\.5B.*Instruct/i.test(x.model_id));
  if(!model)throw new Error('A supported lightweight Qwen 0.5B model was not found in the current WebLLM catalogue.');
  status('Preparing '+model.model_id+'… The first download may be several hundred MB.');
  engine=await webllm.CreateMLCEngine(model.model_id,{initProgressCallback:p=>{const bar=$('#eaiProgress');bar.value=p.progress||0;status(p.text||'Preparing model…')}});
  status('Ready. AI runs in this browser; no paid API key is used.');
  addMsg('assistant','Browser AI is ready. Ask your question below.');
 }catch(e){engine=null;status('Could not load browser AI: '+(e?.message||String(e)));addMsg('assistant','Model setup did not complete. Check WebGPU support and your internet connection, then try again.')}
 finally{loading=false;$('#eaiLoad').disabled=false;$('#eaiProgress').hidden=true}
}
async function send(){
 const prompt=$('#eaiInput').value.trim();if(!prompt||busy)return;
 if(!engine){status('Load browser AI before sending a prompt.');return}
 busy=true;$('#eaiSend').disabled=true;$('#eaiInput').value='';addMsg('user',prompt);
 const out=addMsg('assistant','Thinking…');
 const messages=[{role:'system',content:'You are Ethan AI, a practical office productivity assistant inside Ethan Office. Give accurate, clear, professional help. For Excel formulas, explain the formula and provide a ready-to-paste formula. Do not claim to have edited files. If information is uncertain, say so.'},...history,{role:'user',content:prompt}];
 try{
  const result=await engine.chat.completions.create({messages,temperature:0.45,max_tokens:900});
  const answer=result.choices?.[0]?.message?.content?.trim()||'I could not produce a response. Please try again.';
  out.textContent=answer;history.push({role:'user',content:prompt},{role:'assistant',content:answer});if(history.length>12)history=history.slice(-12);
 }catch(e){out.textContent='The local model could not complete this request: '+(e?.message||String(e))}
 finally{busy=false;$('#eaiSend').disabled=false;$('#eaiMessages').scrollTop=$('#eaiMessages').scrollHeight}
}
function createSlidesFromResponse(){
 const answer=[...document.querySelectorAll('#eaiMessages .eai-msg.assistant')].map(x=>x.textContent).filter(Boolean).at(-1)||'';
 if(!answer){status('Ask Ethan AI for a slide outline first.');return}
 const chunks=answer.split(/(?=^\s*SLIDE\s*:\s*)/im).filter(x=>/^\s*SLIDE\s*:/i.test(x));
 const slides=chunks.map(chunk=>{
  const title=(chunk.match(/^\s*SLIDE\s*:\s*(.+)$/im)||[])[1]?.trim();
  const body=(chunk.match(/^\s*CONTENT\s*:\s*([\s\S]*?)(?=^\s*SLIDE\s*:|$)/im)||[])[1]?.trim();
  return title?{title:title.replace(/^[-*#]+\s*/,''),body:(body||'').replace(/^\s*[-*]\s*/gm,'• ').slice(0,1800),notes:''}:null;
 }).filter(Boolean).slice(0,15);
 if(!slides.length){status('No slide markers found. Use the Slide outline shortcut, then try again.');return}
 const state=window.ethanGetState?.();if(!state?.presentations){status('Presentation workspace is unavailable.');return}
 const id='ai-'+Date.now().toString(36);
 state.presentations.unshift({id,title:slides[0].title||'AI Presentation',slides,theme:'navy',transition:'fade',updated:Date.now()});
 window.ethanSave?.();$('#ethanAiPanel').classList.remove('open');
 if(typeof window.openPres==='function')window.openPres(id);
 status('Created '+slides.length+' slides. Review and save your presentation.');
}
function insertResult(){
 const answer=[...document.querySelectorAll('#eaiMessages .eai-msg.assistant')].map(x=>x.textContent).filter(Boolean).at(-1);
 if(!answer){status('There is no AI response to insert yet.');return}
 const page=activePage();
 if(page==='page-word'&&$('#wordEditor')){
  const el=$('#wordEditor');el.focus();document.execCommand('insertText',false,answer);el.dispatchEvent(new Event('input',{bubbles:true}));status('Response inserted into Ethan Word. Review and save your document.');return;
 }
 if(page==='page-excel'&&$('#formulaBar')){$('#formulaBar').value=answer;$('#formulaBar').focus();status('Response placed in the Excel formula bar. Check it, then press Enter or ✓.');return}
 if(page==='page-presentation'){
  const el=$('#slideLiveBody');if(el){el.focus();document.execCommand('insertText',false,answer);el.dispatchEvent(new Event('input',{bubbles:true}));status('Response inserted into the active slide. Review it.');return}
 }
 if(navigator.clipboard?.writeText){navigator.clipboard.writeText(answer).then(()=>status('Copied response. Open a document and paste it.')).catch(()=>status('Open a document and copy the response manually.'))}
 else status('Open a document and copy the response manually.');
}
document.addEventListener('DOMContentLoaded',mount);if(document.readyState!=='loading')mount();
})();