import {setMessageContent,installMessageLinks} from './markdown.mjs';
import {jumpToQuote,quoteInText} from './jump.mjs';
import {WpsHost} from './host.mjs';
import {AgentToolEngine as ToolEngine} from './manual/agent.mjs';
import {verifiedTools,verifiedFeatures} from './engine/verification.mjs';
import {runTurn,budgetFor} from './agent.mjs';
import {trialSolution} from './recovery/trial.mjs';
import {ManualUI} from './manual/ui.mjs';
import {verifiedManual} from './manual/verification.mjs';
import {PresetUI} from './presets/ui.mjs';
import {runConsistency} from './consistency/workflow.mjs';
import {reportText} from './consistency/core.mjs';
import {renderConsistencyReport} from './consistency/ui.mjs';
import {ModelStore} from './model/settings.mjs';
import {completeWith,requestModel} from './model/client.mjs';
import {ModelUI} from './model/ui.mjs';
import {LearningUI} from './learning/ui.mjs';
import {watchServer} from './update.mjs';
import {insertAtCursor} from './insert.mjs';
import {TaskLanes} from './queue.mjs';
import {appendTrace,traceLine} from './trace.mjs';
import {ConversationHistory,HistoryUI} from './history.mjs';
import {SlashPresets,slashQuery} from './slash.mjs';
const consistencyReports=new Map(),documentCaches=new Map();
const $=id=>document.getElementById(id),token=document.querySelector('meta[name=session-token]').content;
const host=new WpsHost(window.Application||window.wps),sessions=new Map();
const lanes=new TaskLanes({onChange:()=>refreshControls()}),writing=()=>manualBusy||lanes.busy('agent'),anyBusy=()=>manualBusy||lanes.busy();
let mode='chat',current=null,manualBusy=false,settingsTab='models',learning=null;
function closePresetMenu(){$('preset-menu').hidden=true;$('presets').setAttribute('aria-expanded','false');}
function openPresetMenu(){const menu=$('preset-menu'),ui=window.presetUI;menu.replaceChildren();if(!ui){menu.textContent=$('presetsbox').textContent||'预设尚未载入';}else for(const group of ui.menu()){const label=document.createElement('div');label.className='preset-menu-label';label.textContent=group.label;menu.append(label);for(const item of group.items){const b=document.createElement('button');b.type='button';b.setAttribute('role','menuitem');b.textContent=(item.selected?'✓ ':'')+item.name;b.title=item.name;b.onclick=()=>{closePresetMenu();try{ui.choose(item.id);}catch(e){$('status').textContent=e.message;}context();};menu.append(b);}}const manage=document.createElement('button');manage.type='button';manage.className='preset-menu-manage';manage.setAttribute('role','menuitem');manage.textContent='管理预设…';manage.onclick=()=>{closePresetMenu();openSettings('presets');};menu.append(manage);menu.hidden=false;$('presets').setAttribute('aria-expanded','true');menu.querySelector('button')?.focus();}
function closeSettings(){const ui=window.manualUI;if(ui?.form.parentElement===$('manual-settings-editor')){for(const node of [ui.form,ui.result,ui.outputs])ui.root.insertBefore(node,ui.list);ui.closeForm();}window.presetUI?.setMode(mode);document.body.classList.remove('settings-open');$('settings-view').hidden=true;$('settings').setAttribute('aria-expanded','false');$('settings').focus();}
function openSettings(tab=settingsTab){if(anyBusy())return;settingsTab=tab;$('settings-view').hidden=false;document.body.classList.add('settings-open');$('settings').setAttribute('aria-expanded','true');for(const b of document.querySelectorAll('[data-settings-tab]'))b.setAttribute('aria-pressed',String(b.dataset.settingsTab===tab));for(const p of document.querySelectorAll('[data-settings-pane]'))p.hidden=p.dataset.settingsPane!==tab;if(tab==='models')modelUI.toggle(true);if(tab==='presets'){window.presetUI?.setMode(mode==='manual'?'chat':mode);$('presetsbox').open=true;}$('settings-back').focus();}
new MutationObserver(()=>{$('settings-status').textContent=$('status').textContent;$('status').classList.remove('full');}).observe($('status'),{childList:true,characterData:true,subtree:true});$('status').onclick=()=>$('status').classList.toggle('full');
$('settings').onclick=()=>openSettings();$('settings-back').onclick=closeSettings;$('presets').onclick=()=>$('preset-menu').hidden?openPresetMenu():closePresetMenu();document.addEventListener('mousedown',e=>{if(!$('preset-menu').hidden&&!e.target.closest('#preset-menu,#presets'))closePresetMenu();});for(const b of document.querySelectorAll('[data-settings-tab]'))b.onclick=()=>openSettings(b.dataset.settingsTab);document.addEventListener('keydown',e=>{if(e.key==='Escape'&&!$('preset-menu').hidden){e.preventDefault();closePresetMenu();$('presets').focus();}else if(e.key==='Escape'&&!$('settings-view').hidden){e.preventDefault();closeSettings();}});
$('manual-settings-actions').addEventListener('click',e=>{if(e.target.closest('button')){const ui=window.manualUI;$('manual-settings-editor').append(ui.form,ui.result,ui.outputs);$('manual-settings-actions').hidden=true;ui.form.querySelector('.manual-form-title button').textContent='返回设置';}});
const models=new ModelStore().load(),transport={relayToken:token},directComplete=completeWith(models,transport);
const complete=directComplete;
async function api(url,data,signal){const r=await fetch(url,{method:'POST',headers:{'Content-Type':'application/json','X-Session-Token':token},body:JSON.stringify(data),signal});const out=await r.json();if(!r.ok)throw Object.assign(Error(out.error||`HTTP ${r.status}`),{status:r.status});return out;}
const historyStore=new ConversationHistory(api,{disabled:document.querySelector('meta[name=test-mode]').content==='1',onState:(state,error)=>{
 $('history').classList.toggle('save-error',state==='error');$('history').textContent=state==='error'?'历史 !':'历史';$('history').title=state==='error'?'历史保存失败：'+error+'；点击重试':state==='saving'?'正在保存会话':'查看本机历史会话';
}});
const historyUI=new HistoryUI($('history-view'),historyStore,{app:host.app,onClose:()=>$('history').focus()});
const slash=new SlashPresets($('input'),$('slash-menu'),{groups:()=>window.presetUI?.menu()||[],choose:id=>{window.presetUI?.choose(id);context();},onStatus:text=>$('status').textContent=text,beforeOpen:closePresetMenu});
$('history').onclick=()=>{if(!anyBusy()){closePresetMenu();slash.close();historyUI.open();}};
function saveHistory(messages,key){let name='';try{name=String(JSON.parse(key)[1]).split(/[\\/]/).pop();}catch{}return historyStore.save(messages,name).catch(()=>{});}
setInterval(()=>{if(historyStore.dirty.size)historyStore.flush().catch(()=>{});},15000);
const appApi=(url,data,signal)=>url==='/api/complete'?complete(data,signal):api(url,data,signal);
function showModel(){const p=models.profileFor(mode);$('model').textContent=p?p.name:'未设置模型';$('model').title=p?p.model+' · '+p.baseUrl+(p.thinking?' · 开启思考':''):'点击设置模型';}
function taskEvent(event){
 const box=$('task-progress');box.hidden=false;
 const progress=steps=>steps.flatMap(s=>[(s.status==='verified'?'✓ ':'○ ')+s.goal,...(s.operations||[]).map(op=>'  '+(op.status==='verified'?'✓ ':'○ ')+op.goal)]).join('\n');
 if(event.type==='plan'||event.type==='verified')box.textContent=progress(event.steps||[]);
 else if(event.type==='diagnosis')box.textContent='正在分析障碍并寻找解决办法：'+event.diagnosis.error;
 else if(event.type==='recovered')box.textContent='已修复未完成步骤，继续执行';
 else if(event.type==='mismatch')box.textContent='有一处写后回读不符，已保留结果、不再修改它，继续处理其他目标';
 else if(event.type==='paused')box.textContent='本轮预算已用完，任务已暂停；点「继续」接着做';
 else if(event.type==='scope')box.textContent=event.target==='table'?'你已同意，读写范围已扩大到当前整个表格（表 '+event.table_index+'）':'你已同意，读写范围已扩大到全文';
 else if(event.type==='reviewing')box.textContent='执行已结束，正在重新读取文档，由模型审核是否达到原始要求…';
 else if(event.type==='understanding')box.textContent=(event.waiting?'等待你确认理解卡\n':'理解卡\n')+cardText(event.card);
 else if(event.type==='correcting')box.textContent=`审核发现${event.requirements.length}项没有做到，正在第${event.round}轮修正…`;
 else if(event.type==='finished')box.textContent=(event.status==='complete'?'本轮处理结束':event.status==='complete_unverified'?'本轮处理结束，部分项未能自动核实':'本轮未全部完成')+(event.steps.length?'\n'+progress(event.steps):'');
}
// Execution style is a per-viewer convenience; storage may be unavailable.
const REVIEW_KEY='wpscopilot.review-after.v1';try{$('review-after').checked=localStorage.getItem(REVIEW_KEY)==='true';}catch{}
$('review-after').onchange=()=>{try{localStorage.setItem(REVIEW_KEY,String($('review-after').checked));}catch{}};
const STYLE_KEY='wpscopilot.style.v1';try{const saved=localStorage.getItem(STYLE_KEY);if(['cautious','standard','bold'].includes(saved))$('style').value=saved;}catch{}
$('style').onchange=()=>{try{localStorage.setItem(STYLE_KEY,$('style').value);}catch{}};
// Scope expansion is always the user's click, never the model's decision.
function confirmScope({reason,target,table_index,readOnly=false},signal){return new Promise((resolve,reject)=>{
 const box=document.createElement('dialog'),text=document.createElement('p'),wide=document.createElement('button'),keep=document.createElement('button');box.className='scope-request';box.setAttribute('aria-label','扩大授权范围');
 const table=target==='table';text.textContent=(reason||'这项任务需要范围外的内容')+(readOnly?'。是否允许只读查看'+(table?'当前整个表格（表 '+table_index+'）？表外内容仍不授权。':'全文？只把相关章节或表格发给模型，不会修改文档。'):'。是否允许读取和修改'+(table?'当前整个表格（表 '+table_index+'）？表外内容仍不授权。':'全文？'));wide.textContent=readOnly?(table?'允许查看当前表格':'允许查看全文'):table?'授权当前表格':'授权全文';keep.textContent='保持原范围';keep.autofocus=true;box.append(text,wide,keep);document.body.append(box);box.showModal();
 const done=value=>{box.remove();signal?.removeEventListener('abort',abort);resolve(value);},abort=()=>{box.remove();reject(new DOMException('已取消','AbortError'));};
 wide.onclick=()=>done(true);keep.onclick=()=>done(false);box.oncancel=e=>{e.preventDefault();done(false);};signal?.addEventListener('abort',abort,{once:true});if(signal?.aborted)abort();});}
// Web search terms taken from the frozen document: the user sees the exact short terms and allows them for this task only.
function confirmDocumentKeywords({keywords},signal){return new Promise((resolve,reject)=>{
 const box=document.createElement('dialog'),text=document.createElement('p'),allow=document.createElement('button'),keep=document.createElement('button');box.className='scope-request';box.setAttribute('aria-label','允许用文档中的词联网检索');
 text.textContent='联网检索需要使用文档中的词：“'+keywords+'”。只发送这些短词，不发送正文。是否允许本次任务这样检索？';allow.textContent='允许本次检索';keep.textContent='不允许';keep.autofocus=true;box.append(text,allow,keep);document.body.append(box);box.showModal();
 const done=value=>{box.remove();signal?.removeEventListener('abort',abort);resolve(value);},abort=()=>{box.remove();reject(new DOMException('已取消','AbortError'));};
 allow.onclick=()=>done(true);keep.onclick=()=>done(false);box.oncancel=e=>{e.preventDefault();done(false);};signal?.addEventListener('abort',abort,{once:true});if(signal?.aborted)abort();});}
// High-risk understanding cards need the user's click before any write; the model cannot answer for the user.
function cardText(card){return ['目标：'+card.goal,'范围：'+card.scope,...card.assumptions.length?['假设：'+card.assumptions.join('；')]:[],...card.reasons?.length?['需要确认：'+card.reasons.join('、')]:[],...card.changes?.length?['改动示例（宿主按函数结果算出）：',...card.changes]:[],...card.samples?.length?['函数样例：',...card.samples]:[]].join('\n');}
function confirmUnderstanding(card,signal){return new Promise((resolve,reject)=>{
 const box=document.createElement('div'),text=document.createElement('p'),go=document.createElement('button'),change=document.createElement('button');box.className='scope-request';
 text.textContent='Agent 打算这样做：\n'+cardText(card);text.style.whiteSpace='pre-wrap';go.textContent='按此理解执行';change.textContent='修改要求';box.append(text,go,change);$('messages').append(box);$('messages').scrollTop=$('messages').scrollHeight;
 const done=value=>{box.remove();signal?.removeEventListener('abort',abort);resolve(value);},abort=()=>{box.remove();reject(new DOMException('已取消','AbortError'));};
 go.onclick=()=>done(true);change.onclick=()=>done(false);signal?.addEventListener('abort',abort,{once:true});});}
// The wall-clock budget follows the Agent model's request timeout.
// Each task brings its own signal, the options frozen when it was sent and its own process log. Only the Agent lane
// drives the task-progress box; while both lanes run, trace lines say which lane they come from.
function turnOptions(turnMode,{signal,lane,log,allowWeb,tryCopy,reviewAfter,allowProcurement,allowDocumentKeywords,allowWebSearch}){const tag=line=>lanes.busy('agent')&&lanes.busy('chat')?(lane==='agent'?'[Agent] ':'[对话] ')+line:line;return {signal,allowWeb,reviewAfter,allowProcurement,allowDocumentKeywords,allowWebSearch,webSearch:(name,args,signal)=>api('/api/web-search',{action:name==='search_web_sources'?'search':'read',...args},signal),procurement:(name,args,signal)=>api('/api/procurement-search',{action:name==='search_procurement_sources'?'search':'read',...args},signal),budgetMs:budgetFor(models.profileFor('agent')?.timeoutSec),research:(name,args,signal)=>api('/api/technical-help',{action:name==='search_technical_help'?'search':'read',...args},signal),memory:(action,args,signal)=>api('/api/recovery-memory',{action,...args},signal),trial:tryCopy?trialSolution:undefined,requestScope:turnMode==='agent'?confirmScope:(info,s)=>confirmScope({...info,readOnly:true},s),confirmDocumentKeywords,requireUnderstanding:turnMode==='agent',confirmUnderstanding:turnMode==='agent'?confirmUnderstanding:undefined,onEvent:e=>{learning?.event(e,log);if(lane==='agent')taskEvent(e);},complete,onTrace:line=>{line=traceLine(tag(line));$('status').textContent=line.length>100?line.slice(0,100)+'…':line;appendTrace($('trace'),line);}};}
// One paused task per document, kept in memory only. Any new message for that document discards it.
const paused=new Map();
function dropPaused(key){const entry=paused.get(key);if(!entry)return;paused.delete(key);entry.engine.session.pausedTask=null;entry.button.disabled=true;entry.button.textContent='已作废（发送了新消息）';}
function offerContinue(engine,answer,key,turnMode){
 if(engine.session.taskOutcome?.status!=='paused'||!engine.session.pausedTask)return;
 const button=document.createElement('button');button.className='undo-task';button.textContent='继续';answer.parentElement.append(button);paused.set(key,{engine,button});
 button.onclick=()=>resumeTask(key,turnMode);
}
// A continue is an Agent task like any other: it waits for the tasks sent before it.
function resumeTask(key,turnMode){
 const entry=paused.get(key);if(!entry||manualBusy)return;paused.delete(key);entry.button.disabled=true;entry.button.textContent='已继续';
 enqueue({lane:'agent',key,turnMode,engine:entry.engine,resume:true,label:'继续',userText:'继续',options:{allowWeb:$('allow-web').checked,tryCopy:$('try-copy').checked,reviewAfter:$('review-after').checked,allowProcurement:$('procurement-web').checked,allowDocumentKeywords:$('procurement-doc-terms').checked,allowWebSearch:$('web-search').checked}});
}
function offerUndo(engine,answer){
 if(!verifiedFeatures.includes('undo_task')||!engine.session.changed||!engine.session.undoTask)return;
 const button=document.createElement('button');button.className='undo-task';button.textContent='撤销本次任务';answer.parentElement.append(button);
 button.onclick=()=>{button.disabled=true;try{const r=engine.session.undoTask();$('status').textContent=r.note;button.textContent=r.restored?'已撤销':'撤销未完全恢复';}catch(e){$('status').textContent='未撤销：'+e.message;}};
}
function event(name,detail=''){api('/api/event',{event:name,detail}).catch(()=>{});}
function bubble(role,text,error=false){const div=document.createElement('div');div.className='message '+(role==='user'?'user':'')+(error?' error':'');const label=document.createElement('span');label.className='label';label.textContent=role==='user'?'你':'WPSCopilot';const content=document.createElement('div');content.className='message-content';setMessageContent(content,text,role);div.append(label,content);$('messages').append(div);$('messages').scrollTop=$('messages').scrollHeight;return content;}
installMessageLinks($('messages'),{app:host.app,onError:()=>$('status').textContent='无法打开链接，请右键复制链接后粘贴到浏览器。'});
// Evidence links jump to the quoted text in the conversation's own document. Read-only: Find, Select and scroll.
// Every queued or running task froze its range when it was sent, so moving the selection never retargets one.
$('messages').addEventListener('click',e=>{const link=e.target.closest?.('a.cite-link');if(!link)return;e.preventDefault();
 if(manualBusy){$('status').textContent='人工工具执行中，完成后再点击依据跳转';return;}
 try{const key=current&&JSON.parse(current)[0],doc=host.docs.find(x=>x.key===key)?.doc;if(!doc)throw Error('找不到这段对话对应的文档');
  const shown=documentCaches.get(current),result=jumpToQuote(host.app,doc,{quote:link.dataset.quote,paragraph:link.dataset.paragraph,start:link.dataset.start,paragraphs:shown?.base,current:shown?.latest});
  $('status').textContent=result.ok?(result.exact?'已跳转到原文':'已跳转到原文开头（后半段与文档不完全一致）')+(result.centered?'':' · 未能居中，已滚动到可见处'):result.error;
 }catch(err){$('status').textContent='跳转失败：'+err.message;}});
// A quote that is not in the document text the model was shown (for example words from the user's message) stays plain text.
function markCitations(root,key=current){const latest=documentCaches.get(key)?.latest;if(!latest)return;for(const a of root.querySelectorAll('a.cite-link'))if(!quoteInText(latest,a.dataset.quote)){const span=document.createElement('span');span.className='cite-missing';span.textContent=a.textContent;span.title='文档里没有这段原文，不能跳转';a.replaceWith(span);}}
function render(){ $('messages').replaceChildren();for(const message of sessions.get(current)||[])message.node=bubble(message.role,message.content);markCitations($('messages'));const saved=consistencyReports.get(current);if(saved)renderConsistencyReport($('messages'),saved.report,saved.links); }
// While tasks run, the conversation stays on their document: switching documents would stop them, so it is only reported.
function context(){if(manualBusy)return;window.manualUI?.refreshSelection();const active=window.presetUI?.active();$('presets').textContent=active?active.name:'预设';$('presets').title=active?'当前预设：'+active.name:'载入预设指令';try{const doc=host.document(),key=JSON.stringify([host.key(doc),String(doc.FullName)]);if(key!==current){if(lanes.busy()){$('context').textContent=String(doc.Name)+' · 任务进行中，切换文档会停止正在执行的任务';$('context').title=$('context').textContent;return;}current=key;window.presetUI?.bindDocument(key);if(!sessions.has(key))sessions.set(key,[]);if(sessions.get(key).length)render();else if(!$('messages').querySelector('.empty')){$('messages').replaceChildren();bubble('assistant','可以提问，也可以切换 Agent 修改选中文字。');}}
  let count=Number(host.app.Selection.End)-Number(host.app.Selection.Start);$('context').textContent=String(doc.Name)+(count>0?' · 选中 '+count+' 字符':' · 未选中文字');$('context').title=$('context').textContent;
}catch(e){$('context').textContent=e.message;}}
function setMode(value){if(manualBusy)return;if(value==='manual'&&lanes.busy('agent')){$('status').textContent='Agent 任务执行中，结束后再用人工工具';return;}mode=value;document.body.dataset.page=value;window.presetUI?.setMode(value);for(const id of ['chat','agent','manual']){$(id).classList.toggle('selected',id===mode);$(id).setAttribute('aria-pressed',String(id===mode));}$('manual-root').hidden=mode!=='manual';$('hint').textContent=mode==='chat'?'仅读取文档':'授权内修改 · 写后核对';$('hint').title=mode==='chat'?'对话只读取，不修改文档':'Agent仅在授权范围执行，写后回读核对';showModel();refreshControls();}
// Manual tools and the insert button write at once, so they hold the whole panel. Agent tasks queue; chat runs beside.
function setBusy(value){manualBusy=value;refreshControls();}
const PLACEHOLDER='输入问题，/ 选择预设';
function refreshControls(){
 const any=anyBusy();window.presetUI?.setBusy(manualBusy);
 for(const id of ['send','input','chat','agent','presets','scope'])$(id).disabled=manualBusy;
 for(const id of ['new','history','settings','models','model','style','files','save-reopen','allow-web','try-copy','review-after','procurement-web','procurement-doc-terms','web-search'])$(id).disabled=any;
 $('manual').disabled=manualBusy||lanes.busy('agent');$('stop').hidden=!lanes.busy();
 $('input').placeholder=lanes.busy('agent')?'Agent 执行中：可以继续选中内容发送新任务，会排队依次执行':PLACEHOLDER;
 renderQueue();
}
// Waiting tasks: one row each with a cancel button; each waiting answer shows its place in the queue.
const queueBox=document.createElement('div');queueBox.id='task-queue';queueBox.hidden=true;$('input').before(queueBox);
function renderQueue(){
 const waiting=lanes.waiting();queueBox.hidden=!waiting.length;queueBox.replaceChildren();
 if(waiting.length){const title=document.createElement('div');title.className='queue-title';title.textContent='排队中 '+waiting.length+' 项';queueBox.append(title);}
 for(const item of waiting){const row=document.createElement('div'),label=document.createElement('span'),cancel=document.createElement('button');row.className='queue-row';label.textContent=(item.lane==='chat'?'对话：':'')+item.label;label.title=item.label;cancel.type='button';cancel.textContent='取消';cancel.title='取消这项任务（还没开始，不会改文档）';cancel.onclick=()=>lanes.cancel(item.id);row.append(label,cancel);queueBox.append(row);
  setReply(item.data,'排队中，前面还有 '+lanes.ahead(item)+' 项');}
}
function setReply(job,text,error=false){if(job.reply.content===text&&!error)return;job.reply.content=text;const node=job.reply.node;if(node?.isConnected){setMessageContent(node,text);if(error)node.parentElement.classList.add('error');}}
function finishReply(job,text,error=false){delete job.reply.pending;job.reply.error=error;setReply(job,text,error);saveHistory(job.history,job.key);}
// A task is frozen when it is sent: document, selection, instruction and options. Later selections, scope or
// setting changes never retarget it. Agent tasks (and comment-writing presets) queue; chat questions run beside them.
// Lets the browser draw once. A hidden task pane may never fire animation frames, so a timer backs it up.
const painted=()=>new Promise(resolve=>{let done=false;const go=()=>{if(!done){done=true;setTimeout(resolve,0);}};requestAnimationFrame(go);setTimeout(go,100);});
function send(){const instruction=$('input').value.trim();if(!instruction||manualBusy||mode==='manual')return;if(slashQuery($('input').value)!==null){slash.update();$('status').textContent='先选择一个预设，再发送载入的指令';return;}slash.close();const turnMode=mode;let frozen,prepared,selection,engineOptions,baselineXml;
  try{frozen=host.freeze();prepared=window.presetUI?.prepare({text:instruction,frozen,scope:$('scope').value,documentKey:JSON.stringify([frozen.key,frozen.fullName])});
   engineOptions={scope:$('scope').value,style:$('style').value,allowWrite:turnMode==='agent',allowSaveReopen:$('save-reopen').checked,manualResources:window.manualUI?.store.data,recordRecipe:(id,ok)=>window.manualUI?.store.recordRecipe(id,ok),files:$('files').value.split(/\r?\n/).map(x=>x.trim()).filter(Boolean)};selection=frozen.doc.Range(frozen.start,frozen.end);baselineXml=String(frozen.doc.Content.WordOpenXML);}catch(e){$('status').textContent=e.message;return;}
  // Capture the raw baseline at Send; defer parsing and Session construction until the message paints.
  // The delayed constructor rejects intervening document changes, including same-length text and formatting.
  const ready=painted().then(()=>{const base=new ToolEngine(host.app,{...engineOptions,from:{doc:frozen.doc,range:selection,selection:frozen.selection,fullName:frozen.fullName,baselineXml}});return {base,engine:prepared?.wrap(base)||base};});ready.catch(()=>{});
  const consistency=prepared?.preset?.kind==='consistency',lane=turnMode==='agent'||consistency&&prepared.writeComments?'agent':'chat';
  const item=enqueue({lane,key:JSON.stringify([frozen.key,frozen.fullName]),turnMode,ready,prepared,instruction,consistency,label:(prepared?.displayText||instruction).replace(/\s+/g,' ').slice(0,40),userText:prepared?.displayText||instruction,options:{allowWeb:$('allow-web').checked,tryCopy:$('try-copy').checked,reviewAfter:$('review-after').checked,allowProcurement:$('procurement-web').checked,allowDocumentKeywords:$('procurement-doc-terms').checked,allowWebSearch:$('web-search').checked}});
  window.presetUI?.sent();$('input').value='';resizeInput();$('save-reopen').checked=false;return item.done;
}
function enqueue(job){
 if(job.lane==='agent'&&!job.resume)dropPaused(job.key);
 if(!sessions.has(job.key))sessions.set(job.key,[]);job.history=sessions.get(job.key);
 job.user={role:'user',content:job.userText,mode:job.turnMode};job.reply={role:'assistant',content:job.resume?'正在继续…':'正在思考…',pending:true,mode:job.turnMode};job.history.push(job.user,job.reply);saveHistory(job.history,job.key);
 if(job.key!==current){current=job.key;window.presetUI?.bindDocument(current);render();}else{$('messages').querySelector('.empty')?.remove();job.user.node=bubble('user',job.user.content);job.reply.node=bubble('assistant',job.reply.content);}
 return lanes.add(job.lane,{label:job.label,data:job,run:signal=>runJob(job,signal),cancelled:()=>finishReply(job,'已取消，未执行。')});
}
// The model sees the conversation up to this task's own message; answers still pending are left out.
const priorOf=job=>job.history.slice(0,job.history.indexOf(job.user)).filter(m=>!m.pending).map(({role,content})=>({role,content}));
async function runJob(job,signal){
 const {lane,turnMode}=job,log=learning?.begin(turnMode),opts=turnOptions(turnMode,{signal,lane,log,...job.options});let text,engine=job.engine;
 setReply(job,job.resume?'正在继续…':'正在思考…');if(lane==='agent'){$('trace').textContent='';$('task-progress').hidden=true;}$('tracebox').hidden=false;
 try{
  if(job.ready){Object.assign(job,await job.ready);engine=job.engine;}
  if(job.consistency){const report=await runConsistency({engine:job.base,instruction:job.instruction,writeComments:job.prepared.writeComments,signal,complete,onProgress:line=>{$('status').textContent=line;appendTrace($('trace'),line);}});let links;try{links=await api('/api/consistency-report',report);}catch(e){report.warnings.push('报告保存失败：'+e.message);}consistencyReports.set(job.key,{report,links});text=reportText(report);if(job.key===current)renderConsistencyReport($('messages'),report,links);}
  else if(job.resume)text=await runTurn({mode:turnMode,engine,resume:engine.session.pausedTask,...opts});
  else text=await runTurn({mode:turnMode,instruction:job.prepared?.instruction||job.instruction,publicSearchInput:job.instruction,history:priorOf(job),engine,...opts,documentCache:turnMode==='chat'?(documentCaches.get(job.key)||documentCaches.set(job.key,{}).get(job.key)):undefined,...job.prepared?.preset?{requireUnderstanding:false}:{}});
  finishReply(job,text);const node=job.reply.node;
  if(node?.isConnected){markCitations(node,job.key);learning?.finish(node,log);if(turnMode==='agent'&&!job.consistency){offerUndo(engine,node);offerContinue(engine,node,job.key,turnMode);}}
  const outcome=engine.session.taskOutcome;
  $('status').textContent=job.consistency?(consistencyReports.get(job.key)?.report.status==='complete'?'一致性审核完成':'审核未全部完成'):(outcome?.status==='paused'?'已暂停 · 可以继续':outcome?.status==='partial'?(outcome.writeStatus==='not_started'?'未全部完成 · 本轮未修改文档':outcome.writeStatus==='written'?'未全部完成 · 已保留本轮修改':'未全部完成 · 写入结果待核对'):outcome?.status==='complete_unverified'?'执行完成 · 部分项未能自动核实，请核对':outcome?.review?.status==='passed'?'执行完成 · 模型审核通过':engine.session.changed?'执行完成':'已回复');
  event(job.resume?'turn_resumed':'turn_complete',turnMode+' writes='+engine.session.changed);
 }catch(e){if(job.ready&&!job.engine&&!$('input').value.trim()){$('input').value=job.instruction;resizeInput();}text=e.name==='AbortError'?'已停止。已执行的修改会保留，请核对文档。':(job.resume?'不能继续：':'未完成：')+e.message;finishReply(job,text,true);$('status').textContent=e.name==='AbortError'?'已停止':job.resume?'不能继续':'未完成';event('turn_error',e.name);}
 finally{if(job.key===current)$('messages').scrollTop=$('messages').scrollHeight;}
}
$('send').onclick=send;$('stop').onclick=()=>{const dropped=lanes.stop();$('status').textContent=dropped?'已停止，队列中 '+dropped+' 项已取消':'已停止';};$('chat').onclick=()=>setMode('chat');$('agent').onclick=()=>setMode('agent');
$('manual').onclick=()=>setMode('manual');
function resizeInput(){const input=$('input'),style=getComputedStyle(input);input.style.height='auto';input.style.height=Math.max(parseFloat(style.minHeight),Math.min(parseFloat(style.maxHeight),input.scrollHeight))+'px';}
$('input').oninput=resizeInput;
$('input').onkeydown=e=>{if(slash.keydown(e))return;if(e.key==='Enter'&&!e.shiftKey&&!e.isComposing&&e.keyCode!==229){e.preventDefault();send();}};
$('new').onclick=()=>{if(anyBusy())return;slash.close();window.presetUI?.sent();if(current){saveHistory(sessions.get(current)||[],current);dropPaused(current);sessions.set(current,[]);consistencyReports.delete(current);documentCaches.delete(current);}render();$('input').value='';resizeInput();$('status').textContent='已新建对话';$('tracebox').hidden=true;$('input').focus();};
for(const b of document.querySelectorAll('[data-prompt]'))b.onclick=()=>{$('input').value=b.dataset.prompt;resizeInput();$('input').focus();};
const modelUI=new ModelUI($('model-root'),models,{embedded:true,onChange:showModel,request:(p,d,s)=>requestModel(p,d,s,transport)});
try{learning=await new LearningUI({api,$,onStatus:text=>$('status').textContent=text}).init();}catch(e){$('status').textContent='个人规则加载失败：'+e.message;}
const openModels=()=>openSettings('models');$('models').onclick=openModels;$('model').onclick=openModels;
try{setMode('chat');$('status').textContent=models.profileFor('chat')?'就绪':'请在设置中添加模型';$('status').title=`${verifiedTools.length}/61 个引擎工具、${verifiedManual.length}/38 个人工工具已验证`;}catch(e){$('status').textContent=e.message;}
context();setInterval(context,1500);event('panel_loaded',host.app?'wps-js-api':'browser-no-host');
const testing=document.querySelector('meta[name=test-mode]').content==='1';
// Hot update after a service restart. The test service is restarted on purpose between native runs, so it is left out.
function showUpdate(){const bar=document.createElement('div'),button=document.createElement('button');bar.id='update-banner';bar.setAttribute('role','status');button.textContent='立即刷新';button.onclick=()=>{if(historyStore.dirty.size){$('status').textContent='历史尚未保存，请等待保存或查看历史错误后再刷新';return;}location.reload();};bar.append('插件已更新，',button);document.body.prepend(bar);}
if(!testing)watchServer({instance:document.querySelector('meta[name=server-instance]')?.content,fetchHealth:()=>fetch('/health',{cache:'no-store'}).then(r=>r.json()),isIdle:()=>!anyBusy()&&$('settings-view').hidden&&$('history-view').hidden&&!historyStore.dirty.size,isEmpty:()=>mode!=='manual'&&!$('input').value.trim()&&[...sessions.values()].every(h=>!h.length),reload:()=>location.reload(),offer:showUpdate});
// One-click insert: selecting text inside one answer shows a small button that inserts it at the WPS cursor.
const insertButton=document.createElement('button');insertButton.id='insert-selection';insertButton.type='button';insertButton.textContent='插入到光标';insertButton.title='以纯文本插入到文档光标处（修订方式）';insertButton.hidden=true;document.body.append(insertButton);let insertText='';
function answerSelection(){const sel=window.getSelection();if(!sel||sel.isCollapsed||!sel.rangeCount)return null;const range=sel.getRangeAt(0),owner=n=>(n.nodeType===1?n:n.parentElement)?.closest('.message:not(.user) .message-content');const a=owner(range.startContainer);if(!a||a!==owner(range.endContainer)||!sel.toString().trim())return null;return {text:sel.toString(),rect:range.getBoundingClientRect()};}
function placeInsert(){const s=writing()||mode==='manual'?null:answerSelection();if(!s){insertButton.hidden=true;return;}insertText=s.text;insertButton.hidden=false;const w=insertButton.offsetWidth||80,h=insertButton.offsetHeight||24;insertButton.style.left=Math.max(4,Math.min(innerWidth-w-4,s.rect.right-w))+'px';insertButton.style.top=(s.rect.bottom+h+10>innerHeight?Math.max(4,s.rect.top-h-6):s.rect.bottom+6)+'px';}
$('messages').addEventListener('mouseup',()=>setTimeout(placeInsert,0));$('messages').addEventListener('keyup',placeInsert);$('messages').addEventListener('scroll',()=>{insertButton.hidden=true;});document.addEventListener('selectionchange',()=>{if(!insertButton.hidden&&!answerSelection())insertButton.hidden=true;});
insertButton.addEventListener('mousedown',e=>e.preventDefault());
insertButton.onclick=async()=>{if(writing()){$('status').textContent='Agent 任务执行中，结束后再插入';return;}insertButton.hidden=true;setBusy(true);try{const r=await insertAtCursor(host.app,insertText);$('status').textContent=r.ok?`已在光标处插入${r.length}字（纯文本，修订方式，回读一致）`:'未插入：'+(r.error||'写后回读不一致，请核对文档');event('insert_selection',r.ok?'ok':String(r.errorCode||'failed'));}catch(e){$('status').textContent='未插入：'+e.message;}finally{setBusy(false);window.getSelection()?.removeAllRanges();}};
try{const manualUI=await new ManualUI($('manual-root'),host.app,{api:appApi,onBusy:setBusy,managementRoot:$('manual-settings-actions'),onFormClosed:()=>{$('manual-settings-actions').hidden=false;}}).init();window.manualUI=manualUI;}catch(e){$('manual-root').textContent='人工工具加载失败：'+e.message;}
try{window.presetUI=await new PresetUI($('presetsbox'),{api:appApi,onFill:text=>{if(mode==='manual')setMode('chat');closeSettings();$('input').value=text;resizeInput();$('input').focus();},onStatus:text=>$('status').textContent=text}).init();window.presetUI.bindDocument(current);window.presetUI.setMode(mode);}catch(e){$('presetsbox').textContent=e.message;}
