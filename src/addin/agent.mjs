import {modelTools} from './tools.mjs';
import {systemPrompt,webSearchPolicy} from './prompts/agent.mjs';
import {learnedProcessPolicy} from './prompts/personal.mjs';
import {processHint,LESSONS} from './learning/process.mjs';
import {RecoveryController} from './recovery/controller.mjs';
import {limits,technicalTopic} from './recovery/policy.mjs';
import {reviewTask} from './recovery/review.mjs';
import {PhaseTiming,monotonicNow,timingText} from './recovery/timing.mjs';
import {procurementRequested,mentionsProcurementSite,procurementKinds,allowedKeywords,rememberSearch,rememberRead,formatProcurementAnswer} from './recovery/procurement.mjs';
import {webRequested,webKeywords,rememberWebSearch,rememberWebRead,formatWebAnswer} from './recovery/web.mjs';
import {checkUnderstanding,writeRisk,understandingText,riskNames} from './recovery/understanding.mjs';
import {relatedCapabilities,currentBody,canonical,digest} from './engine/util.mjs';
import {tableMergeHints} from './engine/grid.mjs';

export const DEFAULT_BUDGET_MS=360000,MAX_BUDGET_MS=1200000;
// Wall-clock budget follows the model timeout: max(6 min, 4 × timeout), at most 20 min.
export function budgetFor(timeoutSec){const t=Number(timeoutSec);return Math.min(MAX_BUDGET_MS,Math.max(DEFAULT_BUDGET_MS,Number.isFinite(t)?t*4000:0));}
// Transient model failures are retried after 2, 4 and 8 seconds plus jitter, or the server's Retry-After (at most 30 s).
const TRANSIENT=[408,429,500,502,503,504],RETRIES=3;
export function retryDelay(attempt,error){const after=Number(error?.retryAfter);return Number.isFinite(after)&&after>=0?Math.min(30000,after*1000):2000*2**(attempt-1)+Math.floor(Math.random()*500);}
const sleep=(ms,signal)=>new Promise((resolve,reject)=>{if(signal.aborted)return reject(new DOMException('已取消','AbortError'));const t=setTimeout(()=>{signal.removeEventListener('abort',stop);resolve();},ms),stop=()=>{clearTimeout(t);reject(new DOMException('已取消','AbortError'));};signal.addEventListener('abort',stop,{once:true});});
// Results of writes, catalog queries and diagnostics older than 6 rounds shrink to their outcome. Reads keep their
// full text: review and directory presets must not lose source content. The host keeps every receipt itself.
const READ_TOOLS=new Set(['read_selection','read_document','read_table_model','search_procurement_sources','read_procurement_source','search_web_sources','read_web_source']),KEEP_ROUNDS=6,compactable=new WeakMap(),CORE_TEXT_TOOLS=['rewrite_paragraphs','replace_text','transform_paragraphs'],CHAT_LOCATE_TOOLS=['search_document','read_outline'];
function compactOld(messages,round){
 for(const m of messages){const at=compactable.get(m);if(at===undefined||round-at<=KEEP_ROUNDS)continue;compactable.delete(m);
  let r={};try{r=JSON.parse(m.content);}catch{}
  m.content=JSON.stringify({ok:r.ok,changed:r.changed,errorCode:r.errorCode,targets:r.targets,verified:r.verified,mismatched:r.mismatched,unverifiable:r.unverifiable,error:typeof r.error==='string'?r.error.slice(0,200):undefined,note:'较早的工具结果已压缩为结论；需要时用get_task_state查看。'});}
}
// Chat over the whole document: the current text goes into the system message once (a stable prefix the
// model provider can cache) and later turns only add the paragraphs that changed since that base. Text
// comes from the session's own OOXML export, excluding deletion/moveFrom revisions like read_document.
export const DOCUMENT_CONTEXT_LIMIT=80000;
export function paragraphDiff(base,current){
 let head=0;while(head<base.length&&head<current.length&&base[head]===current[head])head++;
 let tail=0;while(tail<base.length-head&&tail<current.length-head&&base[base.length-1-tail]===current[current.length-1-tail])tail++;
 const a=base.slice(head,base.length-tail),b=current.slice(head,current.length-tail);if(!a.length&&!b.length)return [];
 if(a.length*b.length>250000)return [{baseStart:head,removed:a,added:b}];
 const n=a.length,m=b.length,lcs=Array.from({length:n+1},()=>new Uint16Array(m+1));
 for(let i=n-1;i>=0;i--)for(let j=m-1;j>=0;j--)lcs[i][j]=a[i]===b[j]?lcs[i+1][j+1]+1:Math.max(lcs[i+1][j],lcs[i][j+1]);
 const hunks=[];let i=0,j=0,hunk=null;
 while(i<n||j<m){if(i<n&&j<m&&a[i]===b[j]){if(hunk)hunks.push(hunk);hunk=null;i++;j++;continue;}hunk??={baseStart:head+i,removed:[],added:[]};if(j<m&&(i===n||lcs[i][j+1]>=lcs[i+1][j]))hunk.added.push(b[j++]);else hunk.removed.push(a[i++]);}
 if(hunk)hunks.push(hunk);return hunks;
}
// cache is owned by the caller per document. A missing base, a large change (>10% of the text) or a
// document over the limit starts from a fresh base; null means the document is too long for this path.
export function documentContext(cache,paragraphs){
 const size=list=>list.reduce((n,p)=>n+p.length+1,0),total=size(paragraphs);if(total>DOCUMENT_CONTEXT_LIMIT)return null;
 let hunks=cache.base?paragraphDiff(cache.base,paragraphs):null,rebuilt=false;
 if(!hunks||hunks.reduce((n,h)=>n+size(h.removed)+size(h.added),0)>total*0.1){cache.base=paragraphs.slice();hunks=[];rebuilt=true;}
 // latest is the current text the model was shown; evidence links are checked against it.
 cache.latest=paragraphs;return {base:cache.base,hunks,rebuilt};
}
// Providers report prompt-cache hits under different usage fields; null means the reply carried none.
export function cachedTokens(usage){const u=usage||{},v=u.prompt_tokens_details?.cached_tokens??u.prompt_cache_hit_tokens??u.cache_read_input_tokens??u.input_tokens_details?.cached_tokens??u.cached_tokens;return v===undefined||v===null?null:Number(v);}
export function usageText(usage){const input=usage?.prompt_tokens??usage?.input_tokens,cached=cachedTokens(usage);return `模型用量 · 输入 ${input??'未返回'} · 缓存命中 ${cached??'未返回'}`;}
export function documentParagraphs(text){const list=String(text).split('\r');if(list.at(-1)==='')list.pop();return list;}
export function baseDocumentText(base){return `\n\n【文档全文（基准版本）】共${base.length}段，每行开头的[段号]只用于引用，不是文档内容；文字已排除删除和移出修订。\n`+base.map((p,i)=>`[${i+1}] ${p}`).join('\n');}
export function changesText(hunks){
 if(!hunks.length)return '【文档自基准全文以来没有改动】';
 const range=h=>h.removed.length>1?`第${h.baseStart+1}至${h.baseStart+h.removed.length}段`:`第${h.baseStart+1}段`;
 return '【本轮相对基准全文的改动】以下为最新内容，与基准全文不一致时以此为准：\n'+hunks.map(h=>{const added=h.added.map(p=>'  '+p).join('\n');return h.removed.length&&h.added.length?`基准${range(h)} 改为：\n${added}`:h.removed.length?`基准${range(h)} 已删除`:`在基准第${h.baseStart}段之后插入：\n${added}`;}).join('\n');
}

const pauseText={time:ms=>`达到${Math.round(ms/60000)}分钟处理时长。可以在模型设置里调大单次超时，或换更快的模型`,rounds:()=>'达到本轮模型往返次数上限',calls:()=>'达到本轮工具调用次数上限',repairs:()=>'达到本轮恢复次数上限',model:()=>'模型连接多次中断'};
// Keep provider reasoning in this task's in-memory transcript for later tool/follow-up turns.
const assistantMessage=(reply,content=reply.content??null)=>({role:'assistant',content,...reply.tool_calls?.length?{tool_calls:reply.tool_calls}:{},...typeof reply.reasoning_content==='string'?{reasoning_content:reply.reasoning_content}:{},...reply.reasoning_items?{reasoning_items:reply.reasoning_items}:{}});

// resume: the paused task an earlier runTurn left in engine.session.pausedTask. It keeps its plan,
// receipts, failures and the session's no-replay ledger; only the per-run budgets start again.
export async function runTurn({mode,instruction,history=[],engine,complete,signal=new AbortController().signal,onTrace=()=>{},onEvent=()=>{},research,trial,memory,allowWeb=false,requestScope,budgetMs=DEFAULT_BUDGET_MS,resume,delay=retryDelay,requireUnderstanding=false,confirmUnderstanding,documentCache,reviewAfter=false,allowProcurement=false,allowDocumentKeywords=false,confirmDocumentKeywords,publicSearchInput,procurement,allowWebSearch=false,webSearch}){
 const timingStarted=monotonicNow();
 const s=engine.session,turnTouches=s.touches||0,budget=Math.min(MAX_BUDGET_MS,Math.max(1,Number(budgetMs)||DEFAULT_BUDGET_MS));
 const readContext=()=>({version:s.version,scope:s.scope,start:s.start,end:s.end});
 const relay=event=>{onEvent(event);if(event.type==='diagnosis')onTrace('分析障碍 · '+event.diagnosis.kind+' · '+event.diagnosis.error);if(event.type==='recovered')onTrace('恢复成功 · 仅继续未完成步骤');};
 let controller,messages,context=null;
 if(resume){
  if(resume!==s.pausedTask||resume.mode!==mode)throw Object.assign(Error('暂停的任务已失效，请重新发送'),{code:'session_closed'});
  s.pausedTask=null;
  if(s.tainted||s.undone)throw Object.assign(Error('之前的写入结果不确定或已撤销，不能继续，请重新发送'),{code:'session_closed'});
  s.check?.();
  ({controller,messages}=resume);instruction=resume.instruction;requireUnderstanding=resume.requireUnderstanding===true;reviewAfter=resume.reviewAfter===true;allowProcurement=resume.allowProcurement===true;allowDocumentKeywords=resume.allowDocumentKeywords===true;publicSearchInput=resume.publicSearchInput;controller.onEvent=relay;controller.resumeBudget();
  allowWebSearch=resume.allowWebSearch===true;
  messages.push({role:'user',content:'继续执行刚才暂停的任务：只处理未完成项，已验收的步骤不重放，锁定的目标不要再改。\n'+JSON.stringify(controller.brief())});
 }else{
  controller=new RecoveryController({mode,scope:s.scope,style:s.style?.id,onEvent:relay});
  const wholeChat=Boolean(documentCache)&&mode==='chat'&&s.scope==='document';if(wholeChat){try{if(s.fingerprintRaw===undefined)s.fingerprint();context=documentContext(documentCache,documentParagraphs(currentBody(s.fingerprintRaw)));}catch{context=null;}
   onTrace(context?`全文复用 · ${context.rebuilt?'重新载入全文':'沿用上次全文'}（${context.base.length}段）· 本轮改动 ${context.hunks.length} 处`:'全文复用未启用 · 全文超过8万字或读取失败，按原方式分段读取');}
  // The text-edit contracts are always given in Agent mode: most tasks change wording, and a discovery round costs a model call.
  // Chat without the full text gets the locating contracts for the same reason.
  const available=(engine.list?.()||[]).filter(c=>mode!=='chat'||c.readOnly),core=(mode==='agent'?CORE_TEXT_TOOLS:context?[]:CHAT_LOCATE_TOOLS).map(id=>available.find(c=>c.id===id)).filter(Boolean);
  const related=[...core,...relatedCapabilities(available,instruction).filter(c=>!core.includes(c))];
  const relatedText='\n根据用户要求从当前能力目录检索的相关参数（可直接使用，无须再次查询）：'+JSON.stringify(related);
  if(context)messages=[{role:'system',content:systemPrompt(mode,s.scope)+baseDocumentText(context.base)},...history.slice(-10),{role:'user',content:instruction+'\n当前授权范围：'+s.scope+'\n'+changesText(context.hunks)+'\n全文已在系统消息中提供（当前版本 = 基准全文 + 上述改动），回答前无需再用 read_document 或 read_selection 读取正文；表格结构、格式等文字以外的信息仍须用工具读取。'+relatedText}];
  else messages=[{role:'system',content:systemPrompt(mode,s.scope)+relatedText},...history.slice(-10),{role:'user',content:instruction+'\n当前授权范围：'+s.scope+(Number.isFinite(s.start)?'；原生坐标 ['+s.start+', '+s.end+']':'')+'\n选区：'+s.frozenText.slice(0,12000)+(s.frozenText.length>12000?`\n（选区共${s.frozenText.length}字，此处只显示前12000字；完整内容须用read_selection或read_document读取，未读部分不能当作已读。）`:'')}];
  // Only whole-document scope may reveal whole-document structure. Selection tasks obtain their
  // authorized table model through the normal read tool; never infer scope from visible text.
  if(s.scope==='document'&&s.fingerprintRaw){try{const hints=tableMergeHints(s.fingerprintRaw);if(hints.hints.length)messages.push({role:'system',content:'【当前全文合并单元格提示】\n'+JSON.stringify(hints)});}catch{messages.push({role:'system',content:'全文表格结构提示暂不可用；纯文本空段不能证明表格存在空单元格，必要时读取相关表格模型。'});}}
  if(s.cellSelection)messages.push({role:'system',content:'【发送时冻结的多单元格选区】\n'+JSON.stringify(s.selectionInfo())+'\n选区文字按这些单元格的原生顺序排列；段号只对这些格内段落连续计数。未选中的中间单元格不在授权内，不能扩大为整行、整列或整表；结构操作需要用户确认整表授权。'});
  const selectionShown=!context&&String(s.frozenText).length>0&&String(s.frozenText).length<=12000;
  controller.providedContracts=new Set(related.map(c=>c.id));controller.learningContext={related:related.map(c=>c.id),selectionShown};
  if(context||selectionShown)controller.readProgress.seed(readContext());
  onEvent({type:'turn_context',...controller.learningContext});
 }
 controller.processPolicy??=learnedProcessPolicy();controller.processHintState??={};
 if(resume)onEvent({type:'turn_context',...controller.learningContext,selectionShown:false,resumed:true});
 publicSearchInput=String(publicSearchInput??instruction??'');
 const webRequired=typeof webSearch==='function'&&!mentionsProcurementSite(publicSearchInput)&&webRequested(publicSearchInput,{allowDocument:allowDocumentKeywords}),webEnabled=allowWebSearch&&typeof webSearch==='function';
 const webState=controller.webState??={book:[],attempted:false,searches:0,reads:0,lastError:'',reminded:false};
 const publicEnabled=allowProcurement&&typeof procurement==='function'&&!webRequired,publicRequired=!webRequired&&procurementRequested(publicSearchInput),publicKinds=publicRequired?procurementKinds(publicSearchInput):[];
 const publicState=controller.procurementState??={book:[],attempted:false,searches:0,reads:0,lastError:'',reminded:false,completedKinds:[],remindedKinds:[]};
 const tools=modelTools(mode,{allowWeb:allowWeb&&!!research,allowTrial:mode==='agent'&&!!trial,allowScopeRequest:!!requestScope&&s.scope!=='document',allowUnderstanding:mode==='agent'&&requireUnderstanding,allowProcurement:publicEnabled,allowWebSearch:webEnabled&&webRequired});
 controller.providedContracts??=new Set();for(const t of tools)controller.providedContracts.add(t.function.name);
 if(!resume&&webRequired)messages.push({role:'system',content:webSearchPolicy({enabled:webEnabled,allowDocument:allowDocumentKeywords,askable:typeof confirmDocumentKeywords==='function'})});
 const timing=new PhaseTiming(controller.timingTotals,{started:timingStarted});
 let count=0,transportRetries=0,discoveries=0,discoveryFocused=false,waited=0,overflowBatches=0;const started=Date.now(),autoSearches=new Set();
 // Time spent waiting for the user's own decision does not count against the budget.
 const elapsed=()=>Date.now()-started-waited;
 const cancelled=()=>{if(signal.aborted)throw new DOMException('已取消','AbortError');};
 // transform_paragraphs knows its edits only after the sandbox ran. A batch or deletion risk the card has not already
 // confirmed is shown with the host's own change samples and waits for the user's click, like a high-risk card.
 s.confirmBatch=async(preview,wait=signal)=>{
  const known=controller.understanding;if(known?.confirmed&&known.risks?.includes(preview.risk))return true;
  if(mode!=='agent'||!confirmUnderstanding)return false;
  const card={goal:preview.summary||'按转换函数批量改写段落文字',scope:preview.scope||`改动${preview.changed}段（范围内共${preview.total}段）`,assumptions:known?.assumptions||[],risks:[preview.risk],reasons:[preview.reason],changes:preview.changes,samples:preview.samples};
  onTrace('批量改写 · 等待你确认：'+preview.reason);onEvent({type:'understanding',card,waiting:true});
  controller.confirmationWaits=(controller.confirmationWaits||0)+1;const asked=Date.now();let approved;try{approved=await timing.wait(()=>confirmUnderstanding(card,wait));}finally{waited+=Date.now()-asked;}
  if(approved===true){controller.understanding={...known,...card,risk:'high',risks:[...new Set([...known?.risks||[],preview.risk])],confirmed:true};onEvent({type:'understanding',card:controller.understanding});}
  return approved===true;
 };
 const turnReceiptStart=controller.receipts.length;
 const finish=(text,forced=false,unverified=false)=>{const missingKinds=publicKinds.filter(k=>!publicState.book.some(x=>x.kind===k)),missing=publicRequired&&(!publicState.book.length||missingKinds.length>0),webMissing=webRequired&&!webState.book.some(x=>x.read);let display=formatProcurementAnswer(text,publicState.book,{attempted:publicState.attempted,required:publicRequired,error:publicState.lastError||(!publicEnabled?'联网检索未开启':''),preserveText:s.changed===true});if(publicState.book.length&&missingKinds.length)display+='\n\n本次未取得'+missingKinds.map(k=>k==='policy'?'采购政策':'采购公告').join('、')+'的官方来源，无法核实这部分。';display=formatWebAnswer(display,webState.book,{attempted:webState.attempted,required:webRequired,error:webState.lastError||(!webEnabled?'联网搜索未开启':''),preserveText:s.changed===true});const outcome=controller.finish(display,{forced:forced||missing||webMissing,unverified,hostChanged:(s.touches||0)>turnTouches,hostUncertain:s.tainted===true,receiptStart:turnReceiptStart});outcome.text+=understandingText(controller.understanding);if(publicState.attempted||publicRequired)outcome.procurementSources=publicState.book.map(x=>({...x}));if(webState.attempted||webRequired)outcome.webSources=webState.book.map(x=>({...x}));s.taskOutcome=outcome;onEvent({type:'finished',status:outcome.status,steps:outcome.steps,repairs:outcome.repairs});return outcome.text;};
 // Budget exhaustion pauses instead of ending. Uncertain writes, document changes and cancellation never pause.
 const pause=reason=>{
  if(mode!=='agent'||s.tainted)return finish(pauseText[reason](budget),true);
  const outcome=controller.pause(reason,pauseText[reason](budget));s.taskOutcome=outcome;s.pausedTask={mode,instruction,controller,messages,requireUnderstanding,reviewAfter:reviewAfter===true,allowProcurement,allowDocumentKeywords,publicSearchInput,allowWebSearch};
  onEvent({type:'paused',reason,steps:outcome.steps});return outcome.text;
 };
 // Search terms taken from the frozen document leave the host only when the setting allows it or, once per task,
 // after the user's click on the host prompt. Terms that are not even in the document keep the original refusal.
 const gatedKeywords=async(check,keywords)=>{
  try{return check(keywords,allowDocumentKeywords);}catch(error){
   if(error.code!=='search_terms_not_authorized'||allowDocumentKeywords||typeof confirmDocumentKeywords!=='function'||controller.documentKeywordsAsked)throw error;
   let terms;try{terms=check(keywords,true);}catch{throw error;}
   controller.documentKeywordsAsked=true;onTrace('联网检索需要使用文档中的词 · 等待你确认');
   const asked=Date.now();let approved;try{approved=await timing.wait(()=>confirmDocumentKeywords({keywords:terms},signal));}finally{waited+=Date.now()-asked;}cancelled();
   if(approved!==true)throw Object.assign(Error('用户未允许用文档中的词联网检索；只能用本次输入里的词，不要再用文档词检索。'),{code:'search_terms_not_authorized'});
   allowDocumentKeywords=true;onTrace('已允许本次任务用文档中的短词联网检索');return terms;
  }
 };
 const expandScope=async({reason,target='auto'})=>{
  if(!requestScope)throw Object.assign(Error('当前界面不能扩大范围，请只在授权范围内完成'),{code:'invalid_arguments'});
  if(s.scope==='document')return {ok:true,approved:true,scope:'document',note:'当前已是全文范围。'};
  const offer=s.scopeOffer(target);
  if(offer.already)return {ok:true,approved:true,scope:s.scope,target:offer.target,note:'当前范围已经包含这张完整表，直接读取表格模型。'};
  if(++controller.scopeRequests>1)throw Object.assign(Error('本任务已经请求过扩大范围，不能重复请求'),{code:'invalid_arguments'});
  const label=offer.target==='table'?'当前整个表格':'全文';onTrace((mode==='agent'?'请求扩大到':'请求只读查看')+label+' · 等待你确认');
  const asked=Date.now();let approved;try{approved=await timing.wait(()=>requestScope({reason:String(reason||'').slice(0,300),target:offer.target,table_index:offer.table_index},signal));}finally{waited+=Date.now()-asked;}cancelled();
  if(approved!==true)return {ok:true,approved:false,scope:s.scope,note:'用户保留原范围。不要再请求扩大，也不要修改范围外内容；只在原范围内完成并说明未改项。'};
  const expansion=s.applyScopeOffer(offer);controller.scope=s.scope;controller.scopeExpanded=true;
  onEvent({type:'scope',scope:s.scope,target:offer.target,table_index:offer.table_index});
  return {ok:true,approved:true,scope:s.scope,scopeExpansion:expansion,note:mode!=='agent'?'用户已同意只读查看'+label+'，对话模式仍不能修改文档。原选中内容见originalSelection。不要用read_selection或从头分页读取全部内容；用read_outline、search_document定位后，只读取相关章节或表格。':'用户已授权'+label+'的读取和修改；'+(offer.target==='table'?'表外仍未授权；原选中单元格见originalSelection。':'')+'用scope=authorized，先按新范围重新读取并定位；不要重放已成功的步骤。'};
 };
 // Review outcomes: passed is complete. Nothing unmet but something unverifiable (or no usable review) is
 // complete_unverified: not a failure, and the answer lists what to check by hand. Unmet requirements go back to
 // the execution loop for at most limits.corrections rounds within the same budget (null: keep looping), then partial.
 // Every correction round is reviewed again, also one that wrote nothing: the executor may show a verdict was wrong.
 const finishReviewed=async(text,{correct=true,reply}={})=>{
  if(controller.unfinished()||mode!=='agent')return finish(text);
  if(reviewAfter!==true){controller.review={status:'skipped',reason:'disabled'};return finish(text);}
  try{controller.review=await reviewTask({engine,instruction,executionAnswer:text,state:controller.state(),complete,signal,onTrace,onEvent,timing});}
  catch(error){cancelled();controller.review={status:'unverifiable',summary:'完成后审核未完成：'+error.message,requirements:[],interrupted:true};}
  finally{timing.phase('executionMs');}
  onTrace('完成后审核 · '+JSON.stringify(controller.review));
  const review=controller.review,list=status=>(review.requirements||[]).filter(x=>x.status===status).map(x=>x.requirement+'：'+x.reason).join('；');
  if(review.status==='passed')return finish(text+'\n完成后审核通过：'+review.summary);
  // An interrupted review (document change, connection loss) proves nothing about the current document.
  if(review.interrupted)return finish(review.summary,true);
  if(review.status!=='failed')return finish(text+'\n完成，部分项无法自动核实，请自己核对：'+(list('unverifiable')||review.summary),false,true);
  if(correct&&!s.tainted&&controller.corrections<limits.corrections&&elapsed()<budget){
   controller.corrections++;const unmet=review.requirements.filter(x=>x.status==='unmet');onTrace(`完成后审核未通过 · 第${controller.corrections}轮修正`);onEvent({type:'correcting',round:controller.corrections,requirements:unmet});
   messages.push(assistantMessage(reply||{},text),{role:'user',content:`完成后审核发现以下要求没有做到（第${controller.corrections}/${limits.corrections}轮修正）。只修改这些项；已验收、已锁定的目标不重放，修正写入不带已验收的step_id，宿主会登记为新步骤，同样写后回读。核对后确认该项其实已满足的，不要修改，直接说明依据。改完或说明后直接答复，宿主会重新取证审核。\n`+JSON.stringify({unmet:unmet.map(x=>({requirement:x.requirement,reason:x.reason,evidence_ids:x.evidence_ids})),task:controller.brief()})});
   return null;
  }
  return finish('完成后审核未通过：'+review.summary+' '+list('unmet')+(controller.corrections?`（已修正${controller.corrections}轮）`:''),true);
 };
 if(mode==='agent')s.beginTask?.({reviewAfter:reviewAfter===true});
 try{
  for(let round=0;round<limits.rounds;round++){
   cancelled();s.check?.(false,{cheap:true});if(elapsed()>budget)return pause('time');controller.roundsSeen=(controller.roundsSeen||0)+1;compactOld(messages,controller.roundsSeen);onTrace(`正在规划下一步 · 第${round+1}轮 · 已验收${controller.receipts.filter(r=>r.ok&&r.changed&&r.verified>0).length}项`);
   const focus=mode==='agent'&&discoveries>=3&&!controller.pending;
   if(focus&&!discoveryFocused){discoveryFocused=true;onTrace('工具参数已取得 · 结束连续目录查询，转入目标读取和执行');messages.push({role:'system',content:'宿主执行提醒：连续工具目录查询没有修改文档。已有相关参数，暂时关闭目录遍历。请依据原始要求及已有契约读取必要目标、执行已授权操作；不要遍历其他无关能力。无法实现时如实说明缺少什么能力，不得宣称完成。'});}
   let reply;
   try{reply=await complete({mode,messages,tools:focus?tools.filter(t=>t.function.name!=='list_local_primitives'):tools},signal);}catch(error){cancelled();const transient=!error.permanent&&(!error.status||TRANSIENT.includes(error.status));
    if(transient&&transportRetries<RETRIES){transportRetries++;round--;onTrace(`模型连接中断 · 第${transportRetries}次重试`);await sleep(delay(transportRetries,error),signal);continue;}
    if(transient)return pause('model');throw error;}
   transportRetries=0;if(context&&reply?.usage)onTrace(usageText(reply.usage));
   cancelled();
   // Truncation can cut off an answer as well as tool arguments. Neither is a completed turn.
   if(reply.finish_reason==='length'){
    controller.noProgress++;onTrace('模型回复被截断 · 本批调用未执行');
    if(controller.noProgress>=limits.noProgress)return finish('模型回复被截断且多次交互未取得进展，已停止重试。',true);
    messages.push(assistantMessage({...reply,tool_calls:undefined},reply.content||''),{role:'user',content:'宿主提示：上一条回复达到长度上限被截断，其中的工具调用一个都没有执行。请分批提交，每次少量调用，参数保持完整；文字答复请缩短并完整回答，不要把截断的内容当成已完成。'});continue;
   }
   if(!reply.tool_calls?.length){
    if(webRequired&&webEnabled&&!webState.lastError&&!webState.reminded&&(!webState.attempted||webState.book.length&&!webState.book.some(x=>x.read))){webState.reminded=true;messages.push(assistantMessage(reply,reply.content||'未返回结果'),{role:'user',content:webState.attempted?'请调用read_web_source读取本次检索来源的正文后再给出核实结论。':'本次需要联网核实，请先调用search_web_sources；检索词取自本次输入或已授权的文档短词。'});continue;}
    const missingKind=publicKinds.find(k=>!publicState.completedKinds.includes(k)&&!publicState.remindedKinds.includes(k));if(publicRequired&&publicEnabled&&!publicState.lastError&&(missingKind||!publicState.attempted&&!publicState.reminded)){publicState.reminded=true;if(missingKind)publicState.remindedKinds.push(missingKind);messages.push(assistantMessage(reply,reply.content||'未返回结果'),{role:'user',content:'用户要求联网核实'+(missingKind==='policy'?'采购政策':missingKind==='announcement'?'采购公告':'采购政策或公告')+'；请调用search_procurement_sources，关键词取自本次用户输入，无法检索时如实说明。'});continue;}
    if(controller.unfinished()&&controller.finalizations++<limits.finalizations){messages.push(assistantMessage(reply,reply.content||'未返回结果'),{role:'user',content:'任务尚有未验收目标，请依据宿主状态继续分析和执行，不得用文字声明完成。已成功项不重放。\n'+JSON.stringify(controller.brief())});continue;}
    const done=await finishReviewed(reply.content||'模型未返回文字。',{reply});if(done!==null)return done;continue;
   }
   // Only the first 16 calls of a reply run; the rest get an explicit not-executed result.
   const overflow=reply.tool_calls.length>16;overflowBatches=overflow?overflowBatches+1:0;
   if(overflowBatches>=2)messages.push({role:'system',content:'宿主执行提醒：连续两批都超过16个调用。请少量分批提交，或改用能一次处理多个目标的批量工具。'});
   messages.push(assistantMessage(reply,reply.content||null));
   // A failed, unwritten planned write blocks only its own unit and dependent steps for the rest of the batch.
   let skipBatch=false,stop=false,ended=null;const failedUnits=[];
   const blockedByFailure=call=>{if(!failedUnits.length||call.function?.name!=='run_local_primitive')return failedUnits.length>0;let b;try{b=JSON.parse(call.function.arguments||'{}');}catch{return true;}return failedUnits.some(f=>b?.step_id===undefined?!controller.style.continueAfterFailure||controller.steps.find(s=>s.id===f.stepId)?.tool===b?.primitive_id:(f.stepId===b.step_id&&f.operationId===b.operation_id)||!controller.independentOf(f,b.step_id));};
   for(const [index,call] of reply.tool_calls.entries()){
    if(index>=16){messages.push({role:'tool',tool_call_id:call.id,content:JSON.stringify({ok:false,changed:false,errorCode:'not_executed',error:'本批超过16个调用，此调用未执行，请下一轮提交。'})});continue;}
    // Every tool call in the transcript needs a result, or a continued conversation is invalid for the model API.
    cancelled();if(++count>limits.calls){for(const rest of reply.tool_calls.slice(index))messages.push({role:'tool',tool_call_id:rest.id,content:JSON.stringify({ok:false,changed:false,errorCode:'not_executed',error:'本轮工具调用次数已用完，此调用未执行；继续后重新提交。'})});return pause('calls');}
    if(skipBatch||blockedByFailure(call)){messages.push({role:'tool',tool_call_id:call.id,content:JSON.stringify({ok:false,changed:false,errorCode:'dependency_not_executed',error:'前一步尚未完成，本批后续调用未执行；先处理失败步骤。'})});continue;}
    const name=call.function?.name;let result,a={},mutation=false,contract,entered=false;const priorReceipt=s.receipt,priorConfirmationWaits=controller.confirmationWaits||0;
    try{
     if(!tools.some(t=>t.function.name===name))throw Object.assign(Error('没有开放此工具，请查询能力目录'),{code:'unknown_tool'});
     try{a=JSON.parse(call.function.arguments||'{}');if(!a||typeof a!=='object'||Array.isArray(a))throw Error();}catch{throw Object.assign(Error('工具参数必须是JSON对象'),{code:'invalid_arguments'});}
     onTrace((name==='list_local_primitives'?'查询工具参数 · ':['read_selection','read_document','read_table_model','get_task_state'].includes(name)?'读取 · ':'执行 · ')+name+(a.primitive_id?' / '+a.primitive_id:''));
     if(name==='list_local_primitives')discoveries++;
     if(name==='plan_task'){
      const allowedReads=new Set(['read_document','read_selection','read_table_model',...(engine.list?.()||[]).filter(t=>t.readOnly===true).map(t=>t.id)]);
      if(a.steps?.some(step=>step.kind==='read'&&!allowedReads.has(step.read_tool)))throw Object.assign(Error('read_tool必须是当前能力目录中的只读工具'),{code:'plan_invalid'});
      result=controller.plan(a.steps);
     }
     else if(name==='get_task_state')result={ok:true,...controller.brief()};
     else if(name==='search_technical_help'||name==='read_technical_reference'){
      if(name==='search_technical_help'&&++controller.searches>limits.searches||name==='read_technical_reference'&&++controller.references>limits.references)throw Object.assign(Error('本任务技术资料查询预算已用完'),{code:'research_limit'});
      const primitive=a.primitive_id||controller.pending?.tool;
      if(name==='search_technical_help'&&!engine.list().some(t=>t.id===primitive))throw Object.assign(Error('只能查询当前能力目录中的技术接口'),{code:'invalid_arguments'});
      onTrace('查阅官方技术资料 · 不发送文档正文');
      result=await research(name,name==='search_technical_help'?{primitive_id:primitive,topic:a.topic||technicalTopic(controller.pending?.kind)}:{reference_id:a.reference_id},signal);
     }else if(name==='search_web_sources'||name==='read_web_source'){
      if(!webRequired)throw Object.assign(Error('本次任务未要求联网检索。'),{code:'search_not_requested'});
      webState.attempted=true;
      if(name==='search_web_sources'){
       if(++webState.searches>8)throw Object.assign(Error('本任务网页检索次数已用完。'),{code:'research_limit'});
       const keywords=await gatedKeywords((k,allow)=>webKeywords(k,{userText:publicSearchInput,documentText:s.frozenText,allowDocument:allow}),a.keywords);
       onTrace('联网检索 · '+keywords);
       result=rememberWebSearch(webState.book,await webSearch(name,{keywords,kind:a.kind||'general'},signal));
       onTrace('检索来源 · '+({deepseek:'DeepSeek',bing_rss:'Bing（备用）',none:'无有效结果'}[result.source]||'网页')+' · '+result.items.length+' 条');
      }else{
       if(++webState.reads>16)throw Object.assign(Error('本任务网页正文读取次数已用完。'),{code:'research_limit'});
       if(!webState.book.some(x=>x.reference_id===a.reference_id))throw Object.assign(Error('只能读取本次检索返回的网页。'),{code:'source_denied'});
       onTrace('读取网页正文');result=rememberWebRead(webState.book,await webSearch(name,{reference_id:a.reference_id},signal));
      }
      webState.lastError='';
     }else if(name==='search_procurement_sources'||name==='read_procurement_source'){
      if(name==='search_procurement_sources'){
       if(!publicRequired)throw Object.assign(Error('本次要求没有明确联网查询采购政策或公告；只处理用户指定的文档内容。'),{code:'search_not_requested'});
       publicState.attempted=true;if(++publicState.searches>4)throw Object.assign(Error('本任务采购检索次数已用完'),{code:'research_limit'});
       const keywords=await gatedKeywords((k,allow)=>allowedKeywords(k,{userText:publicSearchInput,documentText:s.frozenText,allowDocument:allow}),a.keywords);
       onTrace('联网查询中国政府采购网 · 仅发送检索词');
       result=rememberSearch(publicState.book,await procurement(name,{kind:a.kind,keywords,notice_type:a.notice_type},signal));if(result.ok&&!publicState.completedKinds.includes(a.kind))publicState.completedKinds.push(a.kind);publicState.lastError='';
      }else{
       if(++publicState.reads>6)throw Object.assign(Error('本任务采购正文读取次数已用完'),{code:'research_limit'});
       if(!publicState.book.some(x=>x.reference_id===a.reference_id))throw Object.assign(Error('只能读取本次检索返回的官方来源'),{code:'source_denied'});
       onTrace('读取中国政府采购网来源正文');result=rememberRead(publicState.book,await procurement(name,{reference_id:a.reference_id},signal));
      }
     }else if(name==='submit_understanding'){
      // The card is the user's view of what the Agent will do; a high risk waits for a host-side click, never a model turn.
      if(++controller.understandingSubmissions>3)throw Object.assign(Error('理解卡最多提交3次'),{code:'understanding_limit'});
      const paragraphs=s.paragraphs?s.paragraphs(s.range(),false).map(p=>(s.currentText?s.currentText(Number(p.Range.Start),Number(p.Range.End)):String(p.Range.Text)).replace(/[\r\x07]+$/,'')):String(s.frozenText).split('\r');
      const card=checkUnderstanding(a,{paragraphs,scopeLength:String(s.frozenText).length,style:s.style?.id});
      if(card.risk==='low'){controller.understanding={...card,confirmed:false};onEvent({type:'understanding',card:controller.understanding});result={ok:true,risk:'low',note:'理解卡已登记，直接执行。'};}
      else if(!confirmUnderstanding){ended='这项修改需要你确认（'+card.reasons.join('、')+'），当前界面不能确认，没有修改文档。';result={ok:false,changed:false,errorCode:'confirmation_unavailable',error:ended};}
      else{onTrace('理解卡 · 等待你确认：'+card.reasons.join('、'));onEvent({type:'understanding',card,waiting:true});controller.confirmationWaits=(controller.confirmationWaits||0)+1;const asked=Date.now();let approved;try{approved=await timing.wait(()=>confirmUnderstanding(card,signal));}finally{waited+=Date.now()-asked;}cancelled();
       if(approved===true){controller.understanding={...card,confirmed:true};onEvent({type:'understanding',card:controller.understanding});result={ok:true,approved:true,risk:'high',note:'用户已确认，按此理解执行。'};}
       else{ended='你选择了修改要求，本次没有按这张理解卡修改文档。请调整要求后重新发送。';result={ok:true,approved:false,note:ended};}}
     }else if(name==='request_scope_expansion'){
      result=await expandScope(a);
     }else if(name==='trial_solution'){
      if(++controller.trials>limits.trials)throw Object.assign(Error('本任务副本试验次数已用完'),{code:'trial_limit'});
      result=await trial(a.operations,engine,signal);onTrace(result.ok?'副本验证通过 · 原文档未修改':'副本验证未通过 · 原文档未修改');
     }else if(name==='run_local_primitive'){
      a.scope=a.scope==='authorized'?s.scope:a.scope||s.scope;
      contract=engine.list?.().find(t=>t.id===a.primitive_id);mutation=contract?.readOnly!==true;
      if(engine.list&&!contract)throw Object.assign(Error('未知或未开放的原语：'+a.primitive_id),{code:'unknown_primitive'});
      if(mode==='chat'&&mutation)throw Object.assign(Error('对话模式没有写入权限'),{code:'write_denied'});
      try{a.parsedArgs=typeof a.args_json==='string'?JSON.parse(a.args_json):a.args_json||{};}catch{throw Object.assign(Error('args_json不是合法JSON对象'),{code:'invalid_arguments'});}
      a.scope=a.scope==='authorized'?s.scope:a.scope||s.scope;
      if(mutation&&requireUnderstanding&&mode==='agent'){
       if(!controller.understanding)throw Object.assign(Error('先调用submit_understanding提交理解卡（目标、涉及段落、假设、风险）再修改文档；理解卡可以和修改放在同一批，排在最前'),{code:'understanding_required'});
       const risk=writeRisk(a.primitive_id,a.parsedArgs,{style:s.style?.id,scopeLength:String(s.frozenText).length});
       if(risk&&!(controller.understanding.confirmed&&controller.understanding.risks.includes(risk)))throw Object.assign(Error(`这一步属于${riskNames[risk]}，要先在理解卡中标明（structure_change或large_deletion）并重新提交，由用户确认后才能写入`),{code:'understanding_required'});
      }
      if(mutation)controller.beforeWrite(a.step_id,a);
      else controller.beforeRead(a.step_id,a.primitive_id);
      entered=true;result=await engine.execute(a.primitive_id,a.parsedArgs,a.scope,signal,a.selector,a.chapter);
     }else {controller.beforeRead(a.step_id,name);entered=true;result=await engine.auxiliary(name,a,signal);}
    }catch(error){
     cancelled();if(name==='search_web_sources'||name==='read_web_source')webState.lastError=error.message;if(name==='search_procurement_sources'||name==='read_procurement_source')publicState.lastError=error.message;let changed=false,uncertain=false;
     if(entered&&mutation){const current=s.receipt;changed=current!==priorReceipt&&current?.changed===true;uncertain=changed||s.tainted===true;
      if(!uncertain&&(!error.code||!['preflight_failed','invalid_selector','api_unavailable','pending_native_validation','retired','document_changed','content_changed','write_denied','scope_denied','file_denied','review_write_denied','duplicate_mutation','session_closed'].includes(error.code)))uncertain=true;
     }
     result={ok:false,error:error.message,errorCode:error.code||'tool_error',...error.scopeTarget?{scopeTarget:error.scopeTarget}:{},changed,uncertain};
    }
    cancelled();
    if(mutation&&result.ok===false&&result.changed===false&&!result.uncertain){try{s.check?.(false,{strict:true});}catch(e){result={...result,error:e.message,errorCode:e.code||'content_changed'};}}
    // A native locator proved that the frozen cell needs its containing table. Ask once; never automatically
    // replay the failed read/write. The executor receives the new bounds and must re-read and continue itself.
    if(result.scopeTarget==='table'&&['scope_denied','read_table_target_not_found'].includes(result.errorCode)&&result.changed===false&&!result.uncertain&&requestScope&&!controller.scopeRequests){
     try{const grant=await expandScope({target:'table',reason:'这项操作需要读取或联动原选中单元格所在表格的其他部分'});result={...result,...grant.approved?{scopeExpansion:grant.scopeExpansion,scopeExpandable:true,error:'当前整表已获授权，请按新范围重新读取表格模型，再继续原任务。'}:{error:'你保留了原选区，整表操作未获授权；没有执行这一步。'}};}
     catch(error){cancelled();result={...result,scopeExpandable:false,error:error.message,errorCode:error.code||'scope_request_failed'};}
    }
    if(result.errorCode==='scope_denied'&&result.changed===false&&!result.uncertain&&requestScope&&s.scope!=='document'&&!controller.scopeRequests)result={...result,scopeExpandable:true};
    const diagnostic=['plan_task','get_task_state','search_technical_help','read_technical_reference','search_procurement_sources','read_procurement_source','search_web_sources','read_web_source','trial_solution','request_scope_expansion','submit_understanding'].includes(name);
    // A refused re-plan or an unusable trial copy while a write is unresolved is a dead end too.
    if(diagnostic&&result.ok===false&&['plan_invalid','trial_clone_mismatch'].includes(result.errorCode)&&[...controller.failures.values()].some(f=>f.mutation)&&controller.deadEnd()){controller.stopStuck(call,a);stop=true;skipBatch=true;}
    if(!diagnostic){const processed=controller.record(call,a,result,{mutation,contract,readContext:readContext()});result=processed.result;if(processed.stop){stop=true;skipBatch=true;}
     if(result.recovery&&memory){try{result.experience=await memory('lookup',{primitive_id:a.primitive_id,technique:result.recovery.kind},signal);}catch(error){cancelled();}}
     if(result.recovery?.kind==='compatibility'&&allowWeb&&research&&contract&&!autoSearches.has(a.primitive_id)&&controller.searches<limits.searches){
      autoSearches.add(a.primitive_id);controller.searches++;onTrace('自动查找WPS接口解决办法 · '+a.primitive_id);
      try{result.technicalHelp=await research('search_technical_help',{primitive_id:a.primitive_id,topic:'compatibility'},signal);}catch(error){cancelled();result.technicalHelp={ok:false,error:'技术检索暂不可用，继续依据本地能力分析。'};}
     }
     if(mutation&&result.ok){discoveries=0;discoveryFocused=false;}
     if(mutation&&result.ok&&controller.receipts.at(-1)?.recoveryOfCallId&&memory){try{await memory('record',{primitive_id:a.primitive_id,technique:controller.receipts.at(-1).technique},signal);}catch(error){cancelled();}}
     if(result.ok===false&&!result.duplicateSkipped){if(mutation&&a.step_id!==undefined&&controller.steps.length&&(result.isolated||result.changed===false&&!result.uncertain)&&!result.terminal)failedUnits.push({stepId:a.step_id,operationId:a.operation_id});else skipBatch=true;}
    }else {controller.noProgress++;if(result.ok===false){skipBatch=true;if(name==='plan_task'&&!controller.steps.length)controller.planningError=result.error;}}
    const reading=result.readingProgress,unwritten=result.changed===false&&!result.uncertain,recoveryKind=result.recovery?.recoverable?result.recovery.kind:undefined;
    const detailedDiscovery=name==='list_local_primitives'&&(a.primitive_id||a.query)&&result.ok!==false&&result.items?.length;
    const contractAlreadyProvided=Boolean(detailedDiscovery&&result.items.every(x=>controller.providedContracts.has(x.id)));
    if(detailedDiscovery)for(const x of result.items)controller.providedContracts.add(x.id);
    let repeatedAttempt=false;if(mutation){const key=result.ok===false&&unwritten&&recoveryKind?digest(canonical({tool:a.primitive_id,args:a.parsedArgs,scope:a.scope,selector:a.selector,chapter:a.chapter,errorCode:result.errorCode})):null;repeatedAttempt=Boolean(key&&key===controller.lastUnwrittenFailureKey);controller.lastUnwrittenFailureKey=key;}
    const processEvent={type:'tool',round:controller.roundsSeen,name,primitive:a.primitive_id,mutation:Boolean(mutation),ok:result.ok!==false,errorCode:result.errorCode,changed:result.changed===true,targets:Number(result.targets)||0,unwritten,recoveryKind,repeatedAttempt,contractAlreadyProvided,waitedForConfirmation:(controller.confirmationWaits||0)>priorConfirmationWaits,
     ...reading?{readChannel:reading.channel,readRepeated:reading.repeated,readLowYield:reading.lowYield,readGeneration:reading.generation,nextUnreadOffset:reading.nextUnreadOffset}:{},
     ...name==='plan_task'&&result.ok?{planMutationSteps:a.steps.filter(x=>(x.kind||'mutation')==='mutation').length,planOperations:a.steps.reduce((n,x)=>n+((x.kind||'mutation')==='mutation'?(x.operations?.length||1):0),0),planHasDependencies:a.steps.some(x=>x.depends_on?.length||x.kind==='read'||x.kind==='verification')}:{}};
    const hint=processHint(controller.processPolicy,controller.processHintState,processEvent);if(hint){result={...result,processGuidance:hint};onTrace('执行经验 · '+LESSONS[hint.lessonId].skill);onEvent({type:'process_guidance',lessonId:hint.lessonId,previousCount:hint.previousCount});}
    const toolMessage={role:'tool',tool_call_id:call.id,content:JSON.stringify(result)};messages.push(toolMessage);onTrace(JSON.stringify(result));
    onEvent(processEvent);
    if(!READ_TOOLS.has(name)&&contract?.readOnly!==true)compactable.set(toolMessage,controller.roundsSeen);
    if(result.terminal){stop=true;skipBatch=true;}
    if(ended)skipBatch=true;
   }
   if(ended)return finish(ended,true);
   if(stop&&controller.pauseReason==='repairs')return pause('repairs');
   if(stop)return controller.unfinished()?finish(controller.pending?.error||'宿主已结束当前会话。',true):await finishReviewed('宿主已结束当前会话。',{correct:false});
   if(controller.noProgress>=limits.noProgress)return finish('连续读取或诊断未取得可验收进展，已停止循环。',true);
  }
  return pause('rounds');
 }catch(error){s.taskOutcome={...controller.finish(error.message,{forced:true,hostChanged:(s.touches||0)>turnTouches,hostUncertain:s.tainted===true,receiptStart:turnReceiptStart}),status:signal.aborted?'cancelled':'partial'};throw error;}
 finally{
  try{if(mode==='agent')s.endTask?.();}
  finally{const measured=timing.finish();controller.timingTotals=measured;if(s.taskOutcome)s.taskOutcome.timing=measured;onEvent({type:'timing',timing:measured});onTrace(timingText(measured));}
 }
}
