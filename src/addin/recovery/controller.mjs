import {canonical} from '../engine/util.mjs';
import {diagnose,limits,techniques,verifiedReceipt,receiptSummary,styleOf} from './policy.mjs';
import {ReadProgress} from './read-progress.mjs';
const invalid=message=>{throw Object.assign(Error(message),{code:'plan_invalid'});};
const definition=({id,goal,kind,depends_on,operations,read_tool})=>({id,goal,kind,depends_on,...read_tool?{read_tool}:{},...operations?{operations:operations.map(({id,goal})=>({id,goal}))}:{}});
const unitKey=args=>canonical([args.step_id??null,args.operation_id??null]);
const validId=id=>typeof id==='string'&&/^[a-zA-Z0-9_-]{1,40}$/.test(id);
const validGoal=goal=>typeof goal==='string'&&goal.trim()&&goal.length<=600;
export class RecoveryController {
 constructor({mode,scope,style,onEvent=()=>{}}){this.style=styleOf(style);this.readProgress=new ReadProgress();this.autoSequence=0;this.corrections=0;this.understanding=null;this.understandingSubmissions=0;this.scopeRequests=0;this.scopeExpanded=false;this.mode=mode;this.scope=scope;this.onEvent=onEvent;this.steps=[];this.receipts=[];this.repairs=0;this.failedAttempts=new Map();this.pending=null;this.noProgress=0;this.finalizations=0;this.searches=0;this.references=0;this.trials=0;this.sequence=0;this.problemSequence=0;this.failures=new Map();}
 emit(type,detail={}){this.onEvent({type,...detail});}
 plan(steps){
  if(!Array.isArray(steps)||!steps.length||steps.length>12)invalid('计划需要1至12个步骤，每步只执行一个可验收操作。');
  const ids=new Set(),normalized=steps.map(x=>{if(!x||!validId(x.id)||ids.has(x.id)||!validGoal(x.goal)||!Array.isArray(x.depends_on??[])||(x.depends_on||[]).some(id=>!ids.has(id))||!['mutation','read','verification'].includes(x.kind||'mutation'))invalid('步骤id、目标、类型或依赖无效，依赖必须指向前面的步骤。');if(x.kind==='verification'&&!x.depends_on?.length)invalid('验收步骤必须依赖具体操作步骤，不能凭空声明完成。');
   if(x.kind==='read'?(typeof x.read_tool!=='string'||!x.read_tool):x.read_tool!==undefined)invalid('只读步骤必须绑定read_tool；修改和验收步骤不能声明read_tool。');
   if(x.operations!==undefined){if(['verification','read'].includes(x.kind)||!Array.isArray(x.operations)||!x.operations.length||x.operations.length>64)invalid('批量修改需要1至64个冻结子操作，读取和验收步骤不能包含修改。');const opIds=new Set();for(const op of x.operations){if(!op||!validId(op.id)||opIds.has(op.id)||!validGoal(op.goal))invalid('批量子操作id或目标无效/重复。');opIds.add(op.id);}}
   ids.add(x.id);return definition({...x,kind:x.kind||'mutation',depends_on:x.depends_on||[]});});
  // Host-created steps for direct calls are not part of the model's frozen plan. Unwritten ones are replaced by a first plan.
  const planned=this.steps.filter(s=>!s.auto);
  if(!planned.length&&this.steps.length&&!this.receipts.some(r=>r.changed)){for(const s of this.steps)for(const [key,f] of this.failures)if(f.stepId===s.id)this.failures.delete(key);this.steps=[];if(this.pending?.mutation)this.pending=null;}
  if(planned.length&&this.steps.length){if(canonical(normalized)!==canonical(planned.map(definition))){
   const old=planned.map(definition),withoutType=({kind,read_tool,...rest})=>rest;
   const correction=normalized.length===old.length&&normalized.every((next,i)=>{
    if(canonical(next)===canonical(old[i]))return true;
    const attempts=this.receipts.filter(r=>r.stepId===old[i].id);
    return old[i].kind==='mutation'&&next.kind==='read'&&!old[i].operations&&this.steps[i].status!=='verified'&&canonical(withoutType(next))===canonical(withoutType(old[i]))&&attempts.some(r=>r.readOnly&&r.errorCode==='plan_invalid')&&attempts.every(r=>r.readOnly&&!r.changed&&!r.uncertain&&!r.verified);
   });
   if(!correction)invalid('任务计划已经冻结；恢复只能调整未完成步骤的方法，不能删除目标或改写成功项。');
   normalized.forEach((next,i)=>{if(next.kind!==old[i].kind){this.steps[i].kind='read';this.steps[i].read_tool=next.read_tool;this.steps[i].status='pending';}});this.emit('plan',{steps:this.steps});
  }}
  else {if(this.receipts.some(r=>r.changed))invalid('已经写入，不能用新计划改写先前目标。');this.steps=normalized.map(s=>({...s,status:'pending',...s.operations?{operations:s.operations.map(op=>({...op,status:'pending'}))}:{}}));this.emit('plan',{steps:this.steps});}
  this.planningError=null;return {ok:true,steps:this.steps};
 }
 beforeWrite(stepId,args){
  // Planning is optional: a direct write gets its own host step (a retry of a failed direct write reuses it).
  if(stepId===undefined){this.planningError=null;const retry=this.steps.find(s=>s.auto&&s.tool===args.primitive_id&&s.status==='failed');
   stepId=args.step_id=retry?.id||this.addAutoStep(args.primitive_id);}
  const step=this.steps.find(s=>s.id===stepId);if(this.steps.length&&!step)invalid('该写操作必须提供当前计划中的step_id。');
  if(step){
  if(step.kind==='verification')invalid('验收步骤由依赖修改的原生回执自动完成，不能借此再次写入。');
  if(step.kind==='read')invalid('只读计划步骤不能执行修改。');
  if(step.status==='verified')throw Object.assign(Error('此目标已通过验收，不能再次执行或换工具重放'),{code:'duplicate_mutation'});
  if(step.operations){const op=step.operations.find(op=>op.id===args.operation_id);if(!op)invalid('批量修改必须提供冻结清单中的operation_id；每个单元格/目标使用独立子操作。');if(op.status==='verified')throw Object.assign(Error('此子操作已通过验收，保留结果，仅继续剩余子操作'),{code:'duplicate_mutation'});}
  else if(args.operation_id!==undefined)invalid('该步骤没有登记批量子操作，不能临时增加operation_id。');
  if(step.depends_on.some(id=>this.steps.find(s=>s.id===id).status!=='verified'))invalid('依赖步骤尚未通过验收，先处理依赖。');
  }
  // An unresolved, proven-unwritten failure only blocks its own unit and the steps that depend on it.
  // Unplanned writes cannot prove independence, so they still wait for the failed call to be resolved.
  const failures=[...this.failures.values()],own=failures.find(f=>f.stepId===stepId&&f.operationId===args.operation_id);
  if(failures.some(f=>f!==own&&!this.independentOf(f,stepId)))invalid('先解决当前失败子操作，或只执行不依赖它的其他步骤。');
  if(own?.locked)throw Object.assign(Error('该目标已写入但回读不符，已保留结果，不能再次修改；继续处理其他目标或如实报告。'),{code:'target_locked'});
  // A selector the tool rejected outright selected nothing, so it does not bind the retry; scope and exclusions still do.
  if(own){const old=own.args;for(const key of ['selector','scope','chapter'])if(!(key==='selector'&&own.errorCode==='invalid_selector')&&!(key==='chapter'&&own.errorCode==='target_not_found')&&!(key==='scope'&&this.scopeExpanded&&(this.scope==='document'&&/^document/.test(String(args.scope))&&!/^document/.test(String(old.scope))||this.scope==='selection'&&old.scope==='cursor'&&args.scope==='selection'))&&canonical(old[key]??null)!==canonical(args[key]??null))throw Object.assign(Error('恢复不能改变原调用范围或选择器'),{code:'recovery_scope_changed'});
   // Exact target texts that located nothing (target_not_found) named no target, so a corrected locator is the recovery;
   // exclusions and protected header rows always bind.
   const oldArgs=old.parsedArgs||{},next=args.parsedArgs||{};for(const key of Object.keys(oldArgs).filter(k=>/^exclude|^header_rows$/.test(k)||k==='target_texts'&&own.errorCode!=='target_not_found'))if(canonical(oldArgs[key])!==canonical(next[key]))throw Object.assign(Error('恢复不能删除或改写目标及排除条件：'+key),{code:'recovery_scope_changed'});
  }
 }
 addAutoStep(tool){const id='auto'+(++this.autoSequence);this.steps.push({id,goal:'直接执行 '+(tool||'修改'),kind:'mutation',depends_on:[],status:'pending',auto:true,tool});this.emit('plan',{steps:this.steps});return id;}
 dependsOn(stepId,targets){const seen=new Set(),walk=id=>{const step=this.steps.find(s=>s.id===id);return (step?.depends_on||[]).some(dep=>targets.has(dep)||(!seen.has(dep)&&(seen.add(dep),walk(dep))));};return walk(stepId);}
 independentOf(failure,stepId){
  if(!this.style.continueAfterFailure||failure.stepId===undefined||stepId===undefined)return false;
  const step=this.steps.find(s=>s.id===stepId);if(!step)return false;
  if(failure.stepId===stepId)return Boolean(step.operations);
  return !this.dependsOn(stepId,new Set([failure.stepId]));
 }
 beforeRead(stepId,tool){
  if(stepId===undefined)return;
  const step=this.steps.find(s=>s.id===stepId);if(!step||step.kind!=='read'||step.read_tool!==tool)invalid('读取须绑定kind=read和对应read_tool，不能以读取验收修改步骤。');
  if(step.depends_on.some(id=>this.steps.find(s=>s.id===id).status!=='verified'))invalid('读取依赖尚未完成。');
 }
 verifyDependencies(){for(const check of this.steps.filter(s=>s.kind==='verification'))if(check.depends_on.every(id=>this.steps.find(s=>s.id===id).status==='verified')){check.status='verified';check.evidenceCallIds=[...new Set(check.depends_on.flatMap(id=>{const dependency=this.steps.find(s=>s.id===id);return dependency.evidenceCallIds||[dependency.callId];}))];}}
 record(call,args,result,{mutation=false,contract,readContext}={}){
  // A write that failed before reaching beforeWrite (unknown tool, bad JSON) still gets its own host step.
  if(mutation&&args.step_id===undefined)args.step_id=this.addAutoStep(args.primitive_id||call.function.name);
  const step=this.steps.find(s=>s.id===args.step_id),unit=step?.operations?step.operations.find(op=>op.id===args.operation_id):step;
  const receipt={sequence:++this.sequence,callId:call.id,tool:args.primitive_id||call.function.name,stepId:args.step_id,operationId:args.operation_id,readOnly:!mutation,...receiptSummary(result),...result.richPreservation?{richPreservation:result.richPreservation}:{},...result.revisionPolicy?{revisionPolicy:result.revisionPolicy}:{},...result.textChangeMode?{textChangeMode:result.textChangeMode}:{}};this.receipts.push(receipt);
  // A proven-unwritten duplicate of a verified unit is skipped, never retried.
  // Keep the successful state and allow unrelated pending units in this batch.
  if(mutation&&result.errorCode==='duplicate_mutation'&&result.changed===false&&!result.uncertain&&unit?.status==='verified'){
   this.noProgress++;receipt.skipped=true;return {result:{...result,duplicateSkipped:true,taskState:this.state()},stop:false};
  }
  if(result.ok!==false&&(!mutation||verifiedReceipt(result))){
   if(mutation){if(result.changed)this.readProgress.invalidate();if(unit){unit.status='verified';unit.callId=call.id;}if(step?.operations){step.status=step.operations.every(op=>op.status==='verified')?'verified':'in_progress';step.evidenceCallIds=step.operations.filter(op=>op.status==='verified').map(op=>op.callId);}this.noProgress=0;this.deadEnds=0;this.failures.delete(unitKey(args));const recovered=this.pending;if(recovered&&(!recovered.mutation||recovered.stepId===args.step_id&&recovered.operationId===args.operation_id||recovered.auto&&step?.auto)){if(recovered.auto)for(const [key,f] of this.failures)if(!f.locked&&this.steps.find(s=>s.id===f.stepId)?.auto)this.failures.delete(key);receipt.recoveryOfCallId=recovered.callId;receipt.technique=recovered.kind;this.pending=null;this.emit('recovered',{receipt,technique:recovered.kind});}this.verifyDependencies();this.emit('verified',{receipt,steps:this.steps});result={...result,taskProgress:step?{stepId:step.id,status:step.status,completed:step.operations?.filter(op=>op.status==='verified').map(op=>op.id),remaining:step.operations?.filter(op=>op.status!=='verified').map(op=>({id:op.id,goal:op.goal}))}:undefined};}
   else {
    receipt.ok=true;const reading=this.readProgress.observe(receipt.tool,result,readContext);if(call.function.name==='list_local_primitives'||!reading.progress)this.noProgress++;else this.noProgress=0;
    // Metadata supplements the complete native result. It never substitutes a previous read or a summary.
    if(reading.channel)result={...result,readingProgress:reading};
    if(step?.kind==='read'&&step.read_tool===receipt.tool&&result.nextOffset==null&&result.data?.nextOffset==null){step.status='verified';step.callId=call.id;receipt.ok=true;this.verifyDependencies();this.emit('verified',{receipt,steps:this.steps});}if(this.pending&&!this.pending.mutation&&this.pending.tool===receipt.tool)this.pending=null;
   }
   return {result,stop:false};
  }
  if(mutation&&result.errorCode==='target_locked'&&result.changed===false){this.noProgress++;receipt.skipped=true;return {result:{...result,duplicateSkipped:true,taskState:this.state()},stop:false};}
  if(mutation&&result.ok!==false)result={...result,ok:false,error:result.changed?'写入已发生，但缺少完整验收证明':'没有目标通过验收，请重新定位目标',errorCode:result.changed?'acceptance_failed':'target_not_found',changed:result.changed===true};
  Object.assign(receipt,receiptSummary(result));
  if(mutation&&result.errorCode==='recovery_scope_changed'&&this.deadEnd()){this.stopStuck(call,args);return {result,stop:true};}
  const diagnosis=diagnose(result),signature=canonical({tool:receipt.tool,args:args.parsedArgs||args,errorCode:result.errorCode}),attempts=(this.failedAttempts.get(signature)||0)+1;this.failedAttempts.set(signature,attempts);
  // Repeating one problem or making no progress ends the task; only the total repair budget pauses it for a resumable continue.
  const stuck=attempts>limits.perProblem||this.noProgress>=limits.noProgress,budgetOut=diagnosis.recoverable&&!stuck&&this.repairs>=limits.repairs,canRecover=diagnosis.recoverable&&!stuck&&!budgetOut;
  if(unit&&unit.status!=='verified')unit.status='failed';if(step?.operations&&step.status!=='verified')step.status='in_progress';
  // A known, read-back mismatch keeps its written result and locks only that unit; independent units continue.
  if(diagnosis.kind==='mismatch'&&this.style.isolateMismatch&&mutation&&unit&&result.changed===true&&!result.uncertain){
   unit.status='mismatched';const problem={...diagnosis,locked:true,mutation:true,callId:call.id,stepId:args.step_id,operationId:args.operation_id,args,error:result.error||diagnosis.reason,tool:receipt.tool};
   this.failures.set(unitKey(args),problem);(this.mismatches??=[]).push(problem);this.emit('mismatch',{diagnosis:problem});
   return {result:{...result,isolated:true,recovery:{kind:'mismatch',instruction:'该目标已写入但回读不符，结果已保留，不能再改它。继续执行不依赖它的其他目标，最后如实报告这一处不符。'}},stop:false};
  }
  if(!canRecover&&!budgetOut){this.pending={...diagnosis,callId:call.id,stepId:args.step_id,operationId:args.operation_id,error:result.error,recoverable:false};this.emit('blocked',{diagnosis:this.pending});return {result,stop:true};}
  if(!budgetOut)this.repairs++;this.noProgress++;const problem={...diagnosis,errorCode:result.errorCode,auto:!step||step.auto===true,mutation:mutation&&result.errorCode!=='plan_invalid',problemId:++this.problemSequence,callId:call.id,stepId:args.step_id,operationId:args.operation_id,args,error:result.error,tool:receipt.tool};
  // A failed diagnostic read cannot erase the original unresolved write goal.
  // A refused scope change must not replace the original attempt that still binds this unit.
  if(problem.mutation&&!(result.errorCode==='recovery_scope_changed'&&this.failures.has(unitKey(args))))this.failures.set(unitKey(args),problem);
  if(!this.pending?.mutation||mutation)this.pending=problem;
  const recovery={...diagnosis,recoveryOfCallId:call.id,remaining:limits.repairs-this.repairs,instruction:techniques[diagnosis.kind],contract,completed:this.steps.filter(s=>s.status==='verified').map(s=>s.id),next:'先获取缺少的参数/定位/兼容证据；按原目标修正方案。成功项不重放，联网资料不授予新能力。'};
  result={...result,recovery,...diagnosis.kind==='parameters'?{parameterCorrection:{tool:contract,instruction:recovery.instruction}}:{}};
  this.emit('diagnosis',{diagnosis:problem});if(budgetOut){this.pauseReason='repairs';return {result,stop:true};}return {result,stop:false};
 }
 // Host refusals that lead nowhere (a changed target during recovery, a frozen plan, an unusable trial copy) are dead
 // ends. After limits.deadEnds of them without a newly verified write the task stops and reports what is left.
 deadEnd(){this.deadEnds=(this.deadEnds||0)+1;return this.deadEnds>=limits.deadEnds;}
 stopStuck(call,args={}){
  const open=[...this.failures.values()].filter(f=>f.mutation&&!f.locked),goal=f=>{const step=this.steps.find(s=>s.id===f.stepId);return step?.operations?.find(o=>o.id===f.operationId)?.goal||step?.goal||f.tool||'修改';};
  this.pending={kind:'stuck',recoverable:false,mutation:true,callId:call.id,stepId:args.step_id,operationId:args.operation_id,error:(open.length?open.map(f=>goal(f)+'未完成（'+f.error+'）').join('；'):'剩余目标未完成')+'；换方法后仍被拒绝，已停止重试，已完成的修改保留'};
  this.emit('blocked',{diagnosis:this.pending});
 }
 // Pausing keeps plan, receipts, failures and the no-progress count; a continue gets fresh budgets only.
 pause(reason,text){this.pauseReason=reason;const done=this.steps.filter(s=>s.status==='verified').length,left=this.steps.filter(s=>s.status!=='verified'&&!(s.auto&&s.status==='failed')).map(s=>s.goal);
  return {status:'paused',pauseReason:reason,text:'已暂停：'+text+'。已验收'+done+'个步骤'+(left.length?'，还剩：'+left.join('；'):'')+(this.pending?'；待处理：'+this.pending.error:'')+'。点「继续」接着做，已完成的不会重做。',...this.state()};}
 resumeBudget(){this.repairs=0;this.finalizations=0;this.pauseReason=null;}
 // What the model needs to continue: open work, failures and counts. The host keeps every receipt internally.
 brief(){const open=this.steps.filter(s=>s.status!=='verified').map(s=>({id:s.id,goal:s.goal,kind:s.kind,status:s.status,depends_on:s.depends_on,...s.operations?{remainingOperations:s.operations.filter(op=>op.status!=='verified').map(op=>({id:op.id,goal:op.goal,status:op.status}))}:{}}));
  return {scope:this.scope,openSteps:open,verifiedSteps:this.steps.filter(s=>s.status==='verified').length,totalSteps:this.steps.length,pending:this.pending?{kind:this.pending.kind,error:this.pending.error,stepId:this.pending.stepId,operationId:this.pending.operationId}:null,locked:(this.mismatches||[]).map(m=>({stepId:m.stepId,operationId:m.operationId})),receipts:this.receipts.length,recentReceipts:this.receipts.slice(-5),reading:this.readProgress.brief(),repairs:this.repairs,understanding:this.understanding?{goal:this.understanding.goal,confirmed:this.understanding.confirmed,risks:this.understanding.risks}:null};}
 state(){return {scope:this.scope,steps:this.steps,receipts:this.receipts,pending:this.pending?{kind:this.pending.kind,error:this.pending.error,callId:this.pending.callId,stepId:this.pending.stepId,operationId:this.pending.operationId}:null,repairs:this.repairs,review:this.review,understanding:this.understanding,limits};}
 // A failed direct write is an attempt, not a frozen goal; the pending problem and the final review still cover it.
 // A failed look-up read that no read step depends on does not leave a task with verified writes unfinished: the writes
 // carry their own readback receipts and the completion review still checks them. Without a verified write it counts,
 // since an answer may rest on what could not be read.
 unfinished(){const p=this.pending,lookup=p&&!p.mutation&&p.stepId===undefined&&this.receipts.some(r=>!r.readOnly&&r.ok&&r.changed&&r.verified>0);return !!p&&!lookup||!!this.planningError||this.steps.some(s=>s.status!=='verified'&&!(s.auto&&s.status==='failed'));}
 finish(text,{forced=false,unverified=false,hostChanged=false,hostUncertain=false,receiptStart=0}={}){const writes=this.receipts.slice(receiptStart).filter(r=>!r.readOnly),unknown=hostUncertain||writes.some(r=>r.uncertain||r.writeState==='unknown'),changed=hostChanged||writes.some(r=>r.changed),writeSummary=unknown?'本轮写入结果不确定，请核对文档；已停止自动重试。':changed?'本轮已实际修改文档；已完成的修改保留，不重放。':'本轮未实际修改文档。',writeStatus=unknown?'unknown':changed?'written':'not_started';const incomplete=forced||this.unfinished(),mismatch=this.mismatches?.length?'回读不符（已保留，未再修改）：'+this.mismatches.map(m=>this.steps.find(s=>s.id===m.stepId)?.goal||m.tool).join('；')+'。':'';return {status:incomplete?'partial':unverified?'complete_unverified':'complete',text:incomplete?'未全部完成：'+mismatch+(this.pending?.error||this.planningError||this.steps.filter(s=>s.status!=='verified').map(s=>s.goal).join('；')||text)+'。'+writeSummary:text,...this.state(),writeStatus};}
}
