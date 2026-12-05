// Recovery authorizes diagnostics only. Native scope/commit/evidence gates remain authoritative.
export const limits=Object.freeze({rounds:24,calls:64,repairs:10,perProblem:4,noProgress:10,finalizations:3,corrections:2,searches:3,references:4,trials:2,deadEnds:3});
export const techniques=Object.freeze({
 parameters:'重新读取该原语的完整参数契约，修正类型、单位或必填项，保留原目标与排除条件。',
 locate:'重读冻结范围或表格模型，用实际返回的原文、路径和引用重新定位；不可猜坐标或扩大授权。',
 compatibility:'查询WPS官方API说明，检查当前宿主能力。替代方案须保留目标、排除条件及验收；可先调用trial_solution。',
 discovery:'在当前开放能力目录中发现已验证的工具，禁止调用未登记的脚本、COM或文件执行入口。',
 retryable:'这一步没有写入文档。阅读错误原因，修正参数、换用其他已验证工具或先重新读取，再继续；不要重复完全相同的调用。',
 scope:'目标超出当前授权范围，没有写入。需要联动其他单元格时调用request_scope_expansion(target="table")请用户确认当前整表；全文操作才申请target="document"。若返回scopeExpansion，用户已经同意，按新范围重新定位后执行。拒绝后只在原范围内完成。'
});
// Execution styles relax only host conveniences. Uncertain writes, document switch/protection, Chat read-only
// and user-confirmed scope expansion are the same in every style.
export const styles=Object.freeze({
 cautious:Object.freeze({id:'cautious',label:'谨慎',expandParagraphs:false,continueAfterFailure:false,isolateMismatch:false,confirmStructure:true,confirmBatch:true}),
 standard:Object.freeze({id:'standard',label:'标准',expandParagraphs:true,continueAfterFailure:true,isolateMismatch:true,confirmStructure:true,confirmBatch:true}),
 bold:Object.freeze({id:'bold',label:'大胆',expandParagraphs:true,continueAfterFailure:true,isolateMismatch:true,confirmStructure:false,confirmBatch:false})
});
export const styleOf=id=>styles[id]||styles.standard;
const stopCodes=new Set(['bookmark_protected','document_changed','content_changed','uncertain_commit','write_denied','scope_denied','file_denied','save_reopen_denied','review_write_denied','retired','pending_native_validation','duplicate_mutation','session_closed','acceptance_failed']);
const protectedReason=/授权|权限|受保护|保护对象|跨越|跨边界|越界|超出|没有完整落在|旧修订|既有修订|浮动对象|复杂对象|禁止|不重放|已停用|未验收|尚未验证|不支持.*结构|切断|需要.*完整.*选区|完整段落选区/;
export function diagnose(result){
 if(result.uncertain||result.writeState==='unknown')return {kind:'unknown_commit',recoverable:false,reason:'写入状态未知，需要先核对文档。'};
 if(result.mismatched&&!result.unverifiable&&result.changed===true)return {kind:'mismatch',recoverable:false,isolatable:true,reason:'该步骤已写入但回读不符，保留结果，不再修改该目标。'};
 if(result.mismatched||result.unverifiable)return {kind:'acceptance',recoverable:false,reason:'已有验收不符或不可核实项，保留执行结果并停止自动写入。'};
 if(result.changed&&result.ok===false)return {kind:'partial_write',recoverable:false,reason:'该步骤已经开始写入，禁止重放。'};
 if(result.errorCode==='scope_denied'&&result.scopeExpandable===true&&result.changed===false)return {kind:'scope',recoverable:true};
 // This code is issued only by the read_document offset validator. The word 授权 in its guidance is not a
 // write-permission refusal; an unwritten read may correct its absolute offset without widening permission.
 if(result.errorCode==='read_offset_invalid'&&result.changed===false)return {kind:'parameters',recoverable:true};
 // A read-only table lookup cannot commit; let the Agent correct the global path, read the frozen text,
 // or ask the user for scope expansion. Unknown/partial commits and protected write failures still stop above/below.
 if(result.errorCode==='read_table_target_not_found'&&result.changed===false)return {kind:'locate',recoverable:true};
 if(stopCodes.has(result.errorCode)||protectedReason.test(result.error||''))return {kind:'protected',recoverable:false,reason:result.error||result.errorCode};
 if(result.changed!==false)return {kind:'unknown_commit',recoverable:false,reason:'缺少明确未写入的回执。'};
 const error=result.error||'';
 if(['api_unavailable','read_ooxml_failed'].includes(result.errorCode)||/WPS未提供|接口不可用/.test(error))return {kind:'compatibility',recoverable:true};
 if(result.errorCode==='unknown_primitive'||result.errorCode==='capability_gap')return {kind:'discovery',recoverable:true};
 if(result.errorCode==='target_not_found'||result.errorCode==='review_target_not_found'||/未命中|没有找到|不存在|引用.*失效|请先read|请提供明确|不唯一|重复文字|先read_table/.test(error))return {kind:'locate',recoverable:true};
 // recovery_scope_changed is refused before execution: the model must keep the original scope, selector and exclusions.
 if(['preflight_failed','invalid_selector','invalid_arguments','unknown_tool','plan_required','plan_invalid','recovery_scope_changed','understanding_required','understanding_invalid'].includes(result.errorCode))return {kind:'parameters',recoverable:true};
 // Reaching here means a receipt proved nothing was written and no stop/protection rule applies:
 // hand the error back to the model instead of ending the task.
 return {kind:'retryable',recoverable:true};
}
export function verifiedReceipt(r){return r?.ok===true&&!r.uncertain&&!r.mismatched&&!r.unverifiable&&Number(r.targets)>0&&Number(r.verified)===Number(r.targets);}
export function receiptSummary(r){return {ok:r?.ok===true,changed:r?.changed===true,writeState:r?.writeState,targets:Number(r?.targets)||0,verified:Number(r?.verified)||0,mismatched:Number(r?.mismatched)||0,unverifiable:Number(r?.unverifiable)||0,errorCode:r?.errorCode,uncertain:r?.uncertain===true};}
export function technicalTopic(kind){return ({parameters:'parameters',locate:'range',compatibility:'compatibility',discovery:'capability'})[kind]||'compatibility';}
