import {AgentToolEngine} from '../manual/agent.mjs';
import {validate} from '../engine/index.mjs';
import {validateSelector} from '../engine/targets.mjs';
import {richSnapshot} from '../engine/rich.mjs';
import {canonical,fail,yieldUI} from '../engine/util.mjs';
import {verifiedReceipt} from './policy.mjs';

export const trialCapabilities=Object.freeze(['set_font','set_headings_format','set_paragraph_format','set_line_spacing','set_outline_level','replace_text','insert_text','insert_prefix_to_paragraphs','insert_suffix_to_paragraphs','add_comment','highlight_terms','set_table_cell_text','set_table_cell_format','set_table_column_width','set_table_layout']);
export function validateTrial(operations,engine){
 if(!Array.isArray(operations)||!operations.length||operations.length>4)fail('副本试验需要1至4个结构化操作');
 for(const op of operations){
  const available=engine.list().find(c=>c.id===op?.primitive_id);
  if(!available||!trialCapabilities.includes(op.primitive_id)||available.status!=='native_smoke_passed')fail('该能力不支持副本试验或尚未通过原生验收：'+op?.primitive_id,'trial_unsupported');
  const c=validate(op.primitive_id,op.args,op.scope,engine.session);validateSelector(op.selector,c.SelectorKinds);
 }
}
let active=false;
export async function trialSolution(operations,engine,signal){
 const s=engine.session;let copy,originalSelection,beforeIdentity,originalVersion;const results=[];
 if(active)return {ok:false,changed:false,error:'已有副本试验正在运行',errorCode:'trial_busy'};
 active=true;
 try{
  if(signal?.aborted)throw new DOMException('已取消','AbortError');
  s.check();if(!s.allowWrite)fail('对话模式不创建修改试验','write_denied');
  validateTrial(operations,engine);
  if(Number(s.doc.Content.End)>4000)fail('该文档超过副本试验的4000原生字符限制，继续使用已验证工具预检','trial_limit');
  // This creates an isolated WPS JS document; no shell, COM or generated code is involved.
  originalSelection=s.app.Selection.Range.Duplicate;beforeIdentity=s.identity;originalVersion=s.version;
  const xml=String(s.doc.Content.WordOpenXML),expected=richSnapshot(s,s.doc.Content),length=Number(s.doc.Content.End);
  copy=s.app.Documents.Add(undefined,false,0,false);copy.Variables.Add('WPSCopilotTrial','isolated');copy.TrackRevisions=false;copy.Content.InsertXML(xml);copy.Activate();
  // WPS InsertXML can retain the blank document's final paragraph. Remove only
  // an exactly proven extra terminal paragraph, then recheck all rich content.
  if(Number(copy.Content.End)===length+1&&String(copy.Content.Text)===expected.text+'\r')copy.Range(length-1,length).Delete();
  if(Number(copy.Content.End)!==length)fail('副本原生坐标与原文档不一致，不能用于验证','trial_clone_mismatch');
  copy.Range(s.start,s.end).Select();const clone=new AgentToolEngine(s.app,{scope:s.scope,allowWrite:true});
  if(canonical(richSnapshot(clone.session,copy.Content))!==canonical(expected))fail('副本文字、格式或富对象与原文档不一致，不能用于验证','trial_clone_mismatch');
  for(const op of operations){await yieldUI(signal);const receipt=await clone.execute(op.primitive_id,op.args,op.scope,signal,op.selector,op.chapter);results.push(receipt);if(!verifiedReceipt(receipt))return {ok:false,changed:false,originalChanged:false,error:'候选操作未通过副本验收',errorCode:'trial_failed',results};}
  return {ok:true,changed:false,originalChanged:false,verifiedInCopy:true,results,note:'仅副本通过；原文档尚未执行，执行前必须重新核对身份和版本。'};
 }catch(e){if(signal?.aborted)throw e;return {ok:false,changed:false,originalChanged:false,error:e.message,errorCode:e.code||'trial_failed',results};}
 finally{
  try{
   let restore=false;
   if(copy){try{restore=copy.Range(0,0).IsEqual(s.app.ActiveDocument.Range(0,0));}catch{}if(String(copy.Variables.Item('WPSCopilotTrial').Value)==='isolated')copy.Close(0);}
   if(restore){s.doc.Activate();originalSelection?.Select();}
   if(beforeIdentity){if(!beforeIdentity.IsEqual(s.app.ActiveDocument.Range(0,0)))fail('试验期间用户切换了文档，停止任务','document_changed');if(s.fingerprint()!==originalVersion)fail('试验期间原文档发生变化，停止任务','content_changed');}
  }finally{active=false;}
 }
}
