import {ToolEngine,handlers,validate} from '../engine/index.mjs';
import {ManualRunner,pagePlan,paragraphIds,preciseSelectionIds} from './actions.mjs';
import {manualContracts,manualById,validateManual,manualFormatIds,normalizeCommentRules} from './contracts.mjs';
import {manualData} from './data.mjs';
import {normalizeRecipe} from './store.mjs';
import {absolutePath} from './files.mjs';
import {fail,currentBody,nativeBounds,assertAuthorizedRange,resolveTextInsertion} from '../engine/util.mjs';
import {findCurrentText,readEditText} from '../engine/text.mjs';
import {nativeGrid} from '../engine/grid.mjs';
import {validateSelector} from '../engine/targets.mjs';
import {tableTextContracts,readTableText,editTableText} from './table-text.mjs';
import {discoverCapabilities} from '../engine/util.mjs';
import {verifiedAgentManual,verifiedAgentExtras} from './verification.mjs';
const extraContracts=[
 {id:'read_manual_resources',title:'读取人工工具常用语、批注、行业和配方',readOnly:true,required:['kind'],optional:['id'],parameters:{kind:'phrases|comments|industries|recipes',id:'可选资源ID；不传则返回目录'}},
 {id:'run_manual_recipe',title:'执行人工工具页个人配方',readOnly:false,required:['recipe_id'],optional:[],parameters:{recipe_id:'read_manual_resources返回的配方ID；复用同一冻结范围，不得自行扩大授权。连续失败3次需在人工页明确重试。'}},
 ...tableTextContracts
];
export class AgentToolEngine extends ToolEngine {
 constructor(app,options={}){super(app,{...options,files:(options.files||[]).map(absolutePath)});this.resources=JSON.parse(JSON.stringify(options.manualResources||{}));this.recordRecipe=options.recordRecipe;this.allowSaveReopen=options.allowSaveReopen===true;const frozen=options.from?.selection??nativeBounds(options.from?.range||app.Selection.Range);this.frozenSelection=this.session.doc.Range(frozen.start,frozen.end);this.runner=new ManualRunner(app,{validationMode:true});}
 list(){const all=[...super.list().filter(c=>c.id!=='call_manual_action'),...manualContracts.map(c=>({...c,status:verifiedAgentManual.includes(c.actionId)?'native_smoke_passed':c.readOnly?'read_only_available':'pending_native_validation'})),...extraContracts.map(c=>({...c,status:verifiedAgentExtras.includes(c.id)?'native_smoke_passed':c.readOnly?'read_only_available':'pending_native_validation'}))];return this.session?.allowWrite===false?all.filter(c=>c.readOnly):all;}
 async auxiliary(name,args={},signal){if(this.terminal)fail('当前文档已保存并重开，本任务已结束，请重新发送','session_closed');if(name==='list_local_primitives'){this.session.check(false,{cheap:true});return discoverCapabilities(this.list(),args);}return super.auxiliary(name,args,signal);}
 async execute(id,args={},scope=this.session.scope,signal,selector){
  if(scope==='authorized')scope=this.session.scope;
  if(typeof scope!=='string'||!/^(selection|cursor|document)(?:_(paragraphs|cells|find_results))?$/.test(scope))fail('未知参数：scope='+String(scope)+'；请使用selection、cursor或document，不得扩大侧栏授权');
  const s=this.session;if(this.terminal)fail('当前任务已结束，请重新发送','session_closed');
  if(id==='call_manual_action'){if(Object.keys(args).some(k=>k!=='action_id'))fail('旧入口只接受action_id；带参数请调用manual:工具');id='manual:'+args.action_id;args={};}
  if(!manualById.has(id)&&!extraContracts.some(c=>c.id===id))return super.execute(id,args,scope,signal,selector);
  if(selector)fail('人工及文本工具请用其target或cell_reference定位，不接受selector');
  const c=manualById.has(id)?validateManual(id,args,scope,s):validateExtra(id,args,s,scope);
  s.check(!c.readOnly,{cheap:c.readOnly});if(!c.readOnly&&!this.validationMode&&!(c.actionId?verifiedAgentManual.includes(c.actionId):verifiedAgentExtras.includes(id)))fail('该Agent能力尚未通过本版WPS原生测试，暂未开放写入：'+id,'pending_native_validation');
  if(c.actionId)return this.manual(c,args,scope,signal);
  if(id==='read_manual_resources')return s.run(id,args,scope,()=>this.readResources(args),signal,true);
  if(id==='run_manual_recipe')return this.recipe(args,signal);
  return s.run(id,args,scope,id==='read_table_text'?readTableText:editTableText,signal,c.readOnly);
 }
 readResources({kind,id}){let rows;if(kind==='phrases')rows=(this.resources.phrases||[]).map((text,i)=>({id:'phrase:'+i,text}));else if(kind==='comments')rows=(this.resources.comments||[]).map((c,i)=>({id:'comment:'+i,text:c.Text,group:c.Group}));else if(kind==='industries')rows=Object.entries(manualData.industries).map(([id,text])=>({id,text,note:'本地迁移参考文本，未联网核实更新'}));else if(kind==='recipes')rows=(this.resources.recipes||[]).map(r=>({id:r.Id,title:this.resources.titles?.[r.Id]||r.Title,description:r.Description,steps:r.Steps,disabled:r.ConsecutiveFailures>=3}));else fail('kind必须phrases/comments/industries/recipes');return {items:id?rows.filter(x=>x.id===id):rows};}
 async manual(c,args,scope,signal){const s=this.session,a={...args},id=c.actionId;s.manualAgent=true;try{const frozen={start:Number(this.frozenSelection.Start),end:Number(this.frozenSelection.End)};s.manualRange=resolveManualTarget(s,args.target===undefined&&s.cellSelection&&preciseSelectionIds.has(id)?{scope:'authorized'}:args.target,scope,frozen,{paragraphExact:paragraphIds.has(id)});s.manualOperationTarget=args.target||{frozen_selection:true};delete a.target;
  if(id==='common_phrase_insert_popup'&&a.phrase_id){const x=this.readResources({kind:'phrases',id:a.phrase_id}).items[0];if(!x)fail('常用语不存在');if(a.text!==undefined&&a.text!==x.text)fail('常用语ID与文字不符');a.text=x.text;delete a.phrase_id;}
  if(id==='quick_comment_popup'&&a.comment_id){const x=this.readResources({kind:'comments',id:a.comment_id}).items[0];if(!x)fail('批注资源不存在');if(a.comment!==undefined&&a.comment!==x.text)fail('批注ID与文字不符');a.comment=x.text;delete a.comment_id;}
  if(id==='industry_standard_popup'){if(!Object.hasOwn(manualData.industries,a.industry))fail('请选择已读取的行业名称');a.text=manualData.industries[a.industry];delete a.industry;}
  if(['insert_today_date','common_phrase_insert_popup','industry_standard_popup','special_symbol_popup'].includes(id)&&(!a.operation||a.operation==='insert'))s.manualRange=resolveTextInsertion(s,s.manualRange,id==='insert_today_date'?'end':'replace',s.range(scope),{singleCell:true}).range;
  if(id==='excel_comments_in_selection'&&a.file_path){if(a.rules)fail('rules和Excel来源只能选一种');a.file_path=absolutePath(a.file_path);s.requireFiles(a.file_path);const result=await handlers.read_excel_range(s,{file_path:a.file_path,sheet:a.sheet,range:a.range||'A1:B1000'});a.rules=result.values.filter(row=>String(row[0]??'').trim()&&String(row[1]??'').trim()).map(row=>({text:String(row[0]),comment:String(row[1])}));delete a.file_path;delete a.sheet;delete a.range;}
  if(['batch_add_comments','excel_comments_in_selection'].includes(id))a.rules=normalizeCommentRules(a.rules);
  if(id==='extract_table_to_excel'){a.file_path=absolutePath(a.file_path);s.requireFiles(a.file_path);}
  if(id==='batch_format_tables_by_displayed_page'){s.manualOperationTarget={...s.manualOperationTarget,displayed_pages:{from:a.from,to:a.to,section_index:a.section_index}};a.plan=pagePlan(this.session.app,a.from,a.to,{session:s,sectionIndex:a.section_index,at:s.manualRange.Start});delete a.from;delete a.to;delete a.section_index;}
  if(id==='range_select_mode'){const r=resolveManualTarget(s,{start:a.start,end:a.end,expected_text:a.expected_text},scope,frozen);return await s.run(c.id,args,scope,()=>{r.Select();return {start:r.Start,end:r.End,selectionOnly:true};},signal,true);}
  if(id==='change_comment_author'||id==='generate_tender_draft')return await this.fileOperation(c,a,scope,signal);
  const format=manualFormatIds.has(id),fontFormat=['set_body_text_format','set_cnen_font_only','format_selected_table','batch_format_tables_by_displayed_page'].includes(id),invalidBefore=s.originalFormatsInvalid,beforeText=format?currentBody(s.lastFingerprintXml??String(s.doc.Content.WordOpenXML)):null;if(fontFormat)await s.captureOriginalFormats(signal);
  const result=await this.runner.execute(id,a,s,signal);if(format&&result.ok&&currentBody(s.lastFingerprintXml??String(s.doc.Content.WordOpenXML))===beforeText)s.originalFormatsInvalid=invalidBefore;return result;}finally{s.manualRange=null;s.manualOperationTarget=null;s.manualAgent=false;}
 }
 async fileOperation(c,a,scope,signal){const s=this.session;let input=a;if(c.actionId==='generate_tender_draft'){input=a.input;if(!input||typeof input!=='object'||Array.isArray(input))fail('input必须是模板项目数据对象');const templates=(input.TemplatePaths?.length?input.TemplatePaths:[input.TemplatePath]).filter(Boolean).map(absolutePath);if(!templates.length)fail('缺少模板路径');s.requireFiles(...templates,absolutePath(input.OutputDirectory));}
  else{if(!Array.isArray(a.paths)||!a.paths.length||a.paths.some(p=>typeof p!=='string'))fail('paths须为明确文件路径列表');s.requireFiles(...a.paths.map(absolutePath));if(a.current&&!this.allowSaveReopen)fail('请先在文件授权中勾选允许保存并重开当前文档','save_reopen_denied');}
  const perform=async()=>{s.touch();let out;try{out=await this.runner.execute(c.actionId,input,s,signal);}finally{if(a.current)this.terminal=true;}s.receipt.fileWrites=out.fileWrites??out.outputs?.length??0;s.verify(out.ok!==false,true,'文件处理结果');return out;};
  if(a.current){const key=JSON.stringify([c.id,a]);if(s.ledger.has(key))fail('本任务已执行此文件处理，禁止重放');s.check(true);s.startReceipt(c.id);s.activeSignal=signal;s.ledger.set(key,'attempted');try{s.receipt.data=await perform();return {...s.receipt,terminal:true,note:'文档已保存并重新打开；本任务结束，后续操作需重新发送。'};}catch(e){s.tainted=s.changed;return {...s.receipt,terminal:true,ok:false,error:e.message,errorCode:e.code||'file_operation_failed',uncertain:s.changed};}finally{this.terminal=true;}}
  return s.run(c.id,a,scope,perform,signal,false);
 }
 async recipe(a,signal){const raw=(this.resources.recipes||[]).find(r=>r.Id===a.recipe_id);if(!raw)fail('配方不存在');const r=normalizeRecipe(raw);if(r.ConsecutiveFailures>=3)fail('配方连续失败已停用，请先在人工工具页明确重试');for(const step of r.Steps){const c=validate(step.primitive_id,step.args,step.scope,this.session);validateSelector(step.selector,c.SelectorKinds);if(c.IsReadOnly)continue;if(!this.validationMode&&!this.list().find(t=>t.id===step.primitive_id&&t.status==='native_smoke_passed'))fail('配方包含尚未验证工具');}
  const results=[];let ok=false;try{for(const step of r.Steps){const out=await super.execute(step.primitive_id,step.args,step.scope,signal,step.selector);results.push(out);if(!out.ok)break;}ok=results.length===r.Steps.length&&results.every(x=>x.ok&&!x.mismatched&&!x.unverifiable);return {ok,changed:results.some(x=>x.changed),targets:results.reduce((n,x)=>n+(x.targets||0),0),verified:results.reduce((n,x)=>n+(x.verified||0),0),mismatched:results.reduce((n,x)=>n+(x.mismatched||0),0),unverifiable:results.reduce((n,x)=>n+(x.unverifiable||0),0),uncertain:results.some(x=>x.uncertain),writeState:results.some(x=>x.uncertain)?'unknown':results.some(x=>x.changed)?'written':'not_started',error:ok?undefined:results.find(x=>!x.ok)?.error||'配方未全部通过验收',errorCode:ok?undefined:results.find(x=>!x.ok)?.errorCode||'acceptance_failed',results};}finally{try{this.recordRecipe?.(r.Id,ok);}catch(e){if(results.length)results.at(-1).warnings.push('配方使用记录保存失败：'+e.message);}}
 }
}
function validateExtra(id,args,s,scope){const c=extraContracts.find(x=>x.id===id);if(!args||typeof args!=='object'||Array.isArray(args))fail('args必须对象');for(const k of c.required)if(args[k]===undefined)fail('缺少参数：'+k);for(const k of Object.keys(args))if(![...c.required,...c.optional].includes(k))fail('未知参数：'+k);s.range(scope);return c;}
export function resolveManualTarget(s,target,scope,frozen,{paragraphExact=false}={}){
 const base=s.range(scope),checked=r=>{assertAuthorizedRange(s,r,base);return r.Duplicate;};
 if(paragraphExact&&target?.text!==undefined){
  // Paragraph-level tools must match one whole paragraph, never a substring: a TOC line contains the
  // chapter title as a substring, and a substring first-hit would format the TOC entry instead of the heading.
  const text=String(target.text);if(!text.trim())fail('文本目标字段不符');
  if(Object.keys(target).some(k=>!['text','occurrence'].includes(k)))fail('文本目标字段不符');
  const ps=s.paragraphs(base,false).filter(p=>readEditText(p.Range).replace(/[\r\x07]+$/,'').trim()===text.trim());
  if(!ps.length)fail('目标原文未找到（须为完整段落原文；目录行、表格单元格里包含同样文字不算）');
  const n=target.occurrence??1;if(!Number.isInteger(n)||n<1||n>ps.length)fail('occurrence超出命中范围');
  if(target.occurrence===undefined&&ps.length!==1)fail('目标原文重复，请指定occurrence');
  const p=ps[n-1].Range;return checked(s.doc.Range(Number(p.Start),Math.max(Number(p.Start),Number(p.End)-1)));
 }
 if(target===undefined)return checked(s.doc.Range(frozen.start,frozen.end));
 if(!target||typeof target!=='object'||Array.isArray(target))fail('target必须对象');const keys=Object.keys(target);let r;if(target.scope!==undefined){if(keys.length!==1||target.scope!=='authorized')fail('target.scope只允许authorized，不能扩大授权');return base.Duplicate;}
 if(target.text!==undefined){if(keys.some(k=>!['text','occurrence'].includes(k))||typeof target.text!=='string'||!target.text)fail('文本目标字段不符');const hits=findCurrentText(s,base,target.text);if(!hits.length)fail('目标原文未找到');if(target.occurrence===undefined&&hits.length!==1)fail('目标原文重复，请指定occurrence');const n=target.occurrence??1;if(!Number.isInteger(n)||n<1||n>hits.length)fail('occurrence超出命中范围');r=hits[n-1];}
 else if(target.table_index!==undefined){if(keys.some(k=>!['table_index','start_row','end_row','start_column','end_column'].includes(k)))fail('表格目标字段不符');const t=s.table(target,base,{partial:true}),g=nativeGrid(s,t);if(['start_row','end_row','start_column','end_column'].every(k=>target[k]===undefined))r=t.Range.Duplicate;else{if(['start_row','end_row','start_column','end_column'].some(k=>target[k]===undefined))fail('表格矩形目标需要完整的起止行列');const sr=target.start_row??1,er=target.end_row??sr,sc=target.start_column??1,ec=target.end_column??sc;if(![sr,er,sc,ec].every(Number.isInteger)||sr<1||er<sr||er>g.rows||sc<1||ec<sc||ec>g.cols)fail('逻辑格区域无效');const cells=g.anchors.filter(c=>c.row<=er&&c.row+c.rowSpan>sr&&c.column<=ec&&c.column+c.columnSpan>sc);if(cells.some(c=>c.row<sr||c.row+c.rowSpan-1>er||c.column<sc||c.column+c.columnSpan-1>ec))fail('目标切断合并单元格');r=s.doc.Range(Math.min(...cells.map(c=>c.cell.Range.Start)),Math.max(...cells.map(c=>c.cell.Range.End)));const extra=g.anchors.filter(c=>c.cell.Range.Start<r.End&&c.cell.Range.End>r.Start&&!cells.includes(c));if(extra.length)fail('非连续矩形请分列调用，不能把中间其他列包含进来');}}
 else{if(keys.some(k=>!['start','end','expected_text'].includes(k))||!Number.isInteger(target.start)||!Number.isInteger(target.end)||target.start<base.Start||target.end>base.End||target.end<target.start||typeof target.expected_text!=='string')fail('坐标目标须含授权内start/end及expected_text');r=s.doc.Range(target.start,target.end);assertAuthorizedRange(s,r,base);if(readEditText(r)!==target.expected_text)fail('目标文字与冻结坐标不符');}
 return checked(r);
}
