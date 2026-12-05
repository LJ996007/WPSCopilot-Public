import {catalog,byId} from './catalog.mjs';
import {Session} from './session.mjs';
import {textHandlers} from './text.mjs';
import {formatHandlers} from './format.mjs';
import {formatReadHandlers} from './format-read.mjs';
import {structuralHandlers} from './table-structure.mjs';
import {tableHandlers,readTable} from './tables.mjs';
import {pageHandlers} from './pages.mjs';
import {revisionHandlers} from './revisions.mjs';
import {commentHandlers} from './comments.mjs';
import {numberingHandlers} from './numbering.mjs';
import {excelHandlers} from './excel.mjs';
import {blockHandlers} from './blocks.mjs';
import {transformHandlers} from './transform.mjs';
import {outlineHandlers,resolveChapter,checkChapter} from './chapters.mjs';
import {searchHandlers} from './doc-search.mjs';
import {manualHandlers,interactiveActions,agentManualActions} from './manual.mjs';
import {fail,items,json,currentBody,currentRangeText} from './util.mjs';
import {verifiedTools,buildId} from './verification.mjs';
import {validateSelector} from './targets.mjs';
import {taskResultSnapshot} from '../recovery/review.mjs';
// A selection longer than one model reply can carry is returned in pages of whole paragraphs, by native coordinates.
// Up to this size read_selection stays one complete read (directory presets read whole documents of ~55,000 chars).
export const SELECTION_PAGE=100000;
function cellSelectionPage(s,args,{pageSize=SELECTION_PAGE,frozen=false}={}){
 const ranges=s.scopeRanges(s.range(),{body:true}),offset=args.offset??Number(ranges[0].Start),limit=args.end??s.end;
 if(!Number.isInteger(offset)||offset<s.start||offset>s.end||!Number.isInteger(limit)||limit<offset||limit>s.end)fail('读取坐标不在冻结的多单元格范围内','read_offset_invalid');
 if(offset!==s.end&&!ranges.some(r=>offset>=Number(r.Start)&&offset<=Number(r.End)))fail('offset落在未选中的单元格；请使用返回的nextOffset','read_offset_invalid');
 const cells=[],info=s.selectionInfo();let remaining=pageSize,nextOffset=null;
 for(let i=0;i<ranges.length;i++){const r=ranges[i],start=Math.max(offset,Number(r.Start)),stop=Math.min(limit,Number(r.End));if(stop<start||Number(r.End)<offset||Number(r.Start)>=limit)continue;
  if(remaining<=0){nextOffset=start;break;}const end=Math.min(stop,start+remaining),raw=currentRangeText(s.doc.Range(start,end)),text=end===Number(r.End)?raw+'\r':raw;
  cells.push({...info[i],start,end,text});remaining-=end-start;
  if(end<stop){nextOffset=end;break;}
 }
 return {text:frozen&&args.offset===undefined&&nextOffset===null?s.frozenText:cells.map(c=>c.text).join(''),start:cells[0]?.start??offset,end:cells.at(-1)?.end??offset,nextOffset,totalEnd:s.end,scope:s.scope,selectedCells:cells,selectionKind:'cells',...s.changed?{changed:true}:{},note:'只包含发送时选中的单元格，按表格原生顺序排列；未选中的中间单元格不在授权内。selectedCells给出逻辑行列和准确原生边界；段号按这些单元格内的段落连续计数。分页仅使用nextOffset；单元格之间用段落标记分隔。'+(s.changed?'本任务已写入，这是当前文字。':'')};
}
function selectionPage(s,offset=s.start){
  if(!Number.isInteger(offset)||offset<s.start||offset>=s.end)fail('offset不在授权范围 ['+s.start+', '+s.end+')；首次省略offset，续读只用返回的nextOffset。','read_offset_invalid');
  let stop=Math.min(offset+SELECTION_PAGE,s.end);
  // End the page at the start of the paragraph the limit falls in, unless that paragraph begins the page.
  if(stop<s.end){try{const at=Number(s.doc.Range(stop,stop).Paragraphs.Item(1).Range.Start);if(at>offset)stop=at;}catch{}}
  return {text:s.currentText(offset,stop),start:offset,end:stop,nextOffset:stop<s.end?stop:null,totalEnd:s.end,scope:s.scope,
    ...offset===s.start?{tables:s.tableTargets(s.range())}:{},...s.changed?{changed:true}:{},
    note:'授权范围超过一次可读的'+SELECTION_PAGE+'字，按整段分页返回当前文字（已排除删除修订）；用read_selection的offset=nextOffset续读到nextOffset为null，未读部分不能当作已读。'+(s.changed?'本任务已写入，这是写入后的当前文字。':'')};
}
import {discoverCapabilities} from './util.mjs';
export {Session,catalog};
export const handlers={...textHandlers,...formatHandlers,...formatReadHandlers,...tableHandlers,...pageHandlers,...revisionHandlers,...commentHandlers,...numberingHandlers,...excelHandlers,...blockHandlers,...manualHandlers,...structuralHandlers,...outlineHandlers,...searchHandlers,...transformHandlers};
// Writing tools that accept a selector kind; without a kind, every kind some tool accepts.
const supportingSelector=kind=>kind===undefined?catalog.flatMap(c=>c.SelectorKinds||[]):catalog.filter(c=>!c.IsReadOnly&&!retired[c.Id]&&c.SelectorKinds?.includes(kind)).map(c=>c.Id);
export const retired={run_csharp:'纯JS项目不执行C#脚本；请使用结构化JS工具。',execute_csharp:'纯JS项目不执行C#脚本；请使用结构化JS工具。'};
export function validate(id,args,scope,session){const c=byId.get(id);if(!c)fail('未知工具');if(retired[id])fail(retired[id],'retired');if(!args||typeof args!=='object'||Array.isArray(args))fail('args必须对象');for(const k of c.RequiredArgs)if(args[k]===undefined)fail('缺少参数：'+k);for(const k of Object.keys(args))if(!c.RequiredArgs.includes(k)&&!c.OptionalArgs.includes(k)){const owners=catalog.filter(x=>x.Id!==id&&!retired[x.Id]&&[...x.RequiredArgs,...x.OptionalArgs].includes(k)).map(x=>x.Id).slice(0,3);fail('未知参数：'+k+(owners.length?'；'+k+'是'+owners.join('、')+'的参数，需要它请改用该工具':''));}if(c.RequiresDocumentScope&&!scope.startsWith('document'))fail('工具需要全文范围');if(!handlers[id])fail('工具尚未迁移','capability_gap');if(scope.startsWith('document')&&session.scope!=='document')fail('未获全文授权');return c;}
export class ToolEngine {
 constructor(app,options={}){this.session=new Session(app,options);this.session.baselineReader=(s,signal)=>taskResultSnapshot(s,{baseline:true,signal});this.validationMode=this.session.validationMode=options.validationMode===true;}
 list(){return catalog.map(c=>({id:c.Id,title:c.DisplayName,required:c.RequiredArgs,optional:c.OptionalArgs,readOnly:c.IsReadOnly,status:retired[c.Id]?'retired':verifiedTools.includes(c.Id)?'native_smoke_passed':'pending_native_validation',...c.ChapterScope?{chapterScope:true}:{},instructions:c.PromptLine,notes:[c.HostNotes,c.Id.includes('table')?'JS能力：table_index可为顶层整数或read_table_model返回的嵌套路径字符串。合并格须使用模型返回的完整start_row/end_row/start_column/end_column跨度；不能把覆盖格作为独立格。带内容插行接受本版返回的capability_version 1或2；合并续格的rows_json值须为空。结构写入保留对象并逐格验收，旧结构修订、跨边界锚点、切断合并跨度会拒绝。':null,c.Id==='reorder_document_blocks'?'JS支持同级完整顶层块，支持批注、书签、域、链接和嵌入图片随块移动并验收；跨节、浮动对象、旧修订或跨块锚点拒绝。':null].filter(Boolean).join('\n')}));}
 // chapter narrows the authorized range to one chapter (chapters.mjs) for the tools whose inventory entry allows it.
 async execute(id,args={},scope=this.session.scope,signal,selector,chapter){
  const c=validate(id,args,scope,this.session);if(chapter!==undefined){if(!c.ChapterScope)fail(id+'不支持按章节限定（chapter）；支持的工具：'+catalog.filter(x=>x.ChapterScope).map(x=>x.Id).join('、'));checkChapter(chapter);}validateSelector(selector,c.SelectorKinds,{supporting:supportingSelector});if(!c.IsReadOnly&&!this.validationMode&&!verifiedTools.includes(id))fail('该JS工具尚未完成当前版本的WPS原生验证，暂未开放写入：'+id,'pending_native_validation');this.session.selector=selector;this.session.chapter=chapter;
  const handler=chapter===undefined?handlers[id]:async(s,a,r,sig)=>{const found=await resolveChapter(s,r,chapter,sig,{write:!c.IsReadOnly});s.targetRange=found.range;s.receipt.chapter={full:found.heading.full,level:found.heading.level,range:[Number(found.range.Start),Number(found.range.End)],...found.heading.inferred?{inferred:true}:{}};return handlers[id](s,a,found.range,sig);};
  return this.session.run(id,args,scope,handler,signal,c.IsReadOnly);
 }
 async auxiliary(name,args={},signal){if(signal?.aborted)throw new DOMException('已取消','AbortError');const s=this.session;s.check(false,{cheap:true});let r=s.range(),chapter;
  if(name==='list_local_primitives')return {...discoverCapabilities(this.list().filter(c=>s.allowWrite!==false||c.readOnly),args),manualActions:s.allowWrite!==false&&!args.primitive_id&&!args.query?agentManualActions:[]};
  if(s.cellSelection&&name==='read_selection')return cellSelectionPage(s,args,{frozen:!s.changed});
  if(s.cellSelection&&name==='read_document'&&args.chapter===undefined){const pageSize=args.max_chars??4000;if(!Number.isInteger(pageSize)||pageSize<1||pageSize>20000)fail('max_chars须为1至20000的整数','read_offset_invalid');return cellSelectionPage(s,args,{pageSize});}
  if(name==='read_selection'&&(args.offset!==undefined||(s.changed?s.end-s.start:s.frozenText.length)>SELECTION_PAGE))return selectionPage(s,args.offset);
  if(name==='read_selection')return {text:s.changed?s.currentText(s.start,s.end):s.frozenText,start:s.start,end:s.end,scope:s.scope,tables:s.tableTargets(r),table_note:'纯文本不保留合并拓扑；空段不能证明单元格为空。判断表内缺项或填表时读取相关read_table_model，以主格及完整跨度为准。',...s.scopeExpansion?{scopeExpansion:s.scopeExpansion}:{},...s.changed?{note:'本任务已写入，这是写入后的当前文字'}:{}};
  if(name==='read_task_result')return await taskResultSnapshot(s,{signal});
  if(name==='read_document'){
   if(args.chapter!==undefined){checkChapter(args.chapter);const found=await resolveChapter(s,r,args.chapter,signal);r=found.range;chapter={full:found.heading.full,level:found.heading.level,range:[Number(r.Start),Number(r.End)],...found.heading.inferred?{inferred:true}:{}};}
   const start=Number(r.Start),totalEnd=Number(r.End),offset=args.offset===undefined?start:args.offset;
   if(!Number.isInteger(offset)||offset<start||offset>totalEnd)fail('读取偏移不在授权范围 ['+start+', '+totalEnd+']；首次省略offset，后续只使用返回的nextOffset，不要使用相对偏移。需要其他单元格的内容时先调用request_scope_expansion(target="table")申请整表授权。','read_offset_invalid');
   // end bounds one read, for example to a paragraph that search_document located. It never reaches past the authorized range.
   const limit=args.end===undefined?totalEnd:args.end;
   if(!Number.isInteger(limit)||limit<offset||limit>totalEnd)fail('读取终点须是不小于offset的WPS原生坐标，且不超过授权范围终点'+totalEnd+'；读取整段时传search_document返回的paragraph[1]。','read_offset_invalid');
   const pageSize=args.max_chars===undefined?4000:args.max_chars;
   if(!Number.isInteger(pageSize)||pageSize<1||pageSize>20000)fail('max_chars须为1至20000的整数；大章节可用20000减少分页次数。','read_offset_invalid');
   const end=Math.min(offset+pageSize,limit);let text='';
   // A collapsed WPS range can export an empty/non-XML value. It contains no text
   // regardless of that export; do not read neighbouring content or widen permission.
   if(offset<end){try{const part=s.doc.Range(offset,end);text=currentBody(String(part.WordOpenXML));const raw=part.Text;if(typeof raw==='string'&&!/[\r\x07]$/.test(raw)&&text.endsWith('\r'))text=text.slice(0,-1);}catch(error){throw Object.assign(new Error('WPS读取范围 ['+offset+', '+end+'] 的OOXML失败：'+error.message),{code:'read_ooxml_failed'});}}
   return {text,start:offset,end,nextOffset:end<limit?end:null,totalEnd,...chapter?{chapter}:{},scope:s.scope,emptyRange:start===totalEnd,note:start===totalEnd?'当前授权范围为空选区，只包含光标位置；尚未读取全文。':'文字已排除删除和移出修订，表示当前内容；offset为WPS原生坐标；不要宣称已读取未返回的部分。纯文本空段可能来自合并续格，不能据此判空，需核对相关表的read_table_model。'};
  }
  if(name==='read_table_model')return readTable(s,args,r,signal);
  fail('未知读取工具');
 }
}
