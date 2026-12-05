import {fail,int,items,currentBody,canonical,yieldUI,nativeBounds,assertCellTextTarget,cellTextBody} from '../engine/util.mjs';
import {nativeGrid,tableTreeFor,visibleText,cellId} from '../engine/grid.mjs';
import {findCurrentText,preflightTextEdit,readEditText,replaceRange} from '../engine/text.mjs';
import {verifyRich,preservationSnapshot} from '../engine/rich.mjs';
export const tableTextContracts=[
 {id:'read_table_text',title:'读取表格内文字和编辑引用',readOnly:true,required:['table_index'],optional:['start_row','end_row','start_column','end_column','offset','limit'],parameters:{table_index:'顶层序号或嵌套路径1.1',start_row:'逻辑起始行，默认1',end_row:'逻辑结束行，默认全表',start_column:'逻辑起始列，默认1',end_column:'逻辑结束列，默认全表',offset:'分页偏移，默认0',limit:'每次1至50格，默认20'},instructions:'只返回冻结授权内的正文；部分格选区返回partial=true片段，不能扩大到整格。支持合并和嵌套路径。cells只列主格，rowSpan/columnSpan及end_row/end_column给出完整覆盖范围，续格不是空白格，也不会单独列出；partial片段为空不代表整格为空。每格返回cell_reference、原文和保护对象计数。有nextOffset须继续读取。'},
 {id:'edit_table_text',title:'精确编辑表格内局部文字',readOnly:false,required:['table_reference','patches'],optional:[],parameters:{table_reference:'刚读取的表格引用，任何修改后需重新读取',patches:'1至100项{cell_reference,operation,find,text,occurrence,expected_text}。operation=replace|delete|insert_before|insert_after|prefix|suffix|set。replace/delete/insert_*必须find。重复原文须显式occurrence=1起整数或all。set必须expected_text；expected_text可为已读取的完整片段原文，replace/delete也可为find命中的原文。prefix/suffix按返回的授权正文片段起止；完整授权时才是整格，不自动按段落。'},instructions:'全部预检后倒序执行。只改命中片段，保留同格未触及文字、格式和对象并验收；可处理旧删除修订间隔、完整包围改动的批注及数字_Toc目录书签。仍拒绝不明确的锚点、域/链接/图片、相交补丁、过期引用、片段外操作和单元格结束标记。修订模式保留差异；失败不重放。'}
];
const overlaps=(a,b)=>Number(a.StoryType)===Number(b.StoryType)&&Number(a.Start)<Number(b.End)&&Number(a.End)>Number(b.Start);
const pointInside=(point,r)=>point>Number(r.Start)&&point<Number(r.End);
const visibleBody=r=>currentBody(String(r.WordOpenXML)).replace(/\r$/,'');
// Resolve from the frozen parts, never from their enclosing range. A reference
// represents one body fragment; don't join disjoint pieces into write authority.
function cellFragment(s,c,parts){
 const full=nativeBounds(c.cell.Range),eligible=parts.filter(p=>p.story===full.story&&(p.start===p.end?p.start>=full.start&&p.start<full.end:p.end>full.start&&p.start<full.end));
 if(!eligible.length)return null;
 const body=c.hasNested?full:nativeBounds(cellTextBody(s,c.cell)),fragments=new Map();
 for(const p of eligible){
  const start=Math.min(body.end,Math.max(body.start,p.start)),end=Math.min(body.end,p.end);
  if(end>=start)fragments.set(`${start}:${end}`,{start,end,partial:p.start>full.start||p.end<full.end});
 }
 if(fragments.size>1)fail('同一单元格含多个不连续授权片段，请分别选择','scope_denied');
 const found=fragments.values().next().value;return found?{...found,cellStart:full.start,cellEnd:full.end,story:full.story}:null;
}
function fragmentText(s,c,fragment){
 const {start,end,partial}=fragment;if(start===end||partial&&c.hasNested)return '';
 if(!partial)return visibleText(c.node).replace(/\r$/,'');
 const r=s.doc.Range(start,end),text=visibleBody(r);
 if(text!==readEditText(r))fail('局部选区可见文字与原生范围不一致，请选择不含复杂域的明确片段');return text;
}
export function readTableText(s,a,scope){const tree=tableTreeFor(s),t=s.table(a,scope,{partial:true,tree}),path=tree.find(x=>x.table.Range.IsEqual(t.Range))?.path,g=nativeGrid(s,t);
 const sr=int(a.start_row??1,1,g.rows),er=int(a.end_row??g.rows,sr,g.rows),sc=int(a.start_column??1,1,g.cols),ec=int(a.end_column??g.cols,sc,g.cols),offset=int(a.offset??0,0,100000),limit=int(a.limit??20,1,50);
 if(g.anchors.some(c=>c.row<=er&&c.row+c.rowSpan>sr&&c.column<=ec&&c.column+c.columnSpan>sc&&(c.row<sr||c.row+c.rowSpan-1>er||c.column<sc||c.column+c.columnSpan-1>ec)))fail('读取区域切断合并格，请使用完整逻辑跨度');
 const parts=s.scopeRanges(scope).map(nativeBounds),authorized=g.anchors.filter(c=>c.row>=sr&&c.row+c.rowSpan-1<=er&&c.column>=sc&&c.column+c.columnSpan-1<=ec).flatMap(c=>{const fragment=cellFragment(s,c,parts);return fragment?[{c,fragment}]:[];});
 const version=s.fingerprint(),ref='table-text:'+s.references.size+':'+version,stored={kind:'table_text',version,path,cells:new Map()},cells=authorized.slice(offset,offset+limit).map(({c,fragment},i)=>{
  const id=ref+':'+i,{start,end,partial}=fragment,range=s.doc.Range(start,end),text=fragmentText(s,c,fragment),truncated=text.length>12000;
  stored.cells.set(id,{row:c.row,column:c.column,...fragment,text,hasNested:c.hasNested,editable:!truncated&&!c.hasNested});
  const objects=Object.fromEntries(['Fields','Comments','Bookmarks','InlineShapes','Revisions'].map(k=>[k,Number(range[k].Count)]));
  return {cell_reference:id,cell_id:cellId(c),row:c.row,column:c.column,rowSpan:c.rowSpan,columnSpan:c.columnSpan,end_row:c.row+c.rowSpan-1,end_column:c.column+c.columnSpan-1,text:text.slice(0,12000),partial,truncated,content_state:partial?'partial_unknown':text.trim()?'text':c.hasNested?'nested_table':Object.values(objects).some(Boolean)?'non_text_or_protected':'empty_text',editable:!truncated&&!c.hasNested,protectedObjects:objects,note:c.hasNested?'本格含嵌套表，请读取相应嵌套路径，不可覆盖外格':truncated?'本格过长，不能用此引用写入':partial?'只授权返回片段，不能由空片段认定整格为空；set/prefix/suffix也仅作用于该片段':c.rowSpan>1||c.columnSpan>1?'这是覆盖上述行列的一整个合并主格，只编辑一次；其他覆盖位置不是空白格':undefined};
 });s.references.set(ref,stored);return {table_reference:ref,table_index:path,rows:g.rows,columns:g.cols,cells,totalAuthorized:authorized.length,nextOffset:offset+cells.length<authorized.length?offset+cells.length:null,nested_tables:tree.filter(x=>{if(!x.path.startsWith(path+'.'))return false;const n=nativeBounds(x.table.Range);return parts.some(p=>p.story===n.story&&p.start<n.end&&(p.start===p.end?p.start>=n.start:p.end>n.start));}).map(x=>({table_index:x.path})),note:'单元格正文不含末尾段落和单元格标记；partial=true仅包含冻结授权片段。cell_reference仅当前文档版本有效。'};
}
export function planTextPatches(s,a,scope){const ref=s.references.get(a.table_reference);if(ref&&ref.kind!=='table_text')fail('这个table_reference来自read_table_model，只能用于表格结构操作；edit_table_text要先调用read_table_text，用它返回的table_reference和cell_reference','preflight_failed');if(!ref||ref.version!==s.fingerprint())fail('表格文本引用已过期，请重新读取','stale_reference');
 if(!Array.isArray(a.patches)||!a.patches.length||a.patches.length>100)fail('patches须为1至100项');const table=s.table({table_index:ref.path},scope,{partial:true});if(/<(?:\w+:)?(?:cellIns|cellDel|cellMerge|tblGridChange|trPrChange|tcPrChange|tblPrChange)\b/.test(String(table.Range.WordOpenXML)))fail('表格包含既有结构或单元格属性修订，未执行');const g=nativeGrid(s,table),parts=s.scopeRanges(scope).map(nativeBounds),plans=[];
 for(const patch of a.patches){if(!patch||typeof patch!=='object'||Array.isArray(patch)||Object.keys(patch).some(k=>!['cell_reference','operation','find','text','occurrence','expected_text'].includes(k)))fail('补丁字段不符');const known=ref.cells.get(patch.cell_reference);if(!known?.editable)fail('单元格引用不可编辑或未读取');const c=g.anchors.find(c=>c.row===known.row&&c.column===known.column),fragment=c&&!c.hasNested?cellFragment(s,c,parts):null;
  if(!fragment||Object.keys(fragment).some(k=>fragment[k]!==known[k]))fail('单元格位置或授权不符，请重新读取','stale_reference');
  if(fragmentText(s,c,fragment)!==known.text)fail('单元格当前文字与引用不符，请重新读取','stale_reference');
  if(/<(?:\w+:)?(?:anchor|sdt|footnoteReference|endnoteReference|oMath|altChunk)\b/.test(String(c.cell.Range.WordOpenXML)))fail('本格含尚未验收保真的浮动对象、内容控件或特殊结构');
  const body=s.doc.Range(known.start,known.end),op=patch.operation;if(!['replace','delete','insert_before','insert_after','prefix','suffix','set'].includes(op))fail('未知文字编辑操作');const text=op==='delete'?'':patch.text;if(typeof text!=='string'||/[\x07\x00\f]/.test(text)||text.length>20000)fail('text须为不含单元格或分页标记的文字');let hits;
  if(op==='set'){if(typeof patch.expected_text!=='string'||known.text!==patch.expected_text)fail('expected_text与已绑定的当前正文片段不符');hits=[body];}
  else if(op==='prefix'||op==='suffix'){const at=op==='prefix'?body.Start:body.End;hits=[s.doc.Range(at,at)];}
  else{if(typeof patch.find!=='string'||!patch.find||/[\x07\r\n\v]/.test(patch.find))fail('find须为单一段内的精确原文');hits=findCurrentText(s,body,patch.find);if(!hits.length)fail('单元格内未命中原文');if(patch.occurrence!=='all'){if(patch.occurrence===undefined&&hits.length!==1)fail('原文重复，请明确occurrence或all');const at=patch.occurrence??1;if(!Number.isInteger(at)||at<1||at>hits.length)fail('occurrence超出命中数');hits=[hits[at-1]];}}
  const goalKey='table-text-goal:'+canonical({path:ref.path,row:c.row,column:c.column,operation:op,find:patch.find??'',text,occurrence:patch.occurrence??1});
  for(let hit of hits){if(patch.expected_text!==undefined&&op!=='set'&&readEditText(hit)!==patch.expected_text&&known.text!==patch.expected_text)fail('命中文字与expected_text不符');if(op==='insert_before'||op==='insert_after'){const at=op==='insert_before'?hit.Start:hit.End;hit=s.doc.Range(at,at);}assertCellTextTarget(s,hit,body,c.cell);protectPatchObjects(s,hit,c.cell.Range);const options={cell:c.cell,scope,passiveBookmarksOnly:true},checked=preflightTextEdit(s,hit,text,options);plans.push({start:Number(hit.Start),end:Number(hit.End),old:checked.old,text,cellStart:known.cellStart,cellEnd:known.cellEnd,cell:c.cell,row:c.row,column:c.column,goalKey});}
 }
 assertDisjoint(plans);if(plans.reduce((n,p)=>n+p.cellEnd-p.cellStart,0)>20000)fail('本批保真核验超过20000原生字符，请拆成更小批次');return plans.sort((a,b)=>b.start-a.start);
}
export function assertDisjoint(plans){const sorted=[...plans].sort((a,b)=>a.start-b.start||a.end-b.end);for(let i=1;i<sorted.length;i++)if(sorted[i].start<sorted[i-1].end||sorted[i].start===sorted[i-1].start)fail('补丁相交或同一插入点重复，请合并后提交');}
function protectPatchObjects(s,hit,cell){const objects=[...items(cell.Fields).map(f=>s.doc.Range(Number(f.Code.Start)-1,Number(f.Result.End)+1)),...items(cell.Hyperlinks).map(x=>x.Range),...items(cell.InlineShapes).map(x=>x.Range)];for(const r of objects){if(Number(r.StoryType)!==Number(hit.StoryType))continue;if(overlaps(hit,r)||(hit.Start===hit.End&&pointInside(hit.Start,r))||(r.Start===r.End&&r.Start>=hit.Start&&r.Start<=hit.End))fail('编辑命中受保护的域、链接或图片锚点，未写入');}if(/[\r\x07]/.test(String(hit.Text)))fail('不覆盖段落和单元格结束标记；分段提交局部补丁');}
export function reserveTextGoals(s,plans){const goals=[...new Set(plans.map(p=>p.goalKey))];for(const goal of goals)if(s.ledger.has(goal))fail('同一表格文字目标本任务已尝试执行，不通过新引用重放','duplicate_mutation');for(const goal of goals)s.ledger.set(goal,'attempted');}
export async function editTableText(s,a,r,signal){const plans=planTextPatches(s,a,r);reserveTextGoals(s,plans);let written=0;
 for(const p of plans){const cell=p.cell,hit=s.doc.Range(p.start,p.end);assertCellTextTarget(s,hit,r,cell);if(readEditText(hit)!==p.old)fail('单元格文字在预检后变化，停止后续修改','content_changed');const cellStart=Number(cell.Range.Start),cellEnd=Number(cell.Range.End),prefix=s.doc.Range(cellStart,p.start),suffix=s.doc.Range(p.end,cellEnd),left=preservationSnapshot(s,prefix),right=preservationSnapshot(s,suffix),oldEnd=Number(s.doc.Content.End);
  await replaceRange(s,hit,p.text,signal,{cell,scope:r,passiveBookmarksOnly:true,expectedOld:p.old});const delta=Number(s.doc.Content.End)-oldEnd;
  verifyRich(s,s.doc.Range(cellStart,p.start),left,'单元格前文保真');verifyRich(s,s.doc.Range(p.end+delta,cellEnd+delta),right,'单元格后文保真');
  if(!s.receipt.ok)fail('局部文字修改保真验收未通过，停止后续补丁','acceptance_failed');written++;
 }
 return {patches:plans.length,applied:written,referenceInvalidated:s.changed,coordinateBasis:'native_frozen',preflight:'all_passed'};
}

function fragment(s,start,end,kind){
 if(start===end)return {kind:kind||'native',text:''};const r=s.doc.Range(start,end);
 if(!kind){let revisions;try{revisions=Number(r.Revisions?.Count);}catch{}kind=revisions===0?'native':'xml';}
 return {kind,text:kind==='native'?String(r.Text):currentBody(String(r.WordOpenXML))};
}
// For plain targets prove the batch and all gaps together. Annotated targets use the shared
// strict readback for each write. Native deltas relocate boundaries in either case.
export async function replaceTextBatch(s,edits,signal,{scope}={}){
 const plan=edits.map(x=>{
  const r=x.r,start=Number(r.Start),end=Number(r.End),text=String(x.value),cell=x.cell??Boolean(Number(r.Tables?.Count)),options={cell,scope,passiveBookmarksOnly:true};
  const checked=preflightTextEdit(s,r,text,options);return {start,end,old:checked.old,text,options:{...options,cell:checked.cell,expectedOld:checked.old},rich:Boolean(checked.rich)};
 }).filter(x=>x.old!==x.text).sort((a,b)=>a.start-b.start||a.end-b.end);
 if(!plan.length)return;
 assertDisjoint(plan);
 const reverse=[...plan].reverse(),target=x=>{
  const r=s.doc.Range(x.start,x.end);
  if(readEditText(r)!==x.old)fail('批量文字目标在预检后变化，停止后续修改','content_changed');
  return r;
 };
 // Multiline payloads and rich edits use exact per-write proof, including comment anchors
 // and old revisions. A plain light click uses batch gap proof even for one target.
 if(plan.length===1&&!s.light||plan.some(x=>x.rich||/[\r\n\v]/.test(x.text))){
  s.check?.(true,{strict:true});
  for(const x of reverse)await replaceRange(s,target(x),x.text,signal,x.options);
  return;
 }
 const end=Number(s.doc.Content.End),gaps=[];let at=0;
 for(const x of plan){if(x.start>at)gaps.push({start:at,end:x.start});at=x.end;}if(at<end)gaps.push({start:at,end});
 // Light tier: untouched intervals compare raw native text (deleted revision text included), never exported XML.
 // Outside formatting is not proven there; that is the approved trade-off for simple manual clicks.
 for(const g of gaps){await yieldUI(signal);Object.assign(g,fragment(s,g.start,g.end,s.light?'native':undefined));}
 // Gap capture can yield. Recheck the frozen document before the first mutation, never after an
 // uncertain write and never by adopting a newly changed source as this plan's baseline.
 s.check?.(true,{strict:true});
 for(const x of reverse){
  const before=Number(s.doc.Content.End);await replaceRange(s,target(x),x.text,signal,{...x.options,proof:false});x.delta=Number(s.doc.Content.End)-before;
 }
 let shift=0;for(const x of plan){await yieldUI(signal);const r=s.doc.Range(x.start+shift,x.end+shift+x.delta),text=currentBody(String(r.WordOpenXML)).replace(/\r$/,'');s.verify(text,x.text,'批量文字目标');shift+=x.delta;}
 for(const g of gaps){await yieldUI(signal);const left=plan.reduce((n,x)=>n+(x.end<=g.start?x.delta:0),0),right=plan.reduce((n,x)=>n+(x.start<g.end?x.delta:0),0);s.verify(fragment(s,g.start+left,g.end+right,g.kind).text,g.text,'批量未修改文字');}
 if(!s.receipt.ok)fail('批量文字写后验收失败，停止后续修改','acceptance_failed');
 s.receipt.batchProof={targets:plan.length,untouchedIntervals:gaps.length,nativeBoundaries:true,...s.light?{untouchedProof:'native_text'}:{}};
}
