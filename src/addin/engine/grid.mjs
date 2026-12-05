import {W,fail,items,int,parseXml,currentBody,yieldUI} from './util.mjs';
export const children=(node,name)=>Array.from(node?.childNodes||[]).filter(n=>n.nodeType===1&&n.namespaceURI===W&&(!name||n.localName===name));
export const child=(node,name)=>children(node,name)[0];
export const attr=(node,name,fallback='')=>node?.getAttributeNS(W,name)||fallback;
export function visibleText(node){
 if(node.namespaceURI===W){if(['del','moveFrom'].includes(node.localName))return '';if(node.localName==='t')return node.textContent;if(node.localName==='tab')return '\t';if(node.localName==='br'){const type=node.getAttributeNS(W,'type');return type==='page'?'\f':type==='column'?'\x0e':'\v';}if(node.localName==='cr')return '\v';}
 return Array.from(node?.childNodes||[]).map(visibleText).join('')+(node.namespaceURI===W&&node.localName==='p'?'\r':'');
}
// Pure topology builder: a covered coordinate always refers to its anchor. It
// never silently maps a missing/partial logical cell to an adjacent native cell.
export function logicalGrid(rowSpecs,columnCount){
 const rows=rowSpecs.length,cols=int(columnCount,1,63),matrix=Array.from({length:rows},()=>Array(cols).fill(null)),anchors=[];
 for(let ri=0;ri<rows;ri++){
  let col=int(rowSpecs[ri].before||0,0,cols);
  for(const spec of rowSpecs[ri].cells){const span=int(spec.span||1,1,cols);if(col+span>cols)fail('表格逻辑列跨度越界');
   if(spec.merge==='continue'){
    const above=ri?matrix[ri-1][col]:null;if(!above||above.column!==col+1||above.columnSpan!==span||Array.from({length:span},(_,i)=>matrix[ri-1][col+i]).some(x=>x!==above))fail('纵向合并拓扑不完整');
    above.rowSpan=ri-above.row+2;above.continuations.push(spec);for(let i=0;i<span;i++)matrix[ri][col+i]=above;
   }else{const anchor={...spec,row:ri+1,column:col+1,rowSpan:1,columnSpan:span,continuations:[]};anchors.push(anchor);for(let i=0;i<span;i++)matrix[ri][col+i]=anchor;}
   col+=span;
  }
  if(col+(rowSpecs[ri].after||0)!==cols)fail('表格行与逻辑网格宽度不一致');
 }
 return {rows,cols,matrix,anchors,regular:anchors.length===rows*cols&&anchors.every(a=>a.rowSpan===1&&a.columnSpan===1&&!a.nested)};
}
export function xmlGrid(tbl){
 const grid=child(tbl,'tblGrid'),columns=children(grid||{},'gridCol'),trs=children(tbl,'tr');
 if(!columns.length||!trs.length)fail('表格缺少可证明的逻辑网格');
 const specs=trs.map(tr=>{const props=child(tr,'trPr');return {node:tr,before:Number(attr(child(props||{},'gridBefore'),'val',0)),after:Number(attr(child(props||{},'gridAfter'),'val',0)),cells:children(tr,'tc').map(tc=>{const p=child(tc,'tcPr'),v=child(p||{},'vMerge');return {node:tc,rowNode:tr,span:Number(attr(child(p||{},'gridSpan'),'val',1)),merge:v?(attr(v,'val')==='restart'?'restart':'continue'):null,nested:tc.getElementsByTagNameNS(W,'tbl').length>0};})};});
 const g=logicalGrid(specs,columns.length);return {...g,tbl,rowSpecs:specs,columnNodes:columns};
}
export const cellId=c=>`R${c.row}C${c.column}`;
export function cellContent(c){
 const text=visibleText(c.node).replace(/\r$/,''),emptyText=!text.trim();
 const rich=['drawing','pict','object','fldChar','instrText','tbl','commentRangeStart','commentReference','bookmarkStart','del','moveFrom'].some(tag=>c.node.getElementsByTagNameNS(W,tag).length>0);
 return {text,content_state:!emptyText?'text':c.nested?'nested_table':rich?'non_text_or_protected':'empty_text'};
}
// The compact coordinate map repeats anchor IDs, never invents empty cells for covered slots.
// This is evidence metadata only; writes still resolve and validate native cells independently.
export function describeGrid(g){
 const contents=new Map(g.anchors.map(c=>[c,cellContent(c)])),cells=g.anchors.map(c=>({cell_id:cellId(c),row:c.row,column:c.column,row_span:c.rowSpan,column_span:c.columnSpan,end_row:c.row+c.rowSpan-1,end_column:c.column+c.columnSpan-1,nested:c.hasNested??c.nested,...contents.get(c)}));
 return {rows:g.rows,columns:g.cols,regular:g.regular,values:g.matrix.map(row=>row.map(c=>c?contents.get(c).text:null)),cells,
  ...(g.regular?{}:{coordinate_map:g.matrix.map(row=>row.map(c=>c?cellId(c):null))}),
  merged_cells:cells.filter(c=>c.row_span>1||c.column_span>1).map(({cell_id,row,column,end_row,end_column})=>({cell_id,start_row:row,start_column:column,end_row,end_column})),
  empty_cell_ids:cells.filter(c=>c.content_state==='empty_text').map(c=>c.cell_id),
  note:'cells只列独立主格；coordinate_map中相同ID属于同一合并格，后续位置不是空白格。null表示该逻辑位置不存在单元格。values是展开视图，相同主格文字会重复，不可据此重复计数或填充。empty_cell_ids只含无文字且未见对象/保护标记的主格（不是写入许可）；合并空主格只处理一次。写入按工具契约指定主格完整跨度；set_table_cell_text使用row/column及end_row/end_column，不能只写续格坐标。文字引用编辑用read_table_text。'};
}
// Full document text loses cell boundaries. Supply merge-only hints from the SAME already-read
// OOXML; no extra native exports and no guessed native offsets. Exact writes still need nativeGrid.
export function tableMergeHints(xml,{limit=160,maxChars=16000}={}){
 const d=parseXml(xml),body=d.getElementsByTagNameNS(W,'body')[0];if(!body)fail('缺少正文');
 const tables=[],counts=new Map(),hints=[];let mergedCount=0,omitted=0,chars=0;
 function visit(node,parent){if(node.namespaceURI===W&&['del','moveFrom','tblPrChange','trPrChange','tcPrChange'].includes(node.localName))return;
  let owner=parent;if(node.namespaceURI===W&&node.localName==='tbl'){const key=parent?.path||'',n=(counts.get(key)||0)+1;counts.set(key,n);owner={node,path:key?key+'.'+n:String(n)};tables.push(owner);}
  for(const c of Array.from(node.childNodes||[]))visit(c,owner);
 }visit(body,null);
 for(const t of tables){let g;try{g=xmlGrid(t.node);}catch{if(chars+100<=maxChars){hints.push({table_index:t.path,unavailable:'此表结构不能从全文XML证明，不能判为空格；需读取原生表格模型。'});chars+=100;}continue;}
  for(const c of g.anchors.filter(c=>c.rowSpan>1||c.columnSpan>1)){mergedCount++;const content=cellContent(c),hint={table_index:t.path,cell_id:cellId(c),start_row:c.row,end_row:c.row+c.rowSpan-1,start_column:c.column,end_column:c.column+c.columnSpan-1,text:content.text.slice(0,80),text_truncated:content.text.length>80,content_state:content.content_state},size=JSON.stringify(hint).length;
   if(hints.length>=limit||chars+size>maxChars){omitted++;continue;}hints.push(hint);chars+=size;}
 }
 return {tables:tables.length,merged_cells:mergedCount,hints,truncated:omitted>0,omitted,note:'来自当前全文OOXML的合并提示，不是原生写入坐标。每项覆盖范围只对应一个主格，续行/续列的空段不能判为空格。提示摘录不替代完整原文；需要判断缺项、统计或填表时读取相关表的read_table_model，不用逐张扫描无关表。'};
}
// The same mapper/validation runs synchronously for existing writes and cooperatively for long reads.
function* nativeGridSteps(s,t){
 const d=parseXml(String(t.Range.WordOpenXML)),body=d.getElementsByTagNameNS(W,'body')[0],tables=Array.from(body.getElementsByTagNameNS(W,'tbl'));
 yield;
 const collection=t.Range.Cells,cells=[];
 for(let i=1,n=int(collection.Count,0,100000);i<=n;i++){const cell=collection.Item(i),range=cell.Range;cells.push({cell,range,start:Number(range.Start)});yield;}
 cells.sort((a,b)=>a.start-b.start);
 const plain=x=>String(x).replace(/[\r\x07\x01\x02\uFFFC]/g,'');
 for(const item of cells){item.row=Number(item.cell.RowIndex);
  // With no revisions, native Text is current text. Fields can still make it differ from the exported
  // grid, so the exact grid comparison below remains mandatory. Unknown/revised hosts keep the XML path.
  let revisions;try{revisions=Number(item.range.Revisions?.Count);}catch{}
  item.fast=revisions===0;item.text=plain(item.fast?String(item.range.Text):currentBody(String(item.range.WordOpenXML)));yield;
 }
 const grids=[];for(const tbl of tables){yield;let g;try{g=xmlGrid(tbl);}catch{continue;}if(g.anchors.length!==cells.length)continue;grids.push(g);}
  // Exported ranges of nested tables can contain wrappers. Match all direct
  // cell contents and row identities before accepting a candidate.
 const matching=()=>grids.filter(g=>g.anchors.every((x,i)=>cells[i].row===x.row&&cells[i].text===plain(visibleText(x.node))));let matches=matching();
 // Rich native ranges may expose extra field/control text. Retain their original XML proof instead
 // of accepting a raw-text mismatch or refusing a supported table.
 if(matches.length!==1&&cells.some(x=>x.fast)){for(const item of cells)if(item.fast){item.text=plain(currentBody(String(item.range.WordOpenXML)));yield;}matches=matching();}
 if(matches.length!==1)fail('无法唯一核对OOXML网格与WPS单元格，未执行');
 const g=matches[0],range=t.Range;for(let i=0;i<g.anchors.length;i++){yield;const a=g.anchors[i];a.cell=cells[i].cell;a.hasNested=a.nested;if(!s.contains(cells[i].range,range))fail('单元格超出目标表');}
 return {...g,document:d};
}
function leafTable(range){try{const xml=String(range.WordOpenXML);if(!xml.trimStart().startsWith('<'))return false;const body=parseXml(xml).getElementsByTagNameNS(W,'body')[0];return body?.getElementsByTagNameNS(W,'tbl').length===1;}catch{return false;}}
function* tableTreeSteps(doc){
 const seen=new Map();
 function* collect(collection){const out=[];for(let i=1,n=int(collection.Count,0,100000);i<=n;i++){out.push(collection.Item(i));yield;}return out;}
 function* visit(t){const range=t.Range,start=Number(range.Start),end=Number(range.End),key=start+':'+end;if(seen.has(key))return;seen.set(key,{table:t,start,end});yield;
  // A current XML leaf needs no native per-cell nesting search. If an export has wrappers/unknown
  // structure, keep BOTH native discovery paths, including Cell.Tables. No old snapshot is used here.
  if(leafTable(range))return;
  const nested=[];try{nested.push(...yield* collect(t.Tables));}catch{}
  const cells=yield* collect(t.Range.Cells);for(const c of cells){yield;try{nested.push(...yield* collect(c.Range.Tables));}catch{}}
  for(const x of nested){yield;const r=x.Range,a=Number(r.Start),b=Number(r.End);if(a+':'+b!==key&&a>=start&&b<=end)yield* visit(x);}
 }
 const roots=yield* collect(doc.Tables);for(const t of roots)yield* visit(t);
 const all=[...seen.values()].sort((a,b)=>a.start-b.start||b.end-a.end),records=[];
 for(const item of all){yield;const parent=records.filter(x=>x.start<=item.start&&x.end>=item.end).sort((a,b)=>(a.end-a.start)-(b.end-b.start))[0];
  const siblings=records.filter(x=>x.parent===parent);records.push({...item,parent,path:parent?parent.path+'.'+(siblings.length+1):String(siblings.length+1)});
 }
 return records;
}
function drain(steps){for(;;){const next=steps.next();if(next.done)return next.value;}}
async function drainAsync(steps,signal){try{for(;;){await yieldUI(signal);if(signal?.aborted)throw new DOMException('已取消','AbortError');const next=steps.next();if(next.done)return next.value;}}finally{steps.return();}}
export const nativeGrid=(s,t)=>drain(nativeGridSteps(s,t));
export const tableTree=doc=>drain(tableTreeSteps(doc));
export const nativeGridAsync=(s,t,signal)=>drainAsync(nativeGridSteps(s,t),signal);
export const tableTreeAsync=(doc,signal)=>drainAsync(tableTreeSteps(doc),signal);
// Only a live run owns this cache. touch() invalidates it before every write; run's finally discards it.
// There is no TTL, cross-call reuse, changed-document shortcut, or cached mutation result.
export function tableTreeFor(s){const cache=s.nativeReads;if(!cache)return tableTree(s.doc);if(!cache.tree){cache.tree=tableTree(s.doc);Promise.resolve().then(()=>{cache.tree=null;});}return cache.tree;}
