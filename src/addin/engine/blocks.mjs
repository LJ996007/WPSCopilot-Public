import {fail,items,bool,choice,parseXml,W,paragraphItems,int,json,currentBody,yieldUI,normalizedWordXml} from './util.mjs';
import {findAll,replaceRange} from './text.mjs';
import {assertRichBoundaries,richSnapshot,verifyRich,preservationSnapshot,bodyPackage,documentBlocks,trimExtraParagraph,richSnapshotAsync,verifyRichAsync,preservationSnapshotAsync,documentBlocksAsync,planRowMarkFormats,restoreRowMarkFormats,checkRowMarkFormats} from './rich.mjs';
import {scanHeadings,resolveChapter,checkChapter} from './chapters.mjs';
export async function locateReorderTargets(s,a,r,signal){
 const kind=choice(a.block_kind??'heading',{heading:'heading',paragraph:'paragraph'}),include=bool(a.include_heading??true);
 if(kind==='heading'){
  const spec=side=>{const structured=a[side+'_chapter'],legacy=a[side+'_heading'];
   if(structured!==undefined&&legacy!==undefined)fail(side+'_chapter与'+side+'_heading只能选一种','invalid_arguments');
   const value=structured??{title:legacy};checkChapter(value);
   if(value.include_heading!==undefined&&value.include_heading!==include)fail('两个章节的include_heading必须与顶层include_heading一致','invalid_arguments');
   return {...value,include_heading:include};};
  const sourceSpec=spec('source'),targetSpec=spec('target'),candidates=[sourceSpec,targetSpec].some(x=>x.id&&s.outlineIds?.get(x.id)?.candidate);
  const scan=await scanHeadings(s,signal,{candidates});
  const locate=async value=>{const found=await resolveChapter(s,r,value,signal,{write:true,scan});return {...found,start:Number(found.range.Start),end:Number(found.range.End)};};
  return {kind,include,source:await locate(sourceSpec),target:await locate(targetSpec)};
 }
 if(a.source_chapter!==undefined||a.target_chapter!==undefined)fail('block_kind=paragraph时只接受source_heading和target_heading完整段落原文','invalid_arguments');
 const ps=paragraphItems(s.doc.Paragraphs),locate=name=>{if(typeof name!=='string'||!name)fail('段落移动需要两个完整段落原文','invalid_arguments');
  const found=ps.filter(p=>(Number(p.Range.Revisions?.Count)?currentBody(String(p.Range.WordOpenXML)):String(p.Range.Text)).replace(/\r$/,'')===name);
  if(found.length!==1)fail('移动目标不存在或重名：'+name,'target_not_found');const range=found[0].Range;return {range,start:Number(range.Start),end:Number(range.End)};};
 return {kind,include,source:locate(a.source_heading),target:locate(a.target_heading)};
}
export const blockHandlers={
 async reorder_document_blocks(s,a,r,signal){
  const op=choice(a.operation,{swap:'swap',before:'before',after:'after'}),numbering=choice(a.numbering??'preserve',{preserve:'preserve',auto:'auto'});
  const {kind,include,source,target}=await locateReorderTargets(s,a,r,signal);
  if(source.start===target.start)fail('两个目标相同');if(kind==='heading'&&source.heading.level!==target.heading.level)fail('只支持同级标题');
  if(!s.contains(source.range,r)||!s.contains(target.range,r))fail('移动块未完整包含在授权范围中');
  const left=source.start<target.start?source:target,right=source.start<target.start?target:source;
  if(left.end>right.start)fail('不能移动父子或重叠块');const span=s.doc.Range(left.start,right.end);if(Number(span.Sections.Count)!==1)fail('暂不支持跨节块移动');
  // A chapter may end with a whole table. Its terminal native cell marker is not a missing paragraph boundary;
  // documentBlocksAsync below still proves both ends are complete top-level blocks before any write.
  if(!/[\r\x07]$/.test(String(source.range.Text))||!/[\r\x07]$/.test(String(target.range.Text)))fail('块边界不是完整段落或表格');
  const middle=s.doc.Range(left.end,right.start),L=left.range,M=middle,R=right.range;
  let pieces;if(op==='swap')pieces=[R,M,L];else if(source===left)pieces=op==='before'?[M,L,R]:[M,R,L];else pieces=op==='before'?[R,L,M]:[L,R,M];
  if(!include&&kind==='heading'&&op!=='swap')fail('标题原位模式只支持正文对调');
  if(numbering==='auto'&&pieces.some(p=>paragraphItems(p.Paragraphs).some(q=>/^\s*(?:第.+[章节]|[\d一二三四五六七八九十]+[、.．])/.test(String(q.Range.Text)))))fail('JS版不调整手打标题编号，请使用numbering=preserve；自动编号保留原生列表规则','capability_gap');
  const expected=pieces.map(p=>String(p.Text)).join(''),after=String(s.doc.Range(span.End,s.doc.Content.End).Text);
  assertRichBoundaries(s,pieces.filter(p=>p.Start!==p.End));
  const rowMarks=await planRowMarkFormats(s,pieces,left.start,signal);
  const snapshots=[];for(const p of pieces.filter(p=>p.Start!==p.End))snapshots.push({length:Number(p.End)-Number(p.Start),snapshot:await richSnapshotAsync(s,p,{signal})});
  const coordinateLength=snapshots.reduce((n,x)=>n+x.length,0),prefixSnapshot=await preservationSnapshotAsync(s,s.doc.Range(0,left.start),signal),suffixSnapshot=await preservationSnapshotAsync(s,s.doc.Range(right.end,s.doc.Content.End),signal);
  const packageXml=String(s.doc.Content.WordOpenXML),blocks=await documentBlocksAsync(s,packageXml,signal),nodes=[];
  for(const piece of pieces){if(piece.Start===piece.End)continue;const selected=blocks.filter(b=>b.range.Start>=piece.Start&&b.range.End<=piece.End);if(!selected.length||Number(selected[0].range.Start)!==Number(piece.Start)||Number(selected.at(-1).range.End)!==Number(piece.End))fail('移动范围必须对应完整顶层正文块');nodes.push(...selected.map(x=>x.node));}
  const payload=bodyPackage(packageXml,nodes);
  // All native ranges are live. None of the cooperative reads or confirmation awaits may silently accept an edit.
  if(signal?.aborted)throw new DOMException('已取消','AbortError');checkRowMarkFormats(s,rowMarks,{source:true});s.check(true,{strict:true});
  await s.tracking(false,async()=>{s.touch();span.InsertXML(payload);
    trimExtraParagraph(s,left.start+coordinateLength,after);
    const actual=s.doc.Range(left.start,left.start+coordinateLength);s.verify(actual.Text,expected,'块顺序');if(String(actual.Text)!==expected)fail('移动后文字不符，停止保真写入','acceptance_failed');
    restoreRowMarkFormats(s,rowMarks);
    const written=normalizedWordXml(String(s.doc.Content.WordOpenXML));let at=left.start;
    for(const item of snapshots){await verifyRichAsync(s,s.doc.Range(at,at+item.length),item.snapshot,'移动块',signal);at+=item.length;}
    await verifyRichAsync(s,s.doc.Range(0,left.start),prefixSnapshot,'块前',signal);await verifyRichAsync(s,s.doc.Range(left.start+coordinateLength,s.doc.Content.End),suffixSnapshot,'块后',signal);
    // The XML fence detects edits during asynchronous readback; moved content still requires native format/object proof above.
    s.checkIdentity();const checked=String(s.doc.Content.WordOpenXML);if(normalizedWordXml(checked)!==written)fail('块移动回读期间文档发生变化，停止后续写入','content_changed');checkRowMarkFormats(s,rowMarks);s.proofAfterWrite(checked);
   });s.tableMaps.clear();s.mappingInvalid=true;s.originalFormatsInvalid=true;
  return {operation:op,include_heading:include,numbering,source:source.heading?.full||a.source_heading,target:target.heading?.full||a.target_heading,range:[left.start,left.start+coordinateLength]};
 },
 // Live failure (2026-11-03): "复制3份通知" had no formatted copy tool, so the model typed the copies with insert_text at the
 // document end: they took the signature's right alignment and the table became tab text. Copies are the source's own
 // top-level OOXML blocks, written with the reorder route (span replaced by source + copies, tracking off) and each copy
 // proven against the source's rich snapshot. Bookmarks are left out of copies (names are unique); comments refuse.
 async duplicate_blocks(s,a,r,signal){
  const copies=int(a.copies,1,20),pageBreak=a.page_break_before===undefined?false:bool(a.page_break_before),plan=json(a.replacements_json,[]);
  if(!Array.isArray(plan)||plan.length>copies)fail('replacements_json必须是数组，每份副本一项（不超过copies份），每项是[{find,replace}]数组');
  const swaps=Array.from({length:copies},(_,i)=>{const list=plan[i]??[];if(!Array.isArray(list))fail('replacements_json第'+(i+1)+'项必须是[{find,replace}]数组');return list.map(x=>{if(!x||typeof x.find!=='string'||!x.find||typeof x.replace!=='string')fail('每个替换须为{find:非空文字,replace:文字}');if(/[\r\n\v\f\x07]/.test(x.find+x.replace))fail('替换文字不能含换行、分页或单元格标记');return {find:x.find,replace:x.replace};});});
  if(Number(r.End)<=Number(r.Start))fail('请选中要复制的完整内容（段落或整张表格）');
  const packageXml=String(s.doc.Content.WordOpenXML),blocks=documentBlocks(s,packageXml);
  const chosen=blocks.filter(b=>Number(b.range.End)>Number(r.Start)&&Number(b.range.Start)<Number(r.End));if(!chosen.length)fail('授权范围内没有可复制的正文块');
  // A paragraph's own mark may sit just outside a selection; a table must be selected whole.
  for(const b of chosen){const whole=Number(b.range.Start)>=Number(r.Start)&&Number(b.range.End)-1<=Number(r.End);if(whole)continue;if(b.node.localName==='tbl')fail('表格只能整张复制，请完整选中表格','preflight_failed');if(!s.style?.expandParagraphs)fail('复制需要完整段落选区');if(!s.receipt.paragraphsExpanded){s.receipt.paragraphsExpanded=true;s.receipt.warnings.push('选区未盖住整段，已按所在整段复制');}}
  const start=Number(chosen[0].range.Start),end=Number(chosen.at(-1).range.End),length=end-start,span=s.doc.Range(start,end);
  if(length>20000)fail('复制内容超过20000个原生位置，请分段复制');
  if(pageBreak&&chosen[0].node.localName!=='p')fail('首块是表格时不能在副本前插入分页符，请在表格前留一个段落或不分页');
  if(items(s.doc.Comments).some(c=>Number(c.Scope.End)>start&&Number(c.Scope.Start)<end))fail('复制范围含批注，副本不能带批注；请先说明或改用不含批注的范围','preflight_failed');
  assertRichBoundaries(s,[span],{revisions:true});
  // Replacement targets are found in the source once; each copy carries them at the same relative native offsets.
  const targets=swaps.map(list=>{const hits=[];for(const x of list){const found=findAll(s,span,x.find);
    if(!found.length)fail('副本替换文字在复制范围中找不到：'+x.find+(Number(span.Revisions.Count)&&currentBody(String(span.WordOpenXML)).includes(x.find)?'（中间夹着删除修订）':''),'target_not_found');
    for(const h of found){s.simple(h,{allowTables:Number(h.Tables.Count)>0,allowInsertions:true});if(String(h.Text).includes('\x07'))fail('副本替换不能跨表格单元格');hits.push({at:Number(h.Start)-start,end:Number(h.End)-start,cell:Number(h.Tables.Count)>0,replace:x.replace});}}
   hits.sort((p,q)=>p.at-q.at);for(let i=1;i<hits.length;i++)if(hits[i].at<hits[i-1].end)fail('同一份副本的替换文字互相重叠');return hits;});
  const source=richSnapshot(s,span),copySnapshot={...source,objects:{...source.objects,bookmarks:[]}};
  const prefixSnapshot=preservationSnapshot(s,s.doc.Range(0,start)),suffixSnapshot=preservationSnapshot(s,s.doc.Range(end,s.doc.Content.End));
  const sourceText=String(span.Text),after=String(s.doc.Range(end,s.doc.Content.End).Text),step=length+(pageBreak?1:0);
  const nodes=chosen.map(b=>b.node),copy=()=>nodes.map(n=>{const c=n.cloneNode(true);for(const tag of ['bookmarkStart','bookmarkEnd'])for(const m of Array.from(c.getElementsByTagNameNS(W,tag)))m.parentNode.removeChild(m);return c;});
  const payloadNodes=[...nodes];for(let k=0;k<copies;k++){const c=copy();if(pageBreak){const p=c[0],d=p.ownerDocument,run=d.createElementNS(W,'w:r'),br=d.createElementNS(W,'w:br');br.setAttributeNS(W,'w:type','page');run.appendChild(br);const pPr=Array.from(p.childNodes).find(n=>n.namespaceURI===W&&n.localName==='pPr');p.insertBefore(run,pPr?pPr.nextSibling:p.firstChild);}payloadNodes.push(...c);}
  const payload=bodyPackage(packageXml,payloadNodes),total=length+copies*step,copyStart=k=>start+length+k*step+(pageBreak?1:0);
  await s.tracking(false,async()=>{s.touch();span.InsertXML(payload);trimExtraParagraph(s,start+total,after);
   s.verify(String(s.doc.Range(start,start+total).Text),sourceText+((pageBreak?'\f':'')+sourceText).repeat(copies),'复制后文字');
   verifyRich(s,s.doc.Range(start,end),source,'复制源');for(let k=0;k<copies;k++)verifyRich(s,s.doc.Range(copyStart(k),copyStart(k)+length),copySnapshot,'第'+(k+1)+'份副本');
   verifyRich(s,s.doc.Range(0,start),prefixSnapshot,'复制前文');verifyRich(s,s.doc.Range(start+total,s.doc.Content.End),suffixSnapshot,'复制后文');});
  s.tableMaps.clear();s.mappingInvalid=true;s.originalFormatsInvalid=true;
  if(!s.receipt.ok)fail('复制后验收失败，停止后续修改','acceptance_failed');
  // Per-copy replacements are tracked text differences, last copy and last hit first so earlier offsets stay valid.
  let replaced=0;for(let k=copies-1;k>=0;k--)for(const h of [...targets[k]].reverse()){await yieldUI(signal);const base=copyStart(k);await replaceRange(s,s.doc.Range(base+h.at,base+h.end),h.replace,signal,{cell:h.cell});replaced++;}
  return {copies,page_break_before:pageBreak,replaced,source:[start,end],copy_ranges:Array.from({length:copies},(_,k)=>[copyStart(k),copyStart(k)+length])};
 }
};
