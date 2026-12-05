import {analyzeConsistency} from './pipeline.mjs';
export {analyzeConsistency} from './pipeline.mjs';
import {currentBody,items,yieldUI,canonical,parseXml,W,phaseBeacon} from '../engine/util.mjs';
import {tableTreeAsync,nativeGridAsync,visibleText} from '../engine/grid.mjs';
import {findAll,textHandlers} from '../engine/text.mjs';
import {verifiedTools} from '../engine/verification.mjs';
import {CONSISTENCY_VERSION,assert,norm,splitBlocks,pack,parseResult,validateExtraction,dedupeFacts,ledgerFact,comparisonBatches,validateCandidates,validateVerification,pairKey,usageSummary,calendarEquivalent,compactExtraction,compactLedger} from './core.mjs';
import {validate} from '../engine/index.mjs';
import {EXTRACT,COMPARE,VERIFY} from './prompts.mjs';

const checkAbort=signal=>{if(signal?.aborted)throw new DOMException('已取消','AbortError');};
const read=r=>currentBody(String(r.WordOpenXML));
const bodyText=s=>read(s.doc.Content);
// WPS inserts native comment-reference positions into its coordinate space.
// Compare unchanged XML anchor positions in the original text stream instead.
export function commentAnchors(xml){
 const doc=parseXml(xml),body=doc.getElementsByTagNameNS(W,'body')[0],positions=new Map();let offset=0;
 const visit=n=>{if(n.namespaceURI===W){const tag=n.localName,id=n.getAttributeNS(W,'id');if(tag==='commentRangeStart'||tag==='commentRangeEnd'){const p=positions.get(id)||{};p[tag==='commentRangeStart'?'start':'end']=offset;positions.set(id,p);return;}if(tag==='commentReference'){if(!positions.has(id))positions.set(id,{start:offset,end:offset});return;}if(['t','delText','instrText','delInstrText'].includes(tag)){offset+=n.textContent.length;return;}if(['tab','br','cr','drawing','object'].includes(tag)){offset++;return;}}
  for(const child of Array.from(n.childNodes||[]))visit(child);if(n.namespaceURI===W&&n.localName==='p')offset++;
 };assert(body,'批注锚点检查缺少正文');visit(body);
 return Array.from(doc.getElementsByTagNameNS(W,'comment')).filter(c=>positions.has(c.getAttributeNS(W,'id'))).map(c=>({author:c.getAttributeNS(W,'author'),initial:c.getAttributeNS(W,'initials'),text:c.textContent,...positions.get(c.getAttributeNS(W,'id'))}));
}
export function preservesComments(before,after){const remaining=after.map(canonical);return before.every(c=>{const i=remaining.indexOf(canonical(c));if(i<0)return false;remaining.splice(i,1);return true;});}
const originalComments=d=>{const anchors=commentAnchors(String(d.Content.WordOpenXML)),native=items(d.Comments);assert(anchors.length===native.filter(c=>Number(c.Scope.StoryType)===1).length&&anchors.every(c=>Number.isFinite(c.start)&&Number.isFinite(c.end)),'原批注锚点覆盖不完整，未声称保真');return [...anchors,...native.filter(c=>Number(c.Scope.StoryType)!==1).map(c=>({story:Number(c.Scope.StoryType),start:Number(c.Scope.Start),end:Number(c.Scope.End),author:String(c.Author),initial:String(c.Initial),text:String(c.Range.Text)}))];};
const modelBlock=b=>({id:b.id,location:b.location,heading:b.heading,tableContext:b.tableContext||'',text:b.text});

export async function captureDocument(session,signal,onProgress=()=>{}) {
  checkAbort(signal);phaseBeacon('consistency:capture:begin');
  session.check();assert(session.scope==='document','全文一致性审核需要选择“当前文档全文”');
  const doc=session.doc,full=bodyText(session),paragraphs=doc.Content.Paragraphs,blocks=[],seen=new Set();
  const tables=[],tree=await tableTreeAsync(doc,signal);
  for(const t of tree){await yieldUI(signal);session.checkIdentity();onProgress(`提取表格结构 · ${tables.length+1}/${tree.length}`);let grid;
   try{grid=await nativeGridAsync(session,t.table,signal);}catch(e){if(e.name==='AbortError')throw e;e.message=`表${t.path}（原生范围${t.start}–${t.end}）提取失败：${e.message}`;throw e;}
   // Native boundaries and rendered row context are read once, not once per paragraph × every cell.
   const cells=[];for(const c of grid.anchors){await yieldUI(signal);const range=c.cell.Range;cells.push({...c,start:Number(range.Start),end:Number(range.End),label:`列${c.column}：${visibleText(c.node).slice(0,700)}`});}
   const first=cells.filter(c=>c.row===1).map(c=>c.label).join(' | '),rows=new Map();
   for(const c of cells){await yieldUI(signal);if(!rows.has(c.row))rows.set(c.row,cells.filter(x=>c.row>=x.row&&c.row<x.row+x.rowSpan).map(x=>x.label).join(' | '));}
   tables.push({path:t.path,start:t.start,end:t.end,cells,rows,first});}
  const count=Number(paragraphs.Count);
  let heading='正文开头',next=count?paragraphs.Item(1):null;
  for(let i=1;i<=count;i++){
    await yieldUI(signal);
    if(i%40===1){session.checkIdentity();onProgress(`提取正文与表格 · ${i}/${count} 段`);}
    const paragraph=next;
    // Indexed WPS paragraph reads become progressively slower on long documents.
    // Walk in native order and keep yielding; older hosts still use the indexed fallback.
    if(i<count){let q=null;try{q=paragraph.Next();}catch{}next=q||paragraphs.Item(i+1);}
    const r=paragraph.Range,start=Number(r.Start),end=Number(r.End),key=start+':'+end;
    if(seen.has(key))continue;seen.add(key);
    if(!String(r.Text).replace(/[\s\x07]+/g,''))continue;
    const text=read(r).replace(/\r$/,'');if(!text.trim())continue;
    let level;try{level=Number(r.ParagraphFormat.OutlineLevel);}catch{}
    if((level>=1&&level<=9)||/^第[一二三四五六七八九十百\d]+[章节部分]/.test(text.trim()))heading=text.trim().slice(0,180);
    const table=tables.filter(t=>start>=t.start&&end<=t.end).sort((a,b)=>(a.end-a.start)-(b.end-b.start))[0];
    let tableContext='',cell;
    if(table){cell=table.cells.find(c=>start>=c.start&&end<=c.end);if(cell)tableContext=`表${table.path}第${cell.row}行第${cell.column}列（合并跨度${cell.rowSpan}行×${cell.columnSpan}列）；同行：`+table.rows.get(cell.row)+'；首行：'+table.first;}
    blocks.push({id:'P'+i,text,heading,location:`${heading} · 第${i}段${table?' · 表'+table.path+(cell?` 第${cell.row}行第${cell.column}列`:''):''}`,table:table?.path,cellInfo:cell?[table.path,cell.row,cell.column,cell.rowSpan,cell.columnSpan]:undefined,tableContext:tableContext.slice(0,2000),range:r.Duplicate,start,end});
  }
  const extracted=norm(blocks.map(b=>b.text).join('')),expected=norm(full);
  assert(extracted===expected,`正文与段落提取覆盖不一致（${extracted.length}/${expected.length}），未启动模型审核；可能存在文本框或宿主不支持的结构`);
  session.check();const captured={blocks,full,originalComments:originalComments(doc),track:Boolean(doc.TrackRevisions),revisions:Number(doc.Revisions.Count),paragraphs:count};phaseBeacon('consistency:capture:end',blocks.length+' blocks');return captured;
}

export async function addFindingComment(engine,capture,finding,signal) {
  const s=engine.session;assert(verifiedTools.includes('add_comment'),'批注工具尚未通过本版原生验收');
  s.check(true);checkAbort(signal);
  for(const fact of [finding.a,finding.b]){const block=capture.blocks.find(b=>b.id===fact.block);assert(block&&read(block.range).replace(/\r$/,'')===block.text,'证据原文已变化，停止落批注');}
  const target=capture.blocks.find(b=>b.id===finding.b.block),anchorText=finding.b.quote.trim(),hits=findAll(s,target.range,anchorText);
  assert(hits.length===1||(hits.length===0&&finding.b.quote===target.text),'批注证据在目标段内不能唯一定位，保留报告并停止写入');
  const h=hits[0]||target.range.Duplicate,body=`【全文一致性审核】${finding.reason}\r对照一：${finding.a.location}\r原文：${finding.a.quote}\r对照二：${finding.b.location}\r原文：${finding.b.quote}\r请核定适用对象及条件后统一表述；本审核不替您决定采用哪一处。`.replace(/\r\n|\n/g,'\r');
  const args={target_text:finding.b.quote,comment_text:body};validate('add_comment',args,'document',s);
  const before=Number(s.doc.Comments.Count);
  const receipt=await s.run('add_comment',args,'document',async(session,args,range,abort)=>{
    const out=await textHandlers.add_comment(session,{comment_text:body},h,abort);
    session.verify(Number(s.doc.Comments.Count)-before,1,'新增单条一致性批注');
    const added=items(s.doc.Comments).filter(c=>String(c.Range.Text).replace(/\r$/,'')===body);
    session.receipt.anchor={expected:{start:Number(h.Start),end:Number(h.End)},actual:added.map(c=>({start:Number(c.Scope.Start),end:Number(c.Scope.End)}))};
    session.verify(added.some(c=>Number(c.Scope.Start)===Number(h.Start)&&Number(c.Scope.End)===Number(h.End)),true,'一致性批注精确锚点');
    return out;
  },signal);
  finding.receipt=receipt;finding.commentStatus=receipt.ok?'added':receipt.changed?'uncertain':'failed';
  assert(receipt.ok&&!receipt.mismatched&&!receipt.unverifiable,receipt.error||'批注回读未通过，已停止且不会重放');return receipt;
}

export async function runConsistency({engine,complete,signal,onProgress=()=>{},instruction='',writeComments=true}) {
  const s=engine.session,report={version:CONSISTENCY_VERSION,id:'consistency-'+Date.now()+'-'+Math.random().toString(36).slice(2,8),createdAt:new Date().toISOString(),document:String(s.doc.Name),status:'running',scope:'正文及表格',limitations:['不含页眉页脚、脚注/尾注、文本框与图片文字','覆盖记录证明各段送入分析，不代表模型能检出所有矛盾'],coverage:{total:0,extracted:0,candidates:0,verified:0},findings:[],calls:[],warnings:[],commentsAdded:0,usage:usageSummary([])};
  let capture;
  try{
    capture=await captureDocument(s,signal,onProgress);report.characters=capture.full.length;report.documentParagraphs=capture.paragraphs;
    await analyzeConsistency({blocks:capture.blocks,complete:(data,abort)=>{s.check();return complete(data,abort);},signal,onProgress,report,instruction});
    s.check();assert(bodyText(s)===capture.full,'分析期间正文已变化');
    const seen=new Set();
    for(const finding of report.findings.filter(f=>f.verdict==='conflict')){
      const key=[finding.a.block+':'+finding.a.quote,finding.b.block+':'+finding.b.quote].sort().join('|');
      if(seen.has(key)){finding.commentStatus='duplicate_evidence';continue;}seen.add(key);
      if(!writeComments){finding.commentStatus='report_only';continue;}
      onProgress(`添加复核后的批注 · ${report.commentsAdded+1}`);await addFindingComment(engine,capture,finding,signal);report.commentsAdded++;
    }
    s.check();const comments=originalComments(s.doc);
    report.preservation={bodyUnchanged:bodyText(s)===capture.full,originalComments:preservesComments(capture.originalComments,comments),revisionCount:Number(s.doc.Revisions.Count)===capture.revisions,tracking:Boolean(s.doc.TrackRevisions)===capture.track};
    assert(Object.values(report.preservation).every(Boolean),'审核写后保真未全部达成');report.status='complete';
  }catch(e){report.status=e.name==='AbortError'?'cancelled':'partial';report.error=e.message;}
  report.usage=usageSummary(report.calls);report.finishedAt=new Date().toISOString();return report;
}
