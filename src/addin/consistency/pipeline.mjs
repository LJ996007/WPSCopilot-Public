import {assert,splitBlocks,fullScanPlan,wireBlock,validateScan,parseResult,pack,candidateKey,validateVerification,usageSummary,calendarEquivalent,durationHints,distinctEvidence,jsonBytes} from './core.mjs';
import {SCAN,VERIFY,CONFIRM} from './prompts.mjs';
const checkAbort=signal=>{if(signal?.aborted)throw new DOMException('已取消','AbortError');};
const textBytes=text=>new TextEncoder().encode(text).length;
const source=b=>({id:b.id,location:b.location,text:b.text,tableContext:b.tableContext||'',unitFacts:durationHints(b.text)});

// Only independent, read-only model calls overlap. A failure cancels the other worker and waits for it to settle;
// callers never proceed to verification or document writes while a scan request is still running.
async function scanPool(count,concurrency,signal,run){
 const controller=new AbortController(),abort=()=>controller.abort();signal?.addEventListener('abort',abort,{once:true});
 if(signal?.aborted)controller.abort();let next=0,error;const results=new Array(count);
 try{
  await Promise.allSettled(Array.from({length:Math.min(count,concurrency)},async()=>{
   try{for(;;){checkAbort(controller.signal);const i=next++;if(i>=count)return;results[i]=await run(i,controller.signal);}}
   catch(e){error??=e;controller.abort();}
  }));
  checkAbort(signal);if(error)throw error;return results;
 }finally{signal?.removeEventListener('abort',abort);}
}

// A candidate is confirmed only when every complete context page supports that verdict. Disagreement or missing
// evidence is not resolved by taking the last answer; preserve the page decisions and return uncertain.
function mergeContextDecisions(decisions){
 if(decisions.length===1)return decisions[0];
 const first=decisions[0],same=decisions.every(d=>d.verdict===first.verdict),reasons=[...new Set(decisions.map(d=>d.reason))];
 const result={...first,verdict:same?first.verdict:'uncertain',reason:(same?'':'分段上下文的复核结论不一致，保留待核实。')+reasons.join('；'),contextReviews:decisions.map(d=>({...d})),contextPages:decisions.length};
 if(decisions.some(d=>d.evidenceValidation==='failed'))result.evidenceValidation='failed';
 for(const field of ['sameObject','sameObligation'])if(decisions.some(d=>field in d))result[field]=decisions.every(d=>d[field]===true)?true:decisions.every(d=>d[field]===false)?false:null;
 return result;
}

export async function analyzeConsistency({blocks,complete,signal,onProgress=()=>{},report,instruction='',scanConcurrency=2,scanLimit=225000,requestLimit=270000}){
 assert([1,2].includes(scanConcurrency),'全文比对并发数只能为1或2');
 assert(Number.isInteger(requestLimit)&&requestLimit>1000,'分析请求预算无效');
 const pieces=splitBlocks(blocks),byId=new Map(pieces.map(b=>[b.id,b])),originals=new Map(blocks.map((b,i)=>[b.id,{block:b,index:i}])),piecesBySource=new Map(),missing=new Map();
 for(const p of pieces){if(!piecesBySource.has(p.sourceId))piecesBySource.set(p.sourceId,[]);piecesBySource.get(p.sourceId).push(p);missing.set(p.sourceId,(missing.get(p.sourceId)||0)+1);}
 // Leave room for instructions, coverage and candidate pagination without cutting any source text.
 const sourceLimit=Math.min(scanLimit,requestLimit-textBytes(SCAN)-jsonBytes({task:instruction})-6000),plan=fullScanPlan(pieces,Math.floor(sourceLimit)),covered=new Set(),candidates=[],seen=new Map();
 report.strategy='two_independent_full_text_scans_then_evidence_verification';
 Object.assign(report.coverage,{total:blocks.length,pieces:pieces.length,chunks:plan.batches.length,comparisonBatches:plan.batches.length*2,compared:0,extracted:0,candidates:0,verified:0});
 report.scanPlan={version:1,sourceBytes:plan.sourceBytes,transmittedSourceBytesPerPass:plan.transmittedSourceBytes,concurrency:scanConcurrency,groups:plan.groups.map(g=>({first:g[0].id,last:g.at(-1).id,count:g.length})),batches:plan.batches};
 report.coverage.passes=[1,2].map(pass=>({pass,batches:plan.batches.length,completedBatches:0,groupPairs:plan.groupPairs,coveredGroupPairs:0}));
 const ask=async(stage,prompt,data,activeSignal=signal)=>{
  checkAbort(activeSignal);const user=JSON.stringify(data);assert(textBytes(user+prompt)<requestLimit,'分析请求过大，未截断原文');
  const call={stage,inputCharacters:user.length+prompt.length,startedAt:new Date().toISOString()};report.calls.push(call);
  try{const reply=await complete({mode:'agent',messages:[{role:'system',content:prompt},{role:'user',content:user}]},activeSignal);call.model=reply.model||null;call.usage=reply.usage||null;call.finishReason=reply.finish_reason||null;checkAbort(activeSignal);const value=parseResult(reply);call.ok=true;return value;}
  catch(e){call.ok=false;call.error=e.message;throw e;}
  finally{report.usage=usageSummary(report.calls);onProgress(`${stage} · ${report.calls.length} 次请求，实际已返回输入 ${report.usage.inputTokens} / 输出 ${report.usage.outputTokens} token`);}
 };
 for(let pass=0;pass<2;pass++){
  const passCoverage=report.coverage.passes[pass],groupPairs=new Set();
  const results=await scanPool(plan.batches.length,scanConcurrency,signal,async(i,activeSignal)=>{
   const groups=plan.batches[i],batch=groups.flatMap(g=>plan.groups[g]),expectedCoverage={first:batch[0].id,last:batch.at(-1).id,count:batch.length};
   onProgress(`全文独立比对 · 第${pass+1}遍 ${i+1}/${plan.batches.length}`);
   const data={task:instruction,expectedCoverage,source:batch.map(wireBlock),passFocus:pass===0?'通读各章，核对同一项目事项在公告、须知、需求、评分、合同和投标格式中的明确冲突。':'独立重新通读全文，仅找两处明确要求可能不能同时成立的候选。对照合同与需求、评分与履约条件，先判断是否确实冲突；一致、不同对象或仅缺少信息的不输出。'};
   const rows=[],pageSeen=new Set();let page=1;
   for(;;){
    const result=await ask('全文比对'+(pass+1)+'·第'+page+'页',SCAN,{...data,page,excludeCandidates:rows.map(({a,b,topic})=>({a,b,topic}))},activeSignal);
    const found=validateScan(result,batch);let fresh=0;
    for(const c of found){const key=candidateKey(c);if(!pageSeen.has(key)){pageSeen.add(key);rows.push(c);fresh++;}}
    if(result.hasMore!==true)break;
    assert(fresh>0,'模型分页未返回新的证据事项，审核未完成');page++;
    onProgress(`全文独立比对 · 第${pass+1}遍 ${i+1}/${plan.batches.length} · 候选续页${page}`);
   }
   for(const b of batch)if(!covered.has(b.id)){covered.add(b.id);const left=missing.get(b.sourceId)-1;missing.set(b.sourceId,left);if(left===0)report.coverage.extracted++;}
   for(let a=0;a<groups.length;a++)for(let b=a;b<groups.length;b++)groupPairs.add(groups[a]+':'+groups[b]);
   passCoverage.completedBatches++;passCoverage.coveredGroupPairs=groupPairs.size;report.coverage.compared++;
   return rows;
  });
  assert(passCoverage.coveredGroupPairs===plan.groupPairs,'跨章节原文组合覆盖不完整');
  // Stable plan order makes candidate identifiers independent of network completion order.
  for(const rows of results)for(const c of rows){const key=candidateKey(c);if(seen.has(key)){const prior=seen.get(key);if(!prior.reason.includes(c.reason))prior.reason+='；'+c.reason;continue;}const value={...c,id:'C'+(candidates.length+1)};seen.set(key,value);candidates.push(value);}
 }
 assert(covered.size===pieces.length,'全文读取覆盖不完整');report.coverage.candidates=candidates.length;
 const sources=new Map(pieces.map(p=>[p.id,source(p)])),governingIds=new Set(blocks.filter(b=>/优先|例外|除外|另有约定|特别约定|不适用|为准|仅.*(?:采购包|标包)|本项目实际采购|预算隶属|项目概况/.test(b.text)).map(b=>b.id));
 // Every fragment of a matching original paragraph is retained, even if the exception keyword occurs only once.
 const governing=pieces.filter(p=>governingIds.has(p.sourceId)).map(p=>sources.get(p.id)),evidenceCache=new Map();
 const evidence=id=>{
  if(evidenceCache.has(id))return evidenceCache.get(id);
  const b=byId.get(id),original=originals.get(b.sourceId),neighbors=blocks.slice(Math.max(0,original.index-1),original.index+2).filter(x=>x!==original.block).flatMap(x=>piecesBySource.get(x.id).map(p=>sources.get(p.id)));
  const value={source:sources.get(id),neighbors};evidenceCache.set(id,value);return value;
 };
 const candidateById=new Map(candidates.map(c=>[c.id,c])),rows=candidates.map(c=>({...c,a:evidence(c.a),b:evidence(c.b)})),findingsById=new Map(),sourceSizes=new Map();
 const baseRow=row=>{
  // Repeat ordinary neighbouring context on every page. Very long neighbours move to complete context pages.
  if(JSON.stringify(row).length<=20000&&jsonBytes(row)<Math.min(60000,requestLimit/2))return row;
  return {...row,a:{...row.a,neighbors:[]},b:{...row.b,neighbors:[]}};
 };
 const bases=new Map(rows.map(row=>[row.id,baseRow(row)]));
 function contextPages(batch,prompt){
  const base=batch.map(row=>bases.get(row.id)),units=new Map();
  const unit=src=>{if(!units.has(src.id))units.set(src.id,{source:src,governing:false,neighbors:[]});return units.get(src.id);};
  for(const src of governing)unit(src).governing=true;
  for(const row of batch)for(const side of ['a','b'])if(!bases.get(row.id)[side].neighbors.length)for(const src of row[side].neighbors)unit(src).neighbors.push({id:row.id,side});
  const skeleton={governing:[],candidates:base,contextPage:{index:999999999,total:999999999}},budget=requestLimit-textBytes(prompt)-jsonBytes(skeleton)-64;
  assert(budget>0,'候选原文超过请求预算，未截断证据');
  const pages=[];let page=[],size=0;
  for(const item of units.values()){
   if(!sourceSizes.has(item.source.id))sourceSizes.set(item.source.id,jsonBytes(item.source)+1);
   const cost=sourceSizes.get(item.source.id)*(Number(item.governing)+item.neighbors.length);
   assert(cost<=budget,'单条复核上下文超过请求预算，未截断原文');
   if(page.length&&size+cost>budget){pages.push(page);page=[];size=0;}page.push(item);size+=cost;
  }
  if(page.length||!pages.length)pages.push(page);
  return pages.map((items,index)=>{
   const candidates=base.map(row=>({...row,a:{...row.a,neighbors:[...row.a.neighbors]},b:{...row.b,neighbors:[...row.b.neighbors]}})),byCandidate=new Map(candidates.map(row=>[row.id,row])),governing=[];
   for(const item of items){if(item.governing)governing.push(item.source);for(const {id,side}of item.neighbors)byCandidate.get(id)[side].neighbors.push(item.source);}
   return {governing,candidates,contextPage:{index:index+1,total:pages.length}};
  });
 }
 async function reviewBatch(batch,prompt,stage,counter,transform=d=>d){
  const pages=contextPages(batch,prompt),decisions=new Map(batch.map(row=>[row.id,[]])),byCandidate=new Map(batch.map(row=>[row.id,row]));
  report.coverage[counter]??={pages:0,completedPages:0};report.coverage[counter].pages+=pages.length;
  for(const page of pages){
   const result=validateVerification(await ask(stage,prompt,page),batch);
   for(const d of result)decisions.get(d.id).push(transform(d,byCandidate.get(d.id)));
   report.coverage[counter].completedPages++;
  }
  return batch.map(row=>mergeContextDecisions(decisions.get(row.id)));
 }
 for(const batch of pack(rows,20000,row=>bases.get(row.id))){
  const decisions=await reviewBatch(batch,VERIFY,'冲突原文复核','verificationContext');
  for(const d of decisions){const c=candidateById.get(d.id),a=byId.get(c.a),b=byId.get(c.b);if(calendarEquivalent(a.text,b.text)){d.modelVerdict=d.verdict;d.verdict='consistent';d.reason='两处完整字句仅在等值年月表达上不同，程序换算确认1年=12个月。';}
   const fact=p=>({id:p.id,block:p.sourceId,topic:c.topic,quote:p.text,location:p.location,start:p.start,end:p.end}),finding={...d,a:fact(a),b:fact(b),commentStatus:d.verdict==='conflict'?'pending':'not_required'};
   report.findings.push(finding);findingsById.set(finding.id,finding);
  }report.coverage.verified+=decisions.length;
 }
 const positiveRows=rows.filter(row=>findingsById.get(row.id)?.verdict==='conflict');report.coverage.confirmationCandidates=positiveRows.length;report.coverage.confirmed=0;
 for(const batch of pack(positiveRows,18000,row=>bases.get(row.id))){
  const decisions=await reviewBatch(batch,CONFIRM,'确认项反向复核','confirmationContext',(d,row)=>{
   assert([true,false,null].includes(d.sameObject)&&[true,false,null].includes(d.sameObligation),'确认复核缺少对象或义务对应关系');
   if(d.verdict==='conflict'&&(d.sameObject!==true||d.sameObligation!==true)){d.verdict='uncertain';d.reason='对象或义务对应关系不足以确认冲突。'+d.reason;}
   if(d.verdict==='conflict'){
    const exact=[['evidenceA','a'],['evidenceB','b']].every(([key,side])=>typeof d[key]==='string'&&d[key].trim().length>0&&row[side].source.text.includes(d[key]));
    const f=findingsById.get(d.id),distinct=f.a.block!==f.b.block||distinctEvidence(originals.get(f.a.block).block.text,d.evidenceA,d.evidenceB);
    if(!exact||!distinct){d.verdict='uncertain';d.evidenceValidation='failed';d.reason=(exact?'同段候选未提供两段不同且不重叠的精确原文引文。':'确认项未提供两处对应原文中可核验的直接引文。')+'保留为待核实。'+d.reason;}
    else d.evidenceValidation='passed';
   }
   return d;
  });
  for(const d of decisions){const f=findingsById.get(d.id);f.firstReview={verdict:f.verdict,reason:f.reason};Object.assign(f,d,{commentStatus:d.verdict==='conflict'?'pending':'not_required'});
   if(f.verdict==='conflict'){f.a.quote=d.evidenceA;f.b.quote=d.evidenceB;}
  }
  report.coverage.confirmed+=decisions.length;
 }
 return report;
}
