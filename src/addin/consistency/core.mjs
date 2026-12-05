// Pure analysis helpers. Document coordinates are never derived from string offsets.
export const CONSISTENCY_VERSION = '2026-10-25.1';
export const consistencyPreset = {
  id: 'consistency:document', kind: 'consistency', name: '全文前后一致性审核',
  template: '完整读取正文及表格，提取各章事项并跨章比较。区分对象、采购包、阶段、单位、条件、总则和例外。每条冲突必须有两处精确原文及位置，复核后仅添加批注，不替用户决定哪处正确。输出覆盖记录、待核实事项、实际 token 用量和可导出的报告。页眉页脚、脚注及图片文字不在本版自动覆盖范围。'
};
export function assert(value, message) { if (!value) throw Error(message); }
export const norm = text => String(text).replace(/[\s\x07\u3000]+/g, '');
export const pairKey = (a,b) => [a,b].sort().join('|');
export const candidateKey = c => JSON.stringify([pairKey(c.a,c.b),String(c.topic).trim()]);
export const wireBlock=b=>[b.id,b.text,b.cellInfo||null];
export const jsonBytes=value=>new TextEncoder().encode(JSON.stringify(value)).length;
// Every pair of source groups appears together, including distant chapters. Four small groups usually fit a
// request and cover six group pairs at once. No topic filter, summary or omitted source is involved.
// Count each source row once; retain group indexes instead of materializing all repeated source arrays.
export function fullScanPlan(blocks,limit=225000){
  assert(Number.isInteger(limit)&&limit>100,'全文比对请求预算无效');
  const sizes=blocks.map(b=>jsonBytes(wireBlock(b))+1),sourceBytes=blocks.length?sizes.reduce((n,x)=>n+x,1):2;
  if(!blocks.length)return {groups:[],batches:[],sourceBytes,groupPairs:0,transmittedSourceBytes:0};
  if(sourceBytes<=limit)return {groups:[blocks],batches:[[0]],sourceBytes,groupPairs:1,transmittedSourceBytes:sourceBytes};
  const groups=[],weights=[],target=Math.floor((limit-1)/4),half=Math.floor((limit-1)/2);let group=[],weight=0;
  for(let i=0;i<blocks.length;i++){
    assert(sizes[i]<=half,'单段过长，需要先分段');
    if(group.length&&weight+sizes[i]>target){groups.push(group);weights.push(weight);group=[];weight=0;}
    group.push(blocks[i]);weight+=sizes[i];
  }
  if(group.length){groups.push(group);weights.push(weight);}
  const n=groups.length,key=(a,b)=>Math.min(a,b)*n+Math.max(a,b),remaining=new Set();
  for(let i=0;i<n;i++)for(let j=i+1;j<n;j++)remaining.add(key(i,j));
  const batches=[];
  while(remaining.size){
    const first=remaining.values().next().value,chosen=[Math.floor(first/n),first%n];let size=1+chosen.reduce((sum,i)=>sum+weights[i],0);
    while(chosen.length<4){
      let pick=-1,score=0;
      for(let i=0;i<n;i++){
        if(chosen.includes(i)||size+weights[i]>limit)continue;
        const value=chosen.reduce((sum,j)=>sum+Number(remaining.has(key(i,j))),0);
        if(value>score){pick=i;score=value;}
      }
      if(pick<0)break;chosen.push(pick);size+=weights[pick];
    }
    chosen.sort((a,b)=>a-b);
    for(let i=0;i<chosen.length;i++)for(let j=i+1;j<chosen.length;j++)remaining.delete(key(chosen[i],chosen[j]));
    batches.push(chosen);
  }
  return {groups,batches,sourceBytes,groupPairs:n*(n+1)/2,transmittedSourceBytes:batches.reduce((sum,b)=>sum+1+b.reduce((v,i)=>v+weights[i],0),0)};
}
export const fullScanBatches=(blocks,limit=225000)=>{const plan=fullScanPlan(blocks,limit);return plan.batches.map(ids=>ids.flatMap(i=>plan.groups[i]));};
export function validateScan(result,blocks){
  const expected={first:blocks[0]?.id,last:blocks.at(-1)?.id,count:blocks.length};
  assert(result.complete===true&&Array.isArray(result.candidates)&&result.coverage?.first===expected.first&&result.coverage?.last===expected.last&&result.coverage?.count===expected.count,'全文比对覆盖回执不完整');
  // Two conflicting clauses can live in one paragraph. Keep that candidate for review;
  // confirmation must prove distinct, non-overlapping exact quotes before it can become a comment.
  const ids=new Set(blocks.map(b=>b.id));return result.candidates.map(value=>{const c=Array.isArray(value)?{a:value[0],b:value[1],topic:value[2],reason:value[3]}:value;assert(ids.has(c.a)&&ids.has(c.b)&&typeof c.reason==='string'&&c.reason.trim()&&typeof c.topic==='string'&&c.topic.trim(),'冲突候选引用了未知原文或缺少结论');return {a:c.a,b:c.b,topic:c.topic,reason:c.reason};});
}
export function distinctEvidence(text,a,b){
  if(typeof a!=='string'||typeof b!=='string'||!a.trim()||!b.trim()||a===b)return false;
  const ai=text.indexOf(a),bi=text.indexOf(b);
  return ai>=0&&bi>=0&&(text.indexOf(b,ai+a.length)>=0||text.indexOf(a,bi+b.length)>=0);
}
export function allowsReviewComments(instruction, output='comments') {
  return output!=='report'&&!/(?:不(?:要|用|需)?|禁止)(?:添加|写入|生成|写|加)?批注|(?:仅|只)(?:需|要)?(?:生成|输出|出|做)报告|(?:不(?:要|需)?|禁止)(?:修改|改动)(?:文档|文件)/.test(String(instruction));
}
export function parseResult(reply) {
  assert(reply.finish_reason !== 'length', '模型输出达到上限，当前分析未完成');
  assert(!reply.tool_calls?.length, '专项分析不能调用任意文档工具');
  const text = String(reply.content || '').trim().replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '');
  const result = JSON.parse(text);
  assert(result && typeof result === 'object' && !Array.isArray(result), '模型未返回有效审核对象');
  return result;
}
export function splitBlocks(blocks, limit = 2400) {
  return blocks.flatMap(block => {
    if (block.text.length <= limit) return [{...block, sourceId:block.id}];
    const rows=[];
    for(let at=0;at<block.text.length;){
      let end=Math.min(at+limit,block.text.length);
      if(end<block.text.length){const boundary=block.text.lastIndexOf('。',end);if(boundary>at+limit/2)end=boundary+1;}
      rows.push({...block,id:block.id+'.'+rows.length,sourceId:block.id,text:block.text.slice(at,end)});
      if(end===block.text.length)break;
      at=end-160; // overlap retains conditions split across long paragraphs
    }
    return rows;
  });
}
export function pack(rows, maxChars, render = row => row) {
  const batches=[];let batch=[],size=2;
  for(const row of rows){const length=JSON.stringify(render(row)).length+1;assert(length<=maxChars,'单条证据过长，需缩小分段后重新分析');if(size+length>maxChars&&batch.length){batches.push(batch);batch=[];size=2;}batch.push(row);size+=length;}
  if(batch.length)batches.push(batch);return batches;
}
export function validateExtraction(result, blocks) {
  assert(result.complete===true && Array.isArray(result.covered) && Array.isArray(result.facts), '事项提取不完整');
  const ids=new Set(blocks.map(b=>b.id));
  assert(result.covered.length===ids.size&&new Set(result.covered).size===ids.size&&result.covered.every(id=>ids.has(id)), '事项提取遗漏或重复了正文段落');
  const lookup=new Map(blocks.map(b=>[b.id,b]));
  return result.facts.map(f=>{
    const block=lookup.get(f.block);
    assert(block, '事项引用了未知段落');
    const quote=f.quote===undefined?block.text:f.quote;
    assert(typeof quote==='string' && quote.trim().length>=1 && block.text.includes(quote), '事项证据不是本段精确原文：'+f.block);
    for(const name of ['topic','subject','value','conditions'])assert(typeof f[name]==='string' && f[name].length<=2000,'事项字段不完整或过长：'+name);
    assert(f.topic.trim()&&f.subject.trim()&&f.value.trim(),'事项缺少主题、对象或内容');
    return {...f,block:block.sourceId,quote};
  });
}
export function dedupeFacts(facts) {
  const seen=new Set();return facts.filter(f=>{const key=JSON.stringify([f.block,f.topic,f.subject,f.quote]);if(seen.has(key))return false;seen.add(key);return true;}).map((f,i)=>({...f,id:'F'+(i+1)}));
}
export function durationHints(text) {
  const result=[];for(const m of String(text).matchAll(/(?<!\d)(\d+(?:\.\d+)?)(个月|年)(?!\d+月)/g)){
    const n=Number(m[1]);if(n>1000)continue;
    result.push({original:m[0],months:n*(m[2]==='年'?12:1)});
  }return result;
}
export function calendarEquivalent(a,b) {
  // Only identical surrounding literal text can be discharged locally.
  // A matching number alone, or an inferred subject, can never suppress a conflict.
  const signature=text=>String(text).replace(/(?<!\d)(\d+(?:\.\d+)?)(个月|年)(?!\d+月)/g,(all,n,unit)=>Number(n)<=1000?'[月:'+Number(n)*(unit==='年'?12:1)+']':all);
  return a!==b&&signature(a)===signature(b);
}
export function ledgerFact(f) { return {id:f.id,topic:f.topic,subject:f.subject,value:f.value,conditions:f.conditions,quote:f.quote,location:f.location,unitFacts:durationHints(f.quote)}; }
export function compactExtraction(blocks, context=[],task='') {
  const headings={},tableContexts={},hids=new Map(),tids=new Map();
  const encode=b=>{let h=hids.get(b.heading);if(!h){h='H'+(hids.size+1);hids.set(b.heading,h);headings[h]=b.heading;}const out={id:b.id,h,text:b.text};if(b.tableContext){const text=b.tableContext.replace(/^表[^；]+；同行：/,'同行：');let t=tids.get(text);if(!t){t='T'+(tids.size+1);tids.set(text,t);tableContexts[t]=text;}out.t=t;out.at=b.location.split(' · ').slice(-1)[0];}return out;};
  const rows=blocks.map(encode),neighbors=context.map(encode);
  return {task,headings,tableContexts,context:neighbors,blocks:rows};
}
export function compactLedger(facts) {
  const sources={},keys=new Map();return {facts:facts.map(f=>{const text=JSON.stringify([f.block,f.quote]);let id=keys.get(text);if(!id){id='S'+(keys.size+1);keys.set(text,id);sources[id]={text:f.quote,location:f.location,unitFacts:durationHints(f.quote)};}const {quote,location,unitFacts,...row}=ledgerFact(f);return {...row,source:id};}),sources};
}
// Each pair of facts occurs together at least once, even in very long ledgers.
// No topic/keyword filter can hide a cross-topic contradiction.
export function comparisonBatches(facts, maxChars=42000) {
  if(JSON.stringify(compactLedger(facts)).length<=maxChars)return [facts];
  const groups=[];let group=[];const half=Math.floor(maxChars/2)-100;
  for(const f of facts){assert(JSON.stringify(compactLedger([f])).length<=half,'单个事项台账过长');if(group.length&&JSON.stringify(compactLedger([...group,f])).length>half){groups.push(group);group=[];}group.push(f);}if(group.length)groups.push(group);
  const batches=[];
  for(let i=0;i<groups.length;i++)for(let j=i;j<groups.length;j++)batches.push(i===j?groups[i]:[...groups[i],...groups[j]]);
  return batches;
}
export function validateCandidates(result, facts) {
  assert(result.complete===true&&Array.isArray(result.candidates),'跨章比较未完成');
  const ids=new Set(facts.map(f=>f.id));
  return result.candidates.map(c=>{assert(ids.has(c.a)&&ids.has(c.b)&&c.a!==c.b&&typeof c.reason==='string'&&c.reason.trim(),'冲突候选缺少两处有效证据');return {a:c.a,b:c.b,reason:c.reason};});
}
export function validateVerification(result, candidates) {
  assert(result.complete===true&&Array.isArray(result.decisions),'原文复核未完成');
  const expected=new Set(candidates.map(c=>c.id)),seen=new Set();
  for(const d of result.decisions){assert(expected.has(d.id)&&!seen.has(d.id),'复核结果包含未知或重复候选');seen.add(d.id);assert(['conflict','consistent','uncertain'].includes(d.verdict)&&typeof d.reason==='string'&&d.reason.trim(),'复核结论无效');}
  assert(seen.size===expected.size,'复核遗漏了冲突候选');return result.decisions;
}
export function usageSummary(calls) {
  const valid=calls.filter(c=>c.usage&&Number.isFinite(c.usage.prompt_tokens)&&Number.isFinite(c.usage.completion_tokens));
  return {requests:calls.length,reportedRequests:valid.length,complete:valid.length===calls.length,
    inputTokens:valid.reduce((n,c)=>n+c.usage.prompt_tokens,0),outputTokens:valid.reduce((n,c)=>n+c.usage.completion_tokens,0),
    cachedInputTokens:valid.reduce((n,c)=>n+(c.usage.prompt_tokens_details?.cached_tokens||c.usage.prompt_cache_hit_tokens||0),0),
    reasoningTokens:valid.reduce((n,c)=>n+(c.usage.completion_tokens_details?.reasoning_tokens||0),0)};
}
export function reportText(report) {
  const u=report.usage, confirmed=report.findings.filter(f=>f.verdict==='conflict').length, unsure=report.findings.filter(f=>f.verdict==='uncertain').length;
  return `${report.status==='complete'?'一致性审核完成':'一致性审核未全部完成'}：已提取 ${report.coverage.extracted}/${report.coverage.total} 个非空文本段，复核 ${report.coverage.verified}/${report.coverage.candidates} 组候选。\n确认不一致 ${confirmed} 组，待核实 ${unsure} 组；新增批注 ${report.commentsAdded} 条。\n范围：正文及表格；不含页眉页脚、脚注/尾注、文本框和图片文字。\n${u.requests} 次模型请求；${u.complete?'实际':'已返回部分'}输入 ${u.inputTokens.toLocaleString()} token，输出 ${u.outputTokens.toLocaleString()} token${u.complete?'':'（部分接口未返回用量，未按零计算）'}。${report.error?'\n未完成原因：'+report.error:''}`;
}
