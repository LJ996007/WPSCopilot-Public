// transform_paragraphs (2026-10-29 计算型批处理方案): the model writes a pure text function, the sandbox worker runs
// it once over the current paragraph texts, and the host writes the results with its own tracked rewrite and
// read-back. The function never sees a WPS object; every result is checked here before anything is written.
import {fail,list} from './util.mjs';
import {paragraphText,planEdits,writePlan,editRange} from './text.mjs';
import {transformRisk,riskNames} from '../recovery/understanding.mjs';

export const TRANSFORM_LIMITS=Object.freeze({code:8000,samples:10,paragraphs:5000,changed:2000,timeoutMs:5000,chars:20000});
const workerUrl=new URL('./transform-worker.js',import.meta.url);
const clip=(t,n=40)=>{t=String(t);return t.length>n?t.slice(0,n)+'…':t;};

// Runs the sandbox once. Only a reply carrying this call's nonce counts; a timeout or stop ends the worker.
export function runSandbox({code,samples,texts},{createWorker=()=>new Worker(workerUrl),timeoutMs=TRANSFORM_LIMITS.timeoutMs,signal}={}){
 return new Promise((resolve,reject)=>{
  let worker,timer;const nonce=Array.from(crypto.getRandomValues(new Uint8Array(16)),b=>b.toString(16).padStart(2,'0')).join('');
  const end=()=>{clearTimeout(timer);signal?.removeEventListener('abort',abort);try{worker?.terminate();}catch{}};
  const abort=()=>{end();reject(new DOMException('已取消','AbortError'));};
  const refuse=(message,code='preflight_failed')=>{end();reject(Object.assign(new Error(message),{code}));};
  if(signal?.aborted)return reject(new DOMException('已取消','AbortError'));
  try{worker=createWorker();}catch(e){return refuse('沙箱后台线程无法启动：'+e.message,'api_unavailable');}
  timer=setTimeout(()=>refuse(`转换函数运行超过${timeoutMs/1000}秒，已结束，文档未修改；请简化规则`),timeoutMs);
  signal?.addEventListener('abort',abort,{once:true});
  worker.onmessage=e=>{if(!e?.data||e.data.nonce!==nonce)return;end();resolve(e.data);};
  worker.onerror=e=>{e?.preventDefault?.();refuse('转换函数无法运行：'+(e?.message||'沙箱错误'));};
  worker.postMessage({nonce,code,samples,texts});
 });
}

function checkArgs(a){
 if(typeof a.code!=='string'||!a.code.trim()||a.code.length>TRANSFORM_LIMITS.code)fail(`code需要1至${TRANSFORM_LIMITS.code}字的转换函数`);
 const samples=list(a.samples);
 if(!samples.length||samples.length>TRANSFORM_LIMITS.samples)fail(`samples需要1至${TRANSFORM_LIMITS.samples}组{input,output}样例`);
 samples.forEach((x,n)=>{if(!x||typeof x!=='object'||Array.isArray(x)||typeof x.input!=='string'||typeof x.output!=='string'||Object.keys(x).some(k=>!['input','output','index'].includes(k))||x.index!==undefined&&!Number.isInteger(x.index))fail(`samples第${n+1}项须为{input,output,index?}，input和output为文字`);});
 if(a.summary!==undefined&&(typeof a.summary!=='string'||a.summary.length>200))fail('summary是一句话规则说明（200字以内）');
 return {code:a.code,samples:samples.map(x=>({input:x.input,output:x.output,index:x.index??0})),summary:(a.summary||'').trim()};
}
// Shows only what changed, with a little context on each side.
export function changeText(old,text){
 let p=0,q=0;while(p<Math.min(old.length,text.length)&&old[p]===text[p])p++;
 while(q<Math.min(old.length,text.length)-p&&old[old.length-1-q]===text[text.length-1-q])q++;
 const left=old.slice(Math.max(0,p-8),p),right=old.slice(old.length-q,old.length-q+8);
 return (p>8?'…':'')+left+'【'+clip(old.slice(p,old.length-q),60)+' → '+clip(text.slice(p,text.length-q),60)+'】'+right+(q>8?'…':'');
}

export const transformHandlers={
 async transform_paragraphs(s,a,r,signal){
  const {code,samples,summary}=checkArgs(a),at=editRange(s,r);
  if(at.all.length>TRANSFORM_LIMITS.paragraphs)fail(`范围内有${at.all.length}段，超过${TRANSFORM_LIMITS.paragraphs}段，请分批选择`);
  const texts=at.all.map(p=>paragraphText(s,p));
  const out=await runSandbox({code,samples,texts},{createWorker:s.transformWorker,signal});
  if(!out.ok)fail(out.kind==='syntax'?'转换函数有语法错误，文档未修改：'+out.error:`第${out.index}段运行转换函数出错，文档未修改：`+out.error);
  const wrong=samples.map((x,k)=>({x,k,got:out.samples?.[k]})).filter(({x,got})=>!got||got.error!==undefined||got.value!==x.output);
  if(wrong.length)fail('样例不符，文档未修改：'+wrong.slice(0,5).map(({x,k,got})=>`样例${k+1}输入「${clip(x.input)}」应得「${clip(x.output)}」，`+(got?.error!==undefined?'运行出错：'+got.error:'实际得到「'+clip(got?.value)+'」')).join('；'));
  const results=out.results;
  if(!Array.isArray(results)||results.length!==texts.length||results.some(v=>typeof v!=='string'))fail('沙箱返回的结果与段数不符，文档未修改');
  const over=results.findIndex(v=>v.length>TRANSFORM_LIMITS.chars);if(over>=0)fail(`第${over}段转换结果超过${TRANSFORM_LIMITS.chars}字，文档未修改`);
  const edits=results.map((text,i)=>text===texts[i]?null:{paragraph:i,expected_old:texts[i],new_text:text}).filter(Boolean);
  if(!edits.length)fail('转换结果与原文完全相同，没有段落需要修改，文档未修改；请检查函数规则和样例');
  if(edits.length>TRANSFORM_LIMITS.changed)fail(`一次最多改${TRANSFORM_LIMITS.changed}段，本次${edits.length}段，请分批选择`);
  // Paragraph marks, line breaks, partial paragraphs and protected objects are refused for every paragraph at once.
  const plan=planEdits(s,r,at.all,edits,{collect:true});
  const removed=edits.reduce((n,e)=>n+Math.max(0,e.expected_old.length-e.new_text.length),0);
  const risk=transformRisk({removed,changed:edits.length,scopeLength:String(s.frozenText??texts.join('\r')).length,style:s.style?.id});
  if(risk){
   const preview={risk,reason:riskNames[risk],summary,changed:edits.length,total:texts.length,changes:edits.slice(0,5).map(e=>`第${e.paragraph}段：`+changeText(e.expected_old,e.new_text)),samples:samples.map(x=>clip(x.input)+' → '+clip(x.output))};
   const approved=s.confirmBatch?await s.confirmBatch(preview,signal):s.validationMode===true;
   if(approved!==true)fail(s.confirmBatch?'你没有确认这批修改，文档未修改':`这批修改需要你确认（${riskNames[risk]}），当前界面不能确认，文档未修改`,'write_denied');
   // Waiting for the click may take a while: the document must still read exactly as the results were computed from.
   const again=editRange(s,r);
   if(again.docEnd!==at.docEnd||again.all.length!==at.all.length||again.all.some((p,i)=>paragraphText(s,p)!==texts[i]))fail('等待确认期间文档有变化，文档未修改','content_changed');
  }
  await writePlan(s,{...at,plan},signal,{batch:!s.cellSelection,expected:results});
  return {paragraphs:texts.length,rewritten:edits.length,samples:samples.length,...summary?{summary}:{}};
 }
};
