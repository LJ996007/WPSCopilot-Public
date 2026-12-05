import {canonical,digest} from '../engine/util.mjs';

const channels={read_document:'text',read_selection:'text',read_text_format:'format'};
const validRange=(start,end)=>Number.isInteger(start)&&Number.isInteger(end)&&start>=0&&end>=start;
const total=ranges=>ranges.reduce((n,[start,end])=>n+end-start,0);
function merge(ranges,start,end){
 const out=[];for(const [a,b] of [...ranges,[start,end]].sort((x,y)=>x[0]-y[0])){const last=out.at(-1);if(last&&a<=last[1])last[1]=Math.max(last[1],b);else out.push([a,b]);}return out;
}
// Progress only: every read still runs through the native engine and its checks. No document text is cached here,
// no result is shortened, and these counters cannot authorize a write or certify a task's semantic completeness.
export class ReadProgress {
 constructor(){this.revision=0;this.epoch=null;this.generation=0;this.ranges=new Map();this.pages=new Map();this.objects=new Set();}
 invalidate(){this.revision++;this.epoch=null;}
 context({version,scope,start,end}={}){
  const key=canonical([version??null,scope??null,start??null,end??null,this.revision]);
  if(key!==this.epoch){this.epoch=key;this.generation++;this.ranges.clear();this.pages.clear();this.objects.clear();}
 }
 // Only a complete, host-provided source can seed coverage. Never infer native positions from visible text length.
 seed(context){this.context(context);if(validRange(context.start,context.end)&&context.end>context.start)this.ranges.set('text',[[context.start,context.end]]);}
 observe(tool,result,context={}){
  this.context(context);const data=result?.data&&typeof result.data==='object'?result.data:result,channel=Object.hasOwn(channels,tool)?channels[tool]:null;
  if(!channel||!validRange(data?.start,data?.end)){
   // A different step_id/query spelling does not make the same returned evidence new.
   const key=digest(canonical({tool,data})),fresh=!this.objects.has(key);this.objects.add(key);return {progress:fresh,channel:null,repeated:!fresh,generation:this.generation};
  }
  // Pagination notes/cursors can differ for identical evidence (for example an explicit end at this page's end).
  // Only the returned text or character-format runs can establish changed evidence at identical coordinates.
  const {start,end}=data,span=end-start,key=channel+':'+start+':'+end,hash=digest(canonical(channel==='text'?{text:data.text}:{runs:data.runs,unavailable:data.unavailable})),old=this.pages.get(key);
  // Cheap read checks can miss a same-length external edit. If a real reread returns changed evidence, retain it
  // and stop treating the previous coverage as current; subsequent writes still perform their full native check.
  const evidenceChanged=Boolean(old&&old!==hash);if(evidenceChanged){this.ranges.delete(channel);for(const k of this.pages.keys())if(k.startsWith(channel+':'))this.pages.delete(k);}
  this.pages.set(key,hash);
  const before=this.ranges.get(channel)||[],after=merge(before,start,end),newPositions=total(after)-total(before),overlapPositions=span-newPositions;
  this.ranges.set(channel,after);
  // Sliding a large page by one character is not useful pagination. Disjoint short reads and even a one-position
  // final page remain progress; only heavily overlapping, low-yield windows stop resetting the loop budget.
  const lowYield=newPositions>0&&overlapPositions/span>0.9&&newPositions<256,repeated=span===0?!evidenceChanged:newPositions===0;
  const contiguous=after.find(([a,b])=>a<=start&&b>=end),bound=Number.isInteger(data.totalEnd)?data.totalEnd:context.end;
  const nextUnreadOffset=contiguous&&Number.isInteger(bound)&&contiguous[1]<bound?contiguous[1]:null;
  return {progress:evidenceChanged||newPositions>0&&!lowYield,channel,newPositions,coveredPositions:total(after),overlapPositions,repeated,lowYield,evidenceChanged,generation:this.generation,nextUnreadOffset};
 }
 brief(){return Object.fromEntries([...this.ranges].map(([channel,ranges])=>[channel,{coveredPositions:total(ranges),segments:ranges.length}]));}
}
