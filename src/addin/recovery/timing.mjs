// Passive wall-clock accounting. It never changes budgets, tool results or evidence.
// Resumes carry totals only: time while a task is paused or queued is not processing time.
export const monotonicNow=()=>globalThis.performance?.now?.()??Date.now();
const keys=['executionMs','reviewEvidenceMs','reviewModelMs','waitingMs'];
export class PhaseTiming{
 constructor(previous,{now=monotonicNow,started=now()}={}){
  this.now=now;this.at=started;this.current='executionMs';this.stopped=false;
  this.totals=Object.fromEntries(keys.map(k=>[k,previous?.[k]||0]));
  this.reviewRounds=previous?.reviewRounds||0;this.reviewModelCalls=previous?.reviewModelCalls||0;this.runs=(previous?.runs||0)+1;
 }
 phase(key){if(this.stopped)return;if(!keys.includes(key))throw Error('Unknown timing phase');const at=this.now();this.totals[this.current]+=Math.max(0,at-this.at);this.at=at;this.current=key;}
 async wait(fn){const previous=this.current;this.phase('waitingMs');try{return await fn();}finally{this.phase(previous);}}
 finish(){if(!this.stopped){this.phase(this.current);this.stopped=true;}const t={...this.totals};return {...t,activeMs:t.executionMs+t.reviewEvidenceMs+t.reviewModelMs,totalMs:keys.reduce((n,k)=>n+t[k],0),reviewRounds:this.reviewRounds,reviewModelCalls:this.reviewModelCalls,runs:this.runs};}
}
export function timingText(t){const sec=n=>(n/1000).toFixed(2)+'秒';return `分阶段耗时 · 执行 ${sec(t.executionMs)} · 验收取证 ${sec(t.reviewEvidenceMs)} · 验收模型 ${sec(t.reviewModelMs)}${t.waitingMs?` · 等待确认 ${sec(t.waitingMs)}`:''} · ${t.reviewRounds}轮验收${t.runs>1?`（累计${t.runs}次运行）`:''}`;}
