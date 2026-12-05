import {analyzeProcess,LESSONS,lessonRecords} from './process.mjs';
import {setPersonalRules,setLessons} from '../prompts/personal.mjs';
import {timingText} from '../recovery/timing.mjs';

// Settings → 规则 (personal rules and learned lessons) and the process card shown after each turn.
// Rules and lessons live in .local through the local service; localStorage only caches the rules for the
// other WPS browser engine. The test service never reads or writes either, so native runs stay reproducible.
const RULES_CACHE='wpscopilot.personalRules';
const el=(tag,text,cls)=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;};
export class LearningUI{
 constructor({api,$,onStatus}){this.api=api;this.$=$;this.status=onStatus;this.lessons=[];this.disabled=false;this.log=null;}
 async init(){
  const $=this.$;$('rules-text').oninput=()=>this.count();$('rules-save').onclick=()=>this.saveRules();$('lessons-clear').onclick=()=>this.changeLessons({action:'clear'});
  let state=null;
  try{const out=await this.api('/api/personal-rules',{action:'get'});if(out.disabled)this.disabled=true;else{state=out.state;try{localStorage.setItem(RULES_CACHE,JSON.stringify(state));}catch{}}}
  catch{try{state=JSON.parse(localStorage.getItem(RULES_CACHE)||'null');}catch{}}
  this.showRules(state);
  try{const out=await this.api('/api/agent-lessons',{action:'get'});this.showLessons(out.lessons||[]);}catch{this.showLessons([]);}
  if(this.disabled){$('rules-save').disabled=true;$('lessons-clear').disabled=true;$('rules-count').textContent='测试服务不读取也不保存个人规则';}
  return this;
 }
 count(){this.$('rules-count').textContent=`${this.$('rules-text').value.length}/6000`;}
 showRules(state){this.$('rules-text').value=state?.text||'';this.$('rules-enabled').checked=state?.enabled!==false;this.count();setPersonalRules(this.disabled?null:state);}
 async saveRules(){
  try{const out=await this.api('/api/personal-rules',{action:'set',state:{text:this.$('rules-text').value,enabled:this.$('rules-enabled').checked}});
   if(out.disabled){this.status('测试服务不保存个人规则');return;}
   this.showRules(out.state);try{localStorage.setItem(RULES_CACHE,JSON.stringify(out.state));}catch{}
   this.status(!out.state.text?'个人规则已清空':out.state.enabled?'个人规则已保存，下一条消息起生效':'个人规则已保存，当前未启用');}
  catch(e){this.status('个人规则保存失败：'+e.message);}
 }
 showLessons(lessons){
  this.lessons=lessonRecords(lessons);setLessons(this.disabled?[]:this.lessons);const list=this.$('lessons-list');list.textContent='';
  for(const x of [...this.lessons].sort((a,b)=>b.count-a.count)){const li=el('li'),text=el('span',LESSONS[x.id].text),meta=el('small',`${x.count}次`),remove=el('button','删除');
   remove.onclick=()=>this.changeLessons({action:'remove',id:x.id});li.append(text,meta,remove);list.append(li);}
  this.$('lessons-count').textContent=this.lessons.length?`共${this.lessons.length}条经验`:'';
 }
 async changeLessons(data){try{const out=await this.api('/api/agent-lessons',data);this.showLessons(out.lessons||[]);this.status(data.action==='clear'?'执行经验已清空':'已删除该条经验');}catch(e){this.status('执行经验修改失败：'+e.message);}}
 // One log per turn; the agent loop reports turn_context and one tool event per call. Turns that run side by side
 // (an Agent task and a chat question) each keep the log begin returned.
 begin(mode){return this.log={mode,events:[],started:Date.now()};}
 event(e,log=this.log){if(log&&e?.type==='timing')log.timing=e.timing;if(log&&e?.type==='finished')log.outcomeStatus=e.status;if(log&&e?.type==='paused')log.outcomeStatus='paused';if(log&&(e?.type==='tool'||e?.type==='turn_context'))log.events.push(e);}
 async finish(answer,log=this.log){
  if(log===this.log)this.log=null;if(!log||!answer?.parentElement)return;
  const ctx=log.events.find(e=>e.type==='turn_context'),tools=log.events.filter(e=>e.type==='tool');if(!tools.length&&!log.timing)return;
  const report=analyzeProcess({tools,rounds:Math.max(0,...tools.map(t=>t.round||0)),ms:log.timing?.activeMs??Date.now()-log.started,selectionShown:ctx?.selectionShown===true,related:ctx?.related||[],outcomeStatus:log.outcomeStatus});
  report.timing=log.timing;if(!report.findings.length&&!report.slow&&!report.timing)return;
  let recorded=null;if(report.findings.length&&!this.disabled){try{recorded=await this.api('/api/agent-lessons',{action:'record',ids:report.findings.map(f=>f.id)});this.showLessons(recorded.lessons||[]);}catch{}}
  answer.parentElement.append(processCard(report,recorded,this.disabled));
 }
}
function processCard(report,recorded,disabled){
 const card=el('details',undefined,'process-report'),seconds=Math.round(report.ms/1000);
 card.append(el('summary',`过程分析：${report.rounds}轮 · ${report.calls}次调用 · ${seconds}秒${report.findings.length?` · 发现${report.findings.length}处绕路`:''}`));
 if(report.timing)card.append(el('p',timingText(report.timing)));
 const list=el('ul');
 for(const f of report.findings){
  const li=el('li'),count=recorded?.lessons?.find(x=>x.id===f.id)?.count,isNew=recorded?.added?.includes(f.id);
  li.append(el('strong','绕路：'),f.detail+'。',el('strong',isNew?' 记录经验：':' 已有经验：'),f.skill,
   isNew?'（后续任务按适用场景提示）':count?`（第${count}次出现，将更早提示；持续出现需要修复底层逻辑）`:disabled?'（测试服务不记录经验）':'（经验未能保存）');
  list.append(li);
 }
 if(!report.findings.length&&!report.timing)list.append(el('li','没有发现已知的绕路类型。'));
 card.append(list);if(recorded?.added?.length)card.open=true;return card;
}
