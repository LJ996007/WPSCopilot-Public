import {profileProblem} from './settings.mjs';
// Calls the configured model directly from the add-in: OpenAI-compatible Chat Completions, or the OpenAI Responses API.
// Loopback gateways go through the local service relay.
// Reasoning models (o-series, GPT-5 family) accept only their default temperature.
const REASONING_MODEL=/^(o\d|gpt-5)/i;
// Models that rejected temperature in this page; one rejected request is enough, later calls skip it.
const noTemperature=new Set();
const temperatureKey=profile=>profile.baseUrl+'|'+profile.model;
export function sendsTemperature(profile){
 if(profile.thinking)return false;
 return !REASONING_MODEL.test(profile.model)&&!noTemperature.has(temperatureKey(profile));
}
// Chat Completions messages without host-only fields (reasoning items belong to the Responses route).
const chatMessage=({reasoning_items,...m})=>m;
export function buildPayload(profile,data){
 if(profile.api==='responses')return buildResponsesPayload(profile,data);
 const payload={model:profile.model,messages:data.messages.map(chatMessage),stream:false};
 // DeepSeek thinking mode ignores temperature, so only send it when thinking is off.
 if(profile.provider==='DeepSeek')payload.thinking={type:profile.thinking?'enabled':'disabled'};
 if(profile.provider==='OpenAIOfficial'&&profile.thinking)payload.reasoning_effort=profile.effort;
 if(sendsTemperature(profile))payload.temperature=0.2;
 if(data.tools?.length)payload.tools=data.tools;
 return payload;
}
// Chat transcript -> Responses input items. Encrypted reasoning items from earlier replies go back unchanged, so a
// reasoning model keeps its reasoning between tool calls; nothing is stored at OpenAI (store:false).
export function responsesInput(messages){
 const input=[];
 for(const m of messages){
  if(m.role==='tool'){input.push({type:'function_call_output',call_id:m.tool_call_id,output:String(m.content??'')});continue;}
  if(m.role==='assistant'){
   for(const item of m.reasoning_items||[])input.push(item);
   if(m.content)input.push({role:'assistant',content:String(m.content)});
   for(const c of m.tool_calls||[])input.push({type:'function_call',call_id:c.id,name:c.function.name,arguments:c.function.arguments??''});
   continue;
  }
  input.push({role:m.role,content:m.content??''});
 }
 return input;
}
export function buildResponsesPayload(profile,data){
 const payload={model:profile.model,input:responsesInput(data.messages),store:false,stream:false};
 if(profile.thinking){payload.reasoning={effort:profile.effort};payload.include=['reasoning.encrypted_content'];}
 if(sendsTemperature(profile))payload.temperature=0.2;
 // Strict function schemas would require every property; the host validates arguments itself.
 if(data.tools?.length)payload.tools=data.tools.map(({function:f})=>({type:'function',name:f.name,description:f.description,parameters:f.parameters,strict:false}));
 return payload;
}
// Responses result -> the Chat Completions message shape the agent loop reads.
export function responsesMessage(result,profile){
 const output=Array.isArray(result?.output)?result.output:null;if(!output)throw Error('模型没有返回有效消息');
 const text=[],calls=[],reasoning=[];
 for(const item of output){
  if(item.type==='message')for(const part of item.content||[]){if(part.type==='output_text')text.push(part.text);else if(part.type==='refusal')text.push(part.refusal);}
  else if(item.type==='function_call')calls.push({id:item.call_id,type:'function',function:{name:item.name,arguments:item.arguments??''}});
  else if(item.type==='reasoning'&&item.encrypted_content)reasoning.push(item);
 }
 const u=result.usage,usage=u?{...u,prompt_tokens:u.input_tokens,completion_tokens:u.output_tokens,prompt_tokens_details:{cached_tokens:u.input_tokens_details?.cached_tokens||0},completion_tokens_details:{reasoning_tokens:u.output_tokens_details?.reasoning_tokens||0}}:null;
 const finish_reason=result.status==='incomplete'?(result.incomplete_details?.reason==='max_output_tokens'?'length':result.incomplete_details?.reason||'incomplete'):calls.length?'tool_calls':'stop';
 return {role:'assistant',content:text.join('')||null,...calls.length?{tool_calls:calls}:{},...reasoning.length?{reasoning_items:reasoning}:{},usage,model:result.model||profile.model,finish_reason};
}
// Local gateways (magpie etc.) usually lack CORS, so loopback addresses go through the local service relay.
export function isLoopback(baseUrl){try{return ['127.0.0.1','localhost','[::1]'].includes(new URL(baseUrl).hostname.toLowerCase());}catch{return false;}}
const rejectsTemperature=(status,detail)=>status===400&&/temperature/i.test(detail);
export async function requestModel(profile,data,signal,{fetch:fetchImpl=fetch,relayToken}={}){
 // Configuration problems are permanent: retrying the same request cannot fix them.
 const problem=profileProblem(profile);if(problem)throw Object.assign(Error(problem),{permanent:true});
 // Paused Agent tasks keep every tool/result pair and full read result across resumes. Their total
 // message count can exceed a single run's budget; do not permanently block a valid continuation.
 if(!Array.isArray(data.messages)||data.messages.some(m=>!m||typeof m!=='object'||Array.isArray(m)||typeof m.role!=='string'))throw Object.assign(Error('对话消息格式无效。'),{permanent:true});
 if(signal?.aborted)throw new DOMException('已取消','AbortError');
 const controller=new AbortController();let timedOut=false;
 const timer=setTimeout(()=>{timedOut=true;controller.abort();},profile.timeoutSec*1000),cancel=()=>controller.abort();
 signal?.addEventListener('abort',cancel,{once:true});
 const path=profile.api==='responses'?'responses':'chat/completions',relay=relayToken&&isLoopback(profile.baseUrl);
 const send=payload=>relay?fetchImpl('/api/local-model',{method:'POST',headers:{'Content-Type':'application/json','X-Session-Token':relayToken},body:JSON.stringify({baseUrl:profile.baseUrl,apiKey:profile.apiKey,timeoutSec:profile.timeoutSec,path,payload}),signal:controller.signal})
  :fetchImpl(profile.baseUrl+'/'+path,{method:'POST',headers:{Authorization:'Bearer '+profile.apiKey,'Content-Type':'application/json'},body:JSON.stringify(payload),signal:controller.signal});
 try{
  let response,result=null,detail='';
  for(let attempt=0;;attempt++){
   const payload=buildPayload(profile,data);
   try{response=await send(payload);}
   catch(e){if(timedOut)throw Error(`模型请求超时（${profile.timeoutSec}秒）`);if(signal?.aborted)throw new DOMException('已取消','AbortError');throw Error('无法连接模型服务（服务未启动，或该服务不允许插件页面跨域访问）：'+(e.message||'网络错误'));}
   result=null;try{result=await response.json();}catch(e){if(e.name==='AbortError')throw e;result=null;}
   if(controller.signal.aborted)throw new DOMException('已取消','AbortError');
   if(response.ok)break;
   detail=String(result?.error?.message||(typeof result?.error==='string'?result.error:'')).slice(0,200);
   // A rejected temperature means the request was refused before any model work: resend once without it.
   if(attempt===0&&'temperature' in payload&&rejectsTemperature(response.status,detail)){noTemperature.add(temperatureKey(profile));continue;}
   const header=response.headers?.get?.('retry-after'),wait=typeof header==='string'&&header.trim()!==''?Number(header):NaN;throw Object.assign(Error(`模型服务返回 HTTP ${response.status}${detail?'：'+detail:''}`),{status:response.status,...Number.isFinite(wait)&&wait>=0?{retryAfter:wait}:{}});
  }
  if(profile.api==='responses')return responsesMessage(result,profile);
  const choice=result?.choices?.[0];if(!choice?.message)throw Error('模型没有返回有效消息');
  return {...choice.message,usage:result.usage||null,model:result.model||profile.model,finish_reason:choice.finish_reason||null};
 }catch(e){if(timedOut&&e.name==='AbortError')throw Error(`模型请求超时（${profile.timeoutSec}秒）`);throw e;}
 finally{clearTimeout(timer);signal?.removeEventListener('abort',cancel);}
}
export const completeWith=(store,transport)=>(data,signal)=>requestModel(store.profileFor(data.mode),data,signal,transport);
