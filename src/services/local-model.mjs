// Loopback-only relay for local model gateways that do not answer CORS preflight.
// Never log or persist the request: it carries the API key and document text.
const loopbackHosts=new Set(['127.0.0.1','localhost','[::1]']);
// Only the two model endpoints are relayed: Chat Completions and Responses.
const paths=new Set(['chat/completions','responses']);
export function loopbackTarget(baseUrl,ownPort,path='chat/completions'){
 if(!paths.has(path))throw Error('本机通道只转发模型接口');
 let url;try{url=new URL(String(baseUrl||'').replace(/\/+$/,'')+'/'+path);}catch{throw Error('本机模型地址无效');}
 if(!['http:','https:'].includes(url.protocol)||!loopbackHosts.has(url.hostname.toLowerCase()))throw Error('本机通道只转发到 127.0.0.1 或 localhost');
 if(url.username||url.password)throw Error('本机模型地址不能包含账号信息');
 const port=Number(url.port||(url.protocol==='https:'?443:80));if(port===Number(ownPort))throw Error('不能转发到 WPSCopilot 自身');
 return url.href;
}
export async function relayLocalModel(data,{ownPort,signal,fetchImpl=fetch}){
 const path=data.path??'chat/completions',target=loopbackTarget(data.baseUrl,ownPort,path);
 if(!data.payload||typeof data.payload!=='object'||!Array.isArray(path==='responses'?data.payload.input:data.payload.messages))throw Error('模型请求格式无效');
 const timeoutSec=Math.min(600,Math.max(30,Number(data.timeoutSec)||120)),controller=new AbortController(),timer=setTimeout(()=>controller.abort(),timeoutSec*1000),cancel=()=>controller.abort();
 signal?.addEventListener('abort',cancel,{once:true});
 try{
  const response=await fetchImpl(target,{method:'POST',headers:{Authorization:'Bearer '+String(data.apiKey||''),'Content-Type':'application/json'},body:JSON.stringify(data.payload),signal:controller.signal,redirect:'error'});
  return {status:response.status,body:await response.text()};
 }catch(e){return {status:502,body:JSON.stringify({error:{message:controller.signal.aborted?'本机模型服务超时或已取消':'无法连接本机模型服务：'+(e.cause?.code||e.message)}})};}
 finally{clearTimeout(timer);signal?.removeEventListener('abort',cancel);}
}
