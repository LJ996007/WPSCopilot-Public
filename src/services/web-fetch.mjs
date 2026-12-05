import {lookup} from 'node:dns/promises';
import https from 'node:https';
import http from 'node:http';
import {isIP} from 'node:net';
import {publicWebUrl} from '../addin/recovery/web.mjs';
const error=(message,code)=>Object.assign(Error(message),{code});
export function publicAddress(ip){
 if(isIP(ip)===4){const [a,b]=ip.split('.').map(Number);return !(a===0||a===10||a===127||a>=224||a===169&&b===254||a===172&&b>=16&&b<=31||a===192&&(b===168||b===0)||a===100&&b>=64&&b<=127||a===198&&(b===18||b===19||b===51)||a===203&&b===0);}
 // Only global unicast, excluding documentation; IPv4-mapped and transition ranges do not qualify.
 return isIP(ip)===6&&/^[23][0-9a-f]{3}:/i.test(ip)&&!/^2002:/i.test(ip)&&!/^2001:(?:0*0:|0*db8:)/i.test(ip);
}
export async function directWebFetch(value,{signal,resolve=lookup,request}={}){
 signal??=AbortSignal.timeout(20000);
 let url=value;for(let redirects=0;redirects<4;redirects++){
  url=publicWebUrl(url);if(!url)throw error('仅支持公开网页地址。','source_denied');const u=new URL(url);
  signal.throwIfAborted();
  const records=await new Promise((done,fail)=>{const stop=()=>fail(signal.reason);signal.addEventListener('abort',stop,{once:true});Promise.resolve().then(()=>resolve(u.hostname,{all:true,verbatim:true})).then(done,fail).finally(()=>signal.removeEventListener('abort',stop));});signal.throwIfAborted();
  if(!records.length||records.some(x=>!publicAddress(x.address)))throw error('网页地址不是公开网络来源。','source_denied');
  const result=await new Promise((resolve,reject)=>{
   const req=(request||(u.protocol==='https:'?https.request:http.request))(u,{method:'GET',signal,headers:{'User-Agent':'WPSCopilot-WebSearch/1.0','Accept':'text/html,text/plain','Accept-Encoding':'identity'},lookup:(_host,opts,cb)=>opts.all?cb(null,[records[0]]):cb(null,records[0].address,records[0].family)},res=>{
    const status=res.statusCode;if([301,302,303,307,308].includes(status)){res.resume();return resolve({redirect:res.headers.location});}
    if(status!==200){res.resume();return reject(error('来源网页暂不可读取。','source_http'));}
    if(!/text\/(html|plain)/i.test(res.headers['content-type']||'')){res.resume();return reject(error('此来源不是可读取的HTML或文本页面。','source_format'));}
    let size=0;const chunks=[];res.on('data',chunk=>{size+=chunk.length;if(size>1500000)res.destroy(error('网页超过读取上限。','source_size'));else chunks.push(chunk);});res.on('error',reject);res.on('end',()=>resolve({bytes:Buffer.concat(chunks),type:res.headers['content-type']}));
   });req.setTimeout(15000,()=>req.destroy(error('网页读取超时。','source_timeout')));req.on('error',reject);req.end();
  });
  if(result.redirect){url=new URL(result.redirect,url).href;continue;}
  if(!result.bytes)throw error('网页重定向缺少地址。','source_redirect');
  const charset=/charset\s*=\s*["']?([\w-]+)/i.exec(result.type+' '+result.bytes.subarray(0,4096).toString('ascii'))?.[1]||'utf-8';
  return {url,html:new TextDecoder(/^(gbk|gb2312|gb18030)$/i.test(charset)?'gb18030':'utf-8').decode(result.bytes)};
 }throw error('网页重定向次数过多。','source_redirect');
}
