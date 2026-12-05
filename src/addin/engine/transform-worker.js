// Sandbox for transform_paragraphs. A dedicated worker served with its own policy (default-src 'none';
// script-src 'unsafe-eval'): no network, no imports, no storage, no DOM and no WPS objects. It receives paragraph
// texts and the model's function, runs the samples and every paragraph once, and returns strings only. The page
// ignores any message without its nonce and checks every result again; nothing here can reach a document.
'use strict';
(function(scope){
 const send=scope.postMessage.bind(scope),deny=function(){throw new Error('沙箱内不能联网、加载代码、访问存储或发消息');};
 for(const name of ['fetch','XMLHttpRequest','WebSocket','EventSource','importScripts','indexedDB','caches','Worker','SharedWorker','BroadcastChannel','postMessage','close','navigator']){
  try{Object.defineProperty(scope,name,{value:deny,writable:false,configurable:false});}catch(e){}
 }
 const message=e=>String(e&&e.message||e).slice(0,300);
 // The code may be a whole function (an arrow or function expression) or a function body that returns the text.
 function compile(code){
  try{const fn=new Function('"use strict";return ('+code+'\n);')();if(typeof fn==='function')return fn;}catch(e){}
  return new Function('text','index','"use strict";\n'+code);
 }
 scope.onmessage=function(event){
  const data=event.data||{},nonce=data.nonce;scope.onmessage=null;
  let fn;try{fn=compile(String(data.code));}catch(e){send({nonce,ok:false,kind:'syntax',error:message(e)});return;}
  const samples=[],results=[];
  for(const sample of data.samples||[]){
   try{const value=fn(sample.input,sample.index);samples.push(typeof value==='string'?{value}:{error:'返回的不是文字'});}catch(e){samples.push({error:message(e)});}
  }
  const texts=data.texts||[];
  for(let i=0;i<texts.length;i++){
   let value;try{value=fn(texts[i],i);}catch(e){send({nonce,ok:false,kind:'runtime',index:i,error:message(e),samples});return;}
   if(typeof value!=='string'){send({nonce,ok:false,kind:'type',index:i,error:'返回的不是文字（函数要返回改后的整段文字）',samples});return;}
   results.push(value);
  }
  send({nonce,ok:true,samples,results});
 };
})(self);
