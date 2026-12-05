import {readFile,writeFile,rename,mkdir,readdir} from 'node:fs/promises';
import path from 'node:path';

const validId=id=>typeof id==='string'&&/^chat-[a-z0-9-]{12,80}$/.test(id);
const field=(v,max)=>{if(typeof v!=='string'||v.length>max)throw Error('历史会话格式无效');return v;};
export function cleanConversation(value){
 if(!value||!validId(value.id)||!Array.isArray(value.messages)||!value.messages.length||value.messages.length>2000)throw Error('历史会话格式无效');
 const messages=value.messages.map(m=>{
  if(!m||!['user','assistant'].includes(m.role))throw Error('历史消息格式无效');
  return {role:m.role,content:field(m.content,1000000),pending:m.pending===true,error:m.error===true,mode:m.mode==='agent'?'agent':'chat'};
 });
 const clean={version:1,id:value.id,documentName:field(value.documentName||'',500),messages};
 if(Buffer.byteLength(JSON.stringify(clean))>1800000)throw Error('本次会话过长，历史保存失败；请保留当前内容并新建对话');
 return clean;
}
const summary=r=>({id:r.id,title:r.messages.find(m=>m.role==='user')?.content.replace(/\s+/g,' ').slice(0,80)||'会话',documentName:r.documentName,createdAt:r.createdAt,updatedAt:r.updatedAt,messageCount:r.messages.length,pending:r.messages.some(m=>m.pending)});

// Only display messages are persisted. No WPS object, frozen scope, model settings, tool transcript or replay state.
// Individual atomic files avoid rewriting every conversation and preserve other panes' records.
export function createChatHistory(folder){
 let tail=Promise.resolve();
 const serial=fn=>{const result=tail.then(fn);tail=result.catch(()=>{});return result;};
 const filename=id=>{if(!validId(id))throw Error('历史会话编号无效');return path.join(folder,id+'.json');};
 async function read(id){const raw=JSON.parse(await readFile(filename(id),'utf8')),clean=cleanConversation(raw);return {...clean,createdAt:raw.createdAt,updatedAt:raw.updatedAt};}
 return {
  put(value){const clean=cleanConversation(value);return serial(async()=>{
   await mkdir(folder,{recursive:true});let previous;
   try{previous=await read(clean.id);}catch(e){if(e.code!=='ENOENT')throw Error('原历史记录无法读取，未覆盖');}
   const now=new Date().toISOString(),record={...clean,createdAt:previous?.createdAt||now,updatedAt:now};
   const file=filename(clean.id),tmp=file+'.tmp';await writeFile(tmp,JSON.stringify(record),'utf8');await rename(tmp,file);
   return {ok:true,item:summary(record)};
  });},
  get(id){return serial(async()=>({ok:true,conversation:await read(id)}));},
  list(){return serial(async()=>{
   let files;try{files=await readdir(folder);}catch(e){if(e.code==='ENOENT')return {ok:true,items:[],unreadable:0};throw e;}
   const items=[];let unreadable=0;
   for(const file of files){if(!file.endsWith('.json')||!validId(file.slice(0,-5)))continue;try{items.push(summary(await read(file.slice(0,-5))));}catch{unreadable++;}}
   items.sort((a,b)=>b.updatedAt.localeCompare(a.updatedAt)||a.id.localeCompare(b.id));return {ok:true,items,unreadable};
  });}
 };
}
