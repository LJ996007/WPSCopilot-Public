import {setMessageContent,installMessageLinks} from './markdown.mjs';

export function conversationSnapshot(record){return {id:record.id,documentName:record.documentName,messages:record.messages.map(m=>({role:m.role,content:m.content,pending:m.pending===true,error:m.error===true,mode:m.mode==='agent'?'agent':'chat'}))};}
export function archivedMessage(message){return message.pending?{...message,content:'关闭前未收到最终结果。请核对文档，历史记录不会自动继续任务。'}:message;}

// Snapshot at each message boundary, serialize requests, and retain failed snapshots for retry.
export class ConversationHistory {
 constructor(api,{disabled=false,onState=()=>{}}={}){this.api=api;this.disabled=disabled;this.onState=onState;this.records=new WeakMap();this.dirty=new Map();this.tail=Promise.resolve();}
 attach(messages,documentName){let record=this.records.get(messages);if(!record){const bytes=new Uint32Array(4);globalThis.crypto.getRandomValues(bytes);record={id:'chat-'+Array.from(bytes,n=>n.toString(36)).join('-'),documentName,messages};this.records.set(messages,record);}return record;}
 save(messages,documentName=''){if(this.disabled||!messages.length)return Promise.resolve();const record=this.attach(messages,documentName);if(documentName)record.documentName=documentName;this.dirty.set(record.id,conversationSnapshot(record));return this.flush();}
 flush(){if(this.disabled)return Promise.resolve();const run=this.tail.then(async()=>{
  if(!this.dirty.size)return;this.onState('saving');
  try{for(const [id,snapshot]of this.dirty){const result=await this.api('/api/chat-history',{action:'put',conversation:snapshot});if(!result.ok)throw Error('历史记录未保存');if(this.dirty.get(id)===snapshot)this.dirty.delete(id);}this.onState('saved');}
  catch(e){this.onState('error',e.message);throw e;}
 });this.tail=run.catch(()=>{});return run;}
 async list(){await this.flush();return this.api('/api/chat-history',{action:'list'});}
 async get(id){await this.flush();return this.api('/api/chat-history',{action:'get',id});}
}

const el=(tag,text)=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;return n;};
export class HistoryUI {
 constructor(root,store,{app,onClose=()=>{}}={}){
  this.root=root;this.store=store;this.onClose=onClose;this.items=[];this.request=0;
  const header=el('header');header.className='settings-header';this.back=el('button','‹ 返回');this.back.onclick=()=>this.detail?this.showList():this.close();this.heading=el('strong','历史会话');header.append(this.back,this.heading);
  this.listView=el('section');this.listView.className='history-list-view';this.search=el('input');this.search.type='search';this.search.placeholder='搜索会话或文档';this.search.setAttribute('aria-label','搜索历史会话');this.search.oninput=()=>this.renderList();this.list=el('div');this.list.className='history-list';this.listView.append(this.search,this.list);
  this.detailView=el('section');this.detailView.className='history-detail';this.detailView.hidden=true;this.detailView.setAttribute('aria-label','历史消息');
  this.status=el('div');this.status.className='history-status';this.status.setAttribute('role','status');root.append(header,this.listView,this.detailView,this.status);
  installMessageLinks(this.detailView,{app,onError:()=>{this.status.textContent='无法打开链接，可复制链接后在浏览器打开。';}});
  root.addEventListener('keydown',e=>{if(e.key==='Escape'){e.preventDefault();e.stopPropagation();this.detail?this.showList():this.close();}});
 }
 async open(){this.root.hidden=false;document.body.classList.add('history-open');this.detail=false;this.showList();this.status.textContent='正在读取…';const request=++this.request;
  try{const result=await this.store.list();if(request!==this.request)return;if(result.disabled)throw Error('测试服务不读取个人历史会话');this.items=result.items;this.renderList();this.status.textContent=result.unreadable?result.unreadable+' 条记录无法读取，原文件已保留':'';}
  catch(e){if(request!==this.request)return;this.showError(e,()=>this.open());}
 }
 showError(e,retry){this.status.replaceChildren(el('span',e.message+' '));const button=el('button','重试');button.onclick=retry;this.status.append(button);}
 close(){++this.request;this.root.hidden=true;document.body.classList.remove('history-open');this.onClose();}
 showList(){++this.request;this.detail=false;this.heading.textContent='历史会话';this.listView.hidden=false;this.detailView.hidden=true;this.status.textContent='';this.search.focus();}
 renderList(){this.list.replaceChildren();const query=this.search.value.trim().toLocaleLowerCase();const rows=this.items.filter(r=>(r.title+' '+r.documentName).toLocaleLowerCase().includes(query));
  if(!rows.length){const empty=el('p',query?'没有匹配的会话':'暂无历史会话。发送消息后会自动保存到本机。');empty.className='history-empty';this.list.append(empty);return;}
  for(const row of rows){const button=el('button');button.className='history-row';const title=el('span',row.title);title.className='history-title';const meta=el('span',[row.documentName,new Date(row.updatedAt).toLocaleString('zh-CN',{month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit'}),row.messageCount+' 条消息'].filter(Boolean).join(' · '));meta.className='history-meta';button.title=row.title;button.append(title,meta);button.onclick=()=>this.showDetail(row);this.list.append(button);}
 }
 async showDetail(row){const request=++this.request;this.status.textContent='正在读取…';
  try{const result=await this.store.get(row.id);if(request!==this.request)return;this.detail=true;this.heading.textContent='会话记录';this.listView.hidden=true;this.detailView.hidden=false;this.detailView.replaceChildren();
   const title=el('h2',row.title);this.detailView.append(title);
   for(const raw of result.conversation.messages){const message=archivedMessage(raw),box=el('div');box.className='message '+(message.role==='user'?'user':'')+(message.error?' error':'');const label=el('span',message.role==='user'?'你':message.mode==='agent'?'Agent':'WPSCopilot');label.className='label';const content=el('div');content.className='message-content';setMessageContent(content,message.content,message.role);
    // Historical paragraph references are text, never live document targets.
    for(const link of content.querySelectorAll('a.cite-link'))link.replaceWith(el('span',link.textContent));box.append(label,content);this.detailView.append(box);
   }this.status.textContent='';this.detailView.scrollTop=0;this.back.focus();
  }catch(e){if(request===this.request)this.showError(e,()=>this.showDetail(row));}
 }
}
