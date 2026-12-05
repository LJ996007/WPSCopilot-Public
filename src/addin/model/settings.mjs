// Model profiles, including the API key, are kept by the local service in .local/model-settings.json, because WPS
// can switch between built-in browser engines that each have their own local storage. This add-in's local storage is
// only a cache. Never log or export these profiles.
export const STORAGE_KEY='wpscopilot.models.v1';
export const providers={
 DeepSeek:{label:'DeepSeek',baseUrl:'https://api.deepseek.com/v1',thinking:true},
 OpenAIOfficial:{label:'OpenAI 官方',baseUrl:'https://api.openai.com/v1',thinking:true,api:'responses'},
 // Saved profiles use the key OpenAI for every compatible gateway, so the key stays.
 OpenAI:{label:'OpenAI 兼容接口',baseUrl:'',thinking:false}
};
// Chat Completions: POST {baseUrl}/chat/completions; Responses: POST {baseUrl}/responses. DeepSeek offers only the first.
export const apis={chat:'Chat Completions',responses:'Responses'};
export const efforts={low:'低',medium:'中',high:'高'};
export const apiOptions=provider=>provider==='DeepSeek'?['chat']:Object.keys(apis);
export const modes={chat:'对话',agent:'Agent'};
const clampTimeout=v=>{const n=Number(v);return Number.isFinite(n)?Math.min(600,Math.max(30,Math.round(n))):null;};
export function normalizeProfile(p={}){
 const provider=Object.hasOwn(providers,p.provider)?p.provider:'OpenAI',thinking=providers[provider].thinking&&p.thinking===true;
 return {id:String(p.id||'model-'+Date.now().toString(36)+Math.random().toString(36).slice(2,6)),name:String(p.name||p.model||'未命名模型').trim().slice(0,40),provider,baseUrl:String(p.baseUrl||providers[provider].baseUrl).trim().replace(/\/+$/,''),model:String(p.model||'').trim(),apiKey:String(p.apiKey||'').trim(),thinking,api:apiOptions(provider).includes(p.api)?p.api:providers[provider].api||'chat',effort:Object.hasOwn(efforts,p.effort)?p.effort:'medium',timeoutSec:clampTimeout(p.timeoutSec)??(thinking?300:120)};
}
export function profileProblem(p){
 if(!p)return '未选择模型，请在「模型」设置中添加并选择。';
 if(!/^https?:\/\/[^\s/]+/.test(p.baseUrl))return `模型「${p.name}」的接口地址无效。`;
 if(!p.model)return `模型「${p.name}」未填写模型名称。`;
 if(!p.apiKey)return `模型「${p.name}」未填写密钥。`;
 return '';
}
// The service copy is read and written synchronously so every page sees one state at once; it is loopback-only
// and token-checked. Returns null outside a served page (tests) or when the page has no session token.
export function serviceRemote(doc=globalThis.document){
 const token=doc?.querySelector?.('meta[name=session-token]')?.content;
 if(!token||token.startsWith('__')||typeof XMLHttpRequest==='undefined')return null;
 const call=data=>{const x=new XMLHttpRequest();x.open('POST','/api/model-settings',false);x.setRequestHeader('Content-Type','application/json');x.setRequestHeader('X-Session-Token',token);x.send(JSON.stringify(data));
  let out={};try{out=JSON.parse(x.responseText||'{}');}catch{}if(x.status!==200)throw Error(out.error||'本机服务返回 '+x.status);return out;};
 return {read(){const out=call({action:'get'});return out.disabled?undefined:out.state??null;},write(state){call({action:'set',state});}};
}
const parseState=raw=>{if(!raw||!Array.isArray(raw.profiles))return null;const profiles=raw.profiles.map(normalizeProfile),ids=new Set(profiles.map(p=>p.id));return {version:1,profiles,use:{chat:ids.has(raw.use?.chat)?raw.use.chat:'',agent:ids.has(raw.use?.agent)?raw.use.agent:''},imported:raw.imported===true};};
export class ModelStore{
 constructor(storage=localStorage,remote=serviceRemote()){this.storage=storage;this.remote=remote;this.remoteError='';this.state={version:1,profiles:[],use:{chat:'',agent:''},imported:false};}
 // The service copy wins. When the service has none yet, a cache that holds profiles is uploaded once, so the
 // engine that still has the old settings seeds the shared copy; an empty cache never overwrites anything.
 load(){
  let raw=null;try{raw=JSON.parse(this.storage.getItem(STORAGE_KEY)||'null');}catch{raw=null;}
  const local=parseState(raw);if(local)this.state=local;
  if(!this.remote)return this;
  let shared;try{shared=this.remote.read();}catch(e){this.remoteError='无法读取本机服务中的模型设置：'+e.message+'；暂用插件缓存。';return this;}
  if(shared===undefined)return this;
  const remote=parseState(shared);
  if(remote){this.state=remote;this.cache();}
  else if(local?.profiles.length)this.save();
  return this;
 }
 cache(){try{this.storage.setItem(STORAGE_KEY,JSON.stringify(this.state));}catch{}}
 save(){this.cache();if(!this.remote)return;try{this.remote.write(this.state);this.remoteError='';}catch(e){this.remoteError='已保存在插件缓存，但未能写入本机服务：'+e.message+'。WPS 切换内核后可能看不到这次修改。';}}
 get(id){return this.state.profiles.find(p=>p.id===id)||null;}
 upsert(profile){const p=normalizeProfile(profile),i=this.state.profiles.findIndex(x=>x.id===p.id);if(i<0)this.state.profiles.push(p);else this.state.profiles[i]=p;for(const m of Object.keys(modes))if(!this.state.use[m])this.state.use[m]=p.id;this.save();return p;}
 remove(id){this.state.profiles=this.state.profiles.filter(p=>p.id!==id);for(const m of Object.keys(modes))if(this.state.use[m]===id)this.state.use[m]=this.state.profiles[0]?.id||'';this.save();}
 assign(mode,id){if(!Object.hasOwn(modes,mode)||!this.get(id))throw Error('无效的模型选择');this.state.use[mode]=id;this.save();}
 profileFor(mode){return this.get(this.state.use[mode==='agent'?'agent':'chat']);}
}
