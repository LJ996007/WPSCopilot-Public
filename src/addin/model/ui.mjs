import {providers,modes,apis,efforts,apiOptions,normalizeProfile,profileProblem} from './settings.mjs';
import {requestModel} from './client.mjs';
const el=(tag,props={},...children)=>{const n=Object.assign(document.createElement(tag),props);n.append(...children.filter(c=>c!=null));return n;};
export class ModelUI{
 constructor(root,store,{onChange=()=>{},request=requestModel,embedded=false}={}){this.root=root;this.embedded=embedded;this.store=store;this.onChange=onChange;this.request=request;}
 summary(p){return p?p.name+' · '+p.model+(p.api==='responses'?' · Responses':'')+(providers[p.provider].thinking?(p.thinking?' · 思考'+(p.provider==='OpenAIOfficial'?efforts[p.effort]:''):' · 不思考'):''):'未设置模型';}
 render(){
  const {profiles,use}=this.store.state,box=el('div',{className:'manual-form model-settings'});
  if(!this.embedded)box.append(el('div',{className:'manual-form-title'},el('strong',{textContent:'模型设置'}),el('button',{textContent:'关闭',onclick:()=>this.toggle(false)})));
  box.append(el('small',{textContent:this.store.remoteError||''}));
  for(const [mode,label] of Object.entries(modes)){
   const select=el('select',{'aria-label':label+'使用的模型',disabled:!profiles.length},...profiles.map(p=>el('option',{value:p.id,textContent:p.name,selected:p.id===use[mode]})));
   if(!profiles.length)select.append(el('option',{textContent:'请先添加模型'}));
   select.onchange=()=>{this.store.assign(mode,select.value);this.changed();};
   box.append(el('label',{className:'model-use'},label+'使用 ',select));
  }
  const list=el('div',{className:'model-list'});
  for(const p of profiles){const problem=profileProblem(p);list.append(el('div',{className:'model-row'},el('span',{textContent:this.summary(p)+(problem?' · 未完成':''),title:problem||p.baseUrl}),el('button',{textContent:'编辑',onclick:()=>this.edit(p)}),el('button',{textContent:'删除',onclick:e=>{if(e.target.dataset.armed){this.store.remove(p.id);this.changed();}else{e.target.dataset.armed='1';e.target.textContent='确认删除';}}})));}
  box.append(list,el('button',{className:'primary',textContent:'添加模型',onclick:()=>this.edit()}));
  this.form=el('div');box.append(this.form);this.root.replaceChildren(box);
 }
 edit(existing){
  const p=normalizeProfile(existing||{provider:'DeepSeek'}),f=el('fieldset',{},el('legend',{textContent:existing?'编辑模型':'添加模型'}));
  const field=(label,input,hint)=>{f.append(el('label',{className:'model-field'},el('span',{textContent:label}),input,hint&&el('small',{textContent:hint})));return input;};
  const name=field('名称',el('input',{value:p.name==='未命名模型'?'':p.name,placeholder:'例如 DeepSeek 思考'}));
  const provider=field('服务商',el('select',{},...Object.entries(providers).map(([k,v])=>el('option',{value:k,textContent:v.label,selected:k===p.provider}))));
  const baseUrl=field('接口地址',el('input',{value:p.baseUrl,placeholder:'https://…/v1'}),'填到 /v1 为止，插件按接口类型自动加 /chat/completions 或 /responses；本机地址（127.0.0.1/localhost）经本地服务转发');
  const api=field('接口类型',el('select',{},...Object.entries(apis).map(([k,v])=>el('option',{value:k,textContent:v,selected:k===p.api}))),'Responses 是 OpenAI 新接口，推理模型连续调用工具时保留思考内容；兼容服务大多只支持 Chat Completions');
  const model=field('模型名称',el('input',{value:p.model,placeholder:'例如 deepseek-flash、gpt-5'}));
  const key=field('密钥',el('input',{type:'password',value:p.apiKey,autocomplete:'off'}));
  const thinking=el('input',{type:'checkbox',checked:p.thinking}),thinkingHint=el('small');
  const effort=el('select',{'aria-label':'推理强度'},...Object.entries(efforts).map(([k,v])=>el('option',{value:k,textContent:v,selected:k===p.effort}))),effortRow=el('label',{className:'model-field'},el('span',{textContent:'推理强度'}),effort);
  f.append(el('label',{className:'model-check'},thinking,' 开启思考模式'),thinkingHint,effortRow);
  const timeout=field('单次超时（秒）',el('input',{type:'number',min:30,max:600,value:p.timeoutSec}),'30–600 秒；开启思考建议 300 秒');
  const syncProvider=()=>{const info=providers[provider.value],official=provider.value==='OpenAIOfficial',allowed=apiOptions(provider.value);thinking.disabled=!info.thinking;if(!info.thinking)thinking.checked=false;
   for(const o of api.options)o.disabled=!allowed.includes(o.value);if(!allowed.includes(api.value))api.value=allowed[0];api.disabled=allowed.length<2;
   effortRow.hidden=!(official&&thinking.checked);
   thinkingHint.textContent=official?'用于 o 系列、GPT-5 等推理模型：按所选强度推理，不发送温度；普通模型不要勾选。':info.thinking?'思考更准确但更慢，适合 Agent 修改和全文审核。':'该服务商的思考参数尚未适配，按普通模式调用。';};
  let lastDefault=providers[p.provider].baseUrl;
  provider.onchange=()=>{if(!baseUrl.value.trim()||baseUrl.value.trim()===lastDefault)baseUrl.value=providers[provider.value].baseUrl;lastDefault=providers[provider.value].baseUrl;api.value=providers[provider.value].api||'chat';syncProvider();};
  thinking.onchange=()=>{if(thinking.checked&&Number(timeout.value)<300)timeout.value=300;syncProvider();};
  syncProvider();
  const read=()=>normalizeProfile({id:p.id,name:name.value||model.value,provider:provider.value,baseUrl:baseUrl.value,model:model.value,apiKey:key.value,thinking:thinking.checked,api:api.value,effort:effort.value,timeoutSec:timeout.value});
  const status=el('small',{className:'model-status',role:'status'});
  const test=el('button',{textContent:'测试连接'});
  test.onclick=async()=>{const draft=read(),problem=profileProblem(draft);if(problem){status.textContent=problem;return;}test.disabled=true;status.textContent='正在连接…';const started=Date.now();
   try{const r=await this.request(draft,{messages:[{role:'user',content:'连接测试，请只回复：已连接'}]});const reasoning=r.usage?.completion_tokens_details?.reasoning_tokens||0;status.textContent=`已连接 · ${r.model} · ${((Date.now()-started)/1000).toFixed(1)}秒`+(draft.thinking?` · 思考 ${reasoning||(r.reasoning_content?'有':'0')} tokens`:'')+' · 回复：'+String(r.content||'').slice(0,40);}
   catch(e){status.textContent='连接失败：'+e.message;}finally{test.disabled=false;}};
  const save=el('button',{className:'primary',textContent:'保存',onclick:()=>{const draft=read(),problem=profileProblem(draft);this.store.upsert(draft);this.changed();const note=this.root.querySelector('.model-settings small');if(this.store.remoteError)note.textContent=this.store.remoteError;else if(problem)note.textContent='已保存，但'+problem;}});
  f.append(el('div',{className:'model-actions'},save,test,el('button',{textContent:'取消',onclick:()=>this.form.replaceChildren()})),status);
  this.form.replaceChildren(f);name.focus();
 }
 changed(){this.render();this.onChange();}
 toggle(show=this.root.hidden){this.root.hidden=!show;if(show)this.render();}
}
