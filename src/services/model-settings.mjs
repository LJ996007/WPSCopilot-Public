import {readFile,writeFile,rename,mkdir} from 'node:fs/promises';
import path from 'node:path';
import {providers,apiOptions,efforts} from '../addin/model/settings.mjs';

// The add-in's model profiles, including API keys, shared across WPS browser engines.
// Kept only in .local; callers must never log, report or return these contents anywhere else.
const text=(v,max)=>{if(typeof v!=='string'||v.length>max)throw Error('模型设置格式无效');return v;};
export function validModelState(state){
 if(!state||typeof state!=='object'||!Array.isArray(state.profiles)||state.profiles.length>20)throw Error('模型设置格式无效');
 const profiles=state.profiles.map(p=>{
  if(!p||typeof p!=='object')throw Error('模型设置格式无效');
  const timeoutSec=Number(p.timeoutSec);if(!Number.isFinite(timeoutSec)||timeoutSec<30||timeoutSec>600)throw Error('模型设置格式无效');
  if(!Object.hasOwn(providers,p.provider))throw Error('模型设置格式无效');
  const api=p.api??providers[p.provider].api??'chat',effort=p.effort??'medium';
  if(!apiOptions(p.provider).includes(api)||!Object.hasOwn(efforts,effort))throw Error('模型设置格式无效');
  return {id:text(p.id,80),name:text(p.name,40),provider:p.provider,baseUrl:text(p.baseUrl,500),model:text(p.model,200),apiKey:text(p.apiKey,1000),thinking:p.thinking===true,api,effort,timeoutSec};
 });
 const ids=new Set(profiles.map(p=>p.id)),use={};
 for(const mode of ['chat','agent']){const id=state.use?.[mode]??'';text(id,80);use[mode]=ids.has(id)?id:'';}
 return {version:1,profiles,use,imported:state.imported===true};
}
export function createModelSettings(file){
 let tail=Promise.resolve();
 const serial=fn=>{const result=tail.then(fn);tail=result.catch(()=>{});return result;};
 return {
  read(){return serial(async()=>{try{return validModelState(JSON.parse((await readFile(file,'utf8')).replace(/^﻿/,'')));}catch(e){if(e.code==='ENOENT')return null;throw Error('本机模型设置文件无法读取');}});},
  // Write to a temporary file first so a crash never leaves half a settings file.
  async write(state){const clean=validModelState(state);return serial(async()=>{await mkdir(path.dirname(file),{recursive:true});const tmp=file+'.tmp';await writeFile(tmp,JSON.stringify(clean,null,1),'utf8');await rename(tmp,file);return clean;});}
 };
}
