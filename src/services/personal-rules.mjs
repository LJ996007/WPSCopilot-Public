import {readFile,writeFile,rename,mkdir} from 'node:fs/promises';
import path from 'node:path';

// The user's standing rules for every Agent and Chat turn, entered in Settings and kept only in .local.
export const PERSONAL_RULES_MAX=6000;
export function validPersonalRules(state){
 if(!state||typeof state!=='object'||typeof state.text!=='string')throw Error('个人规则格式无效');
 if(state.text.length>PERSONAL_RULES_MAX)throw Error(`个人规则最多${PERSONAL_RULES_MAX}字`);
 return {version:1,enabled:state.enabled!==false,text:state.text.replace(/\r\n?/g,'\n').trim(),updatedAt:typeof state.updatedAt==='string'?state.updatedAt.slice(0,40):new Date().toISOString()};
}
export function createPersonalRules(file){
 let tail=Promise.resolve();
 const serial=fn=>{const result=tail.then(fn);tail=result.catch(()=>{});return result;};
 return {
  read(){return serial(async()=>{try{return validPersonalRules(JSON.parse((await readFile(file,'utf8')).replace(/^﻿/,'')));}catch(e){if(e.code==='ENOENT')return null;throw Error('个人规则文件无法读取');}});},
  async write(state){const clean=validPersonalRules({...state,updatedAt:new Date().toISOString()});return serial(async()=>{await mkdir(path.dirname(file),{recursive:true});const tmp=file+'.tmp';await writeFile(tmp,JSON.stringify(clean,null,1),'utf8');await rename(tmp,file);return clean;});}
 };
}
