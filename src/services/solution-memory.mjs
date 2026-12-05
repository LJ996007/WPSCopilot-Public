import {readFile,writeFile,mkdir,rename} from 'node:fs/promises';
import {dirname} from 'node:path';
import {catalog} from '../addin/engine/catalog.mjs';
import {manualContracts} from '../addin/manual/contracts.mjs';
import {techniques} from '../addin/recovery/policy.mjs';
const ids=new Set([...catalog.map(c=>c.Id),...manualContracts.map(c=>c.id),'edit_table_text','run_manual_recipe']);
export function createSolutionMemory(file,buildId){let queue=Promise.resolve();return async(action,data)=>{
 if(!['lookup','record'].includes(action)||!ids.has(data.primitive_id)||!Object.hasOwn(techniques,data.technique))throw Error('无效恢复经验类型');
 const run=async()=>{let state={};try{state=JSON.parse(await readFile(file,'utf8'));}catch(e){if(e.code!=='ENOENT')state={};}
  // Store strategy identifiers and counts only: never text, paths, coordinates, raw arguments or code.
  const key=data.primitive_id+':'+data.technique,old=state.buildId===buildId?state.items?.[key]:null;
  const item={primitive_id:data.primitive_id,technique:data.technique,successes:Math.max(0,Number(old?.successes)||0)};
  if(action==='record'){item.successes++;item.lastVerifiedAt=new Date().toISOString();const items=state.buildId===buildId?state.items||{}:{};items[key]=item;await mkdir(dirname(file),{recursive:true});await writeFile(file+'.tmp',JSON.stringify({buildId,items},null,2),'utf8');await rename(file+'.tmp',file);}
  return {ok:true,...item,instruction:techniques[data.technique],note:'当前构建下经回执验证的恢复方法提示，仍须重新定位和验收。'};
 };const result=queue.then(run,run);queue=result.catch(()=>{});return result;
 };}
