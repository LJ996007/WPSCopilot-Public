import {reviewPresets} from './data.mjs';
import {consistencyPreset} from '../consistency/core.mjs';
const storageName='WPSCopilot.prompts.v1';
const copy=value=>JSON.parse(JSON.stringify(value));
// Old versions cached these retired defaults as personal rows. Keep imported/custom ids.
const withoutRetiredDefaults=rows=>rows.filter(r=>!/^builtin:[1-8]$/.test(r.id));
function normalize(row,kind,index){const name=String(row.name??row.Name??'').trim(),template=String(row.template??row.PromptTemplate??'');if(!name||!template.trim())throw Error('预设名称和提示词不能为空');if(name.length>100||template.length>60000)throw Error('预设名称或提示词过长');return {id:row.id||kind+':import:'+index,name,template,kind,source:row.source||'原程序'};}
export function importedPresets(snapshot={}){const quick=snapshot.quickCommands?.Commands||[],agent=snapshot.agentPrompts?.Prompts||[];if(!Array.isArray(quick)||!Array.isArray(agent))throw Error('原程序预设格式错误');return [...quick.map((r,i)=>normalize(r,'quick',i)),...agent.map((r,i)=>normalize(r,'agent',i))];}
export class PresetStore {
 constructor(storage=localStorage){this.storage=storage;this.rows=[];this.reviews=copy(reviewPresets);}
 load(snapshot={}){const saved=this.storage.getItem(storageName);if(saved){const data=JSON.parse(saved);if(data.version!==1||!Array.isArray(data.rows))throw Error('预设设置格式错误，请保留备份后修复');this.rows=withoutRetiredDefaults(data.rows).map((r,i)=>normalize(r,r.kind==='agent'?'agent':'quick',i));if(this.rows.length!==data.rows.length)this.save();}else{this.rows=importedPresets(snapshot);this.save();}this.reviews=copy(reviewPresets);return this;}
 save(){this.storage.setItem(storageName,JSON.stringify({version:1,rows:this.rows}));}
 list(kind){return [...(kind==='review'?this.reviews:kind==='consistency'?[consistencyPreset]:[]),...this.rows.filter(r=>r.kind===kind)];}
 get(id){return [consistencyPreset,...this.reviews,...this.rows].find(r=>r.id===id);}
 upsert(row){const r=normalize({...row,id:row.id||'personal:'+crypto.randomUUID(),source:'WPSCopilot'},row.kind==='agent'?'agent':'quick',this.rows.length),at=this.rows.findIndex(x=>x.id===r.id);if(at<0)this.rows.push(r);else this.rows[at]=r;this.save();return r;}
 remove(id){this.rows=this.rows.filter(r=>r.id!==id);this.save();}
 export(){return JSON.stringify({version:1,rows:this.rows},null,2);}
 restore(value){const data=JSON.parse(value);if(data.version!==1||!Array.isArray(data.rows))throw Error('不是本插件的预设备份');const rows=withoutRetiredDefaults(data.rows).map((r,i)=>normalize(r,r.kind==='agent'?'agent':'quick',i));this.rows=rows;this.save();}
}
export function expandTemplate(template,selectedText){template=String(template);if(template.includes('{text}')&&!String(selectedText||'').trim())throw Error('此预设需要选中文字；请先选择原文再发送');const result=template.replaceAll('{text}',()=>String(selectedText));if(result.length>100000)throw Error('预设展开后过长，请缩小选区');return result;}

