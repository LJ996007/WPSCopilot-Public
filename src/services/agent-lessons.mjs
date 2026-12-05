import {readFile,writeFile,rename,mkdir} from 'node:fs/promises';
import path from 'node:path';
import {knownLesson} from '../addin/learning/process.mjs';

// Lessons learned from earlier Agent/Chat runs. Only catalog ids and counters are stored; the lesson texts come
// from the catalog, so this file can never carry instructions of its own into a prompt.
const clean=records=>(Array.isArray(records)?records:[]).filter(r=>r&&knownLesson(r.id)).map(r=>({id:r.id,count:Math.max(1,Math.min(1e6,Math.floor(Number(r.count)||1))),firstAt:String(r.firstAt||'').slice(0,40),lastAt:String(r.lastAt||'').slice(0,40)}));
export function createAgentLessons(file){
 let tail=Promise.resolve();
 const serial=fn=>{const result=tail.then(fn);tail=result.catch(()=>{});return result;};
 const read=async()=>{try{return clean(JSON.parse((await readFile(file,'utf8')).replace(/^﻿/,'')).lessons);}catch(e){if(e.code==='ENOENT')return [];throw Error('执行经验文件无法读取');}};
 const save=async lessons=>{await mkdir(path.dirname(file),{recursive:true});const tmp=file+'.tmp';await writeFile(tmp,JSON.stringify({version:1,lessons},null,1),'utf8');await rename(tmp,file);return lessons;};
 return {
  read(){return serial(read);},
  // Returns every lesson with whether this run added it for the first time.
  record(ids){return serial(async()=>{
   const lessons=await read(),now=new Date().toISOString(),added=[];
   for(const id of new Set(Array.isArray(ids)?ids:[])){if(!knownLesson(id))throw Error('未知执行经验：'+String(id).slice(0,40));const r=lessons.find(x=>x.id===id);if(r){r.count=Math.min(1e6,r.count+1);r.lastAt=now;}else{lessons.push({id,count:1,firstAt:now,lastAt:now});added.push(id);}}
   return {lessons:await save(lessons),added};
  });},
  remove(id){return serial(async()=>save((await read()).filter(x=>x.id!==id)));},
  clear(){return serial(()=>save([]));}
 };
}
