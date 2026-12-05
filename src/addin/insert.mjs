import {ToolEngine} from './engine/index.mjs';

// One-click insert from the conversation. The text chosen in an answer goes in as plain text at the WPS cursor
// (before the selection when text is selected; nothing is replaced). It runs through the native-verified
// insert_text tool, so the preflight, the tracked insertion and the readback receipt are those of every text edit.
export const INSERT_MAX=20000;
export function plainText(text){
 return String(text??'').replace(/[​﻿]/g,'').replace(/ /g,' ').replace(/\r\n?|\n/g,'\r').replace(/[ \t]+\r/g,'\r').replace(/\r{3,}/g,'\r\r').replace(/^\r+/,'').replace(/\s+$/,'');
}
// One click is one write, so it gets a one-shot session: the export it is frozen with is also the write's baseline.
export async function insertAtCursor(app,text,signal,{createEngine=a=>new ToolEngine(a,{scope:'cursor',allowWrite:true,oneShot:true})}={}){
 const value=plainText(text);if(!value)throw Error('没有可插入的文字');if(value.length>INSERT_MAX)throw Error(`一次最多插入${INSERT_MAX}字`);
 const receipt=await createEngine(app).execute('insert_text',{text:value,position:'start'},'cursor',signal);
 return {...receipt,length:value.length};
}
