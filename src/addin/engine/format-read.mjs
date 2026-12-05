import {fail,currentBody,yieldUI} from './util.mjs';

const PAGE=4000,READS=512;
const properties={chinese_font:'NameFarEast',latin_font:'NameAscii',font_size:'Size',bold:'Bold',italic:'Italic',underline:'Underline',color:'Color'};
// Use native coordinates exclusively. Field results and tracked deletions need not have
// the same length as their native ranges; exported text never determines an endpoint.
export async function readTextFormat(s,a,r,signal){
 const start=Number(r.Start),totalEnd=Number(r.End),offset=a.offset===undefined?start:a.offset;
 if(!Number.isInteger(offset)||offset<start||offset>totalEnd)fail('offset必须在授权范围内；首次省略，翻页只使用返回的nextOffset。','read_offset_invalid');
 const pageEnd=Math.min(offset+PAGE,totalEnd),runs=[];let reads=0,cursor=offset;
 const allowed=s.cellSelection?s.scopeRanges(s.doc.Range(offset,pageEnd),{body:true}):[{Start:offset,End:pageEnd}];
 if(s.cellSelection&&offset<totalEnd&&!s.scopeRanges(r,{body:true}).some(p=>offset>=Number(p.Start)&&offset<=Number(p.End)))fail('offset落在未选中的单元格，请使用nextOffset','read_offset_invalid');
 // WPS can promote a sliced field instruction into ordinary w:t. Exclude its
 // native code and delimiter positions BEFORE subdividing, including fields
 // crossing the selection/page boundary. Never filter visible text by keywords.
 const fields=s.doc.Fields,fieldCount=Number(fields?.Count),hidden=[];
 if(!Number.isInteger(fieldCount)||fieldCount<0||fieldCount>2000)fail('无法完整读取正文域边界，不能可靠区分域代码和显示文字。','api_unavailable');
 for(let i=1;i<=fieldCount;i++){
  await yieldUI(signal);s.checkIdentity();const field=fields.Item(i),code=field.Code,result=field.Result;
  const story=Number(code.StoryType);if(!Number.isInteger(story))fail('无法核实域所属正文故事，未返回格式结果。','api_unavailable');if(story!==1)continue;
  const a=Number(code.Start)-1,b=Number(result.Start),c=Number(result.End);
  if(![a,b,c].every(Number.isInteger)||b<a||c<b)fail('WPS域边界无效，未返回格式结果。','api_unavailable');
  for(const [x,y]of [[a,b],[c,c+1]])if(y>offset&&x<pageEnd)hidden.push([Math.max(offset,x),Math.min(pageEnd,y)]);
 }
 hidden.sort((a,b)=>a[0]-b[0]);const merged=[];
 for(const span of hidden){const last=merged.at(-1);if(last&&span[0]<=last[1])last[1]=Math.max(last[1],span[1]);else merged.push(span);}
 const visit=async(begin,end)=>{
  if(begin>=end||reads>=READS)return;
  await yieldUI(signal);s.checkIdentity();reads++;
  const range=s.doc.Range(begin,end),font={},split=[];
  for(const [key,native]of Object.entries(properties)){
   let value;try{value=range.Font[native];}catch{}
   if(value===''||Number(value)===9999999){split.push(key);font[key]=null;}
   else if(value===undefined||value===null||!['string','number','boolean'].includes(typeof value)||typeof value==='number'&&!Number.isFinite(value))font[key]=null;
   else if(key==='bold'||key==='italic')font[key]=value===true||Number(value)===-1?true:value===false||Number(value)===0?false:null;
   else font[key]=value;
  }
  if(split.length&&end-begin>1){const mid=Math.floor((begin+end)/2);await visit(begin,mid);if(cursor===mid)await visit(mid,end);return;}
  // Only the package export establishes current text. A range export can append
  // a paragraph mark of its own; remove that mark only for a non-mark native end.
  let text=currentBody(String(range.WordOpenXML));
  if(!/[\r\x07]$/.test(String(range.Text))&&text.endsWith('\r'))text=text.slice(0,-1);
  cursor=end;
  if(!text.replace(/[\r\x07]/g,''))return;
  const unavailable=Object.keys(font).filter(k=>font[k]===null),last=runs.at(-1);
  if(last&&last.end===begin&&JSON.stringify(last.font)===JSON.stringify(font)){last.end=end;last.text+=text;}
  else runs.push({start:begin,end,text,font,...unavailable.length?{unavailable}:{}});
 };
 let stopped=false;
 for(const part of allowed){const partEnd=Number(part.End);cursor=Number(part.Start);
  for(const [a,b]of merged){const begin=Math.max(cursor,a),end=Math.min(partEnd,b);if(end<=begin)continue;await visit(cursor,begin);if(cursor<begin){stopped=true;break;}cursor=end;}
  if(!stopped)await visit(cursor,partEnd);if(cursor<partEnd||reads>=READS){stopped=true;break;}
 }
 let nextOffset=cursor<totalEnd?cursor:null;
 if(s.cellSelection&&!stopped){const next=s.scopeRanges(r,{body:true}).find(part=>Number(part.End)>cursor);nextOffset=next?Math.max(cursor,Number(next.Start)):null;}
 // No stale mixed-page result after a cooperative yield, document switch or edit.
 await yieldUI(signal);s.check(false,{strict:true});
 return {start:offset,end:cursor,totalEnd,nextOffset,scope:s.scope,runs,reads,
  note:'只读字符格式；含授权范围内表格文字。start/end/nextOffset均为WPS原生坐标，不能按text.length计算。每个run列出实际字体、字号（磅）、加粗和斜体（布尔）、下划线及颜色（WPS数值）；null/unavailable表示未知，不能当作未加粗。仅覆盖本页，nextOffset非null时继续读取；段落/单元格结束标记和删除/移出修订不作为可见文字。'};
}

export const formatReadHandlers={read_text_format:readTextFormat};
