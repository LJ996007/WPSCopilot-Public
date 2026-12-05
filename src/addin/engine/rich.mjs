import {W,items,fail,parseXml,canonical,digest,normalizedWordXml,paragraphItems,yieldUI,int} from './util.mjs';
import {tableTree,tableTreeAsync,visibleText} from './grid.mjs';
function drain(steps){for(;;){const next=steps.next();if(next.done)return next.value;}}
async function drainAsync(steps,signal){try{for(;;){await yieldUI(signal);const next=steps.next();if(next.done)return next.value;}}finally{steps.return();}}
function* collectObjects(collection,filter,read){const out=[],count=int(collection.Count,0,100000);for(let i=1;i<=count;i++){yield;const value=collection.Item(i);if(filter(value))out.push(read(value));}return out;}
const overlaps=(a,b)=>Number(a.StoryType)===Number(b.StoryType)&&Number(a.Start)<Number(b.End)&&Number(a.End)>Number(b.Start);
const inside=(a,b)=>Number(a.StoryType)===Number(b.StoryType)&&Number(a.Start)>=Number(b.Start)&&Number(a.End)<=Number(b.End);
export function assertRichBoundaries(s,ranges,{revisions=false}={}){
 const span=s.doc.Range(Math.min(...ranges.map(r=>Number(r.Start))),Math.max(...ranges.map(r=>Number(r.End))));
 for(const [name,list,get]of [['批注',items(s.doc.Comments),x=>x.Scope],['书签',items(s.doc.Bookmarks),x=>x.Range],['域',items(span.Fields),x=>x.Code.Duplicate]])for(const obj of list){let r=get(obj);if(name==='域'){r.SetRange(Number(obj.Code.Start)-1,Number(obj.Result.End)+1);}if(overlaps(r,span)&&!ranges.some(b=>inside(r,b)))fail(name+'跨越操作边界，未执行');}
 if(!revisions&&items(span.Revisions).some(x=>overlaps(x.Range,span)))fail('结构目标包含既有修订，未执行');
 const xml=String(span.WordOpenXML);if(/<(?:\w+:)?(?:sdt|footnoteReference|endnoteReference|altChunk|oMath|sectPrChange)\b/.test(xml))fail('目标含内容控件、脚注或其他未验收的复杂结构');
 if(/<(?:\w+:)?anchor\b/.test(xml))fail('暂不支持浮动对象的结构移动');
}
function relative(r,base){return [Number(r.Start)-Number(base.Start),Number(r.End)-Number(base.Start)];}
function* objectSnapshotSteps(s,r){
 const comments=yield* collectObjects(s.doc.Comments,c=>inside(c.Scope,r),c=>({at:relative(c.Scope,r),text:String(c.Range.Text),author:String(c.Author),initials:String(c.Initial)}));
 const bookmarks=yield* collectObjects(s.doc.Bookmarks,b=>inside(b.Range,r)&&!String(b.Name).startsWith('_GoBack'),b=>({name:String(b.Name),at:relative(b.Range,r),text:String(b.Range.Text)}));
 const fields=yield* collectObjects(r.Fields,f=>Number(f.Code.Start)-1>=Number(r.Start)&&Number(f.Result.End)+1<=Number(r.End),f=>({at:[Number(f.Code.Start)-1-Number(r.Start),Number(f.Result.End)+1-Number(r.Start)],code:String(f.Code.Text),result:String(f.Result.Text),type:Number(f.Type),locked:Boolean(f.Locked)}));
 const links=yield* collectObjects(r.Hyperlinks,l=>inside(l.Range,r),l=>({at:relative(l.Range,r),text:String(l.Range.Text),address:String(l.Address),subAddress:String(l.SubAddress)}));
 const imageData=xml=>Array.from(parseXml(xml).getElementsByTagNameNS('http://schemas.microsoft.com/office/2006/xmlPackage','binaryData')).map(n=>digest(n.textContent.replace(/\s/g,''))).sort();
 const images=yield* collectObjects(r.InlineShapes,p=>inside(p.Range,r),p=>({at:relative(p.Range,r),type:Number(p.Type),width:Math.round(Number(p.Width)*100)/100,height:Math.round(Number(p.Height)*100)/100,data:imageData(String(p.Range.WordOpenXML))}));
 const revisions=yield* collectObjects(s.doc.Revisions,x=>overlaps(x.Range,r),x=>({at:relative(x.Range,r),type:Number(x.Type),author:String(x.Author),text:String(x.Range.Text)}));
 yield;
 const d=parseXml(String(r.WordOpenXML)),PKG='http://schemas.microsoft.com/office/2006/xmlPackage';
 const binaries=[...new Set(Array.from(d.getElementsByTagNameNS(PKG,'binaryData')).map(n=>digest(n.textContent.replace(/\s/g,''))))].sort();
 return {comments,bookmarks,fields,links,images,revisions,binaries};
}
const objectSnapshot=(s,r)=>drain(objectSnapshotSteps(s,r));
const fontKeys=['NameFarEast','NameAscii','Size','Bold','Italic','Underline','Color','Spacing','Scaling','Position','StrikeThrough','Superscript','Subscript'];
const paragraphKeys=['Alignment','OutlineLevel','FirstLineIndent','LeftIndent','RightIndent','SpaceBefore','SpaceAfter','LineSpacingRule','LineSpacing','KeepWithNext','KeepTogether','PageBreakBefore'];
const mixed=value=>value===undefined||value===null||value===''||Number(value)===9999999;
// WPS does not serialize a row's synthetic terminal character font into WordOpenXML.
// Bind it separately through the native row and cell boundaries, before the move, and
// restore only that character as a predetermined part of the same write transaction.
function nativeRowMark(table,index){
 const row=table.Rows.Item(index),range=row.Range,chars=range.Characters,count=int(chars.Count,1,1000000),mark=chars.Item(count);
 const start=Number(range.Start),end=Number(range.End),at=[Number(mark.Start),Number(mark.End)];
 const cells=items(row.Cells).map(c=>[Number(c.Range.Start)-start,Number(c.Range.End)-start]).sort((a,b)=>a[0]-b[0]);
 if(String(mark.Text)!=='\r\x07'||at[1]!==end||at[1]-at[0]!==1||!cells.length||cells.at(-1)[1]!==at[0]-start||cells.some((c,i)=>c[0]<0||c[1]>at[0]-start||c[0]>=c[1]||(i&&c[0]<cells[i-1][1])))fail('表格行尾原生边界无法唯一证明，未执行','capability_gap');
 return {mark,start,end,at,cells};
}
export async function planRowMarkFormats(s,pieces,destination,signal){
 const tables=await tableTreeAsync(s.doc,signal),plans=[];let offset=destination;
 for(const piece of pieces){const start=Number(piece.Start),end=Number(piece.End),delta=offset-start;
  for(const {table}of tables){const tableStart=Number(table.Range.Start),tableEnd=Number(table.Range.End);if(tableStart<start||tableEnd>end)continue;
   const count=int(table.Rows.Count,1,10000),rows=[];
   for(let i=1;i<=count;i++){await yieldUI(signal);const row=nativeRowMark(table,i),font=row.mark.Font,values=fontKeys.map(key=>font[key]);if(values.some(mixed))fail('表格行尾字体无法完整读取，未执行','capability_gap');
    rows.push({index:i,start:row.start+delta,end:row.end+delta,at:row.at.map(n=>n+delta),cells:row.cells,values});}
   plans.push({start:tableStart+delta,end:tableEnd+delta,delta,rows});
  }
  offset+=end-start;
 }
 return plans;
}
function boundRowMarks(s,plans,{source=false,checkFont=false,code='acceptance_failed'}={}){
 if(!plans.length)return [];
 const tables=tableTree(s.doc),checks=[];
 // Validate every table/row/cell and font target first. A failed binding never writes a guessed marker.
 for(const plan of plans){const shift=source?-plan.delta:0,found=tables.filter(x=>Number(x.table.Range.Start)===plan.start+shift&&Number(x.table.Range.End)===plan.end+shift);if(found.length!==1)fail('表格边界不符，停止保真写入',code);const table=found[0].table;
  if(Number(table.Rows.Count)!==plan.rows.length)fail('表格行数不符，停止保真写入',code);
  for(const expected of plan.rows){let actual;try{actual=nativeRowMark(table,expected.index);}catch{fail('表格行尾原生边界无法唯一证明，停止保真写入',code);}
   if(actual.start!==expected.start+shift||actual.end!==expected.end+shift||canonical(actual.at)!==canonical(expected.at.map(n=>n+shift))||canonical(actual.cells)!==canonical(expected.cells))fail('表格行尾坐标不符，停止保真写入',code);
   const font=actual.mark.Font;if(checkFont&&canonical(fontKeys.map(key=>font[key]))!==canonical(expected.values))fail('表格行尾字体在执行期间发生变化，停止后续写入',code);checks.push({font,values:expected.values});
  }
 }
 return checks;
}
// XML fingerprints cannot see these WPS-only values. Check them synchronously at both
// transaction boundaries as well, so an edit during any cooperative await cannot be accepted.
export const checkRowMarkFormats=(s,plans,{source=false}={})=>boundRowMarks(s,plans,{source,checkFont:true,code:'content_changed'});
export function restoreRowMarkFormats(s,plans){
 const checks=boundRowMarks(s,plans),writes=[];
 for(const {font,values}of checks)for(let k=0;k<fontKeys.length;k++)if(font[fontKeys[k]]!==values[k])writes.push({font,key:fontKeys[k],value:values[k]});
 for(const {font,key,value}of writes){s.touch();font[key]=value;}
 for(const {font,values}of checks)s.verify(canonical(fontKeys.map(key=>font[key])),canonical(values),'移动表格行尾原生字体');
}
// Preserve the original per-character/per-paragraph snapshot shape. Uniform native properties prove
// every covered item; only mixed properties need finer reads. Character endpoints always come from
// native Characters, never from visible text length (fields/revisions have different coordinates).
function* snapshotFormatsSteps(s,r,paragraphs){
 const chars=r.Characters,count=Math.min(Number(chars.Count),Math.max(0,Number(r.End)-Number(r.Start))),characters=Array(count);
 const exact=ch=>{const f=ch.Font;return fontKeys.map(k=>f[k]);};
 function* visit(lo,hi,range,known=Array(fontKeys.length)){
  yield;
  const values=known.slice(),missing=[];let font;try{font=range.Font;}catch{}
  for(let k=0;k<fontKeys.length;k++)if(values[k]===undefined){let value;try{value=font?.[fontKeys[k]];}catch{}if(mixed(value))missing.push(k);else values[k]=value;}
  if(!missing.length){for(let i=lo;i<hi;i++){if(i%1024===0)yield;characters[i]=values.slice();}return;}
  if(hi-lo===1){characters[lo]=exact(chars.Item(lo+1));return;}
  const mid=Math.floor((lo+hi)/2),span=(a,b)=>s.doc.Range(Number(chars.Item(a+1).Start),Number(chars.Item(b).End));
  yield* visit(lo,mid,span(lo,mid),values);yield* visit(mid,hi,span(mid,hi),values);
 }
 if(count<=128){for(let i=0;i<count;i++){yield;characters[i]=exact(chars.Item(i+1));}}else yield* visit(0,count,r);
 const ps=paragraphs||s.paragraphs(r,false);
 if(count>128){
  // WPS Range.Font can inherit the NEXT run's color for a paragraph mark, whereas Characters.Item
  // exposes the mark's own color. Override every real mark from that original native character API.
  // A failed index binding falls back to exact characters, never to a guessed visible-text offset.
  let cursor=0,at=Number(r.Start),bound=true;
  for(const p of ps){yield;const end=Math.min(Number(r.End),Number(p.Range.End));if(end<=at)continue;
   const part=s.doc.Range(at,end).Characters,n=Number(part.Count);if(!n){at=end;continue;}const last=part.Item(n),start=Number(last.Start),stop=Number(last.End);let index=cursor+n-1;
   const isMark=i=>{if(i<0||i>=count)return false;const ch=chars.Item(i+1);return Number(ch.Start)===start&&Number(ch.End)===stop;};
   if(!isMark(index)){let lo=0,hi=count;while(lo<hi){const mid=Math.floor((lo+hi)/2);if(Number(chars.Item(mid+1).Start)<start)lo=mid+1;else hi=mid;}index=lo;while(index<count&&Number(chars.Item(index+1).Start)===start&&!isMark(index))index++;}
   if(!isMark(index)){bound=false;break;}characters[index]=exact(chars.Item(index+1));cursor=index+1;at=end;
  }
  if(!bound)for(let i=0;i<count;i++){yield;characters[i]=exact(chars.Item(i+1));}
 }
 let format;try{format=r.ParagraphFormat;}catch{}
 const uniform=paragraphKeys.map(k=>{try{return format?.[k];}catch{return undefined;}}),formats=[];
 for(const p of ps){yield;let f;formats.push(paragraphKeys.map((k,i)=>{if(!mixed(uniform[i]))return uniform[i];f??=p.Format;return f[k];}));}
 return {characters,paragraphs:formats};
}
export const snapshotFormats=(s,r)=>drain(snapshotFormatsSteps(s,r));
// Same native paragraph walk and synthetic row-marker rule as Session.paragraphs, with a yield at each read.
async function formatParagraphs(s,r,signal){
 if(!r.Paragraphs)return s.paragraphs(r,false);
 const collection=r.Paragraphs,count=Number(collection.Count),out=[];let next=count?collection.Item(1):null;
 for(let i=1;i<=count&&next;i++){
  await yieldUI(signal);const p=next,range=p.Range;
  if(!String(range.Text).includes('\x07')||items(range.Cells).some(c=>Number(range.Start)>=Number(c.Range.Start)&&Number(range.End)<=Number(c.Range.End)))out.push(p);
  if(i<count){try{next=p.Next();}catch{next=null;}next||=collection.Item(i+1);}else next=null;
 }
 return out;
}
export const snapshotFormatsAsync=async(s,r,signal)=>drainAsync(snapshotFormatsSteps(s,r,await formatParagraphs(s,r,signal)),signal);
export function richSnapshot(s,r,{format=true}={}){
 if(Number(r.Start)===Number(r.End))return {text:'',objects:{comments:[],bookmarks:[],fields:[],links:[],images:[],revisions:[],binaries:[]},...(format?{characters:[],paragraphs:[]}:{})};
 const result={text:String(r.Text),objects:objectSnapshot(s,r)};
 if(format==='xml')result.formatXml=normalizedWordXml(String(r.WordOpenXML));else if(format)Object.assign(result,snapshotFormats(s,r));
 return result;
}
export async function richSnapshotAsync(s,r,{format=true,signal}={}){
 await yieldUI(signal);
 if(Number(r.Start)===Number(r.End))return richSnapshot(s,r,{format});
 const result={text:String(r.Text),objects:await drainAsync(objectSnapshotSteps(s,r),signal)};
 if(format==='xml')result.formatXml=normalizedWordXml(String(r.WordOpenXML));else if(format)Object.assign(result,await snapshotFormatsAsync(s,r,signal));
 return result;
}
// Unchanged surroundings are never concatenated or materialized as new cells. For large surroundings,
// exact semantic package XML proves all character/paragraph formatting without thousands of native
// mark reads. Keep the same text, object data, authors, scopes and native relative anchors alongside it.
// Light manual clicks (user decision 2026-11-03) prove unchanged surroundings by raw native text and native object
// counts only: no export, no parse. Formatting and object details outside the target are not proven on this tier.
const lightSnapshot=r=>({light:true,text:String(r.Text),counts:['Comments','Bookmarks','Fields','Hyperlinks','InlineShapes','Revisions','Tables'].map(k=>{try{return Number(r[k].Count);}catch{return null;}})});
export const preservationSnapshot=(s,r)=>s.light?lightSnapshot(r):richSnapshot(s,r,{format:Number(r.End)-Number(r.Start)>4096?'xml':true});
export const preservationSnapshotAsync=(s,r,signal)=>s.light?Promise.resolve(lightSnapshot(r)):richSnapshotAsync(s,r,{format:Number(r.End)-Number(r.Start)>4096?'xml':true,signal});
export function verifyRich(s,r,expected,label){
 if(expected.light){const actual=lightSnapshot(r),passed=canonical(actual)===canonical(expected);s.verify(canonical(actual),canonical(expected),label+'原生文字与对象数量');
  const receipt=s.receipt.richPreservation??={checkedRanges:0,failedRanges:0,outcome:'passed',proof:'light',checks:['raw_text','object_counts']};receipt.checkedRanges++;if(!passed){receipt.failedRanges++;receipt.outcome='failed';}return;}
 return verifySnapshot(s,richSnapshot(s,r,{format:expected.formatXml===undefined?true:'xml'}),expected,label);
}
export async function verifyRichAsync(s,r,expected,label,signal){
 if(expected.light)return verifyRich(s,r,expected,label);
 return verifySnapshot(s,await richSnapshotAsync(s,r,{format:expected.formatXml===undefined?true:'xml',signal}),expected,label);
}
function verifySnapshot(s,actual,expected,label){
 const actualKey=canonical(actual),expectedKey=canonical(expected),passed=actualKey===expectedKey;s.verify(actualKey,expectedKey,label+'文字、格式与富对象锚点');
 const receipt=s.receipt.richPreservation??={checkedRanges:0,failedRanges:0,outcome:'passed',checks:['text','character_format','paragraph_format','comment_author_and_scope','bookmark_name_and_scope','field_code_and_result','hyperlink_target_and_scope','embedded_image_data_size_and_scope','existing_text_revisions'],objectChecks:{comments:0,bookmarks:0,fields:0,links:0,images:0,revisions:0}};
 receipt.checkedRanges++;if(!passed){receipt.failedRanges++;receipt.outcome='failed';}for(const key of Object.keys(receipt.objectChecks))receipt.objectChecks[key]+=expected.objects[key].length;
}
export function concatenateCellSnapshots(entries){
 const out={text:'',characters:[],paragraphs:[],objects:{comments:[],bookmarks:[],fields:[],links:[],images:[],revisions:[],binaries:[]}};let offset=0;
 for(const {snapshot,length}of entries){out.text+=snapshot.text.replace(/\x07$/,'');out.characters.push(...snapshot.characters);out.paragraphs.push(...snapshot.paragraphs);for(const key of ['comments','bookmarks','fields','links','images','revisions'])out.objects[key].push(...snapshot.objects[key].map(x=>({...x,at:x.at.map(v=>v+offset)})));out.objects.binaries.push(...snapshot.objects.binaries);offset+=length;}
 out.text+='\x07';out.objects.binaries=[...new Set(out.objects.binaries)].sort();return out;
}
export function bodyPackage(xml,nodes){const d=parseXml(xml),body=d.getElementsByTagNameNS(W,'body')[0];if(!body)fail('OOXML缺少正文');while(body.firstChild)body.removeChild(body.firstChild);for(const node of nodes)body.appendChild(d.importNode(node,true));return new XMLSerializer().serializeToString(d);}
export function bodyNodes(xml){const d=parseXml(xml),body=d.getElementsByTagNameNS(W,'body')[0];if(!body)fail('OOXML缺少正文');return Array.from(body.childNodes).filter(n=>n.nodeType===1&&!(n.namespaceURI===W&&n.localName==='sectPr'));}
export function documentBlocks(s,xml){
 const tables=tableTree(s.doc).filter(x=>!x.parent).map(x=>x.table.Range),ranges=[...tables,...paragraphItems(s.doc.Paragraphs).map(p=>p.Range).filter(r=>!tables.some(t=>r.Start>=t.Start&&r.Start<t.End))].sort((a,b)=>Number(a.Start)-Number(b.Start));
 const nodes=bodyNodes(xml);if(ranges.length!==nodes.length)fail('原生正文与OOXML块边界不一致');
 for(let i=0;i<nodes.length;i++){const expected=Number(ranges[i].Tables.Count)?'tbl':'p';if(nodes[i].localName!==expected)fail('正文块类型不一致');const clean=t=>String(t).replace(/[\r\x07\x01\x02\uFFFC]/g,'');const native=visibleText(parseXml(String(ranges[i].WordOpenXML)).getElementsByTagNameNS(W,'body')[0]);if(clean(visibleText(nodes[i]))!==clean(native))fail('正文块与原生内容不一致');}
 return ranges.map((range,i)=>({range,node:nodes[i]}));
}
export async function documentBlocksAsync(s,xml,signal){
 const tables=(await tableTreeAsync(s.doc,signal)).filter(x=>!x.parent).map(x=>x.table.Range),ranges=[...tables],ps=s.doc.Paragraphs,count=Number(ps.Count);let next=count?ps.Item(1):null;
 for(let i=1;i<=count&&next;i++){
  await yieldUI(signal);const p=next,r=p.Range;if(!tables.some(t=>r.Start>=t.Start&&r.Start<t.End))ranges.push(r);
  if(i<count){try{next=p.Next();}catch{next=null;}next||=ps.Item(i+1);}else next=null;
 }
 ranges.sort((a,b)=>Number(a.Start)-Number(b.Start));const nodes=bodyNodes(xml);
 if(ranges.length!==nodes.length)fail('原生正文与OOXML块边界不一致');
 for(let i=0;i<nodes.length;i++){
  await yieldUI(signal);const expected=Number(ranges[i].Tables.Count)?'tbl':'p';if(nodes[i].localName!==expected)fail('正文块类型不一致');
  const clean=t=>String(t).replace(/[\r\x07\x01\x02\uFFFC]/g,''),native=visibleText(parseXml(String(ranges[i].WordOpenXML)).getElementsByTagNameNS(W,'body')[0]);
  if(clean(visibleText(nodes[i]))!==clean(native))fail('正文块与原生内容不一致');
 }
 return ranges.map((range,i)=>({range,node:nodes[i]}));
}
export function trimExtraParagraph(s,at,expectedTail){const tail=String(s.doc.Range(at,s.doc.Content.End).Text);if(tail==='\r'+expectedTail){s.doc.Range(at,at+1).Delete();}s.verify(String(s.doc.Range(at,s.doc.Content.End).Text),expectedTail,'操作后文不变');}
