import {fail,items,bool,list,int,currentBody,yieldUI,cellTextBody,assertCellTextTarget,resolveTextInsertion} from './util.mjs';
import {oneChange,changesApplied,commentMatches} from '../host.mjs';
export function findAll(s,r,text){
  if(s.cellSelection){const parts=s.scopeRanges(r,{body:true});if(parts.length!==1||Number(parts[0].Start)!==Number(r.Start)||Number(parts[0].End)!==Number(r.End))return parts.flatMap(part=>findAll(s,part,text));}
  if(!text)fail('查找文字不能为空');const out=[];let pos=Number(r.Start);const stop=Number(r.End);
  while(pos<stop){const hit=r.Duplicate;hit.SetRange(pos,stop);const f=hit.Find;f.ClearFormatting();
    if(!f.Execute(String(text),true,false,false,false,false,true,0,false,'',0,false,false,false,false))break;
    const start=Number(hit.Start),end=Number(hit.End);if(start<pos||start<r.Start||end>stop||end<=start)break;
    const deleted=items(hit.Revisions).some(rev=>[2,14].includes(Number(rev.Type))&&Number(rev.Range.StoryType)===Number(hit.StoryType)&&rev.Range.Start<end&&rev.Range.End>start);
    if(!deleted)out.push(hit.Duplicate);pos=end;if(out.length>5000)fail('命中超过5000处，请缩小范围');
  }return out;
}
// Current text of the whole document before a write: the pre-write check's export while nothing was written since,
// a one-shot click's frozen export, else a fresh export. A change made after that export only makes the proof fail.
const bodyText=(s,raw)=>s.bodyOf?s.bodyOf(raw):currentBody(raw);
function textBefore(s){
  const pre=s.preWrite;if(pre&&pre.touches===(s.touches||0)&&pre.sig!==null&&pre.sig===s.safeSignature())return bodyText(s,pre.raw);
  return bodyText(s,s.oneShot&&!s.changed&&s.baselineRaw!==undefined?s.baselineRaw:String(s.doc.Content.WordOpenXML));
}
// proof:false leaves the whole-document proof to a caller that proves all of its writes once (writePlan).
// Only text writes with this preflight may bypass simple's bookmark refusal. Internal endpoints cannot be
// assigned a meaning in new prose; enclosing/exact anchors have an unambiguous replacement boundary.
function bookmarkList(s){
  const collection=s.doc.Bookmarks;if(!collection)return [];
  const hidden=collection.ShowHidden;
  try{if(hidden!==undefined)collection.ShowHidden=true;if(Number(collection.Count)>2000)fail('书签超过2000个，无法在本轮完整核验，未执行','bookmark_protected');return items(collection).map(b=>({name:String(b.Name),start:Number(b.Range.Start),end:Number(b.Range.End),story:Number(b.Range.StoryType)}));}
  finally{if(hidden!==undefined)collection.ShowHidden=hidden;}
}
export function bookmarkRewritePlan(s,r,value,{passiveOnly=false,scope}={}){
  const a=Number(r.Start),b=Number(r.End),story=Number(r.StoryType),marks=bookmarkList(s);
  const read=(x,y)=>x===y?'':bookmarkText(s.doc.Range(x,y));
  const authorized=x=>scope&&s.authorizedContains?s.authorizedContains(x,scope):s.contains(x,scope??s.range());
  for(const m of marks){
    m.affected=m.story===story&&m.start<=b&&m.end>=a;
    if(!m.affected)continue;
    const label=()=>{const index=s.paragraphs(s.range(),false).findIndex(p=>Number(p.Range.Start)<=a&&Number(p.Range.End)>a);
      return `范围第${index+1}段（paragraph=${index}），书签“${m.name}” [${m.start},${m.end})，改写区间 [${a},${b})`;};
    if(a<b&&(m.start<a&&m.end===a||m.start===b&&m.end>b)){m.affected=false;continue;}
    // A numeric TOC anchor strictly surrounding an authorized edit keeps both
    // endpoints in untouched text. Let WPS move the end with document growth;
    // never recreate this anchor or read its potentially out-of-scope text.
    if(story===1&&/^_Toc\d+$/i.test(m.name)&&m.start<a&&b<m.end&&authorized(r)){m.passive=true;continue;}
    if(story!==1||!authorized(s.doc.Range(m.start,m.end)))fail(label()+' 跨越授权边界，未写入','bookmark_protected');
    if(m.start>a&&m.start<b||m.end>a&&m.end<b)fail(label()+' 的端点位于替换文字内部，无法确定改写后的锚点，未写入','bookmark_protected');
    if(passiveOnly)fail(label()+' 与删除修订或批注重叠，需要重建书签锚点，未写入','bookmark_protected');
    m.text=read(m.start,m.end);
    if(a<b&&m.start<=a&&m.end>=b)m.expected=read(m.start,a)+value+read(b,m.end);
    else if(a===b&&m.start<a&&m.end>a)m.expected=read(m.start,a)+value+read(a,m.end);
    else m.expected=m.text;
  }
  if(Number(r.Bookmarks.Count)&&!marks.some(m=>m.story===story&&m.start<=b&&m.end>=a))fail('书签集合无法完整读取，未写入','bookmark_protected');
  return {a,b,story,marks,docEnd:Number(s.doc.Content.End),value};
}
// A failed OOXML export is not permission to verify against raw deleted revision text.
export function readEditText(r){
  const raw=String(r.Text);if(!raw||!Number(r.Revisions?.Count))return raw;
  let current=currentBody(String(r.WordOpenXML));if(!raw.endsWith('\r')&&current.endsWith('\r'))current=current.slice(0,-1);
  return current;
}
const bookmarkText=readEditText;
function restoreTextBookmarks(s,plan){
  const {a,b,story,marks,value}=plan,delta=Number(s.doc.Content.End)-plan.docEnd;
  const coords=m=>{
    if(m.story!==story)return [m.start,m.end];
    if(m.passive)return [m.start,m.end+delta];
    if(a===b){if(m.start===m.end&&m.start===a)return [a,a];return [m.start>=a?m.start+delta:m.start,m.end>a?m.end+delta:m.end];}
    const start=m.start>=b?m.start+delta:m.start,end=m.end>b?m.end+delta:m.end===b?a+value.length:m.end;
    return m.start===m.end&&m.start===b?[a+value.length,a+value.length]:[start,end];
  };
  for(const m of marks.filter(m=>m.affected&&!m.passive)){const [start,end]=coords(m);s.touch();s.doc.Bookmarks.Add(m.name,s.doc.Range(start,end));}
  const after=bookmarkList(s),byName=new Map(after.map(m=>[m.name,m]));s.verify(after.length,marks.length,'书签数量');
  for(const m of marks){const actual=byName.get(m.name),[start,end]=coords(m);
    s.verify(actual?JSON.stringify([actual.story,actual.start,actual.end]):'缺失',JSON.stringify([m.story,start,end]),`书签“${m.name}”范围`);
    if(m.affected&&!m.passive&&actual)s.verify(bookmarkText(s.doc.Range(actual.start,actual.end)),m.expected,`书签“${m.name}”当前文字`);
  }
  s.receipt.bookmarks??={checked:0,preserved:[]};s.receipt.bookmarks.checked+=marks.length;
  s.receipt.bookmarks.preserved.push(...marks.filter(m=>m.affected).map(m=>({name:m.name,before:[m.start,m.end],after:coords(m),...m.passive?{mode:'native'}:{}})));
  if(!s.receipt.ok)fail('书签写后验收失败，停止后续修改，不重放','acceptance_failed');
}
// Bind current text to native ranges. Deleted revisions and comment reference positions
// are holes, never deletion targets. Every segment must round-trip through both APIs.
export function currentTextMap(s,r){
 const start=Number(r.Start),end=Number(r.End),holes=[];
 for(const rev of items(r.Revisions)){const type=Number(rev.Type),v=rev.Range;
  if(Number(v.StoryType)!==Number(r.StoryType)||Number(v.End)<=start||Number(v.Start)>=end)continue;
  if(type!==1&&type!==2)fail('目标含移动、格式或结构修订，未写入');
  if(type===2)holes.push([Math.max(start,Number(v.Start)),Math.min(end,Number(v.End))]);
 }
 holes.sort((a,b)=>a[0]-b[0]);const parts=[];let at=start,offset=0;
 let reads=0;
 const add=(a,b)=>{if(a>=b)return;if(++reads>2000)fail('复杂文字定位超过本轮上限，未写入');const range=s.doc.Range(a,b),text=String(range.Text),current=bookmarkText(range);
  if(!text&&!current)return;
  if(text.length!==b-a||current!==text||text.includes('\x05')){if(b-a===1)fail('当前文字与原生片段不一致，未写入');const mid=Math.floor((a+b)/2);add(a,mid);add(mid,b);return;}
  parts.push({start:a,end:b,offset,text});offset+=text.length;
 };
 for(const [a,b]of holes){add(at,a);at=Math.max(at,b);}add(at,end);
 const text=parts.map(p=>p.text).join('');if(text!==bookmarkText(r))fail('修订或批注位置无法完整对应当前文字，未写入');
 return {text,parts,start,end};
}
export function mappedSpan(s,map,from,to){
 const point=n=>{const p=map.parts.find(p=>n>=p.offset&&n<p.offset+p.text.length)||map.parts.at(-1);return p?p.start+n-p.offset:map.start;};
 if(from===to)return s.doc.Range(point(from),point(from));
 const first=map.parts.find(p=>from>=p.offset&&from<p.offset+p.text.length),last=map.parts.find(p=>to>p.offset&&to<=p.offset+p.text.length);
 if(!first||!last)fail('当前文字目标超出原生范围，未写入');
 return s.doc.Range(first.start+from-first.offset,last.start+to-last.offset);
}
function commentState(s){return (s.doc.Comments?items(s.doc.Comments):[]).map(c=>{const r=c.Scope;return {c,start:Number(r.Start),end:Number(r.End),story:Number(r.StoryType),text:String(c.Range.Text),author:String(c.Author),initial:String(c.Initial),quote:bookmarkText(r)};});}
function richTextPlan(s,r,text,cell,scope){
 const map=currentTextMap(s,r),old=map.text;let prefix=0,suffix=0;
 if(/[\r\n\f\x07]/.test(old+text))fail('含批注或删除修订的改写不能跨段落或单元格；请逐段改写，未写入');
 while(prefix<Math.min(old.length,text.length)&&old[prefix]===text[prefix])prefix++;
 while(suffix<Math.min(old.length,text.length)-prefix&&old.at(-1-suffix)===text.at(-1-suffix))suffix++;
 const cut=mappedSpan(s,map,prefix,old.length-suffix),a=Number(cut.Start),b=Number(cut.End),value=text.slice(prefix,text.length-suffix);
 const bookmarks=bookmarkRewritePlan(s,cut,value,{passiveOnly:true,scope});
 const parts=map.parts.flatMap(p=>{const lo=Math.max(a,p.start),hi=Math.min(b,p.end);return lo<hi?[s.doc.Range(lo,hi)]:[];});
 // The insertion is within one of these proven plain fragments. A collapsed range
 // next to an old revision can export empty XML even though Revisions.Count is nonzero.
 for(const part of parts.length?parts:[s.doc.Range(a,a)])s.simple(part,{allowTables:cell,allowInsertions:true,allowComments:true,allowBookmarks:true});
 // A native comment's scope is retained by tracked edits. An interior endpoint has no
 // unambiguous meaning in replacement prose, so it remains a pre-write refusal.
 const comments=commentState(s);
 for(const c of comments){if(c.story!==Number(r.StoryType))continue;
  if(c.start>a&&c.start<b||c.end>a&&c.end<b)fail('批注端点位于改写内部，无法确定改写后的批注范围，未写入');
  if(c.start<=a&&c.end>=b&&(a<b||a>c.start&&a<c.end))c.expected=bookmarkText(s.doc.Range(c.start,a))+value+bookmarkText(s.doc.Range(b,c.end));
 }
 if(Number(r.Comments.Count)&&!comments.length)fail('目标批注集合 Comments 无法完整读取，未写入');
 const affected=comments.filter(c=>c.expected!==undefined);let insertAt=a;
 if(value&&a<b&&affected.length){
  insertAt=parts.flatMap(p=>[Number(p.Start),Math.min(Number(p.Start)+1,Number(p.End)),Number(p.End)]).find(at=>affected.every(c=>at>c.start&&at<c.end));
  if(insertAt===undefined)fail('批注范围内没有可保留锚点的插入位置，未写入');
 }
 return {old,value,cut,a,b,parts,comments,insertAt,bookmarks};
}
async function replaceRichText(s,r,text,{plan,proof}){
 const before=proof?textBefore(s):'',deletions=items(r.Revisions).filter(x=>Number(x.Type)===2).map(x=>({range:x.Range.Duplicate,text:String(x.Range.Text),author:String(x.Author)}));
 const docEnd=Number(s.doc.Content.End);let smart;try{smart=s.app.Options.SmartCutPaste;}catch{}
 try{if(smart!==undefined)s.app.Options.SmartCutPaste=false;await s.tracking(true,async()=>{
  const at=plan.insertAt;
  const spans=plan.parts.flatMap(p=>{const a=Number(p.Start),b=Number(p.End);return a<at&&at<b?[[a,at],[at,b]]:[[a,b]];});
  const end=Number(s.doc.Content.End);if(plan.value){s.touch();s.doc.Range(at,at).InsertBefore(plan.value);}
  const delta=Number(s.doc.Content.End)-end;
  for(const [a,b]of spans.reverse()){s.touch();s.doc.Range(a>=at?a+delta:a,b>at?b+delta:b).Delete();}
 });}finally{if(smart!==undefined)s.app.Options.SmartCutPaste=smart;}
 if(plan.bookmarks.marks.length)restoreTextBookmarks(s,plan.bookmarks);
 for(const d of deletions){const start=Number(d.range.Start),end=Number(d.range.End);let covered=start;
  const stillDeleted=items(d.range.Revisions).filter(x=>Number(x.Type)===2&&String(x.Author)===d.author&&Number(x.Range.StoryType)===Number(d.range.StoryType)).map(x=>[Number(x.Range.Start),Number(x.Range.End)]).sort((a,b)=>a[0]-b[0]);
  for(const [a,b] of stillDeleted){if(a>covered)break;covered=Math.max(covered,b);}
  s.verify(start<end&&covered>=end&&String(d.range.Text)===d.text,true,'原有删除修订');
 }
 const afterComments=commentState(s);s.verify(afterComments.length,plan.comments.length,'原有批注数量');
 for(let i=0;i<plan.comments.length;i++){const c=plan.comments[i],now=afterComments[i];s.verify(Boolean(now&&now.story===c.story&&now.text===c.text&&now.author===c.author&&now.initial===c.initial&&now.quote===(c.expected??c.quote)),true,'原有批注内容和范围文字');
  if(now&&c.story===1){const delta=Number(s.doc.Content.End)-docEnd,a=plan.a,b=plan.b;
   s.verify(now.start,c.start+(c.start>=b&&(a<b||c.start>=a)?delta:0),'原有批注起点');
   s.verify(now.end,c.end+(c.end>=b&&c.end>a?delta:0),'原有批注终点');}
 }
 s.receipt.textChangeMode='tracked_difference';
 if(proof){const raw=String(s.doc.Content.WordOpenXML);s.verify(oneChange(before,bodyText(s,raw),plan.old,text),true,'正文修改');if(s.receipt.ok)s.proofAfterWrite?.(raw);}
 if(!s.receipt.ok)fail('含修订或批注的文字写后验收失败，停止后续修改，不重放','acceptance_failed');
}
const needsRichText=r=>Number(r.Comments?.Count)>0||Number(r.Revisions?.Count)>0&&bookmarkText(r)!==String(r.Text);
export function preflightTextEdit(s,r,text,{cell=false,scope,passiveBookmarksOnly=false}={}){
  const owner=assertCellTextTarget(s,r,scope,cell);
  if(owner&&text.includes('\x07'))fail('改写不能插入单元格结束标记');
  if(needsRichText(r)){const rich=richTextPlan(s,r,text,Boolean(owner),scope);return {old:rich.old,text,cut:rich.cut,value:rich.value,cell:owner,rich};}
  s.simple(r,{allowTables:Boolean(owner),allowInsertions:true,allowBookmarks:true});const old=String(r.Text);
  if(old===text)return {old,text,cell:owner};
  let prefix=0,suffix=0;while(prefix<Math.min(old.length,text.length)&&old[prefix]===text[prefix])prefix++;
  while(suffix<Math.min(old.length,text.length)-prefix&&old[old.length-1-suffix]===text[text.length-1-suffix])suffix++;
  if(old.length!==Number(r.End)-Number(r.Start))fail('文字与原生坐标不一致，未写入');
  const cut=s.doc.Range(Number(r.Start)+prefix,Number(r.End)-suffix),value=text.slice(prefix,text.length-suffix);
  const bookmarks=bookmarkRewritePlan(s,cut,value,{passiveOnly:passiveBookmarksOnly,scope});
  return {old,text,cut,value,cell:owner,bookmarks};
}
export async function replaceRange(s,r,text,signal,{cell=false,scope,passiveBookmarksOnly=false,proof=true,expectedOld}={}){
  await yieldUI(signal);const {old,cut,value,rich,bookmarks}=preflightTextEdit(s,r,text,{cell,scope,passiveBookmarksOnly});
  if(expectedOld!==undefined&&old!==expectedOld)fail('写入前当前文字已变化，停止修改','content_changed');
  if(old===text)return;
  if(rich)return replaceRichText(s,r,text,{plan:rich,proof});
  // A one-shot session's first write compares against the export it was frozen with. A change made since then only
  // makes the single-change proof fail, never pass.
  // The first write of a call starts from the export its pre-write check compared (see Session.run preWrite).
  const before=proof?(s.textProof&&s.textProof.touches===s.touches?s.textProof.text:textBefore(s)):'';
  let smart;try{smart=s.app.Options.SmartCutPaste;}catch{}
  try{if(smart!==undefined)s.app.Options.SmartCutPaste=false;await s.tracking(true,async()=>{s.touch();const at=Number(cut.Start);if(cut.End>cut.Start)cut.Delete();if(value)s.doc.Range(at,at).InsertBefore(value);});}
  finally{if(smart!==undefined)s.app.Options.SmartCutPaste=smart;}
  if(bookmarks.marks.length)restoreTextBookmarks(s,bookmarks);
  s.receipt.textChangeMode='tracked_difference';
  if(proof){const raw=String(s.doc.Content.WordOpenXML),after=bodyText(s,raw);s.verify(oneChange(before,after,old,text),true,'正文修改');if(s.receipt.ok)s.proofAfterWrite?.(raw);
    // The last exact whole-document readback is the next change's baseline. A concurrent text edit
    // therefore fails the next whole-document proof instead of being silently accepted as a new baseline.
    // Only consecutive writes through this path can reuse it; any other touch invalidates the counter.
    s.textProof=s.receipt.ok?{text:after,touches:s.touches}:null;
  }
  if(!s.receipt.ok)fail('文字写后验收失败，停止后续修改','acceptance_failed');
}
// Typed line numbers: 1、 (1) ① and Chinese 一、 （一）. Chinese numerals need brackets or a separator so that
// ordinary text such as “十分重要” is never taken as a number.
const CN='零一二三四五六七八九',CN_RUN='[一二三四五六七八九十零〇]+';
const NUMBER_PREFIX=new RegExp(`^(\\s*)((?:[（(]?\\d+[）)、.．]?)|(?:[（(]${CN_RUN}[）)])|(?:${CN_RUN}[、.．])|[①-⑳])`);
export function chineseNumber(n){if(!Number.isInteger(n)||n<1||n>99)fail('序号超范围');const tens=Math.floor(n/10),ones=n%10;return (tens>1?CN[tens]:'')+(tens?'十':'')+(ones?CN[ones]:'');}
export function parseChineseNumber(text){const t=text.replace(/〇/g,'零');if(t==='零')return 0;const m=/^([一二三四五六七八九])?(十)?([一二三四五六七八九])?$/.exec(t);if(!m||!t||(!m[2]&&m[1]&&m[3]))fail('无法识别中文序号：'+text);return m[2]?(m[1]?CN.indexOf(m[1]):1)*10+(m[3]?CN.indexOf(m[3]):0):CN.indexOf(m[1]||m[3]);}
export function planRenumber(texts,{seed,step=1}={}){
  const targets=texts.map((text,index)=>({index,m:NUMBER_PREFIX.exec(text)})).filter(x=>x.m);
  const pattern=String(seed??targets[0]?.m[2]??'1、'),digits=/\d+/.exec(pattern),cn=!digits&&new RegExp(CN_RUN).exec(pattern),circled=!digits&&!cn&&/[①-⑳]/.exec(pattern);
  if(!digits&&!cn&&!circled)fail('无法识别起始序号：'+pattern);
  const first=digits?Number(digits[0]):cn?parseChineseNumber(cn[0]):circled[0].codePointAt(0)-0x2460+1;
  return targets.map((x,i)=>{const n=first+i*step;let value;
    if(digits){if(n<0)fail('序号超范围');value=pattern.replace(/\d+/,String(n).padStart(digits[0].length,'0'));}
    else if(cn)value=pattern.replace(cn[0],chineseNumber(n));
    else{if(n<1||n>20)fail('序号超范围');value=pattern.replace(circled[0],String.fromCodePoint(0x245f+n));}
    return {index:x.index,start:x.m[1].length,end:x.m[0].length,value};});
}
// Multi-paragraph replacement with the same paragraph count edits each paragraph separately, so paragraph marks
// are never deleted and re-inserted. simple() has rejected fields/revisions/objects, so text offsets equal positions.
async function replaceAcrossParagraphs(s,r,text,signal,options){
  const old=String(r.Text),before=old.split('\r'),after=text.split('\r');
  if(!old.includes('\r')||before.length!==after.length)return replaceRange(s,r,text,signal,options);
  const start=Number(r.Start),offsets=before.reduce((out,part,i)=>[...out,i?out[i-1]+before[i-1].length+1:0],[]);
  for(let i=before.length-1;i>=0;i--)if(before[i]!==after[i])await replaceRange(s,s.doc.Range(start+offsets[i],start+offsets[i]+before[i].length),after[i],signal,options);
}
export function cellBody(s,cell){return cellTextBody(s,cell);}
export function selectionLines(s,r){
  const split=s.cellSelection?s.scopeRanges(r,{body:true}):null;
  const parts=split?split.map(range=>({range,cell:assertCellTextTarget(s,range,r)})):
    Number(r.Tables?.Count)?items(r.Cells).flatMap(cell=>{const body=cellBody(s,cell),a=Math.max(Number(r.Start),Number(body.Start)),b=Math.min(Number(r.End),Number(body.End));return a<b?[{range:s.doc.Range(a,b),cell}]:[];}):[{range:r,cell:null}];
  return parts.flatMap(({range,cell})=>{
    const map=needsRichText(range)?currentTextMap(s,range):null,text=map?.text??String(range.Text),lines=[];
    const native=(from,to)=>{
      const hit=map?mappedSpan(s,map,from,to):s.doc.Range(Number(range.Start)+from,Number(range.Start)+to);
      if(Number(hit.Start)<Number(range.Start)||Number(hit.End)>Number(range.End)||bookmarkText(hit)!==text.slice(from,to))fail('行坐标与当前文字不一致，目标可能含域或复杂对象');
      return hit;
    };
    for(let a=0,i=0;i<=text.length;i++)if(i===text.length||/[\r\v\n\x07]/.test(text[i])){
      if(text.slice(a,i).trim()){const start=a,end=i;lines.push({text:text.slice(start,end),cell,span(from,to){if(!Number.isInteger(from)||!Number.isInteger(to)||from<0||from>to||to>end-start)fail('行内坐标超出当前文字');return native(start+from,start+to);},
        affixPoint(prefix){const offset=prefix?start:end,point=native(offset,offset),at=Number(point.Start),boundary=Number(prefix?range.Start:range.End);
          if(!map&&at!==boundary){const adjacent=prefix?s.doc.Range(at-1,at):s.doc.Range(at,at+1);if(!/^[\r\v\n\x07]/.test(String(adjacent.Text)))fail('行坐标与当前文字不一致，目标可能含域或复杂对象');}
          return point;}});}
      a=i+1;
    }
    return lines;
  });
}
async function writeTextSpans(s,plans,signal,scope){
  for(const {r,value,cell} of plans)preflightTextEdit(s,r,value,{cell,scope});
  for(const {r,value,cell} of plans.sort((a,b)=>Number(b.r.Start)-Number(a.r.Start)))await replaceRange(s,r,value,signal,{cell,scope});
}
// Find against the visible stream when annotations can hide text or consume a native position.
// Split before scanning so an intervening unselected cell can never become part of a hit.
export function findCurrentText(s,r,needle){
  if(!needle)fail('查找文字不能为空');needle=String(needle);const hits=[];
  const selected=s.cellSelection?s.scopeRanges(r,{body:true}):[r];
  for(const part of selected){
    const annotated=Number(part.Revisions?.Count)||Number(part.Comments?.Count);
    const paragraphs=annotated&&!needle.includes('\r')&&s.paragraphs?s.paragraphs(part,false):[];
    const ranges=paragraphs.length?paragraphs.flatMap(p=>{const a=Math.max(Number(part.Start),Number(p.Range.Start)),b=Math.min(Number(part.End),Number(p.Range.End)-1);return b>a?[s.doc.Range(a,b)]:[];}):[part];
    for(const range of ranges){
      if(!needsRichText(range)){hits.push(...findAll(s,range,needle));continue;}
      const raw=String(range.Text),current=currentBody(String(range.WordOpenXML)).replace(/\r$/,end=>raw.endsWith('\r')?end:''),positions=[];
      for(let at=0;(at=current.indexOf(needle,at))>=0;at+=needle.length){positions.push(at);if(hits.length+positions.length>5000)fail('命中超过5000处，请缩小范围');}
      if(!positions.length)continue;
      // A nearby field or image can keep the entire paragraph from mapping to native text.
      // With no revisions, exact plain native hits cannot be deleted-text lookalikes. Use
      // them only when every visible occurrence is accounted for and each hit exports the
      // exact expected text. The write preflight still checks the actual hit and its anchors.
      if(!Number(range.Revisions?.Count)){
        const rawHits=findAll(s,range,needle);
        if(rawHits.length===positions.length&&rawHits.every(hit=>!Number(hit.Fields?.Count)&&!Number(hit.InlineShapes?.Count)&&currentBody(String(hit.WordOpenXML)).replace(/\r$/,end=>needle.endsWith('\r')?end:'')===needle)){hits.push(...rawHits);continue;}
      }
      const map=currentTextMap(s,range);
      for(const at of positions){const hit=mappedSpan(s,map,at,at+needle.length);if(bookmarkText(hit)!==needle)fail('查找命中与当前文字不一致，未写入');hits.push(hit);}
    }
  }
  if(hits.length>5000)fail('命中超过5000处，请缩小范围');return hits.sort((a,b)=>Number(a.Start)-Number(b.Start));
}
export const textHandlers={
  async replace_text(s,a,r,signal){const hits=findCurrentText(s,r,a.find),text=String(a.replace);
    const plans=hits.map(hit=>({hit,plan:preflightTextEdit(s,hit,text,{scope:r})}));
    for(const {hit,plan} of plans.reverse())await (plan.rich?replaceRange:replaceAcrossParagraphs)(s,hit,text,signal,{cell:plan.cell,scope:r});return {matches:hits.length};},
  async delete_text(s,a,r,signal){return textHandlers.replace_text(s,{find:a.find,replace:''},r,signal);},
  async insert_text(s,a,r,signal){const position=['start','before'].includes(a.position)?'start':a.position===undefined||['end','after'].includes(a.position)?'end':fail('position必须start/end/before/after');if(String(a.text).includes('\f'))fail('insert_text不能插入分页符\f：WPS把文字里的\f写成分节符（新增一节），不是分页。让复制的副本另起一页请用duplicate_blocks的page_break_before。','invalid_arguments');const {range,cell}=resolveTextInsertion(s,r,position,r);return replaceRange(s,range,String(a.text),signal,{cell,scope:r});},
  async add_comment(s,a,r,signal){const ranges=a.target_text?findAll(s,r,String(a.target_text)):s.scopeRanges?s.scopeRanges(r,{body:true}):[r];if(ranges.some(x=>x.Start===x.End))fail('批注需要非空选区');for(const h of [...ranges].reverse()){await yieldUI(signal);s.touch();const c=s.doc.Comments.Add(h,String(a.comment_text));s.verify(commentMatches(String(c.Range.Text),String(a.comment_text)),true,'批注');}return {count:ranges.length};},
  async delete_comments(s,a,r){const targets=items(s.doc.Comments).filter(c=>s.contains(c.Scope,r)&&(!a.comment_contains||String(c.Range.Text).includes(a.comment_contains)));for(const c of targets.reverse()){s.touch();c.Delete();}s.verify(items(s.doc.Comments).filter(c=>s.contains(c.Scope,r)&&(!a.comment_contains||String(c.Range.Text).includes(a.comment_contains))).length,0,'删除批注');},
  async highlight_terms(s,a,r,signal){const words=list(a.terms);if(!words.length)fail('terms不能为空');const ranges=words.flatMap(t=>findAll(s,r,String(t)));for(const h of ranges)await s.property(h,'HighlightColorIndex',7,signal);},
  async rewrite_paragraphs(s,a,r,signal){return rewriteParagraphs(s,a,r,signal);},
  async insert_prefix_to_paragraphs(s,a,r,signal){return affix(s,a,r,signal,true);},
  async insert_suffix_to_paragraphs(s,a,r,signal){return affix(s,a,r,signal,false);},
  async set_text_number_separator(s,a,r,signal){const sep=a.separator??'、';if(!['、','.','．'].includes(sep))fail('无效序号分隔符');const changes=[];for(const line of selectionLines(s,r)){const m=/^(\s*[0-9０-９一二三四五六七八九十百]+)([、.．])/.exec(line.text);if(m&&(!a.from_separator||m[2]===a.from_separator)&&m[2]!==sep){const at=m[1].length;changes.push({r:line.span(at,at+1),value:sep,cell:line.cell});}}await writeTextSpans(s,changes,signal,r);},
  async renumber_text(s,a,r,signal){const targets=selectionLines(s,r),plan=planRenumber(targets.map(x=>x.text),{seed:a.seed,step:int(a.step??1,-1000,1000)});const values=plan.map(p=>({r:targets[p.index].span(p.start,p.end),value:p.value,cell:targets[p.index].cell}));await writeTextSpans(s,values,signal,r);}
};
// Rich objects elsewhere in a line do not block an affix: only the insertion point must be plain, and the line's
// computed coordinates must read back exactly (fields shift text offsets, which this check refuses).
export function planAffix(s,a,r,prefix){const value=String(prefix?a.prefix:a.suffix);if(/[\r\v\x07]/.test(value))fail('前后缀不能含段落或单元格标记');return selectionLines(s,r).flatMap(line=>{
    const {text,cell}=line;if(bool(a.skip_if_exists??true)&&(prefix?text.startsWith(value):text.endsWith(value)))return [];
    const k=Math.min(2,text.length),edge=prefix?line.span(0,k):line.span(text.length-k,text.length);
    // An affix may sit beside a field, but cannot be placed into it or across an ambiguous native edge.
    s.simple(edge,{allowTables:Boolean(cell),allowInsertions:true,allowComments:true,allowBookmarks:true});
    const point=line.affixPoint(prefix);preflightTextEdit(s,point,value,{cell,scope:r});return [{r:point,value,cell}];
  });}
async function affix(s,a,r,signal,prefix){for(const x of planAffix(s,a,r,prefix).reverse())await replaceRange(s,x.r,x.value,signal,{cell:x.cell,scope:r});}
// Whole-paragraph rewrites from the expected end state. Every edit is checked before the first write; writes run from
// the last paragraph back so earlier coordinates stay valid, and each changes only the differing middle part.
// A cell paragraph is read without its cell marker, so the export never widens to the row or table.
const inCell=p=>Number(p.Range.Tables.Count)>0;
export const paragraphText=(s,p)=>inCell(p)?s.currentText(Number(p.Range.Start),Number(p.Range.End)-1).replace(/\r$/,''):currentBody(String(p.Range.WordOpenXML)).replace(/\r$/,'');
// Plans exact whole-paragraph edits before any write. collect lists every refused paragraph instead of stopping at
// the first one (transform_paragraphs); either way a single refusal leaves the whole batch unwritten.
export function planEdits(s,r,all,edits,{collect=false}={}){
  const seen=new Set(),refused=[];let bookmarkRefused=false;
  const plan=edits.map((e,n)=>{try{
     if(!e||typeof e!=='object'||Array.isArray(e))fail(`edits第${n+1}项必须是对象`);
     const i=Number(e.paragraph),label=`第${e.paragraph}段`;
     if(!Number.isInteger(i)||i<0||i>=all.length)fail(`paragraph=${e.paragraph}不是本次范围里的段落（共${all.length}段，序号从0开始），请按选区文字重新计数`);
     if(seen.has(i))fail(label+'在edits中重复');seen.add(i);
     if(typeof e.expected_old!=='string'||typeof e.new_text!=='string')fail(label+'的expected_old和new_text必须是字符串');
     const p=all[i].Range,start=Number(p.Start),end=Number(p.End)-1,body=s.doc.Range(start,end);
     if(!(s.authorizedContains?s.authorizedContains(body,r):s.contains(body,r)))fail(label+'只有一部分在选区里，不能整段改写；只改选区内的整段');
     const cell=assertCellTextTarget(s,body,r);
     const current=paragraphText(s,all[i]);
     if(current!==e.expected_old){const same=all.map((_,k)=>k).filter(k=>k!==i&&!seen.has(k)&&paragraphText(s,all[k])===e.expected_old);fail(label+'当前文字与expected_old不一致，未写入。当前文字：'+current.slice(0,300)+(same.length?'；与expected_old一致的段落序号：'+same.slice(0,5).join('、'):''));}
     // Paragraph marks, cell marks and new manual line breaks are structure, not text.
     if(/[\r\n\f\x07]/.test(e.new_text))fail(label+'的new_text不能含段落标记、单元格标记；段内手动换行用\\v');
     if(e.new_text.length>20000)fail(label+'的new_text过长');
     const old=current,text=e.new_text;let prefix=0,suffix=0;
     while(prefix<Math.min(old.length,text.length)&&old[prefix]===text[prefix])prefix++;
     while(suffix<Math.min(old.length,text.length)-prefix&&old[old.length-1-suffix]===text[text.length-1-suffix])suffix++;
     if(old===text)return {i,old,text};
     // Raw end/start matches can accidentally identify a deleted duplicate. Annotated text must use its exact
     // current-to-native map before comparing offsets; keep the edge fast path for ordinary paragraphs.
     const middle=old.slice(prefix,old.length-suffix),at=(a,b,want)=>a>=start&&b<=end&&a<=b&&String(s.doc.Range(a,b).Text)===want;
     const fromEnd=[end-suffix-middle.length,end-suffix],fromStart=[start+prefix,start+prefix+middle.length];
     let span=!needsRichText(body)&&(at(fromEnd[1],end,old.slice(old.length-suffix))&&at(...fromEnd,middle)?fromEnd:at(start,fromStart[0],old.slice(0,prefix))&&at(...fromStart,middle)?fromStart:null);
     if(!span){const map=currentTextMap(s,body);if(map.text===old){const hit=mappedSpan(s,map,prefix,old.length-suffix);span=[Number(hit.Start),Number(hit.End)];}}
     if(!span)fail(label+'改动处附近含域、修订或特殊对象，坐标与当前文字对不上，请改用专门工具');
     const cut=s.doc.Range(...span),value=text.slice(prefix,text.length-suffix);preflightTextEdit(s,cut,value,{cell,scope:r});
     return {i,old,text,cut,cell,value,scope:r};
  }catch(error){const label=`范围第${Number(e?.paragraph)+1}段（paragraph=${e?.paragraph}）`;if(!error.message.startsWith(label))error.message=label+'：'+error.message;if(!collect||!error.code)throw error;bookmarkRefused||=error.code==='bookmark_protected';refused.push(error.message);return null;}});
  if(refused.length)fail(refused.length+'段不能写入，整批未写：'+refused.slice(0,8).join('；')+(refused.length>8?'；另有'+(refused.length-8)+'段':''),bookmarkRefused?'bookmark_protected':'preflight_failed');
  return plan;
}
// Writes a plan from the last paragraph back and reads every planned paragraph again. Without batch, one
// whole-document proof covers all of its writes: the current text before (the pre-write check's export when nothing
// was written since) and after must differ by exactly the planned replacements, in document order. With batch, the
// text before and after the range is exported once before and once after all writes and must read exactly the same;
// expected then also checks the unchanged paragraphs.
// Current text of a native span, '' when empty: the batch proof compares the text before and after the range.
export const outsideText=(s,a,b)=>a<b?currentBody(String(s.doc.Range(a,b).WordOpenXML)):'';
export async function writePlan(s,{all,plan,rangeStart,rangeEnd,docEnd},signal,{batch=false,expected}={}){
  const base={targets:s.receipt.targets,verified:s.receipt.verified},outside=(a,b)=>outsideText(s,a,b);
  const head=batch?outside(0,rangeStart):'',tail=batch?outside(rangeEnd,docEnd):'';
  const writes=plan.filter(x=>x.old!==x.text).map(x=>({x,at:Number(x.cut.Start),old:bookmarkText(x.cut)})).sort((a,b)=>a.at-b.at);
  const before=!batch&&writes.length?textBefore(s):'';
  for(const {x} of [...writes].reverse())await replaceRange(s,x.cut,x.value,signal,{cell:x.cell,scope:x.scope,proof:false});
  if(!batch&&writes.length){const raw=String(s.doc.Content.WordOpenXML),after=bodyText(s,raw);
    s.verify(changesApplied(before,after,writes.map(w=>({old:w.old,text:w.x.value}))),true,'正文修改');
    if(!s.receipt.ok)fail('文字写后验收失败，停止后续修改','acceptance_failed');
    s.textProof={text:after,touches:s.touches};s.proofAfterWrite?.(raw);}
  // The range is live in WPS and grows with an insertion inside it, so the readback starts from the numbers taken before.
  const delta=Number(s.doc.Content.End)-docEnd,now=s.paragraphs(s.doc.Range(rangeStart,rangeEnd+delta),false);
  Object.assign(s.receipt,base);
  if(batch&&(outside(0,rangeStart)!==head||outside(rangeEnd+delta,docEnd+delta)!==tail))s.verify('已变化','不变','范围外内容');
  if(now.length!==all.length){s.verify(now.length,all.length,'段落数');return;}
  for(const x of plan)s.verify(paragraphText(s,now[x.i]),x.text,`第${x.i}段`);
  if(expected){const planned=new Set(plan.map(x=>x.i));for(let i=0;i<expected.length;i++)if(!planned.has(i)){const t=paragraphText(s,now[i]);if(t!==expected[i])s.verify(t,expected[i],`第${i}段`);}}
}
export const editRange=(s,r)=>({all:s.paragraphs(r,false),rangeStart:Number(r.Start),rangeEnd:Number(r.End),docEnd:Number(s.doc.Content.End)});
async function rewriteParagraphs(s,a,r,signal){
  const edits=list(a.edits);if(!edits.length||edits.length>50)fail('edits需要1至50项');
  const at=editRange(s,r),plan=planEdits(s,r,at.all,edits);
  await writePlan(s,{...at,plan},signal);
  return {paragraphs:plan.length,rewritten:plan.filter(x=>x.old!==x.text).length};
}
