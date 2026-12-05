// Read-only navigation from conversation evidence to the document: WPS JS Find, Select and window scrolling only.
// The quote is the locator; a paragraph number or native start offset is only a hint for choosing among hits.
import {currentBody,items} from './engine/util.mjs';

const norm=text=>String(text??'').replace(/[\s\x07　]+/g,'');
const findText=text=>text.replace(/\^/g,'^^').replace(/\t/g,'^t').replace(/\v/g,'^l');
const HEAD=48;

// Model quotes may mark omissions with an ellipsis; each side of it is searched on its own.
export function quotePieces(quote){return String(quote??'').replace(/\r\n?|\n/g,'\r').split(/…+|\.{3,}|\r/).map(x=>x.trim()).filter(Boolean);}

// Hits inside tracked deletions are skipped, as in the engine's findAll.
export function findHits(doc,start,end,text,cap=200){
  const out=[];let pos=start;
  while(pos<end&&out.length<cap){
    const hit=doc.Range(pos,end),f=hit.Find;f.ClearFormatting();
    if(!f.Execute(findText(text),false,false,false,false,false,true,0,false,'',0,false,false,false,false))break;
    const a=Number(hit.Start),b=Number(hit.End);if(a<pos||b>end||b<=a)break;
    let deleted=false;try{deleted=items(hit.Revisions).some(rev=>[2,14].includes(Number(rev.Type))&&rev.Range.Start<b&&rev.Range.End>a);}catch{}
    if(!deleted)out.push({start:a,end:b});pos=b;
  }return out;
}
// The paragraph list the model was shown ([段号] numbering, current text). A quote outside it is not document text,
// for example words from the user's own message, and is never located by a partial match.
export function quoteInText(paragraphs,quote){const text=norm(paragraphs.join(''));const pieces=quotePieces(quote);return pieces.length>0&&pieces.every(p=>text.includes(norm(p)));}
// Which occurrence the model meant: the k-th occurrence in the shown text is the k-th exact match in the document,
// both in document order. WPS paragraph numbers differ from [段号] around tables, so they are not used for this.
function occurrence(paragraphs,paragraph,wanted){
  const n=Number(paragraph);if(!Array.isArray(paragraphs)||!Number.isInteger(n)||n<1||n>paragraphs.length||!wanted||!norm(paragraphs[n-1]).includes(wanted))return null;
  let k=0;for(let i=0;i<n-1;i++){const t=norm(paragraphs[i]);for(let at=t.indexOf(wanted);at>=0;at=t.indexOf(wanted,at+wanted.length))k++;}
  return k;
}

// Returns the located native range. exact=true only when the current text of the range (tracked deletions
// excluded) equals the whole quote; otherwise the range covers the matched beginning only.
// paragraphs: the [段号] list the model was shown; current: the current text it was shown last (defaults to paragraphs).
export function locateQuote(doc,{quote,paragraph,start,paragraphs,current=paragraphs}={}){
  const pieces=quotePieces(quote);if(!pieces.length)return {ok:false,error:'引用原文为空'};
  if(Array.isArray(current)&&!quoteInText(current,quote))return {ok:false,error:'文档里没有这段原文，可能引用的是对话里的文字或改写过的内容'};
  const docEnd=Number(doc.Content.End);let hint=Number.isFinite(Number(start))&&start!==null&&start!==''?Number(start):null;
  const nth=occurrence(paragraphs,paragraph,norm(pieces[0]));
  if(hint===null&&nth===null&&Number(paragraph)>=1){try{if(Number(paragraph)<=Number(doc.Paragraphs.Count))hint=Number(doc.Paragraphs.Item(Number(paragraph)).Range.Start);}catch{}}
  const first=pieces[0],last=pieces.at(-1),single=pieces.length===1,wanted=norm(first);
  const sizes=[...new Set([HEAD,16,8].map(n=>Math.min(n,first.length)))];
  const ordered=hits=>hint===null?hits:[...hits].sort((a,b)=>Math.abs(a.start-hint)-Math.abs(b.start-hint));
  const exactAt=(a,b)=>{try{return norm(currentBody(String(doc.Range(a,b).WordOpenXML)))===wanted;}catch{return false;}};
  let fallback=null;
  if(nth!==null){const found=exactMatches(doc,docEnd,first,nth+1);if(found.length>nth){const m=found[nth];if(single)return {ok:true,...m,exact:true};
    const t=findHits(doc,m.end,Math.min(docEnd,m.start+20000),last.slice(-Math.min(HEAD,last.length)),1)[0];if(t)return {ok:true,start:m.start,end:t.end,exact:false};}}
  // Raw Find text still contains tracked deletions, so a quote of current text that spans one is found through
  // shorter head and tail anchors and accepted only when the current text between them equals the quote.
  for(const n of sizes){
    const head=first.slice(0,n),whole=single&&n===first.length;
    const pools=hint===null?[()=>findHits(doc,0,docEnd,head)]:[()=>findHits(doc,Math.max(0,hint-400),Math.min(docEnd,hint+4000),head,20),()=>findHits(doc,0,docEnd,head)];
    for(const pool of pools){
      const hits=ordered(pool());if(!hits.length)continue;
      for(const h of hits.slice(0,5)){
        // The tail search window bounds the read-back export; it is never used as the selection end.
        let end=h.end;const reach=Math.min(docEnd,h.start+(single?first.length*3+2000:20000));
        if(!whole)for(const m of [...new Set([n,8,4].filter(m=>m<=n))]){const t=findHits(doc,h.start,reach,last.slice(-m),1)[0];if(!t||t.end<h.end)continue;if(single&&exactAt(h.start,t.end))return {ok:true,start:h.start,end:t.end,exact:true};if(end===h.end)end=t.end;}
        else if(exactAt(h.start,end))return {ok:true,start:h.start,end,exact:true};
        fallback??={start:h.start,end:single?h.end:end};
      }
      if(fallback&&!single)break;
    }
    if(fallback&&!single)break;
  }
  // A single quote counts only as an exact match: a partial head or tail match would select unrelated text.
  if(fallback&&!single)return {ok:true,...fallback,exact:false};
  return {ok:false,error:'文档中找不到这段原文，可能已修改：'+first.slice(0,30)};
}
// Exact matches of one quote piece in document order, up to count. Quotes spanning a tracked deletion are matched
// through head and tail anchors and accepted only when the current text between them equals the quote.
function exactMatches(doc,docEnd,text,count){
  const wanted=norm(text),exactAt=(a,b)=>{try{return norm(currentBody(String(doc.Range(a,b).WordOpenXML)))===wanted;}catch{return false;}};
  for(const n of [...new Set([HEAD,16,8].map(n=>Math.min(n,text.length)))]){
    const out=[];let from=0;
    for(const h of findHits(doc,0,docEnd,text.slice(0,n))){
      if(h.start<from)continue;
      if(n===text.length){if(exactAt(h.start,h.end)){out.push(h);from=h.end;}}
      else for(const m of [...new Set([n,8,4].filter(m=>m<=n))]){const t=findHits(doc,h.start,Math.min(docEnd,h.start+text.length*3+2000),text.slice(-m),1)[0];if(t&&t.end>=h.end&&exactAt(h.start,t.end)){out.push({start:h.start,end:t.end});from=t.end;break;}}
      if(out.length>=count)return out;
    }
    if(out.length)return out;
  }
  return [];
}

// Distance in document points from pos down to the top of the line holding at, using the page layout.
function layout(doc){
  const info=(pos,kind)=>Number(doc.Range(pos,pos).Information(kind));
  return {page:pos=>info(pos,3),top:pos=>info(pos,6)};
}
// The anchor is the position about half a window above the target; scrolling it to the window top centers the target.
export function anchorAbove(doc,win,start,end){
  let zoom=100;try{zoom=Number(win.View.Zoom.Percentage)||100;}catch{}
  const height=(Number(win.UsableHeight)-1)*100/zoom;if(!(height>50))return null;
  let pageHeight=842;try{pageHeight=Number(doc.Range(start,start).Sections.Item(1).PageSetup.PageHeight)||842;}catch{}
  const L=layout(doc),page=L.page(start),top=L.top(start);if(!(page>=1)||!(top>=0))return null;
  const gap=10,distance=pos=>{const p=L.page(pos),t=L.top(pos);if(!(p>=1)||!(t>=0))return Infinity;return (page-p)*(pageHeight+gap)+top-t;};
  let size=0;try{const p=L.page(end),t=L.top(end);if(p>=1&&t>=0)size=(p-page)*(pageHeight+gap)+t-top;}catch{}
  const want=Math.max(height*0.15,(height-size-18)/2);
  let lo=Math.max(0,start-8000);if(distance(lo)<want){if(lo===0)return 0;lo=0;if(distance(0)<want)return 0;}
  // Invariant: distance(lo)>=want, distance(hi)<want. Off-screen positions read as unknown count as far enough.
  let hi=start;for(let i=0;i<24&&hi-lo>1;i++){const mid=Math.floor((lo+hi)/2);if(distance(mid)>=want)lo=mid;else hi=mid;}
  return hi;
}

export function showRange(app,doc,start,end){
  const win=app.ActiveWindow,target=doc.Range(start,end);
  target.Select();
  // Bring the target to the bottom first so the text above it is laid out on screen, then pin the anchor to the top.
  try{win.ScrollIntoView(target,false);}catch{}
  let anchor=null;try{anchor=anchorAbove(doc,win,start,end);}catch{}
  try{win.ScrollIntoView(anchor===null?target:doc.Range(anchor,anchor),true);}catch{try{win.ScrollIntoView(target);}catch{}}
  return {centered:anchor!==null};
}

export function jumpToQuote(app,doc,cite){
  const started=Date.now(),found=locateQuote(doc,cite);if(!found.ok)return {...found,ms:Date.now()-started};
  let shown;try{if(!app.ActiveDocument.Range(0,0).IsEqual(doc.Range(0,0)))doc.Activate();}catch{}
  try{shown=showRange(app,doc,found.start,found.end);}catch(e){return {ok:false,error:'跳转失败：'+e.message,ms:Date.now()-started};}
  return {...found,...shown,ms:Date.now()-started};
}
