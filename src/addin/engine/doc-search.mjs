// Locating text inside the authorized range so that a targeted question reads only the parts it needs.
// Native Find runs on the host; only the paragraphs around the hits reach the model. A hit is a lead, never proof of
// absence: other wording does not match, and a word split by a tracked deletion is reported through unlocated.
import {fail,int,items,currentBody,yieldUI} from './util.mjs';
import {scanHeadings} from './chapters.mjs';
import {tableTreeFor} from './grid.mjs';

const MAX_KEYWORDS=8,KEYWORD_CHARS=40,HITS_PER_KEYWORD=300,PAGE=40,TEXT_CHARS=300;
const clean=t=>String(t??'').replace(/[\r\x07]+$/,'');

export function checkKeywords(list){
 if(!Array.isArray(list)||!list.length||list.length>MAX_KEYWORDS)fail(`keywords须为1至${MAX_KEYWORDS}个关键词的数组`);
 const words=[];
 for(const item of list){
  if(typeof item!=='string'||!item.trim())fail('关键词须为非空文字');
  const word=item.trim();
  if(word.length>KEYWORD_CHARS)fail(`关键词不超过${KEYWORD_CHARS}字，不要传整段正文`);
  // ^ starts a Find special code such as ^p, which would search for something else than the written word.
  if(/[\r\n\v\f\x07^]/.test(word))fail('关键词不能含换行、单元格结束标记或^');
  if(!words.includes(word))words.push(word);
 }
 return words;
}
// A window around the first keyword when the paragraph is long. It is display text only: native coordinates are
// never derived from it.
export function clipAround(text,words,limit=TEXT_CHARS){
 if(text.length<=limit)return {text};
 const lower=text.toLowerCase(),at=Math.min(...words.map(w=>lower.indexOf(w.toLowerCase())).filter(i=>i>=0),text.length);
 const start=at>=text.length?0:Math.max(0,Math.min(at-Math.floor(limit/3),text.length-limit));
 return {text:text.slice(start,start+limit),text_clipped:true,paragraph_chars:text.length};
}
export function countOccurrences(text,word){
 const lower=text.toLowerCase(),target=word.toLowerCase();let n=0,at=lower.indexOf(target);
 while(at>=0){n++;at=lower.indexOf(target,at+target.length);}
 return n;
}
// Native Find, case-insensitive, stopping at the cap with a flag instead of failing. Hits overlapping a tracked
// deletion or move-out are not current text.
async function locate(r,word,signal){
 const hits=[],stop=Number(r.End);let pos=Number(r.Start),truncated=false,steps=0;
 while(pos<stop){
  if(++steps%20===0)await yieldUI(signal);
  const hit=r.Duplicate;hit.SetRange(pos,stop);const f=hit.Find;f.ClearFormatting();
  if(!f.Execute(word,false,false,false,false,false,true,0,false,'',0,false,false,false,false))break;
  const start=Number(hit.Start),end=Number(hit.End);if(start<pos||end>stop||end<=start)break;
  const deleted=items(hit.Revisions).some(rev=>[2,14].includes(Number(rev.Type))&&Number(rev.Range.StoryType)===Number(hit.StoryType)&&rev.Range.Start<end&&rev.Range.End>start);
  pos=end;if(deleted)continue;
  if(hits.length>=HITS_PER_KEYWORD){truncated=true;break;}
  hits.push({start,end,word});
 }
 return {hits,truncated};
}
const chapterOf=(list,pos)=>{let found=null;for(const h of list)if(h.start<=pos&&pos<h.chapterEnd)found=h;return found;};
const headingLabel=h=>String(h.full||h.title).slice(0,120);

export const searchHandlers={
 async search_document(s,a,r,signal){
  const words=checkKeywords(a.keywords),offset=a.offset===undefined?0:int(a.offset,0,100000),signature=s.safeSignature();
  const tocs=[];try{const t=s.doc.TablesOfContents;for(let i=1;i<=Number(t.Count);i++){const q=t.Item(i).Range;tocs.push([Number(q.Start),Number(q.End)]);}}catch{}
  const current=s.currentText(Number(r.Start),Number(r.End)),summary=[],all=[];
  for(const word of words){
   await yieldUI(signal);const hits=[];let truncated=false;for(const part of s.scopeRanges?s.scopeRanges(r,{body:true}):[r]){const found=await locate(part,word,signal);hits.push(...found.hits);truncated||=found.truncated;}
   const body=hits.filter(h=>!tocs.some(([x,y])=>h.start>=x&&h.start<y)),occurrences=countOccurrences(current,word);
   // More in the current text than Find located: split by a tracked deletion, or otherwise out of Find's reach.
   summary.push({keyword:word,found:body.length,...hits.length>body.length?{toc_entries_excluded:hits.length-body.length}:{},...truncated?{truncated:true}:{},...!truncated&&occurrences>hits.length?{unlocated:occurrences-hits.length}:{}});
   all.push(...body);
  }
  all.sort((x,y)=>x.start-y.start||x.end-y.end);
  const page=all.slice(offset,offset+PAGE),next=offset+PAGE<all.length?offset+PAGE:null;
  let heads=[],candidates=[],tree=[];
  if(page.length){
   const scan=await scanHeadings(s,signal);heads=scan.heads;
   if(!heads.length)candidates=(await scanHeadings(s,signal,{candidates:true})).candidates||[];
   tree=tableTreeFor(s).map(x=>({path:x.path,start:Number(x.table.Range.Start),end:Number(x.table.Range.End)}));
  }
  const ids=s.outlineIds??=new Map(),grouped=new Map();let steps=0;
  for(const hit of page){
   if(++steps%20===0)await yieldUI(signal);
   const p=s.doc.Range(hit.start,hit.end).Paragraphs.Item(1).Range;
   // Paragraphs.Item returns the whole paragraph even when the hit came from a few selected words.
   // Both evidence and the coordinates handed to read_document must stay in the effective scope.
   const permission=(s.scopeRanges?s.scopeRanges(r,{body:true}):[r]).find(part=>Number(part.Start)<=hit.start&&Number(part.End)>=hit.end);
   if(!permission)continue;
   const start=Math.max(Number(p.Start),Number(permission.Start)),end=Math.min(Number(p.End),Number(permission.End)),scopeClipped=start!==Number(p.Start)||end!==Number(p.End);
   let item=grouped.get(start);
   if(!item){
    const evidence=scopeClipped?s.doc.Range(start,end):p;
    const text=clean(Number(evidence.Revisions?.Count)?currentBody(String(evidence.WordOpenXML)):evidence.Text);
    const owner=tree.filter(t=>t.start<=hit.start&&hit.start<t.end).sort((x,y)=>(x.end-x.start)-(y.end-y.start))[0];
    const head=chapterOf(heads,hit.start),cand=head?null:chapterOf(candidates,hit.start),chapter=head||cand;
    let chapterRef;
    if(chapter){const id=(head?'h':'c')+(chapter.index+1);ids.set(id,head?{key:chapter.key,occurrence:chapter.occurrence}:{candidate:true,key:chapter.key,occurrence:chapter.occurrence});
     chapterRef={id,full:headingLabel(chapter),...chapter.parent?{under:headingLabel(chapter.parent)}:{},...cand?{inferred:true}:{}};}
    item={keywords:[],paragraph:[start,end],text,...scopeClipped?{scope_clipped:true}:{},...owner?{table_index:owner.path}:{},...chapterRef?{chapter:chapterRef}:{},...chapter&&chapter.start===start?{is_heading:true}:{}};
    grouped.set(start,item);
   }
   if(!item.keywords.includes(hit.word))item.keywords.push(hit.word);
  }
  const results=[...grouped.values()].map(({text,...item})=>({...item,...clipAround(text,item.keywords)}));
  // Coordinates are only useful if the document did not change while the search yielded.
  await yieldUI(signal);s.check(false,{cheap:true});
  if(s.safeSignature()!==signature)fail('文档在查找期间发生变化，请重新查找','content_changed');
  return {keywords:summary,hits:results,total:all.length,nextOffset:next,scope:s.scope,
   note:'只是关键词命中的线索，不是相关内容的全部：叫法不同不会命中，页眉页脚和文本框不查找，目录行已排除。没有text_clipped的text就是该段授权范围内的完整当前文字，可直接作为证据，不要再读这一段；scope_clipped表示该段只有一部分获得授权，paragraph坐标也只覆盖该部分。text_clipped为true或需要上下文时再读：单段用read_document传offset=paragraph[0]、end=paragraph[1]，整章传chapter:{id}，表格的行列对应用read_table_model传table_index。found为0只说明这个词没有命中，不能说明文档没有相关要求；unlocated表示当前文字里还有这么多处未能定位。'};
 }
};
