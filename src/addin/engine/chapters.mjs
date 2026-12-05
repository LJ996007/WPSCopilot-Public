// Chapter structure and chapter scoping.
// A heading is a main-story paragraph with outline level 1-9 that is not inside a table of contents. A chapter runs
// from its heading to the next heading of the same or a higher level. Matching is exact on normalized current text:
// whitespace removed and 第1章 equal to 第一章; nothing is matched by substring or similarity. Chapter scoping only
// narrows the frozen authorized range and never widens it.
// Phase two: body paragraphs without an outline level whose text starts like a heading (第X章, 第X节, 一、, （一）, 1.1)
// are listed as candidates. A candidate is never matched by number or title; only its read_outline id selects it, and
// a write limited to it waits for the user's confirmation (s.confirmBatch) because its range is inferred.
import {fail,int,currentBody,yieldUI} from './util.mjs';
import {parseChineseNumber} from './text.mjs';

const UNITS='章节篇部分条款';
// Typed numbering at the start of a heading: 第X章/节…, 一、, （一）, 1.1 and 1、/1./1．followed by text.
const TYPED=new RegExp(`^(第[一二三四五六七八九十百零〇两\\d]+[${UNITS}]|[一二三四五六七八九十]+[、.．]|[（(][一二三四五六七八九十\\d]+[）)]|\\d{1,3}(?:[.．]\\d{1,3})+[.．、]?|\\d{1,3}[.．、])[\\s\\u3000]*`);
const squeeze=t=>String(t??'').replace(/[\s　]+/g,'');
// 第1章 and 第一章 compare equal; other numbering compares as written without whitespace.
export function normalizeNumber(t){
 return squeeze(t).replace(/[、.．]$/,'').replace(new RegExp(`^第([一二三四五六七八九十百零〇两\\d]+)([${UNITS}])`),(m,n,unit)=>{if(/^\d+$/.test(n))return '第'+Number(n)+unit;try{return '第'+parseChineseNumber(n.replace(/两/g,'二'))+unit;}catch{return m;}});
}
// Candidate kinds in fixed rank order; the inferred level is the rank among the kinds the document actually uses.
const NUM='[一二三四五六七八九十百零〇两\\d]+',CN='[一二三四五六七八九十]+';
const KINDS=[['chapter',new RegExp(`^第${NUM}(?:[章篇]|部分)`)],['section',new RegExp(`^第${NUM}节`)],['cn',new RegExp(`^${CN}、`)],['paren',new RegExp(`^[（(]${CN}[）)]`)],
 ['dec2',/^\d{1,2}[.．]\d{1,2}(?![.．\d])/],['dec3',/^\d{1,2}[.．]\d{1,2}[.．]\d{1,2}(?![.．\d])/]];
export const CANDIDATE_CHARS=60,CANDIDATE_LIMIT=500;
// The kind of a heading-like body paragraph, or null. Short, one line, a title after the number, not a sentence.
export function candidateKind(text){
 const t=String(text??'').replace(/[\r\x07]+$/,'').trim();if(!t||t.length>CANDIDATE_CHARS||/[\r\v\n\x07\t]/.test(t)||/[。；;，,：:！!？?]$/.test(t))return null;
 for(const [kind,re] of KINDS){const m=re.exec(t);if(m&&t.slice(m[0].length).replace(/^[\s　、.．]+/,''))return kind;}
 return null;
}
export function splitNumber(text){const m=TYPED.exec(text);return m?{number:m[1],title:text.slice(m[0].length)}:{number:'',title:text};}

const headingText=p=>{const r=p.Range;return (Number(r.Revisions?.Count)?currentBody(String(r.WordOpenXML)):String(r.Text)).replace(/[\r\x07]+$/,'');};
// One scan of the main story: every heading with its numbering and current text. Each loop yields to WPS.
export async function scanHeadings(s,signal,{candidates:wantCandidates=false}={}){
 const ps=s.doc.Paragraphs,count=int(ps.Count,0,200000),tocs=[];
 try{const t=s.doc.TablesOfContents;for(let i=1;i<=Number(t.Count);i++){const r=t.Item(i).Range;tocs.push([Number(r.Start),Number(r.End)]);}}catch{}
 const heads=[],found=[];let skipped=0;
 // Walk with Paragraph.Next() like paragraphItems (indexed Item(i) slows down deep in a long document); Item(i+1)
 // is the fallback. Yield often: every paragraph is a synchronous WPS call.
 let next=count?ps.Item(1):null;
 for(let i=1;i<=count&&next;i++){
  if(i%20===0)await yieldUI(signal);
  const p=next;if(i<count){let q=null;try{q=p.Next();}catch{}next=q||ps.Item(i+1);}else next=null;
  const level=Number(p.OutlineLevel);
  if(!(level>=1&&level<=9)){if(wantCandidates&&found.length<=CANDIDATE_LIMIT)candidate(p);continue;}
  const start=Number(p.Range.Start),end=Number(p.Range.End);if(tocs.some(([a,b])=>start>=a&&start<b)){skipped++;continue;}
  const text=headingText(p);let number='',numbering='none',title=text;
  try{const f=p.Range.ListFormat;if(Number(f.ListType)&&String(f.ListString||'').trim()){number=String(f.ListString).trim();numbering='auto';}}catch{}
  if(numbering==='none'){const typed=splitNumber(text);if(typed.number){number=typed.number;title=typed.title;numbering='typed';}}
  heads.push({level,start,end,number,numbering,title:title.trim(),full:(numbering==='auto'?number+' ':'')+text.trim()});
 }
 function candidate(p){
  const raw=String(p.Range.Text);if(raw.length>CANDIDATE_CHARS+2||!candidateKind(raw))return;
  const start=Number(p.Range.Start),end=Number(p.Range.End);if(tocs.some(([a,b])=>start>=a&&start<b))return;
  if(Number(p.Range.Tables?.Count))return;
  const text=headingText(p),kind=candidateKind(text);if(!kind)return;
  const typed=splitNumber(text.trim());found.push({kind,start,end,number:typed.number,numbering:'typed',title:typed.title.trim(),full:text.trim(),inferred:true});
 }
 const docEnd=Number(s.doc.Content.End);
 heads.forEach((h,i)=>{const next=heads.slice(i+1).find(x=>x.level<=h.level);h.chapterEnd=next?next.start:docEnd;h.index=i;
  h.key=h.level+'|'+normalizeNumber(h.number)+'|'+squeeze(h.title);h.occurrence=heads.slice(0,i).filter(x=>x.key===h.key).length+1;});
 heads.forEach(h=>{h.parent=heads.slice(0,h.index).reverse().find(x=>x.level<h.level&&x.chapterEnd>h.start);});
 // A candidate chapter runs to the next candidate of the same or a higher inferred level, or to the next real
 // heading of any level, whichever comes first.
 const truncated=found.length>CANDIDATE_LIMIT,cands=found.slice(0,CANDIDATE_LIMIT),order=KINDS.map(k=>k[0]).filter(k=>cands.some(c=>c.kind===k));
 cands.forEach(c=>{c.level=order.indexOf(c.kind)+1;});
 cands.forEach((c,i)=>{const next=cands.slice(i+1).find(x=>x.level<=c.level),real=heads.find(h=>h.start>c.start);
  c.chapterEnd=Math.min(next?next.start:docEnd,real?real.start:docEnd);c.index=i;c.key='c|'+c.level+'|'+normalizeNumber(c.number)+'|'+squeeze(c.title);c.occurrence=cands.slice(0,i).filter(x=>x.key===c.key).length+1;});
 cands.forEach(c=>{c.parent=cands.slice(0,c.index).reverse().find(x=>x.level<c.level&&x.chapterEnd>c.start);});
 return {heads,tocEntries:skipped,candidates:wantCandidates?cands:null,candidatesTruncated:truncated};
}
const label=h=>h.full||h.title;
const where=h=>`「${label(h)}」（${h.level}级，${h.parent?'位于「'+label(h.parent)+'」下':'顶层'}）`;
const relation=(a,b,r)=>a>=Number(r.Start)&&b<=Number(r.End)?'inside':a<Number(r.End)&&b>Number(r.Start)?'partial':'outside';

export function checkChapter(spec){
 if(!spec||typeof spec!=='object'||Array.isArray(spec))fail('chapter须为对象：{id}或{number,title}');
 for(const k of Object.keys(spec))if(!['id','number','title','occurrence','include_heading'].includes(k))fail('未知chapter字段：'+k+'；只支持id、number、title、occurrence、include_heading');
 if(spec.id===undefined&&spec.number===undefined&&spec.title===undefined)fail('chapter至少给出id、number或title之一（id来自read_outline）');
 for(const k of ['id','number','title'])if(spec[k]!==undefined&&(typeof spec[k]!=='string'||!spec[k].trim()))fail('chapter.'+k+'须为非空文字');
 if(spec.occurrence!==undefined)int(spec.occurrence,1,1000);
 if(spec.include_heading!==undefined&&typeof spec.include_heading!=='boolean')fail('chapter.include_heading须为true或false');
}
// The chapter's native range inside the authorized range r. An id from read_outline is re-resolved by its level,
// numbering, title and occurrence on a fresh scan, so a stale id never carries old coordinates.
// write: the tool changes the document; an inferred (candidate) chapter then needs the user's confirmation.
export async function resolveChapter(s,r,spec,signal,{write=false,scan}={}){
 checkChapter(spec);const ref=spec.id!==undefined?s.outlineIds?.get(spec.id):null;
 if(spec.id!==undefined&&!ref)fail('章节id '+spec.id+' 不是本次任务read_outline返回的，请先调用read_outline','target_not_found');
 if(ref?.candidate&&(spec.number!==undefined||spec.title!==undefined))fail('推断章节只能按read_outline返回的id选用，不要同时给number或title');
 // A multi-chapter operation may supply its one fresh, task-local scan. It must strictly recheck the document
 // after all awaits before writing; this is not a cross-call cache and never reuses old native coordinates.
 const {heads,candidates}=scan||await scanHeadings(s,signal,{candidates:!!ref?.candidate});
 if(ref?.candidate&&!candidates)fail('推断章节需要包含候选的本次完整扫描','target_not_found');
 if(!heads.length&&!ref?.candidate)fail('文档没有设置大纲级别的标题，无法按编号或标题限定章节；可调用read_outline查看按文字编号推断的候选章节（candidates），按其id限定，或请用户选中这一章','target_not_found');
 let found;
 if(ref){found=(ref.candidate?candidates:heads).filter(h=>h.key===ref.key&&h.occurrence===ref.occurrence);if(found.length!==1)fail('文档结构已变化，章节id '+spec.id+' 已失效，请重新调用read_outline','target_not_found');}
 else{
  const number=spec.number===undefined?null:normalizeNumber(spec.number),title=spec.title===undefined?null:squeeze(spec.title);
  found=heads.filter(h=>(number===null||normalizeNumber(h.number)===number&&h.number!=='')&&(title===null||squeeze(h.title)===title||squeeze(label(h))===title||normalizeNumber(label(h))===normalizeNumber(title)));
  if(!found.length){const wanted=squeeze(spec.title??spec.number),near=heads.filter(h=>wanted&&(squeeze(label(h)).includes(wanted)||wanted.includes(squeeze(h.title))&&h.title)).slice(0,5);
   fail('没有找到章节「'+(spec.number??'')+(spec.title??'')+'」（按编号和标题完全一致匹配，不做包含或近似）。'+(near.length?'相近的标题：'+near.map(where).join('；'):'现有标题：'+heads.slice(0,8).map(where).join('；'))+'。可先调用read_outline取得id','target_not_found');}
  if(spec.occurrence!==undefined){const n=int(spec.occurrence,1,1000);if(n>found.length)fail(`只找到${found.length}处匹配的章节，occurrence=${n}超出`,'target_not_found');found=[found[n-1]];}
  if(found.length>1)fail('有'+found.length+'个章节匹配：'+found.map((h,i)=>(i+1)+'. '+where(h)).join('；')+'。请用occurrence指定第几个，或用read_outline返回的id','target_not_found');
 }
 const h=found[0],start=spec.include_heading===false?h.end:h.start,end=h.chapterEnd;
 if(start<Number(r.Start)||end>Number(r.End))fail('章节「'+label(h)+'」不完全在授权范围内，按章节限定不会扩大授权范围','scope_denied');
 if(start>=end)fail('章节「'+label(h)+'」除标题外没有正文','target_not_found');
 if(h.inferred&&write){
  const n=s.paragraphs(s.doc.Range(start,end),false).length,reason=`「${label(h)}」没有设置大纲级别，章节范围是按文字编号推断的（到${h.chapterEnd>=Number(s.doc.Content.End)?'文末':'下一个同级或更高级标题前'}，共${n}段）`;
  const approved=s.confirmBatch?await s.confirmBatch({risk:'inferred_chapter',summary:'在推断的章节「'+label(h)+'」内修改',scope:`限定在：${label(h)}（按文字编号推断，${n}段）`,changed:n,total:n,reason,changes:[],samples:[]},signal):s.validationMode===true;
  if(approved!==true)fail(s.confirmBatch?'你没有确认按推断的章节范围修改，文档未修改':'按推断的章节范围修改需要用户确认，当前界面不能确认，文档未修改','write_denied');
 }
 return {range:s.doc.Range(start,end),heading:h};
}

const PAGE=500;
export const outlineHandlers={
 // Headings only, never body text. Outside document scope only headings touching the authorized range and the
 // headings above it are listed, so the structure answers "which chapter is this in" without reading elsewhere.
 async read_outline(s,a,r,signal){
  if(a.include_candidates!==undefined&&typeof a.include_candidates!=='boolean')fail('include_candidates须为true或false');
  // Candidates need every body paragraph's text: read them when the document has no outline headings or on request.
  const first=a.include_candidates===true?null:await scanHeadings(s,signal),wantCandidates=!first||!first.heads.length&&a.include_candidates!==false;
  const {heads,tocEntries,candidates,candidatesTruncated}=wantCandidates?await scanHeadings(s,signal,{candidates:true}):first,offset=a.offset===undefined?0:int(a.offset,0,200000);
  const whole=s.scope==='document',above=new Set();
  if(!whole)for(const h of heads)if(h.start<=Number(r.Start)&&h.chapterEnd>Number(r.Start))above.add(h);
  const shown=heads.filter(h=>whole||above.has(h)||relation(h.start,h.chapterEnd,r)!=='outside');
  const paragraphs=s.paragraphs(r,false).map(p=>Number(p.Range.Start));
  const ids=s.outlineIds??=new Map(),page=shown.slice(offset,offset+PAGE);
  const items=[];
  for(const h of page){
   await yieldUI(signal);const id='h'+(h.index+1);ids.set(id,{key:h.key,occurrence:h.occurrence});
   const inScope=relation(h.start,h.chapterEnd,r),first=paragraphs.findIndex(x=>x>=h.start&&x<h.chapterEnd),last=paragraphs.findLastIndex(x=>x>=h.start&&x<h.chapterEnd);
   let tables=0;try{tables=Number(s.doc.Range(h.start,h.chapterEnd).Tables.Count);}catch{}
   items.push({id,level:h.level,number:h.number,numbering:h.numbering,title:h.title.slice(0,200),full:label(h).slice(0,220),path:h.parent?'h'+(h.parent.index+1):null,
    heading:[h.start,h.end],range:[h.start,h.chapterEnd],body:[h.end,h.chapterEnd],in_scope:inScope,...first>=0?{paragraphs:[first,last]}:{},tables});
  }
  const next=offset+PAGE<shown.length?offset+PAGE:null;
  // Candidates are listed on the first page only, by the same scope rule as headings.
  let inferred;
  if(candidates&&offset===0){inferred=[];const near=new Set();if(!whole)for(const c of candidates)if(c.start<=Number(r.Start)&&c.chapterEnd>Number(r.Start))near.add(c);
   for(const c of candidates.filter(c=>whole||near.has(c)||relation(c.start,c.chapterEnd,r)!=='outside')){await yieldUI(signal);const id='c'+(c.index+1);ids.set(id,{candidate:true,key:c.key,occurrence:c.occurrence});
    const f=paragraphs.findIndex(x=>x>=c.start&&x<c.chapterEnd),l=paragraphs.findLastIndex(x=>x>=c.start&&x<c.chapterEnd);
    inferred.push({id,source:'text_pattern',inferred_level:c.level,number:c.number,title:c.title.slice(0,200),full:c.full.slice(0,220),path:c.parent?'c'+(c.parent.index+1):null,heading:[c.start,c.end],range:[c.start,c.chapterEnd],in_scope:relation(c.start,c.chapterEnd,r),...f>=0?{paragraphs:[f,l]}:{}});}}
  return {headings:items,total:shown.length,nextOffset:next,toc_entries_excluded:tocEntries,scope:s.scope,
   ...inferred?{candidates:inferred,...candidatesTruncated?{candidates_truncated:true}:{}}:{},
   note:(heads.length?'':'文档没有设置大纲级别的标题；')+(inferred?`candidates是没有大纲级别、按文字编号（第X章、第X节、一、、（一）、1.1）推断的标题，inferred_level按文档用到的编号种类排序，范围到下一个同级或更高级候选或下一个大纲标题前；只有按id选用才生效，不能按编号或标题匹配，用于修改时宿主会请用户确认。${candidatesTruncated?'候选超过'+CANDIDATE_LIMIT+'个，只列出前'+CANDIDATE_LIMIT+'个。':''}`:heads.length?'':'“第X章”等文字只能结合全文判断，不能按章节限定。')+'按章节限定时在run_local_primitive或read_document中传chapter:{id}。paragraphs是本章在授权范围段落编号里的起止序号（与rewrite_paragraphs一致）。range为WPS原生坐标。'+(whole?'':'非全文授权只列出与授权范围相关的标题及其上级标题。')};
 }
};
