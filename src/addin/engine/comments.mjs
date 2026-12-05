import {items,yieldUI,currentBody} from './util.mjs';
// Read-only comment listing over the host Comments collection. Native evidence (2026-10-31): WPS
// Document.Comments enumerates main-story comments only — a comment added to a header range is not
// in the collection but lives in that header's Range.Comments. Document scope therefore also walks every
// section's headers and footers; a selection never reaches them. Field caps keep one oversized comment
// from filling the model context.
const FIELD_CAP=2000,ITEM_CAP=200;
const clip=s=>s.length>FIELD_CAP?s.slice(0,FIELD_CAP):s;
// wdHeaderFooterIndex: 1 primary, 2 first page, 3 even pages.
const KINDS=[[1,'primary'],[2,'first_page'],[3,'even_pages']];
// Header/footer stories, each once: a header linked to the previous section is the same story and is skipped,
// and a story already listed (same story type, text and comment set) is not walked twice.
async function headerFooterComments(s,signal){
  const out=[],unavailable=[],seen=new Set();let sections;
  try{sections=items(s.doc.Sections);}catch(e){return {out,unavailable:['无法读取分节：'+e.message]};}
  for(const [n,section] of sections.entries()){
    await yieldUI(signal);
    for(const part of ['Headers','Footers'])for(const [index,kind] of KINDS){
      try{
        const hf=section[part].Item(index);if(hf.Exists===false||n>0&&hf.LinkToPrevious===true)continue;
        const range=hf.Range,comments=items(range.Comments);if(!comments.length)continue;
        const key=Number(range.StoryType)+'|'+String(range.Text)+'|'+comments.map(c=>String(c.Author)+':'+String(c.Range.Text)).join('|');
        if(seen.has(key))continue;seen.add(key);
        for(const c of comments)out.push({c,place:{story_name:part==='Headers'?'header':'footer',section:n+1,kind}});
      }catch(e){unavailable.push(`第${n+1}节${part==='Headers'?'页眉':'页脚'}(${kind})批注无法读取：${e.message}`);}
    }
  }
  return {out,unavailable};
}
export const commentHandlers={
  async read_comments(s,a,r,signal){
    // A chapter narrows a document task to its main-story range. The task's original
    // permission must not bypass that target or pull unrelated header/footer comments in.
    const all=s.scope==='document'&&s.chapter===undefined,wanted=c=>(!a.author||String(c.Author)===a.author)&&(!a.exclude_author||String(c.Author)!==a.exclude_author);
    const scoped=items(s.doc.Comments).filter(c=>{
      const scope=c.Scope,story=Number(scope.StoryType);
      if(!all&&(story!==1||!(s.scopeRanges?s.scopeRanges(r):[r]).some(part=>Number(scope.Start)<Number(part.End)&&Number(scope.End)>Number(part.Start))))return false;
      return wanted(c);
    }).map(c=>({c}));
    // If an engine ever listed header comments in Document.Comments too, each one still appears once.
    const id=c=>[Number(c.Scope.StoryType),Number(c.Scope.Start),Number(c.Scope.End),String(c.Author),String(c.Range.Text)].join('|'),listed=new Set(scoped.map(x=>id(x.c)));
    const hf=all?await headerFooterComments(s,signal):{out:[],unavailable:[]};hf.out=hf.out.filter(x=>!listed.has(id(x.c)));
    const list=[];let clipped=0;
    for(const {c,place} of [...scoped,...hf.out.filter(x=>wanted(x.c))]){
      if(list.length%40===0)await yieldUI(signal);
      const scope=c.Scope,story=Number(scope.StoryType);
      const text=String(c.Range.Text).replace(/\r$/,'');
      // Header/footer stories have no w:body, so their quote comes from Scope.Text; main-story quotes exclude tracked deletions like every current-text read.
      const quote=(story===1?currentBody(String(scope.WordOpenXML)):String(scope.Text)).replace(/\r$/,'');
      if(text.length>FIELD_CAP||quote.length>FIELD_CAP)clipped++;
      list.push({index:list.length+1,author:String(c.Author),initials:String(c.Initial),date:c.Date===undefined?undefined:String(c.Date),text:clip(text),quote:clip(quote),start:Number(scope.Start),end:Number(scope.End),story,...place??{},inside:all?true:s.contains(scope,r)});
    }
    return {total:list.length,truncated:list.length>ITEM_CAP,clipped,items:list.slice(0,ITEM_CAP),...all?{header_footer:hf.out.length,...hf.unavailable.length?{unavailable:hf.unavailable}:{}}:{}};
  }
};
