import {items,fail} from './util.mjs';
function selected(s,a,r,all=false){const revisions=items(s.doc.Revisions);return revisions.filter(rev=>{const range=rev.Range,inStory=Number(range.StoryType)===Number(r.StoryType),intersects=inStory&&range.Start<r.End&&range.End>r.Start;
  if(!all&&s.scope!=='document'&&!intersects)return false;if(!all&&s.scope!=='document'&&intersects&&!s.contains(range,r))fail('修订跨越授权范围边界');return (!a.author||String(rev.Author)===a.author)&&(!a.exclude_author||String(rev.Author)!==a.exclude_author);});}
async function change(s,a,r,reject,all=false){const targets=selected(s,a,r,all),before=Number(s.doc.Revisions.Count);for(const rev of targets.reverse()){s.touch();if(reject)rev.Reject();else rev.Accept();}s.verify(s.doc.Revisions.Count,before-targets.length,'修订处理数量');return {processed:targets.length};}
export const revisionHandlers={
  async read_revisions(s,a,r){const revs=selected(s,a,r);return {total:revs.length,truncated:revs.length>200,items:revs.slice(0,200).map(rev=>({author:String(rev.Author),type:Number(rev.Type),story:Number(rev.Range.StoryType),start:Number(rev.Range.Start),end:Number(rev.Range.End),text:String(rev.Range.Text)}))};},
  accept_revisions:(s,a,r)=>change(s,a,r,false),reject_revisions:(s,a,r)=>change(s,a,r,true),accept_all_revisions:(s,a,r)=>change(s,a,r,false,true),reject_all_revisions:(s,a,r)=>change(s,a,r,true,true)
};
