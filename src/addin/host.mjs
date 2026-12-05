import {currentRangeText,captureTaskSelection,taskSelectionText} from './engine/util.mjs';
function currentText(xml){
  const doc=new DOMParser().parseFromString(xml,'application/xml');
  if(doc.getElementsByTagName('parsererror').length)throw Error('无法解析文档回读 XML。');
  const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const body=doc.getElementsByTagNameNS(ns,'body')[0];if(!body)throw Error('文档正文 XML 不完整。');
  function walk(node){
    if(node.namespaceURI===ns&&['del','moveFrom'].includes(node.localName))return '';
    if(node.namespaceURI===ns&&node.localName==='t')return node.textContent;
    if(node.namespaceURI===ns&&node.localName==='tab')return '\t';
    if(node.namespaceURI===ns&&['br','cr'].includes(node.localName))return '\v';
    let out='';for(const child of node.childNodes)out+=walk(child);
    if(node.namespaceURI===ns&&node.localName==='p')out+='\r';return out;
  }
  return walk(body);
}
export function oneChange(before,after,oldText,newText){
  if(after.length!==before.length-oldText.length+newText.length)return false;
  let prefix=0,suffix=0;
  while(prefix<Math.min(before.length,after.length)&&before[prefix]===after[prefix])prefix++;
  while(suffix<Math.min(before.length,after.length)&&before[before.length-1-suffix]===after[after.length-1-suffix])suffix++;
  const lower=Math.max(0,before.length-suffix-oldText.length),upper=Math.min(prefix,before.length-oldText.length);
  if(!oldText){const at=after.indexOf(newText,lower);return at>=0&&at<=upper;}
  for(let at=before.indexOf(oldText,lower);at>=0&&at<=upper;at=before.indexOf(oldText,at+1))
    if(after.slice(at,at+newText.length)===newText)return true;
  return false;
}
// Several changes proven at once: after must equal before with exactly these replacements, given in document order
// and not overlapping, and nothing else changed. Like oneChange it does not need native offsets; candidate positions
// are tried from the first difference backwards, with a step budget (running out reads as not proven, never proven).
export function changesApplied(before,after,changes,budget=400){
  if(!changes.length)return before===after;
  if(after.length!==before.length+changes.reduce((n,c)=>n+c.text.length-c.old.length,0))return false;
  let steps=0;
  const same=(i,j)=>{let n=0;while(i+n<before.length&&j+n<after.length&&before[i+n]===after[j+n])n++;return n;};
  const go=(k,i,j)=>{
    if(++steps>budget)return false;
    if(k===changes.length)return before.length-i===after.length-j&&before.slice(i)===after.slice(j);
    const {old,text}=changes[k],limit=i+same(i,j);
    // p: where this change starts in before; before and after agree on [i,p), so p<=limit.
    for(let p=Math.min(limit,before.length-old.length);p>=i;){
      if(old){p=before.lastIndexOf(old,p);if(p<i)break;}
      else if(text){const q=after.lastIndexOf(text,j+(p-i));if(q<j)break;p=i+(q-j);}
      const q=j+(p-i);
      if(after.startsWith(text,q)&&go(k+1,p+old.length,q+text.length))return true;
      if(steps>budget)return false;p--;
    }
    return false;
  };
  return go(0,0,0);
}
export function replacementText(value){
  const text=value.endsWith('\r')?value.slice(0,-1):value;
  if(!text||/[\r\v\n\x07]/.test(text))throw Error('首版改写支持单段纯文字；新增段落请用插入。');
  return text;
}
export function commentMatches(actual,expected){return actual===expected||actual===expected+'\r';}
export class WpsHost {
  constructor(app){this.app=app;this.docs=[];}
  document(){if(!this.app?.Documents?.Count)throw Error('请先在 WPS 中打开文档。');return this.app.ActiveDocument;}
  same(a,b){try{return !!a.Range(0,0).IsEqual(b.Range(0,0));}catch{return false;}}
  key(doc){
    for(const item of this.docs)if(this.same(item.doc,doc))return item.key;
    const key='doc-'+Date.now()+'-'+Math.random().toString(36).slice(2);this.docs.push({doc,key});return key;
  }
  freeze(){
    const doc=this.document(), selection=captureTaskSelection(this.app),range=selection.cells?doc.Range(selection.start,selection.end):this.app.Selection.Range;
    if(Number(range.StoryType)!==1)throw Error('首版仅支持正文中的选区或光标。');
    const start=Number(range.Start),end=Number(range.End);
    return {doc,key:this.key(doc),name:String(doc.Name),fullName:String(doc.FullName),start,end,selection,text:taskSelectionText(doc,selection,range),rawText:String(range.Text||''),changed:false};
  }
  check(frozen){
    if(!this.same(this.document(),frozen.doc))throw Error('当前文档已切换，已停止操作。请回到原文档重新发送。');
    if(String(frozen.doc.FullName)!==frozen.fullName)throw Error('文档名称或路径已变化，请重新发送。');
    const r=frozen.doc.Range(frozen.start,frozen.end);
    if(!frozen.changed&&String(r.Text||'')!==(frozen.rawText??frozen.text))throw Error('原选区内容已变化，已停止操作。');
    return r;
  }
  preflight(frozen,range){
    if(frozen.doc.ReadOnly||Number(frozen.doc.ProtectionType)!==-1)throw Error('文档只读或受保护。');
    if(Number(range.Tables.Count)>0||Number(range.Fields.Count)>0||Number(range.InlineShapes.Count)>0||Number(range.Bookmarks.Count)>0||Number(range.Revisions.Count)>0||Number(range.Comments.Count)>0)
      throw Error('选区含表格、域、图片、书签、批注或已有修订，简洁版暂不改写此区域。');
    // Fail closed for other rich objects in the exact serialized target.
    if(/<(?:\w+:)?(?:sdt|drawing|pict|object|footnoteReference|endnoteReference|fldChar|moveFrom|moveTo)\b/.test(String(range.WordOpenXML)))
      throw Error('选区包含受保护的复杂对象，此操作已停止。');
  }
  async execute(name,args,frozen,mode,signal){
    if(signal?.aborted)throw Error('任务已取消');
    let range=this.check(frozen),doc=frozen.doc;
    if(name==='read_selection')return {document:frozen.name,start:frozen.start,end:frozen.end,text:frozen.changed?'本轮已写入，请使用工具回执核对。':frozen.text,hasSelection:frozen.end>frozen.start};
    if(name==='read_document'){
      const start=Number(args.offset??0),limit=Number(doc.Content.End);
      if(!Number.isInteger(start)||start<0||start>limit)throw Error('读取位置无效。');
      const end=Math.min(start+4000,limit);return {text:String(doc.Range(start,end).Text),start,end,totalEnd:limit,nextOffset:end<limit?end:null,revisionCount:Number(doc.Revisions.Count),note:'原生正文读取；有修订时可能含历史文字。'};
    }
    if(mode!=='agent')throw Error('对话模式不允许写入。');
    if(frozen.changed)throw Error('本轮已执行一次写入，不重复或追加写入；其他要求请另发一条消息。');
    if(!['replace_selection','insert_text','add_comment','set_font'].includes(name))throw Error('不支持的工具。');
    if(doc.ReadOnly||Number(doc.ProtectionType)!==-1)throw Error('文档只读或受保护。');
    const text=typeof args.text==='string'?args.text.replace(/\r\n|\n/g,'\r'):null;
    if(name!=='set_font'&&(!text||text.length>8000))throw Error('工具文字为空或超过8000字符。');
    if(name!=='insert_text'&&frozen.start===frozen.end)throw Error('此操作需要先选中文字。');
    if(name==='add_comment'){
      frozen.changed=true;
      const comment=doc.Comments.Add(range,text);
      if(!commentMatches(String(comment.Range.Text),text))throw Error('已调用批注接口，但回读不一致，请人工核对；不会重试。');
      return {ok:true,operation:name,message:'已添加批注并核对文字。'};
    }
    if(name==='set_font'){
      const keys=Object.keys(args);if(!keys.length||keys.some(k=>!['name','size','bold'].includes(k)))throw Error('字体参数无效。');
      if(args.size!==undefined&&(!Number.isFinite(args.size)||args.size<5||args.size>72))throw Error('字号必须在5至72磅之间。');
      if(args.bold!==undefined&&typeof args.bold!=='boolean')throw Error('加粗参数无效。');
      if(args.name!==undefined&&(typeof args.name!=='string'||!args.name.trim()||args.name.length>60))throw Error('字体名无效。');
      frozen.changed=true;const old=doc.TrackRevisions;
      try{doc.TrackRevisions=true;if(args.name!==undefined){range.Font.Name=args.name;range.Font.NameFarEast=args.name;}if(args.size!==undefined)range.Font.Size=args.size;if(args.bold!==undefined)range.Font.Bold=args.bold?-1:0;}
      finally{doc.TrackRevisions=old;}
      const bold=range.Font.Bold;
      const pass=(args.name===undefined||(range.Font.Name===args.name&&range.Font.NameFarEast===args.name))&&(args.size===undefined||Number(range.Font.Size)===args.size)&&(args.bold===undefined||(args.bold?(bold===true||bold===-1||bold===1):(bold===false||bold===0)));
      return {ok:pass,operation:name,message:pass?'字体设置已回读确认。':'已执行，字体聚合回读未能确认全部一致，请核对；不会重试。'};
    }
    if(name==='insert_text')range=doc.Range(frozen.end,frozen.end);
    let originalText=frozen.text;
    if(name==='replace_selection'){
      originalText=replacementText(frozen.text);
      if(/[\r\v\x07]/.test(text))throw Error('改写不能新增段落或手动换行，请使用插入。');
      if(originalText.length!==frozen.text.length){
        range=doc.Range(frozen.start,frozen.end-1);
        if(String(range.Text)!==originalText)throw Error('段落边界回读不一致，未执行修改。');
      }
    }
    this.preflight(frozen,range);
    // Whole-body current-text readback catches unintended extra insertions/deletions.
    if(Number(doc.Content.End)>100000)throw Error('首版文字写入验收限10万字符以内文档。');
    const before=currentText(String(doc.Content.WordOpenXML));
    const oldTracking=doc.TrackRevisions;
    let oldSmart;try{oldSmart=this.app.Options.SmartCutPaste;}catch{}
    frozen.changed=true;
    try{
      if(oldSmart!==undefined)this.app.Options.SmartCutPaste=false;
      doc.TrackRevisions=true;
      const at=Number(range.Start);
      if(name==='replace_selection')range.Delete();
      doc.Range(at,at).InsertBefore(text);
    }finally{
      doc.TrackRevisions=oldTracking;
      if(oldSmart!==undefined)this.app.Options.SmartCutPaste=oldSmart;
    }
    const after=currentText(String(doc.Content.WordOpenXML));
    let ok;
    if(name==='replace_selection')ok=oneChange(before,after,originalText,text);
    else ok=oneChange(before,after,'',text);
    if(!ok)throw Error('写入已执行，但最终正文回读未通过，请检查修订；不会自动重试。');
    return {ok:true,operation:name,text,message:'已写入修订，最终正文回读一致。'};
  }
}
