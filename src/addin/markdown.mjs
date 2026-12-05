import MarkdownIt from './vendor/markdown-it.mjs';

// Model output is untrusted. Keep HTML disabled and never fetch inline images.
const md=new MarkdownIt({html:false,breaks:true,linkify:false,typographer:false});
const validateLink=md.validateLink.bind(md);
md.validateLink=url=>/^(https?:\/\/|mailto:|#)/i.test(url)&&validateLink(url);
md.renderer.rules.link_open=(tokens,index,options,env,self)=>{
 tokens[index].attrSet('target','_blank');
 tokens[index].attrSet('rel','noopener noreferrer');
 return self.renderToken(tokens,index,options);
};
md.renderer.rules.image=(tokens,index,options,env,self)=>{
 const token=tokens[index],label=self.renderInlineAsText(token.children,options,env)||'图片';
 const href=token.attrGet('src')||'';
 return md.validateLink(href)?'<a href="'+md.utils.escapeHtml(href)+'" target="_blank" rel="noopener noreferrer">'+md.utils.escapeHtml(label)+'</a>':md.utils.escapeHtml(label);
};
md.renderer.rules.table_open=()=>'<div class="markdown-table" tabindex="0" role="region" aria-label="表格"><table>\n';
md.renderer.rules.table_close=()=>'</table></div>\n';

// Evidence citations 〔第12段：“原文”〕 or 〔“原文”〕 become links that jump to the quoted text in the document.
// They pass through Markdown as inert placeholders, so model text can never inject attributes or markup.
const CITE=/〔\s*(?:第\s*(\d{1,6})\s*段\s*[:：，,]?\s*)?[“"「『]([^”"」』\r\n]{1,300})[”"」』]\s*〕/g;
export function citations(text){return [...String(text??'').matchAll(CITE)].map(m=>({raw:m[0],paragraph:m[1]?Number(m[1]):undefined,quote:m[2]}));}
export function markdownHtml(text){
 const cites=[];const source=String(text??'').replace(CITE,(raw,paragraph,quote)=>{cites.push({raw,paragraph,quote});return `WPSCITE${cites.length-1}X`;});
 const e=md.utils.escapeHtml;
 return md.render(source).replace(/WPSCITE(\d+)X/g,(all,i)=>{const c=cites[Number(i)];if(!c)return all;
  return `<a href="#" class="cite-link" data-quote="${e(c.quote)}"${c.paragraph?` data-paragraph="${e(c.paragraph)}"`:''} title="点击跳转到文档原文">${e(c.paragraph?`第${c.paragraph}段“${c.quote}”`:`“${c.quote}”`)}</a>`;});
}
// Long messages the user sent start collapsed. The full text stays in the page, so it can still be selected and copied.
export const longUserMessage=text=>{const t=String(text??'');return t.length>200||t.split('\n').length>6;};
function collapsibleText(element,text){
 const doc=element.ownerDocument,body=doc.createElement('div'),toggle=doc.createElement('button');
 body.className='message-text collapsed';body.textContent=text;
 toggle.type='button';toggle.className='message-toggle';
 const show=open=>{body.classList.toggle('collapsed',!open);toggle.textContent=open?'收起':`展开全部（共${text.length}字）`;toggle.setAttribute('aria-expanded',String(open));};
 toggle.onclick=()=>show(body.classList.contains('collapsed'));
 show(false);element.replaceChildren(body,toggle);
}
export function setMessageContent(element,text,role='assistant'){
 element.classList.toggle('markdown-body',role==='assistant');
 if(role==='assistant')element.innerHTML=markdownHtml(text);
 else if(role==='user'&&longUserMessage(text))collapsibleText(element,String(text));
 else element.textContent=String(text??'');
}

// A WPS task pane may ignore target="_blank". Open a clicked web link through the
// host instead; ShellExecute can launch programs, so pass it only a validated URL.
export function installMessageLinks(root,{app,onError=()=>{}}={}){
 root.addEventListener('click',event=>{
  const link=event.target?.closest?.('a[href]');
  if(!app||!link||!root.contains(link)||link.classList.contains('cite-link')||event.defaultPrevented||(event.button!==undefined&&event.button!==0))return;
  const raw=link.getAttribute('href')||'';
  if(!/^https?:/i.test(raw))return;
  event.preventDefault();
  try{
   if(!/^https?:\/\/[^\s\\]+$/i.test(raw))throw Error('链接地址无效');
   const url=new URL(raw);
   if(!['http:','https:'].includes(url.protocol)||!url.hostname||url.username||url.password)throw Error('链接地址无效');
   const assist=app.OAAssist;
   if(typeof assist?.ShellExecute!=='function')throw Error('WPS 没有提供打开浏览器的接口');
   assist.ShellExecute(url.href);
  }catch(error){onError(error);}
 });
}
