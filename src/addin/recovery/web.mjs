const error=(message,code)=>Object.assign(Error(message),{code});
const norm=s=>String(s??'').normalize('NFKC').toLowerCase().replace(/\s+/g,' ').trim();
const common=new Set(['官网','官方','原文','法规','法律','政策','标准','技术参数','参数','技术规格','规格','说明书','型号','品牌','发布日期','现行','最新','政府采购']);
export function webRequested(text,{allowDocument=false}={}){
 const t=String(text),online=/联网|上网|网上|互联网|网络搜索|网页|官网|官方网站/.test(t);
 if(/(?:不要|无需|禁止|不必|不用|不允许).{0,3}(?:联网|上网|搜索|检索)/.test(t))return false;
 const audit=allowDocument&&/审核|核查|核对|检查/.test(t)&&/法规|法律|合规|品牌|型号|技术参数/.test(t);
 if(!online&&/文中|文档|文件|本文|选区|选中|表格/.test(t)&&!audit)return false;
 if(/查找.{0,8}替换|搜索.{0,8}替换/.test(t)&&!online)return false;
 return online||audit||/搜索|检索/.test(t)||/查询|查一下|查一查|帮我查|查找|查阅/.test(t)&&/法规|法律|政策|标准|品牌|型号|参数|最新|现行|天气|新闻/.test(t);
}
export function webKeywords(value,{userText='',documentText='',allowDocument=false}={}){
 if(typeof value!=='string'||value.trim().length<2||[...value.trim()].length>96||/[\r\n\0]|https?:\/\/|www\.|[@<>]/i.test(value))throw error('请提供2至96字的短检索词，不传正文、网址或邮箱。','invalid_search');
 const q=norm(value),user=norm(userText),doc=allowDocument?norm(documentText):'';
 const parts=q.split(/[\s,，;；、]+/).filter(Boolean);
 if(parts.some(p=>p.length>48||(!common.has(p)&&!user.includes(p)&&!doc.includes(p))))throw error('检索词须来自本次输入；文档词须开启“允许使用授权文档中的关键词”。用空格分隔原文中的短词，不要发送整段正文。','search_terms_not_authorized');
 return value.trim().replace(/\s+/g,' ');
}
// The server additionally resolves and pins DNS before direct body reads.
export function publicWebUrl(value){
 try{const u=new URL(value),host=u.hostname.toLowerCase();if(!['https:','http:'].includes(u.protocol)||u.username||u.password||u.port||host.length>253||!host.includes('.')||/^[\d.]+$/.test(host)||host.includes(':')||/(^|\.)(localhost|local|internal|test|invalid|example|onion)$/.test(host)||/\.(?:localhost|local|internal)$/.test(host)||u.href.length>4096)return null;u.hash='';return u.href;}catch{return null;}
}
const clean=s=>String(s??'').replace(/[\r\n\[\]<>`]/g,' ').replace(/\s+/g,' ').trim().slice(0,220);
export function rememberWebSearch(book,result){
 if(!result?.ok||!Array.isArray(result.items))throw error('网页检索结果无效。','source_format');
 const items=[];for(const row of result.items){const url=publicWebUrl(row.url);if(!url||!/^[a-f0-9]{24}$/.test(row.reference_id||''))continue;
  let item=book.find(x=>x.url===url);if(!item){item={id:book.length+1,url,title:clean(row.title),reference_id:row.reference_id,provider:result.source,retrieved_at:result.retrieved_at,search_date:clean(row.date),read:false};book.push(item);}else item.reference_id=row.reference_id;
  items.push({...row,citation_id:'网页'+item.id});}
 return {...result,items,note:(result.note||'')+' 使用〔网页1〕等编号引用；摘要不是正文证据，重要结论先读取正文。'};
}
export function rememberWebRead(book,result){
 const item=book.find(x=>x.reference_id===result?.reference_id);if(!result?.ok||!item||result.url!==item.url||typeof result.text!=='string'||!result.text.trim())throw error('正文不属于本次检索来源或为空。','source_denied');
 Object.assign(item,{title:clean(result.title)||item.title,read:true,truncated:result.truncated===true,retrieved_at:result.retrieved_at});return {...result,citation_id:'网页'+item.id};
}
// A closing Markdown marker is presentation, not part of a retrieved URL.
// Match the full URL first so genuine URLs ending in *, _ or ~ stay intact.
// Only an exact task-local source URL is trusted; never accept arbitrary prefixes.
export function verifyAnswerLinks(text,urls){
 return String(text??'').replace(/https?:\/\/[^\s)\]）>，。；：！？、”’」』】"'`]+/gi,value=>{
  let url=value,suffix='';
  while(!urls.has(url)&&/[.,;!?*_~]$/.test(url)){suffix=url.at(-1)+suffix;url=url.slice(0,-1);}
  return (urls.has(url)?url:'（链接未核实）')+suffix;
 });
}
export function formatWebAnswer(text,book,{required=false,attempted=false,error='',preserveText=false}={}){
 if(!required&&!attempted)return String(text??'');
 if(!book.length){const note='本次未取得可核对的网页来源'+(error?'：'+clean(error):'')+'。';return preserveText?String(text??'')+'\n\n'+note:note;}
 const urls=new Set(book.map(s=>s.url));
 let out=verifyAnswerLinks(text,urls);
 out=out.replace(/〔\s*网页\s*(\d{1,3})\s*〕/g,(_,n)=>{const s=book.find(s=>s.id===Number(n));return s?`[网页${s.id}](${s.url})`:'（来源未核实）';});
 const cited=new Set([...String(text).matchAll(/〔\s*网页\s*(\d{1,3})\s*〕/g)].map(m=>Number(m[1]))),used=book.filter(s=>s.read||cited.has(s.id)),shown=used.length?used:book;
 out+='\n\n'+shown.map(s=>`- [${s.title||'网页'+s.id}](${s.url}) · ${s.read?'已读正文'+(s.truncated?'（截断）':''):'仅搜索摘要'}`).join('\n');
 if(!book.some(s=>s.read))out+='\n\n尚未取得网页正文，以上信息仅为检索线索。';return out;
}
