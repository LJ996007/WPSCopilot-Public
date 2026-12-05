import {verifyAnswerLinks} from './web.mjs';
// Only user-supplied terms, common procurement vocabulary, or (after the explicit setting)
// exact terms from the frozen authorized range may be sent to the public search service.
const common=new Set(['政府采购','采购','采购政策','政府采购政策','政策','招标','公告','采购公告','招标公告','公开招标','竞争性磋商','竞争性谈判','询价']);
const norm=s=>String(s??'').normalize('NFKC').toLowerCase().replace(/\s+/g,' ').trim();
const procurementSite=/中国政府采购网|政府采购网|政采网|\bccgp\.gov\.cn\b/i;
export function procurementRequested(text){
 const t=String(text),site=procurementSite.test(t),lookup=/搜索|检索|搜(?:索|一下|一搜|下)?|查询|查找|查一下|查一查|帮我查|请查|查下|查阅|找一下|找一找|找下/.test(t);
 if(/(?:不要|无需|禁止|不必|不用|不允许).{0,3}(?:联网|上网|搜索|检索|搜一下)|不联网|(?:不要|无需|禁止|不必|不用|不允许)(?:去|在|到|从)?(?:中国政府采购网|政府采购网|政采网)(?:上)?(?:搜|查|检索)/.test(t))return false;
 const documentOnly=/文中|文档(?:中|里|内)|文件(?:中|里|内)|本文|本文件|本文档|当前(?:文档|文件)|这(?:个|份)(?:文档|文件)|选区|选中|表格(?:里|中|内)/.test(t);
 const siteLookup=site&&lookup&&(!documentOnly||/(?:去|到|在|从)(?:中国政府采购网|政府采购网|政采网)/.test(t));
 const online=/联网|上网|网上|互联网|网络|官网|官方网站|官方网页/.test(t)||siteLookup;
 if(documentOnly&&!online)return false;
 return (/采购|招标|投标|公告|政策|法规/.test(t)||site)&&(online||lookup||/政策|法规|公告|采购信息|招标信息|采购法/.test(t)&&/查询|查找|查一下|查一查|帮我查|请查|查下|查阅|最新|近期|最近|实时|现行/.test(t));
}
// A named site stays in its own channel; a negated/document-only request must
// not fall through to general web search when procurementRequested is false.
export function mentionsProcurementSite(text){return procurementSite.test(String(text));}
export function procurementKinds(text){if(!procurementRequested(text))return [];const t=String(text),k=[];if(/政策|法规|规章|条例|办法/.test(t))k.push('policy');if(/公告|招标信息|采购信息|招标(?:链接|网址)|(?:二次|再次|重新|第二次)招标/.test(t))k.push('announcement');return k;}
export function allowedKeywords(keywords,{userText='',documentText='',allowDocument=false}={}){
 if(typeof keywords!=='string'||keywords.trim().length<2||keywords.trim().length>60||/[\r\n\0]|https?:\/\/|www\./i.test(keywords))throw Object.assign(Error('检索词应为2至60字，不能包含网址或换行。'),{code:'invalid_search'});
 const q=norm(keywords),user=norm(userText),doc=allowDocument?norm(documentText):'';
 const parts=q.split(/[\s,，;；、]+/).filter(Boolean);
 if(!parts.length||parts.some(p=>!common.has(p)&&!user.includes(p)&&!(allowDocument&&doc.includes(p))))throw Object.assign(Error(allowDocument?'检索词须来自本次输入或当前授权文档。':'检索词须来自本次输入；如需使用文档关键词，可在任务设置中允许。'),{code:'search_terms_not_authorized'});
 return keywords.trim();
}
function safeUrl(value,kind){try{const u=new URL(value);return u.protocol==='https:'&&u.hostname==='www.ccgp.gov.cn'&&!u.username&&!u.password&&!u.port&&!u.search&&!u.hash&&u.pathname.startsWith(kind==='policy'?'/zcfg/':'/cggg/')&&/\.s?html?$/i.test(u.pathname)?u.href:null;}catch{return null;}}
const safeText=s=>String(s??'').replace(/[\r\n\[\]<>]/g,' ').replace(/\s+/g,' ').trim().slice(0,220);
export function rememberSearch(book,result){
 if(!result?.ok||!Array.isArray(result.items))return result;
 const items=[];
 for(const item of result.items){
  const url=safeUrl(item.url,result.kind);if(!url||typeof item.reference_id!=='string'||!/^[a-f0-9]{24}$/.test(item.reference_id))continue;
  let source=book.find(s=>s.url===url);
  if(!source){source={id:book.length+1,reference_id:item.reference_id,url,title:safeText(item.title),kind:result.kind,source:'中国政府采购网',list_date:safeText(item.list_date),retrieved_at:result.retrieved_at,read:false};book.push(source);}
  else source.reference_id=item.reference_id;
  items.push({...item,citation_id:`来源${source.id}`});
 }
 return {...result,items,note:(result.note||'')+' 引用时使用〔来源编号〕，例如〔来源1〕；重要事实须先读取正文。'};
}
export function rememberRead(book,result){
 if(!result?.ok)return result;const source=book.find(s=>s.reference_id===result.reference_id);
 if(!source||safeUrl(result.url,source.kind)!==source.url)throw Object.assign(Error('来源不属于本次检索结果。'),{code:'source_denied'});
 Object.assign(source,{title:safeText(result.title)||source.title,publisher:safeText(result.publisher),published_at:safeText(result.published_at),retrieved_at:result.retrieved_at,read:true,truncated:result.truncated===true});
 return {...result,citation_id:`来源${source.id}`};
}
export function formatProcurementAnswer(text,book,{attempted=false,required=false,error='',preserveText=false}={}){
 if(!attempted&&!required)return String(text??'');
 if(!book.length){const notice='本次未取得可核对的中国政府采购网来源'+(error?'：'+safeText(error):'')+'；无法据此确认最新情况。';return preserveText?String(text??'')+'\n\n'+notice:notice;}
 const urls=new Set(book.map(s=>s.url));
 let answer=verifyAnswerLinks(text,urls);
 answer=answer.replace(/〔\s*来源\s*(\d{1,3})\s*〕/g,(_,n)=>{const source=book.find(s=>s.id===Number(n));return source?`[来源${source.id}](${source.url})`:'（来源未核实）';});
 const cited=new Set([...String(text??'').matchAll(/〔\s*来源\s*(\d{1,3})\s*〕/g)].map(m=>Number(m[1]))),used=book.filter(s=>s.read||cited.has(s.id)),shown=used.length?used:book;
 const lines=shown.map(s=>`- [${safeText(s.title)||'官方页面'}](${s.url})｜${s.published_at?'页面发布时间 '+s.published_at:s.list_date?'检索页标注日期 '+s.list_date:'日期未识别'}｜${s.read?'已读取正文'+(s.truncated?'（正文截断）':''):'仅检索结果，正文未读取'}`);
 const times=book.map(s=>Date.parse(s.retrieved_at)).filter(Number.isFinite),last=times.length?new Date(Math.max(...times)+8*60*60*1000).toISOString().slice(0,16).replace('T',' ')+'（北京时间）':'';
 return answer+'\n\n**来源：**\n'+lines.join('\n')+'\n\n'+(last?'检索时间：'+last+'。':'')+'检索范围：中国政府采购网当前结果页，可能存在遗漏或更新延迟；政策是否仍然有效须结合官方原文核对。';
}
