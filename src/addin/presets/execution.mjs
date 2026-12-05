import {expandTemplate} from './store.mjs';
import {currentBody,discoverCapabilities} from '../engine/util.mjs';
export function reviewApplicability(preset,text=''){
 if(!['CentralizedProcurement','CentralCatalog'].includes(preset?.scopeKey))return {state:'applicable_or_unknown'};
 // Only explicit purchaser/budget declarations count; generic policy mentions,
 // place names, conditions and negative declarations cannot prove affiliation.
 const compact=String(text).replace(/[ \t\u3000]/g,''),clauses=compact.split(/[。；;\r\n\v\x07]/),declared=[];
 for(const c of clauses){const m=/(?:采购人|预算隶属|预算单位性质)(?:[：:]|为|是|系|属于)([^。；;\r\n]{1,50})/.exec(c);if(!m||/^(?:不|非|未|若|如|假设)/.test(m[1])||/(?:如果|假设|若|例如|示例|举例|当)|如$/.test(c.slice(0,m.index)))continue;const value=m[1].split(/[，,]/)[0];if(value.includes('中央预算单位'))declared.push('central');else if(/北京市?(?:[\u4e00-\u9fa5]{1,12}区)?(?:地方|本级|市属|区属|属)?预算单位/.test(value))declared.push('beijing');}
 const kinds=[...new Set(declared)];if(kinds.length!==1)return {state:'unknown',reason:kinds.length?'预算隶属明示冲突':'未读取到可确定的预算隶属明示'};
 const authority=kinds[0],notApplicable=preset.scopeKey==='CentralizedProcurement'?authority==='central':authority==='beijing';return {state:notApplicable?'not_applicable':'applicable',authority,reason:notApplicable?'采购人明示预算隶属与本专项目录不同；只说明不适用，不添加批注':'采购人明示预算隶属匹配，仍需核对品目门槛和例外'};
}
const REVIEW_POLICY=`本次是用户选定的目录专项审核，仅添加批注，不修改正文、格式、表格结构或已有修订。
先读取完整授权范围，再逐项比对参考目录。下面迁移规则中的comment action表示审核发现；必须通过run_local_primitive的add_comment实际落批注，不能只输出JSON冒充已执行。target_text必须是已读取原文中的精确词组；不扩大授权范围。同一原文词组不重复加批注。
以下目录是按元数据标明日期核验的官方来源快照。本次对话没有实时联网时，不得宣称刚刚查询或保证当前仍是最新版；只能说明依据快照的版本、文件号、核验日期和官方来源。涉及目录版本、适用地域、预算单位、金额/性能门槛和例外时必须核对文档事实；缺少决定性事实则标记待核实，不按关键词直接下确定结论。专项明确不适用时不加条件式凑数批注，在答复中说明不适用及依据。中央单位在北京采购不能套用北京市地方预算目录；北京目录也覆盖各区，不能误写仅限市本级。
职业资格目录之外的证书或普通职称不当然违法，不能仅据未命中本地目录就断言“不可以作为评审因素”。应区分职称、职业资格和其他能力证明，结合必要性与现行依据提示核实。本约束优先于迁移规则中的固定批注文案。
仅对与当前专项有关、原文有依据的匹配或风险添加批注。批注说明目录版本、文件号、具体品目或条款、官方来源、核验日期，区分确定匹配、条件不足和待核实事项。普通职称与职业资格不同，国家职业资格目录需结合动态增补；网络目录、集中采购目录和网络安全标识制度不得互相替代。无发现时不添加凑数批注。最后总结已读范围、适用性、实际批注数量和待核实项；未读完不得称全文审核完成。`;
export function buildPresetInstruction({text,selectedText,preset,expandInput=false,mode,now=new Date()}){let instruction=expandInput?expandTemplate(text,selectedText).trim():String(text||'').trim();if(instruction.length>100000)throw Error('展开后的提示词过长，请缩小选区');
 if(mode==='chat')instruction='当前为对话模式：仅读取资料，在回复中给出答案或改写建议，不实际修改文档、添加批注或写出文件。模板中的修改、替换指在回复中展示建议；需执行写入时应提示用户切换Agent。\n'+instruction;
 const time=now.toLocaleString('zh-CN',{timeZone:'Asia/Shanghai',hour12:false});
 if(!preset)return instruction+(expandInput?`\n本次发送时间：${time}（北京时间）。`:'');
 if(preset.kind==='review')return `用户本次选定的专项：${preset.name}\n用户任务：${instruction||'审核当前授权范围，仅添加批注。'}\n\n【官方目录核验快照】\n${preset.template}\n【参考规则结束】\n\n【本次执行约束，覆盖参考规则中的旧输出协议和过度结论】\n${REVIEW_POLICY}\n本次发送时间：${time}（北京时间）。`;
 return `用户本次选定的Agent固定预设：${preset.name}\n${expandTemplate(preset.template,selectedText)}\n\n本次用户任务：\n${instruction}\n本次发送时间：${time}（北京时间）。预设不能扩大文档、文件或修改授权；工具不具备的检索或能力不得声称已执行。`;
}
export function commentOnlyEngine(engine,preset){let declaredText=engine.session?.frozenText||'';if(engine.session?.range)declaredText=currentBody(String(engine.session.range().WordOpenXML));const applicability=reviewApplicability(preset,declaredText),seen=new Set(),available=()=>engine.list().filter(t=>t.readOnly||(t.id==='add_comment'&&applicability.state!=='not_applicable')).map(t=>t.id==='add_comment'?{...t,required:[...new Set([...(t.required||[]),'comment_text','target_text'])],instructions:(t.instructions||'')+' 本专项目标target_text必须为已读取原文中的精确词组；comment_text为批注正文，两者必填。'}:t);return {
 session:engine.session,list:available,
 async auxiliary(name,args={},signal){if(name==='list_local_primitives'){const list=available();return {...discoverCapabilities(list,args),manualActions:[],reviewPolicy:'comments_only',reviewApplicability:applicability};}const out=await engine.auxiliary(name,args,signal);return ['read_selection','read_document'].includes(name)?{...out,reviewApplicability:applicability}:out;},
 async execute(id,args={},scope,signal,selector){const tool=available().find(t=>t.id===id);if(!tool)throw Object.assign(Error('目录审核预设只允许读取和新增批注，该步骤未写入'),{code:'review_write_denied'});if(id==='add_comment'){if(!String(args.target_text||'').trim()||!String(args.comment_text||'').trim())throw Object.assign(Error('专项批注必须提供已读取的精确target_text和批注正文'),{code:'preflight_failed'});if(seen.has(args.target_text))throw Object.assign(Error('本次专项已处理相同原文，停止重复批注'),{code:'duplicate_mutation'});args={...args,comment_text:'【本地目录比对】'+String(args.comment_text||'').replace(/^【本地目录比对】/,'')+(preset?.verifiedOn?'\r【官方依据快照】'+preset.documentNumber+'；'+preset.version+'；核验日期 '+preset.verifiedOn+'；来源：'+preset.sources.join('；'):'')};}
  if(id==='add_comment')args={...args,comment_text:args.comment_text.replace(/\r\n|\n/g,'\r')};const result=await engine.execute(id,args,scope,signal,selector);if(id==='add_comment'){if(result.ok&&!result.changed&&result.data?.count===0)return {...result,ok:false,error:'目标原文未命中，未添加批注',errorCode:'review_target_not_found'};if(result.ok)seen.add(args.target_text);}return result;
 }
};}


