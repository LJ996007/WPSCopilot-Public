// Understanding card (plan item 一): before its first write the Agent states its goal, scope, assumptions and
// optional expected paragraphs. The host checks the card against the frozen scope and decides the risk itself:
// the model can raise a risk, never lower one the host detects. High risk waits for the user's click.
import {styleOf} from './policy.mjs';

export const structureTools=Object.freeze(['reorder_document_blocks','insert_table','delete_table','insert_table_row','delete_table_row','insert_table_column','delete_table_column','merge_table_cells','split_table_cell','split_table','merge_tables','convert_text_to_table','convert_table_to_text','sort_table','deduplicate_table_rows','transpose_table','insert_table_rows_with_content']);
export const BATCH_PARAGRAPHS=20,LARGE_DELETION=0.3;
export const riskNames=Object.freeze({deletion:'大段删除（超过范围内文字的30%）',structure:'文档结构变化',batch:`超过${BATCH_PARAGRAPHS}段的批量改写`,model:'模型判断为高风险',inferred_chapter:'按文字编号推断的章节范围'});
const invalid=message=>{throw Object.assign(Error(message),{code:'understanding_invalid'});};
const words=(v,max)=>typeof v==='string'&&!!v.trim()&&v.length<=max;
const array=v=>{if(v===undefined||v==='')return [];if(typeof v==='string')try{v=JSON.parse(v);}catch{return null;}return Array.isArray(v)?v:null;};

// paragraphs: current text of each paragraph in the frozen scope, in rewrite_paragraphs order.
export function checkUnderstanding(a,{paragraphs,scopeLength,style}){
 const st=styleOf(style),index=v=>Number.isInteger(v)&&v>=0&&v<paragraphs.length;
 if(!words(a.goal,300))invalid('goal需要一句话目标（300字以内）');
 if(!words(a.scope,300))invalid('scope需要说明涉及哪些段落或表格（300字以内）');
 const assumptions=array(a.assumptions),targets=array(a.paragraphs),expected=array(a.expected);
 if(!assumptions||assumptions.length>3||assumptions.some(x=>!words(x,200)))invalid('assumptions最多3条，每条200字以内');
 if(!['low','high'].includes(a.risk))invalid('risk只能是low或high');
 if(!targets||targets.some(v=>!index(v)))invalid(`paragraphs只能列出本次范围里的段落序号（0至${paragraphs.length-1}）`);
 if(!expected||expected.length>50||expected.some(x=>!x||!index(x.paragraph)||typeof x.new_text!=='string'))invalid(`expected最多50项{paragraph,new_text}，paragraph为本次范围里的段落序号（0至${paragraphs.length-1}）`);
 const removed=expected.reduce((n,x)=>n+Math.max(0,paragraphs[x.paragraph].length-x.new_text.length),0),risks=[];
 if(a.large_deletion===true||scopeLength>0&&removed/scopeLength>LARGE_DELETION)risks.push('deletion');
 if(st.confirmStructure&&a.structure_change===true)risks.push('structure');
 // Batch risk counts rewritten paragraphs, not paragraphs merely listed (comments, formats).
 if(st.confirmBatch&&expected.length>BATCH_PARAGRAPHS)risks.push('batch');
 // Bold confirms only large deletions; the other styles also honour the model's own caution.
 if(a.risk==='high'&&!risks.length&&st.confirmStructure)risks.push('model');
 return {goal:a.goal.trim(),scope:a.scope.trim(),paragraphs:targets,assumptions:assumptions.map(x=>x.trim()),expected,structure_change:a.structure_change===true,large_deletion:a.large_deletion===true,
  risk:risks.length?'high':'low',risks,reasons:[...risks.map(r=>riskNames[r]),...a.risk==='high'&&a.risk_reason?[String(a.risk_reason).slice(0,200)]:[]]};
}
// The risk a write carries in this style, or null. A confirmed card must already cover it.
export function writeRisk(tool,args,{style,scopeLength=0}={}){
 const st=styleOf(style);
 if(st.confirmStructure&&structureTools.includes(tool))return 'structure';
 if(tool==='rewrite_paragraphs'){const edits=array(args?.edits)||[];
  const removed=edits.reduce((n,e)=>n+(typeof e?.expected_old==='string'&&typeof e?.new_text==='string'?Math.max(0,e.expected_old.length-e.new_text.length):0),0);
  if(scopeLength>0&&removed/scopeLength>LARGE_DELETION)return 'deletion';
  if(st.confirmBatch&&edits.length>BATCH_PARAGRAPHS)return 'batch';}
 return null;
}
// transform_paragraphs knows its edits only after the sandbox ran, so the host computes this risk from the results.
export function transformRisk({removed=0,changed=0,scopeLength=0,style}={}){
 const st=styleOf(style);
 if(scopeLength>0&&removed/scopeLength>LARGE_DELETION)return 'deletion';
 if(st.confirmBatch&&changed>BATCH_PARAGRAPHS)return 'batch';
 return null;
}
export function understandingText(card){return card?.assumptions?.length?'\n所做假设：'+card.assumptions.join('；'):'';}
