import {num,bool,color,size,align,choice,CM,fail,items,currentBody} from './util.mjs';
import {resolveTargets} from './targets.mjs';
import {findAll} from './text.mjs';
const currentOf=range=>currentBody(String(range.WordOpenXML)).replace(/\r$/,'');
// Native Find reads raw text, which still holds tracked deletions. A target whose current text is split by deleted
// text is found through head and tail anchors and accepted only when the current text between them is exactly the
// target; the deleted text inside takes the format too, which changes no current text.
// Anchors of several sizes are tried because an anchor that itself crosses the deleted text is never found; an
// occurrence found by more than one size counts once.
function anchoredHits(s,r,text,found=[]){
 const out=new Map(found.map(hit=>[Number(hit.Start)+':'+Number(hit.End),hit]));
 for(const k of [...new Set([16,8,4,2].map(n=>Math.min(n,text.length-1)))].filter(k=>k>0)){
  for(const head of findAll(s,r,text.slice(0,k))){
   const stop=Math.min(Number(r.End),Number(head.Start)+text.length*3+200);
   for(const tail of findAll(s,s.doc.Range(Number(head.Start),stop),text.slice(-k))){
    if(Number(tail.End)<Number(head.End))continue;
    const span=s.doc.Range(Number(head.Start),Number(tail.End));if(currentOf(span)===text){out.set(Number(span.Start)+':'+Number(span.End),span);break;}
   }
  }
 }
 return [...out.values()].sort((a,b)=>Number(a.Start)-Number(b.Start));
}
export function fontTargets(s,a,r){
 const bases=resolveTargets(s,r,a,s.selector);if(a.target_texts===undefined)return bases;
 if(!Array.isArray(a.target_texts)||!a.target_texts.length||a.target_texts.length>500)fail('target_texts须为1至500个精确文字目标');
 const targets=[];
 for(const target of a.target_texts){
  if(!target||typeof target!=='object'||Array.isArray(target)||Object.keys(target).some(k=>!['text','occurrence'].includes(k))||typeof target.text!=='string'||!target.text||/[\r\n\v\x07]/.test(target.text))fail('文字目标须为{text,occurrence?}，text不能含段落或单元格结束标记');
  const inBase=hit=>bases.some(base=>s.contains(hit,base)),raw=findAll(s,r,target.text).filter(inBase);
  const exact=raw.filter(hit=>currentOf(hit)===target.text),hits=raw.length&&exact.length===raw.length?raw:anchoredHits(s,r,target.text,exact).filter(inBase);
  if(!hits.length)fail(raw.length?'原生查找返回的当前文字与精确目标不符，未执行':'精确文字目标未找到：'+target.text,'target_not_found');
  if(target.occurrence===undefined&&hits.length!==1)fail('精确文字目标不唯一，请指定occurrence或all','target_not_found');
  const n=target.occurrence??1;if(n!=='all'&&(!Number.isInteger(n)||n<1||n>hits.length))fail('occurrence须为命中序号或all');
  targets.push(...n==='all'?hits:[hits[n-1]]);
 }
 targets.sort((a,b)=>Number(a.Start)-Number(b.Start));
 if(targets.some((x,i)=>i&&Number(x.Start)<Number(targets[i-1].End)))fail('精确文字目标重叠或重复，未执行');
 return targets;
}
export function fontProps(a){const props={};for(const [k,p]of Object.entries({chinese_font:'NameFarEast',font_name:'NameFarEast',latin_font:'NameAscii',font_size:'Size',bold:'Bold',italic:'Italic',underline:'Underline',color:'Color'}))if(a[k]!==undefined)props['Font.'+p]=['bold','italic'].includes(k)?bool(a[k])?-1:0:k==='font_size'?size(a[k]):k==='color'?color(a[k]):k==='underline'?(['true','false',true,false].includes(a[k])?(bool(a[k])?1:0):choice(a[k],{none:0,single:1,double:3})):String(a[k]);return props;}
export function paragraphProps(a){const props={};
  for(const [name,prop]of Object.entries({first_line_indent:'FirstLineIndent',left_indent:'LeftIndent',right_indent:'RightIndent',hanging_indent:'FirstLineIndent',space_before:'SpaceBefore',space_after:'SpaceAfter'})){
    const values=['chars','cm','points','lines'].filter(u=>a[name+'_'+u]!==undefined);if(a[name]!==undefined)values.push('legacy');if(values.length>1)fail('同一属性只允许一种单位：'+name);if(!values.length)continue;
    const unit=values[0],v=num(a[unit==='legacy'?name:name+'_'+unit]);if(name.startsWith('hanging')&&v<0)fail('悬挂缩进不能为负');
    const key=unit==='chars'?'CharacterUnit'+prop:unit==='lines'?'LineUnit'+(name==='space_before'?'Before':'After'):prop;
    // WPS keeps an existing character-unit indent (首行缩进2字符) or line-unit spacing (段前0.5行) over a point value:
    // the paragraph then reads chars × font size. A cm/point value clears the unit first (native case body_format_char_indent).
    if(key===prop)props['ParagraphFormat.'+(name.startsWith('space_')?'LineUnit'+(name==='space_before'?'Before':'After'):'CharacterUnit'+prop)]=0;
    props['ParagraphFormat.'+key]=v*(unit==='cm'?CM:1)*(name==='hanging_indent'?-1:1);
    if(name.startsWith('space_'))props['ParagraphFormat.'+prop+'Auto']=0;
  }
  if(Object.keys(a).some(k=>k.startsWith('hanging_indent'))&&Object.keys(a).some(k=>k.startsWith('first_line_indent')))fail('首行和悬挂缩进冲突');
  if(a.alignment!==undefined)props['ParagraphFormat.Alignment']=align(a.alignment);
  if(a.line_spacing_multiple!==undefined&&a.line_spacing_points!==undefined)fail('行距只能用一种方式：倍数line_spacing_multiple或磅值line_spacing_points');
  if(a.line_spacing_rule!==undefined&&a.line_spacing_points===undefined)fail('line_spacing_rule只配合line_spacing_points使用');
  if(a.line_spacing_multiple!==undefined){const multiple=num(a.line_spacing_multiple,0.1,20);props['ParagraphFormat.LineSpacingRule']=multiple===1?0:multiple===1.5?1:multiple===2?2:5;props['ParagraphFormat.LineSpacing']=multiple*12;}
  // Fixed (exact, rule 4) or minimum (at_least, rule 3) line spacing in points, e.g. 固定值28磅.
  if(a.line_spacing_points!==undefined){props['ParagraphFormat.LineSpacingRule']=choice(a.line_spacing_rule??'exact',{exact:4,at_least:3,固定值:4,最小值:3});props['ParagraphFormat.LineSpacing']=num(a.line_spacing_points,1,1584);}
  if(a.outline_level!==undefined)props['ParagraphFormat.OutlineLevel']=['body','正文'].includes(a.outline_level)?10:num(a.outline_level,1,10);
  return props;
}
async function apply(s,r,props,signal){
 for(const path of Object.keys(props))if(path.split('.').reduce((o,k)=>o?.[k],r)===undefined)fail('WPS未提供属性：'+path);
 const rule='ParagraphFormat.LineSpacingRule',spacing='ParagraphFormat.LineSpacing';
 if(props[rule]!==undefined&&props[spacing]!==undefined){s.touch();r.ParagraphFormat.LineSpacingRule=props[rule];r.ParagraphFormat.LineSpacing=props[spacing];await s.readProperty(r,rule,props[rule],signal);await s.readProperty(r,spacing,props[spacing],signal);}
 for(const [path,value]of Object.entries(props))if(path!==rule&&path!==spacing)await s.property(r,path,value,signal);
}
// Batch adjacent body paragraphs or paragraphs proven inside the SAME native cell. Never cross a
// cell boundary, a synthetic row marker, or an unproved/multiple-cell owner. Mixed readbacks still scan.
export function bodyRuns(s,targets){const out=[];let run=null,owner=null;for(const x of targets){let key='body';if(Number(x.Tables.Count)){key=null;const cells=x.Cells;if(Number(cells?.Count)===1){const r=cells.Item(1).Range;if(Number(x.Start)>=Number(r.Start)&&Number(x.End)<=Number(r.End))key=Number(r.Start)+':'+Number(r.End);}}
 if(key!==null&&run&&owner===key&&Number(run.End)===Number(x.Start)){run=s.doc.Range(Number(run.Start),Number(x.End));continue;}if(run)out.push(run);run=key===null?null:x;owner=key;if(key===null)out.push(x);}if(run)out.push(run);return out;}
export const formatHandlers={
  async set_font(s,a,r,signal){const props=fontProps(a);if(!Object.keys(props).length)fail('至少提供一项字体属性');const targets=fontTargets(s,a,r);if(!targets.length)fail('没有满足条件的字体目标','target_not_found');for(const x of targets)for(const path of Object.keys(props))if(path.split('.').reduce((o,k)=>o?.[k],x)===undefined)fail('WPS未提供属性：'+path,'api_unavailable');await s.tracking(false,async()=>{for(const x of targets)await apply(s,x,props,signal);});s.reviewFontProperties??=new Set();for(const path of Object.keys(props))s.reviewFontProperties.add(path.slice(5));return {formattedTargets:targets.map(x=>({start:Number(x.Start),end:Number(x.End),text:String(x.Text)})),properties:props};},
  async set_headings_format(s,a,r,signal){const props=fontProps(a);if(!Object.keys(props).length)fail('缺少格式属性');const targets=s.paragraphs(r).filter(p=>Number(p.OutlineLevel)<10);await s.tracking(false,async()=>{for(const p of targets)await apply(s,p.Range,props,signal);});},
  async set_paragraph_format(s,a,r,signal){
    const props=paragraphProps(a),targets=resolveTargets(s,r,a,s.selector,true);
    if(a.cancel_hanging_indent!==undefined&&bool(a.cancel_hanging_indent)&&Object.keys(a).some(k=>k.startsWith('first_line_indent')||k.startsWith('hanging_indent')))fail('取消悬挂不能同时指定首行缩进');
    if(a.style!==undefined){try{s.doc.Styles.Item(String(a.style));}catch{fail('样式不存在');}}
    if(a.list_type!==undefined)choice(a.list_type,{none:0,bullet:1,number:2});
    const plain=a.style===undefined&&!bool(a.cancel_hanging_indent??false)&&a.outline_delta===undefined&&a.list_type===undefined&&a.list_level===undefined;
    await s.tracking(false,async()=>{for(const x of plain?bodyRuns(s,targets):targets){if(a.style!==undefined){s.touch();x.Style=String(a.style);s.verify(String(x.Style.NameLocal),String(a.style),'样式');}await apply(s,x,props,signal);
      if(bool(a.cancel_hanging_indent??false)&&Number(x.ParagraphFormat.FirstLineIndent)<0)await s.property(x,'ParagraphFormat.FirstLineIndent',0,signal);
      if(a.outline_delta!==undefined)await formatHandlers.set_outline_level(s,{outline_delta:a.outline_delta},x,signal);
      if(a.list_type!==undefined){s.touch();if(a.list_type==='none')x.ListFormat.RemoveNumbers();else if(a.list_type==='bullet')x.ListFormat.ApplyBulletDefault();else x.ListFormat.ApplyNumberDefault();s.verify(a.list_type==='none'?Number(x.ListFormat.ListType)===0:Number(x.ListFormat.ListType)!==0,true,'列表类型');}
      if(a.list_level!==undefined)await s.property(x,'ListFormat.ListLevelNumber',num(a.list_level,1,9),signal);
    }});
    if(bool(a.convert_list_to_text??false)){const {numberingHandlers}=await import('./numbering.mjs');await numberingHandlers.convert_list_to_text(s,a,r,signal);}
  },
  async set_outline_level(s,a,r,signal){const value=a.outline_level??a.outlineLevel??a.heading_level??a.level,delta=a.outline_delta??a.outlineDelta??(a.promote?'promote':a.demote?'demote':undefined);if(value===undefined&&delta===undefined)fail('缺少大纲级别');
   // Outline-driven selection: from_levels filters paragraphs by their CURRENT outline level, so
   // "把全文一级标题改为二级" is one call and never depends on heading text (TOC lines duplicate it).
   let levelWindow=null;if(a.from_levels!==undefined){const m=/^([1-9]|10)(?:-([1-9]|10))?$/.exec(String(a.from_levels).trim());if(!m)fail('from_levels须为级别或区间，如1或1-3');const lo=Number(m[1]),hi=Number(m[2]??m[1]);if(hi<lo)fail('from_levels区间无效');levelWindow=[lo,hi];}
   let ps=s.paragraphs(r);if(levelWindow){ps=ps.filter(p=>{const l=Number(p.OutlineLevel);return l>=levelWindow[0]&&l<=levelWindow[1];});if(!ps.length)fail('授权范围内没有大纲级别'+a.from_levels+'的段落','target_not_found');}
   for(const p of ps){const old=Number(p.OutlineLevel),next=value!==undefined?(['body','正文'].includes(value)?10:num(value,1,10)):Math.max(1,Math.min(10,old+choice(delta,{promote:-1,demote:1,上调:-1,降级:1})));await s.property(p.Range,'ParagraphFormat.OutlineLevel',next,signal);}
   if(levelWindow)return {selected:ps.length};},
  async set_line_spacing(s,a,r,signal){return formatHandlers.set_paragraph_format(s,{line_spacing_multiple:num(a.multiple,0.1,20)},r,signal);}
};
