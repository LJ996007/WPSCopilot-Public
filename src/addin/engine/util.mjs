import {modelTools} from '../tools.mjs';
export const CM=72/2.54;
// Request-only registry retrieval: never use document text as a discovery query.
export function relatedCapabilities(all,query,limit=4){
 const text=String(query||'').toLowerCase(),terms=new Set(text.match(/[a-z][a-z0-9_]+/g)||[]);
 for(const word of text.match(/[\u3400-\u9fff]+/g)||[])for(let n=2;n<=4;n++)for(let i=0;i+n<=word.length;i++)terms.add(word.slice(i,i+n));
 return all.filter(c=>c.status!=='retired').map(c=>({c,score:[...terms].reduce((n,t)=>n+([c.id,c.title,c.instructions,...c.required||[],...c.optional||[]].join(' ').toLowerCase().includes(t)?t.length:0),0)})).filter(x=>x.score>0).sort((a,b)=>b.score-a.score).slice(0,limit).map(x=>x.c);
}
export function discoverCapabilities(all,args={}){
 // Direct read tools share the model's schema; discovery must not invent a second contract.
 if(args.primitive_id||args.query)all=[...all,...modelTools('chat').filter(t=>['read_selection','read_document','read_table_model'].includes(t.function.name)).map(({function:f})=>({id:f.name,title:f.description,readOnly:true,status:'read_only_available',required:f.parameters.required,optional:Object.keys(f.parameters.properties).filter(k=>!f.parameters.required.includes(k)),parameters:f.parameters,instructions:f.description,invocation:'direct_tool'}))];
 const detailed=!!args.primitive_id||!!args.query,items=args.primitive_id?all.filter(c=>c.id===args.primitive_id):args.query?relatedCapabilities(all,args.query,6):all.map(({id,title,readOnly,status})=>({id,title,readOnly,status}));
 return {items,manualActions:detailed?[]:all.filter(c=>c.group==='manual').map(c=>({id:c.id,title:c.title})),note:'优先使用匹配工具。取得参数后直接读取必要目标并执行，不要逐项遍历无关工具。manual:工具也通过run_local_primitive调用。'};
}
export function fail(message,code='preflight_failed'){throw Object.assign(new Error(message),{code});}
export function num(v,min=-1e6,max=1e6){const n=Number(v);if(!Number.isFinite(n)||n<min||n>max)fail('数值无效：'+v);return n;}
export function int(v,min=1,max=1e6){const n=num(v,min,max);if(!Number.isInteger(n))fail('必须为整数：'+v);return n;}
export function bool(v){if(v===true||v==='true'||v===1||v==='1')return true;if(v===false||v==='false'||v===0||v==='0')return false;fail('布尔值无效：'+v);}
export function json(v,fallback){if(v===undefined)return fallback;if(typeof v!=='string')return v;try{return JSON.parse(v);}catch{fail('JSON 参数无效');}}
export function list(v){if(v===undefined||v==='')return [];const a=typeof v==='string'?(v.trim().startsWith('[')?json(v):v.split(/[,，]/)):v;if(!Array.isArray(a))fail('需要数组');return a;}
export function items(collection){const n=int(collection.Count,0,100000);return Array.from({length:n},(_,i)=>collection.Item(i+1));}
// Paragraphs in collection order by walking Next(): WPS Paragraphs.Item(i) slows down the further it reaches into a
// long document, so indexed loops over a whole document grow quadratically. Item(i+1) is the fallback.
export function paragraphItems(ps){const n=int(ps.Count,0,200000),out=[];let p=n?ps.Item(1):null;for(let i=1;i<=n;i++){out.push(p);if(i<n){let q=null;try{q=p.Next();}catch{}p=q||ps.Item(i+1);}}return out;}
export function cleanCell(text){const s=String(text);if(s.endsWith('\r\x07'))return s.slice(0,-2);if(s.endsWith('\x07'))return s.slice(0,-1);return s.replace(/\r$/,'');}
export function color(v){if(typeof v==='number')return int(v,-16777216,16777215);const names={black:'#000000',white:'#ffffff',red:'#ff0000',blue:'#0000ff',yellow:'#ffff00',黑色:'#000000',红色:'#ff0000'};const s=names[v]||String(v);if(!/^#[\da-f]{6}$/i.test(s))fail('颜色须为#RRGGBB');return parseInt(s.slice(1,3),16)+(parseInt(s.slice(3,5),16)<<8)+(parseInt(s.slice(5,7),16)<<16);}
export function size(v){const map={初号:42,小初:36,一号:26,小一:24,二号:22,小二:18,三号:16,小三:15,四号:14,小四:12,五号:10.5,小五:9,六号:7.5,小六:6.5,七号:5.5,八号:5};return num(map[v]??v,1,1638);}
export function choice(v,map){if(!Object.hasOwn(map,String(v)))fail('不支持的取值：'+v);return map[v];}
export const align=v=>choice(v,{left:0,center:1,right:2,justify:3,distributed:4,左:0,居中:1,右:2});
export function digest(s){let a=2166136261,b=5381;for(let i=0;i<s.length;i++){a=Math.imul(a^s.charCodeAt(i),16777619);b=Math.imul(b,33)^s.charCodeAt(i);}return s.length+':'+(a>>>0)+':'+(b>>>0);}
export function sameValue(a,b){if(typeof b==='number')return Number.isFinite(Number(a))&&Math.abs(Number(a)-b)<0.05;return String(a)===String(b);}
export function canonical(value){if(Array.isArray(value))return '['+value.map(canonical).join(',')+']';if(value&&typeof value==='object')return '{'+Object.keys(value).sort().map(k=>JSON.stringify(k)+':'+canonical(value[k])).join(',')+'}';return JSON.stringify(value);}
export function operationKey(id,args,scope,session){
  const numeric=new Set(['row','column','start_row','start_column','end_row','end_column','table_index','second_table_index','anchor_row','rows','columns','before_row','copy_format_from','capability_version','header_rows']);
  const normalized={};for(const [key,value]of Object.entries(args)){let v=value;if(key.endsWith('_json'))v=json(v);else if(numeric.has(key)&&typeof value==='string'&&/^\d+$/.test(value))v=Number(value);else if(['include_heading','skip_if_exists','descending','ignore_case','trim'].includes(key))v=bool(value);normalized[key]=v;}
  if(id==='insert_table_rows_with_content'){const ref=session?.references?.get(String(args.table_reference));if(ref){normalized.table_index=ref.index;delete normalized.table_reference;}normalized.position??='after';normalized.copy_format_from??=normalized.anchor_row;}
  if(['insert_table_row','insert_table_column'].includes(id))normalized.position??='after';
  if(id==='reorder_document_blocks'){normalized.block_kind??='heading';if(normalized.operation==='swap'){const names=[normalized.source_heading,normalized.target_heading].sort();[normalized.source_heading,normalized.target_heading]=names;}}
  // The same arguments limited to another chapter or selector are a different operation, not a replay.
  return canonical({id,args:normalized,scope,...session?.chapter!==undefined?{chapter:session.chapter}:{},...session?.selector!==undefined?{selector:session.selector}:{}});
}
// Chromium clamps chained setTimeout(0) to 4ms or more, so per-item yields add seconds to long loops.
// Cancellation is checked on every call; the panel gets a real macrotask at most every 30ms.
let lastYield=0;
export async function yieldUI(signal){if(signal?.aborted)throw new DOMException('已取消','AbortError');if(Date.now()-lastYield<30)return;await new Promise(r=>setTimeout(r,0));lastYield=Date.now();}
export const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export function parseXml(xml){const d=new DOMParser().parseFromString(xml,'application/xml');if(d.getElementsByTagName('parsererror').length)fail('OOXML解析失败');return d;}
export const normalizedWordXml=xml=>normalizeWordDom(parseXml(xml));
// Normalizes a parsed export in place and serializes it. Body text is unaffected (markers, font descriptors and
// repeated row defaults carry no text), so currentBodyOf can still read the same document afterwards.
export function normalizeWordDom(d){
  // WPS may alternate the order of coincident bookmark/comment markers while
  // exporting a large document. Only adjacent markers of the same boundary
  // direction are equivalent: keep IDs, attributes, content and marker order
  // within each kind. Never move a marker across a run or across start/end.
  for(const kinds of [['bookmarkStart','commentRangeStart'],['bookmarkEnd','commentRangeEnd']]){
    const parents=new Set(kinds.flatMap(k=>Array.from(d.getElementsByTagNameNS(W,k)).map(n=>n.parentNode)));
    const eligible=n=>n?.nodeType===1&&n.namespaceURI===W&&kinds.includes(n.localName);
    for(const parent of parents)for(let n=parent.firstChild;n;){
      if(!eligible(n)){n=n.nextSibling;continue;}
      const group=[];while(eligible(n)){group.push(n);n=n.nextSibling;}const stop=n;
      if(new Set(group.map(x=>x.localName)).size>1)for(const kind of kinds)for(const marker of group.filter(x=>x.localName===kind))parent.insertBefore(marker,stop);
    }
  }
  // Showing tracked edits lazily registers UI fonts in fontTable.xml. These
  // descriptors are not formatting; actual font choices remain in runs/styles/
  // themes. Keep embedded-font mappings and all embedded binary payloads.
  for(const fonts of Array.from(d.getElementsByTagNameNS(W,'fonts'))){
    for(const font of Array.from(fonts.childNodes)){
      if(font.namespaceURI!==W||font.localName!=='font')continue;
      const embeds=Array.from(font.childNodes).filter(n=>n.namespaceURI===W&&/^embed/.test(n.localName));
      if(!embeds.length)fonts.removeChild(font);
      else for(const child of Array.from(font.childNodes))if(!embeds.includes(child))font.removeChild(child);
    }
  }
  // WPS alternates between inherited and explicitly repeated row table defaults
  // during export. Remove only properties that exactly equal this table's defaults.
  for(const rowProps of Array.from(d.getElementsByTagNameNS(W,'tblPrEx'))){
    let table=rowProps.parentNode;while(table&&!(table.namespaceURI===W&&table.localName==='tbl'))table=table.parentNode;
    const defaults=Array.from(table?.childNodes??[]).find(n=>n.namespaceURI===W&&n.localName==='tblPr');
    if(!defaults)continue;
    for(const prop of Array.from(rowProps.childNodes))if(Array.from(defaults.childNodes).some(n=>n.isEqualNode(prop)))rowProps.removeChild(prop);
    if(!rowProps.childNodes.length)rowProps.parentNode.removeChild(rowProps);
  }
  return new XMLSerializer().serializeToString(d);
}
// A paragraph whose mark is a tracked deletion (w:pPr/w:rPr/w:del|moveFrom) merges into the next one in the current text.
const wChild=(n,name)=>Array.from(n?.childNodes||[]).find(c=>c.namespaceURI===W&&c.localName===name);
const markDeleted=p=>{const rPr=wChild(wChild(p,'pPr'),'rPr');return Boolean(wChild(rPr,'del')||wChild(rPr,'moveFrom'));};
export const currentBody=xml=>currentBodyOf(parseXml(xml));
// Native Range.Text includes tracked deletions. Partial exports may append one paragraph mark;
// keep the same native-boundary handling for task snapshots and quick-preset expansion.
export function currentRangeText(range,xml){
 const raw=String(range.Text||'');let revisions=0;try{revisions=Number(range.Revisions.Count);}catch{}
 if(!revisions)return raw;let text;try{text=currentBody(xml??String(range.WordOpenXML));}catch{return raw;}
 if(!raw.endsWith('\r')&&text.endsWith('\r'))text=text.slice(0,-1);return text.length<=raw.length?text:raw;
}
export const nativeBounds=r=>({start:Number(r.Start),end:Number(r.End),story:Number(r.StoryType)});
export function nativeContains(r,base){
 const a=nativeBounds(r),b=nativeBounds(base);
 return a.story===b.story&&Number.isInteger(a.start)&&Number.isInteger(a.end)&&a.start<=a.end&&a.start>=b.start&&a.end<=b.end;
}
export function captureNativeCells(selection){
 const collection=selection.Cells;if(!collection)return [];
 if(Number(collection.Count)>5000)fail('选中单元格超过5000个，请缩小范围');
 const all=[...new Map(items(collection).map(c=>{const b=nativeBounds(c.Range);return [JSON.stringify(b),b];})).values()].sort((a,b)=>a.start-b.start);
 if(all.some(c=>c.story!==1||!Number.isInteger(c.start)||!Number.isInteger(c.end)||c.start>=c.end))fail('无法准确读取选中的单元格，请重新选择');
 return all;
}
export function bindSelectionCells(doc,selection){
 return selection?.restrictCells?selection.cells.map(c=>({range:doc.Range(c.start,c.end),cell:doc.Range(c.cellStart,c.cellEnd)})):null;
}
export function selectionParts(s,r,{body=false,selection=s.cellSelection}={}){
 if(!selection)return [r];
 const target=nativeBounds(r);
 return selection.flatMap(({range,cell})=>{
  const c=nativeBounds(cell),part=nativeBounds(range);if(part.story!==target.story||c.story!==target.story)return [];
  const end=Math.min(part.end,body?c.end-1:Infinity),a=Math.max(target.start,part.start),b=Math.min(target.end,end);
  const point=target.start===target.end&&a>=part.start&&a<=end&&a<c.end;
  const empty=part.start===end&&target.start<=part.start&&target.end>part.start;
  return b>a||b===a&&(point||empty)?[s.doc.Range(a,b)]:[];
 });
}
export function selectionContains(r,selection){
 if(!selection)return true;
 const {start,end}=nativeBounds(r);
 return selection.some(c=>nativeContains(r,c.range)&&(start!==end||start<Number(c.cell.End)));
}
export function assertAuthorizedRange(s,r,scope){
 if(scope&&(s.authorizedContains?!s.authorizedContains(r,scope):!nativeContains(r,scope)||!selectionContains(r,s.cellSelection)))fail('实际目标超出冻结授权范围','scope_denied');
}
export function cellTextBody(s,cell){
 const r=cell.Range.Duplicate,{start,end}=nativeBounds(r),text=cleanCell(r.Text);
 if(!Number.isInteger(start)||!Number.isInteger(end)||end<=start)fail('单元格原生坐标无效');
 r.End=end-1;if(String(r.Text)!==text)fail('单元格文本坐标不一致');return r;
}
// Resolve the WPS owner, not a logical column number or a visible-text offset.
// The full-cell End is exclusive; a point there is never inside that cell.
function cellTextOwner(r,{required=true}={}){
 const cells=r.Cells,owners=cells?items(cells).filter(c=>nativeContains(r,c.Range)&&(Number(r.Start)!==Number(r.End)||Number(r.Start)<Number(c.Range.End))):[];
 if(owners.length!==1){if(required)fail('文字目标跨单元格或位于行尾标记，请明确单格内的文字','scope_denied');return null;}
 return owners[0];
}
export function assertCellTextTarget(s,r,scope,cell){
 assertAuthorizedRange(s,r,scope);
 if(!cell&&!Number(r.Tables?.Count))return null;
 const owner=cell&&cell!==true?cell:cellTextOwner(r);
 // An interval ending where the next cell begins contains none of that cell.
 // This also applies when WPS gave us a continuous, single-cell selection.
 const a=nativeBounds(r);
 if(scope&&a.start===a.end&&a.start===Number(owner.Range.Start)&&[scope,s.range?.()].some(b=>b&&a.start===Number(b.End)&&a.start>Number(b.Start)))fail('插入位置属于选区外的下一个单元格','scope_denied');
 if(!nativeContains(r,cellTextBody(s,owner)))fail('文字目标超出单元格正文，未触及单元格结束标记','scope_denied');
 return owner;
}
export function resolveTextInsertion(s,r,position,scope=s.range(),{singleCell=false}={}){
 assertAuthorizedRange(s,r,scope);
 const owner=Number(r.Tables?.Count)?cellTextOwner(r,{required:singleCell||position==='replace'||Number(r.Start)===Number(r.End)}):null;
 const body=owner?cellTextBody(s,owner):null;
 const target=body?s.doc.Range(Number(r.Start),Math.min(Number(r.End),Number(body.End))):r;
 if(position!=='replace'){
  const at=Math.min(Number(position==='end'?target.End:target.Start),Number(s.doc.Content.End)-1),point=s.doc.Range(at,at);
  return {range:point,cell:assertCellTextTarget(s,point,scope,owner)};
 }
 assertCellTextTarget(s,target,scope,owner);return {range:target,cell:owner||null};
}
// Selection-bound manual tools share the same native shape as the Agent. Commands
// explicitly named for whole rows/columns/tables or the document keep their extent.
export const manualCellScopeIds=new Set(['single_line_spacing','line_spacing_1_2','line_spacing_1_5','line_spacing_exact_20','first_line_indent_2_chars','set_outline_body','outline_level_popup','set_body_text_format','set_cnen_font_only','replace_half_to_full','replace_checked_box','add_triangle_to_paragraphs','special_symbol_popup','fill_selected_column_serial','delete_comments_in_selection','delete_selected_comments','add_comment_tongshang','quick_comment_popup','excel_comments_in_selection','accept_revisions_in_selection','count_specific_symbols','highlight_relative_terms','sum_selected_cells']);
export const manualSelectionIds=new Set([...manualCellScopeIds,'insert_today_date','common_phrase_insert_popup','industry_standard_popup']);
// Selection.Range may expose only the first selected table cell. Freeze the native
// cell list before yielding; its enclosing interval is not rectangular permission.
export function captureTaskSelection(app){
 const selection=app.Selection,r=selection.Range,doc=app.ActiveDocument;
 const plain=nativeBounds(r);
 const collection=selection.Cells;if(!collection||Number(collection.Count)<=1)return plain;
 const all=captureNativeCells(selection);
 if(all.length<=1)return plain;
 const first=all[0],last=all.at(-1),type=Number(selection.Type),block=[4,5].includes(type)||plain.start===first.start&&plain.end===first.end;
 // A normal body selection can contain tables plus surrounding paragraphs. Its
 // native cell list does not replace the authorization for those paragraphs.
 if(!block&&(plain.start<first.start||plain.end>last.end))return plain;
 const cells=all.flatMap(c=>{const start=block?c.start:Math.max(c.start,plain.start),end=block?c.end:Math.min(c.end,plain.end);return end>start?[{start,end,cellStart:c.start,cellEnd:c.end,story:c.story}]:[];});
 if(cells.length<=1)return plain;
 let completeTable;
 // Preserve existing whole-table tools only when every actual native cell is
 // selected in full. Never infer this from the first and last cells alone.
 for(const t of r.Tables?items(r.Tables):[]){const native=items(t.Range.Cells);if(native.length!==cells.length)continue;
  if(native.every(c=>cells.some(x=>Number(c.Range.Start)===x.start&&Number(c.Range.End)===x.end))){completeTable=t.Range;break;}}
 return {start:completeTable?Number(completeTable.Start):Math.min(...cells.map(c=>c.start)),end:completeTable?Number(completeTable.End):Math.max(...cells.map(c=>c.end)),story:1,cells,restrictCells:!completeTable};
}
export function taskSelectionText(doc,selection,range){
 if(!selection.restrictCells)return currentRangeText(range??doc.Range(selection.start,selection.end));
 return selection.cells.map(c=>currentRangeText(doc.Range(c.start,Math.min(c.end,c.cellEnd-1)))+'\r').join('');
}
export function currentBodyOf(d){const body=d.getElementsByTagNameNS(W,'body')[0];if(!body)fail('缺少正文');function visit(n){if(n.namespaceURI===W){if(['del','moveFrom'].includes(n.localName))return '';if(n.localName==='t')return n.textContent;if(n.localName==='tab')return '\t';if(n.localName==='br'){const type=n.getAttributeNS(W,'type');return type==='page'?'\f':type==='column'?'\x0e':'\v';}if(n.localName==='cr')return '\v';}let s='';for(const c of n.childNodes)s+=visit(c);return s+(n.namespaceURI===W&&n.localName==='p'&&!markDeleted(n)?'\r':'');}return visit(body);}
// Fire-and-forget heartbeat before/after heavy synchronous WPS calls (full-document exports, snapshots,
// format baselines). If WPS ever freezes again, logs/task-phases.jsonl names the phase that never returned.
export function phaseBeacon(phase,detail=''){try{if(typeof fetch==='function'&&typeof location!=='undefined'&&/^http:\/\/127\.0\.0\.1:\d+$/.test(location.origin))fetch('/api/task-phase',{method:'POST',keepalive:true,headers:{'Content-Type':'application/json'},body:JSON.stringify({phase:String(phase).slice(0,64),detail:String(detail).slice(0,200)})}).catch(()=>{});}catch{}}
