import {fail,items,list,bool,int,choice,paragraphItems,cellTextBody} from './util.mjs';
import {nativeGrid,tableTree} from './grid.mjs';
// A rejected selector never defined any targets, so its distinct code lets a retry choose another selector.
const bad=message=>fail(message,'invalid_selector');
// supporting(kind) names the writing tools that do accept a kind, so a refused selector says where to go instead.
export function validateSelector(selector,kinds=[],{supporting}={}){
  if(selector===undefined||selector===null)return;
  if(!selector||typeof selector!=='object'||Array.isArray(selector))bad('selector必须是对象');
  if(!kinds?.includes(selector.object_kind)){
    // A missing object_kind (the model sent filters or {scope:...} directly) must not print "按undefined";
    // the known kinds are the retry guidance, and a valid kind still names the tools that accept it.
    const kind=typeof selector.object_kind==='string'?selector.object_kind:undefined;
    const known=[...new Set(supporting?.()||[])];
    const base=kinds?.length?'该原语只支持object_kind：'+kinds.join('、'):'该原语不支持selector参数；整个授权范围就是它的操作对象，不要传selector';
    const others=kind?[...new Set(supporting?.(kind)||[])]:[];
    bad(base+(kind?(others.length?'；按'+kind+'筛选可改用：'+others.join('、')+'（先查看其参数是否包含本次要改的属性）':'；可用的object_kind：'+known.join('、')):kinds?.length?'':known.length?'；可用的object_kind：'+known.join('、'):''));
  }
  const allowed=['chapter_title','object_kind','table_indexes','exclude_header_rows','exclude_paragraph_contains','original_format','invert_match'];
  for(const k of Object.keys(selector))if(!allowed.includes(k))bad('未知selector字段：'+k+'；selector只支持：'+allowed.join('、')+'。按段落定位不是selector的职责：定位个别段落用 manual:工具的target（{text,occurrence}精确原文或{start,end,expected_text}原生坐标），改写个别段落文字用 rewrite_paragraphs');
  if(selector.chapter_title!==undefined&&(typeof selector.chapter_title!=='string'||!selector.chapter_title.trim()))bad('章节标题不能为空');
  if(selector.table_indexes!==undefined){const indexes=list(selector.table_indexes);if(!indexes.length)bad('表号数组不能为空');indexes.forEach(i=>int(i));}
  if(selector.exclude_header_rows!==undefined)bool(selector.exclude_header_rows);
  if(selector.exclude_paragraph_contains!==undefined){const terms=list(selector.exclude_paragraph_contains);if(terms.some(t=>typeof t!=='string'||!t.length))bad('段落排除文本不能为空');}
  if(selector.object_kind!=='text_runs'&&(selector.original_format!==undefined||selector.invert_match!==undefined))bad('原始格式条件只支持text_runs');
  if(selector.object_kind==='tables'&&(bool(selector.exclude_header_rows??false)||list(selector.exclude_paragraph_contains).length))bad('整表属性无法隔离表头或段落，未执行');
}
export function resolveTableTargets(s,r,args,selector){
  validateSelector(selector,['tables']);
  let base=r;
  if(selector?.chapter_title){
    const ps=paragraphItems(s.doc.Paragraphs),heads=ps.filter(p=>Number(p.OutlineLevel)<10&&String(p.Range.Text).replace(/\r$/,'')===selector.chapter_title);
    if(heads.length!==1)fail('章节标题不存在或重名');
    const h=heads[0],next=ps.find(p=>p.Range.Start>h.Range.Start&&Number(p.OutlineLevel)<=Number(h.OutlineLevel));
    base=s.doc.Range(h.Range.Start,next?next.Range.Start:s.doc.Content.End);if(!s.contains(base,r))fail('章节不在授权范围内');
  }
  const wanted=selector?.table_indexes===undefined?null:list(selector.table_indexes).map(i=>int(i,1,s.doc.Tables.Count));
  let candidates=args.table_index===undefined?s.tables(base):[s.table(args,base)];
  if(wanted){const ranges=wanted.map(i=>s.doc.Tables.Item(i).Range);candidates=candidates.filter(t=>ranges.some(b=>s.contains(t.Range,b)));}
  if(!candidates.length)fail('没有满足筛选条件的完整目标表');return candidates;
}
export function splitExcludingTables(s,r){let start=Number(r.Start),out=[];for(const t of items(s.doc.Tables).sort((a,b)=>a.Range.Start-b.Range.Start)){const a=Math.max(start,Number(t.Range.Start)),b=Math.min(Number(r.End),Number(t.Range.End));if(b<=start||a>=Number(r.End))continue;if(a>start)out.push(s.doc.Range(start,a));start=Math.max(start,b);}if(start<Number(r.End))out.push(s.doc.Range(start,r.End));return out;}
export function resolveTargets(s,r,args,selector,paragraphs=false){
  let base=r;
  if(selector){
    const allowed=['chapter_title','object_kind','table_indexes','exclude_header_rows','exclude_paragraph_contains','original_format','invert_match'];for(const k of Object.keys(selector))if(!allowed.includes(k))fail('未知selector字段：'+k);
    if(selector.chapter_title){const heads=paragraphItems(s.doc.Paragraphs).filter(p=>Number(p.OutlineLevel)<10&&String(p.Range.Text).replace(/\r$/,'')===selector.chapter_title);if(heads.length!==1)fail('章节标题不存在或重名');const p=heads[0],next=paragraphItems(s.doc.Paragraphs).find(q=>q.Range.Start>p.Range.Start&&Number(q.OutlineLevel)<=Number(p.OutlineLevel));const a=Number(p.Range.Start),b=next?Number(next.Range.Start):Number(s.doc.Content.End);if(a<r.Start||b>r.End)fail('章节不在授权范围内');base=s.doc.Range(a,b);}
  }
  let out=(s.scopeRanges?s.scopeRanges(base,{body:true}):[base]).flatMap(part=>bool(args.exclude_tables??false)?splitExcludingTables(s,part):[part]);
  const kind=selector?.object_kind;
  if(kind==='text_runs'){
    if(paragraphs||selector.chapter_title||selector.table_indexes||selector.exclude_paragraph_contains)fail('文字格式筛选不能与章节/表格/段落条件混用');
    const fmt=selector.original_format;if(!fmt||!Object.keys(fmt).length)fail('必须提供原始格式条件');const props={bold:'Bold',italic:'Italic',chinese_font:'NameFarEast',latin_font:'NameAscii',font_size:'Size'};
    for(const k of Object.keys(fmt))if(!props[k])fail('未知原始格式条件');
    if(s.originalFormatsInvalid||s.originalFormats.size&&s.originalFormatVersion!==s.range().End)fail('文字或结构变化后原始格式坐标已失效');
    s.originalFormatVersion=s.range().End;const matched=[];
    for(const b of out){let begin=null;for(let pos=Number(b.Start);pos<Number(b.End);pos++){
      if(!s.originalFormats.has(pos))fail('本轮原始格式基线缺失，未执行筛选');
      const f=s.originalFormats.get(pos);let ok=Object.entries(fmt).every(([k,v])=>['bold','italic'].includes(k)?Number(f[k])===(bool(v)?-1:0):String(f[k])===String(v));if(bool(selector.invert_match??false))ok=!ok;
      if(ok&&begin===null)begin=pos;if(!ok&&begin!==null){matched.push(s.doc.Range(begin,pos));begin=null;}}
      if(begin!==null)matched.push(s.doc.Range(begin,b.End));}return matched;
  }
  if(kind&&!['body_paragraphs','table_paragraphs','tables'].includes(kind))fail('不支持的object_kind');
  if(kind||paragraphs){out=out.flatMap(b=>s.paragraphs(b,paragraphs).map(p=>p.Range));
    out=out.filter(p=>{const inTable=Number(p.Tables.Count)>0,head=Number(p.ParagraphFormat.OutlineLevel)<10;if(kind==='body_paragraphs'&&(inTable||head))return false;if(kind==='table_paragraphs'&&!inTable)return false;
      if(selector?.table_indexes){const ts=list(selector.table_indexes).map(i=>s.doc.Tables.Item(int(i,1,s.doc.Tables.Count)));if(!ts.some(t=>s.contains(p,t.Range)))return false;}
      if(selector?.exclude_header_rows&&inTable){if(items(p.Cells).some(c=>Number(c.Row.HeadingFormat)!==0))return false;}
      if(list(selector?.exclude_paragraph_contains).some(t=>String(p.Text).includes(t)))return false;return true;});
  }
  return out.map(x=>s.doc.Range(Math.max(Number(x.Start),Number(base.Start)),Math.min(Number(x.End),Number(base.End)))).filter(x=>Number(x.End)>Number(x.Start));
}
export function tableCells(s,t,args,topology,{bodyOnly=false}={}){
  if(s.mappingInvalid&&(args.coordinate_basis==='original'||['header_rows','exclude_rows','exclude_columns'].some(k=>args[k]!==undefined&&String(args[k])!==''&&String(args[k])!=='0')))fail('之前的结构变化使原始行列映射失效，请结束本轮后重新发送');
  topology??=nativeGrid(s,t);const {rows,cols}=topology,grid=topology.anchors;
  if(args.row!==undefined&&args.start_row!==undefined||args.column!==undefined&&args.start_column!==undefined)fail('不能混用row/start_row或column/start_column');
  const key=Number(t.Range.Start);let map=[...s.tableMaps.values()].find(m=>m.identity?.IsEqual(t.Range));if(!map){map={identity:t.Range.Duplicate,rows:Array.from({length:rows},(_,i)=>i+1),columns:Array.from({length:cols},(_,i)=>i+1)};s.tableMaps.set(key,map);}
  if(map.rows.length!==rows||map.columns.length!==cols)fail('表格结构已变化，旧坐标映射失效');
  const basis=choice(args.coordinate_basis??'current',{current:'current',original:'original'});
  const rr=args.row??args.start_row,cc=args.column??args.start_column;
  const r0=rr===undefined?1:int(rr),r1=args.end_row===undefined?(rr===undefined?(basis==='original'?Math.max(...map.rows):rows):r0):int(args.end_row);
  const c0=cc===undefined?1:int(cc),c1=args.end_column===undefined?(cc===undefined?(basis==='original'?Math.max(...map.columns):cols):c0):int(args.end_column);
  if(r0>r1||c0>c1)fail('起止坐标倒置');
  if(basis==='current'&&(r1>rows||c1>cols))fail('单元格坐标越界');
  if(basis==='original'&&((rr!==undefined&&!map.rows.includes(r0))||(args.end_row!==undefined&&!map.rows.includes(r1))||(cc!==undefined&&!map.columns.includes(c0))||(args.end_column!==undefined&&!map.columns.includes(c1))))fail('原始目标已删除或不存在');
  const excludedRows=list(args.exclude_rows).map(x=>int(x)),excludedCols=list(args.exclude_columns).map(x=>int(x)),headers=int(args.header_rows??0,0);
  const rowText=new Map();for(const g of grid)rowText.set(g.row,(rowText.get(g.row)||'')+g.cell.Range.Text);
  const selected=grid.filter(g=>{
    const rr=Array.from({length:g.rowSpan},(_,i)=>g.row+i),cc=Array.from({length:g.columnSpan},(_,i)=>g.column+i);
    const rs=rr.map(i=>basis==='original'?map.rows[i-1]:i),cs=cc.map(i=>basis==='original'?map.columns[i-1]:i);
    const intersects=rs.some(v=>v>=r0&&v<=r1)&&cs.some(v=>v>=c0&&v<=c1);if(!intersects)return false;
    if(!rs.every(v=>v>=r0&&v<=r1)||!cs.every(v=>v>=c0&&v<=c1))fail('目标只覆盖合并单元格的一部分，请使用完整逻辑跨度');
    if(rr.some(i=>map.rows[i-1]>0&&map.rows[i-1]<=headers||excludedRows.includes(map.rows[i-1]))||cc.some(i=>excludedCols.includes(map.columns[i-1]))||rr.some(i=>args.exclude_row_contains&&rowText.get(i)?.includes(args.exclude_row_contains)))return false;
    if(s.targetRange){const target=bodyOnly?cellTextBody(s,g.cell):g.cell.Range,contains=s.authorizedContains??s.contains;
      if(!contains.call(s,target,s.targetRange)){if(s.cellSelection&&['row','start_row','end_row','column','start_column','end_column'].every(k=>args[k]===undefined))return false;fail('实际单元格未完整落在冻结授权范围内','scope_denied');}}
    return true;
  });
  return {...topology,grid,selected,map};
}
