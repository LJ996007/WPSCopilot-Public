import {Session,ToolEngine,handlers,validate} from '../engine/index.mjs';
import {manualCatalog} from './catalog.mjs';
import {verifiedManual,recipeVerified} from './verification.mjs';
import {fail,items,CM,currentBody,cleanCell,int,yieldUI,captureTaskSelection,captureNativeCells,nativeBounds,nativeContains,manualCellScopeIds,manualSelectionIds,resolveTextInsertion,assertAuthorizedRange} from '../engine/util.mjs';
import {nativeGrid,tableTree,tableTreeFor,visibleText} from '../engine/grid.mjs';
import {cellBody,findCurrentText,readEditText,selectionLines,planAffix} from '../engine/text.mjs';
import {commentMatches} from '../host.mjs';
import {normalizeRecipe} from './store.mjs';
import {changeAuthors} from './author.mjs';
import {generateTender} from './tender.mjs';
import {exportBoundTable} from '../engine/excel.mjs';
import {replaceTextBatch} from './table-text.mjs';
export const lineSpacingFormats={single_line_spacing:{line_spacing_multiple:1},line_spacing_1_2:{line_spacing_multiple:1.2},line_spacing_1_5:{line_spacing_multiple:1.5},line_spacing_exact_20:{line_spacing_points:20,line_spacing_rule:'exact'}};
const paragraphIds=new Set([...Object.keys(lineSpacingFormats),'first_line_indent_2_chars','set_outline_body','outline_level_popup']);
export {paragraphIds};
export {manualCellScopeIds as preciseSelectionIds};
export function captureManualSelection(app){return {identity:app.ActiveDocument.Range(0,0),fullName:String(app.ActiveDocument.FullName),selection:captureTaskSelection(app)};}
export function checkManualSelection(app,frozen){const current=captureManualSelection(app);if(!frozen.identity.IsEqual(current.identity)||frozen.fullName!==current.fullName)fail('文档已切换，请重新点击工具');if(JSON.stringify(frozen.selection)!==JSON.stringify(current.selection))fail('选区已改变，请重新点击工具');}
export function selectedRevisions(s,parts){
 const revisions=items(s.doc.Revisions).filter(v=>parts.some(r=>Number(v.Range.StoryType)===Number(r.StoryType)&&Number(v.Range.Start)<Number(r.End)&&Number(v.Range.End)>Number(r.Start)));
 // Resolve every revision before writing. A column's enclosing interval is not permission for its gaps.
 if(revisions.some(v=>!parts.some(r=>s.contains(v.Range,r))))fail('修订跨越选区边界，请完整选中修订关联文字后重试');
 return revisions.sort((a,b)=>Number(b.Range.Start)-Number(a.Range.Start));
}
const tableIds=new Set(['format_selected_table','autofit_selected_table_to_window','set_table_row_height_1cm','set_selected_rows_height_1cm','sum_selected_column_cells','extract_max_score_each_cell','delete_empty_rows_in_selected_column','extract_table_to_excel']);
export function numberToken(seed,n){const m=/\d+/.exec(seed);if(m)return seed.replace(/\d+/,String(n).padStart(m[0].length,'0'));if(/^[①-⑳]$/.test(seed)&&n>=1&&n<=20)return String.fromCodePoint(0x245f+n);fail('序号超出可用范围或首格格式不支持');}
export function serialSeed(seed){seed=String(seed).trim();if(/^[①-⑳]$/.test(seed))return seed.codePointAt(0)-0x245f;if(/^(?:\d+[.、．)]?|[（(]\d+[）)])$/.test(seed))return Number(/\d+/.exec(seed)[0]);fail('首格须为1、01、1.、1、、（1）或①等序号');}
export function numberedText(style,n){if(style==='circled'){if(n>20)fail('圆圈序号最多20项');return String.fromCodePoint(0x245f+n);}if(style==='bracket')return '（'+n+'）';if(style==='chineseBracket'){if(n>10)fail('中文括号序号最多10项');return '（'+'一二三四五六七八九十'[n-1]+'）';}if(style==='dot')return n+'、';fail('未知编号样式');}
function paragraphRanges(s,r){
 const ranges=s.scopeRanges(r).flatMap(part=>{
  const ps=s.paragraphs(part,false);if(!ps.length)return [];
  const out=s.doc.Range(ps[0].Range.Start,ps.at(-1).Range.End);
  if((s.manualAgent||s.cellSelection)&&!s.contains(out,s.range()))fail('段落工具需要完整段落授权','scope_denied');
  return [out];
 });
 if(!ranges.length)fail('没有可处理的段落');return ranges;
}
function targets(s,r,{layout=false}={}){const intersects=x=>r.Start===r.End?x.table.Range.Start<=r.Start&&x.table.Range.End>r.Start:x.table.Range.Start<r.End&&x.table.Range.End>r.Start;
 // Layout already holds native table objects and needs no document-wide paths. Discover nesting only in
 // intersecting roots; unrelated tables' cells must never be walked for a selected-table operation.
 const roots=layout?items(s.doc.Tables).filter(table=>intersects({table})):null;
 const all=layout?tableTree({Tables:{Count:roots.length,Item:i=>roots[i-1]}}):tableTreeFor(s),found=all.filter(intersects);if(!found.length)fail('请把光标放在表格内或选中表格');const complete=found.filter(x=>s.contains(x.table.Range,r));if(complete.length)return complete.filter(x=>!complete.some(y=>y!==x&&s.contains(x.table.Range,y.table.Range)));return found.filter(x=>!found.some(y=>y!==x&&y.parent===x));}
function overlaps(a,b){const x=nativeBounds(a),y=nativeBounds(b);return x.story===y.story&&(y.start===y.end?x.start<=y.start&&x.end>y.start:x.start<y.end&&x.end>y.start);}
function selectedGrid(s,r,{exact=false}={}){
 const chosen=targets(s,r);if(chosen.length!==1)fail('此操作需要唯一的表格');
 const target=chosen[0],g=nativeGrid(s,target.table),parts=exact?s.scopeRanges(r):[r];
 const selected=exact&&s.cellSelection?bindSelectedCells(g,s.cellSelection.filter(c=>parts.some(part=>overlaps(c.range,part))).map(c=>nativeBounds(c.cell))):g.anchors.filter(x=>parts.some(part=>overlaps(x.cell.Range,part)));
 if(!selected.length)fail('没有选中单元格');return {...target,g,selected,column:selected[0].column};
}
// A rectangular WPS selection is NOT its enclosing Range. Freeze Selection.Cells before any yield/export;
// mapping those native ranges through the one logical grid also counts merged cells exactly once.
export function captureCellSelection(app){
 const doc=app.ActiveDocument,selection=app.Selection,cells=captureNativeCells(selection);
 if(!cells.length)fail('请先选中需要求和的单元格');
 return {identity:doc.Range(0,0),fullName:String(doc.FullName),range:nativeBounds(selection.Range),cells};
}
export function checkCellSelection(app,frozen){
 const current=captureCellSelection(app);
 if(!frozen.identity.IsEqual(current.identity)||frozen.fullName!==current.fullName)fail('文档已切换，请重新点击求和');
 if(JSON.stringify({range:frozen.range,cells:frozen.cells})!==JSON.stringify({range:current.range,cells:current.cells}))fail('选中的单元格已改变，请重新点击求和');
}
export function bindSelectedCells(grid,bounds){
 const selected=bounds.map(b=>grid.anchors.find(c=>{const r=nativeBounds(c.cell.Range);return r.start===b.start&&r.end===b.end&&r.story===b.story;}));
 if(!selected.length||selected.some(c=>!c))fail('选中的单元格无法与当前表格逐一对应，未扩大范围统计');
 return [...new Set(selected)];
}
async function fontSlots(s,r,signal,extra={}){
 const parts=s.scopeRanges(r,{body:true}).filter(part=>part.Start<part.End),slots=['NameOther','NameBi'];
 for(const part of parts)for(const key of slots)if(part.Font[key]===undefined)fail('WPS未提供属性：Font.'+key,'api_unavailable');
 if(!parts.length)fail('没有可处理的文字','target_not_found');
 for(const part of parts){await handlers.set_font(s,{chinese_font:'宋体',latin_font:'Times New Roman',...extra},part,signal);for(const key of slots)await s.property(part,'Font.'+key,'Times New Roman',signal);}
}
// Auto-numbered paragraphs keep character-unit indents from their numbering, which override point indents in WPS.
// Clear them per list paragraph (-1 reads back as unset) and write the point indents there before the range-wide format.
// Numbered paragraphs: no left indent, first line in characters (正文格式 is 首行缩进2字符, scaled by the font size).
async function listIndents(s,r,firstLineChars,signal){const ps=s.paragraphs(r,false).filter(p=>Number(p.Range.ListFormat.ListType)!==0);if(!ps.length)return;await s.tracking(false,async()=>{for(const p of ps){const f=p.Range.ParagraphFormat;for(const key of ['CharacterUnitLeftIndent','CharacterUnitFirstLineIndent'])if(f[key]===undefined)fail('WPS未提供属性：ParagraphFormat.'+key,'api_unavailable');s.touch();f.CharacterUnitLeftIndent=0;s.verify(Math.max(0,Number(f.CharacterUnitLeftIndent)),0,'ParagraphFormat.CharacterUnitLeftIndent');await s.property(p.Range,'ParagraphFormat.LeftIndent',0,signal);await s.property(p.Range,'ParagraphFormat.CharacterUnitFirstLineIndent',firstLineChars,signal);}});}
async function paragraphFormat(s,r,args,signal,ranges=paragraphRanges(s,r)){for(const range of ranges)await handlers.set_paragraph_format(s,args,range,signal);}
// Screen updates stay off while a manual tool writes; WPS repaints once afterwards.
async function quiet(s,fn){let before;try{before=s.app.ScreenUpdating;}catch{}const toggle=typeof before==='boolean'||typeof before==='number';if(toggle)try{s.app.ScreenUpdating=false;}catch{}try{return await fn();}finally{if(toggle){try{s.app.ScreenUpdating=before;}catch{}try{s.app.ScreenRefresh?.();}catch{}}}}
async function timed(s,label,fn){const t=Date.now();try{return await fn();}finally{(s.timings??=[]).push({label,ms:Date.now()-t});}}
// The result reports each named stage plus the remainder spent in preflight, document exports and post-write checks.
async function measured(s,write,fn,started=Date.now()){s.timings=[];const receipt=await(write?quiet(s,fn):fn()),total=Date.now()-started,staged=s.timings.reduce((n,x)=>n+x.ms,0);if(receipt&&typeof receipt==='object'){receipt.elapsedMs=total;if(s.timings.length)receipt.timings=[...s.timings,{label:'前后核对与全文导出',ms:Math.max(0,total-staged)}];}return receipt;}
// One native call aligns every cell, as a manual selection does; each cell is still read back on its own.
function verticalCenter(s,r){const cells=items(r.Cells);if(r.Cells.VerticalAlignment===undefined){for(const c of cells){s.touch();c.VerticalAlignment=1;s.verify(c.VerticalAlignment,1,'单元格垂直居中');}return;}s.touch();r.Cells.VerticalAlignment=1;for(const c of cells)s.verify(c.VerticalAlignment,1,'单元格垂直居中');}
// Call only after manual target/scope preflight. Re-resolving a bound table scans every cell in the
// document again; AutoFitBehavior itself needs only the native table and its exact readback.
function fitWindow(s,t){s.touch();t.AutoFitBehavior(2);s.verify(Number(t.AllowAutoFit)!==0,true,'表格自适应');}
async function tableFormat(s,t,signal,minHeight=false){const r=t.Range,paragraphs=s.paragraphs(r,false),charIndents=['CharacterUnitFirstLineIndent','CharacterUnitLeftIndent','CharacterUnitRightIndent'];
 // Character-unit indents (including numbering/style overrides) can win over point values in WPS.
 // Clear those first on real cell paragraphs. The following point writes/readbacks verify the requested
 // final indents; WPS may report an unset character-unit value as -1, which is not the requested unit.
 for(const p of paragraphs)for(const key of charIndents)if(p.Range.ParagraphFormat[key]===undefined)fail('WPS未提供属性：ParagraphFormat.'+key,'api_unavailable');
 await s.tracking(false,async()=>{await timed(s,'字体',()=>handlers.set_font(s,{chinese_font:'宋体'},r,signal));await timed(s,'段落格式',async()=>{for(const p of paragraphs){await yieldUI(signal);for(const key of charIndents){s.touch();p.Range.ParagraphFormat[key]=0;}}await handlers.set_paragraph_format(s,{first_line_indent_points:0,left_indent_points:0,right_indent_points:0,space_before:0,space_after:0,line_spacing_multiple:1.2},r,signal);});await timed(s,'垂直居中',async()=>verticalCenter(s,r));await timed(s,'自适应窗口',()=>fitWindow(s,t));if(minHeight)await timed(s,'行高',()=>rowHeight(s,t,items(t.Rows)));});}
async function rowHeight(s,t,rows){if(!rows.length)fail('没有选中行');const bulk=rows.length===Number(t.Rows.Count)&&typeof t.Rows.SetHeight==='function';if(bulk){s.touch();t.Rows.SetHeight(CM,1);}for(const row of rows){await yieldUI(s.activeSignal);if(!bulk){s.touch();row.SetHeight(CM,1);}s.verify(row.HeightRule,1,'最小行高');s.verify(row.Height,CM,'行高');}return {rows:rows.length};}
function nonempty(r){if(r.Start===r.End)fail('请先选中要处理的文字');return r;}
function matchingComments(s,parts){return items(s.doc.Comments).filter(c=>parts.some(r=>overlaps(c.Scope,r)||r.Start===r.End&&Number(c.Scope.StoryType)===Number(r.StoryType)&&Number(c.Scope.End)===Number(r.Start)));}
function commentAnchor(s,r){
 const {start,end}=nativeBounds(r);
 // WPS leaves the final paragraph mark outside a comment's source range.
 // Omit only a confirmed native CR before writing, then demand exact readback.
 if(end>start&&String(r.Text).endsWith('\r')&&String(s.doc.Range(end-1,end).Text)==='\r')return s.doc.Range(start,end-1);
 return r;
}
export function freezeRangeMark(app){const s=new Session(app,{scope:'document',light:true});return {session:s,at:Number(app.Selection.Range.Start)};}
export function selectBetween(app,mark){mark.session.check();const r=app.Selection.Range;if(Number(r.StoryType)!==1)fail('终点需要在同一文档正文');const start=Math.min(mark.at,r.Start),end=Math.max(mark.at,r.Start);if(start===end)fail('起点和终点相同');mark.session.doc.Range(start,end).Select();return {ok:true,start,end,verified:1};}
export function pagePlan(app,from,to,{session,sectionIndex:requestedSection,at}={}){from=int(from,1,99999);to=int(to,from,99999);const s=session||new Session(app,{scope:'document',allowWrite:true,light:true}),cursorAt=at??Number(app.Selection.Range.Start),section=requestedSection===undefined?items(s.doc.Sections).find(sec=>sec.Range.Start<=cursorAt&&sec.Range.End>cursorAt):items(s.doc.Sections)[int(requestedSection,1,s.doc.Sections.Count)-1];if(!section)fail('无法确定当前节');const sectionIndex=items(s.doc.Sections).findIndex(x=>x.Range.Start===section.Range.Start)+1,selectedPages=[],total=Number(s.doc.ComputeStatistics(2));
 const sectionFirst=Number(s.doc.Range(section.Range.Start,section.Range.Start).Information(3)),sectionLast=Number(s.doc.Range(section.Range.End-1,section.Range.End-1).Information(3));
 for(let page=1;page<=total;page++){if(page<sectionFirst||page>sectionLast)continue;const located=s.doc.GoTo(1,1,page),at=Math.max(Number(section.Range.Start),Number(located.Start)),r=s.doc.Range(at,at),displayed=Number(r.Information(1));if(displayed<from||displayed>to)continue;const first=sectionFirst===page,kind=first&&section.PageSetup.DifferentFirstPageHeaderFooter?2:section.PageSetup.OddAndEvenPagesHeaderFooter&&displayed%2===0?3:1;
  const visible=[section.Headers.Item(kind),section.Footers.Item(kind)].some(story=>{try{return story.Exists&&items(story.Range.Fields).some(f=>Number(f.Type)===33);}catch{return false;}});if(!visible)fail('显示页码 '+displayed+' 没有可见的PAGE域，不能按显示页码猜测范围');selectedPages.push({physical:page,displayed});}
 if(!selectedPages.length)fail('当前节没有匹配的显示页码');const indexes=tableTree(s.doc).filter(x=>!x.parent&&x.table.Range.Start>=section.Range.Start&&x.table.Range.End<=section.Range.End&&selectedPages.some(p=>Number(s.doc.Range(x.table.Range.Start,x.table.Range.Start).Information(3))<=p.physical&&Number(s.doc.Range(x.table.Range.End-1,x.table.Range.End-1).Information(3))>=p.physical)).map(x=>x.path);if(!indexes.length)fail('指定页码没有表格');return {session:s,sectionIndex,pages:selectedPages,indexes};
}
// Light proof tier (user decisions, 2026-11-03): every direct manual click. Targets are still preflighted and read
// back exactly; untouched text is proven with raw native text (and native object counts around a table rewrite);
// formatting outside the targets is not proven. Agent manual entries and engine tools keep the strict proof.
export const lightManual=new Set(['delete_comments_in_selection','delete_selected_comments','change_comment_author','add_comment_tongshang','quick_comment_popup','batch_add_comments','excel_comments_in_selection',
 'insert_today_date','common_phrase_insert_popup','industry_standard_popup','delete_empty_rows_in_selected_column','count_specific_symbols','sum_selected_cells','sum_selected_column_cells','extract_max_score_each_cell','extract_table_to_excel',
 'set_body_text_format','set_cnen_font_only','toggle_track_revisions','accept_revisions_in_selection','format_selected_table','autofit_selected_table_to_window','autofit_all_tables_to_window',
 'single_line_spacing','line_spacing_1_2','line_spacing_1_5','line_spacing_exact_20','first_line_indent_2_chars','set_outline_body','outline_level_popup','highlight_relative_terms','set_table_row_height_1cm','set_selected_rows_height_1cm',
 'replace_half_to_full','add_triangle_to_paragraphs','replace_checked_box','fill_selected_column_serial','special_symbol_popup']);
export class ManualRunner {
 constructor(app,{validationMode=false}={}){this.app=app;this.validationMode=validationMode;}
 // Confirm drawers, Excel comments and export freeze a light session (same tier as a direct click; reusable while open).
 freeze(selection){
  const s=new Session(this.app,{scope:'document',allowWrite:true,light:true});
  if(selection){s.bindSelection(selection);s.manualRange=s.range();}
  return s;
 }
 async execute(id,args={},frozen,signal,cellSelection,manualSelection){const started=Date.now(),definition=manualCatalog.find(x=>x.Id===id);if(!definition)fail('未知人工工具');if(!this.validationMode&&!verifiedManual.includes(id))fail('此工具尚未通过本版WPS实测，暂未开放');
  if(!frozen&&manualSelectionIds.has(id)){if(manualSelection)checkManualSelection(this.app,manualSelection);else manualSelection=captureManualSelection(this.app);}
  if(id==='sum_selected_cells'&&!frozen?.manualAgent)cellSelection??=captureCellSelection(this.app);
  if(id==='generate_tender_draft')return generateTender(this.app,args);
  let commentTargets;if(!frozen?.manualAgent&&id==='delete_selected_comments'&&Number(this.app.Selection.Range.StoryType)!==1){commentTargets=items(this.app.Selection.Comments);if(!commentTargets.length)fail('当前未选中批注');commentTargets[0].Scope.Select();}
  if(id==='range_select_mode')return selectBetween(this.app,args.mark);
  // A direct click gets a one-shot session: one baseline export, no repeated whole-document export before or after.
  // Light-tier tools export nothing at the click (see lightManual).
  const selection=commentTargets?undefined:manualSelection?.selection;
  const from=selection?{doc:this.app.ActiveDocument,range:this.app.Selection.Range,selection}:undefined;
  const s=frozen||new Session(this.app,{scope:selection?'selection':'document',from,allowWrite:true,oneShot:true,light:lightManual.has(id)});let r=frozen?.manualRange||(selection?s.range():this.app.Selection.Range.Duplicate);
  if(cellSelection)checkCellSelection(this.app,cellSelection);
  if(Number(r.StoryType)!==1)fail('请从正文或表格选区启动工具');
  if(id==='change_comment_author'){s.check(true);return changeAuthors(this.app,{...args,session:s,signal});}
  // Session.run owns preflight. Do not export the entire document once more here.
  return measured(s,!definition.ReadOnly,()=>s.run('manual:'+id,{...Object.fromEntries(Object.entries(args).filter(([k])=>!['plan','mark'].includes(k))),...(s.manualAgent?{target:s.manualOperationTarget}:{})},s.scope,async(s,_args,_r,signal)=>{const a=args,bound=s.manualAgent?preflightAgentManual(s,id,r):null;
   if(paragraphIds.has(id)){
    if(lineSpacingFormats[id]){const ranges=paragraphRanges(s,r);await paragraphFormat(s,r,{...lineSpacingFormats[id],space_before:0,space_after:0},signal,ranges);return {paragraphs:ranges.reduce((n,range)=>n+s.paragraphs(range,false).length,0)};}
    if(id==='outline_level_popup'){const ps=s.paragraphs(r,false),levels=ps.map(p=>Number(p.OutlineLevel));if(a.delta!==undefined&&(new Set(levels).size!==1||levels[0]<1||levels[0]>5))fail('正文或混合级别请先直接选择1至5级');const level=a.delta===undefined?int(a.level==='body'?10:a.level,1,10):int(levels[0]+int(a.delta,-1,1),1,5);await paragraphFormat(s,r,{outline_level:level},signal);return {level};}
    // Line spacing tools do what their description says (行距, 段前段后为0) and leave indents alone: zeroing them wiped a
    // 首行缩进2字符 paragraph (or, before character units were cleared, read back mixed and unverifiable).
    // 首行缩进2字符 (added 2026-11-03): character units only; indents, spacing and line spacing stay as they are.
    if(id==='first_line_indent_2_chars')return paragraphFormat(s,r,{first_line_indent_chars:2},signal);
    return paragraphFormat(s,r,{outline_level:'body'},signal);
   }
   if(id==='set_body_text_format'){nonempty(r);const ranges=paragraphRanges(s,r);await fontSlots(s,r,signal,{font_size:12});for(const part of ranges)await listIndents(s,part,2,signal);return paragraphFormat(s,r,{first_line_indent_chars:2,left_indent_points:0,right_indent_points:0,space_before:0,space_after:0,line_spacing_multiple:1.5,alignment:'left',outline_level:'body'},signal,ranges);}
   if(id==='set_cnen_font_only')return fontSlots(s,nonempty(r),signal);
   if(id==='replace_half_to_full'){nonempty(r);const hits=[[',','，'],[';','；'],[':','：']].flatMap(([find,value])=>findCurrentText(s,r,find).map(r=>({r,value})));await replaceTextBatch(s,hits,signal,{scope:r});return {matches:hits.length};}
   if(['delete_comments_in_selection','delete_selected_comments'].includes(id)){if(id==='delete_comments_in_selection')nonempty(r);const parts=s.scopeRanges(r),comments=commentTargets||matchingComments(s,parts);for(const c of comments)if(!parts.some(part=>nativeContains(c.Scope,part))&&(id==='delete_comments_in_selection'||s.manualAgent||s.cellSelection))fail('批注跨越选区边界，请完整选择批注关联原文');if(id==='delete_selected_comments'&&!comments.length)fail('当前选区没有批注');const before=Number(s.doc.Comments.Count);for(const c of comments.reverse()){s.touch();c.Delete();}s.verify(s.doc.Comments.Count,before-comments.length,'删除批注数');return {count:comments.length};}
   if(id==='toggle_track_revisions'){s.touch();const enabled=!Boolean(s.doc.TrackRevisions);s.doc.TrackRevisions=enabled;s.verify(Boolean(s.doc.TrackRevisions),enabled,'修订开关');return {enabled};}
   if(id==='accept_revisions_in_selection'){if(r.Start===r.End){const rev=items(s.doc.Revisions).find(rev=>Number(rev.Range.StoryType)===1&&rev.Range.Start<=r.Start&&rev.Range.End>=r.Start);if(!rev)fail('光标处没有修订');if(Number(r.Tables?.Count)&&!items(r.Cells).some(c=>nativeContains(rev.Range,c.Range)))fail('修订跨越选区边界，请完整选中修订关联文字后重试');r=rev.Range.Duplicate;}const parts=s.scopeRanges(r),revisions=selectedRevisions(s,parts);if(!revisions.length)fail('选区内没有可接受的修订','target_not_found');const before=Number(s.doc.Revisions.Count);for(const rev of revisions){s.touch();rev.Accept();}s.verify(s.doc.Revisions.Count,before-revisions.length,'接受修订');s.verify(selectedRevisions(s,parts).length,0,'选区剩余修订');return {count:revisions.length};}
   if(id==='autofit_all_tables_to_window'){const ts=tableTree(s.doc).filter(x=>!x.parent);if(!ts.length)fail('当前文档没有表格');for(const x of ts)fitWindow(s,x.table);return {tables:ts.length};}
   if(tableIds.has(id)){
    if(['format_selected_table','autofit_selected_table_to_window','set_table_row_height_1cm','set_selected_rows_height_1cm'].includes(id)){const ts=bound||targets(s,r,{layout:true});for(const x of ts){if(id==='format_selected_table')await tableFormat(s,x.table,signal);else if(id==='autofit_selected_table_to_window')fitWindow(s,x.table);else await rowHeight(s,x.table,items(x.table.Rows).filter(row=>id==='set_table_row_height_1cm'||(r.Start===r.End?row.Range.Start<=r.Start&&row.Range.End>r.Start:row.Range.Start<r.End&&row.Range.End>r.Start)));}return {tables:ts.length};}
    const x=bound?.g?bound:selectedGrid(s,r),col=x.g.anchors.filter(c=>c.column<=x.column&&c.column+c.columnSpan>x.column);
    if(id==='sum_selected_column_cells'||id==='extract_max_score_each_cell')return statistics(col,id==='extract_max_score_each_cell');
    if(id==='extract_table_to_excel'){if(!/\.xlsx$/i.test(String(a.file_path)))fail('导出文件名必须以.xlsx结尾');if(s.manualAgent)s.requireFiles(a.file_path);else s.files.add(String(a.file_path).toLowerCase());return exportBoundTable(s,{file_path:a.file_path,overwrite:a.overwrite===true},x.table,x.g);}
    if(s.manualAgent&&id==='delete_empty_rows_in_selected_column'){for(const row of col.filter(c=>!cleanCell(c.cell.Range.Text).trim()).map(c=>c.row))for(const c of x.g.anchors.filter(c=>c.row===row))if(!s.contains(c.cell.Range,s.range()))fail('删除整行需要该行全部单元格授权');}if(!x.g.regular)fail('合并或嵌套表的整行清洗需逐行确认，未删除');const rows=col.filter(c=>!cleanCell(c.cell.Range.Text).trim()).map(c=>c.row);if(rows.length===x.g.rows)fail('整列为空会删除整张表，未执行');for(const row of rows)for(const c of x.g.anchors.filter(c=>c.row===row))s.simple(cellBody(s,c.cell),{allowTables:true});if(rows.length)await handlers.delete_table_row(s,{table_index:x.path,exclude_rows:Array.from({length:x.g.rows},(_,i)=>i+1).filter(row=>!rows.includes(row)),coordinate_basis:'current'},x.table.Range,signal);return {rows:rows.length};
   }
   if(id==='insert_today_date'||id==='common_phrase_insert_popup'||id==='industry_standard_popup'||id==='special_symbol_popup'){
    if(id==='special_symbol_popup'&&a.operation&&a.operation!=='insert')return numberParagraphs(s,nonempty(r),a,signal);
    const d=new Date(),date=id==='insert_today_date',text=date?`${d.getFullYear()}年${d.getMonth()+1}月${d.getDate()}日`:String(a.text||'');if(!text.trim())fail('插入内容不能为空');
    const scope=s.range(),{range,cell}=resolveTextInsertion(s,r,date?'end':'replace',scope,{singleCell:true}),at=Number(range.Start),docEnd=Number(s.doc.Content.End);
    const result=await replaceTextBatch(s,[{r:range,value:text,cell}],signal,{scope});
    if(date){const end=at+Number(s.doc.Content.End)-docEnd;s.doc.Range(end,end).Select();}return result;
   }
   if(id==='add_triangle_to_paragraphs')return replaceTextBatch(s,planAffix(s,{prefix:'△',skip_if_exists:true},nonempty(r),true),signal,{scope:r});
   if(id==='replace_checked_box'){const hits=findCurrentText(s,nonempty(r),'☑');await replaceTextBatch(s,hits.map(r=>({r,value:'■'})),signal,{scope:r});return {matches:hits.length};}
   if(['quick_comment_popup','add_comment_tongshang','batch_add_comments','excel_comments_in_selection'].includes(id)){
    const rules=id==='add_comment_tongshang'?[{text:'',comment:'同上'}]:id==='quick_comment_popup'?[{text:'',comment:String(a.comment||'')}]:a.rules||[{text:a.find,comment:a.comment}];if(!rules.length)fail('请输入批注规则');
    const base=id==='batch_add_comments'?s.doc.Content:r,plans=[];
    for(const rule of rules){
     if(!String(rule.comment||'').trim()||(['batch_add_comments','excel_comments_in_selection'].includes(id)&&!String(rule.text||'').trim()))fail('查找文字和批注不能为空');
     const hits=rule.text?findCurrentText(s,base,rule.text):s.scopeRanges(nonempty(base),{body:true}).map(hit=>commentAnchor(s,hit)).filter(hit=>hit.Start<hit.End);
     if(!rule.text&&!hits.length)fail('请先选中要处理的文字');
     for(const hit of hits){assertAuthorizedRange(s,hit,base);plans.push({hit,comment:String(rule.comment)});}
    }
    plans.sort((a,b)=>Number(b.hit.Start)-Number(a.hit.Start)||Number(b.hit.End)-Number(a.hit.End));
    for(const {hit,comment} of plans){
     await yieldUI(signal);assertAuthorizedRange(s,hit,base);
     const expected=nativeBounds(hit),quote=readEditText(hit);s.touch();const c=s.doc.Comments.Add(hit,comment),actual=nativeBounds(c.Scope);
     s.verify(commentMatches(String(c.Range.Text),comment),true,'批注');
     s.verify(JSON.stringify(actual),JSON.stringify(expected),'批注原文范围');s.verify(readEditText(c.Scope),quote,'批注原文');
    }
    return {count:plans.length};
   }
   if(id==='count_specific_symbols'){const text=s.scopeRanges(nonempty(r),{body:true}).map(part=>currentBody(String(part.WordOpenXML))).join('');return Object.fromEntries(['★','#','＃','▲','△','●'].map(c=>[c,text.split(c).length-1]));}
   if(id==='highlight_relative_terms')return handlers.highlight_terms(s,{terms:['较','优','良','差','一般','相对']},nonempty(r),signal);
   if(id==='sum_selected_cells'){const x=bound||selectedGrid(s,r,{exact:true});return statistics(cellSelection?bindSelectedCells(x.g,cellSelection.cells):x.selected,false);}
   if(id==='fill_selected_column_serial'){
    nonempty(r);const x=bound||selectedGrid(s,r,{exact:true}),groups=new Map();
    for(const c of x.selected){if(c.columnSpan!==1||c.rowSpan!==1||c.hasNested)fail('合并或嵌套单元格不能按规则列顺延');if(!groups.has(c.column))groups.set(c.column,[]);groups.get(c.column).push(c);}
    const plans=[];for(const cells of groups.values()){
     const seed=readEditText(cellBody(s,cells[0].cell)).trim(),start=serialSeed(seed);
     cells.forEach((c,i)=>{const target=cellBody(s,c.cell);assertAuthorizedRange(s,target,r);plans.push({r:target,value:numberToken(seed,start+i),cell:true});});
    }
    await replaceTextBatch(s,plans,signal,{scope:r});return {cells:plans.length};
   }
   if(id==='batch_format_tables_by_displayed_page'){const plan=a.plan;if(!plan||plan.session!==s)fail('请先预览显示页码范围');const tree=tableTree(s.doc),ts=plan.indexes.map(path=>{const x=tree.find(x=>x.path===path);if(!x)fail('预览表格已不存在');return x.table;});for(const t of ts)await tableFormat(s,t,signal,a.minHeight===true);return {tables:plan.indexes.length,pages:plan.pages};}
   fail('人工工具尚未实现：'+id);
  },signal,definition.ReadOnly),started);
 }
 async recipe(raw,{force=false}={},signal){if(!this.validationMode&&!recipeVerified)fail('配方执行尚未通过本版WPS测试');const recipe=normalizeRecipe(raw);if(recipe.ConsecutiveFailures>=3&&!force)fail('连续失败3次的配方已停用，请明确强制重试');const scope=recipe.Steps.some(s=>s.scope.startsWith('document'))?'document':'selection';if(scope==='selection'&&this.app.Selection.Start===this.app.Selection.End)fail('此配方需要先选择范围');const engine=new ToolEngine(this.app,{scope,allowWrite:true,validationMode:this.validationMode});for(const step of recipe.Steps)validate(step.primitive_id,step.args,step.scope,engine.session);const results=[];for(const step of recipe.Steps){const result=await engine.execute(step.primitive_id,step.args,step.scope,signal,step.selector);results.push(result);if(!result.ok)break;}return {ok:results.length===recipe.Steps.length&&results.every(x=>x.ok),results,verified:results.reduce((n,r)=>n+r.verified,0)};}
}
function statistics(cells,scores){const values=cells.map(c=>{const text=visibleText(c.node).trim();if(scores){const m=[...text.matchAll(/(\d+(?:\.\d+)?)\s*分/g)].map(m=>Number(m[1]));return {row:c.row,column:c.column,text,value:m.length?Math.max(...m):null};}const cleaned=text.replace(/[,，\s]/g,'');return {row:c.row,column:c.column,text,value:cleaned!==''&&Number.isFinite(Number(cleaned))?Number(cleaned):null};});return {values,sum:values.reduce((n,c)=>n+(c.value??0),0),unparsed:values.filter(c=>c.value===null).length};}
async function numberParagraphs(s,r,a,signal){
 const lines=selectionLines(s,r),plans=[];
 if(a.operation==='number')lines.forEach((line,i)=>plans.push({r:line.span(0,0),value:numberedText(a.style,i+1),cell:line.cell}));
 else if(a.operation==='repair'){
  let style='',next=0;
  for(const line of lines){
   const m=/^(\s*)([①-⑳]|[（(]\d+[）)]|\d+[、.．)])/u.exec(line.text);if(!m)continue;
   const token=m[2],type=token.replace(/\d+|[①-⑳]/g,'#');if(type!==style){style=type;next=serialSeed(token);}
   plans.push({r:line.span(m[1].length,m[0].length),value:numberToken(token,next++),cell:line.cell});
  }
 }else fail('未知序号操作');
 await replaceTextBatch(s,plans,signal,{scope:r});return {paragraphs:plans.length};
}

function preflightAgentManual(s,id,r){
 const full=new Set(['toggle_track_revisions','autofit_all_tables_to_window','batch_add_comments','batch_format_tables_by_displayed_page']);if(full.has(id)&&s.scope!=='document')fail('工具需要全文授权');
 if(['format_selected_table','autofit_selected_table_to_window','set_table_row_height_1cm','extract_table_to_excel'].includes(id)){const bound=targets(s,r,{layout:id!=='extract_table_to_excel'});for(const x of bound)if(!s.contains(x.table.Range,s.range()))fail('整表操作需要完整表格授权');return id==='extract_table_to_excel'?null:bound;}
 if(['sum_selected_column_cells','extract_max_score_each_cell','delete_empty_rows_in_selected_column'].includes(id)){const x=selectedGrid(s,r);for(const c of x.g.anchors.filter(c=>c.column<=x.column&&c.column+c.columnSpan>x.column))if(!s.contains(c.cell.Range,s.range()))fail('整列工具需要完整逻辑列授权');return x;}
 if(['sum_selected_cells','fill_selected_column_serial'].includes(id)){const x=selectedGrid(s,r,{exact:true});if(x.selected.some(c=>!s.contains(c.cell.Range,r)))fail('需要完整选中所有实际处理单元格');return x;}
 if(id==='set_selected_rows_height_1cm')for(const x of targets(s,r))for(const row of items(x.table.Rows).filter(row=>row.Range.Start<r.End&&row.Range.End>r.Start))if(!s.contains(row.Range,s.range()))fail('行高设置需要整行授权');
 if(id==='accept_revisions_in_selection'&&r.Start===r.End)fail('Agent接受修订需明确完整选中关联文字');
}
