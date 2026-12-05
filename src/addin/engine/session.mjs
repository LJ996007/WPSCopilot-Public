import {nativeGrid,tableTreeFor} from './grid.mjs';
import {fail,items,digest,sameValue,yieldUI,canonical,int,bool,operationKey,normalizedWordXml,normalizeWordDom,currentBodyOf,currentBody,currentRangeText,parseXml,phaseBeacon,paragraphItems,captureTaskSelection,nativeContains,bindSelectionCells,selectionParts,selectionContains,manualCellScopeIds} from './util.mjs';
import {styleOf} from '../recovery/policy.mjs';
// These routes resolve every actual target through scopeRanges/paragraphs or
// tableCells. Other operations require an explicit single target or table consent.
const cellScopeTools=new Set([...Array.from(manualCellScopeIds,id=>'manual:'+id),'replace_text','delete_text','rewrite_paragraphs','transform_paragraphs','insert_prefix_to_paragraphs','insert_suffix_to_paragraphs','renumber_text','set_text_number_separator','add_comment','delete_comments','highlight_terms','set_font','set_headings_format','set_paragraph_format','set_line_spacing','set_outline_level','read_comments','search_document','read_text_format','read_table_text','edit_table_text','read_manual_resources','read_excel_range','set_table_cell_text','clear_table_cells','set_table_cell_format','set_table_formula','update_table_formulas']);
export class Session {
  constructor(app,{scope='selection',allowWrite=false,files=[],style,oneShot=false,light=false,from}={}){this.style=styleOf(style);
    if(!app?.Documents?.Count)fail('请先打开WPS文档');this.app=app;this.doc=from?.doc||app.ActiveDocument;this.identity=this.doc.Range(0,0);this.fullName=String(this.doc.FullName);
    // from: the document and selection range captured when the user sent, for a session built a moment later.
    const selection=from?from.selection:scope==='selection'?captureTaskSelection(app):undefined,r=from?.range||app.Selection.Range;if(Number(r.StoryType)!==1)fail('任务需从正文启动');
    if(!['selection','document','cursor'].includes(scope))fail('无效授权范围');this.scope=scope;this.allowWrite=allowWrite;
    this.start=scope==='document'?0:selection?.start??Number(r.Start);this.end=scope==='document'?Number(this.doc.Content.End):selection?.end??Number(r.End);
    this.cellSelection=scope==='selection'?bindSelectionCells(this.doc,selection):null;
    // A delayed panel session must prove the document is still the version authorized at Send.
    // Range.Duplicate is live: freezing only that object would silently accept intervening edits.
    let sentVersion;
    if(from?.baselineXml!==undefined){
      if(this.fullName!==from.fullName||!this.identity.IsEqual(app.ActiveDocument.Range(0,0)))fail('文档在发送后已切换或另存，请重新发送','document_changed');
      const before=normalizedWordXml(String(from.baselineXml)),value=this.fingerprint();
      if(before!==this.lastFingerprintXml)fail('文档在发送后发生变化，请核对选区后重新发送','content_changed');
      sentVersion={value,xml:this.lastFingerprintXml};
    }
    // A one-shot session (one manual click) keeps the exact exported baseline and parses it only when a
    // comparison needs it. Until the first await nothing else can run, so its first check reuses that export.
    // A light one-shot click (simple manual tools, user-approved tier) exports nothing at the click: its document
    // check is a cheap native signature, and each route proves its own targets and untouched text natively.
    // Without oneShot (manual drawers that stay open), a light session refreshes its signature after each write.
    // Only a one-shot click may skip its first check before control yields; a drawer session is checked every time.
    if(light){this.oneShot=oneShot;this.light=true;this.lightSig=this.lightSignature();this.lightFrozen=true;if(oneShot){this.fresh=true;Promise.resolve().then(()=>{this.fresh=false;});}}
    else if(oneShot){this.oneShot=true;this.pendingBaseline=this.baselineRaw=String(this.doc.Content.WordOpenXML);this.frozenText=this.currentText(this.start,this.end,scope==='document'?this.baselineRaw:undefined);this.fresh=true;Promise.resolve().then(()=>{this.fresh=false;});}
    else{this.frozenText=this.currentText(this.start,this.end);this.version=sentVersion?.value??this.fingerprint();this.versionXml=sentVersion?.xml??this.lastFingerprintXml;}
    this.outsideChanges=0;this.markRegion();this.taskId=Date.now().toString(36)+Math.random().toString(36).slice(2,8);this.files=new Set(files.map(p=>p.toLowerCase()));
    this.selectedColumn=null;try{if(Number(r.Cells.Count))this.selectedColumn=Number(r.Cells.Item(1).ColumnIndex);}catch{}
    this.ledger=new Map();this.tainted=false;this.changed=false;this.receipt=null;this.tableMaps=new Map();this.references=new Map();this.originalFormats=new Map();
  }
  get version(){if(this.pendingBaseline!==undefined){const raw=this.pendingBaseline;this.pendingBaseline=undefined;this.versionValue=this.digestXml(raw);this.versionXml=this.lastFingerprintXml;}return this.versionValue;}
  // Every verified version also records the cheap native signature of that same moment (see check cheap).
  set version(value){this.pendingBaseline=undefined;this.versionValue=value;this.cheapSig=this.safeSignature();}
  safeSignature(){try{return this.lightSignature();}catch{return null;}}
  // A light click never computed frozen text; reading it is a programming error, not an empty selection.
  get frozenText(){if(this.lightFrozen)fail('轻量核对的人工点击不保存冻结文字','preflight_failed');return this.frozenValue;}
  set frozenText(value){this.lightFrozen=false;this.frozenValue=value;}
  // Length, paragraph and object counts: no export, no parsing. A same-length edit typed during the click is
  // not seen here; light routes still re-read their own targets before writing and prove untouched text after.
  lightSignature(){const d=this.doc;return [d.Content.End,d.Paragraphs.Count,d.Revisions.Count,d.Tables.Count,d.Comments.Count,d.Fields.Count,d.InlineShapes.Count].map(Number).join(',');}
  fingerprint(){
    // Always export current native state. Reuse parsing only for byte-for-byte identical
    // XML in this session; no timers, document-version guesses or relaxed comparisons.
    // Large documents: beacon around the export; a freeze inside it is identifiable afterwards.
    const big=Number(this.doc.Content?.End)>20000;
    if(big)phaseBeacon('fingerprint:begin',this.doc.Content.End+' chars');
    const value=this.digestXml(String(this.doc.Content.WordOpenXML));
    if(big)phaseBeacon('fingerprint:end',value.slice(0,20));
    return value;
  }
  // One parse per distinct export: the fingerprint and the current body text of the same XML share it.
  parsedExport(raw){if(raw!==this.fingerprintRaw){const d=parseXml(raw);this.fingerprintRaw=raw;this.fingerprintDom=d;this.fingerprintXml=undefined;this.fingerprintBody=undefined;}return this.fingerprintDom;}
  digestXml(raw){
    const d=this.parsedExport(raw);
    if(this.fingerprintXml===undefined){this.fingerprintXml=normalizeWordDom(d);this.fingerprintValue=digest(this.fingerprintXml);}
    this.lastFingerprintXml=this.fingerprintXml;return this.fingerprintValue;
  }
  bodyOf(raw){const d=this.parsedExport(raw);if(this.fingerprintBody===undefined)this.fingerprintBody=currentBodyOf(d);return this.fingerprintBody;}
  checkIdentity(){if(!this.identity.IsEqual(this.app.ActiveDocument.Range(0,0))||String(this.doc.FullName)!==this.fullName)fail('文档已切换或另存，停止任务','document_changed');}
  // The authorized region is the whole paragraphs touched by the frozen range. Edits elsewhere are tolerated only
  // when that region's exported OOXML is unchanged at exactly one candidate position (same place, or shifted by the
  // document length change). Document scope, and proofs that a failed call wrote nothing, stay whole-document strict.
  regionBounds(start=this.start,end=this.end){const ps=paragraphItems(this.doc.Range(start,end).Paragraphs);return ps.length?[Math.min(start,Number(ps[0].Range.Start)),Math.max(end,Number(ps.at(-1).Range.End))]:[start,end];}
  regionDigest(start,end){return digest(normalizedWordXml(String(this.doc.Range(start,end).WordOpenXML)));}
  markRegion(){if(this.light||this.scope==='document'){this.region=null;return;}const [start,end]=this.regionBounds();this.region={start,end,digest:this.regionDigest(start,end),docEnd:Number(this.doc.Content.End)};}
  relocate(raw){
    const r=this.region;if(!r)return false;const delta=Number(this.doc.Content.End)-r.docEnd,shifts=[...new Set([0,delta])];
    // A candidate must still be exactly whole paragraphs: text typed into a region paragraph is an inside change
    // even when the shifted range exports the same OOXML.
    const whole=d=>{const [start,end]=this.regionBounds(r.start+d,r.end+d);return start===r.start+d&&end===r.end+d;};
    const hits=shifts.filter(d=>r.start+d>=0&&r.end+d<=Number(this.doc.Content.End)&&whole(d)&&this.regionDigest(r.start+d,r.end+d)===r.digest);
    if(hits.length!==1)return false;const d=hits[0];
    if(d){this.start+=d;this.end+=d;this.tableMaps.clear();this.references.clear();this.mappingInvalid=true;this.originalFormatsInvalid=true;}
    this.region={...r,start:r.start+d,end:r.end+d,docEnd:Number(this.doc.Content.End)};this.version=raw===undefined?this.fingerprint():this.digestXml(raw);this.versionXml=this.lastFingerprintXml;this.outsideChanges++;return true;
  }
  // cheap (reads and round starts only, user decision 2026-11-03): when the native signature still equals the one
  // taken with the last verified version, skip the whole-document export. Any write, strict proof or changed
  // signature still compares the full fingerprint; a format-only edit is caught at the next write.
  // checkedRaw is the whole-document export this check compared (null when it exported nothing). Nothing can change
  // the document while the check runs synchronously, so the version and a write's first text proof may reuse it.
  check(write=false,{strict=false,cheap=false}={}){
    this.checkedRaw=null;
    if(!this.identity.IsEqual(this.app.ActiveDocument.Range(0,0))||String(this.doc.FullName)!==this.fullName)fail('文档已切换或另存，停止任务','document_changed');
    if(this.tainted&&write)fail('之前的写入结果不确定，禁止继续写入','uncertain_commit');
    if(this.spent)fail('本次点击已执行完毕，请重新点击工具','duplicate_mutation');
    if(this.light){if(!(this.fresh&&!strict)&&this.lightSig!==this.lightSignature())fail('文档在执行期间发生变化，请重新点击工具','content_changed');}
    else if(cheap&&!write&&!strict&&this.cheapSig!==undefined&&this.cheapSig!==null&&this.cheapSig===this.safeSignature()){}
    else if(!(this.fresh&&!strict)){const version=this.version,now=this.fingerprint(),raw=this.fingerprintRaw;
      if(version!==now&&(strict||!this.relocate(raw))){this.debugChange={before:this.versionXml,after:this.lastFingerprintXml};fail(this.region&&!strict?'授权范围内的内容在处理期间被改动，或无法唯一重新定位，请重新发送':'文档在模型处理期间发生变化，请重新发送','content_changed');}
      this.checkedRaw=raw;}
    if(write&&(!this.allowWrite||this.doc.ReadOnly||Number(this.doc.ProtectionType)!==-1))fail('当前请求没有写入权限或文档受保护','write_denied');
  }
  range(scope=this.scope){
    if(!/^(selection|cursor|document)(?:_(paragraphs|cells|find_results))?$/.test(scope))fail('未知scope');
    if(scope.startsWith('document')&&this.scope!=='document')fail('该操作需要全文授权；确需修改时可请求用户确认扩大范围','scope_denied');
    const start=scope.startsWith('document')?0:this.start,end=scope==='cursor'?this.start:scope.startsWith('document')?Number(this.doc.Content.End):this.end;
    return this.doc.Range(start,end);
  }
  scopeRanges(r=this.range(),options){return selectionParts(this,r,options);}
  // A confirmed human drawer may narrow its already-frozen document session to
  // the selection captured at opening. It never reads the current UI selection.
  bindSelection(selection){
    this.check(true);const {start,end,story}=selection;
    if(!this.light||this.scope!=='document'||story!==1||!Number.isInteger(start)||!Number.isInteger(end)||start<0||end<start||end>Number(this.doc.Content.End))fail('冻结选区无效，请重新打开工具','scope_denied');
    this.scope='selection';this.start=start;this.end=end;this.cellSelection=bindSelectionCells(this.doc,selection);this.region=null;
  }
  contains(r,base=this.range()){
    const inside=nativeContains(r,base);
    if(!inside||!this.cellSelection||Number(base.Start)!==this.start||Number(base.End)!==this.end)return inside;
    return selectionContains(r,this.cellSelection);
  }
  authorizedContains(r,base=this.range()){return nativeContains(r,base??this.range())&&nativeContains(r,this.range())&&selectionContains(r,this.cellSelection);}
  selectionInfo(){
    if(!this.cellSelection)return undefined;
    const owner=this.containingTable(),grid=owner?nativeGrid(this,owner.table):null;
    return this.cellSelection.map(c=>{const match=grid?.anchors.find(x=>Number(x.cell.Range.Start)===Number(c.cell.Start)&&Number(x.cell.Range.End)===Number(c.cell.End));
      if(!match)fail('冻结的单元格无法与当前逻辑网格对应，未扩大范围','scope_denied');
      const start=Number(c.range.Start),end=Math.min(Number(c.range.End),Number(c.cell.End)-1);
      return {table_index:owner.path,row:match.row,column:match.column,rowSpan:match.rowSpan,columnSpan:match.columnSpan,start,end};});
  }
  paragraphs(r=this.range(),complete=true){
    const seen=new Set(),out=this.scopeRanges(r).flatMap(part=>paragraphItems(part.Paragraphs)).filter(p=>{
      const range=p.Range;
      const key=Number(range.Start)+':'+Number(range.End);if(seen.has(key))return false;seen.add(key);
      // WPS includes a synthetic row-end paragraph whose Cells points back to
      // the previous cell. Keep real empty cells, but never format that marker.
      if(!String(range.Text).includes('\x07'))return true;
      return items(range.Cells).some(c=>Number(range.Start)>=Number(c.Range.Start)&&Number(range.End)<=Number(c.Range.End));
    });
    if(complete&&out.some(p=>!this.contains(p.Range,r))){
      // Standard/bold styles format the whole paragraphs the range touches, never further ones.
      if(!this.style.expandParagraphs)fail('段落操作需要完整段落选区');
      if(this.receipt&&!this.receipt.paragraphsExpanded){this.receipt.paragraphsExpanded=true;this.receipt.warnings.push('选区未盖住整段，已按所在整段处理');}
    }return out;
  }
  // Undo of a whole task relies on a WPS custom undo record; the panel offers it only with native evidence (undo_task).
  // A paused task resumed later adds one undo record per segment that wrote. Any document change between
  // segments would sit between those records, so one-click undo is then refused instead of undoing it too.
  beginTask({reviewAfter=true}={}){
    if(this.taskStartVersion===undefined){this.taskStartVersion=this.version;this.baselinePending=reviewAfter===true;}
    else{try{if(this.fingerprint()!==this.taskEndVersion)this.undoUnsafe=true;}catch{this.undoUnsafe=true;}}
    this.segmentTouches=this.touches;try{this.app.UndoRecord.StartCustomRecord('WPSCopilot 任务');this.undoRecording=true;}catch{this.undoRecording=false;}
  }
  endTask(){if(this.undoRecording){try{this.app.UndoRecord.EndCustomRecord();}catch{}this.undoRecording=false;}if(this.touches>(this.segmentTouches??0))this.undoSteps=(this.undoSteps||0)+1;try{this.taskEndVersion=this.fingerprint();}catch{}}
  undoTask(){
    this.checkIdentity();if(!this.changed)return {ok:true,changed:false,restored:true,note:'本次任务没有修改文档'};
    if(this.undone)fail('本次任务已经撤销过','duplicate_mutation');
    if(this.undoUnsafe)fail('任务暂停期间文档有其他改动，不能一键撤销；请用WPS撤销或逐条拒绝修订','content_changed');
    if(this.taskEndVersion===undefined||this.fingerprint()!==this.taskEndVersion)fail('任务结束后文档又有改动，不能安全撤销；请用WPS撤销或逐条拒绝修订','content_changed');
    if(this.doc.ReadOnly||Number(this.doc.ProtectionType)!==-1)fail('文档只读或受保护，不能撤销','write_denied');
    // Undo one recorded segment at a time and stop as soon as the start state is back, never beyond the task's own records.
    this.undone=true;let restored=false,undone=0;for(;undone<(this.undoSteps||1)&&!restored;undone++){this.doc.Undo(1);restored=this.fingerprint()===this.taskStartVersion;}
    return {ok:restored,changed:true,restored,undone,note:restored?'已撤销本次任务，文档与任务开始前一致':'已按本次任务的撤销记录回退'+undone+'步，但文档与任务开始前不一致，没有继续撤销；请手动核对'};
  }
  expandToDocument(){if(this.scope==='document')return;this.check();this.scope='document';this.cellSelection=null;this.start=0;this.end=Number(this.doc.Content.End);this.frozenText=this.currentText(0,this.end);this.region=null;}
  // Locate from this task's frozen native coordinates, never the current UI selection. The innermost containing
  // table wins; a range crossing a table boundary cannot authorize either neighbouring table by inference.
  containingTable(){
    const matches=tableTreeFor(this).filter(x=>{const r=x.table.Range;return Number(r.StoryType)===1&&Number(r.Start)<=this.start&&Number(r.End)>=this.end&&this.start<Number(r.End);});
    return matches.sort((a,b)=>(a.table.Range.End-a.table.Range.Start)-(b.table.Range.End-b.table.Range.Start))[0];
  }
  scopeOffer(target='auto'){
    if(!['auto','table','document'].includes(target))fail('target只能是table或document','invalid_arguments');
    this.check(this.allowWrite);if(this.scope==='document')return {target:'document',already:true};
    const t=target==='document'?null:this.containingTable();
    if(target==='table'&&!t)fail('发送时的选区没有唯一的所属表格；请在目标表内选择后重新发送','invalid_arguments');
    const kind=t?'table':'document',start=t?Number(t.table.Range.Start):0,end=t?Number(t.table.Range.End):Number(this.doc.Content.End);
    return {target:kind,table_index:t?.path,start,end,fromStart:this.start,fromEnd:this.end,version:this.version,
      already:kind==='table'&&start===this.start&&end===this.end,proof:kind==='table'?this.regionDigest(start,end):this.version};
  }
  applyScopeOffer(offer){
    // Nothing may change between the prompt and the click, including an outside edit or a document switch.
    this.check(this.allowWrite,{strict:true});
    if(!offer||offer.version!==this.version||offer.fromStart!==this.start||offer.fromEnd!==this.end)fail('确认期间授权目标发生变化，请重新发送','content_changed');
    const from={start:this.start,end:this.end,text:this.frozenText};let selectedCells=this.selectionInfo();
    if(offer.target==='table'){
      const t=this.containingTable();
      if(!t||t.path!==offer.table_index||Number(t.table.Range.Start)!==offer.start||Number(t.table.Range.End)!==offer.end||this.regionDigest(offer.start,offer.end)!==offer.proof)fail('确认期间目标表格发生变化，请重新发送','content_changed');
      if(!selectedCells)try{selectedCells=nativeGrid(this,t.table).anchors.filter(x=>{const r=x.cell.Range;return from.start===from.end?Number(r.Start)<=from.start&&from.start<Number(r.End):Number(r.End)>from.start&&Number(r.Start)<from.end;}).map(x=>({row:x.row,column:x.column,rowSpan:x.rowSpan,columnSpan:x.columnSpan}));}catch{}
    }else if(offer.target!=='document'||offer.start!==0||offer.end!==Number(this.doc.Content.End))fail('无效的授权目标','invalid_arguments');
    // Keep the selection protocol: its native bounds now cover exactly the approved table. This does not grant
    // document-scope tools or turn a later UI selection into permission. Preserve all receipts and the ledger.
    this.scope=offer.target==='document'?'document':'selection';this.cellSelection=null;this.start=offer.start;this.end=offer.end;this.frozenText=this.currentText(this.start,this.end);this.markRegion();
    if(this.originalFormatsCaptured)this.originalFormatsInvalid=true;
    if(this.taskBaseline)this.taskBaseline={...this.taskBaseline,unavailable:[...(this.taskBaseline.unavailable||[]),'授权在首次写入之后扩大；新增范围没有任务开始时的格式基线。']};
    this.scopeExpansion={target:offer.target,table_index:offer.table_index,start:this.start,end:this.end,originalSelection:{...from,selectedCells,note:'授权扩大时的原选区；结构修改后请用新表格模型定位，不复用旧坐标。'}};
    return this.scopeExpansion;
  }
  // Text shown to the model: raw Range.Text still holds tracked deletions, which read as duplicated wording after an
  // earlier tracked edit. An export is only parsed when the range has revisions, and never replaces the raw text with a longer one.
  currentText(start,end,xml){
    if(this.cellSelection){const parts=this.scopeRanges(this.doc.Range(start,end),{body:true});return parts.map((r,i)=>{const text=currentRangeText(r);return i<parts.length-1||this.cellSelection.some(c=>Number(r.End)===Number(c.cell.End)-1)?text+'\r':text;}).join('');}
    return currentRangeText(this.doc.Range(start,end),xml);
  }
  tables(r=this.range()){return tableTreeFor(this).filter(x=>!x.parent&&this.contains(x.table.Range,r)).map(x=>x.table);}
  tableTargets(r=this.range()){
    return tableTreeFor(this).filter(x=>this.contains(x.table.Range,r)).map(x=>({table_index:x.path,start:Number(x.table.Range.Start),end:Number(x.table.Range.End)}));
  }
  table(args,r=this.range(),{partial=false,tree}={}){
    const all=tree||tableTreeFor(this),eligible=x=>partial?Number(x.table.Range.StoryType)===Number(r.StoryType)&&x.table.Range.End>r.Start&&x.table.Range.Start<r.End:this.contains(x.table.Range,r);
    const available=all.filter(eligible),candidates=available.filter(x=>!available.includes(x.parent));let t;
    const hint=()=>{const paths=all.filter(x=>this.contains(x.table.Range,r)).map(x=>x.path);return paths.length?'当前授权内完整表的全文路径：'+paths.join('、')+'；请按目标选择，table_index不是选区内序号。':'当前范围没有完整表；可继续使用read_selection处理选区文字。需要联动其他单元格时调用request_scope_expansion(target="table")，等待用户授权当前整表；也可完整选中目标表后重新发送。不要猜全文偏移或自行扩大范围。';};
    const scopeFailure=message=>{const owner=this.containingTable();if(owner&&(!args.table_index||String(args.table_index)===owner.path)&&!this.contains(owner.table.Range,r)&&Number(r.Start)===this.start&&Number(r.End)===this.end)throw Object.assign(Error(message),{code:'scope_denied',scopeTarget:'table'});fail(message);};
    if(args.table_index!==undefined){const path=String(args.table_index);if(!/^[1-9]\d*(?:\.[1-9]\d*)*$/.test(path))fail('table_index必须是正整数或read_table_model返回的嵌套路径');t=all.find(x=>x.path===path)?.table;if(!t)fail('表格路径不存在：'+path+'。'+hint());}
    else {if(candidates.length!==1)scopeFailure('无法唯一定位授权内的完整表。'+hint());t=candidates[0].table;}
    if(!eligible({table:t}))scopeFailure('目标表没有完整落在授权范围内。'+hint());return t;
  }
  simple(r,{allowTables=false,allowComments=false,allowInsertions=false,allowBookmarks=false}={}){
    if(this.cellSelection&&!this.authorizedContains(r,this.targetRange))fail('文字目标包含未选中的单元格，未写入','scope_denied');
    for(const key of ['Fields','InlineShapes',...allowBookmarks?[]:['Bookmarks'],...allowInsertions?[]:['Revisions'],...allowComments?[]:['Comments'],...allowTables?[]:['Tables']])if(Number(r[key].Count))fail('目标含受保护对象：'+key);
    const xml=String(r.WordOpenXML);
    if(/<(?:\w+:)?(?:sdt|drawing|pict|object|footnoteReference|endnoteReference|fldChar|moveFrom|moveTo)\b/.test(xml))fail('目标含复杂对象，不能破坏后继续执行');
    // Text edits may change text an earlier tracked edit inserted: it is current text at its own native offsets.
    // Deletions and format revisions put raw text apart from current text, so they still refuse.
    if(allowInsertions&&Number(r.Revisions.Count)&&(/<(?:\w+:)?(?:del|delText|delInstrText|\w+Change)\b/.test(xml)||currentBody(xml).replace(/\r$/,'')!==String(r.Text).replace(/\r$/,'')))fail('目标含受保护对象：Revisions（删除或格式修订）');
  }
  requireFiles(...paths){for(const p of paths)if(!this.files.has(String(p).toLowerCase()))fail('请先在侧栏文件授权中明确添加路径：'+p,'file_denied');}
  startReceipt(id){this.receipt={tool:id,ok:true,changed:false,targets:0,verified:0,mismatched:0,unverifiable:0,warnings:[],...this.light?{proofTier:'light'}:{}};return this.receipt;}
  touch(){if(this.activeSignal?.aborted)throw new DOMException('已取消','AbortError');this.checkIdentity();if(!this.allowWrite||this.doc.ReadOnly||Number(this.doc.ProtectionType)!==-1)fail('当前请求没有写入权限或文档受保护','write_denied');this.nativeReads=null;this.changed=true;this.receipt.changed=true;this.touches=(this.touches||0)+1;}
  verify(actual,expected,label){this.receipt.targets++;if(sameValue(actual,expected))this.receipt.verified++;else{this.receipt.mismatched++;this.receipt.warnings.push(label+' 回读不符');this.receipt.ok=false;this.receipt.mismatchSamples??=[];if(this.receipt.mismatchSamples.length<3)this.receipt.mismatchSamples.push({label,actual:String(actual).slice(0,2000),expected:String(expected).slice(0,2000)});}}
  unknown(label){this.receipt.targets++;this.receipt.unverifiable++;this.receipt.ok=false;this.receipt.warnings.push(label+' 无法核实');}
  async property(r,path,value,signal){
    if(this.cellSelection&&!this.authorizedContains(r,this.targetRange))fail('格式目标包含未选中的单元格，未写入','scope_denied');
    const keys=path.split('.'),obj=keys.slice(0,-1).reduce((o,k)=>o[k],r),key=keys.at(-1);
    if(obj[key]===undefined)fail('WPS未提供属性：'+path,'api_unavailable');
    this.touch();obj[key]=value;
    await this.readProperty(r,path,value,signal);
  }
  async readProperty(r,path,value,signal){
    const keys=path.split('.'),start=Number(r.Start),end=Number(r.End),read=(a,b)=>{try{return keys.reduce((o,k)=>o[k],this.doc.Range(a,b));}catch{return undefined;}};
    const visit=async(start,end)=>{await yieldUI(signal);const actual=read(start,end);
      if(actual===undefined||Number(actual)===9999999){if(end-start>128){const mid=Math.floor((start+end)/2);await visit(start,mid);await visit(mid,end);}else this.unknown(path);}
      else this.verify(actual,value,path);
    };
    // WPS reports a mixed range as 9999999, so one whole-range read equal to the written value covers every chunk.
    // Anything else (mixed, unreadable or different) falls back to the chunked scan for its exact findings.
    if(end-start>1024){await yieldUI(signal);const whole=read(start,end);if(whole!==undefined&&Number(whole)!==9999999&&sameValue(whole,value)){this.verify(whole,value,path);return;}}
    for(let pos=start;pos<end;pos+=4096)await visit(pos,Math.min(pos+4096,end));
  }
  async tracking(enabled,fn){const before=this.doc.TrackRevisions;try{this.doc.TrackRevisions=enabled;return await fn();}finally{this.doc.TrackRevisions=before;this.receipt.revisionPolicy={duringOperation:enabled?'enabled':'temporarily_disabled',restored:true};}}
  async captureOriginalFormats(signal){
    if(this.originalFormatsCaptured||this.originalFormatsInvalid)return;const props={bold:'Bold',italic:'Italic',chinese_font:'NameFarEast',latin_font:'NameAscii',font_size:'Size'};
    // Every bisection node yields (throttled): a mixed-format scan over a large real document makes
    // thousands of synchronous Font reads, and one uninterrupted block starves the WPS UI thread.
    const t0=Date.now();phaseBeacon('formats:begin',(this.end-this.start)+' chars');
    const visit=async(start,end)=>{await yieldUI(signal);const f=this.doc.Range(start,end).Font,state=Object.fromEntries(Object.entries(props).map(([k,p])=>[k,f[p]]));const mixed=Object.values(state).some(v=>v===undefined||v===''||Number(v)===9999999);if(mixed&&end-start>1){const mid=Math.floor((start+end)/2);await visit(start,mid);await visit(mid,end);}else for(let i=start;i<end;i++)this.originalFormats.set(i,state);};
    for(const part of this.scopeRanges(this.range(),{body:true}))for(let at=Number(part.Start);at<Number(part.End);at+=2048){await yieldUI(signal);await visit(at,Math.min(at+2048,Number(part.End)));}this.originalFormatsCaptured=true;this.originalFormatVersion=this.end;
    phaseBeacon('formats:end',this.originalFormats.size+' chars '+(Date.now()-t0)+'ms');
  }
  // After a write: a whole-document text proof exported after this call's last write (no touch since) is the new
  // version, with the native signature taken at that export. Anything edited after it shows up as a difference at
  // the next check instead of being absorbed. Otherwise export now.
  adoptVersion(){const p=this.proofExport;
    if(p&&p.touches===(this.touches||0)){this.version=this.digestXml(p.raw);this.cheapSig=p.sig;}else this.version=this.fingerprint();
    this.versionXml=this.lastFingerprintXml;}
  // Records an exact whole-document export taken right after a write, for adoptVersion.
  proofAfterWrite(raw){this.proofExport={raw,touches:this.touches||0,sig:this.safeSignature()};}
  // The review baseline is the frozen scope just before an Agent task's first write; a failed read is recorded, never retried.
  async captureBaseline(signal){if(!this.baselinePending||!this.baselineReader)return;this.baselinePending=false;try{this.taskBaseline=await this.baselineReader(this,signal);}catch(e){this.taskBaseline={ok:false,error:e.message};}}
  async run(id,args,scope,handler,signal,readOnly=false){
    this.check(!readOnly,{cheap:readOnly});const signature=this.taskId+':'+operationKey(id,args,scope,this);
    if(!readOnly&&this.ledger.has(signature))fail('本次任务已经执行过相同操作，不重放','duplicate_mutation');
    this.startReceipt(id);this.activeSignal=signal;if(!readOnly)this.ledger.set(signature,'attempted');
    this.nativeReads={};this.textProof=null;this.proofExport=null;
    // The export the pre-write check just compared is the document before this call's first write; a text proof
    // may start from it while no write has happened since (touches unchanged) and the native signature still matches
    // (an edit typed during the call's own awaits, such as a long review baseline, then gets a fresh export instead).
    this.preWrite=!readOnly&&this.checkedRaw?{raw:this.checkedRaw,touches:this.touches||0,sig:this.safeSignature()}:null;
    const oldEnd=Number(this.doc.Content.End);
    phaseBeacon('run:begin',id+(readOnly?' read':' write'));
    // The first check is synchronous and already owns preflight. No await or native write occurs before here.
    try{if(this.cellSelection&&!cellScopeTools.has(id)&&!(id.startsWith('manual:')&&this.manualRange&&this.authorizedContains(this.manualRange))){const error=new Error('该工具需要一个连续目标；当前为多个单元格，请明确选中格内目标，或申请整表授权后执行。');throw Object.assign(error,{code:'scope_denied',scopeTarget:'table'});}
      if(this.cellSelection&&(id==='set_table_cell_format'&&['height_cm','width_cm'].some(k=>args[k]!==undefined)||id==='set_paragraph_format'&&['list_type','list_level','convert_list_to_text'].some(k=>args[k]!==undefined)))throw Object.assign(new Error('该属性可能联动未选中的行列或编号，需要先申请整表授权。'),{code:'scope_denied',scopeTarget:'table'});
      if(!readOnly)await this.captureBaseline(signal);if(!readOnly&&/^(set_font|set_headings_format|set_paragraph_format|set_line_spacing|set_outline_level|configure_automatic_numbering|call_manual_action)$/.test(id))await this.captureOriginalFormats(signal);this.targetRange=this.range(scope);const data=await handler(this,args,this.targetRange,signal);if(data!==undefined)this.receipt.data=data;
      // A one-shot session is never checked again, so it skips the post-write export and refuses further use.
      if(!readOnly&&this.oneShot)this.spent=true;
      else if(!readOnly){const delta=Number(this.doc.Content.End)-oldEnd;this.end+=delta;if(this.light)this.lightSig=this.lightSignature();else this.adoptVersion();if(this.receipt.changed&&(/text|prefix|suffix|renumber|convert|reorder|rewrite/.test(id)||delta))this.originalFormatsInvalid=true;if(delta&&this.tableMaps.size&&!id.includes('table')&&!id.includes('excel')){this.tableMaps.clear();this.mappingInvalid=true;}if(!this.receipt.ok&&this.receipt.changed){if(this.style.isolateMismatch&&this.receipt.mismatched>0&&!this.receipt.unverifiable)this.receipt.isolated=true;else this.tainted=true;}this.markRegion();}
      this.receipt.writeState=this.receipt.changed?'written':'not_started';phaseBeacon('run:end',id+' '+(this.receipt.changed?'written':'nowrite'));return this.receipt;
    }catch(e){if(this.receipt.changed){this.tainted=true;try{this.version=this.fingerprint();this.versionXml=this.lastFingerprintXml;}catch{}}
      // Only a structured failure before touch(), with unchanged native evidence, releases
      // this attempt. Successful or uncertain operations remain permanently reserved.
      let provenUnwritten=!this.receipt.changed;
      if(provenUnwritten){try{this.check(false,{strict:true});}catch{provenUnwritten=false;}}
      if(!readOnly&&provenUnwritten&&['preflight_failed','scope_denied','api_unavailable','invalid_selector','stale_reference'].includes(e.code))this.ledger.delete(signature);
      return {...this.receipt,ok:false,error:e.message,errorCode:e.code||'execution_failed',...e.scopeTarget?{scopeTarget:e.scopeTarget}:{},writeState:provenUnwritten?'not_started':'unknown',uncertain:!provenUnwritten};
    }finally{this.nativeReads=null;this.textProof=null;this.proofExport=null;this.preWrite=null;this.targetRange=null;}
  }
}
