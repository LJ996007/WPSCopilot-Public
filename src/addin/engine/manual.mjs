import {fail,items,num,CM,cleanCell} from './util.mjs';
import {textHandlers,cellBody,replaceRange} from './text.mjs';
import {formatHandlers} from './format.mjs';
import {tableHandlers} from './tables.mjs';
import {revisionHandlers} from './revisions.mjs';
const aliases={
 set_cnen_font_only:['set_font',{chinese_font:'宋体',latin_font:'Times New Roman'}],
 add_triangle_to_paragraphs:['insert_prefix_to_paragraphs',{prefix:'△',skip_if_exists:true}],
 replace_checked_box:['replace_text',{find:'☑',replace:'■'}],
 add_comment_tongshang:['add_comment',{comment_text:'同上'}],
 delete_comments_in_selection:['delete_comments',{}],delete_selected_comments:['delete_comments',{}],
 accept_revisions_in_selection:['accept_revisions',{}],
 set_outline_body:['set_outline_level',{outline_level:'body'}],
 single_line_spacing:['set_paragraph_format',{line_spacing_multiple:1,space_before:0,space_after:0}],
 line_spacing_1_5:['set_paragraph_format',{line_spacing_multiple:1.5,space_before:0,space_after:0}],
 first_line_indent_2_chars:['set_paragraph_format',{first_line_indent_chars:2}],
 highlight_relative_terms:['highlight_terms',{terms:['较','优','良','差','一般','相对']}],
 autofit_selected_table_to_window:['set_table_layout',{autofit:'window'}],autofit_all_tables_to_window:['set_table_layout',{autofit:'window'}]
};
export const agentManualActions=['set_body_text_format','set_cnen_font_only','replace_half_to_full','format_selected_table','autofit_selected_table_to_window','single_line_spacing','line_spacing_1_5','set_outline_body','add_triangle_to_paragraphs','replace_checked_box','fill_selected_column_serial','set_table_row_height_1cm','set_selected_rows_height_1cm'];
export const interactiveActions={common_phrase_insert_popup:'请提供要插入的常用语，调用insert_text。',range_select_mode:'请在WPS选择范围，或在侧栏选择全文后重新发送。',industry_standard_popup:'请明确行业及经核实的标准文字，再调用insert_text。',special_symbol_popup:'请提供要插入的数字符号，调用insert_text。',generate_tender_draft:'当前独立项目未包含招标范本生成向导。',outline_level_popup:'请给出大纲级别，调用set_outline_level。',quick_comment_popup:'请给出批注文字，调用add_comment。',batch_add_comments:'请给出查找原文与批注，调用add_comment(target_text,comment_text)。',excel_comments_in_selection:'请授权Excel路径后读取两列规则，再逐条add_comment。',change_comment_author:'批注/修订作者文件级改写尚未接入JS版，不修改文件。',extract_table_to_excel:'请授权导出路径后调用export_table_excel。',batch_format_tables_by_displayed_page:'按显示页码批量整理的分页稳定性尚未验证，不自动执行。'};
export const manualHandlers={
 async call_manual_action(s,a,r,signal){
  const id=String(a.action_id),all={...textHandlers,...formatHandlers,...tableHandlers,...revisionHandlers};
  if(!agentManualActions.includes(id))fail('该动作不在原版Agent允许的13项人工格式动作中；'+(interactiveActions[id]||'请使用对应的专用原语。'),'manual_action_denied');
  if(interactiveActions[id])fail(interactiveActions[id],'needs_input');
  if(aliases[id]){if(id==='autofit_all_tables_to_window'&&s.scope!=='document')fail('需要全文授权');const [tool,args]=aliases[id];return all[tool](s,args,r,signal);}
  if(id==='toggle_track_revisions'){s.touch();const v=!s.doc.TrackRevisions;s.doc.TrackRevisions=v;s.verify(Boolean(s.doc.TrackRevisions),v,'修订开关');return;}
  if(id==='insert_today_date'){const d=new Date();return textHandlers.insert_text(s,{text:`${d.getFullYear()}年${d.getMonth()+1}月${d.getDate()}日`},r,signal);}
  if(id==='replace_half_to_full'){for(const [find,replace]of [[',','，'],[';', '；'],[':', '：']])await textHandlers.replace_text(s,{find,replace},r,signal);return;}
  if(id==='set_body_text_format'){await formatHandlers.set_font(s,{chinese_font:'宋体',latin_font:'Times New Roman',font_size:12},r,signal);return formatHandlers.set_paragraph_format(s,{first_line_indent_cm:0.7,left_indent_points:0,right_indent_points:0,space_before:0,space_after:0,line_spacing_multiple:1.5,alignment:'left',outline_level:'body'},r,signal);}
  if(id==='count_specific_symbols')return Object.fromEntries(['★','#','＃','▲','△','●'].map(c=>[c,String(r.Text).split(c).length-1]));
  if(['sum_selected_cells','sum_selected_column_cells','extract_max_score_each_cell'].includes(id)){let cells=items(r.Cells).filter(c=>s.contains(c.Range,r));if(id==='sum_selected_column_cells'){const table=s.table({},r),col=s.selectedColumn??fail('发送时没有选中表格列');cells=items(table.Columns.Item(col).Cells);}const values=cells.map(c=>{const text=cleanCell(c.Range.Text);if(id==='extract_max_score_each_cell'){const scores=[...text.matchAll(/(\d+(?:\.\d+)?)\s*分/g)].map(m=>Number(m[1]));return scores.length?Math.max(...scores):0;}const n=Number(text.replace(/[,，]/g,''));return Number.isFinite(n)?n:null;});return {values,sum:values.reduce((sum,n)=>sum+(n??0),0),unparsed:values.filter(x=>x===null).length};}
  if(id==='format_selected_table'){for(const t of s.tables(r)){await formatHandlers.set_font(s,{chinese_font:'宋体'},t.Range,signal);await formatHandlers.set_paragraph_format(s,{first_line_indent_points:0,left_indent_points:0,right_indent_points:0,line_spacing_multiple:1.2},t.Range,signal);s.touch();t.Range.Cells.VerticalAlignment=1;t.AutoFitBehavior(2);s.verify(t.Range.Cells.VerticalAlignment,1,'表格垂直对齐');}return;}
  if(['set_table_row_height_1cm','set_selected_rows_height_1cm'].includes(id)){const rows=id==='set_table_row_height_1cm'?s.tables(r).flatMap(t=>items(t.Rows)):items(r.Rows).filter(row=>s.contains(row.Range,r));for(const row of rows){s.touch();row.SetHeight(CM,1);s.verify(row.HeightRule,1,'最小行高规则');s.verify(row.Height,CM,'行高');}return;}
  if(id==='fill_selected_column_serial'){const cells=items(r.Cells).filter(c=>s.contains(c.Range,r)),groups=new Map();for(const c of cells){const col=Number(c.ColumnIndex);if(!groups.has(col))groups.set(col,[]);groups.get(col).push(c);}const plans=[];for(const group of groups.values()){const seed=cleanCell(group[0].Range.Text),m=/\d+/.exec(seed);if(!m)fail('首格序号不受支持');group.forEach((c,i)=>plans.push({r:cellBody(s,c),text:seed.replace(/\d+/,String(Number(m[0])+i).padStart(m[0].length,'0'))}));}for(const p of plans)s.simple(p.r,{allowTables:true});for(const p of plans.reverse())await replaceRange(s,p.r,p.text,signal,{cell:true});return;}
  if(id==='delete_empty_rows_in_selected_column'){const t=s.table({},r);const col=s.selectedColumn??fail('发送时没有选中表格列'),rows=items(t.Rows).filter(row=>!cleanCell(row.Cells.Item(col).Range.Text).trim()).map(row=>Number(row.Index));for(const row of rows.reverse())await tableHandlers.delete_table_row(s,{row},r,signal);return;}
  fail('未知人工动作：'+id);
 }
};
