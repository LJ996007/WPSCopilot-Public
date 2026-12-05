// Process analysis after an Agent or Chat turn. The host looks only at what the turn did (tool calls, results,
// rounds, time), never at document text, and maps detours to a fixed catalog of lessons. Lesson texts come only
// from this catalog, so a stored record or a model reply can never add its own instructions to later prompts.
// Lessons steer how the model works; tool contracts, gating and host checks stay unchanged.
export const LESSONS={
 reread_selection:{skill:'复用当前任务已读取的证据',text:'首条消息已完整提供的选区原文、当前版本先前读取的原文或格式证据可以直接使用，不重复读取；沿返回的nextOffset继续未读部分。写入或版本变化后重新读取所需证据，不使用旧版本作当前结果。'},
 rediscover_tools:{skill:'直接使用已附的工具参数',text:'系统消息已附相关工具参数时直接调用，不再用list_local_primitives查询；确需查询时一次写清关键词，不重复查询。'},
 table_read_detour:{skill:'单元格内改字不读整表',text:'只选中表格单元格里的文字（没有选中整张表）时，改措辞直接用rewrite_paragraphs，不先调用read_table_model。'},
 find_replace_miss:{skill:'查找不到时核对按段改写',text:'replace_text或delete_text明确未写入且target_not_found时，核对已读原文，可用rewrite_paragraphs按段写出完整新文字；保留原目标、章节和排除条件。保护、范围、旧修订或未知提交的拒绝不能换工具绕过。'},
 separate_understanding:{skill:'理解卡和修改同批提交',text:'无需用户确认的理解卡与第一批修改放在同一批工具调用里提交；需要确认时正常等待用户，不为节省轮次跳过确认。'},
 plan_for_simple:{skill:'简单修改不做计划',text:'只改一两处的简单修改直接调用修改工具，不调用plan_task。'},
 repeated_failure:{skill:'同一失败不原样重试',text:'同一工具连续两次失败时，先读recovery诊断换方法，不原样重试相同调用。'}
};
const TEXT_TOOLS=new Set(['replace_text','delete_text']),SLOW_MS=90000,MANY_ROUNDS=5;
const SIMPLE_TOOLS=new Set(['rewrite_paragraphs','replace_text','set_font','set_paragraph_format','set_line_spacing','set_table_cell_text']);
export const knownLesson=id=>typeof id==='string'&&Object.hasOwn(LESSONS,id);
export function lessonRecords(records=[]){
 const byId=new Map();for(const r of Array.isArray(records)?records:[]){if(!knownLesson(r?.id))continue;const n=Number(r.count),count=Number.isFinite(n)?Math.max(1,Math.min(1e6,Math.floor(n))):1;byId.set(r.id,{id:r.id,count:Math.max(count,byId.get(r.id)?.count||0)});}return [...byId.values()];
}

// tools: [{round,name,primitive,ok,errorCode,changed}] in call order. selectionShown: the first message held the
// complete selection text. related: primitive ids already given in the system message.
export function analyzeProcess({tools=[],rounds=0,ms=0,selectionShown=false,related=[],outcomeStatus}={}){
 const found=new Map(),add=(id,detail)=>{if(knownLesson(id)&&!found.has(id))found.set(id,detail);};
 const calls=name=>tools.filter(t=>t.name===name),mutations=tools.filter(t=>t.name==='run_local_primitive'&&t.mutation);
 let wrote=false;const rereads=tools.filter(t=>{if(t.changed)wrote=true;return t.ok&&(t.readRepeated===true||t.readLowYield===true||t.readRepeated===undefined&&selectionShown&&!wrote&&t.name==='read_selection');});
 if(rereads.length)add('reread_selection',`重复或高度重叠读取${rereads.length}次，当前证据已提供`);
 const discoveries=calls('list_local_primitives');
 if(discoveries.some(t=>t.contractAlreadyProvided===true))add('rediscover_tools',`重复查询已提供的工具参数${discoveries.filter(t=>t.contractAlreadyProvided).length}次`);
 if(tools.some((t,i)=>t.name==='read_table_model'&&!t.ok&&t.errorCode==='read_table_target_not_found'&&tools.slice(i+1).some(x=>x.mutation&&x.primitive==='rewrite_paragraphs'&&x.ok)))add('table_read_detour','整表读取失败后，已用按段改写完成文字操作');
 const misses=mutations.filter(t=>TEXT_TOOLS.has(t.primitive)&&!t.ok&&t.unwritten===true&&t.errorCode==='target_not_found'&&t.recoveryKind==='locate');
 if(misses.length)add('find_replace_miss',`查找替换失败${misses.length}次`);
 const byRound=new Map();for(const t of tools){if(!byRound.has(t.round))byRound.set(t.round,[]);byRound.get(t.round).push(t);}
 const cardRound=[...byRound.entries()].find(([,list])=>list.some(t=>t.name==='submit_understanding'));
 if(cardRound&&cardRound[1].some(t=>t.name==='submit_understanding'&&t.ok&&t.waitedForConfirmation===false)&&!cardRound[1].some(t=>t.mutation)&&mutations.some(t=>t.round>cardRound[0]))add('separate_understanding','无需确认的理解卡单独占了一轮');
 if(['complete','complete_unverified'].includes(outcomeStatus)&&mutations.length>=1&&mutations.length<=2&&mutations.every(t=>t.ok&&SIMPLE_TOOLS.has(t.primitive)&&t.targets>0&&t.targets<=2)&&calls('plan_task').some(t=>t.ok&&t.planMutationSteps>=1&&t.planMutationSteps<=2&&t.planOperations<=2&&t.planHasDependencies===false))add('plan_for_simple',`为${mutations.length}次简单修改单独登记了计划`);
 if(mutations.some(t=>!t.ok&&t.unwritten===true&&t.repeatedAttempt===true&&t.recoveryKind))add('repeated_failure','同一个明确未写入的失败调用未改参数就再次提交');
 const failures=tools.filter(t=>!t.ok).length,slow=ms>SLOW_MS||rounds>MANY_ROUNDS;
 return {rounds,calls:tools.length,failures,ms,slow,findings:[...found].map(([id,detail])=>({id,detail,skill:LESSONS[id].skill}))};
}
// Lessons for the prompt: the known ids only, most frequent first.
export function lessonLines(records=[],limit=12){
 return lessonRecords(records).sort((a,b)=>b.count-a.count).slice(0,limit).map(r=>`- ${LESSONS[r.id].text}（以往出现${r.count}次）`);
}
// Historical counts choose when fixed, context-specific advice appears. They never change tools, authorization,
// native validation, retry permission or loop limits. Freeze this policy on the controller for the whole task.
export function processPolicy(records=[]){
 const counts=Object.fromEntries(lessonRecords(records).map(r=>[r.id,r.count]));return {counts,rereadAfter:counts.reread_selection>=2?1:2,rediscoverAfter:counts.rediscover_tools>=2?1:2,locateAfter:counts.find_replace_miss>=2?1:2};
}
export function processHint(policy,state,event){
 state.sent??=new Set();let id,text,key;
 if(event.readRepeated||event.readLowYield){state.rereads=(state.rereads||0)+1;if(state.rereads>=policy.rereadAfter){id='reread_selection';key=id+':'+event.readGeneration;text='当前版本的这些证据已经返回，直接使用先前完整结果；不要通过小幅移动offset反复读取重叠正文。'+(Number.isInteger(event.nextUnreadOffset)?'如仍需后文，从宿主已读区间末端 '+event.nextUnreadOffset+' 继续；只读原目标需要的部分。':'证据足够时直接作答；未覆盖的部分不能宣称已核对。');}}
 else if(event.readChannel)state.rereads=0;
 if(event.contractAlreadyProvided){state.discoveries=(state.discoveries||0)+1;if(state.discoveries>=policy.rediscoverAfter){id='rediscover_tools';text=LESSONS[id].text;}}
 if(TEXT_TOOLS.has(event.primitive)&&event.unwritten&&event.errorCode==='target_not_found'&&event.recoveryKind==='locate'){
  state.misses=(state.misses||0)+1;if(state.misses>=policy.locateAfter){id='find_replace_miss';text=LESSONS[id].text;}
 }
 if(!id)return null;key??=id;if(state.sent.has(key))return null;state.sent.add(key);return {lessonId:id,previousCount:policy.counts[id]||0,text};
}
