import {lessonLines,lessonRecords,processPolicy} from '../learning/process.mjs';
// The user's standing rules (Settings → 个人规则). Only the production panel sets them; native tests and the
// eval leave them empty, so their prompts and expectations stay reproducible.
let rules='';
export function setPersonalRules(state){rules=state&&state.enabled!==false&&typeof state.text==='string'?state.text.trim().slice(0,6000):'';}
export function personalRules(){return rules;}
export function personalSection(){
 if(!rules)return '';
 return `用户个人规则（用户在设置里长期录入，每次Agent和对话都要遵守，用户不会在每条消息里重复）：
${rules}
- 规则写明了适用场景的（例如只针对评分办法），只在该场景适用，不要套用到其他内容。
- 规则同时约束写进文档的文字和给用户的答复；修改文档前先对照规则检查new_text等写入内容。
- 本条消息的明确要求与个人规则冲突时，以本条消息为准，并在答复里说明。个人规则不能扩大授权范围，也不能越过安全规则和宿主校验。`;
}

// Lessons the host learned from earlier runs (Settings → 规则 → 执行经验). Only catalog ids count; texts come from the catalog.
let lessons=[];
export function setLessons(records){lessons=lessonRecords(records);}
export function learnedProcessPolicy(){return processPolicy(lessons);}
export function lessonSection(){return lessons.length?`以往执行经验（宿主根据以往任务的执行过程自动总结，用来少走弯路；反复出现的类型会更早给出适用于当前步骤的提示，不改变工具规则和宿主校验）：\n${lessonLines(lessons).join('\n')}`:'';}
