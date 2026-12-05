import http from 'node:http';
import { readFile, writeFile, appendFile, mkdir } from 'node:fs/promises';
import {reportHtml} from './addin/consistency/report.mjs';
import { randomBytes } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import {searchTechnical,readTechnical} from './services/technical-search.mjs';
import {searchCredentials} from './services/search-credentials.mjs';
import {searchProcurement,readProcurement} from './services/procurement-search.mjs';
import {searchWeb,readWeb} from './services/web-search.mjs';
import {createSolutionMemory} from './services/solution-memory.mjs';
import {servedFiles} from './services/served-files.mjs';
import {buildId} from './addin/engine/verification.mjs';
import {relayLocalModel} from './services/local-model.mjs';
import {createModelSettings} from './services/model-settings.mjs';
import {createPersonalRules} from './services/personal-rules.mjs';
import {createAgentLessons} from './services/agent-lessons.mjs';
import {createChatHistory} from './services/chat-history.mjs';
const root=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const addin=path.join(root,'src','addin');
const port=Number(process.env.WPSCOPILOT_PORT||38892), origin=`http://127.0.0.1:${port}`;
const token=randomBytes(32).toString('hex');
// A new id on every start: an open panel from an earlier start sees it change and reloads (its token is stale too).
const instance=randomBytes(8).toString('hex');
const solutionMemory=createSolutionMemory(path.join(root,'.local','recovery-experience.json'),buildId);
const modelSettings=createModelSettings(path.join(root,'.local','model-settings.json'));
const personalRules=createPersonalRules(path.join(root,'.local','personal-rules.json'));
const agentLessons=createAgentLessons(path.join(root,'.local','agent-lessons.json'));
const chatHistory=createChatHistory(path.join(root,'.local','chat-history'));
const allowed=servedFiles();
const types={'.html':'text/html; charset=utf-8','.xml':'application/xml','.js':'text/javascript; charset=utf-8','.mjs':'text/javascript; charset=utf-8','.css':'text/css; charset=utf-8'};
async function body(req){const chunks=[];let bytes=0;for await(const chunk of req){bytes+=chunk.length;if(bytes>2000000)throw Error('请求过大');chunks.push(chunk);}return JSON.parse(Buffer.concat(chunks).toString('utf8')||'{}');}
function json(res,status,data){res.writeHead(status,{'Content-Type':'application/json; charset=utf-8'});res.end(JSON.stringify(data));}
await mkdir(path.join(root,'logs'),{recursive:true});
const server=http.createServer(async(req,res)=>{
  res.setHeader('X-Content-Type-Options','nosniff');res.setHeader('Cache-Control','no-store');
  if(req.headers.host!==`127.0.0.1:${port}`)return json(res,403,{error:'无效主机'});
  const url=new URL(req.url,origin);
  try {
    if(req.method==='GET'&&url.pathname==='/health')return json(res,200,{app:'WPSCopilot',version:'0.2.0',instance});
    // Heartbeat log: the add-in beacons before/after heavy synchronous WPS calls, so a frozen WPS
    // leaves the last phase here. Diagnostic data only; origin-checked, tight field limits.
    if(req.method==='POST'&&url.pathname==='/api/task-phase'&&req.headers.origin===origin){res.setHeader('Access-Control-Allow-Origin',origin);res.setHeader('Vary','Origin');
      const data=await body(req);
      if(typeof data.phase!=='string'||!data.phase||data.phase.length>64||typeof data.detail!=='string'||data.detail.length>200)return json(res,400,{error:'心跳格式无效'});
      await appendFile(path.join(root,'logs','task-phases.jsonl'),JSON.stringify({t:new Date().toISOString(),phase:data.phase,detail:data.detail})+'\n');
      return json(res,200,{ok:true});}
    if(req.method==='GET'){
      const reportMatch=/^\/reports\/(consistency-\d+-[a-z0-9]{6})\.(html|json)$/.exec(url.pathname);
      if(reportMatch){const content=await readFile(path.join(root,'artifacts','consistency-reports',reportMatch[1]+'.'+reportMatch[2]));res.writeHead(200,{'Content-Type':reportMatch[2]==='html'?'text/html; charset=utf-8':'application/json; charset=utf-8'});return res.end(content);}
      const name=url.pathname==='/'?'index.html':url.pathname.slice(1);
      if(!allowed.has(name))return json(res,404,{error:'不存在'});
      let content=await readFile(path.join(addin,name));
      if(name==='panel.html')content=Buffer.from(content.toString().replace('__SESSION_TOKEN__',token).replace('__SERVER_INSTANCE__',instance));
      // The transform sandbox may evaluate the model's function but can load or reach nothing.
      if(name==='engine/transform-worker.js')res.setHeader('Content-Security-Policy',"default-src 'none'; script-src 'unsafe-eval'");
      res.writeHead(200,{'Content-Type':types[path.extname(name)]||'text/plain'});return res.end(content);
    }
    if(req.method!=='POST'||req.headers.origin!==origin||req.headers['x-session-token']!==token)return json(res,403,{error:'请求来源校验失败'});
    const data=await body(req);
    if(url.pathname==='/api/chat-history'){
      if(data.action==='list')return json(res,200,await chatHistory.list());
      if(data.action==='get')return json(res,200,await chatHistory.get(data.id));
      if(data.action==='put')return json(res,200,await chatHistory.put(data.conversation));
      throw Error('未知历史会话操作');
    }
    if(url.pathname==='/api/technical-help'){
      const controller=new AbortController();res.on('close',()=>controller.abort());
      if(data.action==='search')return json(res,200,await searchTechnical({primitive_id:data.primitive_id,topic:data.topic},{signal:controller.signal,...await searchCredentials(modelSettings)}));
      if(data.action==='read')return json(res,200,await readTechnical({reference_id:data.reference_id},{signal:controller.signal}));
      throw Error('未知技术资料操作');
    }
    if(url.pathname==='/api/web-search'){
      const controller=new AbortController();res.on('close',()=>controller.abort());
      const options={signal:controller.signal,...await searchCredentials(modelSettings)};
      if(data.action==='search')return json(res,200,await searchWeb({keywords:data.keywords,kind:data.kind},options));
      if(data.action==='read')return json(res,200,await readWeb({reference_id:data.reference_id},options));
      throw Error('未知网页资料操作');
    }
    if(url.pathname==='/api/procurement-search'){
      const controller=new AbortController();res.on('close',()=>controller.abort());
      if(data.action==='search')return json(res,200,await searchProcurement({kind:data.kind,keywords:data.keywords,notice_type:data.notice_type},{signal:controller.signal}));
      if(data.action==='read')return json(res,200,await readProcurement({reference_id:data.reference_id},{signal:controller.signal}));
      throw Error('未知采购资料操作');
    }
    if(url.pathname==='/api/recovery-memory')return json(res,200,await solutionMemory(data.action,{primitive_id:data.primitive_id,technique:data.technique}));
    if(url.pathname==='/api/consistency-report'){
      if(!/^consistency-\d+-[a-z0-9]{6}$/.test(data.id)||!Array.isArray(data.findings)||!Array.isArray(data.calls)||!['complete','partial','cancelled'].includes(data.status))throw Error('审核报告格式无效');
      const folder=path.join(root,'artifacts','consistency-reports');await mkdir(folder,{recursive:true});
      await writeFile(path.join(folder,data.id+'.json'),JSON.stringify(data,null,2),'utf8');await writeFile(path.join(folder,data.id+'.html'),reportHtml(data),'utf8');
      return json(res,200,{htmlUrl:'/reports/'+data.id+'.html',jsonUrl:'/reports/'+data.id+'.json',path:path.join(folder,data.id+'.html')});
    }
    if(url.pathname==='/api/prompt-preferences'){
      try{return json(res,200,JSON.parse((await readFile(path.join(root,'.local','prompt-import.json'),'utf8')).replace(/^\uFEFF/,'')));}catch(e){if(e.code!=='ENOENT')throw e;return json(res,200,{});}
    }
    if(url.pathname==='/api/manual-preferences'){
      try{return json(res,200,JSON.parse((await readFile(path.join(root,'.local','manual-import.json'),'utf8')).replace(/^\uFEFF/,'')));}catch(e){if(e.code!=='ENOENT')throw e;return json(res,200,{});}
    }
    if(url.pathname==='/api/local-model'){
      const controller=new AbortController();res.on('close',()=>controller.abort());
      const out=await relayLocalModel(data,{ownPort:port,signal:controller.signal});
      if(!res.destroyed){res.writeHead(out.status,{'Content-Type':'application/json; charset=utf-8'});res.end(out.body);}return;
    }
    if(url.pathname==='/api/model-settings'){
      if(data.action==='get')return json(res,200,{state:await modelSettings.read()});
      if(data.action==='set'){await modelSettings.write(data.state);return json(res,200,{ok:true});}
      throw Error('未知模型设置操作');
    }
    if(url.pathname==='/api/personal-rules'){
      if(data.action==='get')return json(res,200,{state:await personalRules.read()});
      if(data.action==='set')return json(res,200,{ok:true,state:await personalRules.write(data.state)});
      throw Error('未知个人规则操作');
    }
    if(url.pathname==='/api/agent-lessons'){
      if(data.action==='get')return json(res,200,{lessons:await agentLessons.read()});
      if(data.action==='record')return json(res,200,await agentLessons.record(data.ids));
      if(data.action==='remove')return json(res,200,{lessons:await agentLessons.remove(String(data.id||''))});
      if(data.action==='clear')return json(res,200,{lessons:await agentLessons.clear()});
      throw Error('未知执行经验操作');
    }
    if(url.pathname==='/api/event'){
      // Only development status/receipts; do not persist document text or keys.
      await appendFile(path.join(root,'logs','events.jsonl'),JSON.stringify({time:new Date().toISOString(),event:String(data.event||'').slice(0,80),detail:String(data.detail||'').slice(0,500)})+'\n');
      return json(res,200,{ok:true});
    }
    return json(res,404,{error:'不存在'});
  }catch(e){if(!res.destroyed)json(res,500,{error:e.name==='AbortError'?'请求已取消或超时':e.message});}
});
server.listen(port,'127.0.0.1',()=>console.log(`WPSCopilot ${origin}`));
server.on('error',e=>{console.error(e.code==='EADDRINUSE'?'端口已占用，请检查是否已启动。':'服务启动失败');process.exitCode=1;});
