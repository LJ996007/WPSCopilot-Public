// URL paths served from src/addin. Everything else, including .local, is 404.
export function servedFiles(){
 const allowed=new Set(['prompts/agent.mjs','prompts/personal.mjs','learning/process.mjs','learning/ui.mjs','model/settings.mjs','model/client.mjs','model/ui.mjs','index.html','manifest.xml','ribbon.xml','main.js','panel.html','panel.css','panel.mjs','agent.mjs','host.mjs','tools.mjs','vendor/fflate.mjs','markdown.mjs','jump.mjs','update.mjs','insert.mjs','queue.mjs','vendor/markdown-it.mjs',...['util','session','targets','text','format','format-read','tables','pages','revisions','comments','numbering','excel','blocks','manual','index','catalog','verification','grid','rich','table-structure','evidence','transform','chapters'].map(n=>'engine/'+n+'.mjs')]);
 // The transform sandbox worker is a classic script served with its own no-network policy (server.mjs).
 allowed.add('engine/transform-worker.js');allowed.add('engine/doc-search.mjs');
 allowed.add('trace.mjs');
 allowed.add('history.mjs');
 allowed.add('slash.mjs');
 allowed.add('recovery/web.mjs');
 allowed.add('recovery/read-progress.mjs');
 for(const name of ['agent','contracts','table-text','actions','author','catalog','data','files','store','tender','ui','verification'])allowed.add('manual/'+name+'.mjs');
 for(const name of ['data','store','execution','ui'])allowed.add('presets/'+name+'.mjs');
 for(const name of ['core','prompts','pipeline','workflow','report','ui'])allowed.add('consistency/'+name+'.mjs');
 for(const name of ['policy','controller','trial','review','understanding','timing','procurement'])allowed.add('recovery/'+name+'.mjs');
 return allowed;
}
