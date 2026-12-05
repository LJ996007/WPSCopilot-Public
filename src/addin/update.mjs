// Hot update for the task pane. WPS keeps the pane page alive when the pane is closed and opened again, so
// after a service restart (new code, new session token) the page itself notices the new instance id and
// reloads: at once when nothing would be lost, otherwise when the pane is shown again while idle, or from the
// refresh button it offers. A running task is never interrupted.
export function watchServer({instance,fetchHealth,isIdle,isEmpty,reload,offer,doc=globalThis.document,every=5000,schedule=globalThis.setInterval}){
 if(!instance||instance.startsWith('__'))return null;
 let pending=false,offered=false,checking=false;
 const settle=shown=>{
  if(!pending||!isIdle())return;
  if(isEmpty()||shown){reload();return;}
  if(!offered){offered=true;offer();}
 };
 const check=async shown=>{
  if(checking)return;checking=true;
  try{const health=await fetchHealth();if(health?.app==='WPSCopilot'&&health.instance&&health.instance!==instance)pending=true;}catch{}
  finally{checking=false;}
  settle(shown);
 };
 doc?.addEventListener?.('visibilitychange',()=>{if(doc.visibilityState==='visible')check(true);});
 schedule(()=>check(false),every);
 return {check,get pending(){return pending;}};
}
