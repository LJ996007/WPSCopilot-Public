// Task lanes for the panel. Agent tasks run one at a time in the order they were sent, so writes never overlap;
// each task was frozen (document, selection, instruction, options) when it was sent. Chat questions only read,
// so they have a lane of their own and run beside the Agent lane. Stop ends what runs and drops what waits.
export class TaskLanes{
 constructor({onChange=()=>{}}={}){this.onChange=onChange;this.sequence=0;this.lanes={agent:{queue:[],running:null},chat:{queue:[],running:null}};}
 // done resolves when the item has run, been cancelled or been stopped; data is the caller's own record.
 add(lane,{label='',run,cancelled=()=>{},data}){
  if(!this.lanes[lane])throw Error('未知任务队列：'+lane);
  const item={id:++this.sequence,lane,label,run,cancelled,data,state:'queued',controller:new AbortController()};item.done=new Promise(r=>item.settle=r);
  this.lanes[lane].queue.push(item);this.changed();this.pump(lane);return item;
 }
 // Tasks ahead of a waiting item in its lane, the running one included.
 ahead(item){const l=this.lanes[item.lane],at=l.queue.indexOf(item);return at<0?0:at+(l.running?1:0);}
 waiting(lane){return lane?[...this.lanes[lane].queue]:[...this.lanes.agent.queue,...this.lanes.chat.queue];}
 running(lane){return this.lanes[lane].running;}
 busy(lane){return lane?Boolean(this.lanes[lane].running||this.lanes[lane].queue.length):this.busy('agent')||this.busy('chat');}
 cancel(id){
  for(const l of Object.values(this.lanes)){const at=l.queue.findIndex(x=>x.id===id);if(at<0)continue;
   const [item]=l.queue.splice(at,1);item.state='cancelled';try{item.cancelled();}catch{}item.settle(item.state);this.changed();return true;}
  return false;
 }
 stop(){
  let dropped=0;for(const l of Object.values(this.lanes)){for(const item of l.queue.splice(0)){item.state='cancelled';dropped++;try{item.cancelled();}catch{}item.settle(item.state);}l.running?.controller.abort();}
  this.changed();return dropped;
 }
 async pump(lane){
  const l=this.lanes[lane];if(l.running)return;const item=l.queue.shift();if(!item)return;
  l.running=item;item.state='running';this.changed();
  try{await item.run(item.controller.signal);}catch{}
  finally{item.state=item.controller.signal.aborted?'stopped':'done';l.running=null;item.settle(item.state);this.changed();this.pump(lane);}
 }
 changed(){try{this.onChange();}catch{}}
}
