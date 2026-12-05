export function slashQuery(value){const match=/^\/([^\r\n]*)$/.exec(value);return match?match[1].trim().toLocaleLowerCase():null;}
export function slashItems(groups,query){return groups.flatMap(group=>group.items.filter(item=>item.id).map(item=>({...item,group:group.label}))).filter(item=>!query||(item.name+' '+item.group+' '+item.id).toLocaleLowerCase().includes(query));}

export class SlashPresets {
 constructor(input,menu,{groups,choose,onStatus=()=>{},beforeOpen=()=>{}}){this.input=input;this.menu=menu;this.groups=groups;this.choose=choose;this.onStatus=onStatus;this.beforeOpen=beforeOpen;this.index=0;this.rows=[];this.composing=false;
  input.setAttribute('aria-controls',menu.id);input.setAttribute('aria-autocomplete','list');input.setAttribute('aria-haspopup','listbox');input.setAttribute('aria-expanded','false');
  input.addEventListener('input',()=>{if(!this.composing)this.update();});input.addEventListener('compositionstart',()=>{this.composing=true;this.close();});input.addEventListener('compositionend',()=>{this.composing=false;this.update();});
  input.addEventListener('click',()=>this.update());input.addEventListener('blur',()=>this.close());
  menu.addEventListener('mousedown',e=>e.preventDefault());
 }
 close(){this.menu.hidden=true;this.input.setAttribute('aria-expanded','false');this.input.removeAttribute('aria-activedescendant');}
 update(){const query=slashQuery(this.input.value);if(query===null||this.input.disabled){this.close();return;}this.beforeOpen();this.rows=slashItems(this.groups(),query);this.index=0;this.menu.replaceChildren();
  if(!this.rows.length){const p=document.createElement('p');p.className='slash-empty';p.textContent='没有匹配的预设';this.menu.append(p);}
  for(const [i,item]of this.rows.entries()){const row=document.createElement('button');row.type='button';row.id='slash-option-'+i;row.setAttribute('role','option');row.tabIndex=-1;const name=document.createElement('span');name.textContent=item.name;const group=document.createElement('small');group.textContent=item.group;row.append(name,group);row.onclick=()=>this.select(i);this.menu.append(row);}
  this.menu.hidden=false;this.input.setAttribute('aria-expanded','true');this.highlight();
 }
 highlight(){for(const [i,row]of Array.from(this.menu.querySelectorAll('[role=option]')).entries())row.setAttribute('aria-selected',String(i===this.index));const selected=this.menu.querySelector('[aria-selected=true]');if(selected){this.input.setAttribute('aria-activedescendant',selected.id);selected.scrollIntoView({block:'nearest'});}else this.input.removeAttribute('aria-activedescendant');}
 select(index){const item=this.rows[index];if(!item)return;this.close();try{this.choose(item.id);}catch(e){this.onStatus(e.message);}}
 keydown(e){if(e.isComposing||this.composing||e.keyCode===229)return false;if(this.menu.hidden)return false;
  if(e.key==='Escape'){e.preventDefault();this.close();return true;}
  if(['ArrowDown','ArrowUp'].includes(e.key)){e.preventDefault();if(this.rows.length){this.index=(this.index+(e.key==='ArrowDown'?1:-1)+this.rows.length)%this.rows.length;this.highlight();}return true;}
  if((e.key==='Enter'&&!e.shiftKey)||e.key==='Tab'){e.preventDefault();if(this.rows.length)this.select(this.index);else this.onStatus('没有匹配的预设，请修改 / 后的名称');return true;}return false;
 }
}
