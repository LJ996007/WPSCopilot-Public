// Display only. The Agent's tool messages and read receipts remain complete and unchanged.
export function traceLine(line){
 const text=String(line),prefix=/^(\[(?:Agent|对话)\] )/.exec(text)?.[0]||'',body=text.slice(prefix.length);
 if(body.startsWith('{'))try{const r=JSON.parse(body);
  if(r.ok===false)return prefix+JSON.stringify({ok:false,errorCode:r.errorCode,error:r.error,warnings:r.warnings}).slice(0,2000);
  if(r.table_index!==undefined&&r.rows!==undefined)return prefix+`表 ${r.table_index} · ${r.rows} 行 × ${r.columns} 列 · 已读取${r.cells?.length??0}个单元格`;
  if(typeof r.text==='string')return prefix+`已读取 ${r.text.length} 字符`+(r.nextOffset!==undefined&&r.nextOffset!==null?` · 下一位置 ${r.nextOffset}`:'');
 }catch{}
 return text.length>2000?text.slice(0,2000)+'…':text;
}
export function appendTrace(node,line){
 const text=traceLine(line)+'\n';node.appendChild(node.ownerDocument.createTextNode(text));
 // Count the small text nodes, not an ever-growing textContent copy on every tool result.
 let size=0;for(let child=node.lastChild;child;child=child.previousSibling){size+=child.textContent.length;if(size>40000){while(node.firstChild&&node.firstChild!==child)node.removeChild(node.firstChild);node.removeChild(child);break;}}
}
