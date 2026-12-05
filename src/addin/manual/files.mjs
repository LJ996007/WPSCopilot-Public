import {unzipSync,zipSync,strFromU8,strToU8} from '../vendor/fflate.mjs';
import {fail,parseXml,digest,items} from '../engine/util.mjs';
export const toBytes=value=>Uint8Array.from(String(value),c=>c.charCodeAt(0)&255);
export function toBinary(bytes){let out='';for(let i=0;i<bytes.length;i+=32768)out+=String.fromCharCode(...bytes.subarray(i,i+32768));return out;}
export function absolutePath(path){const p=String(path||'').trim().replace(/\//g,'\\');if(!/^(?:[A-Za-z]:\\|\\\\[^\\]+\\[^\\]+\\)/.test(p)||p.split('\\').includes('..'))fail('请输入完整文件路径，不允许上级目录跳转');return p;}
export const joinPath=(dir,name)=>absolutePath(dir).replace(/\\+$/,'')+'\\'+String(name).replace(/[<>:"/\\|?*\x00-\x1f]/g,'_');
export function readBytes(app,path){const data=toBytes(app.FileSystem.readAsBinaryString(absolutePath(path)));if(data.length>60*1024*1024)fail('文件超过60MB，请分开处理');return data;}
export function archiveOf(bytes,{word=true}={}){let total=0;const out=unzipSync(bytes,{filter:e=>{total+=e.originalSize;if(total>160*1024*1024)fail('解压内容超过限制');return true;}});if(word&&(!out['[Content_Types].xml']||!out['word/document.xml']))fail('不是有效的.docx文档');return out;}
export function xmlText(bytes){return strFromU8(bytes).replace(/^\uFEFF/,'');}
export function xmlBytes(doc){return strToU8(new XMLSerializer().serializeToString(doc).replace(/\r/g,'&#13;'));}
export function readDocx(app,path){if(!/\.docx$/i.test(path))fail('此功能仅支持.docx，请先另存为.docx');return archiveOf(readBytes(app,path));}
export function equalBytes(a,b){return a.length===b.length&&a.every((v,i)=>v===b[i]);}
export function verifyArchive(before,after,changedParts){for(const key of Object.keys(before))if(!changedParts.includes(key)&&(!after[key]||!equalBytes(before[key],after[key])))fail('非目标部件发生变化：'+key,'acceptance_failed');for(const key of changedParts)if(after[key])parseXml(xmlText(after[key]));}
export function writeArchive(app,path,archive,{overwrite=false,backup=true}={}){
 path=absolutePath(path);const fs=app.FileSystem,exists=Boolean(fs.Exists(path));if(exists&&!overwrite)fail('输出文件已存在，请选择新文件名');const prior=exists?readBytes(app,path):null,bytes=zipSync(archive),temporary=path+'.wpscopilot-'+Date.now()+'.tmp',backupPath=exists&&backup?path+'.backup-'+Date.now()+'.docx':null;
 fs.writeAsBinaryString(temporary,toBinary(bytes));if(!equalBytes(readBytes(app,temporary),bytes))fail('临时文件回读失败，目标文件未覆盖');archiveOf(readBytes(app,temporary));
 if(backupPath){fs.copyFileSync(path,backupPath);if(!equalBytes(readBytes(app,backupPath),prior))fail('备份回读失败，目标文件未覆盖');}
 fs.copyFileSync(temporary,path);if(!equalBytes(readBytes(app,path),bytes))fail('目标文件回读失败，请保留备份：'+(backupPath||temporary),'uncertain_commit');
 try{fs.Remove(temporary);}catch{}return {path,backup:backupPath,verified:1,fileWrites:1,bytes:bytes.length};
}
export function picker(app,{kind='open',multiple=false,extension='docx',initial=''}={}){const dialog=app.FileDialog(kind==='folder'?4:kind==='save'?2:3);dialog.Title=kind==='folder'?'选择文件夹':kind==='save'?'选择输出文件':'选择文件';dialog.AllowMultiSelect=multiple;if(initial)dialog.InitialFileName=initial;if(kind!=='folder'){dialog.Filters.Clear();dialog.Filters.Add(extension+'文件','*.'+extension);}if(Number(dialog.Show())!==-1)return [];return items(dialog.SelectedItems).map(absolutePath);}
export function folderDocx(app,folder){folder=absolutePath(folder);const entries=app.FileSystem.readdirSync(folder);return Array.from(entries).map(e=>typeof e==='string'?e:e.name||e.Name||e.fileName||e.FileName).filter(n=>n&&/\.docx$/i.test(n)&&!n.startsWith('~$')).map(n=>joinPath(folder,n));}
export function openPaths(app){return items(app.Documents).filter(d=>String(d.Path||'')).map(d=>String(d.FullName).toLowerCase());}
export const archiveDigest=archive=>Object.fromEntries(Object.entries(archive).map(([key,value])=>[key,digest(toBinary(value))]));
