import {readFile, writeFile, access} from 'node:fs/promises';
import {execFileSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import path from 'node:path';

// Write MS-SHLLINK directly; no COM or Office automation is used.
// https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-shllink/747629b3-b5be-452a-8101-b9a2ec49978c
if(process.platform!=='win32')throw Error('Desktop installation requires Windows.');
const root=fileURLToPath(new URL('../',import.meta.url));
const target=path.join(process.env.SystemRoot||'C:\\Windows','System32','WindowsPowerShell','v1.0','powershell.exe');
const script=path.join(root,'start.ps1');
const icon=path.join(root,'assets','wpscopilot.ico');
for(const file of [target,script,icon])await access(file);
// Windows needs its native target identity to reliably open this link. ctypes
// calls the shell PIDL functions directly, without COM or compiled C# helpers.
// Python is needed only when installing the shortcut, never when launching it.
const targetId=execFileSync('python',['-c',`
import ctypes, sys
shell=ctypes.WinDLL('shell32')
shell.ILCreateFromPathW.argtypes=[ctypes.c_wchar_p]
shell.ILCreateFromPathW.restype=ctypes.c_void_p
shell.ILGetSize.argtypes=[ctypes.c_void_p]
shell.ILGetSize.restype=ctypes.c_uint
shell.ILFree.argtypes=[ctypes.c_void_p]
pidl=shell.ILCreateFromPathW(sys.argv[1])
if not pidl: raise RuntimeError('Cannot resolve PowerShell target')
try: sys.stdout.buffer.write(ctypes.string_at(pidl,shell.ILGetSize(pidl)))
finally: shell.ILFree(pidl)
`,target],{windowsHide:true});
if(targetId.length<2||targetId.length>65535)throw Error('Invalid Windows target identity.');
const targetIdSize=Buffer.alloc(2);
targetIdSize.writeUInt16LE(targetId.length);
const desktop=execFileSync(target,['-NoProfile','-NonInteractive','-Command',
  '[Console]::OutputEncoding=[System.Text.UTF8Encoding]::new($false); [Environment]::GetFolderPath("Desktop")'],
  {encoding:'utf8',windowsHide:true}).trim();
if(!desktop)throw Error('Windows did not return a desktop folder.');
const shortcut=path.join(desktop,'WPSCopilot.lnk');
const args=`-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "${script}" -Install -Background`;

function uints(...values){
  const bytes=Buffer.alloc(values.length*4);
  values.forEach((value,i)=>bytes.writeUInt32LE(value,i*4));
  return bytes;
}
function stringData(value){
  const text=Buffer.from(value,'utf16le'),length=Buffer.alloc(2);
  if(text.length/2>65535)throw Error('Shortcut string is too long.');
  length.writeUInt16LE(text.length/2);
  return Buffer.concat([length,text]);
}
const header=Buffer.alloc(76);
header.writeUInt32LE(76);
Buffer.from('0114020000000000c000000000000046','hex').copy(header,4);
// Target ID, LinkInfo, name, relative target, working directory, arguments, icon, Unicode.
header.writeUInt32LE(0xff,20);
header.writeUInt32LE(0x20,24);
header.writeUInt32LE(7,60); // SW_SHOWMINNOACTIVE; PowerShell also requests Hidden.
const volume=Buffer.concat([uints(17,3,0,16),Buffer.alloc(1)]);
const ansiTarget=Buffer.from(target+'\0','ascii');
const unicodeTarget=Buffer.from(target+'\0','utf16le');
const localOffset=36+volume.length;
const suffixOffset=localOffset+ansiTarget.length;
const unicodeOffset=suffixOffset+1;
const unicodeSuffixOffset=unicodeOffset+unicodeTarget.length;
const linkInfo=Buffer.concat([
  uints(unicodeSuffixOffset+2,36,1,36,localOffset,0,suffixOffset,unicodeOffset,unicodeSuffixOffset),
  volume,ansiTarget,Buffer.alloc(1),unicodeTarget,Buffer.alloc(2)
]);
const content=Buffer.concat([header,targetIdSize,targetId,linkInfo,
  ...['WPSCopilot',path.relative(desktop,target),root,args,icon].map(stringData),Buffer.alloc(4)]);
try{
  await writeFile(shortcut,content,{flag:'wx'});
}catch(error){
  if(error.code!=='EEXIST')throw error;
  if(!(await readFile(shortcut)).equals(content))throw Error(`Desktop shortcut already exists with different settings: ${shortcut}`);
}
console.log(JSON.stringify({shortcut,target,args,workingDirectory:root,icon},null,2));
