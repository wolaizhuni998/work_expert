import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import type {AcceptanceCheck,AcceptanceResult} from './domain.js';
import { lstatSync, readFileSync, realpathSync, writeFileSync, renameSync, unlinkSync, readdirSync } from 'node:fs';
import { randomUUID } from 'node:crypto';
import { join, relative, isAbsolute } from 'node:path';

const pathSchema = { type: 'string', minLength: 1, maxLength: 500 };
const projectScripts = ['build','test','package'] as const;

export const workspaceTools = [
 {
  alias:'workspace_run_script',serverId:'local-workspace',policy:'ask' as const,
  tool:{name:'run_script',description:'在绑定的 Windows 项目目录中通过 CMD 执行 package.json 已定义的 npm build、test 或 package 脚本。每次需用户批准，返回实际退出结果及输出。',inputSchema:{
   type:'object',properties:{script:{type:'string',enum:[...projectScripts]}},required:['script'],additionalProperties:false,
  }},
 },
 {
  alias: 'workspace_read_text', serverId: 'local-workspace', policy: 'ask' as const,
  tool: { name: 'read_text', description: '读取用户选定项目目录中的相对路径文本文件。', inputSchema: { type: 'object', properties: { path: pathSchema }, required: ['path'], additionalProperties: false } },
 },
 {
  alias: 'workspace_write_text', serverId: 'local-workspace', policy: 'ask' as const,
  tool: { name: 'write_text', description: '经用户批准后，以完整内容创建或更新项目中的文本文件。父目录必须已存在。', inputSchema: { type: 'object', properties: { path: pathSchema, content: { type: 'string', maxLength: 64000 } }, required: ['path','content'], additionalProperties: false } },
 },
];

function workspacePath(directory: string, path: string) {
 const parts = path.split(/[\\/]/);
 if(parts.some(part=>!part||part==='.'||part==='..'||/[<>:"|?*\x00-\x1f]/.test(part)||/[. ]$/.test(part)||/^(con|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³])(?:\.|$)/i.test(part)||part.toLowerCase()==='.git')){
  throw new Error('请输入项目目录内的有效相对路径');
 }
 const root=realpathSync(directory);
 const parent=realpathSync(join(root,...parts.slice(0,-1)));
 const offset=relative(root,parent);
 if(offset==='..'||offset.startsWith('../')||offset.startsWith('..\\')||isAbsolute(offset))throw new Error('路径超出项目目录');
 const file=join(parent,parts.at(-1)!);
 return file;
}

export function workspaceContents(directory: string, path: string): string|null {
 const file=workspacePath(directory,path);
 const stat=lstatSync(file,{throwIfNoEntry:false});
 if(!stat)return null;
 if(!stat.isFile()||stat.isSymbolicLink()||stat.nlink!==1)throw new Error('仅支持普通文件，不支持链接');
 if(stat.size>256000)throw new Error('文件超过大小上限');
 const bytes=readFileSync(file);
 if(bytes.includes(0))throw new Error('仅支持文本文件');
 return new TextDecoder('utf-8',{fatal:true,ignoreBOM:true}).decode(bytes);
}

export function changeWorkspaceFile(directory:string,path:string,expected:string|null,next:string|null){
 const file=workspacePath(directory,path);
 if(workspaceContents(directory,path)!==expected)throw new Error('文件已更改，请重新读取后再提交');
 if(next===null){
  unlinkSync(file);
 }else if(expected===null){
  writeFileSync(file,next,{encoding:'utf8',flag:'wx'});
 }else{
  const temp=file+'.'+randomUUID()+'.tmp';
  writeFileSync(temp,next,{encoding:'utf8',flag:'wx',mode:lstatSync(file).mode});
  try{renameSync(temp,file);}finally{if(lstatSync(temp,{throwIfNoEntry:false}))unlinkSync(temp);}
 }
}

export function listWorkspace(directory:string){
 const root=realpathSync(directory);
 const entries:string[]=[];
 const pending=[{path:'',depth:0}];
 const ignored=new Set(['.git','node_modules','.venv']);
 let visited=0;
 while(pending.length&&entries.length<1500&&visited++<250){
  const current=pending.shift()!;
  const items=readdirSync(join(root,current.path),{withFileTypes:true});
  for(const entry of items){
   if(entries.length>=1500)break;
   if(entry.isSymbolicLink()||ignored.has(entry.name.toLowerCase()))continue;
   const path=current.path?current.path+'/'+entry.name:entry.name;
   if(entry.isDirectory()){
    if(realpathSync(join(root,path))!==join(root,path))continue;
    entries.push(path+'/');
    if(current.depth<5&&pending.length<250)pending.push({path,depth:current.depth+1});
   }else if(entry.isFile())entries.push(path);
  }
 }
 return entries.sort((a,b)=>a.localeCompare(b));
}

export function runWorkspaceTool(directory:string,name:string,args:Record<string,unknown>){
 const path=String(args.path);
 const previous=workspaceContents(directory,path);
 if(name==='read_text'){
  if(previous===null)throw new Error('文件不存在');
  return previous.slice(0,15000);
 }
 if(name!=='write_text')throw new Error('未知文件工具');
 changeWorkspaceFile(directory,path,previous,String(args.content));
 return '已写入 '+path;
}

export function checkWorkspace(directory:string,checks:AcceptanceCheck[]):AcceptanceResult[]{
 return checks.map(check=>{
  try{
   const text=workspaceContents(directory,check.path);
   if(text===null)throw new Error('文件不存在');
   if(check.kind==='json'){
    try{JSON.parse(text);}catch{throw new Error('JSON 语法无效');}
   }
   if(check.kind==='contains'&&!text.includes(check.expected!))throw new Error('未找到验收文本');
   return {check,ok:true,detail:check.kind==='json'?'JSON 语法通过':check.kind==='contains'?'已找到验收文本':'文件存在且可读取'};
  }catch(error){
   return {check,ok:false,detail:error instanceof Error?error.message:'检查失败'};
  }
 });
}


export async function runProjectScript(directory:string,script:unknown,signal:AbortSignal){
 const selected=projectScripts.find(name=>name===script);
 if(!selected)throw new Error('不支持该项目脚本');
 const root=realpathSync(directory);
 const manifest=JSON.parse(readFileSync(workspacePath(root,'package.json'),'utf8'));
 if(typeof manifest.scripts?.[selected]!=='string')throw new Error('项目未定义 npm '+selected+' 脚本');
 signal.throwIfAborted();
 try {
  const {stdout,stderr}=await promisify(execFile)('cmd.exe',['/d','/c','npm','run',selected],{
   cwd:root,signal,timeout:300_000,maxBuffer:2_000_000,windowsHide:true,
  });
  return ('退出码 0：npm run '+selected+'\n'+stdout+'\n'+stderr).slice(-12000);
 } catch(error){
  signal.throwIfAborted();
  const failure=error as {code?:number|string;stdout?:string;stderr?:string};
  throw new Error('脚本未完成，退出状态 '+(failure.code??'超时或中断')+'\n'+
   ((failure.stdout??'')+'\n'+(failure.stderr??'')).slice(-10000));
 }
}
