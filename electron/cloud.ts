import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {join,relative,isAbsolute,resolve,delimiter} from 'node:path';
import {existsSync,lstatSync,readFileSync,readdirSync,realpathSync,mkdtempSync,mkdirSync,copyFileSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {dialog} from 'electron';

function cliEntry(){
 for(const root of (process.env.PATH??'').split(delimiter).filter(isAbsolute)){
  const folder=join(root,'node_modules','@cloudbase','cli');
  const manifest=join(folder,'package.json');
  if(!existsSync(manifest))continue;
  const bin=JSON.parse(readFileSync(manifest,'utf8')).bin;
  const entry=typeof bin==='string'?bin:bin.tcb;
  if(entry&&existsSync(join(folder,entry)))return join(folder,entry);
 }
 throw new Error('请安装 Node.js，执行 npm install -g @cloudbase/cli 和 tcb login，再重启应用');
}

let deploying=false;
export async function deployCloud(root:string,env:string,folder:string,name:string,kind:string){
 if(deploying)throw new Error('已有部署进行中');
 if(!/^[a-zA-Z0-9][a-zA-Z0-9-]{0,99}$/.test(env))throw new Error('请检查环境 ID');
 const web=kind==='web';
 if(!web&&(kind!=='function'||!/^[a-zA-Z][a-zA-Z0-9_-]{0,59}$/.test(name)))throw new Error('请检查函数名称');
 const base=realpathSync(root);
 const source=realpathSync(resolve(base,folder));
 const rel=relative(base,source);
 if(!rel||rel.startsWith('..')||isAbsolute(rel))throw new Error('请选择项目内独立的发布子目录');
 const cli=cliEntry();
 const temp=mkdtempSync(join(tmpdir(),'office-cloud-'));
 deploying=true;
 try{
  const output=join(temp,'payload');
  const files:string[]=[];
  let bytes=0;
  function stage(from:string,to:string){
   mkdirSync(to);
   for(const item of readdirSync(from)){
    if(item.startsWith('.')||/^(node_modules|cloudbaserc\.json)$/i.test(item))continue;
    const file=join(from,item);
    const stat=lstatSync(file);
    if(stat.isSymbolicLink())throw new Error('发布目录含链接，请移除后重试');
    if(stat.isDirectory()){stage(file,join(to,item));continue;}
    if(!stat.isFile()||/\.(pem|key|pfx|sqlite|db)$/i.test(item))throw new Error('请检查发布文件 '+item);
    bytes+=stat.size;
    if(bytes>200000000||files.length>=5000)throw new Error('单次部署限 200 MB 和 5000 个文件');
    copyFileSync(file,join(to,item));
    files.push(relative(source,file));
   }
  }
  stage(source,output);
  if(!files.length||web&&!files.includes('index.html'))throw new Error('请检查发布目录，网站需要 index.html');
  const target=web?'静态网站根目录':'云函数 '+name;
  const confirmation=await dialog.showMessageBox({
   type:'warning',title:'确认 CloudBase 部署',message:env+' · '+target,
   detail:source+'\n共 '+files.length+' 个文件。网站文件可能公开访问，同名内容可能被覆盖，云服务可能计费。\n'+files.slice(0,18).join('\n')+(files.length>18?'\n…':''),
   buttons:['取消','部署'],defaultId:0,cancelId:0
  });
  if(confirmation.response!==1)return '已取消';
  const args=web?['hosting','deploy',output,'-e',env]:['fn','deploy',name,'--dir',output,'-e',env,'--yes'];
  try{
   await promisify(execFile)('node',[cli,...args],{cwd:temp,windowsHide:true,timeout:300000,maxBuffer:4000000});
  }catch(error){
   const code=(error as NodeJS.ErrnoException).code;
   throw new Error('部署未确认完成（'+(code??'超时或中断')+'）。请检查 tcb login、环境权限及云端状态后再试');
  }
  return env+' · '+target+' · CLI 已完成上传，请在控制台验证访问和运行结果';
 }finally{
  deploying=false;
  rmSync(temp,{recursive:true,force:true,maxRetries:3});
 }
}
