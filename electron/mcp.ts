import {workspaceTools, runProjectScript, runWorkspaceTool, workspaceContents, changeWorkspaceFile} from './workspace.js';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';
import {StreamableHTTPClientTransport} from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import {AjvJsonSchemaValidator} from '@modelcontextprotocol/sdk/validation/ajv';
import {createHash} from 'node:crypto';
import {Store} from './store.js';
import {id,now,type Agent} from './domain.js';
import {toolKey,type McpConfig,type McpTool,type ToolGrant,type ToolActivity} from './capability-types.js';
export interface ExposedTool {alias:string;serverId:string;tool:McpTool;policy:'ask'|'allow'}
export class Capabilities {
 private pending=new Map<string,(allow:boolean)=>void>();
 private sessions=new Set<Client>();
 constructor(public store:Store,private secret:(id:string)=>Promise<string>,private commit:()=>void,private review?:(request:{runId:string;reviewerId:string;author:string;path:string;before:string|null;after:string;reserve:number},signal:AbortSignal)=>Promise<boolean>){}
 pluginEnabled(pluginId?:string){return !pluginId||!!this.store.state.plugins.find(p=>p.id===pluginId)?.enabled;}
 getServer(serverId:string){const c=this.store.state.mcpServers.find(s=>s.id===serverId);if(!c||!c.enabled||!this.pluginEnabled(c.pluginId))throw new Error('MCP 服务或所属插件未启用');return c;}
 async withClient<T>(config:McpConfig,signal:AbortSignal,fn:(client:Client)=>Promise<T>):Promise<T>{
  signal.throwIfAborted();const client=new Client({name:'ai-office',version:'0.3.0'},{capabilities:{}});
  let secrets:{token?:string;env?:Record<string,string>}={};const encrypted=await this.secret(`mcp:${config.id}`);if(encrypted)secrets=JSON.parse(encrypted);
  const transport=config.transport==='stdio'?new StdioClientTransport({command:config.command,args:config.args,cwd:config.cwd||undefined,env:secrets.env,stderr:'ignore',maxBufferSize:1024*1024}):new StreamableHTTPClientTransport(new URL(config.url),{requestInit:{headers:secrets.token?{Authorization:`Bearer ${secrets.token}`}:{},redirect:'error'},reconnectionOptions:{maxRetries:0,initialReconnectionDelay:1000,maxReconnectionDelay:1000,reconnectionDelayGrowFactor:1}});
  this.sessions.add(client);const abort=()=>{void client.close().catch(()=>{});};signal.addEventListener('abort',abort,{once:true});
  try{await client.connect(transport,{signal,timeout:15000});signal.throwIfAborted();return await fn(client);}finally{signal.removeEventListener('abort',abort);await client.close().catch(()=>{});this.sessions.delete(client);}
 }
 async discover(serverId:string){const config=this.getServer(serverId);const fingerprint=JSON.stringify(config);try{const tools=await this.withClient(config,AbortSignal.timeout(20000),async client=>{const all:McpTool[]=[];let cursor:string|undefined;for(let i=0;i<5;i++){const result=await client.listTools(cursor?{cursor}:undefined,{timeout:10000});for(const t of result.tools){if(all.length>=64)throw new Error('工具数量超过当前支持的 64 项');if(JSON.stringify(t.inputSchema).length>20000)throw new Error('工具定义过大');all.push({name:t.name,description:(t.description??'').slice(0,2000),inputSchema:t.inputSchema});}cursor=result.nextCursor;if(!cursor)return all;}throw new Error('工具分页超过限制');});if(JSON.stringify(this.getServer(serverId))!==fingerprint)throw new Error('配置已改变，请重新连接');config.tools=tools;config.status='connected';delete config.error;this.commit();return tools.length;}catch{config.status='error';config.error='连接或发现工具失败，请检查可执行文件、参数、地址和认证配置';this.commit();throw new Error(config.error);}}
 skills(agent:Agent,projectId:string){const setting=this.store.state.memberSettings[projectId]?.[agent.id];const selected=this.store.state.skills.filter(s=>s.enabled&&this.pluginEnabled(s.pluginId)&&agent.skillIds?.includes(s.id)&&(!setting?.skillIds||setting.skillIds.includes(s.id)));const content=selected.map(s=>`【Skill: ${s.name} · ${s.hash.slice(0,8)}】\n${s.content}`).join('\n\n');if(content.length>30000)throw new Error('分配的 Skill 正文合计超过 30000 字符，请减少绑定');return content;}
 exposed(agent:Agent,projectId:string):ExposedTool[]{const setting=this.store.state.memberSettings[projectId]?.[agent.id];const result:ExposedTool[]=[];for(const grant of agent.toolGrants??[]){let c:McpConfig;try{c=this.getServer(grant.serverId);}catch{continue;}if(setting?.toolKeys&&!setting.toolKeys.includes(toolKey(c.id,grant.toolName)))continue;const tool=c.tools.find(t=>t.name===grant.toolName);if(tool)result.push({alias:`mcp_${createHash('sha256').update(toolKey(c.id,tool.name)).digest('hex').slice(0,24)}`,serverId:c.id,tool,policy:grant.policy});}const workspace=this.store.state.projects.find(p=>p.id===projectId)?.workspace;return [...(workspace?workspaceTools:[]),...result].slice(0,24);}
 authorize(agentId:string,projectId:string,serverId:string,name:string):ToolGrant{this.getServer(serverId);if(!this.store.state.members[projectId]?.includes(agentId))throw new Error('该伙伴不在当前群聊中');const agent=this.store.state.agents.find(a=>a.id===agentId);const grant=agent?.toolGrants?.find(g=>g.serverId===serverId&&g.toolName===name);if(!grant)throw new Error('该伙伴未获得工具授权');const setting=this.store.state.memberSettings[projectId]?.[agentId];if(setting?.toolKeys&&!setting.toolKeys.includes(toolKey(serverId,name)))throw new Error('当前群聊未授权此工具');return grant;}
 resolve(activityId:string,allow:boolean){const activity=this.store.state.toolActivities.find(a=>a.id===activityId);const resolve=this.pending.get(activityId);if(!activity||activity.status!=='pending'||!resolve)throw new Error('这次确认已失效或已处理');this.pending.delete(activityId);activity.status=allow?'running':'denied';this.commit();resolve(allow);}
 verifyWorkspace(projectId:string,runId:string){
  const root=this.store.state.projects.find(p=>p.id===projectId)?.workspace;
  if(!root)throw new Error('请先绑定项目目录');
  const latest=new Map<string,NonNullable<ToolActivity['change']>>();
  for(const activity of this.store.state.toolActivities){
   const change=activity.change;
   if(activity.projectId!==projectId||activity.runId!==runId||activity.status!=='completed'||!change||change.undone||change.directory!==root)continue;
   latest.set(change.path.replaceAll('\\','/').toLowerCase(),change);
  }
  if(!latest.size)throw new Error('本轮没有可验证的文件修改');
  for(const change of latest.values()){
   let detail='文件存在、可读取，内容与获批版本一致';
   let ok=true;
   try{
    const text=workspaceContents(root,change.path);
    if(text!==change.after)throw new Error('当前文件与获批版本不同');
    if(/\.json$/i.test(change.path)){
     try{JSON.parse(text);}catch{throw new Error('JSON 语法检查失败');}
     detail+='，JSON 语法通过';
    }
   }catch(error){
    ok=false;
    detail=error instanceof Error?error.message:'验证失败';
   }
   change.verification={ok,detail,checkedAt:now()};
  }
  this.commit();
 }
 undoWorkspace(projectId:string,id:string){
  const activity=this.store.state.toolActivities.find(a=>a.id===id&&a.projectId===projectId);
  const change=activity?.change;
  if(!change||activity.status!=='completed'||change.undone)throw new Error('该记录不可撤销');
  const root=this.store.state.projects.find(p=>p.id===projectId)?.workspace;
  if(root!==change.directory)throw new Error('项目目录已更换');
  changeWorkspaceFile(root,change.path,change.after,change.before);
  change.undone=true;
  this.commit();
 }
 async execute(runId:string,projectId:string,agentId:string,entry:ExposedTool,args:Record<string,unknown>,signal:AbortSignal,reserve=0,onWindowImage?:(url:string)=>void,messageId?:string){
  signal.throwIfAborted();
  const local=entry.serverId==='local-workspace';
  const scope=()=>{
   if(!local)return this.getServer(entry.serverId);
   const root=this.store.state.projects.find(p=>p.id===projectId)?.workspace;
   if(!root||!this.store.state.members[projectId]?.includes(agentId))throw new Error('当前会话未授权项目目录');
   return {name:'本地项目文件',root};
  };
  const desktop = entry.tool.name === 'desktop_window';
  const grantedPolicy=local?entry.policy:this.authorize(agentId,projectId,entry.serverId,entry.tool.name).policy;
  const policy=desktop?'ask':grantedPolicy;
  const fingerprint=JSON.stringify(scope());
  const validity=new AjvJsonSchemaValidator().getValidator(entry.tool.inputSchema)(args);if(!validity.valid)throw new Error('模型提供的工具参数不符合工具定义');
  const activity:ToolActivity={messageId,id:id(),runId,projectId,agentId,serverId:entry.serverId,serverName:scope().name,toolName:entry.tool.name,arguments:structuredClone(args),status:policy==='ask'?'pending':'running',createdAt:now()};this.store.state.toolActivities.push(activity);
  const directory=local?this.store.state.projects.find(p=>p.id===projectId)!.workspace!:undefined;
  try{
   if(directory&&entry.tool.name==='write_text'){
    const path=String(args.path);
    const normalized=path.replaceAll('\\','/').toLowerCase()
    const conflict=this.store.state.toolActivities.find(other=>
     other.runId===runId&&other.projectId===projectId&&other.agentId!==agentId&&
     ['pending','running','completed'].includes(other.status)&&other.change&&!other.change.undone&&
     other.change.path.replaceAll('\\','/').toLowerCase()===normalized)
    if(conflict){
     const owner=this.store.state.agents.find(agent=>agent.id===conflict.agentId)
     throw Error(path+' 已由 '+(owner?.name??'其他成员')+' 负责，请将修改建议发给负责人')
    }
    activity.change={directory,path,before:workspaceContents(directory,path),after:String(args.content)};
   }
   const project=this.store.state.projects.find(p=>p.id===projectId);
   const mode=project?.permission??'partial';
   const change=activity.change;
   const important=change&&(/(?:^|[\\/])(?:\.env[^\\/]*|[^\\/]*(?:secret|credential|lockfile|migration|auth)[^\\/]*|package(?:-lock)?\.json|Dockerfile|\.github|\.npmrc)(?:$|[\\/])/i.test(change.path)||Math.abs(change.after.length-(change.before?.length??0))>12000);
   const managed=entry.tool.name!=='run_script'&&!!directory&&mode!=='partial'&&(mode==='full'||!important);
   if(managed)activity.status='running';
   this.commit();
   if(managed&&change){
    const reviewerId=project?.reviewerId;
    const reviewer=this.store.state.agents.find(a=>a.id===reviewerId&&this.store.state.members[projectId]?.includes(a.id));
    if(!reviewer||!this.review)throw new Error('AI 审批负责人不可用');
    const allowed=await this.review({runId,reviewerId:reviewer.id,author:this.store.state.agents.find(a=>a.id===agentId)?.name??'AI',path:change.path,before:change.before,after:change.after,reserve},signal);
    activity.reviewedBy=reviewer.name;
    if(!allowed){activity.status='denied';activity.result='AI 负责人拒绝了本次写入';return activity.result;}
   }
   if(policy==='ask'&&!managed){const allowed=await new Promise<boolean>((resolve,reject)=>{const abort=()=>{this.pending.delete(activity.id);clearTimeout(timer);reject(new Error('已取消工具调用'));};const timer=setTimeout(()=>{signal.removeEventListener('abort',abort);this.pending.delete(activity.id);reject(new Error('工具确认超过 5 分钟，已取消'));},300000);this.pending.set(activity.id,value=>{clearTimeout(timer);signal.removeEventListener('abort',abort);resolve(value);});signal.addEventListener('abort',abort,{once:true});if(signal.aborted)abort();});if(!allowed){activity.status='denied';activity.result='用户拒绝了工具调用';return activity.result;}}
   signal.throwIfAborted();if(!local)this.authorize(agentId,projectId,entry.serverId,entry.tool.name);if(JSON.stringify(scope())!==fingerprint)throw new Error('工具配置已改变，请重新发起');
   activity.status='running';this.commit();const timed=AbortSignal.any([signal,AbortSignal.timeout(30000)]);
   if(local){
    const change=activity.change;
    if(change){
     const key=change.path.replaceAll('\\','/').toLowerCase();
     const owner=this.store.state.toolActivities.find(a=>a.runId===runId&&a.projectId===projectId&&a.status==='completed'&&a.change&&!a.change.undone&&a.change.path.replaceAll('\\','/').toLowerCase()===key);
     if(owner&&owner.agentId!==agentId)throw new Error('本轮已有其他成员负责此文件，请提交审查意见');
     changeWorkspaceFile(change.directory,change.path,change.before,change.after);
     activity.result='已写入 '+change.path;
    }else if(entry.tool.name==='run_script'){
     activity.result=await runProjectScript(directory!,args.script,signal);
    }else activity.result=runWorkspaceTool(directory!,entry.tool.name,args);
    activity.status='completed';
    return activity.result;
   }
   const result=await this.withClient(this.getServer(entry.serverId),timed,client=>client.callTool({name:entry.tool.name,arguments:structuredClone(args)},undefined,{signal:timed,timeout:30000}));
   signal.throwIfAborted();const content=Array.isArray(result.content)?result.content:[];if (desktop && !result.isError) {
    const image = content.find(item=>item.type==='image');
    if (!image || image.mimeType!=='image/jpeg' || typeof image.data!=='string' || image.data.length>2800000) {
     throw new Error('窗口截图无效');
    }
    onWindowImage?.('data:image/jpeg;base64,'+image.data);
   }
   const text=content.map(c=>desktop&&c.type==='image'?'窗口截图已加入本轮模型上下文':c.type==='text'&&typeof c.text==='string'?c.text:`[${c.type} 内容，当前只显示文本]`).join('\n').slice(0,16000);activity.status=result.isError?'failed':'completed';activity.result=text||'工具已完成，无文本结果';return `${result.isError?'工具返回错误：':''}${activity.result}`;
  }catch(error){activity.status=signal.aborted?'cancelled':'failed';activity.result=signal.aborted?'已请求取消，外部服务已产生的副作用可能无法撤回':local&&error instanceof Error?error.message:'工具执行失败或配置已改变，未自动重试';if(local&&!signal.aborted)return '文件操作失败：'+activity.result;throw new Error(activity.result);}finally{this.pending.delete(activity.id);this.commit();}
 }
 async close(){for(const [key,resolve] of this.pending){const a=this.store.state.toolActivities.find(a=>a.id===key);if(a)a.status='cancelled';resolve(false);}this.pending.clear();await Promise.allSettled([...this.sessions].map(s=>s.close()));}
}
