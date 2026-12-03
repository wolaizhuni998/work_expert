import {readFile,realpath,stat} from 'node:fs/promises';
import {dirname,resolve,relative,isAbsolute,basename} from 'node:path';
import {createHash} from 'node:crypto';
import {parse} from 'yaml';
import {id,now,str,endpoint} from './domain.js';
import type {Skill,Plugin,McpConfig} from './capability-types.js';
export async function boundedRead(path:string,root?:string){const actual=await realpath(path);if(root){const rel=relative(await realpath(root),actual);if(rel==='..'||rel.startsWith('..\\')||rel.startsWith('../')||isAbsolute(rel))throw new Error('包资源超出了所选目录');}if((await stat(actual)).size>128000)throw new Error('导入文件不能超过 128 KB');return {actual,text:await readFile(actual,'utf8')};}
export async function importSkill(path:string,root?:string):Promise<Skill>{const {text,actual}=await boundedRead(path,root);const match=text.match(/^---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$)/);const metadata=match?parse(match[1],{maxAliasCount:0}):{};const content=(match?text.slice(match[0].length):text).trim();if(!content||content.length>24000)throw new Error('Skill 正文须为 1–24000 字符');return {id:id(),name:str(metadata?.name??basename(dirname(actual)),'Skill 名称',100),description:String(metadata?.description??'本地指令型 Skill').slice(0,500),content,hash:createHash('sha256').update(text).digest('hex'),source:actual,enabled:true};}
export function mcpConfig(raw:Record<string,any>,existing?:McpConfig):McpConfig{
 const transport=raw.transport;if(!['stdio','http'].includes(transport))throw new Error('请选择 stdio 或 Streamable HTTP');
 const args=raw.args??[];if(!Array.isArray(args)||args.length>50||args.some(a=>typeof a!=='string'||a.length>4000))throw new Error('参数必须是字符串数组，最多 50 项');
 const command=transport==='stdio'?str(raw.command,'可执行文件',1000):'';
 if(command&&/\.(cmd|bat|ps1)$/i.test(command))throw new Error('请直接指定可执行文件（例如 node.exe），当前不启动 shell 脚本');
 return {id:existing?.id??id(),name:str(raw.name,'服务名称',100),transport,command,args,cwd:typeof raw.cwd==='string'?raw.cwd.slice(0,2000):'',url:transport==='http'?endpoint(raw.url):'',hasSecret:existing?.hasSecret??false,enabled:existing?.enabled??false,status:'idle',tools:[],pluginId:existing?.pluginId};
}
export interface PluginPreview {plugin:Plugin;skills:Skill[];servers:McpConfig[]}
export async function previewPlugin(path:string):Promise<PluginPreview>{const {text,actual}=await boundedRead(path);const raw=JSON.parse(text);if(raw.formatVersion!==1)throw new Error('插件清单 formatVersion 必须为 1');const plugin:Plugin={id:id(),packageId:str(raw.id,'插件 ID',100),name:str(raw.name,'插件名称',100),version:str(raw.version,'版本',40),description:String(raw.description??'').slice(0,500),enabled:false,createdAt:now()};
 if(!Array.isArray(raw.skills??[])||!Array.isArray(raw.mcpServers??[])||(raw.skills?.length??0)>10||(raw.mcpServers?.length??0)>10)throw new Error('每包最多 10 个 Skill 和 10 个 MCP 服务');
 const skills:Skill[]=[];for(const entry of raw.skills??[]){const skill=await importSkill(resolve(dirname(actual),str(entry,'Skill 路径',1000)),dirname(actual));skills.push({...skill,pluginId:plugin.id});}
 const servers:McpConfig[]=(raw.mcpServers??[]).map((entry:any)=>{if(entry.env||entry.token||entry.headers)throw new Error('插件包不能包含密钥或环境变量，请安装后单独配置');const c=mcpConfig(entry);if(c.command.includes('${pluginDir}'))c.command=c.command.replaceAll('${pluginDir}',dirname(actual));c.args=c.args.map(a=>a.replaceAll('${pluginDir}',dirname(actual)));if(c.cwd)c.cwd=c.cwd.replaceAll('${pluginDir}',dirname(actual));return {...c,pluginId:plugin.id};});
 if(!skills.length&&!servers.length)throw new Error('插件包至少包含一项 Skill 或 MCP 服务');return {plugin,skills,servers};
}
