export interface ToolGrant {serverId:string;toolName:string;policy:'ask'|'allow'}
export interface McpTool {name:string;description:string;inputSchema:Record<string,unknown>}
export interface McpConfig {id:string;name:string;transport:'stdio'|'http';command:string;args:string[];cwd:string;url:string;hasSecret:boolean;enabled:boolean;status:'idle'|'connected'|'error';tools:McpTool[];error?:string;pluginId?:string}
export interface Skill {id:string;name:string;description:string;content:string;hash:string;source:string;enabled:boolean;pluginId?:string}
export interface Plugin {id:string;packageId:string;name:string;version:string;description:string;enabled:boolean;createdAt:string}
export interface ToolActivity {messageId?:string;id:string;runId:string;projectId:string;agentId:string;serverId:string;serverName:string;toolName:string;arguments:Record<string,unknown>;status:'pending'|'running'|'completed'|'denied'|'failed'|'cancelled';result?:string;createdAt:string;reviewedBy?:string;change?:{directory:string;path:string;before:string|null;after:string;undone?:boolean;verification?:{ok:boolean;detail:string;checkedAt:string}}}
export interface MemberSetting {instructions:string;skillIds?:string[];toolKeys?:string[]}
export interface ExtensionState {mcpServers:McpConfig[];skills:Skill[];plugins:Plugin[];toolActivities:ToolActivity[];memberSettings:Record<string,Record<string,MemberSetting>>}
export const emptyExtensions=():ExtensionState=>({mcpServers:[],skills:[],plugins:[],toolActivities:[],memberSettings:{}});
export const toolKey=(serverId:string,name:string)=>`${serverId}:${name}`;
