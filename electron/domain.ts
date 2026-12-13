import type {KnowledgeDocument,MemoryItem} from './knowledge.js';
import type {Attachment} from './attachments.js';
export type ProjectPermission = 'full'|'most'|'partial';
export interface AcceptanceCheck {path:string;kind:'exists'|'json'|'contains';expected?:string}
export interface AcceptanceResult {check:AcceptanceCheck;ok:boolean;detail:string}
export interface Project {playbook?:import('./learning.js').Revision[];activeRevision?:string;id:string;name:string;goal:string;createdAt:string;kind?:'group'|'dm';workspace?:string;repositoryUrl?:string;permission?:ProjectPermission;reviewerId?:string;speakingOrder?:Record<string,number>;summary?:string;rebuildCompactContext?:boolean;compactContext?:{throughId:string;text:string;updatedAt:string};knowledge?:KnowledgeDocument[];memory?:MemoryItem[];harness?:{toolLimit:number};acceptanceChecks?:AcceptanceCheck[]}
export interface Connection {id:string;name:string;baseUrl:string;model:string;kind:'mock'|'api';hasKey:boolean}
export interface Agent {id:string;name:string;role:string;instructions:string;connectionId:string;color:string;skillIds?:string[];toolGrants?:import('./capability-types.js').ToolGrant[]}
export interface Message {sentAt?:string;reasoningSummary?:string;revisionUsed?:string;knowledgeExcerpts?:import('./knowledge.js').KnowledgeExcerpt[];id:string;projectId:string;runId?:string;agentId?:string;name:string;role:string;text:string;status:'complete'|'streaming'|'partial'|'failed';createdAt:string;mock?:boolean;attachments?:Attachment[];retryPrompt?:string;error?:string;errorKind?:'limit'|'timeout'|'connection'|'cancelled'|'other'}
export type WorkMode = 'auto'|'text'|'work';
export interface ProgressEvent {key:string;status:string;label:string;at:string;problem?:string}
export interface Run {revisionId?:string;assignments?:Record<string,string>;resumedFrom?:string;toolAttempted?:boolean;reviewOnly?:boolean;timeline?:ProgressEvent[];workMode?:WorkMode;id:string;projectId:string;topic:string;mode:'chat'|'direct'|'roundtable';workflowKey?:import('./workflows.js').WorkflowKey;status:'running'|'completed'|'cancelled'|'failed'|'interrupted';phase:string;calls:number;maxCalls:number;taskId?:string;attachments?:Attachment[];acceptance?:{checkedAt:string;results:AcceptanceResult[]};waitingForReplies?:string[];participants?:{agentId:string;group:number;status:'waiting'|'streaming'|'complete'|'skipped'|'failed'}[];createdAt:string;error?:string}
export interface Task {dependsOn?:string[];id:string;projectId:string;title:string;ownerId:string;status:'todo'|'doing'|'review'|'done';artifact:string;createdAt:string}
export interface Decision {id:string;projectId:string;runId:string;text:string;status:'pending'|'approved'|'rejected';createdAt:string}
export interface State extends ExtensionState {projects:Project[];connections:Connection[];agents:Agent[];members:Record<string,string[]>;messages:Message[];runs:Run[];tasks:Task[];decisions:Decision[];usage:{calls:number;inputTokens:number;outputTokens:number;unknown:number};revision:number}
import {emptyExtensions,type ExtensionState} from './capability-types.js';
export const id=()=>crypto.randomUUID();
export const now=()=>new Date().toISOString();
export function str(value:unknown,label:string,max=20000):string {if(typeof value!=='string'||!value.trim()||value.length>max)throw new Error(`${label}不能为空，且不能超过 ${max} 个字符`);return value.trim();}
export function endpoint(raw:unknown):string {const u=new URL(str(raw,'API 地址',2000));if(u.username||u.password||u.search||u.hash)throw new Error('API 地址不能包含凭据、查询参数或片段');if(u.protocol!=='https:'&&!(u.protocol==='http:'&&['localhost','127.0.0.1','[::1]'].includes(u.hostname)))throw new Error('远程 API 请使用 HTTPS；本地服务可以使用 HTTP');return u.toString().replace(/\/$/,'');}
export function initialState():State {
 const projectId=id(),connectionId=id();
 const agents:Agent[]=[{id:id(),name:'林舟',role:'项目经理',instructions:'明确目标、约束、优先级和行动项。总结时保留分歧，不夸大共识。',connectionId,color:'#7564d8'},{id:id(),name:'沈言',role:'产品策划',instructions:'从用户价值出发提出具体方案和可验证的假设。',connectionId,color:'#ce8c49'},{id:id(),name:'陈序',role:'技术审查',instructions:'检查可行性、成本、缺失依据和边界，提出可执行的验证方法。',connectionId,color:'#4e9b87'}];
 return {...emptyExtensions(),projects:[{id:projectId,name:'灵感茶水间',goal:'聊聊生活、分享灵感，也可以一起把想法做出来。',kind:'group',createdAt:now()}],connections:[{id:connectionId,name:'本地模拟 · 无需 API',kind:'mock',baseUrl:'',model:'demo',hasKey:false}],agents,members:{[projectId]:agents.map(a=>a.id)},messages:[],runs:[],tasks:[],decisions:[],usage:{calls:0,inputTokens:0,outputTokens:0,unknown:0},revision:0};
}
