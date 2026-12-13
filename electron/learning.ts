import type {Project,State} from './domain.js'
import {retrieveExcerpts} from './knowledge.js'

export interface Revision {
 id:string
 text:string
 createdAt:string
 sourceRunId?:string
}

export function projectExcerpts(state:State,projectId:string,query:string,at=Date.now()){
 const project=state.projects.find(p=>p.id===projectId)
 if(!project)return []
 const sources=[
  ...state.decisions.filter(d=>d.projectId===projectId&&d.status==='approved').slice(-30).reverse()
   .map(d=>({label:'已批准决定',text:d.text,source:d})),
  ...(project.memory??[]).filter(m=>!m.expiresAt||Date.parse(m.expiresAt)>at).slice().reverse()
   .map(m=>({label:m.sourceRunId?'项目经验':'手工记忆',text:m.text,source:m})),
  ...(project.knowledge??[]).slice().reverse().map(d=>({label:d.name,text:d.text,source:d})),
  ...state.tasks.filter(t=>t.projectId===projectId&&t.status==='done').slice(-30).reverse()
   .map(t=>({label:'已完成任务：'+t.title,text:t.title+'\n'+t.artifact,source:t}))
 ]
 return retrieveExcerpts(query,sources)
}

export function performance(state:State,project:Project){
 const runs=state.runs.filter(r=>r.projectId===project.id&&r.status!=='running').slice(-50)
 const ids=new Set(runs.map(r=>r.id))
 const messages=state.messages.filter(m=>m.projectId===project.id&&m.runId&&ids.has(m.runId)&&m.agentId&&!m.mock)
 const tools=state.toolActivities.filter(a=>a.projectId===project.id&&ids.has(a.runId))
 const agents=state.agents.filter(agent=>state.members[project.id]?.includes(agent.id)).map(agent=>{
  const replies=messages.filter(m=>m.agentId===agent.id)
  const actions=tools.filter(a=>a.agentId===agent.id)
  return {name:agent.name,id:agent.id,total:replies.length,complete:replies.filter(m=>m.status==='complete').length,
   timeouts:replies.filter(m=>m.errorKind==='timeout').length,tools:actions.length,successful:actions.filter(a=>a.status==='completed').length}
 })
 const checked=runs.filter(r=>r.acceptance?.results.length)
 const passed=checked.filter(r=>r.acceptance!.results.every(result=>result.ok))
 const suggestion=checked.length>passed.length?'交付前逐项核对验收清单，列出失败文件和修复结果，未通过时保留待验收状态。':
  tools.some(t=>t.status==='failed')?'工具失败后先核对返回值、文件现状和权限。结果未知时先查证，避免重复写入。':
  agents.some(a=>a.timeouts)?'将长任务拆成独立步骤，先提交最小可用结果，每步记录剩余工作。':''
 return {agents,checked:checked.length,passed:passed.length,suggestion}
}
