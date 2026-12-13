import type {Run,State,Task} from './domain.js'

export function dependencies(tasks:Task[],projectId:string,ids:unknown,taskId?:string){
 if(!Array.isArray(ids)||ids.some(id=>typeof id!=='string'))throw Error('前置任务格式错误')
 const project=new Map(tasks.filter(t=>t.projectId===projectId).map(t=>[t.id,t]))
 const visited=new Set<string>()
 function visit(id:string){
  if(id===taskId)throw Error('任务不能循环依赖')
  if(visited.has(id))return
  const task=project.get(id)
  if(!task)throw Error('前置任务必须属于当前项目')
  visited.add(id)
  task.dependsOn?.forEach(visit)
 }
 ids.forEach(visit)
 return [...new Set<string>(ids)]
}

export function requireReady(tasks:Task[],task:Task){
 const pending=(task.dependsOn??[]).map(id=>tasks.find(t=>t.id===id&&t.projectId===task.projectId))
  .filter(t=>t?.status!=='done')
 if(pending.length)throw Error('请先完成前置任务 · '+pending.map(t=>t?.title??'任务已移除').join('、'))
}

export function checkpoint(state:State,run:Run){
 const messages=state.messages.filter(m=>m.runId===run.id&&m.projectId===run.projectId&&m.agentId)
 const last=new Map(messages.map(m=>[m.agentId,m]))
 const pending=(run.participants??[]).filter(p=>{
  const reply=last.get(p.agentId)
  return reply?reply.status!=='complete':p.status!=='complete'&&p.status!=='skipped'
 }).map(p=>p.agentId)
 const operations=state.toolActivities.filter(a=>a.projectId===run.projectId&&a.runId===run.id)
 const review=!!run.toolAttempted||operations.length>0||!run.timeline||!!run.reviewOnly
 const evidence=operations.slice(-12).map(a=>[a.toolName,a.status,a.change?.path,a.change?.undone?'已撤销':''].join(' ')).join('\n')
 const replies=[...last.values()].map(m=>m.name+' ('+m.status+') '+m.text.slice(-450)).join('\n')
 return {pending,review,context:[replies,evidence].filter(Boolean).join('\n').slice(-3600)}
}
