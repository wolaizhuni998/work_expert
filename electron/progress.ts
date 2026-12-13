import type {Run,State} from './domain.js'

const toolStatus = {pending:'等待审批', running:'执行中', completed:'已完成', denied:'审批拒绝', failed:'失败', cancelled:'已取消'}
const messageStatus = {streaming:'开始回复', complete:'已回复', partial:'回复中断', failed:'回复失败'}

export function recordProgress(state:State,run:Run){
 const events=run.timeline
 if(!events)return
 const previous=new Map(events.map(event=>[event.key,event.status]))
 function record(key:string,status:string,label:string,problem?:string){
  if(previous.get(key)===status)return
  events!.push({key,status,label,at:new Date().toISOString(),...(problem?{problem:problem.slice(0,320)}:{})})
 }
 const belongs=(entry:{projectId:string;runId?:string})=>entry.projectId===run.projectId&&entry.runId===run.id
 if(run.status==='running')record('phase',run.phase,run.phase)
 for(const message of state.messages.filter(belongs)){
  if(!message.agentId)continue
  record(message.id,message.status,message.name+' · '+messageStatus[message.status],message.error||message.errorKind)
 }
 for(const activity of state.toolActivities.filter(belongs)){
  const owner=state.agents.find(agent=>agent.id===activity.agentId)?.name??'成员'
  const problem=['failed','denied','cancelled'].includes(activity.status)?activity.result:undefined
  record(activity.id,activity.status,[owner,activity.toolName,activity.change?.path,toolStatus[activity.status]].filter(Boolean).join(' · '),problem)
  const verification=activity.change?.verification
  if(verification)record('verify:'+activity.id,verification.checkedAt,'文件验证 · '+activity.change?.path,verification.ok?undefined:verification.detail)
  if(activity.change?.undone)record('undo:'+activity.id,'done','已撤销 · '+activity.change.path)
 }
 if(run.acceptance){
  const failed=run.acceptance.results.filter(r=>!r.ok)
  record('acceptance',run.acceptance.checkedAt,'项目验收 · '+(run.acceptance.results.length-failed.length)+'/'+run.acceptance.results.length+' 通过',failed.map(r=>r.check.path+' '+r.detail).join('、'))
 }
 if(run.status!=='running'){
  const end=events.find(event=>event.key==='end')
  if(end&&end.label!==run.phase){
   end.label=run.phase
   end.status=run.status
   if(run.error)end.problem=run.error.slice(0,320)
  }else if(!end)record('end',run.status,run.phase,run.error)
 }
}

