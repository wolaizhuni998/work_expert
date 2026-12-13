import type {Agent,State} from './domain.js'

export function assignments(text:string,team:Agent[]){
 const result:Record<string,string>={}
 for(const line of text.split('\n')){
  const match=/^\s*@([^：:]{1,80})[：:]\s*(.{1,1200})$/u.exec(line)
  if(!match)continue
  const members=team.filter(agent=>agent.name===match[1].trim())
  if(members.length!==1)continue
  const id=members[0].id
  result[id]=[result[id],match[2]].filter(Boolean).join('\n').slice(0,1800)
 }
 return result
}

export function wouldCycle(graph:Map<string,{targets:Set<string>}>,sender:string,target:string){
 const visited=new Set<string>()
 function reachesSender(id:string):boolean{
  if(id===sender)return true
  if(visited.has(id))return false
  visited.add(id)
  return Array.from(graph.get(id)?.targets??[]).some(reachesSender)
 }
 return reachesSender(target)
}

export function meetingEvidence(state:State,ids:Set<string>){
 const passed:string[]=[],failed:string[]=[],pending:string[]=[]
 for(const run of state.runs){
  if(!ids.has(run.id))continue
  if(run.status!=='completed')failed.push(run.error??run.phase)
  for(const check of run.acceptance?.results??[]){
   ;(check.ok?passed:failed).push(check.check.path+' · '+check.detail)
  }
 }
 for(const message of state.messages){
  if(message.runId&&ids.has(message.runId)&&['failed','partial'].includes(message.status)){
   failed.push(message.name+' · '+(message.error??'未完成回复'))
  }
 }
 for(const action of state.toolActivities){
  if(!ids.has(action.runId))continue
  const label=action.toolName+' '+(action.change?.path??'')
  if(action.change?.undone)pending.push(label+' 已撤销')
  else if(action.change?.verification?.ok===false)failed.push(label+' 验证失败')
  else if(action.status==='completed')passed.push(label+(action.change?.verification?.ok?' 已验证':' 执行成功'))
  else if(['pending','running'].includes(action.status))pending.push(label)
  else failed.push(label+' · '+action.status)
 }
 for(const decision of state.decisions){
  if(ids.has(decision.runId)&&decision.status==='pending')pending.push('待确认决策 '+decision.text.slice(0,90))
 }
 const summary=(items:string[])=>items.length+' 项 '+items.slice(-8).join('、').slice(-550)
 return ['执行成功或通过检查 '+summary(passed),'失败或中断 '+summary(failed),'待确认 '+summary(pending)].join('\n')
}
