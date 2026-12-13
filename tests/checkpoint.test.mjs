import test from 'node:test'
import assert from 'node:assert/strict'
import {Engine} from '../dist-main/engine.js'
import {Store} from '../dist-main/store.js'
import {dependencies,requireReady} from '../dist-main/checkpoint.js'
import {mkdtempSync} from 'node:fs'
import {join} from 'node:path'
import {tmpdir} from 'node:os'

test('task dependencies reject cycles, missing prerequisites and cross-project links',()=>{
 const a={id:'a',projectId:'p',status:'todo',title:'设计'}
 const b={id:'b',projectId:'p',dependsOn:['a']}
 assert.throws(()=>dependencies([a,b],'p',['b'],'a'),/循环/)
 assert.throws(()=>dependencies([a,b],'other',['a']),/当前项目/)
 assert.throws(()=>requireReady([a,b],b),/设计/)
 a.status='done'
 requireReady([a,b],b)
})

for(const toolAttempted of [false,true]){
 test('restart resumes only unfinished participants, toolAttempted='+toolAttempted,async()=>{
  const path=join(mkdtempSync(join(tmpdir(),'office-resume-')),'test.sqlite')
  const first=new Store(path)
  const projectId=first.state.projects[0].id
  const [a,b]=first.state.members[projectId]
  first.state.runs.push({id:'old',timeline:[],toolAttempted,projectId,topic:'原始需求',status:'running',phase:'执行',mode:'chat',workMode:'work',maxCalls:4,calls:2,participants:[{agentId:a,status:'complete'},{agentId:b,status:'streaming'}]})
  first.state.messages.push({id:'m',runId:'old',projectId,name:'甲',agentId:a,text:'已完成的方案',status:'complete'})
  first.close()
  const store=new Store(path)
  const engine=new Engine(store,async()=>'',()=>{})
  assert.equal(store.state.runs[0].status,'interrupted')
  engine.resume(projectId,'old')
  const {run,promise}=engine.active
  assert.deepEqual(run.participants.map(p=>p.agentId),[b])
  assert.equal(run.workMode,toolAttempted?'text':'work')
  assert.match(run.topic,/已完成的方案/)
  await promise
  assert.throws(()=>engine.resume(projectId,'old'),/已从此处继续/)
  store.close()
 })
}
