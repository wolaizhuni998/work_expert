import {test} from 'node:test'
import assert from 'node:assert/strict'
import {mkdtempSync} from 'node:fs'
import {join} from 'node:path'
import {tmpdir} from 'node:os'
import {Store} from '../dist-main/store.js'
import {Engine} from '../dist-main/engine.js'
import {Capabilities} from '../dist-main/mcp.js'
import {assignments,wouldCycle,meetingEvidence} from '../dist-main/scheduling.js'

test('role assignments and cyclic requests',()=>{
 const team=[{name:'甲',id:'a'},{name:'乙',id:'b'}]
 assert.deepEqual(assignments('@甲：做界面\n@乙: 写测试\n@未知：忽略',team),{a:'做界面',b:'写测试'})
 const graph=new Map([['a',{targets:new Set(['b'])}],['b',{targets:new Set(['c'])}]])
 assert.ok(wouldCycle(graph,'c','a'))
 assert.ok(!wouldCycle(graph,'d','a'))
})

test('a pending file write prevents a second approval and cancellation frees it',async()=>{
 const store=new Store(':memory:')
 const project=store.state.projects[0]
 project.workspace=mkdtempSync(join(tmpdir(),'office-owner-'))
 const [a,b]=store.state.agents
 const tools=new Capabilities(store,async()=>'',()=>store.save())
 const write=tools.exposed(a,project.id).find(t=>t.tool.name==='write_text')
 const controller=new AbortController()
 const submit=(agent,path)=>tools.execute('run',project.id,agent.id,write,{path,content:'ok'},controller.signal)
 const first=submit(a,'demo.txt')
 assert.match(await submit(b,'DEMO.txt'),/负责/)
 assert.equal(store.state.toolActivities.filter(a=>a.status==='pending').length,1)
 tools.resolve(store.state.toolActivities[0].id,false)
 await first
 const retry=submit(b,'demo.txt')
 tools.resolve(store.state.toolActivities.at(-1).id,true)
 await retry
 const evidence=meetingEvidence(store.state,new Set(['run']))
 assert.match(evidence,/执行成功或通过检查 1 项/)
 assert.match(evidence,/失败或中断 2 项/)
 store.close()
})

test('offline member is isolated while peers continue in parallel',async()=>{
 const store=new Store(':memory:')
 const engine=new Engine(store,async()=>'',()=>{})
 const [a,b,c]=store.state.agents
 const calls=[]
 let running=0,peak=0
 engine.invoke=async(run,agent)=>{
  calls.push(agent.id)
  run.calls++
  if(agent.id===a.id)throw Error('offline')
  peak=Math.max(peak,++running)
  await new Promise(resolve=>setTimeout(resolve,5))
  running--
  return {agentId:agent.id,name:agent.name,text:'补充',status:'complete'}
 }
 store.state.connections[0].kind='api'
 engine.start(store.state.projects[0].id,'分工','chat',undefined,6)
 await engine.active.promise
 assert.equal(peak,2)
 assert.equal(calls.filter(id=>id===a.id).length,1)
 for(const agent of [b,c])assert.equal(calls.filter(id=>id===agent.id).length,2)
 store.close()
})
