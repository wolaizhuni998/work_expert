import test from 'node:test'
import assert from 'node:assert/strict'
import {mkdtempSync,writeFileSync} from 'node:fs'
import {tmpdir} from 'node:os'
import {join} from 'node:path'
import {Engine} from '../dist-main/engine.js'
import {Store} from '../dist-main/store.js'

test('work runs verify project checks and retain failure evidence',async()=>{
 const store=new Store(':memory:')
 const project=store.state.projects[0]
 project.workspace=mkdtempSync(join(tmpdir(),'verify-office-'))
 project.acceptanceChecks=[{path:'output.json',kind:'json'}]
 const engine=new Engine(store,async()=>'',()=>{})
 for(const valid of [false,true]){
  writeFileSync(join(project.workspace,'output.json'),valid?'{}':'{')
  engine.start(project.id,'测试','direct',store.state.members[project.id][0],4,undefined,undefined,undefined,undefined,[],undefined,'work')
  const {run,promise}=engine.active
  await promise
  assert.equal(run.acceptance.results[0].ok,valid)
  assert.equal(run.timeline.filter(e=>e.key==='acceptance').length,1)
  if(!valid)assert.match(run.phase,/未通过/)
 }
 store.close()
})
