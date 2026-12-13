import test from 'node:test'
import assert from 'node:assert/strict'
import {projectExcerpts,performance} from '../dist-main/learning.js'
import {initialState} from '../dist-main/domain.js'

test('project retrieval excludes expired or foreign records and preserves citation identity',()=>{
 const state=initialState()
 const project=state.projects[0]
 const createdAt='2026-01-01T00:00:00Z'
 const memory={createdAt,text:'地形导出参数',id:'valid'}
 project.memory=[memory,{...memory,id:'old',expiresAt:'2026-01-02T00:00:00Z'}]
 state.projects.push({...project,id:'other',memory:[{...memory,id:'foreign'}]})
 state.decisions.push({status:'approved',text:'地形导出参数',projectId:'other',id:'decision',createdAt})
 assert.deepEqual(projectExcerpts(state,project.id,'地形导出',Date.parse('2026-01-02T00:00:00Z')).map(x=>x.sourceId),['valid'])
 assert.deepEqual(projectExcerpts(state,'unknown','地形导出'),[])
})

test('metrics exclude mock and foreign replies and count only actual checks',()=>{
 const state=initialState()
 const project=state.projects[0]
 const projectId=project.id
 state.runs.push({id:'r',projectId,status:'completed',acceptance:{results:[{ok:false}]}})
 const message={projectId,runId:'r',agentId:state.agents[0].id,status:'complete'}
 state.messages.push(message,{...message,mock:true},{...message,projectId:'other'},{...message,status:'failed',errorKind:'timeout'})
 const metrics=performance(state,project)
 assert.equal(metrics.agents[0].total,2)
 assert.equal(metrics.agents[0].timeouts,1)
 assert.equal(metrics.checked,1)
 assert.equal(metrics.passed,0)
 assert.match(metrics.suggestion,/验收/)
})
