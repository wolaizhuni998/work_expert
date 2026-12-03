import test from 'node:test';
import assert from 'node:assert/strict';
import {Store} from '../dist-main/store.js';
import {Engine} from '../dist-main/engine.js';
import {endpoint} from '../dist-main/domain.js';
import {decodeSSE,generate} from '../dist-main/provider.js';
import {mkdtempSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
test('API addresses reject credentials and remote HTTP',()=>{assert.equal(endpoint('http://127.0.0.1:1234/v1/'),'http://127.0.0.1:1234/v1');assert.throws(()=>endpoint('http://example.com/v1'));assert.throws(()=>endpoint('https://key@example.com/v1'));assert.throws(()=>endpoint('https://example.com/v1?key=secret'));});
test('SSE decoding handles split UTF-8, CRLF and final unclosed event',async()=>{const bytes=new TextEncoder().encode('data: {"text":"你好"}\r\n\r\ndata: [DONE]');const stream=new ReadableStream({start(c){for(let i=0;i<bytes.length;i+=2)c.enqueue(bytes.slice(i,i+2));c.close();}});const result=[];for await(const data of decodeSSE(stream))result.push(data);assert.deepEqual(result,[{text:'你好'},{done:true}]);});
test('roundtable stops at hard call limit and saves pending decision',async()=>{const store=new Store(':memory:');const engine=new Engine(store,async()=>'',()=>{});const p=store.state.projects[0];engine.start(p.id,'第一版范围','roundtable',undefined,4);assert.throws(()=>engine.start(p.id,'重复','roundtable',undefined,4));await engine.active.promise;assert.equal(store.state.runs[0].calls,4);assert.equal(store.state.runs[0].status,'completed');assert.equal(store.state.decisions[0].status,'pending');assert.equal(store.state.messages.filter(m=>m.agentId).length,4);store.close();});
test('cancellation prevents summary and new invocations',async()=>{const store=new Store(':memory:');const engine=new Engine(store,async()=>'',()=>{});engine.start(store.state.projects[0].id,'取消测试','roundtable',undefined,10);await new Promise(r=>setTimeout(r,80));engine.cancel();await engine.active.promise;assert.equal(store.state.runs[0].status,'cancelled');assert.equal(store.state.runs[0].calls,3);assert.equal(store.state.decisions.length,0);assert.ok(store.state.messages.filter(m=>m.agentId).every(m=>m.status==='partial'));store.close();});
test('restart converts unfinished runs and messages to interrupted/partial',()=>{const dir=mkdtempSync(join(tmpdir(),'ai-office-'));try{let store=new Store(join(dir,'test.sqlite'));store.state.runs.push({id:'test',status:'running'});store.state.messages.push({id:'msg',status:'streaming',text:'保存内容'});store.save();store.close();store=new Store(join(dir,'test.sqlite'));assert.equal(store.state.runs[0].status,'interrupted');assert.equal(store.state.messages[0].status,'partial');assert.equal(store.state.messages[0].text,'保存内容');store.close();}finally{rmSync(dir,{recursive:true,force:true});}});
test('provider rejects truncated streams instead of completing them',async()=>{const original=global.fetch;global.fetch=async()=>new Response('data: {"choices":[{"delta":{"content":"partial"}}]}\n\n',{headers:{'content-type':'text/event-stream'}});try{let text='';await assert.rejects(generate({baseUrl:'https://example.com/v1',model:'test'},'',[{role:'user',content:'x'}],new AbortController().signal,t=>text+=t),/提前结束/);assert.equal(text,'partial');}finally{global.fetch=original;}});
test('parallel discussion isolates failure and requires unanimous review',async()=>{
 const store=new Store(':memory:');
 const engine=new Engine(store,async()=>'',()=>{});
 store.state.connections[0].kind='api';
 const started=[];
 const members=store.state.agents;
 engine.invoke=async(run,agent,connection,goal,history,prompt)=>{
  run.calls++;
  started.push(agent.id);
  await Promise.resolve();
  if(started.length===3&&agent.id===members[2].id)throw Error('fixture connection failure');
  if(prompt.includes('请审查同一份候选方案')){
   for(const peer of members.slice(0,2))assert.ok(prompt.includes(peer.name+' 的具体方案'));
  }
  const text=prompt.includes('请审查同一份候选方案')?'【同意】':agent.name+' 的具体方案';
  return {agentId:agent.id,name:agent.name,text};
 };
 engine.start(store.state.projects[0].id,'并行讨论','roundtable',undefined,12);
 assert.ok(engine.active);
 await engine.active.promise;
 assert.deepEqual(started.slice(0,3),members.map(a=>a.id));
 assert.match(store.state.runs[0].phase,/已达成一致/);
 assert.equal(store.state.decisions.length,1);
 store.close();
});
test('old version data retains names and history without requiring a conversation kind',()=>{const dir=mkdtempSync(join(tmpdir(),'office-legacy-'));try{let store=new Store(join(dir,'data.sqlite'));delete store.state.projects[0].kind;store.state.projects[0].name='原来的项目';store.close();store=new Store(join(dir,'data.sqlite'));assert.equal(store.state.projects[0].name,'原来的项目');assert.equal(store.state.projects[0].kind,undefined);store.close();}finally{rmSync(dir,{recursive:true,force:true});}});


test('member retry keeps previous results and targets only the failed member',async()=>{
 const store=new Store(':memory:');
 const engine=new Engine(store,async()=>'',()=>{});
 const project=store.state.projects[0];
 engine.start(project.id,'给编程闯关软件设计第一关','chat',undefined,8);
 await engine.active.promise;
 const original=store.state.messages.find(m=>m.agentId);
 original.status='failed';
 const prior=store.state.messages.length;
 assert.throws(()=>engine.retry(project.id,store.state.messages.find(m=>m.agentId&&m.status==='complete').id,8));
 engine.retry(project.id,original.id,8);
 await engine.active.promise;
 const added=store.state.messages.slice(prior);
 assert.deepEqual(added.filter(m=>m.agentId).map(m=>m.agentId),[original.agentId]);
 assert.equal(original.status,'failed');
 assert.equal(store.state.runs.at(-1).status,'completed');
 store.close();
});
