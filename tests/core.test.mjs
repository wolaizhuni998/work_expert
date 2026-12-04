import test from 'node:test';
import assert from 'node:assert/strict';
import {Store} from '../dist-main/store.js';
import {Engine} from '../dist-main/engine.js';
import {endpoint} from '../dist-main/domain.js';
import {decodeSSE,generate,toolTurn} from '../dist-main/provider.js';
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

test('model adapter accepts a base URL and a complete endpoint for chat and tools', async () => {
 const original = global.fetch;
 const requests = [];
 global.fetch = async (url, options) => {
  requests.push({url, body:JSON.parse(options.body)});
  return Response.json({choices:[{message:{content:'OK'},finish_reason:'stop'}]});
 };
 try {
  const signal = new AbortController().signal;
  const messages = [{role:'user',content:'test'}];
  for (const baseUrl of ['https://example.com/v1/', 'https://example.com/v1/chat/completions']) {
   const connection = {baseUrl,model:'test'};
   let text = '';
   await generate(connection,'',messages,signal,chunk => text += chunk);
   assert.equal(text,'OK');
   assert.equal((await toolTurn(connection,'',messages,[],signal)).text,'OK');
  }
  assert.equal(requests.length,4);
  assert.ok(requests.every(request => request.url === 'https://example.com/v1/chat/completions'));
  assert.deepEqual(requests.map(request => request.body.stream),[true,false,true,false]);
 } finally {
  global.fetch = original;
 }
});

test('model adapter reports HTTP errors and rejects a reasoning-only reply', async () => {
 const original = global.fetch;
 try {
  const connection = {baseUrl:'https://example.com/v1',model:'test'};
  const request = () => generate(connection,'',[],new AbortController().signal,() => {});
  for (const status of [401,403,404,429,500]) {
   global.fetch = async () => new Response('fixture-secret',{status});
   await assert.rejects(request(), error => error.message.includes(String(status)) && !error.message.includes('fixture-secret'));
  }
  global.fetch = async () => new Response(
   'data: {"choices":[{"delta":{"reasoning_content":"thinking"},"finish_reason":"stop"}]}\n\ndata: [DONE]\n\n',
   {headers:{'content-type':'text/event-stream'}},
  );
  await assert.rejects(request(), /未返回正文或附件/);
 } finally {
  global.fetch = original;
 }
});

test('a model timeout keeps the peer reply and retries only the timed-out member', async () => {
 const store = new Store(':memory:');
 const originalFetch = global.fetch;
 try {
  const [first, second] = store.state.agents;
  const project = store.state.projects[0];
  store.state.members[project.id] = [first.id,second.id];
  const template = store.state.connections[0];
  store.state.connections = [first,second].map((agent,index) => {
   agent.connectionId = 'fixture-' + index;
   return {...template,id:agent.connectionId,kind:'api',baseUrl:'https://fixture.example/v1',model:agent.connectionId};
  });
  const attempts = [];
  global.fetch = async (_url, options) => {
   const {model} = JSON.parse(options.body);
   const shouldTimeout = model === first.connectionId && !attempts.includes(model);
   attempts.push(model);
   if (shouldTimeout) {
    await new Promise(resolve => setTimeout(resolve,30));
    assert.ok(attempts.includes(second.connectionId));
    throw new DOMException('fixture timeout','TimeoutError');
   }
   return Response.json({choices:[{message:{content:'完成独立回复'},finish_reason:'stop'}]});
  };
  const engine = new Engine(store,async () => '',() => {});
  engine.start(project.id,'比较实现方案','chat',undefined,8);
  await engine.active.promise;
  const failed = store.state.messages.find(message => message.agentId === first.id);
  const completed = store.state.messages.find(message => message.agentId === second.id);
  assert.equal(failed.status,'failed');
  assert.equal(failed.errorKind,'timeout');
  assert.equal(completed.status,'complete');
  const priorAttempts = attempts.length;
  engine.retry(project.id,failed.id,8);
  await engine.active.promise;
  assert.deepEqual(attempts.slice(priorAttempts),[first.connectionId]);
  assert.equal(store.state.messages.find(message => message.id === completed.id).text,'完成独立回复');
  assert.equal(store.state.messages.at(-1).status,'complete');
 } finally {
  global.fetch = originalFetch;
  store.close();
 }
});

test('queued summary rebuild preserves the prior summary until success', async () => {
 const store = new Store(':memory:');
 const originalFetch = global.fetch;
 try {
  const project = store.state.projects[0];
  project.compactContext = {throughId:'2',text:'旧摘要',updatedAt:'2026-12-03'};
  project.rebuildCompactContext = true;
  const messages = Array.from({length:10},(_,index)=>({
   id:String(index),name:'用户',status:'complete',text:'原始消息 '+index,
  }));
  let fail = true;
  global.fetch = async (_url, options) => {
   const request = JSON.parse(options.body);
   const input = JSON.parse(request.messages[1].content);
   assert.equal(input.previous,'');
   assert.equal(input.messages.length,3);
   assert.ok(input.messages[0].text.includes('原始消息 0'));
   if (fail) return new Response('',{status:503});
   return Response.json({choices:[{message:{content:'重建摘要'},finish_reason:'stop'}]});
  };
  const engine = new Engine(store,async()=>'',()=>{});
  const connection = {baseUrl:'https://fixture.example/v1',model:'test'};
  const run = {calls:0,maxCalls:5};
  const signal = new AbortController().signal;
  assert.match(await engine.prepareHistory(project,messages,run,connection,1,signal),/旧摘要/);
  assert.equal(project.rebuildCompactContext,true);
  fail = false;
  const result = await engine.prepareHistory(project,messages,run,connection,1,signal);
  assert.match(result,/重建摘要/);
  assert.match(result,/原始消息 3/);
  assert.match(result,/原始消息 9/);
  assert.equal(project.compactContext.throughId,'2');
  assert.equal(project.rebuildCompactContext,undefined);
 } finally {
  global.fetch = originalFetch;
  store.close();
 }
});

test('model message records the same knowledge excerpts provided to the API', async () => {
 const store = new Store(':memory:');
 const originalFetch = global.fetch;
 try {
  const project = store.state.projects[0];
  const agent = store.state.agents[0];
  Object.assign(store.state.connections.find(item=>item.id===agent.connectionId), {
   kind:'api',baseUrl:'https://fixture.example/v1',model:'test',
  });
  project.knowledge = [
   {id:'relevant',name:'部署手册',text:'发布流程需要先验证安装包',createdAt:''},
   {id:'irrelevant',name:'财务',text:'预算统计',createdAt:''},
  ];
  let input;
  global.fetch = async (_url, options) => {
   input = JSON.parse(options.body).messages;
   return Response.json({choices:[{message:{content:'先验证安装包'},finish_reason:'stop'}]});
  };
  const engine = new Engine(store,async()=>'',()=>{});
  engine.start(project.id,'发布流程','direct',agent.id,3);
  await engine.active.promise;
  const message = store.state.messages.at(-1);
  assert.equal(message.status,'complete');
  assert.deepEqual(message.knowledgeExcerpts,[{label:'部署手册',chunk:'发布流程需要先验证安装包'}]);
  assert.ok(input.some(entry=>entry.content.includes('[部署手册]\n发布流程需要先验证安装包')));
 } finally {
  global.fetch=originalFetch;
  store.close();
 }
});

test('Anthropic Messages adapts streaming, image input and tool round trips', async () => {
 const original = global.fetch;
 const requests = [];
 global.fetch = async (url, options) => {
  assert.equal(url,'https://api.anthropic.com/v1/messages');
  assert.equal(options.headers['x-api-key'],'test-key');
  assert.equal(options.headers['anthropic-version'],'2023-06-01');
  const body = JSON.parse(options.body);
  requests.push(body);
  if (!body.stream) return Response.json({
   content:[{type:'tool_use',id:'fixture-call',name:'lookup',input:{query:'example'}}],
   stop_reason:'tool_use',usage:{input_tokens:12,output_tokens:5},
  });
  const events = [
   {type:'message_start',message:{usage:{input_tokens:12,output_tokens:0}}},
   {type:'content_block_delta',delta:{type:'text_delta',text:'Claude fixture'}},
   {type:'message_delta',delta:{stop_reason:'end_turn'},usage:{output_tokens:5}},
   {type:'message_stop'},
  ];
  return new Response(events.map(event=>'data: '+JSON.stringify(event)+'\n\n').join(''),{headers:{'content-type':'text/event-stream'}});
 };
 try {
  const connection = {baseUrl:'https://api.anthropic.com/v1',model:'fixture-claude'};
  const messages = [
   {role:'system',content:'Test instruction'},
   {role:'user',content:[{type:'text',text:'Look'},{type:'image_url',image_url:{url:'data:image/png;base64,AA=='}}]},
  ];
  const signal = new AbortController().signal;
  let text = '';
  assert.deepEqual(await generate(connection,'test-key',messages,signal,chunk=>text+=chunk),{input:12,output:5});
  assert.equal(text,'Claude fixture');
  assert.equal(requests[0].system,'Test instruction');
  assert.equal(requests[0].messages[0].content[1].source.media_type,'image/png');
  const tools = [{type:'function',function:{name:'lookup',description:'Read a fixture',parameters:{type:'object'}}}];
  const turn = await toolTurn(connection,'test-key',messages,tools,signal);
  assert.deepEqual(turn.calls,[{id:'fixture-call',type:'function',function:{name:'lookup',arguments:'{"query":"example"}'}}]);
  await toolTurn(connection,'test-key',[...messages,
   {role:'assistant',content:null,tool_calls:turn.calls},
   {role:'tool',content:'fixture result',tool_call_id:'fixture-call'},
  ],tools,signal);
  assert.deepEqual(requests[1].tools[0].input_schema,{type:'object'});
  assert.deepEqual(requests[2].messages.at(-1).content[0],{type:'tool_result',tool_use_id:'fixture-call',content:'fixture result'});
 } finally {
  global.fetch = original;
 }
});

test('directed reply resumes its sender after the recipient answers', async()=>{
 const store=new Store(':memory:');
 try {
  const engine=new Engine(store,async()=>'',()=>{});
  const [sender,recipient]=store.state.agents;
  const project=store.state.projects[0];
  store.state.members[project.id]=[sender.id,recipient.id];
  let recipientAnswered=false,senderResumed=false;
  engine.invoke=async(run,agent,connection,goal,history,prompt)=>{
   run.calls++;
   let text='初步意见';
   if(prompt.includes('请回答以下成员')){
    assert.equal(agent.id,recipient.id);
    assert.deepEqual(run.waitingForReplies,[sender.id]);
    recipientAnswered=true;
    text='可以使用本地缓存';
   }else if(prompt.includes('你发出的定向问题')){
    assert.equal(agent.id,sender.id);
    assert.ok(recipientAnswered);
    assert.match(prompt,/可以使用本地缓存/);
    senderResumed=true;
    text='根据回复采用本地缓存';
   }else if(agent.id===sender.id)text='@'+recipient.name+'：可用什么存储？';
   return {agentId:agent.id,name:agent.name,text,status:'complete'};
  };
  engine.start(project.id,'讨论存储方案','chat',undefined,5);
  await engine.active.promise;
  assert.ok(senderResumed);
  assert.equal(store.state.runs.at(-1).waitingForReplies,undefined);
 }finally{store.close();}
});
