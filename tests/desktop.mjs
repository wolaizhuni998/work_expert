import {_electron as electron} from 'playwright';
import assert from 'node:assert/strict';
import {mkdtempSync,mkdirSync,readFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {createServer} from 'node:http';
mkdirSync('test-results',{recursive:true});
const data=mkdtempSync(resolve('test-results/session-'));
const env={...process.env,AI_OFFICE_DATA:data};delete env.ELECTRON_RUN_AS_NODE;
let application;
const errors=[];
async function launch(){application=await electron.launch({args:['.'],cwd:process.cwd(),env,timeout:30000});const page=await application.firstWindow();page.on('pageerror',e=>errors.push(e.message));await page.getByRole('button',{name:'新建群聊'}).waitFor({timeout:15000}).catch(()=>{});return page;}
try{
 let page=await launch();
 await page.screenshot({path:'test-results/01-home.png'});
 await page.getByLabel('讨论模式').selectOption('roundtable');
 await page.getByLabel('发送给团队').fill('讨论第一版应该优先完成哪些功能');
 await page.getByRole('button',{name:'发送',exact:true}).click();
 await page.getByText('未达成一致 · 已整理阶段结果',{exact:true}).waitFor({timeout:30000});
 let snapshot=await page.evaluate(async()=> (await window.office.call('snapshot')).data);
 assert.equal(snapshot.runs[0].status,'completed');assert.equal(snapshot.decisions.length,1);
 await page.screenshot({path:'test-results/02-discussion.png'});
 await page.getByRole('button',{name:'工作台',exact:true}).click();
 await page.getByRole('button',{name:/团队决策/}).click();
 await page.getByRole('button',{name:'批准建议'}).click();
 await page.getByText('已批准',{exact:true}).waitFor();
 await page.getByRole('button',{name:'创建后续任务'}).click();
 await page.getByRole('textbox',{name:'任务标题'}).fill('定义最小版本的验收标准');
 await page.getByRole('button',{name:'保存',exact:true}).click();
 await page.getByRole('button',{name:/任务看板/}).click();
 await page.getByRole('button',{name:/定义最小版本的验收标准/}).click();
 await page.locator('select[name=status]').selectOption('doing');
 await page.getByRole('button',{name:'保存',exact:true}).click();
 await page.screenshot({path:'test-results/03-tasks.png'});
 // Test real HTTP adapter and encrypted storage against a deterministic local fixture.
 let authenticated=false;
 const server=createServer(async(req,res)=>{let raw='';for await(const c of req)raw+=c;assert.equal(req.url,'/v1/chat/completions');assert.equal(JSON.parse(raw).model,'fixture-model');authenticated=req.headers.authorization==='Bearer fixture-secret';res.writeHead(200,{'Content-Type':'text/event-stream'});res.end('data: {"choices":[{"delta":{"content":"本地测试服务回复成功"}}]}\n\ndata: {"choices":[{"finish_reason":"stop"}],"usage":{"prompt_tokens":12,"completion_tokens":8}}\n\ndata: [DONE]\n\n');});
 await new Promise(r=>server.listen(0,'127.0.0.1',r));
 try{
  const connection=await page.evaluate(async url=>window.office.call('connection.save',{name:'测试服务',baseUrl:url,model:'fixture-model',key:'fixture-secret'}),`http://127.0.0.1:${server.address().port}/v1/chat/completions`);assert.equal(connection.ok,true,connection.error);
  const result=await page.evaluate(async id=>window.office.call('connection.test',{id}),connection.data);assert.equal(result.ok,true,result.error);assert.equal(authenticated,true);
  snapshot=await page.evaluate(async()=> (await window.office.call('snapshot')).data);assert.equal(JSON.stringify(snapshot).includes('fixture-secret'),false);
  const originalAgent=snapshot.agents[0];
  await page.evaluate(async a=>window.office.call('agent.save',a),{...originalAgent,connectionId:connection.data});
  const direct=await page.evaluate(async payload=>window.office.call('run.start',payload),{projectId:snapshot.projects[0].id,topic:'验证真实接口',mode:'direct',memberId:originalAgent.id,maxCalls:2});assert.equal(direct.ok,true,direct.error);
  await page.waitForFunction(async()=>!(await window.office.call('snapshot')).data.activeRunId);
  snapshot=await page.evaluate(async()=> (await window.office.call('snapshot')).data);assert.equal(snapshot.messages.at(-1).text,'本地测试服务回复成功');assert.equal(snapshot.messages.at(-1).mock,false);assert.equal(snapshot.usage.inputTokens,24);
  await page.evaluate(async a=>window.office.call('agent.save',a),originalAgent);
  const sqlite=readFileSync(join(data,'office.sqlite'));assert.equal(sqlite.includes(Buffer.from('fixture-secret')),false);
 }finally{await new Promise(r=>server.close(r));}
 await page.getByRole('button',{name:'聊天',exact:true}).click();
 await page.getByLabel('发送给团队').fill('取消测试');await page.getByRole('button',{name:'发送',exact:true}).click();await page.getByRole('button',{name:'停止',exact:true}).click();
 await page.waitForFunction(async()=>!(await window.office.call('snapshot')).data.activeRunId);
 snapshot=await page.evaluate(async()=> (await window.office.call('snapshot')).data);assert.equal(snapshot.runs.at(-1).status,'cancelled');
 await application.close();application=undefined;
 page=await launch();snapshot=await page.evaluate(async()=> (await window.office.call('snapshot')).data);assert.equal(snapshot.tasks[0].title,'定义最小版本的验收标准');assert.equal(snapshot.tasks[0].status,'doing');assert.equal(snapshot.decisions[0].status,'approved');assert.ok(snapshot.messages.length>5);
 const runtime=await application.evaluate(()=>process.versions);assert.ok(runtime.electron);assert.equal(errors.length,0,errors.join('\n'));
 console.log(JSON.stringify({passed:true,electron:runtime.electron,node:runtime.node,checks:['discussion','approval','task','encrypted-key','http-adapter','cancel','restart'],dataDirectory:data},null,2));
}finally{if(application)await application.close();}


