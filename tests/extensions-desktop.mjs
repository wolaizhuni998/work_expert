import {_electron as electron} from 'playwright';
import assert from 'node:assert/strict';
import {mkdtempSync} from 'node:fs';
import {resolve} from 'node:path';
import {createServer} from 'node:http';
const env={...process.env,AI_OFFICE_DATA:mkdtempSync(resolve('test-results/extensions-'))};delete env.ELECTRON_RUN_AS_NODE;
const packaged=process.env.AI_OFFICE_TEST_PACKAGED==='1';
const app=await electron.launch(packaged?{executablePath:resolve('release/AI-Office-win32-x64/AI-Office.exe'),args:[],env}:{args:['.'],cwd:process.cwd(),env});let server;
const errors=[];
async function snapshot(page){return page.evaluate(async()=>(await window.office.call('snapshot')).data);}
async function idle(page){for(let i=0;i<200;i++){if(!(await snapshot(page)).activeRunId)return;await new Promise(r=>setTimeout(r,100));}throw new Error('Run still active');}
async function ipc(page,action,payload){const r=await page.evaluate(async({action,payload})=>window.office.call(action,payload),{action,payload});assert.equal(r.ok,true,r.error);return r.data;}
try{
 const page=await app.firstWindow();page.setDefaultTimeout(15000);page.on('pageerror',e=>errors.push(e.message));await page.getByRole('button',{name:'能力中心',exact:true}).click();
 // Use the native import boundary while replacing only its file picker in this test process.
 await app.evaluate(({dialog},path)=>{dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});},resolve('samples/office-helper/manifest.json'));
 await page.getByRole('button',{name:/插件包/}).click();await page.getByRole('button',{name:'导入插件',exact:true}).click();await page.getByRole('button',{name:'确认安装',exact:true}).click();await page.getByRole('button',{name:'启用插件',exact:true}).click();
 let s=await snapshot(page);assert.equal(s.plugins.length,1);assert.equal(s.skills.length,1);const mcp=s.mcpServers[0];
 await ipc(page,'mcp.save',{...mcp,command:process.execPath});await ipc(page,'mcp.toggle',{id:mcp.id});await ipc(page,'mcp.discover',{id:mcp.id});
 await page.getByRole('button',{name:/MCP 服务/}).click();await page.getByText('已验证',{exact:true}).waitFor();await page.screenshot({path:'../AI-Office-capabilities-preview.png'});
 let sawSkill=false,sawGroup=false,toolResults=0;
 server=createServer(async(req,res)=>{let text='';for await(const c of req)text+=c;const body=JSON.parse(text);sawSkill=body.messages.some(m=>m.role==='system'&&m.content.includes('不把推测写成事实'));sawGroup=body.messages.some(m=>m.role==='system'&&m.content.includes('群内验证标记'));const tool=body.messages.find(m=>m.role==='tool');let message;if(tool){assert.equal(tool.content,'5');toolResults++;message={role:'assistant',content:'已通过工具计算，2 + 3 = 5。'};}else{assert.equal(body.tools.length,1);message={role:'assistant',content:null,tool_calls:[{id:'fixture-call',type:'function',function:{name:body.tools[0].function.name,arguments:'{"a":2,"b":3}'}}]};}res.writeHead(200,{'Content-Type':'application/json'});res.end(JSON.stringify({choices:[{message,finish_reason:tool?'stop':'tool_calls'}],usage:{prompt_tokens:20,completion_tokens:10}}));});
 await new Promise(r=>server.listen(0,'127.0.0.1',r));
 s=await snapshot(page);const agent=s.agents[0],projectId=s.projects[0].id;
 const conn=await ipc(page,'connection.save',{name:'工具模型夹具',baseUrl:`http://127.0.0.1:${server.address().port}/v1`,model:'tool-fixture'});await ipc(page,'agent.save',{...agent,connectionId:conn});
 // Assign using actual UI form.
 await page.getByRole('button',{name:'AI 伙伴',exact:true}).click();await page.locator('.entity-card').filter({has:page.getByRole('heading',{name:/林舟/})}).getByRole('button',{name:/能力授权/}).click();
 await page.getByRole('checkbox',{name:/清晰表达/}).check();await page.locator(`select[name="${mcp.id}:add_numbers"]`).selectOption('ask');await page.getByRole('button',{name:'保存授权'}).click();
 await ipc(page,'member.setting',{projectId,agentId:agent.id,instructions:'群内验证标记：回答时先给出结果'});
 await page.getByRole('button',{name:'聊天',exact:true}).click();await page.getByLabel('讨论模式').selectOption('direct');await page.getByLabel('发送给团队').fill('请使用工具计算 2 加 3');await page.getByRole('button',{name:'发送',exact:true}).click();
 await page.getByRole('button',{name:'允许这次调用'}).waitFor();assert.equal(toolResults,0);await page.screenshot({path:'../AI-Office-tool-approval-preview.png'});await page.getByRole('button',{name:'允许这次调用'}).click();await idle(page);
 s=await snapshot(page);assert.equal(s.toolActivities.at(-1).status,'completed');assert.equal(s.toolActivities.at(-1).result,'5');assert.equal(sawSkill,true);assert.equal(sawGroup,true);assert.equal(toolResults,1);assert.match(s.messages.at(-1).text,/2 \+ 3 = 5/);
 await ipc(page,'plugin.toggle',{id:s.plugins[0].id});const result=await page.evaluate(async id=>window.office.call('mcp.discover',{id}),mcp.id);assert.equal(result.ok,false);await ipc(page,'plugin.remove',{id:s.plugins[0].id});s=await snapshot(page);assert.equal(s.plugins.length,0);assert.equal(s.mcpServers.length,0);assert.equal(s.agents[0].toolGrants.length,0);
 assert.equal(errors.length,0,errors.join('\n'));console.log('PASS: plugin preview/install, native Skill import path, MCP discovery, UI grants, real model tool loop, approval, group instructions, result feedback, disable/uninstall.');
}finally{if(server)await new Promise(r=>server.close(r));await app.close();}

