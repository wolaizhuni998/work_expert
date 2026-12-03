import {_electron as electron} from 'playwright';
import assert from 'node:assert/strict';
import {mkdtempSync} from 'node:fs';
import {resolve} from 'node:path';
const env={...process.env,AI_OFFICE_DATA:mkdtempSync(resolve('test-results/social-'))};delete env.ELECTRON_RUN_AS_NODE;
const app=await electron.launch({args:['.'],cwd:process.cwd(),env});
const errors=[];
async function idle(page){ for(let i=0;i<120;i++){const r=await page.evaluate(async()=>(await window.office.call('snapshot')).data); if(!r.activeRunId)return; await new Promise(r=>setTimeout(r,100)); } throw new Error('Run did not finish'); }
try{
 const page=await app.firstWindow();page.setDefaultTimeout(12000);page.on('pageerror',e=>errors.push(e.message));await page.getByRole('button',{name:'新建群聊'}).waitFor();
 await page.screenshot({path:'../AI-Office-social-preview.png'});
 assert.equal(await page.getByLabel('讨论模式').inputValue(),'chat');
 await page.getByLabel('发送给团队').fill('周末想做点有意思的事情，一起聊聊吧');await page.getByRole('button',{name:'发送',exact:true}).click();
 await idle(page);
 let state=await page.evaluate(async()=>(await window.office.call('snapshot')).data);assert.equal(state.decisions.length,0);assert.equal(state.runs[0].mode,'chat');assert.equal(state.messages.filter(m=>m.agentId).length,3);
 console.log('group chat verified');await page.screenshot({path:'../AI-Office-chat-preview.png'});
 // DM is independently persisted, re-opening the same partner reuses the conversation.
 await page.getByRole('button',{name:'AI 伙伴',exact:true}).click();await page.getByRole('button',{name:'发消息',exact:true}).first().click();
 const first=await page.evaluate(async()=>(await window.office.call('snapshot')).data);const dm=first.projects.find(c=>c.kind==='dm');assert.ok(dm);assert.equal(first.members[dm.id].length,1);
 await page.getByLabel('发送给团队').fill('单独聊聊');await page.getByRole('button',{name:'发送',exact:true}).click();await idle(page);
 await page.getByRole('button',{name:'AI 伙伴',exact:true}).click();await page.getByRole('button',{name:'发消息',exact:true}).first().click();state=await page.evaluate(async()=>(await window.office.call('snapshot')).data);assert.equal(state.projects.filter(c=>c.kind==='dm').length,1);assert.equal(state.messages.filter(m=>m.projectId===dm.id&&m.agentId).length,1);
 // Group creation does not require a project goal.
 await page.getByRole('button',{name:'新建群聊'}).click();await page.getByRole('textbox',{name:'群聊名称'}).fill('周末灵感局');await page.getByRole('button',{name:'保存',exact:true}).click();await page.getByRole('heading',{name:/周末灵感局/}).waitFor();
 await page.getByLabel('搜索聊天').fill('周末灵感局');assert.equal(await page.locator('.conversation-item').count(),1);await page.getByRole('button',{name:'清除搜索'}).click();
 await page.getByRole('navigation').getByRole('button',{name:'工作流',exact:true}).click();await page.screenshot({path:'../AI-Office-workflows-preview.png'});
 await page.locator('.workflow-card').filter({has:page.getByRole('heading',{name:'一起写点东西'})}).getByRole('button',{name:'使用此工作流'}).click();
 await page.getByLabel('发送给团队').fill('写一段关于周末散步的文字');await page.getByRole('button',{name:'发送',exact:true}).click();await idle(page);
 state=await page.evaluate(async()=>(await window.office.call('snapshot')).data);assert.equal(state.runs.at(-1).workflowKey,'writing');assert.equal(state.decisions.length,1);assert.ok(state.decisions[0].text.includes('模拟成果'));
 await page.getByRole('button',{name:'退出工作流模式'}).click();assert.equal(await page.getByLabel('讨论模式').inputValue(),'chat');
 await page.getByRole('button',{name:'插入表情'}).click();await page.getByRole('button',{name:'插入😊',exact:true}).click();assert.equal(await page.getByLabel('发送给团队').inputValue(),'😊');
 await page.getByRole('button',{name:'成果',exact:true}).click();
 await page.getByRole('heading',{name:'成果',exact:true}).waitFor();
 await page.getByText('团队结论 · 待确认',{exact:true}).click();
 await page.locator('.outcome-card').getByText(/模拟成果/).waitFor();
 await page.getByRole('button',{name:'回到聊天'}).click();
 // Minimum supported window retains a usable composer.
 await app.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].setSize(1050,700));
 await page.screenshot({path:'test-results/social-compact.png'});const overflow=await page.evaluate(()=>document.documentElement.scrollWidth>window.innerWidth);assert.equal(overflow,false);
 assert.equal(errors.length,0,errors.join('\n'));console.log('PASS: casual group chat, isolated and reused DM, optional-goal group creation, search, writing workflow, return to chat, emoji, compact layout.');
}catch(e){console.error(e);throw e;}finally{await app.close();}


