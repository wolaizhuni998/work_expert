import {_electron} from 'playwright';
import {mkdtempSync,readFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import assert from 'node:assert/strict';
const root=mkdtempSync(resolve('test-results/upgrade-'));
const env={...process.env,AI_OFFICE_DATA:root};
delete env.ELECTRON_RUN_AS_NODE;
async function launch(version){return _electron.launch({executablePath:resolve('release-'+version+'/AI-Office-win32-x64/AI-Office.exe'),args:[],env});}
let app=await launch('0.6.6');
let projectId;
try{
 const page=await app.firstWindow();
 const r=await page.evaluate(()=>window.office.call('project.create',{name:'历史升级夹具',goal:'保留旧群聊'}));
 assert.equal(r.ok,true);
 projectId=r.data;
 await page.evaluate(projectId=>window.office.call('run.start',{projectId,mode:'chat',topic:'升级前保存的消息'}),projectId);
 await page.waitForFunction(async()=>!(await window.office.call('snapshot')).data.activeRunId);
}finally{await app.close();}
app=await launch('1.0-rc5');
try{
 const page=await app.firstWindow();
 const state=await page.evaluate(async()=>(await window.office.call('snapshot')).data);
 assert.equal(state.appVersion,'1.0.0-rc.5');
 assert.ok(state.projects.some(p=>p.id===projectId&&p.name==='历史升级夹具'));
 assert.ok(state.messages.some(m=>m.projectId===projectId&&m.text==='升级前保存的消息'));
 const file=join(root,'diagnostics.json');
 await app.evaluate(({dialog},file)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath:file});},file);
 const result=await page.evaluate(()=>window.office.call('data.diagnostics'));
 assert.equal(result.ok,true);
 const raw=readFileSync(file,'utf8');
 assert.ok(JSON.parse(raw).recentRuns.length>0);
 assert.ok(!raw.includes('升级前保存的消息')&&!raw.includes('历史升级夹具')&&!raw.includes('baseUrl'));
 console.log('PASS: packaged 0.6.6 to RC5 upgrade, old chat preserved, redacted diagnostics exported');
}finally{await app.close();}
