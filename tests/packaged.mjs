import {_electron as electron} from 'playwright';
import {mkdtempSync} from 'node:fs';
import {resolve} from 'node:path';
import assert from 'node:assert/strict';
const env={...process.env,AI_OFFICE_DATA:mkdtempSync(resolve('test-results/package-'))};delete env.ELECTRON_RUN_AS_NODE;
const app=await electron.launch({executablePath:resolve('release/AI-Office-win32-x64/AI-Office.exe'),args:[],env});
try{const page=await app.firstWindow();await page.getByRole('button',{name:'新建群聊'}).waitFor();const state=await page.evaluate(async()=> (await window.office.call('snapshot')).data);assert.equal(state.agents.length,3);const packaged=await app.evaluate(({app})=>app.isPackaged);assert.equal(packaged,true);await page.screenshot({path:'../AI-Office-preview.png'});console.log('PASS: packaged executable launches, IPC and SQLite work, screenshot saved.');}finally{await app.close();}

