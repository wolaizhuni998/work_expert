import {_electron} from 'playwright';
import assert from 'node:assert/strict';
import {mkdtempSync} from 'node:fs';
import {resolve} from 'node:path';
const env={...process.env,AI_OFFICE_DATA:mkdtempSync(resolve('test-results/account-'))};
delete env.ELECTRON_RUN_AS_NODE;
const launch=()=>_electron.launch({executablePath:resolve('release-1.1/AI-Office-win32-x64/AI-Office.exe'),args:[],env});
let app=await launch();
const password='fixture-local-123';
try{
 const p=await app.firstWindow();
 await p.getByRole('button',{name:'个人中心',exact:true}).click();
 await p.getByLabel('用户名').fill('local_test');
 await p.getByLabel('昵称').fill('测试负责人');
 await p.getByLabel('密码',{exact:true}).fill(password);
 await p.getByLabel('确认密码').fill(password);
 await p.getByRole('button',{name:'注册本地账号'}).click();
 await p.getByRole('heading',{name:'测试负责人'}).waitFor();
 await p.getByLabel('昵称').fill('新昵称');
 await p.getByRole('button',{name:'保存资料'}).click();
 await p.getByRole('heading',{name:'新昵称'}).waitFor();
 await p.getByRole('button',{name:'退出登录'}).click();
 await p.getByRole('heading',{name:'登录 AI Office'}).waitFor();
 assert.equal((await p.evaluate(()=>window.office.call('snapshot'))).ok,false);
}finally{await app.close();}
app=await launch();
try{
 const p=await app.firstWindow();
 await p.getByRole('heading',{name:'登录 AI Office'}).waitFor();
 await p.getByLabel('用户名').fill('local_test');
 await p.getByLabel('密码',{exact:true}).fill('wrong-password');
 await p.getByRole('button',{name:'登录',exact:true}).click();
 await p.getByRole('alert').getByText('用户名或密码错误').waitFor();
 await p.getByLabel('密码',{exact:true}).fill(password);
 await p.getByRole('button',{name:'登录',exact:true}).click();
 await p.getByRole('button',{name:'新建群聊'}).waitFor();
 assert.equal((await p.evaluate(()=>window.office.call('snapshot'))).ok,true);
 console.log('PASS: register, rename, logout, restart lock, wrong password, login');
}finally{await app.close();}
