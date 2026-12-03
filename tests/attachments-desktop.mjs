import {_electron} from 'playwright';
import assert from 'node:assert/strict';
import {createServer} from 'node:http';
import {mkdtempSync} from 'node:fs';
import {resolve} from 'node:path';
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aKFsAAAAASUVORK5CYII=';
let request;
const server=createServer(async(req,res)=>{
 let body='';
 for await(const chunk of req)body+=chunk;
 request=JSON.parse(body);
 res.writeHead(200,{'Content-Type':'application/json'});
 res.end(JSON.stringify({choices:[{message:{content:[{type:'image_url',image_url:{url:'data:image/png;base64,'+png}}]},finish_reason:'stop'}]}));
});
await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
const env={...process.env,AI_OFFICE_DATA:mkdtempSync(resolve('test-results/attachments-'))};
delete env.ELECTRON_RUN_AS_NODE;
const app=await _electron.launch({executablePath:resolve('release-1.2/AI-Office-win32-x64/AI-Office.exe'),args:[],env});
try{
 const page=await app.firstWindow();
 const state=await page.evaluate(async baseUrl=>{
  const call=async(a,p)=>{const r=await window.office.call(a,p);if(!r.ok)throw Error(r.error);return r.data;};
  const state=await call('snapshot');
  const connectionId=await call('connection.save',{name:'Vision fixture',model:'vision-fixture',baseUrl});
  await call('agent.save',{...state.agents[0],connectionId});
  return state;
 },'http://127.0.0.1:'+server.address().port+'/v1');
 await page.getByLabel('讨论模式').selectOption('direct');
 await page.getByLabel('发言成员').selectOption(state.agents[0].id);
 await page.getByLabel('添加图片或文件').setInputFiles([{name:'pixel.png',mimeType:'image/png',buffer:Buffer.from(png,'base64')},{name:'notes.txt',mimeType:'text/plain',buffer:Buffer.from('attachment fixture')}]);
 await page.getByRole('button',{name:'发送',exact:true}).click();
 await page.getByRole('img',{name:'图片.png',exact:true}).waitFor();
 assert.ok(request.messages.at(-1).content.some(x=>x.type==='image_url'));
 assert.ok(request.messages.at(-1).content.some(x=>x.text?.includes('attachment fixture')));
 console.log('PASS: image and text attachment input, multipart image response, image preview');
}finally{await app.close();server.close();}
