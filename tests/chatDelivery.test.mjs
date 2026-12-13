import {test} from 'node:test';
import assert from 'node:assert/strict';
import {codeFiles} from '../dist-main/codeFiles.js';
import {generate,toolTurn} from '../dist-main/provider.js';

test('extract complete files, preserve prose and distinguish explicit project targets',()=>{
 const fence='\x60\x60\x60';
 const {body,files,targets}=codeFiles(['说明',fence+'ts file=src/a.ts','let a=1',fence,'~~~ts file=a.ts','let a=2','~~~',fence+'python','print(1)',fence,'结束'].join('\n'));
 assert.deepEqual(files.map(f=>f.name),['a.ts','2-a.ts','snippet-3.py']);
 assert.equal(targets.get(files[0]),'src/a.ts');
 assert.equal(targets.has(files[2]),false);
 assert.equal(files[0].data,'let a=1\n');
 assert.equal(body.trim(),'说明\n\n\n\n结束');
 assert.equal(codeFiles(fence+'js file=x.js\nbroken').files.length,0);
});

test('reasoning summaries stay out of chat text, including streaming and tools',async t=>{
 const args=[{baseUrl:'https://example.com/v1',model:'test'},'',[{role:'user',content:'x'}]];
 const signal=new AbortController().signal;
 const message={content:'答案',reasoning_summary:'摘要',reasoning_content:'hidden'};
 const mock=t.mock.method(globalThis,'fetch',async()=>Response.json({choices:[{message,finish_reason:'stop'}]}));
 const turn=await toolTurn(...args,[],signal);
 assert.equal(turn.summary,'摘要');
 assert.equal(turn.text,'答案');
 for(const stream of [false,true]){
  if(stream)mock.mock.mockImplementation(async()=>new Response('data: '+JSON.stringify({choices:[{delta:message,finish_reason:'stop'}]})+'\n\n',{headers:{'content-type':'text/event-stream'}}));
  let text='',summary='';
  await generate(...args,signal,v=>text+=v,undefined,v=>summary+=v);
  assert.equal(text,'答案');
  assert.equal(summary,'摘要');
 }
});

test('official GPT display names, billing and invalid header diagnostics',async t=>{
 const c={baseUrl:'https://api.openai.com/v1',model:'GPT-6.2 Astra'};
 const send=(key='fixture')=>generate(c,key,[],AbortSignal.timeout(3000),()=>{});
 const mock=t.mock.method(globalThis,'fetch',async(_,options)=>{
  assert.equal(JSON.parse(options.body).model,'gpt-6.2-astra');
  return Response.json({error:{code:'credit_balance_exhausted'}},{status:429});
 });
 await assert.rejects(send(),/余额/);
 await assert.rejects(send('意外字符'),/密钥/);
 c.baseUrl='https://token-plan.maas.qianwenaiapi.com/compatible-mode/v1';
 c.model='wan2.7-image';
 await assert.rejects(send(),/不支持普通文本/);
 assert.equal(mock.mock.callCount(),1);
});
