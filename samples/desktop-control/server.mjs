import {spawn} from 'node:child_process';
import {createInterface} from 'node:readline';
import {fileURLToPath} from 'node:url';
const tool = {
 name:'desktop_window',
 description:'Windows window control. Supply a unique title fragment. Each action returns a window screenshot sent to the model. Click coordinates are screenshot pixels. Type inserts literal text into the focused field.',
 inputSchema:{type:'object',additionalProperties:false,required:['title','action'],properties:{
  title:{type:'string',minLength:1,maxLength:160},
  action:{type:'string',enum:['screenshot','click','doubleClick','type','key']},
  x:{type:'integer',minimum:0},y:{type:'integer',minimum:0},
  text:{type:'string',maxLength:500},
  key:{type:'string',enum:['Enter','Tab','Escape','Backspace','Left','Right','Up','Down']}
 }}
};
function perform(args){
 return new Promise((resolve,reject)=>{
  const child=spawn('powershell.exe',['-NoProfile','-NonInteractive','-File',fileURLToPath(new URL('./window.ps1',import.meta.url))],{windowsHide:true,timeout:18000});
  let output='';
  child.stdout.setEncoding('utf8');
  child.stdout.on('data',chunk=>{output+=chunk});
  child.on('error',reject);
  child.stdin.on('error',reject);
  child.on('close',code=>{
   try {
    if(code!==0)throw Error('Windows helper failed. Check PowerShell script permissions.');
    const result=JSON.parse(output);
    if(result.error)throw Error(result.error);
    resolve({content:[{type:'text',text:result.info},{type:'image',mimeType:'image/jpeg',data:result.image}]});
   }catch(error){reject(error)}
  });
  child.stdin.end(Buffer.from(JSON.stringify(args)).toString('base64')+'\n');
 });
}
for await(const line of createInterface({input:process.stdin})){
 let request;
 try{request=JSON.parse(line)}catch{continue}
 if(request.id===undefined)continue;
 const response={jsonrpc:'2.0',id:request.id};
 if(request.method==='initialize')response.result={protocolVersion:request.params.protocolVersion,capabilities:{tools:{}},serverInfo:{name:'desktop-control',version:'1.0.0'}};
 else if(request.method==='tools/list')response.result={tools:[tool]};
 else if(request.method==='ping')response.result={};
 else if(request.method==='tools/call'&&request.params.name===tool.name){
  try{response.result=await perform(request.params.arguments)}
  catch(error){response.result={isError:true,content:[{type:'text',text:error.message}]}}
 }else response.error={code:-32601,message:'Unknown method'};
 process.stdout.write(JSON.stringify(response)+'\n');
}
