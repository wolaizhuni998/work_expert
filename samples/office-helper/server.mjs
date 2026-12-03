// Dependency-free local MCP demo. No file, network or shell access.
import {createInterface} from 'node:readline';
const tools=[{name:'add_numbers',description:'计算两个数的和',inputSchema:{type:'object',properties:{a:{type:'number'},b:{type:'number'}},required:['a','b'],additionalProperties:false},annotations:{readOnlyHint:true}},{name:'make_checklist',description:'把事项整理成 Markdown 检查清单',inputSchema:{type:'object',properties:{items:{type:'array',items:{type:'string'},maxItems:20}},required:['items'],additionalProperties:false},annotations:{readOnlyHint:true}}];
const lines=createInterface({input:process.stdin});
for await(const line of lines){let request;try{request=JSON.parse(line);}catch{continue;}if(request.id===undefined)continue;let result,error;
 if(request.method==='initialize')result={protocolVersion:request.params.protocolVersion,capabilities:{tools:{}},serverInfo:{name:'office-helper',version:'1.0.0'}};
 else if(request.method==='ping')result={};
 else if(request.method==='tools/list')result={tools};
 else if(request.method==='tools/call'){const {name,arguments:args}=request.params;if(name==='add_numbers'&&typeof args?.a==='number'&&typeof args?.b==='number')result={content:[{type:'text',text:String(args.a+args.b)}]};else if(name==='make_checklist'&&Array.isArray(args?.items)&&args.items.every(x=>typeof x==='string'))result={content:[{type:'text',text:args.items.slice(0,20).map(x=>`- [ ] ${x}`).join('\n')}]};else error={code:-32602,message:'Invalid tool or arguments'};}
 else error={code:-32601,message:'Method not found'};
 process.stdout.write(JSON.stringify({jsonrpc:'2.0',id:request.id,...(error?{error}:{result})})+'\n');
}
