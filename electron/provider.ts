import {extractOutput,type Attachment} from './attachments.js';
export class OutputLimitError extends Error {}
const TOOL_RESPONSE_TIMEOUT = 6 * 60_000;
import type {Connection} from './domain.js';
export interface ToolCall {id:string;type:'function';function:{name:string;arguments:string}}
export interface ChatMessage {role:'system'|'user'|'assistant'|'tool';content:string|null|Array<{type:'text';text:string}|{type:'image_url';image_url:{url:string}}>;tool_call_id?:string;tool_calls?:ToolCall[]}
export interface ToolDefinition {type:'function';function:{name:string;description:string;parameters:Record<string,unknown>}}
export interface Usage {input:number;output:number}
export async function toolTurn(connection:Connection,key:string,messages:ChatMessage[],tools:ToolDefinition[],signal:AbortSignal):Promise<{text:string;calls:ToolCall[];attachments?:Attachment[];usage?:Usage}>{
 const response=await fetch(`${connection.baseUrl}/chat/completions`,{method:'POST',redirect:'error',headers:{'Content-Type':'application/json',...(key?{Authorization:`Bearer ${key}`}:{})},body:JSON.stringify({model:connection.model,messages,tools,tool_choice:'auto',stream:false,...reasoningOptions(connection)}),signal:AbortSignal.any([signal,AbortSignal.timeout(TOOL_RESPONSE_TIMEOUT)])});
 if(!response.ok){await response.body?.cancel();throw new Error(`带工具的模型请求失败（HTTP ${response.status}），请确认模型支持工具调用`);}
 const raw=await response.text();if(raw.length>5_000_000)throw new Error('模型响应过大');const data=JSON.parse(raw);const choice=data.choices?.[0];if(data.error||!choice?.message)throw new Error('模型未返回有效消息');if(choice.finish_reason==='length')throw new OutputLimitError('工具请求达到输出上限');
 const calls=choice.message.tool_calls??[];if(!Array.isArray(calls)||calls.length>4)throw new Error('单轮工具调用超过 4 次限制');const ids=new Set<string>();for(const c of calls){if(typeof c.id!=='string'||!c.id||c.id.length>200||ids.has(c.id)||c.type!=='function'||typeof c.function?.name!=='string'||typeof c.function?.arguments!=='string'||c.function.arguments.length>16000)throw new Error('模型返回无效工具调用');ids.add(c.id);}
 return {...extractOutput(choice.message.content,choice.message.images),calls,usage:data.usage?{input:data.usage.prompt_tokens??0,output:data.usage.completion_tokens??0}:undefined};
}
export async function* decodeSSE(body:ReadableStream<Uint8Array>,onChunk?:()=>void):AsyncGenerator<unknown>{
 const reader=body.getReader(),decoder=new TextDecoder();let buffer='',data:string[]=[];
 function parse(line:string):unknown|undefined {if(line===''){if(!data.length)return;const value=data.join('\n');data=[];if(value==='[DONE]')return {done:true};return JSON.parse(value);}if(line.startsWith('data:'))data.push(line.slice(5).trimStart());}
 try {while(true){const chunk=await reader.read();if(chunk.value?.length)onChunk?.();buffer+=decoder.decode(chunk.value,{stream:!chunk.done});let index;while((index=buffer.indexOf('\n'))>=0){const line=buffer.slice(0,index).replace(/\r$/,'');buffer=buffer.slice(index+1);const parsed=parse(line);if(parsed!==undefined)yield parsed;}if(buffer.length>5_000_000)throw new Error('API 响应片段过大');if(chunk.done)break;}if(buffer){const value=parse(buffer.replace(/\r$/,''));if(value!==undefined)yield value;}const tail=parse('');if(tail!==undefined)yield tail;}finally{await reader.cancel().catch(()=>{});reader.releaseLock();}
}
export async function generate(connection:Connection,key:string,messages:ChatMessage[],signal:AbortSignal,onText:(text:string)=>void,onAttachments?:(attachments:Attachment[])=>void):Promise<Usage|undefined>{
 const inactivity=new AbortController();
 const total=AbortSignal.timeout(10*60_000);
 const combined=AbortSignal.any([signal,inactivity.signal,total]);
 let timer:ReturnType<typeof setTimeout>;
 const resetTimeout=(ms:number,message:string)=>{
  clearTimeout(timer);
  timer=setTimeout(()=>inactivity.abort(new DOMException(message,'TimeoutError')),ms);
  timer.unref();
 };
 resetTimeout(180_000,'模型在 3 分钟内未响应');
 try{
  const response=await fetch(`${connection.baseUrl}/chat/completions`,{method:'POST',redirect:'error',headers:{'Content-Type':'application/json',...(key?{Authorization:`Bearer ${key}`}:{})},body:JSON.stringify({model:connection.model,messages,stream:true,...reasoningOptions(connection)}),signal:combined});
  if(!response.ok){await response.body?.cancel();throw new Error(response.status===401?'认证失败，请检查 API Key':response.status===429?'服务限流，请稍后重试':`API 请求失败（HTTP ${response.status}），请检查地址和模型`);}
  if(!response.body)throw new Error('API 返回空响应');
  resetTimeout(180_000,'模型在 3 分钟内未返回响应内容');
  let usage:Usage|undefined,finished=false,hasText=false;
  if(response.headers.get('content-type')?.includes('application/json')){const data=await response.json() as any;if(data.error)throw new Error('模型服务返回错误');const output=extractOutput(data.choices?.[0]?.message?.content,data.choices?.[0]?.message?.images);const content=output.text;if(!content&&!output.attachments.length)throw new Error('API 返回了不支持的消息格式');onText(content);onAttachments?.(output.attachments);if(data.choices?.[0]?.finish_reason==='length')throw new OutputLimitError(outputLimitMessage(Boolean(content.trim())));return data.usage?{input:data.usage.prompt_tokens??0,output:data.usage.completion_tokens??0}:undefined;}
  for await(const raw of decodeSSE(response.body,()=>resetTimeout(90_000,'模型连续 90 秒未返回数据'))){if(signal.aborted)throw new DOMException('已取消','AbortError');const data=raw as any;if(data.error)throw new Error('模型服务返回错误');if(data.done){finished=true;break;}const choice=data.choices?.[0];if(choice?.delta?.tool_calls)throw new Error('当前版本不执行模型工具调用');const output=extractOutput(choice?.delta?.content,choice?.delta?.images);if(output.attachments.length)onAttachments?.(output.attachments);if(output.text){hasText ||= Boolean(output.text.trim());onText(output.text);}if(data.usage)usage={input:data.usage.prompt_tokens??0,output:data.usage.completion_tokens??0};if(choice?.finish_reason){finished=true;if(choice.finish_reason==='length')throw new OutputLimitError(outputLimitMessage(hasText));}}
  if(!finished)throw new Error('连接提前结束，已保留部分回复');return usage;
 }catch(error){
  if(combined.aborted)throw combined.reason;
  throw error;
 }finally{
  clearTimeout(timer!);
 }
}

function outputLimitMessage(hasText: boolean) {
 return hasText ? '回复达到输出上限，已保留部分正文' : '达到输出上限，模型尚未返回正文';
}

function reasoningOptions(connection: Connection) {
 const usesGlm53 = connection.model.toLowerCase() === 'glm-5.3';
 const usesQianwen = new URL(connection.baseUrl).hostname === 'token-plan.maas.qianwenaiapi.com';
 return usesGlm53 && usesQianwen
  ? {reasoning_effort: 'low'}
  : {};
}
