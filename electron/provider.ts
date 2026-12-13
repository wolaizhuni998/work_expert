import {extractOutput,type Attachment} from './attachments.js';
export class OutputLimitError extends Error {}
const TOOL_RESPONSE_TIMEOUT = 6 * 60_000;
import type {Connection} from './domain.js';
export interface ToolCall {id:string;type:'function';function:{name:string;arguments:string}}
export interface ChatMessage {role:'system'|'user'|'assistant'|'tool';content:string|null|Array<{type:'text';text:string}|{type:'image_url';image_url:{url:string}}>;tool_call_id?:string;tool_calls?:ToolCall[];reasoning_content?:string}
export interface ToolDefinition {type:'function';function:{name:string;description:string;parameters:Record<string,unknown>}}
function summary(message:any):string {
 const value=message?.reasoning_summary ?? message?.thinking_summary ?? message?.reasoning?.summary;
 if(typeof value==='string')return value;
 if(Array.isArray(value))return value.map(part=>typeof part==='string'?part:typeof part?.text==='string'?part.text:'').join('\n');
 return '';
}
export interface Usage {input:number;output:number}
export async function toolTurn(connection:Connection,key:string,messages:ChatMessage[],tools:ToolDefinition[],signal:AbortSignal):Promise<{text:string;calls:ToolCall[];summary:string;continuation?:string;attachments?:Attachment[];usage?:Usage}>{
 const native = usesAnthropic(connection);
 const response = await requestModel(connection,key,messages,false,AbortSignal.any([signal,AbortSignal.timeout(TOOL_RESPONSE_TIMEOUT)]),tools);
 if(!response.ok){throw await modelRequestError(response, true);}
 const raw=await response.text();if(raw.length>5_000_000)throw new Error('模型响应过大');const data=JSON.parse(raw);const choice=native?anthropicChoice(data):data.choices?.[0];if(data.error||!choice?.message)throw new Error('模型未返回有效消息');if(choice.finish_reason==='length')throw new OutputLimitError('工具请求达到输出上限');
 const calls=choice.message.tool_calls??[];if(!Array.isArray(calls)||calls.length>4)throw new Error('单轮工具调用超过 4 次限制');const ids=new Set<string>();for(const c of calls){if(typeof c.id!=='string'||!c.id||c.id.length>200||ids.has(c.id)||c.type!=='function'||typeof c.function?.name!=='string'||typeof c.function?.arguments!=='string'||c.function.arguments.length>16000)throw new Error('模型返回无效工具调用');ids.add(c.id);}
 const continuation = connection.model.toLowerCase().startsWith('minimax-') && typeof choice.message.reasoning_content === 'string'
  ? choice.message.reasoning_content : undefined;
 return {summary:summary(choice.message),...extractOutput(choice.message.content,choice.message.images),calls,continuation,usage:readUsage(data.usage,native)};
}
export async function* decodeSSE(body:ReadableStream<Uint8Array>,onChunk?:()=>void):AsyncGenerator<unknown>{
 const reader=body.getReader(),decoder=new TextDecoder();let buffer='',data:string[]=[];
 function parse(line:string):unknown|undefined {if(line===''){if(!data.length)return;const value=data.join('\n');data=[];if(value==='[DONE]')return {done:true};return JSON.parse(value);}if(line.startsWith('data:'))data.push(line.slice(5).trimStart());}
 try {while(true){const chunk=await reader.read();if(chunk.value?.length)onChunk?.();buffer+=decoder.decode(chunk.value,{stream:!chunk.done});let index;while((index=buffer.indexOf('\n'))>=0){const line=buffer.slice(0,index).replace(/\r$/,'');buffer=buffer.slice(index+1);const parsed=parse(line);if(parsed!==undefined)yield parsed;}if(buffer.length>5_000_000)throw new Error('API 响应片段过大');if(chunk.done)break;}if(buffer){const value=parse(buffer.replace(/\r$/,''));if(value!==undefined)yield value;}const tail=parse('');if(tail!==undefined)yield tail;}finally{await reader.cancel().catch(()=>{});reader.releaseLock();}
}
export async function generate(connection:Connection,key:string,messages:ChatMessage[],signal:AbortSignal,onText:(text:string)=>void,onAttachments?:(attachments:Attachment[])=>void,onSummary?:(value:string)=>void):Promise<Usage|undefined>{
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
  const native = usesAnthropic(connection);
  const response = await requestModel(connection,key,messages,true,combined);
  if (!response.ok) throw await modelRequestError(response);
  if(!response.body)throw new Error('API 返回空响应');
  resetTimeout(180_000,'模型在 3 分钟内未返回响应内容');
  let usage:Usage|undefined,finished=false,hasText=false,hasAttachments=false;
  if (response.headers.get('content-type')?.includes('application/json')) {
   const data = await response.json();
   if (data.error) throw new Error('模型服务返回错误');
   const choice = native ? anthropicChoice(data) : data.choices?.[0];
   onSummary?.(summary(choice?.message));
   const output = extractOutput(choice?.message?.content,choice?.message?.images);
   if (output.text) onText(output.text);
   if (output.attachments.length) onAttachments?.(output.attachments);
   if (choice?.finish_reason==='length') throw new OutputLimitError(outputLimitMessage(Boolean(output.text.trim())));
   if (!output.text.trim() && !output.attachments.length) throw new Error('API 未返回正文或附件');
   return readUsage(data.usage,native);
  }
  for await(const raw of decodeSSE(response.body,()=>resetTimeout(90_000,'模型连续 90 秒未返回数据'))){if(signal.aborted)throw new DOMException('已取消','AbortError');const data=raw as any;if(data.error)throw new Error('模型服务返回错误');if(native){
    if(data.type==='message_start')usage=readUsage(data.message?.usage,true);
    if(data.type==='message_delta'){
     if(data.usage)usage={input:data.usage.input_tokens??usage?.input??0,output:data.usage.output_tokens??usage?.output??0};
     if(data.delta?.stop_reason==='max_tokens')throw new OutputLimitError(outputLimitMessage(hasText));
    }
    const text=data.type==='content_block_delta'&&data.delta?.type==='text_delta'?data.delta.text:
     data.type==='content_block_start'&&data.content_block?.type==='text'?data.content_block.text:undefined;
    if(typeof text==='string'&&text){hasText ||= Boolean(text.trim());onText(text);}
    if(data.type==='message_stop'){finished=true;break;}
    continue;
   }if(data.done){finished=true;break;}const choice=data.choices?.[0];onSummary?.(summary(choice?.delta));if(choice?.delta?.tool_calls)throw new Error('当前版本不执行模型工具调用');const output=extractOutput(choice?.delta?.content,choice?.delta?.images);if(output.attachments.length){hasAttachments=true;onAttachments?.(output.attachments);}if(output.text){hasText ||= Boolean(output.text.trim());onText(output.text);}if(data.usage)usage={input:data.usage.prompt_tokens??0,output:data.usage.completion_tokens??0};if(choice?.finish_reason){finished=true;if(choice.finish_reason==='length')throw new OutputLimitError(outputLimitMessage(hasText));}}
  if (!finished) throw new Error(hasText || hasAttachments ? '连接提前结束，已保留部分回复' : '连接提前结束，模型未返回正文或附件');
  if (!hasText && !hasAttachments) throw new Error('模型结束了回复，但未返回正文或附件');
  return usage;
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


function chatEndpoint(baseUrl: string): string {
 const endpoint = new URL(baseUrl);
 const path = endpoint.pathname.replace(/\/+$/, '');
 endpoint.pathname = path.endsWith('/chat/completions')
  ? path
  : path + '/chat/completions';
 return endpoint.href;
}

async function modelRequestError(response: Response, withTools = false): Promise<Error> {
 // Classify known provider errors without forwarding response bodies or credentials.
 if ([400,403,429].includes(response.status)) {
  const reader=response.body?.getReader();
  const chunk=await reader?.read().catch(()=>undefined);
  await reader?.cancel().catch(()=>{});
  const hint=new TextDecoder().decode(chunk?.value?.subarray(0,8192));
  if(response.status===429 && /credit_balance_exhausted|insufficient_quota/i.test(hint))
   return new Error('账户余额或配额已耗尽（HTTP 429），请检查计费状态');
  if(response.status===403 && /billing/i.test(hint))
   return new Error('此账号的计费方案不支持该模型（HTTP 403），请检查项目结算设置');
  if(response.status===400 && /invalid model id/i.test(hint))
   return new Error('模型 ID 无效（HTTP 400），请使用服务商提供的模型标识');
 } else await response.body?.cancel().catch(() => {});
 switch (response.status) {
  case 402: return new Error('账户余额不足或需付费（HTTP 402），请检查服务商账单');
  case 401: return new Error('认证失败（HTTP 401），请检查 API Key');
  case 403: return new Error('访问被拒绝（HTTP 403），请检查账号和模型权限');
  case 404: return new Error('接口或模型不存在（HTTP 404），请检查 API 地址和模型 ID');
  case 429: return new Error('服务限流或额度不足（HTTP 429），请检查额度或稍后重试');
  default: return new Error(withTools
   ? `带工具的模型请求失败（HTTP ${response.status}），请检查模型的工具调用支持`
   : `API 请求失败（HTTP ${response.status}），请检查地址和模型`);
 }
}


function usesAnthropic(connection: Connection): boolean {
 const url = new URL(connection.baseUrl);
 const path = url.pathname.replace(/\/+$/, '');
 return path.endsWith('/v1/messages') ||
  (url.hostname === 'api.anthropic.com' && ['', '/v1'].includes(path));
}

function requestModel(connection: Connection, key: string, messages: ChatMessage[], stream: boolean, signal: AbortSignal, tools?: ToolDefinition[]) {
 const native = usesAnthropic(connection);
 const endpoint = new URL(native ? connection.baseUrl : chatEndpoint(connection.baseUrl));
 if (native) {
  if (!key) throw new Error('Anthropic Messages API 需要 API Key');
  const path = endpoint.pathname.replace(/\/+$/, '');
  endpoint.pathname = path.endsWith('/v1/messages') ? path : (path || '/v1') + '/messages';
 }
 if(key && /[^\x21-\x7e]/.test(key))throw new Error('API Key 含空白或非英文符号，请在连接设置中重新粘贴完整密钥');
 const model=endpoint.hostname==='api.openai.com' && /^gpt-6\.2\s+(astra|sol)$/i.test(connection.model)
  ? connection.model.toLowerCase().replace(/\s+/,'-') : connection.model;
 if(endpoint.hostname==='token-plan.maas.qianwenaiapi.com' &&
    /^(wan2\.7-image(-pro)?|wan3\.0-video|qwen-image-3\.0-pro|qwen-audio-3\.0-(tts-plus|asr-flash|realtime-plus)|decision-model-preview)$/i.test(model))
  throw new Error('此模型不支持普通文本对话，请选用聊天模型。媒体生成需配置对应的美术工作台接口。');
 const auth: Record<string,string> = native
  ? {'x-api-key':key,'anthropic-version':'2023-06-01'}
  : key ? {Authorization:`Bearer ${key}`} : {};
 const body = native ? {
  model:connection.model, stream, max_tokens:8192,
  system:messages.filter(message=>message.role==='system').map(message=>message.content).join('\n\n'),
  messages:anthropicMessages(messages),
  ...(tools?.length ? {tools:tools.map(({function:tool})=>({name:tool.name,description:tool.description,input_schema:tool.parameters}))} : {}),
 } : {
  model,messages,stream,...reasoningOptions(connection),
  ...(tools ? {tools,tool_choice:'auto'} : {}),
 };
 return fetch(endpoint.href,{method:'POST',redirect:'error',headers:{'Content-Type':'application/json',...auth},body:JSON.stringify(body),signal});
}

function anthropicMessages(messages: ChatMessage[]) {
 const converted: {role:'user'|'assistant';content:object[]}[] = [];
 for (const message of messages) {
  if (message.role==='system') continue;
  const role = message.role==='assistant' ? 'assistant' : 'user';
  const content: object[] = [];
  if (message.role==='tool') {
   content.push({type:'tool_result',tool_use_id:message.tool_call_id,content:message.content??''});
  } else {
   if (typeof message.content==='string' && message.content) content.push({type:'text',text:message.content});
   if (Array.isArray(message.content)) {
    for (const part of message.content) {
     if (part.type==='text') {
      if (part.text) content.push(part);
      continue;
     }
     const image = /^data:(image\/(?:jpeg|png|gif|webp));base64,(.+)$/.exec(part.image_url.url);
     if (!image) throw new Error('Anthropic 图片输入需要受支持的本地图片');
     content.push({type:'image',source:{type:'base64',media_type:image[1],data:image[2]}});
    }
   }
   for (const call of message.tool_calls??[]) {
    content.push({type:'tool_use',id:call.id,name:call.function.name,input:JSON.parse(call.function.arguments)});
   }
  }
  if (!content.length) continue;
  const last = converted.at(-1);
  if (last?.role===role) last.content.push(...content);
  else converted.push({role,content});
 }
 return converted;
}

function anthropicChoice(data: any) {
 if (!Array.isArray(data.content)) return undefined;
 return {
  finish_reason:data.stop_reason==='max_tokens'?'length':data.stop_reason,
  message:{
   content:data.content.filter((block:any)=>block?.type==='text'&&typeof block.text==='string').map((block:any)=>block.text).join(''),
   tool_calls:data.content.filter((block:any)=>block?.type==='tool_use').map((block:any)=>({
    id:block.id,type:'function',function:{name:block.name,arguments:JSON.stringify(block.input)},
   })),
   images:undefined,
  },
 };
}

function readUsage(usage: any, native: boolean): Usage|undefined {
 if (!usage) return undefined;
 return native ? {input:usage.input_tokens??0,output:usage.output_tokens??0}
  : {input:usage.prompt_tokens??0,output:usage.completion_tokens??0};
}
