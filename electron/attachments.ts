export interface Attachment {
 name:string;
 mime:string;
 data:string;
}

const imageMimes=new Set(['image/png','image/jpeg','image/webp','image/gif']);
const base64=/^[A-Za-z0-9+/]+={0,2}$/;

export function validateAttachments(input:unknown):Attachment[]{
 if(input===undefined)return [];
 if(!Array.isArray(input)||input.length>3)throw new Error('每条消息最多附加 3 个文件');
 let total=0;
 return input.map(item=>{
  if(!item||typeof item.name!=='string'||!item.name.trim()||item.name.length>150||typeof item.data!=='string')throw new Error('附件格式无效');
  const {name,mime,data}=item;
  total+=data.length;
  if(total>4_000_000)throw new Error('附件总大小超过限制');
  if(imageMimes.has(mime)){
   if(!base64.test(data)||data.length%4)throw new Error('图片附件格式无效');
   return {name,mime,data};
  }
  if(mime==='text/plain'&&data.length<=30_000)return {name,mime,data};
  throw new Error('仅支持 PNG、JPEG、WEBP、GIF 和 UTF-8 文本文件');
 });
}

export function extractOutput(content:unknown,images:unknown):{text:string;attachments:Attachment[]}{
 const parts=Array.isArray(content)?content:[];
 const text=typeof content==='string'?content:parts.map(part=>typeof part?.text==='string'?part.text:'').join('');
 const attachments:Attachment[]=[];
 const candidates=[...parts,...(Array.isArray(images)?images:[])];
 for(const part of candidates){
  const url=part?.image_url?.url??part?.image_url;
  if(typeof url!=='string'||url.length>4_000_050)continue;
  const match=/^data:(image\/(?:png|jpeg|webp|gif));base64,([A-Za-z0-9+/]+={0,2})$/.exec(url);
  if(match&&match[2].length%4===0){
   attachments.push({name:'图片.'+match[1].split('/')[1],mime:match[1],data:match[2]});
  }else if(url.length<=2500){
   try{const remote=new URL(url);if(remote.protocol==='https:'&&!remote.username&&!remote.password)attachments.push({name:'查看图片',mime:'image/remote',data:remote.href});}catch{}
  }
  if(attachments.length>=3)break;
 }
 return {text,attachments};
}
