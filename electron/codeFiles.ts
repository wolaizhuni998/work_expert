import type {Attachment} from './attachments.js';

const extensions = new Map(Object.entries({
 javascript:'js',typescript:'ts',python:'py',rust:'rs',csharp:'cs','c#':'cs','c++':'cpp',
 bash:'sh',shell:'sh',powershell:'ps1',kotlin:'kt',gdscript:'gd',markdown:'md',yaml:'yml'
}));

// Fenced output is a draft. Only explicit workspace tool calls may mutate a project.
export function codeFiles(text:string, existing:Attachment[]=[]){
 const files:Attachment[]=[];
 const targets=new Map<Attachment,string>();
 const names=new Set(existing.map(a=>a.name.toLowerCase()));
 const body=text.replace(/^[ \t]*(\x60{3}|~~~)([^\n]*)\n([\s\S]*?)^[ \t]*\1[ \t]*\r?$/gm,(block,_,header:string,data:string)=>{
  if(!data.trim())return '';
  const lang=header.trim().split(/\s/)[0].toLowerCase();
  const ext=extensions.get(lang)??(/^[a-z0-9]{1,12}$/.test(lang)?lang:'txt');
  const path=header.match(/(?:^|\s)(?:(?:file|path|filename)=)?["']?([^\s"'<>:|?*]+\.[\w-]+)["']?\s*$/i)?.[1];
  const base=path?.split(/[\\/]/).pop()||'snippet-'+(files.length+1)+'.'+ext;
  let name=base;
  for(let i=2;names.has(name.toLowerCase());i++)name=i+'-'+base;
  names.add(name.toLowerCase());
  const file={name,mime:'text/plain',data};
  files.push(file);
  if(path && /(?:^|\s)(?:file|path|filename)=/i.test(header))targets.set(file,path);
  return '';
 }).trim();
 return {body,files,targets};
}
