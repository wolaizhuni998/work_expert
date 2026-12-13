export interface KnowledgeDocument {id:string;name:string;text:string;createdAt:string}
export interface MemoryItem {expiresAt?:string;sourceRunId?:string;id:string;text:string;createdAt:string}
interface Source {source?:{id:string;createdAt:string;expiresAt?:string};label:string;text:string}

function terms(text:string){
 const normalized=text.toLowerCase();
 const tokens=normalized.match(/[a-z0-9_]{2,}|[\u3400-\u9fff]+/g)??[];
 return new Set(tokens.flatMap(token=>/^[\u3400-\u9fff]+$/.test(token)&&token.length>1
  ? Array.from({length:token.length-1},(_,i)=>token.slice(i,i+2))
  : [token]));
}

export interface KnowledgeExcerpt {sourceId?:string;createdAt?:string;expiresAt?:string;label:string;chunk:string}

export function retrieveExcerpts(query:string,sources:Source[]): KnowledgeExcerpt[] {
 const wanted=terms(query.slice(0,8000));
 if(!wanted.size)return [];
 return sources.flatMap(({label,text,source})=>{
  const chunks:string[]=[];
  for(let offset=0;offset<text.length;offset+=650)chunks.push(text.slice(offset,offset+800));
  return chunks.map(chunk=>{
   const body=terms(chunk);
   const title=terms(label);
   let score=0;
   for(const token of wanted)score+=Number(body.has(token))+2*Number(title.has(token));
   return {label,chunk,score,source};
  });
 }).filter(item=>item.score>0).sort((a,b)=>b.score-a.score).slice(0,5)
 .map(({label,chunk,source})=>source?.createdAt
  ? {label,chunk,sourceId:source.id,createdAt:source.createdAt,...(source.expiresAt?{expiresAt:source.expiresAt}:{})}
  : {label,chunk});
}

export function formatExcerpts(excerpts: KnowledgeExcerpt[]): string {
 return excerpts.map(({label,chunk})=>'['+label+']\n'+chunk).join('\n\n');
}

export function retrieveContext(query:string,sources:Source[]): string {
 return formatExcerpts(retrieveExcerpts(query,sources));
}
