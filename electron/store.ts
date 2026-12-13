import {recordProgress} from './progress.js'
import {DatabaseSync} from 'node:sqlite';
import {initialState,type State} from './domain.js';
import {emptyExtensions} from './capability-types.js';
export class Store {
 db:DatabaseSync; state:State;
 constructor(path:string){
  this.db=new DatabaseSync(path);this.db.exec('PRAGMA journal_mode=WAL; PRAGMA busy_timeout=5000; CREATE TABLE IF NOT EXISTS app_state (id INTEGER PRIMARY KEY CHECK(id=1), version INTEGER NOT NULL, data TEXT NOT NULL); CREATE TABLE IF NOT EXISTS secrets (id TEXT PRIMARY KEY, encrypted BLOB NOT NULL);');
  const row=this.db.prepare('SELECT version,data FROM app_state WHERE id=1').get() as {version:number;data:string}|undefined;
  if(row&&row.version!==1)throw new Error('数据版本不受支持，请使用匹配版本的应用');
  this.state=row?{...emptyExtensions(),...JSON.parse(row.data)}:initialState();
  this.recoverInterrupted();
  this.save();
 }
 private recoverInterrupted(){
  for(const server of this.state.mcpServers)server.status='idle';
  for(const a of this.state.toolActivities)if(a.status==='pending'||a.status==='running'){a.status='cancelled';a.result='应用中断；未自动重放工具调用';}
  for(const r of this.state.runs)if(r.status==='running'){r.status='interrupted';r.phase='应用中断，可重新发起讨论';}
  for(const m of this.state.messages)if(m.status==='streaming')m.status='partial';
 }
 backup(){return JSON.stringify({type:'ai-office-backup',version:1,createdAt:new Date().toISOString(),state:this.state},null,2);}
 restore(raw:string){
  const backup=JSON.parse(raw);
  if(backup?.type!=='ai-office-backup'||backup.version!==1)throw new Error('备份格式或版本不受支持');
  const next={...emptyExtensions(),...backup.state} as State;
  const defaults=initialState();
  for(const [key,value] of Object.entries(defaults)){
   const item=Object.prototype.hasOwnProperty.call(next,key)?next[key as keyof State]:undefined;
   if(Array.isArray(value)?!Array.isArray(item)||item.some(entry=>!entry||typeof entry!=='object'):
    typeof item!==typeof value||item===null||Array.isArray(item))throw new Error('备份缺少有效数据：'+key);
  }
  for(const connection of next.connections)connection.hasKey=typeof connection.id==='string'&&!!this.secret(connection.id);
  for(const server of next.mcpServers){
   server.enabled=false;
   server.hasSecret=typeof server.id==='string'&&!!this.secret('mcp:'+server.id);
  }
  const previous=this.state;
  this.state=next;
  try{this.recoverInterrupted();this.save();}catch(error){this.state=previous;throw error;}
 }
 save(){
  const latest=this.state.runs.at(-1)
  if(latest)recordProgress(this.state,latest)
  for(const run of this.state.runs){
   if(run!==latest&&run.timeline&&run.status==='interrupted'&&!run.timeline.some(event=>event.key==='end'))recordProgress(this.state,run)
  }
  this.state.revision++;this.db.prepare('INSERT INTO app_state VALUES(1,1,?) ON CONFLICT(id) DO UPDATE SET data=excluded.data').run(JSON.stringify(this.state));}
 secret(id:string){const row=this.db.prepare('SELECT encrypted FROM secrets WHERE id=?').get(id) as {encrypted:Uint8Array}|undefined;return row?Buffer.from(row.encrypted):undefined;}
 setSecret(id:string,value:Buffer){this.db.prepare('INSERT INTO secrets VALUES(?,?) ON CONFLICT(id) DO UPDATE SET encrypted=excluded.encrypted').run(id,value);}
 close(){this.save();this.db.close();}
}
