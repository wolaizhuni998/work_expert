import {dialog,safeStorage,shell} from 'electron'
import {writeFile} from 'node:fs/promises'
import type {Store} from './store.js'
import {randomUUID} from 'node:crypto'
import {inspectGlb,sceneSize,produce,productionKinds,blenderVersion,exportTerrain} from './blender.js'
import {build} from './localArt.js'
function verificationText(result?:{ok:boolean;detail:string}){
 return result?' · '+(result.ok?'回读通过':'验收失败')+' · '+result.detail:''
}
export function studio(store:Store,key:(id:string)=>Promise<string>){
 const db=store.db
 db.exec('CREATE TABLE IF NOT EXISTS art(id TEXT PRIMARY KEY, project TEXT, data TEXT)')
 const rows=(project:string)=>db.prepare('SELECT data FROM art WHERE project=? ORDER BY rowid DESC').all(project).map((r:any)=>JSON.parse(r.data))
 const put=(project:string,item:any)=>db.prepare('INSERT OR REPLACE INTO art VALUES(?,?,?)').run(item.id,project,JSON.stringify(item))
 function endpoint(raw:string){
  const u=new URL(raw)
  if(u.username||u.password||!(u.protocol==='https:'||u.protocol==='http:'&&['localhost','127.0.0.1'].includes(u.hostname)))throw Error('请使用 HTTPS 或本机接口')
  return u
 }
 return async(action:string,p:any,signal?:AbortSignal)=>{
  const project=p.projectId,k=p.kind,id='art:'+project+':'+k
  if(!store.state.projects.some(x=>x.id===project))throw Error('项目不存在')
  if(action==='art.generate'&&productionKinds.includes(k)){
   const {duration=2,rate=2,color='#ffac42',parts=[]}=p
   const files=await produce(k,{duration,rate,color,parts},signal)
   const verification=files.glb?await inspectGlb(files.glb,k,sceneSize(parts),signal):undefined
   signal?.throwIfAborted()
   const item={id:randomUUID(),kind:k,verification,prompt:String(p.prompt||k).slice(0,120),time:Date.now(),files,formats:Object.keys(files),settings:{duration,rate,color,parts}}
   put(project,item)
   return '已生成 '+item.formats.join(' / ')+' · '+item.id+verificationText(verification)
  }
  if(action==='art.list'){
   return db.prepare("SELECT json_remove(data,'$.blob','$.files','$.token') AS metadata FROM art WHERE project=? ORDER BY rowid DESC").all(project).map((row:any)=>JSON.parse(row.metadata))
  }
  const all=rows(project),cfg=all.find(x=>x.id===id)

  if(action==='art.generate'&&['本地模型','本地角色','本地图形'].includes(k)){
   build(k,p.parts)
   if(JSON.stringify(p.parts).length>100000)throw Error('部件数据过大')
   const item={id:randomUUID(),kind:k,parts:p.parts,prompt:String(p.prompt||k).slice(0,120),time:Date.now()}
   put(project,item)
   return '本地作品已存入美术资产库 '+item.id
  }
  if(action==='art.blender.version')return blenderVersion()
  if(action==='art.generate'&&k==='地形编辑器'){
   const files=await exportTerrain(p.terrain,signal)
   const verification=await inspectGlb(files.glb,k,[p.terrain.size,0,p.terrain.size],signal)
   signal?.throwIfAborted()
   const item={id:randomUUID(),kind:k,verification,terrain:p.terrain,files,prompt:String(p.prompt||'地形').slice(0,120),time:Date.now()}
   put(project,item)
   return 'Blender 地形已保存 '+item.id+verificationText(verification)
  }
  if(action==='art.save'){
   endpoint(p.url)
   const token=p.key?randomUUID():cfg?.url===p.url?cfg.token:undefined
   if(p.key)store.setSecret(token,await safeStorage.encryptStringAsync(p.key))
   JSON.parse(p.body||'{}')
   put(project,{id,kind:k,url:p.url,model:p.model,body:p.body,poll:p.poll,path:p.path,token,ai:!!p.ai,config:true});return
  }
  const asset=all.find(x=>!x.config&&x.id===p.id)
  if(action==='art.open'&&asset){
   if(asset.files){
    const ext=asset.formats?.includes(p.format)?p.format:p.format==='glb'?'glb':'blend'
    const d=await dialog.showSaveDialog({defaultPath:'asset.'+ext})
    if(d.filePath)await writeFile(d.filePath,Buffer.from(asset.files[ext],'base64'))
    return
   }
   if(asset.parts){
    const {ext,file}=build(asset.kind,asset.parts)
    const d=await dialog.showSaveDialog({defaultPath:'asset.'+ext})
    if(d.filePath)await writeFile(d.filePath,file)
    return
   }
   if(asset.blob){const d=await dialog.showSaveDialog({defaultPath:'image.png'});if(d.filePath)await writeFile(d.filePath,Buffer.from(asset.blob,'base64'))}
   else await shell.openExternal(endpoint(asset.url).href)
   return
  }
  if(action==='art.preview'&&asset?.formats){
   for(const [ext,mime] of Object.entries({webm:'video/webm',wav:'audio/wav',png:'image/png'})){
    if(asset.files[ext])return 'data:'+mime+';base64,'+asset.files[ext]
   }
   return ''
  }
  if(action==='art.preview')return asset?.blob?'data:image/png;base64,'+asset.blob:''
  if(!cfg||signal&&!cfg.ai)throw Error('请配置并启用该美术接口')
  const prompt=String(p.prompt||'').trim(),source=String(p.source||'')
  if(!prompt)throw Error('请填写制作要求')
  const body={...JSON.parse(cfg.body||'{}'),...(cfg.model?{model:cfg.model}:{}),prompt,...(source?{source}:{})}
  const base=endpoint(cfg.url)
  if(signal&&(await dialog.showMessageBox({type:'question',message:'允许制作'+k+'？可能产生费用',detail:base.origin+'\n'+JSON.stringify(body),buttons:['取消','发送'],cancelId:0,defaultId:0})).response!==1)throw Error('用户取消制作')
  const secret=cfg.token?await key(cfg.token):''
  const abort=AbortSignal.any([AbortSignal.timeout(600000),...(signal?[signal]:[])])
  let url=base
  for(let i=0;i<120;i++){
   if(url.origin!==base.origin)throw Error('查询地址必须同源')
   const r=await fetch(url,{redirect:'error',signal:abort,method:i?'GET':'POST',headers:{'Content-Type':'application/json',...(secret?{Authorization:'Bearer '+secret}:{})},body:i?undefined:JSON.stringify(body)})
   if(!r.ok)throw Error('美术接口 HTTP '+r.status)
   const j:any=await r.json(),d=j.data??j
   if(['failed','error','cancelled','canceled'].includes(d.status))throw Error('生成任务失败')
   const link=cfg.path?cfg.path.split('.').reduce((v:any,f:string)=>v?.[f],j):d[0]?.url??d.url??d.output?.model??d.output?.url
   const blob=d[0]?.b64_json
   if(link||blob){
    const item={id:randomUUID(),kind:k,prompt,url:blob?'':endpoint(link).href,blob,time:Date.now()}
    put(project,item);return '已保存至美术资产 '+item.id+' '+item.url
   }
   const task=d.task_id??d.id
   if(!i){if(!task||!cfg.poll)throw Error('未找到结果，请检查返回路径或异步查询地址');url=new URL(cfg.poll.replace('{id}',encodeURIComponent(task)),base)}
   await new Promise(resolve=>setTimeout(resolve,4000))
  }
  throw Error('等待超时，请到服务商检查任务后再决定是否重试')
 }
}
