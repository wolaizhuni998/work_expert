import test from 'node:test'
import assert from 'node:assert/strict'
import {registerHooks} from 'node:module'
import {DatabaseSync} from 'node:sqlite'
test('studio isolates projects, gates AI and saves generated images',async t=>{
 const hook=registerHooks({resolve(s,c,next){return s==='electron'?{shortCircuit:true,url:'data:text/javascript,export const dialog={showMessageBox:async()=>({response:1})},safeStorage={},shell={}'}:next(s,c)}})
 t.after(()=>hook.deregister())
 const {studio}=await import('../dist-main/art.js')
 const db=new DatabaseSync(':memory:')
 t.after(()=>db.close())
 const call=studio({db,state:{projects:[{id:'a'},{id:'b'}]}},async()=>'')
 const p={projectId:'a',kind:'图片',url:'https://example.org/create',prompt:'tree'}
 const signal=new AbortController().signal
 await call('art.save',p)
 await assert.rejects(call('art.generate',p,signal))
 await call('art.save',{...p,ai:true})
 t.mock.method(globalThis,'fetch',async()=>Response.json({data:[{b64_json:'YWJj'}]}))
 await call('art.generate',p,signal)
 const [asset]=await call('art.list',p)
 assert.equal(asset.prompt,'tree')
 assert.equal(await call('art.preview',{...p,id:asset.id}),'data:image/png;base64,YWJj')
 assert.deepEqual(await call('art.list',{projectId:'b'}),[])
})

test('offline mesh and escaped vector export',async()=>{
 const {build,tree,badge}=await import('../dist-main/localArt.js')
 const model=build('本地模型',tree)
 assert.equal(model.faces.length,45)
 assert.match(model.file,/^v /)
 assert.match(build('本地图形',[...badge,{shape:'text',text:'<script>'}]).file,/&lt;script&gt;/)
 assert.throws(()=>build('本地模型',[{shape:'box',w:-1}]))
})
