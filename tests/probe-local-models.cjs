const {app,safeStorage}=require('electron');
const {DatabaseSync}=require('node:sqlite');
const {join}=require('node:path');
app.setPath('userData',join(app.getPath('appData'),'AI Office'));app.whenReady().then(async()=>{
 const db=new DatabaseSync(join(app.getPath('appData'),'AI Office','office.sqlite'),{readOnly:true});
 const {connections}=JSON.parse(db.prepare('select data from app_state where id=1').get().data);
 const queue=connections.filter(c=>c.baseUrl?.startsWith('https://tokenhub.tencentmaas.com'));
 async function worker(){while(queue.length){const c=queue.shift();try{
 const encrypted=db.prepare('select encrypted from secrets where id=?').get(c.id).encrypted;
 const key=(await safeStorage.decryptStringAsync(Buffer.from(encrypted))).result;
 const catalog=await fetch('https://tokenhub.tencentmaas.com/v1/models',{headers:{Authorization:'Bearer '+key}});const ids=(await catalog.json()).data?.map(m=>m.id)||[];console.log('matching models',ids.filter(id=>/kimi|^hy4$/i.test(id)));const candidate=c.name.includes('hy4')?'hy4':ids.find(id=>/kimi.*3.*1.*pro/i.test(id))||c.model;const res=await fetch('https://tokenhub.tencentmaas.com/v1'+'/chat/completions',{method:'POST',redirect:'error',headers:{Authorization:'Bearer '+key,'Content-Type':'application/json'},body:JSON.stringify({model:candidate,messages:[{role:'user',content:'Reply only OK.'}],stream:true,max_tokens:1800}),signal:AbortSignal.timeout(40000)});
 const raw=await res.text();let content='',error='',finish='';
 const parts=raw.split(/\r?\n/).filter(l=>l.startsWith('data:')).map(l=>l.slice(5).trim()).filter(l=>l!=='[DONE]');
 for(const p of parts.length?parts:[raw]){try{const d=JSON.parse(p);if(d.error)error=JSON.stringify(d.error);const x=d.choices?.[0];content+=x?.delta?.content||x?.message?.content||'';finish=x?.finish_reason||finish;}catch{}}
 console.log(c.name,res.status,error.replace(/sk-[\w.-]+/g,'[redacted]').slice(0,450)|| (content.trim()?'TEXT '+finish:'NO TEXT '+finish));
 }catch(e){console.log(c.name,e.name,e.message)}}}
 await Promise.all([worker(),worker()]);db.close();app.quit()
}).catch(e=>{console.error(e.message);app.exit(1)})


