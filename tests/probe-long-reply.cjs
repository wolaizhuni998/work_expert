const {app,safeStorage}=require('electron');
const {DatabaseSync}=require('node:sqlite');
const {join}=require('node:path');
app.setPath('userData',join(app.getPath('appData'),'AI Office'));
app.whenReady().then(async()=>{
 const db=new DatabaseSync(join(app.getPath('userData'),'office.sqlite'),{readOnly:true});
 const {connections}=JSON.parse(db.prepare('select data from app_state').get().data);
 const {generate}=await import('../dist-main/provider.js');
 for(const model of ['glm-5.3','hy4']){
 const c=connections.find(c=>c.model===model);
 if(!c){console.log(model,'missing');continue}
 const encrypted=db.prepare('select encrypted from secrets where id=?').get(c.id).encrypted;
 const key=(await safeStorage.decryptStringAsync(Buffer.from(encrypted))).result;
 let text='';
 try{await generate(c,key,[{role:'user',content:'为一个零基础编程闯关桌面应用拟定具体开发方案。按产品目标、功能架构、四名开发成员的分工、验收标准详细输出，至少400中文字。'}],AbortSignal.timeout(65000),t=>text+=t);console.log(model,'完成',text.length)}catch(e){console.log(model,e.message,text.length)}
 }
 db.close();app.quit()
}).catch(e=>{console.error(e.message);app.exit(1)})
