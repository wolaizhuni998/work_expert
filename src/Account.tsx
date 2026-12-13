import {useEffect,useState,type FormEvent,type ReactNode} from 'react';

export interface AccountStatus {
 registered:boolean;
 signedIn:boolean;
 profile:{username:string;displayName:string;createdAt:string}|null;
}

async function accountCall(action:string,data?:unknown):Promise<AccountStatus>{
 const result=await window.office.call('account.'+action,data);
 if(!result.ok)throw new Error(result.error);
 return result.data;
}

function AccountForm({register,onAccount}:{register:boolean;onAccount:(next:AccountStatus)=>void}){
 const [busy,setBusy]=useState(false);
 const [error,setError]=useState('');
 async function submit(event:FormEvent<HTMLFormElement>){
  event.preventDefault();
  const form=new FormData(event.currentTarget);
  if(register&&form.get('password')!==form.get('confirmPassword')){
   setError('两次输入的密码不一致');
   return;
  }
  setBusy(true);
  setError('');
  try{onAccount(await accountCall(register?'register':'login',Object.fromEntries(form)));}
  catch(error){setError(error instanceof Error?error.message:'操作失败');}
  finally{setBusy(false);}
 }
 return <form className="account-form" onSubmit={submit}>
  <label>用户名<input name="username" autoComplete="username" required maxLength={32}/></label>
  {register&&<label>昵称<input name="displayName" autoComplete="nickname" required maxLength={40}/></label>}
  <label>密码<input name="password" type="password" autoComplete={register?'new-password':'current-password'} required minLength={register?8:undefined} maxLength={128}/></label>
  {register&&<label>确认密码<input name="confirmPassword" type="password" autoComplete="new-password" required maxLength={128}/></label>}
  {error&&<p role="alert">{error}</p>}
  <button className="primary" type="submit" disabled={busy}>{register?'注册本地账号':'登录'}</button>
 </form>;
}

export function AccountGate({children}:{children:(account:AccountStatus,onAccount:(next:AccountStatus)=>void)=>ReactNode}){
 const [account,setAccount]=useState<AccountStatus>();
 const [error,setError]=useState('');
 useEffect(()=>{void accountCall('status').then(setAccount).catch(e=>setError(e.message));},[]);
 if(!account)return <div className="loading">{error||'正在读取本地账号…'}</div>;
 if(account.registered&&!account.signedIn)return <main className="account-screen"><section className="account-card">
  <h1>登录 AI Office</h1><p>登录此电脑上的工作区。</p><AccountForm register={false} onAccount={setAccount}/>
 </section></main>;
 if(account.signedIn&&account.profile){
  const key='welcome.'+account.profile.username+'.'+account.profile.createdAt
  if(!localStorage.getItem(key))return <main className="account-screen"><section className="account-card">
   <small>AI OFFICE　 /　 初次见面</small>
   <h1>欢迎，{account.profile.displayName}</h1>
   <p>从一个会话开始，邀请伙伴一起讨论或开发。</p>
   <h3>在电脑上创作</h3><p>打开顶部「美术」，调整模型部件或绘制界面。作品保存在当前项目，可以随时继续编辑。</p>
   <p>需要伙伴帮忙时，切换到执行任务，告诉它你想做什么。</p>
   <button className="primary" onClick={()=>{localStorage.setItem(key,'1');setAccount({...account})}}>进入工作区 →</button>
  </section></main>
 }
 return children(account,setAccount);
}

export function AccountCenter({account,onAccount,version,active}:{account:AccountStatus;onAccount:(next:AccountStatus)=>void;version:string;active:boolean}){
 const [notice,setNotice]=useState('');
 const profile=account.profile;
 async function apply(action:string,data?:unknown){
  try{
   onAccount(await accountCall(action,data));
   setNotice('个人资料已保存');
  }catch(error){setNotice(error instanceof Error?error.message:'操作失败');}
 }
 return <section className="account-card">
  {profile?<><h2>{profile.displayName}</h2><p>用户名 {profile.username} · 本地账号</p>
   <form className="account-form" onSubmit={e=>{e.preventDefault();void apply('profile',{displayName:new FormData(e.currentTarget).get('displayName')});}}>
    <label>昵称<input name="displayName" defaultValue={profile.displayName} required maxLength={40}/></label>
    <button type="submit">保存资料</button>
   </form>
   <p>注册于 {new Date(profile.createdAt).toLocaleDateString('zh-CN')}</p>
   <button disabled={active} onClick={()=>void apply('logout')}>退出登录</button>
   {notice&&<p role="status">{notice}</p>}
  </>:<><h2>创建本地账号</h2><p>注册后，此工作区会在每次打开时要求登录，已有聊天和项目会保留。</p><AccountForm register onAccount={onAccount}/></>}
  <p>AI Office {version}</p>
 </section>;
}
