import type {Attachment} from '../electron/attachments';
import {AccountGate,AccountCenter,type AccountStatus} from './Account';
import {rolePresets} from './rolePresets';
import React,{useState,useEffect,useRef} from 'react';
import {createRoot} from 'react-dom/client';
import {MessageSquare,LayoutGrid,Users,Plug,Plus,ArrowUp,Check,Square,MoreHorizontal,ArrowRight,FileText,CheckCircle2,Download,X,Settings2,Activity,Sparkles,Search,Workflow,Smile,AtSign,ChevronRight,Coffee,ArrowLeft,Play,CodeXml,Lightbulb,PenLine,ListChecks,Headphones,Film,PanelsTopLeft,Box,Radio} from 'lucide-react';
import type {State,Agent,Connection,Task,Project} from '../electron/domain';
import {workflows,workflowGroups,type WorkflowKey} from '../electron/workflows';
import './style.css';
import './social.css';
import {CapabilityCenter,GrantEditor,ToolActivities,CapModal} from './Capabilities';
declare global {interface Window {office:{call:(action:string,payload?:unknown)=>Promise<{ok:boolean;data:any;error?:string}>;subscribe:(cb:()=>void)=>()=>void}}}
type Snapshot=State&{activeRunId:string|null;dataPath:string;appVersion:string};
type View='account'|'outcomes'|'capabilities'|'chat'|'flows'|'tasks'|'decisions'|'agents'|'connections'|'usage';
type Modal={type:'project'}|{type:'agent';agent?:Agent}|{type:'connection';connection?:Connection}|{type:'members'}|{type:'task';task?:Task;artifact?:string};
const labels:Record<View,string>={account:'个人中心',outcomes:'成果',capabilities:'能力中心',chat:'聊天',flows:'工作流',tasks:'任务看板',decisions:'团队决策',agents:'AI 伙伴',connections:'模型连接',usage:'设置与用量'};
function App({account,onAccount}:{account:AccountStatus;onAccount:(next:AccountStatus)=>void}){
 const [state,setState]=useState<Snapshot>(),[projectId,setProjectId]=useState(''),[view,setView]=useState<View>('chat'),[modal,setModal]=useState<Modal>(),[error,setError]=useState(''),[notice,setNotice]=useState(''),[text,setText]=useState(''),[mode,setMode]=useState('chat'),[memberId,setMemberId]=useState(''),[limit,setLimit]=useState(24),[busy,setBusy]=useState(false),[right,setRight]=useState(false),[query,setQuery]=useState(''),[filter,setFilter]=useState('all'),[workflowKey,setWorkflowKey]=useState<WorkflowKey>('brainstorm'),[emojiOpen,setEmojiOpen]=useState(false);
 const [grant,setGrant]=useState<{agentId:string;local?:boolean}>(),[rolePicker,setRolePicker]=useState(false);
 const end=useRef<HTMLDivElement>(null),nearBottom=useRef(true),input=useRef<HTMLTextAreaElement>(null),drafts=useRef<Record<string,string>>({});
 async function call(action:string,payload?:unknown){const result=await window.office.call(action,payload);if(!result.ok)throw new Error(result.error);return result.data;}
 async function refresh(){try{const s=await call('snapshot');setState(old=>!old||s.revision>=old.revision?s:old);setProjectId(old=>old||s.projects[0]?.id||'');}catch(e){setError(String(e));}}
 useEffect(()=>{void refresh();return window.office.subscribe(()=>void refresh());},[]);
 useEffect(()=>{if(nearBottom.current)end.current?.scrollIntoView({behavior:'instant'});},[state?.revision,view,projectId]);
 useEffect(()=>{if(notice){const timer=setTimeout(()=>setNotice(''),4000);return()=>clearTimeout(timer);}},[notice]);
 const [workspaceListing,setWorkspaceListing]=useState<{projectId:string;root:string;files:string[]}>();
 const [roundSelection,setRoundSelection]=useState<{projectId:string;ids:string[]}>();
 const [workspaceQuery,setWorkspaceQuery]=useState('');
 const [runTask,setRunTask]=useState<{projectId:string;taskId:string}>();
 const [attachments,setAttachments]=useState<Attachment[]>([]);
 async function addAttachments(files:FileList|null,conversation:string){
  if(!files?.length)return;
  if(attachments.length+files.length>3){setError('每条消息最多附加 3 个文件');return;}
  try{
   const next=await Promise.all(Array.from(files,async file=>{
    if(['image/png','image/jpeg','image/webp','image/gif'].includes(file.type)){
     if(file.size>3_000_000)throw new Error('图片最大约 3 MB');
     const data=await new Promise<string>((resolve,reject)=>{
      const reader=new FileReader();
      reader.onload=()=>resolve(String(reader.result).split(',')[1]);
      reader.onerror=()=>reject(new Error('无法读取图片'));
      reader.readAsDataURL(file);
     });
     return {name:file.name,mime:file.type,data};
    }
    if(file.size>30_000||!/(^text\/|\.(txt|md|csv|json|log|ya?ml|xml|html|css|js|ts|py|sql)$)/i.test(file.type+' '+file.name))throw new Error('请选择支持的图片或 30 KB 以内的文本文件');
    const data=new TextDecoder('utf-8',{fatal:true}).decode(await file.arrayBuffer());
    return {name:file.name,mime:'text/plain',data};
   }));
   if(conversation!==currentConversation.current)return;
   const combined=[...attachments,...next];
   if(combined.reduce((size,item)=>size+item.data.length,0)>4_000_000)throw new Error('附件总大小超过限制');
   setAttachments(combined);
   setError('');
  }catch(error){setError(error instanceof Error?error.message:'无法读取附件');}
 }
 const currentConversation=useRef(projectId);
 currentConversation.current=projectId;
 const [connectionTests, setConnectionTests] = useState<Record<string, {pending:boolean; message:string; failed?:boolean}>>({});
 async function testConnection(id: string) {
  setConnectionTests(previous => ({...previous, [id]:{pending:true, message:'正在发送文本测试请求…'}}));
  try {
   const message = await call('connection.test', {id});
   setConnectionTests(previous => ({...previous, [id]:{pending:false, message}}));
   await refresh();
  } catch (error) {
   setConnectionTests(previous => ({...previous, [id]:{pending:false, message:error instanceof Error ? error.message : '连接测试失败', failed:true}}));
  }
 }
 async function act(action:string,payload?:unknown){setError('');try{const result=await call(action,payload);await refresh();return result;}catch(e){setError(e instanceof Error?e.message:String(e));throw e;}}
 const project=state?.projects.find(p=>p.id===projectId),members=state?.agents.filter(a=>state.members[projectId]?.includes(a.id))??[],run=state?.runs.filter(r=>r.projectId===projectId).at(-1),active=!!state?.activeRunId;
 const decisions=state?.decisions.filter(d=>d.projectId===projectId)??[],tasks=state?.tasks.filter(t=>t.projectId===projectId)??[],messages=state?.messages.filter(m=>m.projectId===projectId)??[];
 const flow=workflows[workflowKey],isDm=project?.kind==='dm';
 function chooseConversation(id:string){setAttachments([]);drafts.current[projectId]=text;setText(drafts.current[id]??'');setProjectId(id);setView('chat');setMode('chat');setMemberId('');setRoundSelection(undefined);setEmojiOpen(false);nearBottom.current=true;}
 async function openDm(agent:Agent){try{const id=await act('conversation.dm',{agentId:agent.id});chooseConversation(id);}catch{}}
 async function send(){if((!text.trim()&&!attachments.length)||busy||active)return;setBusy(true);try{await act('run.start',{projectId,topic:text.trim()?text:'请查看附件。',attachments,mode:mode==='chat'&&isDm?'direct':mode,workflowKey,memberId:memberId||members[0]?.id,participantIds:!isDm&&mode!=='direct'&&roundSelection?.projectId===projectId?roundSelection.ids:undefined,taskId:runTask?.projectId===projectId?runTask.taskId:undefined,maxCalls:limit});setText('');setAttachments([]);setRoundSelection(undefined);drafts.current[projectId]='';nearBottom.current=true;}catch{}finally{setBusy(false);}}
 function useFlow(key:WorkflowKey){setWorkflowKey(key);setMode('roundtable');setView('chat');setTimeout(()=>input.current?.focus(),0);}
 if(!state)return <div className="loading"><div className="brand-mark">a<span>i</span></div><p>{error||'正在打开你的 AI 空间…'}</p></div>;
 const rail=(key:View,Icon:typeof MessageSquare)=><button title={labels[key]} aria-label={labels[key]} className={`rail-button ${view===key?'selected':''}`} onClick={()=>setView(key)}><Icon size={22}/><span>{labels[key]}</span></button>;
 function portrait(p:Project,small=false){const people=state!.agents.filter(a=>state!.members[p.id]?.includes(a.id));return p.kind==='dm'?<div className={`chat-portrait solo ${small?'mini':''}`} style={{background:people[0]?.color??'#60867a'}}>{people[0]?.name[0]??'AI'}</div>:<div className={`chat-portrait mosaic ${small?'mini':''}`}>{people.slice(0,4).map(a=><span key={a.id} style={{background:a.color}}>{a.name[0]}</span>)}</div>;}
 const conversations=[...state.projects].filter(p=>(filter==='all'||(filter==='dm'?p.kind==='dm':p.kind!=='dm'))&&(p.name.toLowerCase().includes(query.toLowerCase())||state.messages.some(m=>m.projectId===p.id&&m.text.toLowerCase().includes(query.toLowerCase())))).sort((a,b)=>(state.messages.findLast(m=>m.projectId===b.id)?.createdAt??b.createdAt).localeCompare(state.messages.findLast(m=>m.projectId===a.id)?.createdAt??a.createdAt));
 return <div className="app social-app">
  <nav className="rail"><div className="rail-main">{rail('chat',MessageSquare)}{rail('agents',Users)}{rail('flows',Workflow)}<div className="rail-line"/>{rail('connections',Plug)}{rail('capabilities',Settings2)}</div><div className="rail-bottom">{rail('usage',Settings2)}<button className="rail-profile" title="个人中心" aria-label="个人中心" onClick={()=>setView('account')}>{account.profile?.displayName.slice(0,1)??'我'}</button></div></nav>
  <aside className="conversation-sidebar"><div className="conversation-heading"><div><h1>消息</h1></div><button className="new-chat-button" aria-label="新建群聊" title="新建群聊" onClick={()=>setModal({type:'project'})}><Plus size={21}/></button></div><label className="chat-search"><Search size={16}/><input aria-label="搜索聊天" placeholder="搜索聊天或消息" value={query} onChange={e=>setQuery(e.target.value)}/>{query&&<button aria-label="清除搜索" onClick={()=>setQuery('')}><X size={13}/></button>}</label><div className="chat-filters">{[['all','全部'],['group','群聊'],['dm','私聊']].map(([key,label])=><button key={key} className={filter===key?'active':''} onClick={()=>setFilter(key)}>{label}</button>)}</div><div className="conversation-list">{conversations.map(p=>{const last=state.messages.findLast(m=>m.projectId===p.id),working=state.runs.some(r=>r.projectId===p.id&&r.id===state.activeRunId);return <button className={`conversation-item ${p.id===projectId?'current':''}`} key={p.id} onClick={()=>chooseConversation(p.id)}>{portrait(p)}<div className="conversation-copy"><div><strong title={p.name}>{p.name}</strong><time>{last?new Date(last.createdAt).toLocaleTimeString('zh-CN',{hour:'2-digit',minute:'2-digit'}):''}</time></div><p>{working?'正在回复…':last?`${last.name}：${last.text.replace(/\n/g,' ')}`:'暂无消息'}</p></div></button>;})}{!conversations.length&&<div className="no-conversations">没有找到聊天<br/><button className="text-button" onClick={()=>{setFilter('all');setQuery('');}}>显示全部会话</button></div>}</div><div className="sidebar-discovery"><div className="discovery-icon">✦</div><strong>不止于聊天</strong><p>把一句“要不试试”，<br/>变成一起完成的小事。</p><button onClick={()=>setView('flows')}>发现工作流 <ArrowRight size={14}/></button><span className="discovery-decoration">✧</span></div><div className="sidebar-local"><span className="green-dot"/>本地保存 <span>你的想法，有自己的空间</span></div></aside>
  <section className="main"><header className="social-header"><div className="chat-title"><div><h2>{project?.name}<span>{isDm?'私聊':'群聊'}</span></h2>{!isDm&&<button className="header-members" onClick={()=>setModal({type:'members'})}>{members.length} 位伙伴 <ChevronRight size={12}/></button>}{active&&run?.id===state.activeRunId&&<span className="header-online">正在回复</span>}</div></div><div className="header-actions"><button onClick={()=>setView(view==='outcomes'?'chat':'outcomes')} aria-pressed={view==='outcomes'}>成果</button><button className={`header-flow ${view==='flows'?'active':''}`} aria-pressed={view==='flows'} onClick={()=>setView(view==='flows'?'chat':'flows')}><Workflow size={16}/>工作流</button><button className={`workbench-button ${right?'active':''}`} aria-expanded={right} onClick={()=>setRight(!right)}><LayoutGrid size={16}/>工作台{decisions.some(d=>d.status==='pending')&&<i/>}</button><button className="icon-button" aria-label="导出聊天记录" title="导出聊天记录" onClick={()=>void act('project.export',{projectId}).then(done=>done&&setNotice('聊天记录已导出')).catch(()=>{})}><Download size={18}/></button></div></header>
  {error&&<div className="error" role="alert">{error}<button aria-label="关闭错误" onClick={()=>setError('')}><X size={16}/></button></div>}
  <div className="body"><div className={`content ${view==='chat'?(messages.length?'chat-content':'chat-content new-session'):''}`}>
   {view!=='chat'&&view!=='flows'&&<div className="page-heading"><div><button className="back-chat" onClick={()=>setView('chat')}><ArrowLeft size={14}/>回到聊天</button><h1>{labels[view]}</h1><p>{view==='account'?'管理此电脑上的工作区账号。':view==='outcomes'?'查看当前会话的文件变更、团队结论和验收记录。':view==='capabilities'?'MCP、Skill 与插件，按职责交给不同伙伴。':view==='tasks'?'从对话里生长出来的事，放在这里慢慢完成。':view==='decisions'?'一起聊出的结果，留给你最后拍板。':view==='agents'?null:view==='connections'?'每位伙伴，都可以拥有不同的模型。':'你来决定，这个空间如何运转。'}</p></div>{view==='agents'?<button className="primary" onClick={()=>setModal({type:'agent'})}><Plus size={16}/>添加伙伴</button>:view==='connections'?<button className="primary" onClick={()=>setModal({type:'connection'})}><Plus size={16}/>添加连接</button>:view==='tasks'?<button className="primary" onClick={()=>setModal({type:'task'})}><Plus size={16}/>新建任务</button>:null}</div>}
   {view==='chat'?<><div className="chat-scroll" onScroll={e=>{const el=e.currentTarget;nearBottom.current=el.scrollHeight-el.scrollTop-el.clientHeight<100;}}>
    {!messages.length?<div className="conversation-intro">
 <ul>{members.map(member=><li key={member.id}>
  <span className="intro-avatar" style={{background:member.color}}>{member.name.slice(0,1)}</span>
  <strong>{member.name}</strong>
  <small>{member.role}</small>
 </li>)}</ul>
 {!members.length&&!isDm&&<button onClick={()=>setModal({type:'members'})}>添加群成员</button>}
 </div>:<><div className="date-divider"><span/>会话开始<span/></div>{messages.map(m=>{const mine=!m.agentId;return <article className={`message ${mine?'user-message':''}`} key={m.id}><div className="avatar" style={{background:state.agents.find(a=>a.id===m.agentId)?.color??'#315e51',color:'white'}}>{m.name[0]}</div><div className="message-main"><div className="message-meta"><strong>{m.name}</strong>{!mine&&<span>{m.role}</span>}{m.mock&&<em>模拟</em>}<time>{new Date(m.createdAt).toLocaleTimeString('zh-CN',{hour:'2-digit',minute:'2-digit'})}</time></div><div className={`message-bubble ${m.status==='streaming'?'streaming':''}`}>{m.text?m.text.split(/(```[^\n]*\n[\s\S]*?```)/g).map((part,i)=>part.startsWith('```')&&part.endsWith('```')?<pre className="chat-code" key={i}><code>{part.slice(part.indexOf('\n')+1,-3)}</code></pre>:part):m.attachments?.length?null:<span className="typing-dots"><i/><i/><i/></span>}</div>{!!m.attachments?.length&&<div className="message-attachments">{m.attachments.map((item,index)=><div key={index}>
 {item.mime.startsWith('image/')&&item.mime!=='image/remote'&&<img src={'data:'+item.mime+';base64,'+item.data} alt={item.name}/>}
 <button onClick={()=>void act(item.mime==='image/remote'?'attachment.open':'attachment.save',{messageId:m.id,index}).catch(()=>{})}>{item.mime==='image/remote'?'在浏览器查看图片':'保存 '+item.name}</button>
 </div>)}</div>} {!!m.knowledgeExcerpts?.length && <details className="message-sources">
 <summary>检索来源 · {m.knowledgeExcerpts.length} 段</summary>
 <ul>{m.knowledgeExcerpts.map(({label,chunk},index)=><li key={index}><strong>{label}</strong><p>{chunk}</p></li>)}</ul>
 </details>}<div className="message-footer">{m.status==='partial'?'已保留部分内容':m.status==='failed'?(m.errorKind==='timeout'?'回复超时':'未能回复'):m.status==='streaming'?'正在输入…':''}{m.status==='partial'&&m.error&&<span> · {m.error}</span>}{m.agentId&&m.runId&&(m.status==='partial'||m.status==='failed')&&<button disabled={active} onClick={()=>void act('run.retryMember',{projectId,messageId:m.id,maxCalls:limit}).catch(()=>{})}>重试此成员</button>}{m.agentId&&m.status==='complete'&&<button onClick={()=>setModal({type:'task',artifact:m.text})}><Plus size={12}/>记为待办</button>}</div></div></article>;})}{run&&(run.mode==='roundtable'||run.status==='failed'||run.status==='cancelled'||run.phase.includes('输出上限'))&&<div className={`run-summary ${run.status==='failed'?'failed':''}`}><Workflow size={16}/><div><strong>{run.mode==='roundtable'?workflows[run.workflowKey??'brainstorm'].name:'聊天状态'}</strong><span>{run.phase}{run.error?` · ${run.error}`:''}</span></div>{run.status==='completed'&&run.mode==='roundtable'?<button onClick={()=>setView('decisions')}>查看成果<ArrowRight size={13}/></button>:<small>{run.calls}/{run.maxCalls} 次调用</small>}</div>}</>}
    {run&&project?.workspace&&(()=>{
     const relatedRuns=new Set(run.taskId?state.runs.filter(r=>r.projectId===projectId&&r.taskId===run.taskId).map(r=>r.id):[run.id]);
     const changes=state.toolActivities.filter(a=>relatedRuns.has(a.runId)&&a.projectId===projectId&&a.status==='completed'&&a.change&&!a.change.undone);
     if(!changes.length)return null;
     const files=new Map(changes.map(a=>[a.change!.path.replaceAll('\\','/').toLowerCase(),a]));
     return <section className="delivery-summary" aria-label="本轮交付">
      <h3>{run.taskId?state.tasks.find(t=>t.id===run.taskId)?.title??'任务变更':'本轮交付'}</h3>
      <p>{run.phase} · {files.size} 个已写入文件</p>
      <ul>{[...files.values()].map(a=><li key={a.id}><strong>{a.change!.path}</strong> · {state.agents.find(agent=>agent.id===a.agentId)?.name??'AI'}
       <div>{a.change!.verification?((a.change!.verification.ok?'通过':'失败')+' · '+a.change!.verification.detail):'等待验证'}</div>
      </li>)}</ul>
      <button disabled={active||!changes.some(a=>a.runId===run.id)} onClick={()=>void act('project.workspace.verify',{projectId,runId:run.id}).catch(()=>{})}>验证获批文件</button>
     </section>;
    })()}
    {run?.status==='running'&&run.participants&&<section className="round-progress" aria-label="参与成员进度">{[...run.participants].sort((a,b)=>a.group-b.group).map(p=>{
     const pending=state.toolActivities.some(a=>a.runId===run.id&&a.agentId===p.agentId&&a.status==='pending');
     return <span key={p.agentId}>第 {p.group} 组 · {state.agents.find(a=>a.id===p.agentId)?.name} · {pending?'等审批':run.waitingForReplies?.includes(p.agentId)?'等成员回复':{waiting:'等待',streaming:'生成中',complete:'已完成',skipped:'略过',failed:'失败'}[p.status]}</span>;
    })}</section>}
    {run&&project?.workspace&&!!project.acceptanceChecks?.length&&<section className="delivery-summary" aria-label="项目验收">
     <h3>项目验收</h3>
     <button disabled={active} onClick={()=>void act('project.acceptance.run',{projectId,runId:run.id}).catch(()=>{})}>运行验收清单</button>
     {run.acceptance&&<><p>检查时间 {new Date(run.acceptance.checkedAt).toLocaleString('zh-CN')}</p><ul>{run.acceptance.results.map((result,index)=><li key={index}>{result.ok?'通过':'失败'} · {result.check.path} · {result.detail}</li>)}</ul></>}
    </section>}
    <ToolActivities items={state.toolActivities.filter(a=>a.projectId===projectId)} state={state} act={act}/><div ref={end}/>
   </div><div className="composer-wrap">{mode==='roundtable'&&<div className={`flow-attached ${flow.color}`}><span>{flow.emoji}</span><div><strong>{flow.name}</strong><small>{flow.steps.join(' → ')}</small></div><button aria-label="退出工作流模式" onClick={()=>setMode('chat')}><X size={15}/></button></div>}<div className="composer"><textarea ref={input} aria-label="发送给团队" placeholder={mode==='roundtable'?'输入讨论主题…':isDm?`给 ${members[0]?.name??'伙伴'} 发消息…`:'输入消息…'} value={text} onChange={e=>setText(e.target.value)} onKeyDown={e=>{if(e.key==='Enter'&&!e.shiftKey&&!e.nativeEvent.isComposing){e.preventDefault();void send();}}}/>{!!attachments.length&&<div className="attachment-drafts">{attachments.map((item,index)=><span key={index}>{item.name}<button aria-label={'移除 '+item.name} onClick={()=>setAttachments(items=>items.filter((_,i)=>i!==index))}>×</button></span>)}</div>}
 <div className="compose-bar">
  <button className="add-menu-trigger" aria-label="添加与协作" title="添加与协作" popoverTarget="compose-menu"><Plus size={21}/></button>
  <div id="compose-menu" popover="auto" key={projectId} onClick={event=>{
   const target=event.target as HTMLElement;
   if(target.closest('button,input[type=file]')) event.currentTarget.hidePopover();
  }}>
   <div className="menu-caption">添加</div>
   <label className="attachment-picker" title="添加图片或文本文件"><Plus size={17}/>添加图片或文件<input type="file" multiple aria-label="添加图片或文件" accept="image/png,image/jpeg,image/webp,image/gif,text/*,.md,.json,.log,.yaml,.yml,.js,.ts,.py" disabled={active||busy} onChange={e=>{void addAttachments(e.currentTarget.files,projectId);e.currentTarget.value='';}}/></label>
   <div className="menu-caption">项目与协作</div>
   <div className="composer-context">{project?.workspace&&state.tasks.some(t=>t.projectId===projectId)&&<select className="task-link-picker" aria-label="关联任务" value={runTask?.projectId===projectId?runTask.taskId:''} onChange={e=>setRunTask({projectId,taskId:e.target.value})}><option value="">关联任务</option>{state.tasks.filter(t=>t.projectId===projectId).map(t=><option key={t.id} value={t.id}>{t.title}</option>)}</select>}{!isDm&&mode!=='direct'&&<details className="round-picker"><summary>本轮成员{roundSelection?.projectId===projectId?`（${roundSelection.ids.length}）`:''}</summary><div>{members.map(agent=>{
      const selected=roundSelection?.projectId===projectId?roundSelection.ids:members.map(a=>a.id);
      return <label key={agent.id}><input type="checkbox" checked={selected.includes(agent.id)} disabled={active} onChange={e=>setRoundSelection({projectId,ids:e.target.checked?[...selected,agent.id]:selected.filter(id=>id!==agent.id)})}/>{agent.name}</label>;
     })}</div></details>}<button className="composer-workspace" aria-label={project?.workspace?'更换项目目录':'选择项目目录'} title={project?.workspace??'选择项目目录'} disabled={!project||active} onClick={()=>void act('project.workspace',{projectId}).catch(()=>{})}><span>{project?.workspace?.split(/[\\/]/).filter(Boolean).at(-1)??'选择项目目录'}</span></button>{!isDm&&members.length>=2&&<button onClick={()=>useFlow('coding')}>协同编程</button>}{messages.length>0&&<button onClick={()=>{if(!text.trim())setText('接着当前会话继续，保留已确认的方向，从尚未完成的部分开始。');input.current?.focus();}}>接着做</button>}</div>
   <button onClick={()=>setView('capabilities')}><Settings2 size={16}/>插件与技能</button>
  </div>
  <div className="composer-mode"><select aria-label="讨论模式" value={mode} onChange={e=>setMode(e.target.value)}><option value="chat">{isDm?'私聊':'自由群聊'}</option><option value="direct">@ 指定伙伴</option><option value="roundtable">协作工作流</option></select>{mode==='direct'&&<select aria-label="发言成员" value={memberId||members[0]?.id||''} onChange={e=>setMemberId(e.target.value)}>{members.map(a=><option key={a.id} value={a.id}>{a.name}</option>)}</select>}</div>
  <div className="compose-actions"><button aria-label="插入表情" onClick={()=>setEmojiOpen(!emojiOpen)}><Smile size={18}/></button><button aria-label="指定伙伴" onClick={()=>{setMode('direct');input.current?.focus();}}><AtSign size={18}/></button><button aria-label="选择工作流" onClick={()=>setView('flows')}><Workflow size={18}/></button>{emojiOpen&&<div className="emoji-popover">{['😊','✨','☕','💡','🌿','👍','🎉','🤔'].map(e=><button key={e} aria-label={`插入${e}`} onClick={()=>{setText(t=>t+e);setEmojiOpen(false);input.current?.focus();}}>{e}</button>)}</div>}
  {active?<button className="stop" onClick={()=>void act('run.cancel').catch(()=>{})}><Square size={14}/>停止</button>:<button className="send" aria-label="发送" title="发送 · Enter，换行 · Shift + Enter" disabled={(!text.trim()&&!attachments.length)||busy||!members.length} onClick={()=>void send()}><ArrowUp size={19}/></button>}
 </div></div></div><div className="composer-footnote"><span><span className="green-dot"/>本地保存</span><span>{project?.name} · {members.length} 位伙伴</span></div></div></>:
   <div className="page-scroll">
    {view==='account'&&<AccountCenter account={account} onAccount={onAccount} version={state.appVersion} active={active}/>}
    {view==='capabilities'&&<CapabilityCenter state={state} act={act}/>}
    {view==='flows'&&<section className="flow-directory">
     <button className="back-chat" onClick={()=>setView('chat')}><ArrowLeft size={14}/>回到聊天</button>
     <h1>工作流</h1>
     <p>{project?.name ? project.name+' · ' : ''}{members.length} 位伙伴</p>
     {!members.length&&<p role="status">请先选择会话并添加参与成员。</p>}
     {Object.entries(workflowGroups).map(([group,keys])=><section className="flow-group" key={group}>
      <h2>{group}</h2>
      {keys.map(key=>{
       const item=workflows[key];
       const Icon={agentDevelopment:Settings2,cloud:Workflow,audio:Headphones,video:Film,interfaceDesign:PanelsTopLeft,modeling:Box,interactive:Radio,coding:CodeXml,writing:PenLine,brainstorm:Lightbulb,plan:ListChecks}[key];
       return <details className="flow-choice" key={key}>
        <summary className="flow-entry">
         <Icon size={16} strokeWidth={1.6}/>
         <span><strong>{item.name}</strong><small>{item.steps.join(' → ')}</small></span>
         <ChevronRight size={14}/>
        </summary>
        <div className="flow-preview">
         <p>{item.description}</p>
         <p>{item.conclusion}</p>
         <button disabled={!members.length} onClick={()=>useFlow(key)}>在当前会话使用</button>
        </div>
       </details>;
      })}
     </section>)}
    </section>}
    {view==='agents'&&<section className="people-list" aria-label="伙伴通讯录">
     {state.agents.map(agent=>{
      const connection=state.connections.find(item=>item.id===agent.connectionId);
      const grants=(agent.skillIds?.length??0)+(agent.toolGrants?.length??0);
      return <article key={agent.id} className="person-line">
       <div className="person-icon" style={{background:agent.color}}>{agent.name[0]}</div>
       <div className="person-info">
        <strong>{agent.name}</strong> <span>{agent.role}</span>
        <small>{connection?.name??'未绑定模型'}</small>
        {agent.instructions&&<details><summary>角色设定</summary><p>{agent.instructions}</p></details>}
       </div>
       <div className="person-actions">
        <button onClick={()=>void openDm(agent)}><MessageSquare size={14}/>发消息</button>
        <button onClick={()=>setGrant({agentId:agent.id})}>能力授权 · {grants}</button>
        <button title="编辑伙伴" aria-label={'编辑'+agent.name} onClick={()=>setModal({type:'agent',agent})}><MoreHorizontal size={16}/></button>
       </div>
      </article>;
     })}
    </section>}
    {view==='connections'&&<><div className="info-banner"><Plug size={18}/><span>支持 Chat Completions 与 Anthropic Messages 的 Base URL 或完整地址。测试会发出一次文本请求，云端服务可能计费。</span></div><div className="card-grid">{state.connections.map(c=><div className="entity-card" key={c.id}><div className="card-top"><div className="connection-icon"><Plug size={23}/></div><span className="tag">{c.kind==='mock'?'本地模拟':'兼容接口'}</span></div><h3>{c.name}</h3><p>{c.kind==='mock'?'固定示例回复，适合熟悉界面与协作流程。':c.baseUrl}</p><div className="model-label">{c.model} · {c.kind==='mock'?'无需密钥':c.hasKey?'密钥已加密':'无密钥'}</div><div className="card-actions"><button disabled={connectionTests[c.id]?.pending} onClick={()=>void testConnection(c.id)}>{connectionTests[c.id]?.pending?'测试中…':'测试连接'}</button>{c.kind==='api'&&<button disabled={connectionTests[c.id]?.pending} onClick={()=>{
     setConnectionTests(previous => {
      const next = {...previous};
      delete next[c.id];
      return next;
     });
     setModal({type:'connection',connection:c});
    }}>编辑连接</button>}</div>
    {connectionTests[c.id] && <p className={connectionTests[c.id].failed?'connection-test-failed':'connection-test-status'} role="status">{connectionTests[c.id].message}</p>}</div>)}</div></>}
    {view==='tasks'&&<div className="kanban">{(['todo','doing','review','done'] as const).map((status,i)=><div className="kanban-column" key={status}><h3><span className={`task-dot dot-${status}`}/>{['待开始','进行中','待验收','已完成'][i]}<span>{tasks.filter(t=>t.status===status).length}</span></h3>{tasks.filter(t=>t.status===status).map(t=><button className="task-card" key={t.id} onClick={()=>setModal({type:'task',task:t})}><strong>{t.title}</strong><p>{state.agents.find(a=>a.id===t.ownerId)?.name??'未分配'}</p><span><FileText size={13}/>{t.artifact?'已有交付物':'等待交付物'}</span></button>)}{!tasks.some(t=>t.status===status)&&<div className="column-empty">暂无任务</div>}</div>)}</div>}
    {view==='outcomes'&&<Outcomes
     projectId={projectId}
     state={state}
     act={act}
     openTask={task=>setModal({type:'task',task})}
    />}
    {view==='decisions'&&(decisions.length?<div className="decision-list">{[...decisions].reverse().map(d=><div className="decision-card" key={d.id}><div className="card-top"><span className="decision-label"><CheckCircle2 size={17}/>团队建议</span><span className={`tag ${d.status==='approved'?'approved':''}`}>{d.status==='pending'?'等待你的意见':d.status==='approved'?'已批准':'已驳回'}</span></div><div className="decision-text">{d.text}</div>{d.status==='pending'&&<div className="card-actions"><button className="primary" onClick={()=>void act('decision.resolve',{id:d.id,status:'approved'}).catch(()=>{})}><Check size={15}/>批准建议</button><button onClick={()=>void act('decision.resolve',{id:d.id,status:'rejected'}).catch(()=>{})}>驳回</button><small>批准仅记录项目方向，不执行外部操作。</small></div>}{d.status==='approved'&&<button className="text-button" onClick={()=>setModal({type:'task',artifact:d.text})}><Plus size={14}/>创建后续任务</button>}</div>)}</div>:<div className="empty-state"><CheckCircle2 size={32}/><h2>每一个决定，都有来处</h2><p>发起圆桌讨论后，团队总结会出现在这里，等待你确认。</p><button className="primary" onClick={()=>setView('chat')}>开始讨论</button></div>)}
    {view==='usage'&&<><div className="stats-grid">{[['成员生成调用',state.usage.calls],['已报告输入 Token',state.usage.inputTokens],['已报告输出 Token',state.usage.outputTokens],['用量未知的 API 调用',state.usage.unknown]].map(([label,value])=><div className="stat-card" key={label}><span>{label}</span><strong>{value}</strong></div>)}</div><div className="settings-card"><h3>讨论控制</h3><label>每轮调用上限 <input type="number" min="2" max="24" value={limit} onChange={e=>setLimit(Math.max(2,Math.min(24,Number(e.target.value)||2)))}/></label><p>同时最多 2 位成员生成；本版本同一时间运行一个讨论。上限包含成员提案、审查和总结。</p><h3>本地数据</h3><code>{state.dataPath}</code><p>SQLite 持久化项目与聊天，密钥单独加密。连接云端 API 时，相关讨论内容将发送到该服务。</p><h3>备份与恢复</h3><p>备份会话、项目和设置。API 密钥留在本机加密存储。</p><div className="cap-actions"><button onClick={()=>void act('data.backup').then(done=>done&&setNotice('备份已保存')).catch(()=>{})}>备份数据</button><button disabled={active} onClick={()=>void act('data.restore').then(done=>{if(done){setProjectId('');setText('');setRoundSelection(undefined);setNotice('备份已恢复，恢复副本：'+done);}}).catch(()=>{})}>恢复备份</button></div><h3>诊断</h3><p>当前版本 {state.appVersion}。诊断报告包含近期运行状态、错误类别和工具失败次数。</p><button onClick={()=>void act('data.diagnostics').then(done=>done&&setNotice('诊断报告已保存')).catch(()=>{})}>导出诊断报告</button></div></>}

   </div>}
  </div>
  {right&&<aside className="overview"><div className="overview-heading"><span>会话工作台</span><button className="icon-button" aria-label="关闭工作台" onClick={()=>setRight(false)}><X size={16}/></button></div><div className="overview-section">{project?.goal&&<p>{project.goal}</p>}</div><div className="overview-section"><div className="section-label">会话成员 {!isDm&&<button aria-label="管理项目成员" onClick={()=>setModal({type:'members'})}><Plus size={15}/></button>}</div>{members.map(a=><button className="member-row" key={a.id} onClick={()=>void openDm(a)} title={`与${a.name}私聊`}><div className="avatar small" style={{background:a.color}}>{a.name[0]}</div><strong>{a.name}<small>{a.role}</small></strong><MessageSquare size={14}/></button>)}<button className="group-settings-button" onClick={()=>setRolePicker(true)}><Settings2 size={14}/>群内角色与能力</button></div><div className="overview-section"><details className="workbench-settings"><summary>会话摘要</summary> {project?.compactContext && <CompactContextEditor
     key={project.id}
     projectId={project.id}
     context={project.compactContext}
     rebuildQueued={Boolean(project.rebuildCompactContext)}
     active={Boolean(active)}
     save={act}
    />}<form key={projectId} onSubmit={e=>{e.preventDefault();const summary=new FormData(e.currentTarget).get('summary');void act('project.summary',{projectId,summary}).catch(()=>{});}}><label>会话摘要<textarea name="summary" maxLength={6000} defaultValue={project?.summary??''} placeholder="目标、已确认决定、未解决问题"/></label><button type="submit">保存摘要</button></form></details>{project?.workspace&&<details className="workbench-settings"><summary>验收配置</summary><form key={'acceptance-'+projectId} onSubmit={e=>{
     e.preventDefault();
     const lines=String(new FormData(e.currentTarget).get('checks')??'').split(/\r?\n/).map(line=>line.trim()).filter(Boolean);
     const checks=lines.map(line=>{
      const [kind,path,...expected]=line.split('|');
      return {kind:kind.trim(),path:path?.trim(),expected:expected.join('|').trim()};
     });
     void act('project.acceptance.save',{projectId,checks}).catch(()=>{});
    }}><label>项目验收清单<textarea name="checks" defaultValue={(project.acceptanceChecks??[]).map(check=>[check.kind,check.path,check.expected].filter(v=>v!==undefined).join(' | ')).join('\n')} placeholder={'exists | README.md\njson | package.json\ncontains | README.md | 安装'}/></label><small>每行一项，支持文件存在、JSON 语法和文本匹配。</small><button type="submit">保存验收清单</button></form></details>}{!isDm&&<details className="workbench-settings"><summary>开发权限</summary><form key={'permission-'+projectId} onSubmit={e=>{
     e.preventDefault();
     const data=new FormData(e.currentTarget);
     void act('project.permission',{projectId,permission:data.get('permission'),reviewerId:data.get('reviewerId')}).then(()=>setNotice('权限设置已保存')).catch(()=>{});
    }}><label>项目开发权限<select name="permission" defaultValue={project?.permission??'partial'}>
     <option value="full">完全权限 · AI 负责人审批</option>
     <option value="most">大部分权限 · 重要修改交给你</option>
     <option value="partial">部分权限 · 文件操作由你审批</option>
    </select></label><label>AI 审批负责人<select name="reviewerId" defaultValue={project?.reviewerId??''}>
     <option value="">选择产品负责人</option>{members.filter(a=>state.connections.some(c=>c.id===a.connectionId&&c.kind==='api')).map(a=><option value={a.id} key={a.id}>{a.name} · {a.role}</option>)}
    </select></label><button disabled={active} type="submit">保存权限</button></form></details>}<details className="workbench-settings"><summary>记忆与资料库</summary>
     <form onSubmit={e=>{e.preventDefault();const form=e.currentTarget;const text=new FormData(form).get('text');void act('project.memory.add',{projectId,text}).then(()=>form.reset()).catch(()=>{});}}>
      <label>新增长期记忆<textarea name="text" required maxLength={1000} placeholder="项目规范、偏好或已确认的事实"/></label><button type="submit">保存记忆</button>
     </form>
     <ul>{project?.memory?.map(item=><li key={item.id}>{item.text}<button onClick={()=>void act('project.memory.remove',{projectId,id:item.id}).catch(()=>{})}>移除记忆</button></li>)}</ul>
     <button onClick={()=>void act('project.knowledge.import',{projectId}).catch(()=>{})}>导入文本资料</button>
     <ul>{project?.knowledge?.map(doc=><li key={doc.id}>{doc.name}<button onClick={()=>void act('project.knowledge.remove',{projectId,id:doc.id}).catch(()=>{})}>移除资料</button></li>)}</ul>
    </details>
    <details className="workbench-settings"><summary>智能体执行设置</summary><form key={'harness-'+projectId} onSubmit={e=>{
     e.preventDefault();
     void act('project.harness',{projectId,toolLimit:new FormData(e.currentTarget).get('toolLimit')}).then(()=>setNotice('执行设置已保存')).catch(()=>{});
    }}><label>每位伙伴单次回复的工具次数<select name="toolLimit" defaultValue={project?.harness?.toolLimit??4}>{[0,1,2,3,4].map(n=><option key={n} value={n}>{n===0?'禁用工具':n}</option>)}</select></label><button disabled={active} type="submit">保存执行设置</button></form></details><details className="workbench-settings"><summary>项目终端与平台</summary>
     <p>绑定目录后，模型可申请运行项目的 build、test 和 package 脚本。每次执行均需确认，结果显示在工具记录中。</p>
     <form key={projectId+':'+(project?.repositoryUrl??'')} onSubmit={event=>{
      event.preventDefault();
      void act('project.repository.save',{projectId,url:new FormData(event.currentTarget).get('url')}).catch(()=>{});
     }}>
      <label>GitHub 或其他平台的项目链接<input name="url" type="url" defaultValue={project?.repositoryUrl??''}/></label>
      <button type="submit">保存链接</button>
     </form>
     {project?.repositoryUrl&&<button onClick={()=>void act('project.repository.open',{projectId}).catch(()=>{})}>打开平台项目</button>}
    </details><CloudPublish key={projectId} ready={Boolean(project?.workspace)} publish={data=>act('project.cloud.deploy',{projectId,...data})}/><details className="workbench-settings"><summary>本地项目目录</summary><div className="workspace-controls"><button onClick={()=>void act('project.workspace',{projectId}).catch(()=>{})}>{project?.workspace?'更换目录':'选择项目目录'}</button>{project?.workspace&&<><p style={{overflowWrap:'anywhere'}}>{project.workspace}</p><button onClick={()=>void act('project.workspace.clear',{projectId}).catch(()=>{})}>解除绑定</button><button onClick={()=>void act('project.workspace.list',{projectId}).then(files=>setWorkspaceListing({projectId,root:project.workspace!,files:files as string[]})).catch(()=>{})}>查看项目文件</button>{workspaceListing?.projectId===projectId&&workspaceListing.root===project.workspace&&<div className="workspace-browser"><input aria-label="搜索项目文件" placeholder="按名称或路径搜索" value={workspaceQuery} onChange={e=>setWorkspaceQuery(e.target.value)}/><ul>{workspaceListing.files.filter(file=>file.toLowerCase().includes(workspaceQuery.trim().toLowerCase())).slice(0,150).map(file=><li key={file} title={file}>{file}</li>)}{!workspaceListing.files.some(file=>file.toLowerCase().includes(workspaceQuery.trim().toLowerCase()))&&<li>没有匹配文件</li>}</ul></div>}</>}</div></details><div className="section-label">会话成果</div><button className="overview-link" onClick={()=>setView('outcomes')}>查看成果</button><button className="overview-link" onClick={()=>setView('decisions')}><CheckCircle2 size={17}/>团队决策 <b>{decisions.filter(d=>d.status==='pending').length}</b><ArrowRight size={14}/></button><button className="overview-link" onClick={()=>setView('tasks')}><LayoutGrid size={17}/>任务看板 <b>{tasks.filter(t=>t.status!=='done').length}</b><ArrowRight size={14}/></button><button className="overview-link" onClick={()=>setView('flows')}><Workflow size={17}/>发起工作流<ArrowRight size={14}/></button></div><div className="workbench-note"><span>🌱</span><p>灵感不必马上变成任务。<br/>等你准备好了，再往前一步。</p></div><div className="overview-foot"><span className="green-dot"/>变更自动保存到本机</div></aside>}
  </div></section>
  {notice&&<div className="toast" role="status"><CheckCircle2 size={17}/>{notice}</div>}
  {grant&&state.agents.find(a=>a.id===grant.agentId)&&<GrantEditor key={grant.agentId+(grant.local?projectId:'')} agent={state.agents.find(a=>a.id===grant.agentId)!} state={state} act={act} close={()=>setGrant(undefined)} projectId={grant.local?projectId:undefined}/>}
  {rolePicker&&<CapModal title="选择群内伙伴" close={()=>setRolePicker(false)}><div className="role-picker">{members.map(a=><button key={a.id} onClick={()=>{setRolePicker(false);setGrant({agentId:a.id,local:true});}}>{a.name}<small>{a.role}</small><ChevronRight size={14}/></button>)}</div></CapModal>}
  {modal&&<ModalForm modal={modal} state={state} projectId={projectId} close={()=>setModal(undefined)} save={async(action,payload)=>{const result=await act(action,payload);if(action==='project.create')chooseConversation(result);setModal(undefined);setNotice('已保存');}}/>}
 </div>;
}
function ModalForm({modal,state,projectId,close,save}:{modal:Modal;state:Snapshot;projectId:string;close:()=>void;save:(action:string,payload:any)=>Promise<void>}){
 const [pending,setPending]=useState(false),[error,setError]=useState('');
 const [optimizing,setOptimizing]=useState(false);
 const [promptDraft,setPromptDraft]=useState('');
 const instructionField=useRef<HTMLTextAreaElement>(null);
 async function optimize(form:HTMLFormElement|null){
  if(!form)return;
  const data=new FormData(form);
  setOptimizing(true);
  setError('');
  try{
   const r=await window.office.call('agent.prompt.optimize',{role:data.get('role'),connectionId:data.get('connectionId'),instructions:data.get('instructions')});
   if(!r.ok)throw new Error(r.error);
   setPromptDraft(r.data);
  }catch(error){setError(error instanceof Error?error.message:'优化失败');}
  finally{setOptimizing(false);}
 }

 const title={project:'新建一个群聊',agent:modal.type==='agent'&&modal.agent?'编辑 AI 伙伴':'添加 AI 伙伴',connection:modal.type==='connection'&&modal.connection?'编辑 API 连接':'添加 API 连接',members:'群聊伙伴',task:modal.type==='task'&&modal.task?'任务与交付物':'创建任务'}[modal.type];
 async function submit(e:React.FormEvent<HTMLFormElement>){e.preventDefault();setPending(true);setError('');const f=new FormData(e.currentTarget),data=Object.fromEntries(f.entries());try{if(modal.type==='project')await save('project.create',{...data,memberIds:f.getAll('memberIds')});if(modal.type==='agent')await save('agent.save',{...data,id:modal.agent?.id});if(modal.type==='connection')await save('connection.save',{...data,id:modal.connection?.id});if(modal.type==='members')await save('project.members',{projectId,memberIds:f.getAll('memberIds'),speakingOrder:Object.fromEntries(f.getAll('memberIds').map(id=>[id,f.get('order:'+id)]))});if(modal.type==='task')await save(modal.task?'task.update':'task.create',{...data,id:modal.task?.id,projectId});}catch(e){setError(e instanceof Error?e.message:String(e));}finally{setPending(false);}}
 return <div className="modal-backdrop" onMouseDown={e=>{if(e.target===e.currentTarget&&!pending)close();}}><section className="modal" role="dialog" aria-modal="true" aria-label={title}><div className="modal-title"><h2>{title}</h2><button className="icon-button" aria-label="关闭" onClick={close}><X size={20}/></button></div><form onSubmit={submit}>
 {modal.type==='project'&&<><label>群聊名称<input name="name" required maxLength={80} autoFocus placeholder="例如：周末去哪儿、灵感俱乐部"/></label><label>聊点什么（选填）<textarea name="goal" maxLength={3000} placeholder="聊生活、学点新东西，或一起完成一件事…"/></label><p className="form-note">邀请 1–6 位 AI 伙伴加入</p>{state.agents.map(a=><label className="checkbox-row" key={a.id}><input type="checkbox" name="memberIds" value={a.id} defaultChecked={state.agents.indexOf(a)<3}/><span className="avatar small" style={{background:a.color}}>{a.name[0]}</span><span>{a.name}<small>{a.role}</small></span></label>)}</>}
 {modal.type==='agent'&&<><label>角色预设<select defaultValue="" onChange={e=>{
  const select=e.currentTarget;
  const preset=rolePresets.find(item=>item.role===select.value);
  if(!preset||!select.form)return;
  const role=select.form.elements.namedItem('role') as HTMLInputElement;
  const instructions=select.form.elements.namedItem('instructions') as HTMLTextAreaElement;
  role.value=preset.role;
  instructions.value=preset.instructions;
  select.value='';
 }}><option value="">选择预设以填入职责和角色说明</option>{rolePresets.map(item=><option key={item.role}>{item.role}</option>)}</select></label><div className="form-row"><label>姓名<input name="name" required maxLength={40} autoFocus defaultValue={modal.agent?.name}/></label><label>职责<input name="role" required maxLength={80} defaultValue={modal.agent?.role} placeholder="例如：开发工程师"/></label></div><label>使用的 API 连接<select name="connectionId" defaultValue={modal.agent?.connectionId??state.connections[0]?.id}>{state.connections.map(c=><option key={c.id} value={c.id}>{c.name} · {c.model}</option>)}</select></label><label>角色说明<textarea ref={instructionField} name="instructions" required maxLength={4000} defaultValue={modal.agent?.instructions} placeholder="职责、工作方式、关注重点和输出要求"/></label><button type="button" disabled={optimizing} onClick={e=>void optimize(e.currentTarget.form)}>{optimizing?'正在生成草稿…':'优化角色提示词'}</button>
 {promptDraft&&<div><label>优化草稿<textarea readOnly value={promptDraft}/></label><button type="button" onClick={()=>{if(instructionField.current)instructionField.current.value=promptDraft;setPromptDraft('');}}>应用草稿</button></div>}<p className="form-note">创建后可以直接私聊，也可以邀请到群聊中。</p></>}
 {modal.type==='connection'&&<>{!modal.connection&&<button type="button" onClick={event=>{
 const form=event.currentTarget.form;
 if(!form)return;
 const field=(name:string)=>form.elements.namedItem(name) as HTMLInputElement;
 field('name').value='MiniMax';
 field('baseUrl').value='https://api.minimax.cn/v1';
 field('model').value='MiniMax-M4';
 field('key').value='';
 field('key').focus();
}}>填入 MiniMax 中国区配置</button>} {!modal.connection&&<button type="button" onClick={event=>{
 const form=event.currentTarget.form;
 if(!form)return;
 const field=(name:string)=>form.elements.namedItem(name) as HTMLInputElement;
 field('name').value='OpenAI GPT';
 field('baseUrl').value='https://api.openai.com/v1';
 field('model').value='';
 field('key').value='';
 field('model').focus();
 }}>填入 OpenAI GPT 配置</button>} {!modal.connection&&<button type="button" onClick={event=>{
 const form=event.currentTarget.form;
 if(!form)return;
 const field=(name:string)=>form.elements.namedItem(name) as HTMLInputElement;
 field('name').value='Google Gemini';
 field('baseUrl').value='https://generativelanguage.googleapis.com/v1beta/openai';
 field('model').value='gemini-4-hydrogen';
 field('key').value='';
 field('key').focus();
 }}>填入 Google Gemini 配置</button>}<label>连接名称<input name="name" required maxLength={80} autoFocus defaultValue={modal.connection?.name} placeholder="我的模型服务"/></label><label>API Base URL<input name="baseUrl" required defaultValue={modal.connection?.baseUrl} placeholder="https://你的服务地址/v1"/></label><datalist id="model-presets"><option value="MiniMax-M4"/><option value="MiniMax-M3.1-Flash"/></datalist><label>模型 ID<input list="model-presets" name="model" required maxLength={150} defaultValue={modal.connection?.model} placeholder="供应商提供的模型标识"/></label><label>API Key<input name="key" type="password" autoComplete="off" placeholder={modal.connection?.hasKey?'留空保留已保存密钥':'本地无鉴权服务可留空'}/></label><p className="form-note">支持 Chat Completions 和 Anthropic Messages。Claude 原生接口可填写 https://api.anthropic.com/v1。保存后点击“测试连接”，该操作会产生一次真实请求。</p></>}
 {modal.type==='members'&&<><p className="form-note">最多选择 6 位。同序号并行，序号较小的组先发言。</p>{state.agents.map(a=><div className="checkbox-row" key={a.id}><label><input type="checkbox" name="memberIds" value={a.id} defaultChecked={state.members[projectId]?.includes(a.id)}/> {a.name}</label><select name={'order:'+a.id} aria-label={a.name+'的发言顺序'} defaultValue={state.projects.find(p=>p.id===projectId)?.speakingOrder?.[a.id]??1}>{[1,2,3,4,5,6].map(position=><option key={position} value={position}>第 {position} 组</option>)}</select></div>)}</>}
 {modal.type==='task'&&<><label>任务标题<input name="title" required maxLength={160} autoFocus defaultValue={modal.task?.title} disabled={!!modal.task} placeholder="明确一个可交付的目标"/></label>{!modal.task&&<label>负责人<select name="ownerId"><option value="">暂不分配</option>{state.agents.filter(a=>state.members[projectId]?.includes(a.id)).map(a=><option key={a.id} value={a.id}>{a.name} · {a.role}</option>)}</select></label>}<label>交付物 / 验收说明<textarea className="artifact-input" name="artifact" maxLength={50000} defaultValue={modal.task?.artifact??modal.artifact} placeholder="保存具体成果，并说明如何验收。" readOnly={modal.task?.status==='done'}/></label>{modal.task&&<label>状态<select name="status" defaultValue={modal.task.status}>{({todo:['todo','doing'],doing:['doing','review'],review:['review','doing','done'],done:['done']}[modal.task.status]).map(s=><option key={s} value={s}>{{todo:'待开始',doing:'进行中',review:'待验收',done:'已完成'}[s]}</option>)}</select></label>}<p className="form-note">任务负责人用于分工记录；本版不会自动执行任务。提交验收前需保存交付物。</p></>}
 {error&&<div className="form-error" role="alert">{error}</div>}<div className="modal-actions"><button type="button" onClick={close}>取消</button><button className="primary" disabled={pending} type="submit">{pending?'保存中…':'保存'}</button></div></form></section></div>;
}

createRoot(document.getElementById('root')!).render(<AccountGate>{(account,onAccount)=><App account={account} onAccount={onAccount}/>}</AccountGate>);




function CompactContextEditor({projectId, context, rebuildQueued, active, save}: {
 projectId: string;
 context: {text:string; throughId:string; updatedAt:string};
 rebuildQueued: boolean;
 active: boolean;
 save: (action:string, payload:unknown) => Promise<unknown>;
}) {
 const [draft, setDraft] = useState<{text:string; throughId:string; updatedAt:string}>();
 const [pending, setPending] = useState(false);
 const stale = Boolean(draft && (draft.updatedAt !== context.updatedAt || draft.throughId !== context.throughId));

 async function submit(event: React.FormEvent<HTMLFormElement>) {
  event.preventDefault();
  if (!draft || stale || pending || active) return;
  setPending(true);
  try {
   await save('project.compactContext.update', {projectId, ...draft});
   setDraft(undefined);
  } catch {
   // The shared action handler displays the error and leaves the draft intact.
  } finally {
   setPending(false);
  }
 }

 return <details>
  <summary>压缩摘要 · {new Date(context.updatedAt).toLocaleString('zh-CN')}</summary>
  <p className="compact-context-text">{context.text}</p>
  {rebuildQueued && <p role="status">等待重建。下次使用 API 模型且调用预算充足时尝试，成功前继续使用当前摘要。</p>}
  <button type="button" disabled={active || pending || Boolean(draft)} onClick={async()=>{
   setPending(true);
   try {
    await save('project.compactContext.rebuild',{projectId,enabled:!rebuildQueued});
   } catch {
    // The shared action handler displays the error.
   } finally {
    setPending(false);
   }
  }}>{rebuildQueued?'取消重建':'安排重建'}</button>
  {draft ? <form onSubmit={submit}>
   <label>修订压缩摘要
    <textarea required maxLength={4800} value={draft.text} onChange={event => setDraft({...draft,text:event.target.value})}/>
   </label>
   {stale && <p role="status">摘要已有新版本。请复制需要保留的草稿，取消后重新编辑。</p>}
   <button type="submit" disabled={active || pending || stale || !draft.text.trim()}>保存修订</button>
   <button type="button" disabled={pending} onClick={()=>setDraft(undefined)}>取消</button>
  </form> : <button type="button" disabled={active} onClick={()=>setDraft({...context})}>修订摘要</button>}
 </details>;
}


function Outcomes({projectId,state,act,openTask}: {
 projectId:string;
 state:Snapshot;
 act:(action:string,payload?:unknown)=>Promise<any>;
 openTask:(task:Snapshot['tasks'][number])=>void;
}) {
 const tasks = state.tasks.filter(task=>task.projectId===projectId);
 const decisions = state.decisions.filter(decision=>decision.projectId===projectId);
 const grouped = new Map<string, {task?:Snapshot['tasks'][number]; runs:Snapshot['runs']; date:string}>();
 for (const run of state.runs.filter(run=>run.projectId===projectId)) {
  const task = tasks.find(task=>task.id===run.taskId);
  const key = task?.id ?? run.id;
  const hasResult = run.acceptance || decisions.some(decision=>decision.runId===run.id)
   || state.toolActivities.some(activity=>activity.projectId===projectId && activity.runId===run.id && (activity.change || activity.reviewedBy || ['failed','denied','pending'].includes(activity.status)));
  if (!task && !hasResult && !['failed','interrupted'].includes(run.status)) continue;
  const group = grouped.get(key) ?? {task,runs:[],date:run.createdAt};
  group.runs.push(run);
  if (run.createdAt>group.date) group.date=run.createdAt;
  grouped.set(key,group);
 }
 for (const task of tasks) {
  if (task.artifact && !grouped.has(task.id)) grouped.set(task.id,{task,runs:[],date:task.createdAt});
 }
 if (!grouped.size) return <div className="empty-state"><h2>这个会话还没有成果</h2><p>关联任务、团队结论和文件修改会显示在这里。</p></div>;

 return <div className="outcome-list">
  {[...grouped.entries()].sort(([,a],[,b])=>b.date.localeCompare(a.date)).map(([id,{task,runs,date}])=><article className="outcome-card" key={id}>
   <header><h2>{task?.title ?? runs[0].topic.slice(0,100)}</h2><time>{new Date(date).toLocaleString('zh-CN')}</time></header>
   {task&&<p>负责人 · {state.agents.find(agent=>agent.id===task.ownerId)?.name??'未分配'} · {{todo:'待开始',doing:'进行中',review:'待验收',done:'已完成'}[task.status]}</p>}
   {task&&<button onClick={()=>openTask(task)}>打开任务</button>}
   {task?.artifact&&<details><summary>任务交付物</summary><div className="decision-text">{task.artifact}</div></details>}
   {[...runs].reverse().map((run,index)=>{
    const activities=state.toolActivities.filter(activity=>activity.projectId===projectId&&activity.runId===run.id&&(activity.change||activity.reviewedBy||['failed','denied','pending'].includes(activity.status)));
    const pending=activities.filter(activity=>activity.status==='pending').length;
    return <details key={run.id} open={index===0}>
     <summary>{task?run.topic.slice(0,80)+' · ':''}{run.phase}{pending>0?' · '+pending+' 项待审批':''}</summary>
     {run.error&&<p>{run.error}</p>}
     {decisions.filter(decision=>decision.runId===run.id).map(decision=><details key={decision.id}>
      <summary>团队结论 · {{approved:'已批准',rejected:'已驳回',pending:'待确认'}[decision.status]}</summary>
      <div className="decision-text">{decision.text}</div>
     </details>)}
     {activities.length>0&&<details open={pending>0}><summary>文件修改、审批与工具记录 · {activities.length} 条</summary>
      <ToolActivities items={activities} state={state} act={act}/>
     </details>}
     {run.acceptance&&<details>
      <summary>验收 · {run.acceptance.results.filter(result=>result.ok).length}/{run.acceptance.results.length} 通过</summary>
      <ul>{run.acceptance.results.map((result,position)=><li key={position}>{result.ok?'通过':'失败'} · {result.check.path} · {result.detail}</li>)}</ul>
     </details>}
    </details>;
   })}
  </article>)}
 </div>;
}


function CloudPublish({ready,publish}:{ready:boolean;publish:(data:Record<string,unknown>)=>Promise<string>}) {
 const [kind,setKind]=useState('web');
 const [busy,setBusy]=useState(false);
 const [status,setStatus]=useState('');
 return <details className="workbench-settings">
  <summary>网站与云函数部署</summary>
  <p>腾讯云 CloudBase。先安装 Node.js 和 @cloudbase/cli，使用 tcb login 登录。</p>
  {!ready&&<p>请先绑定本地项目目录。</p>}
  <form onSubmit={async event=>{
   event.preventDefault();
   const data=Object.fromEntries(new FormData(event.currentTarget));
   setBusy(true);
   setStatus('正在准备部署…');
   try {setStatus(await publish(data));}
   catch(error){setStatus(error instanceof Error?error.message:'部署失败');}
   finally {setBusy(false);}
  }}>
   <label>环境 ID<input required name="env" disabled={busy}/></label>
   <select aria-label="部署类型" name="kind" value={kind} disabled={busy} onChange={event=>setKind(event.target.value)}>
    <option value="web">静态网站</option><option value="function">云函数</option>
   </select>
   {kind==='function'&&<label>函数名称<input required name="name" disabled={busy}/></label>}
   <label>发布子目录<input key={kind} required name="folder" disabled={busy} defaultValue={kind==='web'?'dist':'functions/hello'}/></label>
   <p>上传已有文件，跳过隐藏项和 node_modules。请先完成构建。</p>
   <button disabled={!ready||busy}>检查并部署</button>
   <p role="status">{status}</p>
  </form>
 </details>;
}
