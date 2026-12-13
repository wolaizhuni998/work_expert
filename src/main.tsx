import type {Attachment} from '../electron/attachments';
import {AccountGate,AccountCenter,type AccountStatus} from './Account';
import {rolePresets} from './rolePresets';
import React,{useState,useEffect,useRef} from 'react';
import {createRoot} from 'react-dom/client';
import {MessageSquare,LayoutGrid,Users,Plug,Plus,ArrowUp,Check,Square,MoreHorizontal,ArrowRight,FileText,CheckCircle2,Download,X,Settings2,Activity,Sparkles,Search,Workflow,Smile,AtSign,ChevronRight,Coffee,ArrowLeft,Play,CodeXml,Lightbulb,PenLine,ListChecks,Headphones,Film,PanelsTopLeft,Box,Radio} from 'lucide-react';
import type {State,Agent,Connection,Task,Project,WorkMode} from '../electron/domain';
import {workflows,workflowGroups,type WorkflowKey} from '../electron/workflows';
import './style.css';
import './social.css';
import {CapabilityCenter,GrantEditor,ToolActivities,CapModal} from './Capabilities';
declare global {interface Window {office:{call:(action:string,payload?:unknown)=>Promise<{ok:boolean;data:any;error?:string}>;subscribe:(cb:()=>void)=>()=>void}}}
type Snapshot=State&{meeting?:{projectId:string;moderatorId:string;deadline:number;status:string;error?:string};activeRunId:string|null;dataPath:string;appVersion:string};
type View='account'|'outcomes'|'capabilities'|'chat'|'flows'|'tasks'|'decisions'|'agents'|'connections'|'usage';
type Modal={type:'project'}|{type:'agent';agent?:Agent}|{type:'connection';connection?:Connection}|{type:'members'}|{type:'task';task?:Task;artifact?:string};
const labels:Record<View,string>={account:'个人中心',outcomes:'成果',capabilities:'能力中心',chat:'聊天',flows:'工作流',tasks:'任务看板',decisions:'团队决策',agents:'AI 伙伴',connections:'模型连接',usage:'设置与用量'};
const appearanceThemes = {
 glass:'冰川毛玻璃', lavender:'浅紫', sand:'暖砂', dark:'编辑器深灰', black:'纯黑',
} as const;
type AppearanceTheme=keyof typeof appearanceThemes;
function App({account,onAccount}:{account:AccountStatus;onAccount:(next:AccountStatus)=>void}){
 const [workMode,setWorkMode]=useState<WorkMode>('auto');
 const [artOpen,setArtOpen]=useState(false);
 const [ideOpen,setIdeOpen]=useState(false);
 const [quiet,setQuiet]=useState(()=>localStorage.getItem('office.quiet')!=='off');
 const [appearance,setAppearance]=useState<AppearanceTheme>(()=>{
  const saved=localStorage.getItem('office.appearance')??'glass';
  return Object.hasOwn(appearanceThemes,saved)?saved as AppearanceTheme:'glass';
 });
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
 const visibleMessages=(state?.messages??[]).filter(m=>!quiet||m.status!=='streaming');
 if(quiet)visibleMessages.sort((a,b)=>(a.sentAt??a.createdAt).localeCompare(b.sentAt??b.createdAt));
 const decisions=state?.decisions.filter(d=>d.projectId===projectId)??[],tasks=state?.tasks.filter(t=>t.projectId===projectId)??[],messages=visibleMessages.filter(m=>m.projectId===projectId)??[];
 const flow=workflows[workflowKey],isDm=project?.kind==='dm';
 function chooseConversation(id:string){setAttachments([]);drafts.current[projectId]=text;setText(drafts.current[id]??'');setProjectId(id);setView('chat');setMode('chat');setMemberId('');setRoundSelection(undefined);setEmojiOpen(false);nearBottom.current=true;}
 async function openDm(agent:Agent){try{const id=await act('conversation.dm',{agentId:agent.id});chooseConversation(id);}catch{}}
 const meeting = state?.meeting?.projectId===projectId ? state?.meeting : undefined;
 const meetingActive = Boolean(meeting&&['running','draining','reporting'].includes(meeting.status));
 async function send(){if((!text.trim()&&!attachments.length)||busy||(active&&!meetingActive))return;setBusy(true);try{await act(meetingActive?'meeting.note':'run.start',{projectId,topic:text.trim()?text:'请查看附件。',attachments,workMode,mode:mode==='chat'&&isDm?'direct':mode,workflowKey,memberId:memberId||members[0]?.id,participantIds:!isDm&&mode!=='direct'&&roundSelection?.projectId===projectId?roundSelection.ids:undefined,taskId:runTask?.projectId===projectId?runTask.taskId:undefined,maxCalls:limit});setText('');setAttachments([]);setRoundSelection(undefined);drafts.current[projectId]='';nearBottom.current=true;}catch{}finally{setBusy(false);}}
 function useFlow(key:WorkflowKey){setWorkflowKey(key);setMode('roundtable');setView('chat');setTimeout(()=>input.current?.focus(),0);}
 if(!state)return <div className="loading"><div className="brand-mark">a<span>i</span></div><p>{error||'正在打开你的 AI 空间…'}</p></div>;
 const rail=(key:View,Icon:typeof MessageSquare)=><button title={labels[key]} aria-label={labels[key]} className={`rail-button ${view===key?'selected':''}`} onClick={()=>setView(key)}><Icon size={22}/><span>{labels[key]}</span></button>;
 function portrait(p:Project,small=false){const people=state!.agents.filter(a=>state!.members[p.id]?.includes(a.id));return p.kind==='dm'?<div className={`chat-portrait solo ${small?'mini':''}`} style={{background:people[0]?.color??'#60867a'}}>{people[0]?.name[0]??'AI'}</div>:<div className={`chat-portrait mosaic ${small?'mini':''}`}>{people.slice(0,4).map(a=><span key={a.id} style={{background:a.color}}>{a.name[0]}</span>)}</div>;}
 const conversations=[...state.projects].filter(p=>(filter==='all'||(filter==='dm'?p.kind==='dm':p.kind!=='dm'))&&(p.name.toLowerCase().includes(query.toLowerCase())||visibleMessages.some(m=>m.projectId===p.id&&m.text.toLowerCase().includes(query.toLowerCase())))).sort((a,b)=>(visibleMessages.findLast(m=>m.projectId===b.id)?.createdAt??b.createdAt).localeCompare(visibleMessages.findLast(m=>m.projectId===a.id)?.createdAt??a.createdAt));
 return <div className="app social-app" data-appearance={appearance}>
  <nav className="rail"><div className="rail-main">{rail('chat',MessageSquare)}{rail('agents',Users)}{rail('flows',Workflow)}<div className="rail-line"/>{rail('connections',Plug)}{rail('capabilities',Settings2)}</div><div className="rail-bottom">{rail('usage',Settings2)}<button className="rail-profile" title="个人中心" aria-label="个人中心" onClick={()=>setView('account')}>{account.profile?.displayName.slice(0,1)??'我'}</button></div></nav>
  <aside className="conversation-sidebar"><div className="conversation-heading"><div><h1>消息</h1></div><button className="new-chat-button" aria-label="新建群聊" title="新建群聊" onClick={()=>setModal({type:'project'})}><Plus size={21}/></button></div><label className="chat-search"><Search size={16}/><input aria-label="搜索聊天" placeholder="搜索聊天或消息" value={query} onChange={e=>setQuery(e.target.value)}/>{query&&<button aria-label="清除搜索" onClick={()=>setQuery('')}><X size={13}/></button>}</label><div className="chat-filters">{[['all','全部'],['group','群聊'],['dm','私聊']].map(([key,label])=><button key={key} className={filter===key?'active':''} onClick={()=>setFilter(key)}>{label}</button>)}</div><div className="conversation-list">{conversations.map(p=>{const last=visibleMessages.findLast(m=>m.projectId===p.id),working=!quiet&&state.runs.some(r=>r.projectId===p.id&&r.id===state.activeRunId);return <button className={`conversation-item ${p.id===projectId?'current':''}`} key={p.id} onClick={()=>chooseConversation(p.id)}>{portrait(p)}<div className="conversation-copy"><div><strong title={p.name}>{p.name}</strong><time>{last?new Date(last.sentAt??last.createdAt).toLocaleTimeString('zh-CN',{hour:'2-digit',minute:'2-digit'}):''}</time></div><p>{working?'正在回复…':last?`${last.name}：${last.text.replace(/\n/g,' ')}`:'暂无消息'}</p></div></button>;})}{!conversations.length&&<div className="no-conversations">没有找到聊天<br/><button className="text-button" onClick={()=>{setFilter('all');setQuery('');}}>显示全部会话</button></div>}</div><div className="sidebar-discovery"><div className="discovery-icon">✦</div><strong>不止于聊天</strong><p>把一句“要不试试”，<br/>变成一起完成的小事。</p><button onClick={()=>setView('flows')}>发现工作流 <ArrowRight size={14}/></button><span className="discovery-decoration">✧</span></div><div className="sidebar-local"><span className="green-dot"/>本地保存 <span>你的想法，有自己的空间</span></div></aside>
  <section className="main"><header className="social-header"><div className="chat-title"><div><h2>{project?.name}<span>{isDm?'私聊':'群聊'}</span></h2>{!isDm&&<button className="header-members" onClick={()=>setModal({type:'members'})}>{members.length} 位伙伴 <ChevronRight size={12}/></button>}{!quiet&&active&&run?.id===state.activeRunId&&<span className="header-online">正在回复</span>}</div></div><div className="header-actions"><button onClick={()=>setArtOpen(true)}>美术</button>{artOpen&&project&&<Studio key={project.id} projectId={project.id} act={act} close={()=>setArtOpen(false)}/>}<button aria-pressed={ideOpen} onClick={()=>{setIdeOpen(!ideOpen);setRight(false);}}>IDE</button><button onClick={()=>setView(view==='outcomes'?'chat':'outcomes')} aria-pressed={view==='outcomes'}>成果</button><button className={`header-flow ${view==='flows'?'active':''}`} aria-pressed={view==='flows'} onClick={()=>setView(view==='flows'?'chat':'flows')}><Workflow size={16}/>工作流</button><button className={`workbench-button ${right?'active':''}`} aria-expanded={right} onClick={()=>{setRight(!right);setIdeOpen(false);}}><LayoutGrid size={16}/>工作台{decisions.some(d=>d.status==='pending')&&<i/>}</button><button className="icon-button" aria-label="导出聊天记录" title="导出聊天记录" onClick={()=>void act('project.export',{projectId}).then(done=>done&&setNotice('聊天记录已导出')).catch(()=>{})}><Download size={18}/></button></div></header>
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
 </div>:<><div className="date-divider"><span/>会话开始<span/></div>{messages.map(m=>{const mine=!m.agentId;
 const changes=state.toolActivities.filter(t=>t.messageId===m.id&&t.status==='completed'&&t.change);
 const display=mine?m.text:m.text.replace(/^[ \t]*(\x60{3}|~~~)[^\n]*(?:\n[\s\S]*?(?:^[ \t]*\1[ \t]*\r?$|(?![\s\S])))?/gm,'').trim();
 return <article className={`message ${mine?'user-message':''}`} key={m.id}><div className="avatar" style={{background:state.agents.find(a=>a.id===m.agentId)?.color??'#315e51',color:'white'}}>{m.name[0]}</div><div className="message-main"><div className="message-meta"><strong>{m.name}</strong>{!mine&&<span>{m.role}</span>}{m.mock&&<em>模拟</em>}<time>{new Date(m.sentAt??m.createdAt).toLocaleTimeString('zh-CN',{hour:'2-digit',minute:'2-digit'})}</time></div><div className={`message-bubble ${m.status==='streaming'?'streaming':''}`}>{display?display.split(/(```[^\n]*\n[\s\S]*?```)/g).map((part,i)=>part.startsWith('```')&&part.endsWith('```')?<pre className="chat-code" key={i}><code>{part.slice(part.indexOf('\n')+1,-3)}</code></pre>:part):m.attachments?.length?null:m.status!=='streaming'?'代码未完整交付':<span className="typing-dots"><i/><i/><i/></span>}</div>{!!m.attachments?.length&&<div className="message-attachments">{m.attachments.map((item,index)=><div key={index}>
 {item.mime.startsWith('image/')&&item.mime!=='image/remote'&&<img src={'data:'+item.mime+';base64,'+item.data} alt={item.name}/>}
 <button onClick={()=>void act(item.mime==='image/remote'?'attachment.open':'attachment.save',{messageId:m.id,index}).catch(()=>{})}>{item.mime==='image/remote'?'在浏览器查看图片':'保存 '+item.name}</button>
 </div>)}</div>}
 {m.status!=='streaming'&&m.reasoningSummary?.trim()&&<details className="message-process"><summary>查看思考过程</summary><small>模型提供的推理摘要</small><p>{m.reasoningSummary}</p></details>}
 {!!changes.length&&<details open className="message-process"><summary>文件变更 · {changes.length} 次</summary>
 {changes.map(({id,change:c})=>c&&<div key={id}><span>{c.undone?'已撤销':c.before===null?'新增':'修改'}</span> <code>{c.path}</code> {c.verification&&!c.undone&&(c.verification.ok?'已验证':'验证失败')}</div>)}</details>}
 {!!m.knowledgeExcerpts?.length && <details className="message-sources">
 <summary>检索来源 · {m.knowledgeExcerpts.length} 段</summary>
 <ul>{m.knowledgeExcerpts.map(({label,chunk,createdAt,sourceId,expiresAt},index)=><li key={index}><strong>{label}</strong>
 <small>{createdAt&&new Date(createdAt).toLocaleDateString()} {sourceId?.slice(0,8)} {expiresAt&&'有效至 '+new Date(expiresAt).toLocaleDateString()}</small><p>{chunk}</p></li>)}</ul>
 </details>}<div className="message-footer">{m.status==='partial'?'已保留部分内容':m.status==='failed'?(m.errorKind==='timeout'?'回复超时':'未能回复'):m.status==='streaming'?'正在输入…':''}{m.status==='partial'&&m.error&&<span> · {m.error}</span>}{m.agentId&&m.runId&&(m.status==='partial'||m.status==='failed')&&<button disabled={active} onClick={()=>void act('run.retryMember',{projectId,messageId:m.id,maxCalls:limit}).catch(()=>{})}>重试此成员</button>}{m.agentId&&m.status==='complete'&&<button onClick={()=>setModal({type:'task',artifact:m.text})}><Plus size={12}/>记为待办</button>}</div></div></article>;})}{(!quiet||!active)&&run&&(run.mode==='roundtable'||run.status==='failed'||run.status==='cancelled'||run.phase.includes('输出上限'))&&<div className={`run-summary ${run.status==='failed'?'failed':''}`}><Workflow size={16}/><div><strong>{run.mode==='roundtable'?workflows[run.workflowKey??'brainstorm'].name:'聊天状态'}</strong><span>{run.phase}{run.error?` · ${run.error}`:''}</span></div>{run.status==='completed'&&run.mode==='roundtable'?<button onClick={()=>setView('decisions')}>查看成果<ArrowRight size={13}/></button>:<small>{run.calls}/{run.maxCalls} 次调用</small>}</div>}</>}
    {(!quiet||!active)&&run&&<RunTimeline key={run.id} run={run} state={state} act={act}/>}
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
    {!quiet&&run?.status==='running'&&run.participants&&<section className="round-progress" aria-label="参与成员进度">{[...run.participants].sort((a,b)=>a.group-b.group).map(p=>{
     const pending=state.toolActivities.some(a=>a.runId===run.id&&a.agentId===p.agentId&&a.status==='pending');
     return <span key={p.agentId}>第 {p.group} 组 · {state.agents.find(a=>a.id===p.agentId)?.name} · {pending?'等审批':run.waitingForReplies?.includes(p.agentId)?'等成员回复':{waiting:'等待',streaming:'生成中',complete:'已完成',skipped:'略过',failed:'失败'}[p.status]}</span>;
    })}</section>}
    {run&&project?.workspace&&!!project.acceptanceChecks?.length&&<section className="delivery-summary" aria-label="项目验收">
     <h3>项目验收</h3>
     <button disabled={active} onClick={()=>void act('project.acceptance.run',{projectId,runId:run.id}).catch(()=>{})}>运行验收清单</button>
     {run.acceptance&&<><p>检查时间 {new Date(run.acceptance.checkedAt).toLocaleString('zh-CN')}</p><ul>{run.acceptance.results.map((result,index)=><li key={index}>{result.ok?'通过':'失败'} · {result.check.path} · {result.detail}</li>)}</ul></>}
    </section>}
    <ToolActivities items={state.toolActivities.filter(a=>a.projectId===projectId)} state={state} act={act}/><div ref={end}/>
   </div><div className="composer-wrap">{mode==='roundtable'&&<div className={`flow-attached ${flow.color}`}><span>{flow.emoji}</span><div><strong>{flow.name}</strong><small>{flow.steps.join(' → ')}</small></div><button aria-label="退出工作流模式" onClick={()=>setMode('chat')}><X size={15}/></button></div>}{meetingActive&&<div className="delivery-summary" role="status">
 <span>{meeting?.status==='running'?'自动会议进行中，计划 '+new Date(meeting.deadline).toLocaleTimeString('zh-CN',{hour:'2-digit',minute:'2-digit'})+' 收尾':meeting?.status==='draining'?'本轮工作完成后结束会议':'项目管理员正在汇报'}</span>
 {meeting?.status==='running'&&<button onClick={()=>void act('meeting.stop',{projectId}).catch(()=>{})}>结束自动会议</button>}
 </div>}<div className="composer"><textarea ref={input} aria-label="发送给团队" placeholder={mode==='roundtable'?'输入讨论主题…':isDm?`给 ${members[0]?.name??'伙伴'} 发消息…`:'输入消息…'} value={text} onChange={e=>setText(e.target.value)} onKeyDown={e=>{if(e.key==='Enter'&&!e.shiftKey&&!e.nativeEvent.isComposing){e.preventDefault();void send();}}}/>{!!attachments.length&&<div className="attachment-drafts">{attachments.map((item,index)=><span key={index}>{item.name}<button aria-label={'移除 '+item.name} onClick={()=>setAttachments(items=>items.filter((_,i)=>i!==index))}>×</button></span>)}</div>}
 <div className="compose-bar">
  <button className="add-menu-trigger" aria-label="添加与协作" title="添加与协作" popoverTarget="compose-menu"><Plus size={21}/></button>
  <div id="compose-menu" popover="auto" key={projectId} onClick={event=>{
   const target=event.target as HTMLElement;
   if(target.closest('button,input[type=file]')) event.currentTarget.hidePopover();
  }}>
   <div className="menu-caption">添加</div>
   <label className="attachment-picker" title="添加图片或文本文件"><Plus size={17}/>添加图片或文件<input type="file" multiple aria-label="添加图片或文件" accept="image/png,image/jpeg,image/webp,image/gif,text/*,.md,.json,.log,.yaml,.yml,.js,.ts,.py" disabled={active||busy} onChange={e=>{void addAttachments(e.currentTarget.files,projectId);e.currentTarget.value='';}}/></label>
   <div className="menu-caption">项目与协作</div>
   <div className="composer-context">{state.tasks.some(t=>t.projectId===projectId)&&<select className="task-link-picker" aria-label="关联任务" value={runTask?.projectId===projectId?runTask.taskId:''} onChange={e=>setRunTask({projectId,taskId:e.target.value})}><option value="">关联任务</option>{state.tasks.filter(t=>t.projectId===projectId).map(t=><option key={t.id} value={t.id}>{t.title}</option>)}</select>}{!isDm&&mode!=='direct'&&<details className="round-picker"><summary>本轮成员{roundSelection?.projectId===projectId?`（${roundSelection.ids.length}）`:''}</summary><div>{members.map(agent=>{
      const selected=roundSelection?.projectId===projectId?roundSelection.ids:members.map(a=>a.id);
      return <label key={agent.id}><input type="checkbox" checked={selected.includes(agent.id)} disabled={active} onChange={e=>setRoundSelection({projectId,ids:e.target.checked?[...selected,agent.id]:selected.filter(id=>id!==agent.id)})}/>{agent.name}</label>;
     })}</div></details>}<button className="composer-workspace" aria-label={project?.workspace?'更换项目目录':'选择项目目录'} title={project?.workspace??'选择项目目录'} disabled={!project||active} onClick={()=>void act('project.workspace',{projectId}).catch(()=>{})}><span>{project?.workspace?.split(/[\\/]/).filter(Boolean).at(-1)??'选择项目目录'}</span></button>{!isDm&&members.length>=2&&<button onClick={()=>useFlow('coding')}>协同编程</button>}{messages.length>0&&<button onClick={()=>{if(!text.trim())setText('接着当前会话继续，保留已确认的方向，从尚未完成的部分开始。');input.current?.focus();}}>接着做</button>}</div>
   <button onClick={()=>setView('capabilities')}><Settings2 size={16}/>插件与技能</button>
  </div>
  <div className="composer-mode"><select aria-label="工作方式" title="工作方式" disabled={meetingActive} value={workMode} onChange={event=>setWorkMode(event.target.value as WorkMode)}>
   <option value="auto">自动</option><option value="text">仅讨论</option><option value="work">执行任务</option>
  </select><select aria-label="讨论模式" value={mode} onChange={e=>setMode(e.target.value)}><option value="chat">{isDm?'私聊':'自由群聊'}</option><option value="direct">@ 指定伙伴</option><option value="roundtable">协作工作流</option></select>{mode==='direct'&&<select aria-label="发言成员" value={memberId||members[0]?.id||''} onChange={e=>setMemberId(e.target.value)}>{members.map(a=><option key={a.id} value={a.id}>{a.name}</option>)}</select>}</div>
  <div className="compose-actions"><button aria-label="插入表情" onClick={()=>setEmojiOpen(!emojiOpen)}><Smile size={18}/></button><button aria-label="指定伙伴" onClick={()=>{setMode('direct');input.current?.focus();}}><AtSign size={18}/></button><button aria-label="选择工作流" onClick={()=>setView('flows')}><Workflow size={18}/></button>{emojiOpen&&<div className="emoji-popover">{['😊','✨','☕','💡','🌿','👍','🎉','🤔'].map(e=><button key={e} aria-label={`插入${e}`} onClick={()=>{setText(t=>t+e);setEmojiOpen(false);input.current?.focus();}}>{e}</button>)}</div>}
  {active&&!meetingActive?<button className="stop" onClick={()=>void act('run.cancel').catch(()=>{})}><Square size={14}/>停止</button>:<button className="send" aria-label="发送" title="发送 · Enter，换行 · Shift + Enter" disabled={(!text.trim()&&!attachments.length)||busy||!members.length} onClick={()=>void send()}><ArrowUp size={19}/></button>}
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
    {view==='usage'&&<><section className="settings-card appearance-settings">
 <h3>界面外观</h3>
 <label className="quiet-reply"><input type="checkbox" checked={quiet} onChange={e=>{setQuiet(e.target.checked);localStorage.setItem('office.quiet',e.target.checked?'on':'off')}}/>隐藏思考状态，回复完成后一次显示</label>
 <label>背景主题<select value={appearance} onChange={event=>{
  const value=event.target.value as AppearanceTheme;
  setAppearance(value);
  localStorage.setItem('office.appearance',value);
 }}>{Object.entries(appearanceThemes).map(([value,label])=><option key={value} value={value}>{label}</option>)}</select></label>
 </section><div className="stats-grid">{[['成员生成调用',state.usage.calls],['已报告输入 Token',state.usage.inputTokens],['已报告输出 Token',state.usage.outputTokens],['用量未知的 API 调用',state.usage.unknown]].map(([label,value])=><div className="stat-card" key={label}><span>{label}</span><strong>{value}</strong></div>)}</div><div className="settings-card"><h3>讨论控制</h3><label>每轮调用上限 <input type="number" min="2" max="24" value={limit} onChange={e=>setLimit(Math.max(2,Math.min(24,Number(e.target.value)||2)))}/></label><p>同时最多 2 位成员生成；本版本同一时间运行一个讨论。上限包含成员提案、审查和总结。</p><h3>本地数据</h3><code>{state.dataPath}</code><p>SQLite 持久化项目与聊天，密钥单独加密。连接云端 API 时，相关讨论内容将发送到该服务。</p><h3>备份与恢复</h3><p>备份会话、项目和设置。API 密钥留在本机加密存储。</p><div className="cap-actions"><button onClick={()=>void act('data.backup').then(done=>done&&setNotice('备份已保存')).catch(()=>{})}>备份数据</button><button disabled={active} onClick={()=>void act('data.restore').then(done=>{if(done){setProjectId('');setText('');setRoundSelection(undefined);setNotice('备份已恢复，恢复副本：'+done);}}).catch(()=>{})}>恢复备份</button></div><h3>诊断</h3><p>当前版本 {state.appVersion}。诊断报告包含近期运行状态、错误类别和工具失败次数。</p><button onClick={()=>void act('data.diagnostics').then(done=>done&&setNotice('诊断报告已保存')).catch(()=>{})}>导出诊断报告</button></div></>}

   </div>}
  </div>
  {ideOpen&&project&&<ProjectIde key={project.id+':'+project.workspace} project={project} state={state} act={act}
   close={()=>setIdeOpen(false)} openTask={task=>setModal({type:'task',task})}/>}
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
     <form onSubmit={e=>{e.preventDefault();const form=e.currentTarget;const data=new FormData(form);void act('project.memory.add',{projectId,text:data.get('text'),days:data.get('days')}).then(()=>form.reset()).catch(()=>{});}}>
      <label>新增长期记忆<textarea name="text" required maxLength={1000} placeholder="项目规范、偏好或已确认的事实"/></label><label>有效期<select name="days"><option value="0">长期</option>{[7,30,90].map(d=><option key={d} value={d}>{d} 天</option>)}</select></label><button type="submit">保存记忆</button>
     </form>
     <ul>{project?.memory?.map(item=><li key={item.id}>{item.text}<small>{item.sourceRunId?' · 项目经验':''}{item.expiresAt&&(Date.parse(item.expiresAt)<=Date.now()?' · 已过期':' · 有效至 '+new Date(item.expiresAt).toLocaleDateString())}</small><button onClick={()=>void act('project.memory.remove',{projectId,id:item.id}).catch(()=>{})}>移除记忆</button></li>)}</ul>
     <button onClick={()=>void act('project.knowledge.import',{projectId}).catch(()=>{})}>导入文本资料</button>
     <ul>{project?.knowledge?.map(doc=><li key={doc.id}>{doc.name}<button onClick={()=>void act('project.knowledge.remove',{projectId,id:doc.id}).catch(()=>{})}>移除资料</button></li>)}</ul>
    </details>
     {project&&<LearningPanel key={project.id} project={project} state={state} act={act}/>}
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
    </details>{!isDm&&<details className="workbench-settings" key={'meeting-'+projectId}>
 <summary>自动会议</summary>
 {!meetingActive&&<form onSubmit={event=>{
  event.preventDefault();
  const values=Object.fromEntries(new FormData(event.currentTarget));
  void act('meeting.start',{projectId,...values}).catch(()=>{});
 }}>
  <label>会议目标<textarea name="topic" required maxLength={1500} defaultValue={project?.goal}/></label>
  <label>项目管理员<select name="moderatorId" required defaultValue={project?.reviewerId??''}>
   <option value="">选择主持成员</option>
   {members.filter(member=>state.connections.some(connection=>connection.id===member.connectionId&&connection.kind==='api')).map(member=><option key={member.id} value={member.id}>{member.name}</option>)}
  </select></label>
  <label>持续分钟<input type="number" name="minutes" min={1} max={120} defaultValue={10} required/></label>
  <label>工作流<select name="workflow" defaultValue={workflowKey}>{Object.entries(workflows).map(([key,item])=><option key={key} value={key}>{item.name}</option>)}</select></label>
  <button disabled={active||members.length<2||members.length>6}>开始自动会议</button>
 </form>}
 {meeting?.error&&<p role="status">{meeting.error}</p>}
 </details>}<CloudPublish key={projectId} ready={Boolean(project?.workspace)} publish={data=>act('project.cloud.deploy',{projectId,...data})}/><details className="workbench-settings"><summary>本地项目目录</summary><div className="workspace-controls"><button onClick={()=>void act('project.workspace',{projectId}).catch(()=>{})}>{project?.workspace?'更换目录':'选择项目目录'}</button>{project?.workspace&&<><p style={{overflowWrap:'anywhere'}}>{project.workspace}</p><button onClick={()=>void act('project.workspace.clear',{projectId}).catch(()=>{})}>解除绑定</button><button onClick={()=>void act('project.workspace.list',{projectId}).then(files=>setWorkspaceListing({projectId,root:project.workspace!,files:files as string[]})).catch(()=>{})}>查看项目文件</button>{workspaceListing?.projectId===projectId&&workspaceListing.root===project.workspace&&<div className="workspace-browser"><input aria-label="搜索项目文件" placeholder="按名称或路径搜索" value={workspaceQuery} onChange={e=>setWorkspaceQuery(e.target.value)}/><ul>{workspaceListing.files.filter(file=>file.toLowerCase().includes(workspaceQuery.trim().toLowerCase())).slice(0,150).map(file=><li key={file} title={file}>{file}</li>)}{!workspaceListing.files.some(file=>file.toLowerCase().includes(workspaceQuery.trim().toLowerCase()))&&<li>没有匹配文件</li>}</ul></div>}</>}</div></details><div className="section-label">会话成果</div><button className="overview-link" onClick={()=>setView('outcomes')}>查看成果</button><button className="overview-link" onClick={()=>setView('decisions')}><CheckCircle2 size={17}/>团队决策 <b>{decisions.filter(d=>d.status==='pending').length}</b><ArrowRight size={14}/></button><button className="overview-link" onClick={()=>setView('tasks')}><LayoutGrid size={17}/>任务看板 <b>{tasks.filter(t=>t.status!=='done').length}</b><ArrowRight size={14}/></button><button className="overview-link" onClick={()=>setView('flows')}><Workflow size={17}/>发起工作流<ArrowRight size={14}/></button></div><div className="workbench-note"><span>🌱</span><p>灵感不必马上变成任务。<br/>等你准备好了，再往前一步。</p></div><div className="overview-foot"><span className="green-dot"/>变更自动保存到本机</div></aside>}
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
 async function submit(e:React.FormEvent<HTMLFormElement>){e.preventDefault();setPending(true);setError('');const f=new FormData(e.currentTarget),data=Object.fromEntries(f.entries());try{if(modal.type==='project')await save('project.create',{...data,memberIds:f.getAll('memberIds')});if(modal.type==='agent')await save('agent.save',{...data,id:modal.agent?.id});if(modal.type==='connection')await save('connection.save',{...data,id:modal.connection?.id});if(modal.type==='members')await save('project.members',{projectId,memberIds:f.getAll('memberIds'),speakingOrder:Object.fromEntries(f.getAll('memberIds').map(id=>[id,f.get('order:'+id)]))});if(modal.type==='task')await save(modal.task?'task.update':'task.create',{...data,dependsOn:f.getAll('dependsOn'),id:modal.task?.id,projectId});}catch(e){setError(e instanceof Error?e.message:String(e));}finally{setPending(false);}}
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
 {modal.type==='task'&&<><label>任务标题<input name="title" required maxLength={160} autoFocus defaultValue={modal.task?.title} disabled={!!modal.task} placeholder="明确一个可交付的目标"/></label>{!modal.task&&<label>负责人<select name="ownerId"><option value="">暂不分配</option>{state.agents.filter(a=>state.members[projectId]?.includes(a.id)).map(a=><option key={a.id} value={a.id}>{a.name} · {a.role}</option>)}</select></label>}{state.tasks.some(t=>t.projectId===projectId&&t.id!==modal.task?.id)&&<details className="task-dependencies" open={!!modal.task?.dependsOn?.length}>
 <summary>前置任务 · 全部完成后可执行</summary>
 {state.tasks.filter(t=>t.projectId===projectId&&t.id!==modal.task?.id).map(t=><label key={t.id}>
 <input type="checkbox" name="dependsOn" value={t.id} defaultChecked={modal.task?.dependsOn?.includes(t.id)} disabled={!!modal.task&&modal.task.status!=='todo'}/>
 {t.title} · {t.status==='done'?'已完成':'待完成'}</label>)}</details>}
 <label>交付物 / 验收说明<textarea className="artifact-input" name="artifact" maxLength={50000} defaultValue={modal.task?.artifact??modal.artifact} placeholder="保存具体成果，并说明如何验收。" readOnly={modal.task?.status==='done'}/></label>{modal.task&&<label>状态<select name="status" defaultValue={modal.task.status}>{({todo:['todo','doing'],doing:['doing','review'],review:['review','doing','done'],done:['done']}[modal.task.status]).map(s=><option key={s} value={s}>{{todo:'待开始',doing:'进行中',review:'待验收',done:'已完成'}[s]}</option>)}</select></label>}<p className="form-note">任务负责人用于分工记录；本版不会自动执行任务。提交验收前需保存交付物。</p></>}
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
  const hasResult = run.status==='cancelled'||run.timeline?.length || run.acceptance || decisions.some(decision=>decision.runId===run.id)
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
    const activities=state.toolActivities.filter(activity=>activity.projectId===projectId&&activity.runId===run.id&&(activity.serverId==='art'||activity.change||activity.reviewedBy||['failed','denied','pending'].includes(activity.status)));
    const pending=activities.filter(activity=>activity.status==='pending').length;
    return <details key={run.id} open={index===0}>
     <summary>{task?run.topic.slice(0,80)+' · ':''}{run.phase}{pending>0?' · '+pending+' 项待审批':''}</summary>
     <RunTimeline run={run} state={state} act={act}/>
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


import {performance as projectPerformance,projectExcerpts} from '../electron/learning'
import {checkpoint} from '../electron/checkpoint'
function RunTimeline({run,state,act}:{state:Snapshot;act:(action:string,payload?:unknown)=>Promise<any>;run:State['runs'][number]}){
 const agents=state.agents
 const resumable=['interrupted','failed','cancelled'].includes(run.status)&&!state.runs.some(r=>r.resumedFrom===run.id)
 const recovery=resumable?checkpoint(state,run):undefined
 const [pending,setPending]=useState(false)
 async function resume(){
  setPending(true)
  try{await act('run.resume',{projectId:run.projectId,runId:run.id})}catch{}finally{setPending(false)}
 }
 const events=run.timeline??[]
 const issues=events.filter(event=>event.problem).length
 const remaining=Math.max(0,run.maxCalls-run.calls)
 return <details className="execution-log" open={resumable||undefined}>
  <summary>执行时间线 · {run.phase} · {run.calls}/{run.maxCalls} 次调用
   {issues>0&&<b> · {issues} 项异常</b>}
  </summary>
  <p>{new Date(run.createdAt).toLocaleString()} · {run.status==='running'?'剩余 '+remaining+' 次调用':'本轮已结束'}</p>
  {run.status==='running'&&run.waitingForReplies?.length?<p>正在等待回复的成员 · {run.waitingForReplies.map(id=>agents.find(a=>a.id===id)?.name??'已移除成员').join('、')}</p>:null}
  {run.assignments&&Object.keys(run.assignments).length>0&&<section aria-label="本轮分工">
   <strong>本轮分工</strong>
   {run.participants?.map(member=><p key={member.agentId}>
    {agents.find(agent=>agent.id===member.agentId)?.name??'已移除成员'} · {run.assignments?.[member.agentId]??'只读审查'}
   </p>)}
  </section>}
  {run.revisionId&&<p>项目技能 · {run.revisionId.slice(0,8)}</p>}
  {run.status!=='running'&&<details><summary>保存本轮经验</summary>
   <form onSubmit={event=>{
    event.preventDefault()
    const form=event.currentTarget
    const text=new FormData(form).get('text')
    void act('project.memory.add',{projectId:run.projectId,sourceRunId:run.id,text})
     .then(()=>{form.reset();form.closest('details')?.removeAttribute('open')}).catch(()=>{})
   }}>
    <textarea name="text" aria-label="经验内容" required maxLength={1000} placeholder="记录经过验证的做法、适用条件和注意事项"/>
    <button type="submit">保存到当前项目</button>
   </form>
  </details>}
  {run.resumedFrom&&<p>{run.reviewOnly?'从检查点恢复 · 只读核对':'从检查点继续'}</p>}
  {recovery&&<div className="resume-action">
   <p>{recovery.review||!recovery.pending.length?'仅核对已有结果，避免重复执行工具':'待继续 · '+recovery.pending.map(id=>agents.find(a=>a.id===id)?.name??'已移除成员').join('、')} · 新一轮最多 {run.maxCalls} 次调用</p>
   <button className="primary" disabled={!!state.activeRunId||pending} onClick={resume}>{recovery.review||!recovery.pending.length?'只读核对进度':'继续未完成成员'}</button>
  </div>}
  {events.length?<ol>{events.map((event,index)=><li key={index}>
   <time>{new Date(event.at).toLocaleTimeString('zh-CN',{hour12:false})}</time>
   <span>{event.label}{event.problem&&<b>{event.problem}</b>}</span>
  </li>)}</ol>:<p>本次记录仅包含阶段摘要</p>}
 </details>
}

function ProjectIde({project,state,act,close,openTask}: {
 project:Project;state:Snapshot;act:(action:string,payload?:unknown)=>Promise<any>;
 close:()=>void;openTask:(task:Task)=>void;
}) {
 const [tab,setTab]=useState<'files'|'results'>('results');
 const [files,setFiles]=useState<string[]>([]);
 const [query,setQuery]=useState('');
 const [preview,setPreview]=useState<{path:string;text:string;failed?:boolean}>();
 const [status,setStatus]=useState('');
 const revision=useRef(0);
 async function refreshFiles(){
  setStatus('正在读取项目文件…');
  try {
   const entries:string[]=await act('project.workspace.list',{projectId:project.id});
   setFiles(entries.filter(path=>!path.endsWith('/')));
   setStatus('');
  } catch {setStatus('读取项目文件失败');}
 }
 async function openFile(path:string){
  const request=++revision.current;
  setPreview({path,text:'正在读取…'});
  try{
   const text=await act('project.workspace.preview',{projectId:project.id,path});
   if(request===revision.current)setPreview({path,text});
  }catch(error){
   if(request===revision.current)setPreview({path,text:error instanceof Error?error.message:'读取失败',failed:true});
  }
 }
 useEffect(()=>{if(tab==='files'&&project.workspace)void refreshFiles();},[tab,project.workspace]);
 const changed=[...new Set(state.toolActivities.filter(item=>item.projectId===project.id&&item.status==='completed'&&item.change&&!item.change.undone&&item.change.directory===project.workspace).map(item=>item.change!.path))].reverse();
 const matches=files.filter(path=>path.toLowerCase().includes(query.trim().toLowerCase()));
 function showFile(path:string){setTab('files');void openFile(path);}
 return <aside className="project-ide" aria-label="项目 IDE">
  <header><strong>项目 IDE</strong><button aria-label="关闭 IDE" onClick={close}><X size={15}/></button></header>
  <nav aria-label="IDE 页面">
   <button aria-pressed={tab==='results'} onClick={()=>setTab('results')}>产出结果</button>
   <button aria-pressed={tab==='files'} onClick={()=>setTab('files')}>项目文件</button>
  </nav>
  <div className="ide-scroll">
   {tab==='results'?<>
    {changed.length>0&&<section><h3>AI 已写入的文件</h3><ul className="ide-files">
     {changed.map(path=><li key={path}><button title={path} onClick={()=>showFile(path)}>{path}</button></li>)}
    </ul></section>}
    <Outcomes projectId={project.id} state={state} act={act} openTask={openTask}/>
   </>:!project.workspace?<button onClick={()=>void act('project.workspace',{projectId:project.id}).catch(()=>{})}>绑定项目目录</button>:<>
    <div className="ide-filter"><input aria-label="筛选 IDE 文件" placeholder="筛选文件" value={query} onChange={event=>setQuery(event.target.value)}/>
     <button onClick={()=>{void refreshFiles();if(preview)void openFile(preview.path);}}>刷新</button></div>
    {status&&<p role="status">{status}</p>}
    <ul className="ide-files">{matches.slice(0,150).map(path=><li key={path}><button aria-pressed={preview?.path===path} title={path} onClick={()=>void openFile(path)}>{path}</button></li>)}</ul>
    {!status&&!matches.length&&<p>没有匹配的文件</p>}
    {matches.length>150&&<p>显示前 150 个结果，可按路径筛选。</p>}
    {preview&&<section className="ide-preview"><h3>{preview.path}</h3>{preview.failed?<p role="alert">{preview.text}</p>:<pre tabIndex={0}>{preview.text||'空文件'}</pre>}</section>}
   </>}
  </div>
 </aside>;
}

import {createPortal} from 'react-dom'
import {useEffect as studioEffect} from 'react'
import './studio.css'
import {Image as ArtImage,Layers as Frames,Box as Solid,User as Figure,Footprints as Motion,WandSparkles as Effects,AudioLines as Sound,SquarePlay as ArtFilm} from 'lucide-react'
import {Mountain, PanelRight, RotateCcw, Aperture, FolderOpen as StudioFolder} from 'lucide-react'
const rooms=[
 {name:'地形编辑器',icon:Mountain,modes:['地形编辑器'],hint:'调整地形起伏，在 Blender 中继续编辑'},
 {name:'图片',icon:ArtImage,modes:['本地图形','本地贴图','图片','UI','贴图'],hint:'绘制图形、界面和贴图'},
 {name:'序列帧动画',icon:Frames,modes:['本地序列帧','序列帧动画'],hint:'描述动作、帧数、排列和透明背景'},
 {name:'静态模型',icon:Solid,modes:['本地模型','本地场景','3D 模型'],hint:'制作场景、建筑和道具'},
 {name:'角色模型',icon:Figure,modes:['本地角色','本地绑定','角色模型','动作绑定'],hint:'设计角色比例、服装和绑定姿势'},
 {name:'角色动画',icon:Motion,modes:['本地动作','骨骼动画','角色动画'],hint:'指定角色、动作、时长和循环方式'},
 {name:'特效',icon:Effects,modes:['本地特效','特效'],hint:'描述粒子、颜色、扩散轨迹和持续时间'},
 {name:'音频',icon:Sound,modes:['本地音频','音频'],hint:'描述音效或配乐、节奏和时长'},
 {name:'视频',icon:ArtFilm,modes:['本地视频','视频'],hint:'描述镜头、画幅、场景和时长'}
]
const figureParts=[[0,2,1,1],[0,.9,1.1,1.2],[-.75,.9,.33,1.15],[.75,.9,.33,1.15],[-.3,-.3,.45,1.2],[.3,-.3,.45,1.2]].map(([x,y,w,h],i)=>({shape:'box',x,y,w,h,d:i ? 0.55 : 1,color:['#edbb91','#417ca5','#417ca5','#417ca5','#344052','#344052'][i]}))
function Studio({projectId,act,close}:any){
 const local=['本地模型','本地图形']
 const [draft,D]=useState<Record<string,string>>({'本地角色':JSON.stringify(figureParts,null,2),'本地模型':JSON.stringify(tree,null,2),'本地图形':JSON.stringify(badge,null,2)})
 const [settings,updateSettings]=useState({duration:2,rate:2,color:'#ffac42'})
 const [library,setLibrary]=useState(true)
 const [search,setSearch]=useState('')
 const [terrain,setTerrain]=useState(terrainDefaults)
 const [angle,A]=useState(35)
 const [kind,K]=useState('本地模型'),[rows,R]=useState<any[]>([]),[cfg,C]=useState<any>({}),[item,I]=useState<any>(),[preview,P]=useState(''),[msg,M]=useState(''),[busy,B]=useState(false),[prompt,T]=useState(''),[source,S]=useState('')
 const call=(a:string,p:any={})=>act('art.'+a,{projectId,kind,...p})
 const production=kind.startsWith('本地')&&draft[kind]===undefined
 const modelSource=kind==='本地场景'?'本地模型':['本地绑定','本地动作'].includes(kind)?'本地角色':''
 const room=rooms.find(r=>r.modes.includes(kind))??rooms[2]
 const assets=rows.filter(x=>!x.config&&room.modes.includes(x.kind))
 const [notes,N]=useState<Record<string,string>>({})
 function choose(next:string){
  if(next===kind)return
  setSearch('');N({...notes,[kind]:prompt});T(notes[next]??'');K(next);I(undefined);P('');M('')
 }
 const refresh=()=>call('list').then((items:any[])=>{R(items);return items})
 const visibleAssets=assets.filter(asset=>asset.prompt.toLowerCase().includes(search.trim().toLowerCase()))
 const canRotate=!!modelSource||['地形编辑器','本地角色','本地模型'].includes(kind)
 studioEffect(()=>{refresh().catch((e:Error)=>M(e.message));const t=setInterval(()=>refresh().catch(()=>{}),6000);return()=>clearInterval(t)},[])
 studioEffect(()=>C({...(rows.find(x=>x.config&&x.kind===kind)||{}),key:''}),[kind,rows.find(x=>x.config&&x.kind===kind)?.id])
 studioEffect(()=>{let live=true;P('');if(item&&!item.url)call('preview',item).then((v:string)=>{if(live)P(v)}).catch((e:Error)=>M(e.message));return()=>{live=false}},[item])
 async function run(a:string,p:any){B(true);M('处理中…');try{const result=await call(a,p);const updated=await refresh()
 if(a==='generate'){
  const saved=updated.find((asset:{config?:boolean,kind:string,id:string})=>!asset.config&&asset.kind===kind&&String(result).includes(asset.id))
  if(saved){I(saved);setSearch('');setLibrary(true)}
  M(saved?'已存入资产库':result)
 }else M(result||'操作完成')
 if(a==='save')C({...cfg,key:''})}catch(e){M(String(e))}finally{B(false)}}
 return createPortal(<dialog className="studio" ref={d=>{if(d&&!d.open)d.showModal()}} onCancel={close}>
 <div className="studioHead"><Aperture size={18}/><strong>美术工作台</strong><span> /　{room.name}</span>
 <button aria-pressed={library} onClick={()=>setLibrary(!library)}><PanelRight size={15}/>资产库</button>
 <button aria-label="关闭工作台" onClick={close}>×</button></div>
 <div className={library?"studioBody":"studioBody wide"}><div className="artRail" aria-label="美术工具">{rooms.map(r=><button key={r.name} disabled={busy} aria-pressed={room===r} onClick={()=>choose(r.modes[0])}><r.icon size={19} strokeWidth={1.7}/>{r.name}</button>)}</div>
 <div className="artControls"><h3>{room.name}</h3>
 {room.modes.length>1&&<select aria-label="制作方式" disabled={busy} value={kind} onChange={e=>choose(e.target.value)}>{room.modes.map(m=><option key={m} value={m}>{m} · {m.startsWith('本地')?'离线':'API'}</option>)}</select>}
 {production?<>
 <input placeholder="作品名称" value={prompt} onChange={e=>T(e.target.value)}/>
 {modelSource?<button onClick={()=>choose(modelSource)}>编辑{modelSource}部件</button>:<small>{{本地序列帧:'弹跳球 · 每秒 12 帧，透明底六列图集',本地视频:'光环短片 · 192 × 192',本地特效:'光环粒子 · 透明底六列图集',本地音频:'合成提示音 · 44.1 kHz',本地贴图:'平铺纹理 · 512 × 512'}[kind]}</small>}
 {!['本地绑定','本地场景'].includes(kind)&&<>
 {kind!=='本地贴图'&&<label>时长 {settings.duration} 秒<input type="range" min="1" max="5" value={settings.duration} onChange={e=>updateSettings({...settings,duration:+e.target.value})}/></label>}
 {kind!=='本地序列帧'&&<label>频率 {settings.rate}<input type="range" min="1" max="12" value={settings.rate} onChange={e=>updateSettings({...settings,rate:+e.target.value})}/></label>}
 {!modelSource&&kind!=='本地音频'&&<label>主色<input type="color" style={{height:40}} value={settings.color} onChange={e=>updateSettings({...settings,color:e.target.value})}/></label>}
 </>}
 <button className="make" disabled={busy} onClick={()=>{try{run('generate',{...settings,prompt,parts:modelSource?JSON.parse(draft[modelSource]):[]})}catch{M('请检查模型部件')}}}>本地制作</button><p role="status">{msg}</p></>:kind==='地形编辑器'?<>
 <input placeholder="地形名称" value={prompt} onChange={e=>T(e.target.value)}/>
 {([['seed','种子',-9999,9999,1],['size','宽度',1,200,1],['height','起伏',0,100,.1],['resolution','网格密度',8,96,1]] as const).map(([field,label,min,max,step])=><label key={field}>{label} · {terrain[field]}<input type={field==='seed'?'number':'range'} min={min} max={max} step={step} value={terrain[field]} onChange={e=>setTerrain({...terrain,[field]:Number(e.target.value)})}/></label>)}
 <button disabled={busy} onClick={()=>run('blender.version',{})}>检测 Blender</button>
 <button className="make" disabled={busy} onClick={()=>run('generate',{terrain,prompt})}>生成 Blender 地形</button>
 <p role="status">{msg}</p></>:draft[kind]!==undefined?<><h3>{kind} · 离线</h3>
 <input placeholder="作品名称" value={prompt} onChange={e=>T(e.target.value)}/>
 <small>{kind!==local[1]?'组合 box、cone、cylinder。x y z 定位，w h d 调整尺寸。':'512 × 512 画布，支持 rect、ellipse 和 text。'}</small>
 <Parts mesh={kind!==local[1]} data={draft[kind]} change={v=>D({...draft,[kind]:v})}/><details><summary>高级参数</summary><textarea aria-label="部件参数" spellCheck={false} style={{height:'42vh',fontFamily:'Consolas,monospace'}} value={draft[kind]} onChange={e=>D({...draft,[kind]:e.target.value})}/></details>
 <button className="make" disabled={busy} onClick={()=>{try{run('generate',{prompt,parts:JSON.parse(draft[kind])})}catch{M('请检查 JSON 格式')}}}>另存到资产库</button><p>{msg}</p></>:<><small>需要配置对应的生成 API</small><textarea placeholder={room.hint} value={prompt} onChange={e=>T(e.target.value)}/><input placeholder="参考图或模型 URL（可选）" value={source} onChange={e=>S(e.target.value)}/>
 <details key={kind} open={!cfg.config}><summary>接口设置 · {cfg.model||kind}</summary>
 {Object.entries({url:'完整 POST 地址',model:'模型 ID',key:'Bearer 密钥，留空沿用同地址密钥',body:'额外 JSON 参数，如 {}',poll:'异步查询地址，如 /tasks/{id}',path:'结果路径，如 data.output.model'}).map(([key,label])=><label key={key}>{label}<input type={key==='key'?'password':'text'} value={cfg[key]||''} onChange={e=>C({...cfg,[key]:e.target.value})}/></label>)}
 <label><input type="checkbox" checked={!!cfg.ai} onChange={e=>C({...cfg,ai:e.target.checked})}/>允许项目 AI 申请调用</label><button disabled={busy} onClick={()=>run('save',cfg)}>保存接口</button></details>
 <button className="make" disabled={busy||!prompt.trim()} onClick={()=>run('generate',{prompt,source})}>使用已保存接口生成{kind}</button><small>调用服务可能收费</small><p role="status">{msg}</p></>}</div>
 <div className="stage">
 <div className="stageBar"><span>{modelSource?'模型预览':item?'资产预览':'创作预览'}</span>
 {canRotate&&<button title="恢复默认视角" onClick={()=>A(35)}><RotateCcw size={13}/>{angle}°</button>}</div>
 <div className="artCanvas">{kind==='地形编辑器'&&<><LocalView kind={kind} data={JSON.stringify(terrain)} angle={angle}/><input type="range" aria-label="旋转地形" min="0" max="360" value={angle} onChange={e=>A(+e.target.value)}/></>}{draft[kind]!==undefined&&<><LocalView kind={kind} data={draft[kind]} angle={angle}/>{kind!==local[1]&&<input type="range" aria-label="旋转模型" min="0" max="360" value={angle} onChange={e=>A(+e.target.value)}/>}</>} {modelSource&&<LocalView kind={modelSource} data={draft[modelSource]} angle={angle}/>}
 {preview&&(preview.startsWith('data:audio')?<audio controls src={preview} style={{maxWidth:'100%'}}/>:preview.startsWith('data:video')?<video controls loop src={preview} style={{maxWidth:'100%'}}/>:<img src={preview} alt="作品"/>)}
 {canRotate&&modelSource&&<input aria-label="旋转场景" type="range" min="0" max="360" value={angle} onChange={e=>A(+e.target.value)}/>}
 {!preview&&!modelSource&&!draft[kind]&&kind!=='地形编辑器'&&<div className="artEmpty"><room.icon size={36} strokeWidth={1.3}/>{busy?'正在制作…':item?'打开作品链接查看':production?'设置参数后点击本地制作':'配置接口后生成作品'}</div>}
 </div><div className="stageFooter">{item?<><strong title={item.prompt}>{item.prompt}</strong>{item.formats?item.formats.map((format:string)=><button key={format} onClick={()=>run('open',{id:item.id,format})}>导出 {format.toUpperCase()}</button>):<>{item.terrain&&<button onClick={()=>run('open',{...item,format:'glb'})}>导出 GLB</button>}<button onClick={()=>run('open',item)}>{item.terrain?'保存 Blender 工程':item.parts?'导出已保存版本':item.url?'打开作品链接':'保存图片'}</button></>}{item.url&&<button onClick={()=>S(item.url)}>用作参考</button>}</>:<span>{canRotate?'拖动滑块旋转视角':kind}</span>}</div></div>
 {library&&<div className="artLibrary"><h3>资产库 <small>{assets.length}</small></h3>
 <input type="search" value={search} placeholder="搜索当前分类" onChange={e=>setSearch(e.target.value)}/>
 {visibleAssets.map(x=><button key={x.id} aria-pressed={item?.id===x.id} onClick={()=>{K(x.kind);I(x);T(x.prompt);if(x.settings){
 const {duration,rate,color,parts}=x.settings
 updateSettings({duration,rate,color})
 if(parts.length)D({...draft,[x.kind==='本地场景'?'本地模型':'本地角色']:JSON.stringify(parts,null,2)})
 }if(x.terrain)setTerrain(x.terrain);if(x.parts)D({...draft,[x.kind]:JSON.stringify(x.parts,null,2)})}}><strong>{x.prompt.slice(0,45)}</strong>
 {x.verification&&<small>{x.verification.ok?'回读通过':'验收失败'} · {x.verification.detail}</small>}<small>{x.formats?.join(' / ')||x.kind} · {new Date(x.time).toLocaleDateString()}</small></button>)}
 {!visibleAssets.length&&<div className="artEmpty"><StudioFolder size={24}/>{assets.length?'没有匹配的作品':'此分类暂无作品'}</div>}</div>}</div></dialog>,document.body)
}

import {build,tree,badge,terrainMesh,terrainDefaults} from '../electron/localArt'
function LocalView({kind,data,angle}:{kind:string,data:string,angle:number}){
 try{
  const input=JSON.parse(data)
  const {faces,file,ext}=kind==='地形编辑器'?(()=>{
   const {vertices,indices}=terrainMesh(input)
   return {file:'',ext:'mesh',faces:indices.map(ids=>({points:ids.map(i=>vertices[i]),color:'#78a762'}))}
  })():build(kind,input)
  if(ext==='svg')return <img alt="矢量预览" src={'data:image/svg+xml,'+encodeURIComponent(file)}/>
  const a=angle*Math.PI/180,c=Math.cos(a),s=Math.sin(a)
  const polygons=faces.map(({points,color})=>{
   const pts=points.map(([x,y,z])=>{const depth=x*s+z*c;return [x*c-z*s,depth*.42-y*.907,depth*.907+y*.42]})
   return {pts,color,z:pts.reduce((v,p)=>v+p[2],0)/pts.length}
  }).sort((a,b)=>a.z-b.z)
  const pts=polygons.flatMap(p=>p.pts),xs=pts.map(p=>p[0]),ys=pts.map(p=>p[1])
  const x=Math.min(...xs),y=Math.min(...ys),w=Math.max(...xs)-x,h=Math.max(...ys)-y,pad=Math.max(w,h)*.09
  return <svg style={{width:'100%',height:'44vh'}} viewBox={[x-pad,y-pad,w+2*pad,h+2*pad].join(' ')}>{polygons.map(({pts,color},i)=><polygon key={i} points={pts.map(p=>p.slice(0,2).join(',')).join(' ')} fill={color} stroke="#15191c55" strokeWidth={pad*.013} style={{filter:'brightness('+(0.86+i%3*.11)+')'}}/>)}</svg>
 }catch(e){return <p>无法预览 · {String(e)}</p>}
}
function Parts({data,mesh,change}:{data:string,mesh:boolean,change:(s:string)=>void}){
 let parts:any[]
 try{parts=JSON.parse(data);if(!Array.isArray(parts)||parts.some(p=>!p||typeof p!=='object'))return null}catch{return null}
 const save=(list:any[])=>change(JSON.stringify(list,null,2))
 return <>{(mesh?['box','cone','cylinder']:['rect','ellipse','text']).map(shape=><button key={shape} onClick={()=>save([...parts,{shape,x:mesh?0:160,y:mesh?0:220,w:mesh?1:120,h:mesh?1:48,color:'#55bfa1',...(mesh?{z:0,d:1}:shape==='text'?{text:'标题'}:{})}])}>＋ {shape}</button>)}
 {parts.map((p,i)=><details key={i}><summary>{i+1}　{String(p.shape)}</summary>
 {['x','y','w','h',...(mesh?['z','d']:p.shape==='text'?['text']:[]),'color'].map(f=><label key={f}>{f}<input type={f==='color'?'color':f==='text'?'text':'number'} step="any" style={{height:34}} value={String(p[f]??(f==='d'?p.w:0))} onChange={e=>save(parts.map((v,j)=>j===i?{...v,[f]:e.target.type==='number'?Number(e.target.value):e.target.value}:v))}/></label>)}
 <button onClick={()=>save(parts.filter((_,j)=>j!==i))}>移除此部件</button></details>)}</>
}



function LearningPanel({state,project,act}:{
 state:Snapshot
 project:Project
 act:(action:string,payload:unknown)=>Promise<unknown>
}){
 const [query,setQuery]=useState('')
 const revisions=project.playbook??[]
 const active=revisions.find(r=>r.id===project.activeRevision)
 const [draft,setDraft]=useState(active?.text??'')
 const results=query.trim()?projectExcerpts(state,project.id,query):[]
 const metrics=projectPerformance(state,project)
 const select=(id:string)=>act('project.skill.select',{projectId:project.id,id})
  .then(()=>setDraft(revisions.find(r=>r.id===id)?.text??'')).catch(()=>{})
 return <details className="workbench-settings learning">
  <summary>项目经验与能力评测</summary>
  <label>试查项目资料<input type="search" value={query} maxLength={200} placeholder="输入任务关键词" onChange={e=>setQuery(e.target.value)}/></label>
  {query.trim()&&!results.length&&<p>暂无匹配的有效资料</p>}
  {results.map((result,i)=><details key={i}>
   <summary>{result.label} · {result.sourceId?.slice(0,8)}</summary>
   <p>{result.chunk}</p>
  </details>)}
  <h4>最近 50 轮 · 当前项目</h4>
  <p>验收通过 {metrics.passed} / {metrics.checked} 轮</p>
  <small>回复统计排除模拟消息。工具成功表示调用完成。</small>
  {metrics.agents.map(agent=><div key={agent.id}>
   <strong>{agent.name}</strong>
   <p>回复 {agent.complete}/{agent.total} · 超时 {agent.timeouts} · 工具 {agent.successful}/{agent.tools}</p>
  </div>)}
  <h4>项目补充技能</h4>
  <select aria-label="项目技能版本" value={project.activeRevision??''} onChange={e=>void select(e.target.value)}>
   <option value="">停用</option>
   {revisions.map((r,i)=><option key={r.id} value={r.id}>v{i+1} · {r.id.slice(0,8)} · {new Date(r.createdAt).toLocaleDateString()}</option>)}
  </select>
  {metrics.suggestion&&<button disabled={draft.includes(metrics.suggestion)} onClick={()=>setDraft([draft,metrics.suggestion].filter(Boolean).join('\n'))}>将改进建议加入草稿</button>}
  <textarea aria-label="项目技能草稿" rows={5} value={draft} maxLength={2400} placeholder="写下此项目成员应遵循的操作方法" onChange={e=>setDraft(e.target.value)}/>
  <button disabled={!draft.trim()||draft.length>2400||active?.text===draft.trim()} onClick={()=>void act('project.skill.publish',{projectId:project.id,text:draft}).catch(()=>{})}>发布并从下一轮启用</button>
 </details>
}
