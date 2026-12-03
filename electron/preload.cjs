const {contextBridge,ipcRenderer}=require('electron');
contextBridge.exposeInMainWorld('office',{
  call:(action,payload)=>ipcRenderer.invoke('office:call',action,payload),
  subscribe:(callback)=>{const listener=()=>callback();ipcRenderer.on('office:changed',listener);return()=>ipcRenderer.removeListener('office:changed',listener);}
});
