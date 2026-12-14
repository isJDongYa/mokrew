import {BrowserWindow, desktopCapturer,ipcMain,screen,shell,systemPreferences,type IpcMainInvokeEvent} from 'electron';
import {setTimeout as delay} from 'node:timers/promises';

type TabInfo={type:'document';resource:string;name:string};
type Frame={slot:number;tab:TabInfo};
export function installSheetWindows(primary:BrowserWindow,authorize:(event:IpcMainInvokeEvent)=>BrowserWindow,
  create:()=>BrowserWindow,load:(child:BrowserWindow)=>Promise<void>,flush:(child:BrowserWindow)=>unknown,
  reveal:(child:BrowserWindow)=>void,headless:boolean,finished:()=>boolean){
  const children=new Map<BrowserWindow,Frame>();
  let serial=1,linked=false,primaryHidden=false;
  const original=new Map<BrowserWindow,Electron.Rectangle>();
  const participants=()=>[...(!primaryHidden?[primary]:[]),...children.keys()].filter(w=>!w.isDestroyed());
  const report=()=>participants().map(w=>({id:w.id,title:w.getTitle(),bounds:w.getBounds(),focused:w.isFocused(),linked}));
  function broadcast(){
    if(participants().length<2)linked=false;
    for(const win of participants())win.webContents.send('mokrew/sheet-links',linked);
  }
  function arrange(mode:string,owner:BrowserWindow){
    const windows=participants(),n=windows.length;
    if(n<2)throw Error('请先新建一个工作簿窗口。');
    const area=screen.getDisplayMatching(owner.getBounds()).workArea;
    windows.forEach((w,i)=>{
      if(w.isMaximized())w.unmaximize();
      if(w.isMinimized())w.restore();
      if(mode==='reset'){
        const saved=original.get(w);if(saved)w.setBounds(saved);
        original.delete(w);return;
      }
      if(!original.has(w))original.set(w,w.getBounds());
      const bounds={...area};
      if(mode==='cascade'){
        bounds.x+=24*i;bounds.y+=24*i;bounds.width-=24*(n-1);bounds.height-=24*(n-1);
      }else{
        const horizontal=mode==='horizontal',axis=horizontal?'y':'x',dim=horizontal?'height':'width';
        const start=Math.floor(area[dim]*i/n),end=Math.floor(area[dim]*(i+1)/n);
        bounds[axis]+=start;bounds[dim]=end-start;
      }
      w.setBounds(bounds);
    });
    reveal(owner);
  }
  ipcMain.handle('mokrew/sheet-window',async(event,action:string,arg:unknown)=>{
    const owner=authorize(event);
    if(action==='close'){
      if(!children.has(owner))throw Error('只能在独立窗口中关闭。');
      setImmediate(()=>{if(!owner.isDestroyed())owner.close()});
      return [];
    }
    if(action==='open'){
      const tab=arg as TabInfo;
      if(tab?.type!=='document'||typeof tab.resource!=='string'||typeof tab.name!=='string'||!tab.name.toLowerCase().endsWith('.xlsx'))
        throw Error('请选择打开的本地工作簿。');
      const child=create();
      children.set(child,{slot:++serial,tab});
      child.on('close',e=>{
        if(finished())return;
        e.preventDefault();
        void Promise.resolve(flush(child)).then(()=>{if(!child.isDestroyed())child.destroy()}).catch(e=>{if(!headless)void import('electron').then(({dialog})=>dialog.showErrorBox('Mokrew',String(e)))});
      });
      child.once('closed',()=>{
        children.delete(child);original.delete(child);
        if(!children.size&&primaryHidden&&!finished()){primaryHidden=false;reveal(primary)}
        broadcast();
      });
      try{await load(child);reveal(child)}catch(e){child.destroy();throw e}
    }else if(action==='focus'){
      const win=participants().find(w=>w.id===arg);if(win)reveal(win);
    }else if(['vertical','horizontal','cascade','reset','pair'].includes(action))arrange(action,owner);
    else if(action==='sync'){
      if(participants().length<2)throw Error('请先新建一个工作簿窗口。');
      linked=!linked;broadcast();
    }else if(action==='scroll'){
      const p=arg as {x:number;y:number};
      if(linked&&Number.isFinite(p?.x)&&Number.isFinite(p?.y)){
        for(const peer of participants())if(peer!==owner)peer.webContents.send('mokrew/sheet-scroll',{x:p.x,y:p.y});
      }
      return [];
    }
    return report();
  });
  ipcMain.handle('mokrew/sheet-capture',async(event,hide:boolean,settings:boolean)=>{
    const owner=authorize(event);
    if(settings){
      if(process.platform==='darwin'&&!headless)await shell.openExternal('x-apple.systempreferences:com.apple.preference.security?Privacy_ScreenCapture');
      return {status:'settings'};
    }
    const display=screen.getDisplayMatching(owner.getBounds());
    const permission=()=>process.platform==='darwin'?systemPreferences.getMediaAccessStatus('screen'):'granted';
    if(headless||permission()==='denied'||permission()==='restricted')return {status:'permission'};
    try{
      if(hide){owner.hide();await delay(250)}
      const width=Math.floor(display.size.width*display.scaleFactor),height=Math.floor(display.size.height*display.scaleFactor);
      const sources=await desktopCapturer.getSources({types:['screen'],thumbnailSize:{width,height}});
      const capture=sources.find(s=>s.display_id===String(display.id))??(sources.length===1?sources[0]:undefined);
      if(!capture||capture.thumbnail.isEmpty()||permission()!=='granted')return {status:'permission'};
      return {status:'ok',image:capture.thumbnail.toDataURL()};
    }finally{if(hide)reveal(owner)}
  });
  return {children,linked:()=>linked,hidePrimary:async()=>{
    await flush(primary);primaryHidden=true;primary.hide();broadcast();
  }};
}
