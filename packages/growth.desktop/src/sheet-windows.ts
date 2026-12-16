import {BrowserWindow, desktopCapturer,ipcMain,screen,shell,systemPreferences,type IpcMainInvokeEvent} from 'electron';
import {randomUUID} from 'node:crypto';
import {setTimeout as delay} from 'node:timers/promises';

type TabInfo={type:'document';resource:string;name:string};
type Frame={slot:number;tab:TabInfo};
export function installSheetWindows(primary:BrowserWindow,authorize:(event:IpcMainInvokeEvent)=>BrowserWindow,
  create:()=>BrowserWindow,load:(child:BrowserWindow)=>Promise<void>,flush:(child:BrowserWindow)=>unknown,
  reveal:(child:BrowserWindow)=>void,headless:boolean,finished:()=>boolean){
  const children=new Map<BrowserWindow,Frame>();
  const windowGroup=randomUUID();
  const workbooks=new Map<BrowserWindow,TabInfo>();
  type Placement={window:BrowserWindow;bounds:Electron.Rectangle;maximized:boolean;minimized:boolean};
  let serial=1,primaryHidden=false;
  let comparison:{placements:Placement[];linked:boolean}|undefined;
  const participants=()=>[...(!primaryHidden?[primary]:[]),...children.keys()].filter(w=>!w.isDestroyed());
  const comparing=(owner:BrowserWindow)=>comparison?.placements.some(p=>p.window===owner)??false;
  function report(owner:BrowserWindow) {
    const windows=participants();
    return windows.map(w=>{
      const tab=workbooks.get(w);
      const peers=tab?windows.filter(peer=>workbooks.get(peer)?.resource===tab.resource):[];
      const title=tab?tab.name+(peers.length>1?':'+(peers.indexOf(w)+1):''):w.getTitle();
      return {id:w.id,title,bounds:w.getBounds(),focused:w.isFocused(),current:owner===w,ready:!!tab,
        ...(tab&&owner===w?{windowGroup}:{}),
        paired:comparing(w),linked:comparing(w)&&!!comparison?.linked};
    });
  }
  function broadcast(){
    for(const win of participants())win.webContents.send('mokrew/sheet-links',report(win));
  }
  function restoreComparison(){
    const saved=comparison;
    comparison=undefined;
    for(const {window:win,bounds,maximized,minimized} of saved?.placements??[]){
      if(win.isDestroyed())continue;
      if(win.isMinimized())win.restore();
      if(win.isMaximized())win.unmaximize();
      win.setBounds(bounds);
      if(maximized)win.maximize();
      if(minimized)win.minimize();
    }
  }
  function arrange(mode:string,owner:BrowserWindow,windows:BrowserWindow[]){
    const area=screen.getDisplayMatching(owner.getBounds()).workArea;
    const n=windows.length;
    // Top/left tile belongs to the initiator. In a cascade it is the last, frontmost window.
    const ordered=windows.filter(w=>w!==owner);
    if(mode==='cascade')ordered.push(owner);
    else ordered.unshift(owner);
    ordered.forEach((w,i)=>{
      if(w.isMinimized())w.restore();
      if(w.isMaximized())w.unmaximize();
      const bounds={...area};
      if(mode==='cascade'){
        const step=Math.max(0,Math.min(24,Math.floor(Math.min(area.width-440,area.height-340)/Math.max(1,n-1))));
        bounds.x+=step*i;bounds.y+=step*i;bounds.width-=step*(n-1);bounds.height-=step*(n-1);
      }else{
        const horizontal=mode==='horizontal',axis=horizontal?'y':'x',dim=horizontal?'height':'width';
        const start=Math.floor(area[dim]*i/n),end=Math.floor(area[dim]*(i+1)/n);
        bounds[axis]+=start;bounds[dim]=end-start;
      }
      w.setBounds(bounds);
    });
    reveal(owner);
  }
  function tabInfo(arg:unknown) {
    const tab=arg as TabInfo;
    if(tab?.type!=='document'||typeof tab.resource!=='string'||!tab.resource||typeof tab.name!=='string'||!tab.name.toLowerCase().endsWith('.xlsx'))
      throw Error('请选择打开的本地工作簿。');
    return tab;
  }
  ipcMain.handle('mokrew/sheet-window',async(event,action:string,arg:unknown)=>{
    const owner=authorize(event);
    if(action==='close'){
      if(!children.has(owner))throw Error('只能在独立窗口中关闭。');
      setImmediate(()=>{if(!owner.isDestroyed())owner.close()});
      return [];
    }
    if(action==='bind'){
      const tab=tabInfo(arg);
      if(comparing(owner)&&workbooks.get(owner)?.resource!==tab.resource)restoreComparison();
      workbooks.set(owner,tab);
      broadcast();
    }else if(action==='unbind'){
      if(workbooks.get(owner)?.resource===arg){
        if(comparing(owner))restoreComparison();
        workbooks.delete(owner);
        broadcast();
      }
    }else if(action==='open'){
      const tab=tabInfo(arg);
      const child=create();
      children.set(child,{slot:++serial,tab});
      child.on('close',e=>{
        if(finished())return;
        e.preventDefault();
        void Promise.resolve(flush(child)).then(()=>{if(!child.isDestroyed())child.destroy()}).catch(e=>{if(!headless)void import('electron').then(({dialog})=>dialog.showErrorBox('Mokrew',String(e)))});
      });
      child.once('closed',()=>{
        children.delete(child);workbooks.delete(child);
        if(comparing(child))restoreComparison();
        if(!children.size&&primaryHidden&&!finished()){primaryHidden=false;reveal(primary)}
        broadcast();
      });
      try{await load(child);reveal(child)}catch(e){child.destroy();throw e}
    }else if(action==='focus'){
      const win=participants().find(w=>w.id===arg);if(win)reveal(win);
    }else if(['vertical','horizontal','cascade','reset','pair','sync'].includes(action)){
      const windows=participants().filter(w=>workbooks.has(w));
      if(!windows.includes(owner))throw Error('请选择打开的本地工作簿。');
      if(action==='pair'){
        const wasPaired=comparing(owner);
        restoreComparison();
        if(!wasPaired){
          const {target,zoom}=(arg??{}) as {target?:number;zoom?:number};
          const other=windows.find(w=>w!==owner&&(!target||w.id===target));
          if(!other){broadcast();throw Error('请先新建一个工作簿窗口。')}
          const pair=[owner,other];
          comparison={linked:true,placements:pair.map(window=>({window,bounds:window.getNormalBounds(),
            minimized:window.isMinimized(),maximized:window.isMaximized()}))};
          arrange('vertical',owner,pair);
          if(typeof zoom==='number'&&Number.isFinite(zoom)&&zoom>=10&&zoom<=400)
            other.webContents.send('mokrew/sheet-scroll',{zoom});
        }
      }else if(action==='reset'||action==='sync'){
        if(!comparison||!comparing(owner))throw Error('请先打开并排比较。');
        if(action==='sync')comparison.linked=!comparison.linked;
        else {
          const pair=comparison.placements.map(p=>p.window);
          arrange('vertical',pair[0]!,pair);
          if(owner!==pair[0])reveal(owner);
        }
      }else{
        restoreComparison();
        arrange(action,owner,windows);
      }
      broadcast();
    }else if(action==='scroll'){
      const p=arg as {x:number;y:number};
      if(comparison?.linked&&comparing(owner)&&Number.isFinite(p?.x)&&Number.isFinite(p?.y)){
        for(const {window:peer} of comparison.placements)if(peer!==owner&&!peer.isDestroyed())
          peer.webContents.send('mokrew/sheet-scroll',{x:p.x,y:p.y});
      }
      return [];
    }else if(action==='changed'){
      const tab=workbooks.get(owner);
      if(tab&&typeof arg==='number'&&Number.isSafeInteger(arg))for(const peer of participants())
        if(peer!==owner&&workbooks.get(peer)?.resource===tab.resource)
          peer.webContents.send('mokrew/sheet-scroll',{revision:arg});
      return [];
    }
    return report(owner);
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
  return {children,linked:()=>!!comparison?.linked,hidePrimary:async()=>{
    await flush(primary);if(comparing(primary))restoreComparison();primaryHidden=true;primary.hide();broadcast();
  }};
}
