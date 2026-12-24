/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import type { OfficeWindow, WordTabPosition } from '@mokrew/contracts/desktop-bridge';
import { isList, documentTab, finite, optionalText, position as validPosition, record } from './values.js';
import {BrowserWindow,ipcMain,screen,type IpcMainInvokeEvent} from 'electron';
import {randomUUID} from 'node:crypto';
import { documentFormat } from '@mokrew/contracts/file-format';
import type { SheetWindowInfo } from '@mokrew/contracts/workbook-window';

type TabInfo={type:'document';resource:string;name:string;localFile?:string;workspaceId?:string;sessionId?:string};
type Frame = OfficeWindow<TabInfo>;
export function installOfficeWindows(primary:BrowserWindow,authorize:(event:IpcMainInvokeEvent)=>BrowserWindow,
  create:()=>BrowserWindow,load:(child:BrowserWindow)=>Promise<void>,flush:(child:BrowserWindow)=>unknown,
  reveal:(child:BrowserWindow)=>void,headless:boolean,finished:()=>boolean){
  const children=new Map<BrowserWindow,Frame>();
  const documents=new Map<BrowserWindow,{active?:string;tabs:TabInfo[]}>();
  const opening=new Map<BrowserWindow,{ready:()=>void;cancel:()=>void}>();
  const saving=new Set<BrowserWindow>();
  const windowGroup=randomUUID();
  const workbooks=new Map<BrowserWindow,TabInfo>();
  type Placement={window:BrowserWindow;bounds:Electron.Rectangle;maximized:boolean;minimized:boolean};
  let serial=1,primaryHidden=false;
  let arranged:Placement[]=[];
  let comparison:{placements:Placement[];linked:boolean}|undefined;
  const participants=()=>[...(!primaryHidden?[primary]:[]),...children.keys()].filter(w=>!w.isDestroyed());
  const comparing=(owner:BrowserWindow)=>comparison?.placements.some(p=>p.window===owner)??false;
  function report(owner:BrowserWindow):SheetWindowInfo[] {
    const windows=participants().filter(w=>children.get(w)?.kind!=='word'||workbooks.has(w));
    return windows.map(w=>{
      const tab=workbooks.get(w);
      const peers=tab?windows.filter(peer=>workbooks.get(peer)?.resource===tab.resource):[];
      const title=tab?tab.name+(peers.length>1?':'+(peers.indexOf(w)+1):''):w.getTitle();
      return {id:w.id,title,bounds:w.getBounds(),focused:w.isFocused(),current:owner===w,ready:!!tab,
        ...(tab&&owner===w?{windowGroup}:{}),
        paired:comparing(w),linked:comparing(w)&&!!comparison?.linked};
    });
  }
  function wordReport(owner:BrowserWindow) {
    return participants().flatMap(win=>{
      const group=documents.get(win);
      const tab=group?.tabs.find(tab=>tab.resource===group.active);
      return tab?[{id:win.id,title:tab.name,current:owner===win,minimized:win.isMinimized(),
        arranged:arranged.some(p=>p.window===win),bounds:win.getBounds()}]:[];
    });
  }
  function updateDocuments(){
    for(const w of participants())if(documents.has(w))w.webContents.send('mokrew/word-links',wordReport(w));
  }
  function broadcast(){
    for(const win of participants())win.webContents.send('mokrew/sheet-links',report(win));
  }
  function restoreComparison(){
    const saved=comparison;
    comparison=undefined;
    restore(saved?.placements??[]);
  }
  function placement(window:BrowserWindow):Placement {
    return {window,bounds:window.getNormalBounds(),minimized:window.isMinimized(),maximized:window.isMaximized()};
  }
  function restore(placements:Placement[]){
    for(const {window:win,bounds,maximized,minimized} of placements){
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
    const titleHeight=documents.get(owner)?.active?Math.max(24,owner.getBounds().height-owner.getContentBounds().height):24;
    // Top/left tile belongs to the initiator. In a cascade it is the last, frontmost window.
    const ordered=windows.filter(w=>w!==owner);
    if(mode==='cascade')ordered.push(owner);
    else ordered.unshift(owner);
    ordered.forEach((w,i)=>{
      if(w.isMinimized())w.restore();
      if(w.isMaximized())w.unmaximize();
      const bounds={...area};
      if(mode==='cascade'){
        const step=Math.max(0,Math.min(titleHeight,Math.floor(Math.min(area.width-440,area.height-340)/Math.max(1,n-1))));
        bounds.x+=step*i;bounds.y+=step*i;bounds.width-=step*(n-1);bounds.height-=step*(n-1);
      }else{
        const horizontal=mode==='horizontal',axis=horizontal?'y':'x',dim=horizontal?'height':'width';
        const start=Math.floor(area[dim]*i/n),end=Math.floor(area[dim]*(i+1)/n);
        bounds[axis]+=start;bounds[dim]=end-start;
      }
      w.setBounds(bounds);
      // Geometry alone leaves the middle title under a previously raised window.
      if(mode==='cascade'&&n>2&&w!==owner)reveal(w);
    });
    reveal(owner);
  }
  async function open(kind:Frame['kind'],tab:TabInfo,position?:WordTabPosition) {
    const child=create();
    children.set(child,{slot:++serial,tab,kind,...(position !== undefined && { position })});
    child.on('close',event=>{
      if(finished())return;
      event.preventDefault();
      if(kind==='word'&&!saving.has(child)){
        child.webContents.send('mokrew/word-activate',null);
        return;
      }
      void Promise.resolve(flush(child)).then(()=>{if(!child.isDestroyed())child.destroy()})
        .catch((e: unknown)=>{saving.delete(child);if(!headless)void import('electron').then(({dialog})=>dialog.showErrorBox('Mokrew',String(e)))});
    });
    child.once('closed',()=>{
      opening.get(child)?.cancel();
      children.delete(child);workbooks.delete(child);documents.delete(child);saving.delete(child);
      arranged=arranged.filter(p=>p.window!==child);
      if(comparing(child))restoreComparison();
      if(!children.size&&primaryHidden&&!finished()){primaryHidden=false;reveal(primary)}
      broadcast();updateDocuments();
    });
    let timer:ReturnType<typeof setTimeout>|undefined;
    try{
      // Do not relinquish a tab until its editor has actually mounted.
      const ready=kind==='word'?new Promise<void>((resolve,reject)=>{
        const cancel=()=>reject(Error('无法在新窗口中打开文稿。'));
        opening.set(child,{ready:resolve,cancel});
        timer=setTimeout(cancel,30000);
      }):Promise.resolve();
      await Promise.all([load(child),ready]);
      if(child.isDestroyed())throw Error('窗口已关闭。');
      reveal(child);
    }catch(e){if(!child.isDestroyed())child.destroy();throw e}
    finally{opening.delete(child);clearTimeout(timer)}
  }
  function wordTab(value:unknown):value is TabInfo {
    return documentTab(value) && /.do[ct][xm]$/iu.test(value.name);
  }
  ipcMain.handle('mokrew/word-workspace',async(event,action:string,arg:unknown)=>{
    const owner=authorize(event);
    const state=documents.get(owner);
    if(action==='bind'){
      if (!record(arg) || !optionalText(arg.active)) throw Error('无效的文稿窗口。');
      const {active,tabs}=arg;
      if(!isList(tabs)||!tabs.every(wordTab)||active&&!tabs.some(t=>t.resource===active))
        throw Error('无效的文稿窗口。');
      documents.set(owner,{...(active !== undefined && { active }),tabs});
      if(active&&children.get(owner)?.tab.resource===active)opening.get(owner)?.ready();
      updateDocuments();
    }else if(action==='move'){
      if (!record(arg) || (arg.position !== undefined && !validPosition(arg.position))) throw Error('无效的文稿位置。');
      const {resource,position}=arg;
      const tab=state?.tabs.find(t=>t.resource===resource);
      if(!state||!tab||state.tabs.length<2||!tab.localFile)throw Error('请选择打开的本地文稿。');
      await open('word',tab,position);
    }else if(action==='close'){
      if(children.get(owner)?.kind!=='word'||state?.tabs.length)throw Error('文稿仍处于打开状态。');
      saving.add(owner);
      setImmediate(()=>{if(!owner.isDestroyed())owner.close()});
    }else if(action==='locate'){
      if (!record(arg)) return false;
      const {localFile,workspaceId,sessionId}=arg;
      if(!localFile)return false;
      for(const win of participants())if(win!==owner){
        const tab=documents.get(win)?.tabs.find(t=>t.localFile===localFile&&t.workspaceId===workspaceId&&t.sessionId===sessionId);
        if(tab){reveal(win);win.webContents.send('mokrew/word-activate',tab.resource);return true}
      }
      return false;
    }else if(action!=='list'){
      const words=participants().filter(win=>documents.get(win)?.active);
      const i=words.indexOf(owner),n=words.length;
      if(i<0)throw Error('请选择打开的文稿。');
      if(action==='focus'||action==='previous'||action==='next'){
        const win=action==='focus'?words.find(w=>w.id===arg):words[(i+n+(action==='previous'?-1:1))%n];
        if(win)reveal(win);
      }else if(action==='reset'){
        restore(arranged);arranged=[];reveal(owner);
      }else if(['vertical','horizontal','cascade'].includes(action)&&n>1){
        arranged=words.map(win=>arranged.find(p=>p.window===win)??placement(win));
        arrange(action,owner,words);
      }else throw Error('无法排列文稿窗口。');
      updateDocuments();
    }
    return wordReport(owner);
  });
  function tabInfo(arg:unknown) {
    const tab=arg;
    if(!documentTab(tab)||documentFormat(tab.name)!=='xlsx')
      throw Error('请选择打开的本地工作簿。');
    return tab;
  }
  ipcMain.handle('mokrew/sheet-window',async(event,action:string,arg:unknown)=>{
    const owner=authorize(event);
    if(action==='close'){
      if(children.get(owner)?.kind!=='sheet')throw Error('只能在独立窗口中关闭。');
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
      await open('sheet',tab);
    }else if(action==='focus'){
      const win=participants().find(w=>w.id===arg);if(win)reveal(win);
    }else if(['vertical','horizontal','cascade','reset','pair','sync'].includes(action)){
      const windows=participants().filter(w=>workbooks.has(w));
      if(!windows.includes(owner))throw Error('请选择打开的本地工作簿。');
      if(action==='pair'){
        const wasPaired=comparing(owner);
        restoreComparison();
        if(!wasPaired){
          const {target,zoom}=record(arg) ? arg : {};
          const other=windows.find(w=>w!==owner&&(!target||w.id===target));
          if(!other){broadcast();throw Error('请先新建一个工作簿窗口。')}
          const pair=[owner,other];
          comparison={linked:true,placements:pair.map(placement)};
          arrange('vertical',owner,pair);
          if(typeof zoom==='number'&&Number.isFinite(zoom)&&zoom>=10&&zoom<=400)
            other.webContents.send('mokrew/sheet-scroll',{zoom});
        }
      }else if(action==='reset'||action==='sync'){
        if(!comparison||!comparing(owner))throw Error('请先打开并排比较。');
        if(action==='sync')comparison.linked=!comparison.linked;
        else {
          const pair=comparison.placements.map(p=>p.window);
          if (!pair[0]) throw Error('请先打开并排比较。');
          arrange('vertical',pair[0],pair);
          if(owner!==pair[0])reveal(owner);
        }
      }else{
        restoreComparison();
        arrange(action,owner,windows);
      }
      broadcast();
    }else if(action==='scroll'){
      const p=arg;
      if(comparison?.linked&&comparing(owner)&&record(p)&&finite(p.x)&&finite(p.y)){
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
    }else if(action!=='list')throw Error('未知的工作簿窗口操作。');
    return report(owner);
  });
  return {children,linked:()=>!!comparison?.linked,hidePrimary:async()=>{
    await flush(primary);if(comparing(primary))restoreComparison();primaryHidden=true;primary.hide();broadcast();updateDocuments();
  }};
}
