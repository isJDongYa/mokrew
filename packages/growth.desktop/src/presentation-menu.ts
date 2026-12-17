import { app,BrowserWindow,Menu,type MenuItemConstructorOptions } from 'electron';

type Item=MenuItemConstructorOptions;
type Snapshot={owner:BrowserWindow;token:string;menu:Menu};
const snapshots=new WeakMap<BrowserWindow,Snapshot>();

// Only the current first-party window may publish its menu. Command IDs
// go back to that window, never to a shell or the file system.
export function installPresentationMenu(installCli:()=>Promise<void>) {
  const original=Menu.getApplicationMenu();
  const isMac=process.platform==='darwin';
  let displayed:Menu|null=original;
  const show=(window:BrowserWindow|null)=>{
    const target=(window&&snapshots.get(window)?.menu)??original;
    if(!isMac||target===displayed)return;
    Menu.setApplicationMenu(target);
    displayed=target;
  };
  if(isMac){
    app.on('browser-window-focus',(_event,owner)=>show(owner));
    app.on('browser-window-created',(_event,owner)=>owner.once('closed',()=>show(BrowserWindow.getFocusedWindow())));
  }
  return (owner:BrowserWindow,payload:unknown)=>{
    if(!isMac)return;
    if(payload==null){
      snapshots.delete(owner);
      if(owner.isFocused()||!BrowserWindow.getFocusedWindow())show(owner);
      return;
    }
    if(typeof payload!=='string'||payload.length>65536)throw new Error('Invalid presentation menu');
    const {token,items}=JSON.parse(payload);
    if(typeof token!=='string'||token.length>100||!Array.isArray(items))throw new Error('Invalid presentation commands');
    let n=0;
    const compile=(spec:unknown,depth=0):Item=>{
      if(!spec || typeof spec!=='object'||depth>3||++n>340)throw new Error('Invalid menu entry');
      const {label,id,enabled,checked,children,radio,shortcut}=spec as Record<string,unknown>;
      if(typeof label!=='string'||label.length>512)throw new Error('Invalid presentation label');
      if(Array.isArray(children))return {label,submenu:children.map(child=>compile(child,depth+1))};
      if(typeof id!=='string'||id.length>160)throw new Error('Invalid command identifier');
      const item:Item={label,enabled:enabled!==false,click:()=>{
        if(!owner.isDestroyed() && owner.isFocused() && snapshots.get(owner)?.token===token){
          owner.webContents.send('mokrew/presentation-command',token,id);
        }
      }};
      if(typeof checked==='boolean'){
        item.type=radio?'radio':'checkbox';
        item.checked=checked;
      }
      if(typeof shortcut==='string'&&['F5','Shift+F5','CmdOrCtrl+S','CmdOrCtrl+Shift+S','CmdOrCtrl+P',
        'CmdOrCtrl+Z','CmdOrCtrl+Shift+Z','CmdOrCtrl+F','CmdOrCtrl+W'].includes(shortcut)){
        item.accelerator=shortcut;
      }
      return item;
    };
    const entries=items.map((item:unknown)=>compile(item)) as [Item,Item,Item,Item,Item,Item,Item,Item,Item,Item];
    const [file,edit,view,insert,format,tools,showMenu,workspace,windowMenu,help]=entries;
    if(entries.length!==10||!entries.every(item=>Array.isArray(item.submenu)))throw new Error('Invalid presentation menu bar');
    const extra=(item:Item,...rest:Item[]):Item=>({...item,submenu:[...item.submenu as Item[],{type:'separator'},...rest]});
    const prefs=(file.submenu as Item[]).find(entry=>entry.label==='演示偏好设置'||entry.label==='Presentation preferences');
    const application:Item={label:app.name,submenu:[
      {role:'about'},...(prefs?[prefs]:[]),{type:'separator'},{role:'services'},{type:'separator'},
      {role:'hide'},{role:'hideOthers'},{role:'unhide'},{type:'separator'},{role:'quit'},
    ]};
    const menu=Menu.buildFromTemplate([
      application,file,
      extra(edit,{role:'cut'},{role:'copy'},{role:'paste'},{role:'selectAll'}),
      extra(view,{role:'togglefullscreen'}),insert,format,
      app.isPackaged?extra(tools,{label:'安装命令行入口',click:()=>{void installCli()}}):tools,
      showMenu,workspace,extra(windowMenu,{role:'minimize'},{role:'zoom'},{role:'front'}),help,
    ]);
    snapshots.set(owner,{owner,token,menu});
    if(owner.isFocused()||!BrowserWindow.getFocusedWindow())show(owner);
  };
}
