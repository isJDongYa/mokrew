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
import { isList } from './values.js';
import { app, BrowserWindow, clipboard, ipcMain, Menu, type IpcMainInvokeEvent, type MenuItemConstructorOptions } from 'electron';

type Row = [section:string, group:string, label:string, enabled:boolean, checked:boolean|null, separated?:boolean, subgroup?:string];
type MenuOwner = { token:string; version:number; menu:Menu };

// These actions already have document keyboard bindings. Present the same
// shortcuts in the active menu only. Never register application-wide hotkeys.
function accelerator(section:string,label:string):string|undefined {
  if(section==='文件'||section==='File'){
    if(label==='设置…'||label==='Settings…')return 'Command+,';
    if(label==='新建…'||label==='New…')return 'Command+N';
    if(label==='打开'||label==='Open')return 'Command+O';
    if(label==='关闭'||label==='Close')return 'Command+W';
    if(label==='打印'||label==='Print')return 'Command+P';
    if(label==='保存'||label==='Save')return 'Command+S';
    if(label==='另存为'||label==='Save as'||label==='Save As')return 'Command+Shift+S';
  }
  if(section==='编辑'||section==='Edit'){
    if(label==='复制'||label==='Copy')return 'Command+C';
    if(label==='剪切'||label==='Cut')return 'Command+X';
    if(label==='粘贴'||label==='Paste')return 'Command+V';
    if(label==='选择性粘贴…'||label==='Paste special…')return 'Control+Command+V';
    if(label==='全选'||label==='Select all')return 'Command+A';
    if(label==='查找…'||label==='Find…')return 'Command+F';
    if(label==='定位…'||label==='Go to…')return 'Command+G';
    if(label==='撤销'||label==='Undo'||label==='无法撤销'||label==='Cannot undo')return 'Command+Z';
    if(label==='重做'||label==='Redo'||label==='无法重做'||label==='Cannot redo')return 'Command+Y';
  }
  return undefined;
}

function menuRows(payload:unknown):Row[] {
  const label=(s:unknown)=>typeof s==='string' && s.length<=160 && !/[\u0000-\u001f\u007f]/u.test(s);
  const row = (value: unknown): value is Row => {
    if (!isList(value) || value.length < 5 || value.length > 7) return false;
    const [section, group, title, enabled, checked, separated, subgroup] = value;
    return label(section) && !!section && label(group) && label(title) && !!title && typeof enabled === 'boolean'
      && (checked === null || typeof checked === 'boolean') && (value.length < 6 || typeof separated === 'boolean')
      && (value.length < 7 || (!!group && label(subgroup) && !!subgroup));
  };
  if (!isList(payload) || payload.length > 1200 || !payload.every(row)) throw new Error('文稿菜单内容无效');
  return payload;
}

// The renderer contributes captions and state only. No accelerator, selector,
// command payload or executable code is accepted from a document window.
export function bindWordMenu(authorize:(event:IpcMainInvokeEvent)=>BrowserWindow,installCli?:()=>void) {
  if(process.platform!=='darwin')return;
  const initial=Menu.getApplicationMenu();
  const menus=new WeakMap<BrowserWindow,MenuOwner>();
  const bound=new WeakSet<BrowserWindow>();
  let current:Menu|null=initial;
  function select(owner:BrowserWindow|undefined) {
    const next=owner && !owner.isDestroyed()?menus.get(owner)?.menu??initial:initial;
    if(next!==current)Menu.setApplicationMenu(current=next);
  }
  app.on('browser-window-focus',(_event,owner)=>select(owner));
  ipcMain.handle('mokrew/word-menu',(event,token:unknown,version:unknown,payload:unknown)=>{
    const owner=authorize(event);
    if(typeof token!=='string'||!/^[0-9a-f-]{36}$/iu.test(token)||typeof version!=='number'||!Number.isSafeInteger(version))
      throw new Error('文稿菜单身份无效');
    if(!bound.has(owner)){
      bound.add(owner);
      owner.webContents.on('did-start-navigation',details=>{
        if(details.isMainFrame&&!details.isSameDocument){
          menus.delete(owner);
          if(owner.isFocused())select(owner);
        }
      });
      owner.once('closed',()=>{menus.delete(owner);select(BrowserWindow.getFocusedWindow()??undefined)});
    }
    const prior=menus.get(owner);
    if(prior?.token===token && prior.version>=version)return;
    const rows=menuRows(payload);
    if(!rows.length) {
      if(prior?.token===token)menus.delete(owner);
    }else {
      const sections=new Map<string,Map<string,MenuItemConstructorOptions[]>>();
      rows.forEach(([section,group,label,enabled,checked,separated,subgroup],index)=>{
        let contents=sections.get(section);
        if(!contents)sections.set(section,contents=new Map<string, MenuItemConstructorOptions[]>());
        let entries=contents.get(group);
        if(!entries)contents.set(group,entries=[]);
        if(subgroup) {
          const branch=entries.find(item=>item.label===subgroup&&Array.isArray(item.submenu));
          if(branch&&Array.isArray(branch.submenu))entries=branch.submenu;
          else {
            const children:MenuItemConstructorOptions[]=[];
            entries.push({label:subgroup,submenu:children});
            entries=children;
          }
        }
        const shortcut=group?undefined:accelerator(section,label);
        if(separated&&entries.length)entries.push({type:'separator'});
        entries.push({label,enabled,...(shortcut?{accelerator:shortcut}:{}),
          ...(checked===null?{}:{type:'checkbox',checked}),click:item=>{
          // Cocoa toggles checkboxes before invoking the handler. The next
          // document revision, including a failed command, owns the real state.
          if(checked!==null)item.checked=checked;
          const active=menus.get(owner);
          if(!enabled||owner.isDestroyed()||!owner.isFocused()||active?.token!==token||active.version!==version)return;
          owner.webContents.send('mokrew/word-menu-command',token,version,index);
        }});
      });
      const application:MenuItemConstructorOptions[]=[{role:'about'},{type:'separator'}];
      const template:MenuItemConstructorOptions[]=[{role:'appMenu',submenu:application}];
      let help:MenuItemConstructorOptions|undefined;
      let windows:MenuItemConstructorOptions|undefined;
      for(const [label,contents] of sections) {
        const submenu:MenuItemConstructorOptions[]=[];
        for(const [group,entries] of contents) {
          if(!group){
            for(const item of entries){
              if(item.accelerator==='Command+,')application.push(item,{type:'separator'});
              else submenu.push(item);
            }
          }
          else submenu.push({label:group,submenu:entries});
        }
        if((label==='编辑'||label==='Edit')&&!submenu.some(item=>item.accelerator==='Command+A')) {
          submenu.push({type:'separator'},{role:'cut'},{role:'copy'},{role:'paste'},{role:'selectAll'});
        }
        if(label==='帮助'||label==='Help')help={role:'help',label,submenu};
        else if(label==='窗口'||label==='Window')windows={role:'windowMenu',label,submenu:[
          {role:'minimize'},{role:'zoom'},{type:'separator'},...submenu,{type:'separator'},{role:'front'},
        ]};
        else template.push({label,submenu});
      }
      if(installCli){
        const tools=template.find(item=>item.label==='工具'||item.label==='Tools');
        const cli={label:'安装命令行入口',click:installCli};
        if(tools&&Array.isArray(tools.submenu))tools.submenu.push({type:'separator'},cli);
        else template.push({label:'工具',submenu:[cli]});
      }
      application.push({role:'services'},{type:'separator'},{role:'hide'},{role:'hideOthers'},{role:'unhide'},
        {type:'separator'},{role:'quit'});
      template.push(windows??{role:'windowMenu'},help??{role:'help'});
      const menu=Menu.buildFromTemplate(template);
      const edit=menu.items.find(item=>item.label==='编辑'||item.label==='Edit')?.submenu;
      if (edit) {
        // Availability depends both on the document target and on a clipboard
        // format the DOCX editor accepts. Do not read the payload to test this.
        const paste=edit.items.filter(item=>item.enabled && !item.role &&
          (item.accelerator==='Command+V'||item.accelerator==='Control+Command+V'));
        if (paste.length) {
          let generation=0;
          const refresh=()=>{
            const query=++generation;
            const formats=['text/plain','text/html','image/png','image/jpeg','image/gif'];
            void Promise.all(formats.map(format=>clipboard.has(format))).then(status=>{
              if (query===generation && !owner.isDestroyed()) {
                for (const item of paste) item.enabled=status.some(Boolean);
              }
            }).catch(()=>{/* Unknown availability leaves the user command available. */});
          };
          edit.on('menu-will-show',refresh);
          refresh();
        }
      }
      menus.set(owner,{token,version,menu});
    }
    if(owner.isFocused())select(owner);
  });
}
