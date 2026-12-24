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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { createDocumentFile } from '@mokrew/workbench/ui/panel-tools';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { toolOwnerArgs, type Tab } from '@mokrew/workbench/workbench';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readSavedFile = reader(shape({path: text, existingVersion: optional(text)}), 'document.save');

export function confirmPresentationReplace(app:Workbench,path:string):Promise<boolean> {
  const caption=officeLabel(app,['替换已有文件？','Replace the existing file?']);
  const modal=element('dialog','editor-close-dialog pptx-replace-target');
  modal.setAttribute('aria-label',caption);
  modal.append(element('header','',caption),element('p','',path));
  const actions=element('div','actions');
  const cancel=button(app.tr('cancel'),()=>modal.close('cancel'),undefined,'flat-button');
  cancel.autofocus=true;
  actions.append(cancel,button(officeLabel(app,['替换','Replace']),()=>modal.close('replace'),undefined,'primary-button'));
  modal.append(actions);
  document.body.append(modal);
  return new Promise(resolve=>{
    modal.addEventListener('close',()=>{ modal.remove();resolve(modal.returnValue==='replace') },{once:true});
    modal.showModal();
  });
}

type Source = { id:string; path?:string; revision:number; name:string };
type Pane = 'navigation'|'notes';
export function pptxFileActions(app:Workbench,tab:Tab,source:Source,
    prepare:()=>Promise<Source|undefined>, shown:(area:Pane)=>boolean,toggle:(area:Pane)=>void) {
  const workspace=tab.workspaceId;
  const scope={workspace,id:source.id,...toolOwnerArgs(tab)};
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const open=(path:string,readOnly=false)=>app.openPath(path,workspace,undefined,tab,readOnly);
  const key=app.storage(':pptx-files:'+(workspace??''));
  const stored=localStorage.getItem(key+':default')??'';
  const defaultReadOnly=localStorage.getItem(key+':read-only')==='true';
  const choose=(label:string,done:(path:string,readOnly:boolean)=>void,mode=false)=>{
    const readOnly=input(local('只读打开','Open read-only'));
    readOnly.type='checkbox';
    readOnly.checked=defaultReadOnly;
    let selected='';
    openPathPicker(app, {kind:'file',title:label,accept:app.tr('confirm'),...optionalField('workspace', workspace),
      ...optionalField('extra', mode?field(local('只读打开','Open read-only'),readOnly):undefined),
      async confirm([path]) {
        if (mode && !/\.pptx$/iu.test(path)) throw new Error(local('请选择 .pptx 演示文稿','Choose a .pptx presentation'));
        if (!mode && !/\.(?:pptx|potx)$/iu.test(path)) throw new Error(local('请选择 .potx 模板或 .pptx 演示文稿','Choose a .potx template or .pptx presentation'));
        selected=path;
      },
      accepted:async()=>{ if(selected)done(selected,readOnly.checked) },
    });
  };
  const presentationPath=(path:string)=>{
    if (/\.pptx$/iu.test(path))return path;
    if (/\.[^\\/]+$/u.test(path))throw new Error(local('请使用 .pptx 扩展名','Use the .pptx extension'));
    return path+'.pptx';
  };
  const copyLabel=local('保存演示文稿副本','Save presentation copy');
  const createLabel=local('新建演示文稿','New presentation');
  const openLabel=local('打开演示文稿','Open presentation');
  const prefsLabel=local('演示偏好设置','Presentation preferences');
  const templateLabel=local('从本地模板新建','New from local template');
  const save=(from?:Source,template?:string)=>{
    let created='';
    openPathPicker(app, {kind:'save',title:from&&!template?copyLabel:createLabel,accept:app.tr('save'),
      ...optionalField('path', source.path),...optionalField('workspace', workspace),name:from&&!template?source.name.replace(/\.(?:pptx|potx|ppsx)$/iu,local('-副本.pptx','-copy.pptx')):local('新演示文稿.pptx','Presentation.pptx'),
      async confirm([name]){
        const path=presentationPath(name);
        if (!from) {
          created=await createDocumentFile(app, {path,pptxInitialSlides:1},workspace);
          return;
        }
        const saveCopy=(overwriteVersion?:string)=>app.api('document.save',
          {...scope,path,copy:'pptx-copy',revision:from.revision,overwriteVersion,template}).then(readSavedFile);
        const check=await saveCopy();
        if (check.existingVersion) {
          if (!await confirmPresentationReplace(app,check.path)) throw new Error(local('未替换文件，请更改名称或取消。','No file replaced. Choose another name or cancel.'));
          await saveCopy(check.existingVersion);
        }
        if (template)created=check.path;
      },
      async accepted(){ if(created)await open(created) },
    });
  };
  const create=(template?:string)=>app.act(async()=>{
    const active=await prepare();
    if (active)save(template?active:undefined,template);
  });
  function preferences() {
    const dialog=element('dialog','editor-close-dialog pptx-file-preferences');
    dialog.setAttribute('aria-label',prefsLabel);
    dialog.append(element('header','',prefsLabel));
    function checkbox(name:string,checked:boolean) {
      const control=input(name);control.type='checkbox';control.checked=checked;
      dialog.append(field(name,control));
      return control;
    }
    dialog.append(element('strong','',local('当前工作区','Current workspace')));
    const readOnly=checkbox(local('默认只读打开演示文稿','Open presentations read-only by default'),defaultReadOnly);
    const template=input(local('默认模板','Default template'),stored);
    template.readOnly=true;
    const chooseTemplate=textButton(local('选择模板','Choose template'),()=>choose(templateLabel,path=>{template.value=path}),'folder-open');
    const reset=textButton(local('清除模板','Clear template'),()=>{template.value=''},'x');
    dialog.append(field(local('默认模板','Default template'),template),chooseTemplate,reset);
    dialog.append(element('strong','',local('本稿视图','Current presentation view')));
    const nav=checkbox(local('显示导航窗格','Show navigation pane'),shown('navigation'));
    const notes=checkbox(local('显示备注窗格','Show notes pane'),shown('notes'));
    const actions=element('div','actions');
    actions.append(button(app.tr('cancel'),()=>dialog.close(),undefined,'flat-button'),button(app.tr('confirm'),()=>{
      localStorage.setItem(key+':read-only',String(readOnly.checked));
      localStorage.setItem(key+':default',template.value);
      dialog.close();
      if (shown('navigation')!==nav.checked)toggle('navigation');
      if (shown('notes')!==notes.checked)toggle('notes');
    },undefined,'primary-button'));
    dialog.append(actions);
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});
    document.body.append(dialog);dialog.showModal();readOnly.focus();
  }
  const copy: MenuAction = {
    label: copyLabel, icon: 'files',
    run: () => app.act(async () => {
      const active = await prepare();
      if (active) save(active);
    }),
  };
  const items: MenuAction[] = [
    {label:createLabel,icon:'presentation',run:()=>create()},
    {label:templateLabel,icon:'folder-open',run:()=>choose(templateLabel,path=>create(path))},
    {label:local('从默认模板新建','New from default template'),disabled:!stored,icon:'file-plus',run:()=>create(stored)},
    {label:openLabel,icon:'folder-open',run:()=>choose(openLabel,(path,readOnly)=>app.act(async()=>{if(await prepare())await open(path,readOnly)}),true)},
    copy,
    {label:prefsLabel,icon:'settings-2',run:preferences},
  ];
  return { items, copy };
}

const recentKey=(app:Workbench,tab:Tab)=>app.storage(':pptx-files:'+(tab.workspaceId??'')+':recent');
function recentPaths(app:Workbench,tab:Tab):string[] {
  try {
    const raw:unknown=JSON.parse(localStorage.getItem(recentKey(app,tab))??'[]');
    return isList(raw)?raw.filter((p):p is string=>typeof p==='string'&&/\.pptx$/iu.test(p)).slice(0,10):[];
  } catch { return [] }
}

export function rememberPresentation(app:Workbench,tab:Tab,path:string) {
  const paths=[path,...recentPaths(app,tab).filter(p=>p!==path)].slice(0,10);
  try { localStorage.setItem(recentKey(app,tab),JSON.stringify(paths)) } catch { /* The file is already open. */ }
}

export function recentPresentations(app:Workbench,tab:Tab,prepare:()=>Promise<void>) {
  const caption=officeLabel(app,['最近打开的演示文稿','Recent presentations']);
  const panel=element('section','menu pptx-recent-files');
  panel.setAttribute('aria-label',caption);
  panel.append(element('div','menu-label',caption));
  const paths=recentPaths(app,tab);
  if (!paths.length) {
    panel.append(element('small','muted',officeLabel(app,['暂无记录','No recent presentations'])));
    return panel;
  }
  for (const path of paths) {
    const label=path.split(/[\\/]/u).at(-1)??path;
    const row=textButton(label,()=>{
      app.popups.closeAll();
      app.act(async()=>{
        await prepare();
        const readOnly=localStorage.getItem(app.storage(':pptx-files:'+(tab.workspaceId??'')+':read-only'))==='true';
        await app.openPath(path,tab.workspaceId,undefined,tab,readOnly);
      });
    },'presentation');
    row.dataset.pptxRecent=path;
    row.title=path;
    row.setAttribute('aria-description',path);
    panel.append(row);
  }
  const clear=textButton(officeLabel(app,['清空最近打开记录','Clear recent presentations']),()=>{
    localStorage.removeItem(recentKey(app,tab));
    app.popups.closeAll();
  },'history');
  panel.append(element('hr','menu-separator'),clear);
  return panel;
}
