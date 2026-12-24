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
import { button, element, field, icon, type MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { optionalField, records, type Fields } from '@mokrew/contracts/field-values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { wordFolderCaption } from './word-open-document.js';

export type WordFileAction = MenuAction & {
  protectedCopy?: MenuAction;
  otherFormat?: MenuAction;
  fileCommand?: 'new' | 'open' | 'save' | 'saveAs' | 'pdf' | 'image' | 'print' | 'preview' | 'protect' |
    'history' | 'compress' | 'reviewCopy' | 'inspect' | 'final' | 'download' | 'preferences';
};

export function openWordFileMenu(app: Workbench, anchor: HTMLElement, actions: WordFileAction[],
  recent: () => { path: string; name: string }[], open: (path: string) => void, cancel: () => void, manualDuplex: () => void,
  extension: string): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const panel = element('div', 'menu word-file-menu');
  panel.setAttribute('role', 'menu');
  panel.setAttribute('aria-label', local('文件', 'File'));
  const commands = element('div', 'word-file-commands');
  const files = element('div', 'word-file-recent');
  const secondary = element('div', 'word-file-submenu');
  secondary.hidden = true;
  secondary.setAttribute('role', 'menu');
  panel.append(commands, files, secondary);
  const controller = new AbortController();
  let chosen = false;
  let current: HTMLButtonElement | undefined;
  let initial: HTMLButtonElement | undefined;
  const branches = new Map<HTMLButtonElement, MenuAction[]>();

  function invoke(action: MenuAction) {
    if (action.disabled) return;
    chosen = true;
    close();
    // Restore the captured paper range before a command reads the selection or
    // opens a modal. A file switch manages its own focus.
    if (action === create || create?.children?.includes(action) || action === saveWord || action === command('save') || action === print || action === preview ||
        action === manual || action === pdf || action === image || action === originalImages || action === saveAs || action === saveAs?.otherFormat ||
        action === protect || action === protect?.protectedCopy || action === history || action === command('compress') || action === command('final') ||
        action === command('preferences') || protect?.children?.includes(action) || history?.children?.includes(action)) cancel();
    action.run();
  }
  function entry(action: MenuAction, caption = action.label) {
    const item = button(action.label, () => invoke(action));
    item.setAttribute('role', 'menuitem');
    item.replaceChildren(icon(action.icon ?? 'file'), element('span', '', caption));
    if (action.disabled) {
      item.disabled = true;
      item.title = action.disabledReason || local('当前状态不可用', 'Unavailable in the current state');
      item.setAttribute('aria-description', item.title);
    }
    return item;
  }
  const heading=element('strong','',local('最近使用','Recent'));
  const refresh=button(local('刷新最近使用','Refresh recent files'),drawRecent,'refresh-cw','word-file-refresh');
  refresh.setAttribute('role','menuitem');
  heading.append(refresh);
  function drawRecent() {
    const items=recent();
    files.replaceChildren(heading);
    for (const file of items) {
      const item = entry({ label: file.name, icon: 'file-text', run: () => open(file.path) });
      item.title = file.path;
      item.setAttribute('aria-description',file.path);
      item.lastElementChild?.append(element('small', '', wordFolderCaption(file.path)));
      files.append(item);
    }
    if (!items.length) files.append(element('p', 'menu-label', local('无最近文件', 'No recent files')));
    if (files.isConnected) refresh.focus();
  }
  drawRecent();
  function show(item: HTMLButtonElement, subitems = branches.get(item)) {
    if (current === item && secondary.hidden === !subitems) return;
    current?.removeAttribute('aria-current');
    current?.nextElementSibling?.setAttribute('aria-expanded', 'false');
    current = item;
    item.setAttribute('aria-current', 'true');
    secondary.replaceChildren();
    secondary.hidden = !subitems;
    files.hidden = item !== initial;
    if (subitems) {
      item.nextElementSibling?.setAttribute('aria-expanded', 'true');
      secondary.setAttribute('aria-label', item.getAttribute('aria-label') ?? item.textContent ?? '');
      if (create && subitems.includes(create))
        secondary.append(element('strong','menu-label',local('从这里新建文档','Create a document here')));
      for (const sub of subitems) {
        if (sub===manual) secondary.append(element('hr','menu-separator'));
        secondary.append(entry(sub,sub===print?sub.label+'…':sub===create?local('新建','New'):sub.label));
      }
    }
  }
  const pool = new Set(actions);
  const command = (id: NonNullable<WordFileAction['fileCommand']>) => actions.find(item => item.fileCommand === id);
  const create = command('new'), load = command('open'), saveAs = command('saveAs');
  // Preserve the OOXML package type. A change of suffix alone is not a conversion.
  const saveWord=saveAs && {...saveAs,icon:'file-text',label:local('Word 文件','Word file')+' (*'+extension+')'};
  const pdf = command('pdf'), image = command('image');
  const originalImages=image && {...image,label:local('原文输出图片','Export original pages')};
  const print = command('print'), preview = command('preview');
  const manual: MenuAction = { label: local('手动双面打印', 'Manual duplex printing'), icon: 'printer', run: manualDuplex };
  const protect = command('protect'), history = command('history'), copy = command('reviewCopy');
  function group(...items: (MenuAction | undefined)[]) {
    if (!items.some(item => item && pool.has(item))) return;
    if (commands.childElementCount) commands.append(element('hr', 'menu-separator'));
    for (const action of items) {
      if (!action || !pool.delete(action)) continue;
      const line = element('div', 'word-file-row');
      const item = entry(action, action === pdf ? local('输出为 PDF', 'Export PDF') :
        action === image ? local('输出为图片', 'Export images') : action.label);
      line.append(item);
      if (action === load) initial = item;
      const options = action === print ? [print, preview, manual] : action === saveAs ? [saveWord, saveAs?.otherFormat, copy, protect?.protectedCopy] :
        action === create ? [create,...(create.children??[])] : action === image ? [originalImages] : action.children;
      const children = options?.filter((child): child is MenuAction => !!child);
      if (children) {
        branches.set(item, children);
        const arrow = button(action.label + local('的更多选项', ' options'), () => show(item),
          'chevron-right', 'word-file-expand');
        arrow.disabled = !!action.disabled;
        arrow.setAttribute('aria-haspopup', 'menu');
        arrow.setAttribute('aria-expanded', 'false');
        line.append(arrow);
      }
      line.addEventListener('pointerenter', () => show(item));
      item.addEventListener('focus', () => show(item));
      commands.append(line);
    }
  }
  group(create, load, command('save'), saveAs, pdf, image, print, preview);
  group(protect, command('final'), history, command('compress'), copy, command('inspect'), command('download'));
  group(...[...pool].filter(item=>item.fileCommand!=='preferences'));
  group(command('preferences'));
  const first = (box: HTMLElement) => box.querySelector<HTMLButtonElement>('[role=menuitem]:enabled');
  function back() {
    if (initial) { show(initial); initial.focus() }
  }
  window.addEventListener('keydown', event => {
    if (event.isComposing || !panel.isConnected || !(event.target instanceof Element) || !panel.contains(event.target)) return;
    if (event.key==='Enter' && event.target instanceof HTMLButtonElement) {
      event.preventDefault();
      event.stopPropagation();
      if (!event.repeat) event.target.click();
      return;
    }
    if (event.key === 'Tab') {
      event.preventDefault();
      event.stopPropagation();
      app.popups.close(true);
      return;
    }
    const left = commands.contains(event.target);
    const side = secondary.hidden ? files : secondary;
    if (event.key === 'Escape' && !secondary.hidden) back();
    else if (event.key === 'ArrowLeft' && current && (!left || !secondary.hidden)) {
      // Focus first, then collapse so the focus handler cannot reopen the branch.
      current.focus();
      current.nextElementSibling?.setAttribute('aria-expanded', 'false');
      secondary.hidden = true;
      secondary.replaceChildren();
    } else if (event.key === 'ArrowRight' && left) {
      const owner = event.target.closest('.word-file-row')?.querySelector<HTMLButtonElement>('[role=menuitem]');
      if (owner) show(owner);
      if (!secondary.hidden) first(secondary)?.focus();
      else if (!files.hidden) first(files)?.focus();
    }
    else if (['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) {
      const buttons = [...(left ? commands : side).querySelectorAll<HTMLButtonElement>('[role=menuitem]:enabled')];
      const focused = document.activeElement;
      const focusItem = focused?.matches('.word-file-expand') && current ? current : focused;
      const index = buttons.findIndex(button=>button===focusItem);
      const step = event.key === 'ArrowUp' ? -1 : 1;
      buttons[event.key === 'Home' ? 0 : event.key === 'End' ? buttons.length - 1 :
        (index + step + buttons.length) % buttons.length]?.focus();
    } else return;
    event.preventDefault();
    event.stopPropagation();
  }, { capture: true, signal: controller.signal });
  const close = app.popups.open(anchor, panel, true, false, 'bottom', () => {
    controller.abort();
    anchor.setAttribute('aria-expanded', 'false');
    if (!chosen) queueMicrotask(cancel);
  });
  anchor.setAttribute('aria-expanded', 'true');
  back();
}

export function wordFormatCopy(app:Workbench,scope:Fields,source:{name:string;path?:string;revision:number},
  pkg:Fields,signal:AbortSignal,opened:(path:string)=>Promise<void>){
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const current=String(pkg.expectedExtension);
  const locked=pkg.encryptedSource===true||records(pkg.signatures).length>0||!['.docx','.dotx'].includes(current);
  const types=[
    ['.docx',local('Word 文档','Word document')],['.dotx',local('Word 模板','Word template')],
    ['.docm',local('启用宏的 Word 文档','Macro-enabled Word document')],
    ['.dotm',local('启用宏的 Word 模板','Macro-enabled Word template')],
  ] as const;
  if(!types.some(([ext])=>ext===current))throw new Error(local('无法识别本地 Word 文件类型','Unknown Word package type'));
  const root=element('dialog','word-settings word-format-copy');
  const caption=local('其他可保存格式','Other save formats');
  root.setAttribute('aria-label',caption);
  const form=element('form');
  const type=element('select');
  type.setAttribute('aria-label',local('文件类型','File type'));
  for(const [ext,title] of types)if(ext===current||!locked&&['.docx','.dotx'].includes(ext))
    type.add(new Option(title+' (*'+ext+')',ext));
  type.value=current;
  const proposed=element('output');
  proposed.setAttribute('aria-live','polite');
  const base=source.name.replace(/(?:\.do[ct][xm])+$/iu,'')+local('-副本','-copy');
  const update=()=>{proposed.textContent=base+type.value};
  type.onchange=update;update();
  const hint=element('p','muted',locked?
    local('含宏、加密或签名文稿仅能保留原类型。','Macro-enabled, encrypted or signed files must keep their original type.'):
    local('另存为独立副本，保留当前文稿。','Save an independent copy and keep the current document.'));
  const footer=element('div','word-settings-footer');
  const submit=button(local('保存副本…','Save copy…'),()=>{},undefined,'primary-button');
  submit.type='submit';
  footer.append(button(app.tr('cancel'),()=>root.close()),submit);
  form.append(element('h2','',caption),field(local('文件类型','File type'),type),proposed,hint,footer);
  root.append(form);
  form.onsubmit=event=>{
    event.preventDefault();
    const extension=type.value;
    openPathPicker(app,{
      kind:'save',...optionalField('workspace', typeof scope.workspace==='string'?scope.workspace:undefined),
      title:caption,accept:app.tr('save'),name:base+extension,...optionalField('path', source.path),
      async confirm([path]){
        if(!path.toLowerCase().endsWith(extension))throw new Error(local('所选文件类型需要后缀 ','The file type requires ')+extension);
        if(path===source.path)throw new Error(local('请选择其他副本名称。','Choose a different name for the copy.'));
        await app.api('document.save',{...scope,revision:source.revision,path,
          copy:current===extension?'word-reviewed':'word-container'},signal);
        saved=path;
      },
      async accepted(){if(saved){root.close();await opened(saved)}},
    });
  };
  let saved:string|undefined;
  const close=()=>root.close();
  signal.addEventListener('abort',close,{once:true});
  root.onclose=()=>{signal.removeEventListener('abort',close);root.remove()};
  document.body.append(root);root.showModal();type.focus();
}
