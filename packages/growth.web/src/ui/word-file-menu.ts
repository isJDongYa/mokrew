import { button, element, icon, type MenuAction } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Workbench } from './web.js';
import { wordFolderCaption } from './word-open-document.js';

export type WordFileAction = MenuAction & {
  protectedCopy?: MenuAction;
  fileCommand?: 'new' | 'open' | 'save' | 'saveAs' | 'pdf' | 'image' | 'print' | 'preview' | 'protect' |
    'history' | 'reviewCopy' | 'inspect' | 'final' | 'download' | 'preferences';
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
    if (action === create || action === saveWord || action === command('save') || action === print || action === preview ||
        action === manual || action === pdf || action === image || action === originalImages || action === saveAs ||
        action === protect || action === protect?.protectedCopy || action === history || action === command('final') ||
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
      item.lastElementChild!.append(element('small', '', wordFolderCaption(file.path)));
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
      secondary.setAttribute('aria-label', item.getAttribute('aria-label')!);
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
      const options = action === print ? [print, preview, manual] : action === saveAs ? [saveWord, copy, protect?.protectedCopy] :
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
  group(protect, command('final'), history, copy, command('inspect'), command('download'));
  group(...[...pool].filter(item=>item.fileCommand!=='preferences'));
  group(command('preferences'));
  const first = (box: HTMLElement) => box.querySelector<HTMLButtonElement>('[role=menuitem]:enabled');
  function back() {
    if (initial) { show(initial); initial.focus() }
  }
  window.addEventListener('keydown', event => {
    if (event.isComposing || !panel.isConnected || !panel.contains(event.target as Node)) return;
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
    const left = commands.contains(event.target as Node);
    const side = secondary.hidden ? files : secondary;
    if (event.key === 'Escape' && !secondary.hidden) back();
    else if (event.key === 'ArrowLeft' && current && (!left || !secondary.hidden)) {
      // Focus first, then collapse so the focus handler cannot reopen the branch.
      current.focus();
      current.nextElementSibling?.setAttribute('aria-expanded', 'false');
      secondary.hidden = true;
      secondary.replaceChildren();
    } else if (event.key === 'ArrowRight' && left) {
      const owner = (event.target as Element).closest('.word-file-row')?.querySelector<HTMLButtonElement>('[role=menuitem]');
      if (owner) show(owner);
      if (!secondary.hidden) first(secondary)?.focus();
      else if (!files.hidden) first(files)?.focus();
    }
    else if (['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) {
      const buttons = [...(left ? commands : side).querySelectorAll<HTMLButtonElement>('[role=menuitem]:enabled')];
      const focused = document.activeElement as HTMLButtonElement;
      const index = buttons.indexOf(focused.matches('.word-file-expand') && current ? current : focused);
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
