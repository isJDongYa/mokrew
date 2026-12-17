import { button, element, icon, input } from './dom.js';
import type { MenuAction } from './dom.js';
import {wordQuickAccess,type WordQuickAction} from './word-quick-access.js';
import type { Workbench } from './web.js';

export type Fields = Record<string, unknown>;
export type Caption = readonly [chinese: string, english: string];
export type OfficeOption = readonly [value: string, caption: Caption];
export type OfficeField = { step?: string; id: string; label: Caption; value?: string; type?: string; options?: readonly OfficeOption[] };
type OfficeGroup = {
  caption: string; controls: HTMLElement[];
  fit?: (width: number) => void;
  compactIcon?: string;
  compactBelow?: number;
  keepVisible?: boolean;
};
export type OfficeTab = { id: string; caption: string; groups: OfficeGroup[]; contextual?: boolean };

export const object = (value: unknown): Fields => value && typeof value === 'object' && !Array.isArray(value) ? value as Fields : {};
export const records = (value: unknown): Fields[] => Array.isArray(value) ? value.map(object) : [];
export const numeric = (value: unknown): number => typeof value === 'number' && Number.isFinite(value) ? value : 0;
export const stringValue = (value: unknown): string => ['number', 'boolean', 'string'].includes(typeof value) ? String(value) : '';
export const solidColor = (value: unknown): string => {
  const properties = object(value);
  const hex = stringValue(value) || stringValue(properties.rgb ?? properties.hex ?? properties.resolved ?? properties.value ?? properties.color);
  return /^#?[0-9A-F]{6}$/i.test(hex) ? '#' + hex.replace(/^#/, '') : '';
};
export const officeLabel = (app: Workbench, caption: Caption): string => caption[app.language.startsWith('zh') ? 0 : 1];
const popupAnchors = new WeakMap<Element, HTMLElement>();
const wordGroupReturns = new WeakMap<HTMLElement, () => void>();
const officeFormOpeners = new WeakMap<HTMLElement, (anchor: HTMLElement) => void>();

export class OfficeTools {
  constructor(readonly app: Workbench, readonly dispatch: (command: Fields) => Promise<void>) {}

  label(caption: Caption): string { return officeLabel(this.app, caption) }

  group(caption: Caption, ...controls: (HTMLElement | undefined)[]): OfficeGroup {
    return { caption: this.label(caption), controls: controls.filter((control): control is HTMLElement => Boolean(control)) };
  }

  tab(id: string, caption: Caption, ...groups: OfficeGroup[]): OfficeTab {
    return { id, caption: this.label(caption), groups };
  }

  rows(...rows: HTMLElement[][]): HTMLElement {
    const stack = element('div', 'office-rows');
    for (const controls of rows) {
      const row = element('div', 'office-row');
      row.append(...controls);
      stack.append(row);
    }
    return stack;
  }

  font(family: HTMLElement, size: HTMLElement, ...formatting: HTMLElement[]): HTMLElement {
    family.classList.add('office-font-family');
    size.classList.add('office-font-size');
    return this.rows([family, size], formatting);
  }

  primary(control: HTMLButtonElement): HTMLButtonElement {
    control.classList.add('office-primary');
    return control;
  }

  action(caption: Caption, glyph: string, run: (anchor: HTMLElement, event: MouseEvent) => void, options: { disabled?: boolean; pressed?: boolean; compact?: boolean } = {}): HTMLButtonElement {
    const label = this.label(caption);
    const control = button(label, event => {
      const popup = control.closest('.office-group-popup');
      run(popup ? popupAnchors.get(popup) ?? control : control, event);
    }, glyph, 'office-action');
    control.dataset.officeCommand = label;
    control.dataset.officeCommandId = caption[1];
    if (options.compact) control.classList.add('office-compact');
    else control.append(element('span', 'office-action-label', label));
    control.disabled = options.disabled ?? false;
    if (options.pressed !== undefined) control.setAttribute('aria-pressed', String(options.pressed));
    return control;
  }

  command(caption: Caption, glyph: string, command: Fields | undefined, options: { pressed?: boolean; compact?: boolean } = {}): HTMLButtonElement {
    return this.action(caption, glyph, () => { if (command) this.app.act(() => this.dispatch(command)) }, { ...options, disabled: !command });
  }

  form(caption: Caption, glyph: string, fields: OfficeField[], run: ((values: Record<string, string>) => Fields | Promise<Fields>) | undefined,
    anchorMode: 'element' | 'position' = 'element',
    decorate?: (form: HTMLFormElement, read: () => Record<string, string>) => (() => void) | undefined): HTMLButtonElement {
    const open = (anchor: HTMLElement) => {
      if (!run) return;
      const restore = wordGroupReturns.get(anchor);
      let applied = false;
      this.app.form(anchorMode === 'position' ? anchor.getBoundingClientRect() : anchor, fields.map(spec => ({ ...spec, label: this.label(spec.label),
        step: spec.type === 'number' ? 'any' : undefined,
        options: spec.options?.map(([value, caption]) => ({ value, label: this.label(caption) })),
      })), async values => {
        await this.dispatch(await run(values));
        applied = true;
      }, undefined, restore ? (form, read) => {
        const close = decorate?.(form, read);
        return () => {
          close?.();
          if (!applied) queueMicrotask(restore);
        };
      } : decorate);
    };
    const control = this.action(caption, glyph, open, { disabled: !run });
    if (run) officeFormOpeners.set(control, open);
    return control;
  }

  menu(caption: Caption, glyph: string, items: MenuAction[], compact = false,
    anchorMode: 'element' | 'position' = 'element'): HTMLButtonElement {
    const control = this.action(caption, glyph,
      anchor => this.app.popups.menu(anchorMode === 'position' ? anchor.getBoundingClientRect() : anchor, items),
      { disabled: !items.length, compact });
    control.setAttribute('aria-haspopup', 'menu');
    const arrow = icon('chevron-down');
    arrow.classList.add('office-menu-arrow');
    control.append(arrow);
    return control;
  }

  item(caption: Caption, command: Fields | undefined, glyph?: string): MenuAction {
    return { label: this.label(caption), icon: glyph, disabled: !command, run: () => { if (command) this.app.act(() => this.dispatch(command)) } };
  }

  select(caption: Caption, value: string, options: readonly OfficeOption[], change?: (value: string) => void): HTMLSelectElement {
    const control = element('select', 'office-select');
    const label = this.label(caption);
    control.setAttribute('aria-label', label);
    control.dataset.officeCommand = label;
    control.dataset.hint = label;
    control.disabled = !change;
    if (!options.some(option => option[0] === value)) control.append(new Option(value || label, value));
    control.append(...options.map(([id, caption]) => new Option(this.label(caption), id)));
    control.value = value;
    control.addEventListener('change', () => change?.(control.value));
    return control;
  }

  color(caption: Caption, value: string, change?: (color: string) => void, glyph = 'paint-bucket'): HTMLElement {
    const label = this.label(caption);
    const control = input(label, solidColor(value) || '#222222', 'color');
    control.dataset.officeCommand = label;
    control.disabled = !change;
    const holder = element('label', 'office-color');
    holder.dataset.hint = label;
    holder.style.setProperty('--office-swatch', control.value);
    control.addEventListener('change', () => {
      holder.style.setProperty('--office-swatch', control.value);
      change?.(control.value);
    });
    holder.append(icon(glyph), control);
    return holder;
  }
}

type RibbonGroup = { group: OfficeGroup; frame: HTMLElement; slot: HTMLElement; trigger: HTMLButtonElement; inlineWidth: number; details: HTMLElement[] };
type GroupDisplay = 'inline' | 'compact' | 'hidden';

function fitGroups(widths: { inline: number; compact: number; menuOnly: boolean }[], room: number, keepThrough = -1): GroupDisplay[] {
  // Reserve compact buttons through the last essential group. This lets a
  // wide paragraph or style gallery yield space to its neighbours.
  let reserved = 0;
  for (let i = 0; i <= keepThrough; i++) reserved += widths[i]!.compact;
  if (reserved > room) keepThrough = -1;
  let canExpand = true;
  let canFit = true;
  return widths.map((width, index) => {
    if (index <= keepThrough) {
      reserved -= width.compact;
      // Keep the remaining groups compact once the row starts folding.
      if (!width.menuOnly && width.inline > room - reserved) canExpand = false;
      const mode = canExpand && !width.menuOnly ? 'inline' : 'compact';
      room -= width[mode];
      return mode;
    }
    if (canExpand && !width.menuOnly && width.inline <= room) {
      room -= width.inline;
      return 'inline';
    }
    canExpand = false;
    if (canFit && width.compact <= room) {
      room -= width.compact;
      return 'compact';
    }
    canFit = false;
    return 'hidden';
  });
}

function groupCommands(group: OfficeGroup): HTMLElement[] {
  return group.controls.flatMap(control => [
    ...(control.dataset.officeCommand ? [control] : []),
    ...control.querySelectorAll<HTMLElement>('[data-office-command]'),
  ]);
}

export function createOfficeRibbon(app: Workbench, ribbon: HTMLElement, storage: string, file: HTMLButtonElement, quick: HTMLElement[],
  pinFormat?: () => string | undefined, holdWordTarget?: () => () => void, wordActions?:WordQuickAction[]) {
  const head = element('div', 'office-ribbon-head');
  const actions = element('div', 'office-quick-actions');
  const pinnedActions = element('div', 'office-pinned-actions');
  actions.append(...quick, pinnedActions);
  let wordRibbon = false;
  const fileGlyph = icon('menu');
  const customize = button(officeLabel(app,['自定义快捷工具栏','Customize Quick Access Toolbar']), () => {
    const common = ['Bold','Italic','Format painter','Clear text formatting','Grow font','Find','Replace text','Word count','Show formatting marks','Page break'];
    const choices = available.filter(tab => !tab.contextual).flatMap(tab => tab.groups.flatMap(group =>
      groupCommands(group).flatMap(control => {
        if (!(control instanceof HTMLButtonElement)) return [];
        const id = pinId(tab,control);
        if (!pinned.includes(id) && !common.includes(control.dataset.officeCommandId ?? '')) return [];
        return [{id, label:control.dataset.officeCommand!, checked:pinned.includes(id), run:() => changePin(id)}];
      })));
    const unique = new Map(choices.map(item => [item.id,item]));
    if (wordRibbon && preferences) return preferences.menu(customize,[...unique.values()],resetPins);
    app.popups.menu(customize, [...unique.values(), {
      label:officeLabel(app,['恢复默认快捷工具栏','Reset Quick Access Toolbar']),
      separated:true, disabled: !pinned.length, run: resetPins,
    }]);
  }, 'chevron-down','word-quick-menu');
  customize.setAttribute('aria-haspopup','menu');
  function resetPins() {
    pinned = [];
    if (pinStorage) localStorage.removeItem(pinStorage);
    renderPins();
  }
  let pinStorage: string | undefined;
  let pinned: string[] = [];
  function readPins(force=false): void {
    const format = pinFormat?.();
    const storage = format ? app.storage(':' + format + '-pinned-ribbon') : undefined;
    if (!force && storage === pinStorage) return;
    pinStorage = storage;
    pinned = [];
    if (!storage) return;
    try {
      const saved: unknown = JSON.parse(localStorage.getItem(storage) ?? '[]');
      if (Array.isArray(saved)) pinned = saved.filter((value): value is string => typeof value === 'string').slice(0, 8);
    } catch { /* Retain the standard actions when customization cannot be read. */ }
  }
  const pinListeners = new WeakSet<HTMLElement>();
  const tabs = element('div', 'document-ribbon-tabs');
  const tabTrack = element('div', 'office-tab-track');
  tabs.append(tabTrack);
  tabs.setAttribute('role', 'tablist');
  tabs.setAttribute('aria-label', officeLabel(app, ['编辑选项卡', 'Editing tabs']));
  const body = element('div', 'office-ribbon-body');
  const groups = element('div', 'office-ribbon-groups');
  const groupTrack = element('div', 'office-group-track');
  groups.append(groupTrack);
  const overflow = button(officeLabel(app, ['更多功能组', 'More tool groups']), event => {
    const items = activeTab()?.groups.flatMap((group, index) => (groupViews[index]?.slot.inert || groupViews[index]?.slot.hasAttribute('data-word-condensed')) ? [{
      label: group.caption, run: () => openGroup(groupViews[index]!, overflow),
    }] : []) ?? [];
    app.popups.menu(event.currentTarget as HTMLElement, items);
  }, 'ellipsis', 'office-group-overflow');
  overflow.setAttribute('aria-haspopup', 'menu');
  body.append(groups, overflow);
  let available: OfficeTab[] = [];
  const temporary=new Set<string>();
  const isTemporary=(id:string)=>wordRibbon&&(id==='mailings'||id==='draw');
  const displayedTabs=()=>available.filter(tab=>!isTemporary(tab.id)||temporary.has(tab.id));
  let current = localStorage.getItem(storage + ':tab') ?? 'home';
  let wordReturnTab = current;
  let folded = localStorage.getItem(storage + ':fold') === 'true';
  const preferences=wordActions && wordQuickAccess(app,ribbon,pinnedActions,wordActions,()=>folded,setFolded,fit,holdWordTarget);
  let peek = false;
  const events = new AbortController();
  window.addEventListener('storage',event=>{
    if(!wordRibbon||event.storageArea!==localStorage)return;
    if(event.key===null||event.key===pinStorage){
      readPins(true);
      renderPins();
      fit();
    }
    if(event.key===null||event.key===app.storage(':word-quick-toolbar'))preferences?.load();
  },{signal:events.signal});
  let groupViews: RibbonGroup[] = [];
  let groupPopup: { panel: HTMLElement; anchor: HTMLButtonElement; view: RibbonGroup } | undefined;
  const tabButtons = new Map<string, HTMLButtonElement>();
  const activeTab = () => available.find(entry => entry.id === current) ?? available[0];

  function pinId(tab: OfficeTab, control: HTMLElement): string {
    return tab.id + ' / ' + control.dataset.officeCommandId;
  }
  function changePin(id: string): void {
    if (!pinStorage) return;
    pinned = pinned.includes(id) ? pinned.filter(item => item !== id) : [...pinned, id].slice(-8);
    localStorage.setItem(pinStorage, JSON.stringify(pinned));
    renderPins();
  }
  function pinMenu(anchor: HTMLElement, id: string): void {
    app.popups.menu(anchor, [{ icon: 'pin', label: officeLabel(app, pinned.includes(id)
      ? ['从快捷工具栏移除', 'Remove from Quick Access Toolbar'] : ['固定到快捷工具栏', 'Pin to Quick Access Toolbar']),
      run: () => changePin(id) }, ...(pinFormat?.()==='word' && pinned.includes(id) ? [
        ...([-1,1] as const).map(step=>({
          label:officeLabel(app,step<0?['向前移动','Move earlier']:['向后移动','Move later']),
          disabled:!pinned[pinned.indexOf(id)+step],
          run:()=>{
            const at=pinned.indexOf(id);
            if (at<0 || !pinned[at+step] || !pinStorage) return;
            pinned.splice(at,1);
            pinned.splice(at+step,0,id);
            localStorage.setItem(pinStorage,JSON.stringify(pinned));
            renderPins();
          },
        })),
        {label:officeLabel(app,['恢复默认快捷工具栏','Reset Quick Access Toolbar']),separated:true,run:resetPins},
      ]:[])]);
  }
  function renderPins(): void {
    readPins();
    pinnedActions.hidden = !pinStorage;
    if (pinnedActions.hidden) { pinnedActions.replaceChildren(); return }
    const commands = new Map(available.filter(tab => !tab.contextual).flatMap(tab => tab.groups.flatMap((group, groupIndex) =>
      groupCommands(group).flatMap(control => control instanceof HTMLButtonElement && control.dataset.officeCommandId
        ? [[pinId(tab, control), { tab, groupIndex, control }] as const] : []))));
    for (const [id, { control }] of commands) {
      if (pinListeners.has(control)) continue;
      pinListeners.add(control);
      control.addEventListener('contextmenu', event => {
        if (!pinFormat?.()) return;
        event.preventDefault();
        pinMenu(control, id);
      });
    }
    pinnedActions.replaceChildren(...pinned.flatMap(id => {
      const target = commands.get(id);
      if (!target) return [];
      const { tab, groupIndex, control } = target;
      const label = control.dataset.officeCommand!;
      const action = button(label, () => {
        if (wordRibbon && control.hasAttribute('data-word-preserve-tab')) { control.click(); return }
        activate(tab.id);
        const group = groupViews[groupIndex];
        if (group?.slot.inert || group?.slot.hasAttribute('data-word-condensed') && !control.offsetWidth) openGroup(group, overflow);
        else if (group?.slot.dataset.officeGroup === 'compact') openGroup(group, group.trigger);
        control.click();
      }, 'pin');
      action.dataset.officePinned = id;
      const art = control.querySelector(wordRibbon ? '.icon,svg' : 'svg');
      if (art) action.replaceChildren(art.cloneNode(true));
      action.disabled = control.disabled;
      action.addEventListener('contextmenu', event => { event.preventDefault(); pinMenu(action, id) });
      return [action];
    }));
  }
  const allTabs = button(officeLabel(app, ['更多选项卡', 'More tabs']), event => {
    app.popups.menu(event.currentTarget as HTMLElement, displayedTabs().map(tab => ({
      label: tab.caption, icon: tab.id === current ? 'check' : undefined, run: () => activate(tab.id, true, true),
    })));
  }, 'chevron-down', 'office-tab-overflow');
  allTabs.setAttribute('aria-haspopup', 'menu');
  function executeCommand(tabId:string,index:number,command:string) {
    const activeGroup = available.find(entry => entry.id === tabId)?.groups[index];
    const target = activeGroup && groupCommands(activeGroup).find(control => control.dataset.officeCommand === command);
    if (!target || target.matches(':disabled')) return;
    app.popups.closeAll();
    if (wordRibbon && target instanceof HTMLButtonElement && target.hasAttribute('data-word-preserve-tab')) {
      target.click();
      return;
    }
    activate(tabId);
    const view = groupViews[index];
    if (view?.slot.inert || view?.slot.hasAttribute('data-word-condensed') && !target.offsetWidth) openGroup(view, overflow);
    else if (view?.slot.dataset.officeGroup === 'compact') openGroup(view, view.trigger);
    target.focus({ preventScroll: true });
    if (target instanceof HTMLButtonElement) target.click();
  }
  function wordMenuCommands(){
    const homeEdit=new Set(['Cut','Copy','Paste','Undo','Redo','Delete','Select all','Find','Replace text','Go to','Paste special','Select']);
    return available.flatMap(tab=>tab.groups.flatMap((group,index)=>{
      const buttons=groupCommands(group).filter(control=>control instanceof HTMLButtonElement);
      return buttons.map(target=>{
        const label=target.dataset.officeCommand!;
        const caption=target.dataset.officeCommandId;
        const tabId=tab.id;
        const section=tabId==='home'?officeLabel(app,homeEdit.has(caption??'')?['编辑','Edit']:['格式','Format']):
          tabId==='table'||tabId==='table-style'?officeLabel(app,['表格','Table']):
          tabId==='view'?officeLabel(app,['视图','View']):tab.caption;
        return {section,group:group.caption,label,disabled:target.matches(':disabled'),
          checked:target.hasAttribute('aria-pressed')?target.getAttribute('aria-pressed')==='true':undefined,
          run:()=>executeCommand(tabId,index,label)};
      });
    }));
  }
  let openWordSearch: { panel: HTMLElement; refresh():void } | undefined;
  const search = button(officeLabel(app, ['查找命令', 'Find commands']), event => {
    const restore=wordRibbon?holdWordTarget?.():undefined;
    const panel = element('div', 'menu office-command-search');
    const query = input(officeLabel(app, ['查找命令', 'Find commands']), '', 'search');
    const results = element('div', 'office-command-results');
    panel.append(query, results);
    let chosen = -1;
    let lastResults: string | undefined;
    const searchControls = () => {
      const phrase = query.value.trim().toLocaleLowerCase();
      const matches = available.flatMap(tab => tab.groups.flatMap((group, index) => groupCommands(group)
        .filter(candidate => candidate.dataset.officeCommand?.toLocaleLowerCase().includes(phrase))
        .map(candidate => ({ tab, candidate, group, index })))).slice(0, 30);
      if (wordRibbon) {
        // A page reflow between pointerdown and pointerup must not replace the
        // pressed result or clear keyboard navigation. The click handler looks
        // up the live command even when its label and availability are stable.
        const key = JSON.stringify([phrase, matches.map(({ tab, candidate, group, index }) => [
          tab.id, tab.caption, index, group.caption, candidate.dataset.officeCommand,
          candidate.matches(':disabled'), candidate.dataset.hint ?? candidate.title,
        ])]);
        if (key === lastResults) return;
        lastResults = key;
      }
      chosen = -1;
      query.removeAttribute('aria-activedescendant');
      results.replaceChildren(...matches.map(({ tab, candidate, group, index }, itemIndex) => {
        const command = candidate.dataset.officeCommand!;
        const item = button(command, () => {
          executeCommand(tab.id,index,command);
        }, undefined, 'office-command-result');
        item.append(element('small', '', tab.caption + ' · ' + group.caption));
        item.disabled = candidate.matches(':disabled');
        if (wordRibbon) {
          item.id = results.id + '-' + itemIndex;
          const hint = candidate.getAttribute('aria-description') || candidate.dataset.hint || candidate.title;
          if (item.disabled && hint && hint !== command) {
            item.append(element('small','',hint));
            item.setAttribute('aria-description',candidate.getAttribute('aria-description') || hint);
          }
        }
        return item;
      }));
      if (wordRibbon && phrase) {
        const contexts: [Caption, Caption][] = [
          [['段落设置','Paragraph settings'],['先将光标置于可编辑段落','Place the caret in an editable paragraph first']],
          [['表格属性','Table properties'],['先单击表格内的单元格','Click inside a table first']],
          [['裁剪图片','Crop picture'],['先选择图片','Select a picture first']],
        ];
        for (const [caption,hint] of contexts) {
          const label = officeLabel(app,caption);
          if (!label.toLocaleLowerCase().includes(phrase) || matches.some(m=>m.candidate.dataset.officeCommand===label)) continue;
          const item = button(label,()=>{},undefined,'office-command-result');
          item.disabled = true;
          item.setAttribute('aria-description',officeLabel(app,hint));
          item.append(element('small','',officeLabel(app,hint)));
          results.append(item);
        }
      }
      if (!results.childElementCount) results.append(element('div', 'muted office-command-empty', app.tr('noMatch')));
    };
    if (wordRibbon) {
      results.id = 'word-commands-' + crypto.randomUUID();
      query.setAttribute('aria-controls',results.id);
      query.setAttribute('role','combobox');
      query.setAttribute('aria-expanded','true');
      query.placeholder = officeLabel(app,['搜索工具和命令','Search tools and commands']);
    }
    query.addEventListener('input', searchControls);
    query.addEventListener('keydown', event => {
      if (event.isComposing) return;
      const enabled = results.querySelectorAll<HTMLButtonElement>('button:not(:disabled)');
      if (wordRibbon && enabled.length && ['ArrowUp','ArrowDown'].includes(event.key)) {
        event.preventDefault();
        event.stopPropagation();
        const dir = event.key === 'ArrowDown' ? 1 : -1;
        chosen = (Math.max(chosen,dir === -1 ? 0 : -1) + dir + enabled.length) % enabled.length;
        enabled.forEach((entry,i)=>entry.toggleAttribute('data-command-active',i===chosen));
        const selected = enabled[chosen]!;
        query.setAttribute('aria-activedescendant',selected.id);
        selected.scrollIntoView({block:'nearest'});
      } else if (event.key === 'Enter') {
        event.preventDefault();
        enabled[Math.max(0,chosen)]?.click();
      }
    });
    searchControls();
    app.popups.open(event.currentTarget as HTMLElement,panel,true,false,'bottom',restore?()=>{
      if(openWordSearch?.panel===panel)openWordSearch=undefined;
      // Escape returns focus to the launcher after the popup's cleanup.
      // A command that has already opened a dialog owns its own focus.
      queueMicrotask(()=>{
        const active=document.activeElement;
        if(active===search||active===document.body||active?.matches('[data-word-paper-editor]'))restore();
      });
    }:undefined);
    if (wordRibbon) openWordSearch = { panel, refresh:searchControls };
    query.focus();
  }, 'search');
  // Preserve a backward paper selection until the search captures it. Native
  // pointer focus on the launcher can collapse the selection before click.
  search.addEventListener('pointerdown',event=>{
    if(wordRibbon&&event.button===0)event.preventDefault();
  },{signal:events.signal});
  search.classList.add('office-command-launcher');
  const collapse = button(officeLabel(app, ['折叠功能区', 'Collapse ribbon']), () => setFolded(!folded), 'chevron-up');
  head.append(file, tabs, allTabs, actions, search, collapse);
  ribbon.append(head, body);
  const observer = new ResizeObserver(fit);
  for (const node of [head, body, tabTrack, groupTrack]) observer.observe(node);
  let groupWidth = 0;

  function fit(): void {
    if (!head.clientWidth) return;
    allTabs.hidden = tabTrack.offsetWidth <= tabs.clientWidth + allTabs.offsetWidth;
    // Leave room for the document search field at wide widths. Pinned
    // commands and contextual tabs have priority over the leading margin.
    if (wordRibbon && allTabs.hidden) {
      const free = Math.max(0, tabs.clientWidth - tabTrack.offsetWidth);
      const inset = Math.max(0, ribbon.clientWidth / 4 - (tabs.getBoundingClientRect().left - ribbon.getBoundingClientRect().left) - 16);
      tabTrack.style.marginInlineStart = Math.floor(Math.min(free / 2, inset)) + 'px';
    } else tabTrack.style.removeProperty('margin-inline-start');
    const tabEntries = [...tabTrack.children] as HTMLButtonElement[];
    const selected = Math.max(0, tabEntries.findIndex(entry => entry.dataset.officeTab === current));
    const lastEdge = tabEntries[selected] ? tabEntries[selected]!.offsetLeft + tabEntries[selected]!.offsetWidth : 0;
    let first = 0;
    while (first < selected && lastEdge - tabEntries[first]!.offsetLeft > tabs.clientWidth) first++;
    const start = tabEntries[first]?.offsetLeft ?? 0;
    tabEntries.forEach((entry, index) => {
      entry.inert = index !== selected && (index < first || entry.offsetLeft + entry.offsetWidth - start > tabs.clientWidth);
    });
    tabTrack.style.translate = '-' + start + 'px 0';
    tabs.scrollLeft = 0;

    if (body.hidden || !body.clientWidth) return;
    // A hidden group can stay in More even after the ribbon widens. Retire
    // its previous menu and backdrop before measuring the restored row.
    if (wordRibbon && groupWidth && groupWidth !== body.clientWidth &&
        (groupPopup?.panel.isConnected || overflow.ariaExpanded === 'true' ||
          groupViews.some(view => view.trigger.ariaExpanded === 'true'))) app.popups.closeAll();
    groupWidth = body.clientWidth;
    // The condensed row reduces its own margins. Use the stable container
    // width so a borderline Dock cannot alternate between layouts.
    const condensed = wordRibbon && ribbon.clientWidth < 680 && current === 'home';
    ribbon.toggleAttribute('data-word-condensed',condensed);
    // A tab switch updates current before replacing the old frames. Size
    // only the groups that are actually mounted in this measurement.
    const keepThrough = wordRibbon && !condensed ? groupViews.findIndex(v => v.group.keepVisible) : -1;
    const room = body.clientWidth;
    if (wordRibbon) groupViews.forEach(v => v.group.fit?.(room));
    const widths = groupViews.map(view => {
      if (view.slot.contains(view.frame)) view.inlineWidth = Math.ceil(view.frame.getBoundingClientRect().width);
      const compact = Math.ceil(view.trigger.getBoundingClientRect().width);
      // A gallery with no room for its minimum number of tiles turns into
      // a menu, independently of the following groups.
      return { inline:view.inlineWidth, compact, menuOnly:room < (view.group.compactBelow ?? 0) };
    });
    let layout = fitGroups(widths, groups.clientWidth + overflow.offsetWidth, keepThrough);
    overflow.hidden = !condensed && !layout.includes('hidden');
    if (!overflow.hidden) layout = fitGroups(widths, groups.clientWidth, keepThrough);
    groupViews.forEach(({ slot, frame, trigger }, index) => {
      const mode = layout[index]!;
      slot.dataset.officeGroup = mode;
      slot.toggleAttribute('data-word-condensed',condensed && mode === 'inline' && !!groupViews[index]!.details.length);
      slot.inert = mode === 'hidden';
      frame.inert = mode !== 'inline' && slot.contains(frame);
      trigger.inert = mode !== 'compact';
    });
    if (groupPopup?.panel.isConnected && (groupPopup.anchor === overflow
      ? overflow.hidden || !groupPopup.view.slot.inert && !groupPopup.view.slot.hasAttribute('data-word-condensed') : groupPopup.anchor.inert)) app.popups.close();
  }

  function openGroup(view: RibbonGroup, anchor: HTMLButtonElement): void {
    const { frame, slot } = view;
    const popup = element('div', 'menu office-group-popup');
    popup.setAttribute('role', 'dialog');
    popup.setAttribute('aria-label', frame.getAttribute('aria-label') ?? '');
    if (wordRibbon) popup.dataset.wordPopup = '';
    const moved = slot.hasAttribute('data-word-condensed') ? view.details.map(control=>{
      const marker = window.document.createComment('Inline command');
      control.replaceWith(marker);
      return {control, marker};
    }) : [];
    if (moved.length) {
      const tools = element('div','word-condensed-tools');
      tools.append(...moved.map(item=> item.control));
      popup.append(tools);
    } else popup.append(frame);
    frame.inert = false;
    popupAnchors.set(popup, anchor);
    if (wordRibbon && holdWordTarget) wordGroupReturns.set(anchor, holdWordTarget());
    groupPopup = { panel: popup, anchor, view };
    anchor.setAttribute('aria-expanded', 'true');
    app.popups.open(anchor, popup, true, false, 'bottom', () => {
      if (groupPopup?.panel === popup) groupPopup = undefined;
      wordGroupReturns.delete(anchor);
      if (moved.length) for (const {control,marker} of moved) marker.replaceWith(control);
      else slot.append(frame);
      frame.inert = slot.dataset.officeGroup !== 'inline';
      anchor.setAttribute('aria-expanded', 'false');
    });
    popup.querySelector<HTMLElement>(':is(button, select, input):not(:disabled)')?.focus({ preventScroll: true });
  }

  function setFolded(value: boolean): void {
    folded = value;
    localStorage.setItem(storage + ':fold', String(folded));
    displayFold(false);
  }

  function displayFold(transient: boolean): void {
    peek = folded && transient && wordRibbon;
    body.hidden = folded && !peek;
    ribbon.toggleAttribute('data-word-peek', peek);
    collapse.setAttribute('aria-expanded', String(!body.hidden));
    const label = officeLabel(app, peek ? ['固定功能区', 'Pin ribbon'] :
      folded ? ['展开功能区', 'Expand ribbon'] : ['折叠功能区', 'Collapse ribbon']);
    collapse.setAttribute('aria-label', label);
    collapse.dataset.hint = label;
    collapse.replaceChildren(icon(peek ? 'pin' : folded ? 'chevron-down' : 'chevron-up'));
    fit();
  }

  // Peeking at a folded Word tab must neither resize the page nor change
  // the stored preference. Menus and dialogs own their own Escape key.
  function dismissPeek() {
    if (peek) displayFold(false);
  }
  document.addEventListener('pointerdown', event => {
    if (!peek || !(event.target instanceof Element)) return;
    if (!ribbon.contains(event.target) && !event.target.closest('.overlay-layer,dialog[open]')) dismissPeek();
  }, {capture:true, signal: events.signal});
  document.addEventListener('keydown', event => {
    if (!peek || event.isComposing || event.key !== 'Escape' || event.defaultPrevented) return;
    if (event.target instanceof Element && event.target.closest('dialog[open],.overlay-layer')) return;
    event.preventDefault();
    dismissPeek();
    tabButtons.get(current)?.focus({preventScroll: true});
  }, {signal: events.signal});

  function activate(id: string, focus = false, fromTab = false): void {
    const changed = current !== id;
    if(isTemporary(id))temporary.add(id);
    if(wordRibbon&&current==='draw'&&id!=='draw')temporary.delete('draw');
    current = id;
    const selected = activeTab();
    if (!selected) return;
    if (!selected.contextual && !isTemporary(id)) wordReturnTab = current;
    if(wordRibbon)ribbon.dispatchEvent(new CustomEvent('word-tab-change',{detail:id}));
    localStorage.setItem(storage + ':tab', selected.contextual || isTemporary(id) ? (pinFormat?.() === 'word' ? wordReturnTab : 'home') : current);
    if (folded && wordRibbon && fromTab && (preferences?.auto()??true)) displayFold(true);
    else setFolded(false);
    if (changed) paint();
    if (focus) tabButtons.get(id)?.focus({ preventScroll: true });
  }

  tabs.addEventListener('keydown', event => {
    if (!(event.target instanceof HTMLButtonElement) || event.target.getAttribute('role') !== 'tab') return;
    const available=displayedTabs();
    const index = available.findIndex(tab => tab.id === current);
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? available.length - 1
      : event.key === 'ArrowLeft' ? (index + available.length - 1) % available.length
        : event.key === 'ArrowRight' ? (index + 1) % available.length : -1;
    if (!available[next]) return;
    event.preventDefault();
    activate(available[next]!.id, true, true);
  });

  function paint(): void {
    if (groupPopup?.panel.isConnected) app.popups.close();
    const selected = activeTab();
    const active = document.activeElement;
    const refocus = tabs.contains(active);
    const entries = displayedTabs().map(tab => {
      let label = tabButtons.get(tab.id);
      if (!label) {
        label = button(tab.caption, () => activate(tab.id, false, true), undefined, 'document-ribbon-tab');
        label.dataset.officeTab = tab.id;
        label.setAttribute('role', 'tab');
        label.addEventListener('dblclick', () => setFolded(wordRibbon ? !folded : true));
        tabButtons.set(tab.id, label);
      } else if (label.getAttribute('aria-label') !== tab.caption) {
        label.textContent = tab.caption;
        label.setAttribute('aria-label', tab.caption);
      }
      label.classList.toggle('office-context-tab', Boolean(tab.contextual));
      label.setAttribute('aria-selected', String(tab === selected));
      label.tabIndex = tab === selected ? 0 : -1;
      return label;
    });
    if (tabTrack.children.length !== entries.length || entries.some((entry, index) => tabTrack.children[index] !== entry)) {
      tabTrack.replaceChildren(...entries);
    }
    groupViews = (selected?.groups ?? []).map(group => {
      const slot = element('div', 'office-group-slot');
      const frame = element('div', 'office-tool-group');
      const contents = element('div', 'office-group-controls');
      if (group.controls.length === 1 && group.controls[0]!.matches('.office-action:not(.office-compact)')) {
        group.controls[0]!.classList.add('office-primary');
      }
      contents.append(...group.controls);
      frame.setAttribute('role', 'group');
      frame.setAttribute('aria-label', group.caption);
      frame.append(contents, element('span', 'office-group-caption', group.caption));
      const trigger = button(group.caption, () => openGroup(view, trigger), undefined, 'office-group-trigger');
      if (wordRibbon) {
        trigger.dataset.wordSplitArrow = '';
        const art = contents.querySelector('.icon:not(.office-menu-arrow)');
        if (group.compactIcon) trigger.prepend(icon(group.compactIcon));
        else if (art) trigger.prepend(art.cloneNode(true));
      }
      trigger.append(icon('chevron-down'));
      trigger.setAttribute('aria-haspopup', 'dialog');
      trigger.setAttribute('aria-expanded', 'false');
      const details = wordRibbon ? [...frame.querySelectorAll<HTMLElement>('[data-word-detail]')] : [];
      const view = { group, frame, slot, trigger, inlineWidth: 0, details };
      slot.append(frame, trigger);
      return view;
    });
    groupTrack.replaceChildren(...groupViews.map(view => view.slot));
    renderPins();
    fit();
    if (refocus && !tabs.contains(document.activeElement)) tabButtons.get(current)?.focus({ preventScroll: true });
  }

  // Plain typing leaves the Home groups at the same widths. Keep the
  // measured slots, but install fresh controls with the new AST target
  // synchronously, including the compact menu and pinned commands.
  function refreshWordHome(next:OfficeTab[]):boolean {
    if (!wordRibbon || current!=='home' || folded || groupPopup?.panel.isConnected ||
        openWordSearch?.panel.isConnected || !body.isConnected || available.length!==next.length ||
        next.some((tab,i)=>tab.id!==available[i]?.id || tab.caption!==available[i]?.caption ||
          tab.contextual!==available[i]?.contextual)) return false;
    const old=activeTab()?.groups;
    const updated=next.find(tab=>tab.id===current)?.groups;
    if (!old || !updated || old.length!==updated.length || groupViews.length!==updated.length) return false;
    for (const [i,group] of updated.entries()){
      const prior=old[i]!;
      if (group.caption!==prior.caption || group.controls.length!==prior.controls.length) return false;
      if (group.controls.length===1 && group.controls[0]!.matches('.office-action:not(.office-compact)'))
        group.controls[0]!.classList.add('office-primary');
      if (group.controls.some((item,j)=>{
        const previous=prior.controls[j]!;
        return item.tagName!==previous.tagName || item.className!==previous.className ||
          item.hidden!==previous.hidden || item.textContent!==previous.textContent ||
          item.dataset.officeCommand!==previous.dataset.officeCommand;
      })) return false;
    }
    available=next;
    for(const [i,group] of updated.entries()){
      const view=groupViews[i]!;
      view.group=group;
      view.frame.firstElementChild!.replaceChildren(...group.controls);
      view.details=[...view.frame.querySelectorAll<HTMLElement>('[data-word-detail]')];
    }
    renderPins();
    // The existing ResizeObserver still handles changes in available space.
    return true;
  }

  setFolded(folded);
  return {
    update(next: OfficeTab[], sameWordRun=false) {
      if (sameWordRun && refreshWordHome(next)) return;
      available = next;
      const isWord = pinFormat?.() === 'word';
      // A split or reflow may complete while the command menu is already
      // open. Resolve enabled states against the newly published targets.
      if (openWordSearch) {
        if (!isWord || !openWordSearch.panel.isConnected) openWordSearch = undefined;
        else openWordSearch.refresh();
      }
      if (wordRibbon !== isWord) {
        wordRibbon = isWord;
        overflow.toggleAttribute('data-word-split-arrow', isWord);
        dismissPeek();
        ribbon.toggleAttribute('data-word-ribbon',isWord);
        if (isWord) {
          tabs.before(actions);
          actions.append(customize);
          file.prepend(fileGlyph);
          preferences?.load();
        } else {
          for(const {control} of wordActions??[]) {
            control.hidden=!quick.includes(control);
            delete control.dataset.wordQuick;
          }
          for (const control of quick) pinnedActions.before(control);
          allTabs.after(actions);
          customize.remove();
          fileGlyph.remove();
        }
      }
      if(!isWord)temporary.clear();
      if (!next.some(tab => tab.id === current) || isTemporary(current)&&!temporary.has(current)) {
        const previous = pinFormat?.() === 'word' && next.find(tab => tab.id === wordReturnTab && !tab.contextual);
        current = (previous || next[0])?.id ?? 'home';
      }
      paint();
    },
    activate,
    wordMenuCommands,
    closeTransient(id:string){temporary.delete(id)},
    snapshot:()=>({current,folded}),
    restore:(state:{current:string;folded:boolean})=>{
      activate(available.some(tab=>tab.id===state.current)?state.current:'home');
      setFolded(state.folded);
    },
    openFormAt(tab: string, command: string, anchor: HTMLElement) {
      const control = available.find(item => item.id === tab)?.groups.flatMap(groupCommands)
        .find(item => item.dataset.officeCommandId === command);
      if (control && !control.matches(':disabled')) officeFormOpeners.get(control)?.(anchor);
    },
    dispose: () => {
      events.abort();
      observer.disconnect();
      if (groupPopup?.panel.isConnected) app.popups.close();
    },
  };
}
