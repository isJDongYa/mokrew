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
import { eventElement, button, element, icon, input } from '@mokrew/workbench/ui/elements';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { omitUndefined, optionalField, itemAt, isList, solidColor, type Fields } from '@mokrew/contracts/field-values';

export type QuickAction = {
  id:string; control:HTMLButtonElement; label?:string; standard?:boolean; unavailable?:boolean;
};
type QuickPreferences = {
  menu(anchor: HTMLButtonElement, pins: MenuAction[], resetPins: () => void): void;
  load(): void;
  auto(): boolean;
};
type RibbonSettings = { items(): MenuAction[]; refresh(): void; dispose(): void };

export type OfficeOption = readonly [value: string, caption: Caption];
export type OfficeField = { step?: string; decorateInput?:(control:HTMLInputElement)=>HTMLElement; id: string; label: Caption; disabled?:boolean; enabledWhen?: { id:string; value:string }; value?: string; type?: string; options?: readonly OfficeOption[] };
// Only literal IDs in fixed positions are present on every invocation.
// Dynamic lists and conditional fields still require a presence check.
type SingleId<Id extends string, All = Id> = Id extends string
  ? string extends Id ? never : [All] extends [Id] ? Id : never
  : never;
type FixedIds<Specs extends readonly OfficeField[]> =
  Specs extends readonly [infer First extends OfficeField, ...infer Rest extends OfficeField[]]
    ? SingleId<First['id']> | FixedIds<Rest>
    : never;
type FormValues<Specs extends readonly OfficeField[]> = Record<string, string> & Record<FixedIds<Specs>, string>;
function hasFormValues<Specs extends readonly OfficeField[]>(
  specs: Specs, values: Record<string, string>,
): values is FormValues<Specs> {
  return specs.every(spec => Object.hasOwn(values, spec.id) && typeof values[spec.id] === 'string');
}

type OfficeGroup = {
  caption: string; controls: HTMLElement[];
  priority?: number; narrowPriority?: number; overflow?: boolean;
  fit?: (width: number) => void;
  compactIcon?: string;
  compactBelow?: number;
  keepVisible?: boolean; launcher?: HTMLButtonElement;
  key?: string; heading?: string;
};
export type OfficeTab = {
  id: string; caption: string; groups: OfficeGroup[]; contextual?: boolean;
  /** When every trigger fits, expand at most this many leading groups. */
  expandedGroups?: (width: number) => number | undefined;
};

const popupAnchors = new WeakMap<Element, HTMLElement>();
const wordGroupReturns = new WeakMap<HTMLElement, () => void>();
const officeFormOpeners = new WeakMap<HTMLElement, (anchor: HTMLElement) => void>();
type SearchShortcut = MenuAction & { preferredFor?: Caption };
type SearchMenu = { alias?: Caption; shortcuts?: SearchShortcut[] };
const commandMenus = new WeakMap<HTMLElement, SearchMenu & { items: MenuAction[] }>();

export function officeGroupTrigger(control: Element): HTMLElement | undefined {
  const popup = control.closest('.office-group-popup');
  return popup ? popupAnchors.get(popup) : undefined;
}

export class OfficeTools<Command extends object = Fields> {
  constructor(readonly app: Workbench, readonly dispatch: (command: Command) => Promise<void>) {}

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
      const trigger = popup && popupAnchors.get(popup);
      if (!trigger) return run(control,event);
      // A PDF tool may arm a page gesture or start an asynchronous modal
      // export. Return focus before opening it so Escape reaches that owner.
      if (trigger.closest('.document-pane[data-office-format="pdf"]')) this.app.popups.close(true);
      // The popup closes before a file picker returns. Preserve which command
      // opened it even if a contextual tab rebuilds the ribbon in the meantime.
      trigger.dataset.popupCommandId = caption[1];
      try { run(trigger,event) } finally { delete trigger.dataset.popupCommandId }
    }, glyph, 'office-action');
    control.dataset.officeCommand = label;
    control.dataset.officeCommandId = caption[1];
    if (options.compact) control.classList.add('office-compact');
    else control.append(element('span', 'office-action-label', label));
    control.disabled = options.disabled ?? false;
    if (options.pressed !== undefined) control.setAttribute('aria-pressed', String(options.pressed));
    return control;
  }

  command(caption: Caption, glyph: string, command: Command | undefined, options: { pressed?: boolean; compact?: boolean } = {}): HTMLButtonElement {
    return this.action(caption, glyph, () => { if (command) this.app.act(() => this.dispatch(command)) }, { ...options, disabled: !command });
  }

  form<const Specs extends readonly OfficeField[]>(caption: Caption, glyph: string, fields: Specs, run: ((values: FormValues<Specs>) => Command | undefined | Promise<Command | undefined>) | undefined,
    anchorMode: 'element' | 'position' = 'element',
    behavior?: ((form: HTMLFormElement, read: () => Record<string, string>) => (() => void) | undefined)
      | { begin: () => void; valid: () => boolean; focus: () => void; track: (dismiss: () => void) => void },
    dialogFocus?: (anchor: HTMLElement) => (() => void) | undefined): HTMLButtonElement {
    const binding = typeof behavior === 'function' ? undefined : behavior;
    const decorate = typeof behavior === 'function' ? behavior : undefined;
    const open = (anchor: HTMLElement) => {
      if (!run) return;
      const restore = wordGroupReturns.get(anchor);
      let applied = false;
      binding?.begin();
      if (binding && !binding.valid()) return;
      binding?.focus();
      // A slide ribbon can reflow as soon as the group popup closes. Retain its
      // geometry so a replaced trigger cannot dismiss the form during that frame.
      const stable = anchorMode === 'position' || anchor.closest('[data-slide-ribbon]') || (!anchor.getClientRects().length && Boolean(binding));
      const dismiss = this.app.form(stable ? anchor.getBoundingClientRect() : anchor, fields.map(spec => omitUndefined({ ...spec, label: this.label(spec.label),
        step: spec.type === 'number' ? 'any' : undefined,
        options: spec.options?.map(([value, caption]) => ({ value, label: this.label(caption) })),
      })), async values => {
        if (!hasFormValues(fields, values)) throw new TypeError('Incomplete Office form');
        const command = await run(values);
        if (command && (!binding || binding.valid())) await this.dispatch(command);
        applied = true;
      }, undefined, restore ? (form, read) => {
        const close = decorate?.(form, read);
        return () => {
          close?.();
          if (!applied) queueMicrotask(restore);
        };
       } : decorate, dialogFocus && omitUndefined({ label: this.label(caption), restoreFocus: dialogFocus(anchor) }), binding?.focus);
      binding?.track(dismiss);
    };
    const control = this.action(caption, glyph, open, { disabled: !run });
    if (run) officeFormOpeners.set(control, open);
    if (binding) control.dataset.slideFormatForm = '';
    return control;
  }

  menu(caption: Caption, glyph: string, source: MenuAction[] | (()=>MenuAction[]), compact = false,
    anchorMode: 'element' | 'position' = 'element', search?: SearchMenu): HTMLButtonElement {
    const items=()=>typeof source==='function'?source():source;
    const control = this.action(caption, glyph,
      anchor => this.app.popups.menu(anchorMode === 'position' ? anchor.getBoundingClientRect() : anchor, items()),
      { disabled: typeof source!=='function' && !source.length, compact });
    if (search) commandMenus.set(control, { ...search, get items(){return items()} });
    control.setAttribute('aria-haspopup', 'menu');
    const arrow = icon('chevron-down');
    arrow.classList.add('office-menu-arrow');
    control.append(arrow);
    return control;
  }

  item(caption: Caption, command: Command | undefined, glyph?: string): MenuAction {
    return { label: this.label(caption), ...optionalField('icon', glyph), disabled: !command, run: () => { if (command) this.app.act(() => this.dispatch(command)) } };
  }

  select(caption: Caption, value: string, options: readonly OfficeOption[], change?: (value: string) => void): HTMLSelectElement {
    const control = element('select', 'office-select');
    const label = this.label(caption);
    control.setAttribute('aria-label', label);
    control.dataset.officeCommand = label;
    control.dataset.officeCommandId = caption[1];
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

function fitGroups(widths: { inline: number; compact: number; menuOnly?: boolean }[], room: number, keepThrough = -1, sheet = false, expand?: number): GroupDisplay[] {
  // Reserve compact buttons through the last essential group. This lets a
  // wide paragraph or style gallery yield space to its neighbours.
  if (expand !== undefined) keepThrough = widths.length - 1;
  let reserved = 0;
  for (let i = 0; i <= keepThrough; i++) reserved += itemAt(widths, i).compact;
  if (reserved > room) keepThrough = -1;
  let canExpand = true;
  let canFit = true;
  return widths.map((width, index) => {
    if (index <= keepThrough) {
      reserved -= width.compact;
      // Keep the remaining groups compact once the row starts folding.
      if (index === expand || (!width.menuOnly && width.inline > room - reserved)) canExpand = false;
      const mode = canExpand && !width.menuOnly ? 'inline' : 'compact';
      room -= width[mode];
      return mode;
    }
    const next = widths[index+1];
    // Keep the next group reachable on narrow sheet ribbons. If the last
    // inline group strands less than one trigger's width, collapse it only
    // when doing so actually makes room for both triggers.
    const share = sheet && next && width.inline + Math.min(next.inline,next.compact) > room
      && width.compact + next.compact <= room;
    if (canExpand && !width.menuOnly && width.inline <= room && !share) {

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

function commandLabel(control: HTMLElement) {
  return control.dataset.officeCommand ?? control.getAttribute('aria-label') ?? control.textContent;
}

function groupCommands(group: OfficeGroup): HTMLElement[] {
  return group.controls.flatMap(control => [
    ...(control.dataset.officeCommand ? [control] : []),
    ...control.querySelectorAll<HTMLElement>('[data-office-command]'),
  ]);
}

export function createOfficeRibbon(app: Workbench, ribbon: HTMLElement, storage: string, file: HTMLButtonElement, quick: HTMLElement[],
  pinFormat: () => string | undefined,
    tabTransition?: {commit:(id:string)=>Promise<void|false>|undefined; refresh:()=>void}) {
  const head = element('div', 'office-ribbon-head');
  const actions = element('div', 'office-quick-actions');
  const pinnedActions = element('div', 'office-pinned-actions');
  actions.append(...quick, pinnedActions);
  let wordRibbon = false;
  let wordActions: QuickAction[] = [];
  let holdWordTarget: (() => () => void) | undefined;
  const fileGlyph = icon('menu');
  const customizeOffice = button(officeLabel(app,['自定义快捷工具栏','Customize Quick Access Toolbar']), () => {
    const common = ['Bold','Italic','Format painter','Clear text formatting','Grow font','Find','Replace text','Word count','Show formatting marks','Page break'];
    const choices = available.filter(tab => !tab.contextual).flatMap(tab => tab.groups.flatMap(group =>
      groupCommands(group).flatMap(control => {
        if (!(control instanceof HTMLButtonElement)) return [];
        const id = pinId(tab,control);
        if (!pinned.includes(id) && !common.includes(control.dataset.officeCommandId ?? '')) return [];
        return [{id, label:commandLabel(control), checked:pinned.includes(id), run:() => changePin(id)}];
      })));
    const unique = new Map(choices.map(item => [item.id,item]));
    if (wordRibbon && preferences) return preferences.menu(customizeOffice,[...unique.values()],resetPins);
    app.popups.menu(customizeOffice, [...unique.values(), {
      label:officeLabel(app,['恢复默认快捷工具栏','Reset Quick Access Toolbar']),
      separated:true, disabled: !pinned.length, run: resetPins,
    }]);
  }, 'chevron-down','word-quick-menu');
  customizeOffice.setAttribute('aria-haspopup','menu');
  function resetPins() {
    pinned = [];
    if (pinStorage) localStorage.removeItem(pinStorage);
    renderPins();
  }
  let pinStorage: string | undefined;
  let pinned: string[] = [];
  function readPins(force=false): void {
    const format = pinFormat();
    const storage = format ? app.storage(':' + format + '-pinned-ribbon') : undefined;
    if (!force && storage === pinStorage) return;
    pinStorage = storage;
    pinned = [];
    if (!storage) return;
    try {
      const saved: unknown = JSON.parse(localStorage.getItem(storage) ?? '[]');
      if (isList(saved)) pinned = saved.filter((value): value is string => typeof value === 'string')
        .map(value => format === 'sheet' && value === 'home / Paste values' ? 'home / Paste' : value).slice(0, 8);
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
      label: group.caption, run: () => openGroup(itemAt(groupViews, index), overflow),
    }] : []) ?? [];
    app.popups.menu(eventElement(event), items);
  }, 'ellipsis', 'office-group-overflow');
  overflow.setAttribute('aria-haspopup', 'menu');
  body.append(groups, overflow);
  let available: OfficeTab[] = [];
  const temporary=new Set<string>();
  const isTemporary=(id:string)=>wordRibbon&&(id==='mailings'||id==='draw'||id==='developer');
  const displayedTabs=()=>available.filter(tab=>!isTemporary(tab.id)||temporary.has(tab.id));
  let current = localStorage.getItem(storage + ':tab') ?? 'home';
  let wordReturnTab = current;
  let folded = localStorage.getItem(storage + ':fold') === 'true';
  let preferences: QuickPreferences | undefined;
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
  let groupPopup: { panel: HTMLElement; anchor: HTMLButtonElement; view: RibbonGroup; dismiss: () => void } | undefined;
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
      run: () => changePin(id) }, ...(pinFormat()==='word' && pinned.includes(id) ? [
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
  const quickKey = app.storage(':sheet-quick-commands');
  let sheetQuick: [string, HTMLButtonElement, boolean][] = [];
  let focusSheet: (() => void) | undefined;
  let defaultIds: string[] = [];
  let quickIds = new Set<string>();
  function attachSheet(commands: typeof sheetQuick, focus: () => void) {
    sheetQuick = commands;
    focusSheet = focus;
    defaultIds = commands.filter(([, , enabled]) => enabled).map(([id]) => id);
    quickIds = new Set(defaultIds);
    try {
      const saved: unknown = JSON.parse(localStorage.getItem(quickKey) ?? 'null');
      if (isList(saved)) quickIds = new Set(saved.filter((id): id is string => typeof id === "string" && commands.some(([key]) => key === id)));
    } catch { /* Keep default buttons when preferences are unreadable. */ }
  }
  const autoKey = app.storage(':sheet-ribbon-auto-collapse');
  let autoCollapse = localStorage.getItem(autoKey) !== 'false';
  const narrow = window.matchMedia('(max-width: 480px)');
  let autoFolded = false;
  function syncAutoFold() {
    const shouldFold = pinFormat() === 'sheet' && autoCollapse && narrow.matches;
    if (shouldFold && !folded) { setFolded(true, true); autoFolded = true }
    else if (!shouldFold && autoFolded) setFolded(false, true);
  }
  narrow.addEventListener('change', syncAutoFold, { signal: events.signal });
  function quickLabel(id: string | undefined, control: HTMLButtonElement): string {
    return id === 'redo' ? officeLabel(app, ['恢复', 'Redo']) : id === 'pdf' ?
      officeLabel(app, ['输出为PDF', 'Export PDF']) : control.getAttribute('aria-label') ?? commandLabel(control);
  }
  function renderQuick() {
    const enabled = sheetQuick.flatMap(([id, control]) => {
      if (!quickIds.has(id)) return [];
      control.dataset.sheetQuick = id;
      if (id === 'redo' || id === 'pdf') {
        const shortcut = control.dataset.hint?.split(' · ')[1];
        control.dataset.hint = quickLabel(id, control) + (shortcut ? ' · ' + shortcut : '');
      }
      control.classList.toggle('office-quick-print', !['save','undo','redo'].includes(id));
      return [control];
    });
    actions.replaceChildren(...enabled, pinnedActions, customize, moreQuick);
    fit();
  }
  function changeQuick(id: string) {
    if (quickIds.has(id)) quickIds.delete(id);
    else quickIds.add(id);
    localStorage.setItem(quickKey, JSON.stringify([...quickIds]));
    renderQuick();
  }
  const alignKey=app.storage(':sheet-ribbon-align');
  const syncOptions=()=>{
    ribbon.toggleAttribute('data-align-left',localStorage.getItem(alignKey)==='left');
  };
  syncOptions();
  const captionKey = app.storage(':sheet-ribbon-group-names');
  let showSheetCaptions = localStorage.getItem(captionKey) === 'true';
  const customize = button(officeLabel(app, ['自定义快速访问工具栏', 'Customize Quick Access Toolbar']), () => {
    const commands = available.filter(tab => !tab.contextual).flatMap(tab => tab.groups.flatMap(group =>
      groupCommands(group).flatMap(control => control instanceof HTMLButtonElement && control.dataset.officeCommandId
        ? [{ id:pinId(tab,control), label:commandLabel(control), group:tab.caption }] : [])));
    const seen = new Set<string>();
    const menu = commands.filter(({id})=> !seen.has(id) && seen.add(id))
      .sort((a,b)=>Number(pinned.includes(b.id))-Number(pinned.includes(a.id)));
    const check = (label: string, checked: boolean, run: () => void): MenuAction =>
      ({label, checked, toggle: true, ...(checked && { icon: 'check' }), run});
    const other: MenuAction[] = menu.map(({id,label,group}) => check(label + ' · ' + group, pinned.includes(id), () => changePin(id)));
    const builtins = sheetQuick.map(([id, control]) => check(quickLabel(id, control), quickIds.has(id), () => changeQuick(id)));
    const defaults = defaultIds.length === quickIds.size && defaultIds.every(id => quickIds.has(id));
    app.popups.menu(customize.offsetWidth ? customize : moreQuick, [
      check(officeLabel(app,['显示功能区','Show ribbon']), !folded, () => setFolded(!folded)),
      check(officeLabel(app,['功能区按钮居中','Center ribbon buttons']), !ribbon.hasAttribute('data-align-left'), () => {
        localStorage.setItem(alignKey, ribbon.hasAttribute('data-align-left') ? 'center' : 'left');
        syncOptions();
        fit();
      }),
      check(officeLabel(app,['功能区自动折叠','Auto-collapse ribbon']), autoCollapse, () => {
        autoCollapse = !autoCollapse;
        localStorage.setItem(autoKey, String(autoCollapse));
        syncAutoFold();
      }),
      check(officeLabel(app,['显示功能区分组名','Show ribbon group names']), showSheetCaptions, () => {
        showSheetCaptions = !showSheetCaptions;
        localStorage.setItem(captionKey, String(showSheetCaptions));
        paint();
      }),
      {label: officeLabel(app,['自定义命令','Customize commands']), separated: true, run: () => {}, children: [
        ...builtins, {label: officeLabel(app,['其他命令…','More commands…']), separated: true, children: other, run: () => {}},
      ]},
      {label:officeLabel(app,['还原默认快捷栏','Reset Quick Access Toolbar']),disabled:!pinned.length && defaults,run:()=>{
        if (pinStorage) localStorage.removeItem(pinStorage);
        localStorage.removeItem(quickKey);
        pinned = [];
        quickIds = new Set(defaultIds);
        renderQuick();
        renderPins();
      }},
    ], {hoverMenu: true});
  }, 'chevron-down');
  customize.setAttribute('aria-haspopup','menu');
  const moreQuick = button(officeLabel(app,['更多快捷命令','More quick commands']), () => {
    const hidden = [...actions.querySelectorAll<HTMLButtonElement>('button[data-sheet-quick]')]
      .filter(action => !action.offsetWidth);
    app.popups.menu(moreQuick, [
      ...hidden.map(action=>({label:quickLabel(action.dataset.sheetQuick,action), disabled:action.disabled, run:()=>action.click()})),
      {label:commandLabel(customize), separated:!!hidden.length, run:()=>customize.click()},
    ]);
  },'ellipsis','sheet-quick-overflow');
  moreQuick.setAttribute('aria-haspopup','menu');
  customize.classList.add('sheet-quick-customize');
  const managePins = button(officeLabel(app, ['自定义快速访问工具栏', 'Customize Quick Access Toolbar']), () => {
    const groups = available.filter(tab => !tab.contextual).flatMap(tab => tab.groups.flatMap(group =>
      groupCommands(group).flatMap(control => control instanceof HTMLButtonElement && control.dataset.officeCommandId
        ? [{ id: pinId(tab, control), label: commandLabel(control), tab: tab.caption }] : [])));
    const byId = new Map(groups.map(item => [item.id, item]));
    const common = ['New slide', 'Layout', 'Format Painter', 'Find', 'From current slide', 'Start show from', 'Animation pane'];
    const keys = new Set([...pinned, ...groups.filter(item => common.includes(itemAt(item.id.split(' / '), 1))).map(item => item.id)]);
    const pins = [...keys].map(id => {
      const item = byId.get(id);
      return { label: item ? item.label + ' · ' + item.tab : id, ...(pinned.includes(id) ? { icon: 'check' } : {}), run: () => changePin(id) };
    });
    app.popups.menu(managePins, [...(settings?.items() ?? []),...pins]);
  }, 'chevron-down');
  managePins.setAttribute('aria-haspopup', 'menu');
  managePins.classList.add('office-manage-quick');
  actions.append(managePins);
  let settings: RibbonSettings | undefined;
  function renderPins(): void {
    const spreadsheet = pinFormat() === 'sheet';
    if (ribbon.classList.contains('sheet-ribbon') !== spreadsheet) {
      ribbon.classList.toggle('sheet-ribbon', spreadsheet);
      if (spreadsheet) { renderQuick(); syncAutoFold() }
      else actions.replaceChildren(...quick, pinnedActions);
      if (spreadsheet) {
        search.before(searchField);
        searchField.prepend(search);
      } else {
        searchField.replaceWith(search);
      }
      head.insertBefore(actions,spreadsheet ? tabs : search);
    }
    readPins();
    const slides = pinFormat() === 'slide';
    managePins.hidden = !slides;
    head.classList.toggle('office-slide-head', slides);
    if (slides) {
      body.dataset.slideRibbon = current;
      settings?.refresh();
    }
    else delete body.dataset.slideRibbon;
    pinnedActions.hidden = !pinStorage;
    if (pinnedActions.hidden) { pinnedActions.replaceChildren(); return }
    const commands = new Map(available.filter(tab => !tab.contextual).flatMap(tab => tab.groups.flatMap((group, groupIndex) =>
      groupCommands(group).flatMap(control => control instanceof HTMLButtonElement && control.dataset.officeCommandId
        ? [[pinId(tab, control), { tab, groupIndex, control }] as const] : []))));
    for (const [id, { control }] of commands) {
      if (pinListeners.has(control)) continue;
      pinListeners.add(control);
      control.addEventListener('contextmenu', event => {
        if (!pinFormat()) return;
        event.preventDefault();
        pinMenu(control, id);
      });
    }
    pinnedActions.replaceChildren(...pinned.flatMap(id => {
      const target = commands.get(id);
      if (!target) return [];
      const { tab, groupIndex, control } = target;
      const label = commandLabel(control);
      const action = button(label, () => {
        if (wordRibbon && control.hasAttribute('data-word-preserve-tab')) { control.click(); return }
        activate(tab.id, false, () => {
        const group = groupViews[groupIndex];
        const currentGroup=available.find(entry=>entry.id===tab.id)?.groups[groupIndex];
        const command=currentGroup && groupCommands(currentGroup).find(item=>pinId(tab,item)===id);
        if (!(command instanceof HTMLButtonElement) || command.disabled) return;
        if (group?.slot.inert || group?.slot.hasAttribute('data-word-condensed') && !command.offsetWidth) openGroup(group, overflow);
        else if (group?.slot.dataset.officeGroup === 'compact') openGroup(group, group.trigger);
        command.click();
        });
      }, 'pin');
      action.dataset.officePinned = id;
      const art = control.querySelector('.icon,svg');
      if (art) action.replaceChildren(art.cloneNode(true));
      action.disabled = control.disabled;
      if(pinFormat()==='pdf' && control.disabled && control.title)action.title=control.title;
      action.addEventListener('contextmenu', event => { event.preventDefault(); pinMenu(action, id) });
      return [action];
    }));
  }
  const allTabs = button(officeLabel(app, ['更多选项卡', 'More tabs']), event => {
    app.popups.menu(eventElement(event), displayedTabs().map(tab => ({
      label: tab.caption, ...(tab.id === current ? { icon: 'check' } : {}), run: () => activate(tab.id, true, true),
    })));
  }, 'chevron-down', 'office-tab-overflow');
  allTabs.setAttribute('aria-haspopup', 'menu');
  function executeCommand(tabId:string,index:number,command:string) {
    const activeGroup = available.find(entry => entry.id === tabId)?.groups[index];
    const target = activeGroup && groupCommands(activeGroup).find(control => control.dataset.officeCommand === command);
    if (!target || target.matches(':disabled')) return;
    const restoreGrid = wordRibbon && tabId==='table' ? holdWordTarget?.() : undefined;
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
    if (target instanceof HTMLButtonElement) {
      if (restoreGrid) wordGroupReturns.set(target,restoreGrid);
      try { target.click() } finally { if (restoreGrid) wordGroupReturns.delete(target) }
    }
  }
  let openWordSearch: { panel: HTMLElement; refresh():void } | undefined;
  function showWordCommands() {
    const restore=wordRibbon?holdWordTarget?.():undefined;
    const panel = element('div', 'menu office-command-search');
    const query = input(officeLabel(app, ['查找命令', 'Find commands']), '', 'search');
    const results = element('div', 'office-command-results');
    panel.append(query, results);
    const mac = navigator.platform.startsWith('Mac');
    const suggestions = [
      { tab: 'home', id: 'Paragraph settings', title: officeLabel(app,['段落…','Paragraph…']),
        shortcut: mac ? '⌥⌘M' : 'Ctrl+Alt+M', keys: mac ? 'Alt+Meta+M' : 'Control+Alt+M' },
      { tab: 'layout', id: 'Watermark', title: officeLabel(app,['插入水印…','Insert watermark…']) },
      { tab: 'reference', id: 'Table of contents settings', title: officeLabel(app,['插入目录','Insert table of contents']) },
    ];
    let chosen = -1;
    let lastResults: string | undefined;
    const searchControls = () => {
      const phrase = query.value.trim().toLocaleLowerCase();
      // Resolve recommendations on every refresh so the active selection,
      // protection and section match the corresponding ribbon command.
      const commands = available.flatMap(tab => tab.groups.flatMap((group, index) => groupCommands(group)
        .map(candidate => ({ tab, candidate, group, index }))));
      const featured = suggestions.flatMap(suggestion => {
        if (phrase && !suggestion.title.toLocaleLowerCase().includes(phrase)) return [];
        const entry = commands.find(({tab,candidate}) =>
          tab.id === suggestion.tab && candidate.dataset.officeCommandId === suggestion.id);
        if (!entry || phrase && entry.candidate.dataset.officeCommand?.toLocaleLowerCase().includes(phrase)) return [];
        return [{...entry,suggestion}];
      });
      const ordinary = phrase || !featured.length
        ? commands.filter(({candidate}) => candidate.dataset.officeCommand?.toLocaleLowerCase().includes(phrase)) : [];
      const matches = [...featured,...ordinary.map(entry => ({...entry,suggestion:undefined}))].slice(0,30);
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
      results.replaceChildren(...matches.map(({ tab, candidate, group, index, suggestion }, itemIndex) => {
        const command = commandLabel(candidate);
        const item = button(suggestion?.title ?? command, () => {
          executeCommand(tab.id,index,command);
        }, undefined, 'office-command-result');
        if (suggestion) {
          const glyph = candidate.querySelector('.icon');
          if (glyph) item.prepend(glyph.cloneNode(true));
          if (suggestion.keys) item.setAttribute('aria-keyshortcuts',suggestion.keys);
        }
        item.append(element('small', '', suggestion?.shortcut ?? tab.caption + ' · ' + group.caption));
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
      if (!phrase && featured.length) {
        results.prepend(element('strong','word-command-heading',officeLabel(app,['推荐的操作','Suggested commands'])));
      }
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
        const selected = itemAt(enabled, chosen);
        query.setAttribute('aria-activedescendant',selected.id);
        selected.scrollIntoView({block:'nearest'});
      } else if (event.key === 'Enter') {
        event.preventDefault();
        enabled[Math.max(0,chosen)]?.click();
      }
    });
    searchControls();
    app.popups.open(search,panel,true,false,'bottom',restore?()=>{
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
  }
  const searchTitle = officeLabel(app, ['查找命令', 'Find commands']);
  const searchField = element('div', 'sheet-command-field');
  const inlineSearch = input(searchTitle,'','search');
  inlineSearch.autocomplete = 'off';
  searchField.append(inlineSearch);
  const search = button(searchTitle, () => {
    if (wordRibbon) return showWordCommands();
    if (pinFormat() === 'slide') return showSearch(search);
    if (pinFormat() !== 'sheet') return showCommands();
    // Use one live query on both sides of the ribbon breakpoint. Detaching
    // the input here would also discard IME composition and keyboard focus.
    showCommands(inlineSearch);
    inlineSearch.focus({ preventScroll: true });
  }, 'search');
  inlineSearch.addEventListener('focus', () => showCommands(inlineSearch));
  inlineSearch.addEventListener('click', () => {
    if (!inlineSearch.hasAttribute('aria-expanded')) showCommands(inlineSearch);
  });
  function runLocatedControl(index:number,target:HTMLElement) {
    const view = groupViews[index];
    if (view?.slot.inert) openGroup(view, overflow);
    else if (view?.slot.dataset.officeGroup === 'compact') openGroup(view, view.trigger);
    target.focus({ preventScroll: true });
    if (!(target instanceof HTMLButtonElement)) return;
    // PDF actions anchor their popovers to the trigger outside the folded
    // group. A leftover group would intercept Escape in the new dialog.
    const foldedPdf = pinFormat()==='pdf' && target.classList.contains('office-action')
      && groupPopup?.view===view ? groupPopup : undefined;
    target.click();
    if (foldedPdf && foldedPdf===groupPopup) foldedPdf.dismiss();
  }
  function showCommands(inline?: HTMLInputElement) {
    if (inline?.hasAttribute('aria-expanded')) return;
    const session = new AbortController();
    events.signal.addEventListener('abort', () => session.abort(), {signal:session.signal, once:true});
    const panel = element('div', 'menu office-command-search');
    const query = inline ?? input(searchTitle, '', 'search');
    const sheet = pinFormat() === 'sheet';
    const results = element('div', 'office-command-results');
    if (sheet) {
      results.id = 'sheet-command-suggestions';
      query.setAttribute('role','combobox');
      query.setAttribute('aria-controls',results.id);
      query.setAttribute('aria-expanded','true');
      query.setAttribute('aria-autocomplete','list');
      results.setAttribute('role','listbox');
    }
    if (inline) {
      searchField.classList.add('office-command-search');
    } else panel.append(query);
    panel.append(results);
    let active: HTMLButtonElement | undefined;
    const resultMenus = new WeakMap<HTMLButtonElement, MenuAction[]>();
    const expandResult = (item: HTMLButtonElement) => {
      const items = resultMenus.get(item);
      if (!items || item.disabled) return;
      item.setAttribute('aria-expanded', 'true');
      // A confirmed menu command removes both layers. Restore the sheet
      // before dispatch so a repaint can keep the active cell focused.
      app.popups.menu(item, items.map(action => ({ ...action, run: () => {
        focusSheet?.();
        action.run();
      } })), {
        nested: true, restoreFocus: query,
        onClose: () => item.setAttribute('aria-expanded', 'false'),
      });
    };
    const searchControls = () => {
      active = undefined;
      query.removeAttribute('aria-activedescendant');
      const phrase = query.value.trim().toLocaleLowerCase();
      const matches = available.flatMap(tab => tab.groups.flatMap((group, index) => groupCommands(group).flatMap(candidate => {
        if (sheet && candidate.hasAttribute('data-search-duplicate')) return [];
        const menu = sheet ? commandMenus.get(candidate) : undefined;
        const name = commandLabel(candidate);
        const alias = menu?.alias && officeLabel(app, menu.alias);
        const entries: { command: string; shortcut?: SearchShortcut }[] = [{ command: alias ?? name }];
        if (phrase) for (const shortcut of menu?.shortcuts ?? []) entries.push({command: shortcut.label, shortcut});
        return entries.filter(({ command, shortcut }) => command.toLocaleLowerCase().includes(phrase)
          || (!shortcut && name.toLocaleLowerCase().includes(phrase))
          || (sheet && candidate.dataset.officeCommandId === 'AutoFilter' && candidate.dataset.hint?.toLocaleLowerCase().includes(phrase)))
          .map(entry => ({ tab, candidate, group, index, ...entry }));
      })));
      const preferred = matches.findIndex(({ shortcut }) => shortcut?.preferredFor &&
        phrase === officeLabel(app, shortcut.preferredFor).toLocaleLowerCase());
      if (preferred > 0) matches.unshift(...matches.splice(preferred, 1));
      results.replaceChildren(...matches.slice(0, 30).map(({ tab, candidate, group, index, command, shortcut }, ordinal) => {
        const item = button(command, () => {
          const activeGroup = available.find(entry => entry.id === tab.id)?.groups[index];
          const target = activeGroup && groupCommands(activeGroup).find(control =>
            control.dataset.officeCommand === candidate.dataset.officeCommand);
          if (!target || target.matches(':disabled')) return;
          if (shortcut) {
            const action = commandMenus.get(target)?.shortcuts?.find(item => item.label === shortcut.label);
            if (!action || action.disabled) return;
            if (action.children?.length) return expandResult(item);
            app.popups.closeAll();
            focusSheet?.();
            action.run();
            return;
          }
          app.popups.closeAll();
          activate(tab.id);
          runLocatedControl(index,target);
          if (sheet && document.activeElement === target && !document.querySelector('.menu,dialog[open]')) focusSheet?.();
        }, undefined, 'office-command-result');
        if (sheet) {
          item.id = 'sheet-command-' + ordinal;
          item.setAttribute('role','option');
        }
        const context = pinFormat() !== 'sheet' ? '' : candidate.dataset.officeCommandId==='AutoFilter'
          ? candidate.dataset.hint : candidate.matches(':disabled')
          ? candidate.dataset.disabledReason ?? officeLabel(app, ['请选择可编辑的单元格或区域','Select an editable cell or range']) : '';
        item.append(element('small', '', [tab.caption, group.caption, context].filter(Boolean).join(' · ')));
        item.disabled = candidate.matches(':disabled') || !!shortcut?.disabled;
        const items = shortcut ? shortcut.children : sheet ? commandMenus.get(candidate)?.items : undefined;
        if (items?.length && !item.disabled) {
          resultMenus.set(item, items);
          item.setAttribute('aria-haspopup', 'menu');
          item.setAttribute('aria-expanded', 'false');
          const arrow = icon('chevron-right');
          arrow.addEventListener('click', event => {
            event.stopPropagation();
            expandResult(item);
          });
          item.append(arrow);
        }
        return item;
      }));
      if (phrase && pinFormat() === 'sheet') {
        for (const [id,term,note] of [
          ['table', ['表格列筛选 表格工具','Table filter Table tools'],['请先选择表格中的单元格','Select a table cell first']],
          ['drawing',['图表格式 数据系列','Chart format Data series'],['请先选择图表','Select a chart first']],
          ['pivot',['透视表分析 字段','Pivot analysis Fields'],['请先选择透视表','Select a pivot table first']],
        ] as const) {
          if (!available.some(tab=>tab.id===id) && officeLabel(app,term).toLocaleLowerCase().includes(phrase))
            results.append(element('div','muted office-command-empty',officeLabel(app,note)));
        }
      }
      if (!results.children.length) results.append(element('div', 'muted office-command-empty', app.tr('noMatch')));
    };
    query.addEventListener('input', searchControls, {signal:session.signal});
    query.addEventListener('keydown', event => {
      if (event.isComposing) return;
      if (event.key === 'ArrowRight' && active && resultMenus.has(active)) {
        event.preventDefault();
        expandResult(active);
      } else if (sheet && (event.key === 'ArrowDown' || event.key === 'ArrowUp')) {
        event.preventDefault();
        const enabled = [...results.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')];
        if (!enabled.length) return;
        const step = event.key === 'ArrowDown' ? 1 : -1;
        const index = active ? enabled.indexOf(active) : step === 1 ? -1 : 0;
        active?.removeAttribute('data-active');
        active?.removeAttribute('aria-selected');
        active = itemAt(enabled, (index + step + enabled.length) % enabled.length);
        active.setAttribute('data-active','');
        active.setAttribute('aria-selected','true');
        active.scrollIntoView({block:'nearest'});
        query.setAttribute('aria-activedescendant', active.id);
      } else if (event.key === 'Enter') {
        event.preventDefault();
        (active ?? results.querySelector<HTMLButtonElement>('button:not(:disabled)'))?.click();
      } else if (event.key === 'Tab' && inline) app.popups.close();
    }, {signal:session.signal});
    searchControls();
    const restore=(event:KeyboardEvent)=>{
      if(event.key!=='Escape'||event.isComposing||pinFormat()!=='sheet'||!(event.target===query||event.target instanceof Node && panel.contains(event.target)))return;
      event.preventDefault();event.stopPropagation();app.popups.close();requestAnimationFrame(()=>focusSheet?.());
    };
    window.addEventListener('keydown',restore,{capture:true,signal:session.signal});
    if (inline) app.popups.suggestions(searchField, panel, () => {
      session.abort();
      searchField.classList.remove('office-command-search');
      inline.removeAttribute('aria-expanded');
      inline.removeAttribute('aria-controls');
      inline.removeAttribute('role');
      inline.removeAttribute('aria-autocomplete');
      inline.removeAttribute('aria-activedescendant');
      inline.value = '';
    });
    else {
      app.popups.open(search,panel,true,false,'bottom',()=>session.abort());
      query.focus();
    }
  }
  search.classList.add('office-command-trigger');
  // Preserve a backward paper selection until the search captures it. Native
  // pointer focus on the launcher can collapse the selection before click.
  search.addEventListener('pointerdown',event=>{
    if(wordRibbon&&event.button===0)event.preventDefault();
  },{signal:events.signal});
  search.classList.add('office-command-launcher');
  const searchLabel = officeLabel(app, ['查找命令', 'Find commands']);
  const inlineQuery = input(searchLabel, '', 'search');
  inlineQuery.className = 'office-command-inline';
  inlineQuery.setAttribute('aria-expanded', 'false');
  function commandIn(group: OfficeGroup, id: string) {
    return groupCommands(group).find(control => control.dataset.officeCommandId === id);
  }
  function commandControl(tabId: string, id: string) {
    const tab = available.find(entry => entry.id === tabId);
    return tab?.groups.map(group => commandIn(group, id)).find(Boolean);
  }
  function runCommand(tabId: string, id: string): void {
    const control = commandControl(tabId, id);
    if (!control || control.matches(':disabled')) return;
    app.popups.closeAll();
    // An edit can commit asynchronously during the tab change. Resolve the
    // command on the freshly painted ribbon before opening its group.
    activate(tabId, false, () => {
      const groups = available.find(entry => entry.id === tabId)?.groups ?? [];
      for (const [index, group] of groups.entries()) {
        const target = commandIn(group, id);
        if (!target) continue;
        if (target.matches(':disabled')) return;
        runLocatedControl(index,target);
        return;
      }
    });
  }
  const showSearch = (anchor: HTMLElement, inline = false) => {
    const panel = element('div', 'menu office-command-search');
    const query = inline ? inlineQuery : input(searchLabel, '', 'search');
    const results = element('div', 'office-command-results');
    if (!inline) panel.append(query);
    panel.append(results);
    const searchControls = () => {
      const phrase = query.value.trim().toLocaleLowerCase();
      const matches = available.flatMap(tab => tab.groups.flatMap((group, index) => groupCommands(group)
        .filter(candidate => candidate.dataset.officeCommand?.toLocaleLowerCase().includes(phrase))
        .map(candidate => ({ tab, candidate, group, index })))).slice(0, 30);
      results.replaceChildren(...matches.map(({ tab, candidate, group, index }) => {
        const command = commandLabel(candidate);
        const item = button(command, () => {
          app.popups.closeAll();
          activate(tab.id,false,()=>{
            const activeGroup = available.find(entry => entry.id === tab.id)?.groups[index];
            const target = activeGroup && groupCommands(activeGroup).find(control => control.dataset.officeCommand === command);
            if (!target || target.matches(':disabled')) return;
            runLocatedControl(index,target);
          });
        }, undefined, 'office-command-result');
        item.append(element('small', '', tab.caption + ' · ' + group.caption));
        item.disabled = candidate.matches(':disabled');
        return item;
      }));
      if (!matches.length) results.append(element('div', 'muted office-command-empty', app.tr('noMatch')));
    };
    const controller = new AbortController();
    query.addEventListener('input', searchControls, { signal: controller.signal });
    query.addEventListener('keydown', event => {
      if (event.key !== 'Enter' || event.isComposing) return;
      event.preventDefault();
      results.querySelector<HTMLButtonElement>('button:not(:disabled)')?.click();
    }, { signal: controller.signal });
    searchControls();
    if (inline) {
      inlineQuery.setAttribute('aria-expanded', 'true');
      app.popups.listbox(anchor, panel, () => {
        controller.abort();
        inlineQuery.value = '';
        inlineQuery.setAttribute('aria-expanded', 'false');
      });
    } else {
      app.popups.open(anchor, panel);
      query.focus();
    }
  };
  const beginSearch = () => { if (inlineQuery.getAttribute('aria-expanded') === 'false') showSearch(inlineQuery, true) };
  inlineQuery.addEventListener('focus', beginSearch);
  inlineQuery.addEventListener('click', beginSearch);
  inlineQuery.addEventListener('input', beginSearch);
  const collapse = button(officeLabel(app, ['折叠功能区', 'Collapse ribbon']), () => setFolded(!folded), 'chevron-up');
  head.append(file, tabs, allTabs, actions, inlineQuery, search, collapse);
  ribbon.append(head, body);
  // Fitting changes the measured tracks. Apply one layout after the current
  // resize delivery, so an ancestor and its children can settle together.
  let fitFrame: number | undefined;
  const observer = new ResizeObserver(() => {
    if (fitFrame !== undefined) return;
    fitFrame = requestAnimationFrame(() => {
      fitFrame = undefined;
      fit();
    });
  });
  for (const node of [head, body, tabTrack, groupTrack, searchField]) observer.observe(node);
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
    const tabEntries = [...tabTrack.children].filter(tab => tab instanceof HTMLButtonElement);
    const selected = Math.max(0, tabEntries.findIndex(entry => entry.dataset.officeTab === current));
    const lastEdge = tabEntries[selected] ? tabEntries[selected].offsetLeft + tabEntries[selected].offsetWidth : 0;
    let first = 0;
    while (first < selected && lastEdge - itemAt(tabEntries, first).offsetLeft > tabs.clientWidth) first++;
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
    const tab = activeTab();
    const selectedGroups = tab?.groups;
    const priority = (index: number) => {
      const group = selectedGroups?.[index];
      return (body.clientWidth <= 640 ? group?.narrowPriority : undefined) ?? group?.priority ?? 0;
    };
    const order = widths.map((_, index) => index).filter(index => !selectedGroups?.[index]?.overflow)
      .sort((a, b) => priority(b) - priority(a));
    const layoutFor = (room: number) => {
      const compacted = fitGroups(order.map(index => itemAt(widths, index)),
        body.hasAttribute('data-slide-ribbon') && body.hasAttribute('data-slide-scroll') ? Infinity : room);
      const result: GroupDisplay[] = widths.map(() => 'hidden');
      order.forEach((index, at) => { result[index] = itemAt(compacted, at) });
      return result;
    };
    const sheet = pinFormat() === 'sheet';
    const expandedGroups = tab?.expandedGroups?.(head.clientWidth);
    const arrange = (room: number) => pinFormat() === 'slide'
      ? layoutFor(room) : fitGroups(widths, room, keepThrough, sheet, expandedGroups);
    let layout = arrange(groups.clientWidth + overflow.offsetWidth);
    overflow.hidden = !condensed && !layout.includes('hidden');
    if (!overflow.hidden) layout = arrange(groups.clientWidth);
    groupTrack.toggleAttribute('data-fits', tab?.expandedGroups ? overflow.hidden : layout.every(mode=>mode==='inline'));
    groupViews.forEach(({ slot, frame, trigger }, index) => {
      const mode = itemAt(layout, index);
      slot.dataset.officeGroup = mode;
      slot.toggleAttribute('data-word-condensed',condensed && mode === 'inline' && !!itemAt(groupViews, index).details.length);
      slot.inert = mode === 'hidden';
      frame.inert = mode !== 'inline' && slot.contains(frame);
      trigger.inert = mode !== 'compact';
    });
    if (groupPopup?.panel.isConnected && (groupPopup.anchor === overflow
      ? overflow.hidden || !groupPopup.view.slot.inert && !groupPopup.view.slot.hasAttribute('data-word-condensed') : groupPopup.anchor.inert)) pinFormat()==='sheet' ? app.popups.closeAll() : groupPopup.dismiss();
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
    anchor.setAttribute('aria-expanded', 'true');
    const dismiss = app.popups.open(anchor, popup, true, false, 'bottom', () => {
      if (groupPopup?.panel === popup) groupPopup = undefined;
      wordGroupReturns.delete(anchor);
      if (moved.length) for (const {control,marker} of moved) marker.replaceWith(control);
      else slot.append(frame);
      frame.inert = slot.dataset.officeGroup !== 'inline';
      anchor.setAttribute('aria-expanded', 'false');
    });
    groupPopup = { panel: popup, anchor, view, dismiss };
    popup.querySelector<HTMLElement>(':is(button, select, input):not(:disabled)')?.focus({ preventScroll: true });
  }

  function closeTemporary() {
    if(folded&&!body.hidden){
      body.hidden=true;
      ribbon.removeAttribute('data-temporary');
      collapse.setAttribute('aria-expanded','false');
    }
  }
  document.addEventListener('pointerdown',event=>{
    if(event.target instanceof Element&&!ribbon.contains(event.target)&&!event.target.closest('.menu,dialog'))closeTemporary();
  },{capture:true,signal:events.signal});
  document.addEventListener('keydown',event=>{
    if(event.key!=='Escape'||event.isComposing||event.defaultPrevented||!ribbon.hasAttribute('data-temporary')||
      document.querySelector('dialog[open],.menu'))return;
    event.preventDefault();event.stopPropagation();
    closeTemporary();focusSheet?.();
  },{capture:true,signal:events.signal});
  function setFolded(value: boolean, automatic = false): void {
    ribbon.removeAttribute('data-temporary');
    autoFolded = false;
    folded = value;
    if (!automatic) localStorage.setItem(storage + ':fold', String(folded));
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

  let activation=0;
  function activate(id: string, focus = false, origin: boolean | (()=>void) = false): void {
    const fromTab = origin === true;
    const run = typeof origin === 'function' ? origin : undefined;
    const requested=++activation;
    const show=()=>{
      const changed = current !== id;
      if(isTemporary(id))temporary.add(id);
      if(wordRibbon&&current==='draw'&&id!=='draw')temporary.delete('draw');
      current = id;
      const selected = activeTab();
      if (!selected) return;
      if (!selected.contextual && !isTemporary(id)) wordReturnTab = current;
      if(wordRibbon)ribbon.dispatchEvent(new CustomEvent('word-tab-change',{detail:id}));
      localStorage.setItem(storage + ':tab', selected.contextual || isTemporary(id) ? (pinFormat() === 'word' ? wordReturnTab : 'home') : current);
      if (folded && wordRibbon && fromTab && (preferences?.auto()??true)) displayFold(true);
      else if(folded&&pinFormat()==='sheet'){
        body.hidden=false;
        ribbon.setAttribute('data-temporary','');
        collapse.setAttribute('aria-expanded','true');
        fit();
      }else setFolded(false);
      if (changed) paint();
      if (focus) tabButtons.get(id)?.focus({ preventScroll: true });
      tabTransition?.refresh();
      run?.();
    };
    const pending=id!==current ? tabTransition?.commit(id) : undefined;
    if (!pending) show();
    else app.act(async()=>{
      if (await pending===false) return;
      if (activation===requested && available.some(tab=>tab.id===id)) show();
    });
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
    activate(available[next].id, true, true);
  });

  function paint(): void {
    groupPopup?.dismiss();
    const selected = activeTab();
    const active = document.activeElement;
    const refocus = tabs.contains(active);
    const pressed = body.hasAttribute('data-slide-ribbon') && active instanceof HTMLButtonElement && groupTrack.contains(active)
      ? active.dataset.officeCommandId : undefined;
    const entries = displayedTabs().map(tab => {
      let label = tabButtons.get(tab.id);
      if (!label) {
        label = button(tab.caption, () => activate(tab.id, false, true), undefined, 'document-ribbon-tab');
        label.dataset.officeTab = tab.id;
        label.setAttribute('role', 'tab');
        label.addEventListener('dblclick', () => setFolded(wordRibbon || pinFormat()==='sheet' ? !folded : true));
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
    const format = pinFormat();
    const showCaption = format !== 'pdf' && (format !== 'sheet' || showSheetCaptions);
    groupViews = (selected?.groups ?? []).map(group => {
      const slot = element('div', 'office-group-slot');
      const frame = element('div', 'office-tool-group');
      const contents = element('div', 'office-group-controls');
      if (group.controls.length === 1 && itemAt(group.controls, 0).matches('.office-action:not(.office-compact)')) {
        itemAt(group.controls, 0).classList.add('office-primary');
      }
      contents.append(...group.controls);
      frame.setAttribute('role', 'group');
      frame.setAttribute('aria-label', group.caption);
      const heading = group.heading ?? group.caption;
      frame.classList.toggle('sheet-group-no-caption', format === 'sheet' && !showCaption);
      frame.append(contents);
      if (showCaption || group.launcher) {
        const caption = element('span', 'office-group-caption', showCaption ? heading : '');
        if (group.launcher) {
          group.launcher.classList.add('office-launcher');
          caption.append(group.launcher);
        }
        frame.append(caption);
      }
      const trigger = button(heading, () => openGroup(view, trigger), undefined, 'office-group-trigger');
      if (group.key) slot.dataset.officeGroupKey = frame.dataset.officeGroupKey = group.key;
      if (group.compactIcon) trigger.prepend(icon(group.compactIcon));
      if (wordRibbon) {
        trigger.dataset.wordSplitArrow = '';
        const art = contents.querySelector('.icon:not(.office-menu-arrow)');
        if (!group.compactIcon && art) trigger.prepend(art.cloneNode(true));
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
    if(wordRibbon){
      for(const item of ribbon.querySelectorAll<HTMLElement>('button[aria-haspopup]:not([aria-expanded])')){
        item.setAttribute('aria-expanded','false');
      }
    }
    renderPins();
    fit();
    if (refocus && !tabs.contains(document.activeElement)) tabButtons.get(current)?.focus({ preventScroll: true });
    else if (pressed && !active?.isConnected && document.activeElement === document.body) {
      groupTrack.querySelector<HTMLButtonElement>('button[data-office-command-id="' + CSS.escape(pressed) + '"]:not(:disabled)')
        ?.focus({ preventScroll: true });
    }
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
      const prior=itemAt(old, i);
      if (group.caption!==prior.caption || group.controls.length!==prior.controls.length) return false;
      if (group.controls.length===1 && itemAt(group.controls, 0).matches('.office-action:not(.office-compact)'))
        itemAt(group.controls, 0).classList.add('office-primary');
      if (group.controls.some((item,j)=>{
        const previous=itemAt(prior.controls, j);
        return item.tagName!==previous.tagName || item.className!==previous.className ||
          item.hidden!==previous.hidden || item.textContent!==previous.textContent ||
          item.dataset.officeCommand!==previous.dataset.officeCommand;
      })) return false;
    }
    available=next;
    for(const [i,group] of updated.entries()){
      const view=itemAt(groupViews, i);
      view.group=group;
      view.frame.firstElementChild?.replaceChildren(...group.controls);
      view.details=[...view.frame.querySelectorAll<HTMLElement>('[data-word-detail]')];
    }
    renderPins();
    // The existing ResizeObserver still handles changes in available space.
    return true;
  }

  setFolded(folded);
  return {
    attachSheet,
    attachWord(setup: (app: Workbench, ribbon: HTMLElement, firstPin: HTMLElement, actions: QuickAction[],
      folded: () => boolean, fold: (value: boolean) => void, fit: () => void, hold?: () => () => void) => QuickPreferences,
      controls: QuickAction[], hold: () => () => void) {
      wordActions = controls;
      holdWordTarget = hold;
      preferences = setup(app, ribbon, pinnedActions, wordActions, () => folded, setFolded, fit, holdWordTarget);
    },
    attachSlides(setup: (app: Workbench, head: HTMLElement, body: HTMLElement, actions: HTMLElement,
      folded: () => boolean, fold: (value: boolean) => void, fit: () => void, reset: () => void) => RibbonSettings) {
      settings ??= setup(app, head, body, actions, () => folded, setFolded, fit, () => {
        if (pinStorage) localStorage.removeItem(pinStorage);
        pinned = [];
        renderPins();
      });
    },
    get selectedTab(){return current},
    update(next: OfficeTab[], sameWordRun=false, preferred?:string) {
      if (sameWordRun && refreshWordHome(next)) return;
      available = next;
      if (preferred && next.some(tab => tab.id === preferred)) {
        current = preferred;
        if (pinFormat() !== 'pdf') setFolded(false);
      }
      const isWord = pinFormat() === 'word';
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
          // Keep the direct entry on first open. Once dismissed, Developer is
          // reopened explicitly from Tools, just like the other temporary tabs.
          temporary.add('developer');
          tabs.before(actions);
          actions.append(customizeOffice);
          const mac=navigator.platform.startsWith('Mac'),modifier=mac?'Meta+':'Control+';
          const shortcuts:Record<string,string>={save:'S',print:'P',preview:'Alt+P',undo:'Z',redo:mac?'Shift+Z':'Y'};
          for(const {id,control} of wordActions){
            if(shortcuts[id])control.setAttribute('aria-keyshortcuts',modifier+shortcuts[id]);
          }
          file.prepend(fileGlyph);
          preferences?.load();
        } else {
          for(const {control} of wordActions) {
            control.hidden=!quick.includes(control);
            delete control.dataset.wordQuick;
            control.removeAttribute('aria-keyshortcuts');
          }
          for (const control of quick) pinnedActions.before(control);
          allTabs.after(actions);
          customizeOffice.remove();
          fileGlyph.remove();
        }
      }
      if(!isWord)temporary.clear();
      if (!next.some(tab => tab.id === current) || isTemporary(current)&&!temporary.has(current)) {
        const previous = pinFormat() === 'word' && next.find(tab => tab.id === wordReturnTab && !tab.contextual);
        current = (previous || next[0])?.id ?? 'home';
      }
      paint();
    },
    activate,current:()=>current,
    get commands() { return { available, groupCommands, executeCommand } },
    setWordPanelFold(fold:boolean) {if (wordRibbon) setFolded(fold,true)},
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
    commandControl, runCommand,
    search:()=>showSearch(search),
    commandGroups:(tabId:string)=>available.find(tab=>tab.id===tabId)?.groups.map(group=>({
      title:group.caption,controls:groupCommands(group),
    }))??[],
    activeTab: () => current,
    dispose: () => {
      events.abort();
      activation++;
      observer.disconnect();
      if (fitFrame !== undefined) cancelAnimationFrame(fitFrame);
      settings?.dispose();
      groupPopup?.dismiss();
    },
  };
}
