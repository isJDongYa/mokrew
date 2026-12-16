import { button, element, icon, input } from './dom.js';
import type { MenuAction } from './dom.js';
import type { Workbench } from './web.js';

export type Fields = Record<string, unknown>;
export type Caption = readonly [chinese: string, english: string];
export type OfficeOption = readonly [value: string, caption: Caption];
export type OfficeField = { id: string; label: Caption; value?: string; type?: string; options?: readonly OfficeOption[];
  decorateInput?:(control:HTMLInputElement)=>HTMLElement };
type OfficeGroup = { caption: string; controls: HTMLElement[]; launcher?: HTMLButtonElement; sheetHome?: { key:string; glyph:string } };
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
type SearchMenu = { alias?: Caption; shortcuts?: MenuAction[] };
const commandMenus = new WeakMap<HTMLElement, SearchMenu & { items: MenuAction[] }>();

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

  action(caption: Caption, glyph: string, run: (anchor: HTMLElement) => void, options: { disabled?: boolean; pressed?: boolean; compact?: boolean } = {}): HTMLButtonElement {
    const label = this.label(caption);
    const control = button(label, () => {
      const popup = control.closest('.office-group-popup');
      run(popup ? popupAnchors.get(popup) ?? control : control);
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
    anchorMode: 'element' | 'position' = 'element'): HTMLButtonElement {
    return this.action(caption, glyph, anchor => {
      if (!run) return;
      this.app.form(anchorMode === 'position' ? anchor.getBoundingClientRect() : anchor, fields.map(spec => ({ ...spec, label: this.label(spec.label),
        step: spec.type === 'number' ? 'any' : undefined,
        options: spec.options?.map(([value, caption]) => ({ value, label: this.label(caption) })),
      })), async values => this.dispatch(await run(values)));
    }, { disabled: !run });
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

type RibbonGroup = { frame: HTMLElement; slot: HTMLElement; trigger: HTMLButtonElement; inlineWidth: number };
type GroupDisplay = 'inline' | 'compact' | 'hidden';

function fitGroups(widths: { inline: number; compact: number }[], room: number, sheet: boolean): GroupDisplay[] {
  let canExpand = true;
  let canFit = true;
  return widths.map((width,index) => {
    const next = widths[index+1];
    // Keep the next group reachable on narrow sheet ribbons. If the last
    // inline group strands less than one trigger's width, collapse it only
    // when doing so actually makes room for both triggers.
    const share = sheet && next && width.inline + Math.min(next.inline,next.compact) > room
      && width.compact + next.compact <= room;
    if (canExpand && width.inline <= room && !share) {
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

// Home condenses the six data commands into two rows before switching to
// group buttons. Reserve every remaining button before expanding a group.
function fitSheetHome(widths: {inline:number; compact:number}[], room: number, width: number): GroupDisplay[] {
  const limit = width >= 1240 ? 7 : width >= 990 ? 3 : 2;
  const layout: GroupDisplay[] = widths.map(() => 'compact');
  let free = room - widths.reduce((sum,w) => sum + w.compact,0);
  if (free < 0 || width < 720) return fitGroups(widths,room,true);
  for (const [index,w] of widths.entries()) {
    if (index >= limit || w.inline - w.compact > free) break;
    layout[index] = 'inline';
    free -= w.inline - w.compact;
  }
  return layout;
}

function groupCommands(group: OfficeGroup): HTMLElement[] {
  return group.controls.flatMap(control => [
    ...(control.dataset.officeCommand ? [control] : []),
    ...control.querySelectorAll<HTMLElement>('[data-office-command]'),
  ]);
}

export function createOfficeRibbon(app: Workbench, ribbon: HTMLElement, storage: string, file: HTMLButtonElement, quick: HTMLElement[],
  pinFormat?: () => string | undefined, sheetQuick: [string, HTMLButtonElement, boolean][] = [],focusSheet?:()=>void) {
  const head = element('div', 'office-ribbon-head');
  const actions = element('div', 'office-quick-actions');
  const pinnedActions = element('div', 'office-pinned-actions');
  actions.append(...quick, pinnedActions);
  let pinStorage: string | undefined;
  let pinned: string[] = [];
  function readPins(): void {
    const format = pinFormat?.();
    const storage = format ? app.storage(':' + format + '-pinned-ribbon') : undefined;
    if (storage === pinStorage) return;
    pinStorage = storage;
    pinned = [];
    if (!storage) return;
    try {
      const saved: unknown = JSON.parse(localStorage.getItem(storage) ?? '[]');
      if (Array.isArray(saved)) pinned = saved.filter((value): value is string => typeof value === 'string')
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
    const items = activeTab()?.groups.flatMap((group, index) => groupViews[index]?.slot.inert ? [{
      label: group.caption, run: () => openGroup(groupViews[index]!, overflow),
    }] : []) ?? [];
    app.popups.menu(event.currentTarget as HTMLElement, items);
  }, 'ellipsis', 'office-group-overflow');
  overflow.setAttribute('aria-haspopup', 'menu');
  body.append(groups, overflow);
  let available: OfficeTab[] = [];
  let current = localStorage.getItem(storage + ':tab') ?? 'home';
  let folded = localStorage.getItem(storage + ':fold') === 'true';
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
      run: () => changePin(id) }]);
  }
  const events=new AbortController();
  const quickKey = app.storage(':sheet-quick-commands');
  const defaultIds = sheetQuick.filter(([, , enabled]) => enabled).map(([id]) => id);
  let quickIds = new Set(defaultIds);
  try {
    const saved: unknown = JSON.parse(localStorage.getItem(quickKey) ?? 'null');
    if (Array.isArray(saved)) quickIds = new Set(saved.filter(id => sheetQuick.some(([key]) => key === id)));
  } catch { /* Keep default buttons when preferences are unreadable. */ }
  const autoKey = app.storage(':sheet-ribbon-auto-collapse');
  let autoCollapse = localStorage.getItem(autoKey) !== 'false';
  const narrow = window.matchMedia('(max-width: 480px)');
  let autoFolded = false;
  function syncAutoFold() {
    const shouldFold = pinFormat?.() === 'sheet' && autoCollapse && narrow.matches;
    if (shouldFold && !folded) { setFolded(true, true); autoFolded = true }
    else if (!shouldFold && autoFolded) setFolded(false, true);
  }
  narrow.addEventListener('change', syncAutoFold, { signal: events.signal });
  function quickLabel(id: string, control: HTMLButtonElement): string {
    return id === 'redo' ? officeLabel(app, ['恢复', 'Redo']) : id === 'pdf' ?
      officeLabel(app, ['输出为PDF', 'Export PDF']) : control.getAttribute('aria-label')!;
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
        ? [{ id:pinId(tab,control), label:control.dataset.officeCommand!, group:tab.caption }] : [])));
    const seen = new Set<string>();
    const menu = commands.filter(({id})=> !seen.has(id) && seen.add(id))
      .sort((a,b)=>Number(pinned.includes(b.id))-Number(pinned.includes(a.id)));
    const check = (label: string, checked: boolean, run: () => void): MenuAction =>
      ({label, checked, toggle: true, icon: checked ? 'check' : undefined, run});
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
      ...hidden.map(action=>({label:quickLabel(action.dataset.sheetQuick!,action), disabled:action.disabled, run:()=>action.click()})),
      {label:customize.getAttribute('aria-label')!, separated:!!hidden.length, run:()=>customize.click()},
    ]);
  },'ellipsis','sheet-quick-overflow');
  moreQuick.setAttribute('aria-haspopup','menu');
  customize.classList.add('sheet-quick-customize');
  function renderPins(): void {
    const spreadsheet = pinFormat?.() === 'sheet';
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
        activate(tab.id);
        const group = groupViews[groupIndex];
        if (group?.slot.inert) openGroup(group, overflow);
        else if (group?.slot.dataset.officeGroup === 'compact') openGroup(group, group.trigger);
        control.click();
      }, 'pin');
      action.dataset.officePinned = id;
      const art = control.querySelector('.icon,svg');
      if (art) action.replaceChildren(art.cloneNode(true));
      action.disabled = control.disabled;
      action.addEventListener('contextmenu', event => { event.preventDefault(); pinMenu(action, id) });
      return [action];
    }));
  }
  const allTabs = button(officeLabel(app, ['更多选项卡', 'More tabs']), event => {
    app.popups.menu(event.currentTarget as HTMLElement, available.map(tab => ({
      label: tab.caption, icon: tab.id === current ? 'check' : undefined, run: () => activate(tab.id, true),
    })));
  }, 'chevron-down', 'office-tab-overflow');
  allTabs.setAttribute('aria-haspopup', 'menu');
  const searchTitle = officeLabel(app, ['查找命令', 'Find commands']);
  const searchField = element('div', 'sheet-command-field');
  const inlineSearch = input(searchTitle,'','search');
  inlineSearch.autocomplete = 'off';
  searchField.append(inlineSearch);
  const search = button(searchTitle, () => {
    if (pinFormat?.() !== 'sheet') return showCommands();
    // Use one live query on both sides of the ribbon breakpoint. Detaching
    // the input here would also discard IME composition and keyboard focus.
    showCommands(inlineSearch);
    inlineSearch.focus({ preventScroll: true });
  }, 'search');
  inlineSearch.addEventListener('focus', () => showCommands(inlineSearch));
  inlineSearch.addEventListener('click', () => {
    if (!inlineSearch.hasAttribute('aria-expanded')) showCommands(inlineSearch);
  });
  function showCommands(inline?: HTMLInputElement) {
    if (inline?.hasAttribute('aria-expanded')) return;
    const session = new AbortController();
    events.signal.addEventListener('abort', () => session.abort(), {signal:session.signal, once:true});
    const panel = element('div', 'menu office-command-search');
    const query = inline ?? input(searchTitle, '', 'search');
    const sheet = pinFormat?.() === 'sheet';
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
        const name = candidate.dataset.officeCommand!;
        const alias = menu?.alias && officeLabel(app, menu.alias);
        const entries: { command: string; shortcut?: MenuAction }[] = [{ command: alias ?? name }];
        if (phrase) for (const shortcut of menu?.shortcuts ?? []) entries.push({command: shortcut.label, shortcut});
        return entries.filter(({ command, shortcut }) => command.toLocaleLowerCase().includes(phrase)
          || (!shortcut && name.toLocaleLowerCase().includes(phrase))
          || (sheet && candidate.dataset.officeCommandId === 'AutoFilter' && candidate.dataset.hint?.toLocaleLowerCase().includes(phrase)))
          .map(entry => ({ tab, candidate, group, index, ...entry }));
      }))).slice(0, 30);
      // The workbook theme and the cell font picker act on different scopes.
      if (sheet && phrase === officeLabel(app, ['字体','Fonts']).toLocaleLowerCase()) {
        const theme = matches.findIndex(hit => hit.candidate.dataset.officeCommandId === 'Theme fonts');
        if (theme > 0) matches.unshift(...matches.splice(theme, 1));
      }
      results.replaceChildren(...matches.map(({ tab, candidate, group, index, command, shortcut }, ordinal) => {
        const item = button(command, () => {
          const activeGroup = available.find(entry => entry.id === tab.id)?.groups[index];
          const target = activeGroup && groupCommands(activeGroup).find(control =>
            control.dataset.officeCommand === candidate.dataset.officeCommand);
          if (!target || target.matches(':disabled')) return;
          if (shortcut) {
            const action = commandMenus.get(target)?.shortcuts?.find(item => item.label === shortcut.label);
            if (!action || action.disabled) return;
            app.popups.closeAll();
            focusSheet?.();
            action.run();
            return;
          }
          app.popups.closeAll();
          activate(tab.id);
          const view = groupViews[index];
          if (view?.slot.inert) openGroup(view, overflow);
          else if (view?.slot.dataset.officeGroup === 'compact') openGroup(view, view.trigger);
          target.focus({ preventScroll: true });
          if (target instanceof HTMLButtonElement) target.click();
          if (sheet && document.activeElement === target && !document.querySelector('.menu,dialog[open]')) focusSheet?.();
        }, undefined, 'office-command-result');
        if (sheet) {
          item.id = 'sheet-command-' + ordinal;
          item.setAttribute('role','option');
        }
        const context = pinFormat?.() !== 'sheet' ? '' : candidate.dataset.officeCommandId==='AutoFilter'
          ? candidate.dataset.hint : candidate.matches(':disabled')
          ? candidate.dataset.disabledReason ?? officeLabel(app, ['请选择可编辑的单元格或区域','Select an editable cell or range']) : '';
        item.append(element('small', '', [tab.caption, group.caption, context].filter(Boolean).join(' · ')));
        item.disabled = candidate.matches(':disabled') || !!shortcut?.disabled;
        const items = sheet && !shortcut ? commandMenus.get(candidate)?.items : undefined;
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
      if (phrase && pinFormat?.() === 'sheet') {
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
        active = enabled[(index + step + enabled.length) % enabled.length]!;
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
      if(event.key!=='Escape'||event.isComposing||pinFormat?.()!=='sheet'||!(event.target===query||panel.contains(event.target as Node)))return;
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
  const collapse = button(officeLabel(app, ['折叠功能区', 'Collapse ribbon']), () => setFolded(!folded), 'chevron-up');
  head.append(file, tabs, allTabs, actions, search, collapse);
  ribbon.append(head, body);
  const observer = new ResizeObserver(fit);
  for (const node of [head, body, tabTrack, groupTrack, searchField]) observer.observe(node);

  function fit(): void {
    if (!head.clientWidth) return;
    allTabs.hidden = tabTrack.offsetWidth <= tabs.clientWidth + allTabs.offsetWidth;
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
    const widths = groupViews.map(view => {
      if (view.slot.contains(view.frame)) view.inlineWidth = Math.ceil(view.frame.getBoundingClientRect().width);
      return { inline: view.inlineWidth, compact: Math.ceil(view.trigger.getBoundingClientRect().width) };
    });
    const sheet = pinFormat?.() === 'sheet';
    const home = sheet && current==='home';
    const arrange = (room:number) => home ? fitSheetHome(widths,room,head.clientWidth) : fitGroups(widths,room,sheet);
    let layout = arrange(groups.clientWidth + overflow.offsetWidth);
    overflow.hidden = !layout.includes('hidden');
    if (!overflow.hidden) layout = arrange(groups.clientWidth);
    groupTrack.toggleAttribute('data-fits', home ? overflow.hidden : layout.every(mode=>mode==='inline'));
    groupViews.forEach(({ slot, frame, trigger }, index) => {
      const mode = layout[index]!;
      slot.dataset.officeGroup = mode;
      slot.inert = mode === 'hidden';
      frame.inert = mode !== 'inline' && slot.contains(frame);
      trigger.inert = mode !== 'compact';
    });
    if (groupPopup?.panel.isConnected && (groupPopup.anchor === overflow
      ? overflow.hidden || !groupPopup.view.slot.inert : groupPopup.anchor.inert)) app.popups.closeAll();
  }

  function openGroup(view: RibbonGroup, anchor: HTMLButtonElement): void {
    const { frame, slot } = view;
    const popup = element('div', 'menu office-group-popup');
    popup.setAttribute('role', 'dialog');
    popup.setAttribute('aria-label', frame.getAttribute('aria-label') ?? '');
    popup.append(frame);
    frame.inert = false;
    popupAnchors.set(popup, anchor);
    groupPopup = { panel: popup, anchor, view };
    anchor.setAttribute('aria-expanded', 'true');
    app.popups.open(anchor, popup, true, false, 'bottom', () => {
      if (groupPopup?.panel === popup) groupPopup = undefined;
      slot.append(frame);
      frame.inert = slot.dataset.officeGroup !== 'inline';
      anchor.setAttribute('aria-expanded', 'false');
    });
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
    body.hidden = folded;
    collapse.setAttribute('aria-expanded', String(!folded));
    const label = officeLabel(app, folded ? ['展开功能区', 'Expand ribbon'] : ['折叠功能区', 'Collapse ribbon']);
    collapse.setAttribute('aria-label', label);
    collapse.dataset.hint = label;
    collapse.replaceChildren(icon(folded ? 'chevron-down' : 'chevron-up'));
    fit();
  }

  function activate(id: string, focus = false): void {
    const changed = current !== id;
    current = id;
    const selected = activeTab();
    if (!selected) return;
    localStorage.setItem(storage + ':tab', selected.contextual ? 'home' : current);
    if(folded&&pinFormat?.()==='sheet'){
      body.hidden=false;
      ribbon.setAttribute('data-temporary','');
      collapse.setAttribute('aria-expanded','true');
      fit();
    }else setFolded(false);
    if (changed) paint();
    if (focus) tabButtons.get(id)?.focus({ preventScroll: true });
  }

  tabs.addEventListener('keydown', event => {
    if (!(event.target instanceof HTMLButtonElement) || event.target.getAttribute('role') !== 'tab') return;
    const index = available.findIndex(tab => tab.id === current);
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? available.length - 1
      : event.key === 'ArrowLeft' ? (index + available.length - 1) % available.length
        : event.key === 'ArrowRight' ? (index + 1) % available.length : -1;
    if (!available[next]) return;
    event.preventDefault();
    activate(available[next]!.id, true);
  });

  function paint(): void {
    if (groupPopup?.panel.isConnected) app.popups.closeAll();
    const selected = activeTab();
    const active = document.activeElement;
    const refocus = tabs.contains(active);
    const entries = available.map(tab => {
      let label = tabButtons.get(tab.id);
      if (!label) {
        label = button(tab.caption, () => activate(tab.id), undefined, 'document-ribbon-tab');
        label.dataset.officeTab = tab.id;
        label.setAttribute('role', 'tab');
        label.addEventListener('dblclick', () => setFolded(pinFormat?.()==='sheet'?!folded:true));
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
      const showCaption = pinFormat?.() !== 'sheet' || showSheetCaptions;
      const heading = pinFormat?.() === 'sheet' && current === 'home' ?
        ({'对齐':'对齐方式','数字与样式':'数字格式','数据操作':'数据处理'} as Record<string, string>)[group.caption] ?? group.caption : group.caption;
      const caption = element('span', 'office-group-caption', showCaption ? heading : '');
      frame.classList.toggle('sheet-group-no-caption', !showCaption);
      if (group.launcher) {
        group.launcher.classList.add('office-launcher');
        caption.append(group.launcher);
      }
      frame.append(contents);
      if (showCaption || group.launcher) frame.append(caption);
      const trigger = button(heading, () => openGroup(view, trigger), undefined, 'office-group-trigger');
      if (group.sheetHome) {
        slot.dataset.sheetHome = frame.dataset.sheetHome = group.sheetHome.key;
        trigger.prepend(icon(group.sheetHome.glyph));
      }
      trigger.append(icon('chevron-down'));
      trigger.setAttribute('aria-haspopup', 'dialog');
      trigger.setAttribute('aria-expanded', 'false');
      const view = { frame, slot, trigger, inlineWidth: 0 };
      slot.append(frame, trigger);
      return view;
    });
    groupTrack.replaceChildren(...groupViews.map(view => view.slot));
    renderPins();
    fit();
    if (refocus && !tabs.contains(document.activeElement)) tabButtons.get(current)?.focus({ preventScroll: true });
  }

  setFolded(folded);
  return {
    update(next: OfficeTab[]) {
      available = next;
      if (!next.some(tab => tab.id === current)) current = next[0]?.id ?? 'home';
      paint();
    },
    activate,current:()=>current,
    dispose: () => {
      events.abort();
      observer.disconnect();
      if (groupPopup?.panel.isConnected) app.popups.closeAll();
    },
  };
}
