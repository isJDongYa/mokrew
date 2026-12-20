import { button, cursor, element, field, icon, input, textButton } from '@mokrew/workbench/ui/elements';
import { object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { navigationItem } from '@mokrew/document/ui/office-workbench';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { openSlideLayoutPicker } from './slide-insert-pickers.js';
import { mountSlideThumbnailDrag } from './slide-thumbnail-drag.js';
import type { SlideDropTarget, SlideInsertionPoint } from './slide-thumbnail-drag.js';

const titlePlaceholders = new Set(['title', 'ctrTitle']);

export function slideTitle(slide: Fields): string {
  const title = records(slide.elements).find(shape => titlePlaceholders.has(stringValue(object(shape.placeholder).type))
    && stringValue(shape.text).trim());
  return stringValue(title?.text).trim() || stringValue(slide.title ?? slide.name);
}

type SlideSection = { id: string; name: string; order: number };
type SlideSectionGroup = { section?: SlideSection; indexes: number[] };

export function slideSectionGroups(slideIds: readonly string[], sections: readonly Fields[]): SlideSectionGroup[] {
  const membership = new Map<string, SlideSection>();
  const empty: SlideSection[] = [];
  for (const [order, source] of sections.entries()) {
    const id = stringValue(source.id);
    if (!id || !Array.isArray(source.slideIds)) continue;
    const section = { id, name: stringValue(source.name), order };
    if (!source.slideIds.length) empty.push(section);
    for (const slide of source.slideIds) if (!membership.has(String(slide))) membership.set(String(slide), section);
  }
  const groups: SlideSectionGroup[] = [];
  let current: SlideSectionGroup | undefined;
  for (const [index, id] of slideIds.entries()) {
    const section = membership.get(id);
    if (!current || current.section !== section) {
      if (section) while (empty.length && empty[0]!.order < section.order) groups.push({ section: empty.shift()!, indexes: [] });
      current = { section, indexes: [] };
      groups.push(current);
    }
    current.indexes.push(index);
  }
  for (const section of empty) groups.push({ section, indexes: [] });
  return groups;
}

export type SlidePageSelection = { ids: Set<string>; pivot?: string };
export type SlideNavigationEdit =
  | { kind: 'move'; active: string; slideIds: readonly string[] }
  | { kind: 'copy'; active: string; slideIds: readonly string[] }
  | { kind: 'insert' }
  | { kind: 'delete'; active: string; position: number }
  | { kind: 'retain'; active: string };

export type SlideNavigation = {
  pageChanged: (index: number) => void;
  sync: (slide?: string, focus?: boolean) => void;
  isCollapsed: (id: string) => boolean;
  setCollapsed: (id: string, hide: boolean) => void;
};

export function mountSlideNavigationWidth(app: Workbench, workspace: HTMLElement, pane: HTMLElement, signal: AbortSignal) {
  const key = app.storage(':slide-navigation-width');
  const minWidth = 88;
  const maxWidth = () => Math.max(minWidth, Math.min(324, Math.floor(workspace.clientWidth * .43)));
  const separator = element('div', 'office-slide-navigation-grip');
  let requested = Number(localStorage.getItem(key)) || undefined;
  let drag: { pointer: number; start: number; from: number; previous?: number; direction: number } | undefined;
  pane.id = 'slide-navigation-' + crypto.randomUUID();
  separator.tabIndex = 0;
  separator.hidden = true;
  separator.setAttribute('role', 'separator');
  separator.setAttribute('aria-label', officeLabel(app, ['调整幻灯片导航宽度', 'Resize slide navigation']));
  separator.setAttribute('aria-orientation', 'vertical');
  separator.setAttribute('aria-controls', pane.id);
  separator.setAttribute('aria-valuemin', String(minWidth));
  pane.after(separator);

  function paint(): void {
    const maximum = maxWidth();
    pane.style.setProperty('--slide-navigation-limit', maximum + 'px');
    if (requested) pane.style.setProperty('--slide-navigation-width', requested + 'px');
    else pane.style.removeProperty('--slide-navigation-width');
    separator.setAttribute('aria-valuemax', String(maximum));
    separator.setAttribute('aria-valuenow', String(Math.round(pane.getBoundingClientRect().width)));
  }

  function resize(width: number): void {
    requested = Math.round(Math.max(minWidth, Math.min(maxWidth(), width)));
    paint();
  }
  function finish(cancel = false): void {
    if (!drag) return;
    const { pointer, previous } = drag;
    drag = undefined;
    if (cancel) {
      requested = previous;
      paint();
    } else if (requested !== undefined) localStorage.setItem(key, String(requested));
    if (separator.hasPointerCapture(pointer)) separator.releasePointerCapture(pointer);
  }
  const observer = new ResizeObserver(() => { if (!separator.hidden) paint() });
  observer.observe(workspace);
  signal.addEventListener('abort', () => observer.disconnect(), { once: true });
  separator.addEventListener('pointerdown', event => {
    if (event.button !== 0 || drag) return;
    event.preventDefault();
    separator.focus({ preventScroll: true });
    separator.setPointerCapture(event.pointerId);
    drag = { pointer: event.pointerId, start: event.clientX, from: pane.getBoundingClientRect().width, previous: requested,
      direction: getComputedStyle(workspace).direction === 'rtl' ? -1 : 1 };
  }, { signal });
  separator.addEventListener('pointermove', event => {
    if (drag?.pointer === event.pointerId) resize(drag.from + (event.clientX - drag.start) * drag.direction);
  }, { signal });
  separator.addEventListener('pointerup', event => { if (drag?.pointer === event.pointerId) finish() }, { signal });
  separator.addEventListener('lostpointercapture', event => { if (drag?.pointer === event.pointerId) finish(true) }, { signal });
  separator.addEventListener('keydown', event => {
    if (event.key === 'Escape' && drag) {
      event.preventDefault();
      finish(true);
      return;
    }
    const direction = getComputedStyle(workspace).direction === 'rtl' ? -1 : 1;
    const width = pane.getBoundingClientRect().width;
    const sizes: Record<string, number> = { Home: minWidth, End: maxWidth(),
      ArrowLeft: width - 16 * direction, ArrowRight: width + 16 * direction };
    if (!(event.key in sizes) || drag) return;
    event.preventDefault();
    resize(sizes[event.key]!);
    localStorage.setItem(key, String(requested));
  }, { signal });
  return (visible: boolean) => {
    if (separator.hidden === !visible) return;
    if (!visible) finish(true);
    separator.hidden = !visible;
    pane.toggleAttribute('data-slide-navigation-resizable', visible);
    if (visible) paint();
  };
}

export function slideRosterSignature(slideIds: readonly unknown[], sections: readonly Fields[]): string {
  return JSON.stringify([slideIds, sections.map(section => [section.id, section.slideIds])]);
}

export function planSlideThumbnailDrop(target: SlideInsertionPoint, slideIds: readonly string[], active: string, copy: boolean):
  { commands: Fields[]; intent: SlideNavigationEdit } {
  if (copy) return {
    commands: slideIds.map((slideId, index) => ({ kind: 'presentation.duplicateSlide', slideId,
      position: target.position + index, sectionId: target.sectionId })),
    intent: { kind: 'copy', slideIds, active },
  };
  return {
    commands: [{ kind: 'presentation.moveSlides', slideIds: [...slideIds], position: target.position, sectionId: target.sectionId }],
    intent: { kind: 'move', slideIds, active },
  };
}

export function selectSlidePages(selection: SlidePageSelection, visible: readonly string[], id: string,
  event: Pick<MouseEvent, 'shiftKey' | 'metaKey' | 'ctrlKey'>): void {
  const index = visible.indexOf(id);
  if (index < 0) return;
  const previous = visible.indexOf(selection.pivot ?? '');
  const additive = event.metaKey || event.ctrlKey;
  if (!additive) selection.ids.clear();
  if (event.shiftKey && previous >= 0) {
    for (const member of visible.slice(Math.min(index, previous), Math.max(index, previous) + 1)) selection.ids.add(member);
    return;
  }
  if (additive && selection.ids.has(id)) selection.ids.delete(id);
  else selection.ids.add(id);
  selection.pivot = id;
}

export function mountSlideNavigation(app: Workbench, pane: HTMLElement, target: HTMLElement, presentation: Fields, options: {
  key: string;
  current: () => number;
  jump: (index: number) => void;
  edit?: { selection: SlidePageSelection; apply: (commands: Fields[], intent: SlideNavigationEdit) => Promise<void>; present: () => void;
    copy: (ids: readonly string[], active: string) => Promise<void>; cut: (ids: readonly string[], active: string) => Promise<void>;
    paste: (position: number) => Promise<void>;
    replaceBackground: (anchor: HTMLElement, ids: readonly string[], active: string) => void;
    importFromFile: (anchor: HTMLElement) => void;
    formatBackground: (anchor: HTMLElement) => void;
    saveBackground: (id: string) => Promise<void> };
  activeSection?: () => string | undefined;
  selectSection?: (id: string) => void;
  thumbnail: (slide: Fields) => { paper: HTMLElement; render: (signal: AbortSignal) => Promise<void> };
  signal: AbortSignal;
}): SlideNavigation {
  const modeKey = options.key + ':navigator';
  const collapseKey = modeKey + ':collapsed';
  let mode = localStorage.getItem(modeKey) === 'outline' ? 'outline' : 'thumbnails';
  const collapsed = new Set<string>();
  try {
    const saved: unknown = JSON.parse(localStorage.getItem(collapseKey) ?? '[]');
    if (Array.isArray(saved)) for (const id of saved) if (typeof id === 'string') collapsed.add(id);
  } catch { /* Default to expanded sections. */ }
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const modes = element('div', 'office-slide-nav-modes');
  modes.setAttribute('role', 'group');
  modes.setAttribute('aria-label', local('幻灯片导航方式', 'Slide navigation mode'));
  const thumbnails = button(local('缩略图', 'Thumbnails'), () => changeMode('thumbnails'));
  const outline = button(local('大纲', 'Outline'), () => changeMode('outline'));
  modes.append(thumbnails, outline);
  const rows = element('div', 'office-slide-nav-rows');
  target.append(modes, rows);
  const slides = records(presentation.slides);
  const slideIds = slides.map(slide => stringValue(slide.id));
  const edit = options.edit;
  const selection = edit?.selection;
  const layouts = records(presentation.layouts);
  const layoutTools = edit && new OfficeTools(app, command => edit.apply([command], { kind: 'insert' }));
  const sections = records(presentation.sections);
  const groups = slideSectionGroups(slideIds, sections);
  const sectionBySlide = new Map(sections.flatMap(section => Array.isArray(section.slideIds)
    ? section.slideIds.map(id => [String(id), section] as const) : []));
  const dropPoints = new Map<HTMLElement, SlideInsertionPoint>();
  if (selection) {
    for (const id of selection.ids) if (!slideIds.includes(id)) selection.ids.delete(id);
    if (selection.pivot && !slideIds.includes(selection.pivot)) selection.pivot = undefined;
  }
  let selecting = -1;

  function visibleRows(): HTMLButtonElement[] {
    return [...rows.querySelectorAll<HTMLButtonElement>('button[data-slide-id]')].filter(row => !row.closest('[hidden]'));
  }
  function paintSelection() {
    for (const row of rows.querySelectorAll<HTMLButtonElement>('[data-slide-number]')) {
      if (selection && mode === 'thumbnails') row.setAttribute('aria-pressed',
        String(selection.ids.size ? selection.ids.has(row.dataset.slideId!) : Number(row.dataset.slideNumber) === options.current() + 1));
    }
  }
  function pick(index: number, event: Pick<MouseEvent, 'shiftKey' | 'metaKey' | 'ctrlKey'>): void {
    if (selection && mode === 'thumbnails') {
      selection.pivot ??= slideIds[options.current()];
      selectSlidePages(selection, visibleRows().map(row => row.dataset.slideId!), slideIds[index]!, event);
    }
    selecting = index;
    options.jump(index + 1);
    selecting = -1;
    paintSelection();
  }
  function run(commands: Fields[], intent: SlideNavigationEdit): void {
    if (edit && commands.length) app.act(() => edit.apply(commands, intent));
  }
  function choosePages(id: string): string[] {
    const ids = selection?.ids;
    return ids?.has(id) ? slideIds.filter(candidate => ids.has(candidate)) : [id];
  }
  function insertionPoint(position: number, section: Fields | SlideSection | undefined): SlideInsertionPoint {
    return { position, sectionId: stringValue(section?.id) || null, sectionName: stringValue(section?.name) || undefined };
  }
  function dropSlides(target: SlideInsertionPoint, ids: readonly string[], active: string, copy: boolean): void {
    const { commands, intent } = planSlideThumbnailDrop(target, ids, active, copy);
    run(commands, intent);
  }
  function insertSlide(anchor: HTMLElement, point: SlideInsertionPoint, fromFile?: () => void): void {
    if (!layoutTools) return;
    anchor.focus({ preventScroll: true });
    const sameSection = (slide: Fields | undefined) => slide && (stringValue(sectionBySlide.get(stringValue(slide.id))?.id) || null) === point.sectionId;
    const prior = slides[point.position - 1], next = slides[point.position];
    const nearby = sameSection(prior) ? prior : sameSection(next) ? next : prior ?? next;
    const master = object(nearby?.master).partPath;
    const blank = layouts.find(layout => layout.type === 'blank' && object(layout.master).partPath === master)
      ?? layouts.find(layout => layout.type === 'blank');
    openSlideLayoutPicker(layoutTools, anchor, presentation, layouts.filter(layout => layout !== blank), path =>
      run([{ kind: 'presentation.addSlide', position: point.position, sectionId: point.sectionId,
        layoutPartPath: path || stringValue(blank?.partPath) || undefined }], { kind: 'insert' }),
    { blank: blank ?? {}, fromFile });
  }
  if (edit && layouts.length) {
    const add = button(local('新建幻灯片', 'New slide'), () => {
      const index = options.current();
      insertSlide(add, insertionPoint(index + 1, sectionBySlide.get(slideIds[index]!)), () => edit.importFromFile(add));
    }, 'plus', 'office-slide-nav-add');
    add.setAttribute('aria-haspopup', 'menu');
    target.append(add);
  }
  function duplicate(ids: readonly string[], active: string): void {
    const last = ids.at(-1)!;
    dropSlides(insertionPoint(slideIds.indexOf(last) + 1, sectionBySlide.get(last)), ids, active, true);
  }
  function deleteSlides(ids: readonly string[]): void {
    if (ids.length >= slides.length) return;
    const active = slideIds[options.current()]!;
    const position = slideIds.slice(0, options.current()).filter(id => !ids.includes(id)).length;
    run(ids.map(slideId => ({ kind: 'presentation.deleteSlide', slideId })), { kind: 'delete', active, position });
  }
  function setLayout(anchor: HTMLElement, ids: readonly string[]): void {
    if (!layoutTools) return;
    anchor.focus({ preventScroll: true });
    const current = slides.filter(slide => ids.includes(stringValue(slide.id))).map(slide => stringValue(object(slide.layout).partPath));
    openSlideLayoutPicker(layoutTools, anchor, presentation, layouts, layoutPartPath => run(
      ids.map(slideId => ({ kind: 'presentation.setSlideLayout', slideId, layoutPartPath })),
      { kind: 'retain', active: slideIds[options.current()]! }),
    { current: current.every(path => path === current[0]) ? current[0] : undefined });
  }
  function newSlideAfter(index: number): void {
    const point = insertionPoint(index + 1, sectionBySlide.get(slideIds[index]!));
    const layoutPartPath = stringValue(object(slides[index]?.layout).partPath) || undefined;
    run([{ kind: 'presentation.addSlide', position: point.position, sectionId: point.sectionId, layoutPartPath }],
      { kind: 'insert' });
  }
  function openMenu(index: number, row: HTMLElement, event?: MouseEvent) {
    if (!selection || !edit) return;
    event?.preventDefault();
    event?.stopPropagation();
    const id = slideIds[index]!;
    if (!selection.ids.has(id)) pick(index, { shiftKey: false, metaKey: false, ctrlKey: false });
    row.focus({ preventScroll: true });
    const ids = choosePages(id);
    const picked = slides.filter(slide => ids.includes(stringValue(slide.id)));
    const mac = navigator.platform.startsWith('Mac');
    const shortcut = mac ? '⌘' : 'Ctrl+';
    const preserveSlide = local('演示文稿至少保留一页', 'A presentation must keep at least one slide');
    const addSection = local('新增节', 'Add section');
    const changeVisibility = (hidden: boolean) => picked.filter(slide => (slide.hidden === true) !== hidden)
      .map(slide => ({ kind: 'presentation.setSlideHidden', slideId: slide.id, hidden }));
    const menuItem = (caption: Caption, glyph: string, commands: Fields[]) => ({
      label: officeLabel(app, caption), icon: glyph, disabled: !commands.length,
      run: () => run(commands, { kind: 'retain', active: slideIds[options.current()]! }),
    });
    app.popups.menu(event && (event.clientX || event.clientY) ? cursor(event) : row, [
      { label: local('新建幻灯片', 'New slide'), icon: 'plus',
        disabled: !layouts.length, run: () => newSlideAfter(index) },
      { label: local('复制', 'Copy'), icon: 'copy', shortcut: shortcut + 'C', run: () => app.act(() => edit.copy(ids, id)) },
      { label: local('剪切', 'Cut'), icon: 'scissors', disabled: ids.length >= slides.length, disabledReason: preserveSlide,
        shortcut: shortcut + 'X', run: () => app.act(() => edit.cut(ids, id)) },
      { label: local('粘贴', 'Paste'), icon: 'clipboard-paste', shortcut: shortcut + 'V', run: () => app.act(() => edit.paste(index + 1)) },
      { label: picked.length === 1 ? local('复制幻灯片', 'Duplicate slide') : local('复制所选幻灯片', 'Duplicate selected slides'),
        icon: 'copy', run: () => duplicate(ids, ids.includes(slideIds[options.current()]!) ? slideIds[options.current()]! : id) },
      { label: local('版式', 'Layout'), icon: 'layout-template', disabled: !layouts.length, run: () => setLayout(row, ids) },
      menuItem(['重设幻灯片', 'Reset slide'], 'rotate-ccw', picked.filter(slide => object(slide.layout).partPath)
        .map(slide => ({ kind: 'presentation.resetSlidePlaceholders', slideId: slide.id }))),
      { label: addSection, icon: 'list-plus', disabled: ids.length !== 1,
        run: () => configureSection(row, addSection, { kind: 'create', slideId: id }) },
      menuItem(['隐藏幻灯片', 'Hide slides'], 'eye-off', changeVisibility(true)),
      menuItem(['取消隐藏幻灯片', 'Unhide slides'], 'eye', changeVisibility(false)),
      { label: local('更换背景图片', 'Change background picture'), icon: 'image-plus', separated: true,
        run: () => edit.replaceBackground(row, ids, slideIds[options.current()]!) },
      menuItem(['删除背景图片', 'Remove background picture'], 'image-off',
        picked.filter(page => object(object(page.directBackground).fill).kind === 'image')
          .map(page => ({ kind: 'presentation.setSlideBackgroundImage', slideId: page.id, background: null }))),
      { label: local('背景另存为图片', 'Save background as image'), icon: 'download', disabled: ids.length !== 1,
        run: () => app.act(() => edit.saveBackground(id)) },
      { label: local('设置背景格式', 'Format background'), icon: 'palette', run: () => edit.formatBackground(row) },
      { label: local('从此页放映', 'Play from this slide'), icon: 'play', separated: true, run: () => {
        options.jump(index + 1);
        edit.present();
      } },
      { label: local('删除幻灯片', 'Delete slides'), icon: 'trash-2', disabled: ids.length >= slides.length,
        disabledReason: preserveSlide, shortcut: mac ? '⌫' : 'Delete', danger: true, run: () => deleteSlides(ids) },
    ]);
  }

  function targetAt(x: number, y: number): SlideDropTarget | undefined {
    const bounds = rows.getBoundingClientRect();
    if (y < bounds.top) return;
    // At the scroll limit the sticky New Slide control is below the last gap.
    // Keep the last visible gap as the target, including a collapsed final section.
    if (y >= bounds.bottom && pane.scrollTop + pane.clientHeight >= pane.scrollHeight - 1) {
      const markers = rows.querySelectorAll<HTMLElement>('[data-slide-insert-position],[data-slide-section]');
      for (let i = markers.length - 1; i >= 0; i--) {
        const marker = markers[i]!;
        const point = dropPoints.get(marker);
        if (point && marker.getClientRects().length) return { ...point, marker, side:'after' };
      }
    }
    if (y > bounds.bottom) return;
    const aligned = Math.max(bounds.left + 1, Math.min(bounds.right - 1, x));
    const marker = rows.ownerDocument.elementFromPoint(aligned, y)?.closest<HTMLElement>(
      '[data-slide-insert-position], [data-slide-id], [data-slide-section]');
    if (!marker || !rows.contains(marker)) return;
    const point = dropPoints.get(marker);
    if (!point) return;
    if (!marker.dataset.slideId) return { ...point, marker, side: 'after' };
    const rect = marker.getBoundingClientRect();
    const after = y >= rect.top + rect.height / 2;
    return { ...point, position: point.position + Number(after), marker, side: after ? 'after' : 'before' };
  }

  function setCollapsed(id: string, hide: boolean): void {
    if (hide === collapsed.has(id)) return;
    if (hide) collapsed.add(id);
    else collapsed.delete(id);
    syncSection(id);
  }

  function syncSection(id: string): void {
    const open = !collapsed.has(id);
    for (const header of rows.querySelectorAll<HTMLButtonElement>('[data-slide-section]')) if (header.dataset.slideSection === id) {
      header.setAttribute('aria-expanded', String(open));
      (header.nextElementSibling as HTMLElement).hidden = !open;
    }
    localStorage.setItem(collapseKey, JSON.stringify([...collapsed]));
  }

  function configureSection(header: HTMLElement, title: string, action:
    | { kind: 'create'; slideId: string }
    | { kind: 'rename'; section: SlideSection }
    | { kind: 'remove'; section: SlideSection; members: string[]; active: string }): void {
    if (options.signal.aborted || !header.isConnected) return;
    const deleting = action.kind === 'remove';
    const sectionId = action.kind === 'create' ? undefined : action.section.id;
    const initial = action.kind === 'create' ? '' : action.section.name;
    const dialog = element('dialog', 'office-section-dialog');
    dialog.setAttribute('aria-label',title);
    const form = element('form');
    const name = input(local('节名称', 'Section name'), initial);
    name.maxLength = 255;
    const status = element('small');
    status.setAttribute('role','status');
    const accept = textButton(deleting ? local('确认删除', 'Delete') : local('确定', 'OK'),
      () => form.requestSubmit(), deleting ? 'trash-2' : 'check');
    const footer = element('footer');
    const close = () => dialog.close();
    const validate = () => {
      if (deleting) return true;
      const value = name.value.trim();
      const conflict = sections.some(item => item.id !== sectionId && stringValue(item.name).toLocaleLowerCase() === value.toLocaleLowerCase());
      status.textContent = !value ? local('请输入节名称', 'Enter a section name')
        : conflict ? local('此节名称已使用', 'This name is already in use') : '';
      accept.disabled = !value || conflict || value === initial;
      return !accept.disabled;
    };
    name.addEventListener('input',validate);
    footer.append(textButton(local('取消','Cancel'),close,'x'),accept);
    form.append(element('strong','',title),deleting
      ? element('p','', local('将删除「' + initial + '」和其中的 ' + action.members.length + ' 张幻灯片。',
        'Delete “' + initial + '” and its ' + action.members.length + ' slides?'))
      : field(name.placeholder,name),status,footer);
    dialog.append(form);
    dialog.addEventListener('close', () => {
      options.signal.removeEventListener('abort',close);
      dialog.remove();
      if (header.isConnected && !options.signal.aborted) header.focus({ preventScroll:true });
    }, { once:true });
    options.signal.addEventListener('abort', close, { once:true });
    form.addEventListener('submit', submit => {
      submit.preventDefault();
      if (!dialog.open || !validate() || options.signal.aborted) return;
      close();
      if (deleting) {
        const { members, active, section } = action;
        const ids = new Set(members);
        const position = slideIds.slice(0,options.current()).filter(id => !ids.has(id)).length;
        run([...members.map(slideId => ({kind:'presentation.deleteSlide',slideId})),{ kind: 'presentation.deleteSection', sectionId: section.id }],
          {kind:'delete',active,position});
      } else {
        const command = action.kind === 'create'
          ? { kind: 'presentation.addSection', startSlideId: action.slideId, name: name.value.trim() }
          : { kind: 'presentation.updateSection', sectionId, name: name.value.trim() };
        run([command], { kind: 'retain', active: slideIds[options.current()]! });
      }
    });
    document.body.append(dialog);
    validate();
    dialog.showModal();
    if (!deleting) { name.focus(); name.select() }
  }

  function openSectionMenu(section: SlideSection, header: HTMLButtonElement, event?: MouseEvent): void {
    if (!edit) return;
    const source = sections[section.order];
    if (!source || source.id !== section.id || !Array.isArray(source.slideIds)) return;
    event?.preventDefault();
    event?.stopPropagation();
    const active = slideIds[options.current()]!;
    const ids = new Set(source.slideIds.map(String));
    const members = slideIds.filter(id => ids.has(id));
    const previous = sections[section.order - 1];
    const sectionId = section.id;
    const retain = (commands: Fields[]) => run(commands, { kind: 'retain', active });
    const remove = (id: string) => ({ kind: 'presentation.deleteSection', sectionId: id });
    const rename = local('重命名分节', 'Rename section');
    const removeWithSlides = local('删除分节和幻灯片', 'Delete section and slides');
    const fold = (hide: boolean) => {
      for (const item of sections) {
        const id = stringValue(item.id);
        setCollapsed(id, hide);
      }
      header.focus({ preventScroll:true });
    };
    header.focus({ preventScroll:true });
    options.selectSection?.(sectionId);
    app.popups.menu(event && (event.clientX || event.clientY) ? cursor(event) : header,[
      {label:rename,icon:'pencil',run:()=>configureSection(header,rename,{kind:'rename',section})},
      {label:local('删除分节','Remove section'),disabled:!previous,
        run:()=>retain([{kind:'presentation.mergeSections',sectionId,targetSectionId:previous?.id}])},
      {label:removeWithSlides,disabled:members.length>=slides.length,danger:true,icon:'trash-2',run:()=>configureSection(header,removeWithSlides,{kind:'remove',section,members,active})},
      {label:local('删除所有分节','Remove all sections'),run:()=>retain(sections.map(item=>remove(stringValue(item.id))))},
      {label:local('分节上移','Move section earlier'),separated:true,disabled:!previous,icon:'arrow-up',
        run:()=>retain([{kind:'presentation.moveSection',sectionId,position:section.order-1}])},
      {label:local('分节下移','Move section later'),disabled:section.order===sections.length-1,icon:'arrow-down',
        run:()=>retain([{kind:'presentation.moveSection',sectionId,position:section.order+1}])},
      {label:local('全部折叠','Collapse all'),separated:true,run:()=>fold(true)},
      {label:local('全部展开','Expand all'),run:()=>fold(false)},
    ]);
  }

  function addThumbnailStatus(row: HTMLElement, slide: Fields): void {
    const markers = [
      { kind: 'hidden', glyph: 'eye-off', present: slide.hidden === true, label: app.tr('slideHidden') },
      { kind: 'animation', glyph: 'sparkles', present: records(slide.animations).length > 0, label: local('包含动画', 'Contains animations') },
      { kind: 'transition', glyph: 'layers', present: Boolean(slide.transition && object(slide.transition).type !== 'none'), label: local('包含切换', 'Contains a transition') },
      { kind: 'comments', glyph: 'message-square', present: records(slide.comments).length > 0
        || records(slide.modernComments).length > 0, label: local('包含批注', 'Contains comments') },
    ];
    const shown = markers.filter(marker => marker.present);
    if (!shown.length) return;
    const strip = element('span', 'office-slide-thumbnail-status');
    strip.setAttribute('aria-hidden', 'true');
    for (const [index, marker] of markers.entries()) {
      if (!marker.present) continue;
      const badge = icon(marker.glyph);
      badge.dataset.slideThumbnailStatus = marker.kind;
      badge.style.gridColumn = String(index + 1);
      strip.append(badge);
    }
    row.append(strip);
    row.setAttribute('aria-description', shown.map(marker => marker.label).join(' · '));
  }

  function appendOutline(slide: Fields, title: HTMLButtonElement, index: number, signal: AbortSignal): void {
    const group = element('section', 'office-slide-outline');
    title.id = 'slide-outline-' + crypto.randomUUID();
    group.setAttribute('aria-labelledby', title.id);
    const content = element('div', 'office-slide-outline-text');
    for (const shape of records(slide.elements)) {
      const placeholder = stringValue(object(shape.placeholder).type);
      if (shape.hidden || titlePlaceholders.has(placeholder) || ['dt', 'ftr', 'hdr', 'sldNum'].includes(placeholder)) continue;
      for (const paragraph of records(shape.paragraphs ?? object(shape.textBody).paragraphs)) {
        const plain = records(paragraph.runs).map(run => stringValue(run.text)).join('').trim();
        if (!plain) continue;
        const level = typeof paragraph.level === 'number' ? Math.min(8, Math.max(0, paragraph.level)) : 0;
        const line = element('p', '', plain);
        line.dataset.slideOutlineLevel = String(level);
        line.style.setProperty('--outline-level', String(level));
        content.append(line);
      }
    }
    if (content.childElementCount) {
      content.tabIndex = 0;
      content.addEventListener('dblclick', () => options.jump(index + 1), { signal });
      content.addEventListener('keydown', event => {
        if (event.key !== 'Enter') return;
        event.preventDefault();
        options.jump(index + 1);
      }, { signal });
      group.append(title, content);
    } else group.append(title);
    rows.append(group);
  }

  const preview = new WeakMap<Element, () => void>();
  let thumbnailsRender: AbortController | undefined;
  // A rapid series of jumps can cross several screens in consecutive frames.
  // Keep those targets observed until we actually start the thumbnail. Rows
  // leaving the viewport while queued can then be dropped and requested again.
  const pending = new Set<Element>();
  let scrolled = false;
  let queuedAt = 0;
  let paintFrame: number | undefined;
  function cancelPreviews(): void {
    if (paintFrame !== undefined) cancelAnimationFrame(paintFrame);
    paintFrame = undefined;
    pending.clear();
    scrolled = false;
    observer.disconnect();
  }
  function paintVisible(): void {
    paintFrame = undefined;
    if (options.signal.aborted || !pending.size) return;
    const now = performance.now();
    // Wait one frame for another scroll event, independent of refresh rate.
    // During sustained scrolling still start work at least every 120ms.
    const moving = scrolled;
    scrolled = false;
    if (moving && now - queuedAt < 120) {
      paintFrame = requestAnimationFrame(paintVisible);
      return;
    }
    const batch = Array.from(pending);
    pending.clear();
    for (const paper of batch) {
      if (!paper.isConnected || !pane.contains(paper)) continue;
      observer.unobserve(paper);
      preview.get(paper)?.();
      preview.delete(paper);
    }
  }
  pane.addEventListener('scroll', () => { scrolled = true }, { passive: true, signal: options.signal });
  const observer = new IntersectionObserver(entries => {
    for (const entry of entries) {
      if (entry.isIntersecting && entry.target.isConnected) pending.add(entry.target);
      else pending.delete(entry.target);
    }
    if (paintFrame !== undefined || !pending.size) return;
    queuedAt = performance.now();
    paintVisible();
  }, { root: pane, rootMargin: '100px 0px' });
  options.signal.addEventListener('abort', cancelPreviews, { once: true });

  function changeMode(next: 'thumbnails' | 'outline'): void {
    if (mode === next) return;
    mode = next;
    localStorage.setItem(modeKey, mode);
    render();
  }

  function render(): void {
    cancelPreviews();
    thumbnailsRender?.abort();
    thumbnailsRender = new AbortController();
    const signal = AbortSignal.any([options.signal, thumbnailsRender.signal]);
    rows.replaceChildren();
    dropPoints.clear();
    thumbnails.setAttribute('aria-pressed', String(mode === 'thumbnails'));
    outline.setAttribute('aria-pressed', String(mode === 'outline'));
    const registerDrag = edit && mode === 'thumbnails' ? mountSlideThumbnailDrag(app, pane, signal, {
      slideIds, targetAt, drop: dropSlides,
      pickUp: id => {
        const ids = choosePages(id);
        const active = slideIds[options.current()]!;
        return { ids, active: ids.includes(active) ? active : id };
      },
    }) : undefined;
    function appendInsertion(parent: HTMLElement, point: SlideInsertionPoint): void {
      if (!edit || mode !== 'thumbnails') return;
      const page = point.position + 1;
      const label = local('插入到第 ' + page + ' 页位置', 'Insert at slide position ' + page);
      const entry = button(label + (point.sectionName ? ' · ' + point.sectionName : ''), () => insertSlide(entry, point),
        'plus', 'office-slide-insert-position');
      entry.title = entry.getAttribute('aria-label')!;
      entry.dataset.slideInsertPosition = String(point.position);
      entry.dataset.slideInsertSection = point.sectionId ?? '';
      entry.setAttribute('aria-haspopup', 'menu');
      dropPoints.set(entry, point);
      parent.append(entry);
    }
    function appendSection(section: SlideSection, indexes: number[], position: number): HTMLDivElement {
      const { id, name } = section;
      const header = button(name || local('未命名节', 'Untitled section'), () => {
        options.selectSection?.(id);
        if (indexes.length || edit) {
          setCollapsed(id, !collapsed.has(id));
        }
      }, undefined, 'office-slide-section-title');
      header.prepend(icon(indexes.length ? 'chevron-right' : 'folder'));
      header.dataset.slideSection = id;
      const count = element('span', 'office-section-count',String(indexes.length));
      count.setAttribute('aria-label',indexes.length + local(' 张幻灯片',' slides'));
      header.append(count);
      if (edit) {
        header.setAttribute('aria-haspopup','menu');
        header.addEventListener('contextmenu', event => openSectionMenu(section,header,event),{signal});
        header.addEventListener('keydown', event => {
          if (event.key !== 'ContextMenu' && !(event.shiftKey && event.key === 'F10')) return;
          event.preventDefault();
          event.stopPropagation();
          openSectionMenu(section,header);
        },{signal});
      }
      if (options.activeSection?.() === id) header.setAttribute('aria-current', 'true');
      const body = element('div', 'office-slide-nav-rows');
      body.id = 'slide-section-' + crypto.randomUUID();
      header.setAttribute('aria-controls', body.id);
      header.setAttribute('aria-expanded', String(!collapsed.has(id) && Boolean(indexes.length || edit)));
      body.hidden = collapsed.has(id) || !indexes.length && !edit;
      dropPoints.set(header, insertionPoint(position, section));
      rows.append(header, body);
      return body;
    }
    function appendSlide(index: number, group: HTMLElement): void {
      const slide = slides[index]!;
      const id = slideIds[index]!;
      const thumbnail = mode === 'thumbnails' ? options.thumbnail(slide) : undefined;
      const name = slideTitle(slide) || String(index + 1);
      const row = navigationItem(name, String(index + 1), event => pick(index, event), thumbnail?.paper);
      row.dataset.slideNumber = String(index + 1);
      row.dataset.slideId = id;
      dropPoints.set(row, insertionPoint(index, sectionBySlide.get(id)));
      row.addEventListener('keydown', event => {
        if (event.defaultPrevented || event.isComposing) return;
        if (event.key === 'Enter') {
          event.preventDefault();
          event.stopPropagation();
          if (event.repeat) return;
          if (selection && thumbnail && selection.ids.size <= 1 && options.current() === index && layouts.length
              && !(event.altKey || event.shiftKey || event.ctrlKey || event.metaKey)) newSlideAfter(index);
          else pick(index, event);
          return;
        }
        if (event.altKey || event.metaKey || event.ctrlKey) return;
        const delta = ['ArrowDown', 'PageDown'].includes(event.key) ? 1 : ['ArrowUp', 'PageUp'].includes(event.key) ? -1 : 0;
        if (!delta && event.key !== 'Home' && event.key !== 'End') return;
        const visible = visibleRows();
        const next = event.key === 'Home' ? visible[0] : event.key === 'End' ? visible.at(-1) : visible[visible.indexOf(row) + delta];
        event.preventDefault();
        event.stopPropagation();
        if (!next) return;
        // In a multi-selection arrows can inspect an adjacent row without
        // dropping the selection. Enter confirms that focus-only move.
        if (!selection || !thumbnail || selection.ids.size <= 1 || event.shiftKey || !event.key.startsWith('Arrow')) {
          pick(Number(next.dataset.slideNumber) - 1, event);
        }
        next.focus({ preventScroll: true });
        if (next === visible[0]) pane.scrollTop = 0;
        else if (next === visible.at(-1)) pane.scrollTop = pane.scrollHeight;
        else next.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }, { signal });
      if (selection && thumbnail) {
        registerDrag?.(row, id, name, thumbnail.paper);
        row.addEventListener('contextmenu', event => openMenu(index, row, event), { signal });
        row.addEventListener('keydown', event => {
          if (event.defaultPrevented || event.isComposing) return;
          if ((event.metaKey || event.ctrlKey) && !event.altKey && !event.shiftKey) {
            const key = event.key.toLowerCase();
            if (key === 'c' || key === 'x' || key === 'v') {
              event.preventDefault();
              event.stopPropagation();
              if (event.repeat) return;
              if (key === 'v') app.act(() => edit.paste(index + 1));
              else {
                const ids = choosePages(id);
                app.act(() => key === 'c' ? edit.copy(ids, id) : edit.cut(ids, id));
              }
              return;
            }
          }
          if (event.key === 'ContextMenu' || event.key === 'F10' && event.shiftKey) {
            event.preventDefault();
            openMenu(index, row);
            return;
          }
          if (event.key === 'Escape' && selection.ids.size > 1) {
            event.preventDefault();
            event.stopPropagation();
            const current = slideIds[options.current()];
            selection.ids.clear();
            if (current) selection.ids.add(current);
            selection.pivot = current;
            paintSelection();
            return;
          }
          if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 'a') {
            event.preventDefault();
            for (const item of visibleRows()) selection.ids.add(item.dataset.slideId!);
            paintSelection();
            return;
          }
          if (event.key === 'Delete' || event.key === 'Backspace') {
            event.preventDefault();
            event.stopPropagation();
            if (!event.repeat) deleteSlides(choosePages(id));
            return;
          }
          if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 'd') {
            event.preventDefault();
            event.stopPropagation();
            const ids = choosePages(id);
            const active = slideIds[options.current()]!;
            duplicate(ids, ids.includes(active) ? active : id);
            return;
          }
        }, { signal });
      }
      if (index === options.current()) row.setAttribute('aria-current', 'page');
      if (slide.hidden) {
        row.setAttribute('aria-label', name + ' · ' + app.tr('slideHidden'));
        if (!thumbnail) {
          const marker = icon('eye-off');
          marker.title = app.tr('slideHidden');
          marker.classList.add('office-slide-hidden');
          row.append(marker);
        }
      }
      if (thumbnail) {
        addThumbnailStatus(row, slide);
        const entry = element('div', 'office-slide-thumbnail-entry');
        const retry = button(local('重试第 ' + (index + 1) + ' 页缩略图', 'Retry thumbnail ' + (index + 1)), paint,
          'rotate-cw', 'office-slide-thumbnail-retry');
        retry.hidden = true;
        entry.append(row, retry);
        group.append(entry);
        function paint(): void {
          if (signal.aborted || !entry.isConnected) return;
          retry.hidden = true;
          entry.dataset.thumbnailStatus = 'loading';
          thumbnail!.paper.replaceChildren();
          void thumbnail!.render(signal).then(() => {
            if (!signal.aborted) entry.dataset.thumbnailStatus = 'ready';
          }, () => {
            if (signal.aborted) return;
            entry.dataset.thumbnailStatus = 'error';
            retry.hidden = false;
          });
        }
        preview.set(thumbnail.paper, paint);
        observer.observe(thumbnail.paper);
      } else appendOutline(slide, row, index, signal);
    }
    if (mode === 'outline') {
      for (const index of slides.keys()) appendSlide(index, rows);
      return;
    }
    let prior = 0;
    for (const { section, indexes } of groups) {
      const start = indexes[0] ?? prior;
      const group = section ? appendSection(section, indexes, start) : rows;
      appendInsertion(group, insertionPoint(start, section));
      for (const index of indexes) {
        appendSlide(index, group);
        appendInsertion(group, insertionPoint(index + 1, section));
        prior = index + 1;
      }
    }
    paintSelection();
  }
  render();
  return {
    isCollapsed: id => collapsed.has(id),
    setCollapsed,
    pageChanged(index) {
      if (selection && selecting !== index - 1) {
        selection.ids.clear();
        selection.pivot = slideIds[index - 1];
      }
      paintSelection();
    },
    sync(focused, focus = true) {
      paintSelection();
      if (!focused || pane.hidden) return;
      const section = sectionBySlide.get(focused);
      const id = stringValue(section?.id);
      if (mode === 'thumbnails') setCollapsed(id, false);
      const row = rows.querySelector<HTMLElement>('[data-slide-id="' + CSS.escape(focused) + '"]');
      if (focus) row?.focus({ preventScroll: true });
      row?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    },
  };
}
