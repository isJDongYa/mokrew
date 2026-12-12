import { object, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeTab } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';
import { button, element } from './dom.js';
import { wordFloatingOffset, wordFloatingPlacement } from './word/render/word-floating-layout.js';

const selector = '[data-word-group-member]';

export function wordCanGroup(drawing: Fields): boolean {
  if (drawing.compatibilityMode === 'vml' || drawing.placement !== 'floating' || !drawing.drawingId) return false;
  const objectKind = drawing.drawingKind;
  if (!(objectKind === 'shape' && object(drawing.geometryDetail).kind
      || objectKind === 'shape-group' || drawing.type === 'image' && drawing.resourceId)) return false;
  const anchor = object(drawing.anchor);
  const axes = [object(anchor.horizontal),object(anchor.vertical)];
  return ['none','square','top-bottom'].includes(stringValue(anchor.wrap)) && !anchor.locked && !anchor.simple
    && axes.every(axis => ['page','margin'].includes(stringValue(axis.relativeFrom))
      && typeof axis.offset === 'number' && axis.percent === undefined);
}

export function wordGroupSelection(root: HTMLElement, change: (active: boolean) => void, editable: () => boolean,
  label: (caption: Caption) => string, commit: (command: Fields) => void) {
  const view = root.ownerDocument.defaultView!;
  const selected = new Set<HTMLElement>();
  const paint = (node: HTMLElement) => node.toggleAttribute('data-word-group-selected', selected.has(node));
  const outline = element('div', 'word-group-selection-outline');
  outline.setAttribute('role', 'group');
  outline.setAttribute('aria-label', label(['所选对象', 'Selected objects']));
  outline.contentEditable = 'false';
  const handles = [
    [button(label(['移动所选对象', 'Move selected objects']), event => event.stopPropagation(),
      undefined, 'word-group-transform-handle'), 'move'],
    [button(label(['缩放所选对象', 'Resize selected objects']), event => event.stopPropagation(),
      undefined, 'word-group-transform-handle'), 'resize'],
  ] as const;
  for (const [handle, mode] of handles) {
    handle.dataset.wordGroupTransform = mode;
    handle.textContent = '';
    outline.append(handle);
  }
  let stopBox: (() => void) | undefined, stopTransform: (() => void) | undefined;
  const boxActive = () => root.hasAttribute('data-word-object-box');
  function showOutline(): void {
    const visible = [...selected].filter(node => node.isConnected);
    if (visible.length < 2 && visible[0]?.dataset.wordGroupKind !== 'shape-group') { outline.remove(); return }
    const boxes = visible.map(node => node.getBoundingClientRect());
    const left = Math.min(...boxes.map(box => box.left)), top = Math.min(...boxes.map(box => box.top));
    const right = Math.max(...boxes.map(box => box.right)), bottom = Math.max(...boxes.map(box => box.bottom));
    const viewport = root.getBoundingClientRect();
    if (right < viewport.left || left > viewport.right || bottom < viewport.top || top > viewport.bottom) { outline.remove(); return }
    handles[1][0].hidden = visible.some(node => node.hasAttribute('data-word-group-fixed-size'));
    Object.assign(outline.style, { left: left - 4 + 'px', top: top - 4 + 'px', width: right - left + 8 + 'px', height: bottom - top + 8 + 'px' });
    if (!outline.isConnected) root.append(outline);
  }
  function clear(notify = false): void {
    stopBox?.();
    stopTransform?.();
    delete root.dataset.wordObjectBox;
    const prior = [...selected];
    selected.clear();
    for (const node of prior) paint(node);
    showOutline();
    if (notify) change(false);
  }
  function choose(node: HTMLElement | undefined, additive: boolean): void {
    const page = node?.closest('[data-document-page]');
    if (!editable() || !node || !page || !root.contains(node) || !node.matches(selector)) {
      if (selected.size) clear(true);
      return;
    }
    const siblings = [...selected];
    if (!additive || siblings.some(previous => previous.closest('[data-document-page]') !== page
      || previous.dataset.wordGroupLayer !== node.dataset.wordGroupLayer)) clear();
    if (additive && selected.has(node)) selected.delete(node);
    else selected.add(node);
    paint(node);
    showOutline();
    change(selected.size > 0);
  }
  root.addEventListener('click', event => {
    if (boxActive()) return;
    choose(event.target instanceof Element ? event.target.closest<HTMLElement>(selector) ?? undefined : undefined,
      event.metaKey || event.ctrlKey || event.shiftKey);
  });
  root.addEventListener('keydown', event => {
    if (event.key === 'Escape' && !event.isComposing && (boxActive() || selected.size)) {
      event.preventDefault();
      clear(true);
    }
    else if ((event.key === ' ' || event.key === 'Enter') && event.target instanceof Element && event.target.matches(selector)) {
      event.preventDefault();
      choose(event.target as HTMLElement, event.metaKey || event.ctrlKey || event.shiftKey);
    }
  });
  root.addEventListener('scroll', showOutline, { passive: true });
  for (const [handle, mode] of handles) handle.addEventListener('pointerdown', event => {
    if (event.button !== 0 || !editable()) return;
    const nodes = [...selected].filter(node => root.contains(node));
    const sheet = nodes[0]?.closest<HTMLElement>('.office-page');
    const items = nodes.map(wordFloatingPlacement).filter(item => item !== undefined);
    if (!sheet || items.length !== nodes.length || !items.length) return;
    event.preventDefault();
    event.stopPropagation();
    const origin = sheet.getBoundingClientRect();
    const scale = origin.width / sheet.offsetWidth;
    const viewport = outline.getBoundingClientRect();
    const bounds = { left: viewport.left + 4, top: viewport.top + 4, right: viewport.right - 4, bottom: viewport.bottom - 4 };
    const pivot = { x: (bounds.left - origin.left) / scale, y: (bounds.top - origin.top) / scale };
    const width = Math.max(1, bounds.right - bounds.left), height = Math.max(1, bounds.bottom - bounds.top);
    const minimum = Math.min(1, Math.max(...items.map(item => 4 / 3 / Math.min(item.width, item.height))));
    const maximum = Math.max(1, Math.min((origin.right - bounds.left) / width, (origin.bottom - bounds.top) / height));
    const life = new AbortController();
    const options = { signal: life.signal, capture: true };
    const ghost = element('div', 'word-group-transform-preview');
    ghost.contentEditable = 'false';
    ghost.setAttribute('aria-hidden', 'true');
    const finish = (keepCapture = false) => {
      life.abort();
      ghost.remove();
      delete root.dataset.wordGroupTransforming;
      stopTransform = undefined;
      if (!keepCapture && handle.hasPointerCapture(event.pointerId)) handle.releasePointerCapture(event.pointerId);
    };
    stopTransform = finish;
    const geometry = (next: PointerEvent) => {
      const sheetNow = sheet.getBoundingClientRect();
      const scrollX = origin.left - sheetNow.left, scrollY = origin.top - sheetNow.top;
      const dx = next.clientX - event.clientX + scrollX, dy = next.clientY - event.clientY + scrollY;
      const factor = mode === 'move' ? 1 : Math.min(maximum, Math.max(minimum, 1 + (dx * width + dy * height) / (width ** 2 + height ** 2)));
      const x = mode === 'resize' ? 0 : Math.max(origin.left - bounds.left, Math.min(origin.right - bounds.right, dx));
      const y = mode === 'resize' ? 0 : Math.max(origin.top - bounds.top, Math.min(origin.bottom - bounds.bottom, dy));
      return { factor, x, y, scrollX, scrollY };
    };
    handle.setPointerCapture(event.pointerId);
    view.addEventListener('pointermove', next => {
      if (next.pointerId !== event.pointerId) return;
      if (!editable() || nodes.some(node => !root.contains(node))) { finish(); return }
      next.preventDefault();
      if (!ghost.isConnected && Math.hypot(next.clientX - event.clientX, next.clientY - event.clientY) < 4) return;
      const { factor, x, y, scrollX, scrollY } = geometry(next);
      Object.assign(ghost.style, { left: bounds.left + x - scrollX + 'px', top: bounds.top + y - scrollY + 'px',
        width: width * factor + 'px', height: height * factor + 'px' });
      if (!ghost.isConnected) root.append(ghost);
      root.dataset.wordGroupTransforming = mode;
    }, options);
    view.addEventListener('pointerup', next => {
      if (next.pointerId !== event.pointerId) return;
      const moved = ghost.isConnected && editable() && nodes.every(node => root.contains(node));
      const { factor, x, y } = geometry(next);
      finish(true);
      if (!moved || Math.abs(factor - 1) < .001 && Math.hypot(x, y) < .1) return;
      const commands = items.map(item => ({
        kind: 'word.setImageProperties', drawingId: item.id,
        horizontalOffset: wordFloatingOffset(item, 'x', pivot.x + (item.x - pivot.x) * factor + x / scale),
        verticalOffset: wordFloatingOffset(item, 'y', pivot.y + (item.y - pivot.y) * factor + y / scale),
        ...(mode === 'resize' ? { width: item.width * factor * .75, height: item.height * factor * .75 } : {}),
      }));
      commit(commands.length === 1 ? commands[0]! : { kind: 'document.batch', commands });
    }, options);
    view.addEventListener('keydown', key => {
      if (key.key !== 'Escape' || key.isComposing) return;
      key.preventDefault();
      key.stopImmediatePropagation();
      // The eventual release still belongs to this handle. Let the browser release capture on pointerup.
      finish(true);
    }, options);
    view.addEventListener('blur', () => finish(), options);
    handle.addEventListener('pointercancel', () => finish(), options);
    handle.addEventListener('lostpointercapture', () => finish(), options);
  });
  root.addEventListener('pointerdown', event => {
    if (!boxActive() || !editable() || event.button !== 0 || !(event.target instanceof Element)) return;
    const page = event.target.closest('.office-page');
    if (!page) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    root.focus({ preventScroll: true });
    const id = event.pointerId;
    const gesture = new AbortController();
    const options = { signal: gesture.signal, capture: true };
    const ghost = element('div', 'word-group-box-preview');
    ghost.contentEditable = 'false';
    ghost.setAttribute('aria-hidden', 'true');
    const start = { x: event.clientX, y: event.clientY };
    const rectangle = (x: number, y: number) => new DOMRect(Math.min(x, start.x), Math.min(y, start.y),
      Math.abs(start.x - x), Math.abs(start.y - y));
    const finish = () => {
      gesture.abort();
      ghost.remove();
      stopBox = undefined;
      if (root.hasPointerCapture(id)) root.releasePointerCapture(id);
    };
    stopBox = finish;
    view.addEventListener('pointermove', next => {
      if (next.pointerId !== id) return;
      const rect = rectangle(next.clientX, next.clientY);
      if (!ghost.isConnected && Math.max(rect.width, rect.height) < 4) return;
      if (!ghost.isConnected) { root.append(ghost); root.setPointerCapture(id) }
      next.preventDefault();
      next.stopPropagation();
      Object.assign(ghost.style, { left: rect.x + 'px', top: rect.y + 'px', width: rect.width + 'px', height: rect.height + 'px' });
    }, options);
    view.addEventListener('pointerup', next => {
      if (next.pointerId !== id) return;
      next.stopPropagation();
      const moved = ghost.isConnected;
      finish();
      if (!moved) return;
      const area = rectangle(next.clientX, next.clientY);
      const targets = [...page.querySelectorAll<HTMLElement>(selector)].filter(node => {
        if (node.hidden) return false;
        const rect = node.getBoundingClientRect();
        return rect.width && rect.height && rect.left >= area.left && rect.right <= area.right
          && rect.top >= area.top && rect.bottom <= area.bottom;
      });
      clear();
      for (const node of targets.filter(node => node.dataset.wordGroupLayer === targets[0]?.dataset.wordGroupLayer)) {
        selected.add(node);
        paint(node);
      }
      showOutline();
      change(selected.size > 0);
      // Suppress the compatibility click from the release so it cannot replace the box selection.
      const blockClick = (click: MouseEvent) => click.stopImmediatePropagation();
      root.addEventListener('click', blockClick, { once: true, capture: true });
      view.setTimeout(() => root.removeEventListener('click', blockClick, true), 0);
    }, options);
    view.addEventListener('pointercancel', finish, options);
    view.addEventListener('blur', finish, options);
    view.addEventListener('keydown', key => {
      if (key.key !== 'Escape' || key.isComposing) return;
      key.preventDefault();
      key.stopPropagation();
      finish();
      delete root.dataset.wordObjectBox;
      change(selected.size > 0);
    }, options);
    root.addEventListener('lostpointercapture', finish, options);
  }, { capture: true });

  function ribbon(view: OfficeView): OfficeTab | undefined {
    const active = [...selected].filter(node => root.contains(node));
    if (!active.length) return;
    const ids = active.map(node=>stringValue(node.dataset.wordGroupMember));
    const tools = view.tools;
    const positioned = active.map(wordFloatingPlacement).filter(item => item !== undefined);
    const left = Math.min(...positioned.map(item => item.x));
    const align = positioned.length === active.length && positioned.length > 1 ? positioned.map(item => ({
      kind: 'word.setImageProperties', drawingId: item.id, horizontalOffset: wordFloatingOffset(item, 'x', left),
    })) : undefined;
    return { ...tools.tab('word-shapes', ['图形格式','Shape format'],
      tools.group(['排列','Arrange'],
        tools.command(['组合','Group'],'group', ids.length > 1 ? { kind:'word.groupShapes', drawingIds:ids } : undefined),
        tools.command(['取消组合','Ungroup'],'ungroup', ids.length === 1 && active[0]?.dataset.wordGroupKind === 'shape-group'
          ? { kind:'word.ungroupShapes', drawingId:ids[0] } : undefined),
        tools.command(['左对齐所选对象', 'Align selected objects left'], 'align-start-vertical',
          align ? { kind: 'document.batch', commands: align } : undefined))), contextual:true };
  }

  return { clear, ribbon, choose, boxActive, toggleBox() {
    if (!editable()) return;
    root.toggleAttribute('data-word-object-box');
    if (!boxActive()) stopBox?.();
    change(selected.size > 0);
  }, ids() { return [...selected].map(node => node.dataset.wordGroupMember!) },
  restore(ids: readonly string[]) {
    if (!editable() || !ids.length) return;
    for (const node of root.querySelectorAll<HTMLElement>(selector)) {
      if (ids.includes(node.dataset.wordGroupMember!)) { selected.add(node); paint(node) }
    }
    showOutline();
  } };
}
