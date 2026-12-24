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
import type { SlideCommand, SlidePatch } from './slide-command.js';
import { button, element, icon, input, updateIconButton } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { slideSelectionRoots, slideShapeBounds, slideTargets } from './slide-canvas-controls.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const objectIcons: Readonly<Record<string, string>> = {
  group: 'group', image: 'image', table: 'table', chart: 'chart-column', connector: 'arrow-up-right',
  video: 'video', audio: 'music', ink: 'pen-tool', attachment: 'paperclip',
};
const restrictions: readonly [string, Caption, Caption][] = [
  ['noSelect', ['禁止选择', 'Selection locked'], ['允许选择对象', 'Unlock selection']],
  ['noResize', ['尺寸已锁定', 'Size locked'], ['解除尺寸锁定', 'Unlock size']],
  ['noTextEdit', ['文字已锁定', 'Text locked'], ['解除文字锁定', 'Unlock text editing']],
  ['noRot', ['旋转已锁定', 'Rotation locked'], ['解除旋转锁定', 'Unlock rotation']],
];

type Group = { children: HTMLElement; count: number; parent?: Group; expand: (expanded: boolean) => void };
type Row = { id: string; row: HTMLElement; item: HTMLButtonElement; index: number; parent?: Group; children?: HTMLElement };
type Options = {
  collapsed: Set<string>;
  select: (id: string, toggle: boolean) => void;
  command: (command: SlideCommand) => Promise<void>;
  refresh: () => void;
};

function revealRow(row: HTMLElement, pane: HTMLElement): void {
  const position = row.getBoundingClientRect();
  const viewport = pane.getBoundingClientRect();
  const header = pane.querySelector(':scope > .office-side-title')?.getBoundingClientRect();
  const start = Math.max(viewport.top, header?.bottom ?? viewport.top);
  if (position.top < start) pane.scrollTop += position.top - start;
  else if (position.bottom > viewport.bottom) pane.scrollTop += position.bottom - viewport.bottom;
}

export function mountSlideObjectList(app: Workbench, target: HTMLElement, slide: Fields, options: Options) {
  const local = (caption: Caption) => officeLabel(app, caption);
  const shapes = records(slide.elements);
  const targets = slideTargets(shapes, undefined, 0, true);
  const scope = element('p', 'office-slide-lock-scope');
  const list = element('div', 'office-slide-object-list office-slide-selection-list');
  list.setAttribute('role', 'group');
  list.setAttribute('aria-label', local(['幻灯片对象', 'Slide objects']));
  const pane = target.closest<HTMLElement>('.office-properties') ?? target;
  const groups = new Map<Fields, Group>();
  const rows = new Map<string, Row>();
  const blocked = new Set<Fields>();
  const omittedFromMove = new Set<Fields>();
  const moveTargets = new Set<string>();
  let topCount = 0;
  let dragging: Row | undefined;
  let marker: HTMLElement | undefined;

  list.addEventListener('keydown', event => {
    if (event.defaultPrevented || event.isComposing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
    if (!['ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) return;
    const current = event.target;
    if (!(current instanceof HTMLButtonElement) || !current.classList.contains('office-nav-item')) return;
    const available = [...rows.values()].filter(({ item }) => !item.disabled && item.getClientRects().length);
    const index = available.findIndex(({ item }) => item === current);
    if (index < 0) return;
    const step = event.key === 'ArrowUp' ? -1 : 1;
    const position = event.key === 'Home' ? 0 : event.key === 'End' ? available.length - 1
      : (index + step + available.length) % available.length;
    const next = itemAt(available, position);
    event.preventDefault();
    event.stopPropagation();
    options.select(next.id, false);
    next.item.focus({ preventScroll: true });
    revealRow(next.row, pane);
  });

  function clearMarker(): void {
    if (marker) delete marker.dataset.slideObjectDrop;
    marker = undefined;
  }
  function finishDrag(): void {
    clearMarker();
    if (dragging) delete dragging.row.dataset.slideObjectDragging;
    dragging = undefined;
  }
  function dropAt(event: DragEvent) {
    const id = event.target instanceof Element ? event.target.closest<HTMLElement>('[data-slide-object]')?.dataset.slideObject : undefined;
    const anchor = id !== undefined ? rows.get(id) : undefined;
    if (!dragging || !anchor || anchor === dragging || anchor.parent !== dragging.parent) return;
    const bounds = anchor.row.getBoundingClientRect();
    const after = event.clientY > bounds.top + bounds.height / 2;
    const position = anchor.index - Number(dragging.index < anchor.index) + Number(after);
    if (position === dragging.index) return;
    return { anchor, after };
  }
  list.addEventListener('dragover', event => {
    if (!dragging) return;
    event.preventDefault();
    const drop = dropAt(event);
    if (event.dataTransfer) event.dataTransfer.dropEffect = drop ? 'move' : 'none';
    clearMarker();
    if (!drop) return;
    const { anchor, after } = drop;
    marker = after && anchor.children && !anchor.children.hidden ? anchor.children : anchor.row;
    marker.dataset.slideObjectDrop = after ? 'after' : 'before';
  });
  list.addEventListener('dragleave', event => {
    if (!(event.relatedTarget instanceof Node && list.contains(event.relatedTarget))) clearMarker();
  });
  list.addEventListener('drop', event => {
    if (!dragging) return;
    event.preventDefault();
    event.stopPropagation();
    const { id } = dragging;
    const drop = dropAt(event);
    finishDrag();
    if (!drop) return;
    app.act(() => options.command({
      kind: 'presentation.reorderShape', slideId: stringValue(slide.id), shapeId: id,
      // The list shows the last painted object first.
      relativeToShapeId: drop.anchor.id, placement: drop.after ? 'before' : 'after',
    }));
  });

  for (const { shape, parent, depth } of targets) {
    const id = String(shape.id);
    const name = stringValue(shape.name) || id;
    const locks = object(shape.locks);
    const group = parent ? groups.get(parent) : undefined;
    const native = (kind: string, args: SlidePatch) => options.command({ kind: 'presentation.' + kind, slideId: stringValue(slide.id), shapeId: id, ...args });
    const row = element('div', 'office-slide-object-row');
    const label = element('div', 'office-slide-object-label');
    const indent = Math.min(depth, 8) * 10 + 'px';
    row.style.paddingInlineStart = indent;
    row.style.setProperty('--slide-object-indent', indent);
    row.dataset.slideObject = id;
    row.dataset.hiddenObject = String(shape.hidden === true);
    const item = button(name, event => options.select(id, event.shiftKey || event.metaKey || event.ctrlKey), undefined, 'office-nav-item');
    const nameLabel = element('span', 'office-slide-object-name', name);
    nameLabel.dir = 'auto';
    item.replaceChildren(icon(shape.textBox === true ? 'type' : objectIcons[stringValue(shape.type)] ?? 'shapes'), nameLabel);
    item.title = name;
    item.disabled = locks.noSelect === true || Boolean(parent && blocked.has(parent));
    if (item.disabled) {
      blocked.add(shape);
      item.title = local(locks.noSelect ? ['此对象禁止选择', 'Selection is locked for this object']
        : ['此组禁止选择', 'Selection is locked for this group']);
    }
    if (shape.hidden === true || item.disabled || parent && omittedFromMove.has(parent)) omittedFromMove.add(shape);
    else if (!locks.noMove) {
      const bounds = slideShapeBounds(shape);
      if (bounds.width && bounds.height) moveTargets.add(id);
    }

    let editor: HTMLInputElement | undefined;
    const startRename = () => {
      if (editor) { editor.focus({ preventScroll: true }); return }
      const field = input(local(['对象名称', 'Object name']), name);
      field.dir = 'auto';
      field.className = 'office-slide-object-name-input';
      field.required = true;
      editor = field;
      let pending = false;
      const close = () => {
        if (editor !== field) return;
        editor = undefined;
        if (!field.isConnected) return;
        const focused = field.ownerDocument.activeElement === field;
        field.replaceWith(item);
        if (focused) (item.disabled ? rename : item).focus({ preventScroll: true });
        options.refresh();
      };
      field.addEventListener('input', () => field.setCustomValidity(''));
      field.addEventListener('blur', () => { if (!pending) close() });
      field.addEventListener('keydown', event => {
        event.stopPropagation();
        if (event.isComposing || event.key !== 'Enter' && event.key !== 'Escape') return;
        event.preventDefault();
        if (pending) return;
        const next = field.value.trim();
        if (event.key === 'Escape' || next === name) { close(); return }
        if (!next) {
          field.setCustomValidity(local(['请输入对象名称', 'Enter an object name']));
          field.reportValidity();
          return;
        }
        pending = true;
        field.readOnly = true;
        app.act(async () => {
          try {
            await native('setShapeName', { name: next });
            close();
          } finally {
            pending = false;
            field.readOnly = false;
          }
        });
      });
      item.replaceWith(field);
      field.focus({ preventScroll: true });
      field.select();
    };
    const rename = button(local(['重命名对象', 'Rename object']), startRename, 'pencil');
    item.addEventListener('dblclick', startRename);
    item.addEventListener('keydown', event => {
      if (event.key !== 'F2' || event.isComposing) return;
      event.preventDefault();
      event.stopPropagation();
      startRename();
    });
    const visibility = button(shape.hidden ? local(['显示对象', 'Show object']) : local(['隐藏对象', 'Hide object']),
      () => app.act(() => native('setShapeHidden', { hidden: shape.hidden !== true })), shape.hidden ? 'eye-off' : 'eye');
    const locked = locks.noMove === true;
    const lock = button(local(['锁定对象位置', 'Lock object position']),
      () => app.act(() => native('setShapeLocks', { locks: { noMove: !locked } })), locked ? 'lock' : 'lock-open');
    lock.setAttribute('aria-pressed', String(locked));
    if (locked) lock.dataset.hint = local(['位置已锁定，点击解锁', 'Position locked. Click to unlock.']);
    label.append(item);
    row.append(label, rename, lock, visibility);
    const restricted = restrictions.filter(([key]) => locks[key] === true);
    if (restricted.length) {
      const detail = button(restricted.map(([, caption]) => local(caption)).join(' · '), () =>
        app.popups.menu(detail, restricted.map(([key, , unlock]) => ({
          label: local(unlock), icon: 'lock-open', run: () => app.act(() => native('setShapeLocks', { locks: { [key]: false } })),
        }))), undefined, 'office-slide-lock-detail');
      detail.setAttribute('aria-haspopup', 'menu');
      detail.append(icon('chevron-down'));
      row.append(detail);
    }
    const container = group?.children ?? list;
    const entry: Row = { id, row, item, index: group ? group.count++ : topCount++, ...optionalField('parent', group) };
    container.append(row);
    rows.set(id, entry);
    if (!item.disabled) {
      item.draggable = true;
      item.setAttribute('aria-description', local([
        '拖动可调整同级对象的层叠顺序', 'Drag to change the layer order among siblings',
      ]));
      item.addEventListener('dragstart', event => {
        if (!event.dataTransfer) return;
        finishDrag();
        dragging = entry;
        row.dataset.slideObjectDragging = '';
        event.dataTransfer.effectAllowed = 'move';
        event.dataTransfer.setData('application/x-mokrew-pptx-object', id);
      });
      item.addEventListener('dragend', finishDrag);
    }
    if (records(shape.children).length) {
      const children = element('div', 'office-slide-object-children');
      children.style.setProperty('--slide-object-indent', indent);
      const toggle = button('', () => expand(children.hidden), 'chevron-down', 'office-slide-object-disclosure');
      const expand = (expanded: boolean) => {
        if (expanded) options.collapsed.delete(id);
        else options.collapsed.add(id);
        children.hidden = !expanded;
        toggle.setAttribute('aria-expanded', String(expanded));
        updateIconButton(toggle, local(expanded ? ['折叠 ' + name, 'Collapse ' + name] : ['展开 ' + name, 'Expand ' + name]),
          expanded ? 'chevron-down' : 'chevron-right');
      };
      expand(!options.collapsed.has(id));
      entry.children = children;
      groups.set(shape, { children, count: 0, ...optionalField('parent', group), expand });
      label.prepend(toggle);
      container.append(children);
    }
  }
  target.append(scope, list);
  return {
    slide, root: list,
    update(selected: readonly string[], reveal: boolean) {
      const ids = new Set(selected);
      for (const [id, { item }] of rows) item.setAttribute('aria-pressed', String(ids.has(id)));
      const roots = slideSelectionRoots(shapes, selected);
      const movable = roots.filter(id => moveTargets.has(id)).length;
      scope.hidden = roots.length < 2 || movable === roots.length;
      scope.textContent = scope.hidden ? '' : local([
        `拖动或按方向键移动 ${movable} 个对象，共选中 ${roots.length} 个。`,
        `Dragging or using arrow keys moves ${movable} of the ${roots.length} selected objects.`,
      ]);
      const primary = reveal && rows.get(selected.at(-1) ?? '');
      if (primary) {
        for (let group = primary.parent; group; group = group.parent) group.expand(true);
        revealRow(primary.row, pane);
      }
    },
  };
}
