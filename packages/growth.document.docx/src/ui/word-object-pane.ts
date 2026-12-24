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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

import { object as obj, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import type { WordSelection } from './word-workbench.js';
import type { WordHistorySelection } from './word-paper-input.js';
import type { wordGroupSelection } from './word-grouping.js';

type WordObjectItem = { id: string; name: string; layer: number; plane?: 'front' | 'behind'; hidden: boolean; locked: boolean };

function wordObjectPane(items: WordObjectItem[], selected: string | undefined, options: {
  label: (caption: Caption) => string;
  select: (id: string, additive: boolean) => void;
  grouped?: readonly string[];
  children?:(item:WordObjectItem)=>{id:string;name:string;selected:boolean}[];
  selectChild?:(id:string,member:string,additive:boolean)=>void;
  visibility: (item: WordObjectItem) => void;
  reorder?: (id: string, target: string, above: boolean) => void;
}): HTMLElement {
  const list = element('ol', 'word-object-pane');
  list.setAttribute('aria-label', options.label(['文档对象', 'Document objects']));
  const rows = new Map<HTMLElement, WordObjectItem>();
  let drag: { item: WordObjectItem; start: number; id: number; grip: HTMLButtonElement;
    row?: HTMLElement; above?: boolean; moving: boolean } | undefined;
  function finish() {
    const previous = drag;
    drag = undefined;
    previous?.row?.removeAttribute('data-word-object-drop');
    if (previous?.grip.hasPointerCapture(previous.id)) previous.grip.releasePointerCapture(previous.id);
    return previous;
  }
  for (const item of items) {
    const row = element('li', 'word-object-row');
    row.dataset.wordObject = item.id;
    row.dataset.wordObjectLayer = String(item.layer);
    row.dataset.wordObjectVisible = String(!item.hidden);
    const active = item.id === selected || options.grouped?.includes(item.id);
    row.dataset.wordObjectActive = String(Boolean(active));
    const name = button(item.name, event => options.select(item.id, event.metaKey || event.ctrlKey || event.shiftKey), undefined, 'word-object-name');
    name.textContent = item.name;
    name.disabled = item.hidden;
    name.setAttribute('aria-pressed', String(Boolean(active)));
    const visibility = button(options.label(item.hidden ? ['显示对象', 'Show object'] : ['隐藏对象', 'Hide object']),
      () => options.visibility(item), item.hidden ? 'eye-off' : 'eye');
    visibility.setAttribute('aria-pressed', String(!item.hidden));
    visibility.addEventListener('pointerdown', event => event.preventDefault());
    const locked = element('span', 'word-object-lock');
    if (item.locked) {
      locked.append(icon('lock'));
      locked.setAttribute('role', 'img');
      locked.setAttribute('aria-label', options.label(['锚点已锁定', 'Locked anchor']));
      locked.title = locked.getAttribute('aria-label') ?? '';
    }
    const grip = button(options.label(['调整叠放顺序', 'Change stacking order']), () => {}, 'grip-vertical');
    grip.dataset.wordObjectControl = 'order';
    name.dataset.wordObjectControl = 'name';
    visibility.dataset.wordObjectControl = 'visibility';
    grip.disabled = !item.plane || item.locked || !options.reorder || !items.some(peer => peer !== item && peer.plane === item.plane);
    grip.addEventListener('pointerdown', event => {
      if (event.button !== 0 || drag || grip.disabled) return;
      event.preventDefault();
      drag = { item, start: event.clientY, id: event.pointerId, grip, moving: false };
    });
    grip.addEventListener('lostpointercapture', finish);
    grip.addEventListener('keydown', event => {
      if (grip.disabled || !options.reorder || event.isComposing || event.key !== 'ArrowUp' && event.key !== 'ArrowDown') return;
      const peers = items.filter(peer => peer.plane === item.plane);
      const above = event.key === 'ArrowUp';
      const target = peers[peers.indexOf(item) + (above ? -1 : 1)];
      if (!target) return;
      event.preventDefault();
      options.reorder(item.id, target.id, above);
    });
    row.append(grip, name, visibility, locked);
    rows.set(row, item);
    list.append(row);
    for(const child of options.children?.(item)??[]){
      const sub=element('li','word-object-child');
      const depth=child.id.split('/').length;
      sub.setAttribute('aria-level',String(depth+1));
      sub.style.paddingInlineStart=24+Math.min(6,depth-1)*14+'px';
      const name=button(child.name,event=>options.selectChild?.(item.id,child.id,event.metaKey||event.ctrlKey||event.shiftKey),'corner-down-right');
      name.append(element('span','',child.name));
      name.dataset.wordObjectChild=child.id;
      name.setAttribute('aria-pressed',String(child.selected));
      name.disabled=item.hidden || item.locked;
      sub.append(name);
      list.append(sub);
    }
  }
  list.addEventListener('pointermove', event => {
    if (!drag || drag.id !== event.pointerId) return;
    if (!drag.moving) {
      if (Math.abs(drag.start - event.clientY) < 4) return;
      drag.moving = true;
      drag.grip.setPointerCapture(event.pointerId);
    }
    event.preventDefault();
    const row = list.ownerDocument.elementFromPoint(event.clientX, event.clientY)?.closest<HTMLElement>('[data-word-object]');
    const item = row && rows.get(row);
    drag.row?.removeAttribute('data-word-object-drop');
    delete drag.row;
    if (!row || !item || item.id === drag.item.id || item.plane !== drag.item.plane) return;
    const rect = row.getBoundingClientRect();
    drag.above = event.clientY < rect.top + rect.height / 2;
    drag.row = row;
    row.dataset.wordObjectDrop = drag.above ? 'above' : 'below';
  });
  list.addEventListener('pointerup', event => {
    if (drag?.id !== event.pointerId) return;
    const result = finish();
    const target = result?.row && rows.get(result.row);
    if (result?.moving && target) options.reorder?.(result.item.id, target.id, result.above === true);
  });
  list.addEventListener('pointercancel', finish);
  list.addEventListener('keydown', event => {
    if (!drag || event.key !== 'Escape' || event.isComposing) return;
    event.preventDefault();
    finish();
  });
  return list;
}

export function renderWordObjects(options: {
  inspector: HTMLElement; documentRoot: HTMLElement; wordTarget: WordSelection; tools: WordTools;
  grouping: ReturnType<typeof wordGroupSelection>;
  wordPictures: ReadonlyMap<string, Fields>; wordGraphics: ReadonlyMap<string, Fields>;
  word: Fields; editable: boolean; selectWord: (object: HTMLElement) => void;
  currentWordRange: () => WordHistorySelection | undefined;
  apply: (command: WordCommand<'word.setImageProperties'>, range?: WordHistorySelection) => Promise<void>;
}): void {
  const { inspector, documentRoot, wordTarget, tools, grouping, wordPictures, wordGraphics,
    word, editable, selectWord, currentWordRange, apply } = options;
  const local = (caption: Caption) => tools.label(caption);
  const permitted = editable && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true;
  const current = text(wordTarget.picture?.drawingId ?? wordTarget.shape?.drawingId ?? wordTarget.chart?.drawingId
    ?? wordTarget.diagram?.drawingId ?? wordTarget.textBox?.drawingId
    ?? documentRoot.querySelector<HTMLElement>('[data-word-graphic][data-selected]')?.dataset.wordGraphic);
  const frame = (id: string) => documentRoot.querySelector<HTMLElement>('[data-word-picture="' + CSS.escape(id) + '"],'
    + '[data-word-graphic="' + CSS.escape(id) + '"]');
  const items: WordObjectItem[] = [...wordPictures, ...wordGraphics].map(([id, drawing]) => {
    const anchor = obj(drawing.anchor);
    return { id, name: text(drawing.name) || text(drawing.alt) || local(['对象', 'Object']) + ' ' + id,
      layer: number(anchor.relativeHeight), ...(drawing.placement === 'floating' ? {plane:anchor.behindText === true ? 'behind' as const : 'front' as const} : {}),
      hidden: drawing.hidden === true, locked: anchor.locked === true };
  });
  const planeOrder = { front: 0, behind: 2 } as const;
  items.sort((a, b) => (a.plane ? planeOrder[a.plane] : 1) - (b.plane ? planeOrder[b.plane] : 1) || b.layer - a.layer);
  const focus = inspector.querySelector<HTMLElement>('[data-word-object-control]:focus');
  const focused = focus?.closest<HTMLElement>('[data-word-object]')?.dataset.wordObject;
  const control = focus?.dataset.wordObjectControl;
  const update = (drawingId: string, fields: Fields) => {
    if (permitted) tools.app.act(() => apply({ kind: 'word.setImageProperties', drawingId, ...fields }, currentWordRange()));
  };
  const list = wordObjectPane(items, current, {
    label: local,
    grouped: grouping.ids(),
    children:item=>{
      const parent=frame(item.id);
      if (!parent?.matches('[data-word-group-kind="shape-group"],[data-word-canvas]')) return [];
      return [...parent.querySelectorAll<HTMLElement>('[data-word-group-child]')].flatMap(child=>{
        const id=child.dataset.wordGroupChild;
        return id?[{id,name:child.dataset.wordGroupLabel ?? id,selected:child.hasAttribute('data-word-child-selected')}]:[];
      });
    },
    selectChild:(id,member,additive)=>{
      const object=frame(id);
      if (!object || object.hidden) return;
      object.scrollIntoView({block:'nearest'});
      selectWord(object);
      grouping.chooseChild(object,member,additive);
    },
    select: (drawingId, additive) => {
      const object = frame(drawingId);
      if (!object || object.hidden) return;
      object.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      selectWord(object);
      grouping.choose(object, additive);
      object.focus({ preventScroll: true });
    },
    visibility: item => update(item.id, { hidden: !item.hidden }),
    ...(permitted ? {reorder:(id, target, above) => update(id, { layerTarget: target, layerPosition: above ? 'above' : 'below' })} : {}),
  });
  inspector.replaceChildren(list);
  list.querySelector<HTMLElement>('[data-word-object-active="true"]')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  if (focused && control) {
    const row = list.querySelector<HTMLElement>('[data-word-object="' + CSS.escape(focused) + '"]');
    const button = row?.querySelector<HTMLButtonElement>('[data-word-object-control="' + CSS.escape(control) + '"]');
    if (button && !button.disabled) {
      button.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      button.focus({ preventScroll: true });
    }
  }
}
