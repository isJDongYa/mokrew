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
import { optionalField, itemAt, object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTab } from '@mokrew/document/ui/office-ribbon';
import { type MenuAction, button, element } from '@mokrew/workbench/ui/elements';
import type { WordWorkbench } from './word-workbench.js';
import { wordFloatingOffset, wordFloatingPlacement } from './word/render/word-floating-layout.js';

const references = {
  selection: ['相对于对象组','Align to selection'],
  page: ['相对于页','Align to page'],
  last: ['相对于后选对象','Align to last selected'],
} as const;
type AlignmentReference = keyof typeof references;

export function wordAlignmentItems(view: WordWorkbench): MenuAction[] {
  const {tools,wordObjects}=view;
  const targets=wordObjects?.arrangement();
  return [
    {label:tools.label(references[targets?.reference ?? 'page']),run:()=>{},children:
      (['selection','page','last'] as const).map(value=>({
        label:tools.label(references[value]),checked:targets?.reference===value,disabled:!targets?.count || value!=='page' && targets.count<2,
        run:()=>targets?.setReference(value),
      }))},
    tools.item(['左对齐','Align left'],targets?.aligned('x',0)),
    tools.item(['水平居中','Center horizontally'],targets?.aligned('x',.5)),
    tools.item(['右对齐','Align right'],targets?.aligned('x',1)),
    tools.item(['顶端对齐','Align top'],targets?.aligned('y',0)),
    tools.item(['垂直居中','Center vertically'],targets?.aligned('y',.5)),
    tools.item(['底端对齐','Align bottom'],targets?.aligned('y',1)),
    {...tools.item(['横向分布','Distribute horizontally'],targets?.aligned('x','distribute')),separated:true},
    tools.item(['纵向分布','Distribute vertically'],targets?.aligned('y','distribute')),
    {...tools.item(['等高','Match height'],targets?.matchSize('height')),separated:true},
    tools.item(['等宽','Match width'],targets?.matchSize('width')),
    tools.item(['等尺寸','Match size'],targets?.matchSize('both')),
    {label:tools.label(['网格线','Gridlines']),...optionalField('checked', wordObjects?.drawingGrid.visible()),disabled:!wordObjects,
      separated:true,checkbox:true,run:()=>wordObjects?.drawingGrid.toggle()},
    {label:tools.label(['绘图网格…','Drawing grid…']),disabled:!wordObjects,run:()=>wordObjects?.drawingGrid.settings()},
  ];
}

export function wordGroupActions(view:WordWorkbench) {
  const {tools}=view;
  const selection=view.wordObjects?.arrangement();
  return [
    tools.command(['组合','Group'],'group',selection?.group),
    tools.menu(['组合选项','Grouping options'],'list-tree',()=>wordGroupItems(view)),
    tools.command(['取消组合','Ungroup'],'ungroup',selection?.ungroup),
  ];
}

export function wordGroupItems(view:WordWorkbench) {
  const {tools}=view;
  const selection=view.wordObjects?.arrangement();
  return [tools.item(['组合','Group'],selection?.group,'group'),tools.item(['取消组合','Ungroup'],selection?.ungroup,'ungroup')];
}

// chExt is expressed in each parent's own coordinate space. A child may
// sit under several rotated or mirrored ancestors, each with a different
// viewport. Its own transform does not affect translation of its origin.
export const groupViewport=new WeakMap<HTMLElement,{width:number;height:number}>();
function localMovement(node:HTMLElement) {
  const parent=node.parentElement;
  const page=parent?.closest<HTMLElement>('.office-page');
  const extent=parent && groupViewport.get(parent);
  if (!parent || !extent || !page || !page.offsetWidth) return;
  const style=getComputedStyle(parent);
  const width=parseFloat(style.width),height=parseFloat(style.height);
  const zoom=page.getBoundingClientRect().width/page.offsetWidth;
  if (!(width>0 && height>0 && zoom>0)) return;
  const matrix=new DOMMatrix().scale(width/extent.width,height/extent.height);
  for (let n:HTMLElement|null=parent;n && n!==page;n=n.parentElement) {
    const transform=getComputedStyle(n).transform;
    if (transform!=='none') matrix.preMultiplySelf(new DOMMatrix(transform));
  }
  const inverse=matrix.scale(zoom).inverse();
  if (![inverse.a,inverse.b,inverse.c,inverse.d].every(Number.isFinite)) return;
  return (x:number,y:number)=>{
    const delta=inverse.transformPoint({x,y,w:0});
    return {deltaX:Math.round(delta.x),deltaY:Math.round(delta.y)};
  };
}

const selector = '[data-word-group-member]';

export function wordCanGroup(drawing: Fields): boolean {
  if (drawing.compatibilityMode === 'vml' || drawing.placement !== 'floating' || !drawing.drawingId) return false;
  const objectKind = drawing.drawingKind;
  if (!(objectKind === 'shape' && object(drawing.geometryDetail).kind
      || objectKind === 'shape-group' || objectKind === 'word-canvas' || drawing.type === 'image' && drawing.resourceId)) return false;
  const anchor = object(drawing.anchor);
  const axes = [object(anchor.horizontal),object(anchor.vertical)];
  const supported = axes.every(axis=>['page','margin'].includes(stringValue(axis.relativeFrom))) ||
    axes[0]?.relativeFrom==='column' && axes[1]?.relativeFrom==='paragraph';
  return supported && ['none','square','top-bottom'].includes(stringValue(anchor.wrap)) && !anchor.locked && !anchor.simple
    && axes.every(axis => typeof axis.offset === 'number' && axis.percent === undefined);
}

export function wordGroupSelection(root: HTMLElement, change: (active: boolean) => void, editable: () => boolean,
  label: (caption: Caption) => string, commit: (command: WordCommand<'word.setImageProperties' | 'word.transformGroupMembers' | 'document.batch'>) => void, pick: {
    picture: (node:HTMLElement)=>void;
    cells: (first:HTMLTableCellElement,last:HTMLTableCellElement)=>void;
  }) {
  const view = root.ownerDocument.defaultView ?? window;
  const selected = new Set<HTMLElement>();
  const children=new Set<HTMLElement>();
  const resetChildren=()=>{
    for(const item of children) item.removeAttribute('data-word-child-selected');
    children.clear();
  };
  function chooseChild(parent:HTMLElement,member:string,additive:boolean) {
    const node=parent.querySelector<HTMLElement>('[data-word-group-child="'+CSS.escape(member)+'"]');
    if (!node || !editable() || !parent.matches(selector) || !root.contains(parent)) return;
    if (!selected.has(parent) || selected.size!==1) {
      clear();
      selected.add(parent);
      paint(parent);
    }
    const scope=(id:string)=>id.slice(0,id.lastIndexOf('/')+1);
    if (!additive||[...children].some(n=>scope(n.dataset.wordGroupChild ?? '')!==scope(member))) resetChildren();
    if (children.has(node)) children.delete(node);
    else children.add(node);
    node.toggleAttribute('data-word-child-selected',children.has(node));
    parent.focus({preventScroll:true});
    showOutline();
    change(true);
  }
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
    if (children.size || [...selected].some(n=>n.hasAttribute('data-word-group-inline'))) {outline.remove();return}
    const visible = [...selected].filter(node => node.isConnected);
    if (visible.length < 2 && !visible[0]?.matches('[data-word-group-kind=shape-group],[data-word-canvas]')) { outline.remove(); return }
    const boxes = visible.map(node => node.getBoundingClientRect());
    const left = Math.min(...boxes.map(box => box.left)), top = Math.min(...boxes.map(box => box.top));
    const right = Math.max(...boxes.map(box => box.right)), bottom = Math.max(...boxes.map(box => box.bottom));
    const viewport = root.getBoundingClientRect();
    if (right < viewport.left || left > viewport.right || bottom < viewport.top || top > viewport.bottom) { outline.remove(); return }
    handles[1][0].hidden = visible.some(node => node.hasAttribute('data-word-group-fixed-size'));
    Object.assign(outline.style, { left: left - 4 + 'px', top: top - 4 + 'px', width: right - left + 8 + 'px', height: bottom - top + 8 + 'px' });
    if (!outline.isConnected) root.append(outline);
  }
  function cancelBox(): void {
    stopBox?.();
    delete root.dataset.wordObjectBox;
  }
  function clear(notify = false): void {
    resetChildren();
    cancelBox();
    stopTransform?.();
    const prior = [...selected];
    selected.clear();
    for (const node of prior) paint(node);
    showOutline();
    if (notify) change(false);
  }
  function sameLayer(first:HTMLElement,other:HTMLElement) {
    const layer=first.dataset.wordGroupLayer;
    return !first.hasAttribute('data-word-group-inline') && !other.hasAttribute('data-word-group-inline') && layer===other.dataset.wordGroupLayer && first.closest('[data-document-page]')===other.closest('[data-document-page]')
      && (!layer?.startsWith('column:paragraph:') || !!first.dataset.wordFloatingAnchor &&
        first.dataset.wordFloatingAnchor===other.dataset.wordFloatingAnchor);
  }
  function choose(node: HTMLElement | undefined, additive: boolean): void {
    const page = node?.closest('[data-document-page]');
    if (!editable() || !node || !page || !root.contains(node) || !node.matches(selector)) {
      if (selected.size) clear(true);
      return;
    }
    resetChildren();
    const siblings = [...selected];
    if (!additive || siblings.some(previous => !sameLayer(previous,node))) clear();
    if (additive && selected.has(node)) selected.delete(node);
    else selected.add(node);
    paint(node);
    showOutline();
    change(selected.size > 0);
  }
  function ascend() {
    const [child]=children,[outer]=selected;
    const path=child?.dataset.wordGroupChild?.split('/').slice(0,-1);
    if (outer && path?.length) chooseChild(outer,path.join('/'),false);
    else { resetChildren(); showOutline(); change(true); outer?.focus({preventScroll:true}) }
  }
  function memberTarget(minimum=1) {
    const [outer]=selected;
    if (!editable() || !outer || !root.contains(outer) || selected.size!==1 || children.size<minimum) return;
    const drawingId=outer.dataset.wordGroupMember;
    if (!drawingId) return;
    const paths=[...children].map(n=>(n.dataset.wordGroupChild ?? '').split('/'));
    const drawingIds=paths.map(path=>itemAt(path,path.length-1));
    if (drawingIds.some(id=>!id)) return;
    return {kind:'word.transformGroupMembers' as const,drawingId,parentIds:itemAt(paths, 0).slice(0,-1),drawingIds};
  }
  function moveMembers(delta:{deltaX:number;deltaY:number}) {
    const command=memberTarget();
    if (command && (delta.deltaX || delta.deltaY)) commit({...command,operation:'move',...delta});
  }
  root.addEventListener('pointerdown',event=>{
    if (boxActive() || !editable() || event.button!==0 || event.altKey || event.shiftKey || event.ctrlKey || event.metaKey
        || !(event.target instanceof Element)) return;
    const node=event.target.closest<HTMLElement>('[data-word-child-selected]');
    if (!node || !children.has(node))return;
    const convert=localMovement(node);
    if (!convert) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    const life=new AbortController(),options={capture:true,signal:life.signal};
    const page=node.closest<HTMLElement>('.office-page');
    if(!page)return;
    const origin=page.getBoundingClientRect();
    const members=[...children];
    const finish=()=>{
      life.abort();
      for (const member of members) member.style.removeProperty('translate');
      stopTransform=undefined;
      if (node.hasPointerCapture(event.pointerId)) node.releasePointerCapture(event.pointerId);
    };
    stopTransform=finish;
    node.setPointerCapture(event.pointerId);
    const movement=(next:PointerEvent)=>{
      const now=page.getBoundingClientRect();
      return convert(next.clientX-event.clientX+origin.left-now.left,next.clientY-event.clientY+origin.top-now.top);
    };
    let moving=false;
    view.addEventListener('pointermove',next=>{
      if (next.pointerId!==event.pointerId) return;
      if (!editable() || !root.contains(node)) {finish();return}
      if (!moving && Math.hypot(next.clientX-event.clientX,next.clientY-event.clientY)<3) return;
      moving=true;
      const {deltaX,deltaY}=movement(next);
      if(!node.parentElement)return;
      const extent=groupViewport.get(node.parentElement);
      if(!extent)return;
      // translate percentages use the element itself, so compute the
      // preview in its parent's untransformed CSS pixels.
      const style=getComputedStyle(node.parentElement);
      const x=deltaX*parseFloat(style.width)/extent.width,y=deltaY*parseFloat(style.height)/extent.height;
      for (const member of members) member.style.translate=x+'px '+y+'px';
    },options);
    view.addEventListener('pointerup',next=>{
      if (next.pointerId!==event.pointerId) return;
      const delta=movement(next);
      finish();
      if (moving) moveMembers(delta);
    },options);
    view.addEventListener('keydown',key=>{
      if (key.key!=='Escape' || key.isComposing)return;
      key.preventDefault();
      key.stopImmediatePropagation();
      finish();
    },options);
    view.addEventListener('blur',finish,options);
    node.addEventListener('pointercancel',finish,options);
    node.addEventListener('lostpointercapture',finish,options);
  },{capture:true});
  root.addEventListener('click', event => {
    if (boxActive()) return;
    const target=event.target instanceof Element?event.target:undefined;
    const frame=target?.closest<HTMLElement>(selector);
    // Alt+click cycles to the next layer during pointerup. The subsequent
    // click still targets the foremost image. Keep its group state aligned
    // with the layer actually selected on paper and in the properties pane.
    if (event.altKey && frame) {
      const layer=root.querySelector<HTMLElement>('[data-word-floating-anchor][data-selected]');
      if (layer && layer!==frame) {choose(layer,false); return}
    }
    const child=target?.closest<HTMLElement>('[data-word-group-child]')?.dataset.wordGroupChild;
    const additive=event.metaKey || event.ctrlKey || event.shiftKey;
    if(frame && child && (event.detail===2 || children.size && selected.has(frame))) chooseChild(frame,child,additive);
    else choose(frame??undefined,additive);
  });
  root.addEventListener('keydown', event => {
    if (children.size && event.target instanceof HTMLElement && event.target.matches(selector) && !event.isComposing
        && !event.altKey && !event.metaKey && !event.ctrlKey && !event.defaultPrevented) {
      const x=+(event.key==='ArrowRight')-+(event.key==='ArrowLeft'),y=+(event.key==='ArrowDown')-+(event.key==='ArrowUp');
      const convert=(x||y) && localMovement(itemAt([...children], 0));
      if (convert) {
        event.preventDefault();
        event.stopImmediatePropagation();
        const step=event.shiftKey?10:1;
        moveMembers(convert(x*step,y*step));
        return;
      }
    }
    if (event.key === 'Escape' && !event.isComposing && (boxActive() || selected.size)) {
      // A lone floating picture is also a grouping candidate. Let the paper
      // handler return the caret to its paragraph in the same keystroke.
      if (!boxActive() && selected.size===1 && !children.size) {
        const [picture]=selected;
        if (picture?.matches(':is([data-word-picture],[data-word-canvas])[data-selected][data-word-floating-anchor]:not([data-word-cropping])')
            && (event.target===picture || event.target===root) && !event.defaultPrevented
            && !event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey) {
          clear(false);
          return;
        }
      }
      event.preventDefault();
      if (children.size) ascend();
      else clear(true);
    }
    else if ((event.key === ' ' || event.key === 'Enter') && event.target instanceof HTMLElement && event.target.matches(selector)) {
      event.preventDefault();
      choose(event.target, event.metaKey || event.ctrlKey || event.shiftKey);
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
      const commands = items.map<WordCommand<'word.setImageProperties'>>(item => ({
        kind: 'word.setImageProperties', drawingId: item.id,
        horizontalOffset: wordFloatingOffset(item, 'x', pivot.x + (item.x - pivot.x) * factor + x / scale),
        verticalOffset: wordFloatingOffset(item, 'y', pivot.y + (item.y - pivot.y) * factor + y / scale),
        ...(mode === 'resize' ? { width: item.width * factor * .75, height: item.height * factor * .75 } : {}),
      }));
      commit(commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands });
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
      const cells = root.dataset.wordObjectBox === 'cells';
      const targets = [...page.querySelectorAll<HTMLElement>(selector+',[data-word-picture]')].filter(node => {
        if (node.hidden || node.hasAttribute('data-word-group-inline')) return false;
        const rect = node.getBoundingClientRect();
        return rect.width && rect.height && rect.left >= area.left && rect.right <= area.right
          && rect.top >= area.top && rect.bottom <= area.bottom;
      });
      clear();
      if (cells) {
        const from = (node:HTMLElement,x:number,y:number) => {
          const r=node.getBoundingClientRect();
          return Math.hypot(Math.max(0,r.left-x,x-r.right),Math.max(0,r.top-y,y-r.bottom));
        };
        // Pick the two corners on the same table, then let the grid expand
        // the range around spanned cells just as with an ordinary cell drag.
        const hits=[...page.querySelectorAll<HTMLTableCellElement>('[data-word-cell]')].filter(node=>{
          const r=node.getBoundingClientRect();
          return r.width && r.height && r.right>area.left && r.left<area.right && r.bottom>area.top && r.top<area.bottom;
        });
        const first=hits.sort((a,b)=>from(a,start.x,start.y)-from(b,start.x,start.y))[0];
        const last=first && hits.filter(node=>node.closest('table')===first.closest('table'))
          .sort((a,b)=>from(a,next.clientX,next.clientY)-from(b,next.clientX,next.clientY))[0];
        if (first && last) pick.cells(first,last);
        change(false);
      } else if (targets.length===1 && itemAt(targets, 0).hasAttribute('data-word-picture')) {
        pick.picture(itemAt(targets, 0));
      } else {
        const members=targets.filter(node=>node.matches(selector));
        for (const node of members.filter(node=>sameLayer(itemAt(members, 0),node))) {
          selected.add(node);
          paint(node);
        }
        showOutline();
        change(selected.size > 0);
      }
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

  let preferredReference:AlignmentReference='selection';
  function arrangement(active:HTMLElement[]) {
    const positioned=active.map(wordFloatingPlacement).filter(item=>item!==undefined);
    const reference=active.length>1?preferredReference:'page';
    const ready=positioned.length===active.length && positioned.length>0;
    const batch=(commands:WordCommand<'word.setImageProperties'>[])=>commands.length>1?{kind:'document.batch' as const,commands}:commands[0];
    const aligned = (axis:'x'|'y',edge:0|.5|1|'distribute')=>{
      if (!ready || edge==='distribute' && positioned.length<3) return;
      const size=axis==='x'?'width':'height';
      const attr=axis==='x'?'horizontalOffset':'verticalOffset';
      const ordered=[...positioned].sort((a,b)=>a[axis]-b[axis]);
      const target=itemAt(positioned,positioned.length-1);
      const page=(axis==='x'?target.referenceX:target.referenceY).page;
      // A single object cannot be a distribution interval. For 'last'
      // distribute between the two outer objects, leaving the extremes fixed.
      const relativeToLast=reference==='last' && edge!=='distribute';
      if (reference==='page' && !page) return;
      const [first,last]=reference==='page' && page?page:relativeToLast?[target[axis],target[axis]+target[size]]:
        [itemAt(ordered, 0)[axis],Math.max(...ordered.map(item=>item[axis]+item[size]))];
      const gap=ordered.length>1?(last-first-ordered.reduce((sum,item)=>sum+item[size],0))/(ordered.length-1):0;
      let next=first;
      return batch(ordered.flatMap(item=>{
        const at=edge==='distribute'?next:first+(last-first-item[size])*edge;
        next+=item[size]+gap;
        if (Math.abs(at-item[axis])<.00005) return [];
        return [{kind:'word.setImageProperties',drawingId:item.id,[attr]:wordFloatingOffset(item,axis,at)}];
      }));
    };
    const matchSize=(mode:'width'|'height'|'both')=>{
      if(!ready || active.length<2 || active.some(node=>!node.hasAttribute('data-word-picture')))return;
      const target=itemAt(positioned,positioned.length-1);
      const others=positioned.slice(0,-1);
      if(others.some((item,i)=>itemAt(active, i).hasAttribute('data-word-group-fixed-size') ||
          item.anchor.relativeWidth || item.anchor.relativeHeightSize || !(item.width>0 && item.height>0)))return;
      return batch(others.flatMap((item,i)=>{
        const lock=itemAt(active, i).hasAttribute('data-word-locked-aspect');
        const width=mode==='height'?(lock?item.width*target.height/item.height:item.width):target.width;
        const height=mode==='width'?(lock?item.height*target.width/item.width:item.height):target.height;
        if (Math.abs(width-item.width)<.00005 && Math.abs(height-item.height)<.00005)return [];
        return [{kind:'word.setImageProperties',drawingId:item.id,width:width*.75,height:height*.75}];
      }));
    };
    const turn=(by:number)=>positioned.length && positioned.length===active.length && !active.some(node=>node.hasAttribute('data-word-canvas')) ? {kind:'document.batch' as const,commands:positioned.map(item=>({
      kind:'word.setImageProperties' as const,drawingId:item.id,rotation:((item.rotation*180/Math.PI+by)%360+360)%360,
    }))}:undefined;
    return {aligned,turn,matchSize,reference,setReference(value:AlignmentReference) {
      if (ready && active.every(node=>selected.has(node) && root.contains(node))) {
        preferredReference=value;
        change(true);
      }
    }};
  }
  function homeArrangement() {
    const active = editable() && !children.size ? [...selected].filter(node=>root.contains(node) && !node.hasAttribute('data-word-group-inline')) : [];
    const ids = active.flatMap(node=>node.dataset.wordGroupMember ? [node.dataset.wordGroupMember] : []);
    return { ...arrangement(active), count:ids.length,
      group:ids.length>1&&!active.some(node=>node.hasAttribute('data-word-canvas'))?{kind:'word.groupShapes' as const,drawingIds:ids}:undefined,
      ungroup:ids.length===1 && active[0]?.dataset.wordGroupKind==='shape-group'
        ? {kind:'word.ungroupShapes' as const,drawingId:itemAt(ids,0)} : undefined };
  }

  function ribbon(view: WordWorkbench): OfficeTab | undefined {
    const active = [...selected].filter(node => root.contains(node));
    if (!active.length || active.length===1 && active[0]?.hasAttribute('data-word-picture')) return;
    const tools = view.tools;
    const nested=[...children].filter(n=>root.contains(n));
    if (nested.length && active.length===1) {
      const op=(operation:Exclude<WordCommand<'word.transformGroupMembers'>['operation'],'move'>,minimum=2) => {
        const target = memberTarget(minimum);
        return target && {...target,operation};
      };
      const names=nested.map(node=>node.dataset.wordGroupLabel).join('、');
      return {...tools.tab('word-shapes',['图形格式','Shape format'],
        tools.group(['组内选择','Group selection'],
          tools.action(['返回父组','Select parent group'],'arrow-up-left',ascend),
          tools.action([names,names],'shapes',()=>active[0]?.focus(),{pressed:true})),
        tools.group(['排列','Arrange'],
          tools.command(['左对齐所选对象','Align selected objects left'],'align-start-vertical',op('left')),
          tools.menu(['对象对齐','Align objects'],'align-center',[
            tools.item(['水平居中所选对象','Center horizontally'],op('center')),tools.item(['右对齐所选对象','Align right'],op('right')),
            tools.item(['顶端对齐所选对象','Align top'],op('top')),tools.item(['垂直居中所选对象','Center vertically'],op('middle')),
            tools.item(['底端对齐所选对象','Align bottom'],op('bottom'))]),
          tools.command(['横向分布','Distribute horizontally'],'align-horizontal-distribute-center',op('distributeX',3)),
          tools.command(['纵向分布','Distribute vertically'],'align-vertical-distribute-center',op('distributeY',3)),
          tools.command(['向右旋转 90°','Rotate right 90°'],'rotate-cw',op('clockwise',1)),
          tools.command(['向左旋转 90°','Rotate left 90°'],'rotate-ccw',op('counterclockwise',1)))),contextual:true};
    }
    const {aligned,turn}=arrangement(active);
    return { ...tools.tab('word-shapes', ['图形格式','Shape format'],
      tools.group(['排列','Arrange'],
        ...wordGroupActions(view),
        tools.command(['左对齐所选对象', 'Align selected objects left'], 'align-start-vertical',
          aligned('x',0)),
        tools.menu(['对象对齐','Align objects'],'align-center',()=>wordAlignmentItems(view)),
        tools.command(['横向分布','Distribute horizontally'],'align-horizontal-distribute-center',aligned('x','distribute')),
        tools.command(['纵向分布','Distribute vertically'],'align-vertical-distribute-center',aligned('y','distribute')),
        tools.command(['向右旋转 90°','Rotate right 90°'],'rotate-cw',turn(90)),
        tools.command(['向左旋转 90°','Rotate left 90°'],'rotate-ccw',turn(-90)))), contextual:true };
  }

  function focusSelection(): void {
    const target = [...selected].reverse().find(node => root.contains(node));
    if (!target) return;
    if (selected.size > 1) root.focus({ preventScroll: true });
    else target.focus({ preventScroll: true });
    showOutline();
  }

  return { clear, ribbon, homeArrangement, choose, chooseChild, focusSelection, showOutline, childIds:()=>[...children].flatMap(n=>n.dataset.wordGroupChild ?? []), boxActive, cancelBox, toggleBox(mode:'objects'|'cells') {
    if (!editable()) return;
    const cancel=root.dataset.wordObjectBox===mode;
    cancelBox();
    if (!cancel) root.dataset.wordObjectBox=mode;
    change(selected.size > 0);
  }, ids() { return [...selected].flatMap(node => node.dataset.wordGroupMember ?? []) },
  restore(ids: readonly string[], nested:readonly string[]=[]) {
    if (!editable() || !ids.length) return;
    const visible=new Map([...root.querySelectorAll<HTMLElement>(selector)].map(node=>[node.dataset.wordGroupMember,node]));
    // Layout order differs from click order. The final pick remains the
    // size and position reference across rerenders, undo and redo.
    for (const id of ids) {
      const node=visible.get(id);
      if (node) {
        selected.add(node); paint(node);
        if (ids.length===1 && nested.length) for(const item of node.querySelectorAll<HTMLElement>('[data-word-group-child]')){
          if (item.dataset.wordGroupChild && nested.includes(item.dataset.wordGroupChild)) {
            children.add(item);
            item.dataset.wordChildSelected='';
          }
        }
      }
    }
    showOutline();
  } };
}
