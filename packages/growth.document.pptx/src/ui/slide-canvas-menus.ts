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
import { optionalField, itemAt, object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import { cursor, type MenuAction } from '@mokrew/workbench/ui/elements';
import { downloadFile, safeFilename } from '@mokrew/workbench/ui/download';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { SlideEditorCursor, SlidePanelState } from './slide-editor-host.js';
import { slideCanvasTextSelection, sameSlideTextRange } from './slide-canvas-text.js';
import { slideGroupTarget, slideTargets } from './slide-canvas-controls.js';
import type { createSlideClipboardSelection } from './slide-clipboard-selection.js';

type CanvasMenuHost = {
  host: HTMLElement;
  panes: SlidePanelState;
  syncRibbon(): void;
  readonly hideTools: boolean;
  textActions: ReturnType<typeof createSlideClipboardSelection>['textActions'];
  referenceAction(target: Element, separated: boolean): MenuAction | undefined;
  selectionKey(): string | undefined;
  select(ids: string[], surface: HTMLElement, cell?: string): void;
  exportMedia(resource: string): Promise<{ blob: Blob }>;
  track(popup: { dismiss(): void; valid(): boolean }): void;
};

export function createSlideCanvasMenus(selection: SlideEditorCursor, state: CanvasMenuHost) {
  const { app, documentRoot, currentSlide, currentSlideSurface } = selection;
  const { host, panes } = state;
  const local = (caption: Caption) => officeLabel(app, caption);
  let closeSlideTools: (() => void) | undefined;

  function showTools(surface: Element, editor?: HTMLElement): void {
    closeSlideTools?.();
    const signal = selection.signal;
    if (surface !== currentSlideSurface() || !signal || signal.aborted || state.hideTools || panes.master
      || surface.querySelector('[data-slide-cropping]')) return;
    const toolbar = panes.context?.toolbar();
    const nodes = [...surface.querySelectorAll<HTMLElement>('.office-active-object[data-slide-shape]')];
    if (!toolbar || !nodes.length) return;
    const lifetime = new AbortController();
    let leaveTimer: number | undefined;
    const picked = nodes.map(node => node.dataset.slideShape);
    const placingText = Boolean(editor?.closest('[data-slide-text-placement]'));
    const anchor = () => {
      const placement = selection.placement?.shape.id;
      const selected = placingText && placement ? [placement] : selection.shapes;
      if (surface !== currentSlideSurface() || picked.length !== selected.length
        || selected.some(id => !picked.includes(id)) || editor && !editor.isConnected || nodes.some(node => !node.isConnected)) return;
      const selectionRange = editor && window.getSelection();
      const textRect = editor && selectionRange && selectionRange.rangeCount && !selectionRange.isCollapsed && editor.contains(selectionRange.anchorNode)
        && editor.contains(selectionRange.focusNode) ? selectionRange.getRangeAt(0).getBoundingClientRect() : undefined;
      const boxes = textRect?.width && textRect.height ? [textRect] : (editor ? [editor] : nodes).map(node => node.getBoundingClientRect());
      const viewport = documentRoot.getBoundingClientRect();
      const left = Math.max(viewport.left, Math.min(...boxes.map(box => box.left)));
      const right = Math.min(viewport.right, Math.max(...boxes.map(box => box.right)));
      const top = Math.max(viewport.top, Math.min(...boxes.map(box => box.top)));
      const bottom = Math.min(viewport.bottom, Math.max(...boxes.map(box => box.bottom)));
      if (left >= right || top >= bottom) return;
      if (!editor && nodes.length===1 && itemAt(nodes, 0).querySelector('[data-slide-picture-source]')) {
        // Prefer the upper left gap, then the opposite edge. Keep labels and
        // the rotation grip clear, including at narrow widths and high zoom.
        const w=toolbar.scrollWidth+2,h=toolbar.scrollHeight+2;
        const clampX=(x:number)=>Math.max(viewport.left+6,Math.min(x,viewport.right-w-6));
        const candidates=[
          {x:clampX(left),y:top-h-33},{x:clampX(right-w),y:top-h-33},
          {x:clampX(left),y:bottom+10},{x:clampX(right-w),y:bottom+10},
          {x:right+10,y:top},{x:left-w-10,y:top},
        ];
        const obstacles=[...surface.querySelectorAll<HTMLElement>('.slide-text-paragraph,.office-slide-rotate-handle')]
          .filter(node=>node.getClientRects().length)
          .map(node=>node.getBoundingClientRect());
        const placement=candidates.find(({x,y})=>x>=viewport.left+5 && y>=viewport.top+5 &&
          x+w<=viewport.right-5 && y+h<=viewport.bottom-5 &&
          obstacles.every(box=>box.bottom<=y || box.top>=y+h || box.right<=x || box.left>=x+w));
        if(placement)return {x:placement.x,y:placement.y+h+4,width:w,height:0};
      }
      const gap = Math.min(editor ? 3 : 29, Math.max(0, top - viewport.top));
      return { x: left, y: top - gap, width: right - left, height: bottom - top + gap };
    };
    const dismiss = app.popups.toolbar(anchor, toolbar, () => {
      lifetime.abort();
      window.clearTimeout(leaveTimer);
      closeSlideTools = undefined;
    }, editor,
      { consumeOwnerEscape: true });
    closeSlideTools = dismiss;
    window.addEventListener('pointermove', event => {
      if (event.pointerType !== 'mouse' || !(event.target instanceof Element)) return;
      const target = event.target;
      if (toolbar.contains(target) || target.closest('#overlays') || nodes.some(node => node.contains(target))) {
        window.clearTimeout(leaveTimer);
        leaveTimer = undefined;
      } else leaveTimer ??= window.setTimeout(dismiss, 260);
    }, { signal: lifetime.signal });
    signal.addEventListener('abort', dismiss, { once: true, signal: lifetime.signal });
  }

  function open(event: MouseEvent, target: Element): boolean {
    const surface = target.closest<HTMLElement>('.slide-surface[data-document-page]');
    if (panes.master || !surface) return false;
    if (surface !== currentSlideSurface()) selection.openPage(Number(surface.dataset.documentPage));
    if (surface !== currentSlideSurface()) return false;
    const hit = target.closest<HTMLElement>('[data-slide-shape]');
    if (target.closest('.office-slide-crop-stage')) return false;
    const root = target.closest<HTMLElement>('[data-slide-inline-editor]');
    const editor = target instanceof HTMLTextAreaElement && target.matches('.document-inline-input') ? target
      : root ? selection.inlineEditors.get(root) : undefined;
    const direct = event.altKey || Boolean(editor);
    const node = hit && (direct ? hit : hit.closest<HTMLElement>('[data-slide-shape].office-active-object') ?? slideGroupTarget(hit));
    const shapeId = node?.dataset.slideShape;
    const item = currentSlide();
    const slideId = text(item.id);
    const offsets = editor instanceof HTMLTextAreaElement ? { start: editor.selectionStart, end: editor.selectionEnd } : editor?.selection();
    const cellNode = node === hit ? target.closest<HTMLElement>('[data-slide-cell]') ?? undefined : undefined;
    const cell = cellNode?.dataset.slideCell;
    const cellInRange = selection.cellEnd && cellNode?.hasAttribute('data-slide-cell-range');
    const range = node && node === hit && shapeId ? offsets
      ? { slideId, shapeId, ...(cell ? { cellId: cell } : {}), ...offsets } : slideCanvasTextSelection(node, slideId, cellNode) : undefined;
    if (!shapeId) state.select([], surface);
    else if (!node?.hasAttribute('data-slide-text-placement')
      && (!selection.shapes.includes(shapeId) || cell && cell !== selection.cell && !cellInRange || !cell && selection.cell || range && selection.shapes.length !== 1)) {
      state.select([shapeId], surface, cell);
    }
    if (range || selection.range && !editor) {
      if (range) selection.range = range;
      else delete selection.range;
      state.syncRibbon();
    }
    const anchor = event.clientX || event.clientY ? cursor(event) : target.getBoundingClientRect();
    const menu = panes.context?.menu(anchor, Boolean(range)) ?? [];
    if (shapeId && selection.shapes.length===1 && selection.shapes[0]===shapeId) {
      const media=slideTargets(list(item.elements)).find(target=>target.shape.id===shapeId)?.shape;
      if (media && (media.type==='audio' || media.type==='video')) {
        const video=media.type==='video', resource=text(media.resourceId);
        const extension=resource.split('.').at(-1)?.toLowerCase();
        // Do not reuse untrusted package suffixes as a local executable filename.
        const suffix=extension && (video ? ['mp4','webm','mov','avi','wmv','m4v'] : ['wav','mp3','m4a','ogg','wma']).includes(extension)
          ? extension : 'bin';
        menu.unshift({label:local(video?['另存为视频','Save video as']:['另存为音频','Save audio as']),
          icon:'download',disabled:!resource,run:()=>app.act(async()=>{
            if(!resource)return;
            const revision=selection.document?.revision;
            const { blob } = await state.exportMedia(resource);
            if (selection.document?.revision !== revision) return;
            const name=safeFilename(text(media.name),video?'video':'audio');
            downloadFile(blob,name.toLowerCase().endsWith('.'+suffix)?name:name+'.'+suffix);
          })});
      }
    }
    if (shapeId && target.closest('canvas.office-chart') && node && selection.shapes.length===1 && selection.shapes[0]===shapeId) {
      const chart = list(item.elements).find(owner=>owner.id===shapeId && owner.type==='chart');
      const area = selection.chart?.kind;
      const appearance = obj(chart?.chartAppearance);
      if (chart && appearance.plot && (area==='area' || area==='plot')) {
        const plot = area==='plot';
        const fill = text(appearance[area+'Color']);
        const revision = selection.document?.revision;
        const change = async (color:string|null) => {
          if (selection.document?.revision!==revision || currentSlide().id!==slideId || selection.shapes[0]!==shapeId) return;
          await selection.edit({kind:'presentation.setChartElementFill',slideId,shapeId,area,color});
        };
        menu.unshift(
          {label:local(plot?['设置绘图区格式','Format plot area']:['设置图表区格式','Format chart area']),icon:'paint-bucket',
            run:()=>app.form(anchor,[{id:'color',label:local(plot?['绘图区填充','Plot fill']:['图表区填充','Chart fill']),
              type:'color',value:fill||'#ffffff'}],async values=>{if(values.color)await change(values.color)})},
          {label:local(['重设以匹配样式','Reset to match style']),icon:'rotate-ccw',disabled:!fill,run:()=>app.act(()=>change(null))});
      }
    }
    if (range && node) menu.unshift(...state.textActions(node, range, editor));
    const reference = state.referenceAction(target, !!menu.length);
    if (reference) menu.push(reference);
    if (!menu.length) return false;
    event.preventDefault();
    const key = state.selectionKey();
    const recordedRange = selection.range;
    const valid = () => Boolean(key && key === state.selectionKey() && sameSlideTextRange(recordedRange, selection.range)
      && surface === currentSlideSurface() && surface.isConnected && !host.closest('[hidden]'));
    const bind = (entries: MenuAction[]): MenuAction[] => entries.map(action => ({
      ...action,
      ...(action.children ? { children: bind(action.children) } : {}),
      run: () => {
        if (!valid()) return;
        const target = editor instanceof HTMLTextAreaElement ? editor : editor?.root;
        (target?.isConnected ? target : cellNode ?? node ?? surface).focus({ preventScroll: true });
        action.run?.();
      },
    }));
    const dismiss = app.popups.menu(anchor, bind(menu), { ...optionalField('toolbar', range ? panes.context?.toolbar() : undefined) });
    state.track({ dismiss, valid });
    return true;
  }

  return { open, showTools, closeTools: () => closeSlideTools?.() };
}
