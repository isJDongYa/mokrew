import { previewFrame } from '@mokrew/workbench/ui/pointer-gesture';
import type { createSlideCanvasMenus } from './slide-canvas-menus.js';
import type { createSlideClipboardSelection } from './slide-clipboard-selection.js';
import { slideInlineSelection } from './slide-inline-text.js';
import type { SlideTextRange } from './slide-text-drafts.js';

export type SlideRangeHost = {
  documentRoot: HTMLElement;
  lifetime: AbortSignal;
  menus: Pick<ReturnType<typeof createSlideCanvasMenus>, 'closeTools' | 'showTools'>;
  range: SlideTextRange | undefined;
  readonly formatting: boolean;
  readonly ribbonPending: boolean;
  formattingInputActive(): boolean;
  syncRibbon(): void;
  scheduleRibbon(): void;
};

type Canvas = Pick<Parameters<typeof createSlideClipboardSelection>[0],
  'app' | 'editable' | 'currentSlideSurface' | 'inlineEditors'>;

export function mountSlideRangeTools(canvas: Canvas, host: SlideRangeHost) {
  const { documentRoot, lifetime, menus, scheduleRibbon, syncRibbon } = host;
  const { app, currentSlideSurface, inlineEditors } = canvas;
  const paper = documentRoot.ownerDocument;
  const view = paper.defaultView;
  if (!view) throw new Error('Slide text tools require a mounted document');
  const toolbarFrame = previewFrame(lifetime);
  const rangeFrame = previewFrame(lifetime);
  let pointer: { id: number; moves: number; show?: () => void; refreshRibbon?: boolean } | undefined;
  const pointerEvents = { capture: true, signal: lifetime };
  function flushControls(): void {
    if (!pointer?.refreshRibbon) return;
    rangeFrame.cancel();
    pointer.refreshRibbon = false;
    if (canvas.editable) syncRibbon();
  }
  function finishPointer(openTools = false): void {
    // A fast release may precede the last queued selectionchange. Update the
    // editor's own range now so both the ribbon and popup use the final offsets.
    const focus = paper.activeElement;
    if (openTools && focus instanceof HTMLElement) inlineEditors.get(focus)?.syncSelection();
    flushControls();
    const pending = pointer;
    pointer = undefined;
    if (openTools) pending?.show?.();
  }
  documentRoot.addEventListener('pointerdown', event => {
    if (event.button !== 0 || !event.isPrimary || !(event.target instanceof Element)
      || !event.target.closest('[data-slide-inline-editor], textarea.document-inline-input')) return;
    dismiss();
    pointer = { id: event.pointerId, moves: 0 };
  }, pointerEvents);
  view.addEventListener('pointermove', event => {
    if (pointer?.id === event.pointerId) pointer.moves++;
  }, pointerEvents);
  view.addEventListener('pointerup', event => {
    if (pointer?.id !== event.pointerId) return;
    finishPointer(true);
  }, pointerEvents);
  view.addEventListener('pointercancel', event => {
    if (pointer?.id === event.pointerId) finishPointer();
  }, pointerEvents);
  view.addEventListener('blur', () => finishPointer(), { signal: lifetime });
  // Shortcuts can be invoked while the pointer is still down.
  view.addEventListener('keydown', flushControls, pointerEvents);

  function dismiss(): void {
    toolbarFrame.cancel();
    if (pointer) pointer.show = undefined;
    menus.closeTools();
  }

  function select(surface: HTMLElement, range: SlideTextRange, findEditor: () => HTMLElement | null, showToolbar = true): void {
    host.range = range;
    CSS.highlights?.delete('office-slide-selection');
    // The editor's native selection and our offsets stay live during a drag.
    // Refresh after one frame without movement, or immediately on release.
    if (pointer && range.end > range.start && !host.formatting) {
      pointer.refreshRibbon = true;
      // Mouse moves may arrive before the animation frame, but the browser
      // can report the new selection only after it. Skip that stale redraw.
      const moves = pointer.moves;
      rangeFrame.schedule(() => {
        if (pointer?.moves === moves) flushControls();
        else if (pointer?.refreshRibbon) rangeFrame.schedule(flushControls);
      });
    } else {
      if (pointer) {
        rangeFrame.cancel();
        pointer.refreshRibbon = false;
      }
      scheduleRibbon();
    }
    if (!showToolbar || range.end <= range.start) {
      dismiss();
      return;
    }
    const show = () => {
      if (host.range !== range || surface !== currentSlideSurface() || host.formattingInputActive()) return;
      const editor = findEditor();
      const focused = paper.activeElement;
      if (editor && focused && focused !== editor && app.popups.returnsFocusTo(focused, editor)) return;
      const selection = editor instanceof HTMLTextAreaElement ? { start: editor.selectionStart, end: editor.selectionEnd }
        : editor ? slideInlineSelection(editor) : undefined;
      if (editor && selection && selection.start === range.start && selection.end === range.end) menus.showTools(surface, editor);
    };
    const schedule = () => toolbarFrame.schedule(show);
    // On release the range and formatting controls have already been flushed.
    // Keep the deferred path when a separate ribbon refresh is still pending.
    if (pointer) pointer.show = () => host.ribbonPending ? schedule() : show();
    else schedule();
  }

  return { select, dismiss };
}
