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
import type { SlideCommand } from './slide-command.js';
import { optionalField, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { mountSlideDrawingTool, type SlideDrawingTool } from './slide-canvas-controls.js';
import { mountSlideFreeform } from './slide-freeform.js';
import { mountSlideInk, openSlideInkBrush, slideInkCommand, slideInkHit, type SlideInkBrush } from './slide-ink.js';
import type { SlideEditorCursor } from './slide-editor-host.js';
import { mountSlideTableTool, type SlideTableTool } from './slide-table-tools.js';
import type { SlideTextBoxBounds } from './slide-text-drafts.js';

type DrawingHost = {
  host: HTMLElement;
  syncRibbon(): void;
  dismiss(surface: HTMLElement | null): void;
  commitInput(): Promise<void> | undefined;
  dispatch(request: { command: SlideCommand; editInsertedTable?: boolean }): void;
};

export function createSlideDrawingTools(canvas: SlideEditorCursor, bridge: DrawingHost) {
  const { app, documentRoot, currentSlide, currentSlideSurface } = canvas;
  const { host, syncRibbon } = bridge;
  const local = (caption: Caption) => officeLabel(app, caption);
  const slideFreeform = new WeakMap<HTMLElement, ReturnType<typeof mountSlideFreeform>>();
  let slideTableTool: { slideId: string; shapeId: string; tool: SlideTableTool } | undefined;
  let stopTableToolOverlay: (() => void) | undefined;
  const slideTableToolMounts = new WeakMap<HTMLElement, (tool: SlideTableTool) => () => void>();
  let drawingTool: SlideDrawingTool | undefined;
  let slideBrush: { kind: 'format' | 'animation'; continuous: boolean; slideId: string; shapeId: string;
    cellId?: string; textStyle?: Fields; textOnly?: boolean; ready: Promise<string> } | undefined;
  const slideInkLayers = new WeakMap<Element, ReturnType<typeof mountSlideInk>>();
  let slideInkPen: SlideInkBrush = { color: '#D42D42', width: 2.5 };
  let slideInkHighlighter: SlideInkBrush = { color: '#F4BC31', width: 12, highlighter: true };

  function configureSlideTool(drawing?: SlideDrawingTool, brush?: NonNullable<typeof slideBrush>): void {
    if (drawing || brush) stopSlideTableTool();
    const surface = currentSlideSurface();
    if (surface && drawing?.kind !== drawingTool?.kind) {
      slideFreeform.get(surface)?.reset();
      slideInkLayers.get(surface)?.cancel();
    }
    drawingTool = drawing;
    slideBrush = brush;
    if (drawing || brush) bridge.dismiss(surface);
    if (drawing) documentRoot.dataset.slideDrawTool = drawing.kind;
    else delete documentRoot.dataset.slideDrawTool;
    if (brush) documentRoot.dataset.slideBrush = brush.kind;
    else delete documentRoot.dataset.slideBrush;
    syncRibbon();
    // Replacing the ribbon removes its focused button. Keep tool shortcuts inside the editor.
    if ((drawing || brush) && surface && !host.contains(window.document.activeElement)) {
      surface.tabIndex = -1;
      surface.focus({ preventScroll: true });
    }
  }

  function stopSlideTableTool(): void {
    slideTableTool = undefined;
    stopTableToolOverlay?.();
    stopTableToolOverlay = undefined;
  }

  function startSlideTableTool(tool: SlideTableTool): void {
    if (slideTableTool?.tool.kind === tool.kind) {
      stopSlideTableTool();
      syncRibbon();
      return;
    }
    const shapeId = canvas.shapes.length === 1 ? canvas.shapes[0] : undefined;
    if (!shapeId) return;
    const page = canvas.pageChoice, selection = canvas.selectionChoice;
    app.act(async () => {
      await bridge.commitInput();
      await canvas.pendingMutation;
      if (!canvas.editable || page !== canvas.pageChoice || selection !== canvas.selectionChoice) return;
      const node = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(shapeId) + '"]');
      const mount = node && slideTableToolMounts.get(node);
      if (!node || !mount) return;
      if (drawingTool || slideBrush) configureSlideTool();
      stopSlideTableTool();
      slideTableTool = { slideId: text(currentSlide().id), shapeId, tool };
      stopTableToolOverlay = mount(tool);
      node.focus({ preventScroll: true });
      syncRibbon();
    });
  }

  function startSlideDrawing(tool: SlideDrawingTool): void {
    const toggledOff = tool.kind !== 'table' && drawingTool?.kind === tool.kind
      && (tool.kind !== 'preset' || drawingTool.kind === 'preset' && drawingTool.preset === tool.preset)
      && (tool.kind !== 'connector' || drawingTool.kind === 'connector'
        && (drawingTool.preset ?? 'straightConnector1') === (tool.preset ?? 'straightConnector1'));
    configureSlideTool(toggledOff ? undefined : tool);
    if (!toggledOff) currentSlideSurface()?.focus({ preventScroll: true });
  }

  async function startSlideBrush(kind: 'format' | 'animation', continuous = false, textStyle?: Fields, textOnly?: boolean): Promise<void> {
    if (slideBrush?.kind === kind) {
      if (slideBrush.continuous === continuous) configureSlideTool();
      else configureSlideTool(undefined, { ...slideBrush, continuous });
      return;
    }
    const slideId = text(currentSlide().id);
    const shapeId = canvas.shapes[0];
    if (!slideId || canvas.shapes.length !== 1 || !shapeId) return;
    const ready = canvas.pendingMutation.then(async () => {
      if (textOnly) return '';
      const clip = (await canvas.read({ view: 'shape-clipboard', slideId, shapeIds: [shapeId], native: true, purpose: kind })).content;
      const token = text(clip.token);
      if (!token || kind === 'animation' && clip.hasTiming !== true) {
        throw new Error(local(['该对象没有可应用的动画', 'This object has no transferable animation']));
      }
      return token;
    });
    const capturing = { kind, slideId, shapeId, ...optionalField('cellId', canvas.cell), ...optionalField('textStyle', textStyle), ...optionalField('textOnly', textOnly), ready, continuous };
    configureSlideTool(undefined, capturing);
    try { await ready }
    catch (error) {
      if (slideBrush === capturing) configureSlideTool();
      throw error;
    }
  }

  async function useSlideBrush(item: Fields, shape: Fields, cellId?: string): Promise<void> {
    const brush = slideBrush;
    if (!brush || brush.slideId === item.id && brush.shapeId === shape.id && brush.cellId === cellId) return;
    const clipboardToken = await brush.ready;
    if (slideBrush !== brush || !canvas.editable) return;
    const kind = brush.kind === 'format' ? 'presentation.paintShapeFormat' : 'presentation.paintShapeAnimation';
    if (brush.kind === 'format' && (brush.textOnly || cellId)) {
      const target = cellId ? list(shape.rows).flatMap(row => list(row.cells)).find(cell => cell.id === cellId) : shape;
      if (!target || !brush.textStyle || !text(target.text) || obj(shape.locks).noTextEdit) return;
      await canvas.edit({ kind: 'presentation.formatTextRange', slideId: text(item.id), shapeId: text(shape.id),
        ...(cellId ? { cellId } : {}), style: brush.textStyle });
    } else {
      await canvas.edit({ kind, slideId: text(item.id), shapeId: text(shape.id), clipboardToken });
    }
    if (slideBrush === brush && !brush.continuous) configureSlideTool();
  }

  function inkSettings(anchor: HTMLElement): void {
    const highlighter = drawingTool?.kind === 'inkHighlighter';
    const surface = currentSlideSurface();
    if (surface) slideInkLayers.get(surface)?.cancel();
    openSlideInkBrush(app, anchor, highlighter ? slideInkHighlighter : slideInkPen, brush => {
      if (highlighter) slideInkHighlighter = brush;
      else slideInkPen = brush;
    });
  }

  function mount(surface: HTMLElement, item: Fields, size: { width: number; height: number }, editingSignal: AbortSignal,
    placeTextBox: (bounds: SlideTextBoxBounds, vertical?: boolean) => void) {
    slideInkLayers.set(surface, mountSlideInk(surface, size, editingSignal, {
      tool: () => {
        if (item.id !== currentSlide().id) return;
        if (drawingTool?.kind === 'ink' || drawingTool?.kind === 'inkHighlighter') return 'pen';
        if (drawingTool?.kind === 'inkEraser') return 'eraser';
        return undefined;
      },
      brush: () => drawingTool?.kind === 'inkHighlighter' ? slideInkHighlighter : slideInkPen,
      commit: stroke => bridge.dispatch({ command: slideInkCommand(text(item.id), size, stroke) }),
      erase: event => {
        const shapeId = slideInkHit(surface, event);
        if (shapeId) bridge.dispatch({ command: { kind: 'presentation.eraseInk', slideId: text(item.id), shapeId } });
      },
    }));
    slideFreeform.set(surface, mountSlideFreeform(surface, size, editingSignal, () => {
      const kind = drawingTool?.kind;
      return item.id === currentSlide().id && (kind === 'freeform' || kind === 'curve') ? kind : undefined;
    }, (tool, drawing) => {
      configureSlideTool();
      bridge.dispatch({ command: { kind: 'presentation.addShape', slideId: text(item.id), ...drawing,
        name: tool === 'curve' ? local(['曲线', 'Curve']) : local(['自由路径', 'Freeform']) } });
    }));
    mountSlideDrawingTool(surface, size, editingSignal, () => item.id === currentSlide().id ? drawingTool : undefined,
      (tool, bounds, flips) => {
        configureSlideTool();
        if (tool.kind === 'textBox') {
          placeTextBox(bounds, tool.vertical);
          return;
        }
        const geometry = tool.kind === 'preset' ? { kind: 'presentation.addShape', preset: tool.preset }
          : tool.kind === 'connector' ? { kind: 'presentation.addConnector', preset: tool.preset ?? 'straightConnector1', ...flips }
          : tool.kind === 'table' ? { kind: 'presentation.addTable', rows: tool.rows, columns: tool.columns,
            ...(tool.headerScheme ? { headerScheme: tool.headerScheme } : {}) } : undefined;
        if (geometry) bridge.dispatch({ command: { ...geometry, slideId: text(item.id), bounds }, editInsertedTable: tool.kind === 'table' });
      }, () => configureSlideTool());
  }

  function bindTable(node: HTMLElement, surface: HTMLElement, item: Fields, shape: Fields, signal: AbortSignal) {
    const stop = () => { stopSlideTableTool(); syncRibbon() };
    const mount = (tool: SlideTableTool) => mountSlideTableTool(app, node, surface, item, shape, tool, signal,
      stop, mutation => canvas.edit(mutation));
    slideTableToolMounts.set(node, mount);
    if (slideTableTool && slideTableTool.slideId === item.id && slideTableTool.shapeId === shape.id)
      stopTableToolOverlay = mount(slideTableTool.tool);
  }

  function escape(repeat: boolean): boolean {
    if (slideTableTool) {
      stopSlideTableTool();
      syncRibbon();
      return true;
    }
    if (!drawingTool && !slideBrush) return false;
    if (!repeat) {
      const active = currentSlideSurface();
      if (!active || !slideFreeform.get(active)?.removeLast()) configureSlideTool();
    }
    return true;
  }

  return {
    get active() { return Boolean(drawingTool || slideBrush) },
    get drawing() { return drawingTool },
    get brush() { return slideBrush?.kind },
    get continuousBrush() { return slideBrush?.continuous },
    get table() { return slideTableTool },
    mount, bindTable, escape, inkSettings,
    draw: startSlideDrawing, startBrush: startSlideBrush, useBrush: useSlideBrush,
    startTable: startSlideTableTool, stopTable: stopSlideTableTool,
    reset() { configureSlideTool() },
    textBox(vertical: boolean) { configureSlideTool({ kind:'textBox', vertical }) },
  };
}
