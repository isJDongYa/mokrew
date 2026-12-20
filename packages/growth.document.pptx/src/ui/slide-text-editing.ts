import { object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { inlineText, replaceRunText } from '@mokrew/document/ui/document-inline';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { slideGroupTarget, slideParentGroup } from './slide-canvas-controls.js';
import type { createSlideClipboardSelection } from './slide-clipboard-selection.js';
import { editSlideInline, slideAuthoredParagraphs, type SlideInlineDraft, type SlideTextEntry } from './slide-inline-text.js';
import type { SceneBindings } from './slide-scene.js';
import type { createSlideSelection, SlideNativeSelection } from './slide-selection.js';
import { mountSlideTableRange, paintSlideTableRange, slideTableRange } from './slide-table-selection.js';
import { mountSlideTableResize } from './slide-table-resize.js';
import { mountSlideTableTool, type SlideTableTool } from './slide-table-tools.js';
import type { FailedSlideText, SlideTextBoxBounds, SlideTextRange } from './slide-text-drafts.js';
import { confirmSlideTextFit } from './slide-text-fit-confirm.js';
import type { createSlideTextRecovery, SlideTextSource } from './slide-text-recovery.js';

export type SlideTextPlacement = {
  shape: Fields & { id: string };
  slideId: string;
  bounds: SlideTextBoxBounds;
  before: SlideNativeSelection;
  pageChoice: number;
  selectionChoice: number;
  recovery?: FailedSlideText;
};

type Canvas = Pick<Parameters<typeof createSlideClipboardSelection>[0],
  'app' | 'editable' | 'pendingMutation' | 'currentSlide' | 'currentSlideSurface' | 'shapes' | 'cell' | 'cellEnd' |
  'cellEditors' | 'inlineEditors' | 'activeSlideCell' | 'currentSlideInlineEditor'>;

type Host = {
  clipboard: Pick<ReturnType<typeof createSlideClipboardSelection>, 'retainFocus' | 'showChoices' | 'clearCells'>;
  focus: Pick<ReturnType<typeof createSlideSelection>, 'restore' | 'paintText'>;
  recovery: Pick<ReturnType<typeof createSlideTextRecovery>, 'options' | 'forget'>;
  textEditors: Canvas['cellEditors'];
  previews: WeakMap<HTMLElement, { paragraphs: Fields[]; inheritedFormat?: Fields; render(paragraphs: Fields[]): void }>;
  cellFormats: WeakMap<HTMLElement, Fields>;
  tableTools: WeakMap<HTMLElement, (tool: SlideTableTool) => () => void>;
  readonly tableTool?: { slideId: unknown; shapeId: string; tool: SlideTableTool };
  readonly drawing: boolean;
  readonly revision?: number;
  readonly signal?: AbortSignal;
  readonly pageChoice: number;
  readonly selectionChoice: number;
  range: SlideTextRange | undefined;
  placement: SlideTextPlacement | undefined;
  selectText(surface: HTMLElement, range: SlideTextRange, find: () => HTMLElement | null, show?: boolean): void;
  selectShape(node: HTMLElement, cell: string | undefined): void;
  select(ids: string[], surface: Element, cell?: string, end?: string): void;
  activateOverlay(close: () => void): void;
  stopTableTool(): void;
  resume(): void;
  closeTools(): void;
  scheduleRibbon(): void;
  preview(fields: Fields, signal: AbortSignal): Promise<{ document: { revision: number }; content: Fields }>;
  apply(edit: Fields & { command: Fields; slideTextSource?: SlideTextSource; slidePlacementBefore?: SlideNativeSelection }): Promise<void>;
};

type PageText = Pick<SceneBindings, 'cell' | 'table'> & {
  shape(shape: Fields, node: HTMLElement, wordArt: boolean, layout: Parameters<SceneBindings['text']>[1]): void;
};

export function createSlideTextEditing(canvas: Canvas, host: Host) {
  const { app, currentSlide, currentSlideSurface, currentSlideInlineEditor, activeSlideCell } = canvas;
  const { clipboard, focus, recovery } = host;
  let fitTarget: Fields | undefined;
  let review: { slideId: string; shapeId: string; revision: number } | undefined;

  function reviewing(slideId: unknown, shapeId: unknown) {
    return !!review && review.revision === host.revision && review.slideId === slideId && review.shapeId === shapeId;
  }

  function toggleFit(slideId: string, shapeId: string) {
    const revision = host.revision;
    if (revision === undefined) return;
    review = reviewing(slideId, shapeId) ? undefined : { slideId, shapeId, revision };
  }

  async function submitText(command: Fields, slideId: string, shapeId: string, slideTextSource?: SlideTextSource) {
    const { revision, signal } = host;
    const previous = fitTarget;
    if (reviewing(slideId, shapeId) && revision !== undefined && signal) {
      const fields = { view: 'presentation-text-fit', command, revision };
      const plan = await host.preview(fields, signal);
      const selection = await confirmSlideTextFit(app, plan.content, signal, async target =>
        (await host.preview({ ...fields, target }, signal)).content);
      signal.throwIfAborted();
      if (selection.choice === 'cancel') throw new Error(officeLabel(app, ['保留了本次文字草稿。', 'The text draft was retained.']));
      if (plan.document.revision !== revision || selection.plan.revision !== plan.content.revision || host.revision !== revision) {
        throw new Error(officeLabel(app, ['文本框已变化，请重新核对。', 'Review the updated text frame.']));
      }
      fitTarget = selection.choice === 'adjust' ? selection.target : undefined;
      if (selection.choice === 'adjust') command = fitTarget ? { ...command, fitTarget } : obj(selection.plan.combined);
      review = undefined;
    }
    try {
      await host.apply({ slideTextSource, command });
    } catch (error) {
      fitTarget = previous;
      throw error;
    }
  }

  // The page owns temporary DOM. The host resolves live selection and revisions
  // when an event fires, including after a save or a canvas replacement.
  function page(item: Fields, surface: HTMLElement, editingSignal: AbortSignal | undefined, tableTools: boolean): PageText {
    return {
      cell({ shape, node }, { table, td, cellId, tableTextStyle, cellParagraphs, plain, canEditCell, protectedCell, renderCell, change }, editable) {
        host.cellFormats.set(td, tableTextStyle);
        if (editable && item.id === currentSlide().id && canvas.shapes.includes(text(shape.id)) && canvas.cell === cellId)
          td.setAttribute('aria-selected', 'true');
        if (editable) {
          if (canEditCell && !protectedCell) host.previews.set(td, { paragraphs: cellParagraphs, inheritedFormat: tableTextStyle, render: renderCell });
          td.tabIndex = -1;
          const editCell = (initial?: SlideTextEntry) => {
            if (canvas.shapes.length !== 1 || canvas.shapes[0] !== shape.id || canvas.cell !== cellId || canvas.cellEnd) host.selectShape(node, cellId);
            if (!canEditCell) {
              inlineText(td, app.tr('text'), plain, () => {}, undefined, { textBox: td, readOnly: true });
              return;
            }
            const address = { slideId: text(item.id), shapeId: text(shape.id), cellId };
            const ownsRange = () => host.range?.slideId === address.slideId
              && host.range.shapeId === address.shapeId && host.range.cellId === address.cellId;
            const editor = editSlideInline({
              root: td, owner: td, label: app.tr('text'), paragraphs: cellParagraphs, inheritedFormat: tableTextStyle, render: renderCell,
              initial: initial ?? (ownsRange() ? host.range : undefined), signal: host.signal, protectedRuns: protectedCell,
              ...recovery.options(address, cellParagraphs, async (paragraphs, slideTextSource) => {
                const command = change(paragraphs);
                if (command) await host.apply({ slideTextSource, command });
              }),
              select: (range, showToolbar) => host.selectText(surface, { ...address, ...range },
                () => td.matches('[data-slide-inline-editor]') ? td : null, showToolbar),
              retainFocus: target => clipboard.retainFocus(target, td),
              pasteChoices: (mode, change) => clipboard.showChoices(td, mode, change),
              nextCell: backward => {
                const cells = [...table.querySelectorAll<HTMLTableCellElement>('[data-slide-cell]')];
                const next = cells[cells.indexOf(td) + (backward ? -1 : 1)]?.dataset.slideCell;
                if (!next) return undefined;
                return () => app.act(async () => {
                  await canvas.pendingMutation;
                  if (!canvas.editable || currentSlide().id !== item.id) return;
                  const target = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(next) + '"]');
                  const owner = target?.closest<HTMLElement>('[data-slide-shape]');
                  if (target && owner) {
                    host.selectShape(owner, next);
                    canvas.cellEditors.get(target)?.();
                  }
                });
              },
              close: cancelled => {
                canvas.inlineEditors.delete(td);
                host.resume();
                if (!ownsRange()) return;
                host.closeTools();
                if (cancelled) host.range = undefined;
                focus.paintText();
                host.scheduleRibbon();
              },
            });
            if (editor) canvas.inlineEditors.set(td, editor);
          };
          canvas.cellEditors.set(td, editCell);
          td.addEventListener('dblclick', event => {
            event.stopPropagation();
            if (!td.hasAttribute('data-slide-inline-editor')) editCell();
          });
          td.addEventListener('keydown', event => {
            if (event.target !== td || td.hasAttribute('data-slide-inline-editor') || event.isComposing
              || item.id !== currentSlide().id || host.drawing) return;
            if ((event.ctrlKey || event.metaKey) && !event.altKey && event.key.toLowerCase() === 'a') {
              const cells = table.querySelectorAll<HTMLElement>('[data-slide-cell]');
              const first = cells[0], last = cells[cells.length - 1];
              if (!first || !last) return;
              host.select([text(shape.id)], surface, first.dataset.slideCell, first !== last ? last.dataset.slideCell : undefined);
              first.focus({ preventScroll: true });
            } else if (event.ctrlKey || event.metaKey || event.altKey) return;
            else if (event.key === 'Delete' || event.key === 'Backspace') {
              if (canvas.cell !== cellId || canvas.shapes[0] !== shape.id) host.selectShape(node, cellId);
              if (!event.repeat) app.act(clipboard.clearCells);
            } else if (event.key === 'Enter' || event.key === 'F2') editCell();
            else return;
            event.preventDefault();
            event.stopPropagation();
          });
        }
      },
      table({ shape, node }, { table, resize }) {
        if (item.id === currentSlide().id && canvas.shapes.length === 1 && canvas.shapes[0] === shape.id && canvas.cellEnd)
          paintSlideTableRange(table, slideTableRange(shape, canvas.cell, canvas.cellEnd));
        if (!editingSignal || !tableTools) return;
        mountSlideTableRange(table, shape, editingSignal,
          event => item.id === currentSlide().id && !host.drawing && !currentSlideInlineEditor()
            && slideGroupTarget(node, event.altKey) === node, (anchor, end) => {
            if (item.id !== currentSlide().id) return;
            host.select([text(shape.id)], surface, anchor, end);
            activeSlideCell()?.focus({ preventScroll: true });
          });
        const mount = (tool: SlideTableTool) => mountSlideTableTool(app, node, surface, item, shape, tool, editingSignal, host.stopTableTool, mutation => host.apply({ command: mutation }));
        host.tableTools.set(node, mount);
        const activeTool = host.tableTool;
        if (activeTool && activeTool.slideId === item.id && activeTool.shapeId === shape.id)
          host.activateOverlay(mount(activeTool.tool));
        mountSlideTableResize(app, node, table, surface, item, shape, editingSignal,
          () => item.id !== currentSlide().id || Boolean(host.drawing || currentSlideInlineEditor()), () => {
            if (item.id === currentSlide().id && !canvas.shapes.includes(text(shape.id))) host.select([text(shape.id)], surface);
          }, resize, mutation => host.apply({ command: mutation }));
      },
      shape(shape, node, wordArt, layout) {
        const { textBox, paragraphs, canEditText, shapeText, protectedText, inlineParagraphs, textCommand, renderShapeText } = layout;
        const placement = shape === host.placement?.shape ? host.placement : undefined;
        if (canEditText && !protectedText) host.previews.set(node, { paragraphs: inlineParagraphs, render: renderShapeText });
        if (canEditText && typeof item.id === 'string' && typeof shape.id === 'string') {
          const slideId = item.id, shapeId = shape.id;
          node.tabIndex = 0;
          node.dataset.inlineEditable = '';
          node.dataset.slideShape = shape.id;
          const stillPlacedHere = () => placement && canvas.editable && surface.isConnected && surface === currentSlideSurface()
            && host.pageChoice === placement.pageChoice && host.selectionChoice === placement.selectionChoice;
          const commit = async (edited: Fields[], slideTextSource?: SlideTextSource) => {
            if (placement) {
              try {
                await host.apply({ slidePlacementBefore: placement.before, command: {
                  kind: 'presentation.addTextShape', slideId, bounds: placement.bounds, paragraphs: slideAuthoredParagraphs(edited),
                  ...(obj(obj(placement.shape.textBody).properties).vertical==='east-asian-vertical'?{vertical:'east-asian-vertical'}:{}),
                } });
              } catch (error) {
                if (stillPlacedHere()) focus.restore(placement.before);
                throw error;
              }
              return;
            }
            const command = textCommand(edited, slideId, shapeId);
            if (command) await submitText(command, slideId, shapeId, slideTextSource);
          };
          const select = ({ start, end }: { start: number; end: number }, showToolbar = true) => host.selectText(surface,
            { slideId, shapeId, start, end }, () => node.querySelector<HTMLElement>('[data-slide-inline-editor], .document-inline-input'), showToolbar);
          const close = (cancelled: boolean) => {
            canvas.inlineEditors.delete(textBox);
            if (placement && host.placement === placement) {
              const committed = textBox.hasAttribute('data-slide-text-committing');
              const restore = stillPlacedHere() && !committed;
              const refocus = restore && (cancelled || node.contains(node.ownerDocument.activeElement));
              host.placement = undefined;
              node.remove();
              if (!committed && !cancelled && placement.recovery) recovery.forget(placement.recovery);
              if (restore) focus.restore(placement.before);
              if (refocus) {
                const prior = canvas.shapes.at(-1);
                const target = prior ? surface.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(prior) + '"]') : undefined;
                (target ?? surface).focus({ preventScroll: true });
              }
              host.scheduleRibbon();
            }
            host.resume();
            host.closeTools();
            if (cancelled && host.range?.slideId === slideId && host.range.shapeId === shapeId) host.range = undefined;
            focus.paintText();
          };
          const edit = (range?: SlideTextEntry) => {
            const initial = range ?? (host.range?.slideId === slideId && host.range.shapeId === shapeId ? host.range : undefined);
            if (wordArt) {
              inlineText(node, app.tr('text'), shapeText, value => app.act(() => commit(value.split('\n').map((line, index) => ({
                ...paragraphs[index], runs: replaceRunText(list(paragraphs[index]?.runs), line),
              })))), initial, {
                readOnly: protectedText,
                select: (start, end) => select({ start, end }),
                close,
              });
              return;
            }
            const editor = editSlideInline({
              root: textBox, owner: node, label: app.tr('text'), paragraphs: inlineParagraphs,
              initial, render: renderShapeText, ...recovery.options({ slideId, shapeId }, inlineParagraphs, commit, placement?.bounds),
              ...(placement ? { shouldCommit: ({ paragraphs }: SlideInlineDraft) => paragraphs.some(paragraph =>
                list(paragraph.runs).some(run => text(run.text).trim())) } : {}),
              select, close, signal: placement ? editingSignal : host.signal, protectedRuns: protectedText,
              retainFocus: target => clipboard.retainFocus(target, textBox),
              pasteChoices: (mode, change) => clipboard.showChoices(textBox, mode, change),
            });
            if (editor) canvas.inlineEditors.set(textBox, editor);
          };
          host.textEditors.set(node, edit);
          if (placement) {
            node.dataset.slideTextPlacement = '';
            node.classList.add('office-active-object');
          } else {
            node.addEventListener('dblclick', event => {
              if (event.target instanceof Element && event.target.closest('button, a, textarea, [data-slide-text-protected], [data-slide-inline-editor]')) return;
              event.stopPropagation();
              if (slideParentGroup(node) && (canvas.shapes.length !== 1 || canvas.shapes[0] !== shapeId)) return;
              edit();
            });
            node.addEventListener('keydown', event => {
              if (event.target !== node || event.isComposing || host.drawing) return;
              const startsTyping = !protectedText && !shapeText && !event.ctrlKey && !event.metaKey && !event.altKey
                && Array.from(event.key).length === 1;
              if (event.key !== 'F2' && event.key !== 'Enter' && !startsTyping) return;
              event.preventDefault();
              event.stopPropagation();
              if (canvas.shapes.length !== 1 || canvas.shapes[0] !== shapeId) host.selectShape(node, undefined);
              edit(startsTyping ? { start: 0, end: 0, insert: event.key } : undefined);
            });
          }
        }
      },
    };
  }

  return {
    page, reviewing, toggleFit,
    request(view: unknown) {
      return fitTarget && ['workbench', 'presentation-frame-text', 'presentation-frame-resize'].includes(String(view))
        ? { target: fitTarget } : {};
    },
    printTarget: () => fitTarget && { ...fitTarget, purpose: 'print' },
  };
}
