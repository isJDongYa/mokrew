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
import type { WordTools, WordRibbonCommand } from './word-tools.js';
import { type WordFieldRequest } from './word-field-controller.js';
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { wordReading } from './word-reading.js';
import { wordContextMenu, type WordQuickSelection } from './word-context-menu.js';
import { wordPasteFormats, createWordCopySelection } from './word-clipboard.js';
import { isWordTextEditable, wordRangePermission, wordSimilarText, wordRangeAllowed, wordRunFormatting, wordSelectionFormatBar, type WordFormatRange } from './word-format-controls.js';
import { wordFormatSample } from './word-format-painter.js';
import { wordPaperPoint } from './word-paper-input.js';
import { wordCell, wordCellRange, wordTableCells } from './word-table-selection.js';
import { wordTableSelectionToolbar } from './word-table-tools.js';
import { wordVmlResize } from './word-vml-shape.js';
import { defaultWordPaste } from './word-paste-options.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import { omitUndefined, optionalField, itemAt, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { officeLabel, officeLinkTarget, type Caption } from '@mokrew/workbench/ui/values';
import { cursor, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import { bindWordGestures } from './word-paper-gestures.js';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import type { WordWorkbench } from './word-workbench.js';
import type { createWordPageEditor } from './word-page-editor.js';
import type { createWordEquationEditor } from './word-equation-editor.js';
import type { createWordComments } from './word-comments.js';
import type { WordTablePen, wordTableBorderPreview } from './word-table-border-panel.js';

export type WordInteractionHost = {
  wordView: WordWorkbench;
  restoreFile(): () => void;
  menuCommands(): import('./word-native-menu.js').WordMenuEntry[];
  reading: HTMLElement;
  navigation: HTMLElement;
  properties: HTMLElement;
  pen: WordTablePen;
  readonly previewBorder: ReturnType<typeof wordTableBorderPreview>;
  readonly signal: AbortSignal | undefined;
  statusAnchor: HTMLElement;
  readonly comments: ReturnType<typeof createWordComments>;
  readonly equations: ReturnType<typeof createWordEquationEditor>;
  readonly pageEditor: ReturnType<typeof createWordPageEditor>;
  readonly cropping: boolean;
  crop(id: string, ratio?: number): void;
  closeStory(): void;
  openProperties(): void;
  reference(target: Element, separated?: boolean): MenuAction | undefined;
  settleFields(command: WordFieldRequest): Promise<WordDocumentEditCommand>;
  resource(id: string): Promise<{ mime: string; base64: string }>;
};

export function createWordSelectionCommands(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>, ops: WordInteractionHost) {
  const { app, ribbon, host, wordTarget, wordSurface, wordEditable, documentRoot } = context;
  const { wordNodes, wordControlParagraphs, wordTextBoxParagraphs } = context.paragraphs;
  const { wordView } = ops;
  const { tools } = wordView;
  const local = (caption: Caption) => officeLabel(app, caption);
  const { editWordTextBox } = bindWordGestures(context, wordEditing, ops, showWordFormatBar);

  const wordCollectedStatus = element('button','office-status-action word-collected-status');
  wordCollectedStatus.hidden = true;
  ops.statusAnchor.before(wordCollectedStatus);
  const copySelection = createWordCopySelection(app, documentRoot, { edit: editCollectedWordRanges,
    locked: ranges=>{
      const word=context.model;
      const protection=obj(obj(word.settings).documentProtection);
      if (!protection.enforcement) return 0;
      const allowed=wordRangePermission(word);
      return ranges.filter(range=>{
        const start=wordPaperPoint(documentRoot,range.startContainer,range.startOffset);
        const end=wordPaperPoint(documentRoot,range.endContainer,range.endOffset);
        return !start || start.paragraphId!==end?.paragraphId || !allowed?.(start.paragraphId,start.offset,end.offset);
      }).length;
    },
    notify: description=>{
      wordCollectedStatus.textContent=description;
      wordCollectedStatus.hidden=!description;
      const button=ribbon.querySelector<HTMLElement>('[data-word-collected]');
      if (button) {
        button.dataset.wordCollected=description;
        button.title=description || button.getAttribute('aria-label') || '';
      }
    },
  });
  wordCollectedStatus.addEventListener('mousedown', event=>event.preventDefault());
  wordCollectedStatus.addEventListener('click', ()=>copySelection.open(wordCollectedStatus));

  function selectWordScope(scope:'paragraph'|'body'|'all'|'similar') {
    context.formatBar?.();
    copySelection.clear();
    if (scope === 'paragraph') {
      const block = wordTarget.paragraph;
      if (block) context.place(wordParagraphSelection(text(block.id),0,text(block.text).length),true);
      return;
    }
    const paragraphs: Fields[] = [];
    const visit = (blocks:Fields[]) => {
      for (const block of blocks) {
        if (block.type === 'paragraph') paragraphs.push(block);
        else if (block.type === 'table') for (const row of list(block.rows)) for (const cell of list(row.cells)) visit(list(cell.blocks));
      }
    };
    const target=wordTarget.paragraph;
    const owner=text(target?.id), box=wordTextBoxParagraphs.get(owner);
    if (scope==='all' && wordTarget.table && wordTarget.cell) {
      const cells=wordTableCells(documentRoot,text(wordTarget.table.id));
      if (cells.length && (!wordTarget.cellRange || cells.some(cell=>!cell.hasAttribute('data-word-cell-selected')))) {
        const first=itemAt(cells, 0), range=wordCellRange(first,cells.at(-1),true);
        if (range) context.selection.selectWordCells(first,range);
        return;
      }
    }
    if (scope==='all' || scope==='similar') {
      if (box) {
        // Linked frames share the drawing ID of their source story. Repeated
        // Select All stays in that story, including overflow into the next frame.
        for (const [id,item] of [...wordTextBoxParagraphs].sort((a,b)=>a[1].index-b[1].index)) {
          const paragraph=wordNodes.get(id);
          if (item.drawingId===box.drawingId && paragraph) paragraphs.push(paragraph);
        }
      } else if (scope==='similar' && wordTarget.cell && !wordTarget.cellRange) visit(list(wordTarget.cell.blocks));
    }
    if (!paragraphs.length) visit(list(context.model.blocks));
    if (scope==='similar' && target) {
      const from=wordTarget.start??0;
      const matches=wordSimilarText(target,from,wordTarget.end??from,paragraphs);
      const focus=matches.findIndex(hit=>hit.id===owner && hit.start<=from && hit.end>=from);
      const collected=matches.map((hit,i)=>({...wordParagraphSelection(hit.id,hit.start,hit.end),active:i===Math.max(0,focus)}));
      const active=collected.find(item=>item.active);
      if(active)context.place({...active,collected},true);
      return;
    }
    const first = paragraphs[0], last = paragraphs.at(-1);
    if (first && last) context.place({ start:{paragraphId:text(first.id),offset:0},
      end:{paragraphId:text(last.id),offset:text(last.text).length} },true);
  }

  function collectedWordTarget(ranges:readonly Range[],additive=false) {
    const word=context.model;
    const protection=obj(obj(word.settings).documentProtection);
    if (!ranges.length || !wordEditable() || word.trackChanges===true ||
        additive && protection.enforcement && (protection.edit!=='readOnly' || protection.formatting)) return;
    const parts: WordFormatRange[] = [];
    for (const range of ranges) {
      const start = wordPaperPoint(documentRoot, range.startContainer, range.startOffset);
      const end = wordPaperPoint(documentRoot, range.endContainer, range.endOffset);
      if (!start || start.paragraphId !== end?.paragraphId || start.offset >= end.offset
        || wordEditing.clipboard.localPaste({ start, end })) return;
      const paragraph = wordNodes.get(start.paragraphId);
      if (!paragraph || !isWordTextEditable(list(paragraph.runs))) return;
      parts.push({ paragraph, start: start.offset, end: end.offset });
    }
    if (!wordRangeAllowed(word,parts)) return;
    const collected=parts.map((part,index)=>({
      ...wordParagraphSelection(text(part.paragraph?.id),part.start,part.end),
      backward:copySelection.backward(itemAt(ranges, index)),active:copySelection.active(itemAt(ranges, index)),
    }));
    const captured={...(collected.find(item=>item.active)??itemAt(collected, 0)),collected,additive};
    return {parts,captured};
  }
  function activeWordRanges() {
    const ranges=copySelection.formattingRanges();
    return ranges && collectedWordTarget(ranges,true);
  }
  function editCollectedWordRanges(ranges: readonly Range[], action: 'delete' | 'bold' | 'italic' | 'font' | 'replace', value?:string): (() => Promise<void>) | undefined {
    const word = context.model;
    const protection = obj(obj(word.settings).documentProtection);
    const guarded = protection.enforcement === true;
    if (!ranges.length || !context.document || !wordEditable() || word.trackChanges === true ||
      guarded && (protection.edit !== 'readOnly' || action !== 'delete' && action!=='replace' && protection.formatting)) return;
    const revision = context.document.revision;
    const target=collectedWordTarget(ranges);
    if (!target) return;
    const {parts,captured}=target;
    const first=itemAt(parts, 0);
    const id=text(first.paragraph?.id);
    const replacement=action==='replace'?value??'':'';
    const command = action==='font' ? wordRunFormatting(parts).patch(optionalField('fontFamily',value))
      : action !== 'delete' && action!=='replace' ? wordRunFormatting(parts).toggle(action)
      : guarded ? { kind:'document.batch' as const,commands:[...parts].reverse().map<WordDocumentEditCommand>(({paragraph,start,end})=>({
        kind:'word.editTextSelection',paragraphId:text(paragraph?.id),startOffset:start,endOffset:end,text:replacement,
      })) }
      : { kind: 'word.replaceFoundRanges' as const, replacement, ranges: parts.map(({ paragraph, start, end }) => ({
        paragraphId: text(paragraph?.id), startOffset: start, endOffset: end, expected: text(paragraph?.text).slice(start, end),
      })) };
    if (!command || command.kind==='word.setTypingFormat') return;
    return async () => {
      if (!wordEditable() || context.lifetime.aborted || context.document?.revision !== revision) return;
      const at=first.start+replacement.length;
      const after = action === 'delete'||action==='replace' ? wordParagraphSelection(id,at,at) : captured;
      await context.write({ command }, { before: captured, after });
    };
  }
  const readerVoice=wordReading(context.lifetime,()=>app.alert(
    local(['本机没有可用的离线朗读声音。','No offline voice is available on this device.'])));

  async function prepareWordQuickAction(selection: WordQuickSelection): Promise<boolean> {
    await context.commitInline();
    return !context.lifetime.aborted && wordEditable() && selection.parts.every(({ paragraph }) =>
      wordNodes.get(text(paragraph?.id))?.text === paragraph?.text);
  }

  function wordQuickTools(selection: WordQuickSelection, reopen = false): WordTools {
    return new OfficeTools<WordRibbonCommand>(app, async native => {
      if (!await prepareWordQuickAction(selection)) return;
      const range = selection.range;
      wordEditing.edits.selection = range;
      try {
        if (native.kind === 'word.setTypingFormat' || native.kind === 'word.insertLineBreak') await tools.dispatch(native);
        else await context.write({ command: native }, { before: range, after: range });
        if (reopen) showWordFormatBar();
      } finally {
        if (wordEditing.edits.selection === range) wordEditing.edits.selection = undefined;
      }
    });
  }

  function selectionPainter(selection: WordQuickSelection,persistent=false) {
    if (obj(obj(context.model.settings).documentProtection).enforcement === true) return;
    const part = selection.parts[0];
    const sample = part?.paragraph && wordFormatSample(part.paragraph,part.start,part.end);
    if (sample) return () => app.act(async () => {
      if (persistent && wordEditing.painter.current?.persistent && !wordEditing.painter.current.marker) { wordEditing.painter.set(); return }
      if (!await prepareWordQuickAction(selection)) return;
      app.popups.closeAll();
      documentRoot.focus({ preventScroll: true });
      wordEditing.painter.set({ ...sample, persistent });
    });
    return undefined;
  }

  function wordQuickFormatToolbar(selected: WordQuickSelection, word: Fields): HTMLElement | undefined {
    const clipboard = wordEditing.clipboard.selection(selected.range);
    const write = (operation: () => Promise<void>) => app.act(async () => {
      context.formatBar?.();
      if (await prepareWordQuickAction(selected)) await operation();
    });
    const joined=activeWordRanges();
    const formatted=joined ? {...selected,range:joined.captured,parts:joined.parts} : selected;
    return wordSelectionFormatBar(wordQuickTools(formatted, true), formatted.parts, word, {
      ribbon:tools, ...optionalField('typography', wordView.wordTypography), previewFont:context.selection.preview.previewWordFont,
      previewColor:context.selection.preview.previewWordColor, hold:context.selection.preview.holdWordColorTarget,
      copy:() => app.act(() => wordEditing.clipboard.copy(selected.plain, selected.html, selected.range)),
      ...optionalField('cut', clipboard && (() => write(() => wordEditing.clipboard.cut(clipboard,selected,selected.range)))),
      ...optionalField('paste', clipboard && (() => write(() => wordEditing.clipboard.paste(defaultWordPaste(app),undefined,clipboard,selected.range)))),
      options:anchor => app.act(() => wordEditing.clipboard.special(anchor,true,selected)),
      ...optionalField('available', clipboard && wordPasteFormats(!wordEditing.clipboard.localPaste(selected.range)).then(value=>value?.any)), ...optionalField('paint', selectionPainter(selected)),
    });
  }

  function showWordFormatBar(event?: MouseEvent): void {
    context.formatBar?.();
    if (wordTarget.cellRange || ops.cropping || wordEditing.painter.current) return;
    const word = context.model;
    const protection = obj(obj(word.settings).documentProtection);
    if (protection.enforcement===true && protection.edit!=='readOnly') return;
    const selected = wordSurface.read('selection', event);
    if (selected && !wordRangeAllowed(word,selected.parts)) return;
    if (!selected?.plain.trim() || !selected.anchor()) return;
    const toolbar = wordQuickFormatToolbar(selected, word);
    if (!toolbar) return;
    const hover = new AbortController();
    let timer = 0;
    const hold = () => {
      window.clearTimeout(timer);
      timer = 0;
    };
    const dismiss = app.popups.toolbar(selected.anchor, toolbar, () => {
      hover.abort();
      hold();
      context.formatBar = undefined;
    });
    if (hover.signal.aborted) return;
    context.formatBar = dismiss;
    // Release this document's temporary selection toolbar before the document
    // hint listener handles the first pointer or keyboard entry on the ribbon.
    ribbon.addEventListener('pointerover', dismiss, { capture: true, signal: hover.signal });
    ribbon.addEventListener('focusin', dismiss, { capture: true, signal: hover.signal });
    toolbar.addEventListener('pointerenter', hold, { signal: hover.signal });
    documentRoot.addEventListener('scroll', () => {
      if (!selected.anchor()) dismiss();
    }, { passive: true, signal: hover.signal });
    window.addEventListener('pointermove', pointer => {
      if (pointer.pointerType !== 'mouse') return;
      const anchor = selected.anchor();
      if (!anchor) { dismiss(); return }
      const bounds = toolbar.getBoundingClientRect();
      const near = pointer.clientX >= Math.min(anchor.left, bounds.left) - 12 && pointer.clientX <= Math.max(anchor.right, bounds.right) + 12
        && pointer.clientY >= Math.min(anchor.top, bounds.top) - 12 && pointer.clientY <= Math.max(anchor.bottom, bounds.bottom) + 12;
      const overToolbar = pointer.target instanceof Node && toolbar.contains(pointer.target);
      if (near || overToolbar || toolbar.contains(window.document.activeElement)) hold();
      else if (!timer) timer = window.setTimeout(() => {
        timer = 0;
        if (!toolbar.matches(':hover') && !toolbar.contains(window.document.activeElement)) dismiss();
      }, 750);
    }, { capture: true, passive: true, signal: hover.signal });
  }

  function wordTableMenuToolbar(target: Element): HTMLElement | undefined {
    if (!wordEditable() || !wordTarget.table || !wordTarget.cell) return;
    const word=context.model;
    if (word.trackChanges===true || obj(obj(word.settings).documentProtection).enforcement===true) return;
    const cell=wordCell(target);
    if (!cell || cell.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable!==wordTarget.table.id) return;
    const selection = !wordTarget.cellRange && wordSurface.read();
    const paragraphs = new Set(list(wordTarget.cell.blocks).filter(block=>block.type==='paragraph').map(block=>block.id));
    if (selection && selection.plain.trim() && selection.parts.every(part=>paragraphs.has(part.paragraph?.id))
      && wordRangeAllowed(word, selection.parts)) {
      const textBar = wordQuickFormatToolbar(selection, word);
      if (textBar) {
        textBar.style.position = 'static';
        return textBar;
      }
    }
    const cellRange=wordTarget.cellRange ?? wordCellRange(cell,cell,true);
    const toolbar=wordTableSelectionToolbar(tools,omitUndefined({...wordTarget,cellRange}),word,ops.previewBorder,ops.pen);
    if (toolbar) toolbar.style.position='static';
    return toolbar;
  }

  function wordContextActions(event: MouseEvent, target: Element): MenuAction[] {
    if (!wordEditable()) return [];
    const activeDrawing = context.selection.wordFloatingObjectsAt(event.clientX, event.clientY).find(object => object.hasAttribute('data-selected'));
    if (activeDrawing) target = activeDrawing;
    const vmlShape = target.closest('[data-word-vml-shape]');
    if (vmlShape) {
      const revision = context.document?.revision;
      const resize = wordVmlResize(vmlShape,tools,host,()=>context.document?.revision===revision && wordEditable());
      const word = context.model;
      if (resize) return [{ label:local(['图形大小与旋转…','Shape size and rotation…']), icon:'scaling',
        disabled:obj(obj(word.settings).documentProtection).enforcement===true || word.trackChanges===true,
        run:resize }];
    }
    const nextDrawing = context.selection.nextWordFloatingObject(event.clientX, event.clientY);
    const picture = target.closest<HTMLElement>('[data-word-picture]');
    const selection = picture ? undefined : wordSurface.read('context', event);
    if (picture) window.getSelection()?.removeAllRanges();
    const range = selection?.range;
    const retained = range && range.start.paragraphId === range.end.paragraphId ? { start: range.start.offset, end: range.end.offset } : undefined;
    const cells = target.closest('[data-word-cell-selected]') ? wordTarget.cellRange : undefined;
    context.selection.selectWord(target, retained ? undefined : window.getSelection(), retained, cells);
    return wordContextMenu(event, target, {
      graphics: context.graphics, menuCommands: ops.menuCommands,
      view: wordView, root: documentRoot, word: context.model, current: wordTarget,
      nodes: wordNodes, controlParagraphs: wordControlParagraphs, ...optionalField('selection', selection),
      revision: () => context.document?.revision, editable: wordEditable, selectionTools: wordQuickTools,
      apply: (command, retained) => context.write({ command }, retained && { before: retained, after: retained }),
      updateContents: async command => context.write({ command: await ops.settleFields(command) }),
      text: {
        clipboardTarget: wordEditing.clipboard.selection, localPaste: wordEditing.clipboard.localPaste,
        restore: range => context.place(range, false), copy: wordEditing.clipboard.copy, cut: wordEditing.clipboard.cut,
        prepare: prepareWordQuickAction, paste: wordEditing.clipboard.paste,
        special: (selected, point) => wordEditing.clipboard.special(documentRoot, false, selected, point),
        painter: selectionPainter, persistent: () => !!wordEditing.painter.current?.persistent && !wordEditing.painter.current.marker,
        reading: readerVoice, restoreFile: ops.restoreFile,
        followLink: followWordLink, paragraph: wordSurface.bodyParagraph, proofing: wordEditing.proofing,
      },
      picture: {
        drawings: context.pictures, crop: ops.crop, select: context.selection.selectWord,
        ...optionalField('next', nextDrawing ? () => context.selection.selectWordFloatingObject(nextDrawing) : undefined),
        resource: ops.resource,
        properties: ops.openProperties,
      },
    });
  }

  function focusMissingReference(field:HTMLElement):void {
    if (!field.isConnected) return;
    documentRoot.focus({preventScroll:true});
    const range=new Range();
    range.selectNodeContents(field);
    const selection=window.getSelection();
    selection?.removeAllRanges();
    selection?.addRange(range);
    context.selection.selectWord(field,selection);
  }
  function followWordLink(link: HTMLAnchorElement): void {
    const bookmark = link.dataset.wordBookmarkRef;
    if (bookmark) wordView.openWordBookmark?.(bookmark);
    else if (officeLinkTarget(link.href)) window.open(link.href, '_blank', 'noopener,noreferrer');
  }

  function openMenu(event: MouseEvent, target: Element) {
    if (target.closest('input,select,button,textarea:not(.document-inline-input)')) return;
    const actions = wordContextActions(event, target);
    const reference = ops.reference(target, actions.length > 0);
    const source = target.closest<HTMLElement>('[data-word-auto-text-field]');
    const fieldId = source?.dataset.wordAutoTextField;
    const field = wordEditable() && context.model.trackChanges !== true && fieldId
      ? list(context.model.fields).find(item => item.id === fieldId) : undefined;
    const choices = fieldId ? list(obj(field?.interactive).options) : [];
    const names = new Map<string,number>();
    for (const item of choices) names.set(text(item.name), (names.get(text(item.name)) ?? 0) + 1);
    if (!actions.length && !reference && !choices.length) return;
    event.preventDefault();
    app.popups.menu(cursor(event), [
      ...actions,
      ...(reference ? [reference] : []),
      ...choices.map(choice => ({ label: names.get(text(choice.name)) === 1 ? text(choice.name)
        : text(choice.name) + ' · ' + (text(choice.category) || text(choice.id)),
        run: () => app.act(() => tools.dispatch({ kind: 'word.selectAutoTextFieldEntry', fieldId:text(fieldId), entryId: text(choice.id) })), })),
    ], { word: true, ...optionalField('toolbar', wordTableMenuToolbar(target)) });
  }

  function openKeyboardMenu(point: { clientX: number; clientY: number }, target: Element) {
    if (!target.isConnected || !wordEditable()) return;
    const event = new MouseEvent('contextmenu', { ...point, button: 2 });
    const items = wordContextActions(event, target);
    if (items.length) app.popups.menu(new DOMRect(point.clientX, point.clientY, 0, 0), items,
      { word: true, preserveFocus: true, ...optionalField('toolbar', wordTableMenuToolbar(target)) });
  }

  return {
    stopReading: readerVoice.stop, selectWordScope, copySelection, activeWordRanges, collectedWordTarget, prepareWordQuickAction, wordQuickTools, showWordFormatBar, focusMissingReference,
    followWordLink, editWordTextBox, openMenu, openKeyboardMenu,
  };
}
