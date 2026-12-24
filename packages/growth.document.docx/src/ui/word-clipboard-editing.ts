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
import type { WordCommand, WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { createWordTyping } from './word-typing.js';
import { optionalField, isObject, object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import type { WordEditingContext } from './word-editing.js';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordClipboardStyle } from '@mokrew/docx-shared/clipboard-paste';
import { normalizeNewlines, readOfficeClipboard, type OfficeClipboardData, type OfficePasteMode } from '@mokrew/document/ui/office-clipboard';
import { plainWordSelection } from './word-reading-tools.js';
import { type WordQuickSelection, type WordClipboardTarget } from './word-context-menu.js';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import { captureWordCopy, clearWordCopies, wordCopyHistory, rememberWordFragment, wordClipboardEvent, wordClipboardMarkup } from './word-clipboard.js';
import { isFormatOnlyControl, wordTextControlEdit } from './word-control-design.js';
import { wordRangePermission } from './word-format-controls.js';
import { wordPaperSelection, type WordHistorySelection } from './word-paper-input.js';
import { wordTableClipboard, wordWholeTableSelected } from './word-table-selection.js';
import { wordSourceOffset } from './word/render/word-paragraph-flow.js';
import { createWordPastePlan } from './word-paste-plan.js';
import { defaultWordPaste, openWordPasteMenu, showWordPasteResult } from './word-paste-options.js';
import { wordClipboardText, wordBodySiblings, wordParagraphSelection } from './word-paragraphs.js';

export function createWordClipboard(context: WordEditingContext, typing: ReturnType<typeof createWordTyping>) {
  const { app, tab, host, lifetime, documentRoot, wordSurface, wordTarget, wordEditable, currentWordRange } = context;
  const { wordNodes, wordControlParagraphs, wordTextBoxParagraphs, wordPageStoryParagraphs, wordNoteParagraphs } = context.paragraphs;
  const local = (caption: Caption) => officeLabel(app, caption);
  let closeWordPasteResult: (() => void) | undefined;

  window.document.addEventListener('copy', event => {
    if (context.document?.format !== 'docx' || wordIndependentClipboardTarget(event.target)) return;
    if (!event.clipboardData) return;
    if (wordTarget.table && wordTarget.cellRange && event.target instanceof Node && documentRoot.contains(event.target)) {
      const cells = wordTableClipboard(documentRoot, wordTarget.table, wordTarget.cellRange);
      if (cells) {
        event.clipboardData.setData('text/plain', cells.plain);
        event.clipboardData.setData('text/html', cells.html);
        captureWordCopy(tab.workspaceId, cells)();
        event.preventDefault();
        return;
      }
    }
    const selected = plainWordSelection(documentRoot, window.getSelection());
    if (!selected) return;
    event.clipboardData.setData('text/plain', selected);
    let html = wordClipboardMarkup(window.getSelection(), wordNodes);
    if (html) {
      // Non-editable hyperlink and image runs may be endpoints of a copy.
      const live=window.getSelection(), dom=live?.rangeCount?live.getRangeAt(0):undefined;
      const boundary=(node:Node,offset:number)=>{
        const p=(node instanceof Element?node:node.parentElement)?.closest<HTMLElement>('p[data-paragraph]');
        if(p?.dataset.paragraph&&documentRoot.contains(p))return {paragraphId:p.dataset.paragraph,offset:wordSourceOffset(p,{node,offset})};
        return undefined;
      };
      const start=dom&&boundary(dom.startContainer,dom.startOffset),end=dom&&boundary(dom.endContainer,dom.endOffset);
      const range=start&&end?{start,end}:wordPaperSelection(documentRoot);
      html = wordTransferHtml(html, range);
      event.clipboardData.setData('text/html', html);
    }
    captureWordCopy(tab.workspaceId, { plain: selected, html })();
    event.preventDefault();
  }, { signal: lifetime });
  function wordIndependentClipboardTarget(target: EventTarget | null): boolean {
    if (!(target instanceof Element)) return false;
    const control = target.closest('input,textarea,[contenteditable]');
    return Boolean(control && control !== documentRoot
      && !(documentRoot.contains(control) && control.matches('[data-word-paper-text]')));
  }

  function wordClipboardStyles(word = context.model): WordClipboardStyle[] {
    return list(obj(word.styleSheet).styles).filter((item):item is WordClipboardStyle =>
      typeof item.id === 'string' && typeof item.name === 'string' && typeof item.type === 'string'
      && (item.runFormat===undefined || isObject(item.runFormat))
      && (item.paragraphFormat===undefined || isObject(item.paragraphFormat)));
  }
  function wordClipboardSelection(range: WordHistorySelection | undefined = wordTarget.revisionRange &&
    { ...wordTarget.revisionRange, ...optionalField('backward', wordTarget.backward) }): WordClipboardTarget | undefined {
    if (!wordEditable() || context.model.trackChanges === true) return;
    if (range && range.start.paragraphId !== range.end.paragraphId) {
      if (obj(obj(context.model.settings).documentProtection).enforcement === true) return;
      const { start, end } = range;
      const siblings = wordBodySiblings(list(context.model.blocks), start.paragraphId);
      const first = siblings?.findIndex(item => item.id === start.paragraphId) ?? -1;
      const last = siblings?.findIndex(item => item.id === end.paragraphId) ?? -1;
      if (!siblings || first < 0 || last <= first) return;
      const paragraphs = siblings.slice(first, last + 1);
      if (paragraphs.some(item => item.type !== 'paragraph' || item.parentContentControlId ||
          wordControlParagraphs.has(text(item.id)) || !wordClipboardText(item))) return;
      const joins: WordCommand<'word.editTextSelection' | 'word.joinParagraphs'>[] = [];
      for (const item of paragraphs.slice(1)) {
        const id = text(item.id);
        const to = id === end.paragraphId ? end.offset : text(item.text).length;
        if (to) joins.push({ kind: 'word.editTextSelection', paragraphId: id, startOffset: 0, endOffset: to, text: '' });
        joins.push({ kind: 'word.joinParagraphs', paragraphId: start.paragraphId, nextParagraphId: id });
      }
      return { paragraphId: start.paragraphId, startOffset: start.offset, endOffset: text(paragraphs[0]?.text).length, range, joins,
        plain: paragraphs.map(p => text(p.text).slice(p.id === start.paragraphId ? start.offset : 0,
          p.id === end.paragraphId ? end.offset : undefined)).join('\n') };
    }
    const paragraphId = range?.start.paragraphId ?? text(wordTarget.paragraph?.id);
    const control = wordControlParagraphs.get(paragraphId);
    if (control && isFormatOnlyControl(control)) return;
    const block = wordNodes.get(paragraphId) ?? wordTarget.paragraph;
    if (!paragraphId || !wordClipboardText(block) && !wordPageStoryParagraphs.has(paragraphId) && !wordControlParagraphs.has(paragraphId)
      && !wordNoteParagraphs.has(paragraphId) && !wordTextBoxParagraphs.has(paragraphId)) return;
    const startOffset=range?.start.offset ?? wordTarget.start ?? 0;
    const endOffset=range?.end.offset ?? wordTarget.end ?? text(block?.text).length;
    if (wordRangePermission(context.model)?.(paragraphId,startOffset,endOffset)===false) return;
    // A single paragraph still has an anchor and a focus. Keep their
    // direction for undo before asynchronous clipboard reads can move focus.
    return { paragraphId, startOffset, endOffset, ...optionalField('range', range ?? (wordTarget.backward
      ? { ...wordParagraphSelection(paragraphId,startOffset,endOffset), backward:true } : undefined)) };
  }

  async function pasteWord(mode: OfficePasteMode, clipboard?: OfficeClipboardData, selected: WordClipboardTarget | undefined = wordClipboardSelection(),
    before?: WordHistorySelection): Promise<void> {
    if (!selected) return;
    const revision = context.document?.revision, sourceId = context.document?.id;
    let source = clipboard ?? await readOfficeClipboard(mode);
    if (lifetime.aborted || !wordEditable() || context.document?.id !== sourceId || revision !== context.document?.revision) return;
    const localRange = wordParagraphSelection(selected.paragraphId, selected.startOffset, selected.endOffset);
    if (tableMove && mode !== 'plain' && source.html?.includes('data-mokrew-word-move="' + tableMove.key + '"')) {
      const cut = tableMove;
      if (sourceId !== cut.id || revision !== cut.revision) {
        cancelTableMove();
        throw new Error(local(['文稿已更改，请重新剪切整表。', 'The document changed. Cut the table again.']));
      }
      const paragraph = list(context.model.blocks).find(b => b.type === 'paragraph' && b.id === localRange.start.paragraphId);
      if (!paragraph || selected.joins || selected.startOffset !== selected.endOffset ||
          selected.startOffset !== 0 && selected.startOffset !== text(paragraph.text).length) {
        throw new Error(local(['请在正文段首或段末粘贴整表。', 'Paste the table at the start or end of a body paragraph.']));
      }
      await context.write({ command: { kind: 'word.moveTable', tableId: cut.tableId, paragraphId: selected.paragraphId,
        position: selected.startOffset === 0 ? 'before' : 'after' } }, { before: before ?? selected.range ?? localRange });
      if (tableMove === cut) cancelTableMove();
      return;
    }
    if (source.plain && source.html?.includes('<table data-mokrew-word-cells=') && !source.images?.length) {
      // Empty main-body paragraphs can accept a table. In a cell, story or
      // partial text range preserve the TSV separators as text instead.
      if (mode !== 'plain' && source.html.includes('data-mokrew-word-cells="grid"') && source.plain.includes('\t')
        && !selected.joins && !selected.startOffset && !selected.endOffset
        && list(context.model.blocks).some(p => p.id === localRange.start.paragraphId && p.type === 'paragraph' && !text(p.text))) {
        await context.write({ command: { kind: 'word.pasteTable', afterParagraphId: selected.paragraphId, text: source.plain } },
          { before: before ?? selected.range ?? localRange });
        return;
      }
      source = { plain: source.plain };
    }
    if (wordLocalPaste(localRange)) {
      selected={...selected,expectedLength:text(wordNodes.get(selected.paragraphId)?.text).length};
      const control = wordControlParagraphs.get(selected.paragraphId);
      if (control && control.type !== 'rich-text') {
        if (source.html || source.images?.length) app.alert(local(['当前内容控件只粘贴文字。','This content control accepts plain text only.']));
        const lines = normalizeNewlines(source.plain);
        if (lines) typing.input({ type: 'insertText', text: control.multiline ? lines : lines.replaceAll('\n', ' '), range: localRange });
        return;
      }
      if (source.images?.length) app.alert(local(['此区域不支持图片，已忽略图片。','Pictures are unsupported in this region and were skipped.']));
    }
    const styles = wordClipboardStyles();
    const last=selected.range?.end ?? {paragraphId:selected.paragraphId,offset:selected.endOffset};
    selected = { ...selected, hasSuffix: last.offset < text(wordNodes.get(last.paragraphId)?.text).length,
      numberedTarget: !selected.joins?.length && Boolean(wordNodes.get(selected.paragraphId)?.numberingId) };
    const id = selected.paragraphId;
    const plan = createWordPastePlan(source, selected, styles, {
      ...optionalField('box', wordTextBoxParagraphs.get(id)), ...optionalField('story', wordPageStoryParagraphs.get(id)),
      ...optionalField('note', wordNoteParagraphs.get(id)), ...optionalField('control', wordControlParagraphs.get(id)),
      bookmarks: list(context.model.bookmarks),
    });
    const place = before ?? selected.range ?? localRange;
    const valid = (expected: number) => !lifetime.aborted && wordEditable() && context.document?.id === sourceId && context.document?.revision === expected;
    const commit = async (choice: OfficePasteMode, expected: number, replace?: string): Promise<void> => {
      if (!valid(expected)) return;
      const result = await plan(choice);
      if (!result || !valid(expected)) return;
      const { native, caret } = result;
      const after = caret && wordParagraphSelection(caret.paragraphId, caret.offset, caret.offset);
      const pasteId = replace ?? (result.options ? crypto.randomUUID() : undefined);
      const interaction = typing.interaction;
      await context.write({ command: pasteId ? { ...native, wordPasteId: pasteId } : native,
        ...(replace ? { replaceWordPaste: true } : {}) }, { before: place, ...optionalField('after', after) });
      if (!pasteId || !caret || !context.document || context.document.revision === expected || interaction !== typing.interaction) return;
      const saved = context.document.revision;
      closeWordPasteResult = showWordPasteResult(app, documentRoot, choice, caret,
        () => valid(saved), wordSurface.visibleAnchor, next => commit(next, saved, pasteId), () => { closeWordPasteResult = undefined });
    };
    if (revision !== undefined) await commit(mode, revision);
  }
  function wordLocalPaste(range: WordHistorySelection): boolean {
    const id = range.start.paragraphId;
    return id === range.end.paragraphId
      && (wordTextBoxParagraphs.has(id) || wordControlParagraphs.has(id) || wordPageStoryParagraphs.has(id) || wordNoteParagraphs.has(id));
  }
  function openWordCopyHistory(anchor: HTMLElement) {
    const target = wordClipboardSelection(), range = target?.range ?? currentWordRange();
    const id = context.document?.id, revision = context.document?.revision, workspace = tab.workspaceId;
    const current = () => !lifetime.aborted && host.isConnected && !host.closest('[hidden]') && tab.workspaceId === workspace
      && context.document?.id === id && context.document?.revision === revision && wordEditable();
    const entries = wordCopyHistory(workspace);
    let pasting = false;
    const items: MenuAction[] = entries.map((value, index) => {
      const image = Boolean(value.images?.length);
      const preview = value.plain.replace(/\s+/gu, ' ').trim() || local(image ? ['图片', 'Picture'] : ['表格', 'Table']);
      return {
        label: preview.length > 48 ? preview.slice(0, 48) + '…' : preview,
        icon: image ? 'image' : 'clipboard-paste', shortcut: String(index + 1), disabled: !target || !current(),
        run: () => {
          if (!target || !current()) return;
          pasting = true;
          app.act(() => pasteWord(image ? 'source' : defaultWordPaste(app), value, target, range));
        },
      };
    });
    if (!items.length) items.push({ label: local(['暂无复制内容', 'No copied items']), disabled: true, run: () => {} });
    items.push({ label: local(['清空历史记录', 'Clear history']), icon: 'trash-2', separated: true, disabled: !entries.length,
      run: () => clearWordCopies(workspace) });
    anchor.setAttribute('aria-expanded', 'true');
    app.popups.menu(anchor, items, {
      caption: local(['本机剪贴板 · 本次会话', 'Local clipboard · This session']), minWidth: 260,
      onClose: () => {
        anchor.setAttribute('aria-expanded', 'false');
        queueMicrotask(() => { if (!pasting && current() && range) context.place(range, true); });
      },
    });
  }

  async function wordPasteSpecial(anchor: HTMLElement, modes = false, captured?: WordQuickSelection, point?: DOMRect): Promise<void> {
    const at = wordClipboardSelection(captured?.range), revision = context.document?.revision, rect = point ?? anchor.getBoundingClientRect();
    if (!at) return;
    const range = captured?.range ?? at.range ?? currentWordRange() ?? wordParagraphSelection(at.paragraphId, at.startOffset, at.endOffset);
    const id = context.document?.id;
    const valid = () => !lifetime.aborted && wordEditable() && context.document?.id === id && context.document?.revision === revision;
    const control = wordControlParagraphs.get(at.paragraphId);
    await openWordPasteMenu({
      app, anchor, rect, target: at, captured: Boolean(captured), showModes: modes,
      allowImages: !wordLocalPaste(range), allowRichText: !control || control.type === 'rich-text',
      styles: wordClipboardStyles, valid,
      restore() { if (host.isConnected && !host.closest('[hidden]')) context.place(range,true); },
      apply: (mode, value) => pasteWord(mode, value, at, range),
    });
  }
  function wordTransferHtml(html:string,range?:WordHistorySelection){
    const revision=context.document?.revision,source=context.document?.id;
    return rememberWordFragment(html,range ? async()=>{
      const result=await context.read({view:'word-clipboard-fragment',range});
      if(result.document.id===source&&result.document.revision===revision)return result.content.fragment;
      return undefined;
    }:undefined);
  }
  async function copyWordText(plain: string, html: string, range?:WordHistorySelection): Promise<void> {
    html = wordTransferHtml(html, range);
    const remember = captureWordCopy(tab.workspaceId, { plain, html });
    if (html) await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([plain], { type: 'text/plain' }),
      'text/html': new Blob([html], { type: 'text/html' }) })]);
    else await navigator.clipboard.writeText(plain);
    remember();
    context.refreshMenu();
  }
  async function deleteWordSelection(selected: WordClipboardTarget, before?: WordHistorySelection, keepEmptyFormat = false) {
    const { paragraphId, startOffset, endOffset } = selected;
    const control = wordControlParagraphs.get(paragraphId);
    const edit: WordCommand<'word.editTextSelection' | 'word.updateContentControl'> = control ? wordTextControlEdit(control, { startOffset, endOffset, text: '' })
      : { kind: 'word.editTextSelection', paragraphId, startOffset, endOffset, text: '', keepEmptyFormat,
        ...optionalField('expectedLength', wordNoteParagraphs.has(paragraphId)||wordPageStoryParagraphs.has(paragraphId) ? text(wordNodes.get(paragraphId)?.text).length : undefined) };
    const change: WordDocumentEditCommand = selected.joins ? { kind: 'document.batch', commands: [...selected.joins, edit] } : edit;
    await context.write({ command: change }, {
      before: before ?? selected.range ?? wordParagraphSelection(paragraphId, startOffset, endOffset),
      after: wordParagraphSelection(paragraphId, startOffset, startOffset),
    });
  }
  function clearWordContents() {
    if (wordTarget.cellRange) return context.selection.table.clearWordCells();
    const selected = wordClipboardSelection();
    if (selected && (selected.joins || selected.startOffset !== selected.endOffset)) {
      app.act(() => deleteWordSelection(selected, selected.range, true));
    }
  }
  // A whole-table cut moves the AST only on paste in its original document.
  // The public clipboard carries printable cells and a random key.
  let tableMove: { key: string; id: string; tableId: string; revision: number } | undefined;
  let pendingCut: string | undefined;
  function canCutWordTable(): boolean {
    const { table, cellRange } = wordTarget;
    const word = context.model;
    return Boolean(table && cellRange && wordEditable() && word.trackChanges !== true &&
      obj(obj(word.settings).documentProtection).enforcement !== true &&
      list(word.blocks).some(b => b.type === 'table' && b.id === table.id) &&
      wordWholeTableSelected(documentRoot, table, cellRange));
  }
  function cancelTableMove() {
    pendingCut = tableMove = undefined;
    for (const table of documentRoot.querySelectorAll('[data-word-moving-table]')) table.removeAttribute('data-word-moving-table');
  }
  async function cutWordTable() {
    const { table, cellRange } = wordTarget;
    const doc = context.document;
    if (!doc || !table || !cellRange || !canCutWordTable()) return;
    const cut = { key: crypto.randomUUID(), id: doc.id, tableId: text(table.id), revision: doc.revision };
    const data = wordTableClipboard(documentRoot, table, cellRange, cut.key);
    if (!data) return;
    pendingCut = cut.key;
    try {
      await copyWordText(data.plain, data.html);
      if (pendingCut !== cut.key || lifetime.aborted || context.document?.id !== cut.id ||
          context.document.revision !== cut.revision || !wordEditable()) return;
      cancelTableMove();
      tableMove = cut;
      for (const node of documentRoot.querySelectorAll<HTMLElement>('[data-word-table]')) {
        if (node.dataset.wordTable === cut.tableId) node.dataset.wordMovingTable = '';
      }
      app.alert(local(['在本稿正文段首或段末粘贴可移动整表，按 Esc 取消。',
        'Paste at a body paragraph boundary in this document to move the table. Press Esc to cancel.']));
    } finally {
      if (pendingCut === cut.key) pendingCut = undefined;
    }
  }
  host.addEventListener('keydown', event => {
    if ((tableMove || pendingCut) && event.key === 'Escape' && !event.isComposing) cancelTableMove();
  }, { signal: lifetime, capture: true });

  async function cutWord(selected: WordClipboardTarget | undefined = wordClipboardSelection(), copied?: { plain: string; html: string }, before?: WordHistorySelection): Promise<void> {
    if (wordTarget.cellRange) return cutWordTable();
    if (!selected || !selected.joins && selected.startOffset === selected.endOffset) return;
    const revision = context.document?.revision;
    const documentId = context.document?.id;
    await copyWordText(copied?.plain ?? selected.plain ?? text(wordTarget.paragraph?.text).slice(selected.startOffset, selected.endOffset),
      copied?.html ?? wordClipboardMarkup(window.getSelection(), wordNodes),before??selected.range);
    if (!lifetime.aborted && documentId === context.document?.id && revision === context.document?.revision && wordEditable()) {
      await deleteWordSelection(selected, before);
    }
  }
  window.document.addEventListener('cut', event => {
    if (context.document?.format !== 'docx' || !event.clipboardData || wordIndependentClipboardTarget(event.target)) return;
    if (wordTarget.cellRange && event.target instanceof Node && documentRoot.contains(event.target)) {
      event.preventDefault();
      app.act(cutWordTable);
      return;
    }
    const live = window.getSelection();
    if (!live?.anchorNode || !documentRoot.contains(live.anchorNode)) return;
    const owner = (live.anchorNode instanceof Element ? live.anchorNode : live.anchorNode.parentElement)?.closest('[data-paragraph]');
    if (owner) context.selection.selectWord(owner, live);
    const selected = wordClipboardSelection();
    const plain = plainWordSelection(documentRoot, live);
    if (!selected || !plain || !selected.joins && selected.startOffset === selected.endOffset) {
      if (context.document.mode === 'edit') {
        event.preventDefault();
        if (plain && !selected) app.alert(local(['选区包含受保护或不可剪切的内容。','Selection contains protected or incompatible content.']));
      }
      return;
    }
    // The native cut event cannot tell us whether the system accepted the data.
    // Wait for the same clipboard write as the ribbon before deleting anything.
    event.preventDefault();
    const html = wordClipboardMarkup(live, wordNodes);
    app.act(() => cutWord(selected, { plain: selected.plain ?? plain, html }, selected.range));
  }, { signal: lifetime });
  documentRoot.addEventListener('paste', event => {
    if (context.document?.format !== 'docx' || context.document.mode !== 'edit' || !event.clipboardData
      || wordIndependentClipboardTarget(event.target)) return;
    const range = wordPaperSelection(documentRoot);
    const input = wordClipboardEvent(event.clipboardData);
    if (!input.plain && !input.html && !input.images?.length) return;
    if (range && wordLocalPaste(range)) {
      event.preventDefault();
      const selected = wordClipboardSelection(range);
      if (selected) app.act(() => pasteWord('source', input, selected, range));
      return;
    }
    if (!wordEditable()) return;
    if (range && range.start.paragraphId !== range.end.paragraphId) {
      event.preventDefault();
      const selected = wordClipboardSelection(range);
      if (selected) app.act(() => pasteWord('source', input, selected, range));
      else app.alert(local(['选区跨越受保护或无法合并的结构，未粘贴。', 'Cannot paste across protected or incompatible document structures.']));
      return;
    }
    const owner = wordSurface.bodyParagraph(window.getSelection()?.focusNode ?? null);
    if (owner) context.selection.selectWord(owner, window.getSelection());
    if (!wordClipboardSelection()) {
      if (range && input.plain) {
        event.preventDefault();
        typing.input({ type: 'insertText', text: normalizeNewlines(input.plain), range });
      }
      return;
    }
    event.preventDefault();
    app.act(() => pasteWord('source', input));
  }, { signal: lifetime });

  return {
    selection: wordClipboardSelection, styles: wordClipboardStyles, localPaste: wordLocalPaste,
    history: openWordCopyHistory, canCutTable: canCutWordTable,
    copy: copyWordText, cut: cutWord, paste: pasteWord, special: wordPasteSpecial, clear: clearWordContents,
    closeResult() { closeWordPasteResult?.() },
  };
}
