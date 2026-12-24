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
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { newWordParagraphId, wordParagraphSelection } from './word-paragraphs.js';
import type { WordPrintSource } from './word-print-snapshot.js';
import type { createWordPagination } from './word-pagination.js';
import type { mountWordPageTargets } from './word-page-targets.js';
import type { OfficeTypography } from '@mokrew/document/ui/office-typography';
import type { documentImages } from '@mokrew/document/ui/office-images';
import { createWordTransactions } from './word-transactions.js';
import { createWordParagraphEditing } from './word-paragraph-editing.js';
import { createWordTyping, type WordTypingHost } from './word-typing.js';
import { defaultWordPaste } from './word-paste-options.js';
import { wordTableClipboard } from './word-table-selection.js';
import type { WordProofing } from './word-proofing.js';
import { records as list, numeric as number, object as obj, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { Tab } from '@mokrew/workbench/workbench';
import type { WordSelection } from './word-workbench.js';
import type { createWordSelectionSurface } from './word-selection-surface.js';
import type { mountWordPaperSelection } from './word-paper-selection.js';
import type { WordHistorySelection } from './word-paper-input.js';
import type { WordParagraphIndex } from './word-paragraphs.js';
import { createWordClipboard } from './word-clipboard-editing.js';
import { wordFormatSample, type WordFormatSample } from './word-format-painter.js';
import { createWordProofing } from './word-editor-proofing.js';

export type WordEditingContext = WordTypingHost & {
  tab: Tab;
  ribbon: HTMLElement;
  scope: { id: string; session?: string; workspace: Tab['workspaceId'] };
  readonly pagination: ReturnType<typeof createWordPagination>;
  readonly targets: ReturnType<typeof mountWordPageTargets> | undefined;
  readonly typography: OfficeTypography | undefined;
  readonly images: ReturnType<typeof documentImages>;
  readonly package: Fields;
  openPage(page: number): void;
  commitInline(): Promise<void>;
  refreshStatus(): void;
  stopPlacement(): void;
  formatBar: (() => void) | undefined;
  app: Workbench;
  host: HTMLElement;
  documentRoot: HTMLElement;
  lifetime: AbortSignal;
  readonly paintSignal: AbortSignal | undefined;
  paragraphs: WordParagraphIndex;
  wordSurface: ReturnType<typeof createWordSelectionSurface>;
  wordTarget: WordSelection;
  readonly model: Fields;
  readonly document: WordPrintSource & { version: string; workspaceId?: string; name: string; mode: string; format: string; canUndo: boolean; canRedo: boolean } | undefined;
  readonly selection: ReturnType<typeof mountWordPaperSelection>;
  graphics: ReadonlyMap<string, Fields>;
  pictures: ReadonlyMap<string, Fields>;
  readonly markupRevision: number | undefined;
  readonly previewing: boolean;
  finalizedProperty(): string | undefined;
  remember(revision: number, selection: WordHistorySelection): void;
  locateReview(id?: string, members?: string[], resolvedIndex?: number): void;
  selectComment(id: string): void;
  chooseGroup(frame: HTMLElement): void;
  activateDrawing(tab: 'picture' | 'word-text-box'): void;
  wordEditable(): boolean;
  currentWordRange(): WordHistorySelection | undefined;
  refreshMenu(): void;
  read(request: Fields, signal?: AbortSignal): Promise<{ document: { id: string; revision: number; path?: string; name?: string; version?: string }; content: Fields }>;
  write(edit: { command: WordDocumentEditCommand & { wordPasteId?: string }; replaceWordPaste?: boolean; selectPlacedDrawing?: boolean },
    selection?: { before?: WordHistorySelection; after?: WordHistorySelection }): Promise<void>;
};

export function createWordEditing(context: WordEditingContext,
  forward: (edit:{command:Fields;selectPlacedDrawing?:boolean}, options?:{word:{after:WordHistorySelection}}) => Promise<void>) {
  const { app, host, documentRoot, lifetime, ribbon, wordTarget, wordEditable, wordSurface } = context;
  const typing = createWordTyping(context, (plain, html) => clipboard.copy(plain, html));
  const clipboard = createWordClipboard(context, typing);
  const proofing = createWordProofing(context, clipboard.selection, typing.events);
  const paragraph = createWordParagraphEditing(context, proofing);
  let wordFormatBrush: WordFormatSample & { persistent: boolean; marker?:boolean } | undefined;
  // A different document may become active while this pane stays mounted in another Dock.
  window.document.addEventListener('pointerdown',event=>{
    if (wordFormatBrush && event.target instanceof Element && !host.contains(event.target)
        && !event.target.closest('.office-group-popup,[data-word-popup]')) setWordFormatBrush();
  },{signal:lifetime,capture:true});
  function setWordFormatBrush(value?: typeof wordFormatBrush): void {
    if (value) context.stopPlacement();
    wordFormatBrush = value;
    if (value) {
      documentRoot.dataset.wordFormatBrush = value.persistent ? 'persistent' : 'once';
      context.formatBar?.();
    }
    else delete documentRoot.dataset.wordFormatBrush;
    for (const control of ribbon.querySelectorAll('[data-office-command-id="Format painter"]')) {
      control.setAttribute('aria-pressed', String(Boolean(value&&!value.marker)));
    }
    for(const control of ribbon.querySelectorAll('[data-office-command-id="Highlight color"]'))
      control.setAttribute('aria-pressed',String(!!value?.marker));
  }
  function brushFormat(): WordFormatSample | undefined {
    if (!wordEditable() || !wordTarget.paragraph || obj(obj(context.model.settings).documentProtection).enforcement === true) return;
    return wordFormatSample(wordTarget.paragraph,wordTarget.start??0,wordTarget.end??0);
  }

  async function copySelection() {
    if (wordTarget.table && wordTarget.cellRange) {
      const cells = wordTableClipboard(documentRoot, wordTarget.table, wordTarget.cellRange);
      if (cells) await clipboard.copy(cells.plain, cells.html);
      return;
    }
    const selected = wordSurface.read();
    if (selected?.plain) return clipboard.copy(selected.plain, selected.html, selected.range);
    const value = clipboard.selection();
    if (value) await clipboard.copy(value.plain ?? text(wordTarget.paragraph?.text).slice(value.startOffset, value.endOffset), '');
  }

  // Commands from the shared document host may include other editor actions.
  // Only intercept actions requiring local selection/typing behavior here.
  async function dispatch(native: Fields, activateTable: () => void) {
    const { currentWordRange, targets: wordTargets, scheduleRibbon } = context;
    const { wordNodes } = context.paragraphs;
    if (native.kind === 'word.insertLineBreak') {
      const range=currentWordRange();
      if (range && range.start.paragraphId===native.paragraphId && range.end.paragraphId===native.paragraphId &&
        range.start.offset===native.offset && range.end.offset===native.offset) {
        // Menu focus must return to the paper before the input transaction
        // captures its caret. Keep the normal post-edit interaction guard.
        if (wordTargets?.place(range,true)) typing.input({type:'insertLineBreak',text:'',range});
      }
      return;
    }
    if (native.kind === 'word.setTypingFormat') {
      const range = currentWordRange();
      if (!range || range.start.paragraphId !== native.paragraphId || range.end.paragraphId !== native.paragraphId
        || range.start.offset !== native.offset || range.end.offset !== native.offset) return;
      const format=obj(native.format);
      const keep=!format.clear && typing.current?.paragraphId===range.start.paragraphId && typing.current.offset===range.start.offset;
      const next={...(keep?typing.current?.format:undefined)};
      if (format.color!==undefined) {
        delete next.themeColor;
        delete next.themeTint;
        delete next.themeShade;
      }
      if (format.fontFamily || format.asciiFont) delete next.latinFontTheme;
      if (format.fontFamily || format.eastAsiaFont) delete next.eastAsiaFontTheme;
      if (format.latinFontTheme) delete next.asciiFont;
      if (format.eastAsiaFontTheme) delete next.eastAsiaFont;
      typing.current = { paragraphId: range.start.paragraphId, offset: range.start.offset, format: { ...next, ...format } };
      wordTargets?.place(range, true);
      scheduleRibbon();
      return;
    }
    if ((native.kind==='word.insertSymbol' || native.kind==='word.editTextSelection' && native.placeCaretAfter)
        && wordEditable()) {
      const {placeCaretAfter,...command}=native;
      const offset=native.kind==='word.insertSymbol'?number(native.offset)+(number(native.codePoint)>0xffff?2:1):number(native.startOffset)
        +(typeof placeCaretAfter==='number'?placeCaretAfter:text(native.text).length);
      return forward({ command }, { word:{ after:wordParagraphSelection(text(native.paragraphId),offset,offset) } });
    }
    if (wordEditable() && (native.kind==='word.insertImage' ||
        native.kind==='document.batch' && list(native.commands).length>0 && list(native.commands).every(c=>c.kind==='word.insertImage'))) {
      return forward({command:native,selectPlacedDrawing:true});
    }
    if (native.kind === 'word.insertTable' && typeof native.rows==='number' && typeof native.columns==='number' && wordEditable()) {
      const { paperOffset, ...insert } = native;
      const paragraphId = text(native.afterParagraphId);
      const source = wordNodes.get(paragraphId);
      const length = text(source?.text).length;
      const offset = typeof paperOffset === 'number' ? paperOffset : length;
      const firstParagraphId = newWordParagraphId();
      const table: WordDocumentEditCommand = { ...insert, kind:'word.insertTable', rows:native.rows, columns:native.columns, firstParagraphId, ...(source && offset === 0 && length ? { position: 'before' } : {}) };
      const split: WordDocumentEditCommand | undefined = source && offset > 0 && offset < length
        ? { kind: 'word.splitAtSelection', paragraphId, startOffset: offset, endOffset: offset, newParagraphId: newWordParagraphId() }
        : undefined;
      return context.write({ command: split ? { kind: 'document.batch', commands: [split, table] } : table },
        { after: wordParagraphSelection(firstParagraphId, 0, 0) }).then(()=>{
          if(!context.lifetime.aborted && wordEditable() && wordTarget.paragraph?.id===firstParagraphId && wordTarget.table)
            activateTable();
        });
    }
    return forward({ command: native });
  }

  function ribbonActions() {
    const spelling: WordProofing | undefined = wordEditable() ? {
      live: proofing.live, scan: proofing.scan, language: proofing.language,
      canSuggest: proofing.canSuggest, suggest: anchor => app.act(() => proofing.suggest(anchor)),
      configure: proofing.configure,
    } : undefined;
    return {
      proofing: spelling,
      clipboard: {
        available: Boolean(clipboard.selection()), history: clipboard.history, cutTable: clipboard.canCutTable(),
        special: (anchor: HTMLElement, modes?: boolean) => app.act(() => clipboard.special(anchor, modes)),
        clear: clipboard.clear,
        cut: () => app.act(clipboard.cut),
        copy: () => app.act(copySelection),
        paste: () => app.act(() => clipboard.paste(defaultWordPaste(app))),
      },
      formatBrush: {
        available: Boolean(brushFormat()),
        armed: Boolean(wordFormatBrush && !wordFormatBrush.marker),
        marker: Boolean(wordFormatBrush?.marker),
        mark: (highlightName: string) => setWordFormatBrush(wordFormatBrush?.marker
          ? undefined : { format: { highlightName }, persistent: true, marker: true }),
        toggle(event: MouseEvent) {
          if (wordFormatBrush?.marker) setWordFormatBrush();
          const sample = wordFormatBrush ?? brushFormat();
          if (sample && event.detail === 2) setWordFormatBrush({ ...sample, persistent: true });
          else if (wordFormatBrush) setWordFormatBrush();
          else if (sample) setWordFormatBrush({ ...sample, persistent: false });
        },
      },
    };
  }

  return {
    dispatch,
    structural: () => wordEditable() && context.model.trackChanges !== true
      && obj(obj(context.model.settings).documentProtection).enforcement !== true,
    edits: createWordTransactions(context, clipboard.closeResult),
    proofing, clipboard, ribbonActions, typing, paragraph,
    painter: { get current() { return wordFormatBrush }, set: setWordFormatBrush },
  };
}
