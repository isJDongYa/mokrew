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
import { object as obj, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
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
  readonly targets?: ReturnType<typeof mountWordPageTargets>;
  readonly typography?: OfficeTypography;
  readonly images: ReturnType<typeof documentImages>;
  readonly package: Fields;
  openPage(page: number): void;
  commitInline(): Promise<void>;
  refreshStatus(): void;
  stopPlacement(): void;
  formatBar?: () => void;
  app: Workbench;
  host: HTMLElement;
  documentRoot: HTMLElement;
  lifetime: AbortSignal;
  paragraphs: WordParagraphIndex;
  wordSurface: ReturnType<typeof createWordSelectionSurface>;
  wordTarget: WordSelection;
  readonly model: Fields;
  readonly document?: WordPrintSource & { name: string; mode: string; format: string; canUndo: boolean; canRedo: boolean };
  readonly selection: ReturnType<typeof mountWordPaperSelection>;
  graphics: ReadonlyMap<string, Fields>;
  pictures: ReadonlyMap<string, Fields>;
  readonly markupRevision?: number;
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
  read(request: Fields, signal?: AbortSignal): Promise<{ document: { id: string; revision: number }; content: Fields }>;
  write(edit: { command: Fields; replaceWordPaste?: boolean },
    selection?: { before?: WordHistorySelection; after?: WordHistorySelection }): Promise<void>;
};

export function createWordEditing(context: WordEditingContext) {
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

  function ribbonActions() {
    const spelling: WordProofing | undefined = wordEditable() ? {
      live: proofing.live, scan: proofing.scan, language: proofing.language,
      canSuggest: proofing.canSuggest, suggest: anchor => app.act(() => proofing.suggest(anchor)),
      configure: proofing.configure,
    } : undefined;
    return {
      proofing: spelling,
      clipboard: {
        available: Boolean(clipboard.selection()),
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
    edits: createWordTransactions(context, clipboard.closeResult),
    proofing, clipboard, ribbonActions, typing, paragraph,
    painter: { get current() { return wordFormatBrush }, set: setWordFormatBrush },
  };
}
