import { mountPaneWidth } from '@mokrew/document/ui/pane-width';
import { projectOfficePages } from './office-page-source.js';
import { openOfficeCustomProperties } from '@mokrew/document/ui/office-property-dialog';
import { downloadFile } from '@mokrew/workbench/ui/download';
import type { documentImages } from '@mokrew/document/ui/office-images';

import { encodeBase64, decodeBase64 } from '@mokrew/workbench/ui/values';
import { object as obj, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';

import type { createWorkbookSurface, WorkbookEdit } from '@mokrew/growth.document.xlsx/ui';

import type { ConversationReference } from '@mokrew/contracts/references';
import type { createWordDrawingTools, createWordEditMode, WordViewportAnchor, createWordPagination, createWordPrinter } from '@mokrew/growth.document.docx/ui';
import type { WordPositionChange } from '@mokrew/growth.document.docx/ui';
import { officeSourceVersionViews, pdfSaveConflictCode, pptxSaveConflictCode, wordSaveConflictCode, xlsxSaveConflictCode } from '@mokrew/contracts/document-version';
import type { DocumentEntry } from '@mokrew/growth.documents/documents';
import { toolOwnerArgs } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, cursor, element, icon, input, updateIconButton, type MenuAction } from '@mokrew/workbench/ui/elements';
import { invoke } from '@mokrew/workbench/ui/panel-tools';
import type {
  WordFileAction, patchWordProjection, createWordParagraphLayout,
  mountWordPropertyFold, createWordSearch, WordHistorySelection, installWordStatusMenu, createWordWindowCommands, WordEditingContext,
  createWordOutlineTools, createWordPairedView, createWordComments,
  createWordReview,
  wordMarkOptions, mountWordPaperTools, WordPaperChange,
  WordMailMerge, mountWordPageTargets,
  createWordBlockRenderer, WordParagraphIndex, WordPageStoryEdit, createWordPageEditor,
  createWordEquationEditor, WordPaperFocus, mountWordPaperSelection,
} from '@mokrew/growth.document.docx/ui';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';

import { createOfficeRibbon, OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { createPdfWorkspace, PdfPageDestination } from '@mokrew/growth.document.pdf/ui';
import type { WordWorkbench, WordSelection } from '@mokrew/growth.document.docx/ui';
import { blurOfficeInput, type OfficeDisplay, type OfficeFile, type OfficeView } from '@mokrew/document/ui/office-workbench';

import type { createWordEditing, createWordFieldController, createWordWorkspace, createWordSelectionCommands, createWordSelectionSurface, createWordNavigation } from '@mokrew/growth.document.docx/ui';

import { documentRefresh } from './document-refresh.js';
import { documentInterface } from './document-interface.js';
import { confirmOfficeDraftRestore, openOfficeFileVersions, saveOfficeVersionCopy, type WordVersionPage } from '@mokrew/document/ui/office-file-versions';
import type { WordSourceVersions } from '@mokrew/contracts/document-version';
import type { openWordComparison, WordComparison } from '@mokrew/growth.document.docx/ui';
import { openOfficeReview } from './office-review-dialog.js';
import { openOfficeSchemaValidation } from '@mokrew/document/ui/word-schema-dialog';

import type { createPresentationEditor } from '@mokrew/growth.document.pptx/ui';

import { openOfficePackageProtection } from '@mokrew/document/ui/document-protection';

import { createPrintPreviews } from '@mokrew/document/ui/office-print';

import type { Workbench, Panel } from '@mokrew/growth.web/ui/web';

import type { OfficeTypography } from '@mokrew/document/ui/office-typography';

type View = Omit<DocumentEntry, 'history' | 'password' | 'modifyPasswordCredential' | 'pending' | 'peerDiskVersion'> & { dirty: boolean; canUndo: boolean; canRedo: boolean;
  sourceState?: 'missing' | 'changed';
  astRevision?: number;
  clipboardVersion?: string;
  peerChanges?: { drafts: number; saved: boolean } };
const officePendingPanels = new WeakMap<Workbench, Map<string, Promise<void>>>();
type WordSelectionChange = { before?: WordHistorySelection; after?: WordHistorySelection };
type WordLayout = 'pages' | 'web' | 'outline';

export function createDocumentView(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const id = tab.resource!;
  const editorUI = documentInterface(host.ownerDocument);
  const local = (caption: Caption) => officeLabel(app, caption);
  host.classList.add('document-pane');
  const bar = element('div', 'actions panel-toolbar editor-toolbar document-toolbar');
  const status = element('div', 'editor-status');
  const sourceStatus = element('span', 'editor-source-status');
  sourceStatus.hidden = true;
  sourceStatus.setAttribute('role', 'status');
  let observedPath = tab.path;
  let sourceDeferred = false;
  app.observeFiles(host, observedPath ? [{ kind: 'file', path: observedPath }] : []);
  const actions = element('div', 'editor-tools');
  const format = element('span', 'document-format');
  const wordPageStatus = element('span', 'word-page-status');
  const wordCountStatus = element('span', 'word-count-status');
  const wordDirtyStatus = element('span', 'word-dirty-status');
  let wordSaveCount = 0;
  let deckEditor: ReturnType<typeof createPresentationEditor>;
  const wordStatusTools = element('div', 'word-status-tools');
  wordDirtyStatus.setAttribute('role', 'status');
  const ribbon = element('div', 'document-ribbon');
  const reading = element('div', 'panel-toolbar pdf-reading-toolbar document-reading-controls');
  const pageTools = element('div', 'office-page-tools pdf-reading-toolbar');
  const workspace = element('div', 'office-workspace');
  const center = element('div', 'office-center');
  const ruler = element('div', 'office-ruler');
  ribbon.hidden = reading.hidden = ruler.hidden = true;
  const documentRoot = element('div', 'document-body');
  let wordSurface: ReturnType<typeof createWordSelectionSurface>;
  let drawing: ReturnType<typeof createWordDrawingTools>;
  const navigation = element('aside', 'office-side office-nav');
  const properties = element('aside', 'office-side office-properties');
  const navContent = element('div', 'office-side-content');
  const inspector = element('div', 'office-side-content');
  center.append(documentRoot);
  workspace.append(navigation, center, properties);
  const find = input(app.tr('search'), '', 'search');
  const findField = element('label', 'tool-field document-find');
  findField.append(icon('search'), find);
  const savedWord = app.storage(':document-word-page:' + id);
  const wordLayoutKey = savedWord + ':layout';
  const wordLayoutPreference = localStorage.getItem(wordLayoutKey);
  let wordLayout: WordLayout = wordLayoutPreference === 'web' || wordLayoutPreference === 'outline' ? wordLayoutPreference : 'pages';
  const wordToneKey = savedWord + ':paper-tone';
  let wordPaperTone = localStorage.getItem(wordToneKey) === 'warm';
  let wordNav: ReturnType<typeof createWordNavigation>;
  let wordSearch: ReturnType<typeof createWordSearch>;
  let wordPageEditor: ReturnType<typeof createWordPageEditor>;
  let wordViewportToRestore: WordViewportAnchor | undefined;
  let wordMode: ReturnType<typeof createWordEditMode>;
  let wordTargets: ReturnType<typeof mountWordPageTargets> | undefined;

  const wordViewSelectionKey = app.storage(':word-view-range:' + id);
  let paperTools: ReturnType<typeof mountWordPaperTools> | undefined;
  let wordSession: WordEditingContext;
  let wordActions: ReturnType<typeof createWordSelectionCommands>;
  let wordEditing: ReturnType<typeof createWordEditing>;
  const displayKey = app.storage(':office-display:' + id);
  const display: Partial<Record<OfficeDisplay, boolean>> = {};
  const wordPreferenceKey=app.storage(':docx-view:'+(tab.path||id));
  let markFilter:ReturnType<typeof wordMarkOptions>|undefined;
  const wordMarks=()=>markFilter??=editorUI.get('docx').wordMarkOptions(wordPreferenceKey+':word-mark-kinds',()=>show('marks'),enabled=>{
    if (show('marks')!==enabled) toggle('marks');
    else { paperTools?.refreshMarks?.(); syncRibbon() }
  });
  try { Object.assign(display, JSON.parse(localStorage.getItem(displayKey) ?? '{}')) } catch { /* Default editor panels. */ }
  const scope = { id, workspace: tab.workspaceId, ...toolOwnerArgs(tab) };
  let document: View | undefined;
  let snapshot: Fields = {};
  let wordMarkupRevision: number | undefined;
  let wordTypography: OfficeTypography | undefined;
  let pagination: ReturnType<typeof createWordPagination>;
  let printWordDocument: ReturnType<typeof createWordPrinter>;
  let wordFields: ReturnType<typeof createWordFieldController>;
  const wordFocus: WordPaperFocus = {};
  let paperSelection: ReturnType<typeof mountWordPaperSelection>;
  let disposed = false;
  let loadController: AbortController | undefined;
  let busy = false;
  let switchingMode = false;
  let openPage: ((index: number) => void) | undefined;
  const wordTarget: WordSelection = {};
  let wordObjectInspector = false;
  // Keep the last focused MathML term while the ribbon owns keyboard focus.
  documentRoot.addEventListener('focusin',event=>{
    if (!(event.target instanceof Element)) return;
    const term=event.target.closest('[data-word-math-slot][tabindex]');
    if (term) {
      wordFocus.term=term;
      paperSelection.selectWord(term);
    } else if (event.target.matches('[data-word-equation-ordinal]')) wordFocus.term=undefined;
  });
  let markupSelection: { revision: number; range: WordHistorySelection } | undefined;
  let equations: ReturnType<typeof createWordEquationEditor>;
  let wordBlocks: ReturnType<typeof createWordBlockRenderer>;
  let wordReview: ReturnType<typeof createWordReview>;
  let wordMailMerge: WordMailMerge | undefined;
  const wordFormsProtected = () => {
    const protection = obj(obj(obj(snapshot.word).settings).documentProtection);
    return protection.enforcement === true && protection.edit === 'forms';
  };
  const finalProperty = () => document?.format==='docx' ?
    list(obj(obj(snapshot.wordPackage).properties).custom).find(entry=>text(entry.name).toLowerCase()==='_markasfinal') : undefined;
  const wordFinal = () => ['true','1'].includes(String(finalProperty()?.value).toLowerCase());
  const wordEditable = () => document?.format === 'docx' && document.mode === 'edit' && !wordFinal() && wordReview.mode === 'markup'
    && !wordMailMerge?.previewing && !wordFormsProtected();

  let wordComments: ReturnType<typeof createWordComments>;

  let wordPair: ReturnType<typeof createWordPairedView>;
  let wordPairButton: HTMLButtonElement;
  const paragraphs: WordParagraphIndex = {
    wordNodes: new Map(), wordControlParagraphs: new Map(), wordTextBoxParagraphs: new Map(),
    wordPageStoryParagraphs: new Map(), wordNoteParagraphs: new Map(),
  };
  const { wordNodes, wordControlParagraphs, wordTextBoxParagraphs, wordPageStoryParagraphs, wordNoteParagraphs } = paragraphs;
  let wordStoryEdit: (WordPageStoryEdit & { bodyRange?: WordHistorySelection; bodyScroll: { left: number; top: number } }) | undefined;
  let wordBodyRange: WordHistorySelection | undefined;
  const wordPictures = new Map<string, Fields>();
  const originalPictures = new Map<string, { width:number; height:number; rotation:number }>();
  const wordGraphics = new Map<string, Fields>();
  let workbookSurface: ReturnType<typeof createWorkbookSurface>;
  const printPreviews = createPrintPreviews(app);
  let wordComparison: ReturnType<typeof openWordComparison> | undefined;
  let ribbonFrame = 0;
  let holdWordRefresh: (() => boolean) | undefined;
  let pdfSurface: ReturnType<typeof createPdfWorkspace<View>>;
  let pendingMutation: Promise<void> = Promise.resolve();
  type PictureStore = ReturnType<typeof documentImages>;
  let pictures: PictureStore;
  let pictureUrl: PictureStore['url'];
  let pic: PictureStore['picture'];
  let request: AbortController | undefined;
  let sequence = 0;
  let lastFoundText = '';
  bar.hidden = true;
  status.append(format, wordPageStatus, wordCountStatus, wordDirtyStatus, sourceStatus);
  bar.append(status, wordStatusTools, actions);
  let wordStatus: ReturnType<typeof installWordStatusMenu>;
  const finalBanner=element('div','word-final-banner');
  finalBanner.hidden=true;
  finalBanner.setAttribute('role','status');
  const continueEditing=button(officeLabel(app,['继续编辑','Edit anyway']),()=>finalPrompt(false),undefined,'flat-button');
  finalBanner.append(element('span','',officeLabel(app,['此文档已标记为定稿，继续编辑将移除定稿标记。','Marked as final. Editing will remove this mark.'])),continueEditing);
  host.append(finalBanner, reading, ribbon, ruler, workspace, bar);
  find.addEventListener('keydown', event => {
    if (event.isComposing) return;
    if (event.key === 'Escape' && document?.format === 'docx' && wordSearch.highlighted) {
      event.preventDefault();
      event.stopPropagation();
      wordSearch.dismiss();
      return;
    }
    if (event.key !== 'Enter') return;
    event.preventDefault();
    app.act(() => findText(find.value, event.shiftKey));
  });
  find.addEventListener('input', () => {
    wordSearch?.clear();
  });
  const preview = (fields: Fields, signal?: AbortSignal) =>
    app.api<{ document: View; content: Fields }>('document.preview', { ...scope, ...fields }, signal);
  const get = (fields?: Fields, signal?: AbortSignal) => {
    if (pdfSurface) return pdfSurface.read(fields, signal);
    const query = fields ?? {page:1, view:'workbench'};
    return preview({
      ...(mountedFormat !== 'docx' || wordReview.mode === 'markup' ? {} : { reviewMode: wordReview.projection }),
      ...(document?.format === 'pptx' ? deckEditor.text.request(query.view) : undefined),
      ...query,
    }, signal);
  };

  function rememberWordRange(revision: number, selection: WordHistorySelection | undefined): void {
    if (selection) localStorage.setItem(wordViewSelectionKey,JSON.stringify({ revision, selection }));
    else localStorage.removeItem(wordViewSelectionKey);
  }
  function recoverWordRange(revision: number): WordHistorySelection | undefined {
    try {
      const record = obj(JSON.parse(localStorage.getItem(wordViewSelectionKey) ?? 'null'));
      const selection = obj(record.selection);
      const start = obj(selection.start), end = obj(selection.end);
      if (record.revision === revision && typeof start.paragraphId === 'string' && typeof end.paragraphId === 'string'
        && Number.isSafeInteger(start.offset) && Number.isSafeInteger(end.offset)
        && number(start.offset) >= 0 && number(end.offset) >= 0) return selection as WordHistorySelection;
    } catch { /* Invalid persisted presentation metadata is ignored. */ }
  }
  function currentWordRange(): WordHistorySelection | undefined {
    if (!wordEditable() || wordTarget.picture || wordTarget.chart || wordTarget.diagram || wordTarget.shape) return undefined;
    const range = editorUI.get('docx').wordPaperSelection(documentRoot) ?? wordSurface.visibleTextRange();
    if (wordTarget.textBox && !wordTextBoxParagraphs.has(text(wordTarget.paragraph?.id))) return;
    if (range) return range;
    if (wordTarget.revisionRange) return { ...wordTarget.revisionRange, backward:wordTarget.backward };
    const id = text(wordTarget.paragraph?.id);
    if (id) return editorUI.get('docx').wordParagraphSelection(id,wordTarget.start ?? 0,wordTarget.end ?? 0);
  }
  type EditContext = {
    pdf?: PdfPageDestination;
    word?: WordSelectionChange;
    workbook?: WorkbookEdit;
    prepareWord?: () => WordPaperChange | undefined | Promise<WordPaperChange | undefined>;
  };
  function applyCommand(data: Fields, context: EditContext = {}): Promise<void> {
    const queuedWord = document?.format === 'docx'
      ? wordEditing.edits.begin(data, document.revision, context.word, context.prepareWord) : undefined;
    const prepareSlide = deckEditor?.beginEdit(data);
    const expected = document?.revision;
    const prepareSheet = document?.format === 'xlsx' ? workbookSurface.beginEdit(data, context.workbook) : undefined;
    const pdfEdit = pdfSurface?.edits.begin(data, context.pdf);
    const task = pendingMutation.then(async () => {
      const pendingSlide = prepareSlide?.();
      const slideEdit = pendingSlide instanceof Promise ? await pendingSlide : pendingSlide;
      if (!document || document.mode !== 'edit') return;
      const prepared = queuedWord?.prepare();
      const wordEdit = prepared instanceof Promise ? await prepared : prepared;
      if (queuedWord && !wordEdit) return;
      const sheetEdit = prepareSheet ? await prepareSheet(document) : undefined;
      if (prepareSheet && !sheetEdit) return;
      const commandData = wordEdit?.commandData ?? sheetEdit?.commandData ?? slideEdit?.request ?? data;
      const revision = slideEdit ? slideEdit.revision : wordEdit?.revision
        ?? pdfEdit?.revision(document.revision) ?? (data.direction ? document.revision : expected);
      const previousCursor = document.cursor;
      const update = await app.api<View & {change?:{historyMerged?:boolean;selection?:WordHistorySelection;documentId?:string;baseRevision?:number;revision?:number;paragraphUpdate?:unknown}}>(pdfEdit?.route ?? 'document.command', { ...scope, ...commandData, revision });
      const finishSheet = sheetEdit?.accepted(previousCursor, update);
      const retainedSlide = slideEdit?.accepted(previousCursor, update);
      const finishPdf = pdfEdit?.accepted(previousCursor, update);
      if (finishPdf === false) return;
      if (document.format === 'docx' && update.revision === document.revision) return;
      const wordResult = wordEdit?.accepted(previousCursor, update);
      if (!retainedSlide) await load(false, wordResult?.textUpdate && { ...wordResult.textUpdate, revision: update.revision, update });
      wordResult?.afterRender();
      finishSheet?.();
      finishPdf?.();
      slideEdit?.afterRender(previousCursor, update);
    });
    queuedWord?.observe?.(task);
    pendingMutation = task.catch(() => {});
    return task;
  }
  const command = (data: Fields) => app.act(async () => {
    if (data.direction && deckEditor) await deckEditor.commitInput();
    await applyCommand(data);
  });
  host.addEventListener('keydown', event => {
    if (pdfSurface) return pdfSurface.window.keydown(event);
    if (workbookSurface) return workbookSurface.input.keydown(event);
    if (event.defaultPrevented || event.isComposing) return;
    deckEditor?.keydown(event);
  });
  function commitInput(wait = false): Promise<void> | undefined {
    if (workbookSurface) return workbookSurface.commitInput(wait);
    if (deckEditor) return deckEditor.commitInput(wait);
    blurOfficeInput(host);
    if (wait && pdfSurface) return pdfSurface.commit();
  }
  async function commitInlineWordInput(): Promise<void> {
    commitInput();
    await Promise.resolve().then(() => pendingMutation);
  }
  let wordSaveError: Error | undefined;
  function save(): Promise<void> {
    if (pdfSurface) return pdfSurface.activity.save(persistDocument);
    return document?.format === 'pptx' ? deckEditor.activity.save() : saveOtherDocument();
  }
  const persistDocument = async () => {
    wordEditing?.clipboard.closeResult();
    await commitInput(true);
    if (document?.format === 'docx') {
      await equations.commit();
    }
    await pendingMutation;
    await persistCurrentDocument();
  }
  async function acknowledgeSlideSave(source:View, saved:View):Promise<boolean> {
    const retain = deckEditor.projection.retainSave(source, saved);
    if (!retain) return false;
    const latest = await app.api<View>('document.status', scope);
    if (!retain(latest)) return false;
    document = latest;
    deckEditor.activity.sync();
    return true;
  }
  async function persistCurrentDocument(): Promise<void> {
    if (workbookSurface?.input.drafting) return;
    if(document?.format==='xlsx')await workbookSurface.flushZoom();
    const paperRange = document?.format === 'docx' ? editorUI.get('docx').wordPaperSelection(documentRoot) : undefined;
    const source = document;
    if (source?.format === 'docx' && source.dirty && source.path) {
      const recovered = source.docxRecovery?.source === source.path;
      const extension = text(obj(snapshot.wordPackage).expectedExtension);
      // A relabelled package cannot be written back under a different Word identity.
      if (recovered || (/^\.do[ct][xm]$/iu.test(extension) && !source.path.toLowerCase().endsWith(extension.toLowerCase()))) {
        const name = recovered ? source.name.replace(/(\.[^.]+)$/u, '-recovered$1') : source.name;
        app.saveDocumentAs(scope, {name, path:source.path, format:'docx'}, load, extension);
        return;
      }
    }
    // A concurrent failure may replace this error while the retry is in flight.
    const retryError = source?.format === 'docx' ? wordSaveError : undefined;
    let saved: View;
    const slideSource = document?.format === 'pptx' ? document : undefined;
    const write = (revision?: number) => app.api<View>('document.save', revision === undefined ? scope : { ...scope, revision });
    try {
      saved = slideSource ? await deckEditor.saveRevision(slideSource, write) : await write();
    } catch (error) {
      if (error instanceof Error && 'code' in error) {
        if (document?.format === 'docx' && error.code === wordSaveConflictCode) {
          showWordDiskComparison();
          return;
        }
        if (document?.format === 'xlsx' && error.code === xlsxSaveConflictCode) {
          showOfficeDraftSaveAs(document, 'xlsx');
          return;
        }
        if (document?.format === 'pptx' && error.code === pptxSaveConflictCode) {
          showOfficeDraftSaveAs(document, 'pptx');
          return;
        }
        if (document?.format === 'pdf' && error.code === pdfSaveConflictCode) {
          showOfficeDraftSaveAs(document, 'pdf');
          return;
        }
      }
      if (source?.format === 'docx' && error instanceof Error) wordSaveError = error;
      throw error;
    }
    if (retryError && retryError === wordSaveError) {
      app.dismissError(retryError);
      wordSaveError = undefined;
    }
    if (source?.format === 'docx' && document === source && saved.cursor === source.cursor && saved.path === source.path) {
      document = saved;
      controls();
      return;
    }
    if (paperRange) wordEditing.edits.selection = paperRange;
    if (slideSource && await acknowledgeSlideSave(slideSource, saved)) return;
    await load(Boolean(slideSource));
  }
  const saveOtherDocument = async () => {
    if (document?.format !== 'docx') return persistDocument();
    wordSaveCount++;
    paintWordSaveStatus();
    try { await persistDocument() }
    finally { wordSaveCount--; paintWordSaveStatus() }
  };
  function showOfficeDraftSaveAs(source: View, format: 'xlsx' | 'pptx' | 'pdf'): void {
    const className = format + '-save-conflict';
    if (host.querySelector('.' + className + '[open]')) return;
    const dialog = element('dialog', 'editor-close-dialog ' + className);
    const caption = local(format === 'xlsx' ? ['磁盘工作簿已修改', 'Workbook changed on disk']
      : format === 'pptx' ? ['磁盘演示文稿已修改', 'Presentation changed on disk'] : ['磁盘 PDF 已修改', 'PDF changed on disk']);
    dialog.setAttribute('aria-label', caption);
    dialog.append(element('header', '', caption), element('p', '', local(format === 'xlsx'
      ? ['本地草稿已保留，可以另存为原生工作簿。', 'Your local draft is retained and can be saved as a native workbook.']
      : format === 'pptx' ? ['本地草稿已保留，可以另存为原生演示文稿。', 'Your local draft is retained and can be saved as a native presentation.']
        : ['本地草稿已保留，可以另存为 PDF 副本。', 'Your local draft is retained and can be saved as a PDF copy.'])));
    const choices = element('div', 'actions');
    const cancel = button(app.tr('cancel'), () => dialog.close(), undefined, 'flat-button');
    const saveDraft = button(local(format === 'xlsx' ? ['另存工作簿草稿', 'Save workbook draft as']
      : format === 'pptx' ? ['另存演示文稿草稿', 'Save presentation draft as'] : ['另存 PDF 草稿', 'Save PDF draft as']), () => {
      dialog.close();
      const name = source.name.replace(/(\.[^.]+)$/u, '-draft$1');
      app.saveDocumentAs(scope, { name, path: source.path, format, revision: source.revision }, load);
    }, undefined, 'primary-button');
    saveDraft.autofocus = true;
    choices.append(cancel, saveDraft);
    dialog.append(choices);
    dialog.addEventListener('close', () => dialog.remove(), { once: true });
    host.append(dialog);
    dialog.showModal();
  }
  const newWordDraft = () => app.act(async () => {
    await commitInput(true);
    await pendingMutation;
    await app.newWordDraft(tab);
  });
  host.addEventListener('keydown', event => {
    if (document?.format === 'docx' && !event.isComposing && !event.defaultPrevented && !host.querySelector('dialog[open]')) {
      if (event.key === 'Escape' && window.document.fullscreenElement === host && !documentRoot.hasAttribute('data-word-pen')) {
        event.preventDefault();
        app.act(() => window.document.exitFullscreen());
        return;
      }
      if ((event.metaKey || event.ctrlKey) && !event.shiftKey && !event.altKey && event.key.toLowerCase() === 'o') {
        event.preventDefault();
        event.stopPropagation();
        chooseLocalWordDocument();
        return;
      }
      if ((event.metaKey || event.ctrlKey) && !event.shiftKey && !event.altKey && event.key.toLowerCase() === 'n') {
        event.preventDefault();
        newWordDraft();
        return;
      }
    }
    if ((!event.ctrlKey && !event.metaKey) || event.isComposing) return;
    const key = event.key.toLowerCase();
    if (document?.mode !== 'edit') return;
    const target = event.target instanceof Element ? event.target : undefined;
    const textInput = !workbookSurface?.input.readyCell(target) && target?.closest('input,textarea,select,[contenteditable]');
    if (workbookSurface?.input.shortcut(event, key, target, Boolean(textInput))) return;
    if (deckEditor?.handlesShortcut(event, key, Boolean(textInput))) return;
    if (document.format === 'docx' && !event.defaultPrevented && !event.altKey && !event.shiftKey &&
      (key === 'f' || key === 'g' || key === 'h' && event.ctrlKey) && !host.querySelector('dialog[open]') &&
      (event.target instanceof Element && (documentRoot.contains(event.target) || ribbon.contains(event.target)) &&
        (!event.target.closest('input,textarea,select') || event.target.hasAttribute('data-word-paper-text')))) {
      event.preventDefault();
      event.stopPropagation();
      wordSearch.advanced(key === 'h', true, key === 'g');
    } else if (key === 's') {
      event.preventDefault();
      if (document.path && !event.shiftKey) app.act(save);
      else saveCurrentAs();
    } else if ((document.format === 'docx' && (event.target === documentRoot
      || event.target instanceof HTMLElement && documentRoot.contains(event.target) &&
        (event.target.hasAttribute('data-word-paper-text') || !event.target.closest('input,textarea,select,[contenteditable=true]:not(.document-body)') &&
          !!event.target.closest('[data-word-picture],[data-word-graphic],[data-word-group-member]')))
      || !textInput) && (key === 'z' || key === 'y')) {
      event.preventDefault();
      command({ direction: key === 'y' || event.shiftKey ? 'redo' : 'undo' });
    }
  });

  function finalPrompt(mark:boolean) {
    if (document?.format!=='docx'||tab.readOnly||host.querySelector('dialog.word-final-prompt[open]')) return;
    const dialog=element('dialog','editor-close-dialog word-final-prompt');
    const title=local(mark?['标记为定稿','Mark as final']:['继续编辑','Edit anyway']);
    dialog.setAttribute('aria-label',title);
    const actions=element('div','actions');
    const cancel=button(app.tr('cancel'),()=>dialog.close(),undefined,'flat-button');
    actions.append(cancel,button(title,()=>{
      dialog.close();
      app.act(async()=>{
        if (document?.mode==='read') await switchDocumentMode();
        if (document?.format!=='docx'||document.mode!=='edit'||mark===wordFinal()) return;
        await applyCommand({command:{kind:'word.setCustomProperty',name:finalProperty()?.name??'_MarkAsFinal',
          ...(mark?{valueType:'bool',value:true}:{remove:true})}});
      });
    },undefined,'primary-button'));
    dialog.append(element('header','',title),element('p','',local(mark?
      ['保存后，打开文档时会提示已定稿。任何有编辑权限的人都可以移除此标记。','Save to show a final notice on open. Anyone with editing rights can remove it.']:
      ['仅移除定稿标记，密码和限制编辑设置继续有效。','Remove the final mark. Passwords and editing restrictions remain in effect.'])),actions);
    host.append(dialog);
    dialog.addEventListener('close',()=>dialog.remove(),{once:true});
    dialog.showModal();
    cancel.focus();
  }
  const mode = button(app.tr('edit'), () => {
    if (wordFinal() && document?.mode==='read') {finalPrompt(false);return}
    app.act(switchDocumentMode);
  },'eye','document-mode');
  async function switchDocumentMode(preservePosition=false) {
    if (!document || switchingMode || tab.readOnly) return;
    switchingMode = true;
    mode.setAttribute('aria-busy', 'true');
    try {
      const prepareWordMode = wordMode?.begin();
      const restoreSlideMode = deckEditor?.beginModeChange();
      await commitInput(true);
      await pendingMutation;
      const edit = document.mode === 'read';
      if (workbookSurface && !workbookSurface.input.changeMode(edit)) return;
      const restoreWordMode = prepareWordMode?.(edit, document.revision);
      const switchPdf = pdfSurface?.edits.switchMode(edit, preservePosition, document.revision);
      deckEditor?.captureMode(edit);
      const wordModeRevision = document.format === 'docx' ? document.revision : undefined;
      let updated: View | undefined;
      try {
        updated = await app.api<View>('document.mode', {
          ...scope, edit, ...(wordModeRevision!==undefined?{revision:wordModeRevision}:{}),
        });
      } catch (error) {
        if (!edit || !deckEditor) throw error;
        updated = await deckEditor.requestEditing(document, error);
      }
      if (!updated || disposed) return;
      document = updated;
      app.rememberEditorMode(updated.format, updated.mode);
      switchPdf?.(updated.revision);
      const finishWordMode = restoreWordMode?.(updated.revision);
      try { await load() }
      finally { finishWordMode?.() }
      restoreSlideMode?.(edit);
    } finally {
      deckEditor?.clearMode();
      switchingMode = false;
      mode.removeAttribute('aria-busy');
    }
  }
  const download = button(app.tr('download'), () => app.act(async () => {
    const original = pdfSurface?.download();
    const saved = await app.api<{ id: string }>('document.download', original?.request ?? scope);
    const url = await app.objectUrl(saved.id);
    const link = element('a'); link.href = url; link.download = original?.name ?? document?.name ?? tab.name; link.click();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }), 'download');
  const copy = button(app.tr('copy'), () => app.act(async () => {
    const selection = window.getSelection();
    const selected = document?.format === 'docx' ? editorUI.get('docx').plainWordSelection(documentRoot, selection)
      : selection?.anchorNode && documentRoot.contains(selection.anchorNode) ? selection.toString() : '';
    const copied = selected || lastFoundText;
    if (copied) await navigator.clipboard.writeText(copied);
  }), 'copy');
  const viewEvents = new AbortController();

  copy.addEventListener('pointerdown', event => event.preventDefault());
  actions.append(copy, download, mode);

  const officeFontWarnings = (): string[] => document?.format === 'docx' ? editorUI.get('docx').missingWordFonts(wordTypography)
    : deckEditor?.projection.missingFonts() ?? [];
  const wordFontWarning = button(local(['缺失字体','Missing fonts']), event => {
    app.popups.menu(event.currentTarget as HTMLElement, officeFontWarnings().map(name => {
      const target = document?.format === 'docx' ? documentRoot.querySelector<HTMLElement>(
        '[data-word-declared-font="' + CSS.escape(name) + '" i]') : undefined;
      return {
        label: target ? name + ' → ' + editorUI.get('docx').wordFontReplacement(name, wordTypography) : name, disabled: !target,
        run: () => {
          const line = target?.closest<HTMLElement>('[data-paragraph]');
          if (!target || !line) return;
          target.scrollIntoView({block:'center',inline:'nearest'});
          const range = window.document.createRange();
          range.selectNodeContents(target);
          window.getSelection()?.removeAllRanges();
          window.getSelection()?.addRange(range);
        },
      };
    }), { caption: local(['缺失字体可能改变版式','Missing fonts can change the layout']) });
  }, undefined, 'word-font-warning');
  wordFontWarning.hidden = true;
  status.insertBefore(wordFontWarning, wordDirtyStatus);
  function syncWordFontWarning(): void {
    const missing = officeFontWarnings();
    const failed=document?.format==='docx'?wordTypography?.failedFaces??[]:[];
    wordFontWarning.hidden = missing.length===0&&!failed.length;
    wordFontWarning.title=failed.length?local(['未能载入嵌入字体，已使用替代字体','Embedded font failed to load. Using a fallback'])+' '+failed.join(', '):'';
    wordFontWarning.textContent = missing.length?local(['缺失字体','Missing fonts']) + ' ' + missing.length:
      local(['嵌入字体载入失败','Embedded font failed to load'])+' '+failed.length;
  }
  function saveCurrentAs(): void {
    app.act(async () => {
      if (document?.format === 'pptx') await deckEditor.flush();
      else await commitInput(true);
      if (document?.format === 'docx') {
        await equations.commit();
      }
      await pendingMutation;
      if (!document) return;
      const protection = document.format === 'pptx' ? snapshot.modificationProtection : undefined;
      const notice = protection === 'unsupported'
        ? local(['副本将保留原修改限制。当前无法验证修改密码，副本仍只能预览。',
          'The copy will keep its editing restrictions. This password method cannot be verified here. The copy will remain view-only.'])
        : protection === 'hash' ? local(['副本将保留修改密码。重新打开后，编辑前需再次验证。',
          'The copy will keep its modify password. Verify it again to edit after reopening.']) : undefined;
      app.saveDocumentAs(scope, document, load, document.format === 'docx' ? text(obj(snapshot.wordPackage).expectedExtension) : undefined, notice);
    });
  }
  const quickSave = button(app.tr('save'), () => {
    if (document?.path) app.act(save);
    else if (document) saveCurrentAs();
  }, 'save');
  const undo = button(app.tr('undo'), () => command({ direction: 'undo' }), 'undo-2');
  const redo = button(app.tr('redo'), () => command({ direction: 'redo' }), 'redo-2');
  const shortcutPrefix = navigator.platform.startsWith('Mac') ? '⌘' : 'Ctrl+';
  for (const [action, shortcut] of [[quickSave, 'S'], [undo, 'Z'], [redo, navigator.platform.startsWith('Mac') ? '⇧Z' : 'Y']] as const) {
    action.dataset.hint = action.getAttribute('aria-label') + ' · ' + shortcutPrefix + shortcut;
  }
  async function openLocalWordDocument(path: string) {
    await commitInput(true);
    await pendingMutation;
    if (disposed) return;
    await app.openPath(path, tab.workspaceId, undefined, tab);
    if (!disposed && app.activeEditorFile()?.localFile === path) editorUI.get('docx').rememberWordDocument(app, tab.workspaceId, path);
  }
  function wordTemplateChoice():MenuAction {
    const label=local(['本机上的模板…','Templates on this computer…']);
    return {label,icon:'file-text',run:()=>{
      const cancelled=wordWorkspace.wordFileReturn();
      openPathPicker(app,{
        kind:'file',title:label,accept:local(['新建','Create']),workspace:tab.workspaceId,
        path:tab.localFile,accepts:name=>/\.dotx$/iu.test(name),cancelled,
        confirm:async ([path])=>{
          await commitInput(true);await pendingMutation;
          if(!disposed&&document?.format==='docx')await app.newWordDraft(tab,undefined,path);
        },
      });
    }};
  }
  function chooseLocalWordDocument() {
    editorUI.get('docx').openWordDocument(app, tab.workspaceId, openLocalWordDocument, wordWorkspace.wordFileReturn());
  }
  function wordSourceAction(run: (source: View, signal: AbortSignal) => HTMLDialogElement | undefined) {
    return () => app.act(async () => {
      const id = document?.id;
      const restore = wordWorkspace.wordFileReturn();
      await commitInput(true);
      await pendingMutation;
      if (document?.format !== 'docx' || document.id !== id || !request || request.signal.aborted) return;
      const signal = request.signal;
      const modal = run(document, signal);
      modal?.addEventListener('close', () => {
        if (document?.id === id && !signal.aborted && !window.document.querySelector('dialog[open]')) restore();
      }, { once:true, signal });
    });
  }
  const encryptCopy = wordSourceAction((source, signal) =>
    openOfficePackageProtection(app, scope, source, signal, path => app.openPath(path, tab.workspaceId, undefined, tab)));
  const wordDetails = (page: 'protection' | 'properties') => wordSourceAction((source, signal) => {
    const revision=source.revision;
    return editorUI.get('docx').openWordFileDetails(app, source, snapshot, signal, page, encryptCopy, source.mode === 'edit'
      ? () => ribbon.querySelector<HTMLButtonElement>('[data-office-tab="review"]')?.click() : undefined, {
        diskSize:source.path ? async()=>{
          const inspected=await invoke(app,'file_inspect',{path:source.path},scope.workspace,signal);
          return obj(inspected.value).size;
        } : undefined,
        rename:source.mode==='edit' && wordEditable() ? async value=>{
          if (signal.aborted || document?.id!==source.id || document.revision!==revision || !wordEditable())
            throw new Error(local(['文稿已改变，请重新打开属性。','The document changed. Reopen Properties.']));
          await applyCommand({command:{kind:'word.setCoreProperty',name:'title',value}});
        } : undefined,
      });
  });
  const wordVersions = (page: WordVersionPage) => wordSourceAction((source, signal) =>
    openOfficeFileVersions(app, scope, source, signal, openWordVersionCopy, {
      format: 'docx', compare: showWordDiskComparison, page, preview: editorUI.get('docx').wordVersionPreview,
    }));
  const wordBackupStatus=button(local(['本地备份开','Local backup on']),wordVersions('backup'),undefined,'flat-button word-backup-status');
  wordBackupStatus.textContent=local(['本地备份开','Local backup on']);
  wordBackupStatus.dataset.hint=local(['覆盖保存更改时保留上一版。查看本地备份。','Keep the previous version when overwriting a changed document. View local backup.']);
  wordBackupStatus.setAttribute('aria-haspopup','dialog');
  wordBackupStatus.hidden=true;
  wordBackupStatus.onmousedown=event=>{if(event.button===0)event.preventDefault()};
  status.insertBefore(wordBackupStatus,wordDirtyStatus);
  function showProperties() {
    display.properties = true;
    syncDisplay();
    renderInspector();
    syncRibbon();
  }
  function propertiesAction(): MenuAction {
    return { label: local(['文档属性', 'Document properties']), icon: 'info', separated: true, run: showProperties };
  }
  function fileCommands():WordFileAction[] {
    if(!document)return [];
    const item = document;
    const slides = deckEditor?.files.menu(item);
    const wordSeal = item.format === 'docx' ? list(obj(snapshot.wordPackage).signatures) : [];
    return [
      ...(slides?.documents ?? []),
      ...(wordSeal.length ? [{
        label: local(['原始签名', 'Original signature']) + ' · ' + wordSeal.map(signature => editorUI.get('docx').wordSignatureStatus(signature, local)).join(' · '),
        icon: 'shield-check', disabled: true, disabledReason: local(['原始签名仅供查看', 'The original signature is read-only']), run: () => undefined,
      }] : []),
      ...(item.format==='docx' ? [{
        fileCommand: 'new' as const, label:local(['新建…','New…']),icon:'file-plus',run:newWordDraft,children:[wordTemplateChoice()],
      },{
        fileCommand: 'open' as const, label:local(['打开','Open']), icon:'folder-open', run:chooseLocalWordDocument,
      }]:[]),
      { fileCommand: 'save' as const, label: app.tr('save'), icon: 'save', run: () => quickSave.click() },
      { fileCommand: 'saveAs' as const, label: app.tr('saveAs'), icon: 'save-all', run: saveCurrentAs },
      ...(workbookSurface?.files.exports() ?? []),
      ...(item.format==='pdf' ? [] : [{
        label:local(['兼容性检查','Compatibility check']),icon:'file-check',
        run:()=>app.act(async()=>{
          if (item.format==='pptx') await deckEditor.flush();
          else await commitInput(true);
          await pendingMutation;
          if (!disposed && document?.id===item.id && request && !workbookSurface?.input.drafting) {
            const selected = deckEditor?.compatibilityTarget();
            openOfficeReview(app,scope,document,request.signal,selected);
          }
        }),
      }]),
      ...(item.format==='docx' && window.mokrew?.wordPrintPdf ? [{fileCommand: 'pdf' as const, label:local(['导出 PDF','Export PDF']),
        icon:'file-down',run:()=>app.act(()=>printWordDocument(undefined, 'pdf'))},
        {fileCommand: 'image' as const, label:local(['导出页面图片','Export page images']),icon:'image',run:()=>app.act(()=>printWordDocument(undefined, 'images'))}]:[]),
      ...(item.format === 'docx' ? [{
        fileCommand: 'protect' as const, label: local(['文档加密', 'Document encryption']), icon: 'lock', run: wordDetails('protection'),
        protectedCopy: {label:local(['保护 Word 副本','Protect a Word copy']),icon:'lock',run:encryptCopy},
        children: [
          {label:local(['文档加密','Document encryption']),icon:'shield',run:wordDetails('protection')},
          {label:local(['密码加密','Encrypt with password']),icon:'lock',run:encryptCopy},
          {label:local(['属性…','Properties…']),icon:'info',run:wordDetails('properties')},
        ],
      }, {
        label: local(['验证 XML 模式', 'Validate XML schema']), icon: 'file-check', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeSchemaValidation(app, scope, document.name, request.signal);
        }),
      }, {
        label: local(['转换一致性类别', 'Convert conformance class']), icon: 'git-compare', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          const family = obj(snapshot.wordPackage).schemaFamily;
          if (document && request && (family === 'strict' || family === 'transitional'))
            editorUI.get('docx').openWordConformanceDialog(app, scope, document, family, request.signal, openWordVersionCopy);
        }),
      }, {
        fileCommand: 'history' as const, label: local(['备份与恢复', 'Backup and recovery']), icon: 'history', run: wordVersions('history'),
        children: [
          {label:local(['本地备份','Local backup']),icon:'folder-open',run:wordVersions('backup')},
          {label:local(['备份管理','Manage backups']),icon:'files',run:wordVersions('manage')},
          {label:local(['本地历史版本','Local version history']),icon:'history',run:wordVersions('history')},
        ],
      }, {
        fileCommand: 'reviewCopy' as const, label: local(['保存审阅副本', 'Save reviewed copy']), icon: 'files', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) saveOfficeVersionCopy(app, scope, document, 'word-reviewed', request.signal, openWordVersionCopy);
        }),
      }, {
        fileCommand: 'inspect' as const, label: local(['检查文档', 'Inspect document']), icon: 'clipboard-check', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) editorUI.get('docx').openWordDocumentInspection(app, scope, document.name, request.signal, wordReview.caption,
            wordEditable() ? native => applyCommand({ command: native }) : undefined);
        }),
      }, {
        label: local(['自定义属性', 'Custom properties']), icon: 'list-plus', disabled: !wordEditable(),
        disabledReason: local(['进入编辑模式后可修改属性', 'Enter edit mode to edit properties']), run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeCustomProperties(app, document.name, list(obj(obj(snapshot.wordPackage).properties).custom),
            request.signal, native => applyCommand({ command: native }), draft => ({ kind: 'word.setCustomProperty', ...draft }));
        }),
      }] : []),
      ...(slides?.tools ?? []),
      ...(item.format==='docx'?[{fileCommand: 'print' as const, label:local(['打印','Print']),icon:'printer',run:()=>app.act(()=>printWordDocument(undefined, 'print'))}]:[]),
      ...(workbookSurface ? workbookSurface.files.printActions() : [
        { fileCommand: 'preview' as const, label: app.tr('printPreview'), icon: 'printer', separated: true, run: () => app.act(printDocument) },
        ...(item.format === 'docx' ? [] : [{ label: local(['打印', 'Print']), icon: 'printer', run: () => app.act(printDocument) }]),
      ]),
      { fileCommand: 'download' as const, label: local(['下载原格式', 'Download in original format']), icon: 'download', run: () => download.click() },
      ...(pdfSurface?.fileActions() ?? []),
      propertiesAction(),
    ];
  }
  const fileMenu = button(local(['文件', 'File']), event => {
    if(!document)return;
    const item=document;
    const actions=fileCommands();
    const anchor = event.currentTarget as HTMLElement;
    if (item.format === 'docx') {
      const extension=text(obj(snapshot.wordPackage).expectedExtension);
      editorUI.get('docx').openWordFileMenu(app, anchor, actions, editorUI.get('docx').wordRecentDocuments(app, tab.workspaceId),
        path => app.act(() => openLocalWordDocument(path)), wordWorkspace.wordFileReturn(), () => app.act(() => printWordDocument(undefined, 'manual')),
        /^\.do[ct][xm]$/iu.test(extension)?extension:/\.do[ct][xm]$/iu.exec(item.name)?.[0]??'.docx');
      return;
    }
    if (workbookSurface) return workbookSurface.files.menu(anchor, actions);
    app.popups.menu(anchor, actions, { toolbar: deckEditor?.files.recent() });
  }, undefined, 'office-file-menu');
  fileMenu.addEventListener('mousedown', event => {
    if (document?.format === 'docx' && event.button === 0) event.preventDefault();
  });
  fileMenu.append(icon('chevron-down'));
  fileMenu.setAttribute('aria-haspopup', 'menu');
  const wordDirectPrint=button(local(['打印','Print']),()=>app.act(()=>printWordDocument(undefined, 'print')),'printer','word-quick-extra');
  wordDirectPrint.dataset.wordDirectPrint='';
  const wordQuickPrint = button(app.tr('printPreview'),()=>app.act(()=>printDocument()),'printer','word-preview-button');
  wordQuickPrint.append(icon('search'));
  wordQuickPrint.dataset.hint+=' · '+(navigator.platform.startsWith('Mac')?'⌘⌥P':'Ctrl+Alt+P');
  const wordQuickSaveAs = button(app.tr('saveAs'),saveCurrentAs,'save-all','word-quick-extra');
  const wordQuickPdf = button(local(['导出 PDF','Export PDF']),()=>app.act(()=>printWordDocument(undefined, 'pdf')),'file-down','word-quick-extra');
  const quickNew=button(local(['新建','New']),newWordDraft,'file-plus','word-quick-extra');
  const quickOpen=button(local(['打开','Open']),chooseLocalWordDocument,'folder-open','word-quick-extra');
  const quickDuplex=button(local(['手动双面打印','Manual duplex printing']),()=>app.act(()=>printWordDocument(undefined,'manual')),'printer','word-quick-extra word-quick-duplex');
  const quickDirect=button(local(['直接打印','Quick print']),()=>app.act(()=>printWordDocument(undefined,'quick')),'printer','word-quick-extra word-quick-direct');
  quickDirect.append(icon('zap'));
  quickDuplex.append(icon('copy'));
  wordDirectPrint.dataset.hint+= ' · '+shortcutPrefix+'P';
  wordQuickPdf.dataset.hint=local(['输出为 PDF','Export PDF']);
  const quickPrint = button(local(['快速打印', 'Quick print']), () => app.act(() => printDocument()), 'printer');
  quickPrint.hidden=true;
  const officeRibbon = createOfficeRibbon(app, ribbon, app.storage(':office-ribbon:' + id), fileMenu, [quickSave, quickPrint, undo, redo],
    () => document?.format === 'docx' ? 'word' : document?.format === 'xlsx' ? 'sheet' : document?.format === 'pptx' ? 'slide'
      : document?.format === 'pdf' ? 'pdf' : undefined, () => wordWorkspace.wordFileReturn(),[
        {id:'new',control:quickNew},{id:'open',control:quickOpen},
        {id:'save',control:quickSave,standard:true},
        {id:'pdf',control:wordQuickPdf,label:local(['输出为PDF','Export PDF']),standard:true,unavailable:!window.mokrew?.wordPrintPdf},
        {id:'print',control:wordDirectPrint,standard:true},{id:'preview',control:wordQuickPrint,standard:true},
        {id:'direct',control:quickDirect},{id:'manual',control:quickDuplex},
        {id:'undo',control:undo,label:local(['撤消','Undo']),standard:true},
        {id:'redo',control:redo,label:local(['恢复','Redo']),standard:true},
        {id:'save-as',control:wordQuickSaveAs},
      ], {
      commit: tab => pdfSurface?.window.commitTool(tab),
      refresh: () => pdfSurface?.refreshTool(),
    });
  const tools = new OfficeTools(app, async native => {
    if (pdfSurface) return applyCommand({ edit: native });
    if (document?.format === 'docx') return wordEditing.dispatch(native, () => officeRibbon.activate('table'));
    if (document?.format === 'pptx') return deckEditor.dispatch(native);
    await applyCommand({ command: native });
  });
  function show(area: OfficeDisplay): boolean {
    if (pdfSurface) return pdfSurface.window.shown(area);
    if (deckEditor) return deckEditor.shown(area);
    return display[area] ?? false;
  }
  function toggle(area: OfficeDisplay): void {
    if (pdfSurface) return pdfSurface.window.toggle(area);
    const closingWordInspector = area === 'properties' && document?.format === 'docx' && show(area);
    const reflowHidden = area==='marks' && document?.format==='docx' && wordEditable()
      && !!documentRoot.querySelector('[data-word-hidden-run]');
    if (reflowHidden && wordEditing.typing.events.composing) return;
    const keepDrawingSelection = closingWordInspector && wordObjectInspector && drawing.grouping.ids().length > 0;
    let wordRange = (closingWordInspector && !keepDrawingSelection) || reflowHidden ? currentWordRange() : undefined;
    if (closingWordInspector && wordObjectInspector) {
      drawing.grouping.cancelBox();
      inspector.replaceChildren();
      if (!keepDrawingSelection && !wordRange && wordTarget.paragraph?.id) {
        const id=text(wordTarget.paragraph.id);
        wordRange=editorUI.get('docx').wordParagraphSelection(id,0,0);
      }
    }
    if (closingWordInspector) wordObjectInspector = false;
    const restoreSheetFocus = area === 'properties' ? workbookSurface?.inspector.beforeToggle() : undefined;
    display[area] = !show(area);
    if (area === 'navigation' && document?.format === 'docx' && wordNav.mode === 'find') {
      if (display[area]) wordNav.refreshSearch();
      else if (!wordSearch.open) wordSearch.dismiss();
    }
    localStorage.setItem(displayKey, JSON.stringify(display));
    if (reflowHidden) {
      wordViewportToRestore = pagination.anchor();
      content();
    }
    syncDisplay();
    renderInspector();
    syncRibbon();
    if (keepDrawingSelection) drawing.grouping.focusSelection();
    else if (wordRange) wordTargets?.place(wordRange, true);
    restoreSheetFocus?.();
  }
  function sideTitle(caption: Caption, area: 'navigation' | 'properties'): HTMLElement {
    const title = element('div', 'office-side-title');
    const close = button(local(['关闭窗格', 'Close pane']), () => {
      if (deckEditor) deckEditor.closePane(area);
      else toggle(area);
    }, 'x');
    title.append(element('span', '', local(caption)), close);
    return title;
  }
  const navigationTitle = sideTitle(['导航', 'Navigation'], 'navigation');
  navigation.append(navigationTitle, navContent);
  const propertiesTitle = sideTitle(['属性', 'Properties'], 'properties');
  let wordFold: ReturnType<typeof mountWordPropertyFold> | undefined;
  inspector.id = 'office-properties-' + crypto.randomUUID();
  properties.append(propertiesTitle, inspector);
  const showPropertiesWidth = mountPaneWidth(workspace, properties, viewEvents.signal, {
    key: () => app.storage(document?.format === 'xlsx' ? ':sheet-properties-width'
      : document?.format === 'pptx' ? ':slide-properties-width' : document?.format === 'pdf' ? ':pdf-properties-width' : ':word-properties-width'),
    label: () => local(['调整属性窗格宽度', 'Resize properties pane']),
    className: 'office-pane-grip', property: '--office-properties-width',
    side: 'end', pointerFocus: 'preserve', minWidth: 135, maxWidth: available => available * .44,
  });
  const rulerTrack = element('div', 'office-ruler-track');
  rulerTrack.append(...Array.from({ length: 40 }, (_, index) => element('span', '', String(index))));
  ruler.append(rulerTrack);
  let writing:{scrollTop:number;scrollLeft:number;ribbon:{current:string;folded:boolean};range?:WordHistorySelection}|undefined;
  const writingExit=button(local(['退出写作模式','Exit focus mode']),endWriting,undefined,'flat-button word-writing-exit');
  writingExit.hidden=true;
  const tempRibbon=button(local(['暂显功能区 F10','Show ribbon F10']),toggleWritingRibbon,undefined,'flat-button word-writing-tools');
  tempRibbon.hidden=true;
  status.insertBefore(writingExit,wordDirtyStatus);

  const writingReveal=button(local(['显示写作工具栏','Show focus mode ribbon']),toggleWritingRibbon,'chevron-down','word-writing-reveal');
  writingReveal.addEventListener('pointermove',event=>{
    if (writing && !event.buttons && host.dataset.wordWriting==='paper') toggleWritingRibbon();
  });
  host.append(writingReveal);
  status.insertBefore(tempRibbon,writingExit);
  function focusWritingCaret() {
    if(!writing||disposed)return;
    const range=currentWordRange()??writing.range;
    if (!range||!wordTargets?.place(range,true)) documentRoot.focus({preventScroll:true});
  }
  function beginWriting() {
    if (writing) {endWriting();return}
    if (document?.format!=='docx'||!wordEditable()) return;
    writing={scrollTop:documentRoot.scrollTop,scrollLeft:documentRoot.scrollLeft,ribbon:officeRibbon.snapshot(),range:currentWordRange()};
    host.dataset.wordWriting='paper';
    wordWindowCommands.sync();
    writingExit.hidden=tempRibbon.hidden=false;
    focusWritingCaret();
  }
  function toggleWritingRibbon() {
    if (!writing) return;
    const reveal=host.dataset.wordWriting==='paper';
    host.dataset.wordWriting=reveal?'ribbon':'paper';
    if (reveal) officeRibbon.activate('home');
    tempRibbon.setAttribute('aria-pressed',String(reveal));
    focusWritingCaret();
  }
  function endWriting() {
    if (!writing) return;
    const prior=writing;
    delete host.dataset.wordWriting;
    writingExit.hidden=tempRibbon.hidden=true;
    tempRibbon.removeAttribute('aria-pressed');
    writing=undefined;
    wordWindowCommands.sync();
    officeRibbon.restore(prior.ribbon);
    requestAnimationFrame(()=>{
      if (disposed || writing) return;
      if (wordEditable()) {
        const target=currentWordRange()??prior.range;
        if (!target||!wordTargets?.place(target,true)) documentRoot.focus({preventScroll:true});
      }
      documentRoot.scrollTo(prior.scrollLeft,prior.scrollTop);
    });
  }
  host.addEventListener('keydown',event=>{
    if (!writing ||event.isComposing||event.defaultPrevented||host.querySelector('dialog[open]')||
        window.document.querySelector('.menu[role=menu],.form-popover,.office-command-search')||
        event.target instanceof Element && event.target.closest('input,textarea,select,[role=menu]')) return;
    if (event.key==='F10'&&!event.shiftKey || event.key==='Escape') {
      event.preventDefault();event.stopPropagation();
      if (event.key==='F10'||host.dataset.wordWriting==='ribbon') toggleWritingRibbon();
      else endWriting();
    }
  },{capture:true,signal:viewEvents.signal});
  const wordPrintButton = button(app.tr('printPreview'), () => app.act(() => printDocument()), 'printer');
  const wordNavigation = button(local(['文档导航', 'Document navigation']), () => toggle('navigation'), 'panel-left');
  const setWordLayout = (layout: WordLayout) => {
    const range = wordSurface.visibleTextRange();
    wordViewportToRestore = pagination.anchor();
    wordLayout = wordLayout === layout ? 'pages' : layout;
    localStorage.setItem(wordLayoutKey, wordLayout);
    controls(); content();
    (layout === 'web' ? wordWebLayout : wordOutlineLayout).focus({ preventScroll: true });
    if (range) wordTargets?.place(range, true);
  };
  const wordWebLayout = button(local(['网页布局', 'Web layout']), () => setWordLayout('web'), 'globe');
  const wordOutlineLayout = button(local(['大纲视图', 'Outline view']), () => setWordLayout('outline'), 'list-tree');
  const toggleWordBreakRules = () => {
    if (document?.format !== 'docx' || wordEditing.typing.events.composing || wordStoryEdit) return;
    const range = wordSurface.visibleTextRange();
    wordViewportToRestore = pagination.anchor();
    pagination.toggleBreaks();
    controls();
    content();
    if (range) wordTargets?.place(range, true);
    pagination.reports.schedule();
  };
  const wordTone = button(local(['护眼色', 'Paper tint']), () => {
    wordPaperTone = !wordPaperTone;
    localStorage.setItem(wordToneKey, wordPaperTone ? 'warm' : 'original');
    syncDisplay();
  }, 'sun');
  const wordCommentsButton = button(local(['批注窗格', 'Comments pane']), () => wordComments.toggle(), 'message-square');
  const wordCompareButton = button(local(['比对 DOCX', 'Compare DOCX']), chooseWordComparison, 'files');
  function syncDisplay(): void {
    const edit = document?.mode === 'edit';
    if (pdfSurface) return pdfSurface.window.layout(showPropertiesWidth);
    ruler.hidden = !edit || !show('ruler');
    if (deckEditor) return deckEditor.layout(showPropertiesWidth);
    if (workbookSurface) return workbookSurface.inspector.layout(show('properties'), showPropertiesWidth);
    workspace.toggleAttribute('data-word-nav-right',document?.format==='docx' && wordNav.side==='right');
    navigation.hidden = !edit && document?.format !== 'docx' || !show('navigation');
    wordNavigation.setAttribute('aria-pressed', String(document?.format === 'docx' && show('navigation')));
    if (document?.format === 'docx') wordPairButton.setAttribute('aria-pressed',String(wordPair.paired()));
    wordWebLayout.setAttribute('aria-pressed', String(wordLayout === 'web'));
    wordOutlineLayout.setAttribute('aria-pressed', String(wordLayout === 'outline'));
    wordTone.setAttribute('aria-pressed', String(wordPaperTone));
    if (document?.format === 'docx') workspace.dataset.wordPaperTone = wordPaperTone ? 'warm' : 'original';
    else delete workspace.dataset.wordPaperTone;
    if (document?.format === 'docx') wordCommentsButton.setAttribute('aria-pressed', String(wordComments.open));
    properties.hidden = !edit || !show('properties') || document?.format === 'docx' && wordComments.open;
    const foldedProperties = wordFold?.sync() ?? false;
    properties.toggleAttribute('data-word-properties-collapsed', foldedProperties);
    inspector.hidden = foldedProperties;
    showPropertiesWidth(!properties.hidden && !foldedProperties);
    rulerTrack.hidden = document?.format === 'docx';
    paperTools?.refreshRulers?.();
    workspace.toggleAttribute('data-word-table-gridlines', edit && document?.format === 'docx' && show('grid'));
    workspace.toggleAttribute('data-word-field-shading', edit && document?.format === 'docx' && show('fieldShading'));
    paperTools?.refreshMarks?.();
  }

  async function readOfficeFile(path: string, extensions: readonly string[], purpose?: 'word-field'): Promise<OfficeFile> {
    const mimeByExtension: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
      mp4: 'video/mp4', webm: 'video/webm', mp3: 'audio/mpeg', wav: 'audio/wav', m4a: 'audio/mp4', svg: 'image/svg+xml', ttf: 'font/ttf' };
    const name = path.split(/[\\/]/u).at(-1) ?? path;
    const extension = name.split('.').at(-1)?.toLowerCase() ?? '';
    if (extensions.length && !extensions.includes(extension)) throw new Error(local(['请选择支持的文件格式', 'Choose a supported file format']) + ' · ' + extensions.join(', '));
    const inspected = await invoke(app, 'file_inspect', { path, ...(purpose ? { sha256: true } : {}) }, scope.workspace);
    const file = obj(inspected.value);
    if (number(file.size) > 20 * 1024 * 1024) throw new Error(local(['插入的文件不能超过 20 MiB', 'Inserted files must be at most 20 MiB']));
    const asset = await app.api<{ id: string; file: string }>('resource.import', { path, workspace: scope.workspace });
    if (purpose && (!file.sha256 || file.sha256 !== asset.file))
      throw new Error(local(['源文件版本已变化，请重新选择文件', 'Source changed. Choose the file again.']));
    const blob = await app.resourceBlob(asset.id);
    const bytes = new Uint8Array(await blob.arrayBuffer());
    return { path,name,...(purpose ? { sourceSha256: asset.file } : {}),mime:mimeByExtension[extension] ?? blob.type ?? 'application/octet-stream',base64:encodeBase64(bytes) };
  }

  function chooseFile(caption: Caption, anchor: HTMLElement, extensions: readonly string[], run: (data: OfficeFile) => Promise<void>, purpose?:'word-field'): void {
    const target = deckEditor?.captureOverlay(anchor);
    openPathPicker(app,{ kind:'file',extensions,title:local(caption),accept:app.tr('confirm'),workspace:scope.workspace,
      confirm:async ([path]) => {
        target?.check();
        const data = await readOfficeFile(path, extensions, purpose);
        target?.check();
        await run(data);
      },
      cancelled: target?.restoreFocus,
      accepted: target && (() => { requestAnimationFrame(() => target.restoreFocus(true)); }),
    });
  }
  function chooseFiles(caption: Caption, extensions: readonly string[], run: (data: OfficeFile[]) => Promise<void>, anchor?: HTMLElement): void {
    const target = deckEditor?.captureOverlay(anchor);
    openPathPicker(app,{ kind:'file',extensions,multiple:true,title:local(caption),accept:app.tr('confirm'),workspace:scope.workspace,
      confirm:async paths => {
        target?.check();
        if (paths.length > 16) throw new Error(local(['每次最多导入 16 张图片','Import up to 16 pictures at a time']));
        const data: OfficeFile[] = [];
        let size = 0;
        for (const path of paths) {
          const next = await readOfficeFile(path,extensions);
          size += next.base64.length;
          if (size > 80 * 1024 * 1024) throw new Error(local(['所选图片超过导入大小上限','The selected pictures exceed the import limit']));
          data.push(next);
        }
        target?.check();
        await run(data);
      },
      cancelled: target?.restoreFocus,
      accepted: target && (() => { requestAnimationFrame(() => target.restoreFocus(true)); }),
    });
  }

  function searchForm(anchor: HTMLElement, replace?: boolean): void {
    if (pdfSurface) { pdfSurface.find.open(anchor); return }
    if (document?.format==='xlsx') { workbookSurface.search.show(anchor,replace); return }
    if (deckEditor) {
      if (replace) deckEditor.search.replace(anchor);
      else deckEditor.search.prompt(anchor, find);
      return;
    }
    app.form(anchor, [{ id: 'query', label: app.tr('find'), value: find.value },
      ...(replace ? [{ id: 'replacement', label: app.tr('replaceWith') }] : [])], async ({ query }) => {
      if (!query?.trim()) return;
      find.value = query;
      await findText(query);
    });
  }
  let wordView: WordWorkbench;
  let wordWorkspace: ReturnType<typeof createWordWorkspace>;
  const view: OfficeView = {
    tools, pageTools, show, toggle, file: chooseFile, files: chooseFiles,
    navigate: page => openPage?.(page), search: replace => searchForm(ribbon, replace),
  };

  // The ribbon can outlive a change of cell. Give its preview the same live
  // target as its style command. Context menus keep their explicit selection.
  function locateWordReview(id?: string, members?: string[], resolvedIndex?: number): void {
    const revision = list(obj(snapshot.word).revisions).find(item => item.id === id);
    const hits = members ?? (revision ? editorUI.get('docx').wordRevisionMembers(revision).map(member => text(member.id)) : []);
    if (id && !wordTargets?.locate(hits)) return;
    if (!id) documentRoot.querySelector('[data-word-revision-located]')?.removeAttribute('data-word-revision-located');
    wordReview.select(id, resolvedIndex);
    // The highlighted change and the Accept/Reject commands must switch
    // together. A later animation frame can replace a button during a click.
    scheduleRibbon();
    flushWordRibbon();
  }

  let paragraphLayout: ReturnType<typeof createWordParagraphLayout>;
  let beforeContents:WordHistorySelection|undefined;
  let outlineTools: ReturnType<typeof createWordOutlineTools>;
  let wordWebEditing = false;
  let wordWindowCommands: ReturnType<typeof createWordWindowCommands>;
  function toggleOutline() {
    switchWordEditLayout(outlineTools.enabled() ? 'pages' : 'outline');
  }
  function switchWordEditLayout(layout:WordLayout) {
    if (document?.format!=='docx' || document.mode!=='edit' || wordEditing.typing.events.composing || wordStoryEdit) return;
    const range = currentWordRange();
    wordViewportToRestore = pagination.anchor();
    if (outlineTools.enabled() !== (layout === 'outline')) outlineTools.toggle();
    wordWebEditing = layout === 'web';
    content();
    if (range) wordTargets?.place(range,true);
    syncRibbon();
    officeRibbon.activate(outlineTools.enabled()?'word-outline':'view');
  }
  let ribbonPaints=0;
  function syncRibbon(sameWordRun=false): void {
    if (document?.format === 'docx') wordWindowCommands.sync();
    if (document?.format!=='docx' || !wordEditable()) wordWorkspace?.stylesPane.close();
    if (document?.mode === 'edit') {
      undo.disabled = !document.canUndo;
      redo.disabled = !document.canRedo;
    }
    if (deckEditor) return deckEditor.refreshRibbon();
    if (!document || document.mode !== 'edit') {
      if (mountedFormat === 'docx') { paragraphLayout.update(); wordReview.hidePane() }
      return;
    }
    if (pdfSurface) return pdfSurface.window.refreshRibbon();
    const paperRange = document.format === 'docx' && wordEditable() ? currentWordRange() : undefined;
    if (paperRange) wordFocus.section = wordSurface.sectionAt(wordSurface.focusElement()) ?? wordFocus.section;
    const insertionPoint = paperRange && paperRange.start.paragraphId === wordTarget.paragraph?.id
      && paperRange.start.paragraphId === paperRange.end.paragraphId && paperRange.start.offset === paperRange.end.offset;
    const wordRibbonTarget = insertionPoint ? { ...wordTarget, typingFormat: wordEditing.typing.current?.paragraphId === paperRange.start.paragraphId
      && wordEditing.typing.current.offset === paperRange.start.offset ? wordEditing.typing.current.format : {} } : wordTarget;
    const tabs = document.format === 'docx' ? editorUI.get('docx').wordRibbon(wordView, wordEditing, wordSession, {
      wordFocus, wordPageEditor, grouping: drawing.grouping, outlineTools, paragraphLayout, wordStatusTools,
      writing: Boolean(writing), web: wordWebEditing, tinted: wordPaperTone,
      drawing: Boolean(drawing.borderMode || drawing.placing),
      usingDesktopBreaks: pagination.desktopBreaks,
      back: beforeContents, clearBack() { beforeContents = undefined },
      toggleOutline, beginWriting, toggleWordBreakRules, switchWordEditLayout, locateWordTarget: wordWorkspace.locateWordTarget,
      toggleTint() { wordTone.click(); syncRibbon() },
      finalPrompt, syncRibbon, fieldView: wordFields,
    }, wordSearch.advanced, obj(snapshot.word), wordWebEditing ? {...wordRibbonTarget, webLayout:true} : wordRibbonTarget, wordFocus.section, wordReview, wordComments,
      wordPageEditor.open, locateWordReview, {compare:chooseWordComparison, protect:wordDetails('protection')}, equations.ribbon(wordFocus.equation), wordPair, wordMailMerge, {
        count: wordWorkspace.openWordCount,
        select: wordActions.selectWordScope,
        copy: wordActions.copySelection.open, collected: wordActions.copySelection.summary(),
        presentation: anchor => {
          const selection = currentWordRange();
          editorUI.get('docx').showWordSelectionSlides(tools, anchor, selection ? editorUI.get('docx').wordSelectionSlides(list(obj(snapshot.word).blocks), selection) : []);
        },
      }, { active: drawing.crop?.drawingId, sizes:drawing.crop?.editor.sizes, originals:originalPictures,
        start: drawing.startCrop, apply: drawing.applyCrop, cancel: () => {
          const frame = drawing.crop?.frame;
          drawing.closeCrop();
          if (frame?.isConnected && frame.hasAttribute('data-selected')) frame.focus({preventScroll:true});
        } },
      drawing.placeTextBox, paperSelection.preview.previewWordColor, { pen:drawing.pen, mode: drawing.borderMode,
        toggle: mode => drawing.setBorder(drawing.borderMode === mode ? undefined : mode), preview: drawing.preview },wordMarks(),wordPageEditor.numbers)
      : workbookSurface.tabs();
    if (document.format === 'docx') wordReview.renderPane(workspace, center, list(obj(snapshot.word).revisions), locateWordReview);
    officeRibbon.update(tabs, sameWordRun && document.format==='docx');
    ribbonPaints++;
    renderInspector();
  }
  function refreshWordSelection(sameRun = false): void {
    if (ribbonFrame) cancelAnimationFrame(ribbonFrame);
    ribbonFrame = 0;
    syncRibbon(sameRun);
  }
  function flushWordRibbon(): void {
    if (document?.format !== 'docx' || !ribbonFrame) return;
    refreshWordSelection();
  }
  function scheduleRibbon(): void {
    if (document?.mode !== 'edit' || ribbonFrame) return;
    const hold = deckEditor?.holdRibbonPress();
    const refresh = () => {
      ribbonFrame = 0;
      if (disposed) return;
      if (hold?.()) {
        ribbonFrame = requestAnimationFrame(refresh);
        return;
      }
      if (holdWordRefresh?.()) return;
      if (pdfSurface?.holdRefresh()) return;
      syncRibbon();
    };
    ribbonFrame = requestAnimationFrame(refresh);
  }
  function renderInspector(): void {
    const property = (caption: Caption, value: string, parent: HTMLElement = inspector) => {
      if (!value) return;
      const entry = element('div', 'office-property');
      entry.append(element('span', 'muted', local(caption)), element('span', '', value));
      parent.append(entry);
    };
    if (document?.format === 'pptx') {
      deckEditor.panels.render(property);
      return;
    }
    if (pdfSurface) return pdfSurface.renderInspector(property);
    if (workbookSurface) return workbookSurface.inspector.render(property);
    const active = window.document.activeElement;
    const focusInInspector = active instanceof HTMLElement && inspector.contains(active);
    if (!document || properties.hidden || focusInInspector
      && (document.format !== 'docx' || !wordObjectInspector || active.matches('input,select,textarea'))) return;
    const heading = propertiesTitle.querySelector('span');
    if (heading) heading.textContent = local(document.format === 'docx' && wordObjectInspector ? ['选择窗格', 'Selection pane']
      : ['属性', 'Properties']);
    if (document.format === 'docx' && wordObjectInspector) {
      const revision = document.revision;
      editorUI.get('docx').renderWordObjects({
        inspector, documentRoot, wordTarget, grouping: drawing.grouping, wordPictures, wordGraphics, selectWord: paperSelection.selectWord,
        word: obj(snapshot.word), editable: wordEditable(), currentWordRange, tools,
        apply: async (command, range) => {
          if (disposed || document?.revision !== revision || !wordEditable()) return;
          await applyCommand({ command }, { word: range && { before: range, after: range } });
        },
      });
      return;
    }
    inspector.replaceChildren();
    property(['文件', 'File'], document.name);
    if (document.format === 'docx') {
      const revision = document.revision;
      editorUI.get('docx').renderWordInspector({
        inspector, documentRoot, wordTarget, wordView, paragraphs, wordPage: pagination.page, property,
        word: obj(snapshot.word), wordPackage: obj(snapshot.wordPackage),
        range: currentWordRange(), typing: wordEditing.typing.current?.format, editable: wordEditable(),
        current: () => !disposed && document?.revision === revision && wordEditable(),
        restore: range => wordTargets?.place(range, true), startWordPictureCrop: drawing.startCrop, previewWordColor: paperSelection.preview.previewWordColor,
        apply: (command, range) => applyCommand({ command }, { word: range && { before: range, after: range } }),
        prepareProperties: async () => {
          await commitInput(true);
          await pendingMutation;
          if (!disposed && document?.format === 'docx' && request && wordEditable()) {
            return { name: document.name, wordPackage: obj(snapshot.wordPackage), word: obj(snapshot.word), signal: request.signal };
          }
        },
      });
    }
  }

  function chooseWordComparison(): void {
    let reference: View | undefined;
    openPathPicker(app, {
      kind: 'file', title: local(['选择对照 DOCX', 'Choose DOCX to compare']), workspace: scope.workspace, accept: app.tr('confirm'),
      confirm: async ([path]) => {
        if (!/\.docx$/iu.test(path)) throw new Error(local(['请选择 DOCX 文档', 'Choose a DOCX document']));
        reference = await app.api<View>('document.open', { ...scope, path, editor: Boolean(tab.localFile) });
        if (reference.id === id) throw new Error(local(['请选择另一份 DOCX 文档', 'Choose another DOCX document']));
      },
      accepted: () => {
        if (!reference || disposed) return;
        const referenceId = reference.id;
        wordComparison?.dispose();
        wordComparison = editorUI.get('docx').openWordComparison(app, {
          editable: wordEditable,
          allowSwap: true,
          createReport: async report => { await app.newWordDraft(tab,report) },
          read: (granularity, signal, reversed) => app.api<WordComparison>('document.preview', {
            ...scope, view: 'compare-docx', granularity,
            ...(reversed ? { id: referenceId, referenceId: id } : { referenceId }),
          }, signal),
          merge: (value, ids, granularity) => applyCommand({ command: { kind: 'word.mergeComparison', referenceId,
            originalRevision: value.document.revision, referenceRevision: value.reference.revision, ids, granularity } }),
        });
      },
    });
  }

  const openWordVersionCopy = (path: string) => app.openPath(path, tab.workspaceId, undefined, tab);
  function showWordDiskComparison(version?: string): void {
    if (!document || !request || disposed) return;
    const source = document;
    const active = request.signal;
    let expectedVersion = version;
    wordComparison?.dispose();
    wordComparison = editorUI.get('docx').openWordComparison(app, {
      title: ['磁盘版本冲突', 'Disk version conflict'],
      columns: [['编辑器版本', 'Editor version'], ['磁盘版本', 'Disk version']],
      editable: () => false,
      read: (granularity, signal) => {
        const fileVersion = expectedVersion;
        expectedVersion = undefined;
        return app.api<WordComparison>('document.preview', {
          ...scope, view: 'compare-word-file-version', granularity, ...(fileVersion && { version: fileVersion }),
        }, signal);
      },
      action: {
        caption: ['保存审阅副本', 'Save reviewed copy'],
        run() { saveOfficeVersionCopy(app, scope, source, 'word-reviewed', active, async path => {
          wordComparison?.dispose();
          await openWordVersionCopy(path);
        }) },
      },
    });
  }

  async function downloadDocumentResource(resource: string, filename: string): Promise<void> {
    const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource }, request?.signal);
    const bytes = decodeBase64(asset.base64);
    downloadFile(new Blob([bytes], { type: asset.mime }), filename);
  }

  async function findText(value: string, backwards = false): Promise<void> {
    const query = value.trim();
    if (!query || !document) return;
    if (pdfSurface) return pdfSurface.find.step(query, backwards ? -1 : 1);
    if (document.format === 'pptx') return deckEditor.search.next(query, backwards);
    if (document.format === 'xlsx') return workbookSurface.search.next(query,backwards);
    if (document.format === 'docx') wordSearch.next(query);
  }
  async function printDocument(): Promise<void> {
    if (!document) return;
    if (document.format === 'docx') return printWordDocument();
    if (workbookSurface) return workbookSurface.files.print();
    if (document.format === 'pptx') {
      if (printPreviews.visible) return;
      commitInput();
      await pendingMutation;
      if (disposed || document?.format !== 'pptx' || printPreviews.visible) return;
      printPreviews.own(deckEditor.printPreview(document));
      return;
    }
    await pdfSurface?.print();
  }

  function paintWordSaveStatus(): void {
    const saving = wordSaveCount > 0;
    wordBackupStatus.hidden=document?.format!=='docx'||!document.path;
    wordBackupStatus.disabled=saving;
    wordDirtyStatus.hidden = document?.format !== 'docx' || !document.dirty && !saving;
    const label = saving ? local(['正在保存…', 'Saving…']) : local(['未保存', 'Unsaved']);
    if (wordDirtyStatus.textContent !== label) wordDirtyStatus.textContent = label;
    wordDirtyStatus.toggleAttribute('data-word-saving', saving);
  }
  function controls(): void {
    if (!document) return;
    if (observedPath !== document.path) {
      observedPath = document.path;
      app.observeFiles(host, observedPath ? [{ kind: 'file', path: observedPath }] : []);
    }
    bar.hidden = false;
    format.textContent = document.format.toUpperCase();
    const editable = document.mode === 'edit';
    finalBanner.hidden=!wordFinal();
    continueEditing.disabled=!!tab.readOnly;
    if ((!editable||document.format!=='docx'||wordFinal()) && writing) endWriting();
    const action = pdfSurface?.activity.sync(editable);
    if (mode.dataset.selected !== String(editable)) {
      mode.dataset.selected = String(editable);
      mode.setAttribute('aria-pressed', String(editable));
      updateIconButton(mode, action?.label ?? app.tr(editable ? 'read' : 'edit'),
        action?.icon ?? (editable ? 'pencil-line' : 'eye'));
    }
    mode.dataset.hint = action?.hint ?? app.tr(editable ? 'switchToRead' : 'switchToEdit');
    if (document.format === 'pptx') deckEditor.activity.sync();
    else if (!pdfSurface) app.markTabDirty(tab, document.dirty);
    const word = document.format === 'docx';
    wordPageStatus.hidden = wordCountStatus.hidden = !word;
    wordStatus?.refresh();
    paintWordSaveStatus();
    workbookSurface?.syncStatus(document);
    wordEditing?.proofing.sync();
    reading.hidden = editable;
    ribbon.hidden = !editable;
    workspace.dataset.editable = String(editable);
    host.dataset.officeFormat = document.format;
    if (deckEditor) deckEditor.syncMode(editable);
    else if (!editable) {
      const extra = document.format === 'docx' ? [wordNavigation, wordWebLayout, wordOutlineLayout, wordTone, wordPairButton, wordPrintButton, wordCompareButton, ...(list(obj(snapshot.word).comments).length ? [wordCommentsButton] : []),
        ...(list(obj(snapshot.word).revisions).length || list(obj(snapshot.word).comments).length ? [wordReview.modeButton()] : [])] : workbookSurface
        ? workbookSurface.readingTools() : pdfSurface.activity.readingTools();
      reading.replaceChildren(findField, ...extra, pageTools);
    }
    else reading.replaceChildren();
    syncDisplay();
  }

  function closeWordPageStory(): void {
    wordEditing?.clipboard.closeResult();
    const previous = wordStoryEdit;
    wordStoryEdit = undefined;
    wordBodyRange = undefined;
    wordSearch.changeStory();
    wordEditing.typing.navigate();
    content();
    // Restore the old viewport first. Edits made in a story can move the
    // body selection to another page, so reveal its current position last.
    if (previous) documentRoot.scrollTo(previous.bodyScroll);
    if (previous?.bodyRange) wordTargets?.place(previous.bodyRange, true);
  }
  function referenceAction(target: Element, separated = false): MenuAction | undefined {
    if (!document || document.mode !== 'edit') return;
    const anchor = document.format === 'docx'
      ? editorUI.get('docx').wordConversationAnchor(target, documentRoot, wordTarget, wordReview.projection)
      : document.format === 'xlsx' ? workbookSurface.capture(target)
      : document.format === 'pptx' ? deckEditor.references.capture(target)
      : pdfSurface.window.capture(target);
    if (!anchor) return;
    const reference: ConversationReference = { kind: 'document', documentId: id, revision: document.revision, version: document.version, anchor };
    return { label: app.tr('addToConversation'), icon: 'link', separated,
      run: () => app.act(() => app.addConversationReferences([reference])) };
  }

  function revealDocumentReference(): void {
    if (!document) return;
    const value = app.takeDocumentReference(id);
    if (!value) return;
    const { anchor } = value;
    if (anchor.format !== document.format || value.revision !== document.revision || (value.version && value.version !== document.version)) {
      app.showReferenceExcerpt(value, true);
      return;
    }
    if (anchor.format === 'docx') {
      const node = editorUI.get('docx').revealWordAnchor(anchor, documentRoot, openPage);
      if (!node) app.showReferenceExcerpt(value, true);
      else if (wordEditable()) paperSelection.selectWord(node, window.getSelection());
      return;
    }
    const revealed = anchor.format === 'xlsx' ? workbookSurface.reveal(anchor)
      : anchor.format === 'pptx' ? deckEditor.references.reveal(anchor)
      : pdfSurface.window.reveal(anchor);
    if (!revealed) app.showReferenceExcerpt(value, true);
  }

  documentRoot.addEventListener('contextmenu', event => {
    if (!(event.target instanceof Element) || event.defaultPrevented || document?.mode !== 'edit') return;
    if (document.format === 'pptx' && deckEditor.menus.open(event, event.target)) return;
    if (pdfSurface) return pdfSurface.window.contextMenu(event,event.target);
    if (document.format === 'docx') return wordActions.openMenu(event, event.target);
    const reference = referenceAction(event.target);
    if (!reference) return;
    event.preventDefault();
    app.popups.menu(cursor(event), [reference]);
  }, { signal: viewEvents.signal });

  function content(): void {
    deckEditor?.resetPages();
    workbookSurface?.resetGrid();
    const wordViewport = document?.format === 'docx' ? wordViewportToRestore ?? pagination.anchor() : undefined;
    if (document?.format === 'docx') {
      wordEditing.typing.events.cancel();
      paperSelection.preview.previewWordFont();
      wordWorkspace.wrapPreview.clear();
      paperSelection.clearWordInactiveSelection();
    }
    wordTargets = undefined;
    wordFocus.field = undefined;
    wordFocus.control = undefined;
    wordViewportToRestore = undefined;
    wordSearch?.invalidate();
    request?.abort();
    paperTools = undefined;
    const controller = new AbortController();
    request = controller;
    const editable = document?.mode === 'edit';
    pdfSurface?.reset(controller.signal);
    deckEditor?.resetControls(editable);
    wordActions?.copySelection.clear();
    wordSession?.formatBar?.();
    drawing?.closeCrop(false);
    const groupedObjects = drawing?.grouping.ids() ?? [], groupedMembers = drawing?.grouping.childIds() ?? [];
    const resumeGroupTab = groupedObjects.length && officeRibbon.snapshot().current==='word-shapes';
    drawing?.grouping.clear();
    documentRoot.replaceChildren();
    pageTools.replaceChildren();
    wordStatusTools.replaceChildren();
    if (document?.format === 'docx' && !navigation.hidden && navContent.childElementCount) {
      wordNav.remember();
    }
    navContent.replaceChildren();
    wordNodes.clear();
    wordTextBoxParagraphs.clear();
    wordControlParagraphs.clear();
    wordPageStoryParagraphs.clear();
    wordNoteParagraphs.clear();
    wordPictures.clear();
    wordGraphics.clear();
    wordFocus.page = undefined;
    wordPair?.setPrimaryPages();
    documentRoot.toggleAttribute('data-word-paper-editor', document?.format === 'docx' && wordEditable());
    if (documentRoot.hasAttribute('data-word-paper-editor')) {
      documentRoot.contentEditable = 'true';
      documentRoot.spellcheck = false;
      editorUI.get('docx').trackWordCaretOnResize(documentRoot, controller.signal);
    } else {
      documentRoot.removeAttribute('contenteditable');
      documentRoot.removeAttribute('spellcheck');
    }
    lastFoundText = '';
    openPage = undefined;
    switch (document?.format) {
      case 'docx': {
        const word = obj(snapshot.word);
        const flowMode = editable ? (outlineTools.enabled() ? 'outline' : wordWebEditing ? 'web' : undefined)
          : wordLayout !== 'pages' ? wordLayout : undefined;
        documentRoot.setAttribute('role', 'document');
        documentRoot.setAttribute('aria-label', document.name);
        documentRoot.dataset.wordReviewMode = wordReview.displayMode;
        paperTools = editorUI.get('docx').mountWordPaperTools(wordSession, wordEditing, {
          signal: controller.signal, editable, ruler, center, officeRibbon, wordActions, wordTablePen: drawing.pen,
          marks: wordMarks(), anchorAt: drawing.anchorAt, syncRibbon, exitBorderMode: drawing.setBorder,
          get borderMode() { return drawing.borderMode },
          get section() { return wordFocus.section },
          get story() { return wordStoryEdit },
          get drawing() { return Boolean(drawing.placing || drawing.crop) },
          showingMarks: () => show('marks'),
        });
        const prior = { ...wordTarget };
        const { pages, pagesView, noteTarget, foldedBlocks, openPage: jump } = pagination.mount(controller.signal, editable, flowMode);
        openPage = jump;
        wordPageEditor.mount(pages);
        wordTargets = editorUI.get('docx').mountWordPageTargets(wordSession, wordEditing, {
          signal: controller.signal, pages, pagesView, editable, flow: Boolean(flowMode), section: wordFocus.section,
          nav: wordNav, comments: wordComments, copies: wordActions.copySelection, tools: paperTools,
          partial: Boolean(pagination.prefix), pictureUrl, noteTarget,
          read: (resource, signal) => app.api('document.resource', { ...scope, resource, revision: document?.revision }, signal),
          compose: surface => pagination.renderWordPapers(word, surface, wordReview.mode === 'markup', false, true, foldedBlocks),
        });
        wordTargets.restore({ prior, grouping: drawing.grouping, groupedObjects, groupedMembers, wordViewport, restoreWordSelection: wordMode.restoring });
        if (wordEditable()) {
          wordWindowCommands.mount(wordStatusTools);
          wordEditing.proofing.mount(controller.signal);
        }
        wordMode.restored();
        break;
      }
      case 'xlsx':
        workbookSurface.mount({ signal: controller.signal, revision: document.revision, editable, picture: pic });
        break;
      case 'pptx':
        openPage = deckEditor.mount(document, controller.signal);
        break;
      case 'pdf':
        openPage = pdfSurface.window.mount(controller.signal);
        syncDisplay();
        break;
    }
    if (document?.format === 'docx') wordPair.rebuild();
    syncWordFontWarning();
    syncRibbon();
    if (resumeGroupTab && drawing.grouping.ids().length) officeRibbon.activate('word-shapes');
  }
  async function validateOfficeDraft(initial: Awaited<ReturnType<typeof get>>, signal: AbortSignal): Promise<typeof initial | undefined> {
    let value = initial;
    let approved: string | undefined;
    while (value.document.dirty && value.document.path) {
      if (signal.aborted) return;
      const { content: versions } = await app.api<{ content: WordSourceVersions }>(
        'document.preview', { ...scope, view: officeSourceVersionViews[value.document.format] }, signal);
      if (versions.revision !== value.document.revision || versions.loadedVersion !== value.document.version) {
        value = await get(undefined, signal);
        continue;
      }
      const disk = versions.disk.state === 'available' ? versions.disk.file.version : versions.disk.state;
      const observed = JSON.stringify([versions.source.path, versions.loadedVersion, versions.revision, disk]);
      if (!versions.conflict || approved === observed) return value;
      if (!await confirmOfficeDraftRestore(app, documentRoot, versions, signal, value.document.format)) return;
      approved = observed;
    }
    return value;
  }

  let mountedFormat: View['format'] | undefined;
  function mountControls(format: View['format']): void {
    if (format !== 'pdf') {
      pictures = editorUI.get(format).documentImages((resource, revision) =>
        app.api('document.resource', { ...scope, resource, ...(revision === undefined ? {} : { revision }) }),
        () => format === 'pptx' ? document?.revision : undefined);
      pictureUrl = pictures.url;
      pic = pictures.picture;
    }
    if (format === 'docx') {
      const word = editorUI.get('docx');
      wordSurface = word.createWordSelectionSurface(documentRoot, paragraphs, wordEditable);
      wordSession = {
        tab, ribbon, stopPlacement: () => drawing.cancelBox(),
        scope,
        get paintSignal() { return request?.signal },
        get pagination() { return pagination },
        get targets() { return wordTargets },
        get typography() { return wordTypography },
        get images() { return pictures },
        get package() { return obj(snapshot.wordPackage) },
        openPage: page => openPage?.(page),
        commitInline: commitInlineWordInput,
        refreshStatus: () => { wordStatus?.refresh(); scheduleRibbon() },
        app, host, documentRoot, lifetime: viewEvents.signal, paragraphs, wordSurface, wordTarget,
        wordEditable, currentWordRange, read: get,
        get inStory() { return Boolean(wordStoryEdit) },
        get review() { return wordReview },
        get markupRevision() { return wordMarkupRevision },
        get previewing() { return Boolean(wordMailMerge?.previewing) },
        graphics: wordGraphics, pictures: wordPictures, remember: rememberWordRange, locateReview: locateWordReview,
        finalizedProperty: () => wordFinal() ? text(finalProperty()?.name) : undefined,
        selectComment: id => wordComments.select(id),
        chooseGroup: frame => drawing.grouping.choose(frame, false),
        activateDrawing(tab) { flushWordRibbon(); officeRibbon.activate(tab) },
        get pending() { return pendingMutation },
        formsProtected: wordFormsProtected, overtype: () => wordStatus.overtype(), scheduleRibbon,
        history: direction => command({direction}),
        positions: revision => app.api('document.status', {...scope, wordFromRevision: revision}),
        reload: movement => load(true, undefined, movement),
        enqueue: prepareWord => applyCommand({}, { prepareWord }),
        get model() { return obj(snapshot.word) },
        get document() { return document },
        get selection() { return paperSelection },
        place: (range, reveal) => wordTargets?.place(range, reveal) ?? false,
        refreshMenu: () => wordWindowCommands?.sync(true),
        write: (edit, selection) => applyCommand(edit, { word: selection }),
      };
      wordEditing = word.createWordEditing(wordSession);
      drawing = word.createWordDrawingTools(wordSession, wordEditing, {
        officeRibbon, syncRibbon,
        updateObjects() { if (wordObjectInspector && !properties.hidden) renderInspector() },
        leaveParagraph: () => paragraphLayout.leave(),
        clearBorder: () => paperTools?.clearBorder?.(),
      });
      holdWordRefresh = word.mountWordControlHandoff(wordSession, wordEditing, properties, flushWordRibbon);
      wordMode = word.createWordEditMode(wordSession, wordEditing, {
        mode, anchor: () => pagination.anchor(),
        get bodyRange() { return wordStoryEdit?.bodyRange },
        leaveStory(anchor) { wordViewportToRestore = anchor; wordStoryEdit = undefined },
      });
      pagination = word.createWordPagination(wordSession, wordEditing, {
        savedWord, wordFocus, wordPageStatus, wordStatusTools, pageTools, flushWordRibbon, content, wordCountStatus,
        get blockingTool() { return !!(drawing.placing || drawing.crop || drawing.borderMode || drawing.grouping.boxActive()) },
        get ribbonPaints() { return ribbonPaints },
        invalidateText() {
          wordSearch.invalidate();
          lastFoundText = '';
          wordActions.copySelection.clear();
          paperTools?.refreshMarks?.();
          wordMode.restored();
        },
        refreshRibbon: refreshWordSelection,
        get layout() { return wordLayout },
        get fields() { return wordFields },
        get outline() { return outlineTools },
        get blocks() { return wordBlocks },
        get nav() { return wordNav },
        get pair() { return wordPair },
        showingMarks: () => show('marks'),
        refreshRulers: () => paperTools?.refreshRulers?.(),
        refreshStatus: () => wordStatus?.refresh(),
        restore: anchor => { wordViewportToRestore = anchor },
      });
      printWordDocument = word.createWordPrinter(wordSession, printPreviews);
      wordFields = word.createWordFieldController(wordSession, {
        wordFocus, content, syncRibbon,
        focusMissingReference: field => wordActions.focusMissingReference(field),
      });
      wordWorkspace = word.createWordWorkspace(wordSession, wordEditing, {
        view, navigation, properties, workspace, wordPreferenceKey, officeRibbon, syncDisplay, syncRibbon,
        get nav() { return wordNav },
        grouping: drawing.grouping,
        get objectsSelected() { return wordObjectInspector },
        selectObjects() {
          if (wordComments.open) wordComments.toggle();
          if (wordObjectInspector && show('properties')) { toggle('properties'); return }
          wordObjectInspector = true;
          if (!show('properties')) toggle('properties');
          else { renderInspector(); syncRibbon() }
        },
        toggleBox: drawing.toggleBox,
        goto: () => wordSearch.advanced(false, true, true),
        fieldSource: (...args) => chooseFile(...args, 'word-field'),
        exportPdf: () => printWordDocument(undefined, 'pdf'),
      });
      wordView = wordWorkspace.wordView;
      wordActions = word.createWordSelectionCommands(wordSession, wordEditing, {
        wordView, reading, navigation, properties, pen: drawing.pen, reference: referenceAction,
        settleFields: wordFields.settle, crop: drawing.startCrop, closeStory: closeWordPageStory,
        resource: resource => app.api('document.resource', { ...scope, resource }, request?.signal),
        get signal() { return request?.signal },
        statusAnchor: wordFontWarning,
        get equations() { return equations },
        get comments() { return wordComments },
        get previewBorder() { return drawing.preview },
        get pageEditor() { return wordPageEditor },
        get cropping() { return Boolean(drawing.crop) },
        openProperties() {
          if (wordComments.open) wordComments.toggle();
          wordObjectInspector = false;
          if (!show('properties')) toggle('properties');
          else { renderInspector(); syncRibbon() }
        },
      });
      const { focusMissingReference, followWordLink, editWordTextBox,
        prepareWordQuickAction, wordQuickTools, showWordFormatBar } = wordActions;
      actions.prepend(wordEditing.typing.recovery);
      status.insertBefore(wordEditing.proofing.control, wordDirtyStatus);
      wordFold = word.mountWordPropertyFold(propertiesTitle, inspector, local, () => {
        const range = currentWordRange();
        syncDisplay();
        if (range) wordTargets?.place(range, false);
      });
      wordSearch = word.createWordSearch({
        app, host, documentRoot, signal: viewEvents.signal, tools, wordTarget, wordNodes, wordEditable,
        currentWordRange, visibleWordAnchor: wordSurface.visibleAnchor,
        word: () => obj(snapshot.word), revision: () => document?.revision, editingStory: () => wordStoryEdit,
        navigationFind: () => wordNav.mode === 'find' && !navigation.hidden ? wordNav.find : undefined,
        refreshNavigation: () => wordNav.refreshSearch(),
        place: range => wordTargets?.place(range, true),
        stream: () => wordTargets?.stream, page: () => pagination.page, papers: () => pagination.pages,
        openPage: page => openPage?.(page), selectComment: id => wordComments.select(id),
        found: value => { lastFoundText = value; }, edit: command => applyCommand({ command }),
      });
      wordPageEditor = word.createWordPageEditor({
        app, host, documentRoot, wordView, currentWordRange, wordEditable, wordFocusElement: wordSurface.focusElement,
        word: () => obj(snapshot.word), editing: () => wordStoryEdit, pages: () => pagination.pages,
        page: () => pagination.page, section: () => wordFocus.section,
        paragraphIndex: id => wordPageStoryParagraphs.get(id)?.index,
        register(id,block,target,index) {
          wordNodes.set(id, { ...block, id });
          wordPageStoryParagraphs.set(id, { target, index });
        },
        select: (id,offset) => { wordEditing.edits.selection = editorUI.get('docx').wordParagraphSelection(id,offset,offset); },
        enter(region, editing, id, offset) {
          wordSearch.changeStory(region);
          wordEditing.typing.current = undefined;
          wordStoryEdit = { ...editing,
            bodyRange: wordStoryEdit?.bodyRange ?? wordBodyRange ?? currentWordRange(),
            bodyScroll: wordStoryEdit?.bodyScroll ?? { top: documentRoot.scrollTop, left: documentRoot.scrollLeft } };
          wordEditing.edits.selection = editorUI.get('docx').wordParagraphSelection(id, offset, offset);
          content();
          syncRibbon();
          officeRibbon.activate('story');
        },
        openPage: page => openPage?.(page),
        close: closeWordPageStory,
        edit: command => applyCommand({ command }),
        layout() { syncRibbon(); paragraphLayout.startStory(); },
      });
      wordNav = word.createWordNavigation({
        app, host, navigation, navContent, documentRoot, savedWord, wordEditable, currentWordRange,
        selectWordCells: (cell, range) => paperSelection.selectWordCells(cell, range),
        edit: (command, range) => applyCommand({ command }, { word: range && { before: range, after: range } }),
        placeWordRange: range => wordTargets?.place(range, true),
        searchOpen: () => wordSearch.open, searchSource: wordSearch.source,
        advancedWordSearch: wordSearch.advanced, dismissWordSearch: wordSearch.dismiss, focusMissingReference, followWordLink,
      });
      officeRibbon.attachWord(word.wordQuickAccess);
      paperSelection = word.mountWordPaperSelection({
        keys: {
          view: wordView,
          get markup() { return wordReview.mode === 'markup' },
          get typing() { return wordEditing.typing.current?.format },
          get cropping() { return drawing.crop },
          get equations() { return equations },
          get storyEditor() { return wordPageEditor },
          get boxActive() { return drawing.grouping.boxActive() },
          selectAll: () => wordActions.selectWordScope('all'),
          cancelCrop: () => drawing.closeCrop(),
          applyCrop: drawing.applyCrop,
          editBox: editWordTextBox,
          editParagraph: wordEditing.paragraph.edit,
          input: wordEditing.typing.input,
          print: action => printWordDocument(undefined, action),
          target: wordEditing.clipboard.selection,
          async paste(selected, at, special) {
            if (special) await wordEditing.clipboard.special(documentRoot, false, selected, selected.anchor());
            else if (await prepareWordQuickAction(selected)) await wordEditing.clipboard.paste('plain', undefined, at, selected.range);
          },
          quickTools: wordQuickTools,
          closeFind() {
            if (!wordSearch?.open) return false;
            wordSearch.close();
            return true;
          },
          clearCopy: () => wordActions.copySelection.clear(),
          closeStory: closeWordPageStory,
          navigate() { wordEditing.typing.navigate() },
        },
        revealPage(page) { if (page !== pagination.page) openPage?.(page) },
        panel: host, groupMembers: () => drawing.grouping.ids(),
        app, documentRoot, signal: viewEvents.signal, paragraphs, wordTarget, wordCarets: wordEditing.paragraph.carets,
        wordPictures, wordGraphics, originalPictures, surface: wordSurface, focus: wordFocus,
        get file() { return document },
        get model() { return obj(snapshot.word) },
        get pages() { return pagination.pages },
        get review() { return wordReview },
        get story() { return Boolean(wordStoryEdit) },
        get composing() { return wordEditing.typing.events.composing },
        get restoring() { return Boolean(switchingMode && wordMode.restoring) },
        get brush() { return wordEditing.painter.current },
        wordEditable, schedulePaperPositions: pagination.reports.schedule, paintWordPageStatus: pagination.paintWordPageStatus, scheduleRibbon, syncRibbon,
        equationAt: node => equations.address(node),
        updateCount: pagination.updateCount,
        placePictureTools: drawing.placePictureTools, syncWordLanguage: wordEditing.proofing.sync, refreshRulers: () => paperTools?.refreshRulers?.(),
        refreshSelection: refreshWordSelection,
        beginPointer(story, element) {
          wordEditing.typing.navigate();
          if (story && !wordStoryEdit) wordBodyRange = currentWordRange();
          if (drawing.crop && !drawing.crop.frame.contains(element)) drawing.closeCrop();
        },
        rememberMode: wordMode.remember,
        place: wordSession.place,
        prepareWordQuickAction, stopBrush: () => wordEditing.painter.set(),
        applySelection: (command, before, after) => applyCommand({ command }, { word: { before, after } }),
        activate: tab => officeRibbon.activate(tab),
        local, tools, command, pen: drawing.pen,
        get borderPreview() { return drawing.preview },
        get formatBar() { return wordSession.formatBar },
        set formatBar(close) { wordSession.formatBar = close },
        get drawing() { return Boolean(drawing.placing || drawing.borderMode || wordEditing.painter.current) },
        get interaction() { return wordEditing.typing.interaction },
        get typography() { return wordTypography },
        currentWordRange, refine: (cursor, range) => wordEditing.edits.history.refine(cursor, range),
        canTransfer: range => Boolean(wordEditing.clipboard.selection(range)),
        pasteText: (data, target, before) => wordEditing.clipboard.paste('source', data, {
          paragraphId: target.paragraphId, startOffset: target.offset, endOffset: target.offset,
        }, before),
        flushWordRibbon, showWordFormatBar,
      });
      equations = word.createWordEquationEditor({
        app, tools, documentRoot, wordNodes, word: () => obj(snapshot.word), wordEditable, applyCommand,
        selection: () => wordFocus.equation, term: () => wordFocus.term,
        place: range => Boolean(wordTargets?.place(range, true)),
        page: page => { if (page !== pagination.page) openPage?.(page) },
        select: paperSelection.selectWord, refresh: () => content(),
        activate: () => { syncRibbon(); officeRibbon.activate('equation') },
      });
      wordReview = editorUI.get('docx').createWordReview(app, app.storage(':word-review:' + id), documentRoot, value => app.act(async () => {
        commitInput();
        await pendingMutation;
        if (!document || document.format !== 'docx') return;
        const revision = document.revision;
        const range = editorUI.get('docx').wordPaperSelection(documentRoot) ?? wordSurface.visibleTextRange();
        const textAt = (point: WordHistorySelection['start']) => wordNodes.get(point.paragraphId)?.text;
        const ends = range && [textAt(range.start), textAt(range.end)];
        if (wordReview.mode === 'markup') markupSelection = range && { revision, range };
        wordViewportToRestore = pagination.anchor();
        wordReview.setMode(value);
        await load();
        if (document.revision !== revision) return;
        if (value === 'markup' && markupSelection?.revision === revision) {
          wordTargets?.place(markupSelection.range, true);
          markupSelection = undefined;
        } else if (range && ends && ends[0] === textAt(range.start) && ends[1] === textAt(range.end)) {
          wordTargets?.place(range, true);
        }
      }), scheduleRibbon, (revisionId, resolution) => app.act(async () => {
        const revision = list(obj(snapshot.word).revisions).find(item => item.id === revisionId);
        if (!revision || !wordReview.visible(revision)) return;
        const range = editorUI.get('docx').resolvedWordRange(wordNodes.get(text(revision.paragraphId)), revisionId, resolution);
        await applyCommand({ command: { kind: 'word.resolveRevision', revisionId, resolution } }, { word: range ? {
          before: editorUI.get('docx').wordParagraphSelection(range.paragraphId, range.start, range.end),
          after: editorUI.get('docx').wordParagraphSelection(range.paragraphId, range.start, range.after),
        } : undefined });
      }));
      wordBlocks = word.createWordBlockRenderer({
        app,
        settings: () => ({
          editing: document?.mode === 'edit', pages: wordLayout === 'pages', wordTypography, wordLayoutProfile: pagination.profile,
          wordFieldCodes: wordFields.codes, wordIndexMarks: wordFields.indexMarks, wordDesignMode: wordFields.design.active, previewing: wordMailMerge?.previewing, marks: show('marks'),
        }),
        signal: () => request?.signal,
        picture: pic,
        editor: {
          documentRoot, wordReview, wordEditable, formsProtected: wordFormsProtected,
          index: { wordNodes, wordTextBoxParagraphs, wordPictures, wordGraphics, wordControlParagraphs },
          applyCommand, command, selectWord: paperSelection.selectWord, syncRibbon, activateDiagram: () => officeRibbon.activate('word-diagram'),
          clipboardStyles: wordEditing.clipboard.styles, controls: word.wordPaperControls(wordSession, { view: wordView, design: wordFields.design }),
          boxParagraphId: editorUI.get('docx').wordBoxParagraphId,
          selectedPicture: () => text(wordTarget.picture?.drawingId), crop: drawing.startCrop,
          wrapActions: image => word.wordPictureWrapActions(wordView, image, true), anchorParagraphAt: drawing.anchorAt,
          math: equations.render,
        },
      });
      wordComments = editorUI.get('docx').createWordComments(app, documentRoot, {
        visible: wordReview.commentVisible,
        editable: () => {
          const protection = obj(obj(obj(snapshot.word).settings).documentProtection);
          return wordEditable() && (protection.enforcement !== true || protection.edit === 'comments' || protection.edit === 'trackedChanges');
        },
        changeVisibility: () => { syncDisplay(); scheduleRibbon(); },
        write: native => applyCommand({ command: native }),
      });
      workspace.append(wordComments.pane);
      wordPair = editorUI.get('docx').createWordPairedView(app,center,documentRoot,savedWord+':second-view',tab,{
        render: (viewport,other) => pagination.renderWordPapers(other ?? obj(snapshot.word),viewport,other ? true : wordReview.mode === 'markup',true,true),
        async readOther(other,signal) {
          await officePendingPanels.get(app)?.get(other.resource!);
          const value = await app.api<{ content: Fields }>('document.preview',{
            id:other.resource,workspace:other.workspaceId,...toolOwnerArgs(other),view:'workbench',
          },signal);
          return obj(value.content.word);
        },
        readAsset: (resource, signal, other) => app.api('document.resource',other
          ? {id:other.resource,workspace:other.workspaceId,...toolOwnerArgs(other),resource}
          : {...scope,resource},signal),
        place: (paragraph,offset) => {
          if (wordEditable()) wordTargets?.place(editorUI.get('docx').wordParagraphSelection(paragraph,offset,offset),true);
        },
        history:direction=>command({direction}),
        editableText: wordEditing.paragraph.editableText,
        replaceText: wordEditing.paragraph.replaceText,
        prepare: commitInlineWordInput,
        paragraphTarget: () => {
          const range = currentWordRange();
          if (disposed || !document || !wordEditable() || !range) return;
          return JSON.stringify([document.id,document.revision,range.start.paragraphId,range.start.offset,
            range.end.paragraphId,range.end.offset,wordTarget.cellRange]);
        },
        available: () => document?.format === 'docx',
        changed: () => { syncDisplay(); scheduleRibbon() },
      });
      wordPairButton = wordPair.button();
      wordStatus = editorUI.get('docx').installWordStatusMenu(app,bar,wordPageStatus,wordCountStatus,()=>{
        const page=pagination.pages[(wordFocus.page?.index??pagination.page)-1];
        return {
          page,sections:list(obj(snapshot.word).sections).map(s=>text(s.id)),
          section:wordFocus.page?wordSurface.sectionAt(wordSurface.focusElement())??page?.dataset.wordSection:page?.dataset.wordSection,
          track:obj(snapshot.word).trackChanges===true,
          enabled:document?.format==='docx' && document.mode==='edit' && !wordPageStatus.hidden,
        };
      },anchor=>{
        const target=anchor.dataset.wordStatus;
        if(target==='number')wordWorkspace.locateWordTarget(anchor);
        else wordView.wordNavigationPane?.(target==='section'?'sections':'outline');
      },wordWorkspace.openWordCount,wordWorkspace.wordFileReturn,wordEditing.proofing.live);
      wordMailMerge = editorUI.get('docx').createWordMailMerge(wordView, {
        shadeFields: visible => documentRoot.toggleAttribute('data-word-merge-shading',visible),
        rememberSelection: () => {
          const range=currentWordRange(), revision=document?.revision;
          if (!range) return;
          return ()=>requestAnimationFrame(()=>{
            if (!disposed && document?.revision===revision && wordEditable()) wordTargets?.place(range,true);
          });
        },
        snapshot: () => obj(snapshot.word),
        revision: () => document?.revision,
        reload: load,
        export: async request => {
          commitInput();
          await pendingMutation;
          return (await get({ view: 'word-mail-merge-export', ...request })).content;
        },
        print: projected => printWordDocument(projected),
      });
      paragraphLayout = editorUI.get('docx').createWordParagraphLayout(host, documentRoot, tools, viewEvents.signal, activate => {
        syncRibbon();
        if (activate) officeRibbon.activate('paragraph-layout');
      }, id => {
        const at = editorUI.get('docx').wordParagraphSelection(id, 0, 0);
        wordTargets?.place(at, true);
        const next = documentRoot.querySelector<HTMLElement>('p[data-paragraph="' + CSS.escape(id) + '"]');
        if (next) {
          next.scrollIntoView({block:'nearest'});
          paperSelection.selectWord(next, window.getSelection());
          flushWordRibbon();
        }
      }, (paragraph, grip) => {
        if (!disposed && document?.format === 'docx') editorUI.get('docx').reserveSelectionBand(paragraph, grip);
      });
      outlineTools = editorUI.get('docx').createWordOutlineTools(documentRoot, tools, toggleOutline, anchor=>{
        const tables=list(obj(snapshot.word).contentsTables);
        const visit=(table:Fields)=>{
          const first=Array.isArray(table.paragraphIds) && text(table.paragraphIds[0]);
          if (!first) return;
          beforeContents=currentWordRange();
          toggleOutline();
          if (wordNodes.has(first)) wordTargets?.place(editorUI.get('docx').wordParagraphSelection(first,0,0),true);
          syncRibbon();
          officeRibbon.activate('reference');
          documentRoot.querySelector<HTMLElement>('[data-paragraph="'+CSS.escape(first)+'"]')?.scrollIntoView({block:'center'});
        };
        if (!tables.length) { app.alert(local(['请先在引用页插入目录。','Insert a table of contents on the References tab.']));return }
        if (tables.length===1) {visit(tables[0]!);return}
        app.popups.menu(anchor,tables.map((table,i)=>({label:local(['目录 ','Contents '])+(i+1)+' · '+text(table.instruction),run:()=>visit(table)})));
      });
      wordWindowCommands = word.createWordWindowCommands(wordSession, wordEditing, {
        wordView, wordSearch, wordReview, wordPageEditor, stylesPane: wordWorkspace.stylesPane, officeRibbon, undo, redo,
        fileCommands, wordTemplateChoice, properties: wordDetails('properties'), encryptCopy,
        selectAll: () => wordActions.selectWordScope('all'), compare: chooseWordComparison,
        closeStory: closeWordPageStory, showFootnote: wordWorkspace.showWordFootnote,
        flush: flushWordRibbon, syncRibbon,
        status: {
          layout: switchWordEditLayout, writing: beginWriting, full: () => wordView.wordFullScreen?.(),
          tone: () => { wordTone.click(); syncRibbon() },
          read: () => ({
            mode: wordWebEditing ? 'web' : outlineTools.enabled() ? 'outline' : 'pages',
            warm: wordPaperTone, focus: Boolean(writing), fullscreen: window.document.fullscreenElement === host,
            inStory: Boolean(wordStoryEdit),
          }),
        },
      });
    }
    if (format === 'xlsx') {
      workbookSurface = editorUI.get('xlsx').createWorkbookSurface({
        source: {
          documentRoot, lifetime: viewEvents.signal, scope, tab, pictureUrl, app, host, ribbon,
          scheduleRibbon, read: get,
          get document() { return document },
          get signal() { return request?.signal },
          get workbook() { return obj(snapshot.workbook) },
          get pending() { return pendingMutation },
          write: (command, selection, input, origin) => applyCommand({ command }, { workbook: { selection, input, sortOrigin: origin } }),
        },
        view, officeRibbon, workspace, syncRibbon, file: readOfficeFile, reference: referenceAction,
        center, mode, properties, navigation, inspector, renderInspector, status, sourceStatus, refresh: watch,
        quickSave, undo, redo, saveCurrentAs, printPreviews, showProperties,
        search: { find, found: query => { lastFoundText = query } },
      });
    }
    if (format === 'pptx') {
      deckEditor = editorUI.get('pptx').createPresentationEditor({
        app, tab, scope, view, lifetime: viewEvents.signal, pictureUrl,
        panes: {
          host, documentRoot, workspace, navigation, navContent, center, status, properties, inspector, ribbon, reading,
          ruler, rulerTrack, navigationTitle, propertiesTitle, find, findField,
        },
        commands: {
          officeRibbon, mode, quickSave, undo, redo, fileCommands, shortcutPrefix, syncRibbon, scheduleRibbon,
          printDocument, saveCurrentAs, save, fileMenu, referenceAction,
          found(query) { lastFoundText = query },
          get ribbonPending() { return Boolean(ribbonFrame) },
          cancelRibbon() {
            if (ribbonFrame) cancelAnimationFrame(ribbonFrame);
            ribbonFrame = 0;
          },
        },
        get document() { return document },
        get signal() { return request?.signal },
        get snapshot() { return snapshot },
        get pending() { return pendingMutation },
        get switchingMode() { return switchingMode },
        get loading() { return busy },
        display, displayKey, syncDisplay, renderInspector, syncFontWarning: syncWordFontWarning,
        watch, load, content, read: get, apply: applyCommand, command,
        download: downloadDocumentResource,
        reserveSave(prepare) {
          const write = prepare(pendingMutation).then(persistCurrentDocument);
          pendingMutation = write.catch(() => {});
          return write;
        },
      });
      bar.insertBefore(deckEditor.status, wordStatusTools);
    }
    if (format === 'pdf') {
      pdfSurface = editorUI.get('pdf').createPdfWorkspace({
        app, host, documentRoot, find, lifetime: viewEvents.signal, referenceAction, scope,
        view, tab, ribbon,
        get document() { return document },
        get snapshot() { return snapshot },
        get signal() { return request?.signal },
        get pending() { return pendingMutation },
        found(query) { lastFoundText = query },
        apply: (edit, destination) => applyCommand({ edit }, { pdf: destination }),
        syncRibbon, scheduleRibbon,
        refresh: renderInspector,
        officePages: (file, signal) => projectOfficePages(app, scope, file, Boolean(tab.localFile), editorUI, signal),
      }, {
        preview, navigation, navContent, workspace, syncDisplay, load,
        inspector, properties, propertiesTitle, download: downloadDocumentResource,
        ruler, mode, switchMode: switchDocumentMode, display, displayKey,
        officeRibbon, quickSave, undo, redo, quickPrint, sourceStatus,
        printPreviews,
        previewClients: signal => ({
          word: show => editorUI.preview('docx', signal, client =>
            show((word, viewport) => client.previewWordPages(app, word, viewport, signal))),
          presentation: (conversion, show) => editorUI.preview('pptx', signal, slides =>
            show(slides.previewConvertedSlides(app, conversion, view.navigate))),
        }),
        get loading() { return busy },
        redraw() { controls(); content() },
      });
    }
    mountedFormat = format;
  }

  async function load(preserveInput = false, textUpdate?: { revision: number; paragraph?: string; update: View & {change?: Parameters<typeof patchWordProjection>[5]} },
    movement?: {from:number; to:number; changes:readonly WordPositionChange[]}): Promise<void> {
    if (disposed) return;
    const generation = ++sequence;
    loadController?.abort();
    const controller = new AbortController();
    loadController = controller;
    busy = true;
    try {
      if (!document) await officePendingPanels.get(app)?.get(id);
      if (disposed || controller.signal.aborted) return;
      // Establish the owner before asking for a preview. In particular the
      // initial DOCX projection must respect the saved revision display mode.
      if (!mountedFormat) {
        const state = await app.api<View>('document.status', scope, controller.signal);
        if (disposed || controller.signal.aborted || generation !== sequence) return;
        await editorUI.attach(state.format, controller.signal);
        if (disposed || controller.signal.aborted || generation !== sequence) return;
        mountControls(state.format);
      }
      const merge = document?.format === 'docx' ? wordMailMerge?.request() : undefined;
      const markup = mountedFormat === 'docx' && !merge && wordReview.mode === 'markup';
      const patch = markup && document?.format === 'docx' && wordMarkupRevision === document.revision && textUpdate?.paragraph
        ? editorUI.get('docx').patchWordProjection(snapshot, id, document.revision, textUpdate.revision, textUpdate.paragraph, textUpdate.update.change)
        : undefined;
      const fetched = patch && textUpdate
        ? { document: textUpdate.update, content: patch }
        : !merge ? await get(undefined, controller.signal)
        : await get({ view: 'word-mail-merge-preview', ...merge }, controller.signal).catch(async error => {
          if (disposed || controller.signal.aborted || generation !== sequence) throw error;
          // A simultaneous edit can change the source behind the visible row numbers.
          // Restore the template without trying the old ordinals on a different revision.
          const template = await get(undefined, controller.signal);
          if (template.document.revision === merge.revision || controller.signal.aborted || generation !== sequence) throw error;
          wordMailMerge?.leavePreview();
          return template;
        });
      const value = document ? fetched : await validateOfficeDraft(fetched, controller.signal);
      if (!value || disposed || controller.signal.aborted || generation !== sequence) return;
      if (value.document.format !== mountedFormat) throw new Error('文档类型已改变，请重新打开');
      if (preserveInput && pdfSurface?.window.drafting) return;
      if (document?.format === 'docx' && value.document.revision < Math.max(document.revision, textUpdate?.revision ?? 0)) return;
      if (workbookSurface && document) {
        const prepare = workbookSurface.prepareRevision(value.document.revision, preserveInput);
        if (!prepare) return;
        if (prepare !== true) {
          const restore = await prepare;
          if (disposed || generation !== sequence || controller.signal.aborted || !restore()) return;
        }
      }
      let changed = document?.revision !== value.document.revision;
      let restorePresentation: ((changed: boolean) => void) | undefined;
      if (value.document.format === 'pptx') {
        const project = await deckEditor.projection.prepare(value, controller.signal);
        if (disposed || controller.signal.aborted || generation !== sequence || !project) return;
        const update = project(preserveInput);
        if (!update) return;
        if (update.cleanCursor !== undefined) {
          if (document) {
            document = { ...document, dirty: false, cleanCursor: update.cleanCursor };
            deckEditor.activity.syncDraft();
          }
          return;
        }
        changed = update.changed;
        restorePresentation = update.restore;
      }
      const textOnly = value.document.format === 'docx' && value.document.revision === textUpdate?.revision;
      if (value.document.format === 'docx' && ((changed && !textOnly) || !wordTypography)) {
        const typography = await editorUI.get('docx').readWordTypography(list(obj(value.content.word).fonts), resource =>
          app.api<{ base64: string }>('document.resource', { ...scope, resource },controller.signal),wordTypography);
        if (disposed || controller.signal.aborted || generation !== sequence) return;
        if(typography!==wordTypography){
          for (const face of wordTypography?.faces ?? []) window.document.fonts.delete(face);
          for (const face of typography.faces) window.document.fonts.add(face);
          wordTypography = typography;
        }
      }
      if (changed && !textOnly) pictures?.clear();
      if (!document && value.document.format === 'docx') {
        wordEditing.edits.selection = recoverWordRange(value.document.revision);
        if (!wordEditing.edits.selection && !value.document.path && value.document.mode==='edit') {
          const blocks=list(obj(value.content.word).blocks);
          const first=blocks[0];
          if (blocks.length===1 && first?.id && first.type==='paragraph' && !text(first.text))
            wordEditing.edits.selection=editorUI.get('docx').wordParagraphSelection(text(first.id),0,0);
        }
        if (!wordLayoutPreference) {
          const sourceView = obj(obj(obj(value.content.word).settings).view).mode;
          if (sourceView === 'web' || sourceView === 'outline') wordLayout = sourceView;
        }
      }
      if (movement && document?.format === 'docx' && document.revision === movement.from
        && value.document.revision === movement.to && wordEditable() && !wordEditing.typing.events.composing
        && documentRoot.contains(window.document.activeElement)) {
        // Use the most recent paper selection. The reader may have moved it
        // since the status request. A skipped revision is never guessed.
        const range = editorUI.get('docx').wordPaperSelection(documentRoot);
        if (range) {
          const start = editorUI.get('docx').mapWordPoint(range.start, movement.changes);
          const end = editorUI.get('docx').mapWordPoint(range.end, movement.changes);
          wordEditing.edits.selection = { ...range, start, end };
          // An Agent command knows its edit site, not the user's live caret.
          // Keep the viewer's own endpoints for one identified history step.
          // A page break or section change may move the whole selection
          // without changing any text offsets. Its history step still needs
          // the viewer's range when undo rebuilds the paper.
          if (movement.to === movement.from + 1 &&
              value.document.cursor === document.cursor + 1) {
            wordEditing.edits.history.record(value.document.cursor, range, wordEditing.edits.selection);
          }
        }
      }
      const sameWordView = patch && document?.mode === 'edit' && value.document.mode === 'edit'
        && document.path === value.document.path && document.format === 'docx' && value.document.format === 'docx'
        && wordTarget.paragraph?.id === textUpdate?.paragraph && wordTarget.start === wordTarget.end;
      if (value.document.format === 'docx' && value.document.path && document?.path !== value.document.path && tab.localFile)
        editorUI.get('docx').rememberWordDocument(app, tab.workspaceId, value.document.path);
      if (wordEditing?.proofing.suggestionsOpen && (value.document.revision!==document?.revision
          || value.document.mode!=='edit' || value.document.id!==document?.id)) app.popups.close();
      document = value.document;
      snapshot = value.content;
      wordMarkupRevision = document.format === 'docx' && markup ? document.revision : undefined;
      if (patch) documentRoot.dataset.wordParagraphRevision = String(document.revision);
      else delete documentRoot.dataset.wordParagraphRevision;
      deckEditor?.projection.published(document);
      if (document.format === 'docx' && wordReview.displayMode !== 'markup') {
        if (list(obj(snapshot.word).revisions).length || list(obj(snapshot.word).comments).length) {
          wordReview.resetEmptyDisplay();
        } else if (wordReview.mode !== 'markup') wordReview.setMode('markup');
      }
      const restoreSearch = pdfSurface?.window.publish();
      // A verified single-paragraph patch cannot change the view mode,
      // protection or pane settings. Keep command targets synchronous but
      // avoid invalidating the surrounding workspace before measuring text.
      if (!sameWordView) controls();
      if (!textOnly || !textUpdate?.paragraph || !pagination.repaintWordText(textUpdate.paragraph)) {
        if (sameWordView) controls();
        content();
      } else if (sameWordView) {
        app.markTabDirty(tab, document.dirty);
        paintWordSaveStatus();
      }
      if (restoreSearch && !await restoreSearch(controller.signal)) return;
      revealDocumentReference();
      workbookSurface?.search.resume();
      restorePresentation?.(changed);
    } catch (error) {
      if (!controller.signal.aborted) {
        if (document?.format === 'pptx') deckEditor.projection.retry();
        throw error;
      }
    } finally {
      if (generation === sequence) {
        busy = false;
        pdfSurface?.window.relabel();
        app.act(refresh.resume);
      }
    }
  }
  const editingInput = () => {
    const active = window.document.activeElement;
    // The paper host retains focus after a committed command. Only an uncommitted
    // composition or an actual form input must defer an incoming DOCX revision.
    if (document?.format === 'docx' && active === documentRoot) return wordEditing.typing.events.composing;
    if (pdfSurface?.window.refreshWidget(active)) return false;
    if (workbookSurface?.input.readyCell(active)) return workbookSurface.input.drafting;
    return Boolean(workbookSurface?.input.drafting || pdfSurface?.window.drafting || deckEditor?.inlineEditor() || active instanceof HTMLElement && host.contains(active)
      && (active.matches('.document-inline-input, .office-properties :is(input, textarea, select)')
        || documentRoot.contains(active) && (active.isContentEditable || active.matches('input,textarea,select'))));
  };

  const refresh = documentRefresh(
    source => !disposed && !busy && !!document && (source || document.format === 'pptx' || !editingInput()),
    checkDocument,
    run => app.act(run),
  );
  const watch = () => {
    if (!disposed && document?.format === 'docx') wordPair.checkTabs();
    return refresh.request();
  };

  async function checkDocument(checkSource: boolean): Promise<void> {
    if (!document) return;
    try {
      await pendingMutation;
      if (disposed) return;
      if (busy) return refresh.request(checkSource);
      const keepDraft = editingInput();
      const checkDraft = deckEditor?.projection.trackDraft();
      const from = document.revision;
      const state = await app.api<View & {wordPositionChanges?:readonly WordPositionChange[]}>('document.status',
        { ...scope, checkSource, keepDraft, ...(document.format==='docx' ? {wordFromRevision:from} : {}) });
      if (disposed) return;
      if (checkSource) {
        sourceDeferred = keepDraft && state.sourceState === 'changed';
        const message = pdfSurface?.activity.sourceNotice(state) ?? (state.sourceState === 'missing' ? app.tr('fileMissingOnDisk')
          : state.sourceState === 'changed' ? app.tr('fileChangedOnDisk') : '');
        sourceStatus.hidden = !message;
        sourceStatus.title = sourceStatus.textContent = message;
      }
      if (state.revision < document.revision) return;
      const changed = state.revision !== document.revision
        || state.astRevision !== undefined && state.astRevision !== document.astRevision;
      const lostSlideEdit = deckEditor && document.mode === 'edit' && state.mode === 'read';
      if ((keepDraft || editingInput()) && !lostSlideEdit) {
        if (checkDraft ? checkDraft(state) : changed) return refresh.request();
        return;
      }
      if (busy) return refresh.request();
      deckEditor?.observeRevision(state);
      workbookSurface?.observeRevision(state, changed);
      if (changed) {
        if (lostSlideEdit) {
          document = { ...document, mode: 'read' };
          deckEditor.stopEditing();
          request?.abort();
          controls();
        }
        if (state.cursor !== document.cursor) {
          if (document.format === 'docx') wordEditing.edits.clear();
          if (document.format === 'pptx') deckEditor.history.clear();
          pdfSurface?.edits.clear();
        }
        await load(true, undefined, state.wordPositionChanges &&
          {from, to:state.revision, changes:state.wordPositionChanges});
      } else {
        if (workbookSurface?.languageChanged()) {
          delete mode.dataset.selected;
          controls();
          content();
        }
        revealDocumentReference();
      }
    } catch (error) {
      if (disposed) return;
      if (document.format !== 'pptx') throw error;
      deckEditor.projection.retry();
    }
  }

  host.addEventListener('focusout', () => {
    if (sourceDeferred) {
      sourceDeferred = false;
      app.act(() => refresh.request(true));
    } else app.act(refresh.resume);
  }, { signal: viewEvents.signal });
  host.addEventListener('compositionend', () => app.act(refresh.resume), { signal: viewEvents.signal });
  const initialLoad = Promise.resolve().then(() => load());
  app.act(() => initialLoad);
  let wordDockLocation: { revision: number; top: number; left: number; range?: WordHistorySelection;
    restoreSettings?: () => void } | undefined;
  function preserveWordDockLayout() {
    if (document?.format !== 'docx') return;
    if (documentRoot.isConnected) {
      const range = wordEditable() ? editorUI.get('docx').wordPaperSelection(documentRoot) : wordSurface.visibleTextRange();
      wordDockLocation = { revision: document.revision, range, top: documentRoot.scrollTop, left: documentRoot.scrollLeft,
        restoreSettings: editorUI.get('docx').preserveWordSettings(host) };
    }
    return () => {
      if (disposed || !documentRoot.isConnected) return;
      const location = wordDockLocation;
      wordDockLocation = undefined;
      location?.restoreSettings?.();
      if (!location || location.revision !== document?.revision) return;
      if (location.range && !location.restoreSettings) wordTargets?.place(location.range);
      documentRoot.scrollTo({ top: location.top, left: location.left, behavior: 'instant' });
    };
  }
  return {
    key: '', update: () => app.act(watch),
    reveal: () => {
      const row=window.document.activeElement;
      if (!tab.path || !(row instanceof HTMLElement) || !row.matches('.file-row') || row.dataset.path !== tab.path) return;
      app.act(async () => {
        await initialLoad;
        if (!disposed) pdfSurface?.window.focusFromFile(row);
      });
    },
    preserveDockLayout: preserveWordDockLayout,
    get pendingWordExit() {
      if(document?.format!=='docx')return;
      return async()=>{
        await pendingMutation;
        // A system composition must not be committed by stealing focus for
        // an exit prompt. Keep the candidate and its input client intact.
        if(wordEditing.typing.events.composing)return 'composing' as const;
        if(equations.changed)return 'draft' as const;
        return 'ready' as const;
      };
    },
    get preserveCloseSelection() {
      if (document?.format !== 'docx' || !wordEditable()) return;
      return () => {
        const revision = document?.revision;
        const range = editorUI.get('docx').wordPaperSelection(documentRoot) ?? wordSurface.visibleTextRange();
        if (!range) return;
        return () => {
          if (!disposed && documentRoot.isConnected && document?.revision === revision && wordEditable()) {
            wordTargets?.place(range, true);
          }
        };
      };
    },
    runSheetAction: async action => { await initialLoad; workbookSurface?.files.run(action) },
    restoreViewport: () => workbookSurface?.restoreViewport(),
    restoreLayoutFocus: () => workbookSurface?.restoreLayoutFocus(),
    get preserveViewport() { return deckEditor?.preserveViewport },
    fileTabActions: () => deckEditor && document ? [...deckEditor.files.menu(document).tab, propertiesAction()] : [],
    refreshFiles: async paths => {
      if (!observedPath || !paths.has(observedPath)) return;
      await refresh.request(true);
    },
    get saveWordTab() {
      if (document?.format !== 'docx') return;
      return (asCopy:boolean) => asCopy || !document?.path ? saveCurrentAs() : app.act(save);
    },
    get flushEdits() {
      if (document?.format === 'pptx') return deckEditor.flushEdits;
      if (document?.format === 'docx') return async () => {
        await commitInput(true);
        await equations.commit();
        await pendingMutation;
      };
      return pdfSurface?.flush ?? workbookSurface?.flush;
    },
    dispose: () => {
      deckEditor?.leave();
      pdfSurface?.window.leave();
      const editingWord = document?.format === 'docx' && wordEditable();
      const editingSheet = workbookSurface?.input.leave();
      const editingPresentation = document?.format === 'pptx' && document.mode === 'edit';
      if (editingWord || editingSheet || editingPresentation) {
        if (editingWord && document) rememberWordRange(document.revision,currentWordRange());
        commitInput();
        const pending = Promise.resolve().then(async () => {
          if (editingPresentation) await deckEditor.activity.saving;
          await pendingMutation;
        });
        const documents = officePendingPanels.get(app) ?? new Map<string,Promise<void>>();
        officePendingPanels.set(app,documents);
        documents.set(id,pending);
        void pending.then(() => { if (documents.get(id) === pending) documents.delete(id) });
      }
      pagination?.reports.invalidate(true);
      disposed = true;
      deckEditor?.hideOverlays();
      app.observeFiles(host, []);
      loadController?.abort();
      wordPair?.stop();
      wordSession?.formatBar?.();
      wordEditing?.clipboard.closeResult();
      drawing?.closeCrop(false);
      wordActions?.copySelection.clear();
      if (wordEditing?.proofing.suggestionsOpen) app.popups.close();
      viewEvents.abort();
      workbookSurface?.close();
      request?.abort();
      wordComparison?.dispose();
      cancelAnimationFrame(ribbonFrame);
      deckEditor?.dispose();
      officeRibbon.dispose();
      printPreviews.dispose();
      editorUI.detach();
      for (const face of wordTypography?.faces ?? []) window.document.fonts.delete(face);
      pictures?.clear();
    },
  };
}
