import { mountPaneWidth } from '@mokrew/document/ui/pane-width';
import { projectOfficePages } from './office-page-source.js';
import { openOfficeCustomProperties } from '@mokrew/document/ui/office-property-dialog';
import { SelectionHistory } from '@mokrew/document/ui/selection-history';
import { downloadFile } from '@mokrew/workbench/ui/download';
import type { documentImages } from '@mokrew/document/ui/office-images';

import { encodeBase64, decodeBase64, officeLinkTarget } from '@mokrew/workbench/ui/values';
import { object as obj, records as list, numeric as number, stringValue as text, solidColor as color, type Fields } from '@mokrew/contracts/field-values';

import type {
  worksheetZoomEdits, connectSheetPresence, createSheetInspector, WorkbookContext,
  createWorkbookSurface, SheetPrintAction,
  mountSheetView,
  SheetInputChange, SheetInputResult, SheetViewAnchor, createSheetCompanion,
} from '@mokrew/growth.document.xlsx/ui';

import type { ConversationReference } from '@mokrew/contracts/references';
import type { createWordPaperReports, DocxLayoutProfile } from '@mokrew/growth.document.docx/ui';
import type { WordPositionChange } from '@mokrew/growth.document.docx/ui';
import { officeSourceVersionViews, pdfSaveConflictCode, pptxSaveConflictCode, wordSaveConflictCode, xlsxSaveConflictCode } from '@mokrew/contracts/document-version';
import { diagnosticMessage } from '@mokrew/contracts/diagnostics';
import type { DocumentEntry } from '@mokrew/growth.documents/documents';
import { toolOwnerArgs } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, cursor, element, icon, input, updateIconButton, type MenuAction } from '@mokrew/workbench/ui/elements';
import { invoke } from '@mokrew/workbench/ui/panel-tools';
import type {
  WordFileAction, patchWordProjection, createWordParagraphLayout, WordFormatRange,
  mountWordPropertyFold, createWordSearch, WordHistorySelection, wordStylePane, installWordStatusMenu, createWordWindowCommands, WordEditingContext,
  createWordOutlineTools, createWordPairedView, createWordComments,
  createWordReview, bindWordPen, wordColumnResize,
  wordTableBorderPreview, WordTablePen, WordTableBorderMode, wordFloatingWrapPreview,
  wordMarkOptions, WordBreakTarget, wordGroupSelection, WordPaperChange,
  WordPageTransfer, WordMailMerge, WordPaginationReport, wordPageWindow,
  wordPictureCrop, createWordBlockRenderer, WordParagraphIndex, WordPageStoryEdit, createWordPageEditor,
  WordRender, createWordEquationEditor, WordPaperFocus, mountWordPaperSelection,
} from '@mokrew/growth.document.docx/ui';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';

import type { SheetTabAction } from '@mokrew/contracts/workbook-window';

import { createOfficeRibbon, OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { createPdfWorkspace, PdfNavigationSection, PdfPageDestination, PdfSelection } from '@mokrew/growth.document.pdf/ui';
import type { WordWorkbench, WordSelection } from '@mokrew/growth.document.docx/ui';
import type { SheetSelection } from '@mokrew/growth.document.xlsx/ui';
import type { OfficeDisplay, OfficeFile, OfficeView } from '@mokrew/document/ui/office-workbench';

import type { createWordEditing, WordQuickSelection, createWordSelectionSurface, createWordCopySelection, createWordNavigation } from '@mokrew/growth.document.docx/ui';

import { documentRefresh } from './document-refresh.js';
import { documentInterface } from './document-interface.js';
import { confirmOfficeDraftRestore, openOfficeFileVersions, saveOfficeVersionCopy, type WordVersionPage } from '@mokrew/document/ui/office-file-versions';
import type { WordSourceVersions } from '@mokrew/contracts/document-version';
import type { openWordComparison, WordComparison } from '@mokrew/growth.document.docx/ui';
import { openOfficeReview } from './office-review-dialog.js';
import { openOfficeSchemaValidation } from '@mokrew/document/ui/word-schema-dialog';

import type { createPresentationEditor, SlideEditOptions, SlideTypography } from '@mokrew/growth.document.pptx/ui';

import type {
  PdfWorkQueue, PdfWork, PdfSearchState, createPdfContext, mountPdfReader, PdfViewLocation,
  PdfReviewDisplay, createPdfOcrPanel, PdfOcrBox, PdfOcrResult, createPdfScanPanel,
  ScanExport, ScanPrepared, ScanPreview, openPdfComparison, PdfComparison,
} from '@mokrew/growth.document.pdf/ui';

import { openOfficePackageProtection, requestDocumentPassword } from '@mokrew/document/ui/document-protection';
import { pptxModifyPasswordRequiredCode } from '@mokrew/contracts/presentation-protection';

import { createPrintPreviews } from '@mokrew/document/ui/office-print';

import { inlineText } from '@mokrew/document/ui/document-inline';

import type { Workbench, Panel } from '@mokrew/growth.web/ui/web';

import { readWordFieldProfile } from '@mokrew/document/ui/word-field-profile';

import type { OfficeTypography } from '@mokrew/document/ui/office-typography';

type View = Omit<DocumentEntry, 'history' | 'password' | 'modifyPasswordCredential' | 'pending' | 'peerDiskVersion'> & { dirty: boolean; canUndo: boolean; canRedo: boolean;
  sourceState?: 'missing' | 'changed';
  pdfSourceChange?: 'modified' | 'replaced' | 'companion-missing' | 'companion-changed';
  astRevision?: number;
  clipboardVersion?: string;
  peerChanges?: { drafts: number; saved: boolean } };
// Switching editor tabs unmounts the previous panel. Keep projections only while that tab and revision are alive.
const pdfTabViews=new WeakMap<Tab,{
  id:string; revision:View['revision']; mode:View['mode']; ribbon:string; target:PdfSelection; location?:PdfViewLocation;
  filling:boolean; section?:PdfNavigationSection; search:PdfSearchState;
}>();
const officePendingPanels = new WeakMap<Workbench, Map<string, Promise<void>>>();
type WordSelectionChange = { before?: WordHistorySelection; after?: WordHistorySelection };
type WordViewportAnchor = { id: string; offset: number; top: number };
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
  const wordCollectedStatus = element('button','word-font-warning word-collected-status');
  wordCollectedStatus.hidden = true;
  let wordSaveCount = 0;
  const sheetDirtyStatus = element('span', 'sheet-dirty-status');
  const slideSummaryStatus = element('span', 'slide-summary-status');
  const slideActivityStatus = element('span', 'slide-activity-status');
  slideSummaryStatus.hidden = slideActivityStatus.hidden = true;
  slideActivityStatus.setAttribute('role', 'status');
  const slideDirtyStatus = element('span', 'slide-dirty-status');
  const slideDraftStatus = button(officeLabel(app, ['恢复文字草稿', 'Recover text drafts']), event => deckEditor.recovery.show(event.currentTarget as HTMLElement),
    'rotate-ccw', 'slide-draft-status');
  slideDraftStatus.hidden = true;
  const pdfPageStatus = element('span', 'pdf-page-status');
  const pdfZoomStatus = button('',()=>pdfReader?.zoom(100),undefined,'pdf-zoom-status');
  pdfZoomStatus.setAttribute('aria-label',local(['恢复 100% 比例','Reset zoom to 100%']));
  const pdfSlider=input(local(['调整 PDF 显示比例','Adjust PDF view zoom']),'100','range');
  pdfSlider.className='pdf-status-zoom-slider';
  pdfSlider.min='25';pdfSlider.max='400';pdfSlider.step='0.01';pdfSlider.hidden=true;
  pdfSlider.addEventListener('input',()=>pdfReader?.zoom(Number(pdfSlider.value)));
  const zoomStep=(amount:number)=>pdfReader?.zoom(Math.min(400,Math.max(25,Number(pdfSlider.value)+amount)));
  const pdfZoomDown=button(local(['减小 PDF 显示比例','Decrease PDF zoom']),()=>zoomStep(-10),'minus','pdf-zoom-step');
  const pdfZoomUp=button(local(['增大 PDF 显示比例','Increase PDF zoom']),()=>zoomStep(10),'plus','pdf-zoom-step');
  pdfZoomDown.hidden=pdfZoomUp.hidden=true;
  const pdfDirtyStatus = element('span', 'pdf-dirty-status');
  const pdfSelectionStatus = element('span', 'pdf-selection-status');
  const pdfReadingQuality = element('span','pdf-inferred-reading-status');
  const pdfCopyVerification=element('span','pdf-copy-verification');
  const verifyPdfCopy=button(local(['核验脱敏副本','Verify redacted copy']),()=>app.act(checkPdfRedactedCopy),'badge-check');
  pdfCopyVerification.setAttribute('role','status');
  pdfCopyVerification.hidden=verifyPdfCopy.hidden=true;
  let copyVerification: {revision:number;state:'verified'|'mismatch'|'partial'} | undefined;
  pdfPageStatus.hidden = pdfZoomStatus.hidden = pdfDirtyStatus.hidden = pdfSelectionStatus.hidden = pdfReadingQuality.hidden = true;
  pdfDirtyStatus.setAttribute('role', 'status');
  pdfSelectionStatus.setAttribute('role', 'status');
  pdfReadingQuality.setAttribute('role','status');
  const sheetPeerStatus = button('',()=>{
    if (document?.format==='xlsx' && request) openOfficeFileVersions(app,scope,document,request.signal,openWordVersionCopy,'xlsx');
  },undefined,'sheet-peer-status');
  sheetPeerStatus.hidden=true;
  const sheetStatusTools = element('div', 'sheet-status-tools');
  let deckEditor: ReturnType<typeof createPresentationEditor>;
  const wordStatusTools = element('div', 'word-status-tools');
  sheetDirtyStatus.hidden = sheetStatusTools.hidden = slideDirtyStatus.hidden = true;
  slideDirtyStatus.setAttribute('role', 'status');
  sheetDirtyStatus.setAttribute('role', 'status');
  wordDirtyStatus.setAttribute('role', 'status');
  const ribbon = element('div', 'document-ribbon');
  const reading = element('div', 'panel-toolbar pdf-reading-toolbar document-reading-controls');
  const pageTools = element('div', 'office-page-tools pdf-reading-toolbar');
  const workspace = element('div', 'office-workspace');
  const center = element('div', 'office-center');
  const notes = element('div', 'office-notes');
  notes.id = 'pptx-notes-' + crypto.randomUUID();
  notes.setAttribute('role', 'region');
  notes.setAttribute('aria-label', officeLabel(app, ['讲者备注', 'Speaker notes']));
  const ruler = element('div', 'office-ruler');
  ribbon.hidden = reading.hidden = ruler.hidden = true;
  const documentRoot = element('div', 'document-body');
  let wrapPreview: ReturnType<typeof wordFloatingWrapPreview>;
  let wordSurface: ReturnType<typeof createWordSelectionSurface>;
  let wordCopySelection: ReturnType<typeof createWordCopySelection>;
  let grouping: ReturnType<typeof wordGroupSelection>;
  const navigation = element('aside', 'office-side office-nav');
  const properties = element('aside', 'office-side office-properties');
  const navContent = element('div', 'office-side-content');
  const pdfCommentVisibility=new Map<string,boolean>();
  const inspector = element('div', 'office-side-content');
  center.append(documentRoot, notes);
  workspace.append(navigation, center, properties);
  const find = input(app.tr('search'), '', 'search');
  const findField = element('label', 'tool-field document-find');
  findField.append(icon('search'), find);
  const savedPage = app.storage(':document-page:' + id);
  const savedSheet = tab.path ? app.storage(':document-sheet-file:' + JSON.stringify([tab.workspaceId, tab.path])) : app.storage(':document-sheet:' + id);
  const savedWord = app.storage(':document-word-page:' + id);
  const wordLayoutKey = savedWord + ':layout';
  const wordLayoutPreference = localStorage.getItem(wordLayoutKey);
  let wordLayout: WordLayout = wordLayoutPreference === 'web' || wordLayoutPreference === 'outline' ? wordLayoutPreference : 'pages';
  const wordToneKey = savedWord + ':paper-tone';
  let wordPaperTone = localStorage.getItem(wordToneKey) === 'warm';
  let wordNav: ReturnType<typeof createWordNavigation>;
  let wordSearch: ReturnType<typeof createWordSearch>;
  let wordPageEditor: ReturnType<typeof createWordPageEditor>;
  const collapsedHeadings = new Set<string>();
  const foldedPaperHeadings = new Set<string>();
  const seededCollapse = new Set<string>();
  let wordViewportToRestore: WordViewportAnchor | undefined;
  let wordEditAnchor: WordViewportAnchor | undefined;
  let restoreWordSelection = false;
  let wordModeSelection: { revision: number; range: WordHistorySelection } | undefined;
  let wordHistorySelection: WordHistorySelection | undefined;
  let placeWordRange: ((range: WordHistorySelection, reveal?: boolean) => boolean) | undefined;

  const wordViewSelectionKey = app.storage(':word-view-range:' + id);
  const wordSelectionHistory = new SelectionHistory<WordHistorySelection>();
  const wordRevisionHistory = new SelectionHistory<{ id?: string; resolvedIndex?: number }>();
  let refreshWordRulers: (() => void) | undefined;
  let refreshWordFormattingMarks: (() => void) | undefined;
  let wordBodyWords = 0;
  let closeWordFormatBar: (() => void) | undefined;
  let wordTableBorderMode: WordTableBorderMode | undefined;
  let previewTableBorder: ReturnType<typeof wordTableBorderPreview>;
  const wordTablePen:WordTablePen = {start:()=>setWordTableBorderMode('draw')};
  let clearWordTableBorderTool: (() => void) | undefined;
  let wordEditing: ReturnType<typeof createWordEditing>;
  const displayKey = app.storage(':office-display:' + id);
  const display: Partial<Record<OfficeDisplay, boolean>> = {};
  const wordPreferenceKey=app.storage(':docx-view:'+(tab.path||id));
  let markFilter:ReturnType<typeof wordMarkOptions>|undefined;
  const wordMarks=()=>markFilter??=editorUI.get('docx').wordMarkOptions(wordPreferenceKey+':word-mark-kinds',()=>show('marks'),enabled=>{
    if (show('marks')!==enabled) toggle('marks');
    else { refreshWordFormattingMarks?.(); syncRibbon() }
  });
  let sheetInspector: ReturnType<typeof createSheetInspector>;
  try { Object.assign(display, JSON.parse(localStorage.getItem(displayKey) ?? '{}')) } catch { /* Default editor panels. */ }
  const scope = { id, workspace: tab.workspaceId, ...toolOwnerArgs(tab) };
  let document: View | undefined;
  let snapshot: Fields = {};
  let wordMarkupRevision: number | undefined;
  let wordTypography: OfficeTypography | undefined;
  let slideTypography: SlideTypography | undefined;
  let wordPapers: HTMLElement[] = [];
  let editableWordFragments: ReadonlyMap<string,HTMLElement[]> | undefined;
  const wordReflowCache = {};
  let wordLayoutProfile: DocxLayoutProfile;
  let fontEpoch=0,provisionalFontEpoch=0;
  // A measurement made during a load is provisional. Identical advances
  // for a probe string do not prove the same breaks in notes or table rows.
  let measuredDuringFontLoad=false;
  // The first read-only pass may end at an authored page boundary. A jump,
  // printing and idle continuation all consume the same pending pass, once.
  let firstWordPass=true;
  let wordPrefix:{revision:number;pages:number;resume:(reason:'idle'|'jump'|'print',target?:number)=>void}|undefined;
  type ResumePapers={prefix:HTMLElement[];cursor:NonNullable<WordPageTransfer['resume']>;target?:number};
  let resumeCause:'idle'|'jump'|'print'|undefined;
  let wordReports: ReturnType<typeof createWordPaperReports>;
  function updateReadingSelection() {
    if (document?.format === 'docx' && !wordEditable()) wordReports.schedule();
  }
  documentRoot.addEventListener('pointerup', updateReadingSelection);
  documentRoot.addEventListener('keyup', updateReadingSelection);
  let wordFieldCodes = false;
  let wordIndexMarks = false;
  const wordFocus: WordPaperFocus = {};
  let paperSelection: ReturnType<typeof mountWordPaperSelection>;
  function selectedWordControls() {
    const selection = window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed || !documentRoot.contains(selection.anchorNode)
        || !documentRoot.contains(selection.focusNode)) return [];
    const range=selection.getRangeAt(0);
    const targets=[...documentRoot.querySelectorAll<HTMLElement>('.office-page:not(.word-measure) [data-word-control-id]')];
    return [...new Set(targets.filter(node=>range.intersectsNode(node)).map(node=>node.dataset.wordControlId!))];
  }
  let wordWindow: ReturnType<typeof wordPageWindow> | undefined;
  let disposed = false;
  let loadController: AbortController | undefined;
  let busy = false;
  let slidePreviewRetry: number | undefined;
  let slidePreviewRetryDelay = 100;
  let switchingMode = false;
  let pdf = Math.max(1, Math.floor(Number(localStorage.getItem(savedPage))) || 1);
  let sheet = Math.max(0, Number(localStorage.getItem(savedSheet)) || 0);
  let wordPage = Math.max(1, Number(localStorage.getItem(savedWord)) || 1);
  // Keep navigation and virtualization anchored to the viewport. In edit mode
  // the caret can be on the next sheet while the previous footer is visible.
  function paintWordPageStatus(): void {
    const label = local(['第 ', 'Page ']) + (wordFocus.page?.index ?? wordPage) + ' / ' +
      (wordPrefix ? local(['排版中，已排 ', 'Paginating, laid out '])+wordPrefix.pages : wordPapers.length);
    if (wordPageStatus.textContent !== label) wordPageStatus.textContent = label;
    wordStatus?.refresh();
  }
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
  let jumpToWordRevision: ((ids: string[]) => HTMLElement | undefined) | undefined;
  let wordBlocks: ReturnType<typeof createWordBlockRenderer>;
  let wordReview: ReturnType<typeof createWordReview>;
  let wordMailMerge: WordMailMerge | undefined;
  let wordDesignMode = false;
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
  let pictureCrop: { drawingId: string; frame: HTMLElement; editor: NonNullable<ReturnType<typeof wordPictureCrop>> } | undefined;
  const wordGraphics = new Map<string, Fields>();
  let sheetTarget: SheetSelection | undefined;
  const sheetHistory = new SelectionHistory<SheetViewAnchor>();
  let sheetNavigationVersion = 0;
  let sheetHistoryAnchor: { selection: SheetViewAnchor; navigation: number } | undefined;
  let workbookSurface: ReturnType<typeof createWorkbookSurface>;
  const printPreviews = createPrintPreviews(app);
  let pdfTarget: PdfSelection = { page: pdf };
  let pdfReadLocation: PdfViewLocation | undefined;
  let pdfEditLocation: PdfViewLocation | undefined;
  let pdfRestoreLocation: PdfViewLocation | undefined;
  let restoredPdfRibbon:string|undefined;
  let pdfEditSelection: { revision: View['revision']; target: PdfSelection } | undefined;
  let pdfReselect: PdfSelection | undefined;
  let pdfFormRevision: string | undefined;
  const pdfSelectionHistory = new SelectionHistory<ReturnType<typeof pdfHistoryAnchor>>();
  let pdfHistoryFocus: { page:number; revision:number; caret:number; owner:Element|null } | undefined;
  function pdfHistoryAnchor() {
    return { target:pdfTarget, location:pdfReader?.location(), ...pdfSurface.navigation.pages.capture(),
      caret:undefined as number | undefined };
  }
  let pdfReviewVisible = false;
  let pdfObjectsVisible=false;
  let pdfClipOutlines=false;
  const selectedPdfAnnotations=new Set<string>();
  let pdfOcrVisible = false;
  let pdfOcr: ReturnType<typeof createPdfOcrPanel> | undefined;
  let pdfScanVisible = false;
  let pdfScan: ReturnType<typeof createPdfScanPanel> | undefined;
  let pdfComparison: ReturnType<typeof openPdfComparison> | undefined;
  let wordComparison: ReturnType<typeof openWordComparison> | undefined;
  const pdfExpandedThreads = new Set<string>();
  let pdfReviewAuthor = '';
  let hidePdfReview = false;
  const pdfReviewDisplay:PdfReviewDisplay={query:'',order:'page'};
  let pdfReader: ReturnType<typeof mountPdfReader>;
  let pdfViewLanguage = app.language;
  let sheetView: ReturnType<typeof mountSheetView> | undefined;
  const circledValidationSheets=new Set<string>();
  let companion: ReturnType<typeof createSheetCompanion> | undefined;
  let sheetDrawingRestore: Parameters<typeof mountSheetView>[3]['retainDrawing'];
  let ribbonFrame = 0;
  let wordControlPress: { pointer: number; revision: number; repaint: boolean } | undefined;
  let pdfSurface: ReturnType<typeof createPdfWorkspace>;
  let pendingMutation: Promise<void> = Promise.resolve();
  let pendingWordSize: { paragraph: string; base: number; committed?: number } | undefined;
  let lastAcceptedSlideRevision = -1;
  let verifySlideSaveRetry = false;
  type PictureStore = ReturnType<typeof documentImages>;
  let pictures: PictureStore;
  let pictureUrl: PictureStore['url'];
  let pic: PictureStore['picture'];
  let request: AbortController | undefined;
  let sequence = 0;
  let lastFoundText = '';
  bar.hidden = true;
  status.append(format, slideActivityStatus, wordPageStatus, wordCountStatus, wordCollectedStatus, wordDirtyStatus, sheetDirtyStatus,
    slideSummaryStatus, slideDirtyStatus, slideDraftStatus,
    pdfPageStatus, pdfZoomStatus, pdfZoomDown, pdfSlider, pdfZoomUp, pdfSelectionStatus, pdfDirtyStatus, sheetPeerStatus,
    pdfReadingQuality, verifyPdfCopy, pdfCopyVerification, sourceStatus);
  bar.append(status, sheetStatusTools, wordStatusTools, actions);
  let wordStatus: ReturnType<typeof installWordStatusMenu>;
  const finalBanner=element('div','word-final-banner');
  finalBanner.hidden=true;
  finalBanner.setAttribute('role','status');
  const continueEditing=button(officeLabel(app,['继续编辑','Edit anyway']),()=>finalPrompt(false),undefined,'flat-button');
  finalBanner.append(element('span','',officeLabel(app,['此文档已标记为定稿，继续编辑将移除定稿标记。','Marked as final. Editing will remove this mark.'])),continueEditing);
  const slideFinalBanner = element('div', 'office-slide-final');
  slideFinalBanner.hidden = true;
  const resumeEditing = button(officeLabel(app, ['恢复编辑', 'Resume editing']), () => app.act(async () => {
    if (document?.mode === 'edit') await applyCommand({ command: editorUI.get('pptx').finalCommand(false) });
    else mode.click();
  }));
  slideFinalBanner.append(element('span', '', officeLabel(app, ['此演示文稿已标记为定稿', 'This presentation is marked as final'])), resumeEditing);
  host.append(slideFinalBanner, finalBanner, reading, ribbon, ruler, workspace, bar);
  let pdfContext: ReturnType<typeof createPdfContext>;
  find.addEventListener('keydown', event => {
    if (event.isComposing) return;
    if (document?.format==='pdf' && (event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey
      && event.key.toLowerCase()==='a') {
      // Selecting the visible hit places a range on the page. A focused
      // query still owns Select All, even before a second click in the box.
      event.preventDefault();
      event.stopPropagation();
      find.select();
      return;
    }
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
  let pdfQueue: InstanceType<typeof PdfWorkQueue>;
  const get = (fields: Fields = { page: pdf, view: 'workbench' }, signal?: AbortSignal,work?:PdfWork) => {
    const read=(cancellation?:AbortSignal)=>app.api<{ document: View; content: Fields }>('document.preview', {
      ...scope,
      ...(mountedFormat !== 'docx' || wordReview.mode === 'markup' ? {} : { reviewMode: wordReview.projection }),
      ...(document?.format === 'pptx' ? deckEditor.text.request(fields.view) : undefined),
      ...(document?.format === 'pdf' && hidePdfReview && !fields.print && (!fields.view || fields.view === 'workbench') ? {hideReview:true} : {}),
      ...(document?.format !== 'pdf' ? {} : pdfSurface.navigation.preview(document.mode === 'read')),
      ...fields,
    }, cancellation);
    if(document?.format!=='pdf')return read(signal);
    return pdfQueue.run(work??editorUI.get('pdf').pdfWorkFor(fields),typeof fields.page==='number'?fields.page:undefined,signal,read);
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
  function editCollectedWordRanges(ranges: readonly Range[], action: 'delete' | 'bold' | 'italic' | 'font' | 'replace', value?:string): (() => Promise<void>) | undefined {
    const word = obj(snapshot.word);
    const protection = obj(obj(word.settings).documentProtection);
    const guarded = protection.enforcement === true;
    if (!ranges.length || !document || !wordEditable() || word.trackChanges === true ||
      guarded && (protection.edit !== 'readOnly' || action !== 'delete' && action!=='replace' && protection.formatting)) return;
    const revision = document.revision;
    const parts: WordFormatRange[] = [];
    for (const range of ranges) {
      const start = editorUI.get('docx').wordPaperPoint(documentRoot, range.startContainer, range.startOffset);
      const end = editorUI.get('docx').wordPaperPoint(documentRoot, range.endContainer, range.endOffset);
      if (!start || start.paragraphId !== end?.paragraphId || start.offset >= end.offset
        || wordEditing.clipboard.localPaste({ start, end })) return;
      const paragraph = wordNodes.get(start.paragraphId);
      if (!paragraph || !editorUI.get('docx').isWordTextEditable(list(paragraph.runs))) return;
      parts.push({ paragraph, start: start.offset, end: end.offset });
    }
    if (!editorUI.get('docx').wordRangeAllowed(word,parts)) return;
    const first = parts[0]!;
    const id = text(first.paragraph?.id);
    const collected=parts.map((part,index)=>({
      ...editorUI.get('docx').wordParagraphSelection(text(part.paragraph?.id),part.start,part.end),
      backward:wordCopySelection.backward(ranges[index]!),active:wordCopySelection.active(ranges[index]!),
    }));
    const captured={...(collected.find(item=>item.active)??collected[0]!),collected};
    const replacement=action==='replace'?value??'':'';
    const command: Fields | undefined = action==='font' ? editorUI.get('docx').wordRunFormatting(parts).patch({fontFamily:value})
      : action !== 'delete' && action!=='replace' ? editorUI.get('docx').wordRunFormatting(parts).toggle(action)
      : guarded ? { kind:'document.batch',commands:[...parts].reverse().map(({paragraph,start,end})=>({
        kind:'word.editTextSelection',paragraphId:paragraph?.id,startOffset:start,endOffset:end,text:replacement,
      })) }
      : { kind: 'word.replaceFoundRanges', replacement, ranges: parts.map(({ paragraph, start, end }) => ({
        paragraphId: text(paragraph?.id), startOffset: start, endOffset: end, expected: text(paragraph?.text).slice(start, end),
      })) };
    if (!command) return;
    return async () => {
      if (!wordEditable() || disposed || document?.revision !== revision) return;
      const at=first.start+replacement.length;
      const after = action === 'delete'||action==='replace' ? editorUI.get('docx').wordParagraphSelection(id,at,at) : captured;
      await applyCommand({ command }, { word: { before: captured, after } });
    };
  }
  type EditContext = {
    pdf?: PdfPageDestination;
    word?: WordSelectionChange;
    sheet?: SheetViewAnchor;
    sheetInput?: SheetInputChange & { result?: SheetInputResult };
    sortOrigin?: SheetViewAnchor;
    prepareWord?: () => WordPaperChange | undefined | Promise<WordPaperChange | undefined>;
  };
  function applyCommand(data: Fields & SlideEditOptions, context: EditContext = {}): Promise<void> {
    const { pdf: selectedPdfPage, sheet: sheetSelection, sheetInput, sortOrigin, prepareWord: makePaperChange } = context;
    let wordSelection = context.word;
    const prepareSlide = deckEditor?.beginEdit(data);
    const { slideNavigation, slideTextSource, slidePlacementBefore, ...requestData } = data;
    const expected = document?.revision;
    // A paragraph dialog can open while a preceding size edit is still
    // painting. Only chain these two local, disjoint changes to the same
    // paragraph. An unrelated edit must still fail the revision check.
    const queuedWordCommand = document?.format === 'docx' && !data.direction && !makePaperChange ? obj(data.command) : undefined;
    const predecessor = queuedWordCommand?.kind === 'word.setParagraphFormat' && queuedWordCommand.paragraphId === pendingWordSize?.paragraph
      && pendingWordSize?.base === expected ? pendingWordSize : undefined;
    const sizeEdit: typeof pendingWordSize = queuedWordCommand?.kind === 'word.setRunFormat' && typeof queuedWordCommand.paragraphId === 'string'
      && typeof obj(queuedWordCommand.format).fontSize === 'number' && Object.keys(obj(queuedWordCommand.format)).length === 1 && expected !== undefined
      ? { paragraph: queuedWordCommand.paragraphId, base: expected } : undefined;
    pendingWordSize = sizeEdit;
    let beforeSelection = document?.format === 'docx' && !data.direction
      ? wordSelection?.before ?? (wordTarget.cellRange ? undefined :
        paperSelection.preview.heldRange ?? currentWordRange()) : undefined;
    const beforeSheet = document?.format === 'xlsx' && !data.direction ? sortOrigin ?? sheetInput?.before ?? sheetView?.selectionAnchor() : undefined;
    const sheetNavigation = sheetNavigationVersion;
    const beforePdf = document?.format === 'pdf' && !data.direction ? pdfHistoryAnchor() : undefined;
    const pdfFocusOwner = document?.format === 'pdf' && data.direction ? window.document.activeElement : null;
    const task = pendingMutation.then(async () => {
      if (!document || document.mode !== 'edit') {
        if (slidePlacementBefore || slideTextSource) throw new Error(local(['幻灯片当前不可编辑，可继续编辑或复制草稿', 'The slide is unavailable for editing. Resume or copy the draft.']));
        return;
      }
      if (document.format === 'docx') wordEditing?.clipboard.closeResult();
      const prepared = makePaperChange?.();
      const paperChange = prepared instanceof Promise ? await prepared : prepared;
      if (makePaperChange && !paperChange) return;
      if (paperChange) {
        const { command, selection } = paperChange;
        data = { command, typingGroup:paperChange.typingGroup, typingCount:paperChange.typingCount,
          wordParagraphUpdate: command.kind === 'word.editTextSelection' && wordReview.mode === 'markup'
            && wordMarkupRevision === document.revision };
        wordSelection = selection;
        beforeSelection = selection.before;
      }
      const originalMutation = obj(data.command);
      let mutation = originalMutation;
      if (document.format === 'docx' && ['word.editTextSelection','word.setRunFormat','word.setPhoneticGuide','document.batch'].includes(text(mutation.kind))) {
        const resolveStory = (item: Fields): Fields => {
          if (item.kind !== 'word.setRunFormat' && item.kind !== 'word.editTextSelection' && item.kind!=='word.setPhoneticGuide') return item;
          const owner = text(item.paragraphId);
          const box = wordTextBoxParagraphs.get(owner), story = wordPageStoryParagraphs.get(owner);
          if (box) return { ...item, kind:'word.editTextBoxParagraph', paragraphIndex:box.index, drawingId:box.drawingId };
          if(item.kind==='word.setPhoneticGuide')return item;
          if (story) return { ...item, ...story.target, kind:'word.editPageStory', action:'editRange', paragraph:story.index };
          if (wordNoteParagraphs.has(owner)) return { ...item, kind:'word.editNoteRange' };
          const control = wordControlParagraphs.get(owner);
          if (control?.type !== 'rich-text' || item.kind !== 'word.setRunFormat') return item;
          const { startOffset, endOffset, format } = item;
          return { kind:'word.updateContentControl', contentControlId:control.contentControlId,
            range:{ startOffset, endOffset, format, formatOnly:true } };
        };
        if (mutation.kind !== 'document.batch') mutation = resolveStory(mutation);
        else if (list(mutation.commands).every(item=>item.kind==='word.setRunFormat')) {
          mutation = { ...mutation, commands:list(mutation.commands).map(resolveStory) };
        }
        data = { ...data, command:mutation };
      }
      if (document.format === 'docx' && obj(snapshot.word).trackChanges && !data.direction && mutation.kind) {
        const author = localStorage.getItem(app.storage(':word-revision-author'));
        if (author) {
          const withAuthor = (item: Fields): Fields => item.kind === 'document.batch'
            ? { ...item, commands: list(item.commands).map(withAuthor) }
            : { revisionAuthor: author, ...item };
          mutation = withAuthor(mutation);
          data = { ...data, command: mutation };
        }
      }
      if (sheetInput && (document.revision !== sheetInput.revision || remoteRevision > sheetInput.revision)) {
        throw new Error(local(['工作簿已更新，请核对当前单元格后重试。', 'The workbook has changed. Check the cell and try again.']));
      }
      if (document.format === 'xlsx' && !data.direction) {
        // Clearing filters restores hidden rows around the current cell. Include
        // the frozen anchor in that edit so saving it cannot mask the undo.
        const actions = mutation.kind === 'document.batch' ? list(mutation.commands) : [mutation];
        const id = text(actions[0]?.sheetId);
        if (id && actions.every(action => action.kind === 'sheet.setAutoFilterColumn' &&
            action.clearFilteredRows === true && action.criteria === null && action.sheetId === id)) {
          const view = obj(sheets().find(sheet => sheet.id === id)?.view);
          const position = zoomEdits.pendingFrozen({id, view});
          if (position) mutation = {kind:'document.batch', commands:[...actions,position]};
        }
      }
      if (document.format === 'pptx' && !data.direction && editorUI.get('pptx').finalPresentation(obj(snapshot.presentation)) && !editorUI.get('pptx').clearsFinal(mutation)) {
        throw new Error(local(['文稿已定稿，请先恢复编辑。', 'Resume editing before changing a final presentation.']));
      }
      const pdfEdit = document.format === 'pdf' ? obj(data.edit) : undefined;
      if (wordFinal() && !data.direction && !(mutation.kind==='word.setCustomProperty' &&
          mutation.name===finalProperty()?.name && mutation.remove===true)) {
        throw new Error(local(['此文档已定稿，请先选择继续编辑。','This document is marked as final. Choose Edit anyway first.']));
      }
      if (document.format === 'docx' && wordMailMerge?.previewing && !data.direction) {
        throw new Error(local(['退出合并预览后编辑原文档', 'Exit mail merge preview to edit the source document']));
      }
      if (document.format === 'docx' && wordReview.mode !== 'markup' && !data.direction
          && !['word.resolveRevision', 'word.setTrackChanges'].includes(text(mutation.kind))) {
        throw new Error(local(['切换到标记视图后继续编辑正文', 'Switch to All markup to edit the document text']));
      }
      const guardedNote = document.format === 'pptx' && mutation.kind === 'presentation.setNotesText'
        && Array.isArray(mutation.expectedParagraphTexts);
      const usesCommittedRange = ['presentation.formatTextRange', 'presentation.setTextHyperlink', 'presentation.replaceTextRange', 'presentation.setShapeTextCharacters', 'presentation.insertTextToken',
        'presentation.clearTextFormatting', 'presentation.setParagraphProperties', 'presentation.setTextBoxProperties'].includes(text(mutation.kind))
        || guardedNote;
      const usesCurrentGeometry = mutation.kind === 'presentation.nudgeShapes'
        || mutation.kind === 'presentation.setShapeTransform' && typeof mutation.transformProperty === 'string';
      let revision = paperChange || predecessor?.committed === document.revision || data.direction || usesCommittedRange || usesCurrentGeometry || pdfEdit?.operation === 'setFormFieldValue'
        ? document.revision : expected;
      // A completed save advances the revision while the focused notes pane
      // retains its projection. The runtime still checks every source paragraph.
      if (guardedNote) revision = Math.max(document.revision, lastAcceptedSlideRevision);
      if (slideTextSource && document.format === 'pptx' && (expected !== document.revision
        || Number(documentRoot.dataset.currentDocumentRevision) > document.revision)) {
        const current = await get();
        if (current.document.mode !== 'edit' || !deckEditor.recovery.matches(obj(current.content.presentation), slideTextSource)) {
          throw new Error(local(['原文字已更新，可恢复或复制草稿', 'The original text changed. Recover or copy the draft.']));
        }
        revision = current.document.revision;
      }
      const finishSlide = prepareSlide?.(mutation);
      const reviewBefore = document.format === 'docx' && mutation.kind === 'word.resolveRevision' ? {
        active: wordReview.activeId,
        resolved: text(mutation.revisionId),
        order: editorUI.get('docx').wordLogicalRevisions(list(obj(snapshot.word).revisions)),
      } : undefined;
      const lastWordEdit = mutation.kind === 'document.batch' ? list(mutation.commands).at(-1) : mutation;
      const newNote = document.format === 'docx' && lastWordEdit?.kind === 'word.insertNote' && lastWordEdit.text === ''
        ? { type: lastWordEdit.noteType === 'footnote' ? 'footnote' as const : 'endnote' as const,
          previous: new Set(list(obj(snapshot.word)[text(lastWordEdit.noteType)+'s']).map(note=>note.id)) } : undefined;
      const beforeComments = document.format === 'docx' && mutation.kind === 'word.addComment'
        ? new Set(list(obj(snapshot.word).comments).map(comment => comment.id)) : undefined;
      const drawingsBefore = document.format==='docx' && data.selectPlacedDrawing === true
        ? new Set([...wordGraphics.keys(),...wordPictures.keys()]) : undefined;
      const previousBoxes = document.format === 'docx' && mutation.kind === 'word.insertTextBox' && data.editInsertedTextBox === true
        ? new Set(wordGraphics.keys()) : undefined;
      const appendTableRow = document.format === 'docx' && mutation.kind === 'word.insertTableRow' && data.editInsertedTableRow === true
        ? { tableId: text(mutation.tableId), after: text(mutation.referenceRowId) } : undefined;
      const tableForm=document.format==='docx' && mutation.tableId ? host.querySelector('dialog.word-settings[open]') : undefined;
      const removedTableIndex = document.format==='docx' && (mutation.kind==='word.deleteLastTableBand'||mutation.kind==='word.deleteTable')
        ? list(obj(snapshot.word).blocks).findIndex(block=>block.id===mutation.tableId) : -1;
      const reshaped = document.format==='docx' && mutation.tableId && mutation.tableId===wordTarget.table?.id && !appendTableRow &&
        ['word.reshapeTable','word.insertTableRow','word.insertTableColumn','word.deleteTableRow','word.deleteTableColumn'].includes(text(mutation.kind)) ?
        {
          row:list(wordTarget.table?.rows).findIndex(item=>item.id===(mutation.referenceRowId ?? mutation.rowId ?? wordTarget.row?.id))
            + (mutation.kind==='word.insertTableRow' && mutation.position==='after' ? 1 : 0),
          column:number(wordTarget.cell?.gridColumnIndex) + (mutation.kind==='word.insertTableColumn' ? number(mutation.gridOffset) : 0),
        } : undefined;
      const tableCellAfter = document.format === 'docx' && mutation.tableId === wordTarget.table?.id
        ? mutation.kind === 'word.mergeTableCells' ? editorUI.get('docx').wordTableMergeTarget(wordTarget)?.primary
          : mutation.kind === 'word.splitTableCell' ? text(mutation.cellId) : undefined : undefined;
      const viewport = document.format === 'xlsx' && !data.direction ? sheetView?.formulaViewport() : undefined;
      const proposedMutation = viewport ? { ...mutation, formulaViewport: viewport } : mutation;
      const submitted = document.format === 'pptx' ? requestData : data;
      let commandData = viewport || mutation !== originalMutation ? { ...submitted, command: proposedMutation } : submitted;
      let information:{sheet:string;cell:string;title:string;message:string}|undefined;
      if (document.format === 'xlsx' && !data.direction && editorUI.get('xlsx').requiresDataValidation(mutation, sheets())) {
        const { content } = await get({ view: 'validateInput', command: proposedMutation }, request?.signal);
        const issues = list(content.issues);
        const rejected = issues.find(issue => issue.severity === 'stop');
        const issue = rejected ?? issues.find(issue=>issue.severity==='warning') ?? issues[0];
        if (issue) {
          const inTool = ['sheet.appendRecord', 'sheet.categorizedSubtotal', 'sheet.consolidateRanges', 'sheet.createPivotTable'].includes(text(mutation.kind));
          if (inTool && rejected) throw new Error([text(issue.title) || local(['输入不符合验证规则', 'Value does not meet validation rules']),
            text(issue.message), text(issue.cell)].filter(Boolean).join(' · '));
          const location = (candidate: Fields) => {
            const cell = text(candidate.cell);
            const name = sheetInput?.groupedSheets?.length ? sheets().find(item=>item.id===candidate.sheetId)?.name : undefined;
            return name && cell ? text(name)+'!'+cell : cell;
          };
          const cell = location(issue);
          const anchor = sheetInput && issues.length === 1 && !inTool && /^[A-Z]+\d+$/u.test(cell)
            ? documentRoot.querySelector<HTMLElement>('.worksheet-grid:not([hidden]) td[data-cell="' + cell + '"]') : null;
          // Only a directly typed single-cell value can carry an informational
          // notice after the edit. Bulk edits, tools and approvals keep their review.
          if(sheetInput&&issues.length===1&&issue.severity==='information'&&mutation.kind==='sheet.setCell'&&
              !sheetInput.groupedSheets?.length&&cell===mutation.cell&&issue.sheetId===mutation.sheet){
            information={sheet:text(mutation.sheet),cell,title:text(issue.title),message:text(issue.message)};
          }
          const decision = information?'accepted':await editorUI.get('xlsx').promptSheetValidation(app, { cell, anchor, title: text(issue.title),
            message: text(issue.message), severity: text(issue.severity),
            related: [...new Set(issues.map(location).filter(candidate=>candidate && candidate!==cell))] }, inTool);
          if (!sheetInput && decision === 'retry' && mutation.kind === 'sheet.setCell') {
            const formula = text(obj(mutation.formula).text);
            sheetView?.retry(text(mutation.sheet), text(mutation.cell), formula ? '=' + formula : String(mutation.value ?? ''));
          }
          if (decision !== 'accepted' || rejected) {
            if (sheetInput) sheetInput.result = decision === 'retry' ? 'retry' : 'cancelled';
            // A special-paste menu can be gone when its rejection closes. Keep
            // keyboard actions, including Esc on the copy outline, on the sheet.
            else if (sheetSelection && !inTool && sheetNavigation === sheetNavigationVersion) sheetView?.focus();
            if (inTool) throw new Error(mutation.kind === 'sheet.appendRecord'
              ? local(['录入记录待修改', 'Revise the record before adding it'])
              : local(['请调整输出后重试', 'Revise the report output before retrying']));
            return;
          }
          commandData = { ...requestData, command: { ...proposedMutation, validationApproval: content.approval } };
        }
      }
      if (document.format==='docx' && !data.direction) {
        if (!wordSelection && mutation.kind === 'word.insertHardBreak') {
          // The first break moves to the next page/column. With a blank page the
          // caret belongs between the two breaks, not after the second one.
          const id = text(mutation.paragraphId);
          const offset = number(mutation.offset) + 1;
          wordSelection = { before: beforeSelection, after: editorUI.get('docx').wordParagraphSelection(id, offset, offset) };
        }
        commandData={...commandData,beforeSelection,afterSelection:wordSelection?.after};
      }
      const previousCursor = document.cursor;
      const update = await app.api<View & {change?:{historyMerged?:boolean;selection?:WordHistorySelection;documentId?:string;baseRevision?:number;revision?:number;paragraphUpdate?:unknown}}>(pdfEdit ? 'document.pdfEdit' : 'document.command', { ...scope, ...commandData, revision });
      if (sizeEdit && update.id === id && update.revision === sizeEdit.base + 1) sizeEdit.committed = update.revision;
      if (document.format==='xlsx'&&!disposed&&update.revision!==document.revision) editorUI.get('xlsx').notifySheetRevision(update.revision);
      if (sheetInput) sheetInput.result = 'applied';
      if (document.format === 'pptx') lastAcceptedSlideRevision = update.revision;
      if (pdfEdit && !data.direction && update.revision === document.revision) return;
      if (document.format === 'docx' && update.revision === document.revision) return;
      const revisedWordPaste = document.format === 'docx' && data.replaceWordPaste === true && update.revision !== document.revision;
      const mergedTyping = document.format==='docx' && !!paperChange && update.change?.historyMerged===true;
      const movedWordCursor = document.format === 'docx' && (update.cursor !== previousCursor || mergedTyping);
      const movedSheetCursor = document.format === 'xlsx' && update.cursor !== previousCursor;
      const outlineChange = movedSheetCursor && !data.direction &&
        (mutation.kind==='sheet.setOutline'||mutation.kind==='document.batch') ? sheetView?.outlineChange(mutation) : undefined;
      if (document.format==='xlsx' && (movedSheetCursor || update.revision!==document.revision)) {
        workbookSurface.actions.audit.clear();
      }
      const changedSheetInteraction = document.format==='xlsx' && obj(mutation.xlsxInteraction).replace===true
        && update.revision!==document.revision;
      const movedSlideCursor = document.format === 'pptx' && update.cursor !== previousCursor;
      if (movedSlideCursor && ['presentation.addShape', 'presentation.addConnector'].includes(text(mutation.kind))) {
        editorUI.get('pptx').rememberSlideDrawingPreset(text(mutation.preset));
      }
      const movedPdfCursor = document.format === 'pdf' && update.cursor !== previousCursor;
      const relocatedChart = movedSheetCursor && mutation.kind==='sheet.moveChartToSheet';
      if (relocatedChart) workbookSurface.relocateChart();
      let restoredSheet = movedSheetCursor ? sheetHistory.restore(data.direction, previousCursor, update.cursor) : undefined;
      if(movedSheetCursor&&['sheet.addShape','sheet.addTextBox','sheet.addWordArt','sheet.addCamera','sheet.addFormControl'].includes(text(mutation.kind))){
        const previous=list(sheets().find(item=>item.id===mutation.sheetId)?.drawings).map(item=>text(item.id));
        sheetDrawingRestore={sheet:text(mutation.sheetId),id:'',previous};
      }
      if (movedSheetCursor && ['sheet.setDrawingAnchor','sheet.setDrawingCrop','sheet.setDrawingAppearance','sheet.setDrawingRotation','sheet.updateChartSeries','sheet.setShapeText',
        'sheet.setChartSource','sheet.setChartAppearance','sheet.setChartTitle','sheet.setChartSelection'].includes(text(mutation.kind))) {
        sheetDrawingRestore = {sheet:text(mutation.sheetId),id:text(mutation.drawingId),
          ...(mutation.kind==='sheet.updateChartSeries' ? {seriesIndex:number(mutation.seriesIndex)} : {})};
      }
      if ((movedSheetCursor || changedSheetInteraction) && (sheetInput || sheetSelection)) restoredSheet = information ? sheetInput?.before : sheetInput?.after ?? sheetSelection;
      else if (movedSheetCursor && mutation.kind === 'workbook.moveSheet') restoredSheet = beforeSheet;
      if (restoredSheet) sheetHistoryAnchor = { selection: restoredSheet, navigation: sheetNavigation };
      if (movedWordCursor && (data.direction === 'undo' || data.direction === 'redo')) {
        wordHistorySelection = wordSelectionHistory.restore(data.direction, previousCursor, update.cursor) ?? update.change?.selection;
      }
      if (paperChange && movedWordCursor) {
        const after = paperChange.selection.after;
        if (paperChange.canRestore()) wordHistorySelection = after;
        else {
          const retained = editorUI.get('docx').wordPaperSelection(documentRoot);
          if (retained && after && mutation.kind === 'word.editTextSelection') {
            const start = number(mutation.startOffset), end = number(mutation.endOffset);
            const offset = after.start.offset;
            const rebase = (point: WordHistorySelection['start']) => point.paragraphId !== mutation.paragraphId || point.offset <= start
              ? point : { ...point, offset: offset + Math.max(0, point.offset - end) };
            wordHistorySelection = { ...retained, start: rebase(retained.start), end: rebase(retained.end) };
          } else wordHistorySelection = retained;
        }
      } else if ((movedWordCursor || revisedWordPaste) && wordSelection?.after) {
        wordHistorySelection = wordSelection.after;
      } else if (movedWordCursor && !data.direction && beforeSelection && document.format === 'docx') {
        const operations = mutation.kind === 'document.batch' ? list(mutation.commands) : [mutation];
        if (operations.length && operations.every(item => ['word.setRunFormat', 'word.setParagraphFormat', 'word.setSectionLayout', 'word.setSectionLineNumbers', 'word.editList',
          'word.updateStyle', 'word.renameBookmark', 'word.positionTable', 'word.setTableProperties',
          'word.resizeTableColumn', 'word.setTableRowProperties', 'word.resizeTable', 'word.moveTable',
          'word.setTableCellProperties', 'word.patchTableCellBorders', 'word.setTextBoxDirection',
          'word.insertTableRow', 'word.insertTableColumn', 'word.setEditableRange', 'word.setDocumentProtection'].includes(text(item.kind))
          || item.kind === 'word.editPageStory' && item.paragraphFormat
          || (item.kind === 'word.editTextBoxParagraph' || item.kind === 'word.editPageStory' || item.kind === 'word.editNoteRange') && item.format
          || item.kind === 'word.updateContentControl' && obj(item.range).formatOnly === true)) {
          wordHistorySelection = beforeSelection;
        }
      }
      deckEditor?.updateTextRange(mutation);
      if (document.format === 'pdf') {
        const restored = movedPdfCursor && pdfSelectionHistory.restore(data.direction, previousCursor, update.cursor);
        pdfHistoryFocus=restored && restored.caret!==undefined ? {
          page:restored.target.page,revision:update.revision,caret:restored.caret,owner:pdfFocusOwner,
        } : undefined;
        if (restored) {
          pdf = restored.target.page;
          pdfTarget = restored.target;
          pdfReselect = restored.target;
          pdfRestoreLocation = restored.location?.page === pdf ? restored.location : undefined;
          pdfSurface.navigation.pages.restore(restored.pages, restored.pivot);
          localStorage.setItem(savedPage, String(pdf));
        } else if (selectedPdfPage !== undefined) {
          const selection = typeof selectedPdfPage === 'number' ? { page:selectedPdfPage, group:[selectedPdfPage] } : selectedPdfPage;
          pdf = selection.page;
          localStorage.setItem(savedPage, String(pdf));
          pdfSurface.navigation.pages.restore(selection.group, pdf);
          if (selection.location) pdfRestoreLocation = selection.location;
          if (selection.target?.page===pdf) pdfReselect=selection.target;
          pdfTarget = { page: pdf };
        } else if (!data.direction || movedPdfCursor) {
          // Rebuilding the reader after an in-page edit must preserve its temporary rotation and anchor.
          if (beforePdf?.location?.page === pdf) pdfRestoreLocation = beforePdf.location;
          const editOperation = text(pdfEdit?.operation);
          const keepsObject = ['replaceText','setTextStyle','clearTextStyle','setTextBlockGeometry','setImagePlacement',
            'setImageCrop','setImageOpacity','replaceImageOccurrence'].includes(editOperation)
            || editOperation==='batch' && Boolean(beforePdf?.target.text)
              && list(pdfEdit?.edits).every(item=>item.operation==='replaceText')
            || editOperation==='batch' && Boolean(beforePdf?.target.image)
              && list(pdfEdit?.edits).every(item=>['setImagePlacement','setImageCrop'].includes(text(item.operation)))
            || editOperation==='batch' && Boolean(beforePdf?.target.textBlocks?.length || beforePdf?.target.textStyleRanges?.length)
              && list(pdfEdit?.edits).every(item=>['setTextBlockGeometry','setTextStyle','clearTextStyle'].includes(text(item.operation)))
            || Boolean(beforePdf?.target.fieldWidgets?.length) && (editOperation==='duplicateFormField'
              || editOperation==='batch' && list(pdfEdit?.edits).every(item=>['updateFormField','duplicateFormField'].includes(text(item.operation))))
            || pdfEdit?.fieldId && pdfEdit.fieldId === beforePdf?.target.field?.id
            || (editOperation.startsWith('update') || editOperation==='moveAnnotation') && pdfEdit?.annotationId && pdfEdit.annotationId === beforePdf?.target.annotation?.id;
          if (movedPdfCursor && keepsObject) {
            // Pointer selection may change while a numeric field commits on blur.
            // Keep the mutation bound to its old target, then restore the newly picked occurrence.
            pdfReselect = pdfTarget.page===pdf && pdfTarget.image && pdfTarget!==beforePdf?.target
              ? pdfTarget : beforePdf?.target;
          }
          pdfTarget = { page: pdf, annotation: pdfTarget.annotation };
        }
      }
      // Section splitting creates fresh paragraph identities at compile time.
      // Resolve the destination against the refreshed AST, including an
      // oriented insertion at the very start of the document.
      const sectionAnchor = document.format==='docx' && mutation.kind==='word.insertSectionBreak'
        && typeof mutation.offset==='number' && !data.direction
        ? list(obj(snapshot.word).blocks).findIndex(item=>item.id===mutation.paragraphId) : -1;
      const textUpdate = paperChange && {
        revision: update.revision, update,
        paragraph: mutation.kind === 'word.editTextSelection' && paperChange.canRestore()
          ? text(mutation.paragraphId) : undefined,
      };
      if (document.format === 'pptx' && deckEditor.inlineEditor()) {
        observeSlideRevision(update);
        app.markTabDirty(tab, update.dirty || deckEditor.recovery.hasDraft);
      } else await load(false, textUpdate);
      paperChange?.committed(update.revision);
      if (movedWordCursor && !data.direction && document.format==='docx' && !wordSelection) {
        if (sectionAnchor>=0) {
          const firstBlank=mutation.blankOrientation && sectionAnchor===0 && mutation.offset===0;
          const target=list(obj(snapshot.word).blocks)[sectionAnchor+(firstBlank?0:1)];
          const id=text(target?.id);
          if (target?.type==='paragraph' && wordNodes.has(id)) {
            const after=editorUI.get('docx').wordParagraphSelection(id,0,0);
            wordSelection={before:beforeSelection,after};
            placeWordRange?.(after,true);
          }
        }
        if (newNote) {
          const entry = list(obj(snapshot.word)[newNote.type+'s']).find(note=>!newNote.previous.has(note.id));
          const id = entry && editorUI.get('docx').wordNoteParagraphId(newNote.type,text(entry.id),0);
          if (id && wordNodes.has(id)) {
            const offset=text(wordNodes.get(id)?.text).length;
            const after=editorUI.get('docx').wordParagraphSelection(id,offset,offset);
            wordSelection={before:beforeSelection,after};
            const focusNote=()=>{
              if(disposed || document?.revision!==update.revision || !wordEditable() || !wordNodes.has(id))return;
              placeWordRange?.(after,true);
            };
            const dialog=host.querySelector('dialog.word-settings[open]');
            if(dialog)dialog.addEventListener('close',focusNote,{once:true});
            else focusNote();
          }
        }
        const operations=mutation.kind==='document.batch'?list(mutation.commands):[mutation];
        const field=operations.at(-1);
        // A cross-reference may create a bookmark in another paragraph before inserting the field.
        // Keep history and the post-dialog caret at the insertion point, never at the source.
        if (field?.kind==='word.insertField' && typeof field.offset==='number' && typeof field.result==='string'
          && operations.slice(0,-1).every(item=>item.kind==='word.insertBookmark')) {
          const id=text(field.paragraphId);
          const offset=field.offset+field.result.length;
          const after=editorUI.get('docx').wordParagraphSelection(id,offset,offset);
          const restore=()=>{
            if (!disposed && document?.revision===update.revision && wordEditable() && wordNodes.has(id)) placeWordRange?.(after,true);
          };
          wordSelection={before:beforeSelection,after};
          const settings=host.querySelector('dialog.word-settings[open]');
          if (settings) settings.addEventListener('close',restore,{once:true});
          else restore();
        }
      }
      if (movedWordCursor) {
        if (!data.direction && !reviewBefore) wordRevisionHistory.discardFrom(update.cursor);
        if (reviewBefore && !data.direction) {
          const index = reviewBefore.order.findIndex(item => item.id === reviewBefore.resolved);
          // Only the main button supplies an in-place result. The revision
          // chooser continues to the next visible change in the document.
          const resolved = index >= 0 && !!wordSelection?.after;
          const candidates = index < 0 ? reviewBefore.order
            : [...reviewBefore.order.slice(index + 1), ...reviewBefore.order.slice(0, index).reverse()];
          const visible = new Set(editorUI.get('docx').wordLogicalRevisions(list(obj(snapshot.word).revisions)).filter(wordReview.visible).map(item => item.id));
          const after = resolved ? undefined : candidates.find(item => visible.has(item.id));
          const resolvedIndex = resolved ? index : undefined;
          wordRevisionHistory.record(update.cursor, { id: reviewBefore.resolved }, { id: after && text(after.id), resolvedIndex });
          if (reviewBefore.active === wordReview.activeId) locateWordReview(after && text(after.id), undefined, resolvedIndex);
        } else if (data.direction) {
          const location = wordRevisionHistory.restore(data.direction, previousCursor, update.cursor);
          if (location) locateWordReview(location.id, undefined, location.resolvedIndex);
        }
      }

      if (removedTableIndex>=0 && movedWordCursor) {
        const blocks = list(obj(snapshot.word).blocks);
        const paragraph = blocks.slice(removedTableIndex).find(block=>block.type==='paragraph')
          ?? blocks.slice(0,removedTableIndex).reverse().find(block=>block.type==='paragraph');
        if (paragraph?.id) {
          const after = editorUI.get('docx').wordParagraphSelection(text(paragraph.id),0,0);
          placeWordRange?.(after,true);
          wordSelection = {before:beforeSelection,after};
        }
      }
      if (reshaped && movedWordCursor) {
        const moved = mutation.action==='transpose';
        const table = editorUI.get('docx').wordBodySiblings(list(obj(snapshot.word).blocks), text(mutation.tableId))?.find(block=>block.id===mutation.tableId);
        const rows=list(table?.rows);
        const row = rows[Math.min(rows.length-1,moved?reshaped.column:reshaped.row)];
        const cells=list(row?.cells).filter(cell=>cell.verticalMerge!=='continue');
        const column = moved ? reshaped.row : reshaped.column;
        const cell = cells.find(c=>number(c.gridColumnIndex)+Math.max(1,number(c.colSpan))>column) ?? cells.at(-1);
        const id = text(list(cell?.blocks).find(p=>p.type==='paragraph')?.id);
        if (id && mutation.action!=='splitColumn') {
          const after = editorUI.get('docx').wordParagraphSelection(id,0,0);
          const focus=()=>{
            if (!disposed && document?.revision===update.revision && wordEditable()) placeWordRange?.(after,true);
          };
          if (tableForm) tableForm.addEventListener('close',focus,{once:true});
          else focus();
          if (mutation.kind === 'word.insertTableColumn') {
            const tableNode = documentRoot.querySelector('[data-paragraph="' + CSS.escape(id) + '"]')?.closest('table');
            const page = tableNode?.closest<HTMLElement>('.office-page');
            if (tableNode && page?.offsetWidth) {
              const pageBox = page.getBoundingClientRect(), box = tableNode.getBoundingClientRect();
              const style = getComputedStyle(page), scale = pageBox.width / page.offsetWidth;
              // Ignore the half-border that a collapsed grid can paint outside its box.
              const left = pageBox.left + parseFloat(style.paddingLeft) * scale;
              const right = pageBox.right - parseFloat(style.paddingRight) * scale;
              if (box.left < left - 3 * scale || box.right > right + 3 * scale)
                app.alert(local(['插入列后表格超出版心。可在“自动调整”中选择“根据窗口调整”。',
                  'The added column extends past the page margins. Choose AutoFit to Window to fit the table.']));
            }
          }
          wordSelection = {before:beforeSelection,after};
        }
      }
      if (tableCellAfter && movedWordCursor) {
        const cell = documentRoot.querySelector<HTMLTableCellElement>('[data-word-cell="' + CSS.escape(tableCellAfter) + '"]');
        const paragraph = cell?.querySelector<HTMLElement>('[data-paragraph]');
        const id = paragraph?.dataset.paragraph;
        if (cell && paragraph && id) {
          if (mutation.kind === 'word.splitTableCell') {
            const after = editorUI.get('docx').wordParagraphSelection(id, 0, 0);
            placeWordRange?.(after, true);
            wordSelection = { before: beforeSelection, after };
          } else {
            const range = editorUI.get('docx').wordCellRange(cell, cell, true);
            if (range) paperSelection.selectWordCells(cell, range);
          }
        }
      }
      if (drawingsBefore && movedWordCursor) {
        const id = [...wordGraphics.keys(),...wordPictures.keys()].find(key=>!drawingsBefore.has(key));
        const frame = id && documentRoot.querySelector<HTMLElement>('[data-word-picture="'+CSS.escape(id)+'"],[data-word-graphic="'+CSS.escape(id)+'"]');
        if (frame) {
          window.getSelection()?.removeAllRanges();
          paperSelection.selectWord(frame);
          frame.focus({preventScroll:true});
          if (frame.hasAttribute('data-word-group-member') && mutation.kind==='word.insertShape') grouping.choose(frame,false);
          else {
            flushWordRibbon();
            officeRibbon.activate(frame.hasAttribute('data-word-picture') ? 'picture' : 'word-text-box');
          }
        }
      }
      if (previousBoxes) {
        const addition = [...wordGraphics].find(([id, graphic]) => !previousBoxes.has(id) && graphic.drawingKind === 'text-box');
        if (addition) {
          const id = editorUI.get('docx').wordBoxParagraphId(addition[0], 0);
          const after = editorUI.get('docx').wordParagraphSelection(id, 0, 0);
          placeWordRange?.(after, true);
          wordSelection = { before: beforeSelection, after };
        }
      }
      if (appendTableRow && movedWordCursor) {
        const table = editorUI.get('docx').wordBodySiblings(list(obj(snapshot.word).blocks), appendTableRow.tableId)?.find(block => block.id === appendTableRow.tableId);
        const rows = list(table?.rows);
        const prior = rows.findIndex(row => row.id === appendTableRow.after);
        const firstCell = prior >= 0 ? list(rows[prior + 1]?.cells)[0] : undefined;
        const id = text(list(firstCell?.blocks).find(block => block.type === 'paragraph')?.id);
        if (id) {
          const after = editorUI.get('docx').wordParagraphSelection(id, 0, 0);
          placeWordRange?.(after, true);
          wordSelection = { before: beforeSelection, after };
        }
      }
      if(information&&movedSheetCursor)sheetView?.showValidationInfo(information);
      if(outlineChange&&document?.revision===update.revision)sheetView?.showOutlineResult(outlineChange);
      if (movedPdfCursor && beforePdf) {
        const after=pdfHistoryAnchor();
        if (pdfReselect?.page===after.target.page) after.target=pdfReselect;
        const carets=pdfEdit && editorUI.get('pdf').pdfTextCarets(beforePdf.target,pdfEdit);
        if (carets && after.target.text && editorUI.get('pdf').samePdfEditorNode(beforePdf.target.text?.editTarget,after.target.text.editTarget)) {
          beforePdf.caret=carets.before;
          after.caret=carets.after;
        }
        pdfSelectionHistory.record(update.cursor, beforePdf, after);
      }
      if (relocatedChart) {
        const destination=sheets().find(item=>mutation.targetSheetId?item.id===mutation.targetSheetId:item.kind==='chartSheet' && item.name===mutation.name);
        if (destination) sheetView?.activate(text(destination.id));
      }
      if (movedSheetCursor && !restoredSheet) {
        const created = editorUI.get('xlsx').newWorksheetSelection(mutation, sheets());
        if (created) {
          sheetView?.restoreSelection(created);
          if (mutation.kind==='workbook.addSheet'&&window.document.activeElement===window.document.body&&host.isConnected)
            sheetView?.focus();
        }
      }
      if (changedSheetInteraction && movedSheetCursor) {
        // The provisional step disappeared when the interaction was replaced.
        sheetHistory.discardFrom(previousCursor);
      } else if (changedSheetInteraction || movedSheetCursor && !data.direction) {
        sheetHistory.record(update.cursor, beforeSheet, restoredSheet ?? sheetView?.selectionAnchor(), changedSheetInteraction);
      }
      if ((movedWordCursor || revisedWordPaste) && !data.direction) {
        if (disposed && wordSelection?.after) rememberWordRange(update.revision,wordSelection.after);
        wordSelectionHistory.record(update.cursor, beforeSelection, wordSelection?.after ?? currentWordRange(), mergedTyping);
      }
      if (document?.format === 'docx' && ['word.insertMath', 'word.editMathSlot', 'word.writeMathLinear'].includes(text(mutation.kind))) {
        const paragraph = documentRoot.querySelector<HTMLElement>(`[data-paragraph="${CSS.escape(text(mutation.paragraphId))}"]`);
        const requestedSlot = mutation.kind === 'word.editMathSlot' && Array.isArray(mutation.path)
          ? paragraph?.querySelector<MathMLElement>(`[data-word-math-ordinal="${number(mutation.ordinal)}"] [data-word-math-slot="${mutation.path.map(number).join('.')}"]`)
          : undefined;
        let insertedSlot: MathMLElement | undefined;
        if (mutation.kind==='word.editMathSlot' && mutation.expression && Array.isArray(mutation.path)) {
          const prefix=mutation.path.slice(0,-2).map(number).join('.');
          const parent=paragraph?.querySelector('[data-word-math-ordinal="'+number(mutation.ordinal)+'"]');
          insertedSlot=[...(parent?.querySelectorAll<MathMLElement>('[data-word-math-slot][tabindex]')??[])].find(item=>
            (!prefix || item.getAttribute('data-word-math-slot')?.startsWith(prefix+'.'))&&!item.querySelector('[data-word-math-slot][tabindex]'));
        }
        if (mutation.kind === 'word.insertMath' && obj(mutation.expression).kind !== 'text') {
          const id = text(mutation.paragraphId);
          const runs = list(wordNodes.get(id)?.runs);
          let position = 0;
          const inserted = runs.find(run => {
            const match = position === mutation.offset && run.math && typeof obj(run.math).ordinal === 'number';
            position += text(run.text).length;
            return match;
          });
          if (inserted) {
            const ordinal = number(obj(inserted.math).ordinal);
            const frame = documentRoot.querySelector(`[data-paragraph="${CSS.escape(id)}"] [data-word-equation-ordinal="${ordinal}"]`);
            const slot = '[data-word-math-slot][tabindex]';
            insertedSlot = [...(frame?.querySelectorAll<MathMLElement>(slot) ?? [])].find(node => !node.querySelector(slot));
          }
        }
        const source = insertedSlot || requestedSlot || paragraph;
        (insertedSlot ?? requestedSlot)?.focus({preventScroll:true});
        const page = Number(source?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
        if (page > 0 && page !== wordPage) openPage?.(page);
        source?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }
      if (beforeComments) {
        const added = list(obj(snapshot.word).comments).find(comment => !comment.replyToCommentId && !beforeComments.has(comment.id));
        if (added) wordComments.select(text(added.id));
      }
      finishSlide?.(previousCursor, update);
    });
    pendingMutation = task.catch(() => { if (sizeEdit) sizeEdit.committed = undefined });
    if (sizeEdit) void pendingMutation.then(() => {
      if (pendingWordSize === sizeEdit) pendingWordSize = undefined;
    });
    return task;
  }
  const command = (data: Fields) => app.act(async () => {
    if (document?.format === 'pptx' && data.direction) await commitInput(true);
    await applyCommand(data);
  });
  host.addEventListener('keydown', event => {
    const annotation=pdfTarget.annotation;
    if (document?.format==='pdf' && document.mode==='edit' && documentRoot.dataset.pdfTool==='annotation'
      && !documentRoot.hasAttribute('data-pdf-drawing') && event.target===documentRoot
      && !event.isComposing && !event.defaultPrevented && ['Backspace','Delete'].includes(event.key)
      && (annotation?.subtype==='FreeText' || annotation?.subtype==='Square')
      && typeof annotation.ref==='string' && !(number(annotation.flags)&(64|128))
      && obj(snapshot.pdfAccess).annotate!==false && selectedPdfAnnotations.size<2) {
      event.preventDefault();
      event.stopPropagation();
      if (event.repeat || event.altKey || event.metaKey || event.ctrlKey || event.shiftKey) return;
      command({edit:{operation:'deleteAnnotation',pageNumber:pdfTarget.page,annotationId:annotation.id}});
      return;
    }
    const textObjectFocus=event.target===documentRoot || event.target instanceof Element && documentRoot.contains(event.target)
      && event.target.matches('[data-pdf-inline-text-target]');
    const styleKey=event.key.toLowerCase()==='b' ? 'bold' : event.key.toLowerCase()==='i' ? 'italic' : undefined;
    if (styleKey && textObjectFocus && document?.format==='pdf' && document.mode==='edit'
      && documentRoot.dataset.pdfTool==='content' && (event.metaKey || event.ctrlKey) && !event.altKey && !event.shiftKey
      && !event.isComposing && !event.defaultPrevented && !documentRoot.hasAttribute('data-pdf-drawing')) {
      const toggle=host.querySelector<HTMLButtonElement>(`[data-pdf-style-toggle="${styleKey}"]:enabled`);
      if (toggle) {
        event.preventDefault();
        event.stopPropagation();
        if (!event.repeat) toggle.click();
        return;
      }
    }
    if (document?.format==='pdf' && document.mode==='edit' && !event.defaultPrevented && !event.isComposing
      && ['Backspace','Delete'].includes(event.key) && pdfTarget.textBlocks?.length && !pdfTarget.textRange && textObjectFocus
      && documentRoot.dataset.pdfTool==='content' && !documentRoot.hasAttribute('data-pdf-drawing')
      && obj(snapshot.pdfAccess).modify!==false && snapshot.pdfCertifiedAnnotationsOnly!==true) {
      event.preventDefault();
      pdfSurface.content.confirmDelete(pdfSelectionStatus,pdfTarget);
      return;
    }
    if (event.key==='Escape' && workbookSurface?.actions.painter && !event.defaultPrevented && !event.isComposing) {
      workbookSurface.actions.cancelPainting();
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (event.defaultPrevented || event.isComposing) return;
    deckEditor?.keydown(event);
  });
  function commitInput(waitForNotes = false, keepRejectedText = false): Promise<void> | undefined {
    if (sheetView) {
      const pending = sheetView.commitInput();
      if (pending && !waitForNotes) app.act(() => pending);
      return pending;
    }
    const pending = document?.format === 'pptx' ? deckEditor.notes.flush() : undefined;
    if (pending && !waitForNotes) app.act(() => pending);
    if (document?.format === 'pptx') deckEditor.inlineEditor()?.finish();
    const active = window.document.activeElement;
    if (active instanceof HTMLElement && host.contains(active)
      && active.matches('.document-inline-input, [data-slide-inline-editor], .office-properties :is(input, textarea, select)')) active.blur();
    if (waitForNotes && document?.format === 'pptx') {
      const textWrites = deckEditor.recovery.flush(keepRejectedText);
      return Promise.all([pending, textWrites]).then(() => {});
    }
    return pending;
  }
  async function flushSlideEdits(allowRetainedDraft = false): Promise<void> {
    deckEditor.nudge.finish();
    await commitInput(true, allowRetainedDraft);
    await slideTasks.get('save');
    await pendingMutation;
    if (!allowRetainedDraft && deckEditor.recovery.hasDraft) {
      throw new Error(local(['请先处理待恢复的幻灯片文字草稿', 'Resolve the presentation text drafts first']));
    }
  }
  async function commitInlineWordInput(): Promise<void> {
    commitInput();
    await Promise.resolve().then(() => pendingMutation);
  }
  let pdfDraftDirty=false;
  let pdfSaving=false;
  function refreshPdfSaveStatus():void {
    if (document?.format!=='pdf') {
      pdfDirtyStatus.hidden=true;
      return;
    }
    pdfDirtyStatus.hidden=!pdfDraftDirty && !document.dirty && !pdfSaving;
    app.markTabDirty(tab,document.dirty || pdfDraftDirty);
    const draft=local(['输入待提交','Uncommitted input']);
    const unsaved=local(['未保存','Unsaved']);
    const status=pdfSaving ? local(['正在保存…','Saving…']) : document.dirty ? unsaved : '';
    const caption=[pdfDraftDirty ? draft : '',status].filter(Boolean).join(' · ');
    if (pdfDirtyStatus.textContent!==caption) pdfDirtyStatus.textContent=caption;
    quickSave.disabled=pdfSaving;
    quickSave.setAttribute('aria-busy',String(pdfSaving));
  }
  let zoomEdits: ReturnType<typeof worksheetZoomEdits>;
  let savingZoom:Promise<void>|undefined;
  function flushWorkbookZoom():Promise<void>{
    if(savingZoom)return savingZoom;
    const pending=async()=>{
      await pendingMutation;
      if(disposed||document?.format!=='xlsx'||document.mode!=='edit')return;
      if(list(obj(obj(snapshot.workbook).documentProperties).custom).some(c=>c.name==='_MarkAsFinal'&&c.value===true))return;
      await zoomEdits.flush(sheets().map(sheet=>({id:text(sheet.id),view:obj(sheet.view)})),command=>applyCommand({command}));
    };
    savingZoom=pending().finally(()=>{savingZoom=undefined});
    return savingZoom;
  }
  let wordSaveError: Error | undefined;
  type SlideTask = 'save' | 'image';
  const slideTasks = new Map<SlideTask, Promise<void>>();
  let slideSaveMutation: Promise<void> | undefined;
  let pendingSlideSaves = 0;
  let deferredSlideSaves = 0;
  let slideTaskError: { kind: SlideTask; message: string } | undefined;
  function syncSlideActivity(): void {
    const pptx = document?.format === 'pptx';
    const saving = slideTasks.has('save');
    const rendering = slideTasks.has('image');
    let feedback = '';
    if (saving) feedback = local(['保存中…', 'Saving…']);
    else if (rendering) feedback = local(['正在生成幻灯片图片…', 'Rendering slide image…']);
    else if (slideTaskError) {
      const label = slideTaskError.kind === 'save' ? local(['保存失败', 'Save failed']) : local(['生成图片失败', 'Image export failed']);
      feedback = label + ' · ' + slideTaskError.message;
    }
    slideActivityStatus.hidden = !pptx || !feedback;
    slideActivityStatus.toggleAttribute('data-slide-task-error', !saving && !rendering && Boolean(slideTaskError));
    slideActivityStatus.title = feedback;
    if (slideActivityStatus.textContent !== feedback) slideActivityStatus.textContent = feedback;
    slideDirtyStatus.hidden = !pptx || !document?.dirty || saving;
    slideDirtyStatus.textContent = local(['未保存', 'Unsaved']);
  }
  function runSlideTask(kind: SlideTask, run: () => Promise<void>, queued = false): Promise<void> {
    const existing = slideTasks.get(kind);
    if (existing && !queued) return existing;
    if (slideTaskError?.kind === kind) slideTaskError = undefined;
    const task = Promise.resolve().then(run).catch(error => {
      slideTaskError = { kind, message: diagnosticMessage(error) };
    }).finally(() => {
      if (slideTasks.get(kind) === task) slideTasks.delete(kind);
      if (!disposed) syncSlideActivity();
    });
    slideTasks.set(kind, task);
    syncSlideActivity();
    return task;
  }
  function save(): Promise<void> {
    if (document?.format === 'pdf') {
      if (pdfSaving) return Promise.resolve();
      pdfSaving=true;
      refreshPdfSaveStatus();
      return persistDocument().finally(() => { pdfSaving=false; refreshPdfSaveStatus() });
    }
    if (document?.format !== 'pptx') return saveOtherDocument();
    // Finish the live editor synchronously. A second Save may describe a
    // different draft even while the first disk operation is in flight.
    deckEditor.nudge.finish();
    const previous = slideTasks.get('save');
    const pendingNote = deckEditor.notes.pending;
    const prepared = commitInput(true);
    if (previous && pendingMutation === slideSaveMutation && !pendingNote) {
      return Promise.all([previous, prepared]).then(() => {});
    }
    slideSaveMutation = pendingMutation;
    pendingSlideSaves++;
    const reserve = () => {
      const write = Promise.all([previous, prepared, pendingMutation]).then(async () => {
        if (deckEditor.recovery.hasDraft) {
          throw new Error(local(['请先处理待恢复的幻灯片文字草稿', 'Resolve the presentation text drafts first']));
        }
        await persistCurrentDocument();
      });
      slideSaveMutation = pendingMutation = write.catch(() => {});
      return write;
    };
    // Reserve the save between the edits already submitted and any later
    // commands. A note whose previous write is pending can enqueue another
    // command during flush, so let it do that before reserving its save.
    const deferred = pendingNote || deferredSlideSaves > 0;
    if (deferred) deferredSlideSaves++;
    const write = deferred ? Promise.all([previous, prepared]).then(reserve).finally(() => { deferredSlideSaves-- }) : reserve();
    return runSlideTask('save', () => write.finally(() => { pendingSlideSaves-- }), true);
  }
  const persistDocument = async () => {
    wordEditing?.clipboard.closeResult();
    await commitInput(true);
    if (document?.format === 'pdf') await pdfReader?.commitTextEdit();
    if (document?.format === 'docx') {
      await equations.commit();
    }
    await pendingMutation;
    await persistCurrentDocument();
  }
  async function acknowledgeSlideSave(source:View, saved:View):Promise<boolean> {
    const retain = deckEditor.retainPages(source);
    if (!retain || source.mode !== 'edit' || source.astRevision === undefined || source.astRevision !== snapshot.revision
        || saved.id !== source.id || saved.path !== source.path || saved.name !== source.name || saved.mode !== source.mode
        || saved.cursor !== source.cursor || saved.dirty || saved.cleanCursor !== source.cursor || saved.revision < source.revision) return false;
    // A successful disk write and an unchanged cursor do not establish AST
    // identity. Check the live session again, including concurrent edits.
    const latest = await app.api<View>('document.status', scope);
    if (disposed || busy || request?.signal.aborted || document !== source
        || latest.id !== saved.id || latest.revision !== saved.revision || latest.astRevision !== source.astRevision
        || latest.version !== saved.version || latest.path !== saved.path || latest.mode !== saved.mode
        || latest.cursor !== saved.cursor || latest.cleanCursor !== saved.cleanCursor || latest.dirty
        || latest.canRedo !== source.canRedo || latest.canUndo !== source.canUndo
        || Number(documentRoot.dataset.currentDocumentRevision) > latest.revision
        || !retain(latest)) return false;
    document = latest;
    observeSlideRevision(latest);
    documentRoot.dataset.previewDocumentRevision = String(latest.revision);
    syncSlideActivity();
    syncSlideDraftStatus();
    return true;
  }
  async function persistCurrentDocument(): Promise<void> {
    if (sheetView?.hasDraft()) return;
    if(document?.format==='xlsx')await flushWorkbookZoom();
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
    let slideSaved: View | undefined;
    try {
      let revision: number | undefined;
      if (slideSource) revision = Math.max(slideSource.revision, lastAcceptedSlideRevision);
      // document.save checks this exact revision before compiling and again
      // before publishing. Only a failed attempt may need to reconcile its
      // advanced transaction revision with an unchanged editable snapshot.
      if (slideSource && revision !== undefined && verifySlideSaveRetry) {
        const expected = revision;
        const state = await app.api<View>('document.status', scope);
        // A failed atomic write settles its transaction and advances the
        // document revision even when the editable AST and file are unchanged.
        if (state.revision !== expected && (state.revision < expected || slideSource.astRevision === undefined
            || state.astRevision !== slideSource.astRevision || state.cursor !== slideSource.cursor || state.cleanCursor !== slideSource.cleanCursor
            || state.path !== slideSource.path || state.version !== slideSource.version || state.mode !== slideSource.mode || state.dirty !== slideSource.dirty)) {
          throw new Error(local(['当前文档版本已变化，请重新读取', 'The presentation changed. Reload it before saving.']));
        }
        revision = state.revision;
      }
      saved = await app.api<View>('document.save', revision === undefined ? scope : { ...scope, revision });
      if (slideSource) {
        verifySlideSaveRetry = false;
        lastAcceptedSlideRevision = saved.revision;
        observeSlideRevision(saved);
        slideSaved = saved;
      }
    }
    catch (error) {
      if (slideSource) verifySlideSaveRetry = true;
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
    if (paperRange) wordHistorySelection = paperRange;
    if (slideSource && slideSaved && await acknowledgeSlideSave(slideSource,slideSaved)) return;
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
    if (document?.format==='pdf' && key==='f' && !event.altKey && !event.shiftKey) {
      event.preventDefault();
      pdfSurface.find.open(find.isConnected ? find : ribbon);
      return;
    }
    if (document?.mode !== 'edit') return;
    if (document.format === 'pptx' && (event.defaultPrevented || event.altKey)) return;
    const target = event.target instanceof Element ? event.target : undefined;
    const worksheetReady = document.format === 'xlsx' && target?.matches('.worksheet-grid[data-entry-mode="ready"] .worksheet-cell-input');
    const textInput = !worksheetReady && target?.closest('input,textarea,select,[contenteditable]');
    if (deckEditor?.formatShortcut(event, key)) return;
    if (document.format === 'docx' && !event.defaultPrevented && !event.altKey && !event.shiftKey &&
      (key === 'f' || key === 'g' || key === 'h' && event.ctrlKey) && !host.querySelector('dialog[open]') &&
      (event.target instanceof Element && (documentRoot.contains(event.target) || ribbon.contains(event.target)) &&
        (!event.target.closest('input,textarea,select') || event.target.hasAttribute('data-word-paper-text')))) {
      event.preventDefault();
      event.stopPropagation();
      wordSearch.advanced(key === 'h', true, key === 'g');
    } else if (document.format === 'pdf' && !event.altKey && !event.shiftKey && (key === 'f' || key==='h')) {
      event.preventDefault();
      if (key==='h') pdfSurface.find.replace(); else searchForm(ribbon);
    } else if (document.format === 'xlsx' && !event.altKey && !event.shiftKey && (key === 'f' || key === 'h' || (key === 'g' && !textInput))) {
      event.preventDefault();
      if (key === 'g') workbookSurface.search.special(); else workbookSurface.search.show(ribbon, key === 'h');
    } else if (document.format==='xlsx' && sheetTarget && !event.altKey && !event.shiftKey && !textInput &&
        (key==='d'||key==='r') && target?.closest('.worksheet-grid')) {
      event.preventDefault();
      if(sheetTarget.writable!==false)app.act(()=>workbookSurface.actions.fill({mode:'direction',direction:key==='d'?'down':'right'}));
    } else if (document.format === 'xlsx' && key === 'e' && !event.altKey && !event.shiftKey && !textInput) {
      event.preventDefault();
      if(!sheetView?.groupedSheets().length)workbookSurface.actions.smartFill();
    } else if (document.format==='xlsx' && sheetTarget && !event.altKey && !event.shiftKey
        && target?.matches('.worksheet-grid[data-entry-mode="ready"] :is(.worksheet-cell-input,.worksheet-scroll)')
        && (key==='b' || key==='i' || key==='u')) {
      const property = key==='b' ? 'bold' : key==='i' ? 'italic' : 'underline';
      const style = editorUI.get('xlsx').sheetFontToggle(sheetTarget.style,sheetTarget.mixedStyles,property);
      const protection = obj(sheets().find(sheet=>sheet.id===sheetTarget?.sheet)?.protection);
      const edit = editorUI.get('xlsx').sheetSelectionStyle(sheetTarget,protection,style.format);
      event.preventDefault();
      if (edit) command({command:edit});
    } else if (key === 's') {
      event.preventDefault();
      if (document.format === 'pptx' && event.repeat) return;
      if (document.path && !event.shiftKey) app.act(save);
      else saveCurrentAs();
    } else if ((document.format === 'docx' && (event.target === documentRoot
      || event.target instanceof HTMLElement && documentRoot.contains(event.target) &&
        (event.target.hasAttribute('data-word-paper-text') || !event.target.closest('input,textarea,select,[contenteditable=true]:not(.document-body)') &&
          !!event.target.closest('[data-word-picture],[data-word-graphic],[data-word-group-member]')))
      || !textInput) && (key === 'z' || key === 'y')) {
      event.preventDefault();
      if (document.format === 'pptx' && event.repeat) return;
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
  let wordModeHandoff:typeof wordModeSelection;
  mode.addEventListener('blur',()=>{wordModeHandoff=undefined});
  mode.addEventListener('pointercancel',()=>{wordModeHandoff=undefined});
  async function switchDocumentMode(preservePdfPosition=false) {
    const handoff=wordModeHandoff;
    wordModeHandoff=undefined;
    if (!document || switchingMode || tab.readOnly) return;
    switchingMode = true;
    mode.setAttribute('aria-busy', 'true');
    try {
      const unfinished = document.format === 'docx' && document.mode === 'edit' ? wordEditing.typing.events.discard() : undefined;
      const restoreSlideMode = deckEditor?.beginModeChange();
      await commitInput(true);
      if (document.format === 'pdf') await pdfReader?.commitTextEdit();
      await pendingMutation;
      if (sheetView?.hasDraft()) return;
      const edit = document.mode === 'read';
      if (!edit) { workbookSurface?.search.close(); workbookSurface?.actions.reset() }
      if (document.format === 'docx') {
        if (edit) wordEditAnchor = wordViewportAnchor();
        else {
          const range = wordStoryEdit?.bodyRange ?? unfinished
            ?? (handoff?.revision===document.revision ? handoff.range : undefined)
            ?? editorUI.get('docx').wordPaperSelection(documentRoot) ?? currentWordRange();
          wordModeSelection = range && { revision: document.revision, range };
          wordViewportToRestore = wordEditAnchor;
          wordStoryEdit = undefined;
          wordEditing?.painter.set();
        }
        restoreWordSelection = edit;
      }
      if (document.format === 'xlsx') sheetView?.remember();
      if (document.format === 'pdf') {
        if (edit) {
          const reading = pdfReader?.location();
          pdfRestoreLocation = preservePdfPosition || reading && reading.page !== pdfReadLocation?.page ? reading : pdfEditLocation ?? reading;
          pdfReadLocation = reading;
        } else {
          pdfEditLocation = pdfReader?.location();
          pdfRestoreLocation = pdfReadLocation;
        }
      }
      const previousPdfTarget = document.format === 'pdf' ? pdfTarget : undefined;
      const restorePdfTarget = edit && pdfEditSelection?.revision === document.revision ? pdfEditSelection.target : undefined;
      deckEditor?.captureMode(edit);
      // A successful mode transition advances the session revision even
      // without changing the AST. Bind the saved range to the source revision
      // and carry it through only this authorized transition.
      const wordModeRevision = document.format==='docx' ? document.revision : undefined;
      let updated: View | undefined;
      try {
        updated = await app.api<View>('document.mode', {
          ...scope, edit, ...(wordModeRevision!==undefined?{revision:wordModeRevision}:{}),
        });
      } catch (error) {
        if (!edit || document.format !== 'pptx' || !(error instanceof Error)
          || !('code' in error) || error.code !== pptxModifyPasswordRequiredCode) throw error;
        const revision = document.revision;
        updated = await requestDocumentPassword(app, document.name, pptxModifyPasswordRequiredCode,
          (modifyPassword, signal) => app.api<View>('document.mode', { ...scope, edit, revision, modifyPassword }, signal),
          viewEvents.signal);
      }
      if (!updated || disposed) return;
      if (updated.format === 'docx' && wordModeSelection) {
        if (wordModeSelection.revision !== wordModeRevision) wordModeSelection=undefined;
        else {
          wordModeSelection={revision:updated.revision,range:wordModeSelection.range};
          if(edit)wordHistorySelection=wordModeSelection.range;
        }
      }
      document = updated;
      app.rememberEditorMode(updated.format, updated.mode);
      if (previousPdfTarget) {
        if (!edit) pdfEditSelection = { revision: document.revision, target: previousPdfTarget };
        if (pdfRestoreLocation) pdf = pdfRestoreLocation.page;
        pdfTarget = restorePdfTarget?.page === pdf ? restorePdfTarget : { page: pdf };
      }
      // Re-establish the macOS text client as soon as editing is authorized.
      // Waiting for the rebuilt pages to claim focus can make AppKit consume
      // the first key without sending marked text. The paper root survives
      // page replacement. Restore only a selection from this exact revision.
      const resumeWordInput = updated.format==='docx' && edit && wordEditable()
        && wordModeSelection?.revision===updated.revision && /^Mac/u.test(navigator.platform)
        && window.document.activeElement===mode && documentRoot.isConnected;
      if(resumeWordInput) {
        documentRoot.spellcheck=false;
        documentRoot.contentEditable='true';
        documentRoot.focus({preventScroll:true});
        if(wordHistorySelection)placeWordRange?.(wordHistorySelection,false);
      }
      try { await load() }
      finally {
        if(resumeWordInput&&!documentRoot.hasAttribute('data-word-paper-editor')) {
          documentRoot.removeAttribute('contenteditable');
          documentRoot.removeAttribute('spellcheck');
        }
      }
      restoreSlideMode?.(edit);
    } finally {
      deckEditor?.clearMode();
      switchingMode = false;
      mode.removeAttribute('aria-busy');
    }
  }
  mode.addEventListener('pointerdown', event => {
    if (sheetView?.hasComposition()) event.preventDefault();
    if (document?.format === 'docx' && document.mode === 'edit') {
      if (event.button===0) {
        const range=wordEditing.typing.events.prepareHandoff();
        // Blur may finish the composition before click. Keep the preedit's
        // original selection, not the collapsed range left by the button.
        wordModeHandoff=range&&{revision:document.revision,range};
        // Explicitly release the platform input context before replacing the
        // editable page. Cancelling the DOM preedit alone leaves its panel open.
        if (wordEditing.typing.events.composing) mode.focus({ preventScroll:true });
      }
      event.preventDefault();
    }
  });
  const download = button(app.tr('download'), () => app.act(async () => {
    const current=document;
    const saved = await app.api<{ id: string }>('document.download',
      current?.format==='pdf' ? {...scope,revision:current.revision} : scope);
    const url = await app.objectUrl(saved.id);
    const link = element('a'); link.href = url; link.download = current?.format==='pdf' ? current.name : document?.name ?? tab.name; link.click();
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

  let utterance:SpeechSynthesisUtterance|undefined;
  const stopReading=()=>{
    if(!utterance)return;
    utterance=undefined;
    window.speechSynthesis.cancel();
  };
  viewEvents.signal.addEventListener('abort',stopReading,{once:true});
  function readSelectedWord(value:string){
    const synth=window.speechSynthesis;
    const voices=synth?.getVoices().filter(voice=>voice.localService)??[];
    const preferred=/\p{Script=Han}/u.test(value)?'zh':navigator.language.split('-')[0]!;
    const voice=voices.find(v=>v.lang.startsWith(preferred))??voices.find(v=>v.default)??voices[0];
    if(!voice){
      app.alert(local(['本机没有可用的离线朗读声音。','No offline voice is available on this device.']));
      return;
    }
    stopReading();
    const next=new SpeechSynthesisUtterance(value);
    next.voice=voice;
    next.lang=voice.lang;
    next.onend=next.onerror=()=>{if(utterance===next)utterance=undefined};
    utterance=next;
    synth.speak(next);
  }
  const refreshWordFontMetrics = () => {
    if (disposed || document?.format!=='docx' || !wordTypography || !documentRoot.isConnected) return;
    if (wordEditing.typing.events.composing) {
      documentRoot.addEventListener('compositionend',refreshWordFontMetrics,{once:true,signal:viewEvents.signal});
      return;
    }
    if (window.document.fonts.status!=='loaded') return;
    const before=editorUI.get('docx').wordFontMetricsId(wordTypography);
    if (before===editorUI.get('docx').wordFontMetricsId(wordTypography,true) && !measuredDuringFontLoad) return;
    // Replace a provisional prefix with a fresh prefix at the same revision.
    // Do not promote it to a full layout on a font notification alone.
    if (wordPrefix) firstWordPass=true;
    wordReports.invalidate();
    wordTypography.availability.clear();
    fontEpoch++;
    // The page identity always changes. A completed face replacement only
    // invalidates block measurements that declared the changed family.
    if(measuredDuringFontLoad)provisionalFontEpoch++;
    content();
    wordReports.schedule();
  };
  window.document.fonts.addEventListener('loadingdone', refreshWordFontMetrics,{signal:viewEvents.signal});
  window.addEventListener('focus',refreshWordFontMetrics,{signal:viewEvents.signal});
  // Renderer-initiated close can reach beforeunload without a native close event.
  if(app.sheetWindow)window.addEventListener('beforeunload',event=>{
    if(!sheetView?.hasDraft())return;
    event.preventDefault();event.returnValue=false;
    app.act(async()=>{
      await commitInput(true);await pendingMutation;
      if(!sheetView?.hasDraft())window.close();
    });
  },{signal:viewEvents.signal});
  let remoteRevision = -1;
  const remoteSheetChange=(revision:number)=>{
    if(!document||disposed||revision<=document.revision)return;
    remoteRevision = Math.max(remoteRevision,revision);
    if (sheetView?.hasDraft()) paintSheetPeerStatus(document);
    else app.act(watch);
  };

  let sheetPresence: ReturnType<typeof connectSheetPresence>;
  copy.addEventListener('pointerdown', event => event.preventDefault());
  actions.append(copy, download, mode);

  const officeFontWarnings = (): string[] => document?.format === 'docx' ? editorUI.get('docx').missingWordFonts(wordTypography)
    : document?.format === 'pptx' ? [...(slideTypography?.substitutions ?? [])]
      .map(([name, replacement]) => name + ' · ' + local(['已替换为 ', 'Substituted with ']) + replacement) : [];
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
  async function newPdfCopy(){
    await commitInput(true);
    await pdfReader?.commitTextEdit();
    await pdfSurface.output.commit();
    await pendingMutation;
    const source=document,signal=request?.signal;
    if(source?.format!=='pdf'||!signal||signal.aborted)return;
    const label=local(['新建副本','Create a copy']);
    const suffix=source.dirty?local(['（含未保存修改）',' including unsaved edits']):'';
    let created='';
    openPathPicker(app,{
      kind:'save',title:label,accept:app.tr('save'),workspace:scope.workspace,
      name:source.name.replace(/\.pdf$/iu,'')+'-copy.pdf',path:source.path,
      notice:local(['从 '+source.name+' 的当前修订 '+source.revision+suffix+' 新建副本。原标签及其修改保留。',
        'Copy '+source.name+' revision '+source.revision+suffix+'. The original tab keeps its edits.']),
      confirm:async([path])=>{
        const result=await app.api<{path:string}>('document.save',{...scope,path,copy:'pdf-revision',revision:source.revision},signal);
        created=result.path;
      },
      accepted:()=>app.openPath(created,tab.workspaceId,undefined,tab),
    });
  }
  function saveCurrentAs(): void {
    app.act(async () => {
      if (document?.format === 'pptx') await flushSlideEdits();
      else await commitInput(true);
      if (document?.format === 'pdf') await pdfReader?.commitTextEdit();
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
  const protectPresentationCopy = () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficePackageProtection(app, scope, document, request.signal,
            path => app.openPath(path, tab.workspaceId, undefined, tab), 'pptx');
        });
  function sheetFileAction(action: SheetTabAction): void {
    if (disposed || document?.format !== 'xlsx') return;
    switch (action) {
      case 'save': quickSave.click(); break;
      case 'saveAs': saveCurrentAs(); break;
      case 'versions': app.act(async () => {
        await commitInput(true);
        await pendingMutation;
        if (document && request) openOfficeFileVersions(app, scope, document, request.signal, openWordVersionCopy, 'xlsx');
      }); break;
      case 'properties': display.properties = true; syncDisplay(); renderInspector(); syncRibbon(); break;
      case 'pdf':
      case 'image': app.act(() => printSpreadsheet({ kind: 'export', format: action === 'pdf' ? 'pdf' : 'png' })); break;
    }
  }
  function wordFileReturn() {
    const range = currentWordRange(), revision = document?.revision;
    const cells = wordTarget.cellRange, owner = document?.id, interaction = wordEditing.typing.interaction;
    const tableId = text(wordTarget.table?.id), cellId = text(wordTarget.cell?.id);
    return () => {
      if (disposed || !wordEditable() || document?.id !== owner || document?.revision !== revision) return;
      if (cells && tableId && cellId) {
        // A form may move DOM focus to the ribbon. Its cancelled operation
        // still belongs to the original grid, unless the user moved elsewhere.
        if (wordEditing.typing.interaction !== interaction || !documentRoot.isConnected || !documentRoot.getClientRects().length) return;
        const grid = editorUI.get('docx').wordTableCells(documentRoot,tableId);
        const active = grid.find(item=>item.dataset.wordCell===cellId);
        if (active && [cells.startCellId,cells.endCellId].every(id=>grid.some(item=>item.dataset.wordCell===id)))
          paperSelection.selectWordCells(active,cells);
      } else if (range) placeWordRange?.(range, true);
    };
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
      const cancelled=wordFileReturn();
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
    editorUI.get('docx').openWordDocument(app, tab.workspaceId, openLocalWordDocument, wordFileReturn());
  }
  function wordSourceAction(run: (source: View, signal: AbortSignal) => HTMLDialogElement | undefined) {
    return () => app.act(async () => {
      const id = document?.id;
      const restore = wordFileReturn();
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
  function fileCommands():WordFileAction[] {
    if(!document)return [];
    const item = document;
    const wordSeal = item.format === 'docx' ? list(obj(snapshot.wordPackage).signatures) : [];
    return [
      ...(item.format==='pptx' ? editorUI.get('pptx').pptxFileActions(app,tab,item,async()=>{
        await flushSlideEdits();
        await pendingMutation;
        return document?.id===item.id?document:undefined;
      },show,toggle):[]),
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
      ...(item.format==='pdf' ? [] : [{
        label:local(['兼容性检查','Compatibility check']),icon:'file-check',
        run:()=>app.act(async()=>{
          if (item.format==='pptx') await flushSlideEdits();
          else await commitInput(true);
          await pendingMutation;
          if (!disposed && document?.id===item.id && request && !sheetView?.hasDraft()) {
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
      ...(item.format === 'pptx' ? [{
        label: local(['输出为 PDF','Export to PDF']), icon:'file-down',run:()=>app.act(()=>deckEditor.output.publish('pdf')),
      }, {
        label: local(['输出为视频','Export video']),icon:'video',run:()=>deckEditor.output.video(fileMenu),
      }, {
        label: local(['其他输出格式','Other output formats']),icon:'file-down',run:()=>app.act(()=>deckEditor.output.publish('pdf')),
      }, {
        label: local(['批量输出图片','Export images in batches']), icon:'images',run:()=>app.act(()=>deckEditor.output.publish('png')),
      }, {
        label: local(['转图片演示文稿','Picture presentation']),icon:'presentation',run:()=>app.act(()=>deckEditor.output.publish('pictures')),
      }, {
        label: local(['导出幻灯片图片', 'Export slide images']), icon: 'image-down', run: () => app.act(deckEditor.output.images),
      }, {
        label: local(['导出当前幻灯片图像','Export current slide image']),icon:'image-down',run:()=>app.act(deckEditor.output.page),
      }, {
        label: local(['导出备注和页面摘要','Export notes and outline']),icon:'file-text',run:deckEditor.output.notes,
      }, {
        label: local(['对象清单','Object list']),icon:'layers',run:()=>officeRibbon.runCommand('tools','Object list'),
      }, {
        label: local(['属性窗格','Properties pane']),icon:'panel-right',run:()=>officeRibbon.runCommand('tools','Properties pane'),
      }, {
        label: local(['文件版本', 'File versions']), icon: 'history', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeFileVersions(app, scope, document, request.signal, openWordVersionCopy, 'pptx');
        }),
      }, {
        label: local(['保护演示文稿副本', 'Protect a presentation copy']), icon: 'lock', run: protectPresentationCopy,
      }, {
        label: local(['文档拆分','Split presentation']), icon:'split', run: () => app.act(async () => {
          await flushSlideEdits();
          await pendingMutation;
          if (document && request) editorUI.get('pptx').openPresentationAssembly(app,tab,id,document.path,'split',request.signal);
        }),
      }, {
        label: local(['合并演示文稿','Merge presentations']), icon:'combine', run: () => app.act(async () => {
          await flushSlideEdits();
          await pendingMutation;
          if (document && request) editorUI.get('pptx').openPresentationAssembly(app,tab,id,document.path,'merge',request.signal);
        }),
      }, {
        label: local(['压缩演示文稿', 'Compress presentation']), icon: 'shrink', run: () => app.act(async () => {
          await flushSlideEdits();
          await pendingMutation;
          if (!document || !request) return;
          const signal = request.signal;
          editorUI.get('pptx').openPresentationCompression(app,scope,signal,downloadFile,document.mode !== 'edit' ? undefined :
            async (commands, revision) => {
              const state = await app.api<View>('document.status',scope,signal);
              signal.throwIfAborted();
              if (state.mode !== 'edit' || document?.revision !== revision || state.revision !== revision) {
                throw new Error(local(['文稿已变化，请重新试算。','Document changed. Recalculate before saving.']));
              }
              await applyCommand({ command:{ kind:'document.batch',commands } });
              await save();
            });
        }),
      }, {
        label: local(['清理交付副本', 'Prepare a clean copy']), icon: 'file-check', run: () => app.act(async () => {
          await commitInput(true);
          await pendingMutation;
          if (document && request) editorUI.get('pptx').openSlideDeliveryCopy(app,scope,request.signal,downloadFile);
        }),
      }, {
        label:local(['文件打包','Package presentation']),icon:'package',run:()=>{},
        children:[false,true].map(archive=>({
          label:local(archive?['将演示文档打包成压缩文件','Package as ZIP']:['打包成文件夹','Package as folder']),
          run:()=>app.act(async()=>{
            await commitInput(true);
            await pendingMutation;
            if(document && request)await editorUI.get('pptx').packagePresentation(app,scope,document,archive,request.signal);
          }),
        })),
      }, {
        label: local(['打包演示文稿依赖', 'Package presentation dependencies']), icon: 'package', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) await editorUI.get('pptx').openPptxDependencyBundle(app,scope,request.signal,downloadFile);
        }),
      }, {
        label: local(['检查演示文稿内容', 'Check presentation contents']), icon: 'clipboard-check', run: () => app.act(async () => {
          await commitInput(true);
          await pendingMutation;
          if (!document || !request) return;
          const revision = document.revision;
          await editorUI.get('pptx').openSlideQualityReview(app, viewEvents.signal, document.name,
            async selector => (await get({ view: 'pptx-agent-ast', selector }, viewEvents.signal)).content,
            (page, shapeId) => {
              if (document?.revision !== revision) {
                app.alert(local(['文稿已变化，请重新检查', 'The presentation changed. Run the check again.']));
                return;
              }
              openPage?.(page);
              if (shapeId) deckEditor.revealShape(page, revision, shapeId);
            }, downloadFile);
        }),
      }, {
        label: local(['检查演示文稿封装', 'Inspect presentation package']), icon: 'clipboard-check', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) editorUI.get('pptx').openPresentationPackageInspection(app, scope, document.name, viewEvents.signal,
            document.mode === 'edit' ? () => applyCommand({ command: { kind: 'document.removeDigitalSignatures' } }) : undefined);
        }),
      }, {
        label: local(['自定义属性', 'Custom properties']), icon: 'list-plus', disabled: item.mode !== 'edit', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          const properties = list(obj(obj(obj(snapshot.presentation).package).properties).custom);
          if (document && request) openOfficeCustomProperties(app, document.name, properties, request.signal,
            native => applyCommand({ command: native }),
            (draft, selected) => editorUI.get('pptx').presentationPropertyCommand(properties, draft, selected));
        }),
      }, {
        label: local(['验证 XML 模式', 'Validate XML schema']), icon: 'file-check', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeSchemaValidation(app, scope, document.name, request.signal, 'pptx');
        }),
      }] : []),
      ...(item.format==='docx'?[{fileCommand: 'print' as const, label:local(['打印','Print']),icon:'printer',run:()=>app.act(()=>printWordDocument(undefined, 'print'))}]:[]),
      { fileCommand: 'preview' as const, label: app.tr('printPreview'), icon: 'printer', separated: true, run: () => {
        if (item.format === 'xlsx') { sheetView?.print(); officeRibbon.activate('view') }
        else app.act(() => printDocument());
      } },
      ...(item.format === 'docx' ? [] : [{ label: local(['打印', 'Print']), icon: 'printer', run: () => item.format === 'xlsx' ? printSheet.click() : app.act(printDocument) }]),
      ...(item.format === 'xlsx' ? [{ label: local(['打印设置', 'Print settings']), icon: 'settings-2',
        run: () => app.act(printDocument) }] : []),
      { fileCommand: 'download' as const, label: local(['下载原格式', 'Download in original format']), icon: 'download', run: () => download.click() },
      ...(item.format === 'pdf' ? [
        { label:local(['新建副本','Create a copy']),icon:'copy',run:()=>app.act(newPdfCopy) },
        { label: local(['导出全文纯文本', 'Export full text']), icon: 'file-text', run: () => app.act(() => pdfSurface.output.exportData('text')) },
        { label: local(['文档定稿', 'Finalize document']), icon: 'file-check', run: () => app.act(pdfSurface.output.production.finalize) },
      ] : []),
      { label: local(['文档属性', 'Document properties']), icon: 'info', separated: true, run: () => { display.properties = true; syncDisplay(); renderInspector(); syncRibbon() } },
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
        path => app.act(() => openLocalWordDocument(path)), wordFileReturn(), () => app.act(() => printWordDocument(undefined, 'manual')),
        /^\.do[ct][xm]$/iu.test(extension)?extension:/\.do[ct][xm]$/iu.exec(item.name)?.[0]??'.docx');
      return;
    }
    const toolbar=document.format==='pptx'?editorUI.get('pptx').recentPresentations(app,tab,async()=>{
      await flushSlideEdits();
      await pendingMutation;
    }):undefined;
    if (item.format !== 'xlsx') { app.popups.menu(anchor, actions, {toolbar}); return }
    actions.splice(2, 0,
      { label: local(['输出为 PDF', 'Export PDF']), icon: 'file-down', separated: true, run: () => sheetFileAction('pdf') },
      { label: local(['输出为图片', 'Export image']), icon: 'image', run: () => sheetFileAction('image') });
    editorUI.get('xlsx').showSheetFiles(app, tab, anchor, [...actions, {
        label: local(['表格偏好设置', 'Spreadsheet preferences']), icon: 'settings', run: () => app.act(async () => {
          await commitInput(true);
          await pendingMutation;
          if (disposed || document?.format !== 'xlsx' || sheetView?.hasDraft()) return;
          const revision = document.revision;
          editorUI.get('xlsx').openSheetPreferences(tools, {
            target: sheetTarget, calculation: obj(obj(snapshot.workbook).calculation), signal: viewEvents.signal,
            valid: () => !disposed && document?.revision === revision, versions: () => sheetFileAction('versions'),
          });
        }),
      }, {
        label: local(['拆分与合并', 'Split and combine']), icon: 'combine', separated: true, disabled: !sheetTarget,
        run: () => {
          const locked = obj(obj(snapshot.workbook).protection).lockStructure === true;
          const books = editorUI.get('xlsx').workbookTools(tools, workbookSurface.localData, sheets(), () => sheetTarget, locked);
          app.popups.menu(anchor, books.outputs(anchor));
        },
      }, {
        label: local(['备份与恢复', 'Backup and recovery']), icon: 'history',
        run: () => app.popups.menu(anchor, [
          { label: local(['本机备份', 'Local backups']), icon: 'archive-restore', run: () => sheetFileAction('versions') },
        ]),
      }, {
        ...editorUI.get('xlsx').sheetCompatibleCopy(tools, async fields => (await get(fields, request?.signal)).content),
        icon: 'copy',
      }, {
        ...editorUI.get('xlsx').sheetCompressCopy(tools, async fields => (await get(fields, request?.signal)).content),
        icon: 'archive',
      }, {
        label: local(['保护工作簿副本', 'Protect a workbook copy']), icon: 'lock', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficePackageProtection(app, scope, document, request.signal,
            path => app.openPath(path, tab.workspaceId, undefined, tab), 'xlsx');
        }),
      }, {
        label: local(['文件版本', 'File versions']), icon: 'history', run: () => sheetFileAction('versions'),
      }, {
        label: local(['检查工作簿封装', 'Inspect workbook package']), icon: 'clipboard-check', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) editorUI.get('xlsx').openWorkbookPackageInspection(app,scope,document.name,viewEvents.signal,document.mode !== 'edit' ? undefined : {
            file: chooseFile,
            dispatch: (command, sheet) => {
              if (sheet) command.sheetId = sheets().find(item=>item.name===sheet)?.id;
              return tools.dispatch(command);
            },
          },(name,ref)=>{
            const target=sheets().find(item=>item.name===name);
            if (target) sheetView?.locate(text(target.id),ref);
          });
        }),
      }, {
        label: local(['验证 XML 模式', 'Validate XML schema']), icon: 'file-check', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeSchemaValidation(app, scope, document.name, request.signal, 'xlsx');
        }),
      }, {
        label: local(['源 XML 和兼容性', 'Source XML and compatibility']), icon: 'file-code', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) editorUI.get('xlsx').openWorkbookSourceCompatibility(app, scope, document.name, request.signal);
        }),
      }]);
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
  let paperPen: ReturnType<typeof bindWordPen>;
  const printSheet = button(local(['打印', 'Print']), () => app.act(()=>printSpreadsheet({ kind: 'print', scope: 'sheet' })), 'printer');
  const quickSheetPdf=button(local(['导出 PDF','Export PDF']),event=>{
    app.form(event.currentTarget as HTMLElement,[
      {id:'scope',value:'sheet',label:local(['导出范围','Export range']),options:[
        {value:'sheet',label:local(['当前工作表','Active sheet'])},
        {value:'workbook',label:local(['整个工作簿','Entire workbook'])},
        ...(sheetTarget?[{value:'selection',label:local(['所选区域','Selection'])}]:[]),
      ]},
      {id:'pages',label:local(['页码（留空导出全部，例 1,3-5）','Pages (blank for all, e.g. 1,3-5)'])},
    ],v=>printSpreadsheet({ kind: 'pdf', scope: v.scope ?? 'sheet', range: v.pages }),local(['导出','Export']));
  },'file-down');
  const previewSheet = button(app.tr('printPreview'), () => {
    sheetView?.print();
    officeRibbon.activate('view');
  }, 'file-search');
  const newSheetFile = button(local(['新建', 'New']), () => editorUI.get('xlsx').newWorkbook(app, tab), 'file-plus');
  const openSheetFile = button(local(['打开', 'Open']), () => editorUI.get('xlsx').chooseWorkbook(app, tab), 'folder-open');
  const directPrint = button(local(['直接打印', 'Quick print']), () => printSheet.click(), 'printer-check');
  const manualDuplex = button(local(['手动双面打印', 'Manual duplex printing']), event => {
    app.form(event.currentTarget as HTMLElement, [{ id: 'parity', label: local(['当前工作表页码', 'Active worksheet pages']),
      value: 'odd', options: [
        { value: 'odd', label: local(['第一遍 · 打印奇数页', 'First pass · Odd pages']) },
        { value: 'even', label: local(['翻面后 · 打印偶数页', 'After turning paper · Even pages']) },
      ] }], values => printSpreadsheet({ kind: 'print', scope: 'sheet', parity: values.parity === 'even' ? 'even' : 'odd' }), local(['打印', 'Print']));
  }, 'files');
  const quickPrint = button(local(['打印', 'Print']), () => app.act(printDocument), 'printer');
  const pdfQuickPrint = button(local(['快速打印', 'Quick print']), () => app.act(() => printDocument()), 'printer');
  pdfQuickPrint.hidden=true;
  const quickPreview = button(app.tr('printPreview'), () => app.act(() => printDocument()), 'file-search');
  const quickPdf = button(local(['输出为 PDF','Export to PDF']), () => app.act(()=>deckEditor.output.publish('pdf')), 'file-down');
  const officeRibbon = createOfficeRibbon(app, ribbon, app.storage(':office-ribbon:' + id), fileMenu, [quickSave, quickPdf, quickPrint, pdfQuickPrint, quickPreview, undo, redo],
    () => document?.format === 'docx' ? 'word' : document?.format === 'xlsx' ? 'sheet' : document?.format === 'pptx' ? 'slide'
      : document?.format === 'pdf' ? 'pdf' : undefined, wordFileReturn,[
        {id:'new',control:quickNew},{id:'open',control:quickOpen},
        {id:'save',control:quickSave,standard:true},
        {id:'pdf',control:wordQuickPdf,label:local(['输出为PDF','Export PDF']),standard:true,unavailable:!window.mokrew?.wordPrintPdf},
        {id:'print',control:wordDirectPrint,standard:true},{id:'preview',control:wordQuickPrint,standard:true},
        {id:'direct',control:quickDirect},{id:'manual',control:quickDuplex},
        {id:'undo',control:undo,label:local(['撤消','Undo']),standard:true},
        {id:'redo',control:redo,label:local(['恢复','Redo']),standard:true},
        {id:'save-as',control:wordQuickSaveAs},
      ], [
        ['new', newSheetFile, false], ['open', openSheetFile, false], ['save', quickSave, true],
        ['pdf', quickSheetPdf, true], ['print', printSheet, true], ['preview', previewSheet, true],
        ['direct', directPrint, false], ['duplex', manualDuplex, false], ['undo', undo, true], ['redo', redo, true],
      ], () => sheetView?.focus(), {
      commit: tab => document?.format==='pdf' && document.mode==='edit' ? pdfReader?.commitBeforeToolChange(pdfSurface.tools.toolForTab(tab)) : undefined,
      refresh: () => pdfSurface?.tools.refreshTool(),
    });
  const tools = new OfficeTools(app, async native => {
    if (document?.format === 'pdf') return applyCommand({ edit: native });
    if (native.kind === 'word.insertLineBreak') {
      const range=currentWordRange();
      if (range && range.start.paragraphId===native.paragraphId && range.end.paragraphId===native.paragraphId &&
        range.start.offset===native.offset && range.end.offset===native.offset) {
        // Menu focus must return to the paper before the input transaction
        // captures its caret. Keep the normal post-edit interaction guard.
        if (placeWordRange?.(range,true)) wordEditing.typing.input({type:'insertLineBreak',text:'',range});
      }
      return Promise.resolve();
    }
    if (native.kind === 'word.setTypingFormat') {
      const range = currentWordRange();
      if (!range || range.start.paragraphId !== native.paragraphId || range.end.paragraphId !== native.paragraphId
        || range.start.offset !== native.offset || range.end.offset !== native.offset) return Promise.resolve();
      const format=obj(native.format);
      const keep=!format.clear && wordEditing.typing.current?.paragraphId===range.start.paragraphId && wordEditing.typing.current.offset===range.start.offset;
      const next:Fields={...(keep?wordEditing.typing.current?.format:undefined)};
      if (format.color!==undefined) {
        delete next.themeColor;
        delete next.themeTint;
        delete next.themeShade;
      }
      if (format.fontFamily || format.asciiFont) delete next.latinFontTheme;
      if (format.fontFamily || format.eastAsiaFont) delete next.eastAsiaFontTheme;
      if (format.latinFontTheme) delete next.asciiFont;
      if (format.eastAsiaFontTheme) delete next.eastAsiaFont;
      wordEditing.typing.current = { paragraphId: range.start.paragraphId, offset: range.start.offset, format: { ...next, ...format } };
      placeWordRange?.(range, true);
      scheduleRibbon();
      return Promise.resolve();
    }
    if ((native.kind==='word.insertSymbol' || native.kind==='word.editTextSelection' && native.placeCaretAfter)
        && document?.format==='docx' && wordEditable()) {
      const {placeCaretAfter,...command}=native;
      const offset=native.kind==='word.insertSymbol'?number(native.offset)+(number(native.codePoint)>0xffff?2:1):number(native.startOffset)
        +(typeof placeCaretAfter==='number'?placeCaretAfter:text(native.text).length);
      return applyCommand({command},{ word: {after:editorUI.get('docx').wordParagraphSelection(text(native.paragraphId),offset,offset)} });
    }
    if (document?.format==='docx' && wordEditable() && (native.kind==='word.insertImage' ||
        native.kind==='document.batch' && list(native.commands).length>0 && list(native.commands).every(c=>c.kind==='word.insertImage'))) {
      return applyCommand({command:native,selectPlacedDrawing:true});
    }
    if (native.kind === 'word.insertTable' && document?.format === 'docx' && wordEditable()) {
      const { paperOffset, ...insert } = native;
      const paragraphId = text(native.afterParagraphId);
      const source = wordNodes.get(paragraphId);
      const length = text(source?.text).length;
      const offset = typeof paperOffset === 'number' ? paperOffset : length;
      const firstParagraphId = editorUI.get('docx').newWordParagraphId();
      const table = { ...insert, firstParagraphId, ...(source && offset === 0 && length ? { position: 'before' } : {}) };
      const split = source && offset > 0 && offset < length
        ? { kind: 'word.splitAtSelection', paragraphId, startOffset: offset, endOffset: offset, newParagraphId: editorUI.get('docx').newWordParagraphId() }
        : undefined;
      return applyCommand({ command: split ? { kind: 'document.batch', commands: [split, table] } : table },
        { word: { after: editorUI.get('docx').wordParagraphSelection(firstParagraphId, 0, 0) } }).then(()=>{
          if(!disposed && wordEditable() && wordTarget.paragraph?.id===firstParagraphId && wordTarget.table)
            officeRibbon.activate('table');
        });
    }
    if (document?.format === 'pptx') return deckEditor.dispatch(native);
    await applyCommand({ command: native });
  });
  function show(area: OfficeDisplay): boolean {
    if (area === 'layers') return pdfSurface?.navigation.section === 'layers';
    if (document?.format === 'pptx' && (area === 'notes' || area === 'navigation')) return display[area] ?? document.mode === 'edit';
    return display[area] ?? (area === 'navigation' && document?.format === 'pdf');
  }
  function toggle(area: OfficeDisplay): void {
    const closingPdfPane=document?.format==='pdf' && (area==='properties' || area==='navigation') && show(area);
    if (area === 'layers') {
      pdfSurface.navigation.section = pdfSurface.navigation.section === 'layers' ? undefined : 'layers';
      syncDisplay();
      syncRibbon();
      return;
    }
    if (area === 'navigation' && document?.format === 'pdf' && document.mode === 'read') {
      pdfSurface.navigation.section = pdfSurface.navigation.section ? undefined : 'thumbnails';
      syncDisplay();
      if (navigation.hidden) documentRoot.focus({preventScroll:true});
      return;
    }
    if (area==='navigation' && document?.format==='pdf' && pdfSurface.navigation.section) {
      pdfSurface.navigation.section=undefined;
      display.navigation=false;
      localStorage.setItem(displayKey,JSON.stringify(display));
      syncDisplay();
      syncRibbon();
      documentRoot.focus({preventScroll:true});
      return;
    }
    const closingWordInspector = area === 'properties' && document?.format === 'docx' && show(area);
    const reflowHidden = area==='marks' && document?.format==='docx' && wordEditable()
      && !!documentRoot.querySelector('[data-word-hidden-run]');
    if (reflowHidden && wordEditing.typing.events.composing) return;
    const keepDrawingSelection = closingWordInspector && wordObjectInspector && grouping.ids().length > 0;
    let wordRange = (closingWordInspector && !keepDrawingSelection) || reflowHidden ? currentWordRange() : undefined;
    if (closingWordInspector && wordObjectInspector) {
      grouping.cancelBox();
      inspector.replaceChildren();
      if (!keepDrawingSelection && !wordRange && wordTarget.paragraph?.id) {
        const id=text(wordTarget.paragraph.id);
        wordRange=editorUI.get('docx').wordParagraphSelection(id,0,0);
      }
    }
    if (closingWordInspector) wordObjectInspector = false;
    const restoreSheetFocus = area==='properties' && document?.format==='xlsx' && !properties.hidden;
    if (restoreSheetFocus) sheetInspector.remember();
    display[area] = !show(area);
    if (area === 'navigation' && document?.format === 'docx' && wordNav.mode === 'find') {
      if (display[area]) wordNav.refreshSearch();
      else if (!wordSearch.open) wordSearch.dismiss();
    }
    localStorage.setItem(displayKey, JSON.stringify(display));
    if (reflowHidden) {
      wordViewportToRestore = wordViewportAnchor();
      content();
    }
    syncDisplay();
    if (area === 'notes') deckEditor?.renderNotes();
    renderInspector();
    syncRibbon();
    if (keepDrawingSelection) grouping.focusSelection();
    else if (wordRange) placeWordRange?.(wordRange, true);
    if (restoreSheetFocus) sheetView?.restoreObjectFocus();
    if (closingPdfPane) {
      documentRoot.focus({preventScroll:true});
      pdfReader?.restoreNativeTextSelection();
    }
  }
  function sideTitle(caption: Caption, area: 'navigation' | 'properties'): HTMLElement {
    const title = element('div', 'office-side-title');
    const close = button(local(['关闭窗格', 'Close pane']), () => {
      const pane = area === 'navigation' ? navigation : properties;
      const restoreSlideFocus = document?.format === 'pptx' && pane.contains(window.document.activeElement);
      toggle(area);
      if (!restoreSlideFocus || !pane.hidden) return;
      if (document?.mode !== 'edit') {
        deckEditor.views.restoreFocus(area);
        return;
      }
      deckEditor.focusCanvas();
    }, 'x');
    close.addEventListener('pointerdown', event => {
      const active = window.document.activeElement;
      if (area === 'properties' && document?.format === 'pptx' && event.button === 0
        && active instanceof HTMLInputElement && title.parentElement?.contains(active)) event.preventDefault();
    });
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
  host.addEventListener('keydown',event=>{
    if (document?.format!=='xlsx' || !sheetView || event.defaultPrevented || event.isComposing || sheetView.hasComposition()
        || event.altKey || event.metaKey || event.ctrlKey || !(event.target instanceof Element)) return;
    if (event.target.closest('dialog[open]')) return;
    if (event.key==='Escape' && !properties.hidden && properties.contains(event.target)) {
      event.preventDefault();
      toggle('properties');
    } else if (event.key==='F6' && sheetView.cycleFocus(event.target,event.shiftKey ? -1 : 1,properties.hidden ? undefined : inspector)) {
      event.preventDefault();
      event.stopPropagation();
    }
  },{signal:viewEvents.signal});
  const rulerTrack = element('div', 'office-ruler-track');
  rulerTrack.append(...Array.from({ length: 40 }, (_, index) => element('span', '', String(index))));
  ruler.append(rulerTrack);
  const pdfEditContent=button(local(['编辑内容','Edit content']),()=>app.act(async()=>{
    if(document?.format!=='pdf' || document.mode!=='read')return;
    if(mode.disabled || tab.readOnly || snapshot.pdfLegacyPageReorderOnly===true || obj(snapshot.pdfAccess).modify===false
      || snapshot.pdfCertifiedAnnotationsOnly===true) {
      app.alert(mode.title || local(['当前文档不允许修改正文。','This file does not permit editing content.']));
      return;
    }
    const selection=pdfReader?.readingTarget();
    const source=document;
    await switchDocumentMode(true);
    if(!document || document.id!==source.id || document.version!==source.version || document.cursor!==source.cursor || String(document.mode)!=='edit')return;
    officeRibbon.activate('edit');
    if(selection)pdfReader?.editReadingTarget(selection);
    else documentRoot.focus({preventScroll:true});
  }),undefined,'pdf-start-edit');
  pdfEditContent.addEventListener('mousedown',event=>event.preventDefault());
  const pdfPrintButton = button(app.tr('printPreview'), () => app.act(() => printDocument()), 'printer');
  const pdfProcessScreen = button(local(['过程色色版预览', 'Process plate preview']), () => pdfSurface.output.production.processScreenProof(), 'grid-3x3');
  const pdfProtectionButton = button(local(['PDF 保护设置', 'PDF protection settings']), () => app.act(pdfSurface.files.protection), 'lock');
  const pdfCleanupImpact = button(local(['检查清理影响', 'Inspect cleanup impact']), () => app.act(pdfSurface.output.copies.cleanCopy), 'shield-alert');
  const pdfCompareButton = button(local(['比对 PDF', 'Compare PDFs']), choosePdfComparison, 'files');
  const pdfMediaButton = button(local(['媒体与印刷批注', 'Media and print annotations']), () => pdfSurface.files.media(), 'list-checks');
  function previewPdfOffice(format: 'docx' | 'pptx' | 'xlsx', anchor: HTMLElement) {
    const source = pdfSurface.navigation.pages.outputSource();
    if (!source) return;
    const { signal } = source;
    editorUI.get('pdf').openPdfConversion(source, format, anchor, {
      word: show => editorUI.preview('docx', signal, client =>
        show((word, viewport) => client.previewWordPages(app, word, viewport, signal))),
      presentation: (conversion, show) => editorUI.preview('pptx', signal, slides =>
        show(slides.previewConvertedSlides(app, conversion, view.navigate))),
    });
  }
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
    if (!range||!placeWordRange?.(range,true)) documentRoot.focus({preventScroll:true});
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
        if (!target||!placeWordRange?.(target,true)) documentRoot.focus({preventScroll:true});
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
    wordViewportToRestore = wordViewportAnchor();
    wordLayout = wordLayout === layout ? 'pages' : layout;
    localStorage.setItem(wordLayoutKey, wordLayout);
    controls(); content();
    (layout === 'web' ? wordWebLayout : wordOutlineLayout).focus({ preventScroll: true });
    if (range) placeWordRange?.(range, true);
  };
  const wordWebLayout = button(local(['网页布局', 'Web layout']), () => setWordLayout('web'), 'globe');
  const wordOutlineLayout = button(local(['大纲视图', 'Outline view']), () => setWordLayout('outline'), 'list-tree');
  const toggleWordBreakRules = () => {
    if (document?.format !== 'docx' || wordEditing.typing.events.composing || wordStoryEdit) return;
    const range = wordSurface.visibleTextRange();
    wordViewportToRestore = wordViewportAnchor();
    wordReports.invalidate();
    wordLayoutProfile = wordLayoutProfile===editorUI.get('docx').docxLayoutProfiles.standard ? editorUI.get('docx').docxLayoutProfiles.desktop : editorUI.get('docx').docxLayoutProfiles.standard;
    controls();
    content();
    if (range) placeWordRange?.(range, true);
    wordReports.schedule();
  };
  const wordTone = button(local(['护眼色', 'Paper tint']), () => {
    wordPaperTone = !wordPaperTone;
    localStorage.setItem(wordToneKey, wordPaperTone ? 'warm' : 'original');
    syncDisplay();
  }, 'sun');
  const wordCommentsButton = button(local(['批注窗格', 'Comments pane']), () => wordComments.toggle(), 'message-square');
  const wordCompareButton = button(local(['比对 DOCX', 'Compare DOCX']), chooseWordComparison, 'files');
  function syncDisplay(): void {
    slideFinalBanner.hidden = document?.format !== 'pptx' || !editorUI.get('pptx').finalPresentation(obj(snapshot.presentation));
    resumeEditing.hidden = document?.mode !== 'edit';
    const edit = document?.mode === 'edit';
    const masterView = edit && deckEditor?.panes.master;
    const closeNavigation = navigationTitle.querySelector('button');
    if (closeNavigation) closeNavigation.hidden = Boolean(masterView);
    const navigationWasHidden = navigation.hidden;
    workspace.toggleAttribute('data-word-nav-right',document?.format==='docx' && wordNav.side==='right');
    if (document?.format === 'pdf') pdfSurface.navigation.sync(edit, show('navigation'));
    else navigation.hidden = edit ? !show('navigation') && !masterView || document?.format === 'xlsx'
      : document?.format === 'docx' || document?.format === 'pptx' ? !show('navigation') : true;
    deckEditor?.syncNavigation(navigationWasHidden);
    wordNavigation.setAttribute('aria-pressed', String(document?.format === 'docx' && show('navigation')));
    if (document?.format === 'docx') wordPairButton.setAttribute('aria-pressed',String(wordPair.paired()));
    wordWebLayout.setAttribute('aria-pressed', String(wordLayout === 'web'));
    wordOutlineLayout.setAttribute('aria-pressed', String(wordLayout === 'outline'));
    wordTone.setAttribute('aria-pressed', String(wordPaperTone));
    if (document?.format === 'docx') workspace.dataset.wordPaperTone = wordPaperTone ? 'warm' : 'original';
    else delete workspace.dataset.wordPaperTone;
    if (document?.format === 'docx') wordCommentsButton.setAttribute('aria-pressed', String(wordComments.open));
    const slideReview = document?.format === 'pptx' && !masterView && deckEditor.panes.inspector === 'comments';
    const sheetProperties = document?.format==='xlsx';
    properties.toggleAttribute('data-slide-format-pane', document?.format === 'pptx' && !masterView && deckEditor.panes.inspector === 'properties');
    properties.toggleAttribute('data-sheet-properties',sheetProperties);
    if (sheetProperties) {
      inspector.tabIndex = 0;
      inspector.setAttribute('role','region');
      inspector.setAttribute('aria-label',local(['工作表属性','Worksheet properties']));
      inspector.setAttribute('aria-keyshortcuts','F6 Shift+F6');
    }
    properties.hidden = snapshot.pdfLegacyPageReorderOnly === true || (!edit && !slideReview && !sheetProperties) || !show('properties') || document?.format === 'docx' && wordComments.open;
    const foldedProperties = wordFold?.sync() ?? false;
    properties.toggleAttribute('data-word-properties-collapsed', foldedProperties);
    inspector.hidden = foldedProperties;
    if (properties.hidden && pdfOcrVisible) {pdfOcr?.stop();pdfReader?.clearOcrRegion()}
    showPropertiesWidth(!properties.hidden && !foldedProperties);
    ruler.hidden = snapshot.pdfLegacyPageReorderOnly === true || !edit || !show('ruler');
    rulerTrack.hidden = document?.format === 'docx' || document?.format === 'pptx' && !masterView;
    deckEditor?.refreshRulers();
    refreshWordRulers?.();
    workspace.dataset.guides = String(edit && show('guides'));
    workspace.dataset.grid = String(edit && document?.format === 'pptx' && show('grid'));
    workspace.toggleAttribute('data-word-table-gridlines', edit && document?.format === 'docx' && show('grid'));
    workspace.toggleAttribute('data-word-field-shading', edit && document?.format === 'docx' && show('fieldShading'));
    refreshWordFormattingMarks?.();
    notes.hidden = document?.format !== 'pptx' || Boolean(masterView) || !show('notes');
    deckEditor?.views.sync(Boolean(masterView), slideReview && !properties.hidden);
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

  const sheetFind = button(local(['工作表查找选项', 'Worksheet find options']), event =>
    searchForm(event.currentTarget as HTMLElement), 'list-filter');
  const sheetRevisionHistory = button(local(['工作簿修订历史', 'Workbook revision history']),
    event => workbookSurface.review.revisionHistory(event.currentTarget as HTMLElement), 'history');
  const sheetAnnotations = button(local(['批注与备注', 'Comments and notes']),
    event => workbookSurface.review.annotations(event.currentTarget as HTMLElement, 'view'), 'messages-square');
  function openWordCount(anchor:HTMLElement) {
    const input = window.document.activeElement;
    const selection = input instanceof HTMLTextAreaElement && documentRoot.contains(input) && input.matches('.document-inline-input')
      ? input.value.slice(input.selectionStart, input.selectionEnd)
      : wordTarget.cellRange && wordTarget.table ? paperSelection.selectedCellText(wordTarget.table)
      : editorUI.get('docx').plainWordSelection(documentRoot, window.getSelection());
    const live=window.getSelection();
    const pageOf=(node?:Node|null)=>Number(node?.parentElement?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) || 1;
    const pages=selection ? Math.abs(pageOf(live?.focusNode)-pageOf(live?.anchorNode))+1 : wordPapers.length;
    editorUI.get('docx').showWordCount(tools, anchor, selection, obj(snapshot.word), pages, selection ? wordSurface.read()?.parts : undefined,wordFileReturn());
  }
  function locateWordTarget(anchor:HTMLElement) {
    const original=currentWordRange(), revision=document?.revision;
    const point = original?.start;
    const valid=()=>!disposed && wordEditable() && document?.revision===revision;
    editorUI.get('docx').wordGoTo(tools,anchor,obj(snapshot.word),wordPapers,
      {id:point?.paragraphId??text(wordTarget.paragraph?.id),offset:point?.offset??0,page:wordPage},target=>{
        if(!valid()) return;
        wordWindow?.holdRange(target.page,target.page);
        placeWordRange?.(editorUI.get('docx').wordParagraphSelection(target.id,target.offset,target.offset),true);
        if (target.comment) wordComments.select(target.comment);
      },()=>{ if(original && valid()) placeWordRange?.(original,true) });
  }
  let footnoteOrigin:{paragraphId:string;offset:number}|undefined;
  function showWordFootnote(){
    const current=currentWordRange()?.start??{paragraphId:text(wordTarget.paragraph?.id),offset:wordTarget.start??0};
    const note=wordNoteParagraphs.get(current.paragraphId);
    const fromNote=note?.noteType==='footnote';
    const ref=editorUI.get('docx').currentWordFootnote(wordPapers,current,fromNote?note.noteId:undefined,footnoteOrigin);
    const entry=ref && editorUI.get('docx').wordNoteParagraphId('footnote',ref.key.slice('footnote:'.length),0);
    if(!ref || !entry || !wordNoteParagraphs.has(entry)){
      app.alert(local(['当前文稿没有可定位的脚注。','No footnotes are available in this document.']));
      return;
    }
    const {paragraphId,offset}=ref;
    footnoteOrigin=fromNote?undefined:{paragraphId,offset};
    wordWindow?.holdRange(ref.page,ref.page);
    placeWordRange?.(fromNote?editorUI.get('docx').wordParagraphSelection(paragraphId,offset,offset):editorUI.get('docx').wordParagraphSelection(entry,0,0),true);
  }
  function stepWordNote(type:'footnote'|'endnote',direction:-1|1){
    const position=currentWordRange()?.start ?? {paragraphId:text(wordTarget.paragraph?.id),offset:wordTarget.start??0};
    const note=wordNoteParagraphs.get(position.paragraphId);
    const key=note && note.noteType+':'+note.noteId;
    const pages=wordPapers.length ? wordPapers : [documentRoot];
    const target=editorUI.get('docx').adjacentWordNote(pages,type,direction,position,key);
    app.popups.closeAll();
    if(!target){
      app.alert(local(direction<0?['已到第一条注释。','No previous note.']:['已到最后一条注释。','No next note.']));
      return;
    }
    const id=editorUI.get('docx').wordNoteParagraphId(type,target.id,0);
    wordWindow?.holdRange(target.page,target.page);
    if(target.reference && wordEditable()){
      const {paragraphId,offset}=target.reference;
      placeWordRange?.(editorUI.get('docx').wordParagraphSelection(paragraphId,offset,offset),true);
    }else if(wordEditable() && wordNoteParagraphs.has(id)) {
      placeWordRange?.(editorUI.get('docx').wordParagraphSelection(id,0,0),true);
    }else{
      target.back.tabIndex=0;
      target.back.focus({preventScroll:true});
    }
    target.back.scrollIntoView({block:'nearest'});
  }
  function searchForm(anchor: HTMLElement, replace?: boolean): void {
    if(document?.format==='pdf') {pdfSurface.find.open(anchor);return}
    if (document?.format==='xlsx') { workbookSurface.search.show(anchor,replace); return }
    const inSlides = document?.format === 'pptx' && !replace;
    app.form(anchor, [{ id: 'query', label: app.tr('find'), value: find.value }, ...(replace ? [{ id: 'replacement', label: app.tr('replaceWith') }]
      : inSlides && document?.mode === 'edit' ? [{ id: 'queryMode', label: local(['查找范围', 'Look in']), options: [
        { value: 'slide', label: local(['当前幻灯片', 'Current slide']) },
        { value: 'all', label: local(['全部幻灯片', 'All slides']) },
      ] }] : [])], async ({ query, queryMode }) => {
        if (!query?.trim()) return;
        find.value = query;
        if (inSlides) {
          await deckEditor.search.show(anchor, query.trim(), queryMode === 'slide' ? deckEditor.position + 1 : undefined);
          return;
        }
        await findText(query);
      });
  }
  let stylesPane: ReturnType<typeof wordStylePane>;
  const view: OfficeView = {
    tools, pageTools, show, toggle, file: chooseFile, files: chooseFiles,
    navigate: page => openPage?.(page), search: replace => searchForm(ribbon, replace),
  };
  const wordView: WordWorkbench = {
    ...view,
    get wordStyles() { return stylesPane },
    selectFieldSource: (...args) => chooseFile(...args, 'word-field'),
    openWordBookmark:name=>wordNav.openBookmark(name),
    wordLinkLocation:()=>({path:document?.path,workspace:scope.workspace}),
    wordGoTo:()=>wordSearch.advanced(false,true,true), wordStepNote:stepWordNote,
    wordNavigationPosition:()=>show('navigation')?wordNav.side:'hidden',
    wordDockNavigation:position=>{
      if (position!=='hidden') {
        wordNav.side = position;
      }
      if (show('navigation')!==(position!=='hidden')) toggle('navigation');
      else { syncDisplay(); syncRibbon() }
    },
    wordNavigationPane:mode=>{
      if (!show('navigation')) toggle('navigation');
      navigation.querySelector<HTMLButtonElement>('[data-word-nav-tab="'+mode+'"]')?.click();
    },
    wordExportPdf:window.mokrew?.wordPrintPdf?()=>app.act(()=>printWordDocument(undefined,'pdf')):undefined,
    wordSectionNavigation:()=>{
      if (show('navigation') && wordNav.mode==='sections') {toggle('navigation'); return}
      wordView.wordNavigationPane?.('sections');
    },
    wordSwitchTab:id=>{
      app.popups.closeAll();
      if(id==='tools' && officeRibbon.current()==='developer') {
        const restore=wordFileReturn();
        officeRibbon.closeTransient('developer');
        officeRibbon.activate(id,false,restore);
        return;
      }
      if(id==='reference')officeRibbon.closeTransient('mailings');
      officeRibbon.activate(id,true);
    },
    get wordPen() { return paperPen },
    pickWordColor:window.mokrew?.wordClip?(apply,release)=>{
      const id=document?.id,revision=document?.revision;
      editorUI.get('docx').sampleWordColor(documentRoot,viewEvents.signal,tools,()=>wordEditable()&&document?.id===id&&
        document?.revision===revision&&!!documentRoot.getClientRects().length,apply,release);
    }:undefined,
    wordClip:window.mokrew?.wordClip?target=>editorUI.get('docx').clipWordPaper(documentRoot,viewEvents.signal,tools,target):undefined,
    wordTaskPane(name) {
      const range=currentWordRange();
      if (name!=='styles') stylesPane?.close();
      if (name==='styles') {
        if (show('properties')) toggle('properties');
        stylesPane.toggle();
      } else if (name==='objects') {
        wordView.wordObjects?.toggle();
      } else {
        if (wordView.wordObjects?.active()) wordView.wordObjects.toggle();
        toggle('properties');
      }
      if (range && wordEditable()) placeWordRange?.(range,true);
    },
    wordFullScreen:()=>app.act(async()=>{
      const owner=window.document;
      app.popups.closeAll();
      if(owner.fullscreenElement===host){await owner.exitFullscreen();return}
      const selected = currentWordRange();
      const top = documentRoot.scrollTop, left = documentRoot.scrollLeft;
      const revision = document?.revision;
      await host.requestFullscreen();
      if (disposed || owner.fullscreenElement !== host) return;
      const controller = new AbortController();
      const signal = controller.signal;
      const overlay = element('div');
      overlay.dataset.wordFullOverlays = '';
      const reveal = (on: boolean) => {
        const focused = owner.activeElement;
        const hidingFocus = on ? focused === toggle : focused?.closest('.document-ribbon')?.parentElement === host;
        host.dataset.wordFullScreen = on ? 'ribbon' : 'paper';
        toggle.setAttribute('aria-expanded', String(on));
        // Hiding a focused ribbon control would send subsequent keys to the document body.
        if (hidingFocus) documentRoot.focus({preventScroll:true});
      };
      const toggle = button(local(['全屏工具栏（F10）','Full-screen ribbon (F10)']),
        () => reveal(host.dataset.wordFullScreen !== 'ribbon'), 'chevron-down', 'word-full-trigger');
      toggle.addEventListener('pointerenter', () => reveal(true), {signal});
      host.append(toggle, overlay);
      reveal(false);wordWindowCommands.sync();
      const restore = () => {
        if (owner.fullscreenElement === host && !disposed) return;
        controller.abort();
        viewEvents.signal.removeEventListener('abort', restore);
        if (overlay.childElementCount) app.popups.closeAll();
        overlay.remove();
        toggle.remove();
        delete host.dataset.wordFullScreen;
        wordWindowCommands.sync();
        const current = currentWordRange();
        const changed = revision !== document?.revision || current && JSON.stringify(current) !== JSON.stringify(selected);
        requestAnimationFrame(() => {
          if (disposed || owner.fullscreenElement === host) return;
          const target = current ?? (!changed ? selected : undefined);
          if (target) placeWordRange?.(target,true);
          if (!changed) documentRoot.scrollTo(left,top);
        });
      };
      owner.addEventListener('keydown',event=>{
        if (owner.fullscreenElement !== host || event.shiftKey || event.isComposing || event.defaultPrevented ||
          host.querySelector('dialog[open]') || overlay.querySelector('[role=menu], [role=dialog]')) return;
        if (event.key === 'F10') {
          event.preventDefault();
          reveal(host.dataset.wordFullScreen !== 'ribbon');
        } else if (event.key === 'Escape' && event.target === owner.body && !documentRoot.hasAttribute('data-word-pen')) {
          event.preventDefault();
          app.act(()=>owner.exitFullscreen());
        }
      },{signal});
      documentRoot.addEventListener('pointerdown', () => reveal(false), {signal});
      owner.addEventListener('fullscreenchange', restore, {signal});
      viewEvents.signal.addEventListener('abort', restore, {once:true});
    }),
    selectWordTablePart: scope => paperSelection.table.selectWordTablePart(scope),
    holdWordColorTarget: () => paperSelection.preview.holdWordColorTarget(),
    previewWordFont: (format, paragraph) => paperSelection.preview.previewWordFont(format, paragraph),
    get wordTypography() { return wordTypography },
    wordPictureImage: id=>documentRoot.querySelector<HTMLImageElement>('[data-word-picture="'+CSS.escape(id)+'"] .word-picture-surface > img'),
    previewWordWrap: (drawingId, wrap) => {
      if (!wrap || !wordEditable()) { wrapPreview.clear(); return }
      const frame = documentRoot.querySelector<HTMLElement>('[data-word-picture="' + CSS.escape(drawingId) + '"]');
      const current = frame && editorUI.get('docx').wordFloatingPlacement(frame);
      if (frame && current) wrapPreview.paint(frame, { x: current.x, y: current.y, wrap });
    },
    previewWordBackground: color => {
      documentRoot.classList.toggle('word-background-preview',!!color);
      documentRoot.style.setProperty('--word-background-preview',color ?? '');
    },
    previewWordParagraphSurface: (ids, format) => {
      documentRoot.querySelectorAll('.word-paragraph-surface-preview').forEach(node => node.remove());
      if (!format || !wordEditable()) return;
      const viewport = documentRoot.getBoundingClientRect();
      const targets = new Set(ids);
      for (const paragraph of documentRoot.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
        if (!targets.has(paragraph.dataset.paragraph!)) continue;
        const bounds = paragraph.getBoundingClientRect();
        if (!bounds.height || bounds.bottom < viewport.top || bounds.top > viewport.bottom) continue;
        const shell = element('div', 'word-paragraph-surface-preview');
        shell.setAttribute('aria-hidden', 'true');
        const surface = element('p');
        editorUI.get('docx').prepareWordParagraphSurface(surface, format);
        shell.append(surface);
        editorUI.get('docx').paintWordParagraphBorders(shell);
        Object.assign(shell.style, { left: bounds.left + 'px', top: bounds.top + 'px', width: bounds.width + 'px', height: bounds.height + 'px' });
        if (format.shading) shell.dataset.wordShadePreview = '';
        documentRoot.append(shell);
      }
    },

    wordObjects: {
      arrangement: () => grouping.homeArrangement(),
      active: () => wordObjectInspector && !properties.hidden,
      boxActive: () => grouping.boxActive(),
      toggleBox: () => toggleWordRectangle('objects'),
      toggleCells: () => toggleWordRectangle('cells'),
      toggle: () => {
        if (wordComments.open) wordComments.toggle();
        if (wordObjectInspector && show('properties')) { toggle('properties'); return }
        wordObjectInspector = true;
        if (!show('properties')) toggle('properties');
        else { renderInspector(); syncRibbon() }
      },
    },

  };

  // The ribbon can outlive a change of cell. Give its preview the same live
  // target as its style command. Context menus keep their explicit selection.
  function locateWordReview(id?: string, members?: string[], resolvedIndex?: number): void {
    const revision = list(obj(snapshot.word).revisions).find(item => item.id === id);
    const hits = members ?? (revision ? editorUI.get('docx').wordRevisionMembers(revision).map(member => text(member.id)) : []);
    if (id && !jumpToWordRevision?.(hits)) return;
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
    wordViewportToRestore = wordViewportAnchor();
    if (outlineTools.enabled() !== (layout === 'outline')) outlineTools.toggle();
    wordWebEditing = layout === 'web';
    content();
    if (range) placeWordRange?.(range,true);
    syncRibbon();
    officeRibbon.activate(outlineTools.enabled()?'word-outline':'view');
  }
  let ribbonPaints=0;
  function selectWordScope(scope:'paragraph'|'body'|'all'|'similar') {
    closeWordFormatBar?.();
    wordCopySelection?.clear();
    if (scope === 'paragraph') {
      const block = wordTarget.paragraph;
      if (block) placeWordRange?.(editorUI.get('docx').wordParagraphSelection(text(block.id),0,text(block.text).length),true);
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
      const cells=editorUI.get('docx').wordTableCells(documentRoot,text(wordTarget.table.id));
      if (cells.length && (!wordTarget.cellRange || cells.some(cell=>!cell.hasAttribute('data-word-cell-selected')))) {
        const first=cells[0]!, range=editorUI.get('docx').wordCellRange(first,cells.at(-1),true);
        if (range) paperSelection.selectWordCells(first,range);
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
    if (!paragraphs.length) visit(list(obj(snapshot.word).blocks));
    if (scope==='similar' && target) {
      const from=wordTarget.start??0;
      const matches=editorUI.get('docx').wordSimilarText(target,from,wordTarget.end??from,paragraphs);
      const focus=matches.findIndex(hit=>hit.id===owner && hit.start<=from && hit.end>=from);
      const collected=matches.map((hit,i)=>({...editorUI.get('docx').wordParagraphSelection(hit.id,hit.start,hit.end),active:i===Math.max(0,focus)}));
      const active=collected.find(item=>item.active);
      if(active)placeWordRange?.({...active,collected},true);
      return;
    }
    const first = paragraphs[0], last = paragraphs.at(-1);
    if (first && last) placeWordRange?.({ start:{paragraphId:text(first.id),offset:0},
      end:{paragraphId:text(last.id),offset:text(last.text).length} },true);
  }

  function syncRibbon(sameWordRun=false): void {
    if (document?.format === 'docx') wordWindowCommands.sync();
    if (document?.format!=='docx' || !wordEditable()) stylesPane?.close();
    deckEditor?.syncTools();
    slideFinalBanner.hidden = document?.format !== 'pptx' || !editorUI.get('pptx').finalPresentation(obj(snapshot.presentation));
    resumeEditing.hidden = document?.mode !== 'edit';
    if (!document || document.mode !== 'edit') {
      if (mountedFormat === 'docx') { paragraphLayout.update(); wordReview.hidePane() }
      return;
    }
    quickPdf.hidden = quickPrint.hidden = quickPreview.hidden = document.format !== 'pptx';
    pdfQuickPrint.hidden=document.format!=='pdf';
    pdfQuickPrint.disabled=obj(snapshot.pdfAccess).print===false;
    undo.disabled = !document.canUndo;
    redo.disabled = !document.canRedo;
    if (deckEditor?.formattingInputActive()) return;
    const presentation = deckEditor?.ribbonTabs();
    const paperRange = document.format === 'docx' && wordEditable() ? currentWordRange() : undefined;
    if (paperRange) wordFocus.section = wordSurface.sectionAt(wordSurface.focusElement()) ?? wordFocus.section;
    const insertionPoint = paperRange && paperRange.start.paragraphId === wordTarget.paragraph?.id
      && paperRange.start.paragraphId === paperRange.end.paragraphId && paperRange.start.offset === paperRange.end.offset;
    const wordRibbonTarget = insertionPoint ? { ...wordTarget, typingFormat: wordEditing.typing.current?.paragraphId === paperRange.start.paragraphId
      && wordEditing.typing.current.offset === paperRange.start.offset ? wordEditing.typing.current.format : {} } : wordTarget;
    const tabs = document.format === 'docx' ? editorUI.get('docx').wordRibbon(wordView, wordEditing, wordSearch.advanced, obj(snapshot.word), wordWebEditing ? {...wordRibbonTarget, webLayout:true} : wordRibbonTarget, wordFocus.section, wordReview, wordComments,
      wordPageEditor.open, locateWordReview, {compare:chooseWordComparison, protect:wordDetails('protection')}, equations.ribbon(wordFocus.equation), {
        codes: wordFieldCodes,indexMarks:wordIndexMarks,
        toggleIndex:()=>{wordIndexMarks=!wordIndexMarks;content()},
        locateField:id=>{
          const field=documentRoot.querySelector<HTMLElement>('[data-word-field-id="'+CSS.escape(id)+'"]');
          if (!field) return;
          field.scrollIntoView({block:'center'});
          if (field.dataset.wordMissingReference) focusMissingReference(field);
          else paperSelection.selectWord(field);
        },
        toggle: () => { wordFieldCodes = !wordFieldCodes; content() },
        settle: settleDocumentWordFields,
        chooseConcordance: apply=>{
          const revision=document?.revision;
          openPathPicker(app,{
            kind:'file',title:local(['选择索引自动标记对照表','Choose index concordance']),workspace:scope.workspace,accept:app.tr('confirm'),
            confirm:async ([path])=>{
              if(!/\.docx$/iu.test(path))throw new Error(local(['请选择 DOCX 文档','Choose a DOCX document']));
              const source=await app.api<View>('document.open',{...scope,path,editor:Boolean(tab.localFile)});
              if(source.id===id)throw new Error(local(['请选择另一份 DOCX 文档','Choose another DOCX document']));
              const result=await app.api<{content:Fields}>('document.preview',{...scope,id:source.id,reviewMode:'final'});
              if(disposed||!wordEditable()||revision!==document?.revision)
                throw new Error(local(['文档已更改，请重新自动标记','Document changed. Restart AutoMark.']));
              await apply(obj(result.content.word));
            },
          });
        },
        paginateReference: async source => {
          const response = await get({ view: 'word-referenced-document', ...source });
          const referenced = obj(response.content.word);
          const measuring = element('div', 'document-body office-print-measure');
          measuring.style.width = '1640px';
          measuring.setAttribute('aria-hidden', 'true');
          host.append(measuring);
          try {
            const pages = renderWordPapers(referenced, measuring, false, true, true);
            return editorUI.get('docx').wordFieldPagination(pages, list(referenced.sections));
          } finally { measuring.remove() }
        },
        refresh: ids => ({
          kind: 'word.refreshFields',
          timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
          userProfile: readWordFieldProfile(),
          ...(ids ? { fieldIds: ids } : {}),
          ...(wordPapers.length ? { pagination: editorUI.get('docx').wordFieldPagination(wordPapers, list(obj(snapshot.word).sections)) } : {}),
        }),
      }, wordPair, wordMailMerge, {
        active: wordDesignMode,
        selectedControl: () => wordFocus.control?.isConnected ? wordFocus.control.dataset.wordControlId : undefined,
        selectedControls: selectedWordControls,
        selectedGroup: () => wordFocus.group?.isConnected ? wordFocus.group.dataset.wordGroupId : undefined,
        toggle: () => {
          wordDesignMode = !wordDesignMode;
          // Switching label visibility must not discard the caret, its owning
          // control or the cell under edit by replacing the entire paper.
          const controls = list(obj(snapshot.word).contentControls);
          for (const node of documentRoot.querySelectorAll<HTMLElement>('[data-word-control-id]')) {
            const owner = controls.find(c=>c.contentControlId===node.dataset.wordControlId);
            if (wordDesignMode && owner) node.dataset.wordControlDesign=text(owner.title)||text(owner.type);
            else delete node.dataset.wordControlDesign;
          }
          syncRibbon();
        },
      }, {
        count: openWordCount,
        select: selectWordScope,
        copy: wordCopySelection.open, collected: wordCopySelection.summary(),
        presentation: anchor => {
          const selection = currentWordRange();
          editorUI.get('docx').showWordSelectionSlides(tools, anchor, selection ? editorUI.get('docx').wordSelectionSlides(list(obj(snapshot.word).blocks), selection) : []);
        },
      }, { active: pictureCrop?.drawingId, sizes:pictureCrop?.editor.sizes, originals:originalPictures,
        start: startWordPictureCrop, apply: applyWordPictureCrop, cancel: () => {
          const frame = pictureCrop?.frame;
          closeWordPictureCrop();
          if (frame?.isConnected && frame.hasAttribute('data-selected')) frame.focus({preventScroll:true});
        } },
      placeWordTextBox, paperSelection.preview.previewWordColor, { pen:wordTablePen, mode: wordTableBorderMode,
        toggle: mode => setWordTableBorderMode(wordTableBorderMode === mode ? undefined : mode), preview: previewTableBorder },wordMarks(),wordPageEditor.numbers)
      : document.format === 'xlsx' ? workbookSurface.tabs()
      : document.format === 'pptx' ? presentation!.tabs
      : pdfSurface.tabs();
    if (document.format === 'docx' && wordEditable()) {
      const groups = grouping.ribbon(wordView);
      if (groups) tabs.push(groups);
      const shape=wordTarget.shape;
      if(shape?.drawingId && shape.geometryDetail && !obj(snapshot.word).trackChanges &&
         !obj(obj(obj(snapshot.word).settings).documentProtection).enforcement) {
        const patch=(shapeOutline:Fields)=>({kind:'word.setImageProperties',drawingId:shape.drawingId,shapeOutline});
        const destination=groups??tabs.find(tab=>tab.id==='home');
        destination?.groups.push(tools.group(['形状轮廓','Shape outline'],
          tools.color(['轮廓颜色','Outline color'],text(shape.stroke)||'#000000',color=>tools.dispatch(patch({color}))),
          tools.menu(['轮廓宽度','Outline width'],'minus',[.5,1,1.5,2,3,4.5,6].map(width=>
            tools.item([width+' 磅',width+' pt'],patch({width}))))));
      }
    }
    if(document.format==='pdf' && pdfReselect?.image && officeRibbon.selectedTab==='picture') restoredPdfRibbon='picture';
    if (document.format === 'docx') {
      const word = obj(snapshot.word);
      const owner = text(wordTarget.paragraph?.id);
      const block = wordNodes.get(owner);
      wordReview.renderPane(workspace,center,list(word.revisions),locateWordReview);
      const viewTab = tabs.find(tab=>tab.id==='view');
      const reviewTab=tabs.find(tab=>tab.id==='review');
      const finalCaption = (mark:boolean):Caption => mark ? ['标记为定稿','Mark as final'] : ['继续编辑','Edit anyway'];
      const locked = !!tab.readOnly || wordReview.mode!=='markup';
      const finalControl=tools.action(finalCaption(!wordFinal()),'file-check',()=>finalPrompt(!wordFinal()),
        {disabled:locked,pressed:wordFinal()});
      const finalOptions=tools.menu(['文档定稿','Finalize document'],'chevron-down',locked?[]:
        [true,false].map(mark=>({label:local(finalCaption(mark)),disabled:wordFinal()===mark,run:()=>finalPrompt(mark)})),true);
      reviewTab?.groups.push(tools.group(['定稿','Finalize'],editorUI.get('docx').wordSplitButton(finalControl,finalOptions)));
      const focusMode=tools.action(['写作模式','Focus mode'],'pen-line',beginWriting,
        {pressed:!!writing,disabled:!wordEditable()||!!wordStoryEdit||outlineTools.enabled()});
      focusMode.dataset.wordPreserveTab='';
      const editGroup = tabs.find(tab=>tab.id==='home')?.groups.find(g=>g.caption===local(['编辑','Editing']));
      editGroup?.controls.push(tools.action(['定位','Go to'],'map-pin',locateWordTarget));
      const back = beforeContents;
      if (back && wordNodes.has(back.start.paragraphId)) tabs.find(tab=>tab.id==='reference')?.groups.unshift(
        tools.group(['返回','Return'],tools.action(['返回大纲编辑处','Return to outline'],'undo-2',()=>{
          beforeContents=undefined;
          if (!outlineTools.enabled()) toggleOutline();
          placeWordRange?.(back,true);
        })));
      const layouts = viewTab?.groups[0]?.controls;
      if (layouts) {
        layouts.push(tools.primary(focusMode),
          tools.primary(tools.action(['页面视图','Print layout'],'file',()=>switchWordEditLayout('pages'),
            {pressed:!wordWebEditing && !outlineTools.enabled(),disabled:!!wordStoryEdit})),
          tools.primary(tools.action(['大纲视图','Outline view'],'list-tree',toggleOutline,
            {pressed:outlineTools.enabled(),disabled:!!wordStoryEdit})),
          tools.primary(tools.action(['网页布局','Web layout'],'globe',()=>switchWordEditLayout('web'),
            {pressed:wordWebEditing,disabled:!!wordStoryEdit})),
          tools.action(['护眼模式','Paper tint'],'sun',()=>{wordTone.click();syncRibbon()},{pressed:wordPaperTone}),
          tools.action(['兼容断行','Compatible line breaks'],'wrap-text',toggleWordBreakRules,
            {pressed:wordLayoutProfile===editorUI.get('docx').docxLayoutProfiles.desktop,disabled:!!wordStoryEdit||wordWebEditing||outlineTools.enabled()}));
      }
      if (wordEditable() && viewTab) {
        const zoom=tools.group(['缩放','Zoom'],...editorUI.get('docx').wordZoomTools(tools,wordStatusTools));
        const windows=viewTab.groups.findIndex(group=>group.caption===local(['窗口','Window']));
        const show=viewTab.groups.findIndex(group=>group.caption===local(['显示','Show']));
        if(windows>=0 && show>windows) viewTab.groups.splice(windows,0,...viewTab.groups.splice(show,1));
        viewTab.groups.splice(2,0,zoom);
      }
      if (outlineTools.enabled()) tabs.push(outlineTools.tab(word,owner,wordEditable(),syncRibbon,settleDocumentWordFields));
      const section = list(word.sections).find(item => item.id === wordFocus.section);
      const grid = obj(obj(section?.pageLayout ?? word.pageLayout).grid).type;
      const hasGrid = list(word.sections).some(item => {
        const type = obj(obj(item.pageLayout).grid).type;
        return !!type && type !== 'default';
      }) || !!grid && grid !== 'default';
      if (!hasGrid) documentRoot.removeAttribute('data-word-show-grid');
      viewTab?.groups.find(group=>group.caption===local(['显示','Show']))?.controls.push(
        tools.action(['页面网格线','Page gridlines'],'grid-3x3',button=>{
          button.setAttribute('aria-pressed',String(documentRoot.toggleAttribute('data-word-show-grid')));
        },{disabled:!hasGrid,pressed:documentRoot.hasAttribute('data-word-show-grid')}));
      const allowed = block && wordEditable() && !outlineTools.enabled() && !wordStoryEdit && !wordTarget.cellRange && !wordTarget.picture && !wordTarget.chart
        && !wordTarget.diagram && !wordTarget.shape && !wordTarget.textBox && !wordFocus.equation && !wordTableBorderMode && !wordBoxTool
        && !wordEditing.painter.current && !wordControlParagraphs.has(owner) && !wordNoteParagraphs.has(owner) && !wordTextBoxParagraphs.has(owner)
        && obj(obj(word.settings).documentProtection).enforcement !== true;
      const siblings = allowed ? editorUI.get('docx').wordBodySiblings(list(obj(snapshot.word).blocks), owner) ?? [] : [];
      const selection = wordTarget.revisionRange;
      const begin = siblings.findIndex(p=>p.id===selection?.start.paragraphId);
      const last = siblings.findIndex(p=>p.id===selection?.end.paragraphId);
      const selected = begin>=0 && last>begin ? siblings.slice(begin,last+Number(!!selection?.end.offset)).filter(p=>p.type==='paragraph') : [];
      const storyEntry = wordStoryEdit && !word.trackChanges && wordEditable()
        && obj(obj(word.settings).documentProtection).enforcement !== true ? wordPageStoryParagraphs.get(owner) : undefined;
      const layoutTab = paragraphLayout.update(allowed ? {id:owner, word, block, siblings, selected,
        grid:Boolean(grid && grid !== 'default')} : storyEntry && block ? {
        id:owner,word,block,selected:[],grid:Boolean(grid && grid !== 'default'),
        siblings:[...wordPageStoryParagraphs.keys()].map(id=>wordNodes.get(id)!),
        storyCommand:{kind:'word.editPageStory',...storyEntry.target,action:'decorate',paragraph:storyEntry.index},
      } : undefined);
      if (layoutTab) tabs.push(layoutTab);
      const story = wordPageEditor.tab(word);
      if (story) tabs.push(story);
    }
    officeRibbon.update(tabs, sameWordRun && document.format==='docx', document.format==='pdf' ? restoredPdfRibbon : presentation?.preferred);
    ribbonPaints++;
    if (document.format === 'pptx') deckEditor.media.syncButton();
    if(!pdfReselect || tabs.some(tab=>tab.id===restoredPdfRibbon)) restoredPdfRibbon=undefined;
    if (document.format === 'pdf') pdfReader?.refreshTool();
    pdfSurface?.tools.syncStatus();
    renderInspector();
    deckEditor?.syncSelection();
  }
  function flushWordRibbon(): void {
    if (document?.format !== 'docx' || !ribbonFrame) return;
    cancelAnimationFrame(ribbonFrame);
    ribbonFrame = 0;
    syncRibbon();
  }
  function scheduleRibbon(): void {
    if (document?.mode !== 'edit' || ribbonFrame) return;
    const target = deckEditor?.formattingTarget();
    const refresh = () => {
      ribbonFrame = 0;
      if (disposed) return;
      // Preserve the pressed PPTX command until pointerup dispatches click.
      // A selection change still invalidates obsolete controls immediately.
      if (target && target === deckEditor?.formattingTarget() && ribbon.querySelector('button:active')) {
        ribbonFrame = requestAnimationFrame(refresh);
        return;
      }
      if (wordControlPress && document?.format==='docx' && wordControlPress.revision===document.revision) {
        wordControlPress.repaint=true;
        return;
      }
      if (document?.format === 'pdf' && pdfSurface.tools.holdRefresh()) return;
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
    const active = window.document.activeElement;
    const focusInInspector = active instanceof HTMLElement && inspector.contains(active);
    const restoreProperty = document?.format === 'pdf' && pdfSurface.objects.shouldRestore(active, Boolean(pdfReselect));
    // A native select commits immediately. Keep its focus, but do not let
    // focus freeze the inspector across undo, redo or another AST revision.
    const refreshChoice = document?.format === 'pdf' && focusInInspector && active instanceof HTMLSelectElement
      && active.closest('.office-form-row') && pdfFormRevision !== document.id + ':' + document.revision
      ? active.getAttribute('aria-label') : undefined;
    if (!document || properties.hidden || focusInInspector && !restoreProperty && !refreshChoice
      && (document.format !== 'docx' || !wordObjectInspector || active.matches('input,select,textarea'))) return;
    if (document.format==='pdf' && pdfReviewVisible) {
      if (inspector.querySelector('[data-pdf-review-menu-open]')) return;
      // A modal reply owns focus outside the inspector. A late page refresh
      // must leave its anchor mounted until the document or revision changes.
      const reply=inspector.querySelector<HTMLElement>('[data-pdf-review-reply]');
      if (reply && document.mode==='edit' && reply.dataset.pdfReviewReply===document.id+':'+document.revision) return;
    }
    const heading = propertiesTitle.querySelector('span');
    if (heading) heading.textContent = local(document.format === 'docx' && wordObjectInspector ? ['选择窗格', 'Selection pane']
      : document.format === 'pdf' && pdfOcrVisible ? ['扫描识别', 'Scan recognition']
      : document.format === 'pdf' && pdfScanVisible ? ['扫描校正', 'Correct scan'] : ['属性', 'Properties']);
    if (document.format==='xlsx') sheetInspector.remember();
    if (document.format === 'docx' && wordObjectInspector) {
      const revision = document.revision;
      editorUI.get('docx').renderWordObjects({
        inspector, documentRoot, wordTarget, grouping, wordPictures, wordGraphics, selectWord: paperSelection.selectWord,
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
        inspector, documentRoot, wordTarget, wordView, paragraphs, wordPage, property,
        word: obj(snapshot.word), wordPackage: obj(snapshot.wordPackage),
        range: currentWordRange(), typing: wordEditing.typing.current?.format, editable: wordEditable(),
        current: () => !disposed && document?.revision === revision && wordEditable(),
        restore: range => placeWordRange?.(range, true), startWordPictureCrop, previewWordColor: paperSelection.preview.previewWordColor,
        apply: (command, range) => applyCommand({ command }, { word: range && { before: range, after: range } }),
        prepareProperties: async () => {
          await commitInput(true);
          await pendingMutation;
          if (!disposed && document?.format === 'docx' && request && wordEditable()) {
            return { name: document.name, wordPackage: obj(snapshot.wordPackage), word: obj(snapshot.word), signal: request.signal };
          }
        },
      });
    } else if (document.format === 'xlsx') {
      sheetInspector.render(sheet, property);
    } else {
      if (pdfObjectsVisible && document.mode==='edit' && pdfReader) {
        const focused=window.document.activeElement instanceof HTMLElement
          ? window.document.activeElement.dataset.pdfObjectKey : undefined;
        editorUI.get('pdf').mountPdfObjectPanel(app,inspector,{
          page:pdf,total:number(snapshot.pageCount),objects:pdfReader.objects(pdf),current:pdfReader.objectKey(),clips:pdfClipOutlines,
          jump:page=>pdfReader?.jump(page),select:key=>{
            officeRibbon.activate('edit');
            if (pdfSurface.tools.mode.linkEditing) pdfSurface.tools.linkEditing(false);
            pdfReader?.refreshTool();
            pdfReader?.locateObject(pdf,key);
          },
          toggleClips:()=>{
            pdfClipOutlines=!pdfClipOutlines;
            pdfReader?.updateObjectClipOutline();
            renderInspector();
          },
          close:()=>showPdfInspector(false),
        });
        if (focused) {
          Array.from(inspector.querySelectorAll<HTMLElement>('[data-pdf-object-key]'))
            .find(row=>row.dataset.pdfObjectKey===focused)?.focus({preventScroll:true});
        }
        return;
      }
      if (pdfScanVisible && pdfScan) {
        inspector.append(pdfScan.root);
        pdfScan.update();
        return;
      }
      if (pdfOcrVisible && pdfOcr) {
        inspector.append(pdfOcr.root);
        pdfOcr.update();
        return;
      }
      property(['页面', 'Page'], String(pdf));
      const selection = editorUI.get('pdf').pdfSelectionCaption(pdfTarget);
      if (selection) property(['当前选区', 'Current selection'], local(selection));
      const picked = pdfTarget.field ?? pdfTarget.annotation ?? pdfTarget.text ?? pdfTarget.image;
      if (picked) {
        property(['对象内容', 'Object content'], text(picked.alternateName ?? picked.name ?? picked.contents ?? picked.text));
        property(['对象类型', 'Object type'], text(picked.subtype ?? picked.type));
        if (typeof picked.value === 'string') property(['字段值', 'Field value'], picked.value);
        if (pdfTarget.box) {
          const { x, y, width, height } = pdfTarget.box;
          property(['范围（页面单位）', 'Bounds (page units)'], [x, y, width, height].map(value => Number(value.toFixed(2))).join(' · '));
        }
      }
      pdfSurface.objects.properties(inspector, restoreProperty);
      if (pdfReviewVisible) {
        editorUI.get('pdf').mountPdfReview(app, inspector, list(snapshot.annotationIndex), text(pdfTarget.annotation?.id), pdfReviewAuthor, author => {
          pdfReviewAuthor = author;
          renderInspector();
          scheduleRibbon();
        },showReviewAnnotation,downloadDocumentResource,pdfExpandedThreads,renderInspector,pdfReviewDisplay,
        {hidden:hidePdfReview,toggle:togglePdfReviewVisibility,excerpt:item=>pdfReader?.markupExcerpt(item)},
        document.mode==='edit' && snapshot.pdfCertifiedAnnotationsOnly!==true && obj(snapshot.pdfAccess).annotate!==false ? {
          revisionKey:document.id+':'+document.revision,
          selection:selectedPdfAnnotations,
          changed:()=>pdfReader?.refreshAnnotationBatch(),
          async apply(edits) {
            if (!edits.length) return;
            // The button may be removed when the selection changes. Move focus
            // before rebuilding the list so the inspector can render the new AST.
            if (inspector.querySelector('.pdf-review-batch :focus')) documentRoot.focus({preventScroll:true});
            await pendingMutation;
            await applyCommand({edit:edits.length===1?edits[0]:{operation:'batch',edits}});
            if (edits[0]?.operation==='deleteAnnotation' || edits[0]?.operation==='setAnnotationFlags') {
              selectedPdfAnnotations.clear();
              pdfReader?.refreshAnnotationBatch();
              renderInspector();
            }
          },
        } : undefined);
      } else {
        for (const annotation of pdfReader?.annotations(pdf) ?? list(list(snapshot.pages).find(page => page.pageNumber === pdf)?.annotations)) {
          property(['批注', 'Annotation'], text(annotation.contents ?? annotation.text));
        }
        const allowed=obj(snapshot.pdfCertifiedFill).fields;
        const fields=list(snapshot.formFields).filter(field=>!Array.isArray(allowed) || allowed.includes(field.name));
        pdfFormRevision = document.id + ':' + document.revision;
        editorUI.get('pdf').mountPdfFormFields(app, inspector, editorUI.get('pdf').orderPdfFormFields(fields, list(snapshot.annotationTabOrders)), (fieldName, value, selectedIndexes) =>
          applyCommand({ edit: { operation: 'setFormFieldValue', fieldName, value, ...(selectedIndexes ? { selectedIndexes } : {}) } }));
        if (refreshChoice) inspector.querySelector<HTMLSelectElement>(
          '.office-form-row select[aria-label="' + CSS.escape(refreshChoice) + '"]')?.focus({preventScroll:true});
      }
    }
  }

  function showPdfInspector(review: boolean | 'ocr' | 'scan'): void {
    app.popups.closeAll();
    if (inspector.contains(window.document.activeElement)) (window.document.activeElement as HTMLElement).blur();
    pdfReviewVisible = review === true;
    pdfObjectsVisible=false;
    pdfClipOutlines=false;
    pdfReader?.updateObjectClipOutline();
    if (!pdfReviewVisible) {
      selectedPdfAnnotations.clear();
      pdfReader?.refreshAnnotationBatch();
    }
    if (pdfOcrVisible && review!=='ocr') {pdfOcr?.stop();pdfReader?.clearOcrRegion()}
    pdfOcrVisible = review === 'ocr';
    pdfScanVisible = review === 'scan';
    if (pdfScanVisible) pdfScan ??= editorUI.get('pdf').createPdfScanPanel(app, {
      selection: () => {
        const bounds = pdfTarget.page === pdf && pdfTarget.selectedArea ? pdfTarget.box : undefined;
        const region: PdfOcrBox | undefined = bounds ? [bounds.x, bounds.y, bounds.x + bounds.width, bounds.y + bounds.height] : undefined;
        const image = pdfTarget.page === pdf ? text(pdfTarget.image?.resourceId) : '';
        return { page: pdf, total: number(snapshot.pageCount), pages: pdfSurface.navigation.pages.selected(), region, image: image || undefined };
      },
      revision: () => document?.revision ?? -1,
      preview: async (source, filter, signal) => {
        const result = await get({ view: 'scan-preview', page: source.page, region: source.region, image: source.image, filter }, signal);
        if (result.document.revision !== document?.revision || result.document.mode !== 'edit') {
          throw new Error(local(['PDF 已修改，请重新预览校正', 'The PDF changed. Preview the correction again.']));
        }
        return result.content as ScanPreview;
      },
      prepare: async (source, filter, signal) =>
        (await get({ view: 'scan-prepare', page: source.page, region: source.region, image: source.image, filter }, signal)).content as ScanPrepared,
      apply: async (commands, revision) => {
        const state = await app.api<View>('document.status', scope);
        if (revision !== state.revision || revision !== document?.revision || state.mode !== 'edit') {
          throw new Error(local(['PDF 已修改，请重新预览或应用校正', 'The PDF changed. Preview or apply the correction again.']));
        }
        await applyCommand({ edit: { operation: 'batch', edits: commands } });
      },
      pageOutput:pdfSurface.output.images,
      export: async (pageNumbers, imageGrouping, template, signal) =>
        (await get({ view: 'scan-export', pageNumbers, mode:'original', imageGrouping, template }, signal)).content as ScanExport,
    });
    if (pdfOcrVisible) pdfOcr ??= editorUI.get('pdf').createPdfOcrPanel(app, {
      selectRegion:()=>pdfReader?.selectOcrRegion((page,[x,y,right,top])=>{
        pdfTarget={page,selectedArea:true,box:{x,y,width:right-x,height:top-y}};
        pdfOcr?.update();
        syncRibbon();
      }),
      selection: () => {
        const bounds = pdfTarget.selectedArea ? pdfTarget.box : undefined;
        const region: PdfOcrBox | undefined = bounds ? [bounds.x, bounds.y, bounds.x+bounds.width, bounds.y+bounds.height] : undefined;
        return { page:region ? pdfTarget.page : pdf,total:number(snapshot.pageCount),region,name:document?.name };
      },
      revision: () => document?.revision ?? -1,
      languages: async signal => (await get({ view: 'ocr-languages' }, signal)).content as { available: boolean; languages: string[] },
      recognize: async (page, languages, signal, region, preprocess) =>
        (await get({ view: 'ocr', page, languages, preprocess, ...(region ? { region } : {}) }, signal)).content as PdfOcrResult,
      drop:async (page,candidateId,lineId,revision,signal)=>{
        const result=await get({view:'ocr-drop-candidate',page,candidateId,lineId},signal);
        if(revision!==result.document.revision || revision!==document?.revision)
          throw new Error(local(['PDF 已修改，请重新识别。','The PDF changed. Run recognition again.']));
        return result.content as {candidateId?:string;total:number};
      },
      locate: (page,bounds,lowConfidence,overlaps) => pdfReader?.showOcrRegion(page,bounds,lowConfidence,overlaps),
      clearRegion:()=>pdfReader?.clearOcrRegion(),
      preview:async (item,revision,editable,signal)=>{
        const edit=editable ? await pdfSurface.content.prepareOcr({pages:[item]},revision,signal)
          : {operation:'writeOcrTextLayer',pages:[item]};
        const result=await get({view:'ocr-write-preview',page:item.pageNumber,edit},signal);
        if(revision!==result.document.revision||revision!==document?.revision)throw new Error(local(['请重新识别。','Run recognition again.']));
        return text(result.content.image);
      },
      write: async (pages, revision, editable, signal) => {
        if (editable) {
          await applyCommand({ edit: await pdfSurface.content.prepareOcr({ pages }, revision, signal) });
          return;
        }
        const state = await app.api<View>('document.status', scope);
        signal.throwIfAborted();
        if (revision !== state.revision || revision !== document?.revision) {
          throw new Error(local(['PDF 已修改，请重新识别', 'The PDF changed. Run recognition again.']));
        }
        await applyCommand({ edit: { operation: 'writeOcrTextLayer', pages } });
      },
    });
    if (!show('properties')) toggle('properties');
    else renderInspector();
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

  function choosePdfComparison(): void {
    let reference: View | undefined;
    openPathPicker(app, {
      kind: 'file', title: local(['选择对照 PDF', 'Choose PDF to compare']), workspace: scope.workspace, accept: app.tr('confirm'),
      confirm: async ([path]) => {
        if (!/\.pdf$/iu.test(path)) throw new Error(local(['请选择 PDF 文档', 'Choose a PDF document']));
        reference = await app.api<View>('document.open', { ...scope, path, editor: Boolean(tab.localFile) });
        if (reference.format !== 'pdf') throw new Error(local(['请选择 PDF 文档', 'Choose a PDF document']));
      },
      accepted: () => {
        if (!reference || disposed) return;
        const referenceId = reference.id;
        pdfComparison?.dispose();
        pdfComparison = editorUI.get('pdf').openPdfComparison(app, pdf, async (leftPage, rightPage, signal, align, pairIndex) => {
          const result = await get({ view: 'compare-pdf', referenceId, leftPage, rightPage, align, pairIndex }, signal);
          return result.content as PdfComparison;
        });
      },
    });
  }

  async function togglePdfReviewVisibility():Promise<void> {
    await pdfReader?.commitTextEdit();
    await pendingMutation;
    if (inspector.querySelector('.pdf-review-list button:focus')) documentRoot.focus({preventScroll:true});
    const prior=hidePdfReview;
    pdfRestoreLocation=pdfReader?.location();
    selectedPdfAnnotations.clear();
    pdfTarget={page:pdf};
    hidePdfReview=!prior;
    try { await load() }
    catch(error) { hidePdfReview=prior;throw error }
  }
  function showReviewAnnotation(annotation: Fields): void {
    const page = number(annotation.pageNumber);
    if (!page) return;
    pdfTarget = { page, annotation };
    const byRef = new Map(list(snapshot.annotationIndex).map(item => [text(item.ref), item]));
    const visited = new Set<string>();
    let replyTo = text(annotation.inReplyToRef);
    while (replyTo && !visited.has(replyTo)) {
      visited.add(replyTo);
      const parent = byRef.get(replyTo);
      if (!parent) break;
      pdfExpandedThreads.add(text(parent.id));
      replyTo = text(parent.inReplyToRef);
    }
    if(hidePdfReview && !['Redact','Widget','Link'].includes(text(annotation.subtype))) pdfReader?.jump(page);
    else pdfReader?.showAnnotation(annotation);
    syncRibbon();
  }

  async function downloadDocumentResource(resource: string, filename: string): Promise<void> {
    const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource }, request?.signal);
    const bytes = decodeBase64(asset.base64);
    downloadFile(new Blob([bytes], { type: asset.mime }), filename);
  }

  // Position in viewport pixels so zoom and horizontal scrolling do not hide the four actions.
  function placePictureTools(frame: HTMLElement) {
    const box = frame.getBoundingClientRect(), viewport = documentRoot.getBoundingClientRect();
    const left = viewport.left + 5, right = viewport.left + documentRoot.clientWidth - 5;
    const top = viewport.top + 5, bottom = viewport.top + documentRoot.clientHeight - 5;
    const onLeft = box.right + 31 > right && box.left - 31 >= left;
    const x = onLeft ? box.left - 31 : Math.max(left, Math.min(box.right + 9, right - 22));
    const y = Math.min(bottom - 100, Math.max(top,box.top - 14));
    frame.toggleAttribute('data-tools-left', onLeft);
    frame.toggleAttribute('data-tools-outside', box.bottom < top || box.top > bottom || box.right < left || box.left > right);
    frame.style.setProperty('--word-tool-x', (x - box.left) + 'px');
    frame.style.setProperty('--word-tool-y', (y - box.top + 14) + 'px');
  }
  function refreshPictureTools() {
    if (document?.format !== 'docx' || !wordTarget.picture) return;
    const frame = documentRoot.querySelector<HTMLElement>('[data-word-picture][data-selected]');
    if (frame) placePictureTools(frame);
  }
  documentRoot.addEventListener('scroll',refreshPictureTools,{signal:viewEvents.signal,passive:true});
  const pictureViewport = new ResizeObserver(() => {
    refreshPictureTools();
    if (document?.format === 'docx') grouping?.showOutline();
  });
  pictureViewport.observe(documentRoot);
  viewEvents.signal.addEventListener('abort',()=>pictureViewport.disconnect(),{once:true});
  async function findText(value: string, backwards = false): Promise<void> {
    const query = value.trim();
    if (!query || !document) return;
    if (document.format === 'pdf') return pdfSurface.find.step(query, backwards ? -1 : 1);
    if (document.format === 'pptx') return deckEditor.search.next(query, backwards);
    if (document.format === 'xlsx') return workbookSurface.search.next(query,backwards);
    if (document.format === 'docx') wordSearch.next(query);
  }
  async function printWordDocument(merged?: Fields, mode: 'preview' | 'print' | 'pdf' | 'images' | 'manual' | 'quick' = 'preview'): Promise<void> {
    const directPrint = mode === 'print' || mode === 'manual' || mode === 'quick';
    if (printPreviews.visible) return;
    commitInput();
    await pendingMutation;
    if (disposed || document?.format !== 'docx' || printPreviews.visible) return;
    const item = document;
    const word = obj(merged?.word ?? snapshot.word);
    const settings = obj(word.settings);
    const flags = obj(settings.flags);
    const reverseFold = flags.bookFoldRevPrinting === true;
    if (!merged) wordPrefix?.resume('print');
    const useVisiblePages = !merged && !foldedPaperHeadings.size && wordPapers.length;
    const stream = useVisiblePages ? wordWindow : undefined;
    const currentMode = wordReview.projection;
    const pages = useVisiblePages ? wordPapers : renderWordPapers(word, documentRoot, currentMode === 'markup', true);
    const hasRevisions = list(word.revisions).length > 0;
    const selection = !merged && wordEditable() ? currentWordRange() : undefined;
    const selectedWord = selection && editorUI.get('docx').wordPrintSelection(word,selection);
    const focus = selection && wordSurface.focusElement();
    const caretPage = focus?.checkVisibility() && focus.getBoundingClientRect().bottom > documentRoot.getBoundingClientRect().top
      && focus.getBoundingClientRect().top < documentRoot.getBoundingClientRect().bottom
      ? Number(focus.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) : undefined;
    const output = <T>(view: 'word-print-pdf'|'word-print-images', base64: string, plan: unknown, signal: AbortSignal) =>
      editorUI.get('docx').finishWordPrint(item, signal, () => app.api<View>('document.status', scope, signal),
        revision => app.api<{content:T}>('document.preview', {...scope, view, revision, base64, plan}, signal));
    const printReports = wordReports.print(item.revision, !!merged);
    const dialog = editorUI.get('docx').openWordPrintPreview(app, {
      directPrint, quickPrint:mode==='quick', selectionAvailable:Boolean(selectedWord), sectionIds:list(word.sections).map(s=>text(s.id)),
      fieldsAvailable:!merged && !hasRevisions && list(word.fields).some(f=>!f.locked),
      bookmarks:list(word.bookmarks), exportPdf: mode === 'pdf', exportImages: mode === 'images', manualDuplex: mode === 'manual',
      ...(mode==='pdf'?{pdfSource:{core:obj(obj(obj(snapshot.wordPackage).properties).core),
        styles:list(word.styles),blocks:list(word.blocks),bookmarks:list(word.bookmarks)}}:{}),
      name: item.name, current: merged ? 1 : caretPage || wordPage, hasRevisions, hasComments: list(word.comments).length > 0,
      markup: currentMode === 'markup', fonts: wordTypography?.faces ?? [],
      layout: reverseFold || flags.bookFoldPrinting === true ? 'booklet' : flags.printTwoOnOne === true ? 'two' : 'single',
      binding: reverseFold ? 'right' : 'left',
      pagesPerBooklet: number(obj(settings.values).bookFoldPrintingSheets),
      finalize: async (base64, plan, signal) => {
        const result = await output<{base64:string}>('word-print-pdf', base64, plan, signal);
        return result.content.base64;
      },
      images: async (base64, plan, signal) => {
        const result = await output<{images:import('@mokrew/document/ui/office-print').PrintedImage[]}>('word-print-images', base64, plan, signal);
        return result.content.images;
      },
      read: async (markup, signal, output) => {
        const mode = markup ? 'markup' : 'final';
        const same=merged || mode===currentMode || !hasRevisions;
        const publish = printReports.begin(signal,
          same && !output.selection && !output.updateFields && !output.includeHidden, !!output.paper);
        if (same && !output.paper && !output.includeHidden && !output.selection && !output.updateFields &&
          !(wordEditable()&&documentRoot.querySelector('[data-word-hidden-run]'))) {
          publish(pages,stream?.roots()??pages,documentRoot);
          if (stream) return { ...stream.printSource(signal), comments: list(word.comments) };
          await pictures.ready();
          signal.throwIfAborted();
          return { pages, comments: list(word.comments) };
        }
        stream?.preserveFonts(signal);
        const projection = output.updateFields ? await get({view:'word-field-layout',viewId:printReports.viewId,command:{kind:'word.refreshFields',
          pagination:editorUI.get('docx').wordFieldPagination(pages,list(word.sections))}},signal) : same?undefined:
          await get({view:'workbench',reviewMode:mode}, signal);
        if (projection && projection.document.revision !== item.revision || document?.revision!==item.revision) {
          throw new Error(local(['文档已变更，请重新打开打印预览', 'The document changed. Reopen print preview.']));
        }
        signal.throwIfAborted();
        const projectedWord:Fields={...(output.selection?selectedWord:projection?obj(projection.content.word):word),
          includeHiddenText:output.includeHidden};
        const measuring = element('div', 'document-body office-print-measure');
        measuring.style.width = '1640px';
        measuring.setAttribute('aria-hidden', 'true');
        host.append(measuring);
        try {
          const projectedPages = renderWordPapers(editorUI.get('docx').wordPrintPaper(projectedWord, output.paper), measuring, markup, true);
          measuring.append(...projectedPages);
          await pictures.ready();
          signal.throwIfAborted();
          editorUI.get('docx').wordReadingOrder(projectedPages, id + '-print', local);
          publish(projectedPages,projectedPages,measuring);
          return { pages: projectedPages, comments: list(projectedWord.comments) };
        } finally { measuring.remove() }
      },
    });
    // The dialog's close event is queued. A new paper gesture can already
    // be selecting text by the time it runs. Never replace that gesture
    // (or a newer preview) with the pre-print range.
    const returnToPaper = new AbortController();
    const signal = AbortSignal.any([viewEvents.signal, returnToPaper.signal]);
    const supersede = () => { if (!dialog.open) returnToPaper.abort() };
    for (const type of ['pointerdown', 'keydown', 'beforeinput'] as const) {
      window.addEventListener(type, supersede, { capture:true, signal });
    }
    printPreviews.own(dialog, { close(current) {
      if (current) printReports.clear();
      const restore = !signal.aborted && current;
      returnToPaper.abort();
      if (restore && !disposed && selection && item.revision===document?.revision && wordEditable()) {
        documentRoot.focus({preventScroll:true});
        placeWordRange?.(selection,false);
      }
    } });
  }

  async function printDocument(impose=false): Promise<void> {
    if (!document) return;
    if (document.format === 'docx') return printWordDocument();
    if (document.format === 'xlsx') return printSpreadsheet();
    if (document.format === 'pptx') {
      if (printPreviews.visible) return;
      commitInput();
      await pendingMutation;
      if (disposed || document?.format !== 'pptx' || printPreviews.visible) return;
      if (documentRoot.dataset.slideFontsPending !== undefined ||
          Number(documentRoot.dataset.currentDocumentRevision ?? -1) > document.revision ||
          document.astRevision !== undefined && document.astRevision !== snapshot.revision) {
        retrySlidePreview();
        throw new Error(local(['正在更新字体和页面，请稍后再打印', 'Slide layout is updating. Try printing again shortly.']));
      }
      printPreviews.own(deckEditor.printPreview(document));
      return;
    }
    if (document.format !== 'pdf' || !pdfReader || printPreviews.visible) return;
    if (obj(snapshot.pdfAccess).print === false) {
      app.alert(local(['当前 PDF 权限不允许打印。', 'The current PDF permissions restrict printing.']));
      return;
    }
    const documentId=document.id;
    if(document.mode==='edit'){
      await pdfReader.commitTextEdit();
      await pendingMutation;
      if(disposed || document?.id!==documentId || !pdfReader || printPreviews.visible)return;
    }
    const reader = pdfReader;
    const name = document.name;
    const selected=pdfSurface.navigation.pages.selected();
    await editorUI.get('pdf').openPdfPrintLayout(app, printPreviews, name, snapshot,
      (page, comments, signal, forms, area) => reader.image(page, true, signal, comments, forms, area),
      { key: document.id, tab, impose, selectedPages: selected.length ? selected : [reader.location().page] });
  }

  async function printSpreadsheet(action: SheetPrintAction = { kind: 'preview' }) {
    if (disposed || document?.format !== 'xlsx' || printPreviews.visible) return;
    commitInput();
    await pendingMutation;
    if (disposed || document?.format !== 'xlsx' || printPreviews.visible) return;
    const { id, name, revision } = document;
    const grid = sheetView;
    await editorUI.get('xlsx').printWorkbook({
      app, previews: printPreviews, signal: viewEvents.signal, name, revision,
      sheets: sheets(), index: sheet, target: sheetTarget, resource: pictureUrl,
      read: get,
      valid: () => !disposed && document?.id === id && document.revision === revision,
      focus() { if (!disposed && sheetView === grid) grid?.focus() },
      locate(sheetId, cell) { if (!disposed && sheetView === grid) grid?.locate(sheetId, cell) },
    }, action);
  }

  function paintSheetPeerStatus(state: View): void {
    const peer=state.peerChanges;
    const stale = remoteRevision > state.revision && sheetView?.hasDraft();
    const label=stale ? local(['工作簿已更新，复制草稿后按 Esc 刷新','Workbook changed. Copy your draft and press Esc to refresh'])
      : peer?.saved ? local(['另一会话已保存更新','Another session saved updates'])
      : peer?.drafts ? local(['其他会话有未保存的修改','Other sessions have unsaved edits']) + ' (' + peer.drafts + ')' : '';
    const details=local(['查看文件版本','View file versions']);
    sheetPeerStatus.hidden=!label;
    if (!label) return;
    sheetPeerStatus.textContent=label;
    sheetPeerStatus.setAttribute('aria-label',label+' · '+details);
    sheetPeerStatus.title=label+' · '+details;
    sheetPeerStatus.dataset.peerState=stale ? 'conflict' : peer?.saved ? 'saved' : 'draft';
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
  function paintPdfCopyVerification():void {
    const known=document?.format==='pdf' && !document.dirty && editorUI.get('pdf').pdfRedactedCopyProof(app,document.name);
    verifyPdfCopy.hidden=pdfCopyVerification.hidden=!known;
    if (!known) return;
    const state=copyVerification?.revision===document?.revision ? copyVerification?.state ?? 'pending' : 'pending';
    pdfCopyVerification.dataset.pdfCopyVerification=state;
    pdfCopyVerification.title=local(['重开后逐页核对实际渲染、可检索和复制的文字、OCR、隐藏图层、图像和路径。','Checks rendered pages, searchable and copyable text, OCR, hidden layers, images and paths after reopening.']);
    pdfCopyVerification.textContent=state==='verified' ? local(['已核验实际副本','Reopened copy verified'])
      : state==='partial' ? local(['有范围未通过内容核验','Some regions failed content verification'])
      : state==='mismatch' ? local(['当前文件与导出的副本不一致','This file differs from the exported copy'])
        : local(['待核验','Verification pending']);
  }
  async function checkPdfRedactedCopy():Promise<void> {
    const state=document;
    const known=state && editorUI.get('pdf').pdfRedactedCopyProof(app,state.name);
    if (!state || !known || state.dirty) return;
    verifyPdfCopy.disabled=true;
    try {
      const {content,document:loaded}=await get({view:'redacted-copy-verification',digest:known.digest,checks:known.checks},request?.signal);
      if (state.id!==loaded.id || state.id!==document?.id || state.revision!==loaded.revision || state.revision!==document.revision) return;
      const matches=content.matches===true && content.revisions===1 && content.pages===known.pageCount && content.pendingMarks===known.pendingMarks;
      copyVerification={revision:state.revision,state:matches ? content.contentMatches===true ? 'verified':'partial' : 'mismatch'};
      paintPdfCopyVerification();
    } catch (error) {
      if (document?.id===state.id && document.revision===state.revision && !request?.signal.aborted) {
        copyVerification={revision:state.revision,state:'partial'};
        paintPdfCopyVerification();
      }
      throw error;
    } finally { verifyPdfCopy.disabled=false }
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
    const pageOrderOnly = snapshot.pdfLegacyPageReorderOnly === true;
    if (mode.dataset.selected !== String(editable) || mode.dataset.pageOrderOnly !== String(pageOrderOnly)) {
      mode.dataset.selected = String(editable);
      mode.dataset.pageOrderOnly = String(pageOrderOnly);
      mode.setAttribute('aria-pressed', String(editable));
      const sortPages = local(['页面排序', 'Reorder pages']);
      updateIconButton(mode, !editable && pageOrderOnly ? sortPages : app.tr(editable ? 'read' : 'edit'),
        pageOrderOnly ? 'list-ordered' : editable ? 'pencil-line' : 'eye');
      mode.dataset.hint = !editable && pageOrderOnly ? sortPages : app.tr(editable ? 'switchToRead' : 'switchToEdit');
    }
    if (document.format !== 'pptx') app.markTabDirty(tab, document.dirty || document.format==='pdf' && pdfDraftDirty);
    const word = document.format === 'docx';
    wordPageStatus.hidden = wordCountStatus.hidden = !word;
    wordStatus?.refresh();
    paintWordSaveStatus();
    const unsaved = local(['未保存', 'Unsaved']);
    sheetDirtyStatus.hidden = document.format !== 'xlsx' || !document.dirty;
    sheetDirtyStatus.textContent = unsaved;
    slideDirtyStatus.hidden = document.format !== 'pptx' || !document.dirty;
    slideDirtyStatus.textContent = unsaved;
    syncSlideActivity();
    deckEditor?.syncSummary();
    syncSlideDraftStatus();
    pdfPageStatus.hidden = pdfZoomDown.hidden = pdfZoomUp.hidden = pdfSlider.hidden = pdfZoomStatus.hidden = document.format !== 'pdf';
    if (document.format!=='pdf') pdfReadingQuality.hidden=true;
    refreshPdfSaveStatus();
    pdfSurface?.tools.syncStatus();
    paintSheetPeerStatus(document);
    sheetStatusTools.hidden = document.format !== 'xlsx';
    wordEditing?.proofing.sync();
    const access = document.format === 'pdf' ? obj(snapshot.pdfAccess) : {};
    const signedPdf = document.format === 'pdf' && snapshot.pdfReadOnly === 'signed';
    mode.disabled = signedPdf || document.format === 'pdf' && obj(snapshot.metadata).encrypted === true && snapshot.pdfWritableProtected !== true && !pageOrderOnly;
    if (signedPdf) mode.title = local([
      '已签名 PDF 以只读方式打开。修改正文可能超出签名允许的范围，请在“数字签名”中查看签署权限和覆盖的修订。',
      'This signed PDF opens read-only. Editing its content could exceed the permitted changes. See Digital signatures for permissions and signed revisions.',
    ]);
    else if (pageOrderOnly) mode.title = local(['此加密 PDF 允许重新排列页面', 'This protected PDF allows page reordering']);
    else if (snapshot.pdfCertifiedFill) mode.title = local(['认证签名仅支持填写已核验的复选框，保存时追加修订','Verified checkboxes only. Save appends a revision.']);
    else if (snapshot.pdfCertifiedAnnotationsOnly === true) mode.title = local(['认证签名仅允许编辑批注', 'The certification permits annotation editing']);
    else if (document.format==='pdf' && mode.disabled) mode.title=local(['当前 PDF 凭据未授权编辑。','The current PDF credentials do not permit editing.']);
    else mode.removeAttribute('title');
    if (document.format==='pdf') {
      mode.toggleAttribute('data-explain-disabled',mode.disabled && Boolean(mode.title));
      if (mode.disabled && mode.title) {
        mode.dataset.hint=mode.title;
        mode.setAttribute('aria-description',mode.title);
      } else mode.removeAttribute('aria-description');
    }
    pdfPrintButton.disabled = access.print === false;
    pdfSurface?.find.editable(editable && snapshot.pdfLegacyPageReorderOnly!==true && access.modify!==false && access.copy!==false);
    pdfCompareButton.disabled = access.copy === false;
    paintPdfCopyVerification();
    reading.hidden = editable;
    ribbon.hidden = !editable;
    deckEditor?.system.sync();
    workspace.dataset.editable = String(editable);
    host.dataset.officeFormat = document.format;
    if (document.format === 'pptx') deckEditor.views.mode(editable, snapshot);
    else if (!editable) {
      const extra = document.format === 'docx' ? [wordNavigation, wordWebLayout, wordOutlineLayout, wordTone, wordPairButton, wordPrintButton, wordCompareButton, ...(list(obj(snapshot.word).comments).length ? [wordCommentsButton] : []),
        ...(list(obj(snapshot.word).revisions).length || list(obj(snapshot.word).comments).length ? [wordReview.modeButton()] : [])] : document.format === 'xlsx'
        ? [sheetFind, ...(workbookSurface.review.hasAnnotations() ? [sheetAnnotations] : []),
          ...(obj(snapshot.workbook).revisionHistory ? [sheetRevisionHistory] : [])] : document.format === 'pdf'
        ? [pdfEditContent,...pdfSurface.navigation.controls('thumbnails'),...pdfSurface.navigation.controls('bookmarks'), pdfPrintButton,
          ...(pdfSurface.output.production.hasProcessScreen() ? [pdfProcessScreen] : []), pdfCompareButton, pdfProtectionButton, ...(signedPdf ? [pdfCleanupImpact] : []),
          ...pdfSurface.navigation.controls('attachments'),
          ...(list(snapshot.annotationIndex).some(annotation => annotation.specialized) ? [pdfMediaButton] : []),
          ...pdfSurface.navigation.controls('layers')] : [];
      reading.replaceChildren(findField, ...extra, pageTools);
    }
    else reading.replaceChildren();
    syncDisplay();
  }

  function isWordPageField(field: Fields): boolean {
    return /^(?:PAGE|PAGEREF|NUMPAGES|SECTION|SECTIONPAGES)(?:\s|$)/iu.test(text(field.instruction));
  }

  async function settleDocumentWordFields(command: Fields): Promise<Fields> {
    commitInput();
    await pendingMutation;
    if (!document || !wordEditable()) throw new Error(local(['请在编辑模式更新 Word 域', 'Update Word fields in editing mode']));
    const word = obj(snapshot.word);
    const fieldIds = Array.isArray(command.fieldIds) ? new Set(command.fieldIds) : undefined;
    const affectedFields = list(word.fields).filter(field => isWordPageField(field) && (!fieldIds || fieldIds.has(field.id)));
    if (command.kind === 'word.refreshFields' && !affectedFields.length) return command;
    const rebuild = command.kind === 'word.insertHeadingContents' || command.kind === 'word.refreshReferencedContents'
      || command.kind === 'word.updateHeadingContents' && command.scope === 'all';
    const contentsRows = new Set(list(word.contentsTables).filter(table => table.id === command.tableId)
      .flatMap(table => Array.isArray(table.paragraphIds) ? table.paragraphIds.map(text) : []));
    const revision = document.revision;
    const measure = (value: Fields) => {
      const surface = element('div', 'document-body office-print-measure');
      surface.style.width = '1640px';
      surface.setAttribute('aria-hidden', 'true');
      host.append(surface);
      try {
        const pages = renderWordPapers(value, surface, wordReview.mode === 'markup', true, true);
        return editorUI.get('docx').wordFieldPagination(pages, list(value.sections));
      } finally { surface.remove() }
    };
    const initial = measure(word);
    let failure: WordPaginationReport | undefined;
    const result = await editorUI.get('docx').settleWordPagination(command, initial, rebuild ? contentsRows : new Set(),
      rebuild ? [] : affectedFields.map(field => text(field.id)), async candidate => {
        const reply = await get({ view: 'word-field-layout', viewId:wordReports.viewId,command: candidate });
        if (disposed || reply.document.revision !== revision || document?.revision !== revision || !wordEditable()) {
          throw new Error(local(['文档已更改，请重新更新域', 'The Word document changed. Update its fields again']));
        }
        return measure(obj(reply.content.word));
      }, report => { if (report.status !== 'stable') failure=report });
    if (!result) {
      const pass = failure?.passes.at(-1);
      const rounds = failure?.passes.length;
      // Rebuilding the contents replaces its generated paragraphs. Report
      // the source field, not just the first headings displaced by the loop.
      const sourceIds = rebuild ? list(word.fields)
        .filter(field => contentsRows.has(text(field.paragraphId)) && /^TOC(?:\s|$)/iu.test(text(field.instruction)))
        .map(field => text(field.id)) : [];
      const ids = [...new Set([...sourceIds, text(command.tableId), ...(pass?.fields ?? []),
        ...(pass?.paragraphs ?? [])].filter(Boolean))].slice(0,3).join(', ');
      const cause = failure?.status === 'cycle'
        ? local(['分页出现周期为 ' + failure.cycleLength + ' 的循环', 'Page layout repeated every ' + failure.cycleLength + ' passes'])
        : local(['分页尚未稳定', 'Pagination did not stabilize']);
      const reason = local([cause + '，已试算 ' + rounds + ' 轮，域未保存。',
        cause + ' after ' + rounds + ' passes. Field changes were not saved.']);
      throw Object.assign(new Error(reason + (ids ? ' ' + ids : '')), { code:'docx-pagination-unstable', pagination:failure });
    }
    return result;
  }

  function renderWordPapers(word: Fields, viewport: HTMLElement, markup: boolean, printing = false, deferredImages = false,
    hiddenBlocks?: ReadonlySet<number>, transfer?:WordPageTransfer): HTMLElement[] {
    for (const face of wordTypography?.faces ?? []) window.document.fonts.add(face);
    const pages = editorUI.get('docx').renderWordPages(word, viewport, wordBlocks, {
      markup, printing, deferredImages, hiddenBlocks, transfer, editable: !printing && wordEditable(),
      profile: wordLayoutProfile, picture: pic, pictureUrl,
      reflow: !printing && viewport===documentRoot ? {cache:wordReflowCache,
        view:{viewId:id,editable:wordEditable(),markup,reviewMode:wordReview.projection,wordLayout,wordFieldCodes,wordIndexMarks,deferredImages,showHidden:show('marks'),
          pixelRatio:window.devicePixelRatio,locale:navigator.language,workbenchTheme:window.document.documentElement.dataset.theme,
          fontEpoch:provisionalFontEpoch,fontFiles:wordTypography?.fontKey,fontFamilies:[...(wordTypography?.families??[])]}} : undefined,
    });
    for (const page of pages) addWordPageBackground(page, word);
    return pages;
  }

  function removePaperBreak(target: WordBreakTarget, anchor: HTMLElement): void {
    const revision = document?.revision;
    const word = obj(snapshot.word);
    if (!wordEditable() || word.trackChanges === true || obj(obj(word.settings).documentProtection).enforcement === true) return;
    const write = (command: Fields) => app.act(async () => {
      await commitInlineWordInput();
      if (document?.revision !== revision || !wordEditable()) return;
      await applyCommand({ command });
    });
    if (!('sectionId' in target)) {
      const { paragraphId, ordinal, breakType } = target;
      write(ordinal === undefined ? { kind: 'word.setParagraphFormat', paragraphId, paragraphFormat: { pageBreakBefore: false } }
        : { kind: 'word.deleteHardBreak', paragraphId, ordinal, breakType });
      return;
    }
    const sections = list(word.sections);
    const index = sections.findIndex(section => section.id === target.sectionId);
    const following = index >= 0 ? sections[index + 1] : undefined;
    if (!following) return;
    const layout = obj(following.pageLayout);
    const details = number(layout.width) + ' × ' + number(layout.height) + ' pt · ' + (number(obj(layout.columns).count) || 1)
      + local([' 栏', ' columns']);
    const title = local(['删除分节符', 'Delete section break']);
    const modal = element('dialog', 'editor-close-dialog word-break-confirmation');
    modal.setAttribute('aria-label', title);
    const actions = element('div', 'actions');
    actions.append(button(app.tr('cancel'), () => modal.close(), undefined, 'flat-button'),
      button(local(['合并并保留后节版式', 'Merge using the following layout']), () => {
        modal.close();
        write({ kind: 'word.deleteSectionBreak', sectionId: target.sectionId });
      }, undefined, 'primary-button'));
    modal.append(element('header', '', title),
      element('p', '', local(['合并此分节符两侧的内容，采用后节的页面设置。', 'Merge the sections on both sides using the following section’s layout.'])),
      element('p', '', details), actions);
    host.append(modal);
    const signal = request?.signal;
    const dispose = () => { if (modal.open) modal.close() };
    signal?.addEventListener('abort', dispose, { once: true });
    modal.addEventListener('close', () => {
      signal?.removeEventListener('abort', dispose);
      modal.remove();
      anchor.focus({ preventScroll: true });
    }, { once: true });
    modal.showModal();
  }

  function addWordPageBackground(page: HTMLElement, word: Fields): void {
    const background = obj(word.pageBackgroundImage);
    const resource = text(background.resourceId);
    if (!resource) return;
    const surface = background.tile === true ? element('span') : pic(resource);
    surface.classList.add('word-page-background-image');
    surface.setAttribute('aria-hidden', 'true');
    if (surface instanceof HTMLImageElement) surface.alt = '';
    else void pictureUrl(resource).then(url => {
      surface.style.backgroundImage = 'url(' + JSON.stringify(url) + ')';
    }).catch(() => {});
    page.prepend(surface);
  }

  function renderWordFlow(word: Fields, mode: 'web' | 'outline'): HTMLElement {
    const page = element('article', 'office-page word-flow');
    page.dataset.wordLayout = mode;
    const background = color(word.pageBackground);
    if (background) page.style.backgroundColor = background;
    addWordPageBackground(page, word);
    const render: WordRender = { word, markup: wordReview.mode === 'markup', printing: false, deferredImages: false, webLayout: mode === 'web',
      floats: new Map(), textBoxFlows: editorUI.get('docx').wordTextBoxFlows(list(word.blocks)) };
    const blocks = list(word.blocks).flatMap(block => block.type === 'alt-chunk' && list(block.blocks).length
      ? list(block.blocks).map(child => ({ ...child, wordAltChunkPath: block.partPath })) : [block]);
    if (mode === 'outline') for (const block of blocks) {
      const id = text(block.id);
      if (!id || seededCollapse.has(id) || typeof block.outlineLevel !== 'number') continue;
      seededCollapse.add(id);
      if (obj(block.paragraphFormat).collapsed === true) collapsedHeadings.add(id);
    }
    const painted = wordBlocks(blocks, render);
    const initials = editorUI.get('docx').paintWordDropCaps(painted);
    const lines = painted.filter(line => !initials.has(line));
    page.append(mode === 'outline' ? editorUI.get('docx').wordOutlineFlow(lines,collapsedHeadings,document?.mode==='edit'?{
      label:level=>local(['选中第 '+level+' 级章节','Select level '+level+' chapter']),
      select:(id,body)=>{
        const last=Array.from(body.querySelectorAll<HTMLElement>('p[data-paragraph]')).at(-1);
        const end=last?.dataset.paragraph??id;
        // Keep the focus on the heading so move and level commands still
        // operate on this chapter when its last paragraph is body text.
        placeWordRange?.({start:{paragraphId:id,offset:0},end:{paragraphId:end,offset:text(wordNodes.get(end)?.text).length},backward:true},true);
        flushWordRibbon();
      },
    }:undefined) : fragmentOf(lines));
    if (document?.mode==='edit') {
      page.dataset.documentPage='1';
      if (mode==='outline') outlineTools.paint(page);
    }
    for (const type of ['footnote', 'endnote'] as const) {
      const notes = new Map(list(word[type + 's']).map(note => [text(note.id), note]));
      const registered = new Map<string, number>();
      const collection = element('section', 'word-flow-notes');
      collection.setAttribute('aria-label', local(type === 'footnote' ? ['脚注', 'Footnotes'] : ['尾注', 'Endnotes']));
      for (const reference of page.querySelectorAll<HTMLAnchorElement>(`[data-word-note-ref^="${type}:"]`)) {
        const key = reference.dataset.wordNoteRef!;
        const note = notes.get(key.slice(type.length + 1));
        if (!note) continue;
        let index = registered.get(key);
        if (index === undefined) {
          index = registered.size + 1;
          registered.set(key, index);
          const entry = element('div', 'word-note-entry');
          const backlink = element('a', 'word-note-back', String(index));
          backlink.dataset.wordNoteBack = key;
          const contents = element('div', 'word-note-content');
          contents.append(...wordBlocks(list(note.blocks), render, true));
          if (!contents.childNodes.length) contents.append(element('p', '', text(note.text)));
          entry.append(backlink, contents);
          collection.append(entry);
        }
        reference.textContent = String(index);
        reference.setAttribute('href', '#');
      }
      if (collection.childNodes.length) page.append(collection);
    }
    return page;
  }

  function fragmentOf(nodes: HTMLElement[]): DocumentFragment {
    const fragment = window.document.createDocumentFragment();
    fragment.append(...nodes);
    return fragment;
  }

  function mountWordPaperControls(paragraph: HTMLElement, runs: Fields[]): void {
    let current: HTMLElement | undefined;
    for (const part of [...paragraph.children] as HTMLElement[]) {
      const id = part.dataset.wordControlRun;
      if (!id) { current = undefined; continue }
      const control = list(obj(snapshot.word).contentControls).find(item => item.contentControlId === id);
      if (!control) { current = undefined; continue }
      if (current?.dataset.wordControlId !== id) {
        current = element('span', 'word-paper-control');
        current.dataset.wordControlId = id;
        current.dataset.wordContentControl = text(control.type);
        paragraph.insertBefore(current, part);
        const label = text(control.title) || text(control.type);
        if (wordDesignMode && wordEditable()) current.dataset.wordControlDesign = label;
        if (document?.mode === 'edit' && wordReview.mode === 'markup' && !wordMailMerge?.previewing && (editorUI.get('docx').isWordFillControl(control)||editorUI.get('docx').isFormatOnlyControl(control))) {
          if (editorUI.get('docx').isFormatOnlyControl(control)) current.setAttribute('aria-readonly','true');
          else current.dataset.wordFillControl = id;
          current.dataset.wordFocusedControlLabel = label;
          const textControl = ['text', 'plain-text', 'rich-text'].includes(text(control.type));
          if (!textControl || !wordEditable()) current.tabIndex = 0;
          current.setAttribute('aria-label', label);
          if (textControl) {
            const owner = 'word:control:' + id;
            const contents = runs.filter(run => obj(run.contentControl).id === id).map(({ contentControl: _, ...run }) => run);
            const nativeText = contents.map(run => text(run.text)).join('');
            current.dataset.paragraph = owner;
            current.dataset.wordPaperText = '';
            current.dataset.wordTextControl = '';
            current.setAttribute('role', 'textbox');
            current.setAttribute('aria-multiline', String(control.multiline === true || control.type === 'rich-text'));
            current.spellcheck = false;
            if (wordFormsProtected()) current.contentEditable = 'true';
            wordNodes.set(owner, { id: owner, type: 'paragraph', text: nativeText, runs: contents,
              wordPlainTextControl: control.type !== 'rich-text' });
            wordControlParagraphs.set(owner, control);
          } else {
            const anchor = current;
            anchor.contentEditable = 'false';
            anchor.setAttribute('role', control.type === 'checkbox' ? 'checkbox' : 'button');
            if (control.type === 'checkbox') anchor.setAttribute('aria-checked', String(control.checked === true));
            const activate = (event: Event) => {
              event.preventDefault();
              event.stopPropagation();
              editorUI.get('docx').activateWordPaperControl(wordView, anchor, control);
            };
            anchor.addEventListener('click', activate);
            anchor.addEventListener('keydown', event => {
              if (!event.isComposing && !event.repeat && (event.key === 'Enter' || event.key === ' ')) activate(event);
            });
          }
        } else if (!editorUI.get('docx').isWordFillControl(control)) {
          current.contentEditable = 'false';
          current.title = local(['此内容控件已锁定', 'This content control is locked']);
        }
      }
      current.append(part);
    }
  }

  function wordAnchorParagraphAt(x: number, y: number): HTMLElement | undefined {
    return editorUI.get('docx').wordAnchorParagraphAt(documentRoot, wordNodes, x, y);
  }

  function closeWordPictureCrop(refresh = true): void {
    if (!pictureCrop) return;
    pictureCrop.editor.close();
    pictureCrop = undefined;
    if (refresh) scheduleRibbon();
  }

  function startWordPictureCrop(drawingId: string, ratio?:number): void {
    if (document?.format !== 'docx' || !wordEditable() || obj(snapshot.word).trackChanges === true
      || obj(obj(obj(snapshot.word).settings).documentProtection).enforcement === true) return;
    const picture = wordPictures.get(drawingId);
    const selector = '[data-word-picture="' + CSS.escape(drawingId) + '"]';
    const frame = documentRoot.querySelector<HTMLElement>(selector + '[data-selected]') ?? documentRoot.querySelector<HTMLElement>(selector);
    if (!picture || !frame) return;
    closeWordPictureCrop(false);
    cancelWordObjectBox();
    const editor = editorUI.get('docx').wordPictureCrop(frame, picture, local, ratio);
    if (!editor) return;
    pictureCrop = { drawingId, frame, editor };
    frame.focus({ preventScroll: true });
    syncRibbon();
    officeRibbon.activate('picture');
  }

  function applyWordPictureCrop(): void {
    if (!pictureCrop) return;
    const { drawingId, editor } = pictureCrop;
    const change = editor.change();
    closeWordPictureCrop();
    if (change) command({ command: { kind: 'word.setImageProperties', drawingId, ...change } });
  }

  let wordBoxTool: AbortController | undefined;
  function toggleWordRectangle(mode:'objects'|'cells') {
    closeWordFormatBar?.();
    wordBoxTool?.abort();
    closeWordPictureCrop(false);
    wordEditing?.painter.set();
    if (wordTableBorderMode) setWordTableBorderMode();
    grouping.toggleBox(mode);
    documentRoot.focus({preventScroll:true});
  }
  function cancelWordObjectBox(): void {
    if (!grouping.boxActive()) return;
    grouping.cancelBox();
    scheduleRibbon();
  }
  function leaveWordTool(event: Event): void {
    if (document?.format !== 'docx' || !(event instanceof CustomEvent)) return;
    const active = event.detail;
    if (active !== ribbon.querySelector<HTMLElement>('[role=tab][aria-selected=true]')?.dataset.officeTab)
      cancelWordObjectBox();
    closeWordFormatBar?.();
    if (active !== 'paragraph-layout') paragraphLayout.leave();
    if (active !== 'insert') wordBoxTool?.abort();
    if (active !== 'picture' && pictureCrop) closeWordPictureCrop();
    if (active !== 'home' && wordEditing.painter.current) wordEditing?.painter.set();
    if (active !== 'table' && active !== 'table-style' && wordTableBorderMode) setWordTableBorderMode();
  }
  function setWordTableBorderMode(mode?: WordTableBorderMode): void {
    clearWordTableBorderTool?.();
    closeWordFormatBar?.();
    if (mode) cancelWordObjectBox();
    wordTableBorderMode = mode;
    if (mode) documentRoot.dataset.wordTableBorderTool = mode;
    else delete documentRoot.dataset.wordTableBorderTool;
    scheduleRibbon();
  }
  const endWordControlPress = (event: Event) => {
    if (!wordControlPress || (event instanceof PointerEvent && event.pointerId!==wordControlPress.pointer)) return;
    const { repaint }=wordControlPress;
    wordControlPress=undefined;
    if (repaint && !disposed) scheduleRibbon();
  };
  for (const name of ['pointerup','pointercancel','blur']) {
    window.addEventListener(name,endWordControlPress,{capture:name!=='blur',signal:viewEvents.signal});
  }
  // A composition commit can repaginate the document and replace the toolbar.
  // Activate the fresh control only after the new caret has been recorded.
  for (const surface of [ribbon, properties]) {
    const control = (event: Event) => document?.format === 'docx' && event.target instanceof Element
      ? event.target.closest<HTMLElement>('.word-font-combo input[aria-label], .word-inspector-number input[aria-label], button[data-word-style-tile], button[aria-label].office-action, button[aria-label].office-group-trigger')
      : null;
    surface.addEventListener('pointerdown', event => {
      if (event.button!==0 || !event.isPrimary || !control(event) || document?.format!=='docx') return;
      if (wordEditing.typing.events.composing) {
        wordEditing.typing.events.prepareHandoff();
        event.preventDefault();
      }
      else wordControlPress={pointer:event.pointerId,revision:document.revision,repaint:!!wordControlPress?.repaint};
    }, { capture: true, signal: viewEvents.signal });
    surface.addEventListener('click', event => {
      const target = control(event);
      if (!target || event.button !== 0 || !wordEditing.typing.events.composing) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      const selector = target.classList.contains('office-group-trigger')
        ? 'button.office-group-trigger[aria-label="' + CSS.escape(target.getAttribute('aria-label') ?? '') + '"]'
        : target.dataset.wordStyleTile
        ? 'button[data-word-style-tile="' + CSS.escape(target.dataset.wordStyleTile) + '"]'
        : target.localName + '[aria-label="' + CSS.escape(target.getAttribute('aria-label') ?? '') + '"]';
      const interaction = wordEditing.typing.interaction;
      const owner = document?.id;
      app.act(async () => {
        if (!await wordEditing.typing.events.finish()) return;
        await pendingMutation;
        if (disposed || document?.id !== owner || interaction !== wordEditing.typing.interaction || !wordEditable()) return;
        flushWordRibbon();
        const next = [...surface.querySelectorAll<HTMLElement>(selector)].find(node => node.getClientRects().length && !node.matches(':disabled'));
        if (next instanceof HTMLInputElement && next.closest('.word-inspector-number')) {
          next.focus({ preventScroll: true });
          next.select();
        } else next?.click();
      });
    }, { capture: true, signal: viewEvents.signal });
  }
  // Mouse commands keep the editor's caret and direction. Keyboard navigation can still focus the ribbon.
  ribbon.addEventListener('mousedown', event => {
    if (document?.format !== 'docx' || event.button !== 0 || wordEditing.typing.events.composing
      || !documentRoot.contains(window.document.activeElement) || !(event.target instanceof Element)) return;
    if (event.target.closest('button') && editorUI.get('docx').wordPaperSelection(documentRoot)) event.preventDefault();
  }, { signal: viewEvents.signal });
  // Tab changes can come from a key, an overflow menu or a contextual command.
  ribbon.addEventListener('word-tab-change', leaveWordTool, { signal: viewEvents.signal });
  ribbon.addEventListener('keydown', event => {
    if (document?.format !== 'docx' || event.key !== 'Escape' || event.defaultPrevented || event.isComposing || !grouping.boxActive()) return;
    event.preventDefault();
    cancelWordObjectBox();
    documentRoot.focus({ preventScroll: true });
  }, { signal: viewEvents.signal });
  function placeWordTextBox(vertical=false,drawing?:Fields): void {
    const mode = drawing ? text(drawing.kind) : vertical?'vertical':'horizontal';
    if (wordBoxTool) {
      const same = !drawing && documentRoot.dataset.wordPlaceTextBox === mode;
      wordBoxTool.abort();
      if (same) return;
    }
    const viewSignal = request?.signal;
    if (!wordEditable() || !viewSignal) return;
    closeWordFormatBar?.();
    closeWordPictureCrop();
    wordEditing?.painter.set();
    app.popups.closeAll();
    cancelWordObjectBox();
    const controller = wordBoxTool = new AbortController();
    controller.signal.addEventListener('abort', () => { wordBoxTool = undefined; }, { once: true });
    editorUI.get('docx').beginWordPlacement({
      root: documentRoot, controller, viewSignal, vertical, drawing, mode,
      label: local, anchorAt: wordAnchorParagraphAt, commit: change => app.act(() => applyCommand(change)),
    });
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
    if (previous?.bodyRange) placeWordRange?.(previous.bodyRange, true);
  }
  function referenceAction(target: Element, separated = false): MenuAction | undefined {
    if (!document || document.mode !== 'edit') return;
    const anchor = document.format === 'docx'
      ? editorUI.get('docx').wordConversationAnchor(target, documentRoot, wordTarget, wordReview.projection)
      : document.format === 'xlsx' ? editorUI.get('xlsx').sheetConversationAnchor(target, sheetTarget)
      : document.format === 'pptx' ? editorUI.get('pptx').slideConversationAnchor(target, deckEditor.focus)
      : editorUI.get('pdf').pdfConversationAnchor(target, pdfTarget, snapshot.pageSizes);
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
    const revealed = anchor.format === 'xlsx' ? editorUI.get('xlsx').revealSheetAnchor(anchor, sheetView)
      : anchor.format === 'pptx' ? editorUI.get('pptx').revealSlideAnchor(anchor, deckEditor.focus)
      : editorUI.get('pdf').revealPdfAnchor(anchor, pdfReader);
    if (!revealed) app.showReferenceExcerpt(value, true);
  }

  async function prepareWordQuickAction(selection: WordQuickSelection): Promise<boolean> {
    await commitInlineWordInput();
    return !disposed && wordEditable() && selection.parts.every(({ paragraph }) =>
      wordNodes.get(text(paragraph?.id))?.text === paragraph?.text);
  }

  function wordQuickTools(selection: WordQuickSelection, reopen = false): OfficeTools {
    return new OfficeTools(app, async native => {
      if (!await prepareWordQuickAction(selection)) return;
      const range = selection.range;
      wordHistorySelection = range;
      try {
        await applyCommand({ command: native }, { word: { before: range, after: range } });
        if (reopen) showWordFormatBar();
      } finally {
        if (wordHistorySelection === range) wordHistorySelection = undefined;
      }
    });
  }

  function selectionPainter(selection: WordQuickSelection,persistent=false) {
    if (obj(obj(obj(snapshot.word).settings).documentProtection).enforcement === true) return;
    const part = selection.parts[0];
    const sample = part?.paragraph && editorUI.get('docx').wordFormatSample(part.paragraph,part.start,part.end);
    if (sample) return () => app.act(async () => {
      if (persistent && wordEditing.painter.current?.persistent && !wordEditing.painter.current.marker) { wordEditing?.painter.set(); return }
      if (await prepareWordQuickAction(selection)) wordEditing.painter.set({ ...sample, persistent });
    });
  }

  function wordQuickFormatToolbar(selected: WordQuickSelection, word: Fields): HTMLElement | undefined {
    const clipboard = wordEditing.clipboard.selection(selected.range);
    const write = (operation: () => Promise<void>) => app.act(async () => {
      closeWordFormatBar?.();
      if (await prepareWordQuickAction(selected)) await operation();
    });
    return editorUI.get('docx').wordSelectionFormatBar(wordQuickTools(selected, true), selected.parts, word, {
      ribbon:tools, typography:wordTypography, previewFont:paperSelection.preview.previewWordFont,
      previewColor:paperSelection.preview.previewWordColor, hold:paperSelection.preview.holdWordColorTarget,
      copy:() => app.act(() => wordEditing.clipboard.copy(selected.plain, selected.html, selected.range)),
      cut:clipboard && (() => write(() => wordEditing.clipboard.cut(clipboard,selected,selected.range))),
      paste:clipboard && (() => write(() => wordEditing.clipboard.paste(editorUI.get('docx').defaultWordPaste(app),undefined,clipboard,selected.range))),
      options:anchor => app.act(() => wordEditing.clipboard.special(anchor,true,selected)),
      available:clipboard && editorUI.get('docx').wordPasteFormats(!wordEditing.clipboard.localPaste(selected.range)).then(value=>value?.any), paint:selectionPainter(selected),
    });
  }

  function showWordFormatBar(event?: MouseEvent): void {
    closeWordFormatBar?.();
    if (document?.format !== 'docx' || wordTarget.cellRange || pictureCrop || wordEditing.painter.current) return;
    const word = obj(snapshot.word);
    const protection = obj(obj(word.settings).documentProtection);
    if (protection.enforcement===true && protection.edit!=='readOnly') return;
    const selected = wordSurface.read('selection', event);
    if (selected && !editorUI.get('docx').wordRangeAllowed(word,selected.parts)) return;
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
      closeWordFormatBar = undefined;
    });
    if (hover.signal.aborted) return;
    closeWordFormatBar = dismiss;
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
    const word=obj(snapshot.word);
    if (word.trackChanges===true || obj(obj(word.settings).documentProtection).enforcement===true) return;
    const cell=editorUI.get('docx').wordCell(target);
    if (!cell || cell.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable!==wordTarget.table.id) return;
    const selection = !wordTarget.cellRange && wordSurface.read();
    if (selection && selection.plain.trim() && selection.parts.length === 1
      && selection.parts[0]?.paragraph?.id === wordTarget.paragraph?.id && editorUI.get('docx').wordRangeAllowed(word, selection.parts)) {
      const textBar = wordQuickFormatToolbar(selection, word);
      if (textBar) {
        textBar.style.position = 'static';
        return textBar;
      }
    }
    const cellRange=wordTarget.cellRange ?? editorUI.get('docx').wordCellRange(cell,cell,true);
    const toolbar=editorUI.get('docx').wordTableSelectionToolbar(tools,{...wordTarget,cellRange},word,previewTableBorder,wordTablePen);
    if (toolbar) toolbar.style.position='static';
    return toolbar;
  }

  function wordContextActions(event: MouseEvent, target: Element): MenuAction[] {
    if (!wordEditable()) return [];
    const activeDrawing = paperSelection.wordFloatingObjectsAt(event.clientX, event.clientY).find(object => object.hasAttribute('data-selected'));
    if (activeDrawing) target = activeDrawing;
    const legacy = target.closest('[data-word-vml-shape]');
    if (legacy) {
      const revision = document?.revision;
      const resize = editorUI.get('docx').wordVmlResize(legacy,tools,host,()=>document?.revision===revision && wordEditable());
      const word = obj(snapshot.word);
      if (resize) return [{ label:local(['图形大小与旋转…','Shape size and rotation…']), icon:'scaling',
        disabled:obj(obj(word.settings).documentProtection).enforcement===true || word.trackChanges===true,
        run:resize }];
    }
    const nextDrawing = paperSelection.nextWordFloatingObject(event.clientX, event.clientY);
    const picture = target.closest<HTMLElement>('[data-word-picture]');
    const selection = picture ? undefined : wordSurface.read('context', event);
    if (picture) window.getSelection()?.removeAllRanges();
    const range = selection?.range;
    const retained = range && range.start.paragraphId === range.end.paragraphId ? { start: range.start.offset, end: range.end.offset } : undefined;
    const cells = target.closest('[data-word-cell-selected]') ? wordTarget.cellRange : undefined;
    paperSelection.selectWord(target, retained ? undefined : window.getSelection(), retained, cells);
    return editorUI.get('docx').wordContextMenu(event, target, {
      view: wordView, root: documentRoot, word: obj(snapshot.word), current: wordTarget,
      nodes: wordNodes, controlParagraphs: wordControlParagraphs, selection,
      revision: () => document?.revision, editable: wordEditable, selectionTools: wordQuickTools,
      apply: (command, retained) => applyCommand({ command }, { word: retained && { before: retained, after: retained } }),
      updateContents: async command => applyCommand({ command: await settleDocumentWordFields(command) }),
      text: {
        clipboardTarget: wordEditing.clipboard.selection, localPaste: wordEditing.clipboard.localPaste,
        restore: range => placeWordRange?.(range, false), copy: wordEditing.clipboard.copy, cut: wordEditing.clipboard.cut,
        prepare: prepareWordQuickAction, paste: wordEditing.clipboard.paste,
        special: (selected, point) => wordEditing.clipboard.special(documentRoot, false, selected, point),
        painter: selectionPainter, persistent: () => !!wordEditing.painter.current?.persistent && !wordEditing.painter.current.marker,
        stopReading: utterance ? stopReading : undefined, read: readSelectedWord,
        followLink: followWordLink, paragraph: wordSurface.bodyParagraph, spelling: wordEditing.proofing.active, replace: wordEditing.proofing.replace,
      },
      picture: {
        drawings: wordPictures, crop: startWordPictureCrop, select: paperSelection.selectWord,
        next: nextDrawing ? () => paperSelection.selectWordFloatingObject(nextDrawing) : undefined,
        resource: resource => app.api('document.resource', { ...scope, resource }, request?.signal),
        properties() {
          if (wordComments.open) wordComments.toggle();
          wordObjectInspector = false;
          if (!show('properties')) toggle('properties');
          else { renderInspector(); syncRibbon() }
        },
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
    paperSelection.selectWord(field,selection);
  }
  function followWordLink(link: HTMLAnchorElement): void {
    const bookmark = link.dataset.wordBookmarkRef;
    if (bookmark) wordNav.openBookmark(bookmark);
    else if (officeLinkTarget(link.href)) window.open(link.href, '_blank', 'noopener,noreferrer');
  }

  function syncSlideDraftStatus(): void {
    const recoverable = document?.format === 'pptx' && deckEditor.recovery.hasDraft;
    slideDraftStatus.hidden = !recoverable;
    if (document?.format === 'pptx') app.markTabDirty(tab, document.dirty || recoverable || deckEditor.notes.hasDraft
      || pendingSlideSaves > 1 || slideTasks.has('save') && deckEditor.recovery.pending);
  }

  documentRoot.addEventListener('contextmenu', event => {
    if (!(event.target instanceof Element) || event.defaultPrevented || document?.mode !== 'edit') return;
    if (document.format === 'pptx' && deckEditor.menus.open(event, event.target)) return;
    if (document.format==='pdf') {
      if (!pdfSurface.clipboard.openContext(event,event.target)) pdfSurface.objects.openContext(event, event.target);
      return;
    }
    if (document.format === 'docx' && event.target.closest('input,select,button,textarea:not(.document-inline-input)')) return;
    const actions = document.format === 'docx' ? wordContextActions(event, event.target) : [];
    const reference = referenceAction(event.target, actions.length > 0);
    const source = event.target.closest<HTMLElement>('[data-word-auto-text-field]');
    const fieldId = source?.dataset.wordAutoTextField;
    const field = wordEditable() && obj(snapshot.word).trackChanges !== true && fieldId
      ? list(obj(snapshot.word).fields).find(item => item.id === fieldId) : undefined;
    const choices = list(obj(field?.interactive).options);
    const names = new Map<string,number>();
    for (const item of choices) names.set(text(item.name), (names.get(text(item.name)) ?? 0) + 1);
    if (!actions.length && !reference && !choices.length) return;
    event.preventDefault();
    app.popups.menu(cursor(event), [
      ...actions,
      ...(reference ? [reference] : []),
      ...choices.map(choice => ({ label: names.get(text(choice.name)) === 1 ? text(choice.name)
        : text(choice.name) + ' · ' + (text(choice.category) || text(choice.id)),
        run: () => app.act(() => tools.dispatch({ kind: 'word.selectAutoTextFieldEntry', fieldId, entryId: choice.id })), })),
    ], { word: document.format === 'docx', toolbar: document.format === 'docx' ? wordTableMenuToolbar(event.target) : undefined });
  });
  let wordFocusBeforeTool: { range: WordHistorySelection; revision: number } | undefined;
  documentRoot.addEventListener('keydown', event => {
    if (document?.format !== 'docx' || event.key !== 'F7' || event.defaultPrevented || event.isComposing
      || wordEditing.typing.events.composing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey
      || !(event.target instanceof HTMLElement) || event.target.closest('input,textarea,select,dialog')) return;
    event.preventDefault();
    if (!event.repeat) wordEditing.proofing.scan(ribbon);
  }, { signal: viewEvents.signal });
  host.addEventListener('keydown', event => {
    if (document?.format !== 'docx' || event.key !== 'F6' || event.isComposing || wordEditing.typing.events.composing
      || event.altKey || event.ctrlKey || event.metaKey || !(event.target instanceof HTMLElement)
      || event.target.closest('dialog[open], .form-popover, .overlay-layer')) return;
    const surfaces = [documentRoot, ribbon.hidden ? reading : ribbon, navigation, properties, wordComments.pane]
      .filter(node => !node.hidden && node.getClientRects().length);
    const from = surfaces.findIndex(node => node === event.target || node.contains(event.target as Node));
    const direction = event.shiftKey ? -1 : 1;
    const next = surfaces[(Math.max(0, from) + direction + surfaces.length) % surfaces.length];
    if (!next) return;
    event.preventDefault();
    if (surfaces[from] === documentRoot) {
      const range = currentWordRange();
      wordFocusBeforeTool = range ? { range, revision: document.revision } : undefined;
    }
    if (next === documentRoot) {
      const retained = wordFocusBeforeTool?.revision === document.revision ? wordFocusBeforeTool.range : currentWordRange();
      wordFocusBeforeTool = undefined;
      if (!retained || !placeWordRange?.(retained, true)) documentRoot.focus({ preventScroll: true });
      return;
    }
    const tab = next === ribbon && ribbon.querySelector<HTMLElement>('[role=tab][aria-selected=true]');
    const chosen = tab && tab.getClientRects().length ? tab : [...next.querySelectorAll<HTMLElement>('button:not(:disabled), input:not(:disabled)')]
      .find(control => control.getClientRects().length);
    chosen?.focus({ preventScroll: true });
  }, { signal: viewEvents.signal });
  documentRoot.addEventListener('input', () => closeWordFormatBar?.());
  documentRoot.addEventListener('mousedown', event => {
    if (document?.format !== 'docx' || !wordEditable() || event.detail !== 3 || event.button !== 0
      || event.shiftKey || event.altKey || event.metaKey || event.ctrlKey || !(event.target instanceof Element)
      || event.target.closest('button, input, select, [data-word-picture], [data-word-equation-ordinal]')) return;
    const paragraph = wordSurface.bodyParagraph(event.target);
    const id = paragraph?.dataset.paragraph;
    const model = id && wordNodes.get(id);
    if (!paragraph || !id || !model || !request || !placeWordRange?.(editorUI.get('docx').wordParagraphSelection(id, 0, text(model.text).length), true)) return;
    event.preventDefault();
    const gestures = new AbortController();
    const lifetime = request.signal;
    const stop = () => { gestures.abort(); lifetime.removeEventListener('abort', stop) };
    const container = paragraph.closest('[data-word-cell], .word-page-story, .word-note-entry, .word-text-box');
    lifetime.addEventListener('abort', stop, { once: true });
    window.addEventListener('mousemove', pointer => {
      if (!(pointer.buttons & 1)) { stop(); return }
      if (Math.hypot(pointer.clientX - event.clientX, pointer.clientY - event.clientY) < 4) return;
      const location = window.document.caretRangeFromPoint(pointer.clientX, pointer.clientY);
      const next = location && wordSurface.bodyParagraph(location.startContainer);
      const nextId = next?.dataset.paragraph;
      const nextModel = nextId && wordNodes.get(nextId);
      if (!next || !nextId || !nextModel || next.closest('[data-word-cell], .word-page-story, .word-note-entry, .word-text-box') !== container) return;
      const backward = nextId !== id && Boolean(next.compareDocumentPosition(paragraph) & Node.DOCUMENT_POSITION_FOLLOWING);
      const start = { paragraphId: backward ? nextId : id, offset: 0 };
      const end = backward ? { paragraphId: id, offset: text(model.text).length }
        : { paragraphId: nextId, offset: text(nextModel.text).length };
      placeWordRange?.({ start, end, backward }, false);
    }, { capture: true, signal: gestures.signal });
    window.addEventListener('mouseup', released => {
      if (released.button !== 0) return;
      stop();
      showWordFormatBar(released);
    }, { capture: true, signal: gestures.signal });
    window.addEventListener('blur', stop, { signal: gestures.signal });
    window.addEventListener('keydown', key => { if (key.key === 'Escape') stop() }, { signal: gestures.signal });
  }, { capture: true, signal: viewEvents.signal });
  documentRoot.addEventListener('click', event => {
    if (equations?.editSlot(event.target, true)) {event.preventDefault();return}
    if (!wordEditable() || event.button!==0 || event.shiftKey || event.altKey || event.ctrlKey || event.metaKey) return;
    const target=event.target instanceof Element ? event.target.closest<HTMLElement>('p[data-paragraph]') : null;
    const paragraphId=target?.dataset.paragraph;
    if(!paragraphId)return;
    const current=obj(snapshot.word);
    const table=list(current.manualContents).find(item=>Array.isArray(item.paragraphIds)&&item.paragraphIds.includes(paragraphId));
    if(!table||table.locked||!Array.isArray(table.paragraphIds))return;
    const rank=table.paragraphIds.indexOf(paragraphId)+1;
    const content=text(list(current.blocks).find(b=>b.id===paragraphId)?.text);
    const tab=content.indexOf('\t');
    if(tab<0)return;
    const range=currentWordRange();
    if(!range||range.start.paragraphId!==paragraphId||range.end.paragraphId!==paragraphId||range.start.offset!==range.end.offset)return;
    const right=range.start.offset>tab,entry=right?content.slice(tab+1):content.slice(0,tab);
    if(right?entry!==String(rank):!['标题 '+rank,'Heading '+rank].includes(entry))return;
    placeWordRange?.(editorUI.get('docx').wordParagraphSelection(paragraphId,right?tab+1:0,right?content.length:tab),false);
  });
  // On pointer release the widget selection frame is recreated, removing the
  // original click target before a native dblclick can bubble.
  documentRoot.addEventListener('mousedown',event=>{
    if(event.detail===2 && event.button===0 && document?.format==='pdf' && !pdfSurface.tools.mode.filling && event.target instanceof Element){
      const picked=pdfReader?.contextWidget(event.target,event.clientX,event.clientY);
      if(picked){
        event.preventDefault();
        const {page,field,widget}=picked;
        pdfTarget={page,field:{...field,widget},fieldWidgets:[{field,widget}]};
        syncRibbon();renderInspector();pdfSurface.objects.fieldProperties();return;
      }
    }
  },true);
  documentRoot.addEventListener('dblclick', event => {
    if (document?.format !== 'docx') return;
    if (equations?.editSlot(event.target)) { event.preventDefault(); return }
    if (editWordTextBox(event.target)) { event.preventDefault(); return }
    const region = event.target instanceof Element ? event.target.closest<HTMLElement>('[data-word-story]') : null;
    const target = region && editorUI.get('docx').wordPageStoryTarget(region);
    if (target) {
      event.preventDefault();
      if (!region.hasAttribute('data-word-story-active')) wordPageEditor.enter(region, target, event);
      return;
    }
    if (wordStoryEdit && event.target instanceof Element && event.target.closest('.office-page')) {
      event.preventDefault();
      closeWordPageStory();
      return;
    }
    const paragraph = paperSelection.wordInputTarget(event.target);
    if (paragraph && !documentRoot.isContentEditable && !(event.target instanceof HTMLTextAreaElement)) wordEditing.paragraph.edit(paragraph);
  });
  function editWordTextBox(target: EventTarget | null): boolean {
    if (!(target instanceof Element) || target.closest('textarea') || !wordEditable() || obj(snapshot.word).trackChanges === true) return false;
    const frame = target.closest<HTMLElement>('[data-word-text-box]');
    if (target.closest('[data-word-paper-text]')?.closest('[data-word-text-box]')) return false;
    const body = frame?.querySelector<HTMLElement>('[data-word-paper-text][data-paragraph]');
    if (body?.dataset.paragraph) {
      const offset = editorUI.get('docx').wordFragmentStart(body);
      return placeWordRange?.(editorUI.get('docx').wordParagraphSelection(body.dataset.paragraph, offset, offset), true) ?? false;
    }
    const drawingId = frame?.dataset.wordTextBox;
    const drawing = drawingId ? wordGraphics.get(drawingId) : undefined;
    const box = obj(drawing?.box);
    if (!frame || !drawingId || box.simple !== true || box.continuation === true) return false;
    const value = list(box.paragraphs).map(paragraph => text(paragraph.text)).join('\n');
    const label = box.wordArtPreset ? local(['艺术字正文', 'WordArt text']) : local(['文本框内容', 'Text box contents']);
    inlineText(frame, label, value, next =>
      app.act(() => applyCommand({ command: { kind: 'word.setTextBoxText', drawingId, text: next } })));
    return true;
  }

  const sheets = () => list(obj(snapshot.workbook).sheets);

  let sheetLanguage = app.language;
  function content(continued?: ResumePapers): void {
    deckEditor?.resetPages();
    const restoreSheetFocus = document?.format === 'xlsx' && document.mode === 'edit'
      && window.document.activeElement?.matches('.worksheet-scroll, .worksheet-grid[data-entry-mode="ready"] .worksheet-cell-input')
      && documentRoot.contains(window.document.activeElement);
    if (document?.format === 'xlsx' && document.mode !== 'edit') workbookSurface.actions.reset();
    const wordViewport = document?.format === 'docx' ? wordViewportToRestore ?? wordViewportAnchor() : undefined;
    if (document?.format === 'docx') {
      wordEditing.typing.events.cancel();
      paperSelection.preview.previewWordFont();
      wrapPreview.clear();
      paperSelection.clearWordInactiveSelection();
    }
    placeWordRange = undefined;
    wordFocus.field = undefined;
    wordFocus.control = undefined;
    wordViewportToRestore = undefined;
    wordSearch?.invalidate();
    request?.abort();
    clearWordTableBorderTool = undefined;
    refreshWordRulers = undefined;
    refreshWordFormattingMarks = undefined;
    const controller = new AbortController();
    request = controller;
    const editable = document?.mode === 'edit';
    if (document?.format==='pdf') pdfSurface.find.refresh(controller.signal);
    deckEditor?.resetControls(editable);
    wordCopySelection?.clear();
    closeWordFormatBar?.();
    closeWordPictureCrop(false);
    const groupedObjects = grouping?.ids() ?? [], groupedMembers = grouping?.childIds() ?? [];
    const resumeGroupTab = groupedObjects.length && officeRibbon.snapshot().current==='word-shapes';
    grouping?.clear();
    documentRoot.replaceChildren();
    pageTools.replaceChildren();
    wordStatusTools.replaceChildren();
    if (document?.format === 'docx' && !navigation.hidden && navContent.childElementCount) {
      wordNav.remember();
    }
    navContent.replaceChildren();
    pdfSurface?.navigation.clear();
    wordNodes.clear();
    wordTextBoxParagraphs.clear();
    wordControlParagraphs.clear();
    wordPageStoryParagraphs.clear();
    wordNoteParagraphs.clear();
    wordPictures.clear();
    wordGraphics.clear();
    wordPapers = [];
    measuredDuringFontLoad=false;
    wordPrefix = undefined;
    wordFocus.page = undefined;
    editableWordFragments = undefined;
    wordWindow = undefined;
    wordPair?.setPrimaryPages();
    documentRoot.classList.toggle('pdf-document', document?.format === 'pdf');
    documentRoot.classList.toggle('sheet-document', document?.format === 'xlsx');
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
    pdfReader = undefined;
    sheetView = undefined;
    companion = undefined;
    switch (document?.format) {
      case 'docx': {
        const word = obj(snapshot.word);
        let tableResize: ReturnType<typeof wordColumnResize> | undefined;
        if (wordEditable() && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true) {
          const writeTable = (native: Fields) => {
            const revision = document?.revision;
            app.act(async () => {
              await commitInlineWordInput();
              if (disposed || !wordEditable()) return;
              if (document?.revision !== revision) {
                throw new Error(local(['表格已更新，请在当前位置重新操作。', 'The table changed. Try again at its current position.']));
              }
              await applyCommand({ command: native });
            });
          };
          clearWordTableBorderTool = editorUI.get('docx').mountWordTableBorderTool(documentRoot, controller.signal, {
            pen: wordTablePen, mode: () => wordTableBorderMode, exit: () => setWordTableBorderMode(), commit: writeTable,
          });
          tableResize = editorUI.get('docx').wordColumnResize(documentRoot, writeTable, local, controller.signal);
          editorUI.get('docx').mountWordTableHandles(documentRoot, controller.signal, {
            label: local, commit: writeTable, anchorAt: wordAnchorParagraphAt,
            select: paperSelection.selectWordCells,
            selectionFinished: paperSelection.table.showWordTableSelectionTools,
          });
        } else if (wordTableBorderMode) setWordTableBorderMode();
        const flowMode = editable ? (outlineTools.enabled() ? 'outline' : wordWebEditing ? 'web' : undefined)
          : wordLayout !== 'pages' ? wordLayout : undefined;
        documentRoot.setAttribute('role', 'document');
        documentRoot.setAttribute('aria-label', document.name);
        documentRoot.dataset.wordReviewMode = wordReview.displayMode;
        if (wordEditable()) editorUI.get('docx').wordPaperSelectionBand(documentRoot, controller.signal, {
          enabled: () => wordEditable() && !wordStoryEdit && !wordBoxTool && !pictureCrop && !wordEditing.painter.current,
          selectParagraph: paragraphId => {
            const paragraph = wordNodes.get(paragraphId);
            if (!paragraph) return;
            placeWordRange?.(editorUI.get('docx').wordParagraphSelection(paragraphId, 0, text(paragraph.text).length), true);
            showWordFormatBar();
          },
          selectionChanged: paragraph => {
            paperSelection.selectWord(paragraph, window.getSelection());
            showWordFormatBar();
          },
        });
        if (wordEditable()) editorUI.get('docx').mountWordPaperTouch(documentRoot, controller.signal, {
          text: paragraphId => text(wordNodes.get(paragraphId)?.text),
          select: range => placeWordRange?.(range, true) ?? false,
          menu: (point, target) => {
            if (!target.isConnected || !wordEditable()) return;
            const event = new MouseEvent('contextmenu', { ...point, button: 2 });
            const items = wordContextActions(event, target);
            if (items.length) app.popups.menu(new DOMRect(point.clientX, point.clientY, 0, 0), items,
              { word: true, preserveFocus: true, toolbar: wordTableMenuToolbar(target) });
          },
          label: local,
        });
        if (wordEditable()) paperSelection.mountTextDrag(controller.signal);
        if (wordEditable() && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true) {
          editorUI.get('docx').mountWordFloatingMove(documentRoot, controller.signal, {
            enabled: () => wordEditable() && !wordStoryEdit && !wordBoxTool && !pictureCrop && !wordEditing.painter.current && !wordTableBorderMode,
            revision: () => document?.revision,
            select: node => paperSelection.selectWord(node),
            commit: command => app.act(() => applyCommand({ command })),
          });
        }

        const bookmarkMarks = editorUI.get('docx').wordBookmarkMarks(word);
        if (editable || bookmarkMarks.missing.size) refreshWordFormattingMarks = editorUI.get('docx').mountWordFormattingMarks(documentRoot, controller.signal, {
          enabled: () => editable && show('marks'), filter: wordMarks(), label: local, bookmarks: bookmarkMarks,
          select: target => placeWordRange?.({ start: target, end: target }, true),
          removeBreak: wordEditable() && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true
            ? removePaperBreak : undefined,
        });
        const paragraphId = text(wordTarget.paragraph?.id);
        const pictureId = text(wordTarget.picture?.drawingId);
        const graphicId = text(wordTarget.chart?.drawingId ?? wordTarget.diagram?.drawingId ?? wordTarget.shape?.drawingId ?? wordTarget.textBox?.drawingId);
        const previousText = text(wordTarget.paragraph?.text);
        const previousRange = { start: wordTarget.start ?? 0, end: wordTarget.end ?? previousText.length };
        const previousCells = wordTarget.cellRange;
        const previousTableId = text(wordTarget.table?.id);
        const foldRanges = flowMode ? undefined : editorUI.get('docx').wordPaperHeadingRanges(word);
        const foldedBlocks = foldRanges && foldedPaperHeadings.size ? editorUI.get('docx').hiddenWordPaperBlocks(foldRanges, foldedPaperHeadings) : undefined;
        const initial=firstWordPass && !editable && !flowMode && wordPage===1 && !foldedBlocks;
        const boundary=initial ? editorUI.get('docx').initialDocxExtent(word) : undefined;
        firstWordPass=false;
        const limited=boundary===undefined?word:{...word,blocks:list(word.blocks).slice(0,boundary),
          sections:list(word.sections).map(section=>({...section,endBlockIndex:boundary}))};
        const loading = window.document.fonts.status==='loading';
        // A hard break can avoid measuring the tail entirely. A long flowing
        // section has to be measured, but its placement can yield to navigation.
        // Never publish the provisional prefix as a complete page count.
        const yieldFlow=initial && boundary===undefined && !loading && !foldRanges?.size && list(word.blocks).length>=80
          && list(word.sections).length===1 && !list(word.fields).length && !list(word.endnotes).length
          && !list(word.revisions).length && !wordMailMerge?.previewing;
        let cursor:WordPageTransfer['resume'];
        const paint=(transfer?:WordPageTransfer)=>renderWordPapers(limited,documentRoot,wordReview.mode==='markup',
          false,!editable,foldedBlocks,transfer);
        const layout=()=>{
          if (flowMode) return [renderWordFlow(word,flowMode)];
          if (!yieldFlow && !continued) return paint();
          const environment=()=>JSON.stringify([wordLayout,wordReview.mode,wordReview.projection,wordFieldCodes,wordIndexMarks,
            show('marks'),fontEpoch,editorUI.get('docx').wordFontMetricsId(wordTypography),navigator.language]);
          const after=continued ? continued.target : 3;
          try {
            const suffix=paint({revision:document!.revision,environment,
              resume:continued?.cursor,after,pause:true,receive:state=>{ cursor=state }});
            return continued ? [...continued.prefix,...suffix] : suffix;
          } catch(error) {
            if (!continued || obj(error).code!=='docx-checkpoint-stale') throw error;
            // A changed device or font set requires a complete new layout.
            return paint();
          }
        };
        const pages=layout();
        if (resumeCause) {
          if (pages[0]) pages[0].dataset.wordResumed=resumeCause;
          resumeCause=undefined;
        }
        if (boundary!==undefined || cursor) {
          const revision=document.revision;
          const resume=(reason:'idle'|'jump'|'print',target?:number)=>{
            if (controller.signal.aborted || disposed || document?.revision!==revision || wordPrefix?.resume!==resume) return;
            wordPrefix=undefined;
            resumeCause=reason;
            // For parked pages the owner is a detached fragment. Only keep
            // mounted prefix papers when synchronously continuing this view.
            const active=cursor && !wordWindow?.windowed && !measuredDuringFontLoad;
            content(active ? {prefix:pages,cursor:cursor!,target:target && target<=100?target:undefined} : undefined);
          };
          wordPrefix={revision,pages:pages.length,resume};
          pages[0]!.dataset.wordLaidOutBlocks=String(boundary??cursor?.state.next.block);
          // A blocked transport must not prevent local navigation.
          const fallback=window.setTimeout(()=>resume('idle'),1000);
          controller.signal.addEventListener('abort',()=>window.clearTimeout(fallback),{once:true});
        }
        if (foldRanges?.size) editorUI.get('docx').mountWordPaperFolds(pages, foldRanges, foldedPaperHeadings, local, (heading, node) => {
          if (wordEditing.typing.events.composing || !node.isConnected) return;
          const range = currentWordRange();
          const restoreButton = window.document.activeElement?.matches('[data-word-paper-heading-toggle]');
          wordViewportToRestore = { id: heading, offset: 0, top: node.getBoundingClientRect().top - documentRoot.getBoundingClientRect().top };
          if (!foldedPaperHeadings.delete(heading)) foldedPaperHeadings.add(heading);
          content();
          if (restoreButton) {
            documentRoot.querySelector<HTMLElement>('[data-word-paper-heading-toggle="' + CSS.escape(heading) + '"]')?.focus({ preventScroll: true });
          } else if (range) {
            documentRoot.focus({ preventScroll: true });
            if (!placeWordRange?.(range)) placeWordRange?.(editorUI.get('docx').wordParagraphSelection(heading, 0, 0));
          }
        });
        wordPapers = flowMode ? [] : pages;
        if (!flowMode && (loading || window.document.fonts.status==='loading')) {
          measuredDuringFontLoad=true;
          wordReports.invalidate();
          void window.document.fonts.ready.then(()=>{
            if (!controller.signal.aborted && measuredDuringFontLoad && wordPapers===pages) refreshWordFontMetrics();
          });
        }
        wordReports.schedule();
        wordSurface.mountNotes(pages, word);
        const noteTarget = editorUI.get('docx').wordReadingOrder(pages, id, local, wordEditable());
        for (const region of pages.flatMap(page => [...page.querySelectorAll<HTMLElement>('[data-word-story]')])) {
          const header = region.dataset.wordStory === 'header';
          if (!wordEditable()) region.setAttribute('role', header ? 'doc-pageheader' : 'doc-pagefooter');
          region.setAttribute('aria-label', local(wordEditable() ? (header ? ['编辑页眉', 'Edit header'] : ['编辑页脚', 'Edit footer'])
            : (header ? ['页眉', 'Header'] : ['页脚', 'Footer'])));
        }
        const pagesView = !flowMode ? editorUI.get('docx').mountWordPages(app, documentRoot, pageTools, pages, {
          initial: wordPage, signal: controller.signal, modeKey: savedWord + ':mode',
          paperZoomToolbar: editable ? wordStatusTools : undefined,
          papers: pages.map(page => ({
            width: parseFloat(page.style.inlineSize), height: parseFloat(page.style.minBlockSize), label: page.dataset.pageLabel,
          })),
          select: index => {
            const changed = wordPage !== index;
            wordPage = index;
            wordFocus.section = (editable && wordSurface.sectionAt(wordSurface.focusElement())) || pages[index - 1]?.dataset.section || undefined;
            localStorage.setItem(savedWord, String(index));
            wordWindow?.select(index);
            wordNav.select(index);
            // A reveal can dispatch a delayed scroll after paperSelection.selectWord. Only
            // switch back to the reading position when the viewport moves on.
            if (wordFocus.page && (wordFocus.page.scrollTop !== documentRoot.scrollTop
              || wordPapers[wordFocus.page.index - 1]?.closest('[hidden]'))) wordFocus.page = undefined;
            paintWordPageStatus();
            refreshWordRulers?.();
            if (changed) scheduleRibbon();
          },
        }) : undefined;
        if (flowMode) {
          wordPageStatus.textContent = local(flowMode === 'web' ? ['网页布局', 'Web layout'] : ['大纲视图', 'Outline view']);
          documentRoot.append(pages[0]!);
          let width = 0;
          const observer = new ResizeObserver(([entry]) => {
            if (controller.signal.aborted || !entry || entry.contentRect.width === width) return;
            width = entry.contentRect.width;
            editorUI.get('docx').layoutWordTabs(pages[0]!);
          });
          observer.observe(pages[0]!);
          controller.signal.addEventListener('abort', () => observer.disconnect(), { once: true });
        }
        setWordBodyCount(editorUI.get('docx').countWordBody(word));
        wordPair.setPrimaryPages(pagesView);
        openPage = pagesView?.jump;
        if (wordPrefix && pagesView) {
          const pending=wordPrefix;
          const jump=(target:number)=>{
            if (target<=pages.length) return pagesView.jump(target);
            pending.resume('jump',target);
            if (openPage!==jump) openPage?.(target);
          };
          openPage=jump;
          const indicator=pageTools.querySelector<HTMLElement>('.pdf-total');
          if (indicator) indicator.textContent='/ …';
          const field=pageTools.querySelector<HTMLInputElement>('input[type=number]');
          field?.removeAttribute('max');
          field?.addEventListener('change',event=>{
            if (!(Number(field.value)>pages.length))return;
            event.stopImmediatePropagation();
            jump(Number(field.value));
          },{capture:true,signal:controller.signal});
        }
        const tableAtRuler = () => {
          const id = text(wordTarget.table?.id);
          if (!id) return;
          const selector = 'table[data-word-table="' + CSS.escape(id) + '"]';
          const focus = window.getSelection()?.focusNode;
          const selected = (focus instanceof Element ? focus : focus?.parentElement)?.closest<HTMLTableElement>(selector);
          if (selected && documentRoot.contains(selected)) {
            const geometry = selected.getBoundingClientRect();
            const viewport = documentRoot.getBoundingClientRect();
            if (geometry.bottom > viewport.top && geometry.top < viewport.bottom) return selected;
          }
          return pages[wordPage - 1]?.querySelector<HTMLTableElement>(selector) ?? undefined;
        };
        const rulerPage = () => {
          const focused = wordSurface.focusElement()?.closest<HTMLElement>('.office-page');
          if (focused && !focused.hidden && !wordTarget.picture) {
            const box = focused.getBoundingClientRect(), view = documentRoot.getBoundingClientRect();
            if (box.bottom > view.top && box.top < view.bottom) return focused;
          }
          return tableAtRuler()?.closest<HTMLElement>('.office-page') ?? pages[wordPage - 1];
        };
        if (editable) refreshWordRulers = editorUI.get('docx').wordRulers(ruler, center, documentRoot, rulerPage, kind => {
          const id = text(wordTarget.paragraph?.id);
          const paper = rulerPage();
          if (!wordEditable() || wordTarget.table || !id || !paper || wordPageStoryParagraphs.has(id) || wordNoteParagraphs.has(id)
            || wordTextBoxParagraphs.has(id) || wordControlParagraphs.has(id)) return undefined;
          const selection = currentWordRange();
          const blocks = list(word.blocks);
          const from = blocks.findIndex(block => block.id === selection?.start.paragraphId);
          const to = blocks.findIndex(block => block.id === selection?.end.paragraphId);
          const paragraphs = from >= 0 && to > from
            ? blocks.slice(from, to + (selection?.end.offset ? 1 : 0)).filter(block => block.type === 'paragraph')
            : [wordTarget.paragraph!];
          const firstLine = (amount: number) => amount < 0 ? { hangingIndent: -amount } : { firstLineIndent: amount };
          const targets = paragraphs.map(paragraph => {
            const id = text(paragraph.id);
            const format = obj(paragraph.paragraphFormat);
            const rtl = format.bidi === true;
            const direction = rtl === (kind === 'right') ? 'ltr' as const : 'rtl' as const;
            const startKey = format.startIndent !== undefined || format.startChars!==undefined ? 'startIndent' : rtl ? 'rightIndent' : 'leftIndent';
            const endKey = format.endIndent !== undefined || format.endChars!==undefined ? 'endIndent' : rtl ? 'leftIndent' : 'rightIndent';
            const size = number(list(paragraph.runs)[0]?.fontSize) || 11;
            const {start:left,end:right,first}=editorUI.get('docx').wordParagraphInsets(format,size);
            const node = bodyParagraphs.get(id)?.find(fragment => !fragment.hasAttribute('data-word-fragment-start')
              && !fragment.closest('[data-word-repeated-header]'));
            const sheet = node?.closest<HTMLElement>('.office-page') ?? paper;
            const style = getComputedStyle(sheet);
            const column = node?.closest<HTMLElement>('.word-column');
            const measure = (column?.clientWidth ?? (
              sheet.offsetWidth - (parseFloat(style.paddingLeft) || 0) - (parseFloat(style.paddingRight) || 0))) * .75;
            const limit = Math.max(0, measure - right - 24);
            const values = kind === 'first'
              ? { value: first, base: left, min: -left, max: Math.max(0, limit - left), format: firstLine }
              : kind === 'right'
                ? { value: right, base: 0, min: 0, max: Math.max(0, measure - Math.max(left, left + first) - 24),
                  format: (value: number) => ({ [endKey]: value }) }
                : { value: left, base: 0, min: 0, max: limit,
                  format: (value: number) => ({ [startKey]: value, ...(kind === 'hanging' ? firstLine(first + left - value) : {}) }) };
            return { ...values, direction, id, node };
          });
          const anchor = targets.find(target => target.id === id) ?? targets[0];
          if (!anchor) return undefined;
          const minimum = anchor.value + Math.max(...targets.map(target => Math.min(0, target.min - target.value)));
          const maximum = anchor.value + Math.min(...targets.map(target => Math.max(0, target.max - target.value)));
          return {
            direction: anchor.direction, base: anchor.base, value: anchor.value, minimum, maximum,
            scope: targets.length > 1 ? local([targets.length + ' 个段落', targets.length + ' paragraphs']) : undefined,
            mixed: targets.some(target => target.value !== anchor.value || target.base !== anchor.base || target.direction !== anchor.direction),
            commit: value => {
              const commands = targets.map(target => ({ kind: 'word.setParagraphFormat', paragraphId: target.id,
                paragraphFormat: target.format(target.value + value - anchor.value) }));
              app.act(() => applyCommand({ command: commands.length === 1 ? commands[0] : { kind: 'document.batch', commands } },
                { word: selection && { before: selection, after: selection } }));
            },
            preview: kind === 'first' ? value => {
              const restore = targets.flatMap(target => {
                if (!target.node) return [];
                const { style } = target.node;
                const original = style.textIndent;
                style.textIndent = (target.value + value - anchor.value) + 'pt';
                return [() => { style.textIndent = original }];
              });
              return () => { for (const reset of restore) reset() };
            } : undefined,
          };
        }, { horizontal: local(['水平标尺', 'Horizontal ruler']), vertical: local(['垂直标尺', 'Vertical ruler']),
          indents: {
            first: local(['首行缩进', 'First line indent']), hanging: local(['悬挂缩进', 'Hanging indent']),
            left: local(['整体左缩进', 'Left indent']), right: local(['右缩进', 'Right indent']),
          },
          tabType: local(['制表位类型', 'Tab stop type']), tabStop: local(['制表位', 'Tab stop']),
          tabDelete: local(['松开删除制表位', 'Release to delete the tab stop']),
          marginLimit: local(['已达限值', 'Limit reached']),
          tabNames: [local(['左对齐', 'Left']), local(['居中', 'Center']), local(['右对齐', 'Right']),
            local(['小数点', 'Decimal']), local(['竖线', 'Bar'])],
        }, controller.signal, () => {
          const paragraph = wordTarget.paragraph;
          const id = text(paragraph?.id);
          if (!id || !wordEditable() || wordTarget.table || wordPageStoryParagraphs.has(id) || wordNoteParagraphs.has(id) || wordTextBoxParagraphs.has(id)
            || wordControlParagraphs.has(id)) return;
          const format = obj(paragraph?.paragraphFormat);
          const authored = list(obj(paragraph?.directParagraphFormat).tabStops);
          const stops = list(format.tabStops).filter(stop => stop.alignment !== 'clear')
            .map(stop => ({ position: number(stop.position), alignment: text(stop.alignment), leader: text(stop.leader) || undefined }));
          return { stops, direction: format.bidi === true ? 'rtl' : 'ltr',
            commit: (from, to) => {
              const next = authored.filter(stop => stop.position !== from?.position && stop.position !== to?.position);
              if (from && from.position !== to?.position) next.push({ position: from.position, alignment: 'clear' });
              if (to) next.push(to);
              command({ command: { kind: 'word.setParagraphFormat', paragraphId: id, paragraphFormat: { tabStops: next } } });
            } };
        }, side => {
          const paper = rulerPage();
          const focus = wordSurface.focusElement();
          const id = focus && paper?.contains(focus) ? wordSurface.sectionAt(focus) : paper?.dataset.section;
          const section = paper && list(word.sections).find(item => item.id === id);
          if (!paper || !section || !wordEditable() || word.trackChanges === true
            || obj(obj(word.settings).documentProtection).enforcement === true) return;
          const layout = obj(section.pageLayout);
          const flags = obj(obj(word.settings).flags);
          if (side === 'header' || side === 'footer') {
            if (wordStoryEdit?.target.story !== side || wordStoryEdit.target.sectionId !== section.id) return;
            const edge = side === 'header' ? 'top' : 'bottom';
            const opposite = side === 'header' ? 'bottom' : 'top';
            const key = side === 'header' ? 'headerDistance' : 'footerDistance';
            const region = paper.querySelector<HTMLElement>('[data-word-story="' + side + '"][data-word-story-active]');
            if (!region) return;
            const points = typeof layout[key] === 'number' ? layout[key] as number : 36;
            const padding = '--page-' + edge;
            const margin = paper.style.getPropertyValue(padding);
            const computed = getComputedStyle(paper);
            const original = region.style[edge];
            const physical = parseFloat(original) || 0;
            const authored = obj(layout.margins)[edge];
            const minMargin = 4 / 3 * (Math.abs(typeof authored === 'number' ? authored : 36)
              + (edge === 'top' && flags.gutterAtTop === true ? number(layout.gutter) : 0));
            const regionHeight = region.offsetHeight;
            const otherMargin = parseFloat(computed.getPropertyValue('--page-' + opposite)) || 0;
            const maximum = Math.max(points, (paper.offsetHeight - otherMargin - regionHeight) * .75 - 24);
            return { points, maximum, physical,
              preview: value => {
                const distance = value === undefined ? physical : physical + (value - points) * 4 / 3;
                region.style[edge] = value === undefined ? original : distance + 'px';
                if (region.hasAttribute('data-empty') || typeof authored === 'number' && authored < 0) return;
                paper.style.setProperty(padding, value === undefined ? margin : Math.max(minMargin, distance + regionHeight) + 'px');
              },
              commit: value => command({ command: { kind: 'word.setSectionLayout', sectionId: section.id, [key]: value } }),
            };
          }
          if (wordStoryEdit) return;
          const vertical = side === 'top' || side === 'bottom';
          const mirrored = !vertical && flags.mirrorMargins === true && Number(paper.dataset.documentPage) % 2 === 0;
          const key = mirrored ? (side === 'left' ? 'right' : 'left') : side;
          const margins = obj(layout.margins);
          const points = Math.max(0, typeof margins[key] === 'number' ? margins[key] : 36);
          const styles = getComputedStyle(paper);
          const opposite = { top: 'bottom', right: 'left', bottom: 'top', left: 'right' }[side];
          const padding = (edge: string) => .75 * (parseFloat(styles.getPropertyValue('--page-' + edge)) || 0);
          const size = .75 * (vertical ? paper.offsetHeight : paper.offsetWidth);
          const maximum = Math.max(points, points + size - padding(side) - padding(opposite) - 24);
          return { points, maximum, commit: value => command({ command: {
            kind: 'word.setSectionLayout', sectionId: section.id, margins: { [key]: value },
          } }) };
        }, {
          top: local(['上页边距', 'Top page margin']), right: local(['右页边距', 'Right page margin']),
          bottom: local(['下页边距', 'Bottom page margin']), left: local(['左页边距', 'Left page margin']),
          header: local(['页眉距页面顶部', 'Header distance from top']), footer: local(['页脚距页面底部', 'Footer distance from bottom']),
        }, tableResize && {
          resize: tableResize,
          current: tableAtRuler,
          columnLabel: local(['表格列边界', 'Table column boundary']),
          rowLabel: local(['表格行边界', 'Table row boundary']),
        }, {
          current: () => {
            if (wordTarget.table || wordStoryEdit) return;
            const page = rulerPage();
            const bands = page && [...page.querySelectorAll<HTMLElement>('.word-section-flow:not([data-columns="1"])')];
            const selection = window.getSelection()?.focusNode;
            const band = (selection instanceof Element ? selection : selection?.parentElement)?.closest<HTMLElement>('.word-section-flow');
            return band && bands?.includes(band) ? band : bands?.find(item => item.dataset.wordSection === wordFocus.section) ?? bands?.[0];
          },
          editable: band => wordEditable() && !wordStoryEdit && word.trackChanges !== true
            && obj(obj(word.settings).documentProtection).enforcement !== true && Number(band.dataset.columns) > 1,
          label: index => local(['分栏宽度 ' + index, 'Column width ' + index]),
          commit: (band, items) => {
            const section = list(word.sections).find(item => item.id === band.dataset.wordSection);
            if (!section) return;
            const columns = obj(obj(section.pageLayout).columns);
            command({ command: { kind: 'word.setSectionLayout', sectionId: section.id,
              columns: { count: items.length, spacing: number(columns.spacing), separator: columns.separator === true, items },
            } });
          },
        }, (kind, anchor) => {
          syncRibbon();
          officeRibbon.openFormAt('home', kind === 'tabs' ? 'Tab stops' : 'Indents and spacing', anchor);
        });
        wordPageEditor.mount(pages);
        const bodyParagraphs = new Map<string, HTMLElement[]>();
        for (const node of documentRoot.querySelectorAll<HTMLElement>('[data-paragraph]')) {
          const id = node.dataset.paragraph!;
          if (node.closest('.word-page-notes') && !wordNoteParagraphs.has(id)) continue;
          const fragments = bodyParagraphs.get(id) ?? [];
          fragments.push(node);
          bodyParagraphs.set(id, fragments);
        }
        for (const fragments of bodyParagraphs.values()) {
          if (fragments.length > 1) fragments.sort((a, b) => editorUI.get('docx').wordFragmentStart(a) - editorUI.get('docx').wordFragmentStart(b));
        }
        editableWordFragments = editable && !flowMode ? bodyParagraphs : undefined;
        const stream = !editable && !flowMode ? editorUI.get('docx').wordPageWindow(pages, documentRoot, wordTypography,
          (resource, signal) => app.api<{ mime: string; base64: string }>('document.resource',
            { ...scope, resource, revision:document?.revision }, signal),
          app.tr('retryDocumentPage'), controller.signal,
          // A review range can remain live while its page is out of view.
          // It keeps ownership of those endpoints until the review closes.
          wordPrefix||list(word.comments).length||list(word.revisions).length ? undefined : {
            paragraphs:bodyParagraphs,
            compose:()=>{
              const surface=element('div','document-body office-print-measure');
              documentRoot.parentElement!.append(surface);
              const fonts=window.document.fonts;
              const inactive=(wordTypography?.faces??[]).filter(face=>!fonts.has(face));
              try{return renderWordPapers(word,surface,wordReview.mode==='markup',false,true,foldedBlocks)}
              finally{
                surface.remove();
                for(const face of inactive)fonts.delete(face);
              }
            },
          }) : undefined;
        wordWindow = stream;
        stream?.select(wordPage);
        if (pages.some(page => page.querySelector('[data-word-connector]'))) void editorUI.get('docx').placeWordDrawingConnections(documentRoot, controller.signal);
        const fragmentAt = (id: string, offset = 0, end = false, repeatedOnPage?: number) => {
          const fragments = bodyParagraphs.get(id);
          const repeated = repeatedOnPage && fragments?.filter(node => node.closest('[data-word-repeated-header]') && pageOf(node) === repeatedOnPage);
          const candidates = repeated && repeated.length ? repeated : fragments?.filter(node => !node.closest('[data-word-repeated-header]'));
          const result=candidates?.find((node,index) => {
            const boundary = editorUI.get('docx').wordFragmentEnd(node);
            const next = candidates[index+1];
            // Soft wraps share an offset. An explicit break consumes a character
            // so a caret immediately before it stays on the preceding fragment.
            return offset < boundary || offset === boundary && (end || !next || editorUI.get('docx').wordFragmentStart(next) > offset);
          }) ?? candidates?.at(-1);
          return result && stream ? stream.resolve(result) : result;
        };
        const pageOf = (node?: HTMLElement) => stream?.pageOf(node) ?? (Number(node?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) || 1);
        placeWordRange = (range, reveal) => {
          if(range.collected?.length){
            const restored=range.collected.flatMap(({start,end,backward,active})=>{
              const first=fragmentAt(start.paragraphId,start.offset,start.fragmentEnd,start.repeatedOnPage);
              const last=fragmentAt(end.paragraphId,end.offset,end.fragmentEnd??true,end.repeatedOnPage);
              if(!first||!last)return [];
              const a=editorUI.get('docx').wordTextPoint(first,start.offset,start.inlinePicture),b=editorUI.get('docx').wordTextPoint(last,end.offset,end.inlinePicture);
              const view=window.document.createRange();
              view.setStart(a.node,a.offset);
              view.setEnd(b.node,b.offset);
              return [{range:view,backward,active}];
            });
            if(restored.length===range.collected.length)wordCopySelection.restore(restored);
          }
          const collapsed = range.start.paragraphId === range.end.paragraphId && range.start.offset === range.end.offset;
          const firstFragment = fragmentAt(range.start.paragraphId, range.start.offset, range.start.fragmentEnd, range.start.repeatedOnPage);
          const lastFragment = collapsed ? firstFragment : fragmentAt(range.end.paragraphId, range.end.offset, range.end.fragmentEnd ?? true, range.end.repeatedOnPage);
          if (!firstFragment || !lastFragment) return false;
          const first = editorUI.get('docx').wordTextPoint(firstFragment, range.start.offset, range.start.inlinePicture);
          const last = editorUI.get('docx').wordTextPoint(lastFragment, range.end.offset, range.end.inlinePicture);
          const [anchor, focus] = range.backward ? [last, first] : [first, last];
          const owner = range.backward ? firstFragment : lastFragment;
          if (reveal) {
            stream?.holdRange(pageOf(firstFragment), pageOf(lastFragment));
            if (owner.closest<HTMLElement>('.office-page')?.hidden || !owner.isConnected) pagesView?.jump(pageOf(owner));
            else if (!firstFragment.isConnected || !lastFragment.isConnected) stream?.select(pageOf(owner));
            editorUI.get('docx').revealWordOutline(firstFragment, documentRoot);
            if (lastFragment !== firstFragment) editorUI.get('docx').revealWordOutline(lastFragment, documentRoot);
            if (editable) {
              const editor = owner.hasAttribute('data-word-paper-text') && documentRoot.isContentEditable ? documentRoot : owner;
              editor.focus({ preventScroll: true });
            }
          }
          const selection = window.getSelection();
          selection?.setBaseAndExtent(anchor.node, anchor.offset, focus.node, focus.offset);
          if (reveal) {
            const caret = window.document.createRange();
            caret.setStart(focus.node, focus.offset);
            caret.collapse(true);
            const rect = caret.getClientRects()[0] ?? owner.getBoundingClientRect();
            const viewport = documentRoot.getBoundingClientRect();
            const margin = 12;
            documentRoot.scrollBy({
              top: Math.min(0, rect.top - viewport.top - margin) + Math.max(0, rect.bottom - viewport.bottom + margin),
              left: Math.min(0, rect.left - viewport.left - margin) + Math.max(0, rect.right - viewport.right + margin),
            });
          }
          paperSelection.selectWord(owner, selection);
          return true;
        };
        const jumpToParagraph = (node: HTMLElement) => {
          pagesView?.jump(pageOf(node));
          node=stream?.resolve(node)??node;
          editorUI.get('docx').revealWordOutline(node, documentRoot);
          node.scrollIntoView({ block: 'nearest' });
          paperSelection.selectWord(node);
        };
        if (wordEditable()) editorUI.get('docx').markWordEditableRanges(word, bodyParagraphs, controller.signal);
        wordComments.mount(list(word.comments), bodyParagraphs, (node, range) => {
          const start = range && { node: range.startContainer, offset: range.startOffset };
          const end = range && { node: range.endContainer, offset: range.endOffset };
          jumpToParagraph(node);
          if (start && end) {
            range!.setStart(start.node, start.offset);
            range!.setEnd(end.node, end.offset);
          }
          const firstLine = range?.getClientRects()[0];
          const viewport = documentRoot.getBoundingClientRect();
          if (firstLine && (firstLine.top < viewport.top + 12 || firstLine.bottom > viewport.bottom - 12)) {
            documentRoot.scrollTop += firstLine.top - viewport.top - 16;
          }
        }, controller.signal);
        const originalAnchors = new Map<string, HTMLElement>();
        if (wordReview.mode === 'original-markup') {
          const byId = new Map(list(word.revisions).map(item => [text(item.id), item]));
          for (const anchor of list(word.reviewAnchors)) {
            const key = text(anchor.id);
            const mark = byId.get(key);
            const paragraph = fragmentAt(text(anchor.paragraphId));
            if (!paragraph || !mark) continue;
            originalAnchors.set(key, paragraph);
            const keys = paragraph.dataset.wordOriginalChanges;
            paragraph.dataset.wordOriginalChanges = keys ? keys + ' ' + key : key;
          }
        }
        jumpToWordRevision = ids => {
          const members = new Set(ids);
          const previous = documentRoot.querySelector('[data-word-revision-located]');
          previous?.removeAttribute('data-word-revision-located');
          if (wordReview.mode === 'original-markup') {
            const paragraph = ids.map(key => originalAnchors.get(key)).find(Boolean);
            if (!paragraph) return undefined;
            jumpToParagraph(paragraph);
            paragraph.dataset.wordRevisionLocated = '';
            return paragraph;
          }
          const roots = stream?.roots() ?? [documentRoot];
          const marks = roots.flatMap(root => [...root.querySelectorAll<HTMLElement>('[data-word-revision]')])
            .filter(node => node.dataset.wordRevisionVisible === 'true' && members.has(node.dataset.wordRevision ?? ''));
          const mark = marks.find(node => node.dataset.wordRevisionBadge === undefined) ?? marks[0];
          const paragraph = mark?.closest<HTMLElement>('[data-paragraph]');
          if (!mark || !paragraph) return undefined;
          jumpToParagraph(paragraph);
          mark.dataset.wordRevisionLocated = '';
          const selection = window.getSelection();
          selection?.removeAllRanges();
          if (selection && !mark.hasAttribute('data-word-revision-badge') && mark.textContent) {
            const range = window.document.createRange();
            range.selectNodeContents(mark);
            selection.addRange(range);
          }
          return mark;
        };
        const navigationRevision = document.revision;
        wordNav.mount({
          word, wordPage, wordSection: wordFocus.section, signal: controller.signal, editing: editable,
          current: () => document?.revision === navigationRevision,
          bodyParagraphs, pages, pictureUrl, pageOf, fragmentAt, jumpToParagraph, noteTarget,
          roots: () => stream?.roots(true) ?? pages, jump: pagesView?.jump,
          holdRange: (first, last) => stream?.holdRange(first, last),
        });
        if (wordViewport) {
          const anchored = fragmentAt(wordViewport.id, wordViewport.offset);
          if (anchored) {
            pagesView?.jump(pageOf(anchored));
            editorUI.get('docx').revealWordOutline(anchored, documentRoot);
            documentRoot.scrollTop += anchored.getBoundingClientRect().top - documentRoot.getBoundingClientRect().top - wordViewport.top;
          }
        }
        if (wordEditable()) {
          const selected = bodyParagraphs.get(paragraphId)?.find(node => pageOf(node) === wordPage)
            ?? fragmentAt(paragraphId, wordTarget.start) ?? pages[wordPage - 1]?.querySelector('[data-paragraph]');
          const nextId = selected?.getAttribute('data-paragraph');
          const retained = nextId === paragraphId && text(wordNodes.get(paragraphId)?.text) === previousText ? previousRange : undefined;
          const picture = pictureId && documentRoot.querySelector<HTMLElement>('[data-word-picture="' + CSS.escape(pictureId) + '"]');
          const graphic = graphicId && documentRoot.querySelector<HTMLElement>('[data-word-graphic="' + CSS.escape(graphicId) + '"]');
          const tableId = previousCells && nextId === paragraphId && !picture && !graphic
            ? selected?.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable : undefined;
          const cells = previousCells && tableId
            ? editorUI.get('docx').retainedWordCells(previousCells, wordNodes.get(tableId), previousTableId) : undefined;
          paperSelection.selectWord(picture || graphic || selected || undefined, undefined, retained ?? (cells && { start: 0, end: 0 }), cells);
          const objectFrame = picture || graphic;
          if (objectFrame && !groupedObjects.length && !wordHistorySelection && window.document.activeElement === window.document.body
            && host.isConnected && !host.closest('[hidden]')) objectFrame.focus({preventScroll:true});
          grouping.restore(groupedObjects,groupedMembers);
          if (restoreWordSelection && retained && !picture && !graphic && selected) {
            const start = fragmentAt(paragraphId, retained.start);
            const end = fragmentAt(paragraphId, retained.end, true);
            if (start && end) {
              const first = editorUI.get('docx').wordTextPoint(start, retained.start);
              const last = editorUI.get('docx').wordTextPoint(end, retained.end);
              pagesView?.jump(pageOf(start));
              start.scrollIntoView({ block: 'nearest' });
              window.getSelection()?.setBaseAndExtent(first.node, first.offset, last.node, last.offset);
            }
          }
        }
        if ((wordEditable() || wordFormsProtected()) && wordHistorySelection) {
          placeWordRange(wordHistorySelection, true);
        }
        if (wordEditable()) {
          wordWindowCommands.mount(wordStatusTools);
          wordEditing.proofing.mount(controller.signal);
        }
        wordHistorySelection = undefined;
        restoreWordSelection = false;
        break;
      }
      case 'xlsx': {
        sheetLanguage = app.language;
        const restore = sheetHistoryAnchor?.navigation === sheetNavigationVersion ? sheetHistoryAnchor.selection : undefined;
        sheetHistoryAnchor = undefined;
        app.worksheetBeforeSave.set(id,flushWorkbookZoom);
        const mounted = workbookSurface.mount(documentRoot, pageTools, {
          signal: controller.signal, revision: document.revision, editable, statusTools: sheetStatusTools,
          picture: pic, retainDrawing: sheetDrawingRestore, circledValidationSheets, zoomEdits,
        });
        sheetView = mounted.grid;
        mounted.restore(restore, () => sheetPresence.notify(), Boolean(restoreSheetFocus));
        sheetDrawingRestore = undefined;
        companion = mounted.companion(center);
        break;
      }
      case 'pptx':
        openPage = deckEditor.mount(document, controller.signal);
        break;
      case 'pdf': {
        pdfViewLanguage = app.language;
        const viewerRevision = document.revision;
        const viewerAstRevision = obj(snapshot.astRevision);
        pdfSurface.navigation.render(editable, viewerRevision, controller.signal);
        pdfDraftDirty=false;
        refreshPdfSaveStatus();
        pdfReader = editorUI.get('pdf').mountPdfReader(app, documentRoot, pageTools, {
          draftChanged:dirty=>{
            if (controller.signal.aborted || dirty===pdfDraftDirty) return;
            pdfDraftDirty=dirty;
            refreshPdfSaveStatus();
          },
          continuousAnnotations:()=>pdfSurface.tools.continuous,
          context:editable && !snapshot.pdfCertifiedFill && snapshot.pdfLegacyPageReorderOnly!==true ? pdfContext : undefined,
          print:()=>app.act(()=>printDocument()),
          exitTool:()=>app.act(async()=>{
            const fill=pdfSurface.tools.mode.filling;
            const tool=documentRoot.dataset.pdfTool;
            await pdfReader?.commitTextEdit();
            await pendingMutation;
            if(disposed || document?.format!=='pdf' || document.mode!=='edit') return;
            pdfTarget={page:pdf};
            pdfSurface.tools.mode.linkEditing=false;
            if(tool==='form' && !fill && pdfSurface.tools.mode.returnToFill) {
              pdfSurface.tools.mode.filling=true;
              pdfSurface.tools.mode.returnToFill=false;
            } else {
              if(tool==='fill') { pdfSurface.tools.mode.filling=false;pdfSurface.tools.mode.returnToFill=false }
              officeRibbon.activate('home');
            }
            syncRibbon();
            documentRoot.focus({preventScroll:true});
          }),
          drawingChanged:ended=>{
            if (ended) {
              const origin=pdfSurface.tools.mode.annotationOrigin;
              pdfSurface.tools.mode.annotationOrigin=undefined;
              if (ended==='escape' && origin && !disposed) officeRibbon.activate(origin,true);
            }
            scheduleRibbon();
          },
          readClassicModel: async (annotationId,assetRef,signal)=>
            (await get({view:'model-preview',annotationId,assetRef},signal)).content,
          openClassicModelWindow: pdfSurface.files.media,
          openEmbeddedLink: (page,annotationId) => app.act(async () => {
            const result=await get({view:'embedded-link',page,annotationId},controller.signal);
            controller.signal.throwIfAborted();
            const name=text(result.content.name);
            const location=text(result.content.page)+' / '+text(result.content.total);
            const dialog=element('dialog','pdf-scan-preview pdf-embedded-link-preview');
            dialog.setAttribute('aria-label',name);
            const heading=element('header');
            heading.append(element('span','',name+' · '+location),
              button(local(['关闭','Close']),()=>dialog.close(),'x'));
            const content=element('div','pdf-embedded-link-page');
            const image=element('img');
            image.src='data:image/png;base64,'+text(result.content.image);
            image.alt=name+' · '+location;
            content.append(image);
            dialog.append(heading,content);
            const close=()=>dialog.close();
            controller.signal.addEventListener('abort',close,{once:true});
            dialog.addEventListener('close',()=>{
              controller.signal.removeEventListener('abort',close);
              dialog.remove();
            },{once:true});
            documentRoot.append(dialog);
            dialog.showModal();
          }),
          page: pdf, snapshot, restore: pdfRestoreLocation, storage: app.storage(':pdf-view:' + id), signal: controller.signal,
          status: (page, count, label, zoom) => {
            pdfPageStatus.textContent = page + ' / ' + count + (label && label !== String(page) ? ' · ' + label : '');
            pdfZoomStatus.textContent = zoom + '%';
            pdfSlider.value=String(zoom);
            pdfZoomDown.disabled=zoom<=25;
            pdfZoomUp.disabled=zoom>=400;
            pdfSlider.setAttribute('aria-valuetext',zoom+'%');
          },
          readingQuality: quality=>{
            if (obj(snapshot.pdfAccess).copy===false) {
              pdfReadingQuality.hidden=false;
              pdfReadingQuality.dataset.state='copy-restricted';
              pdfReadingQuality.textContent=local(['复制受限','Copy restricted']);
              pdfReadingQuality.title=local(['当前 PDF 限制选文复制。可继续浏览，并在 PDF 保护设置查看权限。',
                'The PDF restricts text copying. Browse the pages and review permissions in PDF protection settings.']);
              return;
            }
            pdfReadingQuality.removeAttribute('title');
            pdfReadingQuality.hidden=!quality;
            if (!quality) return;
            pdfReadingQuality.dataset.state=quality.state;
            const caption=local(quality.caption);
            if (pdfReadingQuality.textContent!==caption) pdfReadingQuality.textContent=caption;
          },
          editing: editable && snapshot.pdfLegacyPageReorderOnly !== true,
          annotateReading: !editable && !tab.readOnly && !mode.disabled && snapshot.pdfReadOnly!=='signed' && obj(snapshot.pdfAccess).annotate!==false ? edits=>app.act(async()=>{
            const source=document;
            await switchDocumentMode();
            if (!source || document?.mode!=='edit' || document.id!==source.id || document.version!==source.version || document.cursor!==source.cursor) {
              throw new Error(local(['PDF 已变化，请重新选择要高亮的文字。','The PDF changed. Select the text to highlight again.']));
            }
            await applyCommand({edit:edits.length===1?edits[0]:{operation:'batch',edits}});
          }) : undefined,
          tool: () => {
            if (!editable) return 'general';
            return pdfSurface.tools.toolForTab(ribbon.querySelector<HTMLElement>('[data-office-tab][aria-selected="true"]')?.dataset.officeTab);
          },
          textOnly:()=>pdfSurface.tools.mode.textOnly,
          navigation: navContent,
          capturePage:obj(snapshot.pdfAccess).copy===false?undefined:pdfSurface.output.capturePage,
          offerOcr:editable&&obj(snapshot.pdfAccess).copy!==false?(region:boolean)=>{
            showPdfInspector('ocr');
            if(region)pdfOcr?.selectRegion();
          }:undefined,
          openSignatures:()=>app.act(pdfSurface.files.signatures),
          bookmarks:{...pdfSurface.navigation.bookmarks,
            ...(editable && snapshot.pdfCertifiedAnnotationsOnly!==true && snapshot.pdfLegacyPageReorderOnly!==true
              && obj(snapshot.pdfAccess).modify!==false ? {edit:(edit:Fields)=>{
                const location=pdfReader?.location();
                return applyCommand({edit},{ pdf: location ? {page:location.page,group:pdfSurface.navigation.pages.selected(),location} : undefined });
              }} : {})},
          commentPopups:pdfCommentVisibility,
          ...(editable ? { selectThumbnail: pdfSurface.navigation.pages.selectThumbnail } : {}),
          ...(editable && snapshot.pdfLegacyPageReorderOnly !== true ? {
            ready: (page,projection) => {
              if (page === pdf) {
                if (pdfReselect?.page === page) {
                  pdfTarget = editorUI.get('pdf').restorePdfSelection(pdfReselect, projection, snapshot.formFields) ?? pdfTarget;
                  pdfReselect = undefined;
                }
                scheduleRibbon();
              }
            },
            picked: value => {
              pdfReselect=undefined;
              pdfTarget=value;
              syncRibbon();
              pdfReader?.updateObjectClipOutline();
              pdfSurface.tools.applyBrush(value);
            },
            resetFieldAction: (fieldName, widgetId) => command({ edit: { operation: 'executeFormAction', fieldName, widgetId } }),
            fillField: (fieldName, value, selectedIndexes) => applyCommand({ edit: { operation: 'setFormFieldValue', fieldName, value, ...(selectedIndexes ? { selectedIndexes } : {}) } }),
            formFocus: { get: () => pdfSurface.tools.mode.widgetFocus, set: widget => { pdfSurface.tools.mode.widgetFocus = widget } },
            advanceFormFocus: (from,to) => { if (pdfSurface.tools.mode.widgetFocus===from) pdfReader?.focusFormWidget(to) },
            transformWidget: (field, widget, placement) => applyCommand({ edit: {
              operation: 'updateFormField', fieldId: field.id, widgetId: widget.id,
              x: placement.x, y: placement.y, width: placement.width, height: placement.height,
            } }),
            writeFreeText:obj(snapshot.pdfAccess).annotate!==false ? change=>change.operation==='addFreeTextAnnotation'
              ? pdfSurface.tools.addAnnotation(change) : applyCommand({edit:change}) : undefined,
            moveAnnotation: (pageNumber,annotation,placement) => {
              const geometry={x:placement.x,y:placement.y};
              if (annotation.subtype==='FreeText' && Array.isArray(annotation.rect)) {
                const [left,bottom,right,top]=annotation.rect as [number,number,number,number];
                const width=number(placement.width),height=number(placement.height);
                if (annotation.calloutBox || Math.abs(width-(right-left))>.001 || Math.abs(height-(top-bottom))>.001) {
                  return applyCommand({edit:{operation:'updateFreeTextAnnotation',pageNumber,annotationId:annotation.id,...geometry,width,height}});
                }
              }
              if (annotation.subtype==='Stamp') {
                return applyCommand({edit:{operation:'moveAnnotation',pageNumber,annotationId:annotation.id,...geometry,
                  width:placement.width,height:placement.height}});
              }
              if (annotation.subtype!=='Link' || !Array.isArray(annotation.rect)) {
                return applyCommand({edit:{operation:'moveAnnotation',pageNumber,annotationId:annotation.id,...geometry}});
              }
              const [left,bottom,right,top]=annotation.rect as [number,number,number,number];
              const width=number(placement.width),height=number(placement.height);
              const quads=annotation.quadPoints;
              const quadPoints=Array.isArray(quads) && quads.length ? quads.map((coordinate,index)=>index%2
                ? number(placement.y)+(coordinate-bottom)*height/(top-bottom)
                : number(placement.x)+(coordinate-left)*width/(right-left)) : undefined;
              return applyCommand({edit:{operation:'updateLinkAnnotation',pageNumber,annotationId:annotation.id,...geometry,width,height,quadPoints}});
            },
            exitLinkMode:()=>pdfSurface.tools.linkEditing(false),
            annotationSelection: () => pdfTarget.annotation ?? (pdfTarget.field ? obj(pdfTarget.field.widget) : undefined),
            editAnnotationVertices:(pageNumber,annotation,geometry)=>command({edit:{
              pageNumber,annotationId:annotation.id,...(annotation.intent==='FreeTextCallout'
                ? {operation:'updateFreeTextAnnotation',calloutElbow:geometry.slice(2,4)}
                : {operation:'updateShapeAnnotation',geometry}),
            }}),
            annotationBatch:()=>pdfReviewVisible && show('properties') && snapshot.pdfCertifiedAnnotationsOnly!==true
              && obj(snapshot.pdfAccess).annotate!==false ? selectedPdfAnnotations : undefined,
            objectSelection: () => pdfTarget,
            takeHistoryCaret: page => {
              const pending=pdfHistoryFocus;
              if (!pending || pending.page!==page || pending.revision!==viewerRevision) return;
              pdfHistoryFocus=undefined;
              const active=window.document.activeElement;
              if (!disposed && document?.revision===viewerRevision && app.activeEditorFile()?.resource===tab.resource
                && host.isConnected && !host.closest('[hidden]') && (active===pending.owner || active===window.document.body)) {
                return pending.caret;
              }
            },
            showObjectClips:()=>pdfObjectsVisible && pdfClipOutlines && show('properties'),
            editText: (edit,target) => {
              if (document?.revision !== viewerRevision) return Promise.reject(new Error(local(
                ['PDF 已修改，请重新选择文字','The PDF changed. Select the text again.'])));
              return applyCommand({edit},{ pdf: target ? {page:target.page,group:pdfSurface.navigation.pages.selected(),location:pdfReader?.location(),target} : undefined });
            },
            chooseReplacementFont(anchor,draft,source,target,signal,restore) {
              chooseFile(['选择可嵌入的 TrueType 字体','Choose an embeddable TrueType font'],anchor,['ttf'],async file=>{
                if (signal.aborted || document?.revision!==viewerRevision) return;
                editorUI.get('pdf').showPdfEmbeddedFont(tools,file,draft,target,source,pdfSurface.content.measure,{signal,restore});
              });
            },
            previewText: async (edit, signal) => {
              const result = await get({ view: 'inline-text-draft', edit }, signal);
              signal.throwIfAborted();
              if (result.document.revision !== viewerRevision || document?.revision !== viewerRevision) {
                throw new DOMException(local(['PDF 版本已变动', 'The PDF version changed']), 'AbortError');
              }
              return result.content;
            },
            transformTextBlock: async (pageNumber,blocks,change,offsets) => {
              const edits=blocks.flatMap((block,index)=>{
                const delta=offsets?.[index];
                return offsets && (!delta || Math.abs(delta.dx)+Math.abs(delta.dy)<.001) ? [] :
                  [{operation:'setTextBlockGeometry',pageNumber,target:block.target,...change,...delta}];
              });
              if(!edits.length)return;
              try { await applyCommand({edit:edits.length===1?edits[0]:{operation:'batch',edits}}); }
              catch (error) { app.act(() => { throw error }); throw error; }
            },
            cropImage:obj(snapshot.pdfAccess).modify!==false ? pdfSurface.objects.cropImage : undefined,
            replaceImage:obj(snapshot.pdfAccess).modify!==false ? pdfSurface.objects.replaceImage : undefined,
            transformImage: (pageNumber,image,placement) => applyCommand({edit:{operation:'setImagePlacement',pageNumber,
              imageName:image.name,target:image.editTarget,...placement}}),
          } : {}),
          select: page => {
            if (page !== pdfTarget.page) { pdfTarget = { page }; scheduleRibbon() }
            pdf = page;
            pdfQueue.focus(page);
            localStorage.setItem(savedPage, String(page));
          },
          read: async (page, signal, print, layers, printComments, printForms, assistive, printBox, prefetch) => {
            const result = await get({
              ...(assistive ? {view:'pdf-accessible-page'} : {}),
              page, ...(print ? { print: true, ...(printBox?{printBox}:{}), ...(printComments === false ? { printComments } : {}), ...(printForms===false ? {printForms} : {}) } : {}),
              ...(layers ? { baseLayerConfig: false, layerVisibility: layers } : {}),
            }, signal, prefetch?'prefetch':undefined);
            signal.throwIfAborted();
            const astRevision = obj(result.content.astRevision);
            if (result.document.revision !== viewerRevision || document?.revision !== viewerRevision ||
              typeof viewerAstRevision.documentId === 'string' &&
              (astRevision.documentId !== viewerAstRevision.documentId || astRevision.revision !== viewerAstRevision.revision)) {
              throw new DOMException(local(['PDF 版本已变动', 'The PDF version changed']), 'AbortError');
            }
            return result.content;
          },
          asset: async (resource, signal) => {
            const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource }, signal);
            return 'data:' + asset.mime + ';base64,' + asset.base64;
          },
        });
        pdfRestoreLocation = undefined;
        openPage = pdfReader?.jump;
        if (!editable) {
          const signatures = element('div', 'page-controls');
          signatures.append(button(local(['数字签名', 'Digital signatures']), () => app.act(pdfSurface.files.signatures), 'signature'));
          pageTools.append(signatures);
        }
        syncDisplay();
        break;
      }
    }
    if (document?.format === 'docx') wordPair.rebuild();
    syncWordFontWarning();
    syncRibbon();
    if (resumeGroupTab && grouping.ids().length) officeRibbon.activate('word-shapes');
  }
  function setWordBodyCount(count: number, selection = '', whole = false): void {
    wordBodyWords = count;
    const label = selection ? local(['字数 ', 'Words ']) + (whole ? count : editorUI.get('docx').countWordText(selection)) + '/' + count
      : local(['正文词数 ', 'Body words ']) + count;
    if (wordCountStatus.textContent !== label) wordCountStatus.textContent = label;
  }

  // The AST remains authoritative. A text-only projection can retain the
  // existing shaped runs when their entire formatting tree still matches.
  // Avoid invalidating layout for every table in a large editable root.
  function patchWordRunText(paragraph:HTMLElement, rendered:HTMLElement):boolean {
    const edits:{node:Text;value:string}[]=[];
    function compare(old:Node,next:Node):boolean {
      if (old instanceof Text && next instanceof Text) {
        if (old.data!==next.data) edits.push({node:old,value:next.data});
        return true;
      }
      if (!(old instanceof HTMLSpanElement && next instanceof HTMLSpanElement) ||
          old.attributes.length!==next.attributes.length || old.childNodes.length!==next.childNodes.length) return false;
      for (const attr of old.attributes) if (next.getAttribute(attr.name)!==attr.value) return false;
      for (let i=0;i<old.childNodes.length;i++) if (!compare(old.childNodes[i]!,next.childNodes[i]!)) return false;
      return true;
    }
    if (paragraph.childNodes.length!==rendered.childNodes.length) return false;
    for (let i=0;i<paragraph.childNodes.length;i++) {
      const child=paragraph.childNodes[i]!;
      if (!(child instanceof HTMLElement && child.classList.contains('word-run')) ||
          !compare(child,rendered.childNodes[i]!))return false;
    }
    for (const {node,value} of edits) node.data=value;
    return true;
  }
  function repaintWordText(paragraphId: string): boolean {
    if (!wordEditable() || !placeWordRange || !wordHistorySelection || wordEditing.typing.events.composing
      || wordPair.paired() || wordStoryEdit || wordDesignMode || wordBoxTool || pictureCrop || wordTableBorderMode || grouping.boxActive()) return false;
    const word = obj(snapshot.word);
    if (word.trackChanges === true || obj(obj(word.settings).documentProtection).enforcement === true
      || list(word.fields).some(field => !isWordPageField(field)) || list(word.comments).length || list(word.revisions).length
      || list(word.bookmarks).some(item => item.startParagraphId === paragraphId || item.endParagraphId === paragraphId)
      || documentRoot.querySelector('[data-word-float-plane], .word-column-guide')) return false;
    const block = list(word.blocks).find(item => item.id === paragraphId);
    const previous = wordNodes.get(paragraphId);
    const matches = editableWordFragments?.get(paragraphId) ??
      documentRoot.querySelectorAll<HTMLElement>('p[data-paragraph="' + CSS.escape(paragraphId) + '"]');
    const paragraph = matches[0];
    const isPlain = (value: Fields | undefined) => value?.type === 'paragraph' && !value.numberingId
      && typeof value.outlineLevel !== 'number' && !value.parentContentControlId && text(value.text)
      && !/[\t\r\n\f\v]/u.test(text(value.text))
      && list(value.runs).every(run => !run.field && !run.break && !run.noteReference && !run.revision && !run.contentControl
        && !run.math && !run.ruby && !run.image && !run.resourceId && !run.href);
    if (!block || !previous || !isPlain(block) || !isPlain(previous) || matches.length !== 1
      || !paragraph?.matches(':is(.office-page, .word-column) > p[data-word-paper-text]')
      || paragraph.querySelector('a, [data-word-inline-length], [data-word-control-run]')
      || paragraph.matches('[data-word-vertical-flow], [data-word-drop-cap], [data-word-continues], [data-word-fragment-start]')) return false;
    const page = paragraph.closest<HTMLElement>('.office-page');
    if (!page || page.hidden) return false;
    const numberOnPaper = Number(page.dataset.documentPage);
    const bounds = paragraph.getBoundingClientRect();
    const width = paragraph.scrollWidth;
    const [rendered] = wordBlocks([{ ...block, wordPageLayout: previous.wordPageLayout }],
      { word, markup: true, printing: false, deferredImages: false, floats: new Map(), textBoxFlows: editorUI.get('docx').emptyWordBoxFlows });
    if (!rendered) return false;
    // Keep the existing paragraph node so page, navigation and selection indices still refer to it.
    // Full pagination handles edits that change its footprint or cross a semantic boundary.
    if (paragraph.lang !== rendered.lang) paragraph.lang = rendered.lang;
    if (paragraph.style.lineBreak !== rendered.style.lineBreak) paragraph.style.lineBreak = rendered.style.lineBreak;
    if (paragraph.style.overflowWrap !== rendered.style.overflowWrap) paragraph.style.overflowWrap = rendered.style.overflowWrap;
    const reusedRun = patchWordRunText(paragraph,rendered);
    if (!reusedRun) paragraph.replaceChildren(...rendered.childNodes);
    const sameWordRun = reusedRun && list(block.runs).length===1 && paragraphId===wordTarget.paragraph?.id
      && wordTarget.start===wordTarget.end && !wordTarget.listRange && !wordTarget.cellRange
      && wordHistorySelection.start.paragraphId===wordHistorySelection.end.paragraphId
      && wordHistorySelection.start.offset===wordHistorySelection.end.offset;
    const measured = paragraph.getBoundingClientRect();
    if (measured.height !== bounds.height || measured.width !== bounds.width || paragraph.scrollWidth > width) return false;
    wordSearch.invalidate();
    lastFoundText = '';
    wordCopySelection?.clear();
    setWordBodyCount(wordBodyWords + editorUI.get('docx').countWordParagraph(block) - editorUI.get('docx').countWordParagraph(previous));
    wordNav.invalidate(numberOnPaper);
    refreshWordFormattingMarks?.();
    wordEditing?.proofing.active?.refresh();
    const paints=ribbonPaints;
    placeWordRange(wordHistorySelection, true);
    wordReports.schedule();
    wordHistorySelection = undefined;
    restoreWordSelection = false;
    if (ribbonPaints===paints) {
      if (ribbonFrame) cancelAnimationFrame(ribbonFrame);
      ribbonFrame=0;
      syncRibbon(sameWordRun);
    }
    return true;
  }

  function wordViewportAnchor(): WordViewportAnchor | undefined {
    const viewport = documentRoot.getBoundingClientRect();
    for (const paragraph of documentRoot.querySelectorAll<HTMLElement>('[data-paragraph]')) {
      if (paragraph.closest('[hidden], [data-word-repeated-header], .word-page-story, .word-page-notes')) continue;
      const box = paragraph.getBoundingClientRect();
      if (!box.height || box.bottom <= viewport.top + 8 || box.top >= viewport.bottom) continue;
      const id = paragraph.dataset.paragraph;
      if (id) return { id, offset: editorUI.get('docx').wordFragmentStart(paragraph), top: box.top - viewport.top };
    }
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

  function observeSlideRevision(state: View): void {
    if (state.format !== 'pptx' || state.revision < Number(documentRoot.dataset.currentDocumentRevision ?? -1)) return;
    documentRoot.dataset.currentDocumentRevision = String(state.revision);
    if (state.astRevision !== undefined) documentRoot.dataset.currentAstRevision = String(state.astRevision);
  }

  function cancelSlidePreviewRetry(): void {
    if (slidePreviewRetry !== undefined) window.clearTimeout(slidePreviewRetry);
    slidePreviewRetry = undefined;
    slidePreviewRetryDelay = 100;
  }

  function retrySlidePreview(): void {
    if (disposed || slidePreviewRetry !== undefined) return;
    slidePreviewRetry = window.setTimeout(() => {
      slidePreviewRetry = undefined;
      if (disposed) return;
      if (busy) { retrySlidePreview(); return }
      app.act(document ? watch : load);
    }, slidePreviewRetryDelay);
    slidePreviewRetryDelay = Math.min(2_000, slidePreviewRetryDelay * 2);
  }

  function relabelPdfView(): void {
    if (disposed || busy || document?.format !== 'pdf' || pdfViewLanguage === app.language || !pdfReader
      || pdfReader.hasTextEdit() || documentRoot.matches('[data-pdf-drawing],[data-pdf-cropping],[data-pdf-markup]')
      || documentRoot.querySelector('.pdf-note-placement,.pdf-widget-placement,.pdf-link-placement')) return;
    const focused = window.document.activeElement;
    if (focused instanceof HTMLElement && documentRoot.contains(focused) && focused.matches('input,textarea,select,[contenteditable]')) return;
    pdfRestoreLocation = pdfReader.location();
    pdfReselect = pdfTarget;
    delete mode.dataset.selected;
    find.placeholder = app.tr('search');
    find.setAttribute('aria-label',find.placeholder);
    updateIconButton(quickSave,app.tr('save'),'save');
    updateIconButton(undo,app.tr('undo'),'undo-2');
    updateIconButton(redo,app.tr('redo'),'redo-2');
    pdfSurface.navigation.relabel();
    pdfSurface.find.relabel(()=>{controls();content()});
  }
  const pdfLanguageObserver = new MutationObserver(relabelPdfView);
  pdfLanguageObserver.observe(window.document.documentElement,{attributes:true,attributeFilter:['lang']});
  viewEvents.signal.addEventListener('abort',()=>pdfLanguageObserver.disconnect(),{once:true});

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
      const editingContext: WordEditingContext = {
        tab, ribbon, stopPlacement: cancelWordObjectBox, hideFormatBar: () => closeWordFormatBar?.(),
        get page() { return wordPage },
        openPage: page => openPage?.(page),
        commitInline: commitInlineWordInput,
        refreshStatus: () => { wordStatus?.refresh(); scheduleRibbon() },
        app, host, documentRoot, lifetime: viewEvents.signal, paragraphs, wordSurface, wordTarget,
        wordEditable, currentWordRange, read: get,
        get inStory() { return Boolean(wordStoryEdit) },
        get reviewMode() { return wordReview.mode },
        get pending() { return pendingMutation },
        formsProtected: wordFormsProtected, overtype: () => wordStatus.overtype(), scheduleRibbon,
        restore: range => { placeWordRange?.(range) },
        history: direction => command({direction}),
        positions: revision => app.api('document.status', {...scope, wordFromRevision: revision}),
        reload: movement => load(true, undefined, movement),
        enqueue: prepareWord => applyCommand({}, { prepareWord }),
        get model() { return obj(snapshot.word) },
        get document() { return document },
        get selection() { return paperSelection },
        reveal: range => placeWordRange?.(range, true),
        refreshMenu: () => wordWindowCommands?.sync(true),
        write: (edit, selection) => applyCommand(edit, { word: selection }),
      };
      wordEditing = word.createWordEditing(editingContext);
      actions.prepend(wordEditing.typing.recovery);
      status.insertBefore(wordEditing.proofing.control, wordDirtyStatus);
      wordReports = word.createWordPaperReports({
        root: documentRoot,
        revision: () => !disposed && document?.format === 'docx' ? document.revision : undefined,
        prefix: () => wordPrefix,
        provisional: () => measuredDuringFontLoad,
        screen: () => wordEditing.typing.events.composing || !documentRoot.isConnected || wordMailMerge?.previewing
          ? undefined : { pages: wordPapers, roots: wordWindow?.roots() ?? wordPapers },
        environment: () => ({ review: wordReview.mode, layout: wordLayout, marks: show('marks'),
          fontEpoch, profile: wordLayoutProfile, typography: wordTypography }),
        readingRange: () => wordEditable() ? undefined : wordSurface.visibleTextRange(),
        send: fields => get(fields),
      });
      wordFold = word.mountWordPropertyFold(propertiesTitle, inspector, local, () => {
        const range = currentWordRange();
        syncDisplay();
        if (range) placeWordRange?.(range, false);
      });
      wordSearch = word.createWordSearch({
        app, host, documentRoot, signal: viewEvents.signal, tools, wordTarget, wordNodes, wordEditable,
        currentWordRange, visibleWordAnchor: wordSurface.visibleAnchor,
        word: () => obj(snapshot.word), revision: () => document?.revision, editingStory: () => wordStoryEdit,
        navigationFind: () => wordNav.mode === 'find' && !navigation.hidden ? wordNav.find : undefined,
        refreshNavigation: () => wordNav.refreshSearch(),
        place: range => placeWordRange?.(range, true),
        stream: () => wordWindow, page: () => wordPage, papers: () => wordPapers,
        openPage: page => openPage?.(page), selectComment: id => wordComments.select(id),
        found: value => { lastFoundText = value; }, edit: command => applyCommand({ command }),
      });
      wordPageEditor = word.createWordPageEditor({
        app, host, documentRoot, wordView, currentWordRange, wordEditable, wordFocusElement: wordSurface.focusElement,
        word: () => obj(snapshot.word), editing: () => wordStoryEdit, pages: () => wordPapers,
        page: () => wordPage, section: () => wordFocus.section,
        paragraphIndex: id => wordPageStoryParagraphs.get(id)?.index,
        register(id,block,target,index) {
          wordNodes.set(id, { ...block, id });
          wordPageStoryParagraphs.set(id, { target, index });
        },
        select: (id,offset) => { wordHistorySelection = editorUI.get('docx').wordParagraphSelection(id,offset,offset); },
        enter(region, editing, id, offset) {
          wordSearch.changeStory(region);
          wordEditing.typing.current = undefined;
          wordStoryEdit = { ...editing,
            bodyRange: wordStoryEdit?.bodyRange ?? wordBodyRange ?? currentWordRange(),
            bodyScroll: wordStoryEdit?.bodyScroll ?? { top: documentRoot.scrollTop, left: documentRoot.scrollLeft } };
          wordHistorySelection = editorUI.get('docx').wordParagraphSelection(id, offset, offset);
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
        placeWordRange: range => placeWordRange?.(range, true),
        searchOpen: () => wordSearch.open, searchSource: wordSearch.source,
        advancedWordSearch: wordSearch.advanced, dismissWordSearch: wordSearch.dismiss, focusMissingReference, followWordLink,
      });
      wordLayoutProfile = word.docxLayoutProfiles.standard;
      officeRibbon.attachWord(word.wordQuickAccess);
      wordCopySelection = word.createWordCopySelection(app, documentRoot, { edit: editCollectedWordRanges,
        locked: ranges=>{
          const word=obj(snapshot.word);
          const protection=obj(obj(word.settings).documentProtection);
          if (!protection.enforcement) return 0;
          const allowed=editorUI.get('docx').wordRangePermission(word);
          return ranges.filter(range=>{
            const start=editorUI.get('docx').wordPaperPoint(documentRoot,range.startContainer,range.startOffset);
            const end=editorUI.get('docx').wordPaperPoint(documentRoot,range.endContainer,range.endOffset);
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
      wordCollectedStatus.addEventListener('click', ()=>wordCopySelection.open(wordCollectedStatus));
      paperSelection = word.mountWordPaperSelection({
        keys: {
          view: wordView,
          get markup() { return wordReview.mode === 'markup' },
          get typing() { return wordEditing.typing.current?.format },
          get cropping() { return pictureCrop },
          get equations() { return equations },
          get storyEditor() { return wordPageEditor },
          get boxActive() { return grouping.boxActive() },
          selectAll: () => selectWordScope('all'),
          cancelCrop: () => closeWordPictureCrop(),
          applyCrop: applyWordPictureCrop,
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
          clearCopy: () => wordCopySelection?.clear(),
          closeStory: closeWordPageStory,
          navigate() { wordEditing.typing.navigate() },
        },
        revealPage(page) { if (page !== wordPage) openPage?.(page) },
        panel: host, groupMembers: () => grouping.ids(),
        app, documentRoot, signal: viewEvents.signal, paragraphs, wordTarget, wordCarets: wordEditing.paragraph.carets,
        wordPictures, wordGraphics, originalPictures, surface: wordSurface, focus: wordFocus,
        get file() { return document },
        get model() { return obj(snapshot.word) },
        get pages() { return wordPapers },
        get review() { return wordReview },
        get story() { return Boolean(wordStoryEdit) },
        get composing() { return wordEditing.typing.events.composing },
        get restoring() { return Boolean(switchingMode && restoreWordSelection) },
        get brush() { return wordEditing.painter.current },
        wordEditable, schedulePaperPositions: wordReports.schedule, paintWordPageStatus, scheduleRibbon, syncRibbon,
        equationAt: node => equations.address(node),
        updateCount: (selection, whole) => setWordBodyCount(wordBodyWords, selection, whole),
        placePictureTools, syncWordLanguage: wordEditing.proofing.sync, refreshRulers: () => refreshWordRulers?.(),
        refreshSelection() {
          if (ribbonFrame) cancelAnimationFrame(ribbonFrame);
          ribbonFrame = 0;
          syncRibbon();
        },
        beginPointer(story, element) {
          wordEditing.typing.navigate();
          if (story && !wordStoryEdit) wordBodyRange = currentWordRange();
          if (pictureCrop && !pictureCrop.frame.contains(element)) closeWordPictureCrop();
        },
        rememberMode(revision, range) {
          wordModeSelection = { revision, range };
          if (wordEditable()) wordHistorySelection = range;
        },
        place: (range, reveal) => placeWordRange?.(range, reveal),
        prepareWordQuickAction, stopBrush: () => wordEditing.painter.set(),
        applySelection: (command, before, after) => applyCommand({ command }, { word: { before, after } }),
        activate: tab => officeRibbon.activate(tab),
        local, tools, command, pen: wordTablePen,
        get borderPreview() { return previewTableBorder },
        get formatBar() { return closeWordFormatBar },
        set formatBar(close) { closeWordFormatBar = close },
        get drawing() { return Boolean(wordBoxTool || wordTableBorderMode || wordEditing.painter.current) },
        get interaction() { return wordEditing.typing.interaction },
        get typography() { return wordTypography },
        currentWordRange, refine: (cursor, range) => wordSelectionHistory.refine(cursor, range),
        canTransfer: range => Boolean(wordEditing.clipboard.selection(range)),
        pasteText: (data, target, before) => wordEditing.clipboard.paste('source', data, {
          paragraphId: target.paragraphId, startOffset: target.offset, endOffset: target.offset,
        }, before),
        flushWordRibbon, showWordFormatBar,
      });
      wrapPreview = editorUI.get('docx').wordFloatingWrapPreview();
      grouping = editorUI.get('docx').wordGroupSelection(documentRoot, active => {
        syncRibbon();
        if (active) {
          const ids=grouping.ids();
          officeRibbon.activate(ids.length===1 && wordPictures.has(ids[0]!)?'picture':'word-shapes');
        }
        if (wordObjectInspector && !properties.hidden) renderInspector();
      }, () => wordEditable() && obj(snapshot.word).trackChanges !== true
        && obj(obj(obj(snapshot.word).settings).documentProtection).enforcement !== true,
      caption => officeLabel(app, caption), native => command({ command: native }), {
        picture: node => {
          window.getSelection()?.removeAllRanges();
          paperSelection.selectWord(node);
          officeRibbon.activate('picture');
        },
        cells: (first,last) => {
          const range=editorUI.get('docx').wordCellRange(first,last,true);
          if (range) paperSelection.selectWordCells(last,range);
        },
      });
      previewTableBorder = editorUI.get('docx').wordTableBorderPreview(documentRoot);
      equations = word.createWordEquationEditor({
        app, tools, documentRoot, wordNodes, word: () => obj(snapshot.word), wordEditable, applyCommand,
        selection: () => wordFocus.equation, term: () => wordFocus.term,
        place: range => Boolean(placeWordRange?.(range, true)),
        page: page => { if (page !== wordPage) openPage?.(page) },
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
        wordViewportToRestore = wordViewportAnchor();
        wordReview.setMode(value);
        await load();
        if (document.revision !== revision) return;
        if (value === 'markup' && markupSelection?.revision === revision) {
          placeWordRange?.(markupSelection.range, true);
          markupSelection = undefined;
        } else if (range && ends && ends[0] === textAt(range.start) && ends[1] === textAt(range.end)) {
          placeWordRange?.(range, true);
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
          editing: document?.mode === 'edit', pages: wordLayout === 'pages', wordTypography, wordLayoutProfile,
          wordFieldCodes, wordIndexMarks, wordDesignMode, previewing: wordMailMerge?.previewing, marks: show('marks'),
        }),
        signal: () => request?.signal,
        picture: pic,
        editor: {
          documentRoot, wordReview, wordEditable, formsProtected: wordFormsProtected,
          index: { wordNodes, wordTextBoxParagraphs, wordPictures, wordGraphics, wordControlParagraphs },
          applyCommand, command, selectWord: paperSelection.selectWord, syncRibbon, activateDiagram: () => officeRibbon.activate('word-diagram'),
          clipboardStyles: wordEditing.clipboard.styles, controls: mountWordPaperControls, boxParagraphId: editorUI.get('docx').wordBoxParagraphId,
          selectedPicture: () => text(wordTarget.picture?.drawingId), crop: startWordPictureCrop,
          wrapActions: image => word.wordPictureWrapActions(wordView, image, true), anchorParagraphAt: wordAnchorParagraphAt,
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
        render: (viewport,other) => renderWordPapers(other ?? obj(snapshot.word),viewport,other ? true : wordReview.mode === 'markup',true,true),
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
          if (wordEditable()) placeWordRange?.(editorUI.get('docx').wordParagraphSelection(paragraph,offset,offset),true);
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
        const page=wordPapers[(wordFocus.page?.index??wordPage)-1];
        return {
          page,sections:list(obj(snapshot.word).sections).map(s=>text(s.id)),
          section:wordFocus.page?wordSurface.sectionAt(wordSurface.focusElement())??page?.dataset.wordSection:page?.dataset.wordSection,
          track:obj(snapshot.word).trackChanges===true,
          enabled:document?.format==='docx' && document.mode==='edit' && !wordPageStatus.hidden,
        };
      },anchor=>{
        const target=anchor.dataset.wordStatus;
        if(target==='number')locateWordTarget(anchor);
        else wordView.wordNavigationPane?.(target==='section'?'sections':'outline');
      },openWordCount,wordFileReturn,wordEditing.proofing.live);
      paperPen = editorUI.get('docx').bindWordPen(documentRoot,ribbon,viewEvents.signal,()=>wordEditable() && !obj(snapshot.word).trackChanges,
        () => officeRibbon.activate('review',true), command=>app.act(()=>tools.dispatch(command)));
      stylesPane = editorUI.get('docx').wordStylePane(tools,workspace,wordPreferenceKey+':style-pane');
      wordMailMerge = editorUI.get('docx').createWordMailMerge(wordView, {
        shadeFields: visible => documentRoot.toggleAttribute('data-word-merge-shading',visible),
        rememberSelection: () => {
          const range=currentWordRange(), revision=document?.revision;
          if (!range) return;
          return ()=>requestAnimationFrame(()=>{
            if (!disposed && document?.revision===revision && wordEditable()) placeWordRange?.(range,true);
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
        placeWordRange?.(at, true);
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
          if (wordNodes.has(first)) placeWordRange?.(editorUI.get('docx').wordParagraphSelection(first,0,0),true);
          syncRibbon();
          officeRibbon.activate('reference');
          documentRoot.querySelector<HTMLElement>('[data-paragraph="'+CSS.escape(first)+'"]')?.scrollIntoView({block:'center'});
        };
        if (!tables.length) { app.alert(local(['请先在引用页插入目录。','Insert a table of contents on the References tab.']));return }
        if (tables.length===1) {visit(tables[0]!);return}
        app.popups.menu(anchor,tables.map((table,i)=>({label:local(['目录 ','Contents '])+(i+1)+' · '+text(table.instruction),run:()=>visit(table)})));
      });
      wordWindowCommands = word.createWordWindowCommands(editingContext, wordEditing, {
        wordView, wordSearch, wordReview, wordPageEditor, stylesPane, officeRibbon, undo, redo,
        fileCommands, wordTemplateChoice, properties: wordDetails('properties'), encryptCopy,
        selectAll: () => selectWordScope('all'), compare: chooseWordComparison,
        closeStory: closeWordPageStory, showFootnote: showWordFootnote,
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
      const shared: WorkbookContext = {
        documentRoot, lifetime: viewEvents.signal, scope, storage: savedSheet, tab, pictureUrl,
        get remoteRevision() { return remoteRevision },
        app, host, ribbon, sheets, commitInput, scheduleRibbon, read: get,
        get document() { return document },
        get selection() { return sheetTarget },
        get grid() { return sheetView },
        get signal() { return request?.signal },
        get workbook() { return obj(snapshot.workbook) },
        get pending() { return pendingMutation },
        dispatch: command => tools.dispatch(command),
        write: (command, selection, input, origin) => applyCommand({ command }, { sheet: selection, sheetInput: input, sortOrigin: origin }),
      };
      const ui = editorUI.get('xlsx');
      sheetInspector = ui.createSheetInspector(shared, inspector, local);
      workbookSurface = ui.createWorkbookSurface({
        shared, view, officeRibbon, workspace, syncRibbon, file: readOfficeFile,
        current: () => sheet, companion: () => companion, reference: referenceAction,
        search: {
          find, documentRoot,
          openPage: page => openPage?.(page),
          found: query => { lastFoundText = query },
        },
        selected(value) {
          sheetTarget = value;
          sheetPresence.notify();
        },
        select(index) {
          if (sheet !== index) sheetNavigationVersion++;
          sheet = index;
          localStorage.setItem(savedSheet,String(index));
          companion?.primaryChanged();
          renderInspector();
        },
      });
      zoomEdits = ui.worksheetZoomEdits();
      if(app.localRuntime)editorUI.get('xlsx').bindSheetWindow(tab,viewEvents.signal,remoteSheetChange);
      const { connectSheetPresence, nativeSheetGroup } = editorUI.get('xlsx');
      sheetPresence = connectSheetPresence({
        signal: viewEvents.signal,
        request: (fields, leave) => app.api('document.sheetPresence', { ...scope, ...fields, windowGroup:nativeSheetGroup() }, undefined, leave),
        view: () => document?.format === 'xlsx' && sheetView && !disposed ? {
          revision: document.revision, selection: sheetView.selectionAnchor(),
          name: app.state?.account?.profile?.name ?? readWordFieldProfile().name,
        } : undefined,
        paint: peers => sheetView?.setParticipants(peers),
        changed: remoteSheetChange,
      });
    }
    if (format === 'pptx') {
      deckEditor = editorUI.get('pptx').createPresentationEditor({
        app, tab, scope, view, lifetime: viewEvents.signal, pictureUrl,
        panes: {
          host, documentRoot, workspace, navigation, navContent, center, notes, properties, inspector, ribbon, reading,
          ruler, propertiesTitle, find, findField, slideSummaryStatus,
        },
        commands: {
          officeRibbon, mode, undo, redo, fileCommands, shortcutPrefix, syncRibbon, scheduleRibbon,
          searchForm, printDocument, saveCurrentAs, protectPresentationCopy, referenceAction,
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
        get typography() { return slideTypography },
        display, displayKey, syncDisplay, renderInspector, syncFontWarning: syncWordFontWarning,
        syncDraftStatus: syncSlideDraftStatus, watch, load, content, read: get, apply: applyCommand, command, commitInput,
        flush: flushSlideEdits, image: run => runSlideTask('image', run), download: downloadDocumentResource,
      });
      bar.insertBefore(deckEditor.views.status, wordStatusTools);
    }
    if (format === 'pdf') {
      const pdfUI = editorUI.get('pdf');
      const pdfHost = {
        app, host, documentRoot, find, read: get, lifetime: viewEvents.signal, referenceAction,
        scope, localFile: Boolean(tab.localFile), showReviewAnnotation,
        get draftDirty() { return pdfDraftDirty },
        selectedPages: () => pdfSurface.navigation.pages.selected(),
        get document() { return document?.format === 'pdf' ? document : undefined },
        get snapshot() { return snapshot },
        get signal() { return request?.signal },
        get pending() { return pendingMutation },
        get page() { return pdf },
        get selection() { return pdfTarget },
        get reader() { return pdfReader },
        commit: () => pdfReader?.commitTextEdit(),
        found(query: string) { lastFoundText = query },
        openPage(page: number) { openPage?.(page) },
        apply: (edit: Fields, destination?: PdfPageDestination) => applyCommand({ edit }, { pdf: destination }),
        status: (signal: AbortSignal) => app.api<View>('document.status', scope, signal),
        pageCaption: (page: number) => pdfSurface.navigation.pages.caption(page),
        commandControl: officeRibbon.commandControl,
        runCommand: officeRibbon.runCommand,
        view, tab, ribbon, selectionStatus: pdfSelectionStatus,
        activate: officeRibbon.activate, syncRibbon, scheduleRibbon,
        print: printDocument, showInspector: showPdfInspector, compare: choosePdfComparison, previewOffice: previewPdfOffice,
        toggleReview: togglePdfReviewVisibility,
        get reviewVisible() { return pdfReviewVisible },
        get reviewAuthor() { return pdfReviewAuthor },
        get hideReview() { return hidePdfReview },
        reviewDisplay: pdfReviewDisplay, selectedAnnotations: selectedPdfAnnotations,
        showObjects() { showPdfInspector(false); pdfObjectsVisible=true; renderInspector() },
        choose: chooseFile,
        select(target: PdfSelection) { pdfTarget = target; syncRibbon() },
        refresh: renderInspector,
        reveal() { if (!show('properties')) toggle('properties'); else renderInspector() },
        officePages: (file: OfficeFile, signal: AbortSignal) => projectOfficePages(app, scope, file, Boolean(tab.localFile), editorUI, signal),
      };
      pdfSurface = pdfUI.createPdfWorkspace(pdfHost, {
        navigation, navContent, workspace, syncDisplay, load,
        resource: (resource, revision, signal) => app.api('document.resource', { ...scope, resource, revision }, signal),
      });
      workspace.append(pdfSurface.find.root);
      pdfReadingQuality.before(pdfSurface.find.navigation,pdfSurface.find.source);
      pdfContext = pdfUI.createPdfContext(local);
      host.insertBefore(pdfContext.root, ruler);
      pdfQueue = new (pdfUI.PdfWorkQueue)();
    }
    mountedFormat = format;
  }

  async function load(preservePdfTextDraft = false, textUpdate?: { revision: number; paragraph?: string; update: View & {change?: Parameters<typeof patchWordProjection>[5]} },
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
      if (preservePdfTextDraft && value.document.format === 'pdf' && pdfReader?.hasTextEdit()) return;
      if (document?.format === 'docx' && value.document.revision < Math.max(document.revision, textUpdate?.revision ?? 0)) return;
      if (document?.format === 'xlsx' && value.document.revision < document.revision) return;
      if (preservePdfTextDraft && document?.format === 'xlsx' && sheetView && value.document.revision > document.revision) {
        if (sheetView.hasDraft()) return;
        const before = sheetView.selectionAnchor();
        const navigation = sheetNavigationVersion;
        if (before) {
          const selection = await sheetPresence.remap(before, document.revision, value.document.revision);
          if (disposed || generation !== sequence || controller.signal.aborted || sheetView.hasDraft()) return;
          sheetHistoryAnchor = { selection, navigation };
        }
      }
      if (value.document.format === 'pptx' && value.document.revision < Number(documentRoot.dataset.currentDocumentRevision ?? -1)) {
        retrySlidePreview();
        return;
      }
      const changed = document?.revision !== value.document.revision
        || value.document.format === 'pptx' && value.content.revision !== snapshot.revision;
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
      if (value.document.format === 'pptx') {
        const fontSources = list(obj(value.content.presentation).embeddedFonts);
        if (fontSources.length && (changed || !slideTypography)) {
          documentRoot.dataset.slideFontsPending = String(value.document.revision);
        }
        const typography = changed || !slideTypography
          ? await editorUI.get('pptx').readSlideTypography(fontSources, resource =>
            app.api<{ base64: string }>('document.resource', { ...scope, resource, revision: value.document.revision }, controller.signal))
          : undefined;
        const latest = await app.api<View>('document.status', scope, controller.signal);
        if (disposed || controller.signal.aborted || generation !== sequence) return;
        observeSlideRevision(latest);
        const inline = deckEditor.inlineEditor();
        if (preservePdfTextDraft && latest.mode === 'edit' && (inline || notes.contains(window.document.activeElement))) {
          // A save response or status poll must not replace a new inline
          // editor mounted during the request. Its commit rechecks the source.
          // A formatting command can also restore an untouched selection
          // during save. Acknowledge that save without remounting the box.
          if (document && !inline?.hasDraft() && !latest.dirty && latest.revision === lastAcceptedSlideRevision) {
            document = { ...document, dirty: false, cleanCursor: latest.cleanCursor };
            syncSlideDraftStatus();
          }
          return;
        }
        if (latest.revision !== value.document.revision || latest.astRevision !== undefined
          && latest.astRevision !== value.content.revision) {
          retrySlidePreview();
          return;
        }
        if (typography) {
          for (const face of slideTypography?.faces ?? []) window.document.fonts.delete(face);
          for (const face of typography.faces) window.document.fonts.add(face);
          slideTypography = typography;
        }
        value.document.astRevision = latest.astRevision ?? (typeof value.content.revision === 'number' ? value.content.revision : undefined);
      }
      if (changed && !textOnly) { pictures?.clear(); deckEditor?.media.resources.reset() }
      const restorePresentation = value.document.format === 'pptx' ? deckEditor.prepareReload(value) : undefined;
      if (!document && value.document.format === 'docx') {
        wordHistorySelection = recoverWordRange(value.document.revision);
        if (!wordHistorySelection && !value.document.path && value.document.mode==='edit') {
          const blocks=list(obj(value.content.word).blocks);
          const first=blocks[0];
          if (blocks.length===1 && first?.id && first.type==='paragraph' && !text(first.text))
            wordHistorySelection=editorUI.get('docx').wordParagraphSelection(text(first.id),0,0);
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
          wordHistorySelection = { ...range, start, end };
          // An Agent command knows its edit site, not the user's live caret.
          // Keep the viewer's own endpoints for one identified history step.
          // A page break or section change may move the whole selection
          // without changing any text offsets. Its history step still needs
          // the viewer's range when undo rebuilds the paper.
          if (movement.to === movement.from + 1 &&
              value.document.cursor === document.cursor + 1) {
            wordSelectionHistory.record(value.document.cursor, range, wordHistorySelection);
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
      if (document.format === 'pptx') {
        deckEditor.syncPlayback();
        observeSlideRevision(document);
        documentRoot.dataset.previewDocumentRevision = String(document.revision);
        if (document.astRevision !== undefined) documentRoot.dataset.previewAstRevision = String(document.astRevision);
        cancelSlidePreviewRetry();
      }
      if (document.format === 'docx' && wordReview.displayMode !== 'markup') {
        if (list(obj(snapshot.word).revisions).length || list(obj(snapshot.word).comments).length) {
          wordReview.resetEmptyDisplay();
        } else if (wordReview.mode !== 'markup') wordReview.setMode('markup');
      }
      if (document.format === 'pdf' && pdfTarget.annotation) {
        const annotation = list(snapshot.annotationIndex).find(item => item.id === pdfTarget.annotation?.id);
        if (annotation) pdfTarget = { ...pdfTarget, annotation };
        else pdfTarget = { page: pdf };
      }
      const restored=document.format==='pdf'?pdfTabViews.get(tab):undefined;
      if(restored)pdfTabViews.delete(tab);
      const sameTab=restored && restored.id===id && restored.mode===document.mode;
      const sameRevision=!!sameTab && restored.revision===document.revision;
      if(sameTab){
        restoredPdfRibbon=restored.ribbon;
        if(sameRevision)pdfRestoreLocation=restored.location;
        if(sameRevision)pdf=pdfRestoreLocation?.page??restored.target.page;
        pdfSurface.tools.mode.filling=restored.filling;
        pdfSurface.navigation.section=restored.section;
        pdfTarget=sameRevision && restored.target.page===pdf?restored.target:{page:pdf};
      }
      // A verified single-paragraph patch cannot change the view mode,
      // protection or pane settings. Keep command targets synchronous but
      // avoid invalidating the surrounding workspace before measuring text.
      if (!sameWordView) controls();
      if (!textOnly || !textUpdate?.paragraph || !repaintWordText(textUpdate.paragraph)) {
        if (sameWordView) controls();
        content();
      } else if (sameWordView) {
        app.markTabDirty(tab, document.dirty);
        paintWordSaveStatus();
      }
      if (sameTab && !await pdfSurface.find.restore(restored.search,sameRevision,controller.signal)) return;
      revealDocumentReference();
      if (document.format==='xlsx' && document.mode==='edit') {
        workbookSurface.search.resume(id);
      }
      restorePresentation?.(changed);
    } catch (error) {
      if (!controller.signal.aborted) {
        if (document?.format === 'pptx') retrySlidePreview();
        throw error;
      }
    } finally {
      if (generation === sequence) {
        delete documentRoot.dataset.slideFontsPending;
        busy = false;
        relabelPdfView();
        app.act(refresh.resume);
      }
    }
  }
  const editingInput = () => {
    const active = window.document.activeElement;
    // The paper host retains focus after a committed command. Only an uncommitted
    // composition or an actual form input must defer an incoming DOCX revision.
    if (document?.format === 'docx' && active === documentRoot) return wordEditing.typing.events.composing;
    // Restoring focus after undo or Tab must not pin an unedited widget to
    // an old AST revision when another editor publishes a new value.
    if (document?.format === 'pdf' && active && !pdfReader?.hasTextEdit() && pdfReader?.canRefreshWidget(active)) return false;
    return Boolean(sheetView?.hasDraft() || pdfReader?.hasTextEdit() || document?.format === 'pptx' && deckEditor.inlineEditor() || active instanceof HTMLElement && host.contains(active)
      && (active.matches('.document-inline-input, .office-properties :is(input, textarea, select)')
        || documentRoot.contains(active) && !active.matches('.worksheet-grid[data-entry-mode="ready"] .worksheet-cell-input')
          && (active.isContentEditable || active.matches('input,textarea,select'))));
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
      const hadSlideEditor = document.format === 'pptx' && Boolean(deckEditor.inlineEditor());
      const from = document.revision;
      const state = await app.api<View & {wordPositionChanges?:readonly WordPositionChange[]}>('document.status',
        { ...scope, checkSource, keepDraft, ...(document.format==='docx' ? {wordFromRevision:from} : {}) });
      if (disposed) return;
      if (checkSource) {
        sourceDeferred = keepDraft && state.sourceState === 'changed';
        const message = state.pdfSourceChange==='replaced' ? local(['同名 PDF 已替换，当前编辑仍保留','PDF replaced at the same path. Your edits are retained.'])
          : state.pdfSourceChange==='companion-missing' ? local(['PDF 配套交叉引用文件已移除，请恢复原文件','The PDF cross-reference file is missing. Restore the original file.'])
          : state.pdfSourceChange==='companion-changed' ? local(['PDF 配套交叉引用文件已更改，请恢复或重新打开','The PDF cross-reference file changed. Restore it or reopen the PDF.'])
          : state.sourceState === 'missing' ? app.tr('fileMissingOnDisk')
          : state.sourceState === 'changed' ? app.tr('fileChangedOnDisk') : '';
        sourceStatus.hidden = !message;
        sourceStatus.title = sourceStatus.textContent = message;
      }
      if (state.revision < document.revision) return;
      const lostSlideEdit = document.format === 'pptx' && document.mode === 'edit' && state.mode === 'read';
      if ((keepDraft || editingInput()) && !lostSlideEdit) {
        if (document.format === 'pptx' && state.revision > document.revision) {
          // Preserve the user's draft. On close, resumeSlideProjection uses
          // the observed revision to decide whether to refresh the canvas.
          if (deckEditor.inlineEditor()) observeSlideRevision(state);
          else if (hadSlideEditor) return refresh.request();
        } else if (document.format !== 'pptx' && (state.revision > document.revision ||
            state.astRevision !== undefined && state.astRevision !== document.astRevision)) {
          return refresh.request();
        }
        return;
      }
      if (busy) return refresh.request();
      observeSlideRevision(state);
      if (state.format==='xlsx') paintSheetPeerStatus(state);
      if (state.revision !== document.revision || state.astRevision !== document.astRevision && state.astRevision !== undefined) {
        if (document.format === 'xlsx') workbookSurface.actions.audit.clear();
        if (lostSlideEdit) {
          const editor = deckEditor.inlineEditor();
          document = { ...document, mode: 'read' };
          editor?.retainDraft();
          deckEditor.deactivate();
          request?.abort();
          controls();
          deckEditor.renderNotes();
        }
        if (state.cursor !== document.cursor) {
          if (document.format === 'docx') { wordSelectionHistory.clear(); wordRevisionHistory.clear() }
          if (document.format === 'xlsx') sheetHistory.clear();
          if (document.format === 'pptx') deckEditor.focus.history.clear();
          if (document.format === 'pdf') pdfSelectionHistory.clear();
        }
        await load(true, undefined, state.wordPositionChanges &&
          {from, to:state.revision, changes:state.wordPositionChanges});
      } else {
        if (document.format==='xlsx' && sheetLanguage!==app.language) {
          sheetView?.remember();
          delete mode.dataset.selected;
          controls();
          content();
        }
        revealDocumentReference();
      }
    } catch (error) {
      if (disposed) return;
      if (document.format !== 'pptx') throw error;
      retrySlidePreview();
    }
  }

  host.addEventListener('focusout', () => {
    if (document?.format==='pdf' && pdfViewLanguage!==app.language) queueMicrotask(relabelPdfView);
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
      if (location.range && !location.restoreSettings) placeWordRange?.(location.range);
      documentRoot.scrollTo({ top: location.top, left: location.left, behavior: 'instant' });
    };
  }
  const flushPdfEdits = async () => {
    await pdfReader?.commitTextEdit();
    await pendingMutation;
  };
  return {
    key: '', update: () => app.act(watch),
    reveal: () => {
      const row=window.document.activeElement;
      if (!tab.path?.toLowerCase().endsWith('.pdf') || !(row instanceof HTMLElement)
        || !row.matches('.file-row') || row.dataset.path!==tab.path) return;
      app.act(async()=>{
        await initialLoad;
        if (disposed || document?.format!=='pdf' || !documentRoot.isConnected || row!==window.document.activeElement
          || app.activeEditorFile()?.resource!==id) return;
        documentRoot.focus({preventScroll:true});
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
            placeWordRange?.(range, true);
          }
        };
      };
    },
    runSheetAction: async action => { await initialLoad; sheetFileAction(action) },
    restoreViewport: () => { sheetView?.restoreViewport(); companion?.restoreViewport() },
    restoreLayoutFocus: () => { if (sheetView?.hasDraft()) sheetView.focus() },
    preserveViewport: () => deckEditor?.viewport?.preserve(),
    presentationFiles: () => document?.format==='pptx'?fileCommands():[],
    refreshFiles: async paths => {
      if (!observedPath || !paths.has(observedPath)) return;
      await refresh.request(true);
    },
    get saveWordTab() {
      if (document?.format !== 'docx') return;
      return (asCopy:boolean) => asCopy || !document?.path ? saveCurrentAs() : app.act(save);
    },
    get flushEdits() {
      if (document?.format === 'pptx') return async (reason?: 'close' | 'workspace') => {
        if (reason) await flushSlideEdits(reason === 'close');
      };
      if (document?.format === 'docx') return async () => {
        await commitInput(true);
        await equations.commit();
        await pendingMutation;
      };
      return document?.format === 'pdf' ? flushPdfEdits :
      document?.format==='xlsx'?async()=>{
        await commitInput(true);await pendingMutation;
        if(sheetView?.hasDraft())throw new Error(local(['请先完成工作表输入。','Finish the current entry first.']));
      }:undefined },
    dispose: () => {
      deckEditor?.viewport?.remember();
      if(document?.format==='pdf' && pdfReader){
        pdfTabViews.set(tab,{id,revision:document.revision,mode:document.mode,ribbon:officeRibbon.selectedTab,target:pdfTarget,location:pdfReader.location(),
          section:pdfSurface.navigation.section,filling:pdfSurface.tools.mode.filling,search:pdfSurface.find.capture()});
      }
      deckEditor?.views.dismiss();
      const editingWord = document?.format === 'docx' && wordEditable();
      const editingSheet = document?.format === 'xlsx' && document.mode === 'edit';
      const editingPresentation = document?.format === 'pptx' && document.mode === 'edit';
      if (editingWord || editingSheet || editingPresentation) {
        if (editingWord && document) rememberWordRange(document.revision,currentWordRange());
        if (editingSheet) sheetView?.remember();
        commitInput();
        const pending = Promise.resolve().then(async () => {
          if (editingPresentation) await slideTasks.get('save');
          await pendingMutation;
        });
        const documents = officePendingPanels.get(app) ?? new Map<string,Promise<void>>();
        officePendingPanels.set(app,documents);
        documents.set(id,pending);
        void pending.then(() => { if (documents.get(id) === pending) documents.delete(id) });
      }
      if(app.worksheetBeforeSave.get(id)===flushWorkbookZoom)app.worksheetBeforeSave.delete(id);
      wordReports?.invalidate(true);
      disposed = true;
      deckEditor?.hideOverlays();
      app.observeFiles(host, []);
      cancelSlidePreviewRetry();
      loadController?.abort();
      wordPair?.stop();
      closeWordFormatBar?.();
      wordEditing?.clipboard.closeResult();
      closeWordPictureCrop(false);
      wordCopySelection?.clear();
      if (wordEditing?.proofing.suggestionsOpen) app.popups.close();
      viewEvents.abort();
      workbookSurface?.close();
      workbookSurface?.search.pause(id);
      workbookSurface?.actions.reset();
      request?.abort();
      pdfOcr?.dispose();
      pdfScan?.dispose();
      pdfComparison?.dispose();
      wordComparison?.dispose();
      cancelAnimationFrame(ribbonFrame);
      deckEditor?.dispose();
      officeRibbon.dispose();
      printPreviews.dispose();
      editorUI.detach();
      for (const face of wordTypography?.faces ?? []) window.document.fonts.delete(face);
      for (const face of slideTypography?.faces ?? []) window.document.fonts.delete(face);
      pictures?.clear();
    },
  };
}
