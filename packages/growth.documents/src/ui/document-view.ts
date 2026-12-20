import { openSelectionReview } from '@mokrew/document/ui/office-selection-review';
import { downloadFile, safeFilename } from '@mokrew/workbench/ui/download';
import type { documentImages } from '@mokrew/document/ui/office-images';

import { decodeBase64, officeLinkTarget } from '@mokrew/workbench/ui/values';
import { object as obj, records as list, numeric as number, stringValue as text, solidColor as color, type Fields } from '@mokrew/contracts/field-values';

import type {
  worksheetZoomEdits, connectSheetPresence, SpellingPage, SheetSolverPlan, createSheetInspector, createSheetSearch, createSheetTransfer, SelectionHost,
 SheetMenuExtras, SheetPalette, SheetPrintAction,
  SheetCameraPage, createSheetClipboard, SheetValidationRule, createSheetRtdFeed,
  SheetReviewRequest, SheetConditionalRule, mountSheetView, createSheetSelectionActions,
  SheetInputChange, SheetInputResult, SheetViewAnchor, createSheetCompanion,
} from '@mokrew/growth.document.xlsx/ui';

import type { ConversationReference, OfficeAnchor } from '@mokrew/contracts/references';
import type { WorkbookXmlMap, WorkbookXmlValueCommand } from '@mokrew/contracts/spreadsheet-package';
import type { DocxLayoutProfile } from '@mokrew/growth.document.docx/ui';
import type { WordPositionChange } from '@mokrew/growth.document.docx/ui';
import type { WordRevisionRange } from '@mokrew/growth.document.docx/ui';
import { sheetRange, type SheetLayout } from '@mokrew/document/sheet-layout';
import { officeSourceVersionViews, pdfSaveConflictCode, pptxSaveConflictCode, wordSaveConflictCode, xlsxSaveConflictCode } from '@mokrew/contracts/document-version';
import { diagnosticMessage } from '@mokrew/contracts/diagnostics';
import type { DocumentEntry } from '@mokrew/growth.documents/documents';
import { toolOwnerArgs } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, cursor, element, icon, input, updateIconButton, type MenuAction } from '@mokrew/workbench/ui/elements';
import { invoke } from '@mokrew/workbench/ui/panel-tools';
import type { WordMenuEntry } from '@mokrew/growth.document.docx/ui';
import type {
  WordFileAction, patchWordProjection, createWordParagraphLayout, WordFormatSample, WordFormatRange,
  mountWordPropertyFold, createWordSearch, WordHistorySelection, wordStylePane, installWordStatusMenu, wordViewShortcuts,
  createWordOutlineTools, createWordPairedView, createWordComments,
  createWordReview, wordSpellingIgnores, wordLiveSpelling, mountWordSpelling, bindWordPen, wordColumnResize,
  wordTableBorderPreview, WordTablePen, WordTableBorderMode, wordFloatingWrapPreview,
  wordMarkOptions, WordBreakTarget, wordGroupSelection, bindWordPaperInput, WordPaperInput,
  WordPaperRange, WordPageTransfer, WordMailMerge, WordPaginationReport, wordPageWindow,
  wordPictureCrop, createWordBlockRenderer, WordParagraphIndex, WordPageStoryEdit, createWordPageEditor,
  WordRender, createWordEquationEditor, WordEquationAddress,
} from '@mokrew/growth.document.docx/ui';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';

import type { SheetTabAction } from '@mokrew/contracts/workbook-window';

import { createOfficeRibbon, OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { PdfSelection } from '@mokrew/growth.document.pdf/ui';
import type { WordWorkbench, WordSelection } from '@mokrew/growth.document.docx/ui';
import type { SheetWorkbench, SheetSelection } from '@mokrew/growth.document.xlsx/ui';
import type { OfficeDisplay, OfficeFile, OfficeView } from '@mokrew/document/ui/office-workbench';

import { readOfficeClipboard, type OfficeClipboardData, type OfficePasteMode } from '@mokrew/document/ui/office-clipboard';
import type { WordClipboardStyle, WordPasteTarget, createWordCopySelection, createWordNavigation } from '@mokrew/growth.document.docx/ui';

import { documentRefresh } from './document-refresh.js';
import { documentInterface } from './document-interface.js';
import { confirmOfficeDraftRestore, openOfficeFileVersions, saveOfficeVersionCopy, type WordVersionPage } from '@mokrew/document/ui/office-file-versions';
import type { WordSourceVersions } from '@mokrew/contracts/document-version';
import type { openWordComparison, WordComparison } from '@mokrew/growth.document.docx/ui';
import { openOfficeReview } from './office-review-dialog.js';
import { openOfficeSchemaValidation } from '@mokrew/document/ui/word-schema-dialog';

import type {
  SlideCommentTarget, SlideContextControls, SlideColor, openSlideCompanion, openSlideSorter,
  createSlidePlayer, createSlideOutput, SlideRoute, SlideShowOptions, SlideAssetScope, createPresentationMedia, slideShowAudio, SlidePathFocus, SlideMergeOperation,
  SlideMergePreview, mountSlideInk, SlideInkBrush, mountSlideSelectionFrame,
  createSlideInspector, mountSlideFreeform, SlideDrawingTool, SlideInspector,
  mountSlideKeyboardNudge, SlideTableTool, TablePen, mountSlideChartControls, SlideChartTool,
  SlideInlineDraft, SlideInlineEditor, SlideTextEntry, SlidePasteMode, SlideClipboardData,
  AdjustmentMode, PictureExportSettings, SlideSvgPaint, mountSlideNavigationWidth, SlideNavigation,
  SlideNavigationEdit, SlidePageSelection, SlideMasterSelection, presentationSystemMenu, SlideTypography,
  mountSlideNotesPane,
} from '@mokrew/growth.document.pptx/ui';

import { slideSurfaceDeactivated } from '@mokrew/workbench/ui/pointer-gesture';

import { slidePreviewFrame } from '@mokrew/workbench/ui/pointer-gesture';

import { chartElementKey, type ChartElement } from '@mokrew/document/drawing/slide-chart-scene';

import type { createSlideSearch, createSlideClipboardSelection, createSlideTextRecovery, SlideTextSource, FailedSlideText, SlideTextAddress, SlideTextBoxBounds } from '@mokrew/growth.document.pptx/ui';

import { sha256Hex } from '@mokrew/document/metadata/sha256';

import { pictureBitmap } from '@mokrew/workbench/ui/picture';

import type {
  PdfWorkQueue, PdfWork, createPdfLayers, createPdfSearch, PdfSearchState, PdfImageFit,
  PdfAnnotationImportPreview, createPdfOutput, PdfRedactionMark, PdfFormImportPreview, createPdfContext,
  mountPdfReader, PdfCanvasTool, PdfViewLocation, PdfTextMarkup,
  PdfReviewDisplay, createPdfOcrPanel, PdfPageImportPreview, PdfOcrBox, PdfOcrResult, createPdfScanPanel,
  ScanExport, ScanPrepared, ScanPreview, openPdfComparison, PdfComparison,
} from '@mokrew/growth.document.pdf/ui';

import { openOfficePackageProtection, requestDocumentPassword } from '@mokrew/document/ui/document-protection';
import { pptxModifyPasswordRequiredCode } from '@mokrew/contracts/presentation-protection';
import type { PdfReadAccess } from '@mokrew/contracts/document-engine';

import { createPrintPreviews, officeArchive } from '@mokrew/document/ui/office-print';

import type { Anchor } from '@mokrew/workbench/ui/elements';

import { inlineText, replaceRunText, textReplacement } from '@mokrew/document/ui/document-inline';

import { mountDocumentPages, type SlideViewport } from '@mokrew/document/ui/document-pages';

import { pdfPageRange } from '@mokrew/document/ui/page-range';

import type { Workbench, Panel } from '@mokrew/growth.web/ui/web';

import { readWordFieldProfile } from '@mokrew/document/ui/word-field-profile';

import { officeFontFamily } from '@mokrew/document/ui/office-typography';
import type { OfficeTypography } from '@mokrew/document/ui/office-typography';

type View = Omit<DocumentEntry, 'history' | 'password' | 'modifyPasswordCredential' | 'pending' | 'peerDiskVersion'> & { dirty: boolean; canUndo: boolean; canRedo: boolean;
  sourceState?: 'missing' | 'changed';
  astRevision?: number;
  clipboardVersion?: string;
  peerChanges?: { drafts: number; saved: boolean } };
type PdfNavigationSection = 'thumbnails' | 'bookmarks' | 'attachments' | 'layers';
// Switching editor tabs unmounts the previous panel. Keep projections only while that tab and revision are alive.
const pdfTabViews=new WeakMap<Tab,{
  id:string; revision:View['revision']; mode:View['mode']; ribbon:string; target:PdfSelection; location?:PdfViewLocation;
  filling:boolean; section?:PdfNavigationSection; search:PdfSearchState;
}>();
const officePendingPanels = new WeakMap<Workbench, Map<string, Promise<void>>>();
type WordSelectionChange = { before?: WordHistorySelection; after?: WordHistorySelection };
type WordPaperChange = {
  command: Fields;
  typingGroup?:string;
  typingCount?:number;
  selection: WordSelectionChange;
  canRestore: () => boolean;
  committed: (revision: number) => void;
};
type WordQuickSelection = {
  range: WordHistorySelection;
  parts: WordFormatRange[];
  plain: string;
  html: string;
  anchor: () => DOMRect | undefined;
};
type SlideTextRange = SlideTextAddress & { start: number; end: number };
type SlideThumbnailSelection = { ids: readonly string[]; pivot?: string; focused?: string };
type SlideNativeSelection = { slideId: string; ids: string[]; cell?: string; cellEnd?: string; chart?: ChartElement;
  range?: SlideTextRange; thumbnails?: SlideThumbnailSelection };
type SlideSelectionChange = { before?: SlideNativeSelection; after?: SlideNativeSelection };
type WordViewportAnchor = { id: string; offset: number; top: number };
type WordLayout = 'pages' | 'web' | 'outline';

const unsentWordText = new WeakMap<Tab, string>();

const ignoredSpellings = new WeakMap<Tab,ReturnType<typeof wordSpellingIgnores>>();

let lastWordLayoutSerial = 0;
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
  const slideDraftStatus = button(officeLabel(app, ['恢复文字草稿', 'Recover text drafts']), event => slideRecovery.show(event.currentTarget as HTMLElement),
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
  const slideZoomTools = element('div', 'office-slide-view-zoom');
  const slideStatusTools = element('div', 'slide-status-tools office-page-tools');
  const wordStatusTools = element('div', 'word-status-tools');
  sheetDirtyStatus.hidden = sheetStatusTools.hidden = slideDirtyStatus.hidden = slideStatusTools.hidden = true;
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
  let wordCopySelection: ReturnType<typeof createWordCopySelection>;
  let grouping: ReturnType<typeof wordGroupSelection>;
  const navigation = element('aside', 'office-side office-nav');
  const properties = element('aside', 'office-side office-properties');
  const navContent = element('div', 'office-side-content');
  const pdfBookmarkPane = element('div','office-side-content pdf-bookmark-pane');
  const pdfBookmarkExpansion = new Map<string,boolean>();
  const pdfCommentVisibility=new Map<string,boolean>();
  const pdfAttachments = element('div', 'office-side-content pdf-attachments');
  const closedPdfAttachmentFolders = new Set<number>();
  let pdfLayers: ReturnType<typeof createPdfLayers>;
  const inspector = element('div', 'office-side-content');
  center.append(documentRoot, notes);
  workspace.append(navigation, center, properties);
  const find = input(app.tr('search'), '', 'search');
  const findField = element('label', 'tool-field document-find');
  findField.append(icon('search'), find);
  const savedPage = app.storage(':document-page:' + id);
  const savedSheet = tab.path ? app.storage(':document-sheet-file:' + JSON.stringify([tab.workspaceId, tab.path])) : app.storage(':document-sheet:' + id);
  const savedSlide = app.storage(':document-slide:' + id);
  // A new native session gets a new resource ID. Carry only the current
  // slide across a close/reopen, keeping draft and selection state local.
  const slideBookmark = (path: string) => app.storage(':pptx-bookmark:' + path);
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
  let wordInactiveHighlight: Highlight | undefined;
  let wordTyping: { paragraphId: string; offset: number; format: Fields } | undefined;
  const wordViewSelectionKey = app.storage(':word-view-range:' + id);
  const wordSelectionHistory = new Map<number, WordSelectionChange>();
  const wordRevisionHistory = new Map<number, { before: string; after?: string; resolvedIndex?: number }>();
  let refreshWordRulers: (() => void) | undefined;
  let refreshWordFormattingMarks: (() => void) | undefined;
  let wordBodyWords = 0;
  const wordSpellingCache = new Map<string, string[] | null>();
  let ignored: ReturnType<typeof wordSpellingIgnores>;
  let dictionaries:Promise<string[]>|undefined;
  let wordSpelling: ReturnType<typeof mountWordSpelling>;
  let sheetSearch: ReturnType<typeof createSheetSearch>;
  let copySheetToWorkbook: ReturnType<typeof createSheetTransfer>;
  let wordFormatBrush: WordFormatSample & { persistent: boolean; marker?:boolean } | undefined;
  let closeWordFormatBar: (() => void) | undefined;
  let wordTableBorderMode: WordTableBorderMode | undefined;
  let previewTableBorder: ReturnType<typeof wordTableBorderPreview>;
  const wordTablePen:WordTablePen = {start:()=>setWordTableBorderMode('draw')};
  let clearWordTableBorderTool: (() => void) | undefined;
  let closeWordPasteResult: (() => void) | undefined;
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
  const paperViewId=crypto.randomUUID();
  let paperPositionsTimer = 0;
  let paperPositionGeneration = 0;
  // Never send DOM text to the document engine. Only publish fragment addresses
  // after the view has settled. A new revision invalidates the prior layout.
  function nextPaperSerial() {
    return lastWordLayoutSerial = Math.max(lastWordLayoutSerial + 1,
      Math.round((performance.timeOrigin + performance.now()) * 1000));
  }
  // Invalidate published addresses before changing a derived environment.
  // An older in-flight measurement is ordered before this empty report.
  function clearPaperPositions(close=false) {
    ++paperPositionGeneration;
    window.clearTimeout(paperPositionsTimer);
    if (document?.format !== 'docx') return;
    void get({view:'word-paper-positions',revision:document.revision,serial:nextPaperSerial(),viewId:paperViewId,primary:true,close,
      environment:'pending',pages:[]}).catch(()=>{ /* A closed view needs no refresh. */ });
  }
  // Print and screen share addresses. Print-only selections and merged
  // records do not refer to the active root and never publish their spans.
  function wordPaperAddresses(papers:readonly HTMLElement[],roots:readonly ParentNode[]) {
    return papers.map((page, i) => ({
        label: page.dataset.pageLabel || String(i + 1),
        sectionId: page.dataset.wordSection,
        storyType: page.dataset.wordStoryType,
        blank: page.hasAttribute('data-blank-section-page'),
        metrics: editorUI.get('docx').wordPageMetrics(page),
        width: parseFloat(page.style.inlineSize),
        height: parseFloat(page.style.minBlockSize),
        spans: Array.from((roots[i] ?? page).querySelectorAll<HTMLElement>('p[data-paragraph]')).filter(p =>
          !p.closest('[data-word-story],.word-page-notes,[data-word-text-box],.word-text-box-story')).map(p => ({
          paragraphId: p.dataset.paragraph, start: editorUI.get('docx').wordFragmentStart(p),
          ...(p.hasAttribute('data-word-continues') ? { end: editorUI.get('docx').wordFragmentEnd(p) } : {}),
          ...(p.closest('[data-word-repeated-header]') ? { repeated: true } : {}),
        })),
      }));
  }
  function wordPaperEnvironment() {
    return [wordReview.mode, wordLayout, show('marks'), window.document.fonts.status, fontEpoch, navigator.language, window.devicePixelRatio,
      wordLayoutProfile.id, wordLayoutProfile.version, editorUI.get('docx').wordFontMetricsId(wordTypography)].join('/');
  }
  function schedulePaperPositions() {
    if (disposed || document?.format !== 'docx') return;
    const revision = document.revision;
    const generation = ++paperPositionGeneration;
    const pending = wordPrefix;
    const serial = nextPaperSerial();
    window.clearTimeout(paperPositionsTimer);
    paperPositionsTimer = window.setTimeout(() => {
      if (disposed || measuredDuringFontLoad || generation !== paperPositionGeneration || document?.revision !== revision
        || paperInput.composing || !documentRoot.isConnected || wordMailMerge?.previewing) return;
      // A virtualized page may have parked its children in a DocumentFragment.
      // Off-screen content has the same AST addresses without forcing a mount.
      const roots = wordWindow?.roots() ?? wordPapers;
      const pages = wordPaperAddresses(wordPapers,roots);
      const explicit=editorUI.get('docx').wordPaperSelection(documentRoot);
      const selection=explicit ?? (!wordEditable() ? visibleWordTextRange() : undefined);
      void get({ view: 'word-paper-positions', revision, serial, complete:!pending,
        viewId:paperViewId, primary:true, profile:wordLayoutProfile.id, missingFonts:!!editorUI.get('docx').missingWordFonts(wordTypography).length,
        environment:wordPaperEnvironment(),
        pages, selection, glyphs:editorUI.get('docx').selectedWordFonts(documentRoot,explicit,wordTypography) }).catch(error => {
          if (!disposed && generation === paperPositionGeneration && document?.revision === revision
            && !/版本/u.test(String(error))) console.warn('Word layout unavailable');
        }).finally(()=>{
          if (pending && wordPrefix===pending) window.requestIdleCallback(()=>pending.resume('idle'),{timeout:300});
        });
    }, pending ? 0 : 140);
  }
  function updateReadingSelection() {
    if (document?.format === 'docx' && !wordEditable()) schedulePaperPositions();
  }
  documentRoot.addEventListener('pointerup', updateReadingSelection);
  documentRoot.addEventListener('keyup', updateReadingSelection);
  let wordFieldCodes = false;
  let wordIndexMarks = false;
  let focusedWordField: HTMLElement | undefined;
  let focusedWordControl: HTMLElement | undefined;
  let focusedWordGroup: HTMLElement | undefined;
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
  let slide = Math.max(0, Number(localStorage.getItem(savedSlide)) || 0);
  let wordPage = Math.max(1, Number(localStorage.getItem(savedWord)) || 1);
  // Keep navigation and virtualization anchored to the viewport. In edit mode
  // the caret can be on the next sheet while the previous footer is visible.
  let wordCaretPage: { index: number; scrollTop: number } | undefined;
  function paintWordPageStatus(): void {
    const label = local(['第 ', 'Page ']) + (wordCaretPage?.index ?? wordPage) + ' / ' +
      (wordPrefix ? local(['排版中，已排 ', 'Paginating, laid out '])+wordPrefix.pages : wordPapers.length);
    if (wordPageStatus.textContent !== label) wordPageStatus.textContent = label;
    wordStatus?.refresh();
  }
  let wordSection: string | undefined;
  let openPage: ((index: number) => void) | undefined;
  const wordTarget: WordSelection = {};
  let wordObjectInspector = false;
  let selectedEquation: WordEquationAddress | undefined;
  let selectedTerm: Element | undefined;
  // Keep the last focused MathML term while the ribbon owns keyboard focus.
  documentRoot.addEventListener('focusin',event=>{
    if (!(event.target instanceof Element)) return;
    const term=event.target.closest('[data-word-math-slot][tabindex]');
    if (term) {
      selectedTerm=term;
      selectWord(term);
    } else if (event.target.matches('[data-word-equation-ordinal]')) selectedTerm=undefined;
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
  const wordCarets = new WeakMap<HTMLElement, number>();
  let sheetTarget: SheetSelection | undefined;
  let activePivotReport: {key:string;wrapper:HTMLElement}|undefined;
  function pivotReportSelection(point:SheetSelection|undefined){
    const sheet=point&&sheets().find(s=>s.id===point.sheet);
    const report=point&&list(sheet?.pivotReports).find(item=>{
      const area=sheetRange(text(item.reference));
      if(area&&item.pageField!=null&&point.row===area.start.row-2&&
        point.column>=area.start.column&&point.column<=area.start.column+1)return true;
      return area&&point.row>=area.start.row&&point.row<=area.end.row&&
        point.column>=area.start.column&&point.column<=area.end.column;
    });
    if(!point||!report){activePivotReport=undefined;return}
    const revision=document?.revision;
    requestAnimationFrame(()=>{
      if(disposed||document?.mode!=='edit'||document.revision!==revision||sheetTarget!==point)return;
      const wrapper=documentRoot.querySelector<HTMLElement>('.worksheet');
      if(!wrapper)return;
      const key=text(report.id)+'/'+revision;
      if(activePivotReport?.wrapper===wrapper&&activePivotReport.key===key)return;
      activePivotReport={key,wrapper};
      const mount=()=>{
        if(!wrapper.isConnected||document?.revision!==revision||activePivotReport?.key!==key)return;
        editorUI.get('xlsx').openSheetPivotFields(app,wrapper,point,async(fields,signal)=>{
          await pendingMutation;return (await get(fields,signal)).content;
        },command=>{
          if(document?.revision!==revision||sheetTarget?.sheet!==point.sheet)
            throw Error(local(['工作簿已更改，请重新选择透视表。','Workbook changed. Select the PivotTable again.']));
          return tools.dispatch(command);
        },{wrapper,design:false,current:()=>sheetTarget,again:mount,automatic:true});
      };
      mount();
    });
  }
  const sheetHistory = new Map<number, { before?: SheetViewAnchor; after?: SheetViewAnchor }>();
  let sheetNavigationVersion = 0;
  let sheetHistoryAnchor: { selection: SheetViewAnchor; navigation: number } | undefined;
  let groupedSheetIds: string[] = [];
  let sheetBeforeDrawing:string|undefined;
  let selectedDrawing: Fields | undefined;
  let shapeIds: string[] = [];
  const slidePageSelections = new Map<string, Pick<SlideNativeSelection, 'ids' | 'cell' | 'cellEnd' | 'chart'>>();
  const slideSelectionHistory = new Map<number, SlideSelectionChange>();
  let slideViewport: { mode: View['mode']; remember: () => void; preserve: () => (() => void) | undefined;
    measure: () => SlideViewport | undefined } | undefined;
  let slideModeViewport: SlideViewport | null | undefined;
  let slideMasterFocusReturn: string | undefined;
  const masterChanges = new Map<number, { before: string; after: string }>();
  let slideEditorSelection: SlideNativeSelection | undefined;
  let slidePageChoice = 0;
  let slideSelectionChoice = 0;
  let followSlideGuides = false;
  let slideCompanion: ReturnType<typeof openSlideCompanion> | undefined;
  let slideSorter: ReturnType<typeof openSlideSorter> | undefined;
  const slideSelectionKey = savedSlide + ':selection';
  let slideInspector: SlideInspector = 'properties';
  let returnFromSlideReading = false;
  let slidePanels: ReturnType<typeof createSlideInspector>;
  let slideDiagramSelection: { slideId: unknown; shapeId: unknown; nodeId: string } | undefined;
  let activeSlideAnimation: string | undefined;
  let slideMotionPath: { surface: HTMLElement; target: HTMLElement; animationId: string; source: string;
    overlay: HTMLElement; controller: AbortController } | undefined;
  let editorSlidePreview: {
    kind: 'animation' | 'transition' | 'background' | 'merge'; surface: HTMLElement; controller: AbortController; animationId?: string;
  } | undefined;
  let showSlideComments = true;
  let showSlideCommentDetails = false;
  const slideCommentSelection = { author: '', active: '', showResolved: true };
  const slideCommentMarkerStates = new WeakMap<HTMLElement, string>();
  let slideCell: string | undefined;
  let slideCellEnd: string | undefined;
  let tablePivot: string | undefined;
  let slideChartElement: ChartElement | undefined;
  let ribbonSelection = '';
  let masterReturnTab = 'view';
  let ribbonInMaster = false;
  const slideChartControls = new WeakMap<HTMLElement, ReturnType<typeof mountSlideChartControls>>();
  const slideFreeform = new WeakMap<HTMLElement, ReturnType<typeof mountSlideFreeform>>();
  let tablePen: TablePen | undefined;
  let slideTableTool: { slideId: unknown; shapeId: string; tool: SlideTableTool } | undefined;
  let stopTableToolOverlay: (() => void) | undefined;
  const slideTableToolMounts = new WeakMap<HTMLElement, (tool: SlideTableTool) => () => void>();
  let slideSection: string | undefined;
  const slidePageSelection: SlidePageSelection = { ids: new Set() };
  let slideClipboardThumbnail: string | undefined;
  let slideNavigationView: SlideNavigation | undefined;
  let slideMasterSelection: SlideMasterSelection | undefined;
  let updateSlideRulers: (() => void) | undefined;
  let drawingTool: SlideDrawingTool | undefined;
  let keepSlideInk = false;
  let slideBrush: { kind: 'format' | 'animation'; continuous: boolean; slideId: unknown; shapeId: string;
    cellId?: string; textStyle?: Fields; textOnly?: boolean; ready: Promise<string> } | undefined;
  const slideTextEditors = new WeakMap<HTMLElement, (range?: SlideTextEntry) => void>();
  const slideInlineEditors = new WeakMap<HTMLElement, SlideInlineEditor>();
  const slideTextPreviews = new WeakMap<HTMLElement, { paragraphs: Fields[]; inheritedFormat?: Fields; render: (paragraphs: Fields[]) => void }>();
  const slideTextBoxPlacers = new WeakMap<HTMLElement, (bounds: SlideTextBoxBounds, recovery?: FailedSlideText) => void>();
  let slideTextPlacement: { shape: Fields & { id: string }; slideId: string; bounds: SlideTextBoxBounds;
    before: SlideNativeSelection; pageChoice: number; selectionChoice: number; recovery?: FailedSlideText } | undefined;
  const slideCellEditors = new WeakMap<HTMLElement, (range?: SlideTextEntry) => void>();
  const slideCellTextFormats = new WeakMap<HTMLElement, Fields>();
  const slidePathEditors = new WeakMap<HTMLElement, () => void>();
  const slideHoverReset = new WeakMap<HTMLElement, () => void>();
  const slideSelectionFrames = new WeakMap<Element, ReturnType<typeof mountSlideSelectionFrame>>();
  const slideInkLayers = new WeakMap<Element, ReturnType<typeof mountSlideInk>>();
  let slideInkPen: SlideInkBrush = { color: '#D42D42', width: 2.5 };
  let slideInkHighlighter: SlideInkBrush = { color: '#F4BC31', width: 12, highlighter: true };
  let slidePathTarget: { slideId: unknown; shapeId: string; selection?: SlidePathFocus } | undefined;
  let slidePathControls: AbortController | undefined;
  let slideTextRange: SlideTextRange | undefined;
  let slideFitTarget:Fields|undefined;
  let reviewSlideFit: { slideId:string; shapeId:string; revision:number } | undefined;
  const reviewingFit=(slideId:unknown,shapeId:unknown)=>!!reviewSlideFit && reviewSlideFit.revision===document?.revision
    && reviewSlideFit.slideId===slideId && reviewSlideFit.shapeId===shapeId;
  let slideFormattingInput: { field: HTMLInputElement; valid: () => boolean } | undefined;
  let slideFormattingPopup: { dismiss: () => void; valid: () => boolean } | undefined;
  let slideChartDataPopup: { dismiss: () => void; valid: () => boolean } | undefined;
  let slideChartToolPopup: { dismiss: () => void; valid: () => boolean } | undefined;
  let closeSlideCrop: (() => void) | undefined;
  let slideContext: SlideContextControls | undefined;
  let closeSlideTools: (() => void) | undefined;
  let slidePlayer: ReturnType<typeof createSlidePlayer> | undefined;
  const printPreviews = createPrintPreviews(app);
  let pdfTarget: PdfSelection = { page: pdf };
  let pdfReadLocation: PdfViewLocation | undefined;
  let pdfEditLocation: PdfViewLocation | undefined;
  let pdfFilling = false;
  let pdfReturnToFill = false;
  let pdfLinkEditing = false;
  function setPdfLinkEditing(active:boolean): void {
    pdfLinkEditing=active;
    pdfTarget={page:pdf};
    pdfReader?.refreshTool();
    syncRibbon();
  }
  let pdfWidgetFocus: string | undefined;
  let pdfRestoreLocation: PdfViewLocation | undefined;
  let restoredPdfRibbon:string|undefined;
  let pdfEditSelection: { revision: View['revision']; target: PdfSelection } | undefined;
  let pdfReselect: PdfSelection | undefined;
  let pdfPropertyFocus:{owner:string;revision:number;field:Element;label:string}|undefined;
  let pdfTextBrush: { revision: View['revision']; style: Fields; label?:string } | undefined;
  function brushLabel(){
    return document?.mode==='edit' && pdfTextBrush && pdfTextBrush.revision===document.revision ? pdfTextBrush.label : undefined;
  }
  function stopPdfBrush(){
    pdfTextBrush=undefined;
    delete documentRoot.dataset.pdfFormatBrush;
    syncRibbon();
  }
  function applyPdfBrush(value:PdfSelection){
    const sampled=pdfTextBrush;
    if (!sampled?.label || !brushLabel() || !value.selectedText || documentRoot.dataset.pdfTool!=='content')return;
    const ranges=value.textStyleRanges ?? (value.text && value.textRange ? [{text:value.text,...value.textRange}] : []);
    if (!ranges.length || ranges.some(run=>!run.text.editTarget || run.text.ocrBlock || run.end<=run.start)) return;
    const edits=ranges.map(run=>({operation:'setTextStyle',pageNumber:value.page,target:run.text.editTarget,
      start:run.start,end:run.end,style:sampled.style}));
    app.act(async()=>{
      await applyCommand({edit:edits.length===1 ? edits[0] : {operation:'batch',edits}});
      if (document && !disposed && sampled===pdfTextBrush && documentRoot.dataset.pdfTool==='content') {
        sampled.revision=document.revision;
        syncRibbon();
      }
    });
  }
  const pdfSelectionHistory = new Map<number, { before: ReturnType<typeof pdfHistoryAnchor>; after: ReturnType<typeof pdfHistoryAnchor> }>();
  function pdfHistoryAnchor() {
    return { target:pdfTarget, location:pdfReader?.location(), pages:[...pdfPageSelection], pivot:pdfPagePivot };
  }
  async function applyPdfObjectProperty(edit: Fields, revision: number, selection: PdfSelection): Promise<void> {
    const focused=window.document.activeElement;
    const focusedLabel=focused?.closest('.pdf-object-properties') && focused.getAttribute('aria-label');
    const inline = pdfReader?.hasTextEdit();
    if (inline) await pdfReader?.commitTextEdit();
    const changed = () => new Error(local(['PDF 已修改，请重新选择要设置的对象','The PDF changed. Select the object again.']));
    if (!document || document.format !== 'pdf' || document.mode !== 'edit') throw changed();
    if (document.revision !== revision) {
      if (!inline || edit.operation !== 'setTextStyle' || selection.textRange) throw changed();
      const current = document.revision;
      const page = await get({page:selection.page});
      const selected = list(list(page.content.pages)[0]?.textItems).find(run => editorUI.get('pdf').samePdfEditorNode(edit.target,run.editTarget));
      if (!selected || typeof selected.text !== 'string' || page.document.revision !== current
          || document.revision !== current) throw changed();
      edit = {...edit,target:selected.editTarget,end:selected.text.length};
    }
    const focus=focused && focusedLabel ? {owner:document.id,revision:document.revision,field:focused,label:focusedLabel} : undefined;
    pdfPropertyFocus=focus;
    try { await applyCommand({edit}) }
    catch (error) { if (pdfPropertyFocus===focus) pdfPropertyFocus=undefined; throw error }
    if (focus && pdfPropertyFocus===focus) {
      if (document.revision===focus.revision) pdfPropertyFocus=undefined;
      else renderInspector();
    }
  }
  let pdfReviewVisible = false;
  let repeatPdfComments=false;
  let pdfDrawingGeneration=0;
  function setPdfRepeat(enabled:boolean) {
    repeatPdfComments=enabled;
    pdfDrawingGeneration++;
    pdfReader?.refreshTool();
    scheduleRibbon();
  }
  function repeatPdfAction(restart:()=>void) {
    const generation=pdfDrawingGeneration,owner=document?.id;
    return ()=>{
      if (repeatPdfComments && generation===pdfDrawingGeneration && !disposed && owner===document?.id
        && document?.mode==='edit' && documentRoot.dataset.pdfTool==='annotation'
        && !documentRoot.hasAttribute('data-pdf-drawing') && !pdfReader?.markupMode()) restart();
    };
  }
  function startPdfMarkup(kind:PdfTextMarkup) {
    const resume=repeatPdfAction(()=>startPdfMarkup(kind));
    app.act(()=>pdfReader?.beginTextMarkup(kind,edits=>app.act(async()=>{
      await applyCommand({edit:edits.length===1 ? edits[0] : {operation:'batch',edits}});
      resume();
    }),scheduleRibbon));
  }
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
  let toggleSheetFilter: (()=>void) | undefined;
  let sheetMenuExtras:SheetMenuExtras|undefined;
  let pdfViewLanguage = app.language;
  let sheetView: ReturnType<typeof mountSheetView> | undefined;
  const circledValidationSheets=new Set<string>();
  let companion: ReturnType<typeof createSheetCompanion> | undefined;
  let sheetActions: ReturnType<typeof createSheetSelectionActions>;
  let sheetDrawingRestore: Parameters<typeof mountSheetView>[3]['retainDrawing'];
  let ribbonFrame = 0;
  let wordControlPress: { pointer: number; revision: number; repaint: boolean } | undefined;
  let pdfRibbonMenu: {reader:typeof pdfReader; refresh:boolean}|undefined;
  let slideSearch: ReturnType<typeof createSlideSearch>;
  let pdfOutput: ReturnType<typeof createPdfOutput>;
  let pdfFind: ReturnType<typeof createPdfSearch>;
  let pdfReadNavigation: PdfNavigationSection | undefined;
  let pdfOrganizing = false;
  let pdfPagePivot: number | undefined;
  const pdfPageSelection = new Set<number>();
  let pendingMutation: Promise<void> = Promise.resolve();
  let pendingWordSize: { paragraph: string; base: number; committed?: number } | undefined;
  let lastAcceptedSlideRevision = -1;
  let verifySlideSaveRetry = false;
  // Page painters remain attached while a save only advances the file version.
  // Do not rebind a painter with an outstanding resource request.
  let mountedSlidePages: { revision:number; astRevision?:number; pending:number; pages:HTMLElement[] } | undefined;
  let slideClipboard: ReturnType<typeof createSlideClipboardSelection>;
  let slideRecovery: ReturnType<typeof createSlideTextRecovery>;
  type PictureStore = ReturnType<typeof documentImages>;
  let pictures: PictureStore;
  let pictureUrl: PictureStore['url'];
  let pic: PictureStore['picture'];
  let slideOutput: ReturnType<typeof createSlideOutput>;
  let presentationMedia: ReturnType<typeof createPresentationMedia>;
  let request: AbortController | undefined;
  let sequence = 0;
  let lastFoundText = '';
  bar.hidden = true;
  status.append(format, slideActivityStatus, wordPageStatus, wordCountStatus, wordCollectedStatus, wordDirtyStatus, sheetDirtyStatus,
    slideSummaryStatus, slideDirtyStatus, slideDraftStatus,
    pdfPageStatus, pdfZoomStatus, pdfZoomDown, pdfSlider, pdfZoomUp, pdfSelectionStatus, pdfDirtyStatus, sheetPeerStatus,
    pdfReadingQuality, verifyPdfCopy, pdfCopyVerification, sourceStatus);
  bar.append(status, sheetStatusTools, slideStatusTools, wordStatusTools, actions);
  let liveSpelling: ReturnType<typeof wordLiveSpelling>;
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
      ...(document?.format === 'pptx' && slideFitTarget && ['workbench','presentation-frame-text','presentation-frame-resize'].includes(String(fields.view)) ? { target:slideFitTarget } : {}),
      ...(document?.format === 'pdf' && hidePdfReview && !fields.print && (!fields.view || fields.view === 'workbench') ? {hideReview:true} : {}),
      ...(document?.format !== 'pdf' ? {} : pdfLayers.preview(document.mode === 'read')),
      ...fields,
    }, cancellation);
    if(document?.format!=='pdf')return read(signal);
    return pdfQueue.run(work??editorUI.get('pdf').pdfWorkFor(fields),typeof fields.page==='number'?fields.page:undefined,signal,read);
  };

  let sheetClipboard: ReturnType<typeof createSheetClipboard>;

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
  function visibleWordTextRange(): WordHistorySelection | undefined {
    const selection = window.getSelection();
    if (selection?.rangeCount && documentRoot.contains(selection.anchorNode) && documentRoot.contains(selection.focusNode)) {
      const range = selection.getRangeAt(0);
      const point = (node: Node, offset: number) => {
        const owner = wordBodyParagraph(node);
        return owner && !owner.closest('.word-page-story,.word-page-notes,[data-word-repeated-header]')
          ? { paragraphId: owner.dataset.paragraph!, offset: editorUI.get('docx').wordSourceOffset(owner,{ node, offset }) } : undefined;
      };
      const start = point(range.startContainer, range.startOffset);
      const end = point(range.endContainer, range.endOffset);
      if (start && end) return { start, end,
        backward: selection.anchorNode !== range.startContainer || selection.anchorOffset !== range.startOffset };
    }
  }
  // Page virtualization can change the topmost visible page while the caret stays in another section.
  function wordFocusElement(): HTMLElement | undefined {
    const focus = window.getSelection()?.focusNode;
    const owner = focus instanceof HTMLElement ? focus : focus?.parentElement;
    if (owner && documentRoot.contains(owner) && owner.closest('[data-paragraph]')) return owner;
  }
  function sectionAt(node?: Element): string | undefined {
    return node?.closest<HTMLElement>('[data-word-section]')?.dataset.wordSection
      || node?.closest<HTMLElement>('.office-page[data-section]')?.dataset.section;
  }
  function currentWordRange(): WordHistorySelection | undefined {
    if (!wordEditable() || wordTarget.picture || wordTarget.chart || wordTarget.diagram || wordTarget.shape) return undefined;
    const range = editorUI.get('docx').wordPaperSelection(documentRoot) ?? visibleWordTextRange();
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
        || wordLocalPaste({ start, end })) return;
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
      await applyCommand({ command }, undefined, { before: captured, after });
    };
  }
  function applyCommand(data: Fields & { slideNavigation?: SlideNavigationEdit; slideTextSource?: SlideTextSource;
    slidePlacementBefore?: SlideNativeSelection }, selectedPdfPage?: number | { page:number; group:number[]; location?:PdfViewLocation; target?:PdfSelection }, wordSelection?: WordSelectionChange, sheetSelection?: SheetViewAnchor,
    sheetInput?: SheetInputChange & { result?: SheetInputResult }, sortOrigin?:SheetViewAnchor,
    makePaperChange?: () => WordPaperChange | undefined | Promise<WordPaperChange | undefined>): Promise<void> {
    if (document?.format === 'pptx') stopSlidePreview();
    const { slideNavigation, slideTextSource, slidePlacementBefore, ...requestData } = data;
    const expected = document?.revision;
    const pageChoice = slidePageChoice;
    const selectionChoice = slideSelectionChoice;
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
        wordColorTarget?.revision === document.revision ? wordColorTarget.selection : currentWordRange()) : undefined;
    const beforeSheet = document?.format === 'xlsx' && !data.direction ? sortOrigin ?? sheetInput?.before ?? sheetView?.selectionAnchor() : undefined;
    const sheetNavigation = sheetNavigationVersion;
    const beforeSlide = document?.format === 'pptx' && !data.direction
      ? slidePlacementBefore ?? slideNativeSelection(Boolean(slideNavigation)) : undefined;
    const beforePdf = document?.format === 'pdf' && !data.direction ? pdfHistoryAnchor() : undefined;
    const design = slideMasterSelection && obj(snapshot.presentation);
    const task = pendingMutation.then(async () => {
      if (!document || document.mode !== 'edit') {
        if (slidePlacementBefore || slideTextSource) throw new Error(local(['幻灯片当前不可编辑，可继续编辑或复制草稿', 'The slide is unavailable for editing. Resume or copy the draft.']));
        return;
      }
      if (document.format === 'docx') closeWordPasteResult?.();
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
        if (current.document.mode !== 'edit' || !slideRecovery.matches(obj(current.content.presentation), slideTextSource)) {
          throw new Error(local(['原文字已更新，可恢复或复制草稿', 'The original text changed. Recover or copy the draft.']));
        }
        revision = current.document.revision;
      }
      const beforeGroup = document.format === 'pptx' && mutation.kind === 'presentation.ungroupShape'
        ? editorUI.get('pptx').slideTargets(list(currentSlide().elements)).find(({ shape }) => shape.id === mutation.shapeId)
        : undefined;
      const copyingDrawings = mutation.kind === 'presentation.duplicateShapes';
      const pictureBatch = document.format === 'pptx' && mutation.kind === 'document.batch' &&
        !!list(mutation.commands).length && list(mutation.commands).every(command =>
          command.kind === 'presentation.addImage' && command.slideId === currentSlide().id);
      const addsDrawing = copyingDrawings || ['presentation.pasteShapes', 'presentation.addTextShape', 'presentation.addShape', 'presentation.addConnector',
        'presentation.addImage', 'presentation.addTable', 'presentation.addAttachment',
        'presentation.addVideo', 'presentation.addAudio'].includes(text(mutation.kind))
        || mutation.kind === 'presentation.processPictures' && mutation.mode === 'stitch';
      let beforePaste: Set<unknown> | undefined;
      if (document.format === 'pptx' && (pictureBatch || addsDrawing && mutation.slideId === currentSlide().id)) {
        const drawings = list(currentSlide().elements);
        beforePaste = new Set(copyingDrawings ? editorUI.get('pptx').slideTargets(drawings).map(({ shape }) => shape.id) : drawings.map(shape => shape.id));
      }
      const beforeSlideInsert = document.format === 'pptx'
        && (mutation.kind === 'presentation.addSlide' || slideNavigation?.kind === 'copy' || slideNavigation?.kind === 'insert')
        ? new Set(list(obj(snapshot.presentation).slides).map(page => page.id)) : undefined;
      const previousTableCell = slideCell;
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
        sheetActions.audit.clear();
      }
      const changedSheetInteraction = document.format==='xlsx' && obj(mutation.xlsxInteraction).replace===true
        && update.revision!==document.revision;
      const movedSlideCursor = document.format === 'pptx' && update.cursor !== previousCursor;
      if (movedSlideCursor && ['presentation.addShape', 'presentation.addConnector'].includes(text(mutation.kind))) {
        editorUI.get('pptx').rememberSlideDrawingPreset(text(mutation.preset));
      }
      const movedPdfCursor = document.format === 'pdf' && update.cursor !== previousCursor;
      const relocatedChart = movedSheetCursor && mutation.kind==='sheet.moveChartToSheet';
      if (relocatedChart) selectedDrawing=undefined;
      let restoredSheet: SheetViewAnchor | undefined;
      if (movedSheetCursor && data.direction === 'undo') restoredSheet = sheetHistory.get(previousCursor)?.before;
      if (movedSheetCursor && data.direction === 'redo') restoredSheet = sheetHistory.get(update.cursor)?.after;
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
      if (movedWordCursor && data.direction === 'undo') wordHistorySelection = wordSelectionHistory.get(previousCursor)?.before ?? update.change?.selection;
      if (movedWordCursor && data.direction === 'redo') wordHistorySelection = wordSelectionHistory.get(update.cursor)?.after ?? update.change?.selection;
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
      if ((mutation.kind === 'presentation.insertTextToken' || mutation.kind==='presentation.replaceTextRange') && slideTextRange && slideTextRange.shapeId === mutation.shapeId
        && slideTextRange.slideId === mutation.slideId) {
        const start = number(obj(mutation.range).start) + text(mutation.kind==='presentation.replaceTextRange'?mutation.text:obj(mutation.token).text).length;
        slideTextRange = { ...slideTextRange, start, end: start };
      }
      if (document.format === 'pdf') {
        const restored = movedPdfCursor && (data.direction === 'undo' ? pdfSelectionHistory.get(previousCursor)?.before
          : data.direction === 'redo' ? pdfSelectionHistory.get(update.cursor)?.after : undefined);
        if (restored) {
          pdf = restored.target.page;
          pdfTarget = restored.target;
          pdfReselect = restored.target;
          pdfRestoreLocation = restored.location?.page === pdf ? restored.location : undefined;
          pdfPageSelection.clear();
          for (const page of restored.pages) pdfPageSelection.add(page);
          pdfPagePivot = restored.pivot;
          localStorage.setItem(savedPage, String(pdf));
        } else if (selectedPdfPage !== undefined) {
          const selection = typeof selectedPdfPage === 'number' ? { page:selectedPdfPage, group:[selectedPdfPage] } : selectedPdfPage;
          pdf = selection.page;
          localStorage.setItem(savedPage, String(pdf));
          pdfPageSelection.clear();
          for (const page of selection.group) pdfPageSelection.add(page);
          pdfPagePivot = pdf;
          if (selection.location) pdfRestoreLocation = selection.location;
          if (selection.target?.page===pdf) pdfReselect=selection.target;
          pdfTarget = { page: pdf };
        } else if (!data.direction || movedPdfCursor) {
          // Rebuilding the reader after an in-page edit must preserve its temporary rotation and anchor.
          if (beforePdf?.location?.page === pdf) pdfRestoreLocation = beforePdf.location;
          const editOperation = text(pdfEdit?.operation);
          const keepsObject = ['replaceText','setTextStyle','clearTextStyle','setTextBlockGeometry','setImagePlacement',
            'setImageCrop','setImageOpacity','replaceImageOccurrence'].includes(editOperation)
            || editOperation==='batch' && Boolean(beforePdf?.target.image)
              && list(pdfEdit?.edits).every(item=>['setImagePlacement','setImageCrop'].includes(text(item.operation)))
            || editOperation==='batch' && Boolean(beforePdf?.target.textBlocks?.length || beforePdf?.target.textStyleRanges?.length)
              && list(pdfEdit?.edits).every(item=>['setTextBlockGeometry','setTextStyle','clearTextStyle'].includes(text(item.operation)))
            || Boolean(beforePdf?.target.fieldWidgets?.length) && (editOperation==='duplicateFormField'
              || editOperation==='batch' && list(pdfEdit?.edits).every(item=>['updateFormField','duplicateFormField'].includes(text(item.operation))))
            || pdfEdit?.fieldId && pdfEdit.fieldId === beforePdf?.target.field?.id
            || (editOperation.startsWith('update') || editOperation==='moveAnnotation') && pdfEdit?.annotationId && pdfEdit.annotationId === beforePdf?.target.annotation?.id;
          if (movedPdfCursor && keepsObject) {
            pdfReselect = beforePdf?.target;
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
      if (document.format === 'pptx' && currentSlideInlineEditor()) {
        observeSlideRevision(update);
        app.markTabDirty(tab, update.dirty || slideRecovery.hasDraft);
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
        if (!data.direction) for (const cursor of wordRevisionHistory.keys()) {
          if (cursor >= update.cursor) wordRevisionHistory.delete(cursor);
        }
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
          wordRevisionHistory.set(update.cursor, { before: reviewBefore.resolved, after: after && text(after.id), resolvedIndex });
          if (reviewBefore.active === wordReview.activeId) locateWordReview(after && text(after.id), undefined, resolvedIndex);
        } else if (data.direction) {
          const location = wordRevisionHistory.get(data.direction === 'undo' ? previousCursor : update.cursor);
          if (location) {
            if (data.direction === 'undo') locateWordReview(location.before);
            else locateWordReview(location.after, undefined, location.resolvedIndex);
          }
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
            if (range) selectWordCells(cell, range);
          }
        }
      }
      if (drawingsBefore && movedWordCursor) {
        const id = [...wordGraphics.keys(),...wordPictures.keys()].find(key=>!drawingsBefore.has(key));
        const frame = id && documentRoot.querySelector<HTMLElement>('[data-word-picture="'+CSS.escape(id)+'"],[data-word-graphic="'+CSS.escape(id)+'"]');
        if (frame) {
          window.getSelection()?.removeAllRanges();
          selectWord(frame);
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
        for (const cursor of pdfSelectionHistory.keys()) if (cursor >= update.cursor) pdfSelectionHistory.delete(cursor);
        const after=pdfHistoryAnchor();
        if (pdfReselect?.page===after.target.page) after.target=pdfReselect;
        pdfSelectionHistory.set(update.cursor, { before:beforePdf, after });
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
      if (changedSheetInteraction) {
        const source = sheetHistory.get(previousCursor)?.before;
        sheetHistory.delete(previousCursor);
        if (update.cursor===previousCursor) sheetHistory.set(update.cursor,{before:source ?? beforeSheet,after:restoredSheet ?? sheetView?.selectionAnchor()});
      } else if (movedSheetCursor && !data.direction) {
        for (const cursor of sheetHistory.keys()) if (cursor >= update.cursor) sheetHistory.delete(cursor);
        sheetHistory.set(update.cursor, { before: beforeSheet, after: restoredSheet ?? sheetView?.selectionAnchor() });
      }
      if ((movedWordCursor || revisedWordPaste) && !data.direction) {
        if (disposed && wordSelection?.after) rememberWordRange(update.revision,wordSelection.after);
        if (mergedTyping) beforeSelection=wordSelectionHistory.get(update.cursor)?.before ?? beforeSelection;
        for (const cursor of wordSelectionHistory.keys()) if (cursor >= update.cursor) wordSelectionHistory.delete(cursor);
        wordSelectionHistory.set(update.cursor, { before: beforeSelection, after: wordSelection?.after ?? currentWordRange() });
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
      const currentSlideIntent = !disposed && pageChoice === slidePageChoice && selectionChoice === slideSelectionChoice;
      if (movedSlideCursor && design && slideMasterSelection && !disposed) {
        const model = obj(snapshot.presentation);
        const before = slideMasterSelection.partPath;
        const changed = data.direction === 'undo' ? masterChanges.get(previousCursor)?.before
          : data.direction === 'redo' ? masterChanges.get(update.cursor)?.after : undefined;
        const masters = list(model.masters), layouts = list(model.layouts);
        let after = changed;
        if (!data.direction) {
          for (const cursor of masterChanges.keys()) if (cursor >= update.cursor) masterChanges.delete(cursor);
          const kind = text(mutation.kind);
          const added = (name: string, items: Fields[]) => items.find(item =>
            !list(design[name]).some(older => older.partPath === item.partPath));
          if (kind === 'presentation.addSlideMaster' || kind === 'presentation.duplicateSlideMaster') {
            after = text(added('masters', masters)?.partPath);
          } else if (kind === 'presentation.addSlideLayout') after = text(added('layouts', layouts)?.partPath);
          else if (kind === 'presentation.deleteSlideLayout') {
            after = text(obj(list(design.layouts).find(l => l.partPath === before)?.master).partPath);
          } else if (kind === 'presentation.deleteSlideMaster') after = text(masters[0]?.partPath);
          if (after) masterChanges.set(update.cursor, { before, after });
        }
        if (after && after !== before && [...masters, ...layouts].some(item => item.partPath === after)) {
          switchSlideMaster(after);
          documentRoot.closest('.office-workspace')?.querySelector<HTMLElement>('.office-master-nav [aria-current=page]')
            ?.scrollIntoView({ block: 'nearest' });
        }
      }
      if (movedSlideCursor && data.direction && currentSlideIntent && !slideMasterSelection) {
        const anchor = data.direction === 'undo' ? slideSelectionHistory.get(previousCursor)?.before
          : slideSelectionHistory.get(update.cursor)?.after;
        if (anchor) restoreSlideNativeSelection(anchor, true);
      }
      if (movedSlideCursor && currentSlideIntent) {
        if (slideNavigation) finishSlideNavigationEdit(slideNavigation, beforeSlide?.thumbnails, beforeSlideInsert);
        else if (beforeSlideInsert && currentSlide().id === beforeSlide?.slideId) {
          const pages = list(obj(snapshot.presentation).slides);
          const index = pages.findIndex(page => !beforeSlideInsert.has(page.id));
          if (index >= 0) openPage?.(index + 1);
        }
      }
      if (document.format === 'pptx' && currentSlideIntent && (pictureBatch || mutation.slideId === currentSlide().id)) {
        const shapes = editorUI.get('pptx').slideTargets(list(currentSlide().elements));
        const ids = Array.isArray(mutation.shapeIds) ? new Set(mutation.shapeIds) : undefined;
        const grouped = mutation.kind === 'presentation.groupShapes' && ids
          ? shapes.find(({ shape }) => shape.type === 'group' && list(shape.children).length === ids.size
            && list(shape.children).every(child => ids.has(child.id)))?.shape
          : undefined;
        const merged = movedSlideCursor && mutation.kind === 'presentation.mergeShapes' ? [...ids ?? []].map(text)[0] : undefined;
        const replacedPlaceholder = movedSlideCursor && text(mutation.placeholderId);
        if (grouped || beforeGroup || beforePaste && (!copyingDrawings || movedSlideCursor) || replacedPlaceholder || merged) {
          const surface = documentRoot.querySelector('.slide-surface[data-document-page="' + (slide + 1) + '"]');
          const after = merged ? [merged] : replacedPlaceholder ? [replacedPlaceholder] : grouped ? [text(grouped.id)] : beforeGroup ? list(beforeGroup.shape.children).map(child => {
            const target = shapes.find(({ shape }) => shape.id === child.id);
            const parent = target?.parent;
            return text(parent?.groupCompensation && parent.id !== beforeGroup.parent?.id ? parent.id : child.id);
          })
            : copyingDrawings ? shapes.filter(({ shape, parent }) => !beforePaste?.has(shape.id) && (!parent || beforePaste?.has(parent.id)))
              .map(({ shape }) => text(shape.id))
              : list(currentSlide().elements).filter(shape => !beforePaste?.has(shape.id)).map(shape => text(shape.id));
          const newTable = mutation.kind === 'presentation.addTable' && after.length === 1
            ? shapes.find(({ shape }) => shape.id === after[0] && shape.type === 'table')?.shape : undefined;
          if (newTable) {
            focusSlideTableCell(newTable, surface, 0, 0, data.editInsertedTable === true);
          } else setSlideSelection(after, surface);
          if ((grouped || beforeGroup || copyingDrawings || replacedPlaceholder && !newTable || slidePlacementBefore || merged) && after[0]) {
            surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(after[0]) + '"]')?.focus({ preventScroll: true });
          }
        }
        if (shapeIds.includes(text(mutation.shapeId)) && /^presentation\.(?:insert|delete)Table(?:Row|Column)$/u.test(text(mutation.kind))) {
          const table = shapes.find(({ shape }) => shape.id === mutation.shapeId)?.shape;
          const [priorRow, priorColumn] = (previousTableCell ?? '').split(':').slice(-2).map(Number);
          const rowChange = text(mutation.kind).endsWith('Row');
          const reference = rowChange ? mutation.referenceRowId ?? mutation.rowId : mutation.referenceColumnId ?? mutation.columnId;
          const position = Number(text(reference).split(':').at(-1)) + Number(mutation.position === 'after');
          if (table && Number.isFinite(position)) {
            const surface = documentRoot.querySelector('.slide-surface[data-document-page="' + (slide + 1) + '"]');
            focusSlideTableCell(table, surface, rowChange ? position : priorRow || 0, rowChange ? priorColumn || 0 : position);
          }
        }
        if (movedSlideCursor && shapeIds.includes(text(mutation.shapeId)) && mutation.kind === 'presentation.splitTableCell'
          && mutation.rows && mutation.columns && slideCell === mutation.cellId) {
          const table = shapes.find(({ shape }) => shape.id === mutation.shapeId)?.shape;
          const [row, col] = text(mutation.cellId).split(':').slice(-2).map(Number);
          const lastRow = list(table?.rows)[row! + number(mutation.rows) - 1];
          const end = text(list(lastRow?.cells)[col! + number(mutation.columns) - 1]?.id);
          if (end && end !== slideCell) setSlideSelection(shapeIds, currentSlideSurface(), slideCell, end);
        }
        if (shapeIds.includes(text(mutation.shapeId)) && mutation.kind === 'presentation.mergeTableCells') {
          const table = shapes.find(({ shape }) => shape.id === mutation.shapeId)?.shape;
          const coordinates = (value: unknown) => text(value).split(':').slice(-2).map(Number);
          const [startRow, startCol] = coordinates(mutation.startCellId);
          const [endRow, endCol] = coordinates(mutation.endCellId);
          const surface = documentRoot.querySelector('.slide-surface[data-document-page="' + (slide + 1) + '"]');
          if (table) focusSlideTableCell(table, surface, Math.min(startRow!, endRow!), Math.min(startCol!, endCol!));
        }
      }
      if (movedSlideCursor && !data.direction) {
        for (const cursor of slideSelectionHistory.keys()) if (cursor >= update.cursor) slideSelectionHistory.delete(cursor);
        slideSelectionHistory.set(update.cursor, { before: beforeSlide, after: currentSlideIntent ? slideNativeSelection() : beforeSlide });
      }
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
  async function editPdfTextBlocks(selection:PdfSelection, style?:Fields, revision=document?.revision): Promise<void> {
    const ids=new Set(selection.textBlocks?.map(block=>block.id));
    const stillSelected=()=>document?.format==='pdf' && document.mode==='edit' && document.revision===revision
      && pdfTarget.page===selection.page && pdfTarget.textBlocks?.length===ids.size
      && pdfTarget.textBlocks.every(block=>ids.has(block.id));
    const changed=()=>new Error(local(['PDF 文字块选区已变化，请重新选择。','The PDF text block selection changed. Select the blocks again.']));
    if (!ids.size || !stillSelected()) throw changed();
    const result=await get({page:selection.page},request?.signal);
    if (result.document.revision!==revision || !stillSelected()) throw changed();
    const runs=list(list(result.content.pages)[0]?.textItems).filter(run=>ids.has(run.textBlockId) && text(run.text));
    if (new Set(runs.map(run=>run.textBlockId)).size!==ids.size || runs.length>1000
      || runs.some(run=>!Object.keys(obj(run.editTarget)).length || editorUI.get('pdf').pdfNativeEditNotice(run))) {
      throw new Error(local(['无法安全修改所选文字块。','The selected PDF text blocks cannot be changed safely.']));
    }
    const edits=runs.map(run=>style ? {operation:'setTextStyle',pageNumber:selection.page,target:run.editTarget,
      start:0,end:text(run.text).length,style} : {operation:'replaceText',pageNumber:selection.page,target:run.editTarget,text:''});
    if (edits.length) await applyCommand({edit:{operation:'batch',edits}});
  }
  function confirmPdfBlockDelete(anchor:HTMLElement,selection:PdfSelection):void {
    const count=selection.textBlocks?.length ?? 0;
    if (!count) return;
    const revision=document?.revision;
    const label=count===1 ? local(['删除文字块','Delete text block']) : local(['删除 '+count+' 个文字块','Delete '+count+' text blocks']);
    app.popups.menu(anchor.getBoundingClientRect(),[{label,icon:'trash-2',
      danger:true,run:()=>app.act(()=>editPdfTextBlocks(selection,undefined,revision))}]);
  }
  function pdfNativeTextSelection() {
    const range=pdfTarget.textRange;
    const source=text(pdfTarget.text?.text);
    const target=obj(pdfTarget.text?.editTarget);
    return range && range.end>range.start && range.end<=source.length && Object.keys(target).length && !editorUI.get('pdf').pdfNativeEditNotice(pdfTarget.text)
      ? {range,source,target,pageNumber:pdfTarget.page,selected:source.slice(range.start,range.end),
        blockId:text(pdfTarget.text?.textBlockId)} : undefined;
  }
  function pdfClipboardSelection(event:ClipboardEvent): boolean {
    return document?.format==='pdf' && document.mode==='edit' && snapshot.pdfLegacyPageReorderOnly!==true
      && ['general','content'].includes(documentRoot.dataset.pdfTool ?? 'general') && !(event.target instanceof Element
      && event.target.closest('input,textarea,select,[contenteditable=true]'));
  }
  function replacePdfClipboard(selection:NonNullable<ReturnType<typeof pdfNativeTextSelection>>,value:string): Fields {
    const {range,target,pageNumber}=selection;
    return {operation:'replaceText',pageNumber,target,replacements:[{...range,text:value}]};
  }
  const pastePdfClipboard = async (value:string, selection=pdfNativeTextSelection(), insert=false) => {
    if (document?.format!=='pdf' || document.mode!=='edit' || snapshot.pdfLegacyPageReorderOnly===true) return;
    const plain=value.replace(/\r\n?/gu,'\n').replace(/[\x00-\x08\x0b-\x1f\x7f]/gu,'').replace(/\t/gu,'    ');
    if (!plain.trim()) return;
    if (plain.length>100_000) throw new RangeError(local(['PDF 粘贴文本最多 100000 个字符','Paste up to 100,000 PDF characters']));
    if (selection) {
      if (!plain.includes('\n')) { await applyCommand({edit:replacePdfClipboard(selection,plain)}); return }
      const generation=document.revision;
      const result=await get({page:selection.pageNumber},request?.signal);
      if (result.document.revision!==generation || document.revision!==generation) return;
      const page=list(result.content.pages)[0];
      const block=list(page?.textBlocks).find(item=>item.id===selection.blockId);
      const run=list(page?.textItems).find(item=>editorUI.get('pdf').samePdfEditorNode(selection.target,item.editTarget));
      const start=number(run?.textBlockStart)+selection.range.start;
      const end=number(run?.textBlockStart)+selection.range.end;
      if (block?.canEditText!==true || typeof block.text!=='string' || run?.textBlockId!==block.id
        || block.text.slice(start,end)!==selection.selected) {
        throw new Error(local(['这段文字的现有样式只支持单行粘贴。','This text’s formatting supports single-line paste.']));
      }
      await applyCommand({edit:{operation:'setTextBlockGeometry',pageNumber:selection.pageNumber,target:block.target,
        text:block.text.slice(0,start)+plain+block.text.slice(end)}});
      return;
    }
    if (!insert) {
      throw new Error(local(['请先选中文字，或双击文字块定位输入。','Select text or double-click a text block to position the insertion point.']));
    }
    const bounds=list(snapshot.pageSizes)[pdf-1];
    const box=Array.isArray(bounds?.cropBox) ? bounds.cropBox as number[] : [0,0,612,792];
    const location=pdfTarget.point ?? {x:box[0]!+28,y:box[3]!-44};
    const lines=plain.split('\n');
    const commands=lines.flatMap((line,index)=>line
      ? [{operation:'appendText',pageNumber:pdf,text:line,x:location.x,y:location.y-index*17,fontSize:12}] : []);
    await applyCommand({edit:commands.length===1 ? commands[0] : {operation:'batch',edits:commands}});
  };
  host.addEventListener('cut',event=>{
    if (!pdfClipboardSelection(event) || !event.clipboardData || obj(snapshot.pdfAccess).copy===false) return;
    const selection=pdfNativeTextSelection();
    if (!selection) return;
    event.preventDefault();
    event.clipboardData.setData('text/plain',selection.selected);
    command({edit:replacePdfClipboard(selection,'')});
  });
  host.addEventListener('paste',event=>{
    if (!pdfClipboardSelection(event) || !event.clipboardData) return;
    const plain=event.clipboardData.getData('text/plain');
    if (!plain) return;
    event.preventDefault();
    app.act(()=>pastePdfClipboard(plain));
  });
  host.addEventListener('keydown', event => {
    const annotation=pdfTarget.annotation;
    if (document?.format==='pdf' && document.mode==='edit' && documentRoot.dataset.pdfTool==='annotation'
      && !documentRoot.hasAttribute('data-pdf-drawing') && event.target===documentRoot
      && !event.isComposing && !event.defaultPrevented && ['Backspace','Delete'].includes(event.key)
      && annotation?.subtype==='FreeText' && typeof annotation.ref==='string' && !(number(annotation.flags)&(64|128))
      && obj(snapshot.pdfAccess).annotate!==false && selectedPdfAnnotations.size<2) {
      event.preventDefault();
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
      confirmPdfBlockDelete(pdfSelectionStatus,pdfTarget);
      return;
    }
    if (event.key==='Escape' && sheetActions?.painter && !event.defaultPrevented && !event.isComposing) {
      sheetActions.cancelPainting();
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (event.defaultPrevented || event.isComposing) return;
    if (event.key === 'F5' && !event.ctrlKey && !event.metaKey && !event.altKey && document?.format === 'pptx'
        && !slideMasterSelection && !host.querySelector('dialog[open]')
        && !(event.target instanceof Element && event.target.closest('input,textarea,select,[contenteditable="true"]'))) {
      event.preventDefault();
      event.stopPropagation();
      if (!event.repeat) presentSlides(event.shiftKey ? 'current' : 'beginning');
      return;
    }
    if (event.key === 'Tab' && !event.ctrlKey && !event.metaKey && !event.altKey
      && document?.format === 'pptx' && document.mode === 'edit' && !slideMasterSelection && !drawingTool && !slideBrush) {
      const surface = currentSlideSurface();
      if (surface) {
        // Follow the browser's focus order without intercepting Tab or changing pointer selection.
        const selectFocusedDrawing = (focus: FocusEvent) => {
          const target = focus.target;
          const shape = target instanceof HTMLElement ? target.dataset.slideShape : undefined;
          if (shape && !event.defaultPrevented && surface === currentSlideSurface()) setSlideSelection([shape], surface);
        };
        surface.addEventListener('focusin', selectFocusedDrawing, { once: true, signal: viewEvents.signal });
        window.setTimeout(() => surface.removeEventListener('focusin', selectFocusedDrawing));
      }
      return;
    }
    if (event.key === 'Escape' && leaveSlidePathEditing()) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (event.key === 'Escape' && slideTableTool) {
      stopSlideTableTool();
      syncRibbon();
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (event.key === 'Escape' && (drawingTool || slideBrush)) {
      event.preventDefault();
      event.stopPropagation();
      if (event.repeat) return;
      const active = currentSlideSurface();
      if (active && slideFreeform.get(active)?.removeLast()) return;
      configureSlideTool();
      return;
    }
    if (document?.format !== 'pptx' || document.mode !== 'edit' || slideMasterSelection || event.isComposing
      || !(event.ctrlKey || event.metaKey) || event.altKey
      || !(event.target instanceof Element)
      || (!documentRoot.contains(event.target) && !event.target.closest('[data-slide-object]'))
      || event.target.closest('input,textarea,select,[contenteditable=true],[data-slide-inline-editor]')) return;
    const key = event.key.toLowerCase();
    const action = key === 'c' && shapeIds.length ? slideClipboard.copy : key === 'x' && shapeIds.length ? slideClipboard.cut
      : key === 'v' ? slideClipboard.paste : undefined;
    if (!action) return;
    event.preventDefault();
    event.stopPropagation();
    if (!event.repeat) app.act(action);
  });
  function commitInput(waitForNotes = false, keepRejectedText = false): Promise<void> | undefined {
    if (sheetView) {
      const pending = sheetView.commitInput();
      if (pending && !waitForNotes) app.act(() => pending);
      return pending;
    }
    const pending = document?.format === 'pptx' ? notesPane.flush() : undefined;
    if (pending && !waitForNotes) app.act(() => pending);
    if (document?.format === 'pptx') currentSlideInlineEditor()?.finish();
    const active = window.document.activeElement;
    if (active instanceof HTMLElement && host.contains(active)
      && active.matches('.document-inline-input, [data-slide-inline-editor], .office-properties :is(input, textarea, select)')) active.blur();
    if (waitForNotes && document?.format === 'pptx') {
      const textWrites = slideRecovery.flush(keepRejectedText);
      return Promise.all([pending, textWrites]).then(() => {});
    }
    return pending;
  }
  async function flushSlideEdits(allowRetainedDraft = false): Promise<void> {
    slideKeyboardNudge.finish();
    await commitInput(true, allowRetainedDraft);
    await slideTasks.get('save');
    await pendingMutation;
    if (!allowRetainedDraft && slideRecovery.hasDraft) {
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
    slideKeyboardNudge.finish();
    const previous = slideTasks.get('save');
    const pendingNote = notesPane.pending;
    const prepared = commitInput(true);
    if (previous && pendingMutation === slideSaveMutation && !pendingNote) {
      return Promise.all([previous, prepared]).then(() => {});
    }
    slideSaveMutation = pendingMutation;
    pendingSlideSaves++;
    const reserve = () => {
      const write = Promise.all([previous, prepared, pendingMutation]).then(async () => {
        if (slideRecovery.hasDraft) {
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
    closeWordPasteResult?.();
    await commitInput(true);
    if (document?.format === 'pdf') await pdfReader?.commitTextEdit();
    if (document?.format === 'docx') {
      await equations.commit();
    }
    await pendingMutation;
    await persistCurrentDocument();
  }
  async function acknowledgeSlideSave(source:View, saved:View):Promise<boolean> {
    const mounted = mountedSlidePages;
    if (!mounted || source.mode !== 'edit' || source.astRevision === undefined || source.astRevision !== snapshot.revision
        || mounted.revision !== source.revision || mounted.astRevision !== source.astRevision
        || saved.id !== source.id || saved.path !== source.path || saved.name !== source.name || saved.mode !== source.mode
        || saved.cursor !== source.cursor || saved.dirty || saved.cleanCursor !== source.cursor || saved.revision < source.revision) return false;
    // A successful disk write and an unchanged cursor do not establish AST
    // identity. Check the live session again, including concurrent edits.
    const latest = await app.api<View>('document.status', scope);
    if (disposed || busy || request?.signal.aborted || document !== source || mounted !== mountedSlidePages || mounted.pending
        || latest.id !== saved.id || latest.revision !== saved.revision || latest.astRevision !== source.astRevision
        || latest.version !== saved.version || latest.path !== saved.path || latest.mode !== saved.mode
        || latest.cursor !== saved.cursor || latest.cleanCursor !== saved.cleanCursor || latest.dirty
        || latest.canRedo !== source.canRedo || latest.canUndo !== source.canUndo
        || Number(documentRoot.dataset.currentDocumentRevision) > latest.revision
        || currentSlideInlineEditor()?.hasDraft() || notesPane.hasDraft || slideMasterSelection
        || slideCompanion?.dialog.open || slideSorter?.dialog.open) return false;
    document = latest;
    mounted.revision = latest.revision;
    const prior = String(source.revision), current = String(latest.revision);
    const advance = (surface:HTMLElement) => {
      if (surface.dataset.documentRevision === prior && surface.dataset.astRevision === String(latest.astRevision)) {
        surface.dataset.documentRevision = current;
      }
    };
    mounted.pages.forEach(advance);
    navContent.querySelectorAll<HTMLElement>('.slide-surface[data-document-revision]').forEach(advance);
    observeSlideRevision(latest);
    documentRoot.dataset.previewDocumentRevision = current;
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
      pdfFind.open(find.isConnected ? find : ribbon);
      return;
    }
    if (document?.mode !== 'edit') return;
    if (document.format === 'pptx' && (event.defaultPrevented || event.altKey)) return;
    const target = event.target instanceof Element ? event.target : undefined;
    const worksheetReady = document.format === 'xlsx' && target?.matches('.worksheet-grid[data-entry-mode="ready"] .worksheet-cell-input');
    const textInput = !worksheetReady && target?.closest('input,textarea,select,[contenteditable]');
    if (document.format === 'pptx' && !event.shiftKey && !slideMasterSelection && !drawingTool && !slideBrush && !slideTableTool
      && event.target instanceof Element && currentSlideSurface()?.contains(event.target)) {
      const format = key === 'b' ? 'bold' : key === 'i' ? 'italic' : key === 'u' ? 'underline' : undefined;
      const shape = event.target.closest<HTMLElement>('[data-slide-shape]');
      if (format && shape && (shapeIds.includes(shape.dataset.slideShape ?? '') || event.target.closest('[data-slide-inline-editor]'))
        && !currentSlideInlineEditor()?.composing()) {
        if (!event.repeat) syncRibbon();
        if (slideContext?.toggleFormat(format, !event.repeat)) {
          event.preventDefault();
          event.stopPropagation();
          return;
        }
      }
    }
    if (document.format === 'docx' && !event.defaultPrevented && !event.altKey && !event.shiftKey &&
      (key === 'f' || key === 'g' || key === 'h' && event.ctrlKey) && !host.querySelector('dialog[open]') &&
      (event.target instanceof Element && (documentRoot.contains(event.target) || ribbon.contains(event.target)) &&
        (!event.target.closest('input,textarea,select') || event.target.hasAttribute('data-word-paper-text')))) {
      event.preventDefault();
      event.stopPropagation();
      wordSearch.advanced(key === 'h', true, key === 'g');
    } else if (document.format === 'pdf' && !event.altKey && !event.shiftKey && (key === 'f' || key==='h')) {
      event.preventDefault();
      if (key==='h') pdfFind.replace(); else searchForm(ribbon);
    } else if (document.format === 'xlsx' && !event.altKey && !event.shiftKey && (key === 'f' || key === 'h' || (key === 'g' && !textInput))) {
      event.preventDefault();
      if (key === 'g') sheetSearch.special(); else sheetSearch.show(ribbon, key === 'h');
    } else if (document.format==='xlsx' && sheetTarget && !event.altKey && !event.shiftKey && !textInput &&
        (key==='d'||key==='r') && target?.closest('.worksheet-grid')) {
      event.preventDefault();
      if(sheetTarget.writable!==false)app.act(()=>sheetActions.fill({mode:'direction',direction:key==='d'?'down':'right'}));
    } else if (document.format === 'xlsx' && key === 'e' && !event.altKey && !event.shiftKey && !textInput) {
      event.preventDefault();
      if(!sheetView?.groupedSheets().length)sheetActions.smartFill();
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
    const selectionChoice = slideSelectionChoice;
    mode.setAttribute('aria-busy', 'true');
    try {
      const unfinished = document.format === 'docx' && document.mode === 'edit' ? paperInput.discard() : undefined;
      if (document.format === 'pptx') {
        deactivateSlideInteractions(currentSlideSurface());
        if (drawingTool || slideBrush) configureSlideTool();
      }
      await commitInput(true);
      if (document.format === 'pdf') await pdfReader?.commitTextEdit();
      await pendingMutation;
      if (sheetView?.hasDraft()) return;
      const edit = document.mode === 'read';
      if (!edit) { sheetSearch?.close(); sheetActions?.reset() }
      if (document.format === 'docx') {
        if (edit) wordEditAnchor = wordViewportAnchor();
        else {
          const range = wordStoryEdit?.bodyRange ?? unfinished
            ?? (handoff?.revision===document.revision ? handoff.range : undefined)
            ?? editorUI.get('docx').wordPaperSelection(documentRoot) ?? currentWordRange();
          wordModeSelection = range && { revision: document.revision, range };
          wordViewportToRestore = wordEditAnchor;
          wordStoryEdit = undefined;
          setWordFormatBrush();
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
      if (document.format === 'pptx') {
        slideViewport?.remember();
        slideModeViewport = slideViewport?.measure() ?? null;
        if (!edit) slideEditorSelection = slideNativeSelection();
      }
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
      if (document.format === 'pptx' && returnFromSlideReading) {
        if (edit) returnFromSlideReading = false;
        documentRoot.focus({ preventScroll: true });
      }
      if (document.format === 'pptx' && edit && slideEditorSelection && selectionChoice === slideSelectionChoice
        && currentSlide().id === slideEditorSelection.slideId) {
        restoreSlideNativeSelection({ ...slideEditorSelection, ...availableSlideSelection(currentSlide(), slideEditorSelection) });
      }
    } finally {
      slideModeViewport = undefined;
      switchingMode = false;
      mode.removeAttribute('aria-busy');
    }
  }
  mode.addEventListener('pointerdown', event => {
    if (sheetView?.hasComposition()) event.preventDefault();
    if (document?.format === 'docx' && document.mode === 'edit') {
      if (event.button===0) {
        const range=paperInput.prepareHandoff();
        // Blur may finish the composition before click. Keep the preedit's
        // original selection, not the collapsed range left by the button.
        wordModeHandoff=range&&{revision:document.revision,range};
        // Explicitly release the platform input context before replacing the
        // editable page. Cancelling the DOM preedit alone leaves its panel open.
        if (paperInput.composing) mode.focus({ preventScroll:true });
      }
      event.preventDefault();
    }
  });
  const download = button(app.tr('download'), () => app.act(async () => {
    const saved = await app.api<{ id: string }>('document.download', scope);
    const url = await app.objectUrl(saved.id);
    const link = element('a'); link.href = url; link.download = document?.name ?? tab.name; link.click();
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
    if (paperInput.composing) {
      documentRoot.addEventListener('compositionend',refreshWordFontMetrics,{once:true,signal:viewEvents.signal});
      return;
    }
    if (window.document.fonts.status!=='loaded') return;
    const before=editorUI.get('docx').wordFontMetricsId(wordTypography);
    if (before===editorUI.get('docx').wordFontMetricsId(wordTypography,true) && !measuredDuringFontLoad) return;
    // Replace a provisional prefix with a fresh prefix at the same revision.
    // Do not promote it to a full layout on a font notification alone.
    if (wordPrefix) firstWordPass=true;
    clearPaperPositions();
    wordTypography.availability.clear();
    fontEpoch++;
    // The page identity always changes. A completed face replacement only
    // invalidates block measurements that declared the changed family.
    if(measuredDuringFontLoad)provisionalFontEpoch++;
    content();
    schedulePaperPositions();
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
  host.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing || event.defaultPrevented || !returnFromSlideReading
      || document?.format !== 'pptx' || document.mode !== 'read' || switchingMode || window.document.fullscreenElement
      || window.document.querySelector('dialog[open], .popover .menu') || !window.getSelection()?.isCollapsed) return;
    event.preventDefault();
    event.stopPropagation();
    mode.click();
  }, { signal: viewEvents.signal });
  let displayPicker: HTMLSelectElement | undefined;
  let preferPresenter=false;
  let notesPane: ReturnType<typeof mountSlideNotesPane>;
  notes.addEventListener('input', syncSlideDraftStatus, { signal: viewEvents.signal });
  let slideKeyboardNudge: ReturnType<typeof mountSlideKeyboardNudge>;
  const slideTextToolbarFrame = slidePreviewFrame(viewEvents.signal);
  const slideRangeFrame = slidePreviewFrame(viewEvents.signal);
  let slideTextPointer: { id: number; moves: number; show?: () => void; refreshRibbon?: boolean } | undefined;
  const slideTextPointerEvents = { capture: true, signal: viewEvents.signal };
  function flushSlideRangeControls(): void {
    if (!slideTextPointer?.refreshRibbon) return;
    slideRangeFrame.cancel();
    slideTextPointer.refreshRibbon = false;
    if (!disposed && document?.format === 'pptx' && document.mode === 'edit') syncRibbon();
  }
  function finishSlideTextPointer(openTools = false): void {
    // A fast release may precede the last queued selectionchange. Update the
    // editor's own range now so both the ribbon and popup use the final offsets.
    const focus = window.document.activeElement;
    if (openTools && focus instanceof HTMLElement) slideInlineEditors.get(focus)?.syncSelection();
    flushSlideRangeControls();
    const pending = slideTextPointer;
    slideTextPointer = undefined;
    if (openTools) pending?.show?.();
  }
  documentRoot.addEventListener('pointerdown', event => {
    if (document?.format !== 'pptx' || event.button !== 0 || !event.isPrimary || !(event.target instanceof Element)
      || !event.target.closest('[data-slide-inline-editor], textarea.document-inline-input')) return;
    slideTextToolbarFrame.cancel();
    closeSlideTools?.();
    slideTextPointer = { id: event.pointerId, moves: 0 };
  }, slideTextPointerEvents);
  window.addEventListener('pointermove', event => {
    if (slideTextPointer?.id === event.pointerId) slideTextPointer.moves++;
  }, slideTextPointerEvents);
  window.addEventListener('pointerup', event => {
    if (slideTextPointer?.id !== event.pointerId) return;
    finishSlideTextPointer(true);
  }, slideTextPointerEvents);
  window.addEventListener('pointercancel', event => {
    if (slideTextPointer?.id === event.pointerId) finishSlideTextPointer();
  }, slideTextPointerEvents);
  window.addEventListener('blur', () => finishSlideTextPointer(), { signal: viewEvents.signal });
  // Shortcuts can be invoked while the pointer is still down.
  window.addEventListener('keydown', flushSlideRangeControls, slideTextPointerEvents);
  host.addEventListener('focusin', event => {
    if (document?.format !== 'pptx' || !(event.target instanceof HTMLElement) || ribbon.contains(event.target)) return;
    const next = navContent.contains(event.target) ? event.target.dataset.slideId : undefined;
    const changedTarget = Boolean(next) !== Boolean(slideClipboardThumbnail);
    slideClipboardThumbnail = next;
    if (changedTarget) scheduleRibbon();
  }, { signal: viewEvents.signal });
  window.addEventListener('keydown',event=>{
    if (event.key==='Escape' && !event.isComposing && host.offsetWidth && brushLabel()
      && !window.document.querySelector('dialog[open],.form-popover,.menu')) {
      event.preventDefault();
      event.stopImmediatePropagation();
      stopPdfBrush();
      return;
    }
    if(event.key==='Escape' && !event.isComposing && repeatPdfComments && host.offsetWidth
      && !window.document.querySelector('dialog[open],.form-popover,.menu'))setPdfRepeat(false);
  },{signal:viewEvents.signal,capture:true});
  window.document.addEventListener('copy', event => {
    if (document?.format !== 'docx' || wordIndependentClipboardTarget(event.target)) return;
    if (!event.clipboardData) return;
    if (wordTarget.table && wordTarget.cellRange && event.target instanceof Node && documentRoot.contains(event.target)) {
      const cells = editorUI.get('docx').wordTableClipboard(documentRoot, wordTarget.table, wordTarget.cellRange);
      if (cells) {
        event.clipboardData.setData('text/plain', cells.plain);
        event.clipboardData.setData('text/html', cells.html);
        event.preventDefault();
        return;
      }
    }
    const selected = editorUI.get('docx').plainWordSelection(documentRoot, window.getSelection());
    if (!selected) return;
    event.clipboardData.setData('text/plain', selected);
    const html = editorUI.get('docx').wordClipboardMarkup(window.getSelection(), wordNodes);
    if (html) {
      // Non-editable hyperlink and image runs may be endpoints of a copy.
      const live=window.getSelection(), dom=live?.rangeCount?live.getRangeAt(0):undefined;
      const boundary=(node:Node,offset:number)=>{
        const p=(node instanceof Element?node:node.parentElement)?.closest<HTMLElement>('p[data-paragraph]');
        if(p?.dataset.paragraph&&documentRoot.contains(p))return {paragraphId:p.dataset.paragraph,offset:editorUI.get('docx').wordSourceOffset(p,{node,offset})};
      };
      const start=dom&&boundary(dom.startContainer,dom.startOffset),end=dom&&boundary(dom.endContainer,dom.endOffset);
      const range=start&&end?{start,end}:editorUI.get('docx').wordPaperSelection(documentRoot);
      event.clipboardData.setData('text/html',wordTransferHtml(html,range));
    }
    event.preventDefault();
  }, { signal: viewEvents.signal });
  function wordIndependentClipboardTarget(target: EventTarget | null): boolean {
    if (!(target instanceof Element)) return false;
    const control = target.closest('input,textarea,[contenteditable]');
    return Boolean(control && control !== documentRoot
      && !(documentRoot.contains(control) && control.matches('[data-word-paper-text]')));
  }
  // A different document may become active while this pane stays mounted in another Dock.
  window.document.addEventListener('pointerdown',event=>{
    if (wordFormatBrush && event.target instanceof Element && !host.contains(event.target)
        && !event.target.closest('.office-group-popup,[data-word-popup]')) setWordFormatBrush();
  },{signal:viewEvents.signal,capture:true});
  function setWordFormatBrush(value?: typeof wordFormatBrush): void {
    if (value) cancelWordObjectBox();
    wordFormatBrush = value;
    if (value) {
      documentRoot.dataset.wordFormatBrush = value.persistent ? 'persistent' : 'once';
      closeWordFormatBar?.();
    }
    else delete documentRoot.dataset.wordFormatBrush;
    for (const control of ribbon.querySelectorAll('[data-office-command-id="Format painter"]')) {
      control.setAttribute('aria-pressed', String(Boolean(value&&!value.marker)));
    }
    for(const control of ribbon.querySelectorAll('[data-office-command-id="Highlight color"]'))
      control.setAttribute('aria-pressed',String(!!value?.marker));
  }
  function brushFormat(): WordFormatSample | undefined {
    if (!wordEditable() || !wordTarget.paragraph || obj(obj(obj(snapshot.word).settings).documentProtection).enforcement === true) return;
    return editorUI.get('docx').wordFormatSample(wordTarget.paragraph,wordTarget.start??0,wordTarget.end??0);
  }
  function wordClipboardStyles(word = obj(snapshot.word)): WordClipboardStyle[] {
    return list(obj(word.styleSheet).styles).filter(item => typeof item.id === 'string' && typeof item.name === 'string') as WordClipboardStyle[];
  }
  type ClipboardTarget = WordPasteTarget & { range?: WordHistorySelection; plain?: string };
  function wordClipboardSelection(range: WordHistorySelection | undefined = wordTarget.revisionRange &&
    { ...wordTarget.revisionRange, backward:wordTarget.backward }): ClipboardTarget | undefined {
    if (!wordEditable() || obj(snapshot.word).trackChanges === true) return;
    if (range && range.start.paragraphId !== range.end.paragraphId) {
      if (obj(obj(obj(snapshot.word).settings).documentProtection).enforcement === true) return;
      const { start, end } = range;
      const siblings = editorUI.get('docx').wordBodySiblings(list(obj(snapshot.word).blocks), start.paragraphId);
      const first = siblings?.findIndex(item => item.id === start.paragraphId) ?? -1;
      const last = siblings?.findIndex(item => item.id === end.paragraphId) ?? -1;
      if (!siblings || first < 0 || last <= first) return;
      const paragraphs = siblings.slice(first, last + 1);
      if (paragraphs.some(item => item.type !== 'paragraph' || !editorUI.get('docx').wordClipboardText(item))) return;
      const joins: Fields[] = [];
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
    const block = wordNodes.get(paragraphId) ?? wordTarget.paragraph;
    if (!paragraphId || !editorUI.get('docx').wordClipboardText(block) && !wordPageStoryParagraphs.has(paragraphId) && !wordControlParagraphs.has(paragraphId)
      && !wordNoteParagraphs.has(paragraphId) && !wordTextBoxParagraphs.has(paragraphId)) return;
    const startOffset=range?.start.offset ?? wordTarget.start ?? 0;
    const endOffset=range?.end.offset ?? wordTarget.end ?? text(block?.text).length;
    if (editorUI.get('docx').wordRangePermission(obj(snapshot.word))?.(paragraphId,startOffset,endOffset)===false) return;
    // A single paragraph still has an anchor and a focus. Keep their
    // direction for undo before asynchronous clipboard reads can move focus.
    return { paragraphId, startOffset, endOffset, range:range ?? (wordTarget.backward
      ? { ...editorUI.get('docx').wordParagraphSelection(paragraphId,startOffset,endOffset), backward:true } : undefined) };
  }

  async function pasteWord(mode: OfficePasteMode, clipboard?: OfficeClipboardData, selected: ClipboardTarget | undefined = wordClipboardSelection(),
    before?: WordHistorySelection): Promise<void> {
    if (!selected) return;
    const revision = document?.revision, sourceId = document?.id;
    let source = clipboard ?? await readOfficeClipboard(mode);
    if (disposed || !wordEditable() || document?.id !== sourceId || revision !== document?.revision) return;
    const localRange = editorUI.get('docx').wordParagraphSelection(selected.paragraphId, selected.startOffset, selected.endOffset);
    if (source.plain && source.html?.includes('<table data-mokrew-word-cells=') && !source.images?.length) {
      // Empty main-body paragraphs can accept a table. In a cell, story or
      // partial text range preserve the TSV separators as text instead.
      if (mode !== 'plain' && source.html.includes('data-mokrew-word-cells="grid"') && source.plain.includes('\t')
        && !selected.joins && !selected.startOffset && !selected.endOffset
        && list(obj(snapshot.word).blocks).some(p => p.id === localRange.start.paragraphId && p.type === 'paragraph' && !text(p.text))) {
        await applyCommand({ command: { kind: 'word.pasteTable', afterParagraphId: selected.paragraphId, text: source.plain } },
          undefined, { before: before ?? selected.range ?? localRange });
        return;
      }
      source = { plain: source.plain };
    }
    if (wordLocalPaste(localRange)) {
      selected={...selected,expectedLength:text(wordNodes.get(selected.paragraphId)?.text).length};
      if (wordControlParagraphs.has(selected.paragraphId) && wordControlParagraphs.get(selected.paragraphId)?.type!=='rich-text') {
        if (source.html || source.images?.length) app.alert(local(['当前内容控件只粘贴文字。','This content control accepts plain text only.']));
        if (source.plain) applyWordPaperInput({type:'insertText',text:source.plain.replace(/\r\n?/gu,'\n'),range:localRange});
        return;
      }
      if (source.images?.length) app.alert(local(['此区域不支持图片，已忽略图片。','Pictures are unsupported in this region and were skipped.']));
    }
    const styles = wordClipboardStyles();
    const last=selected.range?.end ?? {paragraphId:selected.paragraphId,offset:selected.endOffset};
    selected={...selected,hasSuffix:last.offset<text(wordNodes.get(last.paragraphId)?.text).length};
    const word = editorUI.get('docx');
    const id = selected.paragraphId;
    const plan = word.createWordPastePlan(source, selected, styles, {
      box: wordTextBoxParagraphs.get(id), story: wordPageStoryParagraphs.get(id),
      note: wordNoteParagraphs.get(id), control: wordControlParagraphs.get(id),
      bookmarks: list(obj(snapshot.word).bookmarks),
    });
    const place = before ?? selected.range ?? localRange;
    const valid = (expected: number) => !disposed && wordEditable() && document?.id === sourceId && document?.revision === expected;
    const commit = async (choice: OfficePasteMode, expected: number, replace?: string): Promise<void> => {
      if (!valid(expected)) return;
      const result = await plan(choice);
      if (!result || !valid(expected)) return;
      const { native, caret } = result;
      const after = caret && editorUI.get('docx').wordParagraphSelection(caret.paragraphId, caret.offset, caret.offset);
      const pasteId = replace ?? (result.options ? crypto.randomUUID() : undefined);
      const interaction = paperInteraction;
      await applyCommand({ command: pasteId ? { ...native, wordPasteId: pasteId } : native,
        ...(replace ? { replaceWordPaste: true } : {}) }, undefined, { before: place, after });
      if (!pasteId || !caret || !document || document.revision === expected || interaction !== paperInteraction) return;
      const saved = document.revision;
      closeWordPasteResult = word.showWordPasteResult(app, documentRoot, choice, caret,
        () => valid(saved), visibleWordAnchor, next => commit(next, saved, pasteId), () => { closeWordPasteResult = undefined });
    };
    if (revision !== undefined) await commit(mode, revision);
  }
  function wordLocalPaste(range: WordHistorySelection): boolean {
    const id = range.start.paragraphId;
    return id === range.end.paragraphId
      && (wordTextBoxParagraphs.has(id) || wordControlParagraphs.has(id) || wordPageStoryParagraphs.has(id) || wordNoteParagraphs.has(id));
  }
  async function wordPasteSpecial(anchor: HTMLElement, modes = false, captured?: WordQuickSelection, point?: DOMRect): Promise<void> {
    const at = wordClipboardSelection(captured?.range), revision = document?.revision, rect = point ?? anchor.getBoundingClientRect();
    if (!at) return;
    const range = captured?.range ?? at.range ?? currentWordRange() ?? editorUI.get('docx').wordParagraphSelection(at.paragraphId, at.startOffset, at.endOffset);
    const id = document?.id;
    const valid = () => !disposed && wordEditable() && document?.id === id && document?.revision === revision;
    const control = wordControlParagraphs.get(at.paragraphId);
    await editorUI.get('docx').openWordPasteMenu({
      app, anchor, rect, target: at, captured: Boolean(captured), showModes: modes,
      allowImages: !wordLocalPaste(range), allowRichText: !control || control.type === 'rich-text',
      styles: wordClipboardStyles, valid,
      restore() { if (host.isConnected && !host.closest('[hidden]')) placeWordRange?.(range, true); },
      apply: (mode, value) => pasteWord(mode, value, at, range),
    });
  }
  function wordTransferHtml(html:string,range?:WordHistorySelection){
    const revision=document?.revision,source=document?.id;
    return editorUI.get('docx').rememberWordFragment(html,range ? async()=>{
      const result=await get({view:'word-clipboard-fragment',range});
      if(result.document.id===source&&result.document.revision===revision)return result.content.fragment;
    }:undefined);
  }
  async function copyWordText(plain: string, html: string, range?:WordHistorySelection): Promise<void> {
    html=wordTransferHtml(html,range);
    if (html) await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([plain], { type: 'text/plain' }),
      'text/html': new Blob([html], { type: 'text/html' }) })]);
    else await navigator.clipboard.writeText(plain);
    scheduleWordMenu?.(true);
  }
  async function deleteWordSelection(selected: ClipboardTarget, before?: WordHistorySelection, keepEmptyFormat = false) {
    const { paragraphId, startOffset, endOffset } = selected;
    const control = wordControlParagraphs.get(paragraphId);
    const edit = control ? {kind:'word.updateContentControl',contentControlId:control.contentControlId,range:{startOffset,endOffset,text:''}}
      : { kind: 'word.editTextSelection', paragraphId, startOffset, endOffset, text: '', keepEmptyFormat,
        expectedLength:wordNoteParagraphs.has(paragraphId)||wordPageStoryParagraphs.has(paragraphId) ? text(wordNodes.get(paragraphId)?.text).length : undefined };
    const change = selected.joins ? { kind: 'document.batch', commands: [...selected.joins, edit] } : edit;
    await applyCommand({ command: change }, undefined, {
      before: before ?? selected.range ?? editorUI.get('docx').wordParagraphSelection(paragraphId, startOffset, endOffset),
      after: editorUI.get('docx').wordParagraphSelection(paragraphId, startOffset, startOffset),
    });
  }
  function clearWordContents() {
    if (wordTarget.cellRange) return clearWordCells();
    const selected = wordClipboardSelection();
    if (selected && (selected.joins || selected.startOffset !== selected.endOffset)) {
      app.act(() => deleteWordSelection(selected, selected.range, true));
    }
  }
  async function cutWord(selected: ClipboardTarget | undefined = wordClipboardSelection(), copied?: { plain: string; html: string }, before?: WordHistorySelection): Promise<void> {
    if (!selected || !selected.joins && selected.startOffset === selected.endOffset) return;
    const revision = document?.revision;
    const documentId = document?.id;
    await copyWordText(copied?.plain ?? selected.plain ?? text(wordTarget.paragraph?.text).slice(selected.startOffset, selected.endOffset),
      copied?.html ?? editorUI.get('docx').wordClipboardMarkup(window.getSelection(), wordNodes),before??selected.range);
    if (documentId === document?.id && revision === document?.revision && wordEditable()) {
      await deleteWordSelection(selected, before);
    }
  }
  window.document.addEventListener('cut', event => {
    if (document?.format !== 'docx' || !event.clipboardData || wordIndependentClipboardTarget(event.target)) return;
    const live = window.getSelection();
    if (!live?.anchorNode || !documentRoot.contains(live.anchorNode)) return;
    const owner = (live.anchorNode instanceof Element ? live.anchorNode : live.anchorNode.parentElement)?.closest('[data-paragraph]');
    if (owner) selectWord(owner, live);
    const selected = wordClipboardSelection();
    const plain = editorUI.get('docx').plainWordSelection(documentRoot, live);
    if (!selected || !plain || !selected.joins && selected.startOffset === selected.endOffset) {
      if (document.mode === 'edit') {
        event.preventDefault();
        if (plain && !selected) app.alert(local(['选区包含受保护或不可剪切的内容。','Selection contains protected or incompatible content.']));
      }
      return;
    }
    // The native cut event cannot tell us whether the system accepted the data.
    // Wait for the same clipboard write as the ribbon before deleting anything.
    event.preventDefault();
    const html = editorUI.get('docx').wordClipboardMarkup(live, wordNodes);
    app.act(() => cutWord(selected, { plain: selected.plain ?? plain, html }, selected.range));
  }, { signal: viewEvents.signal });
  documentRoot.addEventListener('paste', event => {
    if (document?.format !== 'docx' || document.mode !== 'edit' || !event.clipboardData
      || wordIndependentClipboardTarget(event.target)) return;
    const range = editorUI.get('docx').wordPaperSelection(documentRoot);
    const input = editorUI.get('docx').wordClipboardEvent(event.clipboardData);
    if (!input.plain && !input.html && !input.images?.length) return;
    if (range && wordLocalPaste(range)) {
      event.preventDefault();
      app.act(() => pasteWord('source',input,{paragraphId:range.start.paragraphId,startOffset:range.start.offset,endOffset:range.end.offset},range));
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
    const owner = wordBodyParagraph(window.getSelection()?.focusNode ?? null);
    if (owner) selectWord(owner, window.getSelection());
    if (!wordClipboardSelection()) {
      if (range && input.plain) {
        event.preventDefault();
        applyWordPaperInput({ type: 'insertText', text: input.plain.replace(/\r\n?/gu, '\n'), range });
      }
      return;
    }
    event.preventDefault();
    app.act(() => pasteWord('source', input));
  }, { signal: viewEvents.signal });
  copy.addEventListener('pointerdown', event => event.preventDefault());
  actions.append(copy, download, mode);

  const wordRecovery = element('div', 'word-input-recovery');
  const clearWordRecovery = () => {
    unsentWordText.delete(tab);
    wordRecovery.hidden = true;
  };
  const copyRecovery = button(local(['复制未提交文字', 'Copy unsubmitted text']), () => app.act(async () => {
    const value = unsentWordText.get(tab);
    if (!value) return;
    await copyWordText(value, '');
    if (unsentWordText.get(tab) === value) clearWordRecovery();
  }), 'copy', 'icon-button');
  const dismissRecovery = button(local(['清除未提交文字', 'Discard unsubmitted text']), clearWordRecovery, 'x', 'icon-button');
  wordRecovery.append(copyRecovery, dismissRecovery);
  wordRecovery.hidden = !unsentWordText.has(tab);
  actions.prepend(wordRecovery);
  for (const button of [copyRecovery, dismissRecovery]) button.addEventListener('pointerdown', event => event.preventDefault());
  const defaultWordLocale = () => text(obj(obj(snapshot.word).defaultLanguage).language);
  function selectedWordLocale(): string {
    return editorUI.get('docx').wordProofingLocale(wordTarget.paragraph, wordTarget.start ?? 0, defaultWordLocale());
  }
  function scanWordSpelling(anchor: HTMLElement): void {
    if (document?.format !== 'docx' || !wordEditable() || paperInput.composing
      || obj(obj(obj(snapshot.word).settings).documentProtection).enforcement || !window.mokrew?.checkSpelling) return;
    const previous = currentWordRange();
    const revision = document.revision;
    const valid = () => !disposed && wordEditable() && document?.revision === revision;
    editorUI.get('docx').openWordSpelling(app, anchor, obj(snapshot.word), ignored, () => wordSpelling?.refresh(), valid,
      target => placeWordRange?.(editorUI.get('docx').wordParagraphSelection(target.paragraphId,target.start,target.end),true),
      async (matches, replacement) => {
        if (!valid() || !matches.length) return;
        const first=matches[0]!;
        const before=editorUI.get('docx').wordParagraphSelection(first.paragraphId,first.start,first.end);
        const after=editorUI.get('docx').wordParagraphSelection(first.paragraphId,first.start,first.start+replacement.length);
        await applyCommand({command:{kind:'word.replaceFoundRanges',replacement,ranges:matches.map(target=>({
          paragraphId:target.paragraphId,startOffset:target.start,endOffset:target.end,expected:target.word,
        }))}},undefined,{before,after});
      },
      () => {
        if (previous) placeWordRange?.(previous, true);
      });
  }
  function wordSuggestionTarget() {
    const range = wordClipboardSelection();
    if (!range || range.joins) return undefined;
    const candidate = editorUI.get('docx').wordProofingRange(text(wordTarget.paragraph?.text), range.startOffset, range.endOffset);
    return candidate ? { paragraphId: range.paragraphId, ...candidate } : undefined;
  }
  // The dictionary result belongs to the displayed revision. Keep an
  // ownership flag only while this exact, non-nested menu is open.
  let wordSuggestionsOpen = false;
  async function showWordSuggestions(anchor: HTMLElement): Promise<void> {
    const candidate = wordSuggestionTarget();
    if (!candidate) return;
    const language = editorUI.get('docx').wordProofingLanguage(editorUI.get('docx').wordProofingLocale(wordTarget.paragraph, candidate.start, defaultWordLocale()));
    const location=anchor.getBoundingClientRect();
    const revision=document?.revision;
    const languages=await (dictionaries ??= window.mokrew?.wordDictionaries?.())?.catch(()=>{ dictionaries=undefined; return undefined });
    const base=language.split('-')[0]!.toLowerCase();
    const missing=languages && !languages.some(tag=>tag.split('-')[0]?.toLowerCase()===base);
    const offline=!window.mokrew?.wordSuggestions || (window.mokrew.wordDictionaries && !languages);
    const choices = missing || offline ? [] : wordSpelling?.choices(candidate)
      ?? await window.mokrew?.wordSuggestions?.(candidate.word, language) ?? [];
    const current = wordSuggestionTarget();
    if (disposed || revision!==document?.revision || current?.paragraphId !== candidate.paragraphId
      || current.start !== candidate.start || current.word !== candidate.word) return;
    const reason=offline ? local(['本机拼写服务不可用','Local spell checker unavailable']) :
      missing ? local(['本机没有此语言的词典','No local dictionary for this language'])+' · '+language :
      local(['没有拼写建议','No spelling suggestions']);
    const ignore=(scope:'once'|'all'|'clear')=>{
      if (scope==='clear') ignored.clear();
      else if (scope==='once') ignored.once(language,candidate);
      else ignored.all(language,candidate.word);
      if (ignored.count) ignoredSpellings.set(tab,ignored);
      else ignoredSpellings.delete(tab);
      wordSpelling?.refresh();
    };
    app.popups.menu(location,[
      ...(choices.length ? choices.map(replacement => ({
        label: replacement, run: () => app.act(() => replaceWordSuggestion(candidate,replacement)),
      })) : [{label:reason,disabled:true,run:()=>{}}]),
      { label:ignored.dictionary(language).has(candidate.word.normalize('NFC'))
        ? local(['从自定义词典移除','Remove from custom dictionary']) : local(['添加到词典','Add to dictionary']),
        run:()=>ignored.update(language,candidate.word,!ignored.dictionary(language).has(candidate.word.normalize('NFC'))) },
      { label:local(['忽略一次','Ignore once']), separated:true,disabled:!!offline||!!missing,run:()=>ignore('once') },
      { label:local(['全文忽略','Ignore all in document']),disabled:!!offline||!!missing,run:()=>ignore('all') },
      { label:local(['恢复本文档拼写检查','Reset ignored words in this document']),disabled:!ignored.count,run:()=>ignore('clear') },
      { label:local(['校对语言','Proofing language'])+' · '+language, separated:true,run:()=>wordLanguage.click() },
      { label:local(['自动更正','AutoCorrect'])+' · '+language,run:()=>editorUI.get('docx').openWordAutoCorrect(app,anchor,language) },
    ],{ caption:candidate.word+' · '+language, onClose:()=>{wordSuggestionsOpen=false} });
    wordSuggestionsOpen=true;
  }
  function replaceWordSuggestion(candidate: { paragraphId: string; start: number; end: number; word: string }, replacement: string) {
    const before = editorUI.get('docx').wordParagraphSelection(candidate.paragraphId, candidate.start, candidate.end);
    const after = editorUI.get('docx').wordParagraphSelection(candidate.paragraphId, candidate.start, candidate.start + replacement.length);
    return applyCommand({ command: {
      kind: 'word.replaceFoundRanges', ranges: [{ paragraphId: candidate.paragraphId,
        startOffset: candidate.start, endOffset: candidate.end, expected: candidate.word }], replacement,
    } }, undefined, { before, after });
  }
  function chooseWordLanguage(anchor:HTMLElement) {
    const paragraph = wordTarget.paragraph;
    const id = text(paragraph?.id);
    const selection=wordTarget.revisionRange,revision=document?.revision;
    if (!id || !wordEditable() || paperInput.composing ||
        selection && selection.start.paragraphId!==selection.end.paragraphId) return;
    const length = text(paragraph?.text).length;
    const start = wordTarget.start ?? 0;
    const end = wordTarget.end ?? length;
    const before=currentWordRange();
    app.form(anchor, [{ id: 'locale', label: local(['语言标签', 'Language tag']),
      value: selectedWordLocale() }], ({ locale }) => {
      if(disposed||!wordEditable()||document?.revision!==revision)
        throw new Error(local(['文稿已更改，请重新选择文字。','Document changed. Select the text again.']));
      return applyCommand({command:{
        kind:'word.setRunFormat',paragraphId:id,startOffset:start===end?0:start,
        endOffset:start===end?length:end, format:{language:locale?.trim()},
      }},undefined,before?{before,after:before}:undefined);
    });
  }
  const wordLanguage=button(local(['校对语言', 'Proofing language']),
    event=>chooseWordLanguage(event.currentTarget as HTMLElement),undefined,'word-proofing-status');
  status.insertBefore(wordLanguage, wordDirtyStatus);
  function syncWordLanguage(): void {
    wordLanguage.hidden = document?.format !== 'docx';
    if (wordLanguage.hidden) return;
    const current = selectedWordLocale();
    const range=wordTarget.revisionRange;
    wordLanguage.disabled = !wordEditable() || !text(wordTarget.paragraph?.text)
      || !!range&&range.start.paragraphId!==range.end.paragraphId;
    wordLanguage.textContent = current || local(['校对语言', 'Proofing language']);
  }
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
    const cells = wordTarget.cellRange, owner = document?.id, interaction = paperInteraction;
    const tableId = text(wordTarget.table?.id), cellId = text(wordTarget.cell?.id);
    return () => {
      if (disposed || !wordEditable() || document?.id !== owner || document?.revision !== revision) return;
      if (cells && tableId && cellId) {
        // A form may move DOM focus to the ribbon. Its cancelled operation
        // still belongs to the original grid, unless the user moved elsewhere.
        if (paperInteraction !== interaction || !documentRoot.isConnected || !documentRoot.getClientRects().length) return;
        const grid = editorUI.get('docx').wordTableCells(documentRoot,tableId);
        const active = grid.find(item=>item.dataset.wordCell===cellId);
        if (active && [cells.startCellId,cells.endCellId].every(id=>grid.some(item=>item.dataset.wordCell===id)))
          selectWordCells(active,cells);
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
            let selected:string|undefined;
            if(item.format==='pptx' && !slideMasterSelection && shapeIds.length===1) {
              const page=currentSlide();
              const matches=editorUI.get('pptx').slideTargets(list(page.elements)).filter(({shape})=>shape.id===shapeIds[0]);
              if(page.id && matches.length===1) selected=text(obj(matches[0]!.shape.meta).nodeId) ||
                'pptx:shape:'+page.id+':'+shapeIds[0];
            }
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
          if (document && request) editorUI.get('docx').openOfficeCustomProperties(app, document.name, list(obj(obj(snapshot.wordPackage).properties).custom),
            request.signal, native => applyCommand({ command: native }), 'word.setCustomProperty');
        }),
      }] : []),
      ...(item.format === 'pptx' ? [{
        label: local(['输出为 PDF','Export to PDF']), icon:'file-down',run:()=>app.act(()=>slideOutput.publish('pdf')),
      }, {
        label: local(['输出为视频','Export video']),icon:'video',run:()=>slideOutput.video(fileMenu),
      }, {
        label: local(['其他输出格式','Other output formats']),icon:'file-down',run:()=>app.act(()=>slideOutput.publish('pdf')),
      }, {
        label: local(['批量输出图片','Export images in batches']), icon:'images',run:()=>app.act(()=>slideOutput.publish('png')),
      }, {
        label: local(['转图片演示文稿','Picture presentation']),icon:'presentation',run:()=>app.act(()=>slideOutput.publish('pictures')),
      }, {
        label: local(['导出幻灯片图片', 'Export slide images']), icon: 'image-down', run: () => app.act(slideOutput.images),
      }, {
        label: local(['导出当前幻灯片图像','Export current slide image']),icon:'image-down',run:()=>app.act(slideOutput.page),
      }, {
        label: local(['导出备注和页面摘要','Export notes and outline']),icon:'file-text',run:slideOutput.notes,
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
              if (shapeId) requestAnimationFrame(() => {
                if (slide + 1 !== page || document?.revision !== revision) return;
                setSlideSelection([shapeId], currentSlideSurface());
                syncRibbon();
              });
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
          const properties = obj(obj(obj(snapshot.presentation).package).properties);
          if (document && request) editorUI.get('docx').openOfficeCustomProperties(app, document.name, list(properties.custom), request.signal,
            native => applyCommand({ command: native }), 'presentation.setCustomProperty');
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
      ...(item.format === 'pdf' ? [{ label: local(['导出全文纯文本', 'Export full text']), icon: 'file-text', run: () => app.act(() => pdfOutput.exportData('text')) }] : []),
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
          const books = editorUI.get('xlsx').workbookTools(tools, sheetHost.localData, sheets(), () => sheetTarget, locked);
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
  function pdfToolForTab(tab: string|undefined): PdfCanvasTool {
    if (tab==='forms') return pdfFilling || snapshot.pdfCertifiedFill ? 'fill' : 'form';
    if (tab==='comment') return 'annotation';
    if (tab==='protect') return 'redaction';
    if (tab==='edit' && pdfLinkEditing) return 'link';
    return tab==='edit' || tab==='picture' ? 'content' : 'general';
  }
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
  const quickPreview = button(app.tr('printPreview'), () => app.act(() => printDocument()), 'file-search');
  const quickPdf = button(local(['输出为 PDF','Export to PDF']), () => app.act(()=>slideOutput.publish('pdf')), 'file-down');
  const officeRibbon = createOfficeRibbon(app, ribbon, app.storage(':office-ribbon:' + id), fileMenu, [quickSave, quickPdf, quickPrint, quickPreview, undo, redo],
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
      commit: tab => document?.format==='pdf' && document.mode==='edit' ? pdfReader?.commitBeforeToolChange(pdfToolForTab(tab)) : undefined,
      refresh: () => {
        if (document?.format!=='pdf') return;
        pdfReader?.refreshTool();
        if (repeatPdfComments && documentRoot.dataset.pdfTool!=='annotation')setPdfRepeat(false);
        if (pdfTextBrush?.label && documentRoot.dataset.pdfTool!=='content')stopPdfBrush();
      },
    });
  function showWordShortcuts(){
    const root=documentRoot.ownerDocument;
    const restore=editorUI.get('docx').wordPaperSelection(documentRoot)??visibleWordTextRange();
    const revision=document?.revision;
    const title=local(['快捷键操作','Keyboard shortcuts']);
    const dialog=element('dialog','editor-close-dialog word-shortcuts');
    dialog.setAttribute('aria-label',title);
    const list=element('ul');
    for(const [label,key] of [
      [local(['新建','New']),'⌘N'],[local(['打开','Open']),'⌘O'],[app.tr('save'),'⌘S'],[app.tr('saveAs'),'⇧⌘S'],
      [app.tr('undo'),'⌘Z'],[app.tr('redo'),'⌘Y'],[local(['设置','Settings']),'⌘,'],
    ]){
      const row=element('li','',label+'　');
      row.append(element('kbd','',key));list.append(row);
    }
    dialog.append(element('strong','',title),element('p','','⌘ Command　⇧ Shift'),list,
      button(app.tr('close'),()=>dialog.close(),undefined,'flat-button'));
    dialog.addEventListener('keydown',e=>e.stopPropagation());
    dialog.addEventListener('close',()=>{
      dialog.remove();
      if(restore&&document?.revision===revision&&!disposed&&wordEditable())placeWordRange?.(restore,true);
    },{once:true});
    root.body.append(dialog);dialog.showModal();
  }
  let priorWordPanelFold:boolean|undefined;
  function setWordPanels(visible:boolean) {
    if (visible===!host.hasAttribute('data-word-hide-panels')) return;
    if (!visible) priorWordPanelFold=officeRibbon.snapshot().folded;
    host.toggleAttribute('data-word-hide-panels',!visible);
    officeRibbon.setWordPanelFold(!visible||!!priorWordPanelFold);
    if (visible) priorWordPanelFold=undefined;
    syncRibbon();
  }
  function systemWordCommands():WordMenuEntry[] {
    if(!document||document.format!=='docx')return [];
    const files=local(['文件','File']),edit=local(['编辑','Edit']);
    const undoable=document.mode==='edit'&&document.canUndo;
    const redoable=document.mode==='edit'&&document.canRedo;
    const entries:WordMenuEntry[]=[
      ...fileCommands().filter(action=>action.fileCommand||action.icon==='info').map(action=>({...action,section:files})),
      {...wordTemplateChoice(),section:files},
      {section:files,label:local(['属性…','Properties…']),run:wordDetails('properties')},
      {section:files,label:local(['文件加密…','Encrypt file…']),run:encryptCopy},
      ...app.wordFileCommands(tab).map(action=>({...action,section:files})),
      {section:files,label:local(['设置…','Settings…']),run:()=>app.openWordSettings()},
      {section:local(['帮助','Help']),label:local(['查找命令','Find command']),run:()=>{
        host.querySelector<HTMLButtonElement>('.office-command-launcher')?.click();
      }},
      {section:local(['帮助','Help']),label:local(['快捷键操作','Keyboard shortcuts']),run:showWordShortcuts},
      {section:edit,label:undoable?app.tr('undo'):local(['无法撤销','Cannot undo']),disabled:!undoable,run:()=>undo.click()},
      {section:edit,label:redoable?app.tr('redo'):local(['无法重做','Cannot redo']),disabled:!redoable,run:()=>redo.click()},
    ];
    if(document.mode==='edit'){
      const section=local(['视图','View']);
      const commands=editorUI.get('docx').wordMenuCommands(app, officeRibbon.commands);
      const setup=commands.find(item=>item.label===local(['页面设置','Page setup']));
      if(setup) entries.push({...setup,section:files,group:undefined,label:local(['页面设置…','Page setup…'])});
      // Keep the selection, protection checks and undo units of the ribbon
      // when a command is issued from the application's Edit menu.
      const promoted = new Set<WordMenuEntry>();
      const promote=(title:Caption,name?:Caption,separated=false,run?:()=>void) => {
        const command=commands.find(item=>item.section===edit && item.label===local(title));
        if (!command) return;
        promoted.add(command);
        entries.push({...command,group:undefined,label:local(name??title),separated,run:run??command.run});
      };
      promote(['复制','Copy'],undefined,true);
      promote(['剪切','Cut']);
      promote(['粘贴','Paste']);
      promote(['选择性粘贴','Paste special'],['选择性粘贴…','Paste special…']);
      const clear=local(['清除','Clear']);
      const format=commands.find(item=>item.label===local(['清除文字格式','Clear text formatting']));
      if (format) entries.push({...format,section:edit,group:clear,label:local(['格式','Formats'])});
      entries.push({section:edit,group:clear,label:local(['内容','Contents']),
        disabled:!wordTarget.cellRange && !wordClipboardSelection(),run:clearWordContents});
      entries.push({section:edit,label:local(['全选','Select all']),disabled:!wordEditable(),run:()=>selectWordScope('all')});
      promote(['查找','Find'],['查找…','Find…'],true);
      promote(['替换文字','Replace text'],['替换…','Replace…'],false,()=>wordSearch.advanced(true,true));
      promote(['定位','Go to'],['定位…','Go to…'],false,()=>wordSearch.advanced(false,true,true));

      const insert=local(['插入','Insert']);
      const reference=local(['引用','References']);
      const nativeInsert=(title:Caption,name:Caption,group?:Caption,source=insert)=>{
        const action=commands.find(item=>item.section===source&&item.label===local(title));
        if (!action)return;
        if(source===insert)promoted.add(action);
        entries.push({...action,section:insert,group:group?local(group):undefined,label:local(name)});
      };
      nativeInsert(['日期和时间','Date and time'],['日期和时间…','Date and time…']);
      nativeInsert(['域','Field'],['域…','Field…']);
      nativeInsert(['特殊符号','Symbol'],['符号…','Symbol…']);
      nativeInsert(['批注','Comment'],['批注','Comment']);
      nativeInsert(['插入文件内容','Insert text from file'],['文件…','File…']);
      nativeInsert(['插入图表','Insert chart'],['图表…','Chart…']);
      nativeInsert(['书签','Bookmark'],['书签…','Bookmark…']);
      nativeInsert(['链接','Link'],['超链接…','Hyperlink…']);
      const references:Caption=['引用','References'];
      nativeInsert(['脚注和尾注','Footnotes and endnotes'],['脚注和尾注…','Footnotes and endnotes…'],references,reference);
      nativeInsert(['题注','Insert caption'],['题注…','Caption…'],references,reference);
      nativeInsert(['交叉引用','Cross-reference'],['交叉引用…','Cross-reference…'],references,reference);
      nativeInsert(['目录设置','Table of contents settings'],['目录…','Table of contents…'],references,reference);
      nativeInsert(['插入索引','Insert index'],['索引…','Index…'],references,reference);
      nativeInsert(['插入文本框','Insert text box'],['横向','Horizontal'],['文本框','Text box']);
      nativeInsert(['竖排文本框','Vertical text box'],['竖向','Vertical'],['文本框','Text box']);

      const formatting=local(['格式','Format']);
      const formatAction=(title:Caption,name:Caption,section=formatting)=>{
        const item=commands.find(candidate=>candidate.section===section && candidate.label===local(title));
        if (!item)return;
        if (section===formatting)promoted.add(item);
        entries.push({...item,section:formatting,group:undefined,label:local(name)});
      };
      formatAction(['字体设置','Font settings'],['字体…','Font…']);
      formatAction(['段落设置','Paragraph settings'],['段落…','Paragraph…']);
      formatAction(['项目符号和编号…','Bullets and numbering…'],['项目符号和编号…','Bullets and numbering…']);
      formatAction(['边框和底纹…','Borders and shading…'],['边框和底纹…','Borders and shading…']);
      formatAction(['分栏…','Columns…'],['分栏…','Columns…']);
      formatAction(['制表位','Tab stops'],['制表位…','Tab stops…']);
      formatAction(['首字下沉','Drop cap'],['首字下沉…','Drop cap…'],insert);
      const directionSection=local(wordTarget.textBox?['文本框','Text box']:wordTarget.table?['表格','Table']:['页面','Layout']);
      formatAction(['文字方向选项','Text direction options'],['文字方向…','Text direction…'],directionSection);
      formatAction(['更改大小写…','Change case…'],['更改大小写…','Change case…']);
      for (const [source,caption] of [
        [['拼音指南','Phonetic guide'],['拼音指南…','Phonetic guide…']],
        [['带圈字符…','Enclose characters…'],['带圈字符…','Enclose characters…']],
        [['合并字符…','Combine characters…'],['合并字符…','Combine characters…']],
        [['双行合一','Two lines in one'],['双行合一…','Two lines in one…']],
      ] as const) {
        const item=commands.find(e=>e.section===formatting && e.label===local(source));
        if(!item)continue;
        if(item.group===local(['中文版式','Chinese typography']))promoted.add(item);
        entries.push({...item,group:local(['中文版式','Chinese typography']),label:local(caption)});
      }
      formatAction(['样式窗格','Styles pane'],['样式和格式…','Styles and formatting…']);
      const utilities=local(['工具','Tools']);
      const utility=(title:Caption,name:Caption,run?:()=>void)=>{
        const source=commands.find(item=>item.label===local(title));
        if (source) entries.push({...source,section:utilities,group:undefined,label:local(name),run:run??source.run});
      };
      utility(['拼写检查','Check spelling'],['拼写检查…','Check spelling…'],()=>scanWordSpelling(ribbon));
      utility(['设置拼写检查语言','Set proofing language'],['设置拼写检查语言…','Set proofing language…'],()=>chooseWordLanguage(ribbon));
      utility(['简繁转换设置','Conversion settings'],['中文简繁转换…','Chinese conversion…']);
      utility(['字数统计','Word count'],['字数统计…','Word count…']);
      utility(['修订','Track changes'],['修订','Track changes']);
      entries.push({section:utilities,label:local(['比较…','Compare…']),run:chooseWordComparison});

      const native=(title:Caption,checked:boolean,run:()=>void,disabled=false)=>{
        entries.push({section,label:local(title),checked,run,disabled});
      };
      const changing=!!wordStoryEdit||paperInput.composing;
      native(['写作模式','Focus mode'],!!writing,beginWriting,changing||!wordEditable()||outlineTools.enabled());
      native(['页面','Print layout'],!wordWebEditing&&!outlineTools.enabled(),()=>switchWordEditLayout('pages'),changing);
      native(['大纲','Outline'],outlineTools.enabled(),()=>switchWordEditLayout('outline'),changing);
      native(['Web 版式','Web layout'],wordWebEditing,()=>switchWordEditLayout('web'),changing);
      native(['护眼模式','Paper tint'],wordPaperTone,()=>{wordTone.click();syncRibbon()});
      const panels=!host.hasAttribute('data-word-hide-panels');
      const taskOpen=show('properties')||stylesPane.active();
      native(['任务窗格','Task pane'],panels&&taskOpen,()=>{
        setWordPanels(true);
        if(!panels&&taskOpen)return;
        wordView.wordTaskPane?.(stylesPane.active()?'styles':wordView.wordObjects?.active()?'objects':'properties');
      });
      for(const [direction,caption] of [
        ['vertical',['垂直审阅窗格','Vertical reviewing pane']],
        ['horizontal',['水平审阅窗格','Horizontal reviewing pane']],
      ] as const)entries.push({section,group:local(['审阅窗格','Reviewing pane']),label:local(caption),
        checked:wordReview.orientation===direction,disabled:!wordReview.marked,run:()=>{
          setWordPanels(true);
          wordReview.setOrientation(wordReview.orientation===direction?undefined:direction);
        }});
      native(['显示文稿窗口面板','Show document panels'],panels,()=>setWordPanels(!panels),!!writing);
      native(['状态栏','Status bar'],!host.hasAttribute('data-word-hide-status'),()=>{
        host.toggleAttribute('data-word-hide-status');syncRibbon();
      });
      native(['标尺','Ruler'],show('ruler'),()=>toggle('ruler'));
      native(['显示段落标记','Show paragraph marks'],show('marks'),()=>toggle('marks'));
      const word=obj(snapshot.word);
      const restricted=!!word.trackChanges||!!obj(obj(word.settings).documentProtection).enforcement;
      const storyUnavailable=restricted||!wordEditable()||wordWebEditing||outlineTools.enabled()||paperInput.composing;
      native(['页眉页脚','Header and footer'],!!wordStoryEdit,()=>{
        if(wordStoryEdit)closeWordPageStory();
        else wordPageEditor.open('header',false,true);
      },storyUnavailable);
      entries.push({section,label:local(['脚注','Footnote']),run:showWordFootnote,
        disabled:storyUnavailable||!!wordStoryEdit});
      native(['网格线','Gridlines'],host.hasAttribute('data-word-screen-grid'),()=>{
        host.toggleAttribute('data-word-screen-grid');syncRibbon();
      },wordWebEditing||outlineTools.enabled());
      const markup=commands.find(item=>item.section===section&&item.label===local(['标记','Markup']));
      if(markup) entries.push({...markup,group:undefined});
      native(['全屏显示','Full screen'],window.document.fullscreenElement===host,()=>wordView.wordFullScreen?.());
      // These commands are issued directly from the document menu, without
      // switching away from the user's current ribbon tab.
      const direct=new Set([local(['写作模式','Focus mode']),local(['页面视图','Print layout']),
        local(['大纲视图','Outline view']),local(['网页布局','Web layout']),local(['标尺','Ruler']),
        local(['护眼模式','Paper tint']),local(['显示格式标记','Show formatting marks'])]);
      entries.push(...commands.filter(item=>!promoted.has(item)&&item!==markup&&(item.section!==section||!direct.has(item.label))));
    }
    const keys=new Set<string>();
    return entries.filter(e=>{
      const key=JSON.stringify([e.section,e.group,e.subgroup,e.label]);
      if(!e.label||keys.has(key))return false;
      keys.add(key);return true;
    });
  }
  let scheduleWordMenu:((clipboardChanged?:boolean)=>void)|undefined;
  function publishWordCommands(){
    scheduleWordMenu??=editorUI.get('docx').wordNativeMenu(viewEvents.signal,()=>!disposed&&host.isConnected&&document?.format==='docx'&&
      app.activeEditorFile()?.resource===tab.resource,systemWordCommands,async()=>{
        if(paperInput.composing&&!await paperInput.finish())return false;
        await pendingMutation;
        if(disposed||document?.format!=='docx')return false;
        app.popups.closeAll();
        flushWordRibbon();
        return true;
      });
    scheduleWordMenu();
  }
  const inkTargets=(all:boolean)=>(all?list(obj(snapshot.presentation).slides):[currentSlide()]).flatMap(page=>
    list(page.elements).filter(item=>item.type==='ink').map(item=>({
      kind:'presentation.deleteShape',slideId:page.id,shapeId:item.id,
    })));
  let slideSystem: ReturnType<typeof presentationSystemMenu>;
  const tools = new OfficeTools(app, async native => {
    if (document?.format === 'pdf') return applyCommand({ edit: native });
    if (native.kind === 'word.insertLineBreak') {
      const range=currentWordRange();
      if (range && range.start.paragraphId===native.paragraphId && range.end.paragraphId===native.paragraphId &&
        range.start.offset===native.offset && range.end.offset===native.offset) {
        // Menu focus must return to the paper before the input transaction
        // captures its caret. Keep the normal post-edit interaction guard.
        if (placeWordRange?.(range,true)) applyWordPaperInput({type:'insertLineBreak',text:'',range});
      }
      return Promise.resolve();
    }
    if (native.kind === 'word.setTypingFormat') {
      const range = currentWordRange();
      if (!range || range.start.paragraphId !== native.paragraphId || range.end.paragraphId !== native.paragraphId
        || range.start.offset !== native.offset || range.end.offset !== native.offset) return Promise.resolve();
      const format=obj(native.format);
      const keep=!format.clear && wordTyping?.paragraphId===range.start.paragraphId && wordTyping.offset===range.start.offset;
      const next:Fields={...(keep?wordTyping?.format:undefined)};
      if (format.color!==undefined) {
        delete next.themeColor;
        delete next.themeTint;
        delete next.themeShade;
      }
      if (format.fontFamily || format.asciiFont) delete next.latinFontTheme;
      if (format.fontFamily || format.eastAsiaFont) delete next.eastAsiaFontTheme;
      if (format.latinFontTheme) delete next.asciiFont;
      if (format.eastAsiaFontTheme) delete next.eastAsiaFont;
      wordTyping = { paragraphId: range.start.paragraphId, offset: range.start.offset, format: { ...next, ...format } };
      placeWordRange?.(range, true);
      scheduleRibbon();
      return Promise.resolve();
    }
    if ((native.kind==='word.insertSymbol' || native.kind==='word.editTextSelection' && native.placeCaretAfter)
        && document?.format==='docx' && wordEditable()) {
      const {placeCaretAfter,...command}=native;
      const offset=native.kind==='word.insertSymbol'?number(native.offset)+(number(native.codePoint)>0xffff?2:1):number(native.startOffset)
        +(typeof placeCaretAfter==='number'?placeCaretAfter:text(native.text).length);
      return applyCommand({command},undefined,{after:editorUI.get('docx').wordParagraphSelection(text(native.paragraphId),offset,offset)});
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
        undefined, { after: editorUI.get('docx').wordParagraphSelection(firstParagraphId, 0, 0) }).then(()=>{
          if(!disposed && wordEditable() && wordTarget.paragraph?.id===firstParagraphId && wordTarget.table)
            officeRibbon.activate('table');
        });
    }
    if (document?.format === 'pptx' && text(native.shapeId).startsWith('text-placement:')) {
      const placement = slideTextPlacement;
      if (!placement || document.mode !== 'edit' || placement.shape.id !== native.shapeId
        || placement.slideId !== native.slideId || placement.slideId !== currentSlide().id) return;
      const editor = currentSlideInlineEditor(placement.shape.id);
      if (!editor) return;
      const range = editor.selection();
      if (native.kind === 'presentation.formatTextRange') {
        const style = obj(native.style);
        if (range.start === range.end) editor.formatInsertion(style, range);
        else editor.formatSelection(style, range);
      } else if (native.kind === 'presentation.clearTextFormatting') editor.formatSelection(undefined, range);
      else if (native.kind === 'presentation.setParagraphProperties') editor.formatParagraphs(obj(native.properties), range);
      syncRibbon();
      return;
    }
    if (native.placeholderId !== undefined && document?.format === 'pptx') {
      if (disposed || document.mode !== 'edit' || slideMasterSelection || currentSlide().id !== native.slideId
        || shapeIds.length !== 1 || shapeIds[0] !== native.placeholderId) {
        throw new Error(local(['内容占位符已更改，请重新选择', 'The content placeholder changed. Select it again.']));
      }
      await applyCommand({ command: native, editInsertedTable: native.kind === 'presentation.addTable' });
      return;
    }
    if (document?.format === 'pptx' && native.kind === 'presentation.addSlide') {
      const base = obj(snapshot.presentation);
      const roster = editorUI.get('pptx').slideRosterSignature(list(base.slides).map(page => text(page.id)), list(base.sections));
      await editSlideRoster([native], roster, { kind: 'insert' });
      return;
    }
    const cellId = ['presentation.formatTextRange', 'presentation.clearTextFormatting', 'presentation.setParagraphProperties'].includes(text(native.kind))
      ? text(native.cellId) : '';
    if (native.kind==='presentation.setShowProperties' && typeof native.presenterPreference==='boolean') {
      const {presenterPreference,...command}=native;
      await applyCommand({command});
      preferPresenter=presenterPreference;
      syncRibbon();
      return;
    }
    const token = native.kind==='presentation.insertTextToken' && obj(native.token).kind==='symbol';
    const characterFormat = token || ['presentation.formatTextRange', 'presentation.clearTextFormatting',
      'presentation.setTextHyperlink', 'presentation.replaceTextRange', 'presentation.setShapeTextCharacters'].includes(text(native.kind));
    const paragraphFormat = native.kind === 'presentation.setParagraphProperties';
    const objectFormat = ['presentation.addAnimation','presentation.setShapeTransform','presentation.setShapeStyle',
      'presentation.setShapeEffect','presentation.setShapePictureFill','presentation.setObject3d'].includes(text(native.kind));
    const sameCell = () => native.slideId === currentSlide().id && native.shapeId === shapeIds[0] && shapeIds.length === 1 && slideCell === cellId;
    if (cellId && (!sameCell() || document?.mode !== 'edit')) return;
    const restoreCell = cellId || (objectFormat && native.shapeId === shapeIds[0] ? slideCell : undefined);
    const editor = (cellId || characterFormat || paragraphFormat || objectFormat) && native.slideId === currentSlide().id
      ? currentSlideInlineEditor(text(native.shapeId), restoreCell) : undefined;
    const range = editor?.selection();
    const pageChoice = slidePageChoice;
    const selectionChoice = slideSelectionChoice;
    const focus = window.document.activeElement;
    if (native.kind === 'presentation.formatTextRange') {
      if (editor && range) {
        if (range.start === range.end) {
          editor.formatInsertion(obj(native.style), range);
          if (ribbonFrame) {
            cancelAnimationFrame(ribbonFrame);
            ribbonFrame = 0;
          }
          syncRibbon();
          return;
        }
        native = { ...native, range };
      }
      const requested = obj(native.range);
      if (typeof requested.start === 'number' && requested.start === requested.end) return;
    }
    if ((paragraphFormat || token) && range) native = { ...native, range };
    // A table command in a folded group can keep the inline editor focused.
    // Flush it before updating the cell so the new AST revision repaints immediately.
    const tableChange = (entry:Fields) => /^presentation\.(?:setTable|clearTableDirectStyle|distributeTable|insertTable|deleteTable|mergeTable|splitTable)/u.test(text(entry.kind));
    const editTable = document?.format === 'pptx' && (tableChange(native) || native.kind === 'document.batch' && list(native.commands).some(tableChange));
    const editAction = native.kind === 'presentation.setShapeAction' || native.kind === 'document.batch'
      && list(native.commands).some(item=>item.kind === 'presentation.setShapeAction');
    const deletingShape = native.kind === 'presentation.deleteShape' || native.kind === 'document.batch'
      && list(native.commands).some(item => item.kind === 'presentation.deleteShape');
    if (deletingShape) await settleSlideDeletion();
    else if (cellId || characterFormat || (paragraphFormat || objectFormat) && editor || (editTable || editAction) && currentSlideInlineEditor()
      || native.kind === 'presentation.setCustomProperty') {
      await commitInput(true);
    }
    await applyCommand({ command: native });
    if (!range || disposed || document?.mode !== 'edit' || pageChoice !== slidePageChoice || selectionChoice !== slideSelectionChoice
      || native.slideId !== currentSlide().id || native.shapeId !== shapeIds[0] || slideCell !== restoreCell) return;
    const shape = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(text(native.shapeId)) + '"]');
    const target = restoreCell ? activeSlideCell() : shape;
    const active = window.document.activeElement;
    if (target?.isConnected && (active === target || active === focus || active === window.document.body)) {
      const replaced=native.kind==='presentation.replaceTextRange';
      const offset=replaced?number(obj(native.range).start)+text(native.text).length:range.start+text(obj(native.token).text).length;
      (restoreCell ? slideCellEditors : slideTextEditors).get(target)?.(token||replaced?{start:offset,end:offset}:range);
    }
  });
  function show(area: OfficeDisplay): boolean {
    if (area === 'layers') return pdfReadNavigation === 'layers';
    if (document?.format === 'pptx' && (area === 'notes' || area === 'navigation')) return display[area] ?? document.mode === 'edit';
    return display[area] ?? (area === 'navigation' && document?.format === 'pdf');
  }
  function toggle(area: OfficeDisplay): void {
    const closingPdfPane=document?.format==='pdf' && (area==='properties' || area==='navigation') && show(area);
    if (area === 'layers') {
      pdfReadNavigation = pdfReadNavigation === 'layers' ? undefined : 'layers';
      syncDisplay();
      syncRibbon();
      return;
    }
    if (area === 'navigation' && document?.format === 'pdf' && document.mode === 'read') {
      pdfReadNavigation = pdfReadNavigation ? undefined : 'thumbnails';
      syncDisplay();
      if (navigation.hidden) documentRoot.focus({preventScroll:true});
      return;
    }
    if (area==='navigation' && document?.format==='pdf' && pdfReadNavigation) {
      pdfReadNavigation=undefined;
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
    if (reflowHidden && paperInput.composing) return;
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
    if (area === 'notes') renderSlideNotes();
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
        (area === 'navigation' ? slideNavigation : slideReviewButton).focus({ preventScroll: true });
        return;
      }
      focusCurrentSlide(currentSlideSurface());
    }, 'x');
    close.addEventListener('pointerdown', event => {
      const active = window.document.activeElement;
      if (area === 'properties' && document?.format === 'pptx' && event.button === 0
        && active instanceof HTMLInputElement && title.parentElement?.contains(active)) event.preventDefault();
    });
    title.append(element('span', '', local(caption)), close);
    return title;
  }
  const pdfOrganizeTools = element('div', 'pdf-organize-tools');
  const pdfOrganizeActions = element('div', 'pdf-organize-actions');
  const pdfSelectedCount = element('span', 'pdf-organize-count');
  let stopPageReorder: (() => void) | undefined;
  pdfSelectedCount.setAttribute('aria-live', 'polite');
  const pdfOrganizeButton = button(local(['组织页面', 'Organize pages']), () => {
    if(pdfWide) { closePdfGrid();return }
    setPdfOrganization(!pdfOrganizing);
  }, 'layout-grid');
  function setPdfOrganization(active:boolean):void {
    if(pdfOrganizing===active)return;
    pdfOrganizing=active;
    pdfPageSelection.clear();
    pdfPagePivot = pdfOrganizing ? pdf : undefined;
    if (pdfOrganizing) {
      pdfPageSelection.add(pdf);
      stopPageReorder ??= editorUI.get('pdf').enablePdfPageReorder(navContent, navigation, viewEvents.signal, {
        active: () => pdfOrganizing && !navContent.hidden && !navigation.hidden && document?.mode === 'edit'
          && obj(snapshot.pdfAccess).assemble !== false,
        select: page => {
          if (!pdfPageSelection.has(page)) {
            pdfPageSelection.clear();
            pdfPageSelection.add(page);
            pdfPagePivot = page;
            syncPdfOrganization();
          }
          return selectedPdfPages();
        },
        label: count => count + ' ' + local(['页', 'pages']),
        move: (selection, boundary) => {
          const position=pdfPagesExceptSelection(selection).filter(page=>page<boundary).length+1;
          app.act(()=>movePdfPages(selection,position));
        },
      });
    } else stopPageReorder?.();
    syncPdfOrganization();
  }

  function pdfPageCaption(page:number):string {
    const label=text(list(snapshot.pageLabels).find(item=>number(item.pageNumber)===page)?.label);
    return label && label!==String(page) ? page+' · '+label : String(page);
  }
  function reversePdfPages(anchor:HTMLElement):void {
    const state=document,total=number(snapshot.pageCount);
    if(state?.mode!=='edit' || total<2)return;
    const summary=element('div','pdf-delete-pages-summary');
    summary.append(element('strong','',local(['整本页序反转，不镜像页面','Reverse order without mirroring pages'])),
      element('p','',local(['新首页 ','First '])+pdfPageCaption(total)+local([' · 新末页 ',' · Last '])+pdfPageCaption(1)),
      element('p','',local(['标签、旋转和引用跟随原页','Labels, rotation and references follow the original pages'])));
    const links=element('div','pdf-range-summary');
    for(const link of list(snapshot.pageLinks)) {
      const from=number(link.from),to=number(link.to);
      if(from>0 && to>0)links.append(element('div','',pdfPageCaption(from)+' → '+pdfPageCaption(to)
        +local(['　变为 ','　becomes '])+(total+1-from)+' → '+(total+1-to)));
    }
    summary.append(links);
    app.popups.menu(anchor,[{label:app.tr('cancel'),run:()=>anchor.focus()},
      {label:local(['确认逆序','Reverse all pages']),run:()=>app.act(async()=>{
        if (document?.revision!==state.revision || document.mode!=='edit' || disposed)throw new Error(local(['请重新预览页序。','Preview page order again.']));
        await applyCommand({edit:{operation:'keepPages',pageNumbers:Array.from({length:total},(_,i)=>total-i)}},total+1-pdf);
      })}],{toolbar:summary});
  }
  function selectedPdfPages() {
    const total = number(snapshot.pageCount);
    return [...pdfPageSelection].filter(page => page >= 1 && page <= total).sort((a, b) => a - b);
  }
  function pdfPagesExceptSelection(selection:Iterable<number>=pdfPageSelection) {
    const picked=new Set(selection);
    return Array.from({ length: number(snapshot.pageCount) }, (_, index) => index + 1).filter(page => !picked.has(page));
  }
  async function movePdfPages(selected: number[], position: number): Promise<void> {
    const others = pdfPagesExceptSelection(selected);
    const pageNumbers = [...others.slice(0, position - 1), ...selected, ...others.slice(position - 1)];
    if (!selected.length || pageNumbers.every((page, index) => page === index + 1)) return;
    const active = selected.includes(pdf) ? pdf : selected[0]!;
    const page = pageNumbers.indexOf(active) + 1;
    const location = active === pdf ? pdfReader?.location() : undefined;
    await applyCommand({ edit:{ operation:'keepPages', pageNumbers } }, {
      page, group:selected.map(item => pageNumbers.indexOf(item) + 1), ...(location ? { location:{ ...location, page } } : {}),
    });
  }
  const pdfMovePages = button(local(['移动选中页', 'Move selected pages']), event => {
    const selected = selectedPdfPages();
    const others = pdfPagesExceptSelection();
    const anchor = event.currentTarget as HTMLElement;
    app.form(anchor, [{ id: 'position', label: local(['移动后起始页码', 'Starting page after move']), type: 'number', value: String(selected[0]) }], async values => {
      const position = Number(values.position);
      if (!Number.isInteger(position) || position < 1 || position > others.length + 1) {
        throw new Error(local(['起始页码应介于 1 与', 'Starting page must be between 1 and']) + ' ' + (others.length + 1));
      }
      await movePdfPages(selected, position);
    });
  }, 'move');
  const pdfCopyPages = button(local(['复制选中页', 'Duplicate selected pages']), () => app.act(async () => {
    const selected = selectedPdfPages();
    if (!selected.length) return;
    const firstPosition = selected.at(-1)! + 1;
    const commands = selected.map((pageNumber, index) => ({ operation: 'duplicatePage', pageNumber, position: firstPosition + index }));
    await applyCommand({ edit: { operation: 'batch', edits: commands } }, firstPosition);
  }), 'copy-plus');
  async function rotatePdfGroup(selection:number[],angle:number,revision=document?.revision) {
    if(!selection.length || document?.mode!=='edit' || document.revision!==revision ||
       selectedPdfPages().join(',')!==selection.join(',') || obj(snapshot.pdfAccess).assemble===false) {
      throw new Error(local(['PDF 或选区已更改，请重新确认页面。','PDF or selection changed. Check the pages again.']));
    }
    const sizes=list(snapshot.pageSizes);
    const edits=selection.map(page=>({operation:'setPageGeometry',pageNumber:page,
      rotation:(number(sizes[page-1]?.rotation)+angle+360)%360}));
    await applyCommand({edit:{operation:'batch',edits}},{page:pdf,group:selection,location:pdfReader?.location()});
  }
  const pdfRotatePages=button(local(['旋转选中页','Rotate selected pages']),event=>{
    const selection=selectedPdfPages();
    const original=document;
    if (!selection.length || original?.mode!=='edit') return;
    const anchor=event.currentTarget as HTMLElement;
    const labels=new Map(list(snapshot.pageLabels).map(item=>[number(item.pageNumber),text(item.label)]));
    const scope=element('div','pdf-delete-pages-summary',local(['永久旋转 ','Rotate permanently '])+selection.map(page=>{
      const label=labels.get(page);
      return String(page)+(label && label!==String(page) ? ' · '+label : '');
    }).join('、'));
    app.popups.menu(anchor,([[-90,['逆时针旋转 90°','Rotate 90° counterclockwise'],'rotate-ccw'],
      [90,['顺时针旋转 90°','Rotate 90° clockwise'],'rotate-cw'],[180,['旋转 180°','Rotate 180°'],'rotate-cw']] as const).map(([angle,label,icon])=>({
      label:local(label),icon,run:()=>app.act(()=>rotatePdfGroup(selection,angle,original.revision)),
    })),{toolbar:scope});
  },'rotate-cw');
  const keepOnePage=local(['请至少保留一页，再删除其余页。','Keep at least one page before deleting the others.']);
  function confirmPdfPageDeletion(anchor:HTMLElement, selection:number[]):void {
    const original=document;
    const firstSelected=selection[0];
    const pageNumbers=pdfPagesExceptSelection(selection);
    if (original?.mode!=='edit' || !firstSelected || obj(snapshot.pdfAccess).assemble===false
      || snapshot.pdfLegacyPageReorderOnly===true) return;
    if (!pageNumbers.length) { app.alert(keepOnePage); return }
    const selected=new Set(selection);
    const labels=new Map(list(snapshot.pageLabels).map(item=>[number(item.pageNumber),text(item.label)]));
    const caption=(page:number)=>{
      const label=labels.get(page);
      return label && label!==String(page) ? page+' · '+label : String(page);
    };
    const inbound=list(snapshot.pageLinks).filter(link=>!selected.has(number(link.from)) && selected.has(number(link.to)));
    const summary=element('div','pdf-delete-pages-summary');
    summary.append(element('strong','',local(['确认页面删除','Confirm page deletion'])),
      element('p','pdf-delete-page-labels',local(['将删除 ','Pages to delete '])+selection.map(caption).join('、')),
      element('p','pdf-delete-page-links',inbound.length
        ? local(['受影响的链接 ','Affected links '])+inbound.length+' · '+inbound.slice(0,5)
          .map(link=>caption(number(link.from))+' → '+caption(number(link.to))).join('，')+(inbound.length>5?' …':'')
        : local(['没有保留页面的链接指向所选页。','No links on retained pages point to the selected pages.'])));
    app.popups.menu(anchor,[{
      label:app.tr('cancel'),run:()=>anchor.focus({preventScroll:true}),
    },{
      label:local(['删除 '+selection.length+' 个选中页','Delete '+selection.length+' selected pages']),icon:'trash-2',danger:true,
      run:()=>app.act(async()=>{
        if (document?.revision!==original.revision || document.mode!=='edit' || disposed) {
          throw new Error(local(['PDF 已修改，请重新选择要删除的页。','The PDF changed. Select the pages to delete again.']));
        }
        const next=Math.min(firstSelected,pageNumbers.length);
        await applyCommand({edit:{operation:'keepPages',pageNumbers}},next);
        if (pdfOrganizing) navContent.querySelector<HTMLElement>(`[data-office-pdf-page="${next}"]`)?.focus({preventScroll:true});
      }),
    }],{toolbar:summary});
  }
  const pdfDeletePages=button(local(['删除选中页','Delete selected pages']),event=>
    confirmPdfPageDeletion(event.currentTarget as HTMLElement,selectedPdfPages()),'trash-2');
  navContent.addEventListener('keydown',event=>{
    if (document?.format!=='pdf' || event.isComposing || !(event.target instanceof HTMLElement)
      || !event.target.matches('[data-office-pdf-page]')) return;
    const anchor=event.target;
    const page=Number(anchor.dataset.officePdfPage);
    const modified=event.metaKey||event.ctrlKey;
    const organizing=pdfOrganizing && document.mode==='edit';
    if (event.key==='Enter' && !modified) {
      event.preventDefault();
      event.stopPropagation();
      if (!event.repeat) anchor.click();
      return;
    }
    if (organizing && modified && event.key.toLowerCase()==='a') {
      event.preventDefault();
      event.stopPropagation();
      for (const thumb of navContent.querySelectorAll<HTMLElement>('[data-office-pdf-page]')) {
        pdfPageSelection.add(Number(thumb.dataset.officePdfPage));
      }
      syncPdfOrganization();
      return;
    }
    if (organizing && (event.key==='Delete' || event.key==='Backspace')) {
      event.preventDefault();
      event.stopPropagation();
      if (!pdfDeletePages.hidden) confirmPdfPageDeletion(anchor,selectedPdfPages());
      return;
    }
    const total=number(snapshot.pageCount);
    const next=event.key==='ArrowUp' ? page-1 : event.key==='ArrowDown' ? page+1
      : event.key==='Home' ? 1 : event.key==='End' ? total : page;
    if (next===page || next<1 || next>total) return;
    event.preventDefault();
    event.stopPropagation();
    if (organizing && event.shiftKey) {
      const pivot=pdfPagePivot ?? page;
      if (!modified) pdfPageSelection.clear();
      for (let i=Math.min(pivot,next);i<=Math.max(pivot,next);i++) pdfPageSelection.add(i);
      syncPdfOrganization();
    }
    navContent.querySelector<HTMLElement>(`[data-office-pdf-page="${next}"]`)?.focus();
  },{signal:viewEvents.signal});
  function pdfOutputSource() {
    const signal = request?.signal;
    if (document?.format !== 'pdf' || !signal || signal.aborted || !number(snapshot.pageCount)) return;
    return {
      app, signal, snapshot, name: document.name, revision: document.revision,
      current: () => document?.revision, read: get, selected: selectedPdfPages(), page: pdf,
    };
  }
  function exportPdfPageRanges(anchor: HTMLElement, split: boolean) {
    const source = pdfOutputSource();
    if (source) editorUI.get('pdf').exportPdfPageRanges(source, anchor, split, pdfPageCaption);
  }
  const pdfExtractPages = button(local(['抽取选中页', 'Extract selected pages']), event => exportPdfPageRanges(event.currentTarget as HTMLElement,false), 'file-output');
  const pdfSplitPages = button(local(['按范围拆分', 'Split by range']), event => exportPdfPageRanges(event.currentTarget as HTMLElement,true), 'split');
  pdfOrganizeActions.append(pdfMovePages,pdfCopyPages,pdfRotatePages,pdfDeletePages,pdfExtractPages,pdfSplitPages);
  let pdfWide: {section?:PdfNavigationSection;organizing:boolean;scroll:number}|undefined;
  const gridTools=element('div','pdf-grid-tools');
  const gridRange=input(local(['选择物理页码','Select physical page range']),'');
  gridRange.placeholder='1-2,5';
  const gridCount=element('span','pdf-grid-count');
  const gridError=element('span','pdf-grid-error');
  gridError.setAttribute('role','alert');
  const gridLabels=element('span','pdf-grid-labels');
  const gridZoom=input(local(['页面网格缩放','Page grid zoom']),'155','range');
  gridZoom.min='105';gridZoom.max='340';gridZoom.step='5';
  gridZoom.addEventListener('input',()=>navContent.style.setProperty('--pdf-card-width',gridZoom.value+'px'));
  function rangeText(pages:number[]):string {
    const spans:string[]=[];
    for(let i=0;i<pages.length;i++) {
      const first=pages[i]!;
      while(i+1<pages.length && pages[i+1]===pages[i]!+1)i++;
      spans.push(first===pages[i]?String(first):first+'-'+pages[i]);
    }
    return spans.join(',');
  }
  function openPdfGrid():void {
    if(pdfWide || document?.mode!=='edit')return;
    pdfWide={section:pdfReadNavigation,organizing:pdfOrganizing,scroll:navigation.scrollTop};
    pdfReadNavigation='thumbnails';
    workspace.setAttribute('data-pdf-grid','');
    syncDisplay();
    setPdfOrganization(true);
    navigation.scrollTop=0;
    navContent.querySelector<HTMLElement>('[aria-current=page]')?.focus({preventScroll:true});
  }
  function closePdfGrid(page?:number):void {
    if(!pdfWide)return;
    const prior=pdfWide;
    pdfWide=undefined;
    workspace.removeAttribute('data-pdf-grid');
    setPdfOrganization(prior.organizing);
    pdfReadNavigation=prior.section;
    syncDisplay();
    navigation.scrollTop=prior.scroll;
    if(page!==undefined)pdfReader?.jump(page);
    documentRoot.focus({preventScroll:true});
  }
  function applyGridRange():void {
    const total=number(snapshot.pageCount);
    const parts=gridRange.value.split(/[,，]/u).map(part=>pdfPageRange(part,total,total));
    const pages=parts.flat();
    if(parts.some(part=>!part.length)||new Set(pages).size!==pages.length) {
      gridError.textContent=local(['页码越界、重复或顺序错误，保留原选区。','Invalid or duplicate pages. Previous selection retained.']);
      gridRange.setAttribute('aria-invalid','true');
      pdfOrganizeActions.inert=true;
      gridLeft.disabled=gridRight.disabled=true;
      return;
    }
    pdfPageSelection.clear();
    for(const page of pages)pdfPageSelection.add(page);
    pdfPagePivot=pages.at(-1);
    syncPdfOrganization();
  }
  gridRange.addEventListener('change',applyGridRange);
  gridRange.addEventListener('keydown',event=>{
    if(event.isComposing)return;
    if(event.key==='Enter') {event.preventDefault();applyGridRange()}
    if(event.key==='Escape'){event.stopPropagation();syncPdfOrganization();gridRange.select()}
  });
  const gridLeft=button(local(['左旋所有选中页','Rotate selected pages left']),()=>app.act(()=>rotatePdfGroup(selectedPdfPages(),-90)));
  const gridRight=button(local(['右旋所有选中页','Rotate selected pages right']),()=>app.act(()=>rotatePdfGroup(selectedPdfPages(),90)));
  const closeGrid=button(local(['退出页面网格','Exit page grid']),()=>closePdfGrid());
  const enterGrid=button(local(['展开页面网格','Expand page grid']),openPdfGrid,'grid-2x2');
  gridTools.append(gridRange,gridCount,gridLeft,gridRight,gridZoom,gridLabels,gridError,closeGrid);
  gridTools.hidden=true;
  navContent.addEventListener('dblclick',event=>{
    const row=event.target instanceof Element && event.target.closest<HTMLElement>('[data-office-pdf-page]');
    if(!pdfWide || !row || event.metaKey || event.ctrlKey || event.shiftKey)return;
    event.preventDefault();
    closePdfGrid(Number(row.dataset.officePdfPage));
  });
  navigation.addEventListener('keydown',event=>{
    if(pdfWide && !event.defaultPrevented && !event.isComposing && event.key==='Escape') {
      event.preventDefault();event.stopPropagation();closePdfGrid();
    }
  });
  pdfOrganizeTools.append(pdfOrganizeButton,enterGrid,pdfSelectedCount,gridTools,pdfOrganizeActions);
  const navigationTitle = sideTitle(['导航', 'Navigation'], 'navigation');
  navigation.append(navigationTitle, pdfOrganizeTools, navContent, pdfBookmarkPane, pdfAttachments);
  let showSlideNavigationWidth: ReturnType<typeof mountSlideNavigationWidth> | undefined;
  const pdfNavigationGrip=element('div','word-properties-grip pdf-navigation-grip');
  pdfNavigationGrip.tabIndex=0;
  pdfNavigationGrip.setAttribute('role','separator');
  pdfNavigationGrip.setAttribute('aria-orientation','vertical');
  pdfNavigationGrip.setAttribute('aria-label',local(['调整 PDF 导航窗格宽度','Resize PDF navigation pane']));
  pdfNavigationGrip.hidden=true;
  workspace.insertBefore(pdfNavigationGrip,center);
  const pdfNavigationWidthKey=app.storage(':pdf-navigation-width');
  function resizePdfNavigation(width:number):void {
    const next=Math.round(Math.min(workspace.clientWidth*.45,Math.max(120,width)));
    navigation.style.setProperty('--pdf-navigation-width',next+'px');
    pdfNavigationGrip.setAttribute('aria-valuenow',String(next));
    localStorage.setItem(pdfNavigationWidthKey,String(next));
  }
  let pdfNavigationDrag:{pointer:number;origin:number;width:number}|undefined;
  pdfNavigationGrip.addEventListener('pointerdown',event=>{
    if (event.button!==0) return;
    event.preventDefault();
    pdfNavigationGrip.focus({preventScroll:true});
    pdfNavigationGrip.setPointerCapture(event.pointerId);
    pdfNavigationDrag={pointer:event.pointerId,origin:event.clientX,width:navigation.getBoundingClientRect().width};
  });
  pdfNavigationGrip.addEventListener('pointermove',event=>{
    if (pdfNavigationDrag?.pointer===event.pointerId) resizePdfNavigation(pdfNavigationDrag.width+event.clientX-pdfNavigationDrag.origin);
  });
  for (const type of ['pointerup','pointercancel','lostpointercapture'] as const) {
    pdfNavigationGrip.addEventListener(type,()=>{ pdfNavigationDrag=undefined });
  }
  pdfNavigationGrip.addEventListener('keydown',event=>{
    if (event.key!=='ArrowLeft' && event.key!=='ArrowRight') return;
    event.preventDefault();
    resizePdfNavigation(navigation.getBoundingClientRect().width+(event.key==='ArrowRight' ? 16 : -16));
  });
  const propertiesTitle = sideTitle(['属性', 'Properties'], 'properties');
  let wordFold: ReturnType<typeof mountWordPropertyFold> | undefined;
  inspector.id = 'office-properties-' + crypto.randomUUID();
  properties.append(propertiesTitle, inspector);
  const propertiesGrip = element('div', 'word-properties-grip');
  propertiesGrip.tabIndex = 0;
  propertiesGrip.setAttribute('role', 'separator');
  propertiesGrip.setAttribute('aria-orientation', 'vertical');
  propertiesGrip.setAttribute('aria-label', local(['调整属性窗格宽度', 'Resize properties pane']));
  propertiesGrip.hidden = true;
  workspace.insertBefore(propertiesGrip, properties);
  const paneWidthKey = () => app.storage(document?.format === 'xlsx' ? ':sheet-properties-width'
    : document?.format === 'pptx' ? ':slide-properties-width' : document?.format === 'pdf' ? ':pdf-properties-width' : ':word-properties-width');
  function updatePaneWidth(width: number): void {
    const next = Math.round(Math.min(workspace.clientWidth * .44, Math.max(135, width)));
    properties.style.setProperty('--word-properties-width', next + 'px');
    localStorage.setItem(paneWidthKey(), String(next));
  }
  let paneDrag: { origin: number; width: number; pointer: number } | undefined;
  propertiesGrip.addEventListener('pointerdown', event => {
    if (event.button !== 0) return;
    event.preventDefault();
    propertiesGrip.setPointerCapture(event.pointerId);
    paneDrag = { origin: event.clientX, width: properties.getBoundingClientRect().width, pointer: event.pointerId };
  });
  propertiesGrip.addEventListener('pointermove', event => {
    if (paneDrag?.pointer === event.pointerId) updatePaneWidth(paneDrag.width + paneDrag.origin - event.clientX);
  });
  for (const type of ['pointerup', 'pointercancel'] as const) propertiesGrip.addEventListener(type, () => { paneDrag = undefined });
  propertiesGrip.addEventListener('keydown', event => {
    if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return;
    event.preventDefault();
    updatePaneWidth(properties.getBoundingClientRect().width + (event.key === 'ArrowLeft' ? 16 : -16));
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
  const pdfNavigation = (target: PdfNavigationSection, caption: Caption, glyph: string) =>
    button(local(caption), () => {
      pdfReadNavigation = pdfReadNavigation === target ? undefined : target;
      syncDisplay();
    }, glyph);
  const pdfThumbnails = pdfNavigation('thumbnails', ['缩略图', 'Thumbnails'], 'panel-left');
  const pdfBookmarksButton = pdfNavigation('bookmarks', ['书签导航', 'Bookmark navigation'], 'book-open');
  const pdfAttachmentButton = pdfNavigation('attachments', ['附件', 'Attachments'], 'paperclip');
  const pdfLayerButton = pdfNavigation('layers', ['图层', 'Layers'], 'layers');
  const pdfNavigationSections=element('div','pdf-navigation-sections');
  const pdfNavigationChoices=[
    {section:'thumbnails',caption:['导航缩略图','Navigation thumbnails'],glyph:'panel-left'},
    {section:'bookmarks',caption:['导航书签','Navigation bookmarks'],glyph:'book-open'},
    {section:'attachments',caption:['导航附件','Navigation attachments'],glyph:'paperclip'},
    {section:'layers',caption:['导航图层','Navigation layers'],glyph:'layers'},
  ] as const;
  const pdfNavigationButtons=pdfNavigationChoices.map(({section,caption,glyph})=>({
    section,caption,glyph,control:button(local(caption),()=>{
      pdfReadNavigation=section;
      syncDisplay();
    },glyph),
  }));
  const thumbnailScale=input(local(['缩略图大小','Thumbnail size']),'100','range');
  thumbnailScale.className='pdf-thumbnail-size';
  thumbnailScale.min='45';
  thumbnailScale.max='100';
  thumbnailScale.step='5';
  thumbnailScale.title=thumbnailScale.getAttribute('aria-label')!;
  thumbnailScale.addEventListener('input',()=>{
    navigation.style.setProperty('--pdf-thumbnail-scale',thumbnailScale.value+'%');
    const selected=navContent.querySelector<HTMLElement>('[aria-current="page"]');
    if (!selected) return;
    const rect=selected.getBoundingClientRect(), top=pdfNavigationSections.getBoundingClientRect().bottom;
    const bottom=navigation.getBoundingClientRect().bottom;
    if(rect.top<top)navigation.scrollTop+=rect.top-top;
    else if(rect.bottom>bottom)navigation.scrollTop+=rect.bottom-bottom;
  });
  pdfNavigationSections.append(...pdfNavigationButtons.map(({control})=>control),thumbnailScale);
  navigation.insertBefore(pdfNavigationSections,pdfOrganizeTools);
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
  function hasPdfProcessScreen(): boolean {
    return obj(snapshot.pdfAccess).print !== false && list(snapshot.pages).some(page =>
      page.pageNumber === pdf && list(page.renderOps).some(item =>
        item.type === 'setHalftone' && obj(item.halftone).halftoneType === 5));
  }
  function openPdfProcessScreen(): void {
    const signal = request?.signal;
    if (!signal || signal.aborted) return;
    const page = pdf;
    const editable = document?.mode === 'edit' && snapshot.pdfCertifiedAnnotationsOnly !== true
      && snapshot.pdfLegacyPageReorderOnly !== true;
    editorUI.get('pdf').showPdfProcessScreenProof(app, page, signal,
      async (colorant, cancel) => {
        const proof = await get({ view:'process-screen-proof', page, colorant }, cancel);
        return { ...proof.content, revision: proof.document.revision };
      }, editable ? async (resource, colorant, revision) => {
        if (document?.revision !== revision || document.mode !== 'edit') {
          throw new Error(local(['PDF 已修改，请重新打开色版预览。', 'The PDF changed. Open the plate preview again.']));
        }
        await applyCommand({ edit: { operation:'useDefaultProcessScreen', pageNumber:page, resource, colorant } }, page);
      } : undefined);
  }
  const pdfProcessScreen = button(local(['过程色色版预览', 'Process plate preview']), openPdfProcessScreen, 'grid-3x3');
  const pdfProtectionButton = button(local(['PDF 保护设置', 'PDF protection settings']), () => app.act(protectPdf), 'lock');
  const pdfCleanupImpact = button(local(['检查清理影响', 'Inspect cleanup impact']), () => app.act(pdfOutput.cleanCopy), 'shield-alert');
  const pdfCompareButton = button(local(['比对 PDF', 'Compare PDFs']), choosePdfComparison, 'files');
  const pdfMediaButton = button(local(['媒体与印刷批注', 'Media and print annotations']), () => openPdfSpecialAnnotations(), 'list-checks');
  function openPdfSpecialAnnotations(activatedAnnotation?: string) {
    const lifetime = request?.signal;
    const canRead = obj(snapshot.pdfAccess).copy !== false;
    const annotations=list(snapshot.annotationIndex).filter(annotation=>!activatedAnnotation || annotation.id===activatedAnnotation);
    editorUI.get('pdf').showPdfSpecialAnnotations(app, annotations, canRead
      ? (resource, signal) => app.api('document.resource', { ...scope, resource }, signal) : undefined, lifetime,
    async (annotationId,assetRef,signal,modelElapsed) =>
      (await get({view:'model-preview',annotationId,assetRef,modelElapsed},signal)).content,
    document?.mode==='edit' && snapshot.pdfCertifiedAnnotationsOnly!==true && snapshot.pdfLegacyPageReorderOnly!==true
      ? (annotationId,pageNumber,speed)=>applyCommand({edit:{operation:'setModelAnimationSpeed',annotationId,pageNumber,speed}})
      : undefined,{
        read:canRead ? async (annotationId,page,viewRef,signal)=>
          (await get({view:'rich-media-view',annotationId,page,viewRef},signal)).content : undefined,
        setInitial:document?.mode==='edit' && snapshot.pdfCertifiedAnnotationsOnly!==true && snapshot.pdfLegacyPageReorderOnly!==true
          ? (annotationId,pageNumber,viewRef)=>applyCommand({edit:{operation:'setRichMediaInitialView',annotationId,pageNumber,viewRef}}) : undefined,
        setClassicPlacement:document?.mode==='edit' && snapshot.pdfCertifiedAnnotationsOnly!==true && snapshot.pdfLegacyPageReorderOnly!==true
          ? (annotationId,pageNumber,style)=>applyCommand({edit:{operation:'setClassic3dPlacement',annotationId,pageNumber,style}}) : undefined,
        setClassicNodeVisibility:document?.mode==='edit' && snapshot.pdfCertifiedAnnotationsOnly!==true && snapshot.pdfLegacyPageReorderOnly!==true
          ? (annotationId,pageNumber,nodeName,visible)=>applyCommand({edit:{operation:'setClassic3dNodeVisibility',annotationId,pageNumber,nodeName,visible}}) : undefined,
      },activatedAnnotation);
  }
  function generatePdfContents(anchor:HTMLElement) {
    const total=number(snapshot.pageCount), state=document, signal=request?.signal;
    if(!total || !state || !signal) return;
    app.form(anchor.getBoundingClientRect(),[
      {id:'title',label:local(['目录标题','Contents title']),value:local(['目录','Contents'])},
      {id:'position',label:local(['插入前页码','Insert before page']),type:'number',value:'1'},
    ],async ({title='',position='1'})=>{
      const page=Number(position);
      if(!Number.isSafeInteger(page)||page<1||page>total+1) {
        throw new RangeError(local(['请选择有效的目录插入位置。','Choose a valid contents insertion position.']));
      }
      const planned=await get({view:'contents-plan',title,position:page,language:local(['zh','en'])},signal);
      signal.throwIfAborted();
      if(document?.revision!==state.revision || planned.document.revision!==state.revision) {
        throw new Error(local(['PDF 已修改，请重新生成目录。','The PDF changed. Generate the contents again.']));
      }
      await applyCommand({edit:obj(planned.content.edit)},page);
    });
  }
  function previewPdfOffice(format: 'docx' | 'pptx' | 'xlsx', anchor: HTMLElement) {
    const source = pdfOutputSource();
    if (!source) return;
    const { signal } = source;
    editorUI.get('pdf').openPdfConversion(source, format, anchor, {
      word: show => editorUI.preview('docx', signal, client =>
        show((word, viewport) => client.previewWordPages(app, word, viewport, signal))),
      presentation: (conversion, show) => editorUI.preview('pptx', signal, slides =>
        show(async (row, container, live) => {
          const model = obj(row.model);
          const base = { slideSize: conversion.dimensions, slides: list(conversion.slides).map(s => obj(s.model)) };
          const media = new Map(list(row.media).map(item => [text(item.key), text(item.resource)]));
          const work = slides.previewSlideAssets(live, async key => {
            const id = media.get(key);
            if (!id) throw new Error(local(['缺少幻灯片资源', 'Missing slide resource']));
            return app.resourceBlob(id);
          });
          const surface = slideCanvas(base, model, true, slides);
          container.replaceChildren(surface);
          slideSurface(base, model, true, undefined, surface, undefined, work, undefined, undefined, slides);
          await work.ready();
        })),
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
    statusViews.sync();scheduleWordMenu?.();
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
    statusViews.sync();scheduleWordMenu?.();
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
  const slidePrintButton = button(app.tr('printPreview'), () => app.act(() => printDocument()), 'printer');
  const wordNavigation = button(local(['文档导航', 'Document navigation']), () => toggle('navigation'), 'panel-left');
  const setWordLayout = (layout: WordLayout) => {
    const range = visibleWordTextRange();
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
    if (document?.format !== 'docx' || paperInput.composing || wordStoryEdit) return;
    const range = visibleWordTextRange();
    wordViewportToRestore = wordViewportAnchor();
    clearPaperPositions();
    wordLayoutProfile = wordLayoutProfile===editorUI.get('docx').docxLayoutProfiles.standard ? editorUI.get('docx').docxLayoutProfiles.desktop : editorUI.get('docx').docxLayoutProfiles.standard;
    controls();
    content();
    if (range) placeWordRange?.(range, true);
    schedulePaperPositions();
  };
  const wordTone = button(local(['护眼色', 'Paper tint']), () => {
    wordPaperTone = !wordPaperTone;
    localStorage.setItem(wordToneKey, wordPaperTone ? 'warm' : 'original');
    syncDisplay();
  }, 'sun');
  const wordCommentsButton = button(local(['批注窗格', 'Comments pane']), () => wordComments.toggle(), 'message-square');
  const wordCompareButton = button(local(['比对 DOCX', 'Compare DOCX']), chooseWordComparison, 'files');
  const slideNavigation = button(local(['幻灯片导航', 'Slide navigation']), () => toggle('navigation'), 'panel-left');
  const slideNotesButton = button(local(['显示讲者备注', 'Show speaker notes']), () => toggle('notes'), 'notebook-pen');
  slideNotesButton.setAttribute('aria-controls', notes.id);
  const slideProtectedCopy = button(local(['另存受保护副本', 'Save protected copy as']), saveCurrentAs, 'save-all');
  const slideCopyReads = button(local(['按阅读顺序复制', 'Copy in reading order']), copySlideReadingOrder, 'copy');
  const slideStatusSorter = button(local(['幻灯片浏览', 'Slide sorter']), showSlideSorter, 'layout-grid');
  const slideStatusStart = button(local(['放映起点', 'Start show options']), event =>
    app.popups.menu(event.currentTarget as HTMLElement, [
      { label: local(['从头放映', 'From beginning']), icon: 'play', run: () => presentSlides('beginning') },
      { label: local(['从当前页放映', 'From current slide']), icon: 'presentation', run: () => presentSlides('current') },
    ]), 'chevron-down');
  slideStatusStart.setAttribute('aria-haspopup', 'menu');
  const slideReadPresent = button(local(['从当前页放映', 'From current slide']), () => presentSlides('current'), 'presentation');
  slideReadPresent.setAttribute('aria-keyshortcuts','Shift+F5');
  const slideReviewButton = button(local(['批注窗格', 'Comments pane']), () => toggleSlideInspector('comments'), 'message-square');
  const slideFullScreen = button(local(['全屏阅读', 'Full-screen reading']), () => app.act(async () => {
    if (window.document.fullscreenElement === host) await window.document.exitFullscreen();
    else await host.requestFullscreen();
  }), 'maximize');
  window.document.addEventListener('fullscreenchange', () => {
    const active = window.document.fullscreenElement === host;
    updateIconButton(slideFullScreen, local(active ? ['退出全屏阅读', 'Exit full-screen reading'] : ['全屏阅读', 'Full-screen reading']),
      active ? 'minimize' : 'maximize');
    slideFullScreen.setAttribute('aria-pressed', String(active));
  }, { signal: viewEvents.signal });
  slideFullScreen.setAttribute('aria-pressed', 'false');
  const slideExtraView = button(local(['打开第二视图', 'Open second view']), showSlideCompanion, 'columns-2');
  const slideReadOptions = element('div', 'slide-view-options');
  const slideReadActions = element('div', 'slide-reader-actions');
  const slideReadPageView = element('div', 'slide-page-view');
  const slideEditPageView = element('div', 'slide-page-view');
  slideReadOptions.append(slideReadActions, slideReadPageView);
  let closeSlideViewOptions: (() => void) | undefined;
  function slideViewMenu(options: HTMLElement, caption: Caption, className: string): HTMLButtonElement {
    const title = local(caption);
    const trigger = button(title, () => {
      const home = trigger.parentElement;
      const panel = element('div', 'menu slide-view-overflow');
      panel.setAttribute('role', 'dialog');
      panel.setAttribute('aria-label', title);
      panel.append(options);
      trigger.setAttribute('aria-expanded', 'true');
      closeSlideViewOptions = app.popups.open(trigger, panel, true, false, 'bottom', () => {
        closeSlideViewOptions = undefined;
        trigger.setAttribute('aria-expanded', 'false');
        if (trigger.parentElement === home) home?.insertBefore(options, trigger);
      });
    }, 'ellipsis', className);
    trigger.setAttribute('aria-haspopup', 'dialog');
    trigger.setAttribute('aria-expanded', 'false');
    return trigger;
  }
  const slideReadMore = slideViewMenu(slideReadOptions, ['更多阅读工具', 'More reading tools'], 'slide-reader-more');
  const slideEditMore = slideViewMenu(slideEditPageView, ['页面与缩放', 'Page view and zoom'], 'slide-status-more');
  slideReadActions.addEventListener('click', () => closeSlideViewOptions?.());
  function syncPdfOrganization() {
    const selected = selectedPdfPages();
    gridTools.hidden=!pdfWide;
    enterGrid.hidden=!!pdfWide || snapshot.pdfLegacyPageReorderOnly===true;
    gridRange.value=rangeText(selected);
    gridRange.removeAttribute('aria-invalid');
    gridError.textContent='';
    pdfOrganizeActions.inert=false;
    gridCount.textContent='/ '+number(snapshot.pageCount);
    if(pdfWide) {
      const labels=new Map(list(snapshot.pageLabels).map(item=>[number(item.pageNumber),text(item.label)]));
      gridLabels.textContent=selected.map(n=>n+' · '+(labels.get(n) || n)).join('、');
      gridLabels.title=gridLabels.textContent;
    }
    navContent.toggleAttribute('data-pdf-organizing', pdfOrganizing && obj(snapshot.pdfAccess).assemble !== false);
    pdfOrganizeButton.setAttribute('aria-pressed', String(pdfOrganizing));
    pdfOrganizeActions.hidden = pdfSelectedCount.hidden = !pdfOrganizing;
    const all=selected.length>0 && selected.length===number(snapshot.pageCount);
    pdfSelectedCount.textContent = `${selected.length} ${local(['页已选', 'selected'])}`+(all?' · '+keepOnePage:'');
    const canAssemble = obj(snapshot.pdfAccess).assemble !== false;
    pdfMovePages.disabled = pdfDeletePages.disabled = !canAssemble || !selected.length || selected.length >= number(snapshot.pageCount);
    if (all) pdfDeletePages.setAttribute('aria-description',keepOnePage);
    else pdfDeletePages.removeAttribute('aria-description');
    pdfSplitPages.disabled=number(snapshot.pageCount)<2;
    pdfSplitPages.title=pdfSplitPages.disabled?local(['拆分文件至少需要两页。','Splitting files needs at least two pages.']):pdfSplitPages.getAttribute('aria-label')!;
    pdfCopyPages.disabled = !canAssemble || !selected.length;
    pdfRotatePages.disabled=gridLeft.disabled=gridRight.disabled=pdfCopyPages.disabled;
    pdfCopyPages.hidden = pdfRotatePages.hidden = pdfDeletePages.hidden = pdfExtractPages.hidden = pdfSplitPages.hidden = snapshot.pdfLegacyPageReorderOnly === true;
    for (const thumb of navContent.querySelectorAll<HTMLElement>('[data-office-pdf-page]')) {
      if (pdfOrganizing) thumb.setAttribute('aria-pressed', String(pdfPageSelection.has(Number(thumb.dataset.officePdfPage))));
      else thumb.removeAttribute('aria-pressed');
    }
  }
  function selectPdfThumbnail(page: number, event: MouseEvent) {
    if (!pdfOrganizing) return false;
    const extend = event.metaKey || event.ctrlKey;
    if (!extend) pdfPageSelection.clear();
    if (event.shiftKey && pdfPagePivot !== undefined) {
      const end = Math.max(page, pdfPagePivot);
      for (let number = Math.min(page, pdfPagePivot); number <= end; number++) pdfPageSelection.add(number);
    } else {
      if (extend && pdfPageSelection.has(page)) pdfPageSelection.delete(page);
      else pdfPageSelection.add(page);
      pdfPagePivot = page;
    }
    syncPdfOrganization();
    return true;
  }
  function syncDisplay(): void {
    slideFinalBanner.hidden = document?.format !== 'pptx' || !editorUI.get('pptx').finalPresentation(obj(snapshot.presentation));
    resumeEditing.hidden = document?.mode !== 'edit';
    const edit = document?.mode === 'edit';
    const masterView = edit && document?.format === 'pptx' && slideMasterSelection;
    const closeNavigation = navigationTitle.querySelector('button');
    if (closeNavigation) closeNavigation.hidden = Boolean(masterView);
    const navigationWasHidden = navigation.hidden;
    workspace.toggleAttribute('data-word-nav-right',document?.format==='docx' && wordNav.side==='right');
    const isPdf=document?.format==='pdf';
    const availablePdfNavigation={
      thumbnails:true,bookmarks:list(snapshot.outline).length>0,
      attachments:obj(snapshot.pdfAccess).copy!==false && list(snapshot.attachments).length>0,
      layers:list(obj(snapshot.optionalContent).groups).length>0,
    };
    const pdfSection=edit && isPdf && pdfWide ? 'thumbnails' : isPdf && pdfReadNavigation && availablePdfNavigation[pdfReadNavigation] ? pdfReadNavigation : undefined;
    const layers=pdfSection==='layers', bookmarks=pdfSection==='bookmarks', attachments=pdfSection==='attachments';
    navigation.hidden = edit ? (!show('navigation') && !pdfSection && !masterView) || document?.format === 'xlsx'
      : document?.format === 'docx' || document?.format === 'pptx' ? !show('navigation') : document?.format !== 'pdf' || !pdfReadNavigation;
    if (document?.format === 'pptx') {
      showSlideNavigationWidth ??= editorUI.get('pptx').mountSlideNavigationWidth(app, workspace, navigation, viewEvents.signal);
      showSlideNavigationWidth(!masterView && !navigation.hidden);
      if (navigationWasHidden && !navigation.hidden && !masterView) slideNavigationView?.sync(text(currentSlide().id), false);
    }
    navContent.hidden = attachments || layers || bookmarks;
    pdfBookmarkPane.hidden=!bookmarks;
    pdfAttachments.hidden = !attachments;
    if (pdfLayers) pdfLayers.root.hidden = !layers;
    navigation.toggleAttribute('data-pdf-navigation-pane',isPdf);
    pdfNavigationSections.hidden=!isPdf;
    thumbnailScale.hidden=navContent.hidden || !!pdfWide;
    pdfNavigationGrip.hidden=!isPdf || navigation.hidden;
    if (!pdfNavigationGrip.hidden) {
      const width=Number(localStorage.getItem(pdfNavigationWidthKey));
      if (width>0) navigation.style.setProperty('--pdf-navigation-width',width+'px');
    }
    for (const {section,control} of pdfNavigationButtons) {
      control.hidden=!availablePdfNavigation[section];
      control.setAttribute('aria-pressed',String((pdfSection ?? 'thumbnails')===section));
    }
    if (isPdf && !navigation.hidden && !navContent.hidden) pdfReader?.thumbnails();
    pdfOrganizeTools.hidden = !edit || !isPdf || navContent.hidden;
    if (!pdfOrganizeTools.hidden) syncPdfOrganization();
    if(!edit && pdfWide) {
      pdfReadNavigation=pdfWide.section;
      pdfWide=undefined;
      workspace.removeAttribute('data-pdf-grid');
      gridTools.hidden=true;
    }
    if (!edit && pdfOrganizing) {
      pdfOrganizing = false;
      stopPageReorder?.();
      navContent.removeAttribute('data-pdf-organizing');
      pdfPagePivot = undefined;
      pdfPageSelection.clear();
    }
    pdfThumbnails.setAttribute('aria-pressed', String(pdfReadNavigation === 'thumbnails'));
    pdfBookmarksButton.setAttribute('aria-pressed',String(bookmarks));
    pdfAttachmentButton.setAttribute('aria-pressed', String(pdfReadNavigation === 'attachments'));
    pdfLayerButton.setAttribute('aria-pressed', String(pdfReadNavigation === 'layers'));
    wordNavigation.setAttribute('aria-pressed', String(document?.format === 'docx' && show('navigation')));
    if (document?.format === 'docx') wordPairButton.setAttribute('aria-pressed',String(wordPair.paired()));
    wordWebLayout.setAttribute('aria-pressed', String(wordLayout === 'web'));
    wordOutlineLayout.setAttribute('aria-pressed', String(wordLayout === 'outline'));
    wordTone.setAttribute('aria-pressed', String(wordPaperTone));
    if (document?.format === 'docx') workspace.dataset.wordPaperTone = wordPaperTone ? 'warm' : 'original';
    else delete workspace.dataset.wordPaperTone;
    if (document?.format === 'docx') wordCommentsButton.setAttribute('aria-pressed', String(wordComments.open));
    const slideReview = document?.format === 'pptx' && !masterView && slideInspector === 'comments';
    const sheetProperties = document?.format==='xlsx';
    properties.toggleAttribute('data-slide-format-pane', document?.format === 'pptx' && !masterView && slideInspector === 'properties');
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
    if (properties.hidden && pdfOcrVisible) pdfReader?.clearOcrRegion();
    propertiesGrip.hidden = properties.hidden || foldedProperties;
    const width = Number(localStorage.getItem(paneWidthKey()));
    if (!propertiesGrip.hidden && width > 0) properties.style.setProperty('--word-properties-width', width + 'px');
    ruler.hidden = snapshot.pdfLegacyPageReorderOnly === true || !edit || !show('ruler');
    rulerTrack.hidden = document?.format === 'docx' || document?.format === 'pptx' && !masterView;
    updateSlideRulers?.();
    refreshWordRulers?.();
    workspace.dataset.guides = String(edit && show('guides'));
    workspace.dataset.grid = String(edit && document?.format === 'pptx' && show('grid'));
    workspace.toggleAttribute('data-word-table-gridlines', edit && document?.format === 'docx' && show('grid'));
    workspace.toggleAttribute('data-word-field-shading', edit && document?.format === 'docx' && show('fieldShading'));
    refreshWordFormattingMarks?.();
    notes.hidden = document?.format !== 'pptx' || Boolean(masterView) || !show('notes');
    slideNavigation.setAttribute('aria-pressed', String(document?.format === 'pptx' && !navigation.hidden));
    slideNotesButton.setAttribute('aria-pressed', String(!notes.hidden));
    slideNotesButton.setAttribute('aria-expanded', String(!notes.hidden));
    slideReviewButton.setAttribute('aria-pressed', String(Boolean(slideReview && !properties.hidden)));
  }

  async function placePdfImage(file:Pick<OfficeFile,'mime'|'base64'>,signatureAppearance=false):Promise<void> {
    const signal=request?.signal;
    const reader=pdfReader;
    if (!signal || !reader) return;
    const img=element('img','pdf-image-placement-ghost');
    img.alt='';
    img.setAttribute('aria-hidden','true');
    img.src='data:'+file.mime+';base64,'+file.base64;
    await img.decode();
    await reader.commitTextEdit();
    await pendingMutation;
    if (signal.aborted || pdfReader!==reader) return;
    if (signatureAppearance) {officeRibbon.activate('edit');reader.refreshTool()}
    const pageBox=list(snapshot.pageSizes)[pdf-1]?.cropBox;
    const [left,bottom,right,top]=Array.isArray(pageBox) ? pageBox as number[] : [0,0,612,792];
    const ratio=Math.min(180/img.naturalWidth,(right!-left!)*.7/img.naturalWidth,(top!-bottom!)*.7/img.naturalHeight);
    const width=img.naturalWidth*ratio,height=img.naturalHeight*ratio;
    const caption:Caption=signatureAppearance ? ['待放置签名外观','Signature appearance placement'] : ['待放置图片','Image placement'];
    reader.beginPagePlacement('image-point',caption,placement=>{
      const [x,y,maxX,maxY]=placement.box;
      const apply=(position:Fields)=>applyCommand({edit:{operation:'addImage',pageNumber:placement.page,...position,
        mimeType:file.mime,dataBase64:file.base64}});
      if (signatureAppearance) {reader.stageSignatureAppearance(placement,img.src,apply);return}
      app.act(async()=>{
        try { await apply({x,y,width:maxX-x,height:maxY-y}) }
        finally { placement.anchor.remove() }
      });
    },{width,height,element:img});
  }

  async function pastePdfImage():Promise<void> {
    const signal=request?.signal;
    if (!signal || signal.aborted) return;
    let items;
    try { items=await navigator.clipboard.read() }
    catch (error) {
      if (signal.aborted) return;
      if (error instanceof DOMException && error.name==='NotAllowedError') {
        throw new Error(local(['无法读取剪贴板，请允许访问或从文件选择图片。','Allow clipboard access or choose an image from a file.']));
      }
      throw error;
    }
    if (signal.aborted) return;
    for (const item of items) {
      const mime=item.types.find(type=>type==='image/png' || type==='image/jpeg');
      if (!mime) continue;
      const blob=await item.getType(mime);
      if (blob.size>20*1024*1024) throw new Error(local(['插入的文件不能超过 20 MiB','Inserted files must be at most 20 MiB']));
      const bytes=new Uint8Array(await blob.arrayBuffer());
      let binary='';
      for (let index=0;index<bytes.length;index+=8192) binary+=String.fromCharCode(...bytes.subarray(index,index+8192));
      if (!signal.aborted) await placePdfImage({mime,base64:btoa(binary)});
      return;
    }
    throw new Error(local(['剪贴板中没有 PNG 或 JPEG 图片。','The clipboard has no PNG or JPEG image.']));
  }

  async function measurePdfReplacement(edit:Fields,cancel:AbortSignal) {
    const revision=document?.revision;
    const response=await get({view:'text-font-replacement',edit},cancel);
    if (response.document.revision!==revision || document?.revision!==revision) {
      throw new Error(local(['PDF 已修改，请重新选择文字。','The PDF changed. Select the text again.']));
    }
    return {width:number(response.content.width),available:number(response.content.available),fits:response.content.fits===true};
  }
  function replacePdfImage(anchor:HTMLElement,page:number,image:Fields):void {
    const owner=document;
    if (owner?.format!=='pdf' || owner.mode!=='edit' || obj(snapshot.pdfAccess).modify===false || typeof image.name!=='string'
      || !Object.keys(obj(image.editTarget ?? image.replacementTarget)).length) return;
    const selected=image.editTarget ?? image.replacementTarget;
    const current=()=>!disposed && document?.id===owner.id && document.revision===owner.revision && document.mode==='edit'
      && pdf===page && pdfTarget.page===page && pdfTarget.image?.name===image.name
      && (pdfTarget.image===image || editorUI.get('pdf').samePdfEditorNode(selected,pdfTarget.image?.editTarget??pdfTarget.image?.replacementTarget))
      && (!image.occurrenceId || pdfTarget.image?.occurrenceId===image.occurrenceId)
      && obj(snapshot.pdfAccess).modify!==false && snapshot.pdfCertifiedAnnotationsOnly!==true;
    const stale=()=>new Error(local(['页面或选区已变化，请重新选择图片。','The page or selection changed. Select the image again.']));
    if(!current()){ app.alert(stale());return }
    chooseFile(['替换选中的图片实例','Replace the selected image instance'],anchor,['png','jpeg','jpg'],async file=>{
      if (!current()) throw stale();
      const edit=(fit:PdfImageFit)=>({operation:'replaceImageOccurrence',pageNumber:page,imageName:image.name,
        target:image.editTarget ?? image.replacementTarget,mimeType:file.mime,dataBase64:file.base64,fit});
      editorUI.get('pdf').showPdfImageReplacement(app,anchor,file,owner.name,page,viewEvents.signal,async (fit,cancel)=>{
        const response=await get({view:'image-replacement-preview',page,edit:edit(fit)},cancel);
        if (!current() || response.document.revision!==owner.revision) throw stale();
        return text(response.content.image);
      },async fit=>{
        if (!current()) throw stale();
        await applyCommand({edit:edit(fit)});
      });
    });
  }

  function cropPdfImage(page:number,image:Fields):void {
    const shared={pageNumber:page,imageName:image.name,target:image.editTarget};
    const opened=pdfReader?.beginImageCrop(page,image,async (crop,move)=>{
      const clip={operation:'setImageCrop',...shared,...crop};
      await applyCommand({edit:move ? {operation:'batch',edits:[{operation:'setImagePlacement',...shared,...move},clip]} : clip});
    });
    if (!opened) app.alert(local(['当前图片尚未完成渲染或无法在页上裁剪。','This image is still rendering or does not support cropping on the page.']));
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
    let binary = '';
    for (let index = 0; index < bytes.length; index += 8192) binary += String.fromCharCode(...bytes.subarray(index, index + 8192));
    return { path,name,...(purpose ? { sourceSha256: asset.file } : {}),mime:mimeByExtension[extension] ?? blob.type ?? 'application/octet-stream',base64:btoa(binary) };
  }

  function slideRibbonControl(anchor?: HTMLElement, command?: string) {
    const replacement = command ? ribbon.querySelector<HTMLElement>('button[data-office-command-id="' + CSS.escape(command) + '"]:not(:disabled)') : null;
    const control = replacement ?? (anchor?.isConnected && !anchor.matches(':disabled') ? anchor : undefined);
    const action = control?.closest('[data-office-group="compact"]')?.querySelector<HTMLElement>('.office-group-trigger')
      ?? (control?.getClientRects().length && !control.closest('[inert]') ? control : undefined);
    return action;
  }
  function captureSlideOverlay(anchor?: HTMLElement) {
    const source = document;
    if (source?.format !== 'pptx') return;
    const page = currentSlide().id;
    const pageChoice = slidePageChoice, selectionChoice = slideSelectionChoice;
    const master = slideMasterSelection;
    const originTab = officeRibbon.activeTab();
    const command = anchor?.dataset.popupCommandId ?? anchor?.dataset.officeCommandId;
    const samePage = () => !disposed && host.isConnected && !host.closest('[hidden]')
      && document?.id === source.id && document.mode === 'edit' && currentSlide().id === page
      && slidePageChoice === pageChoice && slideMasterSelection === master;
    const valid = () => samePage() && slideSelectionChoice === selectionChoice;
    return {
      valid,
      check() {
        if (!valid()) throw new Error(local(['编辑目标已变化，请重新选择', 'The editing target changed. Select it again.']));
      },
      restoreFocus(acceptSelection = false, restoreTab = false) {
        if (!(acceptSelection ? samePage() : valid())) return;
        const surface = currentSlideSurface();
        const focused = window.document.activeElement;
        if (focused !== window.document.body && !(acceptSelection && (focused === surface || focused === documentRoot
          || focused?.matches('.office-active-object[data-slide-shape]') && surface?.contains(focused)))) return;
        if (restoreTab && officeRibbon.activeTab() !== originTab && ribbon.querySelector('[data-office-tab="' + CSS.escape(originTab) + '"]')) {
          officeRibbon.activate(originTab);
        }
        const action = slideRibbonControl(anchor, command);
        const target = action ?? surface?.querySelector<HTMLElement>('.office-active-object[data-slide-shape]') ?? surface ?? documentRoot;
        target.focus({ preventScroll: true });
      },
    };
  }

  function editSlideChartData(anchor: Anchor, chart: Fields): void {
    const target = captureSlideOverlay(anchor instanceof HTMLElement ? anchor : undefined);
    if (!target?.valid() || !document || shapeIds.length !== 1 || shapeIds[0] !== chart.id) return;
    const page = currentSlide();
    const revision = document.revision;
    const valid = () => target.valid() && document?.revision === revision;
    let applying = false;
    let dismiss: (() => void) | undefined;
    const popup = { valid: () => applying ? target.valid() : valid(), dismiss: () => dismiss?.() };
    slideChartDataPopup = popup;
    dismiss = editorUI.get('pptx').openSlideChartData(tools, anchor, chart, {
      theme: obj(obj(page.theme).colors),
      restoreFocus: target.restoreFocus,
      closed: () => { if (slideChartDataPopup === popup) slideChartDataPopup = undefined },
      apply: chart.editableData === true && list(chart.series).length || list(chart.plots).some(p=>p.editableValues) ? async changes => {
        if (!valid()) throw new Error(local(['图表已更新，请重新打开数据编辑区', 'The chart changed. Reopen its data editor.']));
        applying = true;
        try {
          await applyCommand({ command: { ...changes, kind: 'presentation.setChartData', slideId: page.id, shapeId: chart.id } });
        } finally { applying = false }
      } : undefined,
    });
  }

  function showSlideChartTool(anchor: HTMLElement, chart: Fields, tool: SlideChartTool): void {
    const target = captureSlideOverlay(anchor);
    if (!target?.valid() || !document || shapeIds.length !== 1 || shapeIds[0] !== chart.id) return;
    const page = currentSlide();
    const revision = document.revision;
    const valid = () => target.valid() && document?.revision === revision;
    let applying = false;
    let dismiss: (() => void) | undefined;
    slideChartToolPopup?.dismiss();
    const popup = { valid: () => applying ? target.valid() : valid(), dismiss: () => dismiss?.() };
    slideChartToolPopup = popup;
    dismiss = editorUI.get('pptx').openSlideChartTool(app, anchor, tool, chart, slideChartElement, {
      theme: obj(obj(page.theme).colors),
      valid,
      closed: () => {
        if (slideChartToolPopup === popup) slideChartToolPopup = undefined;
        target.restoreFocus();
      },
      commit: async (kind, fields) => {
        if (!valid()) throw new Error(local(['图表已更新，请重新打开设置', 'The chart changed. Reopen its settings.']));
        applying = true;
        try {
          await applyCommand({ command: { ...fields, kind: 'presentation.' + kind, slideId: page.id, shapeId: chart.id } });
        } finally { applying = false }
      },
    });
  }

  function chooseFile(caption: Caption, anchor: HTMLElement, extensions: readonly string[], run: (data: OfficeFile) => Promise<void>, purpose?:'word-field'): void {
    const target = document?.format==='pptx' ? captureSlideOverlay(anchor) : undefined;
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
    const target = captureSlideOverlay(anchor);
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
    event => showSheetRevisionHistory(event.currentTarget as HTMLElement), 'history');
  const sheetAnnotations = button(local(['批注与备注', 'Comments and notes']),
    event => showSheetAnnotations(event.currentTarget as HTMLElement, 'view'), 'messages-square');
  const presentationFind = button(local(['全稿查找', 'Find in presentation']), event => {
    const anchor = event.currentTarget as HTMLElement;
    if (find.value.trim()) app.act(() => slideSearch.show(anchor, find.value.trim()));
    else searchForm(anchor);
  }, 'list-filter');
  function openWordCount(anchor:HTMLElement) {
    const input = window.document.activeElement;
    const selection = input instanceof HTMLTextAreaElement && documentRoot.contains(input) && input.matches('.document-inline-input')
      ? input.value.slice(input.selectionStart, input.selectionEnd)
      : wordTarget.cellRange && wordTarget.table ? selectedCellText(wordTarget.table)
      : editorUI.get('docx').plainWordSelection(documentRoot, window.getSelection());
    const live=window.getSelection();
    const pageOf=(node?:Node|null)=>Number(node?.parentElement?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) || 1;
    const pages=selection ? Math.abs(pageOf(live?.focusNode)-pageOf(live?.anchorNode))+1 : wordPapers.length;
    editorUI.get('docx').showWordCount(tools, anchor, selection, obj(snapshot.word), pages, selection ? wordQuickSelection()?.parts : undefined,wordFileReturn());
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
    if(document?.format==='pdf') {pdfFind.open(anchor);return}
    if (document?.format==='xlsx') { sheetSearch.show(anchor,replace); return }
    const inSlides = document?.format === 'pptx' && !replace;
    app.form(anchor, [{ id: 'query', label: app.tr('find'), value: find.value }, ...(replace ? [{ id: 'replacement', label: app.tr('replaceWith') }]
      : inSlides && document?.mode === 'edit' ? [{ id: 'queryMode', label: local(['查找范围', 'Look in']), options: [
        { value: 'slide', label: local(['当前幻灯片', 'Current slide']) },
        { value: 'all', label: local(['全部幻灯片', 'All slides']) },
      ] }] : [])], async ({ query, queryMode }) => {
        if (!query?.trim()) return;
        find.value = query;
        if (inSlides) {
          await slideSearch.show(anchor, query.trim(), queryMode === 'slide' ? slide + 1 : undefined);
          return;
        }
        await findText(query);
      });
  }
  const rtdConnection = crypto.randomUUID();
  let rtdFeed: ReturnType<typeof createSheetRtdFeed>;
  function sheetRtd(anchor: HTMLElement): void {
    const source = rtdFeed.current();
    app.popups.menu(anchor, [
      { label: local(['选择实时数据 JSON 文件','Choose a real-time data JSON file']), icon: 'file-json', run: () =>
        chooseFile(['实时数据源','Real-time data source'], anchor, ['json'], async ({ path, name, base64 }) => {
          const payload = new TextDecoder('utf-8', { fatal: true }).decode(decodeBase64(base64));
          await rtdFeed.connect({ path, name, payload });
        }) },
      { label: local(['保存这次计算结果','Apply current real-time results']), icon: 'save', disabled: !source,
        run: () => {
          const current = rtdFeed.current();
          if (current) return tools.dispatch({ kind: 'workbook.captureRtd', payload: current.payload });
        } },
      { label: local(['断开实时数据','Disconnect real-time data']), icon: 'unplug', disabled: !source, run: () => rtdFeed.disconnect() },
    ], { caption: source ? source.name + (source.stale ? ' · ' + local(['等待更新','Waiting for update']) : '')
      : local(['实时数据连接','Real-time data connection']) });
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
      reveal(false);statusViews.sync();scheduleWordMenu?.();
      const restore = () => {
        if (owner.fullscreenElement === host && !disposed) return;
        controller.abort();
        viewEvents.signal.removeEventListener('abort', restore);
        if (overlay.childElementCount) app.popups.closeAll();
        overlay.remove();
        toggle.remove();
        delete host.dataset.wordFullScreen;
        statusViews.sync();scheduleWordMenu?.();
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
    selectWordTablePart,
    holdWordColorTarget,
    previewWordFont,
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
  const sheetHost: SheetWorkbench = {
    ...view,
    sheetRtd,
    openSheetWindow:window.mokrew?.sheetWindow&&app.localRuntime?async()=>{
      await commitInput(true);await pendingMutation;
      await window.mokrew?.sheetWindow?.('open',tab);
    }:undefined,
    localData:{scope,counts:()=>obj(obj(snapshot.workbook).sources),file:readOfficeFile,current:()=>document,locate:(sheet,ref)=>sheetView?.locate(sheet,ref),authorized:new Map()},
    sheetAttachment:downloadSheetAttachment,
    sheetCamera:addSheetCamera,
    placeSheetCamera:(selection,control)=>sheetView?.beginCameraPlacement(selection,control,(target,reference)=>{
      const names=new Set(list(sheets().find(item=>item.id===target.sheet)?.drawings).map(item=>text(item.name).toLowerCase()));
      const prefix=local(['图片 ','Picture ']);
      let number=1;
      while(names.has((prefix+number).toLowerCase())) number++;
      return addSheetCamera(target,reference,prefix+number);
    }),
    sheetMerge: (...args) => sheetActions.merge(...args),
    async sheetData(kind,fields) {
      commitInput();
      await pendingMutation;
      return (await get({view:kind,...fields})).content;
    },
    xmlMap: {
      async sources() { return (await get({view:'xmlMap'})).content.maps as WorkbookXmlMap[] },
      async import(mapId,base64) {
        return (await get({view:'xmlMap',action:'import',mapId,base64})).content as {commands: WorkbookXmlValueCommand[]; matched: number};
      },
      async export(mapId) {
        commitInput();
        await pendingMutation;
        return (await get({view:'xmlMap',action:'export',mapId})).content as {name: string; xml: string};
      },
    },
  };

  function currentSlide(): Fields { return list(obj(snapshot.presentation).slides)[slide] ?? {} }
  function slideViewSource() {
    const base = obj(snapshot.presentation);
    const size = obj(base.slideSize);
    return { name: document?.name ?? tab.name, width: number(size.width) || 12_192_000, height: number(size.height) || 6_858_000,
      pages: list(base.slides).map(item => ({ id: text(item.id), label: editorUI.get('pptx').slideTitle(item), hidden: item.hidden === true })),
      sections: list(base.sections) };
  }
  async function editSlideRoster(commands: Fields[], expected: string, intent?: SlideNavigationEdit, baseRevision?: number): Promise<boolean> {
    await commitInput(true);
    await pendingMutation;
    if (disposed || document?.format !== 'pptx' || document.mode !== 'edit') return false;
    const base = obj(snapshot.presentation);
    if (baseRevision !== undefined && baseRevision !== document.revision || expected !== editorUI.get('pptx').slideRosterSignature(list(base.slides).map(page => text(page.id)), list(base.sections))) {
      throw new Error(local(['幻灯片顺序已改变，请重新选择落点', 'The slide order changed. Choose the destination again.']));
    }
    const cursor = document.cursor;
    await applyCommand({ command: commands.length === 1 ? commands[0] : { kind: 'document.batch', commands },
      slideNavigation: intent });
    return document.cursor !== cursor;
  }
  function slideClipboardRoster() {
    const base = obj(snapshot.presentation);
    const pages = list(base.slides);
    return { pages, signature: editorUI.get('pptx').slideRosterSignature(pages.map(page => text(page.id)), list(base.sections)) };
  }
  function openSlideSource(anchor: HTMLElement, kind: 'comparison' | 'design' | 'template' | 'slides') {
    const target = captureSlideOverlay(anchor);
    if (!target || !document) return;
    const revision = document.revision;
    const expected = slideClipboardRoster().signature;
    const slides = editorUI.get('pptx');
    slides.openSlideSource(anchor, kind, {
      app, target, revision, signal: viewEvents.signal, deck: obj(snapshot.presentation), page: currentSlide(), position: slide + 1,
      currentRevision: () => document?.revision,
      read: get, choose: chooseFile, assets: presentationMedia.resources.assets,
      render: (deck, page, assets) => slideSurface(deck, page, true, undefined, slideCanvas(deck, page, true), undefined, assets),
      select(page, id) {
        openPage?.(page);
        if (id === 'page' || id === 'notes') return;
        requestAnimationFrame(() => {
          if (!disposed && document?.revision === revision && slide + 1 === page &&
              slides.slideTargets(list(currentSlide().elements)).some(({ shape }) => shape.id === id)) {
            setSlideSelection([id], currentSlideSurface());
            syncRibbon();
          }
        });
      },
      apply: command => applyCommand({ command }),
      insert: command => editSlideRoster([command], expected, { kind: 'insert' }, revision),
    });
  }
  function importSlidesFromFile(anchor: HTMLElement, template = false): void {
    openSlideSource(anchor, template ? 'template' : 'slides');
  }

  async function copySlidePages(ids: readonly string[], active: string): Promise<boolean> {
    const slideIds = [...ids];
    const selection = new Set(slideIds);
    const value = slideClipboardRoster().pages.flatMap((page, index) => selection.has(text(page.id))
      ? [editorUI.get('pptx').slideTitle(page) || local(['幻灯片 ' + (index + 1), 'Slide ' + (index + 1)])] : []).join('\n');
    const sourceDeck = obj(snapshot.presentation);
    const singlePage = slideIds.length === 1 && list(sourceDeck.slides).find(page => page.id === slideIds[0]);
    const native = await editorUI.get('pptx').writeSlideNativeClipboard(app, value, async () => {
      await commitInput(true);
      await pendingMutation;
      const { content } = await get({ view: 'slide-clipboard', slideIds });
      const token = text(content.token);
      if (token && content.count === slideIds.length) {
        return { kind: 'slides', origin: id, token, slideIds, active: slideIds.includes(active) ? active : slideIds[0]! };
      }
    }, singlePage ? () => slideOutput.raster(sourceDeck, singlePage, 1) : undefined);
    if (!native) app.alert(local(['已复制标题文字，可在画布粘贴', 'Slide titles copied. Paste them onto the canvas.']));
    return native;
  }
  async function cutSlidePages(ids: readonly string[], active: string, expected: string): Promise<void> {
    const { pages } = slideClipboardRoster();
    if (ids.length >= pages.length) return;
    const retained = text(currentSlide().id);
    const position = pages.slice(0, slide).filter(page => !ids.includes(text(page.id))).length;
    if (!await copySlidePages(ids, active)) return;
    await editSlideRoster(ids.map(slideId => ({ kind: 'presentation.deleteSlide', slideId })), expected,
      { kind: 'delete', active: retained, position });
  }
  async function pasteSlidePages(position: number, expected: string, snapshot?: SlideClipboardData,
    theme?: 'source' | 'destination'): Promise<void> {
    const source = snapshot ?? await editorUI.get('pptx').readSlideClipboard(app);
    if (disposed || document?.mode !== 'edit') return;
    if (source.native?.kind !== 'slides') {
      if (source.native || source.image || source.plain || source.html) {
        app.alert(local(['请到画布上粘贴剪贴板里的对象、图片或文字', 'Paste the clipboard objects, images, or text onto the canvas']));
      } else app.alert(local(['请先复制需要粘贴的幻灯片', 'Copy the slides you want to paste first']));
      return;
    }
    const { active, origin, token, slideIds } = source.native;
    const sameDocument = origin === id;
    await commitInput(true);
    await pendingMutation;
    const plan = await get({ view: 'slide-clipboard', token, sameDocument, native: true });
    const { dataBase64, slideNumbers, duplicateIds, clipboardToken } = plan.content;
    if (sameDocument && Array.isArray(duplicateIds)) {
      const commands = duplicateIds.map((slideId, index) => ({
        kind: 'presentation.duplicateSlide', slideId, position: position + index,
      }));
      await editSlideRoster(commands, expected, { kind: 'copy', active, slideIds }, plan.document.revision);
      return;
    }
    if (sameDocument && typeof clipboardToken === 'string') {
      await editSlideRoster([{ kind: 'presentation.importSlides', position, clipboardToken,
        theme: 'destination', preferExistingLayout: true }], expected, { kind: 'copy', active, slideIds }, plan.document.revision);
      return;
    }
    if (typeof dataBase64 !== 'string' || !Array.isArray(slideNumbers)) {
      throw new Error(local(['复制的页面已失效，请重新复制', 'The copied slides have expired. Copy them again.']));
    }
    await editSlideRoster([{ kind: 'presentation.importSlides', position, dataBase64, slideNumbers,
      theme: sameDocument ? 'destination' : theme ?? 'source', preferExistingLayout: sameDocument || theme === 'destination' }], expected,
    { kind: 'copy', active, slideIds });
  }
  function showSlideCompanion(): void {
    if (slideCompanion?.dialog.open) {
      slideCompanion.dialog.focus();
      return;
    }
    if (document?.format !== 'pptx') return;
    slideCompanion = editorUI.get('pptx').openSlideCompanion(app, {
      source: slideViewSource, active: slide + 1, workspace, key: savedSlide, parent: viewEvents.signal,
      canvas: index => {
        const base = obj(snapshot.presentation);
        return slideCanvas(base, list(base.slides)[index]!, true);
      },
      render: (index, navigate, surface, signal) => {
        if (document?.format !== 'pptx') return;
        const base = obj(snapshot.presentation);
        return renderSlidePage(base, list(base.slides)[index]!, 'companion', surface, signal,
          document.revision, document.astRevision, navigate);
      },
    });
  }
  function showSlideSorter(): void {
    if (slideSorter?.dialog.open || document?.format !== 'pptx' || document.mode !== 'edit') return;
    slideSorter = editorUI.get('pptx').openSlideSorter(app, {
      source: slideViewSource, active: slide + 1, parent: viewEvents.signal,
      render: index => {
        const base = obj(snapshot.presentation);
        return slideSurface(base, list(base.slides)[index]!, true);
      },
      navigate: page => openPage?.(page),
      isCollapsed: id => slideNavigationView?.isCollapsed(id) ?? false,
      setCollapsed: (id, hide) => slideNavigationView?.setCollapsed(id, hide),
      apply: async (commands, roster, intent) => {
        if (await editSlideRoster(commands, roster, intent) && intent) {
          return { ids: [...slidePageSelection.ids], active: text(currentSlide().id) };
        }
      },
    });
  }
  function focusedSlideThumbnail(): string | undefined {
    const focused = window.document.activeElement;
    return focused instanceof HTMLElement && navContent.contains(focused) ? focused.dataset.slideId : undefined;
  }
  function clipboardSlideThumbnail(): string | undefined {
    const focused = window.document.activeElement;
    return focusedSlideThumbnail() ?? (ribbon.contains(focused) ? slideClipboardThumbnail : undefined);
  }
  function slideNativeSelection(focusThumbnails = false): SlideNativeSelection | undefined {
    const page = currentSlide();
    const slideId = text(page.id);
    if (!slideId) return;
    const available = new Set(editorUI.get('pptx').slideTargets(list(page.elements)).map(({ shape }) => text(shape.id)));
    const ids = shapeIds.filter(id => available.has(id));
    const range = slideTextRange?.slideId === slideId && ids.includes(slideTextRange.shapeId) && slideTextRange.cellId === slideCell
      ? { ...slideTextRange } : undefined;
    return { slideId, ids, cell: ids.length === 1 ? slideCell : undefined, cellEnd: ids.length === 1 ? slideCellEnd : undefined,
      chart: ids.length === 1 ? slideChartElement : undefined, range,
      thumbnails: { ids: [...slidePageSelection.ids], pivot: slidePageSelection.pivot,
        focused: focusThumbnails ? slideId : focusedSlideThumbnail() } };
  }
  function availableSlideSelection(page: Fields, selection: Pick<SlideNativeSelection, 'ids' | 'cell' | 'cellEnd' | 'chart'>, includeHidden = false) {
    const visible = new Set<Fields>();
    const targets = new Map<string, Fields>();
    for (const { shape, parent } of editorUI.get('pptx').slideTargets(list(page.elements))) {
      if (!includeHidden && shape.hidden === true || obj(shape.locks).noSelect === true || parent && !visible.has(parent)) continue;
      visible.add(shape);
      if (typeof shape.id === 'string') targets.set(shape.id, shape);
    }
    const ids = selection.ids.filter(id => targets.has(id));
    const owner = ids.length === 1 ? targets.get(ids[0]!) : undefined;
    const cell = selection.cell && owner?.type === 'table' && list(owner.rows).some(row => list(row.cells).some(cell =>
      cell.id === selection.cell && !cell.horizontalMerge && !cell.verticalMerge)) ? selection.cell : undefined;
    const cellEnd = editorUI.get('pptx').slideTableRange(owner, cell, selection.cellEnd) ? selection.cellEnd : undefined;
    let chart = owner?.type === 'chart' ? selection.chart : undefined;
    const appearance = obj(owner?.chartAppearance);
    if (chart?.seriesIndex !== undefined && Array.isArray(appearance.hiddenSeries) && appearance.hiddenSeries.includes(chart.seriesIndex))
      chart = { kind: 'plot' };
    if (chart?.kind === 'legend' && !appearance.legend && !owner?.legend || chart?.kind === 'title' && appearance.titlePresent === false)
      chart = { kind: 'area' };
    return { ids, cell, cellEnd, chart };
  }
  function restoreSlideThumbnails(selection: SlideThumbnailSelection): void {
    const available = new Set(list(obj(snapshot.presentation).slides).map(page => text(page.id)));
    slidePageSelection.ids.clear();
    for (const id of selection.ids) if (available.has(id)) slidePageSelection.ids.add(id);
    slidePageSelection.pivot = selection.pivot && available.has(selection.pivot) ? selection.pivot : undefined;
    slideNavigationView?.sync(selection.focused);
  }
  function finishSlideNavigationEdit(intent: SlideNavigationEdit, prior: SlideThumbnailSelection | undefined, before?: ReadonlySet<unknown>): void {
    const pages = list(obj(snapshot.presentation).slides).map(page => text(page.id));
    const inserted = before ? pages.filter(page => !before.has(page)) : [];
    let active: string | undefined;
    let selected: readonly string[];
    switch (intent.kind) {
      case 'insert':
        active = inserted[0];
        selected = inserted;
        break;
      case 'copy':
        active = inserted[intent.slideIds.indexOf(intent.active)] ?? inserted[0];
        selected = inserted;
        break;
      case 'move':
        active = intent.active;
        selected = intent.slideIds;
        break;
      case 'delete':
        active = pages.includes(intent.active) ? intent.active : pages[Math.min(intent.position, pages.length - 1)];
        selected = active ? [active] : [];
        break;
      case 'retain':
        active = intent.active;
        selected = prior?.ids ?? [];
        break;
    }
    if (!active) return;
    jumpToNativeSlide(active);
    restoreSlideThumbnails({ ids: selected, pivot: active, focused: active });
  }
  function slideCanvasTextSelection(shape: HTMLElement, slideId: string, cell?: HTMLElement): SlideTextRange | undefined {
    const selection = window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed || !shape.dataset.slideShape) return;
    const selected = selection.getRangeAt(0);
    const owner = cell ?? shape.querySelector(':scope > .slide-text-box');
    if (!owner?.contains(selected.startContainer) || !owner.contains(selected.endContainer)) return;
    const start = slideTextOffset(shape, selected.startContainer, selected.startOffset);
    const end = slideTextOffset(shape, selected.endContainer, selected.endOffset);
    if (start === undefined || end === undefined || end <= start) return;
    return { slideId, shapeId: shape.dataset.slideShape, ...(cell ? { cellId: cell.dataset.slideCell } : {}), start, end };
  }
  function slideTextOffset(shape: HTMLElement, node: Node, offset: number): number | undefined {
    const run = (node instanceof Element ? node : node.parentElement)?.closest<HTMLElement>('[data-slide-text-offset]');
    if (!run || run.closest('[data-slide-shape]') !== shape) return;
    const length = Number(run.dataset.slideTextLength);
    if (!Number.isSafeInteger(length) || length !== run.textContent?.length) return;
    const prefix = window.document.createRange();
    prefix.setStart(run, 0);
    prefix.setEnd(node, offset);
    return Number(run.dataset.slideTextOffset) + prefix.toString().length;
  }
  function jumpToNativeSlide(slideId: string): HTMLElement | undefined {
    const index = list(obj(snapshot.presentation).slides).findIndex(item => item.id === slideId);
    if (index < 0) return;
    if (slide !== index) openPage?.(index + 1);
    return documentRoot.querySelector<HTMLElement>(`.slide-surface[data-document-page="${index + 1}"]`) ?? undefined;
  }
  function restoreSlideNativeSelection(selection: SlideNativeSelection, reveal = false): void {
    const surface = jumpToNativeSlide(selection.slideId);
    if (!surface) return;
    const shapes = new Map(editorUI.get('pptx').slideTargets(list(currentSlide().elements)).map(({ shape }) => [text(shape.id), shape]));
    const ids = selection.ids.filter(id => shapes.has(id));
    const cell = selection.cell && surface.querySelector(`[data-slide-cell="${CSS.escape(selection.cell)}"]`) ? selection.cell : undefined;
    setSlideSelection(ids, surface, cell, cell ? selection.cellEnd : undefined,
      ids.length === 1 && shapes.get(ids[0]!)?.type === 'chart' ? selection.chart : undefined);
    const range = selection.range;
    if (range && ids.includes(range.shapeId) && range.cellId === cell) {
      const shape = shapes.get(range.shapeId);
      const content = cell ? list(shape?.rows).flatMap(row => list(row.cells)).find(item => item.id === cell) : shape;
      const maximum = text(content?.text).length;
      slideTextRange = { ...range, start: Math.min(maximum, range.start), end: Math.min(maximum, range.end) };
      paintSlideTextRange();
      scheduleRibbon();
    }
    if (selection.thumbnails) restoreSlideThumbnails(selection.thumbnails);
    if (reveal && ids.length) {
      const choice = slideSelectionChoice;
      requestAnimationFrame(() => {
        if (disposed || choice !== slideSelectionChoice || surface !== currentSlideSurface()) return;
        const target = surface.querySelector<HTMLElement>(cell ? `[data-slide-cell="${CSS.escape(cell)}"]`
          : `[data-slide-shape="${CSS.escape(ids.at(-1)!)}"]`);
        if (!target) return;
        const object = target.getBoundingClientRect();
        const viewport = documentRoot.getBoundingClientRect();
        const x = object.right <= viewport.left ? object.left - viewport.left - 12
          : object.left >= viewport.right ? object.right - viewport.right + 12 : 0;
        const y = object.bottom <= viewport.top ? object.top - viewport.top - 12
          : object.top >= viewport.bottom ? object.bottom - viewport.bottom + 12 : 0;
        if (x || y) documentRoot.scrollBy(x, y);
      });
    }
  }
  function paintSlideTextRange(): void {
    if (!CSS.highlights || document?.format !== 'pptx') return;
    const selected = slideTextRange;
    const shape = selected && documentRoot.querySelector(`.slide-surface[data-document-page="${slide + 1}"] [data-slide-shape="${CSS.escape(selected.shapeId)}"]`);
    const box = selected?.cellId ? shape?.querySelector('[data-slide-cell="' + CSS.escape(selected.cellId) + '"]')
      : shape?.querySelector(':scope > .slide-text-box');
    if (!selected || selected.end <= selected.start || !box || selected.slideId !== currentSlide().id
      || currentSlideInlineEditor(selected.shapeId, selected.cellId)?.root === window.document.activeElement) {
      CSS.highlights.delete('office-slide-selection');
      return;
    }
    const ranges: Range[] = [];
    for (const span of box.querySelectorAll<HTMLElement>('[data-slide-text-offset]')) {
      let offset = Number(span.dataset.slideTextOffset);
      if (!Number.isFinite(offset)) continue;
      const walker = window.document.createTreeWalker(span, NodeFilter.SHOW_TEXT);
      for (let content = walker.nextNode(); content instanceof Text; content = walker.nextNode()) {
        const start = Math.max(0, selected.start - offset);
        const end = Math.min(content.length, selected.end - offset);
        offset += content.length;
        if (end <= start) continue;
        const range = window.document.createRange();
        range.setStart(content, start);
        range.setEnd(content, end);
        ranges.push(range);
      }
    }
    if (ranges.length) CSS.highlights.set('office-slide-selection', new Highlight(...ranges));
    else CSS.highlights.delete('office-slide-selection');
  }

  function configureSlideTool(drawing?: SlideDrawingTool, brush?: NonNullable<typeof slideBrush>): void {
    if (drawing || brush) stopSlideTableTool();
    const surface = currentSlideSurface();
    if (surface && drawing?.kind !== drawingTool?.kind) {
      slideFreeform.get(surface)?.reset();
      slideInkLayers.get(surface)?.cancel();
    }
    drawingTool = drawing;
    slideBrush = brush;
    if (drawing || brush) {
      slideTextToolbarFrame.cancel();
      closeSlideTools?.();
      if (surface) slideHoverReset.get(surface)?.();
    }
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
    const shapeId = shapeIds.length === 1 ? shapeIds[0] : undefined;
    if (!shapeId) return;
    const page = slidePageChoice, selection = slideSelectionChoice;
    app.act(async () => {
      await commitInput(true);
      await pendingMutation;
      if (disposed || document?.mode !== 'edit' || page !== slidePageChoice || selection !== slideSelectionChoice) return;
      const node = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(shapeId) + '"]');
      const mount = node && slideTableToolMounts.get(node);
      if (!node || !mount) return;
      if (drawingTool || slideBrush) configureSlideTool();
      stopSlideTableTool();
      slideTableTool = { slideId: currentSlide().id, shapeId, tool };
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
      if (slideBrush.continuous===continuous)configureSlideTool();
      else configureSlideTool(undefined,{...slideBrush,continuous});
      return;
    }
    const slideId = currentSlide().id;
    const shapeId = shapeIds[0];
    if (!slideId || shapeIds.length !== 1 || !shapeId) return;
    const ready = pendingMutation.then(async () => {
      if (textOnly) return '';
      const clip = (await get({ view: 'shape-clipboard', slideId, shapeIds: [shapeId], native: true, purpose: kind })).content;
      const token = text(clip.token);
      if (!token || kind === 'animation' && clip.hasTiming !== true) {
        throw new Error(local(['该对象没有可应用的动画', 'This object has no transferable animation']));
      }
      return token;
    });
    const capturing = { kind, slideId, shapeId, cellId: slideCell, textStyle, textOnly, ready, continuous };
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
    if (slideBrush !== brush || document?.mode !== 'edit') return;
    const kind = brush.kind === 'format' ? 'presentation.paintShapeFormat' : 'presentation.paintShapeAnimation';
    if (brush.kind === 'format' && (brush.textOnly || cellId)) {
      const target = cellId ? list(shape.rows).flatMap(row => list(row.cells)).find(cell => cell.id === cellId) : shape;
      if (!target || !brush.textStyle || !text(target.text) || obj(shape.locks).noTextEdit) return;
      await applyCommand({ command: { kind: 'presentation.formatTextRange', slideId: item.id, shapeId: shape.id,
        ...(cellId ? { cellId } : {}), style: brush.textStyle } });
    } else {
      await applyCommand({ command: { kind, slideId: item.id, shapeId: shape.id, clipboardToken } });
    }
    if (slideBrush === brush && !brush.continuous) configureSlideTool();
  }

  async function copySlideObjects(): Promise<boolean> {
    const page = currentSlide();
    const slideId = page.id;
    const copiedIds = [...shapeIds];
    if (!slideId || !copiedIds.length) return false;
    const value = editorUI.get('pptx').slideTargets(list(page.elements)).filter(({ shape }) => copiedIds.includes(text(shape.id)))
      .map(({ shape }) => text(shape.text) || text(shape.name)).filter(Boolean).join('\n');
    const surface = currentSlideSurface();
    const selected = copiedIds.length === 1 && surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(copiedIds[0]!) + '"]');
    return editorUI.get('pptx').writeSlideNativeClipboard(app, value, async () => {
      await pendingMutation;
      const result = await get({ view: 'shape-clipboard', slideId, shapeIds: copiedIds, native: true });
      const token = text(result.content.token);
      if (!token) throw new Error(local(['未能复制所选对象', 'Unable to copy the selected objects']));
      const loss = obj(result.content.loss);
      const detachedEndpoints = number(loss.detachedEndpoints);
      const omittedTriggers = number(loss.omittedTriggers);
      return { kind: 'objects', token,
        ...(detachedEndpoints || omittedTriggers ? { loss: { detachedEndpoints, omittedTriggers } } : {}) };
    }, selected && surface ? () => editorUI.get('pptx').exportOfficeObjectImage(selected, surface, 1) : undefined);
  }

  async function cutSlideObjects(): Promise<void> {
    const item = currentSlide();
    const ids = editorUI.get('pptx').slideSelectionRoots(list(item.elements), shapeIds);
    const revision = document?.revision;
    if (!ids.length) return;
    if (!await copySlideObjects()) return;
    if (document?.revision !== revision || currentSlide().id !== item.id) return;
    await deleteSlideObjects(item.id, ids);
  }

  // A ribbon click can keep the caret in an about-to-be-deleted shape.
  // Finish the edit before taking the deletion revision. Otherwise the
  // draft guard keeps the previous surface mounted after the AST changes.
  async function settleSlideDeletion(): Promise<void> {
    const editor = currentSlideInlineEditor();
    if (editor?.composing()) throw new Error(local(['请先完成文字输入', 'Finish composing text before deleting an object']));
    if (editor || slideRecovery.pending) await flushSlideEdits();
    else await pendingMutation;
  }

  async function deleteSlideObjects(slideId: unknown, ids: readonly string[]): Promise<void> {
    if (!ids.length) return;
    await settleSlideDeletion();
    if (document?.format !== 'pptx' || document.mode !== 'edit') return;
    const page = list(obj(snapshot.presentation).slides).find(page => page.id === slideId);
    const removed = new Set(ids);
    const collect = (shapes: Fields[], parentRemoved = false) => {
      for (const shape of shapes) {
        const deleting = parentRemoved || removed.has(text(shape.id));
        if (deleting) removed.add(text(shape.id));
        collect(list(shape.children), deleting);
      }
    };
    collect(list(page?.elements));
    const dependencies = list(page?.animations).filter(effect =>
      removed.has(text(effect.triggerShapeId)) && !removed.has(text(effect.targetShapeId)));
    const commands = ids.map(shapeId => ({ kind: 'presentation.deleteShape', slideId, shapeId }));
    await applyCommand({ command: commands.length === 1 ? commands[0] : { kind: 'document.batch', commands } });
    if (dependencies.length && !disposed && currentSlide().id === slideId) {
      const remaining = new Set(list(currentSlide().animations).map(effect => effect.id));
      const changed = dependencies.filter(effect => !remaining.has(effect.id)).length;
      if (changed) app.alert(local(['已移除以所删对象为触发条件的 ' + changed + ' 个动画',
        'Removed ' + changed + (changed === 1 ? ' animation' : ' animations') + ' triggered by the deleted objects']));
    }
  }

  async function pasteSlideObjects(snapshotData?: SlideClipboardData, mode: SlidePasteMode = 'source'): Promise<void> {
    const page = currentSlide();
    const slideId = page.id;
    const pageChoice = slidePageChoice;
    const current = () => !disposed && document?.mode === 'edit' && !slideMasterSelection
      && pageChoice === slidePageChoice && currentSlide().id === slideId;
    if (!slideId) return;
    const source = snapshotData ?? await editorUI.get('pptx').readSlideClipboard(app);
    await pendingMutation;
    if (!current()) return;
    if (source.native?.kind === 'objects') {
      const { token, loss } = source.native;
      const cursor = document?.cursor;
      await applyCommand({ command: { kind: 'presentation.pasteShapes', slideId, clipboardToken: token } });
      if (loss && current() && cursor !== document?.cursor) {
        const parts: string[] = [];
        if (loss.detachedEndpoints) parts.push(local([
          loss.detachedEndpoints + ' 个连接线端点因缺少所连接的对象而改为自由端点。',
          loss.detachedEndpoints === 1 ? 'One connector endpoint became free because its drawing was omitted.'
            : loss.detachedEndpoints + ' connector endpoints became free because their drawings were omitted.',
        ]));
        if (loss.omittedTriggers) parts.push(local([
          loss.omittedTriggers + ' 个动画因缺少触发对象而未带入。',
          loss.omittedTriggers === 1 ? 'One animation was omitted because its trigger drawing was missing.'
            : loss.omittedTriggers + ' animations were omitted because their trigger drawings were missing.',
        ]));
        if (parts.length) app.alert(parts.join(' '));
      }
      return;
    }
    const { width, height } = editorUI.get('pptx').slideDimensions(obj(snapshot.presentation), page);
    const centered = (w: number, h: number) => ({ x: Math.round((width - w) / 2), y: Math.round((height - h) / 2),
      width: Math.max(1, Math.round(w)), height: Math.max(1, Math.round(h)) });
    if (source.image) {
      const bitmap = await createImageBitmap(source.image);
      const scale = Math.min(width * .6 / bitmap.width, height * .6 / bitmap.height);
      const bounds = centered(bitmap.width * scale, bitmap.height * scale);
      bitmap.close();
      const dataBase64 = await slideCaptureBase64(source.image);
      if (current()) await applyCommand({ command: { kind: 'presentation.addImage', slideId, bounds, dataBase64,
        mimeType: source.image.type, name: local(['粘贴的图片', 'Pasted image']) } });
      return;
    }
    const { value, paragraphs } = editorUI.get('pptx').slideClipboardInsertion(source, mode);
    if (!value) { app.alert(local(['剪贴板里没有可粘贴的对象、图片或文字', 'The clipboard has no usable objects, images, or text'])); return }
    await applyCommand({ command: { kind: 'presentation.addTextShape', slideId, bounds: centered(width * .55, height * .25),
      paragraphs: (paragraphs ?? value.split('\n').map(text => [{ text }])).map(runs => ({ runs: runs.length ? runs : [{ text: '' }] })) } });
  }

  function selectSlideAnimation(animationId: string, targetId: string, control = 'select'): void {
    const panelWasOpen = slideInspector === 'animation' && show('properties');
    activeSlideAnimation = animationId;
    if (!panelWasOpen) {
      slideInspector = 'animation';
      display.properties = true;
      localStorage.setItem(displayKey, JSON.stringify(display));
      syncDisplay();
    }
    setSlideSelection([targetId], currentSlideSurface());
    const row = inspector.querySelector<HTMLElement>('[data-slide-animation="' + CSS.escape(animationId) + '"]');
    row?.scrollIntoView({ block: 'nearest' });
    const target = row?.querySelector<HTMLButtonElement>('button[data-animation-control="' + CSS.escape(control) + '"]:not(:disabled)')
      ?? row?.querySelector<HTMLButtonElement>('.office-slide-animation-name');
    target?.focus({ preventScroll: true });
  }

  async function editSlideAnimation(mutation: Fields): Promise<void> {
    const active = window.document.activeElement;
    const control = active instanceof HTMLElement && inspector.contains(active) ? active.dataset.animationControl : undefined;
    const before = list(currentSlide().animations);
    const index = before.findIndex(effect => effect.id === mutation.animationId);
    await applyCommand({ command: mutation });
    if (disposed || currentSlide().id !== mutation.slideId || properties.hidden || slideInspector !== 'animation') return;
    const after = list(currentSlide().animations);
    const removed = mutation.kind === 'presentation.removeAnimation';
    const next = removed ? after[Math.min(index, after.length - 1)] : after.find(effect => effect.id === mutation.animationId);
    if (next) selectSlideAnimation(text(next.id), text(next.targetShapeId), removed ? 'select' : control);
    else if (removed) {
      activeSlideAnimation = undefined;
      propertiesTitle.querySelector<HTMLButtonElement>('button:not([hidden]):not(:disabled)')?.focus({ preventScroll: true });
    }
  }

  function syncSlideMotionPath(): void {
    const effect = documentRoot.hasAttribute('data-slide-animation-open') && activeSlideAnimation
      ? list(currentSlide().animations).find(effect => effect.id === activeSlideAnimation && effect.presetClass === 'path')
      : undefined;
    const surface = effect ? currentSlideSurface() : null;
    const target = surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(text(effect?.targetShapeId)) + '"]');
    const source = text(effect?.motionPath);
    const animationId = text(effect?.id);
    if (slideMotionPath && slideMotionPath.surface === surface && slideMotionPath.target === target
        && slideMotionPath.animationId === animationId && slideMotionPath.source === source && slideMotionPath.overlay.isConnected) return;
    slideMotionPath?.controller.abort();
    slideMotionPath = undefined;
    if (!surface || !target || !source || !request || request.signal.aborted) return;
    const slideId = currentSlide().id;
    const controller = new AbortController();
    const signal = AbortSignal.any([request.signal, controller.signal]);
    const overlay = editorUI.get('pptx').mountSlideMotionPath(app, surface, target, source, { motionOrigin: effect?.motionOrigin, motionAngle: effect?.motionAngle }, signal, (motionPath, handle) => app.act(async () => {
      await editSlideAnimation({ kind: 'presentation.updateAnimation', slideId, animationId, motionPath });
      const updated = slideMotionPath;
      if (updated?.animationId === animationId) {
        updated.overlay.querySelector<HTMLElement>('[data-slide-motion-point="' + CSS.escape(handle) + '"]')?.focus({ preventScroll: true });
      }
    }));
    if (overlay) slideMotionPath = { surface, target, animationId, source, overlay, controller };
  }

  function toggleSlideInspector(kind: SlideInspector): void {
    display.properties = slideInspector !== kind || !show('properties');
    slideInspector = kind;
    if (kind === 'objects' && display.properties) slidePanels.revealObjects();
    localStorage.setItem(displayKey, JSON.stringify(display));
    syncDisplay();
    syncRibbon();
    if (document?.mode === 'read') renderInspector();
  }

  function syncSlidePreviewControls(): void {
    for (const area of [ribbon, inspector]) {
      for (const node of area.querySelectorAll<HTMLButtonElement>('button[data-slide-preview-stop]')) {
        node.disabled = node.dataset.slidePreviewStop !== editorSlidePreview?.kind;
      }
      for (const node of area.querySelectorAll<HTMLButtonElement>('button[data-slide-animation-preview]')) {
        node.setAttribute('aria-pressed', String(editorSlidePreview?.kind === 'animation'
          && node.dataset.slideAnimationPreview === (editorSlidePreview.animationId ?? '')));
      }
      area.querySelector<HTMLButtonElement>('button[data-slide-transition-preview]')
        ?.setAttribute('aria-pressed', String(editorSlidePreview?.kind === 'transition'));
    }
  }

  function stopSlidePreview(kind?: NonNullable<typeof editorSlidePreview>['kind']): void {
    if (!editorSlidePreview || kind && editorSlidePreview.kind !== kind) return;
    const { controller, surface } = editorSlidePreview;
    editorSlidePreview = undefined;
    controller.abort();
    delete surface.dataset.slideEditorPreview;
    syncSlidePreviewControls();
  }
  function deactivateSlideInteractions(surface: HTMLElement | null | undefined): void {
    slideKeyboardNudge.finish();
    slideSearch?.clear();
    stopSlideTableTool();
    if (slidePathTarget) setSlidePathTarget();
    surface?.dispatchEvent(new Event(slideSurfaceDeactivated));
    slidePanels?.deactivate();
    stopSlidePreview();
    slideTextToolbarFrame.cancel();
    closeSlideTools?.();
    closeSlideCrop?.();
    slideFormattingPopup?.dismiss();
    slideFormattingPopup = undefined;
  }

  function beginSlidePreview(kind: NonNullable<typeof editorSlidePreview>['kind'], surface: HTMLElement, animationId?: string): AbortSignal {
    stopSlidePreview();
    closeSlideTools?.();
    closeSlideCrop?.();
    slideHoverReset.get(surface)?.();
    const controller = new AbortController();
    editorSlidePreview = { kind, surface, controller, animationId };
    surface.dataset.slideEditorPreview = kind;
    syncSlidePreviewControls();
    const { signal } = controller;
    const finish = () => { if (editorSlidePreview?.controller === controller) stopSlidePreview() };
    request?.signal.addEventListener('abort', finish, { once: true, signal });
    window.addEventListener('keydown', event => {
      if (event.key !== 'Escape' || window.document.querySelector('.overlay-layer :is(.form-popover, .menu)')) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      finish();
    }, { capture: true, signal });
    return signal;
  }

  function previewSlideAnimation(effect?: Fields): void {
    const surface = currentSlideSurface();
    if (!surface) return;
    const animationId = effect ? text(effect.id) : undefined;
    if (effect && animationId && animationId !== activeSlideAnimation) selectSlideAnimation(animationId, text(effect.targetShapeId), 'preview');
    const signal = beginSlidePreview('animation', surface, animationId);
    const page = currentSlide();
    const effects = effect ? [effect] : list(page.animations);
    const shapes = new Map(editorUI.get('pptx').slideTargets(list(page.elements)).map(({ shape }) => [text(shape.id), shape]));
    const playback = editorUI.get('pptx').previewSlideAnimations(surface, effects, shapes, signal, !effect, presentationMedia.preview);
    app.act(async () => {
      try { await playback }
      catch (error) { if (!signal.aborted) throw error }
      finally { if (!signal.aborted) stopSlidePreview('animation') }
    });
  }

  function previewSlideBackground(fill: string | Fields): (() => void) | undefined {
    const surface = currentSlideSurface();
    if (!surface) return;
    const { width, height } = editorUI.get('pptx').slideDimensions(obj(snapshot.presentation), currentSlide());
    const background = typeof fill === 'string' ? fill : fill.kind === 'pattern'
      ? editorUI.get('pptx').slideBackgroundPattern(fill, width, height) : editorUI.get('pptx').slidePaintCss(fill);
    if (!background) return;
    const signal = beginSlidePreview('background', surface);
    const color = surface.style.background;
    surface.style.background = background;
    signal.addEventListener('abort', () => { surface.style.background = color }, { once: true });
    return () => { if (!signal.aborted) stopSlidePreview('background') };
  }
  function previewSlideObjectColor(kind: 'fill' | 'line', paint: SlideColor): (() => void) | undefined {
    const surface = currentSlideSurface();
    if (!surface) return;
    const paintColor = editorUI.get('pptx').slidePaletteCss(paint);
    const undo: (() => void)[] = [];
    const set = (node: HTMLElement | SVGElement, property: 'fill' | 'stroke' | 'background-color' | 'border-color') => {
      const original = node.style.getPropertyValue(property);
      node.style.setProperty(property, paintColor);
      undo.push(() => {
        if (original) node.style.setProperty(property, original);
        else node.style.removeProperty(property);
      });
    };
    for (const id of shapeIds) {
      const node = surface.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(id) + '"]');
      if (!node) continue;
      const paths = [...node.querySelectorAll<SVGPathElement>(':scope > .office-slide-geometry > path')];
      if (!paths.length) { set(node, kind === 'fill' ? 'background-color' : 'border-color'); continue }
      const visible = paths.filter(path => path.style[kind === 'fill' ? 'fill' : 'stroke'] !== 'none');
      for (const path of visible.length ? visible : paths.slice(0, 1)) set(path, kind === 'fill' ? 'fill' : 'stroke');
    }
    return () => { undo.forEach(restore => restore()) };
  }

  function previewSlideShapeMerge(anchor: HTMLElement, label: Caption, operation: SlideMergeOperation, ids: string[]): void {
    const surface = currentSlideSurface(), item = currentSlide();
    const first = ids[0];
    if (!surface || !first || typeof item.id !== 'string') return;
    const parent = editorUI.get('pptx').slideTargets(list(item.elements)).find(({ shape }) => shape.id === first)?.parent;
    const node = surface.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(first) + '"]');
    if (!node?.parentElement) return;
    const size = obj(obj(snapshot.presentation).slideSize), children = obj(parent?.childBounds), rect = obj(parent?.bounds);
    const frame = { x: number(children.x), y: number(children.y),
      width: number(children.width) || number(rect.width) || number(size.width),
      height: number(children.height) || number(rect.height) || number(size.height) };
    if (!(frame.width > 0 && frame.height > 0)) return;
    const pageChoice = slidePageChoice, selectionChoice = slideSelectionChoice;
    const signal = beginSlidePreview('merge', surface);
    const spec = { slideId: item.id, shapeIds: ids, operation };
    editorUI.get('pptx').openSlideShapeMerge(app, anchor, label, node.parentElement, frame, signal, async () => {
      await pendingMutation;
      signal.throwIfAborted();
      const { content } = await get({ view: 'presentation-shape-merge', ...spec }, signal);
      return content as SlideMergePreview;
    }, async revision => {
      await pendingMutation;
      if (disposed || document?.mode !== 'edit' || pageChoice !== slidePageChoice || selectionChoice !== slideSelectionChoice
        || currentSlide().id !== spec.slideId) return;
      const { content } = await get({ view: 'presentation-revision' });
      if (content.revision !== revision || pageChoice !== slidePageChoice || selectionChoice !== slideSelectionChoice) {
        throw new Error(local(['所选形状已更新。请重新预览合并。', 'The selected shapes changed. Preview the merge again.']));
      }
      await applyCommand({ command: { kind: 'presentation.mergeShapes', ...spec } });
    }, () => { if (!signal.aborted) stopSlidePreview('merge') });
  }

  function paintSlideCommentMarkers(surface: HTMLElement, item: Fields, page: number): void {
    const state = JSON.stringify([item.id, document?.revision, slideCommentSelection]);
    if (slideCommentMarkerStates.get(surface) === state) return;
    slideCommentMarkerStates.set(surface, state);
    editorUI.get('pptx').mountSlideCommentMarkers(app, surface, item, page, slideCommentSelection, (key, page, target) => {
      if (properties.hidden || slideInspector !== 'comments') toggleSlideInspector('comments');
      locateSlideComment(key, page, target, true);
    });
  }

  function syncSlideCommentMarkers(): void {
    const visible = document?.format === 'pptx' && !slideMasterSelection
      && (document.mode === 'edit' || slideInspector === 'comments' && !properties.hidden);
    documentRoot.toggleAttribute('data-slide-comment-markers', visible && (showSlideComments || showSlideCommentDetails));
    documentRoot.toggleAttribute('data-slide-comment-details',visible && showSlideCommentDetails);
    documentRoot.toggleAttribute('data-slide-hide-pins',!showSlideComments);
    if (!visible) return;
    const slides = list(obj(snapshot.presentation).slides);
    for (const surface of documentRoot.querySelectorAll<HTMLElement>('.slide-surface[data-document-page]')) {
      const page = Number(surface.dataset.documentPage);
      const item = slides[page - 1];
      if (item && surface.dataset.slideId === item.id) paintSlideCommentMarkers(surface, item, page);
    }
  }

  function locateSlideComment(key: string, page: number, { shapeId, range }: SlideCommentTarget, focusCard = false): void {
    slideCommentSelection.active = key;
    if (slide !== page - 1) openPage?.(page);
    const surface = documentRoot.querySelector<HTMLElement>(`.slide-surface[data-document-page="${page}"]`);
    const id = shapeId && CSS.escape(shapeId);
    const target = id ? surface?.querySelector<HTMLElement>(`[data-slide-text-object="slide:${id}"]`) : undefined;
    if (target && shapeId) {
      if (document?.mode === 'edit') {
        selectSlideShape(target, undefined);
        const slideId = text(currentSlide().id);
        if (range && slideId) {
          slideTextRange = { slideId, shapeId, ...range };
          paintSlideTextRange();
        }
      }
      if (!focusCard) {
        if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
        target.focus({ preventScroll: true });
      }
      target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    } else if (document?.mode === 'edit' && surface) {
      setSlideSelection([], surface);
    }
    if (document?.mode === 'edit') syncRibbon();
    else renderInspector();
    const card = inspector.querySelector<HTMLElement>('[data-slide-comment="' + CSS.escape(key) + '"]');
    card?.scrollIntoView({ block: 'nearest' });
    if (focusCard) card?.focus({ preventScroll: true });
  }

  function switchSlideMaster(partPath?: string): void {
    slideMasterFocusReturn = partPath === undefined && slideMasterSelection ? text(currentSlide().id) || undefined : undefined;
    slideMasterSelection = partPath === undefined ? undefined : { partPath };
    content();
  }

  function checkSheetSpelling(anchor:HTMLElement,selection:SheetSelection):void {
    const single=(!selection.ranges||selection.ranges.length<=1)&&[selection.cell,selection.cell+':'+selection.cell].includes(selection.range);
    const ranges=single?['A1:XFD1048576']:selection.ranges ?? [selection.range];
    const stale=()=>new Error(local(['工作簿已更改，请重新检查选区。','The workbook changed. Check the selection again.']));
    const book=document?.id;
    editorUI.get('xlsx').openSheetSpelling(app,anchor,ranges,async (after,signal,all)=>{
      commitInput();
      await pendingMutation;
      signal.throwIfAborted();
      const current=document;
      if(!current||current.id!==book) throw stale();
      const projection=await get({view:'selection-spelling',sheet:selection.sheet,ranges:all?['A1:XFD1048576']:ranges,
        after,annotations:true,richText:true},signal);
      if (document?.id!==current.id || document.revision!==current.revision || projection.document.revision!==current.revision) throw stale();
      return {...projection.content,id:current.id,revision:current.revision} as SpellingPage;
    },async (version,corrections)=>{
      commitInput();
      await pendingMutation;
      if (document?.id!==version.id || document.revision!==version.revision || document.mode!=='edit' || remoteRevision>version.revision) throw stale();
      const commands=corrections.map(correction=>{
        const base={sheetId:selection.sheet,cell:correction.cell};
        return correction.commentId
          ?{kind:'sheet.setThreadedCommentText',sheetId:selection.sheet,commentId:correction.commentId,text:correction.text}
          :correction.noteId?{...base,kind:'sheet.setComment',noteId:correction.noteId,author:correction.author,text:{kind:'plain',text:correction.text}}
          :{...base,kind:'sheet.setTypedCell',content:{kind:'inlineString',value:correction.value??{kind:'plain',text:correction.text}}};
      });
      await applyCommand({command:commands.length===1?commands[0]:{kind:'document.batch',commands}});
      return document.revision!==version.revision;
    },cell=>sheetView?.spellingCell(selection.sheet,cell));
  }

  function hasSheetAnnotations(): boolean {
    return sheets().some(sheet => sheet.state !== 'hidden' && sheet.state !== 'veryHidden'
      && (list(obj(sheet.review).classicComments).length > 0 || list(obj(sheet.review).conversations).length > 0));
  }

  function showSheetAnnotations(anchor: HTMLElement, mode: SheetReviewRequest, target: Pick<SheetSelection, 'sheet' | 'cell'> | undefined = sheetTarget): void {
    if (document?.format !== 'xlsx' || !target) return;
    const active = mode==='newNote' ? documentRoot.querySelector<HTMLElement>(
      '.worksheet-grid:not([hidden]) td.worksheet-active-cell[data-cell="'+CSS.escape(target.cell)+'"]') : undefined;
    const rect=active?.getBoundingClientRect();
    editorUI.get('xlsx').openSheetReview(app, rect?.width ? rect : anchor.getBoundingClientRect(), target, mode, {
      sheets, editable: () => document?.mode === 'edit',
      author: () => {
        const displayName = readWordFieldProfile().name?.slice(0, 255) || 'mokrew';
        return { displayName, userId: displayName, providerId: 'None' };
      },
      locate: point => sheetView?.locate(point.sheet, point.cell) === true,
      write: command => applyCommand({ command }),
    });
  }

  function showSheetRevisionHistory(anchor: Anchor): void {
    if (document?.format !== 'xlsx' || !obj(snapshot.workbook).revisionHistory) return;
    editorUI.get('xlsx').openSheetRevisionHistory(app, anchor, sheetTarget, async (fields, signal) => {
      await pendingMutation;
      return (await get(fields, signal)).content;
    }, (sheet, start, end) => { sheetView?.locate(sheet, start, end) });
  }

  function slideFormattingTargetKey(): string | undefined {
    if (disposed || document?.format !== 'pptx' || document.mode !== 'edit' || slideMasterSelection) return;
    return JSON.stringify([slidePageChoice, slideSelectionChoice, currentSlide().id, slideTextPlacement?.shape.id]);
  }
  function sameSlideTextRange(left: SlideTextRange | undefined, right: SlideTextRange | undefined): boolean {
    return left === right || Boolean(left && right && left.slideId === right.slideId && left.shapeId === right.shapeId
      && left.cellId === right.cellId && left.start === right.start && left.end === right.end);
  }
  function slideFormattingInputActive(): boolean {
    return Boolean(slideFormattingInput && window.document.activeElement === slideFormattingInput.field && slideFormattingInput.valid());
  }
  // The ribbon can outlive a change of cell. Give its preview the same live
  // target as its style command. Context menus keep their explicit selection.
  function sheetPalette(selection?:SheetSelection): SheetPalette {
    return {theme:obj(obj(snapshot.workbook).theme),storage:savedSheet,preview:paint=>sheetView?.previewFormat(selection ?? sheetTarget,paint)};
  }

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
  let statusViews: ReturnType<typeof wordViewShortcuts>;
  function toggleOutline() {
    switchWordEditLayout(outlineTools.enabled() ? 'pages' : 'outline');
  }
  function switchWordEditLayout(layout:WordLayout) {
    if (document?.format!=='docx' || document.mode!=='edit' || paperInput.composing || wordStoryEdit) return;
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
        if (range) selectWordCells(first,range);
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
    if(document?.format==='docx'){publishWordCommands();statusViews.sync()}
    if (document?.format!=='docx' || !wordEditable()) stylesPane?.close();
    slideSystem?.sync();
    slideFinalBanner.hidden = document?.format !== 'pptx' || !editorUI.get('pptx').finalPresentation(obj(snapshot.presentation));
    resumeEditing.hidden = document?.mode !== 'edit';
    syncSlideSummary();
    if (slideFormattingPopup && !slideFormattingPopup.valid()) {
      slideFormattingPopup.dismiss();
      slideFormattingPopup = undefined;
    }
    if (slideChartDataPopup && !slideChartDataPopup.valid()) slideChartDataPopup.dismiss();
    if (slideChartToolPopup && !slideChartToolPopup.valid()) slideChartToolPopup.dismiss();
    if (!document || document.mode !== 'edit') {
      if (mountedFormat === 'docx') { paragraphLayout.update(); wordReview.hidePane() }
      return;
    }
    quickPdf.hidden = quickPrint.hidden = quickPreview.hidden = document.format !== 'pptx';
    undo.disabled = !document.canUndo;
    redo.disabled = !document.canRedo;
    const formattingKey = slideFormattingTargetKey();
    if (slideFormattingInputActive()) return;
    const current = currentSlide();
    const shapes = document.format === 'pptx'
      ? editorUI.get('pptx').slideTargets(list(current.elements)).map(({ shape }) => shape).filter(shape => shapeIds.includes(text(shape.id)))
      : [];
    const cell = document.format === 'pptx' && slideCell ? activeSlideCell() : undefined;
    const placement = slideTextPlacement?.slideId === current.id ? slideTextPlacement : undefined;
    const textShape = placement?.shape ?? shapes[0];
    const slideEditor = document.format === 'pptx' && (placement || shapes.length === 1)
      ? currentSlideInlineEditor(text(textShape?.id), slideCell) : undefined;
    const placedText = placement && slideEditor ? { ...placement.shape, textBody: { paragraphs: slideEditor.paragraphs() } } : undefined;
    const textRange = slideTextRange?.slideId === current.id && slideTextRange?.shapeId === textShape?.id
      && slideTextRange?.cellId === slideCell ? slideTextRange : undefined;
    const sameFormattingObject = () => Boolean(formattingKey && formattingKey === slideFormattingTargetKey()
      && host.isConnected && !host.closest('[hidden]'));
    let formattingRange = slideTextRange;
    const validFormatting = () => sameFormattingObject() && sameSlideTextRange(formattingRange, slideTextRange);
    let undoFormatPreview: (() => void) | undefined;
    const paperRange = document.format === 'docx' && wordEditable() ? currentWordRange() : undefined;
    if (paperRange) wordSection = sectionAt(wordFocusElement()) ?? wordSection;
    const insertionPoint = paperRange && paperRange.start.paragraphId === wordTarget.paragraph?.id
      && paperRange.start.paragraphId === paperRange.end.paragraphId && paperRange.start.offset === paperRange.end.offset;
    const wordRibbonTarget = insertionPoint ? { ...wordTarget, typingFormat: wordTyping?.paragraphId === paperRange.start.paragraphId
      && wordTyping.offset === paperRange.start.offset ? wordTyping.format : {} } : wordTarget;
    const tabs = document.format === 'docx' ? editorUI.get('docx').wordRibbon(wordView, obj(snapshot.word), wordWebEditing ? {...wordRibbonTarget, webLayout:true} : wordRibbonTarget, wordSection, wordReview, wordComments,
      wordPageEditor.open, locateWordReview, {compare:chooseWordComparison, protect:wordDetails('protection')}, equations.ribbon(selectedEquation), {
        codes: wordFieldCodes,indexMarks:wordIndexMarks,
        toggleIndex:()=>{wordIndexMarks=!wordIndexMarks;content()},
        locateField:id=>{
          const field=documentRoot.querySelector<HTMLElement>('[data-word-field-id="'+CSS.escape(id)+'"]');
          if (!field) return;
          field.scrollIntoView({block:'center'});
          if (field.dataset.wordMissingReference) focusMissingReference(field);
          else selectWord(field);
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
      }, {
        special:(anchor, modes) => app.act(() => wordPasteSpecial(anchor, modes)),
        clear: clearWordContents,
        available: Boolean(wordClipboardSelection()), mode:() => editorUI.get('docx').defaultWordPaste(app), cut: () => app.act(cutWord),
        copy: () => app.act(async () => {
          if (wordTarget.table && wordTarget.cellRange) {
            const cells = editorUI.get('docx').wordTableClipboard(documentRoot, wordTarget.table, wordTarget.cellRange);
            if (cells) await copyWordText(cells.plain, cells.html);
            return;
          }
          const selected = wordQuickSelection();
          if (selected?.plain) await copyWordText(selected.plain, selected.html,selected.range);
          else {
            const value = wordClipboardSelection();
            if (value) await copyWordText(value.plain ?? text(wordTarget.paragraph?.text).slice(value.startOffset, value.endOffset), '');
          }
        }),
        paste: mode => app.act(() => pasteWord(mode)),
      }, wordSearch.advanced, {
        available: Boolean(brushFormat()), armed: Boolean(wordFormatBrush&&!wordFormatBrush.marker),
        marker:!!wordFormatBrush?.marker,
        mark:highlightName=>setWordFormatBrush(wordFormatBrush?.marker?undefined:{format:{highlightName},persistent:true,marker:true}),
        toggle: event => {
          if(wordFormatBrush?.marker)setWordFormatBrush();
          const sample = wordFormatBrush ?? brushFormat();
          if (sample && event.detail === 2) setWordFormatBrush({ ...sample, persistent: true });
          else if (wordFormatBrush) setWordFormatBrush();
          else if (sample) setWordFormatBrush({ ...sample, persistent: false });
        },
      }, wordEditable() ? {
        live:liveSpelling,scan: scanWordSpelling,language:chooseWordLanguage,
        canSuggest: Boolean(wordSuggestionTarget()), suggest: anchor => app.act(() => showWordSuggestions(anchor)),
        configure: anchor => editorUI.get('docx').openWordAutoCorrect(app, anchor, selectedWordLocale()),
      } : undefined, wordPair, wordMailMerge, {
        active: wordDesignMode,
        selectedControl: () => focusedWordControl?.isConnected ? focusedWordControl.dataset.wordControlId : undefined,
        selectedControls: selectedWordControls,
        selectedGroup: () => focusedWordGroup?.isConnected ? focusedWordGroup.dataset.wordGroupId : undefined,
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
      placeWordTextBox, previewWordColor, { pen:wordTablePen, mode: wordTableBorderMode,
        toggle: mode => setWordTableBorderMode(wordTableBorderMode === mode ? undefined : mode), preview: previewTableBorder },wordMarks(),wordPageEditor.numbers)
      : document.format === 'xlsx' ? editorUI.get('xlsx').sheetRibbon(sheetHost, sheets(), () => sheetTarget, selectedDrawing, obj(obj(snapshot.workbook).calculation),
        list(obj(snapshot.workbook).namedStyles), obj(obj(snapshot.workbook).theme), {...obj(obj(snapshot.workbook).protection),
          final:list(obj(obj(snapshot.workbook).documentProperties).custom).some(c=>c.name==='_MarkAsFinal'&&c.value===true)},
        () => list(obj(snapshot.workbook).definedNameEntries), () => obj(snapshot.workbook).dateSystem === '1904' ? '1904' : '1900',
        sheetActions.audit.run, sheetActions.audit.traces.length > 0, editSheetNumberFormat, editSheetCellFormat, (anchor, selection,quick) => {
          if(quick==='circle'||quick==='clearCircles'){
            sheetView?.circleInvalid(selection.sheet,quick==='circle');
            return;
          }
          const sheet = sheets().find(entry => entry.id === selection.sheet);
          const rule = list(sheet?.dataValidations).find(item => Array.isArray(item.ranges) && item.ranges.some(range => {
            const area = sheetRange(String(range));
            return area && selection.row >= area.start.row && selection.row <= area.end.row
              && selection.column >= area.start.column && selection.column <= area.end.column;
          }));
          editorUI.get('xlsx').openSheetDataValidation(app, anchor, selection.sheet, selection.range, rule as SheetValidationRule | undefined, command => tools.dispatch(command),
            change=>sheetView?.pickLocalRange(change),quick,list(sheet?.dataValidations) as unknown as SheetValidationRule[],
            selection.cell,async fields=>(await get({view:'validationOptions',sheet:selection.sheet,cell:selection.cell,...fields},request?.signal)).content,
            obj(snapshot.workbook).dateSystem==='1904'?'1904':'1900');
        }, (anchor, selection) => {
          const sheet = sheets().find(entry => entry.id === selection.sheet);
          const rules = list(sheet?.conditionalFormattingRules) as unknown as SheetConditionalRule[];
          editorUI.get('xlsx').openSheetConditionalFormatting(app, anchor, selection.sheet, selection.range, rules, command => tools.dispatch(command),
            rule => sheetView?.previewConditional(selection.sheet, rule),
            async()=> (await get({view:'conditional-scale',sheet:selection.sheet,range:selection.range},request?.signal)).content);
        }, (tool, anchor, selection) => {
          const read = async (fields: Fields, signal: AbortSignal) => {
            await pendingMutation;
            return (await get(fields, signal)).content;
          };
          const apply = (command: Fields) => tools.dispatch(command);
          const locate = (cell: string, end?:string) => { sheetView?.locate(selection.sheet, cell, end, end!==undefined); };
          if (tool==='appendSheets'||tool==='compareRanges') {
            const book=document?.id;
            const stale=()=>new Error(local(['工作簿已更改，请重新预览。','The workbook changed. Preview it again.']));
            editorUI.get('xlsx').openRecordTools(app,tool==='compareRanges',sheets(),selection,change=>sheetView?.pickLocalRange(change),async(criteria,signal)=>{
              await pendingMutation;
              const revision=document?.revision;
              const snapshot=await read(criteria,signal);
              if(book!==document?.id||revision!==document?.revision)throw stale();
              return {...snapshot,revision};
            },async plan=>{
              if(document?.id!==book||document?.revision!==plan.revision||document?.mode!=='edit')throw stale();
              await apply({kind:'document.batch',commands:plan.commands});
            },(sheet,ref)=>{if(book===document?.id)sheetView?.locate(sheet,ref)});
          } else if (tool === 'splitWorksheet') {
            editorUI.get('xlsx').openSheetWorkbookSplit(app,anchor,selection,scope,async()=>{
              commitInput();
              await pendingMutation;
              if(document?.id!==scope.id||document.mode!=='edit')throw new Error(local(['工作簿不可编辑','The workbook cannot be edited.']));
              return document.revision;
            },async commands=>applyCommand({command:{kind:'document.batch',commands}}));
          }
          else if (tool === 'whatIfScenario' || tool === 'whatIfTable' || tool === 'whatIfSeek') {
            const revision=()=>document?.id===scope.id&&document.mode==='edit'?document.revision:undefined;
            const guard=(version:number|undefined)=>{
              if(version===undefined||revision()!==version)
                throw new Error(local(['工作簿已更改，请重新预览。','Workbook changed. Preview again.']));
            };
            editorUI.get('xlsx').openSheetWhatIf(app,anchor,tool,selection,read,apply,{
              pick:change=>sheetView?.pickLocalRange(change),
              preview:async(fields,signal)=>{
                await pendingMutation;
                const version=revision();
                const result=await read(fields,signal);
                guard(version);
                return {version:version!,result:obj(result)};
              },
              submit:async(command,version)=>{
                await pendingMutation;
                guard(version);
                await apply(command);
              }
            });
          }
          else if (tool === 'solver') editorUI.get('xlsx').openSheetSolver(app,anchor,selection,async (criteria,signal)=>{
            commitInput();
            await pendingMutation;
            signal.throwIfAborted();
            const current=document;
            const projection=await get({view:'solver',sheetId:selection.sheet,...criteria},signal);
            if (!current || document?.id!==current.id || document.revision!==current.revision || projection.document.revision!==current.revision) throw new Error(local(
              ['工作簿已更改，请重新求解。','The workbook changed. Run Solver again.']));
            return {...projection.content,id:current.id,revision:current.revision} as SheetSolverPlan;
          },async plan=>{
            commitInput();
            await pendingMutation;
            if (document?.id!==plan.id || document.revision!==plan.revision || document.mode!=='edit') throw new Error(local(
              ['工作簿已更改，请重新求解。','The workbook changed. Run Solver again.']));
            await applyCommand({command:{kind:'document.batch',commands:plan.commands}});
            return document.revision!==plan.revision;
          });
          else if (tool === 'spelling') checkSheetSpelling(anchor,selection);
          else if (tool === 'formulaSteps') editorUI.get('xlsx').openSheetFormulaSteps(app,anchor,selection,read);
          else if (tool === 'freezeFormula') editorUI.get('xlsx').openSheetFormulaFreeze(app,anchor,selection.ranges ?? [selection.range],async signal=>{
            commitInput();
            await pendingMutation;
            const current=document;
            const {content}=await get({view:'selection-edit',operation:'freeze-formulas',sheet:selection.sheet,
              ranges:selection.ranges ?? [selection.range]},signal);
            if (!current || document?.revision!==current.revision || document.id!==current.id) throw new Error(local(
              ['工作簿已更改，请重新预览。','The workbook changed. Preview it again.']));
            return {id:current.id,revision:current.revision,skipped:number(content.skipped),
              values:list(content.values).map(value=>({cell:text(value.cell),value:number(value.value)})),commands:list(content.commands)};
          },async plan=>{
            if (document?.id!==plan.id || document.revision!==plan.revision || document.mode!=='edit') throw new Error(local(
              ['工作簿已更改，请重新预览。','The workbook changed. Preview it again.']));
            await applyCommand({command:{kind:'document.batch',commands:plan.commands}});
            return document.revision!==plan.revision;
          });
          else if (tool === 'formulaGroup') editorUI.get('xlsx').openSheetFormulaGroup(app,anchor,selection,read,apply);
          else if (tool === 'smartFill') sheetActions.smartFill(selection);
          else if (tool === 'records') editorUI.get('xlsx').openSheetRecordForm(app, anchor, selection.sheet, selection.range, read, apply, locate);
          else if (tool === 'pivotFields' || tool==='pivotDock' || tool==='pivotDesign') {
            const mount=()=>{
              const wrapper=documentRoot.querySelector<HTMLElement>('.worksheet');
              editorUI.get('xlsx').openSheetPivotFields(app,anchor,selection,read,apply,tool==='pivotFields'||!wrapper?undefined:{
                wrapper,design:tool==='pivotDesign',current:()=>sheetTarget,
                again:()=>{if(sheetTarget?.sheet===selection.sheet)mount()},
              });
            };
            mount();
          }
          else if (tool === 'pivotFieldFilter') editorUI.get('xlsx').openSheetPivotFieldFilter(app,anchor,selection,read,apply);
          else if (tool === 'pivotSlicer') editorUI.get('xlsx').openPivotSlicerInsertion(app,anchor,selection,read,apply);
          else if (tool === 'pivotDetails') editorUI.get('xlsx').openSheetPivotDetails(app, anchor, selection, read, (sheet, cell) => {
            sheetView?.locate(sheet, cell);
          });
          else if(tool==='tablePivot'){
            const table=list(sheets().find(s=>s.id===selection.sheet)?.tables).find(item=>{
              const bounds=sheetRange(text(item.range));
              return bounds&&selection.row>=bounds.start.row&&selection.row<=bounds.end.row
                &&selection.column>=bounds.start.column&&selection.column<=bounds.end.column;
            });
            if(!table)return;
            const sources=sheets().map(s=>({id:text(s.id),name:text(s.name)}));
            const book=document?.id,revision=document?.revision;
            editorUI.get('xlsx').openTableRecommendations(app,documentRoot,{sourceTableId:text(table.id),sourceSheetId:selection.sheet,range:selection.range},
              sources.map(s=>s.name),read,async(command,name)=>{
                await pendingMutation;
                if(disposed||document?.id!==book||document?.revision!==revision||document?.mode!=='edit')
                  throw Error(local(['工作簿已更改，请重新生成推荐。','Workbook changed. Reopen recommendations.']));
                await apply(command);
                const added=sheets().find(s=>s.name===name);
                if(added)sheetView?.locate(text(added.id),'A1');
              },()=>editorUI.get('xlsx').openSheetPivot(app,anchor,selection.sheet,selection.range,sources,read,apply,
                (sheet,cell)=>sheetView?.locate(sheet,cell)));
          }
          else if (tool === 'pivot' || tool === 'pivotChart') {
            const sources=sheets().map(item=>({id:text(item.id),name:text(item.name)}));
            const current=sheets().find(item=>item.id===selection.sheet);
            const table=!selection.range.includes(':')&&list(current?.tables).find(item=>{
              const area=sheetRange(text(item.range));
              return area&&item.headerRowCount===1&&selection.row>=area.start.row&&selection.row<=area.end.row
                &&selection.column>=area.start.column&&selection.column<=area.end.column;
            });
            const bounds=table&&sheetRange(text(table.range));
            const named=table&&bounds?{id:text(table.id),name:text(table.name),range:text(table.range).replace(/\d+$/u,
              String(bounds.end.row-Number(table.totalsRowCount??0)))}:undefined;
            const show=(range:string,source?:typeof named)=>{
              editorUI.get('xlsx').openSheetPivot(app,anchor,selection.sheet,range,sources,read,apply,(target,cell)=>{
                const id=target.startsWith('@new:')?sheets().find(s=>s.name===target.slice(5))?.id:target;
                if(id)sheetView?.locate(text(id),cell);
              },tool==='pivotChart',{table:source,consolidate:destination=>{
                editorUI.get('xlsx').openSheetAnalysisTool(app,anchor,'consolidate',selection.sheet,destination,sources,read,apply,locate,{
                  scope,editor:Boolean(tab.localFile),pick:change=>sheetView?.pickLocalRange(change,true),
                  revision:()=>!disposed&&document?.id===scope.id&&document.mode==='edit'?document.revision:undefined,
                  pivotSource:result=>show(result),
                });
              }});
            };
            show(named?.range??selection.range,named);
          } else if (tool === 'subtotal' || tool === 'consolidate' || tool === 'cleanup') {
            const sources = sheets().map(item => ({ id: text(item.id), name: text(item.name) }));
            editorUI.get('xlsx').openSheetAnalysisTool(app, anchor, tool, selection.sheet, selection.range, sources, read, apply, locate, {
              scope,editor:Boolean(tab.localFile),pick:change=>sheetView?.pickLocalRange(change,true),
              revision:()=>!disposed&&document?.id===scope.id&&document.mode==='edit'?document.revision:undefined,
            });
          } else editorUI.get('xlsx').openSheetDataTool(app, anchor, tool, selection.sheet, selection.range, read, apply, locate,change=>sheetView?.pickLocalRange(change));
        }, obj(snapshot.workbook).revisionHistory ? anchor => showSheetRevisionHistory(anchor.getBoundingClientRect()) : undefined,
          { open: showSheetAnnotations, available: hasSheetAnnotations() }, sheetActions.transform, sheetClipboard, sheetActions.fill,
          { mode: sheetActions.painter ? sheetActions.painter.persistent ? 'persistent' : 'once' : undefined,
            toggle: sheetActions.togglePainting },
          selectedDrawing?.kind === 'image' ? () => sheetView?.cropSelectedPicture() : undefined,sheetPalette(),{
            previewSort:range=>sheetView?.previewSort(range),
            sort:(command,undoRange)=>{
              const at=sheetView?.selectionAnchor();
              const area=undoRange&&sheetRange(undoRange);
              // The ribbon expands a single cell while planning. Undo focuses
              // that full block, while a filter-header sort retains the cell.
              const before=area&&at&&at.sheet===command.sheetId&&at.origin.row===at.extent.row&&at.origin.column===at.extent.column
                ? {...at,origin:area.start,extent:area.end,additional:[],visibleRange:undefined}:undefined;
              return applyCommand({command},undefined,undefined,at,undefined,before);
            },
            insert:(category,name)=>sheetView?.insertFunction(category,name),sum:fn=>sheetView?.autoSum(fn),names:anchor=>sheetView?.pickName(anchor),symbol:s=>sheetView?.insertSymbol(s),locate:(id,ref)=>sheetView?.locate(id,ref.split(':')[0]!,ref.split(':')[1]),pick:change=>sheetView?.pickLocalRange(change),
            pickSheet:change=>sheetView?.pickLocalRange(change,true),selectAreas:refs=>sheetView?.selectAreas(refs),
            drawingGrid:()=>sheetView?.drawingGrid(),
            goTo:()=>sheetSearch.special(),
            selectObjects:()=>sheetView?.selectObjects(),
            reviewVisibility:toggle=>sheetView?.reviewVisibility(toggle)??false,
            groupedSheets:()=>sheetView?.groupedSheets()??[],openSheetMenu:a=>sheetView?.openSheetMenu(a),
            viewMode:mode=>sheetView?.viewMode(mode),showLines:()=>sheetView?.showLines()??false,
            read:async fields=>(await get(fields,request?.signal)).content,
            pageHeadings:async fields=>(await get({...fields,view:'print-band-preview'},request?.signal)).content,pictureUrl},(toggle,extras)=>{toggleSheetFilter=toggle;sheetMenuExtras=extras})
      : document.format === 'pptx' ? slideMasterSelection ? editorUI.get('pptx').slideMasterRibbon(view, obj(snapshot.presentation),
        slideMasterSelection, switchSlideMaster, part => slideOutput.background(undefined, part), previewSlideTheme)
        : editorUI.get('pptx').slidesRibbon(view, obj(snapshot.presentation), { slide: current, shapes, shapeOrder: shapeIds, cellId: slideCell, cellEnd: slideCellEnd, sectionId: slideSection,
          chartElement: slideChartElement,
          textRange, placedText,
          textEditing: Boolean(slideEditor), editorParagraphs: slideEditor?.paragraphs(),
          insertionFormat: textRange?.start === textRange?.end ? slideEditor?.currentFormat() : undefined,
          selectedFormats: textRange && textRange.start < textRange.end ? slideEditor?.selectedFormats() : undefined,
          inheritedTextFormat: cell ? slideCellTextFormats.get(cell) : undefined },
          route => {
            if (preferPresenter && displayPicker && !displayPicker.disabled && displayPicker.isConnected) {
              const target=captureSlideOverlay(displayPicker);
              if (target) {
                app.act(()=>editorUI.get('pptx').selectSlideAudience(app,displayPicker!,audience=>presentSlides(route,
                  {audience,restoreFocus:target.restoreFocus}),target,displayPicker?.value));
                return;
              }
            }
            presentSlides(route);
          }, kind => {
            const presentation = obj(snapshot.presentation);
            const part = kind === 'notes' ? list(presentation.notesMasters)[0]
              : kind === 'handout' ? list(presentation.handoutMasters)[0] : obj(current.master);
            masterReturnTab = officeRibbon.activeTab() === 'design' ? 'design' : 'view';
            switchSlideMaster(text(part?.partPath));
          }, toggleSlideInspector,
          { copy: slideClipboard.copy, cut: slideClipboard.cut, paste: slideClipboard.paste, pasteOptions: slideClipboard.pasteOptions,
            text: Boolean(currentSlideInlineEditor() || slideCell), pages: Boolean(clipboardSlideThumbnail()),
            canCutPages: slidePageSelection.ids.size < list(obj(snapshot.presentation).slides).length, canPaste: !slideMasterSelection },
          { draw: startSlideDrawing, drawing: drawingTool, currentSlide,
            gridOptions: {
              grid: show('grid'), follow: followSlideGuides,
              update(grid, follow) {
                followSlideGuides = follow;
                if (show('grid') !== grid) toggle('grid');
                else syncRibbon();
              },
            },
            zoomTools: slideZoomTools, transitionTab: () => officeRibbon.activate('transition'),
            currentView() {
              const zoom = slideStatusTools.querySelector<HTMLInputElement>('.slide-zoom-slider');
              const percent = (size:number, total:number) => Math.round(10000 * size / total) / 100;
              return {
                ...(zoom ? {zoomPercent:zoom.valueAsNumber} : {}),
                paneLayout: {
                  verticalSplitter:navigation.hidden ? 'minimized' : 'restored',
                  horizontalSplitter:notes.hidden ? 'minimized' : 'restored',
                  ...(!navigation.hidden && workspace.clientWidth ? {left:percent(navigation.offsetWidth,workspace.clientWidth)} : {}),
                  ...(!notes.hidden && center.clientHeight ? {top:percent(documentRoot.offsetHeight,center.clientHeight)} : {}),
                },
              };
            },
            comments: {
              selection: slideCommentSelection, visible: showSlideComments, details: showSlideCommentDetails,
              toggleDetails: () => {showSlideCommentDetails=!showSlideCommentDetails;syncRibbon()},
              toggle: () => { showSlideComments = !showSlideComments; syncRibbon() },
              locate: (key, page, target) => {
                if (properties.hidden || slideInspector !== 'comments') toggleSlideInspector('comments');
                locateSlideComment(key, page, target, true);
                officeRibbon.activate('review');
              },
              create: anchor => {
                const slideId = text(current.id);
                const before = new Set(editorUI.get('pptx').slideComments(current, slide + 1).map(item => item.key));
                editorUI.get('pptx').composeSlideComment(app, anchor, slideId, { shapeId: shapes.length === 1 ? text(shapes[0]?.id) : undefined },
                  async command => {
                    await applyCommand({ command });
                    if (currentSlide().id !== slideId) return;
                    const added = editorUI.get('pptx').slideComments(currentSlide(), slide + 1).find(item => !before.has(item.key));
                    if (added) {
                      slideCommentSelection.active = added.key;
                      slideCommentSelection.author = '';
                      syncRibbon();
                    }
                  });
              },
            },
            tablePivot: tablePivot ?? slideCell,
            selectCells: (first, last) => setSlideSelection(shapeIds, currentSlideSurface(), first, last, undefined, tablePivot ?? slideCell),
            selectDiagramObjects: mode => {
              if (slideInspector === 'diagram' && show('properties')) toggleSlideInspector('diagram');
              configureSlideTool();
              slideDiagramSelection = undefined;
              const surface = currentSlideSurface();
              const ids = mode === 'pointer' ? shapeIds : list(currentSlide().elements)
                .filter(item => !item.inheritedFrom && !item.hidden && !obj(item.locks).noSelect
                  && (mode === 'all' || item.type === 'audio')).map(item => text(item.id));
              setSlideSelection(ids,surface);
              if (mode === 'pointer') surface?.querySelector<HTMLElement>('.office-active-object')?.focus({preventScroll:true});
            },
            diagramNodeId: slideDiagramSelection?.slideId === current.id && slideDiagramSelection?.shapeId === shapes[0]?.id
              ? slideDiagramSelection?.nodeId : undefined,
            chartScene: () => {
              const node = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(text(shapes[0]?.id)) + '"]');
              return node ? slideChartControls.get(node)?.entries() ?? [] : [];
            },
            selectChartElement: target => setSlideSelection([text(shapes[0]?.id)], currentSlideSurface(), undefined, undefined, target),
            trimMedia: (anchor, shape, save) => {
              const frame = presentationMedia.selectedFrame();
              editorUI.get('pptx').openSlideMediaTrim(tools, anchor, shape, signal => presentationMedia.preview(shape, signal),
                frame?.querySelector<HTMLMediaElement>('video,audio') ?? undefined, save);
            },
            linkVideo: file => presentationMedia.resources.link(file),
            playMedia: () => presentationMedia.selectedFrame()?.querySelector<HTMLButtonElement>('.office-slide-media-controls button, .office-slide-play')?.click(),
            stopAnimation: () => stopSlidePreview('animation'), focusCanvas: () => currentSlideSurface()?.focus({ preventScroll: true }),
            drawMotion:(type,shapeId)=>{
              const surface=currentSlideSurface();
              const node=surface?.querySelector<HTMLElement>('[data-slide-shape="'+CSS.escape(shapeId)+'"]');
              const slideId=currentSlide().id;
              const known=new Set(list(currentSlide().animations).map(effect=>effect.id));
              if(!node||!surface||!slideId)return;
              stopSlidePreview('animation');
              editorUI.get('pptx').drawSlideMotion(app,surface,node,type,request?.signal??viewEvents.signal,motionPath=>app.act(async()=>{
                if(!surface.isConnected||currentSlide().id!==slideId)return;
                await applyCommand({command:{kind:'presentation.addAnimation',slideId,shapeId,motionPath,
                  preset:'motion-path',durationMs:2000,trigger:'onClick'}});
                const effect=list(currentSlide().animations).find(item=>!known.has(item.id)&&item.targetShapeId===shapeId);
                if(effect)selectSlideAnimation(text(effect.id),shapeId);
              }));
            },
            activeAnimation: activeSlideAnimation, previewAnimation: effect => {
              if (!effect || effect.id == null) return;
              activeSlideAnimation = text(effect.id);
              syncRibbon();
              previewSlideAnimation(effect);
            },
            tableTool: slideTableTool?.tool.kind, startTableTool: startSlideTableTool,
            tablePen, updateTablePen: line => {
              tablePen = line;
              if (slideTableTool?.tool.kind === 'border') {
                stopSlideTableTool();
                startSlideTableTool({ kind: 'border', line });
              } else syncRibbon();
            },
            formatting: {
              valid: validFormatting, settled: scheduleRibbon,
              track: dismiss => { slideFormattingPopup = { dismiss, valid: validFormatting } },
              begin: field => {
                if (!sameFormattingObject()) return;
                formattingRange = slideTextRange;
                if (field) slideFormattingInput = { field, valid: validFormatting };
                paintSlideTextRange();
              },
              focus: () => {
                if (!validFormatting()) return;
                const editor = currentSlideInlineEditor(text(textShape?.id), slideCell);
                const surface = currentSlideSurface();
                const primary = shapeIds.at(-1);
                const selected = primary ? surface?.querySelector<HTMLElement>(
                  '[data-slide-shape="' + CSS.escape(primary) + '"]') : undefined;
                (editor?.root ?? activeSlideCell() ?? selected ?? surface)?.focus({ preventScroll: true });
                paintSlideTextRange();
              },
              preview: style => {
                undoFormatPreview?.();
                undoFormatPreview = undefined;
                if (!style || !validFormatting()) return;
                const editor = currentSlideInlineEditor(text(textShape?.id), slideCell);
                const range = formattingRange;
                if (editor) {
                  if (!range || range.end <= range.start) return;
                  editor.previewSelection(style, range);
                  undoFormatPreview = () => { editor.previewSelection(undefined, range); paintSlideTextRange() };
                } else {
                  const targets = slideCell ? [activeSlideCell()]
                    : shapes.map(shape => currentSlideSurface()?.querySelector<HTMLElement>(
                      '[data-slide-shape="' + CSS.escape(text(shape.id)) + '"]'));
                  const previews = targets.flatMap(node => {
                    const preview = node && slideTextPreviews.get(node);
                    return preview ? [preview] : [];
                  });
                  for (const preview of previews) preview.render(editorUI.get('pptx').formatSlideTextSelection(preview.paragraphs, style, range));
                  undoFormatPreview = () => {
                    for (const preview of previews) preview.render(preview.paragraphs);
                    paintSlideTextRange();
                  };
                }
                paintSlideTextRange();
              },
            },
            context: controls => { slideContext = controls },
            crop: startSelectedSlideCrop,
            formatObject: () => {
              closeSlideTools?.();
              if (slideInspector !== 'properties' || !show('properties')) toggleSlideInspector('properties');
            },
            editText: () => {
              const node = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(shapeIds[0] ?? '') + '"]');
              if (node) slideTextEditors.get(node)?.();
            },
            brush: (kind, continuous, style, textOnly) => app.act(() => startSlideBrush(kind, continuous, style, textOnly)),
            activeBrush: slideBrush?.kind, continuousBrush: slideBrush?.continuous,
            editPath: () => {
              const id = text(shapes[0]?.id);
              setSlidePathTarget(slidePathTarget?.slideId === current.id && slidePathTarget?.shapeId === id ? undefined : id);
              syncRibbon();
            },
            fitAfterEdit:shapes.length===1 && !slideMasterSelection ? {
              selected:reviewingFit(current.id,shapes[0]?.id),
              toggle:()=>{
                if(!document)return;
                reviewSlideFit=reviewingFit(current.id,shapes[0]?.id)?undefined:
                  {slideId:text(current.id),shapeId:text(shapes[0]?.id),revision:document.revision};
                syncRibbon();
              },
            }:undefined,
            inkSettings: anchor => {
              const highlighter = drawingTool?.kind === 'inkHighlighter';
              const surface = currentSlideSurface();
              if (surface) slideInkLayers.get(surface)?.cancel();
              editorUI.get('pptx').openSlideInkBrush(app, anchor, highlighter ? slideInkHighlighter : slideInkPen, brush => {
                if (highlighter) slideInkHighlighter = brush;
                else slideInkPen = brush;
              });
            },
            editingPath: slidePathTarget?.slideId === current.id && slidePathTarget?.shapeId === shapes[0]?.id,
            mergeShapes: previewSlideShapeMerge,
            previewTransition: previewSlideTransition, stopTransition: () => stopSlidePreview('transition'),
            selectedPages: () => [...slidePageSelection.ids],
            previewBackground: previewSlideBackground,
            previewEffect: candidate => {
              const surface = currentSlideSurface(), item = currentSlide(), id = text(candidate.id);
              if (!surface || !id || shapeIds.length!==1 || id!==shapeIds[0]) return;
              const origin = surface.querySelector<HTMLElement>('[data-slide-shape="'+CSS.escape(id)+'"]');
              if (!origin?.parentElement) return;
              const replace = (members:Fields[]):Fields[] => members.map(member=>member.id===id?candidate:
                member.children?{...member,children:replace(list(member.children))}:member);
              const owners = list(item.elements).filter(owner=>owner.id===id || owner.children &&
                editorUI.get('pptx').slideTargets(list(owner.children)).some(({shape})=>shape.id===id));
              if (!owners.length) return;
              const page = slideSurface(obj(snapshot.presentation),{...item,elements:replace(owners)},'transition');
              const overlay = page.querySelector<HTMLElement>('[data-slide-text-object="slide:'+CSS.escape(id)+'"]');
              if (!overlay) return;
              overlay.removeAttribute('data-slide-text-object');
              overlay.dataset.slideEffectPreview=id;
              overlay.inert=true;
              overlay.setAttribute('aria-hidden','true');
              const opacity=origin.style.opacity;
              origin.style.opacity='0';
              origin.after(overlay);
              return ()=>{overlay.remove();origin.style.opacity=opacity};
            },
            previewObjectColor: previewSlideObjectColor,
            pickSlideColor: async () => {
              const surface = currentSlideSurface(), revision = document?.revision, ids = [...shapeIds];
              if (!surface || !request || !document) return;
              const page = currentSlide();
              const paint = await editorUI.get('pptx').pickSlidePixel(app, surface, () => slideOutput.raster(obj(snapshot.presentation),page), request.signal);
              if (currentSlideSurface() === surface && currentSlide().id === page.id && document?.revision === revision
                && ids.length === shapeIds.length && ids.every((id,index) => id===shapeIds[index])) return paint;
            },
            inheritanceVisible: documentRoot.hasAttribute('data-slide-inheritance-open'),
            toggleInheritance: () => {
              documentRoot.toggleAttribute('data-slide-inheritance-open');
              syncRibbon();
            },
            openCompanion: showSlideCompanion, openSorter: showSlideSorter, importFromFile: importSlidesFromFile,
            foldSections: (ids, hide) => {
              for (const id of ids) slideNavigationView?.setCollapsed(id, hide);
              if (!hide) slideNavigationView?.sync(text(currentSlide().id), false);
            },
            inspectTiming: () => editorUI.get('pptx').openSlideTimingInspection(app, scope, text(current.id), viewEvents.signal),
            preferPresenter,displayPicker: displayPicker ??= editorUI.get('pptx').slideDisplayPicker(app, viewEvents.signal),
            countdown: () => editorUI.get('pptx').openSlideCountdown(app, viewEvents.signal, () => {
              if (document?.format === 'pptx' && !ribbon.hidden) presentSlides('current');
            }),
            previewTheme: previewSlideTheme, chooseDesign: anchor => openSlideSource(anchor, 'design'),
            readMode: () => {
              if (switchingMode || mode.disabled) return;
              returnFromSlideReading = true;
              mode.click();
            },
            arrangeViews: mode => {
              showSlideCompanion();
              slideCompanion?.arrange(mode);
            },
            presentOnDisplay: anchor => {
              const target = captureSlideOverlay(anchor);
              if (target) app.act(() => editorUI.get('pptx').selectSlideAudience(app, anchor, audience => presentSlides('beginning',
                { audience, restoreFocus: target.restoreFocus }), target, displayPicker?.value));
            },
            chartData: editSlideChartData,
            chartTool: showSlideChartTool,
            overlayFocus: anchor => {
              const target = captureSlideOverlay(anchor);
              return target && (() => requestAnimationFrame(() => target.restoreFocus(true, true)));
            },
            propertiesOpen: show('properties') && slideInspector === 'properties',
            record: mode => editorUI.get('pptx').openSlideRecording(app, mode, viewEvents.signal, () => {
              presentSlides('current', { recording: true });
              return slidePlayer?.active;
            }, downloadFile),
            protectPresentationCopy, comparePresentation: anchor => openSlideSource(anchor, 'comparison'),
            rehearse: onlyThisPage => presentSlides(onlyThisPage ? [text(currentSlide().id)] : 'beginning', { rehearsal: true }),
            keepInk: keepSlideInk, toggleKeepInk: () => { keepSlideInk = !keepSlideInk; syncRibbon() },
            exportObject: slideOutput.object, exportSource: exportSlidePictureSource, exportBackground: slideOutput.background, prepareSvgPaint: prepareSlideSvgPaint,
            exportModel: model => downloadDocumentResource(text(model.resourceId),
              safeFilename(text(model.partPath).split('/').at(-1) ?? '', 'model.glb')),
            capture: openSlideScreenshot, recognizePicture: recognizeSlidePicture,
            insertQr: planSlideQr,
            copyReadingOrder: copySlideReadingOrder, spellPage: checkCurrentSlideSpelling, translateSelection: translateSlideSelection,
            editNotesPage: editSlideNotesPage, exportSlide: slideOutput.page, exportPageImages: slideOutput.images, publishPresentation: slideOutput.publish, exportNotes: slideOutput.notes,
            replaceText: slideSearch.replace,
            findNext: anchor => {
              const query = find.value.trim();
              if (query) app.act(() => slideSearch.next(query));
              else searchForm(anchor);
            },
            exportVideo: slideOutput.video,
            compressPictures: (slideId, ids, bySize) => {
              const revision = document?.revision;
              const signal = request?.signal;
              if (!signal || document?.mode !== 'edit') return;
              editorUI.get('pptx').openSlidePictureCompression(app, list(obj(snapshot.presentation).slides), slideId, ids, signal,
                resource => app.api('document.resource', { ...scope, resource, revision }, signal), async commands => {
                  const state = await app.api<View>('document.status', scope, signal);
                  if (revision !== state.revision || revision !== document?.revision || state.mode !== 'edit') {
                    throw new Error(local(['文稿已变化，请重新打开压缩窗口', 'Document changed. Reopen the compression dialog.']));
                  }
                  await applyCommand({ command: { kind: 'document.batch', commands } });
                }, async files => {
                  const state = await app.api<View>('document.status', scope, signal);
                  signal.throwIfAborted();
                  if (document?.revision !== revision || state.revision !== revision) {
                    throw new Error(local(['文稿已变化，请重新打开压缩窗口', 'Document changed. Reopen the compression dialog.']));
                  }
                  const only = Object.keys(files);
                  if (only.length === 1) {
                    const name = only[0]!;
                    downloadFile(new Blob([new Uint8Array(files[name]!)], {
                      type: /\.png$/iu.test(name) ? 'image/png' : 'image/jpeg',
                    }), name);
                  } else downloadFile(new Blob([new Uint8Array(officeArchive(files))], {
                    type: 'application/zip',
                  }), 'compressed-pictures.zip');
                }, bySize);
            },
            layoutPictures: layoutSlidePictures, adjustPictures: adjustSlidePictures, removePictureBackground: removeSlidePictureBackground, exportPictureSelection: exportSlidePictureSelection })
      : editorUI.get('pdf').pdfRibbon(view, snapshot, pdfTarget, pdfOutput.exportData, pdfReader?.annotations(pdf), pdfReader?.openView, {
        draw: pdfReader && obj(snapshot.pdfAccess).annotate!==false ? (mode,finish,selection,calibration)=>app.act(async()=>{
          await pdfReader?.commitTextEdit();
          await pendingMutation;
          pdfReader?.drawAnnotation(mode,finish,selection,undefined,undefined,undefined,undefined,calibration);
        }) : undefined,
        placeText: pdfReader && (() => app.act(() => pdfReader?.beginTextPlacement())),
        cropPage: pdfReader && obj(snapshot.pdfAccess).assemble !== false ? () => app.act(() => pdfReader?.beginPageCrop(selectedPdfPages(),
          edits => applyCommand({ edit:edits.length===1 ? edits[0] : { operation:'batch', edits } }))) : undefined,
        markupText: pdfReader && obj(snapshot.pdfAccess).annotate !== false ? startPdfMarkup : undefined,
        continuous:repeatPdfComments,
        setContinuous:setPdfRepeat,
        repeatAction:repeatPdfAction,
        markupMode: pdfReader?.markupMode,
        drawingMode:pdfReader?.drawingMode,
        drawingPlacement:pdfReader?.drawingPlacement,
        preserveTextSelection: () => {
          const owner=document?.id, page=pdfTarget.page;
          const release=pdfReader?.holdNativeTextSelection();
          if (!release) return;
          documentRoot.focus({preventScroll:true});
          return () => {
            release();
            queueMicrotask(() => {
              if (document?.id===owner && pdf===page && host.isConnected) pdfReader?.restoreNativeTextSelection(true);
            });
          };
        },
        previewTextFormat:async(edit,cancel)=>{
          if (!edit) {pdfReader?.showTextFormatPreview();return}
          const page=number(edit.pageNumber ?? list(edit.edits)[0]?.pageNumber);
          const owner=document;
          const reader=pdfReader;
          if (!page || !owner || !reader) return;
          const result=await get({view:'text-format-preview',edit:{...edit,pageNumber:page}},cancel);
          cancel?.throwIfAborted();
          if (reader===pdfReader && owner.revision===document?.revision && owner.revision===result.document.revision) {
            reader.showTextFormatPreview(page,text(result.content.image));
          }
        },
        previewReplacementFont:measurePdfReplacement,
        placeField: pdfReader && obj(snapshot.pdfAccess).form !== false ? (label,setup)=>app.act(async()=>{
          await pdfReader?.commitTextEdit();
          await pendingMutation;
          pdfFilling=false;
          pdfReader?.refreshTool();
          pdfReader?.beginPagePlacement('widget-area',label,setup);
        }) : undefined,
        deletePage: obj(snapshot.pdfAccess).assemble!==false && snapshot.pdfLegacyPageReorderOnly!==true
          ? (anchor,page)=>confirmPdfPageDeletion(anchor,[page]) : undefined,
        duplicatePage:page=>applyCommand({edit:{operation:'duplicatePage',pageNumber:page,position:page+1}},page+1),
        runCommand:officeRibbon.runCommand,
        organizePages:()=>app.act(async()=>{
          await pdfReader?.commitTextEdit();
          await pendingMutation;
          openPdfGrid();
        }),
        selectedPages:()=>pdfOrganizing?selectedPdfPages():[],
        pageSample:(page,signal)=>pdfReader?.pageSample(page,signal),
        reversePages:obj(snapshot.pdfAccess).assemble!==false ? reversePdfPages : undefined,
        previewPageImport:sources=>{
          const signal=request?.signal, owner=document;
          if (!signal || !owner) return;
          const check=(current:View)=>{
            if (signal.aborted || current.id!==owner.id || document?.id!==owner.id || current.revision!==owner.revision
              || document.revision!==owner.revision || document.mode!=='edit') {
              throw new Error(local(['PDF 已修改，请重新预览插页。','The PDF changed. Preview the page insertion again.']));
            }
          };
          editorUI.get('pdf').showPdfPageImportPreview(app,owner.name,signal,async(offset,cancel)=>{
            const result=await get({view:'page-import-preview',sources,offset},cancel);
            check(result.document);
            return result.content as PdfPageImportPreview;
          },async position=>{
            await pendingMutation;
            check(await app.api<View>('document.status',scope,signal));
            const edits=sources.map(source=>source.edit);
            await applyCommand({edit:edits.length===1 ? edits[0] : {operation:'batch',edits}},position);
          },position=>{
            if(sources[0]?.edit.replacePage)return local(['只替换原页 ','Replace only '])+pdfPageCaption(position);
            const before=position>1 ? local(['原页 ','Page '])+pdfPageCaption(position-1)+local([' 之后',' after']) : '';
            const after=position<=number(snapshot.pageCount) ? local(['原页 ','Page '])+pdfPageCaption(position)+local([' 之前',' before']) : '';
            return (sources.length>1?local(['合并为连续多页','Append separate pages']):local(['插入点','Insertion point']))+' · '+[before,after].filter(Boolean).join(' / ');
          });
        },
        pageViewRotation:()=>pdfReader?.location().rotation ?? 0,
        importFormData:obj(snapshot.pdfAccess).form!==false ? async (file,retry)=>{
          const signal=request?.signal, owner=document;
          if (!signal || !owner) return;
          const previous=await get({view:'form-data-import-preview',dataBase64:file.base64},signal);
          signal.throwIfAborted();
          if (document?.id!==owner.id || previous.document.id!==owner.id || previous.document.revision!==owner.revision
            || document.revision!==owner.revision || document.mode!=='edit') {
            throw new Error(local(['表单已修改，请重新预览导入。','The form changed. Preview the import again.']));
          }
          editorUI.get('pdf').showPdfFormImport(app,file.name,previous.content as PdfFormImportPreview,signal,async fieldNames=>{
            await pendingMutation;
            if (document?.id!==previous.document.id || document.revision!==previous.document.revision || signal.aborted) {
              throw new Error(local(['表单已修改，请重新预览导入。','The form changed. Preview the import again.']));
            }
            const selected=await get({view:'form-data-import-preview',dataBase64:file.base64,fieldNames},signal);
            if (document?.id!==selected.document.id || document.revision!==previous.document.revision
              || selected.document.revision!==previous.document.revision || !selected.content.ready)
              throw new Error(text(selected.content.error)||local(['请重新核对选定的表单字段。','Review the selected fields again.']));
            await applyCommand({edit:{operation:'importFormData',dataBase64:file.base64,fieldNames}});
          },retry);
        } : undefined,
        flattenFormCopy:obj(snapshot.metadata).encrypted!==true && obj(snapshot.pdfAccess).form!==false ? async (fieldIds,pageNumber,includeLinkBorder)=>{
          const signal=request?.signal;
          const before=document;
          if (!signal || !before) return;
          await pdfReader?.commitTextEdit();
          await pendingMutation;
          signal.throwIfAborted();
          const result=await get(pageNumber===undefined ? {view:'form-fields-copy',fieldIds}
            : {view:'annotation-flatten-copy',pageNumber,annotationIds:fieldIds,includeLinkBorder},signal);
          if (before.id!==result.document.id || before.revision!==result.document.revision) {
            throw new Error(local(['表单已修改，请重新选择扁平化范围。','The form changed. Choose the flattening scope again.']));
          }
          const data=decodeBase64(text(result.content.base64));
          const filename=safeFilename(before.name.replace(/\.pdf$/iu,''),'document')+'-flattened.pdf';
          downloadFile(new Blob([data],{type:'application/pdf'}),filename);
        } : undefined,
        linkToolActive:pdfLinkEditing,filling:pdfFilling,
        linkTool:pdfReader && obj(snapshot.pdfAccess).annotate!==false ? ()=>app.act(async()=>{
          await pdfReader?.commitTextEdit();
          await pendingMutation;
          setPdfLinkEditing(!pdfLinkEditing);
        }) : undefined,
        placeLink:pdfReader && obj(snapshot.pdfAccess).annotate!==false ? setup=>app.act(async()=>{
          await pdfReader?.commitTextEdit();
          await pendingMutation;
          setPdfLinkEditing(true);
          pdfReader?.beginPagePlacement('link-area',['新链接','New link'],setup);
        }) : undefined,
        placeAnnotation:pdfReader && obj(snapshot.pdfAccess).annotate!==false ? (area,label,setup,preview,shape)=>app.act(async()=>{
          await pdfReader?.commitTextEdit();
          await pendingMutation;
          pdfReader?.beginPagePlacement(area==='caret'?'caret-point':area?'annotation-area':'annotation-point',label,setup,preview,shape);
        }) : undefined,
        placeFreeText:pdfReader && obj(snapshot.pdfAccess).annotate!==false ? ()=>app.act(async()=>{
          await pdfReader?.commitTextEdit();
          await pendingMutation;
          pdfReader?.beginPagePlacement('annotation-area',['文本框批注','Text box annotation'],placement=>pdfReader?.openNewFreeText(placement));
        }) : undefined,
        placeImage:pdfReader && obj(snapshot.pdfAccess).modify!==false ? file=>placePdfImage(file) : undefined,
        holdRibbonMenu:()=>{
          // Loading the first projected page can finish while the user is choosing
          // an appearance. Keep its menu anchor until dismissal, then paint once.
          const hold=pdfRibbonMenu={reader:pdfReader,refresh:false};
          return ()=>{
            if (pdfRibbonMenu!==hold) return;
            pdfRibbonMenu=undefined;
            if (hold.refresh && !disposed && pdfReader===hold.reader) scheduleRibbon();
          };
        },
        placeSignatureAppearance:pdfReader && obj(snapshot.pdfAccess).modify!==false ? async appearance=>{
          if (typeof appearance!=='string') return placePdfImage(appearance,true);
          const signal=request?.signal;
          if (signal) editorUI.get('pdf').showPdfSignatureAppearance(app,appearance,signal,file=>placePdfImage(file,true));
        } : undefined,
        replaceImage:pdfReader && obj(snapshot.pdfAccess).modify!==false ? replacePdfImage : undefined,
        vectorEdit:pdfReader && obj(snapshot.pdfAccess).modify!==false ? {...pdfReader.vectorEdit(),toggle:()=>
          pdfReader?.toggleVectorEdit((pageNumber,target,points)=>applyCommand({edit:{operation:'setVectorVertices',pageNumber,target,points}}))} : undefined,
        cropImage:pdfReader && obj(snapshot.pdfAccess).modify!==false ? cropPdfImage : undefined,
        eraseInkPath:pdfReader && obj(snapshot.pdfAccess).annotate!==false ? strategy=>pdfReader?.startInkEraser(strategy,edits=>
          app.act(()=>applyCommand({edit:edits.length===1?edits[0]:{operation:'batch',edits}}))) : undefined,
        pasteImage:pdfReader && obj(snapshot.pdfAccess).modify!==false && typeof navigator.clipboard?.read==='function'
          ? pastePdfImage : undefined,
        addPlacedAnnotation:addPlacedPdfAnnotation,
        previewDecoration: request && {
          signal:request.signal,
          async inspect(edit,page,signal) {
            const revision=document?.revision;
            const result=await get({view:edit.operation==='setPageLabelRange'?'page-label-draft':'page-decoration-draft',page,edit},signal);
            signal.throwIfAborted();
            if (result.document.revision!==revision || document?.revision!==revision) {
              throw new Error(local(['PDF 已变化，请重新预览装饰。','The PDF changed. Preview the decoration again.']));
            }
            return edit.operation==='setPageLabelRange' ? {...result.content,revision} : result.content;
          },
          async commitLabels(edit,revision,signal) {
            const live = await app.api<View>('document.status',scope,signal);
            signal.throwIfAborted();
            if (live.revision!==revision || document?.revision!==revision || document.mode!=='edit') {
              throw new Error(local(['PDF 已修改，请重新预览页标签。','The PDF changed. Preview the page labels again.']));
            }
            // applyCommand captures this revision synchronously. The session checks it again at dispatch.
            await applyCommand({edit});
          },
        },
        textBlockActions:(pdfTarget.textBlocks?.length ?? 0)>1 ? {
          style: (selection,style)=>editPdfTextBlocks(selection,style),
          remove:confirmPdfBlockDelete,
        } : undefined,
        openObjects:pdfReader && (()=>{
          showPdfInspector(false);
          pdfObjectsVisible=true;
          renderInspector();
        }),
        translateSelection: pdfTarget.selectedText ? translatePdfSelection : undefined,
        cutSelection: pdfNativeTextSelection() ? () => app.act(async()=>{
          const selection=pdfNativeTextSelection();
          const revision=document?.revision;
          if (!selection) return;
          await navigator.clipboard.writeText(selection.selected);
          if (document?.revision===revision) await applyCommand({edit:replacePdfClipboard(selection,'')});
        }) : undefined,
        pasteText: () => app.act(async()=>{
          const revision=document?.revision;
          const plain=await navigator.clipboard.readText();
          if (document?.revision===revision) await pastePdfClipboard(plain,pdfNativeTextSelection(),true);
        }),
        findReplace:pdfFind.replace,
        textBrush:pdfTextBrush?.revision===document.revision ? pdfTextBrush?.style : undefined,
        brushSource:brushLabel(),
        cancelBrush:stopPdfBrush,
        copyTextStyle:async(target,continuous)=>{
          const sourceText=text(pdfTarget.text?.text).slice(number(target.start),number(target.end)).trim().slice(0,32);
          const revision=document?.revision;
          const {content,document:source}=await get({view:'text-style-source',command:target},request?.signal);
          if (document?.mode!=='edit' || source.revision!==revision || document.revision!==revision) return;
          pdfTextBrush={revision:source.revision,style:content,...(continuous?{label:sourceText || text(content.family) || 'PDF'}:{})};
          syncRibbon();
        },
        reflowTextBlock:(target,initial)=>editorUI.get('pdf').showPdfTextBlockLayout(tools,target,initial,viewEvents.signal,
          async(command,signal)=>{
            const {content,document:source}=await get({view:'text-block-layout',edit:command},signal);
            return {plan:content,revision:source.revision};
          },async(command,revision)=>{
            if (document?.mode!=='edit' || document.revision!==revision) {
              throw new Error(local(['PDF 已变动，请重新预览排版','The PDF changed. Preview the layout again.']));
            }
            await applyCommand({edit:command});
          }),
        openMedia: () => openPdfSpecialAnnotations(),
        generateContents: generatePdfContents,
        batchOutput:purpose=> {
          if(!document || !request) return;
          const total=number(snapshot.pageCount);
          editorUI.get('pdf').showPdfBatchOutput(app,scope,document,selectedPdfPages().join(',') || (total<=(purpose==='ocr'?200:80) ? '1–'+total : String(pdf)),
            Boolean(tab.localFile),request.signal,purpose);
        },
        previewOffice: obj(snapshot.pdfAccess).copy===false ? undefined : previewPdfOffice,
        readThumbnail: obj(snapshot.pdfAccess).copy===false ? undefined : async (page,signal) =>
          (await get({view:'page-thumbnail',page},signal)).content,
        readAlternatePresentation: obj(snapshot.pdfAccess).copy===false ? undefined : async (id,signal) =>
          (await get({view:'alternate-presentation-preview',id},signal)).content,
        inspectProfile: () => {
          const signal = request?.signal;
          if (!signal || signal.aborted) return;
          editorUI.get('pdf').showPdfProfileInspection(app, list(snapshot.profileDeclarations), signal, async (profile, cancel) =>
            (await get({ view:'profile-inspection', profile },cancel)).content);
        },
        outputProof: list(snapshot.outputIntents).some(editorUI.get('pdf').pdfProofableOutputIntent) ? () => app.act(async () => {
          const signal = request?.signal;
          if (!signal || signal.aborted) return;
          const {content}=await get({view:'output-proof-options'},signal);
          signal.throwIfAborted();
          editorUI.get('pdf').showPdfOutputProof(app,list(snapshot.outputIntents),pdf,number(snapshot.pageCount),signal,content.available===true,
            async (outputIntent,page,overprint,cancel,colorant)=>(await get({view:'output-proof',outputIntent,page,overprint,colorant},cancel)).content);
        }) : undefined,
        processScreenProof: hasPdfProcessScreen() ? openPdfProcessScreen : undefined,
        cleanCopy: pdfOutput.cleanCopy,
        resourceCleanup: async () => {
          const signal=request?.signal;
          if (!signal) return;
          const {document:source,content:plan}=await get({view:'resource-cleanup-options'},signal);
          signal.throwIfAborted();
          const filename=safeFilename(source.name.replace(/\.pdf$/iu,''),'document')+'-resource-clean.pdf';
          editorUI.get('pdf').showPdfResourceCleanup(app,plan as {removals:{category:string;name:string;pages:number[]}[];skipped:number},signal,async cancel=>{
            const {document:current,content}=await get({view:'resource-cleanup-copy'},cancel);
            cancel.throwIfAborted();
            if (source.revision!==current.revision) throw new Error(local(['请重新检查 PDF 的资源清理范围', 'Review the PDF resource cleanup again']));
            const data=decodeBase64(text(content.base64));
            downloadFile(new Blob([data],{type:'application/pdf'}),filename);
          },filename);
        },
        conformanceCopy: async () => {
          const signal=request?.signal;
          if(!signal) return;
          const {document:source,content:options}=await get({view:'conformance-copy-options'},signal);
          signal.throwIfAborted();
          editorUI.get('pdf').showPdfConformanceCopy(app,options,source,signal,async (profile,cancel)=>{
            const {document:current,content}=await get({view:'conformance-copy',profile},cancel);
            if(current.revision!==source.revision) throw new Error(local(['PDF 已修改，请重新验证。','The PDF changed. Validate again.']));
            return content;
          },(profile,base64)=>{
            const data=decodeBase64(base64);
            const filename=safeFilename(source.name.replace(/\.pdf$/iu,''),'document')+'-PDF-A-'+profile+'.pdf';
            downloadFile(new Blob([data],{type:'application/pdf'}),filename);
          });
        },
        fastWebCopy: async () => {
          const signal=request?.signal;
          if (!signal) return;
          const {document:source,content:options}=await get({view:'fast-web-options'},signal);
          signal.throwIfAborted();
          const filename=safeFilename(source.name.replace(/\.pdf$/iu,''),'document')+'-web.pdf';
          editorUI.get('pdf').showPdfFastWebCopy(app,options as {available:boolean;version?:string},signal,async cancel=>{
            const {content}=await get({view:'fast-web-copy'},cancel);
            cancel.throwIfAborted();
            const data=decodeBase64(text(content.base64));
            downloadFile(new Blob([data],{type:'application/pdf'}),filename);
          });
        },
        previewRedaction: async (page, annotationId) => {
          const signal = request?.signal;
          if (!signal) return;
          const result = await get({ view: 'redaction-preview', page, annotationId }, signal);
          signal.throwIfAborted();
          editorUI.get('pdf').showPdfRedactionPreview(app, result.content as { before: string; preview: string; page: number }, signal);
        },
        applyRedaction: async (page, annotationId) => {
          const signal = request?.signal;
          if (!signal) return;
          const original = await get({ view: 'text-redaction-options' }, signal);
          signal.throwIfAborted();
          const { marks, hasLayers } = original.content as { marks: PdfRedactionMark[]; hasLayers?:boolean };
          const filename = safeFilename(original.document.name.replace(/\.pdf$/iu, ''), 'document') + '-redacted.pdf';
          editorUI.get('pdf').showPdfRedactedCopy(app, marks, { page, annotationId },
            {name:original.document.name,revision:original.document.revision,filename,hasLayers}, signal, async (markIds,cancel) => {
            const result=await get({view:'redaction-plan',markIds},cancel);
            cancel.throwIfAborted();
            if(result.document.id!==original.document.id || result.document.revision!==original.document.revision ||
                result.content.stage!=='planned')throw new Error(local(['请重新选择 PDF 遮盖标记','Choose the PDF redaction marks again']));
            return list(result.content.coverage);
          },async (markIds,cancel)=>{
            const result = await get({ view: 'content-redacted-copy', markIds }, cancel);
            cancel.throwIfAborted();
            if (original.document.id !== result.document.id || original.document.revision !== result.document.revision) {
              throw new Error(local(['请重新选择 PDF 遮盖标记', 'Choose the PDF redaction marks again']));
            }
            const bytes = decodeBase64(text(result.content.base64));
            editorUI.get('pdf').rememberPdfRedactedCopy(app,filename,{digest:text(result.content.digest),pendingMarks:marks.length-markIds.length,
              pageCount:list(snapshot.pageSizes).length,checks:result.content.checks});
            downloadFile(new Blob([bytes], { type: 'application/pdf' }), filename);
            app.alert(local(['已交给下载，副本待重开核验','Download started. Reopen the copy to verify it.'])+' · '+filename);
          },mark=>{
            const selected=list(snapshot.annotationIndex).find(item=>item.id===mark.annotationId&&item.pageNumber===mark.page)
              ??pdfReader?.annotations(mark.page)?.find(item=>item.id===mark.annotationId);
            if(selected)showReviewAnnotation({...selected,pageNumber:mark.page});
            else pdfReader?.jump(mark.page);
          });
        },
        open: () => showPdfInspector(true),
        hideReview:hidePdfReview,toggleReview:togglePdfReviewVisibility,
        selectAnnotations:pdfReader && snapshot.pdfCertifiedAnnotationsOnly!==true && obj(snapshot.pdfAccess).annotate!==false ? ()=>app.act(async()=>{
          await pdfReader?.commitTextEdit();await pendingMutation;
          showPdfInspector(true);pdfReader?.beginAnnotationBatch();
        }) : undefined,
        openForm: () => app.act(async () => {
          await pdfReader?.commitTextEdit();
          const selected=pdfTarget.page===pdf ? text(pdfTarget.fieldWidgets?.at(-1)?.widget.id ?? obj(pdfTarget.field?.widget).id) : '';
          const focus=selected || pdfWidgetFocus;
          pdfFilling = true;
          pdfReturnToFill=false;
          pdfTarget = { page: pdf };
          syncRibbon();
          showPdfInspector(false);
          if (focus) pdfReader?.focusFormWidget(focus,pdf);
        }),
        fieldProperties:openFieldProperties,
        beforeFormData:pdfOutput.commit,
        extractPicture:obj(snapshot.pdfAccess).copy===false?undefined:(page,image)=>app.act(async()=>{
          const owner=document,signal=request?.signal;
          if(!owner||!signal||!image.resourceId)return;
          const result=await get({view:'scan-export',mode:'original',resourceId:image.resourceId,pageNumbers:[page],template:'{name}-p{page}-original'},signal);
          signal.throwIfAborted();
          if(owner.revision!==result.document.revision||document?.revision!==owner.revision)throw new Error(local(['请重新选择图片。','Select the image again.']));
          const data=result.content as ScanExport;
          if(data.entries.length!==1||!data.mimeType.startsWith('image/'))throw new Error(local(['无法单独导出。','Cannot extract a single image.']));
          const description=local(['选中原图 · 包含裁剪范围外的原始像素，不含页面文字、框线或控制柄。','Original image with uncropped pixels. Excludes page text, outlines and handles.']);
          const node=element('img');node.src='data:'+data.mimeType+';base64,'+data.base64;node.alt=text(image.name);
          pdfSelectionOutput(description,node,data.name,()=>downloadFile(new Blob(
            [decodeBase64(data.base64)],{type:data.mimeType}),data.name),signal);
        }),
        placeFill:date=>app.act(async()=>{
          await pdfOutput.commit();
          pdfFilling=true;pdfReturnToFill=false;pdfTarget={page:pdf};syncRibbon();
          pdfReader?.refreshTool();
          const owner=document;
          pdfReader?.beginPagePlacement('fill-point',date?['填写日期','Fill date']:['按位置填写','Fill by position'],placement=>{
            editorUI.get('pdf').showPdfFillPlacement(app,placement,snapshot,date,async edit=>{
              if(!owner||document?.id!==owner.id||document.revision!==owner.revision||placement.signal.aborted)
                throw new Error(local(['请重新选择填写位置。','Select the position again.']));
              await applyCommand({edit});
            });
          });
        }),
        printQueue:()=>app.act(printDocument),
        designForm: () => app.act(async()=>{
          await pdfReader?.commitTextEdit();
          await pendingMutation;
          if(pdfFilling)pdfReturnToFill=true;
          pdfFilling = false;
          pdfTarget={page:pdf};
          syncRibbon();
          showPdfInspector(false);
        }),
        signatures: inspectPdfSignatures,
        protection: protectPdf,
        openOcr: () => showPdfInspector('ocr'),
        regionText:obj(snapshot.pdfAccess).copy===false?undefined:()=>{
          const reader=pdfReader,signal=request?.signal,revision=document?.revision;
          if(!reader||!signal||revision===undefined)return;
          reader.selectOcrRegion((page,region)=>{
            editorUI.get('pdf').showPdfRegionText(app,page,signal,()=>reader.clearOcrRegion(),async live=>{
              const result=await get({view:'ocr',page,region,extractRegion:true},live);
              if(result.document.revision!==revision || document?.revision!==revision)
                throw new Error(local(['文档已修改，请重新选取。','The document changed. Select again.']));
              return {text:text(result.content.text),nativeCount:number(result.content.nativeCount),imageCount:number(result.content.imageCount)};
            },async live=>revision===(await app.api<View>('document.status',scope,live)).revision);
          });
        },
        editOcr: (page, blockRef, value) => preparePdfOcrCommand({ page, blockRef, text: value }, document?.revision ?? -1),
        openScan: () => showPdfInspector('scan'),
        compare: choosePdfComparison,
        composeScan: () => editorUI.get('pdf').openPdfScanComposer(app, scope.workspace, tab),
        exportPageText: () => {
          const pages = selectedPdfPages();
          return pdfOutput.exportData('text', { pageNumbers: pages.length ? pages : [pdf] });
        },
        next: () => {
          const items=editorUI.get('pdf').pdfReviewAnnotations(list(snapshot.annotationIndex),pdfReviewAuthor,pdfReviewDisplay);
          if (!items.length) return;
          const index = items.findIndex(item => item.id === pdfTarget.annotation?.id);
          showReviewAnnotation(items[(index + 1) % items.length]!);
        },
        hasNext: editorUI.get('pdf').pdfReviewAnnotations(list(snapshot.annotationIndex),pdfReviewAuthor,pdfReviewDisplay).length>0,
        importAnnotations:obj(snapshot.pdfAccess).annotate!==false ? async file=>{
          const owner=document;
          if (!owner || owner.format!=='pdf' || owner.mode!=='edit') return;
          const stale=()=>new Error(local(['PDF 已修改，请重新检查批注导入。','The PDF changed. Review the annotation import again.']));
          editorUI.get('pdf').showPdfAnnotationImport(app,file.name,viewEvents.signal,async (pageNumbers,cancel)=>{
            const response=await get({view:'annotation-import-preview',dataBase64:file.base64,pageNumbers},cancel);
            if (response.document.revision!==owner.revision || document?.revision!==owner.revision) throw stale();
            return response.content as PdfAnnotationImportPreview;
          },async pageNumbers=>{
            if (document?.id!==owner.id || document.mode!=='edit' || document.revision!==owner.revision) throw stale();
            await applyCommand({edit:{operation:'importAnnotations',dataBase64:file.base64,pageNumbers}});
          });
        } : undefined,
        export: onlySelected => {
          if (onlySelected==='all') return pdfOutput.exportData('annotation-data', { scope:'all',
            pageNumbers:Array.from({length:number(snapshot.pageCount)},(_,index)=>index+1),
          });
          if (onlySelected && selectedPdfAnnotations.size>1) {
            const annotations=list(snapshot.annotationIndex).filter(item=>selectedPdfAnnotations.has(text(item.id)));
            if (annotations.length) return pdfOutput.exportData('annotation-data',{
              pageNumbers:[...new Set(annotations.map(item=>number(item.pageNumber)))],annotationIds:annotations.map(item=>item.id),
            });
          }
          const chosen = pdfTarget.annotation;
          if (onlySelected && chosen?.id) return pdfOutput.exportData('annotation-data', { pageNumbers: [number(chosen.pageNumber) || pdf], annotationIds: [chosen.id] });
          const pages = selectedPdfPages();
          return pdfOutput.exportData('annotation-data', { pageNumbers: pages.length ? pages : [pdf] });
        },
      });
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
      const section = list(word.sections).find(item => item.id === wordSection);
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
        && !wordTarget.diagram && !wordTarget.shape && !wordTarget.textBox && !selectedEquation && !wordTableBorderMode && !wordBoxTool
        && !wordFormatBrush && !wordControlParagraphs.has(owner) && !wordNoteParagraphs.has(owner) && !wordTextBoxParagraphs.has(owner)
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
    let preferred: string | undefined;
    if (document.format === 'pptx') {
      const pictures = shapes.length > 1 && shapes.every(shape => shape.type === 'image');
      const item = (shapes.length === 1 || pictures) && !slideMasterSelection ? shapes[0] : undefined;
      const selection = item ? JSON.stringify([current.id, item.type, ...shapes.map(shape => shape.id)]) : '';
      if (ribbonInMaster !== Boolean(slideMasterSelection)) {
        preferred = slideMasterSelection ? 'slide-master' : masterReturnTab;
      } else if (item && ribbonSelection !== selection) {
        if (item.type === 'image') preferred = 'picture';
        if (item.type === 'chart') preferred = 'chart';
        if (item.type === 'video' || item.type === 'audio') preferred = 'media';
      }
      ribbonSelection = selection;
      ribbonInMaster = Boolean(slideMasterSelection);
    }
    officeRibbon.update(tabs, sameWordRun && document.format==='docx', document.format==='pdf' ? restoredPdfRibbon : preferred);
    ribbonPaints++;
    if (document.format === 'pptx') presentationMedia.syncButton();
    if(!pdfReselect || tabs.some(tab=>tab.id===restoredPdfRibbon)) restoredPdfRibbon=undefined;
    if (document.format === 'pdf') pdfReader?.refreshTool();
    syncPdfSelectionStatus();
    renderInspector();
    syncSlidePreviewControls();
    paintSlideTextRange();
  }
  function flushWordRibbon(): void {
    if (document?.format !== 'docx' || !ribbonFrame) return;
    cancelAnimationFrame(ribbonFrame);
    ribbonFrame = 0;
    syncRibbon();
  }
  function scheduleRibbon(): void {
    if (document?.mode !== 'edit' || ribbonFrame) return;
    const target = slideFormattingTargetKey();
    const refresh = () => {
      ribbonFrame = 0;
      if (disposed) return;
      // Preserve the pressed PPTX command until pointerup dispatches click.
      // A selection change still invalidates obsolete controls immediately.
      if (target && target === slideFormattingTargetKey() && ribbon.querySelector('button:active')) {
        ribbonFrame = requestAnimationFrame(refresh);
        return;
      }
      if (wordControlPress && document?.format==='docx' && wordControlPress.revision===document.revision) {
        wordControlPress.repaint=true;
        return;
      }
      if (document?.format==='pdf' && pdfRibbonMenu && pdfRibbonMenu.reader===pdfReader) {
        pdfRibbonMenu.refresh=true;
        return;
      }
      syncRibbon();
    };
    ribbonFrame = requestAnimationFrame(refresh);
  }
  function syncPdfSelectionStatus(): void {
    const caption = document?.format === 'pdf' && document.mode === 'edit' ? editorUI.get('pdf').pdfSelectionCaption(pdfTarget) : undefined;
    const sample=brushLabel();
    documentRoot.toggleAttribute('data-pdf-format-brush',Boolean(sample));
    pdfSelectionStatus.hidden = !caption && !sample;
    pdfSelectionStatus.textContent = sample ? local(['格式刷 · '+sample+' · 拖选文字，Esc 退出','Format painter · '+sample+' · Drag text, Esc to exit'])
      : caption ? local(caption) : '';
    if (pdfTarget.path) {
      const {streamObjectNumber,streamGenerationNumber,startOperatorIndex,operatorIndex}=pdfTarget.path;
      pdfSelectionStatus.dataset.pathSource=[streamObjectNumber,streamGenerationNumber,startOperatorIndex,operatorIndex].join(':');
      pdfSelectionStatus.title=local(['内容流','Content stream'])+' '+streamObjectNumber+' '+streamGenerationNumber+' · '
        +local(['操作符','Operators'])+' '+startOperatorIndex+'–'+operatorIndex;
    } else {
      delete pdfSelectionStatus.dataset.pathSource;
      pdfSelectionStatus.removeAttribute('title');
    }
  }
  function renderInspector(): void {
    const property = (caption: Caption, value: string, parent: HTMLElement = inspector) => {
      if (!value) return;
      const entry = element('div', 'office-property');
      entry.append(element('span', 'muted', local(caption)), element('span', '', value));
      parent.append(entry);
    };
    if (document?.format === 'pptx') {
      slidePanels.render(property);
      return;
    }
    const active = window.document.activeElement;
    const focusInInspector = active instanceof HTMLElement && inspector.contains(active);
    const propertyFocus=pdfPropertyFocus;
    if (propertyFocus && (document?.id!==propertyFocus.owner || active!==propertyFocus.field && active!==window.document.body)) {
      pdfPropertyFocus=undefined;
    }
    const restoreProperty=pdfPropertyFocus && document?.revision!==pdfPropertyFocus.revision && !pdfReselect;
    if (!document || properties.hidden || focusInInspector && !restoreProperty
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
        inspector, documentRoot, wordTarget, grouping, wordPictures, wordGraphics, selectWord,
        word: obj(snapshot.word), editable: wordEditable(), currentWordRange, tools,
        apply: async (command, range) => {
          if (disposed || document?.revision !== revision || !wordEditable()) return;
          await applyCommand({ command }, undefined, range && { before: range, after: range });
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
        range: currentWordRange(), typing: wordTyping?.format, editable: wordEditable(),
        current: () => !disposed && document?.revision === revision && wordEditable(),
        restore: range => placeWordRange?.(range, true), startWordPictureCrop, previewWordColor,
        apply: (command, range) => applyCommand({ command }, undefined, range && { before: range, after: range }),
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
            if (pdfLinkEditing) setPdfLinkEditing(false);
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
      if (document.mode==='edit' && snapshot.pdfLegacyPageReorderOnly!==true && snapshot.pdfCertifiedAnnotationsOnly!==true) {
        const revision = document.revision;
        const selection = pdfTarget;
        const editProperties = editorUI.get('pdf').pdfObjectProperties(app,selection,edit=>applyPdfObjectProperty(edit,revision,selection),
          number(list(snapshot.pageSizes)[selection.page-1]?.userUnit)||1,
          obj(snapshot.pdfAccess).modify!==false ? replacePdfImage : undefined);
        if (editProperties) {
          if(selection.field)editProperties.append(button(local(['完整字段属性','Full field properties']),openFieldProperties,'sliders-horizontal'));
          inspector.append(editProperties);
          if (restoreProperty && propertyFocus) {
            pdfPropertyFocus=undefined;
            editProperties.querySelector<HTMLElement>(`[aria-label="${CSS.escape(propertyFocus.label)}"]`)?.focus({preventScroll:true});
          }
        }
      }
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
        editorUI.get('pdf').mountPdfFormFields(app, inspector, editorUI.get('pdf').orderPdfFormFields(fields, list(snapshot.annotationTabOrders)), (fieldName, value) =>
          applyCommand({ edit: { operation: 'setFormFieldValue', fieldName, value } }));
      }
    }
  }

  async function preparePdfOcrCommand(parameters: Fields, revision: number, signal?: AbortSignal): Promise<Fields> {
    const prepared = await get({ view: 'ocr-block-prepare', ...parameters }, signal);
    const state = await app.api<View>('document.status', scope, signal);
    if (revision !== state.revision || revision !== prepared.document.revision || revision !== document?.revision) {
      throw new Error(local(['PDF 已修改，请重新选择文字', 'The PDF changed. Select the text again.']));
    }
    return obj(prepared.content.edit);
  }

  function showPdfInspector(review: boolean | 'ocr' | 'scan'): void {
    if (inspector.contains(window.document.activeElement)) (window.document.activeElement as HTMLElement).blur();
    pdfReviewVisible = review === true;
    pdfObjectsVisible=false;
    pdfClipOutlines=false;
    pdfReader?.updateObjectClipOutline();
    if (!pdfReviewVisible) {
      selectedPdfAnnotations.clear();
      pdfReader?.refreshAnnotationBatch();
    }
    if (pdfOcrVisible && review!=='ocr') pdfReader?.clearOcrRegion();
    pdfOcrVisible = review === 'ocr';
    pdfScanVisible = review === 'scan';
    if (pdfScanVisible) pdfScan ??= editorUI.get('pdf').createPdfScanPanel(app, {
      selection: () => {
        const bounds = pdfTarget.page === pdf && pdfTarget.selectedArea ? pdfTarget.box : undefined;
        const region: PdfOcrBox | undefined = bounds ? [bounds.x, bounds.y, bounds.x + bounds.width, bounds.y + bounds.height] : undefined;
        const image = pdfTarget.page === pdf ? text(pdfTarget.image?.resourceId) : '';
        return { page: pdf, total: number(snapshot.pageCount), pages: selectedPdfPages(), region, image: image || undefined };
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
      pageOutput:pdfOutput.images,
      export: async (pageNumbers, mode, template, signal) =>
        (await get({ view: 'scan-export', pageNumbers, mode, template }, signal)).content as ScanExport,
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
      locate: (page, bounds) => pdfReader?.showOcrRegion(page, bounds),
      preview:async (item,revision,editable,signal)=>{
        const edit=editable ? await preparePdfOcrCommand({pages:[item]},revision,signal)
          : {operation:'writeOcrTextLayer',pages:[item]};
        const result=await get({view:'ocr-write-preview',page:item.pageNumber,edit},signal);
        if(revision!==result.document.revision||revision!==document?.revision)throw new Error(local(['请重新识别。','Run recognition again.']));
        return text(result.content.image);
      },
      write: async (pages, revision, editable, signal) => {
        if (editable) {
          await applyCommand({ edit: await preparePdfOcrCommand({ pages }, revision, signal) });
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

  async function addPlacedPdfAnnotation(edit:Fields):Promise<void> {
    const page=number(edit.pageNumber);
    const revision=document?.revision;
    const previous=await get({page},viewEvents.signal);
    if (document?.revision!==revision || previous.document.revision!==revision) {
      throw new Error(local(['PDF 已变化，请重新放置批注。','The PDF changed. Place the annotation again.']));
    }
    const before=new Set(list(list(previous.content.pages)[0]?.annotations).map(item=>item.id));
    const repeat=repeatPdfComments && edit.operation==='addShapeAnnotation';
    await applyCommand({edit});
    if (repeat) return;
    if (viewEvents.signal.aborted) return;
    const {content}=await get({page},viewEvents.signal);
    const created=list(list(content.pages)[0]?.annotations).find(item=>!before.has(item.id));
    if (created) showReviewAnnotation({...created,pageNumber:page});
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
  function editSlideNotesPage(): void {
    const slideId = currentSlide().id;
    if (!slideId) return;
    app.act(async () => {
      await notesPane.flush();
      await pendingMutation;
      const item = currentSlide();
      const base = obj(snapshot.presentation);
      const size = obj(base.notesSize);
      if (viewEvents.signal.aborted || item.id !== slideId || !(number(size.width) > 0 && number(size.height) > 0)) return;
      const master = list(base.notesMasters).find(part => part.partPath === obj(obj(item.notes).master).partPath) ?? list(base.notesMasters)[0];
      const revision = document?.revision;
      const dialog = editorUI.get('pptx').openSlideNotesPage(app, item, master, { width: number(size.width), height: number(size.height) },
        value => slideSurface(base, value, 'print'), obj(base.viewProperties), async (notes, guides) => {
          if (viewEvents.signal.aborted || document?.mode !== 'edit' || document.revision !== revision || currentSlide().id !== slideId) {
            throw new Error(local(['文稿已变更，请重新打开备注页。', 'Presentation changed. Reopen the notes page.']));
          }
          const commands = [
            ...(notes ? [{ kind: 'presentation.setNotesText', slideId, ...notes }] : []),
            ...(guides ? [{ kind: 'presentation.setViewProperties', ...guides }] : []),
          ];
          if (commands.length) await applyCommand({ command: commands.length === 1 ? commands[0] : { kind: 'document.batch', commands } });
        });
      const close = () => dialog.close();
      viewEvents.signal.addEventListener('abort', close, { once: true });
      dialog.addEventListener('close', () => viewEvents.signal.removeEventListener('abort', close), { once: true });
    });
  }

  function planSlideQr(anchor: HTMLElement): void {
    const original = document;
    const page = currentSlide();
    if (!original || original.mode !== 'edit' || !page.id) return;
    app.form(anchor, [{ id: 'value', label: local(['二维码内容', 'QR code content']), type: 'textarea' }], async ({ value = '' }) => {
      if (!value.trim() || new TextEncoder().encode(value).length > 2000) {
        throw new RangeError(local(['输入 1 至 2000 字节的二维码内容', 'Enter 1–2000 bytes of QR code content']));
      }
      await pendingMutation;
      if (document?.id !== original.id || document.mode !== 'edit' || currentSlide().id !== page.id) return;
      const { encodeSlideQr } = await editorUI.get('pptx').loadQrEncoder();
      const png = await encodeSlideQr(value);
      if (document?.id !== original.id || document.mode !== 'edit' || currentSlide().id !== page.id) return;
      const { width, height } = editorUI.get('pptx').slideDimensions(obj(snapshot.presentation), page);
      const size = Math.round(Math.min(width, height) * 0.27);
      await applyCommand({ command: { kind: 'presentation.addImage', slideId: page.id, name: 'QR code.png',
        mimeType: 'image/png', dataBase64: png.slice(png.indexOf(',') + 1),
        bounds: { x: Math.round((width - size) / 2), y: Math.round((height - size) / 2), width: size, height: size } } });
    });
  }

  async function slideCaptureBase64(png: Blob): Promise<string> {
    const bytes = new Uint8Array(await png.arrayBuffer());
    let binary = '';
    for (let index = 0; index < bytes.length; index += 8192) binary += String.fromCharCode(...bytes.subarray(index, index + 8192));
    return btoa(binary);
  }

  async function recognizeSlideImage(png: Blob, signal: AbortSignal): Promise<string> {
    const language = app.language.startsWith('zh') ? ['zh-Hans', 'en-US'] : ['en-US'];
    const result = await get({ view: 'screenshot-ocr', pngBase64: await slideCaptureBase64(png), languages: language }, signal);
    return list(result.content.lines).map(line => text(line.text)).filter(Boolean).join('\n');
  }

  async function openSlideScreenshot(screenSource?: 'screen' | 'hidden'): Promise<void> {
    await pendingMutation;
    const current = document;
    const deck = obj(snapshot.presentation);
    const page = currentSlide();
    if (!current || !page.id || current.mode !== 'edit') return;
    const signal = viewEvents.signal;
    const id = current.id, revision = current.revision, slideId = page.id;
    const guard = async () => {
      const state = await app.api<View>('document.status', scope, signal);
      if (state.revision !== revision || id !== document?.id || revision !== document.revision ||
          slideId !== currentSlide().id || document.mode !== 'edit') {
        throw new Error(local(['幻灯片已变化，请重新截图。', 'The slide has changed. Capture it again.']));
      }
    };
    const originalFocus = window.document.activeElement;
    const restore = () => {
      if (signal.aborted || document?.id!==id || currentSlide().id!==slideId) return;
      const focused = originalFocus instanceof HTMLElement && originalFocus.isConnected && originalFocus!==window.document.body
        ? originalFocus : currentSlideSurface()?.querySelector<HTMLElement>('.office-active-object[data-slide-shape]') ?? currentSlideSurface();
      focused?.focus({preventScroll:true});
    };
    let source: Blob;
    if (screenSource) {
      let bytes:Uint8Array<ArrayBuffer>|undefined;
      try { bytes = await window.mokrew?.presentationCapture?.(screenSource === 'hidden'); }
      catch (error) { restore(); throw error }
      if (!bytes || signal.aborted) { restore(); return }
      source = new Blob([bytes], { type: 'image/png' });
    } else source = await slideOutput.raster(deck, page);
    await guard();
    const { width, height } = editorUI.get('pptx').slideDimensions(deck, page);
    const name = safeFilename(editorUI.get('pptx').slideTitle(page), 'slide') + '-capture.png';
    await editorUI.get('pptx').openSlideCapture(app, { signal, source, recognize: recognizeSlideImage, save: image => downloadFile(image, name),
      insertText: async value => {
        await guard();
        await applyCommand({ command: { kind: 'presentation.addTextShape', slideId,
          bounds: { x: Math.round(width * .1), y: Math.round(height * .1), width: Math.round(width * .8), height: Math.round(height * .8) },
          paragraphs: value.split('\n').map(line => ({ runs: [{ text: line }] })) } });
      },
      insert: async (image, region) => {
        const dataBase64 = await slideCaptureBase64(image);
        let bounds = { x: Math.round(region.x * width), y: Math.round(region.y * height),
          width: Math.max(1, Math.round(region.width * width)), height: Math.max(1, Math.round(region.height * height)) };
        if (screenSource) {
          const picture = await createImageBitmap(image);
          const ratio = Math.min(width / picture.width, height / picture.height) * .85;
          bounds = { x: Math.round((width - picture.width * ratio) / 2), y: Math.round((height - picture.height * ratio) / 2),
            width: Math.max(1, Math.round(picture.width * ratio)), height: Math.max(1, Math.round(picture.height * ratio)) };
          picture.close();
        }
        await guard();
        await applyCommand({ command: { kind: 'presentation.addImage', slideId, name, mimeType: 'image/png', dataBase64, bounds } });
      },
    });
  }

  async function recognizeSlidePicture(shape: Fields): Promise<void> {
    app.popups.closeAll();
    const signal = viewEvents.signal;
    const surface = documentRoot.querySelector<HTMLElement>(`.slide-surface[data-document-page="${slide + 1}"]:not([hidden])`);
    const node = surface?.querySelector<HTMLElement>(`[data-slide-shape="${CSS.escape(text(shape.id))}"]`);
    if (!surface || !node) return;
    const { id, revision } = document ?? {};
    const slideId = text(currentSlide().id);
    const { resource } = editorUI.get('pptx').slidePictureResources(shape);
    if (!id || !slideId || !resource) return;
    const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource, revision }, signal);
    const original = decodeBase64(asset.base64);
    const fromPicture = { shapeId: text(shape.id), resourceId: resource, sourceHash: sha256Hex(original) };
    const checkSource = async () => {
      const state = await app.api<View>('document.status', scope, signal);
      if (state.revision !== revision || document?.id !== id || document.revision !== revision ||
        currentSlide().id !== slideId || !node.isConnected) {
        throw new Error(local(['图片或页面已变化，请重新识别。', 'The picture or slide changed. Recognize it again.']));
      }
    };
    // A plain PNG can go to OCR at its native resolution. For transformed
    // pictures use the visible region, so hidden crop pixels stay hidden.
    const plain = asset.mime === 'image/png' && !shape.rotation && !shape.flipHorizontal && !shape.flipVertical
      && !list(shape.pictureEffects).length && !Object.values(obj(shape.crop)).some(Number)
      && (!obj(shape.geometry).preset || obj(shape.geometry).preset === 'rect');
    const result = await recognizeSlideImage(plain ? new Blob([original], { type: asset.mime })
      : await editorUI.get('pptx').exportOfficeObjectImage(node, surface), signal);
    await checkSource();
    editorUI.get('pptx').showSlideOcr(app, result, signal, document?.mode !== 'edit' ? undefined : async value => {
      await checkSource();
      if (document?.mode !== 'edit') throw new Error(local(['文稿已变为只读。', 'The presentation is now read-only.']));
      const { width, height } = editorUI.get('pptx').slideDimensions(obj(snapshot.presentation), currentSlide());
      await applyCommand({ command: { kind: 'presentation.addTextShape', slideId, fromPicture,
        bounds: { x: Math.round(width * .1), y: Math.round(height * .1), width: Math.round(width * .8), height: Math.round(height * .8) },
        paragraphs: value.split('\n').map(line => ({ runs: [{ text: line }] })) } });
    });
  }

  function copySlideReadingOrder(): void {
    const value = editorUI.get('pptx').slideReadingText(currentSlide());
    if (value) app.act(() => navigator.clipboard.writeText(value));
  }

  let proofingLanguage='';
  function checkCurrentSlideSpelling(settings=false): void {
    const page = currentSlide();
    const value = editorUI.get('pptx').slideReadingText(page);
    const language = editorUI.get('pptx').slideTargets(list(page.elements)).flatMap(({ shape }) => list(obj(shape.textBody).paragraphs))
      .flatMap(paragraph => list(paragraph.runs)).map(run => text(run.language)).find(Boolean)
      || (/\p{Script=Han}/u.test(value) ? app.language : 'en-US');
    const revision=document?.revision;
    app.act(() => editorUI.get('pptx').slideSpelling(app,{
      pages:list(obj(snapshot.presentation).slides), current:slide, settings,
      surface:currentSlideSurface,choose:code=>{proofingLanguage=code},
      replace:async command=>{
        if (!document || document.revision!==revision) throw new Error(local(['文稿已变更，请重新检查拼写','The presentation has changed. Check spelling again.']));
        await applyCommand({command});
      },
      locate:index=>openPage?.(index+1),
    },proofingLanguage||language,viewEvents.signal));
  }

  function translateSlideSelection(): void {
    const page = currentSlide();
    const range = slideTextRange;
    if (!document || !range || range.slideId !== page.id || range.end <= range.start) return;
    const shape = editorUI.get('pptx').slideTargets(list(page.elements)).find(item => item.shape.id === range.shapeId)?.shape;
    const selected = text(shape?.text).slice(range.start, range.end);
    openSelectionReview(app,{text:selected,session:scope.session,lifetime:viewEvents.signal});
  }

  function translatePdfSelection(): void {
    if (!document || document.format!=='pdf' || !pdfTarget.selectedText) return;
    const range=pdfTarget.textRange;
    const target=obj(pdfTarget.text?.editTarget);
    const original=text(pdfTarget.text?.text);
    const selected=range ? original.slice(range.start,range.end) : window.getSelection()?.toString() ?? '';
    const pageNumber=pdfTarget.page;
    const replace=range && Object.keys(target).length ? async (translation:string) => {
      await applyCommand({edit:{operation:'replaceText',target,pageNumber,
        replacements:[{...range,text:translation}]}});
    } : undefined;
    const {id:source,revision}=document;
    openSelectionReview(app,{
      text:selected,session:scope.session,lifetime:viewEvents.signal,replace,
      canWrite:()=>document?.id===source && document.mode==='edit' && document.revision===revision,
    });
  }

  async function prepareSlideSvgPaint(slideId: string, shape: Fields, paint: SlideSvgPaint): Promise<Fields> {
    await pendingMutation;
    const revision = document?.revision;
    const signal = request?.signal;
    const resourceId = text(obj(obj(shape.pictureSources).vector).resourceId);
    if (!resourceId) throw new Error(local(['图标没有内嵌的 SVG', 'The graphic has no embedded SVG']));
    const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource: resourceId }, signal);
    const source = decodeBase64(asset.base64);
    const targets = await editorUI.get('pptx').slideSvgPaintTargets(source, paint, signal);
    const command = { kind: 'presentation.setSvgPaint', slideId, shapeId: text(shape.id), resourceId, sourceHash: sha256Hex(source), paint, targets };
    const result = await get({ ...command, view: 'svg-paint' }, signal);
    const { mimeType, dataBase64 } = await editorUI.get('pptx').slideSvgFile(text(result.content.svgBase64));
    const state = await app.api<View>('document.status', scope, signal);
    if (revision !== state.revision || revision !== result.document.revision || revision !== document?.revision || state.mode !== 'edit') {
      throw new Error(local(['图标已变化，请重新打开样式工具', 'The graphic changed. Open the style tool again.']));
    }
    return { ...command, mimeType, dataBase64, paintedHash: text(result.content.hash) };
  }

  async function exportSlidePictureSource(shape: Fields): Promise<void> {
    const source = editorUI.get('pptx').slidePictureResources(shape).resource;
    if (!source) return;
    const part = source.split('/').at(-1) ?? '';
    const suffix = part.match(/\.[A-Za-z0-9]+$/u)?.[0] ?? '';
    await downloadDocumentResource(source, safeFilename(text(shape.name), 'slide-picture') + suffix);
  }
  async function layoutSlidePictures(slideId: string, shapes: Fields[], stitchBounds?: Fields, carousel = false): Promise<void> {
    app.popups.closeAll();
    await pendingMutation;
    const signal = request?.signal, revision = document?.revision;
    if (!signal || document?.mode !== 'edit' || currentSlide().id !== slideId) return;
    const images: ImageBitmap[] = [];
    const dimensions: { width: number; height: number }[] = [];
    try {
      const size = editorUI.get('pptx').slideDimensions(obj(snapshot.presentation), currentSlide());
      if (carousel) {
        const surface=currentSlideSurface();
        if (!surface) return;
        editorUI.get('pptx').openPictureCarousel(app,size,surface,shapes,signal,async options=>{
          const state = await app.api<View>('document.status', scope, signal);
          if (state.revision !== revision || state.mode !== 'edit' || currentSlide().id !== slideId || document?.revision !== revision) {
            throw new Error(local(['图片已变化，请重新打开轮播', 'Pictures changed. Reopen the carousel.']));
          }
          await applyCommand({command:{kind:'presentation.processPictures',slideId,shapeIds:shapes.map(s=>text(s.id)),...options}});
        });
        return;
      }
      for (const shape of shapes) {
        const resource = editorUI.get('pptx').slidePictureResources(shape).resource;
        const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource }, signal);
        const image = await pictureBitmap(decodeBase64(asset.base64), asset.mime);
        try {
          dimensions.push({ width: image.width, height: image.height });
          const scale = Math.min(1, 720 / Math.max(image.width, image.height));
          images.push(await createImageBitmap(image, { resizeWidth: Math.max(1, Math.round(image.width * scale)),
            resizeHeight: Math.max(1, Math.round(image.height * scale)) }));
        } finally { image.close() }
        signal.throwIfAborted();
      }
      editorUI.get('pptx').openPictureLayout(app, size, shapes, images, signal, async (shapeIds, options) => {
        const state = await app.api<View>('document.status', scope, signal);
        if (state.revision !== revision || state.mode !== 'edit' || currentSlide().id !== slideId || document?.revision !== revision) {
          throw new Error(local(['图片已变化，请重新排版', 'Pictures changed. Reopen the layout.']));
        }
        await applyCommand({ command: { kind: 'presentation.processPictures', slideId, shapeIds, ...options,
          ...(options.mode === 'stitch' ? { bounds: stitchBounds } : {}) } });
      }, stitchBounds ? dimensions : undefined);
    } catch (error) {
      images.forEach(image => image.close());
      throw error;
    }
  }

  async function adjustSlidePictures(slideId: string, shapes: Fields[], mode: AdjustmentMode): Promise<void> {
    app.popups.closeAll();
    await pendingMutation;
    const revision = document?.revision, signal = request?.signal;
    if (!signal || signal.aborted || document?.mode !== 'edit' || currentSlide().id !== slideId) return;
    const check = (state: View) => {
      signal.throwIfAborted();
      if (state.revision !== revision || revision !== document?.revision || currentSlide().id !== slideId || state.mode !== 'edit') {
        throw new Error(local(['图片已变化，请重新打开工具', 'The pictures changed. Reopen the tool.']));
      }
    };
    const render = async (items: Fields[], adjustment: Fields) => {
      const result = await get({ view: 'presentation-export-pictures', picturePositions:editorUI.get('pptx').picturePositions(items), format: 'image/png', adjustment }, signal);
      check(result.document);
      return result.content;
    };
    editorUI.get('pptx').openPictureAdjustment(app, mode, list(obj(snapshot.presentation).slides), slideId, shapes, signal, {
      preview: async (picture, adjustment) => {
        const result = await render([picture], adjustment);
        const correction = obj((result.members as Fields[])[0]).correction;
        return { base64: text(result.base64), ...(typeof correction === 'number' ? { correction } : {}) };
      },
      apply: async (items,adjustment) => {
        check(await app.api<View>('document.status', scope, signal));
        const pages = new Map<string,string[]>();
        for (const {slideId:page,shapeId} of editorUI.get('pptx').picturePositions(items)) {
          const ids = pages.get(page) ?? [];
          ids.push(shapeId);
          pages.set(page,ids);
        }
        const commands: Fields[] = [];
        for (const [page,ids] of pages) for (let i=0;i<ids.length;i+=16)
          commands.push({kind:'presentation.processPictures',slideId:page,shapeIds:ids.slice(i,i+16),...adjustment});
        await applyCommand({command:commands.length===1 ? commands[0] : {kind:'document.batch',commands}});
      },
      download: async (items,adjustment) => {
        const { base64, mime, filename } = await render(items, adjustment);
        downloadFile(new Blob([decodeBase64(text(base64))], { type: text(mime) }), text(filename));
      },
    });
  }

  async function removeSlidePictureBackground(slideId: string, shape: Fields): Promise<void> {
    app.popups.closeAll();
    await pendingMutation;
    const revision = document?.revision, signal = request?.signal;
    if (!signal || document?.mode !== 'edit') return;
    const sourceResource = editorUI.get('pptx').slidePictureResources(shape).resource;
    const asset = await app.api<{ mime: string; base64: string }>('document.resource',{ ...scope,resource:sourceResource },signal);
    const sourceHash = sha256Hex(decodeBase64(asset.base64));
    await editorUI.get('pptx').openPptxPictureBackgroundPreview(app,asset,signal,async picture => {
      const state = await app.api<View>('document.status',scope,signal);
      if (state.revision !== revision || revision !== document?.revision || state.mode !== 'edit' || currentSlide().id !== slideId) {
        throw new Error(local(['图片已变化，请重新打开背景工具','The picture changed. Open the background tool again.']));
      }
      await applyCommand({ command:{ kind:'presentation.replaceImage',slideId,shapeId:text(shape.id),
        sourceResource,sourceHash,...picture } });
    });
  }
  async function exportSlidePictureSelection(slideId: string, shapes: Fields[], settings: PictureExportSettings): Promise<void> {
    await pendingMutation;
    const revision = document?.revision;
    const signal = request?.signal;
    const positions=editorUI.get('pptx').picturePositions(shapes);
    if (!document || currentSlide().id!==slideId) return;
    if (settings.local) {
      const name = shapes.length===1 ? editorUI.get('pptx').pictureExportNames(shapes.map(shape=>({
        part:editorUI.get('pptx').slidePictureResources(shape).resource,name:text(shape.name),
      })),settings)[0]! : 'slide-pictures.zip';
      openPathPicker(app,{kind:'save',title:local(['另存图片','Save pictures']),accept:app.tr('save'),
        workspace:scope.workspace,path:document.path,name,
        async confirm([path]) {
          const save=(overwriteVersion?:string)=>app.api<{path:string;existingVersion?:string}>('document.save',
            {...scope,copy:'pptx-pictures',path,revision,picturePositions:positions,...settings,overwriteVersion},signal);
          const check=await save();
          if (check.existingVersion) {
            if (!await editorUI.get('pptx').confirmPresentationReplace(app,check.path)) throw new Error(local(['未替换文件，请更改名称或取消。','No file replaced. Choose another name or cancel.']));
            await save(check.existingVersion);
          }
        },
      });
      return;
    }
    const result = await get({ view: 'presentation-export-pictures',picturePositions:positions,...settings },signal);
    signal?.throwIfAborted();
    if (revision !== document?.revision || result.document.revision !== revision) {
      throw new Error(local(['图片已变化，请重新选择要导出的图片', 'The pictures changed. Select the pictures again.']));
    }
    const { base64, mime, filename } = result.content;
    downloadFile(new Blob([decodeBase64(text(base64))], { type: text(mime) }), text(filename));
  }
  async function downloadSheetAttachment(sheetId:string,drawingId:string):Promise<void> {
    if(document?.format!=='xlsx') return;
    const signal=request?.signal;
    const {content}=await get({view:'worksheet-attachment',sheet:sheetId,drawingId},signal);
    signal?.throwIfAborted();
    const bytes=decodeBase64(text(content.base64));
    downloadFile(new Blob([bytes],{type:'application/octet-stream'}),safeFilename(text(content.name),'attachment.bin'));
  }
  async function downloadDocumentResource(resource: string, filename: string): Promise<void> {
    const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource }, request?.signal);
    const bytes = decodeBase64(asset.base64);
    downloadFile(new Blob([bytes], { type: asset.mime }), filename);
  }

  function previewSlideTransition(): void {
    const base = obj(snapshot.presentation);
    const pages = list(base.slides);
    const current = pages[slide];
    const surface = documentRoot.querySelector<HTMLElement>(`.slide-surface[data-document-page="${slide + 1}"]:not([hidden])`);
    if (!current || !surface) return;
    const transition = obj(current.transition);
    const fallback = obj(current.transitionFallback);
    const previous = pages[slide - 1];
    const signal = beginSlidePreview('transition', surface);
    const cancel = editorUI.get('pptx').playSlideTransition(surface, transition, fallback, {
      preview: true, source: list(previous?.elements), destination: list(current.elements),
      surface: previous && editorUI.get('pptx').previewUsesPreviousSlide(transition, fallback)
        ? slideSurface(base, previous, 'transition') : undefined,
      finished: () => { if (!signal.aborted) stopSlidePreview('transition') },
    });
    if (cancel) signal.addEventListener('abort', cancel, { once: true });
    const sound = text(obj(transition.sound).resourceId);
    if (sound) {
      const audio = element('audio', 'office-slide-transition-preview-audio');
      audio.hidden = true;
      surface.append(audio);
      signal.addEventListener('abort', () => {
        audio.pause();
        audio.removeAttribute('src');
        audio.load();
        audio.remove();
      }, { once: true });
      if (!cancel) audio.addEventListener('ended', () => stopSlidePreview('transition'), { once: true, signal });
      app.act(async () => {
        try {
          const url = await presentationMedia.resources.media(sound);
          if (signal.aborted) return;
          audio.src = url;
          await audio.play();
        } catch (error) {
          if (signal.aborted) return;
          stopSlidePreview('transition');
          throw error;
        }
      });
    }
    if (!cancel && !sound) stopSlidePreview('transition');
  }

  function presentSlides(show: SlideRoute, options?: SlideShowOptions): void {
    if (document?.format !== 'pptx' || disposed) return;
    slidePlayer ??= editorUI.get('pptx').createSlidePlayer({
      app, host, scope, ribbon, local, signal: viewEvents.signal,
      get document() { return document; },
      get snapshot() { return snapshot; },
      get pageIndex() { return slide; },
      get keepInk() { return keepSlideInk; },
      prepare() {
        stopSlidePreview();
        if (slideTableTool) {
          stopSlideTableTool();
          scheduleRibbon();
        }
      },
      render(base, page, source, revision, playback) {
        const signal = playback?.signal ?? source.signal;
        const work = presentationMedia.resources.assets(signal, revision, undefined, source.read, true, { source, visible: playback?.visible });
        const surface = slideSurface(base, page, true, playback?.action, slideCanvas(base, page, true),
          undefined, work, playback?.signal, playback?.audio);
        return { surface, ready: work.ready };
      },
      commit: commands => applyCommand({ command: { kind: 'document.batch', commands } }),
      navigate: page => openPage?.(page), media: presentationMedia.resources.media, focusTarget: slideRibbonControl, download: downloadFile,
    });
    slidePlayer.present(show, options);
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
    if (document.format === 'pdf') return pdfFind.step(query, backwards ? -1 : 1);
    if (document.format === 'pptx') return slideSearch.next(query, backwards);
    if (document.format === 'xlsx') return sheetSearch.next(query,backwards);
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
    const focus = selection && wordFocusElement();
    const caretPage = focus?.checkVisibility() && focus.getBoundingClientRect().bottom > documentRoot.getBoundingClientRect().top
      && focus.getBoundingClientRect().top < documentRoot.getBoundingClientRect().bottom
      ? Number(focus.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) : undefined;
    const output = <T>(view: 'word-print-pdf'|'word-print-images', base64: string, plan: unknown, signal: AbortSignal) =>
      editorUI.get('docx').finishWordPrint(item, signal, () => app.api<View>('document.status', scope, signal),
        revision => app.api<{content:T}>('document.preview', {...scope, view, revision, base64, plan}, signal));
    const printViewId=paperViewId+'/print';
    const clearPrintLayout=()=>{
      if (disposed || merged || document?.revision!==item.revision) return;
      void get({view:'word-paper-positions',viewId:printViewId,revision:item.revision,serial:nextPaperSerial(),
        environment:'pending',purpose:'print',pages:[]}).catch(()=>{});
    };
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
        clearPrintLayout();
        const serial=nextPaperSerial();
        const publish=(sheets:HTMLElement[], roots:readonly ParentNode[], root:HTMLElement)=>{
          if (!same || merged || signal.aborted || document?.revision!==item.revision || output.selection ||
              output.updateFields || output.includeHidden || measuredDuringFontLoad) return;
          const pages=wordPaperAddresses(sheets,roots);
          const range=editorUI.get('docx').wordPaperSelection(documentRoot);
          const glyphs=editorUI.get('docx').selectedWordFonts(root,range,wordTypography);
          void get({view:'word-paper-positions',viewId:printViewId,revision:item.revision,serial,complete:true,
            environment:wordPaperEnvironment(),purpose:'print',profile:wordLayoutProfile.id, paperOverride:!!output.paper,
            pages,selection:range,glyphs,missingFonts:!!editorUI.get('docx').missingWordFonts(wordTypography).length}).catch(()=>{});
        };
        if (same && !output.paper && !output.includeHidden && !output.selection && !output.updateFields &&
          !(wordEditable()&&documentRoot.querySelector('[data-word-hidden-run]'))) {
          publish(pages,stream?.roots()??pages,documentRoot);
          if (stream) return { ...stream.printSource(signal), comments: list(word.comments) };
          await pictures.ready();
          signal.throwIfAborted();
          return { pages, comments: list(word.comments) };
        }
        stream?.preserveFonts(signal);
        const projection = output.updateFields ? await get({view:'word-field-layout',viewId:paperViewId+'/print',command:{kind:'word.refreshFields',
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
      if (current) clearPrintLayout();
      const restore = !signal.aborted && current;
      returnToPaper.abort();
      if (restore && !disposed && selection && item.revision===document?.revision && wordEditable()) {
        documentRoot.focus({preventScroll:true});
        placeWordRange?.(selection,false);
      }
    } });
  }

  async function printDocument(): Promise<void> {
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
      const presentation = obj(snapshot.presentation);
      const version = text(snapshot.snapshot);
      const target=slideFitTarget && {...slideFitTarget,purpose:'print'};
      const dialog = editorUI.get('pptx').openSlidePrintPreview(app, {
        renderPrintImage: async (slideId, signal) => {
          const { content } = await get({ view: 'presentation-print-page', snapshot: version, slideId, target }, signal);
          signal.throwIfAborted();
          if (content.snapshot !== version || content.slideId !== slideId || !content.base64) {
            throw new Error(local(['请重新打开打印预览', 'Reopen print preview']));
          }
          return { base64: text(content.base64), hash: text(content.layoutHash),
            limitations: Array.isArray(content.limitations) ? content.limitations.map(String) : [] };
        },
        name: document.name, presentation, renderSlide: slide => slideSurface(presentation, slide, 'print'),
        ...(document.mode === 'edit' ? { writeSettings: async (printSettings) => {
          await applyCommand({ command: { kind: 'presentation.setPrintProperties', ...printSettings } });
        } } : {}),
      });
      printPreviews.own(dialog);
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
    const selected=selectedPdfPages();
    await editorUI.get('pdf').openPdfPrintLayout(app, printPreviews, name, snapshot,
      (page, comments, signal, forms, area) => reader.image(page, true, signal, comments, forms, area),
      { key: document.id, tab, selectedPages: selected.length ? selected : [reader.location().page] });
  }

  async function addSheetCamera(selection:Pick<SheetSelection,'sheet'|'row'|'column'>,source:string,name:string):Promise<void> {
    if (document?.format!=='xlsx' || !request?.signal) return;
    commitInput();
    await pendingMutation;
    const revision=document.revision, signal=request.signal;
    const page=(await get({view:'camera',sheet:selection.sheet,source},signal)).content as unknown as SheetCameraPage;
    const bytes=await editorUI.get('xlsx').captureSheetCamera(page,pictureUrl,signal);
    signal.throwIfAborted();
    if(disposed || document.revision!==revision) return;
    let binary='';
    for(let index=0;index<bytes.length;index+=8192) binary+=String.fromCharCode(...bytes.subarray(index,index+8192));
    await applyCommand({command:{kind:'sheet.addCamera',sheetId:selection.sheet,name,source:page.source,
      dataBase64:btoa(binary),anchor:{kind:'oneCell',from:{row:selection.row,column:selection.column},
        width:page.width,height:page.height}}});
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

  const cellFormatPreview = (selection: SheetSelection) => async (code: string, signal: AbortSignal) =>
    (await get({ view: 'number-format', sheet: selection.sheet, cell: selection.cell, code }, signal)).content as {
      text: string; color?: string; sample?: boolean;
    };
  function editSheetNumberFormat(anchor: HTMLElement, selection: SheetSelection): void {
    editorUI.get('xlsx').openSheetNumberFormat(app, anchor, text(selection.style?.numberFormat) || 'General', cellFormatPreview(selection),
      code => tools.dispatch({ kind: 'sheet.setRangeStyle', sheetId: selection.sheet, range: selection.range, style: { numberFormat: code } }));
  }
  function editSheetCellFormat(_anchor: HTMLElement, selection: SheetSelection, tab = 'number'): void {
    const targetDocument = document?.id;
    const worksheet=sheets().find(item=>item.id===selection.sheet);
    const area=sheetRange(selection.range);
    const overlaps=(ref:string)=>{
      const bounds=sheetRange(ref);
      return bounds && area && bounds.start.row<=area.end.row && area.start.row<=bounds.end.row &&
        bounds.start.column<=area.end.column && area.start.column<=bounds.end.column;
    };
    const isTable=list(worksheet?.tables).some(entry=>overlaps(text(entry.range)));
    const merge=list(worksheet?.merges).find(entry=>overlaps(text(entry.reference)));
    const reason=isTable?local(['表格内不能合并单元格','Cannot merge cells in a table']):
      (selection.ranges?.length??1)>1||!merge&&!selection.range.includes(':')?local(['请选择连续的多个单元格','Select a contiguous range']):'';
    editorUI.get('xlsx').openSheetCellFormat(app, selection, cellFormatPreview(selection), style => {
      const {mergeCells,...patch}=style;
      const command=Object.keys(patch).length?editorUI.get('xlsx').styleRanges(selection,patch):undefined;
      if (typeof mergeCells==='boolean'&&!reason) {
        const commands=command?.kind==='document.batch'?list(command.commands):command?[command]:[];
        commands.push({kind:mergeCells?'sheet.mergeCells':'sheet.unmergeCells',sheetId:selection.sheet,
          range:merge?text(merge.reference):selection.range,...(mergeCells?{discardCoveredContent:false}:{})});
        return tools.dispatch({kind:'document.batch',commands});
      }
      return command ? tools.dispatch(command) : Promise.resolve();
    }, request?.signal, () => {
      const focused = window.document.activeElement;
      if (document?.id === targetDocument && sheetTarget?.sheet === selection.sheet && host.getClientRects().length
          && (focused === window.document.body || host.contains(focused)) && !window.document.querySelector('dialog[open]')) {
        sheetView?.focus();
      }
    }, tab, {merged:Boolean(merge),reason}, area && (selection.ranges?.length??1)===1 &&
      (area.end.row-area.start.row+1)*(area.end.column-area.start.column+1)<=4096
      ? async () => {
        const page=await get({view:'grid',sheet:selection.sheet,rowStart:area.start.row,columnStart:area.start.column,
          rowCount:area.end.row-area.start.row+1,columnCount:area.end.column-area.start.column+1},request?.signal);
        return list(page.content.rows).flatMap(row=>list(row.cells));
      } : undefined);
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
    if (document.format !== 'pptx') app.markTabDirty(tab, document.dirty);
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
    syncSlideSummary();
    syncSlideDraftStatus();
    pdfPageStatus.hidden = pdfZoomDown.hidden = pdfZoomUp.hidden = pdfSlider.hidden = pdfZoomStatus.hidden = document.format !== 'pdf';
    if (document.format!=='pdf') pdfReadingQuality.hidden=true;
    refreshPdfSaveStatus();
    syncPdfSelectionStatus();
    slideStatusTools.hidden = document.format !== 'pptx' || !editable;
    paintSheetPeerStatus(document);
    sheetStatusTools.hidden = document.format !== 'xlsx';
    syncWordLanguage();
    const access = document.format === 'pdf' ? obj(snapshot.pdfAccess) : {};
    const signedPdf = document.format === 'pdf' && snapshot.pdfReadOnly === 'signed';
    mode.disabled = signedPdf || document.format === 'pdf' && obj(snapshot.metadata).encrypted === true && snapshot.pdfWritableProtected !== true && !pageOrderOnly;
    if (signedPdf) mode.title = local(['已签名 PDF 以只读方式打开', 'Signed PDFs open read-only']);
    else if (pageOrderOnly) mode.title = local(['此加密 PDF 允许重新排列页面', 'This protected PDF allows page reordering']);
    else if (snapshot.pdfCertifiedFill) mode.title = local(['认证签名仅支持填写已核验的复选框，保存时追加修订','Verified checkboxes only. Save appends a revision.']);
    else if (snapshot.pdfCertifiedAnnotationsOnly === true) mode.title = local(['认证签名仅允许编辑批注', 'The certification permits annotation editing']);
    else if (document.format==='pdf' && mode.disabled) mode.title=local(['当前 PDF 凭据未授权编辑。','The current PDF credentials do not permit editing.']);
    else mode.removeAttribute('title');
    pdfPrintButton.disabled = access.print === false;
    pdfFind?.editable(editable && snapshot.pdfLegacyPageReorderOnly!==true && access.modify!==false && access.copy!==false);
    pdfCompareButton.disabled = access.copy === false;
    paintPdfCopyVerification();
    reading.hidden = editable;
    ribbon.hidden = !editable;
    slideSystem?.sync();
    workspace.dataset.editable = String(editable);
    host.dataset.officeFormat = document.format;
    closeSlideViewOptions?.();
    if (!editable && document.format === 'pptx') {
      const slides = list(obj(snapshot.presentation).slides);
      slideReadActions.replaceChildren(slideNotesButton, slideCopyReads, slideReadPresent, slidePrintButton, slideFullScreen, slideExtraView,
        ...(snapshot.modificationProtection ? [slideProtectedCopy] : []),
        ...(slides.some(item => list(item.comments).length || list(item.modernComments).length) ? [slideReviewButton] : []));
      reading.replaceChildren(findField, presentationFind, slideNavigation, pageTools, slideReadOptions, slideReadMore);
    } else if (!editable) {
      const extra = document.format === 'docx' ? [wordNavigation, wordWebLayout, wordOutlineLayout, wordTone, wordPairButton, wordPrintButton, wordCompareButton, ...(list(obj(snapshot.word).comments).length ? [wordCommentsButton] : []),
        ...(list(obj(snapshot.word).revisions).length || list(obj(snapshot.word).comments).length ? [wordReview.modeButton()] : [])] : document.format === 'xlsx'
        ? [sheetFind, ...(hasSheetAnnotations() ? [sheetAnnotations] : []),
          ...(obj(snapshot.workbook).revisionHistory ? [sheetRevisionHistory] : [])] : document.format === 'pdf'
        ? [pdfEditContent,pdfThumbnails, ...(list(snapshot.outline).length ? [pdfBookmarksButton] : []), pdfPrintButton,
          ...(hasPdfProcessScreen() ? [pdfProcessScreen] : []), pdfCompareButton, pdfProtectionButton, ...(signedPdf ? [pdfCleanupImpact] : []),
          ...(access.copy !== false && list(snapshot.attachments).length ? [pdfAttachmentButton] : []),
          ...(list(snapshot.annotationIndex).some(annotation => annotation.specialized) ? [pdfMediaButton] : []),
          ...(list(obj(snapshot.optionalContent).groups).length ? [pdfLayerButton] : [])] : [];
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
        const reply = await get({ view: 'word-field-layout', viewId:paperViewId,command: candidate });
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

  function selectWord(node?: Element, selection?: Selection | null, retained?: { start: number; end: number },
    cellRange?: WordSelection['cellRange']): void {
    if (document?.format !== 'docx' || !wordEditable() || !node) return;
    schedulePaperPositions();
    const focus = selection?.focusNode;
    const position = focus instanceof Element ? focus : focus?.parentElement;
    if (wordPapers.length && position && documentRoot.contains(position)) {
      const page = position.closest<HTMLElement>('.office-page[data-document-page]');
      const index = Number(page?.dataset.documentPage);
      if (page && wordPapers[index - 1] === page) {
        wordCaretPage = { index, scrollTop: documentRoot.scrollTop };
        paintWordPageStatus();
      }
    }
    // Keep the paper control while its date picker or the ribbon has focus.
    if (node !== documentRoot && documentRoot.contains(node)) {
      const control = node.closest<HTMLElement>('[data-word-control-id]')
        ?? (position && node.contains(position) ? position.closest<HTMLElement>('[data-word-control-id]') : null);
      const previous=focusedWordControl, previousGroup=focusedWordGroup;
      focusedWordGroup=node.closest<HTMLElement>('[data-word-group-id]')??undefined;
      focusedWordControl = control && (!selection || selection.isCollapsed ||
        control.contains(selection.anchorNode) && control.contains(selection.focusNode)) ? control : undefined;
      if(previous!==focusedWordControl||previousGroup!==focusedWordGroup) scheduleRibbon();
    }
    const field = node.closest<HTMLElement>('[data-word-field-id]:not([hidden])')
      ?? (position && node.contains(position) ? position.closest<HTMLElement>('[data-word-field-id]:not([hidden])') : null) ?? undefined;
    if (field !== focusedWordField) {
      focusedWordField?.removeAttribute('data-word-field-focused');
      focusedWordField = field;
      focusedWordField?.setAttribute('data-word-field-focused', '');
    }
    const visibleChange = node.closest<HTMLElement>('[data-word-revision-visible="true"]');
    const revision = visibleChange?.dataset.wordRevision;
    if (visibleChange && revision && revision !== wordReview.activeId) {
      // Selecting another change on the paper must move the pane's location
      // outline, but must not replace a caret or selection made by the user.
      const located = documentRoot.querySelector('[data-word-revision-located]');
      if (located && located !== visibleChange) {
        located.removeAttribute('data-word-revision-located');
        visibleChange.dataset.wordRevisionLocated = '';
      }
      wordReview.select(revision);
      scheduleRibbon();
    }
    const pictureElement = node.closest<HTMLElement>('[data-word-picture]');
    const graphicElement = node.closest<HTMLElement>('[data-word-graphic]');
    const anchor = (pictureElement ?? graphicElement)?.dataset.wordFloatingAnchor;
    const owner = node.closest<HTMLElement>('[data-paragraph]');
    const selected = anchor && !wordTextBoxParagraphs.has(owner?.dataset.paragraph ?? '')
      ? documentRoot.querySelector<HTMLElement>('[data-paragraph="' + CSS.escape(anchor) + '"]') : owner;
    const paragraph = selected?.dataset.paragraph ?? '';
    const block = wordNodes.get(paragraph);
    const find = (key: string) => wordNodes.get(node.closest<HTMLElement>('[data-word-' + key + ']')?.getAttribute('data-word-' + key) ?? '');
    const table = find('table'); const row = find('row'); const cell = find('cell');
    const picture = wordPictures.get(pictureElement?.dataset.wordPicture ?? '');
    const graphic = wordGraphics.get(graphicElement?.dataset.wordGraphic ?? '');
    const chart = graphic?.drawingKind === 'chart' ? graphic : undefined;
    const selectedNodeId = graphicElement?.dataset.wordDiagramNode;
    // Selecting a SmartArt node fires both the drawing click and a later
    // selectionchange. Reuse the target for that second notification so it
    // cannot replace the ribbon anchor of the form the user just opened.
    const priorDiagram = wordTarget.diagram;
    const diagram = graphic?.drawingKind !== 'diagram' ? undefined : !selectedNodeId ? graphic
      : priorDiagram && priorDiagram.selectedNodeId === selectedNodeId &&
        priorDiagram.drawingId === graphic.drawingId && priorDiagram.diagram === graphic.diagram &&
        wordTarget.paragraph === block ? priorDiagram : { ...graphic, selectedNodeId };
    const diagramNodeChanged = priorDiagram?.selectedNodeId !== diagram?.selectedNodeId;
    const shape = graphic?.drawingKind === 'shape' ? graphic : undefined;
    const textBox = graphic?.drawingKind === 'text-box' ? graphic : undefined;
    const floatPlane = pictureElement?.closest('[data-word-float-plane]');
    const floatingPeers = floatPlane
      ? [...floatPlane.querySelectorAll<HTMLElement>('[data-word-picture]')].map(frame => frame.dataset.wordPicture!)
      : undefined;
    if (!block && !table) return;
    const equation = equations.address(node);
    const equationElement = equation && node.closest<HTMLElement>('[data-word-equation-ordinal]');
    const equationChanged = equation?.paragraphId !== selectedEquation?.paragraphId || equation?.ordinal !== selectedEquation?.ordinal;
    if (equationChanged) {
      if (!equation) selectedTerm=undefined;
      selectedEquation = equation;
      scheduleRibbon();
    }
    let start = retained?.start ?? 0;
    let end = retained?.end ?? text(block?.text).length;
    let listRange: WordSelection['listRange'];
    let revisionRange: WordRevisionRange | undefined;
    let backward: boolean | undefined;
    if (selected && selection?.rangeCount) {
      const range = selection.getRangeAt(0);
      const containingParagraph = (node: Node) => (node instanceof Element ? node : node.parentElement)?.closest<HTMLElement>('[data-paragraph]');
      const first = containingParagraph(range.startContainer);
      const last = containingParagraph(range.endContainer);
      if (!range.collapsed && first?.dataset.paragraph && last?.dataset.paragraph
        && documentRoot.contains(first) && documentRoot.contains(last)
        && !first.closest('.word-page-story, .word-page-notes') && !last.closest('.word-page-story, .word-page-notes')) {
        backward = selection.anchorNode !== range.startContainer || selection.anchorOffset !== range.startOffset;
        revisionRange = {
          start: { paragraphId: first.dataset.paragraph, offset: editorUI.get('docx').wordSourceOffset(first, { node: range.startContainer, offset: range.startOffset }) },
          end: { paragraphId: last.dataset.paragraph, offset: editorUI.get('docx').wordSourceOffset(last, { node: range.endContainer, offset: range.endOffset }) },
        };
      }
      if (first?.dataset.paragraph === paragraph && last?.dataset.paragraph === paragraph) {
        start = Math.min(end, editorUI.get('docx').wordSourceOffset(first, { node: range.startContainer, offset: range.startOffset }));
        end = range.collapsed ? start : Math.min(end, editorUI.get('docx').wordSourceOffset(last, { node: range.endContainer, offset: range.endOffset }));
      } else if (!range.collapsed && first && last && first !== last && documentRoot.contains(first) && documentRoot.contains(last)) {
        cellRange ??= editorUI.get('docx').wordCellRange(editorUI.get('docx').wordCell(first), editorUI.get('docx').wordCell(last));
        if (!cellRange) listRange = editorUI.get('docx').selectedWordListRange(documentRoot, range, first, last);
        start = end = 0;
      }
    }
    if (cellRange) start = end = 0;
    const section = sectionAt(node) || wordSection;
    const editingBoxText = wordTextBoxParagraphs.has(paragraph);
    const activeObject = pictureElement ?? (editingBoxText ? undefined : graphicElement) ?? equationElement;
    if (!equationChanged && wordTarget.paragraph === block && wordTarget.picture === picture && wordTarget.chart === chart && wordTarget.diagram === diagram
      && wordTarget.shape === shape && wordTarget.textBox === textBox
      && wordTarget.table === table && wordTarget.cell === cell && wordTarget.start === start && wordTarget.end === end
      && wordTarget.backward === backward
      && wordTarget.revisionRange?.start.paragraphId === revisionRange?.start.paragraphId
      && wordTarget.revisionRange?.start.offset === revisionRange?.start.offset
      && wordTarget.revisionRange?.end.paragraphId === revisionRange?.end.paragraphId
      && wordTarget.revisionRange?.end.offset === revisionRange?.end.offset
      && wordTarget.listRange?.startParagraphId === listRange?.startParagraphId && wordTarget.listRange?.endParagraphId === listRange?.endParagraphId
      && wordTarget.cellRange?.startCellId === cellRange?.startCellId && wordTarget.cellRange?.endCellId === cellRange?.endCellId
      && wordTarget.cellRange?.gridRowId === cellRange?.gridRowId && wordTarget.cellRange?.gridColumn === cellRange?.gridColumn
      && wordSection === section && (!activeObject || activeObject.hasAttribute('data-selected'))
      && (!selected || selected.classList.contains('office-active-object'))) return;
    wordSection = section;
    // A keyboard selection can be followed by a toolbar click in the same
    // frame. Replace the old typing command before that click is dispatched.
    const textSelectionChanged = (start !== end || wordTarget.start !== wordTarget.end || listRange || wordTarget.listRange) &&
      (wordTarget.paragraph !== block || wordTarget.start !== start || wordTarget.end !== end ||
       wordTarget.backward !== backward || wordTarget.listRange !== listRange);
    const rangeChanged = textSelectionChanged || wordTarget.cellRange?.startCellId !== cellRange?.startCellId ||
      wordTarget.cellRange?.endCellId !== cellRange?.endCellId || wordTarget.cellRange?.gridRowId !== cellRange?.gridRowId ||
      wordTarget.cellRange?.gridColumn !== cellRange?.gridColumn;
    const selectionText = selection && !selection.isCollapsed ? editorUI.get('docx').plainWordSelection(documentRoot, selection, 'count') : '';
    // Selecting the entire manuscript includes referenced notes and text
    // frames, which need not be descendants of the on-screen DOM range.
    const bodyBlocks=revisionRange && !cellRange ? list(obj(snapshot.word).blocks) : undefined;
    const whole=!!(revisionRange && bodyBlocks && revisionRange.start.offset===0
      && revisionRange.start.paragraphId===bodyBlocks[0]?.id && revisionRange.end.paragraphId===bodyBlocks.at(-1)?.id
      && revisionRange.end.offset===text(bodyBlocks.at(-1)?.text).length);
    setWordBodyCount(wordBodyWords, selectionText, whole);
    // A caret moving inside the active body paragraph has no object or
    // cell highlights to remove. Keep the new AST target and offsets even
    // when the active DOM node survives an incremental text projection.
    const sameBodyCaret = selection?.isCollapsed && !equationChanged && !activeObject && !graphicElement
      && !cellRange && !table && !wordTarget.cellRange && !wordTarget.table && !wordTarget.picture
      && !wordTarget.chart && !wordTarget.diagram && !wordTarget.shape && !wordTarget.textBox
      && wordTarget.paragraph?.id === paragraph && selected?.classList.contains('office-active-object')
      && selected.matches('.office-page > p[data-word-paper-text]');
    Object.assign(wordTarget, { paragraph: block, picture, chart, diagram, shape, textBox,
      textBoxes: textBox ? [...wordGraphics.values()].filter(item => item.drawingKind === 'text-box') : undefined,
      floatingPeers, table, row, cell, start, end, listRange, cellRange, revisionRange, backward,
      nestedTextRange: revisionRange && [revisionRange.start,revisionRange.end].some(({paragraphId}) =>
        wordControlParagraphs.has(paragraphId) || wordTextBoxParagraphs.has(paragraphId)),
      tableMetrics: table ? editorUI.get('docx').wordTableMetrics(node.closest<HTMLTableElement>('[data-word-table]'),true) : undefined });
    if (!sameBodyCaret) {
      documentRoot.querySelector('.office-active-object')?.classList.remove('office-active-object');
      selected?.classList.add('office-active-object');
      editorUI.get('docx').paintWordCellRange(documentRoot, cellRange);
      if (cellRange && table) setWordBodyCount(wordBodyWords,selectedCellText(table));
      const previous = documentRoot.querySelector<HTMLElement>(':is([data-word-picture],[data-word-graphic],[data-word-equation-ordinal])[data-selected]');
      if (previous?.dataset.wordDiagramNode && previous !== graphicElement) editorUI.get('docx').clearDiagramNode(previous);
      previous?.removeAttribute('data-selected');
      documentRoot.querySelector('[data-word-text-edit]')?.removeAttribute('data-word-text-edit');
    }
    if (picture && pictureElement) {
      pictureElement.dataset.selected = '';
      const key = text(picture.drawingId);
      if (!originalPictures.has(key)) originalPictures.set(key,{width:number(picture.width),height:number(picture.height),rotation:number(picture.rotation)});
      placePictureTools(pictureElement);
    }
    if (graphic && graphicElement) {
      if (editingBoxText) graphicElement.dataset.wordTextEdit = '';
      else graphicElement.dataset.selected = '';
    }
    if (equationElement) equationElement.dataset.selected = '';
    syncWordLanguage();
    refreshWordRulers?.();
    // Change the editing target and the corresponding controls together.
    if ((rangeChanged || diagramNodeChanged) && !disposed && document?.mode==='edit') {
      if (ribbonFrame) cancelAnimationFrame(ribbonFrame);
      ribbonFrame=0;
      syncRibbon();
    } else scheduleRibbon();
  }
  function wordInputTarget(target: EventTarget | null): HTMLElement | undefined {
    return target instanceof Element ? target.closest<HTMLElement>('p[data-inline-editable]') ?? undefined : undefined;
  }
  let wordBoxTool: AbortController | undefined;
  function toggleWordRectangle(mode:'objects'|'cells') {
    closeWordFormatBar?.();
    wordBoxTool?.abort();
    closeWordPictureCrop(false);
    setWordFormatBrush();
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
    if (active !== 'home' && wordFormatBrush) setWordFormatBrush();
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
      if (paperInput.composing) {
        paperInput.prepareHandoff();
        event.preventDefault();
      }
      else wordControlPress={pointer:event.pointerId,revision:document.revision,repaint:!!wordControlPress?.repaint};
    }, { capture: true, signal: viewEvents.signal });
    surface.addEventListener('click', event => {
      const target = control(event);
      if (!target || event.button !== 0 || !paperInput.composing) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      const selector = target.classList.contains('office-group-trigger')
        ? 'button.office-group-trigger[aria-label="' + CSS.escape(target.getAttribute('aria-label') ?? '') + '"]'
        : target.dataset.wordStyleTile
        ? 'button[data-word-style-tile="' + CSS.escape(target.dataset.wordStyleTile) + '"]'
        : target.localName + '[aria-label="' + CSS.escape(target.getAttribute('aria-label') ?? '') + '"]';
      const interaction = paperInteraction;
      const owner = document?.id;
      app.act(async () => {
        if (!await paperInput.finish()) return;
        await pendingMutation;
        if (disposed || document?.id !== owner || interaction !== paperInteraction || !wordEditable()) return;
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
    if (document?.format !== 'docx' || event.button !== 0 || paperInput.composing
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
    setWordFormatBrush();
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
    closeWordPasteResult?.();
    const previous = wordStoryEdit;
    wordStoryEdit = undefined;
    wordBodyRange = undefined;
    wordTyping = undefined;
    wordSearch.changeStory();
    paperInteraction++;
    content();
    // Restore the old viewport first. Edits made in a story can move the
    // body selection to another page, so reveal its current position last.
    if (previous) documentRoot.scrollTo(previous.bodyScroll);
    if (previous?.bodyRange) placeWordRange?.(previous.bodyRange, true);
  }
  function wordBodyParagraphBefore(id: string): Fields | undefined {
    const siblings = editorUI.get('docx').wordBodySiblings(list(obj(snapshot.word).blocks), id);
    const previous = siblings?.[siblings.findIndex(block => block.id === id) - 1];
    return previous?.type === 'paragraph' ? previous : undefined;
  }
  const typingSession = crypto.randomUUID();
  let paperInteraction = 0;
  let paperReceipt: { revision: number; interaction: number; range: WordHistorySelection; editedParagraph?: string } | undefined;
  // Accumulate only keys waiting behind an outstanding commit, at the same
  // collapsed caret. No timer, no speculative DOM. Seal before the AST edit.
  let waitingKeys: {input:WordPaperInput; tail:Promise<void>; interaction:number; revision:number} | undefined;
  function applyWordPaperInput(input: WordPaperInput, overtype = false): void {
    // A cell selected from the inner edge has a native insertion anchor for
    // IME, while the replacement range comes from the logical cell contents.
    const selectedCell = wordTarget.cellRange;
    if (selectedCell && selectedCell.startCellId === selectedCell.endCellId
      && (input.type === 'insertText' || input.type === 'insertReplacementText') && input.text) {
      const blocks = list(wordTarget.cell?.blocks);
      const first = blocks[0], last = blocks.at(-1);
      if (!first || !last || first.id !== input.range.start.paragraphId
        || blocks.some(block => block.type !== 'paragraph' || block.parentContentControlId || !editorUI.get('docx').isWordTextEditable(list(block.runs)))) return;
      input = { ...input, targetRange: undefined, range: {
        start: { paragraphId: text(first.id), offset: 0 },
        end: { paragraphId: text(last.id), offset: text(last.text).length },
      } };
      closeWordFormatBar?.();
    }
    const canType = () => wordEditable() || wordFormsProtected() && wordControlParagraphs.has(input.range.start.paragraphId);
    if (document?.format !== 'docx' || document.mode !== 'edit' || !canType()
      || !input.type.startsWith('delete') && !['insertText', 'insertReplacementText', 'insertLineBreak', 'insertParagraph'].includes(input.type)) return;
    const protection=obj(obj(obj(snapshot.word).settings).documentProtection);
    if (protection.enforcement && protection.edit==='comments') {
      app.alert(local(['此文档仅允许编辑批注。','Only comments can be edited in this document.']));
      return;
    }
    const revision = document.revision;
    if (wordStoryEdit && !wordPageStoryParagraphs.has(input.range.start.paragraphId)) return;
    const interaction = paperInteraction;
    const anchor = input.range.start.paragraphId;
    const sameCaret = (range:WordPaperRange) => [range.start,range.end].every(point =>
      point.paragraphId === anchor && point.offset === input.range.start.offset && !point.inlinePicture
      && point.repeatedOnPage === input.range.start.repeatedOnPage && point.fragmentEnd === input.range.start.fragmentEnd);
    const plainKey = input.type === 'insertText' && !input.composed && !wordTyping && !wordStoryEdit
      && !protection.enforcement && !obj(snapshot.word).trackChanges && !wordControlParagraphs.has(anchor)
      && !wordNoteParagraphs.has(anchor) && !wordTextBoxParagraphs.has(anchor)
      && input.text.length === 1 && /^[\p{L}\p{N}]$/u.test(input.text)
      && sameCaret(input.range) && (!input.targetRange || sameCaret(input.targetRange));
    if (plainKey && waitingKeys?.tail === pendingMutation && waitingKeys.revision === revision
        && waitingKeys.interaction === interaction && sameCaret(waitingKeys.input.range) && waitingKeys.input.text.length < 64) {
      waitingKeys.input.text += input.text;
      return;
    }
    const queuedKeys = plainKey ? {input,tail:pendingMutation,interaction,revision} : undefined;
    waitingKeys = queuedKeys;
    const textAtInput = anchor === input.range.end.paragraphId ? wordNodes.get(anchor)?.text : undefined;
    let confirmedRange: WordHistorySelection | undefined;
    const makeChange = (): WordPaperChange | undefined => {
      if (waitingKeys?.input === input) waitingKeys = undefined;
      if (!document || !canType()) return;
      const original = document.revision === revision;
      const receipt = paperReceipt?.revision === document.revision ? paperReceipt : undefined;
      const previous = receipt?.interaction === interaction ? receipt : undefined;
      const unchanged = receipt?.editedParagraph && receipt.editedParagraph !== anchor
        && textAtInput !== undefined && wordNodes.get(anchor)?.text === textAtInput;
      if (!confirmedRange && !original && !previous && !unchanged) {
        throw new Error(local(['排版已更新，请重新定位后输入。', 'The document changed. Place the cursor again to continue editing.']));
      }
      const before = confirmedRange ?? (original || unchanged ? input.range : previous?.range);
      const edit = before && editorUI.get('docx').planWordPaperEdit({
        app, word:obj(snapshot.word), paragraphs, typing:wordTyping, storyActive:!!wordStoryEdit,
        inTable:!!wordTarget.table, markup:wordReview.mode==='markup', overtype,
      }, input, before, original ? input.targetRange : undefined);
      if (!edit || !before) return;
      return {
        command: edit.command, selection: { before, after: edit.after },
        ...(plainKey && input.text.length > 1 ? {typingCount:input.text.length} : {}),
        ...(input.type==='insertText' && !input.composed ? {typingGroup:typingSession+':'+interaction} : {}),
        canRestore: () => interaction === paperInteraction && documentRoot.contains(window.document.activeElement),
        committed: revision => {
          const editedParagraph = edit.command.kind === 'word.editTextSelection' ? before.start.paragraphId : undefined;
          paperReceipt = { revision, interaction, range: edit.after, editedParagraph };
          if (wordTyping && interaction === paperInteraction) {
            wordTyping = { ...edit.after.start, format: wordTyping.format };
            scheduleRibbon();
          }
        },
      };
    };
    // During an IME session the native marked range owns the DOM. The
    // watcher defers reloads, so reconcile the committed text only once, when
    // composition finishes. Never resubmit a stale command or a candidate.
    const finishComposition = async () => {
      if (!document || disposed) return;
      if (document.revision !== revision) return makeChange();
      const status = await app.api<View & {wordPositionChanges?:readonly WordPositionChange[]}>(
        'document.status', {...scope,wordFromRevision:revision});
      if (disposed || !document) return;
      if (status.revision === revision && document.revision === revision) return makeChange();
      const changes = status.wordPositionChanges;
      const mapped = changes && editorUI.get('docx').mapWordComposition(input.range, changes);
      if (document.revision === revision && !paperInput.composing)
        await load(true, undefined, changes && {from:revision, to:status.revision, changes});
      const current = mapped && wordNodes.get(mapped.start.paragraphId)?.text;
      if (!mapped || !document || disposed || !canType() || document.revision !== status.revision
        || paperInput.composing || typeof textAtInput !== 'string' || typeof current !== 'string'
        || mapped.end.offset > current.length
        || current.slice(mapped.start.offset,mapped.end.offset) !== textAtInput.slice(input.range.start.offset,input.range.end.offset)) {
        throw new Error(local(['输入期间选区已更改。文字已保留，请重新选择插入位置。',
          'The selection changed during composition. Your text has been kept. Select a new insertion point.']));
      }
      confirmedRange = mapped;
      return makeChange();
    };
    app.act(async () => {
      try {
        const commit = applyCommand({}, undefined, undefined, undefined, undefined, undefined, input.composed ? finishComposition : makeChange);
        if (queuedKeys) queuedKeys.tail = pendingMutation;
        await commit;
      }
      catch (error) {
        if (input.text) {
          unsentWordText.set(tab, (unsentWordText.get(tab) ?? '') + input.text);
          wordRecovery.hidden = false;
        }
        throw error;
      }
    });
  }
  let paperInput: ReturnType<typeof bindWordPaperInput>;
  function staticWordInputRange(paragraph: HTMLElement, fallback: number): { start: number; end: number } {
    const selection = window.getSelection();
    if (selection?.rangeCount) {
      const range = selection.getRangeAt(0);
      if (paragraph.contains(range.startContainer) && paragraph.contains(range.endContainer)) {
        return {
          start: editorUI.get('docx').wordSourceOffset(paragraph, { node: range.startContainer, offset: range.startOffset }),
          end: editorUI.get('docx').wordSourceOffset(paragraph, { node: range.endContainer, offset: range.endOffset }),
        };
      }
    }
    return { start: fallback, end: fallback };
  }
  function wordTextMutation(paragraphId: string, original: string, value: string): Fields | undefined {
    if (original === value) return undefined;
    const changed = textReplacement(original, value);
    return { kind: 'word.editTextSelection', paragraphId, startOffset: changed.start, endOffset: changed.end, text: changed.text };
  }
  function continueWordInput(commands: Fields[], paragraphId: string, offset: number, before: WordHistorySelection): void {
    app.act(async () => {
      await applyCommand({ command: commands.length === 1 ? commands[0] : { kind: 'document.batch', commands } }, undefined,
        { before, after: editorUI.get('docx').wordParagraphSelection(paragraphId,offset,offset) });
      const target = documentRoot.querySelector<HTMLElement>('p[data-paragraph="' + CSS.escape(paragraphId) + '"][data-inline-editable]');
      if (!target || !wordEditable()) return;
      const page = Number(target.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
      if (page > 0 && page !== wordPage) openPage?.(page);
      target.scrollIntoView({ block: 'nearest' });
      editWordParagraph(target, undefined, { start: offset, end: offset });
    });
  }
  function editWordParagraph(paragraph: HTMLElement, insert?: string, retained?: { start: number; end: number }): void {
    const id = paragraph.dataset.paragraph;
    const block = id && wordNodes.get(id);
    if (!id || !block || document?.format !== 'docx' || !wordEditable()) return;
    const original = text(block.text);
    const fallback = Math.min(original.length, wordCarets.get(paragraph) ?? (paragraph.dataset.wordFragmentStart ? editorUI.get('docx').wordFragmentStart(paragraph) : original.length));
    const range = retained ?? staticWordInputRange(paragraph, fallback);
    let before = editorUI.get('docx').wordParagraphSelection(id,range.start,range.end);
    let after = before;
    let typingStarted = insert !== undefined;
    const tracked = obj(snapshot.word).trackChanges === true;
    inlineText(paragraph, app.tr('paragraph'), original, value => {
      const change = tracked ? { kind: 'word.setParagraph', paragraphId: id, runs: replaceRunText(list(block.runs), value) }
        : wordTextMutation(id, original, value);
      if (change) app.act(() => applyCommand({ command: change }, undefined, { before, after }));
    }, { ...range, insert }, { beforeInput(start,end) {
      if (typingStarted) return;
      typingStarted = true;
      before = editorUI.get('docx').wordParagraphSelection(id,start,end);
    }, input(event, editor) {
      if (!tracked) editorUI.get('docx').correctWordOnInput(app, editor, event, offset => editorUI.get('docx').wordProofingLocale(block, offset, defaultWordLocale()));
    }, select(start, end) {
      after = editorUI.get('docx').wordParagraphSelection(id,start,end);
    }, key(event, editor, cancel) {
      if (tracked || event.altKey || event.ctrlKey || event.metaKey) return false;
      const start = editor.selectionStart;
      const end = editor.selectionEnd;
      if (event.key === 'Enter' && event.shiftKey) {
        editor.setRangeText('\n', start, end, 'end');
        editor.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertLineBreak', data: '\n' }));
        return true;
      }
      const typed = wordTextMutation(id, original, editor.value);
      const commands = typed ? [typed] : [];
      if (event.key === 'Enter' && !event.shiftKey) {
        const nextId = editorUI.get('docx').newWordParagraphId();
        commands.push({ kind: 'word.splitAtSelection', paragraphId: id, startOffset: start, endOffset: end, newParagraphId: nextId });
        cancel();
        continueWordInput(commands, nextId, 0, typed ? before : editorUI.get('docx').wordParagraphSelection(id,start,end));
        return true;
      }
      if (event.key === 'Backspace' && start === 0 && end === 0) {
        const previous = wordBodyParagraphBefore(id);
        const previousId = text(previous?.id);
        if (!previousId || !editorUI.get('docx').isWordTextEditable(list(previous?.runs))) return false;
        commands.push({ kind: 'word.joinParagraphs', paragraphId: previousId, nextParagraphId: id });
        cancel();
        continueWordInput(commands, previousId, text(previous?.text).length, typed ? before : editorUI.get('docx').wordParagraphSelection(id,start,end));
        return true;
      }
      return false;
    } });
  }
  host.addEventListener('focusin', event => {
    if (!(event.target instanceof Element)) return;
    selectWord(event.target);
    if (wordEditable() && event.target.matches('[data-word-picture][data-selected]')) {
      const members=grouping.ids();
      const multi=members.length>1 && members.includes(event.target.getAttribute('data-word-picture')!);
      syncRibbon();
      officeRibbon.activate(multi?'word-shapes':'picture');
    }
  });
  function documentReferenceAt(target: Element): Extract<ConversationReference, { kind: 'document' }> | undefined {
    if (!document || document.mode !== 'edit') return;
    let anchor: OfficeAnchor;
    if (document.format === 'docx') {
      const selection = window.getSelection();
      const point = (node: Node | null, offset: number) => {
        const paragraph = (node instanceof Element ? node : node?.parentElement)?.closest<HTMLElement>('[data-paragraph]');
        return paragraph?.dataset.paragraph && documentRoot.contains(paragraph) && node
          ? { paragraphId: paragraph.dataset.paragraph, offset: editorUI.get('docx').wordSourceOffset(paragraph, { node, offset }) } : undefined;
      };
      const range = selection?.rangeCount && !selection.isCollapsed ? selection.getRangeAt(0) : undefined;
      const start = range && point(range.startContainer, range.startOffset);
      const end = range && point(range.endContainer, range.endOffset);
      const table = target.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable;
      const cells = wordTarget.cellRange;
      const selected = target.closest<HTMLElement>('[data-word-picture],[data-word-graphic],[data-word-cell],[data-paragraph]');
      const node = selected && (selected.dataset.wordPicture || selected.dataset.wordGraphic || selected.dataset.wordCell || selected.dataset.paragraph);
      if (start && end) {
        anchor = { format: 'docx', start, end };
      } else if (cells && table === wordTarget.table?.id) {
        anchor = { format: 'docx', tableId: table, nodes: [cells.startCellId, cells.endCellId] };
      } else if (node) {
        anchor = { format: 'docx', nodes: [node], tableId: table };
      } else return;
      if (wordReview.projection !== 'markup') anchor.reviewMode = wordReview.projection;
    } else if (document.format === 'xlsx') {
      if (!sheetTarget) return;
      const formula = target.matches('.worksheet-formula-input');
      const cell = target.closest<HTMLElement>('td[data-cell]');
      if (formula) {
        anchor = { format: 'xlsx', sheet: sheetTarget.sheet, ranges: [sheetTarget.cell] };
      } else if (cell?.dataset.cell) {
        const row = Number(cell.dataset.row), column = Number(cell.dataset.column);
        const ranges = sheetTarget.ranges?.length ? sheetTarget.ranges : [sheetTarget.range];
        const withinSelection = ranges.some(value => {
          const range = sheetRange(value);
          return range && row >= range.start.row && row <= range.end.row
            && column >= range.start.column && column <= range.end.column;
        });
        anchor = { format: 'xlsx', sheet: sheetTarget.sheet, ranges: withinSelection ? [...ranges] : [cell.dataset.cell] };
      } else return;
    } else if (document.format === 'pptx') {
      const surface = target.closest<HTMLElement>('.slide-surface[data-document-page]');
      const slideId = surface?.dataset.slideId;
      if (!slideId) return;
      const clicked = target.closest<HTMLElement>('[data-slide-shape]');
      const clickedId = clicked?.dataset.slideShape;
      const selection = slideNativeSelection();
      const selected = selection?.slideId === slideId && (!clickedId || selection.ids.includes(clickedId)) ? selection : undefined;
      const canvasRange = clicked && slideCanvasTextSelection(clicked, slideId);
      const range = canvasRange || selected?.range;
      const ids = canvasRange ? [canvasRange.shapeId] : selected?.ids.length ? selected.ids : clickedId ? [clickedId] : [];
      if (!ids.length) return;
      const cell = target.closest<HTMLElement>('[data-slide-cell]')?.dataset.slideCell ?? selected?.cell;
      anchor = { format: 'pptx', slideId, shapes: ids, cell,
        ...(range ? { range: { shapeId: range.shapeId, start: range.start, end: range.end } } : {}) };
    } else {
      const selected = pdfNativeTextSelection();
      const address = (value: Fields | undefined) => {
        const explicit = obj(value?.editTarget);
        if (Object.keys(explicit).length) return explicit;
        const selection = obj(value?.astSelection);
        if (typeof selection.nodeId === 'string') return selection;
        const keys = ['id', 'key', 'objectRef', 'ref', 'name', 'resourceId', 'streamObjectNumber', 'streamGenerationNumber', 'operatorIndex', 'paintOrder', 'formName',
          'nodeId', 'documentId', 'revision', 'occurrenceId'];
        return Object.fromEntries(keys.flatMap(key => value?.[key] === undefined ? [] : [[key, value[key]]]));
      };
      const targets: NonNullable<Extract<OfficeAnchor, { format: 'pdf' }>['targets']> =
        (pdfTarget.objects ?? []).map(item => ({ type: item.kind, address: address(item.value) }));
      if (pdfTarget.nativeTextRange) for (const endpoint of ['anchor', 'focus'] as const) {
        const point = pdfTarget.nativeTextRange[endpoint];
        targets.push({ type: 'text-' + endpoint, address: { ...address(point.item), offset: point.offset } });
      }
      for (const [kind, value] of [['text', selected ? undefined : pdfTarget.text], ['annotation', pdfTarget.annotation],
        ['field', pdfTarget.field], ['image', pdfTarget.image], ['path', pdfTarget.path], ['form', pdfTarget.form]] as const) {
        if (value) targets.push({ type: kind, address: address(value) });
      }
      if (selected) targets.push({ type: 'text', address: selected.target });
      if (!targets.length && !pdfTarget.selectedArea && !target.closest('[data-document-page]')) return;
      if (!targets.some(item => typeof item.address.nodeId === 'string')) {
        const page = list(snapshot.pageSizes).find(item => item.pageNumber === pdfTarget.page);
        const address = obj(page?.astSelection);
        if (typeof address.nodeId === 'string') targets.push({ type: 'page', address });
      }
      const box = pdfTarget.objects?.[0]?.bounds;
      anchor = { format: 'pdf', page: pdfTarget.page, targets, text: selected?.range, rect: pdfTarget.box ?? (box ?
        { x: box[0], y: box[1], width: box[2] - box[0], height: box[3] - box[1] } : undefined) };
    }
    return { kind: 'document', documentId: id, revision: document.revision, version: document.version, anchor };
  }

  function addDocumentReference(value: Extract<ConversationReference, { kind: 'document' }>): Promise<void> {
    return app.addConversationReferences([value]);
  }

  function revealDocumentReference(): void {
    if (!document) return;
    const value = app.takeDocumentReference(id);
    if (!value) return;
    if (value.revision !== document.revision || (value.version && value.version !== document.version)) {
      app.showReferenceExcerpt(value, true);
      return;
    }
    const anchor = value.anchor;
    if (anchor.format === 'xlsx') {
      const [first, ...additional] = anchor.ranges.flatMap(address => sheetRange(address) ?? []);
      if (!first || !sheetView) { app.showReferenceExcerpt(value, true); return }
      sheetView.restoreSelection({ sheet: anchor.sheet, active: first.start, origin: first.start, extent: first.end, additional });
    } else if (anchor.format === 'pptx') {
      if (!jumpToNativeSlide(anchor.slideId)) { app.showReferenceExcerpt(value, true); return }
      restoreSlideNativeSelection({ slideId: anchor.slideId, ids: anchor.shapes, cell: anchor.cell,
        range: anchor.range && { slideId: anchor.slideId, ...anchor.range } });
    } else if (anchor.format === 'pdf') {
      if (anchor.rect) pdfReader?.showOcrRegion(anchor.page,
        [anchor.rect.x, anchor.rect.y, anchor.rect.x + anchor.rect.width, anchor.rect.y + anchor.rect.height]);
      else pdfReader?.jump(anchor.page);
    } else {
      const fragment = (point: NonNullable<typeof anchor.start>, end = false) => {
        const nodes = [...documentRoot.querySelectorAll<HTMLElement>(`[data-paragraph="${CSS.escape(point.paragraphId)}"]`)];
        return nodes.find(node => point.offset >= editorUI.get('docx').wordFragmentStart(node) && (point.offset < editorUI.get('docx').wordFragmentEnd(node) || end && point.offset === editorUI.get('docx').wordFragmentEnd(node)))
          ?? nodes.at(-1);
      };
      const start = anchor.start && fragment(anchor.start);
      const end = anchor.end && fragment(anchor.end, true);
      const ids = anchor.nodes ?? [];
      const node = start ?? [...documentRoot.querySelectorAll<HTMLElement>('[data-paragraph],[data-word-cell],[data-word-picture],[data-word-graphic]')]
        .find(item => [item.dataset.paragraph, item.dataset.wordCell, item.dataset.wordPicture, item.dataset.wordGraphic].some(id => id && ids.includes(id)));
      if (!node) { app.showReferenceExcerpt(value, true); return }
      const page = Number(node.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
      if (page) openPage?.(page);
      node.scrollIntoView({ block: 'nearest' });
      if (start && end && anchor.start && anchor.end) {
        const a = editorUI.get('docx').wordTextPoint(start, anchor.start.offset), b = editorUI.get('docx').wordTextPoint(end, anchor.end.offset);
        window.getSelection()?.setBaseAndExtent(a.node, a.offset, b.node, b.offset);
      }
      if (wordEditable()) selectWord(node, window.getSelection());
    }
  }
  function wordBodyParagraph(node: Node | null): HTMLElement | undefined {
    const paragraph = (node instanceof Element ? node : node?.parentElement)?.closest<HTMLElement>('p[data-paragraph], [data-word-paper-text]');
    return paragraph && documentRoot.contains(paragraph) && (!paragraph.closest('.word-page-notes') || wordNoteParagraphs.has(paragraph.dataset.paragraph ?? ''))
      ? paragraph : undefined;
  }

  function visibleWordAnchor(rect: DOMRect): DOMRect | undefined {
    const viewport = documentRoot.getBoundingClientRect();
    const left = Math.max(rect.left, viewport.left);
    const top = Math.max(rect.top, viewport.top);
    const right = Math.min(rect.right, viewport.right);
    const bottom = Math.min(rect.bottom, viewport.bottom);
    if (right >= left && bottom > top && documentRoot.isConnected) return new DOMRect(left, top, right - left, bottom - top);
  }

  function mountWordNoteParagraphs(pages: HTMLElement[], word: Fields): void {
    const editable = wordEditable() && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true;
    const notes = new Map(['footnote', 'endnote'].flatMap(type => list(word[type + 's'])
      .map(note => [type + ':' + text(note.id), list(note.blocks).filter(block => block.type === 'paragraph' && block.inParagraph !== true)] as const)));
    for (const page of pages) for (const node of page.querySelectorAll<HTMLElement>('[data-word-note-paragraph]')) {
      delete node.dataset.inlineEditable;
      if (!editable) { delete node.dataset.wordPaperText; continue }
      const key = node.closest<HTMLElement>('[data-word-note-key]')?.dataset.wordNoteKey ?? '';
      const [noteType, noteId] = key.split(':');
      const paragraph = Number(node.dataset.wordNoteParagraph);
      const block = notes.get(key)?.[paragraph];
      if (!block || !noteId || (noteType !== 'footnote' && noteType !== 'endnote')) continue;
      const id = editorUI.get('docx').wordNoteParagraphId(noteType, noteId, paragraph);
      node.dataset.paragraph = id;
      node.dataset.wordPaperText = '';
      wordNodes.set(id, { ...block, id });
      wordNoteParagraphs.set(id, { noteType, noteId, paragraph });
    }
  }

  function wordQuickSelection(event?: MouseEvent, context = false, includeCaret = false): WordQuickSelection | undefined {
    if (!wordEditable() || document?.format !== 'docx') return;
    const active = window.document.activeElement;
    const inline = event ? event.target : active;
    if (inline instanceof HTMLTextAreaElement && inline.matches('.document-inline-input') && documentRoot.contains(inline)) {
      const owner = wordBodyParagraph(inline);
      const id = owner?.dataset.paragraph;
      const paragraph = id && wordNodes.get(id);
      if (!id || !paragraph) return;
      const start = inline.selectionStart, end = inline.selectionEnd;
      const rect = inline.getBoundingClientRect();
      const x = event ? Math.max(0, Math.min(rect.width - 1, event.clientX - rect.left)) : 0;
      const y = event ? Math.max(0, Math.min(rect.height - 1, event.clientY - rect.top)) : 0;
      const source = { ...paragraph, text: inline.value,
        runs: replaceRunText(list(paragraph.runs), inline.value) };
      return { range: { ...editorUI.get('docx').wordParagraphSelection(id, start, end), backward: inline.selectionDirection === 'backward' },
        parts: [{ paragraph: source, start, end }], plain: inline.value.slice(start, end), html: '',
        anchor: () => {
          if (!inline.isConnected) return;
          const current = inline.getBoundingClientRect();
          return visibleWordAnchor(new DOMRect(current.left + x, current.top + y, 1, 14));
        } };
    }
    const live = window.getSelection();
    let source = live?.rangeCount ? live.getRangeAt(0) : undefined;
    if (context && event && (!source || source.collapsed || event.button === 2 && ![...source.getClientRects()].some(rect =>
      event.clientX >= rect.left - 1 && event.clientX <= rect.right + 1 && event.clientY >= rect.top && event.clientY <= rect.bottom))) {
      const caret = window.document.caretRangeFromPoint(event.clientX, event.clientY);
      if (!caret || !wordBodyParagraph(caret.startContainer)) return;
      source = caret;
      live?.setBaseAndExtent(caret.startContainer, caret.startOffset, caret.startContainer, caret.startOffset);
    }
    if (!source || !context && !includeCaret && source.collapsed) return;
    const first = wordBodyParagraph(source.startContainer), last = wordBodyParagraph(source.endContainer);
    if (!first?.dataset.paragraph || !last?.dataset.paragraph) return;
    const firstId = first.dataset.paragraph, lastId = last.dataset.paragraph;
    const start = editorUI.get('docx').wordSourceOffset(first, { node: source.startContainer, offset: source.startOffset });
    const end = editorUI.get('docx').wordSourceOffset(last, { node: source.endContainer, offset: source.endOffset });
    const selected = source.cloneRange();
    const backward = live?.direction === 'backward';
    const ids = firstId === lastId ? [firstId] : [...new Set([...documentRoot.querySelectorAll<HTMLElement>('p[data-paragraph]')]
      .filter(node => wordBodyParagraph(node) === node && selected.intersectsNode(node)).map(node => node.dataset.paragraph!))];
    const parts = ids.flatMap(paragraphId => {
      const paragraph = wordNodes.get(paragraphId);
      if (!paragraph) return [];
      const from = paragraphId === firstId ? start : 0;
      const to = paragraphId === lastId ? end : text(paragraph.text).length;
      return from < to || selected.collapsed ? [{ paragraph, start: from, end: to }] : [];
    });
    if (!parts.length) return;
    return { range: editorUI.get('docx').wordPaperSelection(documentRoot) ?? { start: { paragraphId: firstId, offset: start }, end: { paragraphId: lastId, offset: end }, backward },
      parts, plain: editorUI.get('docx').plainWordSelection(documentRoot, live), html: editorUI.get('docx').wordClipboardMarkup(live, wordNodes),
      anchor: () => {
        const rectangles = [...selected.getClientRects()].filter(rect => rect.width > 0 && rect.height > 0);
        const rect = backward ? rectangles[0] : rectangles.at(-1);
        return rect && visibleWordAnchor(rect);
      } };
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
        await applyCommand({ command: native }, undefined, { before: range, after: range });
        if (reopen) showWordFormatBar();
      } finally {
        if (wordHistorySelection === range) wordHistorySelection = undefined;
      }
    });
  }

  function wordSelectionDialogs(selection: WordQuickSelection) {
    const word = obj(snapshot.word);
    if (obj(obj(word.settings).documentProtection).enforcement === true || !selection.plain || !wordEditable()) return [];
    const {start,end}=selection.range;
    const paragraph=wordNodes.get(start.paragraphId);
    if (!paragraph) return [];
    const {aligned}=editorUI.get('docx').wordFormattingTarget(list(word.blocks),paragraph,selection.range,start.offset,end.offset);
    const formatting=editorUI.get('docx').wordRunFormatting(selection.parts);
    const selectedTools=wordQuickTools(selection);
    const target={...wordView,tools:selectedTools};
    const mac=navigator.platform.startsWith('Mac');
    const dialogs:MenuAction[]=[];
    if (formatting.canFormat) dialogs.push({label:local(['字体','Font']),icon:'type',shortcut:mac?'⌘D':'Ctrl+D',
      run:()=>editorUI.get('docx').wordFontSettings(target,formatting,selection.plain,word).launcher.click()});
    if (aligned.length && aligned.length>=selection.parts.length) dialogs.push({label:local(['段落','Paragraph']),icon:'pilcrow',
      shortcut:mac?'⌥⌘M':'Ctrl+Alt+M',run:()=>editorUI.get('docx').wordParagraphSettings(target,aligned).click()});
    if (formatting.canFormat && start.paragraphId===end.paragraphId && word.trackChanges!==true)
      dialogs.push({label:local(['超链接','Hyperlink']),icon:'link',shortcut:mac?'⌘K':'Ctrl+K',run:()=>
        editorUI.get('docx').openWordLink(selectedTools,documentRoot,word,{paragraph,start:start.offset,end:end.offset},holdWordColorTarget(),wordView.wordLinkLocation?.())});
    return dialogs;
  }
  function selectionPainter(selection: WordQuickSelection,persistent=false) {
    if (obj(obj(obj(snapshot.word).settings).documentProtection).enforcement === true) return;
    const part = selection.parts[0];
    const sample = part?.paragraph && editorUI.get('docx').wordFormatSample(part.paragraph,part.start,part.end);
    if (sample) return () => app.act(async () => {
      if (persistent && wordFormatBrush?.persistent && !wordFormatBrush.marker) { setWordFormatBrush(); return }
      if (await prepareWordQuickAction(selection)) setWordFormatBrush({ ...sample, persistent });
    });
  }

  function wordQuickFormatToolbar(selected: WordQuickSelection, word: Fields): HTMLElement | undefined {
    const clipboard = wordClipboardSelection(selected.range);
    const write = (operation: () => Promise<void>) => app.act(async () => {
      closeWordFormatBar?.();
      if (await prepareWordQuickAction(selected)) await operation();
    });
    return editorUI.get('docx').wordSelectionFormatBar(wordQuickTools(selected, true), selected.parts, word, {
      ribbon:tools, typography:wordTypography, previewFont:previewWordFont, previewColor:previewWordColor, hold:holdWordColorTarget,
      copy:() => app.act(() => copyWordText(selected.plain, selected.html, selected.range)),
      cut:clipboard && (() => write(() => cutWord(clipboard,selected,selected.range))),
      paste:clipboard && (() => write(() => pasteWord(editorUI.get('docx').defaultWordPaste(app),undefined,clipboard,selected.range))),
      options:anchor => app.act(() => wordPasteSpecial(anchor,true,selected)),
      available:clipboard && editorUI.get('docx').wordPasteFormats(!wordLocalPaste(selected.range)).then(value=>value?.any), paint:selectionPainter(selected),
    });
  }

  function showWordFormatBar(event?: MouseEvent): void {
    closeWordFormatBar?.();
    if (document?.format !== 'docx' || wordTarget.cellRange || pictureCrop || wordFormatBrush) return;
    const word = obj(snapshot.word);
    const protection = obj(obj(word.settings).documentProtection);
    if (protection.enforcement===true && protection.edit!=='readOnly') return;
    const selected = wordQuickSelection(event);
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

  function showWordTableSelectionTools(): void {
    closeWordFormatBar?.();
    const word = obj(snapshot.word);
    if (!wordEditable() || word.trackChanges === true || obj(obj(word.settings).documentProtection).enforcement === true) return;
    const toolbar = editorUI.get('docx').wordTableSelectionToolbar(tools, wordTarget, word, previewTableBorder, wordTablePen);
    if (!toolbar) return;
    const anchor = () => {
      const first = [...documentRoot.querySelectorAll<HTMLElement>('[data-word-cell-selected]')]
        .find(cell => visibleWordAnchor(cell.getBoundingClientRect()));
      const bounds = first?.getBoundingClientRect();
      return bounds && visibleWordAnchor(new DOMRect(bounds.left + 12, bounds.top - 22, Math.max(4, bounds.width - 24), bounds.height + 44));
    };
    if (anchor()) closeWordFormatBar = app.popups.toolbar(anchor, toolbar,
      () => { closeWordFormatBar = undefined }, undefined, documentRoot);
  }

  function selectedCellText(table:Fields):string {
    const chosen=new Set(editorUI.get('docx').wordTableCells(documentRoot,text(table.id))
      .filter(cell=>cell.hasAttribute('data-word-cell-selected')).map(cell=>cell.dataset.wordCell));
    const contents=(block:Fields):string=>block.type==='table'
      ? list(block.rows).flatMap(row=>list(row.cells).flatMap(cell=>list(cell.blocks).map(contents))).join('\n')
      : text(block.text);
    return list(table.rows).flatMap(row=>list(row.cells).filter(cell=>chosen.has(text(cell.id)))
      .flatMap(cell=>list(cell.blocks).map(contents))).join('\n');
  }
  function selectWordCells(cell: HTMLTableCellElement, range: NonNullable<WordSelection['cellRange']>): void {
    documentRoot.focus({ preventScroll: true });
    window.getSelection()?.removeAllRanges();
    const paragraph = editorUI.get('docx').wordCellParagraph(cell);
    if (range.startCellId === range.endCellId && paragraph?.hasAttribute('data-word-paper-text')
      && !cell.closest('[data-word-repeated-header]')) window.getSelection()?.collapse(paragraph, 0);
    selectWord(paragraph ?? cell, undefined, { start: 0, end: 0 }, range);
  }

  function selectWordTablePart(scope: 'cell' | 'row' | 'column' | 'table'): void {
    if (!wordEditable() || !wordTarget.table || !wordTarget.cell) return;
    const cells = editorUI.get('docx').wordTableCells(documentRoot, text(wordTarget.table.id));
    const cell = cells.find(node => node.dataset.wordCell === wordTarget.cell?.id);
    if (!cell) return;
    const column = Number(cell.dataset.wordColumn);
    const row = cell.closest('[data-word-row]')?.getAttribute('data-word-row');
    const selected = cells.filter(node => {
      if (scope === 'cell') return node === cell;
      if (scope === 'row') return node.closest('[data-word-row]')?.getAttribute('data-word-row') === row;
      const left = Number(node.dataset.wordColumn);
      return scope === 'table' || left <= column && column < left + node.colSpan;
    });
    const range = editorUI.get('docx').wordCellRange(selected[0], selected.at(-1), true);
    if (range) {
      selectWordCells(cell, scope === 'column' ? { ...range, gridColumn: column }
        : scope === 'row' && row ? { ...range, gridRowId: row } : range);
      showWordTableSelectionTools();
    }
  }

  function enterWordTableCell(cell: HTMLTableCellElement): void {
    const paragraph = editorUI.get('docx').wordCellParagraph(cell);
    if (paragraph?.dataset.paragraph && placeWordRange?.(editorUI.get('docx').wordParagraphSelection(paragraph.dataset.paragraph, 0, 0), true)) return;
    const target = paragraph ?? cell;
    selectWord(target);
    if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
    target.focus({ preventScroll: true });
    target.scrollIntoView({ block: 'nearest' });
  }

  function clearWordCells(): void {
    const range = wordTarget.cellRange;
    const tableId = text(wordTarget.table?.id);
    if (!range || !tableId || !wordEditable()) return;
    const word = obj(snapshot.word);
    if (word.trackChanges === true || obj(obj(word.settings).documentProtection).enforcement === true) {
      app.alert(local(['修订或保护已开启，无法清空所选单元格。', 'Tracking or protection prevents clearing the selected cells.']));
      return;
    }
    const selected = editorUI.get('docx').wordTableCells(documentRoot, tableId).filter(cell => cell.hasAttribute('data-word-cell-selected'));
    const ids = new Set(selected.map(cell => cell.dataset.wordCell!));
    if (!ids.has(range.startCellId) || !ids.has(range.endCellId)) return;
    // Use the selection only to identify cells. Validate all AST paragraphs
    // before sending a single undoable edit, including any nested tables.
    const ranges: Fields[] = [];
    function collect(blocks: Fields[]): boolean {
      for (const block of blocks) {
        if (block.type === 'table') {
          for (const row of list(block.rows)) for (const cell of list(row.cells)) {
            if (!collect(list(cell.blocks))) return false;
          }
          continue;
        }
        if (block.type !== 'paragraph' || !block.id || block.parentContentControlId || list(block.reviewMarkers).length) return false;
        const value = text(block.text);
        if (!value) continue;
        if (!editorUI.get('docx').isWordTextEditable(list(block.runs))) return false;
        ranges.push({ paragraphId: text(block.id), startOffset: 0, endOffset: value.length, expected: value });
      }
      return true;
    }
    for (const id of ids) {
      const cell = wordNodes.get(id);
      if (!cell || !collect(list(cell.blocks))) {
        app.alert(local(['所选单元格包含不可编辑的内容，未清除任何文字。', 'The selection contains non-editable content. No text was cleared.']));
        return;
      }
    }
    if (ranges.length) command({ command: { kind: 'word.replaceFoundRanges', replacement: '', ranges, keepEmptyFormat: true } });
  }

  function wordTableSelectionKey(event: KeyboardEvent): boolean {
    const range = wordTarget.cellRange;
    const tableId = text(wordTarget.table?.id);
    if (!range || !tableId || !wordEditable() || event.target !== documentRoot || event.metaKey || event.ctrlKey || event.altKey) return false;
    const key = event.key;
    const arrow = key === 'ArrowLeft' || key === 'ArrowRight' || key === 'ArrowUp' || key === 'ArrowDown';
    if (!arrow && key !== 'Tab' && (event.shiftKey || !['Enter', 'Escape', 'Delete', 'Backspace'].includes(key))) return false;
    const cells = editorUI.get('docx').wordTableCells(documentRoot, tableId);
    const start = cells.find(cell => cell.dataset.wordCell === range.startCellId);
    const end = cells.find(cell => cell.dataset.wordCell === range.endCellId);
    if (!start || !end) return false;
    if (key === 'Escape' && closeWordFormatBar) {
      closeWordFormatBar();
      return true;
    }
    if (key === 'Delete' || key === 'Backspace') {
      if (!event.repeat) clearWordCells();
      return true;
    }
    if (key === 'Enter' || key === 'Escape') {
      closeWordFormatBar?.();
      enterWordTableCell(start);
      return true;
    }
    if (key === 'Tab') {
      const direction = event.shiftKey ? -1 : 1;
      const anchor = event.shiftKey ? start : end;
      closeWordFormatBar?.();
      enterWordTableCell(cells[cells.indexOf(anchor) + direction] ?? anchor);
      return true;
    }
    if (arrow) {
      const rows = list(wordTarget.table?.rows).map(row => text(row.id));
      const next = editorUI.get('docx').wordAdjacentTableCell(cells, rows, end, key);
      if (!next) return true;
      closeWordFormatBar?.();
      if (event.shiftKey) {
        const extended = editorUI.get('docx').wordCellRange(start, next, true);
        if (extended) {
          selectWordCells(next, extended);
          next.scrollIntoView({ block: 'nearest', inline: 'nearest' });
          showWordTableSelectionTools();
        }
      } else enterWordTableCell(next);
    }
    return true;
  }

  function installWordTextDrag(signal: AbortSignal): void {
    const writable = (id: string) => wordNodes.has(id) && !wordPageStoryParagraphs.has(id) && !wordNoteParagraphs.has(id)
      && !wordTextBoxParagraphs.has(id) && !wordControlParagraphs.has(id) && editorUI.get('docx').isWordTextEditable(list(wordNodes.get(id)?.runs));
    editorUI.get('docx').mountWordTextDrag(documentRoot, signal, {
      start: () => {
        const word = obj(snapshot.word);
        if (!wordEditable() || !document || word.trackChanges === true || obj(obj(word.settings).documentProtection).enforcement === true
          || wordBoxTool || wordTableBorderMode || wordFormatBrush) return;
        const text = wordQuickSelection();
        if (!text?.plain || !writable(text.range.start.paragraphId)) return;
        const { start, end } = text.range;
        const body = list(word.blocks);
        const ids = start.paragraphId === end.paragraphId ? [start.paragraphId] :
          body.slice(body.findIndex(p => p.id === start.paragraphId), body.findIndex(p => p.id === end.paragraphId) + 1)
            .map(p => String(p.id));
        if (ids[0] !== start.paragraphId || ids.at(-1) !== end.paragraphId || !ids.every(writable)
          || ids.length > 1 && !wordClipboardSelection(text.range)) return;
        closeWordFormatBar?.();
        return { ...text, ids, revision: document.revision };
      },
      writable: (id, source) => document?.revision === source.revision && writable(id)
        && (source.ids.length === 1 || list(obj(snapshot.word).blocks).some(p => p.id === id)),
      contains: ({ ids, range: { start, end } }, { paragraphId, offset }) => ids.includes(paragraphId)
        && (paragraphId !== start.paragraphId || offset >= start.offset)
        && (paragraphId !== end.paragraphId || offset <= end.offset),
      collapse: target => {
        placeWordRange?.({ start: target, end: target }, true);
        // The drag handler consumes pointerup, so the normal paper flush is skipped.
        flushWordRibbon();
      },
      drop: (source, target, copy) => app.act(async () => {
        if (document?.revision !== source.revision || !wordEditable() || !writable(target.paragraphId)) return;
        if (source.ids.length > 1) {
          const { start, end, backward } = source.range;
          if (!copy && start.offset === 0 && end.offset === text(wordNodes.get(end.paragraphId)?.text).length
              && !source.ids.includes(target.paragraphId) &&
              (target.offset === 0 || target.offset === text(wordNodes.get(target.paragraphId)?.text).length)) {
            await applyCommand({command:{kind:'word.moveParagraphs',paragraphIds:source.ids,
              targetParagraphId:target.paragraphId,position:target.offset?'after':'before'}},
              undefined,{before:source.range,after:source.range});
            return;
          }
          const newParagraphIds = source.ids.slice(1).map(() => 'word:para:' +
            crypto.getRandomValues(new Uint32Array(1))[0]!.toString(16).padStart(8, '0').toUpperCase());
          const head = !copy && target.paragraphId === end.paragraphId
            ? { paragraphId: start.paragraphId, offset: start.offset + target.offset - end.offset } : target;
          const after = { start: head, end: { paragraphId: newParagraphIds.at(-1)!, offset: end.offset }, backward };
          await applyCommand({ command: { kind: 'word.moveText', startParagraphId: start.paragraphId, startOffset: start.offset,
            endParagraphId: end.paragraphId, endOffset: end.offset, targetParagraphId: target.paragraphId,
            targetOffset: target.offset, copy, newParagraphIds } }, undefined, { before: source.range, after });
          return;
        }
        if (copy) {
          await pasteWord('source', { plain: source.plain, html: source.html },
            { paragraphId: target.paragraphId, startOffset: target.offset, endOffset: target.offset }, source.range);
          return;
        }
        const { start, end, backward } = source.range;
        const length = end.offset - start.offset;
        const offset = target.paragraphId === start.paragraphId && target.offset > end.offset ? target.offset - length : target.offset;
        const after = { ...editorUI.get('docx').wordParagraphSelection(target.paragraphId, offset, offset + length), backward };
        await applyCommand({ command: { kind: 'word.moveText', startParagraphId: start.paragraphId, startOffset: start.offset,
          endParagraphId: end.paragraphId, endOffset: end.offset, targetParagraphId: target.paragraphId, targetOffset: target.offset } },
        undefined, { before: source.range, after });
      }),
    });
  }

  let wordColorPreview: Highlight | undefined;
  let restoreWordFontHover: (() => void) | undefined;
  let wordColorTarget: { selection: WordHistorySelection; dom?: Range; original?: StaticRange; revision: number } | undefined;
  function holdWordColorTarget() {
    const selection = currentWordRange();
    const revision = document?.revision;
    if (!selection || revision === undefined) return;
    const active = window.getSelection();
    const dom = active?.rangeCount && !active.isCollapsed && editorUI.get('docx').wordPaperSelection(documentRoot) ? active.getRangeAt(0).cloneRange() : undefined;
    const original = dom && new StaticRange({ startContainer: dom.startContainer, startOffset: dom.startOffset,
      endContainer: dom.endContainer, endOffset: dom.endOffset });
    const target = wordColorTarget = { selection, dom, original, revision };
    const owner = document?.id;
    const interaction = paperInteraction;
    const isCurrent = () => !disposed && wordColorTarget === target && document?.id === owner
      && document?.revision === revision && wordEditable() && paperInteraction === interaction
      && documentRoot.isConnected && !!documentRoot.getClientRects().length;
    const release = () => {
      if (wordColorTarget !== target) return;
      // Commit callbacks run through app.act in a microtask. Keep the captured direction until
      // the command has read its undo selection, including when focus was in a color input.
      queueMicrotask(() => {
        if (wordColorTarget !== target) return;
        if (isCurrent()) placeWordRange?.(target.selection, true);
        queueMicrotask(() => { if (wordColorTarget === target) wordColorTarget = undefined });
      });
    };
    const cursor=document?.cursor;
    const selectLink=(id:string,start:number,end:number)=>{
      if(disposed || !wordEditable() || !document || document.id!==owner || cursor===undefined
        || document.cursor!==cursor+1 || document.revision===revision || !wordNodes.has(id)
        || !documentRoot.getClientRects().length || wordColorTarget!==target)return;
      const range=editorUI.get('docx').wordParagraphSelection(id,start,end);
      const change=wordSelectionHistory.get(document.cursor);
      if(change)wordSelectionHistory.set(document.cursor,{before:change.before,after:range});
      placeWordRange?.(range,true);
    };
    return Object.assign(release, { isCurrent,selectLink });
  }
  function previewWordFont(format?: Fields, paragraph = false): void {
    restoreWordFontHover?.();
    restoreWordFontHover = undefined;
    if (!format || !Object.keys(format).length || !wordColorTarget || wordColorTarget.revision !== document?.revision) return;
    const { original, selection } = wordColorTarget;
    const range = window.document.createRange();
    if (paragraph) {
      const resolve = (point: WordHistorySelection['start']) => [...documentRoot.querySelectorAll<HTMLElement>(
        '[data-paragraph="' + CSS.escape(point.paragraphId) + '"]')].find(node =>
        !node.closest('[hidden],[data-word-repeated-header]') && node.getClientRects().length && point.offset <= editorUI.get('docx').wordFragmentEnd(node));
      const first = resolve(selection.start);
      const last = resolve(selection.end);
      if (!first || !last) return;
      range.setStart(first, 0);
      range.setEnd(last, last.childNodes.length);
    } else if (original && documentRoot.contains(original.startContainer) && documentRoot.contains(original.endContainer)) {
      range.setStart(original.startContainer, original.startOffset);
      range.setEnd(original.endContainer, original.endOffset);
    } else return;
    restoreWordFontHover = editorUI.get('docx').paintWordFontHover(range, typeof format.fontFamily === 'string'
      ? { ...format, fontFamily: officeFontFamily(format.fontFamily, wordTypography) } : format);
  }

  function previewWordColor(color?: string): void {
    if (!CSS.highlights) return;
    if (wordColorPreview && CSS.highlights.get('word-color-preview') === wordColorPreview) CSS.highlights.delete('word-color-preview');
    wordColorPreview = undefined;
    documentRoot.style.removeProperty('--word-preview-color');
    if (!color) return;
    const selection = window.getSelection();
    const direct = selection?.rangeCount && !selection.isCollapsed && editorUI.get('docx').wordPaperSelection(documentRoot) ? selection.getRangeAt(0) : undefined;
    const held = wordColorTarget?.revision === document?.revision ? wordColorTarget?.dom : undefined;
    const range = direct ?? held;
    if (!range || !documentRoot.contains(range.commonAncestorContainer)) return;
    documentRoot.style.setProperty('--word-preview-color', color);
    CSS.highlights.set('word-color-preview', wordColorPreview = new Highlight(range.cloneRange()));
  }
  viewEvents.signal.addEventListener('abort', () => previewWordColor(), { once: true });
  viewEvents.signal.addEventListener('abort', () => previewWordFont(), { once: true });

  function wordTableMenuToolbar(target: Element): HTMLElement | undefined {
    if (!wordEditable() || !wordTarget.table || !wordTarget.cell) return;
    const word=obj(snapshot.word);
    if (word.trackChanges===true || obj(obj(word.settings).documentProtection).enforcement===true) return;
    const cell=editorUI.get('docx').wordCell(target);
    if (!cell || cell.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable!==wordTarget.table.id) return;
    const selection = !wordTarget.cellRange && wordQuickSelection();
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
    const activeDrawing = wordFloatingObjectsAt(event.clientX, event.clientY).find(object => object.hasAttribute('data-selected'));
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
    const nextDrawing = nextWordFloatingObject(event.clientX, event.clientY);
    const picture = target.closest<HTMLElement>('[data-word-picture]');
    const selection = picture ? undefined : wordQuickSelection(event, true);
    if (picture) window.getSelection()?.removeAllRanges();
    const range = selection?.range;
    const retained = range && range.start.paragraphId === range.end.paragraphId ? { start: range.start.offset, end: range.end.offset } : undefined;
    const cells = target.closest('[data-word-cell-selected]') ? wordTarget.cellRange : undefined;
    selectWord(target, retained ? undefined : window.getSelection(), retained, cells);
    const word = obj(snapshot.word);
    const protection = obj(obj(word.settings).documentProtection);
    const canChange = protection.enforcement !== true;
    const activeParts = selection?.parts ?? [];
    const paragraph = activeParts.length === 1 ? activeParts[0]?.paragraph : undefined;
    const canEditText = canChange || protection.edit==='readOnly' && editorUI.get('docx').wordRangeAllowed(word,activeParts)
      || protection.edit==='trackedChanges' && !protection.formatting;
    const clipboard = range && canEditText ? wordClipboardSelection(range) : undefined;
    const actions: MenuAction[] = [];
    const contentsParagraph=target.closest<HTMLElement>('[data-paragraph]')?.dataset.paragraph;
    const contents=list(word.contentsTables);
    const index=contents.findIndex(item=>contentsParagraph && Array.isArray(item.paragraphIds) && item.paragraphIds.includes(contentsParagraph));
    const table=contents[index];
    if (table) {
      const revision=document?.revision;
      const label=local(['目录 ','Contents '])+(index+1);
      actions.push({label:local(['更新目录','Update contents']),icon:'refresh-cw',
        disabled:!canChange || word.trackChanges===true || table.locked===true,
        disabledReason:local(['受保护、修订或锁定的目录不能更新','Protected, tracked or locked contents cannot be updated']),
        run:()=>app.form(cursor(event),[{id:'scope',label:label+' · '+local(['更新范围','Update scope']),value:'pages',options:[
          {value:'pages',label:local(['只更新页码','Page numbers only'])},
          {value:'all',label:local(['更新整个目录','Entire table'])},
        ]}],async values=>{
          if (document?.revision!==revision || !wordEditable()) throw new Error(local(['文档已更改，请重新选择目录','The document changed. Select the table again.']));
          await applyCommand({command:await settleDocumentWordFields({kind:'word.updateHeadingContents',tableId:table.id,scope:values.scope})});
        })});
    }
    const correction = clipboard && paragraph && editorUI.get('docx').wordProofingRange(text(paragraph.text), clipboard.startOffset, clipboard.endOffset);
    if (correction && clipboard) {
      const candidate = { ...correction, paragraphId: clipboard.paragraphId };
      const choices = wordSpelling?.choices(candidate);
      if (choices?.length) actions.push({ label: local(['拼写建议', 'Spelling suggestions']), icon: 'spell-check',
        children: choices.map(replacement => ({ label: replacement, run: () => app.act(() => replaceWordSuggestion(candidate, replacement)) })),
        run: () => {} });
    }
    const grammar = clipboard && wordSpelling?.grammar?.(clipboard.paragraphId, clipboard.startOffset);
    if (grammar) actions.push({ label: local(['语法建议', 'Grammar suggestions']), icon: 'message-square-text',
      children: [...(grammar.description ? [{ label: grammar.description, disabled: true, run: () => {} }] : []),
        ...grammar.suggestions.map(replacement => ({ label: replacement || local(['删除重复文字', 'Remove repeated text']),
          run: () => app.act(() => replaceWordSuggestion(grammar.candidate, replacement)) }))], run: () => {} });
    const link = target.closest<HTMLAnchorElement>('a.office-word-link');
    if (link) {
      const at = cursor(event);
      const modifier = navigator.platform.startsWith('Mac') ? '⌘' : 'Ctrl';
      if (link.hasAttribute('href')) actions.push({ label: local(['打开链接', 'Open link']), icon: 'external-link', shortcut: modifier + '+' + local(['单击', 'Click']),
        run: () => followWordLink(link) });
      const owner = wordBodyParagraph(link);
      const paragraphId = owner?.dataset.paragraph;
      const expectedHref = link.dataset.wordDirectLink;
      if (canChange && word.trackChanges !== true && owner && paragraphId && expectedHref && link.parentNode) {
        const offset = editorUI.get('docx').wordSourceOffset(owner, { node: link.parentNode,
          offset: Array.prototype.indexOf.call(link.parentNode.childNodes, link) });
        const revision = document?.revision;
        const edit = async (href: string | null) => {
          if (document?.revision !== revision) throw new Error(local(['链接位置已更改，请重新选择。', 'The link changed. Select it again.']));
          const retained = editorUI.get('docx').wordParagraphSelection(paragraphId, offset, offset + (link.textContent?.length ?? 0));
          await applyCommand({ command: { kind: 'word.setHyperlinkTarget', paragraphId, offset, expectedHref, href } },
            undefined, { before: retained, after: retained });
        };
        actions.push({ label: local(['编辑链接', 'Edit link']), icon: 'link-2', run: () => app.form(at, [
          { id: 'href', label: local(['链接地址', 'Link address']), value: expectedHref },
        ], values => edit(values.href ?? '')) },
        { label: local(['移除链接', 'Remove link']), icon: 'unlink', run: () => app.act(() => edit(null)) });
      }
    }
    const shortcut = navigator.platform.startsWith('Mac') ? '⌘' : 'Ctrl+';
    const clipboardRestriction = canChange ? local(['请选择同一正文或单元格中的连续可编辑文字', 'Select contiguous editable text in one story or cell'])
      : local(['文档保护限制此操作', 'Document protection restricts this command']);
    const quickClipboard = (kind:string) => {
      const marker=element('span');
      marker.hidden=true;
      if (selection?.plain && clipboard && !target.closest('[data-word-cell]')) {
        marker.dataset.wordQuickClipboard=kind;
        queueMicrotask(()=>{
          const entry=marker.closest('button');
          if (entry && !entry.title) entry.title=entry.getAttribute('aria-label') ?? '';
        });
      }
      return marker;
    };
    if (selection?.plain) actions.push({ label: app.tr('copy'), icon: 'copy', shortcut: shortcut + 'C',sample:()=>quickClipboard('copy'),
        run: () => app.act(() => {
          // The menu button has been removed. Restore the original editing surface
          // before the clipboard write so a later focus change is never overwritten.
          const inline = target.closest<HTMLElement>('.document-inline-input');
          if (inline) inline.focus({ preventScroll: true });
          else if (range && documentRoot.isConnected) {
            documentRoot.focus({ preventScroll: true });
            placeWordRange?.(range, false);
          }
          return copyWordText(selection.plain, selection.html,selection.range);
        }) },
      { label: local(['剪切', 'Cut']), icon: 'scissors', shortcut: shortcut + 'X',sample:()=>quickClipboard('cut'),
      disabled: !clipboard, disabledReason: clipboardRestriction,
      run: () => app.act(async () => { if (clipboard && await prepareWordQuickAction(selection)) await cutWord(clipboard, selection, range) }) });
    const formats = clipboard && range && editorUI.get('docx').wordPasteFormats(!wordLocalPaste(range));
    const pasteState = (kind:'plain'|'rich'|'any',compact=false) => () => {
      const marker=compact?quickClipboard(kind):element('span');
      marker.hidden=true;
      void formats?.then(types=>{
        const item=marker.closest('button');
        if (!item?.isConnected || !types) return;
        item.disabled=!types[kind];
        if (kind==='rich') {
          item.title=local(types.rich?['保留源格式粘贴','Keep source formatting']:['带格式粘贴','Paste formatted text']);
          item.setAttribute('aria-label',item.title);
          const caption=[...item.childNodes].find(node=>node.nodeType===Node.TEXT_NODE);
          if (caption) caption.textContent=item.title;
        } else if (item.disabled) {
          item.title=local(['剪贴板中没有此处可用的内容。','No compatible clipboard data is available.']);
          item.setAttribute('aria-description',item.title);
        }
      });
      return marker;
    };
    if (selection) actions.push({ label: local(['粘贴', 'Paste']), icon: 'clipboard-paste', shortcut: shortcut + 'V',
      disabled: !clipboard, disabledReason: clipboardRestriction,
      sample:pasteState('any',true),
      run: () => app.act(async () => { if (clipboard && await prepareWordQuickAction(selection)) await pasteWord(editorUI.get('docx').defaultWordPaste(app), undefined, clipboard, range) }) });
    if (selection && range && clipboard) {
      const point = new DOMRect(event.clientX,event.clientY,0,0);
      const mac = navigator.platform.startsWith('Mac');
      if (!wordControlParagraphs.has(clipboard.paragraphId) || wordControlParagraphs.get(clipboard.paragraphId)?.type==='rich-text') actions.push({
        label:local(['保留源格式粘贴','Keep source formatting']),icon:'clipboard-pen',sample:pasteState('rich',true),
        run:()=>app.act(async()=>{
          if (!await prepareWordQuickAction(selection)) return;
          const revision=document?.revision;
          const data=await readOfficeClipboard('source');
          if (revision===document?.revision && data.html && wordEditable())
            await pasteWord('source',{plain:data.plain,html:data.html},clipboard,range);
        })});
      actions.push({label:local(['只粘贴文本','Paste text only']), icon:'type', shortcut:mac?'⌥⇧⌘V':'Ctrl+Shift+V',sample:pasteState('plain'),
        run:()=>app.act(async()=>{ if (await prepareWordQuickAction(selection)) await pasteWord('plain',undefined,clipboard,range) })},
        {label:local(['选择性粘贴','Paste special']),icon:'clipboard-list',shortcut:mac?'⌃⌘V':'Ctrl+Alt+V',sample:pasteState('any'),
          run:()=>app.act(()=>wordPasteSpecial(documentRoot,false,selection,point))});
    }
    if (utterance) actions.push({label:local(['停止朗读','Stop reading']),run:stopReading});
    if (selection?.plain && window.speechSynthesis) actions.push({
      label:local(['朗读所选文字','Read selection aloud']),run:()=>readSelectedWord(selection.plain)});
    if (selection && range) {
      const selectedTools = wordQuickTools(selection);
      actions.push(...wordSelectionDialogs(selection));
      const paint = selection.plain && selectionPainter(selection);
      const persistent = selection.plain && selectionPainter(selection,true);
      if (paint && persistent) {
        const label=local(['持续格式刷','Persistent format painter']);
        actions.push({label:local(['格式刷','Format painter']),icon:'paintbrush',run:paint,
          sample:()=>element('span','word-context-brush')},
          {label,icon:'paintbrush',run:persistent,sample:()=>{
            const badge=element('span','word-context-persistent');
            badge.append(icon('clock'));
            queueMicrotask(()=>{
              const entry=badge.closest('button');
              if (!entry) return;
              entry.title=label;
              entry.setAttribute('aria-pressed',String(!!wordFormatBrush?.persistent&&!wordFormatBrush.marker));
            });
            return badge;
          }});
      }
      const formats = canEditText ? editorUI.get('docx').wordTextFormatMenu(selectedTools, activeParts) : [];
      if (formats.length) actions.push({ label: local(['文字格式', 'Text formatting']), icon: 'type', separated: actions.length > 0,
        children: formats, run: () => {} });
      if (canChange || protection.edit === 'comments' || protection.edit==='trackedChanges') actions.push({ label: local(['新建批注', 'New comment']), icon: 'message-square-plus',
        run: () => app.form(cursor(event), [{ id: 'text', label: local(['批注', 'Comment']), type: 'textarea' }], values =>
          selectedTools.dispatch({ kind: 'word.addComment', startParagraphId: range.start.paragraphId, startOffset: range.start.offset,
            endParagraphId: range.end.paragraphId, endOffset: range.end.offset, author: 'mokrew', text: values.text })) });
    }
    if (canChange && picture?.dataset.wordPicture && word.trackChanges !== true) {
      const drawingId = picture.dataset.wordPicture;
      actions.push({ label: local(['裁剪图片', 'Crop picture']), icon: 'crop', run: () => startWordPictureCrop(drawingId) });
      const current=wordPictures.get(drawingId);
      const frame=picture;
      if(current && current.inParagraph===true){
        const source=text(current.fallbackResourceId)||text(current.resourceId);
        const revision=document?.revision;
        const valid=()=>frame.isConnected && document?.revision===revision && wordTarget.picture?.drawingId===drawingId && wordEditable();
        const copy=(cut:boolean)=>app.act(async()=>{
          const data=await app.api<{mime:string;base64:string}>('document.resource',{...scope,resource:source},request?.signal);
          if(!valid())return;
          await editorUI.get('docx').copyWordPicture(current,data);
          if(cut && valid())await applyCommand({command:{kind:'word.deleteDrawing',drawingId}});
        });
        const formats=editorUI.get('docx').wordPasteFormats(true);
        actions.push(
          {label:app.tr('copy'),icon:'copy',disabled:!source,run:()=>copy(false)},
          {label:local(['剪切','Cut']),icon:'scissors',disabled:!source||!!current.vectorResourceId,run:()=>copy(true)},
          {label:local(['粘贴','Paste']),icon:'clipboard-paste',sample:()=>{
            const marker=element('span');
            marker.hidden=true;
            void formats.then(types=>{
              const item=marker.closest('button');
              if(item?.isConnected&&types)item.disabled=!types.image;
            });
            return marker;
          },run:()=>app.act(async()=>{
            const image=(await readOfficeClipboard('source')).images?.[0];
            if(!image){app.alert(local(['剪贴板中没有可用图片。','No picture on the clipboard.']));return}
            const data=await editorUI.get('docx').clipboardPictureData(image);
            const suffix=image.type==='image/jpeg'?'jpg':image.type.slice(6);
            if(valid())await applyCommand({command:{kind:'word.replaceImage',drawingId,...data,fileName:'Clipboard.'+suffix}});
          })},
        );
        actions.push(
          {label:local(['预览','Preview']),icon:'eye',run:()=>frame.querySelector<HTMLButtonElement>('[data-word-image-preview]')?.click()},
          {label:local(['旋转','Rotate']),icon:'rotate-cw',children:editorUI.get('docx').wordPictureTurns(wordView,current),run:()=>{}},
          {...tools.item(['删除','Delete'],{kind:'word.deleteDrawing',drawingId},'trash-2'),separated:true},
          {label:local(['更改图片','Change picture']),icon:'image-up',run:()=>{},children:[{
            label:local(['本地图片','Local picture']),icon:'image',run:()=>editorUI.get('docx').replaceWordPicture(wordView,frame,drawingId),
          }]},
          {label:local(['文字环绕','Wrap text']),icon:'text-wrap',children:editorUI.get('docx').wordPictureWrapActions(wordView,current,true),run:()=>{}},
          {label:local(['设置对象格式…','Format object…']),icon:'settings',run:()=>{
            if (!frame.isConnected || wordTarget.picture?.drawingId!==drawingId) return;
            if (wordComments.open) wordComments.toggle();
            wordObjectInspector=false;
            if(!show('properties'))toggle('properties');
            else {renderInspector();syncRibbon()}
          }},
        );
      }
    }
    const path = target.closest<HTMLElement>('[data-word-path-editable]');
    if (canChange && path && word.trackChanges !== true) {
      actions.push({ label: local(['编辑路径点', 'Edit path points']), icon: 'waypoints', run: () => {
        if (!path.isConnected || !wordEditable()) return;
        selectWord(path);
        path.dataset.wordPathEdit = '';
        path.focus({ preventScroll: true });
      } });
    }
    if (nextDrawing) actions.push({ label: local(['选择下一个重叠对象', 'Select next overlapping object']), icon: 'layers',
      run: () => selectWordFloatingObject(nextDrawing) });
    if (canChange && wordTarget.table && target.closest('[data-word-cell]')) {
      const tableActions: MenuAction[] = editorUI.get('docx').wordTableContextActions(tools, wordTarget);
      if (wordTarget.cell && wordTarget.row) {
        const select = (scope: 'cell' | 'row' | 'column' | 'table', caption: [string, string]) =>
          ({label:local(caption),run:()=>selectWordTablePart(scope)});
        tableActions.push({ label:local(['选择','Select']), icon:'mouse-pointer-2', separated: true,
          children:[select('cell',['单元格','Cell']),select('row',['行','Row']),
            select('column',['列','Column']),select('table',['表格','Table'])], run:()=>{} });
      }
      actions.push(...editorUI.get('docx').wordTableContextMenu(tools,{...wordTarget},target.closest<HTMLElement>('[data-word-cell]')!,word.trackChanges===true));
      actions.push({label:local(['全选表格','Select table']),icon:'table-2',separated:true,
        run:()=>selectWordTablePart('table')});
      if (wordTarget.cell && wordTarget.row) {
        const tableTarget = {...wordTarget};
        actions.push({label:local(['边框和底纹…','Borders and shading…']),icon:'square',disabled:word.trackChanges===true,
          run:()=>editorUI.get('docx').openWordCellBorders(tools,tableTarget,documentRoot,tableTarget.cellRange?undefined:holdWordColorTarget())});
        actions.push({label:local(['表格属性','Table properties']),icon:'table-properties',disabled:!canChange || word.trackChanges===true,
          run:()=>editorUI.get('docx').tableProperties(tools,tableTarget,documentRoot,tableTarget.cellRange ? undefined : holdWordColorTarget())});
      }
      if (tableActions.length) actions.push({ label: local(['表格工具', 'Table tools']), icon: 'table-2', separated: actions.length > 0,
        children: tableActions, run: () => {} });
    }
    return actions;
  }

  function wordFloatingObjectsAt(x: number, y: number): HTMLElement[] {
    const matched = window.document.elementsFromPoint(x, y).flatMap(node => {
      const object = node.closest<HTMLElement>(':is([data-word-picture],[data-word-graphic])[data-word-floating-anchor]');
      return object && documentRoot.contains(object) ? [object] : [];
    });
    return [...new Set(matched)];
  }
  function focusMissingReference(field:HTMLElement):void {
    if (!field.isConnected) return;
    documentRoot.focus({preventScroll:true});
    const range=new Range();
    range.selectNodeContents(field);
    const selection=window.getSelection();
    selection?.removeAllRanges();
    selection?.addRange(range);
    selectWord(field,selection);
  }
  function followWordLink(link: HTMLAnchorElement): void {
    const bookmark = link.dataset.wordBookmarkRef;
    if (bookmark) wordNav.openBookmark(bookmark);
    else if (officeLinkTarget(link.href)) window.open(link.href, '_blank', 'noopener,noreferrer');
  }
  function nextWordFloatingObject(x: number, y: number): HTMLElement | undefined {
    const objects = wordFloatingObjectsAt(x, y);
    if (objects.length < 2) return;
    const active = objects.findIndex(object => object.hasAttribute('data-selected'));
    return objects[active < 0 ? 1 : (active + 1) % objects.length];
  }
  function selectWordFloatingObject(object: HTMLElement): void {
    if (!object.isConnected || !wordEditable()) return;
    window.getSelection()?.removeAllRanges();
    selectWord(object);
    object.focus({ preventScroll: true });
    syncRibbon();
    if (object.dataset.wordPicture) officeRibbon.activate('picture');
  }
  let themePreview: AbortController | undefined;
  function previewSlideTheme(command?: Fields): void {
    themePreview?.abort();
    themePreview = undefined;
    if (!command || document?.format !== 'pptx' || document.mode !== 'edit') return;
    const selection = slideMasterSelection;
    const surface = selection ? documentRoot.querySelector<HTMLElement>('.office-master-paper') : currentSlideSurface();
    if (!surface) return;
    const version = document.revision;
    const pageId = currentSlide().id;
    const base = obj(snapshot.presentation);
    const controller = themePreview = new AbortController();
    const signal = AbortSignal.any([controller.signal, viewEvents.signal, ...(request ? [request.signal] : [])]);
    const close = () => controller.abort();
    const timer = window.setTimeout(() => {
      void (async () => {
        const { content } = await get({ view: 'presentation-theme-preview', ...command, pageId, designPartPath: selection?.partPath }, signal);
        if (signal.aborted || version !== document?.revision || !surface.isConnected || slideMasterSelection !== selection) return;
        const page = obj(content.page);
        const parent = obj(content.master);
        const auxiliary = surface.dataset.masterCanvas && surface.dataset.masterCanvas !== 'slide';
        const size = obj(auxiliary ? base.notesSize : base.slideSize);
        const item = selection ? {
          ...page, ...size, background: page.background ?? parent.background,
          elements: list(page.effectiveElements ?? page.elements).filter(e =>
            !e.hidden && obj(page.headerFooter)[text(obj(e.placeholder).type)] !== false),
          inheritedElements: page.showMasterShapes !== false ? list(parent.elements).filter(e => !e.placeholder) : [],
        } : page;
        if (!page.partPath) return;
        const work = presentationMedia.resources.assets(signal, version);
        const rendered = slideSurface(base, item, true, undefined, slideCanvas(base, item, true), undefined, work);
        const thumbnails = surface.querySelector(':scope > .office-handout-master-layout');
        if (thumbnails) rendered.append(thumbnails.cloneNode(true));
        rendered.classList.add('office-slide-theme-preview');
        rendered.dataset.themeSample = text(command.themePartPath);
        rendered.inert = true;
        await work.ready();
        if (signal.aborted || !surface.isConnected || document?.revision !== version) return;
        surface.append(rendered);
        signal.addEventListener('abort', () => rendered.remove(), { once: true });
      })().catch(() => close());
    }, 100);
    signal.addEventListener('abort', () => window.clearTimeout(timer), { once: true });
    window.addEventListener('keydown', event => { if (event.key === 'Escape') close() }, { signal, capture: true });
    window.addEventListener('pointerdown', close, { signal, capture: true, once: true });
    window.addEventListener('blur', close, { signal, once: true });
  }

  function currentSlideSurface(): HTMLElement | null {
    return documentRoot.querySelector<HTMLElement>('.slide-surface[data-document-page="' + (slide + 1) + '"]:not([hidden])');
  }

  function activeSlideCell(): HTMLElement | undefined {
    return slideCell ? currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(slideCell) + '"]') ?? undefined : undefined;
  }
  function focusCurrentSlide(surface: HTMLElement | null): void {
    const primary = shapeIds.at(-1);
    const activeShape = primary ? surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(primary) + '"]') : null;
    (activeSlideCell() ?? activeShape ?? surface ?? documentRoot).focus({ preventScroll: true });
  }

  const recentSlideFocus = new WeakMap<HTMLElement, HTMLElement>();
  const slideFocusAreas = [navigation, documentRoot, notes, properties, ribbon, reading];
  host.addEventListener('focusin', event => {
    if (document?.format !== 'pptx' || !(event.target instanceof HTMLElement)) return;
    const target = event.target;
    const area = slideFocusAreas.find(scope => scope.contains(target));
    if (area) recentSlideFocus.set(area, target);
  });
  host.addEventListener('keydown', event => {
    if (document?.format !== 'pptx' || event.key !== 'F6' || event.defaultPrevented || event.isComposing
      || event.ctrlKey || event.metaKey || event.altKey || !(event.target instanceof HTMLElement)) return;
    const visible = (node: HTMLElement | undefined | null) => Boolean(node?.isConnected
      && !node.matches(':disabled') && !node.closest('[hidden], [inert]') && node.getClientRects().length);
    const activePage = slideMasterSelection ? documentRoot.querySelector<HTMLElement>('.office-master-paper') : currentSlideSurface();
    const usable = (area: HTMLElement, selector: string) => [...area.querySelectorAll<HTMLElement>(selector)].find(visible);
    const regions = [
      { area: navigation, control: usable(navigation, '[data-slide-number][aria-current="page"], [data-master-part][aria-current="page"], .office-nav-item[tabindex="0"]') },
      { area: documentRoot, control: activePage },
      { area: notes, control: usable(notes, 'textarea') },
      { area: properties, control: usable(inspector, 'input,textarea,button,select') ?? usable(properties, 'button') },
      { area: ribbon.hidden ? reading : ribbon, control: ribbon.hidden ? usable(reading, 'button')
        : usable(ribbon, '[role=tab][aria-selected="true"]') ?? usable(ribbon, 'button') },
    ].filter(region => visible(region.control));
    if (regions.length < 2) return;
    const target = event.target;
    const index = regions.findIndex(({ area }) => area.contains(target));
    const origin = regions[index];
    if (origin) recentSlideFocus.set(origin.area, target);
    const step = event.shiftKey ? -1 : 1;
    const destination = regions[index < 0 ? event.shiftKey ? regions.length - 1 : 0
      : (index + step + regions.length) % regions.length]!;
    const prior = recentSlideFocus.get(destination.area);
    const label = prior?.getAttribute('aria-label');
    const remembered = !prior || visible(prior) || !label || destination.area === documentRoot ? prior
      : usable(destination.area, prior.localName + '[aria-label="' + CSS.escape(label) + '"]');
    event.preventDefault();
    event.stopPropagation();
    if (event.repeat) return;
    if (remembered && visible(remembered) && (destination.area !== documentRoot || activePage?.contains(remembered))) {
      remembered.focus({ preventScroll: true });
    } else if (destination.area === documentRoot && activePage) {
      if (!activePage.hasAttribute('tabindex')) activePage.tabIndex = -1;
      focusCurrentSlide(activePage);
    } else destination.control?.focus({ preventScroll: true });
  }, { capture: true });

  function currentSlideInlineEditor(shapeId?: string, cellId?: string): SlideInlineEditor | undefined {
    const surface = currentSlideSurface();
    const within = shapeId ? surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(shapeId) + '"]') : surface;
    const selector = cellId ? '[data-slide-cell="' + CSS.escape(cellId) + '"][data-slide-inline-editor]'
      : shapeId ? ':scope > [data-slide-inline-editor]' : '[data-slide-inline-editor]';
    const editor = within?.querySelector<HTMLElement>(selector);
    return editor ? slideInlineEditors.get(editor) : undefined;
  }

  function syncSlideDraftStatus(): void {
    const recoverable = document?.format === 'pptx' && slideRecovery.hasDraft;
    slideDraftStatus.hidden = !recoverable;
    if (document?.format === 'pptx') app.markTabDirty(tab, document.dirty || recoverable || notesPane.hasDraft
      || pendingSlideSaves > 1 || slideTasks.has('save') && slideRecovery.pending);
  }

  function syncSlideSummary(): void {
    slideSummaryStatus.hidden = document?.format !== 'pptx';
    if (slideSummaryStatus.hidden) return;
    const editable = document?.mode === 'edit';
    const total = list(obj(snapshot.presentation).slides).length;
    let label = local(['编辑', 'Editing']);
    if (!editable) {
      const position = Math.min(slide + 1, total) + ' / ' + total;
      label = total ? position + ' · ' + app.tr('read') : app.tr('read');
    } else if (slideMasterSelection) label = local(['母版视图', 'Master view']);
    else if (shapeIds.length) {
      const count = shapeIds.length;
      label = local([`选中 ${count} 个对象`, `${count} ${count === 1 ? 'object' : 'objects'} selected`]);
    }
    if (slideSummaryStatus.textContent !== label) slideSummaryStatus.textContent = label;
  }

  function resumeSlideProjection(): void {
    if (document?.format !== 'pptx' || Number(documentRoot.dataset.currentDocumentRevision) <= document.revision) return;
    app.act(watch);
  }

  function selectSlideTextRange(surface: HTMLElement, range: SlideTextRange, findEditor: () => HTMLElement | null, showToolbar = true): void {
    slideTextRange = range;
    CSS.highlights?.delete('office-slide-selection');
    // The editor's native selection and our offsets stay live during a drag.
    // Refresh after one frame without movement, or immediately on release.
    if (slideTextPointer && range.end > range.start && !slideFormattingPopup && !slideFormattingInput) {
      slideTextPointer.refreshRibbon = true;
      // Mouse moves may arrive before the animation frame, but the browser
      // can report the new selection only after it. Skip that stale redraw.
      const moves = slideTextPointer.moves;
      slideRangeFrame.schedule(() => {
        if (slideTextPointer?.moves === moves) flushSlideRangeControls();
        else if (slideTextPointer?.refreshRibbon) slideRangeFrame.schedule(flushSlideRangeControls);
      });
    } else {
      if (slideTextPointer) {
        slideRangeFrame.cancel();
        slideTextPointer.refreshRibbon = false;
      }
      scheduleRibbon();
    }
    if (!showToolbar || range.end <= range.start) {
      slideTextToolbarFrame.cancel();
      if (slideTextPointer) slideTextPointer.show = undefined;
      closeSlideTools?.();
      return;
    }
    const show = () => {
      if (slideTextRange !== range || surface !== currentSlideSurface() || slideFormattingInputActive()) return;
      const editor = findEditor();
      const focused = window.document.activeElement;
      if (editor && focused && focused !== editor && app.popups.returnsFocusTo(focused, editor)) return;
      const selection = editor instanceof HTMLTextAreaElement ? { start: editor.selectionStart, end: editor.selectionEnd }
        : editor ? editorUI.get('pptx').slideInlineSelection(editor) : undefined;
      if (editor && selection && selection.start === range.start && selection.end === range.end) showSlideQuickTools(surface, editor);
    };
    const schedule = () => slideTextToolbarFrame.schedule(show);
    // On release the range and formatting controls have already been flushed.
    // Keep the deferred path when a separate ribbon refresh is still pending.
    if (slideTextPointer) slideTextPointer.show = () => ribbonFrame ? schedule() : show();
    else schedule();
  }

  function showSlideQuickTools(surface: Element, editor?: HTMLElement): void {
    closeSlideTools?.();
    if (surface !== currentSlideSurface() || !request || drawingTool || slideBrush || slideMasterSelection
      || surface.querySelector('[data-slide-cropping]')) return;
    const toolbar = slideContext?.toolbar();
    const nodes = [...surface.querySelectorAll<HTMLElement>('.office-active-object[data-slide-shape]')];
    if (!toolbar || !nodes.length) return;
    const lifetime = new AbortController();
    let leaveTimer: number | undefined;
    const picked = nodes.map(node => node.dataset.slideShape);
    const placingText = Boolean(editor?.closest('[data-slide-text-placement]'));
    const anchor = () => {
      const selected = placingText && slideTextPlacement ? [slideTextPlacement.shape.id] : shapeIds;
      if (surface !== currentSlideSurface() || picked.length !== selected.length
        || selected.some(id => !picked.includes(id)) || editor && !editor.isConnected || nodes.some(node => !node.isConnected)) return;
      const selection = editor && window.getSelection();
      const textRect = editor && selection && selection.rangeCount && !selection.isCollapsed && editor.contains(selection.anchorNode)
        && editor.contains(selection.focusNode) ? selection.getRangeAt(0).getBoundingClientRect() : undefined;
      const boxes = textRect?.width && textRect.height ? [textRect] : (editor ? [editor] : nodes).map(node => node.getBoundingClientRect());
      const viewport = documentRoot.getBoundingClientRect();
      const left = Math.max(viewport.left, Math.min(...boxes.map(box => box.left)));
      const right = Math.min(viewport.right, Math.max(...boxes.map(box => box.right)));
      const top = Math.max(viewport.top, Math.min(...boxes.map(box => box.top)));
      const bottom = Math.min(viewport.bottom, Math.max(...boxes.map(box => box.bottom)));
      if (left >= right || top >= bottom) return;
      if (!editor && nodes.length===1 && nodes[0]!.querySelector('[data-slide-picture-source]')) {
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
    request.signal.addEventListener('abort', dismiss, { once: true, signal: lifetime.signal });
  }

  function slideTextContext(node: HTMLElement, range: SlideTextRange, editor?: HTMLTextAreaElement | SlideInlineEditor): MenuAction[] {
    const selected = () => {
      const shape = editorUI.get('pptx').slideTargets(list(currentSlide().elements)).find(({ shape }) => shape.id === range.shapeId)?.shape;
      return range.cellId ? list(shape?.rows).flatMap(row => list(row.cells)).find(cell => cell.id === range.cellId) : shape;
    };
    const inline = !(editor instanceof HTMLTextAreaElement) ? editor : undefined;
    const textarea = editor instanceof HTMLTextAreaElement ? editor : undefined;
    const value = inline?.value() ?? textarea?.value ?? text(selected()?.text);
    const replace = async (insert: string) => {
      if (currentSlide().id !== range.slideId || range.cellId !== slideCell) return;
      if (inline?.root.hasAttribute('data-slide-inline-editor')) {
        inline.root.focus({ preventScroll: true });
        inline.replace(insert, range);
        return;
      }
      await pendingMutation;
      if (document?.mode !== 'edit' || currentSlide().id !== range.slideId) return;
      const shape = selected();
      if (!shape || text(shape.text) !== value) return;
      const paragraphs = list(obj(shape.textBody).paragraphs ?? shape.paragraphs);
      const source = editorUI.get('pptx').slideEditableParagraphs(paragraphs, value);
      const protectedRuns = editorUI.get('pptx').slideTextNeedsNativeEdit(paragraphs);
      if (range.cellId && protectedRuns) return;
      const updated = editorUI.get('pptx').replaceSlideText(source, range, insert, protectedRuns);
      if (updated === source) return;
      const change = protectedRuns ? { kind: 'presentation.setShapeTextCharacters', replacements: editorUI.get('pptx').slideCharacterEdits(source, updated) }
        : { kind: range.cellId ? 'presentation.setTableCellText' : 'presentation.setShapeText',
          ...(range.cellId ? { cellId: range.cellId } : {}), paragraphs: editorUI.get('pptx').slideAuthoredParagraphs(updated) };
      await applyCommand({ command: { ...change, slideId: range.slideId, shapeId: range.shapeId } });
    };
    const hasText = range.end > range.start;
    const copied = () => inline?.copy(range) ?? { plain: value.slice(range.start, range.end) };
    const disabledReason = local(['选中文字后可用', 'Available after selecting text']);
    const clipboard: MenuAction[] = [
      { label: local(['复制', 'Copy']), icon: 'copy', disabled: !hasText, disabledReason, shortcut: shortcutPrefix + 'C',
        run: () => app.act(() => editorUI.get('pptx').writeSlideClipboardText(copied())) },
    ];
    if (inline || textarea && !textarea.readOnly && node.contains(textarea)) {
      clipboard.unshift({ label: local(['剪切', 'Cut']), icon: 'scissors', disabled: !hasText, disabledReason,
        shortcut: shortcutPrefix + 'X', run: () => app.act(async () => {
        await editorUI.get('pptx').writeSlideClipboardText(copied());
        await replace('');
      }) });
      clipboard.push({ label: local(['粘贴', 'Paste']), icon: 'clipboard-paste', shortcut: shortcutPrefix + 'V', run: () => app.act(async () => {
        if (inline) { await slideClipboard.pasteText(inline, range); return }
        const paste = await navigator.clipboard.readText();
        if (paste) await replace(paste.replace(/\r\n?/gu, '\n'));
      }) });
    }
    return clipboard;
  }

  function openSlideContext(event: MouseEvent, target: Element): boolean {
    if (slideMasterSelection || !target.closest('.slide-surface[data-document-page]')) return false;
    const surface = target.closest<HTMLElement>('.slide-surface[data-document-page]')!;
    if (surface !== currentSlideSurface()) openPage?.(Number(surface.dataset.documentPage));
    if (surface !== currentSlideSurface()) return false;
    const hit = target.closest<HTMLElement>('[data-slide-shape]');
    if (target.closest('.office-slide-crop-stage')) return false;
    const root = target.closest<HTMLElement>('[data-slide-inline-editor]');
    const editor = target instanceof HTMLTextAreaElement && target.matches('.document-inline-input') ? target
      : root ? slideInlineEditors.get(root) : undefined;
    const direct = event.altKey || Boolean(editor);
    const node = hit && (direct ? hit : hit.closest<HTMLElement>('[data-slide-shape].office-active-object') ?? editorUI.get('pptx').slideGroupTarget(hit));
    const shapeId = node?.dataset.slideShape;
    const item = currentSlide();
    const slideId = text(item.id);
    const offsets = editor instanceof HTMLTextAreaElement ? { start: editor.selectionStart, end: editor.selectionEnd } : editor?.selection();
    const cellNode = node === hit ? target.closest<HTMLElement>('[data-slide-cell]') ?? undefined : undefined;
    const cell = cellNode?.dataset.slideCell;
    const cellInRange = slideCellEnd && cellNode?.hasAttribute('data-slide-cell-range');
    const range = node && node === hit && shapeId ? offsets
      ? { slideId, shapeId, ...(cell ? { cellId: cell } : {}), ...offsets } : slideCanvasTextSelection(node, slideId, cellNode) : undefined;
    if (!shapeId) setSlideSelection([], surface);
    else if (!node?.hasAttribute('data-slide-text-placement')
      && (!shapeIds.includes(shapeId) || cell && cell !== slideCell && !cellInRange || !cell && slideCell || range && shapeIds.length !== 1)) {
      setSlideSelection([shapeId], surface, cell);
    }
    if (range) { slideTextRange = range; syncRibbon() }
    else if (slideTextRange && !editor) { slideTextRange = undefined; syncRibbon() }
    const anchor = event.clientX || event.clientY ? cursor(event) : target.getBoundingClientRect();
    const menu = slideContext?.menu(anchor, Boolean(range)) ?? [];
    if (shapeId && shapeIds.length===1 && shapeIds[0]===shapeId) {
      const media=editorUI.get('pptx').slideTargets(list(item.elements)).find(target=>target.shape.id===shapeId)?.shape;
      if (media && (media.type==='audio' || media.type==='video')) {
        const video=media.type==='video', resource=text(media.resourceId);
        const extension=resource.split('.').at(-1)?.toLowerCase();
        // Do not reuse untrusted package suffixes as a local executable filename.
        const suffix=extension && (video ? ['mp4','webm','mov','avi','wmv','m4v'] : ['wav','mp3','m4a','ogg','wma']).includes(extension)
          ? extension : 'bin';
        menu.unshift({label:local(video?['另存为视频','Save video as']:['另存为音频','Save audio as']),
          icon:'download',disabled:!resource,run:()=>app.act(async()=>{
            if(!resource)return;
            const revision=document?.revision;
            const { blob } = await presentationMedia.resources.exportMedia(resource);
            if (document?.revision !== revision) return;
            const name=safeFilename(text(media.name),video?'video':'audio');
            downloadFile(blob,name.toLowerCase().endsWith('.'+suffix)?name:name+'.'+suffix);
          })});
      }
    }
    if (shapeId && target.closest('canvas.office-chart') && node && shapeIds.length===1 && shapeIds[0]===shapeId) {
      const chart = list(item.elements).find(owner=>owner.id===shapeId && owner.type==='chart');
      const area = slideChartElement?.kind;
      const appearance = obj(chart?.chartAppearance);
      if (chart && appearance.plot && (area==='area' || area==='plot')) {
        const plot = area==='plot';
        const fill = text(appearance[area+'Color']);
        const revision = document?.revision;
        const change = async (color:string|null) => {
          if (document?.revision!==revision || currentSlide().id!==slideId || shapeIds[0]!==shapeId) return;
          await applyCommand({command:{kind:'presentation.setChartElementFill',slideId,shapeId,area,color}});
        };
        menu.unshift(
          {label:local(plot?['设置绘图区格式','Format plot area']:['设置图表区格式','Format chart area']),icon:'paint-bucket',
            run:()=>app.form(anchor,[{id:'color',label:local(plot?['绘图区填充','Plot fill']:['图表区填充','Chart fill']),
              type:'color',value:fill||'#ffffff'}],async values=>change(values.color!))},
          {label:local(['重设以匹配样式','Reset to match style']),icon:'rotate-ccw',disabled:!fill,run:()=>app.act(()=>change(null))});
      }
    }
    if (range && node) menu.unshift(...slideTextContext(node, range, editor));
    const reference = documentReferenceAt(target);
    if (reference) menu.push({ label: app.tr('addToConversation'), icon: 'link', separated: !!menu.length,
      run: () => app.act(() => addDocumentReference(reference)) });
    if (!menu.length) return false;
    event.preventDefault();
    const key = slideFormattingTargetKey();
    const selection = slideTextRange;
    const valid = () => Boolean(key && key === slideFormattingTargetKey() && sameSlideTextRange(selection, slideTextRange)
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
    const dismiss = app.popups.menu(anchor, bind(menu), { toolbar: range ? slideContext?.toolbar() : undefined });
    slideFormattingPopup = { dismiss, valid };
    return true;
  }

  function pdfSelectionOutput(label:string,node:HTMLElement,filename:string,download:()=>void,signal:AbortSignal){
    const dialog=element('dialog','pdf-scan-preview pdf-selection-output');
    const header=element('header');
    header.append(element('strong','',label),button(local(['关闭','Close']),()=>dialog.close(),'x'));
    const footer=element('footer');footer.append(element('span','muted',filename),
      button(local(['下载所选内容','Download selection']),()=>{download();dialog.close()},undefined,'primary-button'));
    dialog.append(header,node,footer);
    const stop=()=>dialog.close();
    signal.addEventListener('abort',stop,{once:true});
    dialog.addEventListener('close',()=>{signal.removeEventListener('abort',stop);dialog.remove()},{once:true});
    window.document.body.append(dialog);dialog.showModal();
  }
  function openPdfTextContext(event:MouseEvent,target:Element): boolean {
    const page=target.closest('.pdf-stage');
    if (!['general','content'].includes(documentRoot.dataset.pdfTool ?? 'general') || !page
      || target.closest('input,textarea,[contenteditable],.pdf-page-widget,.pdf-popup-note') || documentRoot.hasAttribute('data-pdf-drawing')) return false;
    const selected=pdfNativeTextSelection();
    const drawn=window.getSelection();
    const range=drawn?.rangeCount ? drawn.getRangeAt(0) : undefined;
    if (!selected || !range || range.toString()!==selected.selected || !page.contains(range.startContainer)
      || !page.contains(range.endContainer) || obj(snapshot.pdfAccess).copy===false) return false;
    const keyboard=event.clientX===0 && event.clientY===0;
    if (!keyboard && !Array.from(range.getClientRects()).some(rect=>event.clientX>=rect.left && event.clientX<=rect.right
      && event.clientY>=rect.top && event.clientY<=rect.bottom)) return false;
    const revision=document?.revision;
    const editable=snapshot.pdfCertifiedAnnotationsOnly!==true && obj(snapshot.pdfAccess).modify!==false;
    const current=()=>document?.mode==='edit' && document.revision===revision;
    const apply=(edit:Fields)=>{ if (current()) return applyCommand({edit}) };
    const actions:MenuAction[]=[
      {label:local(['复制','Copy']),icon:'copy',run:()=>app.act(async()=>{
        if (current()) await navigator.clipboard.writeText(selected.selected);
      })},
      {label:local(['提取所选文字','Extract selected text']),icon:'file-text',run:()=>{
        const signal=request?.signal;
        if(!current()||!signal||!document)return;
        const filename=safeFilename(document.name.replace(/\.pdf$/iu,''),'document')+'-selection.txt';
        const label=local(['只输出当前所选原文','Selected text only']);
        pdfSelectionOutput(label,element('pre','',selected.selected),filename,
          ()=>downloadFile(new Blob([selected.selected],{type:'text/plain;charset=utf-8'}),filename),signal);
      }},
    ];
    if (editable) actions.push(
      {label:local(['剪切','Cut']),icon:'scissors',run:()=>app.act(async()=>{
        if (!current()) return;
        await navigator.clipboard.writeText(selected.selected);
        await apply(replacePdfClipboard(selected,''));
      })},
      {label:local(['粘贴到选区','Paste into selection']),icon:'clipboard-paste',run:()=>app.act(async()=>{
        if (!current()) return;
        const plain=await navigator.clipboard.readText();
        if (current()) await pastePdfClipboard(plain,selected);
      })},
      {label:local(['删除所选文字','Delete selected text']),icon:'eraser',run:()=>app.act(()=>apply(replacePdfClipboard(selected,'')))},
    );
    const reference=documentReferenceAt(target);
    if (reference) actions.push({label:app.tr('addToConversation'),icon:'link',separated:true,
      run:()=>app.act(()=>addDocumentReference(reference))});
    let toolbar:HTMLElement|undefined;
    if (editable && !pdfTarget.text?.ocrBlock) {
      toolbar=element('div','pdf-quick-text-format');
      toolbar.setAttribute('role','toolbar');
      toolbar.setAttribute('aria-label',local(['所选文字格式','Selected text formatting']));
      toolbar.addEventListener('mousedown',down=>down.preventDefault());
      const {range,target,pageNumber}=selected;
      const appearance=obj(pdfTarget.text?.editorAppearance);
      const size=number(pdfTarget.text?.fontSize);
      const style=(caption:Caption,glyph:string,value:Fields,pressed?:boolean)=>{
        const control=button(local(caption),()=>app.act(async()=>{
          app.popups.closeAll();
          await apply({operation:'setTextStyle',pageNumber,target,...range,style:value});
        }),glyph);
        if (pressed!==undefined) control.setAttribute('aria-pressed',String(pressed));
        return control;
      };
      toolbar.append(style(['粗体','Bold'],'bold',{bold:appearance.bold!==true},appearance.bold===true),
        style(['斜体','Italic'],'italic',{italic:appearance.italic!==true},appearance.italic===true));
      if (size>1 && size<200) toolbar.append(style(['减小字号','Decrease font size'],'minus',{size:size-1}),
        element('span','muted',Number(size.toFixed(1))+' pt'),style(['增大字号','Increase font size'],'plus',{size:size+1}));
    }
    event.preventDefault();
    app.popups.menu(keyboard?range.getBoundingClientRect():cursor(event),actions,{toolbar});
    return true;
  }

  function openFieldProperties():void {
    if(document?.format!=='pdf'||document.mode!=='edit'||!request||!pdfTarget.field||pdfFilling)return;
    const revision=document.revision,selection=pdfTarget;
    editorUI.get('pdf').showPdfFieldEditor(app,selection,list(snapshot.formFields),obj(snapshot.pdfAccess).form!==false
      && obj(snapshot.pdfAccess).modify!==false && snapshot.pdfCertifiedAnnotationsOnly!==true && snapshot.pdfLegacyPageReorderOnly!==true,
      request.signal,edit=>applyPdfObjectProperty(edit,revision,selection));
  }
  documentRoot.addEventListener('contextmenu', event => {
    if (!(event.target instanceof Element) || event.defaultPrevented || document?.mode !== 'edit') return;
    if (document.format === 'pptx' && openSlideContext(event, event.target)) return;
    if (document.format==='pdf') {
      if (openPdfTextContext(event,event.target)) return;
      const target=pdfReader?.contextWidget(event.target,event.clientX,event.clientY);
      if (target) {
        event.preventDefault();
        const {page,widget,field}=target;
        const editable=editorUI.get('pdf').pdfEditableAnnotation(widget) && obj(snapshot.pdfAccess).form!==false && field.terminal===true;
        pdfTarget={page,field:{...field,widget},fieldWidgets:[{field,widget}]};
        syncRibbon();
        const origin=cursor(event);
        const reason=editable ? text(field.alternateName ?? field.name) : local(['PDF 字段已锁定或文档限制编辑。',
          'The PDF field is locked or document permissions restrict editing.']);
        app.popups.menu(origin,[{
          label:local(['字段属性','Field properties']),icon:'sliders-horizontal',run:()=>{
            if (!show('properties')) toggle('properties');else renderInspector();
            openFieldProperties();
          },
        },{
          label:local(['编辑字段说明','Edit field description']),icon:'square-pen',separated:true,disabled:!editable,
          run:()=>app.form(origin,[{id:'description',label:local(['字段说明','Field description']),value:text(field.alternateName)}],values=>
            applyCommand({edit:{operation:'updateFormField',pageNumber:page,fieldId:field.id,alternateName:values.description}})),
        }],{caption:reason});
        return;
      }
      const picked=pdfReader?.contextImage(event.target,event.clientX,event.clientY);
      if (!picked) return;
      const permitted=Boolean(Object.keys(obj(picked.image.editTarget)).length && obj(snapshot.pdfAccess).modify!==false
        && snapshot.pdfCertifiedAnnotationsOnly!==true);
      event.preventDefault();
      const selected={page:picked.page,image:picked.image};
      pdfTarget=selected;
      syncRibbon();
      app.popups.menu(cursor(event),[{
        label:local(['替换图片','Replace image']),icon:'image-up',disabled:!permitted,
        run:()=>replacePdfImage(documentRoot,picked.page,picked.image),
      },{
        label:local(['在页上裁剪图片','Crop image on page']),icon:'crop',disabled:!permitted || documentRoot.dataset.pdfTool!=='content',
        run:()=>cropPdfImage(picked.page,picked.image),
      },{
        label:local(['属性窗格','Properties pane']),icon:'sliders-horizontal',separated:true,
        run:()=>{if (!show('properties')) toggle('properties');else renderInspector()},
      }],{caption:permitted ? undefined : local(['此图片的绘制方式或文档权限限制了编辑。','The image drawing or document permissions restrict editing.'])});
      return;
    }
    if (document.format === 'docx' && event.target.closest('input,select,button,textarea:not(.document-inline-input)')) return;
    const actions = document.format === 'docx' ? wordContextActions(event, event.target) : [];
    const reference = documentReferenceAt(event.target);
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
      ...(reference ? [{ label: app.tr('addToConversation'), icon: 'link', separated: actions.length > 0,
        run: () => app.act(() => addDocumentReference(reference)) }] : []),
      ...choices.map(choice => ({ label: names.get(text(choice.name)) === 1 ? text(choice.name)
        : text(choice.name) + ' · ' + (text(choice.category) || text(choice.id)),
        run: () => app.act(() => tools.dispatch({ kind: 'word.selectAutoTextFieldEntry', fieldId, entryId: choice.id })), })),
    ], { word: document.format === 'docx', toolbar: document.format === 'docx' ? wordTableMenuToolbar(event.target) : undefined });
  });
  function mountWordSelection() {
    let wordPointerCell: HTMLTableCellElement | undefined;
    let lastPaperClick: { id: number; x: number; y: number } | undefined;
    documentRoot.addEventListener('pointerdown', event => {
      if (document?.format !== 'docx' || !(event.target instanceof Element)) return;
      const bounds = documentRoot.getBoundingClientRect();
      const scrollbar = event.clientX >= bounds.left + documentRoot.clientWidth
        || event.clientY >= bounds.top + documentRoot.clientHeight;
      if (event.button === 0 && !scrollbar && !event.target.closest('.office-page, button, input, select')) event.preventDefault();
      if (document.mode !== 'edit') return;
      if ((event.button === 2 || event.altKey) && wordFloatingObjectsAt(event.clientX, event.clientY)
        .some(object => object.hasAttribute('data-selected'))) event.preventDefault();
      if (event.button !== 0) return;
      paperInteraction++;
      wordTyping = undefined;
      lastPaperClick = { id: event.pointerId, x: event.clientX, y: event.clientY };
      if (event.target.closest('[data-word-story]') && !wordStoryEdit) wordBodyRange = currentWordRange();
      const target = editorUI.get('docx').wordCell(event.target);
      if (pictureCrop && !pictureCrop.frame.contains(event.target)) closeWordPictureCrop();
      const table = target?.closest('[data-word-table]');
      const previous = wordTarget.cell?.id;
      const shiftAnchor = event.shiftKey && previous
        ? [...(table?.querySelectorAll<HTMLTableCellElement>('[data-word-cell]') ?? [])].find(cell => cell.dataset.wordCell === previous)
        : undefined;
      wordPointerCell = shiftAnchor || target;
    }, { signal: viewEvents.signal });
    // Keep the browser's character anchor intact while the drag can return to
    // its source cell. Only the rectangular preview is visible across cells.
    let wordDragEnd: HTMLTableCellElement | undefined;
    const clearTablePreview = () => {
      if (!wordDragEnd) return;
      wordDragEnd = undefined;
      documentRoot.removeAttribute('data-word-cell-drag');
      editorUI.get('docx').paintWordCellRange(documentRoot, wordTarget.cellRange);
    };
    documentRoot.addEventListener('pointermove', event => {
      if (!wordPointerCell || !wordEditable() || !(event.buttons & 1) || !(event.target instanceof Element)) return;
      const next = editorUI.get('docx').wordCell(event.target);
      const range = editorUI.get('docx').wordCellRange(wordPointerCell, next);
      if (!range || !next) { clearTablePreview(); return }
      if (next === wordDragEnd) return;
      wordDragEnd = next;
      documentRoot.setAttribute('data-word-cell-drag','');
      editorUI.get('docx').paintWordCellRange(documentRoot,range);
    }, { signal: viewEvents.signal });
    const cancelTablePreview = () => { clearTablePreview(); wordPointerCell = undefined };
    window.addEventListener('pointerup', event => {
      if (!(event.target instanceof Node) || !documentRoot.contains(event.target)) cancelTablePreview();
      else clearTablePreview();
    }, { capture:true,signal:viewEvents.signal });
    window.addEventListener('pointercancel', cancelTablePreview, { signal:viewEvents.signal });
    window.addEventListener('blur', cancelTablePreview, { signal:viewEvents.signal });

    documentRoot.addEventListener('pointerup', event => {
      if (event.button !== 0) return;
      const start = lastPaperClick;
      lastPaperClick = undefined;
      const paragraph = wordInputTarget(event.target);
      if (paragraph) {
        const range = window.document.caretRangeFromPoint(event.clientX, event.clientY);
        if (range && paragraph.contains(range.startContainer)) wordCarets.set(paragraph,
          editorUI.get('docx').wordSourceOffset(paragraph, { node: range.startContainer, offset: range.startOffset }));
      }
      if (event.target instanceof Element) {
        const page = event.target.closest<HTMLElement>('.office-page');
        const simpleClick = start?.id === event.pointerId && Math.hypot(event.clientX - start.x, event.clientY - start.y) <= 4
          && event.button === 0 && !event.shiftKey && wordEditable();
        const marker = simpleClick && event.target.closest('.word-list-marker');
        const item = marker && marker.closest<HTMLElement>('p[data-word-paper-text]')?.dataset.paragraph;
        if (item) {
          event.preventDefault();
          placeWordRange?.(editorUI.get('docx').wordParagraphSelection(item, 0, 0), true);
          syncRibbon();
          return;
        }
        const nextDrawing = simpleClick && event.altKey && nextWordFloatingObject(event.clientX, event.clientY);
        if (nextDrawing) {
          event.preventDefault();
          selectWordFloatingObject(nextDrawing);
          return;
        }
        const blank = simpleClick
          && !event.target.closest('[data-paragraph], [data-word-story], [data-word-picture], [data-word-graphic], button, input, select, a');
        const paperBlank = blank && page && !wordStoryEdit;
        if (paperBlank && !editorUI.get('docx').wordPaperSelection(documentRoot)) {
          const area = event.target.closest('[data-word-cell], .word-column') ?? page;
          const candidates = [...area.querySelectorAll<HTMLElement>('p[data-word-paper-text]')].filter(node => node.getClientRects().length);
          const nearest = candidates.reduce<HTMLElement | undefined>((prior, node) => {
            const distance = (item: HTMLElement) => {
              const rect = item.getBoundingClientRect();
              return Math.hypot(Math.max(0, rect.left - event.clientX, event.clientX - rect.right),
                Math.max(0, rect.top - event.clientY, event.clientY - rect.bottom));
            };
            return !prior || distance(node) < distance(prior) ? node : prior;
          }, undefined);
          if (nearest?.dataset.paragraph) {
            const id = nearest.dataset.paragraph;
            const after = event.clientY >= nearest.getBoundingClientRect().top;
            const offset = after ? editorUI.get('docx').wordFragmentEnd(nearest) : editorUI.get('docx').wordFragmentStart(nearest);
            placeWordRange?.(editorUI.get('docx').wordParagraphSelection(id, offset, offset), true);
          }
        }
        const pointedChange = wordReview.orientation && simpleClick
          ? event.target.closest<HTMLElement>('[data-word-revision-visible="true"]') : null;
        documentRoot.querySelector('[data-word-revision-located]')?.removeAttribute('data-word-revision-located');
        if (pointedChange) pointedChange.dataset.wordRevisionLocated = '';
        const cells = editorUI.get('docx').wordCellRange(wordPointerCell, editorUI.get('docx').wordCell(event.target));
        wordPointerCell = undefined;
        const selection = window.getSelection();
        if (blank && !page) {
          closeWordFormatBar?.();
          clearWordInactiveSelection();
          if (selectedEquation || wordTarget.picture || wordTarget.chart || wordTarget.diagram || wordTarget.shape || wordTarget.textBox || wordTarget.cellRange) {
            selectedEquation = undefined;
            for (const key of Object.keys(wordTarget) as (keyof WordSelection)[]) delete wordTarget[key];
            documentRoot.querySelectorAll(':is([data-word-picture],[data-word-graphic],[data-word-equation-ordinal])[data-selected]')
              .forEach(node => node.removeAttribute('data-selected'));
            documentRoot.querySelector('[data-word-text-edit]')?.removeAttribute('data-word-text-edit');
            documentRoot.querySelector('.office-active-object')?.classList.remove('office-active-object');
            editorUI.get('docx').paintWordCellRange(documentRoot);
            refreshWordRulers?.();
            scheduleRibbon();
          }
          return;
        }
        const caret = paperBlank && wordBodyParagraph(selection?.focusNode ?? null);
        // A text box needs its own tab stop for selecting and moving the object.
        // Once the user places a text range inside it, focus the editing host
        // before the first IME input and keep both endpoints in their original order.
        const active = window.document.activeElement;
        const textTarget = event.target.closest<HTMLElement>('[data-word-paper-text]');
        if (!cells && !paperInput.composing && documentRoot.hasAttribute('data-word-paper-editor') &&
          active && active !== documentRoot && documentRoot.contains(active) && textTarget && active.contains(textTarget) &&
          selection?.anchorNode && selection.focusNode && textTarget.contains(selection.focusNode) && editorUI.get('docx').wordPaperSelection(documentRoot)) {
          const { anchorNode, anchorOffset, focusNode, focusOffset } = selection;
          documentRoot.focus({ preventScroll:true });
          selection.setBaseAndExtent(anchorNode,anchorOffset,focusNode,focusOffset);
        }
        if (cells && event.button === 0) {
          const last = editorUI.get('docx').wordCell(event.target);
          if (last) {
            selectWordCells(last, cells);
            flushWordRibbon();
            showWordTableSelectionTools();
            return;
          }
        }
        // A new paper selection may arrive after edit permission but before
        // the edit projection is mounted. Prefer it to the saved reading range.
        if (switchingMode && restoreWordSelection && document?.format === 'docx' && !cells && event.target.closest('[data-paragraph]')) {
          const range = editorUI.get('docx').wordPaperSelection(documentRoot) ?? visibleWordTextRange();
          if (range) {
            wordModeSelection = { revision: document.revision, range };
            if (wordEditable()) wordHistorySelection = range;
          }
        }
        selectWord(caret || event.target, selection, undefined, cells);
        flushWordRibbon();
        if (wordFormatBrush && paragraph && wordEditable()) {
          const selected = wordQuickSelection(undefined, false, true);
          if(wordFormatBrush.marker && !selected?.plain)return;
          const ranges = selected?.parts.map(part => part.start === part.end
            ? { ...part, start: 0, end: text(part.paragraph?.text).length } : part);
          if (!ranges || !editorUI.get('docx').wordRangeAllowed(obj(snapshot.word),ranges)) return;
          const native = wordFormatBrush.marker ? editorUI.get('docx').wordRunFormatting(ranges).patch(wordFormatBrush.format)
            : editorUI.get('docx').wordPaintFormat(wordFormatBrush,ranges);
          if (native && selected) {
            const first=ranges[0];
            const after=first?.paragraph && ranges.length===1 && !selected.plain
              ? editorUI.get('docx').wordParagraphSelection(text(first.paragraph.id),first.start,first.end) : selected.range;
            if (!wordFormatBrush.persistent) setWordFormatBrush();
            app.act(async () => {
              if (await prepareWordQuickAction(selected)) {
                await applyCommand({ command: native }, undefined, { before: selected.range, after });
              }
            });
            return;
          }
        }
        if (equations.address(event.target)) {
          const equation = event.target.closest<HTMLElement>('[data-word-equation-ordinal]');
          if (simpleClick && equation && !event.target.closest('input')) {
            window.getSelection()?.removeAllRanges();
            // A click inside a term addresses that term. Focusing the frame
            // here instead loses it before the symbol gallery can read it.
            const term = event.target.closest<MathMLElement>('[data-word-math-slot][tabindex]');
            (term ?? equation).focus({ preventScroll: true });
          }
          syncRibbon();
          officeRibbon.activate('equation');
        }
        const target = event.target.closest<HTMLElement>('[data-word-picture]');
        if (target?.dataset.selected !== undefined && wordTarget.picture) {
          if (simpleClick) {
            window.getSelection()?.removeAllRanges();
            target.focus({ preventScroll: true });
          }
          syncRibbon();
          officeRibbon.activate('picture');
        }
        if (simpleClick && (wordTarget.shape || wordTarget.textBox)) {
          const frame = event.target.closest<HTMLElement>(':is([data-word-native-shape],[data-word-text-box])[data-selected]');
          if (frame) {
            window.getSelection()?.removeAllRanges();
            frame.focus({ preventScroll: true });
          }
        }
        if (event.button === 0) showWordFormatBar(event);
      }
    }, { signal: viewEvents.signal });
    documentRoot.addEventListener('keyup', event => {
      if ((['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home', 'End', 'PageUp', 'PageDown'].includes(event.key)
          || (event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 'a') && event.target instanceof Element) {
        if (paperInput.composing || event.isComposing) return;
        if (wordTarget.cellRange && (event.shiftKey && event.key.startsWith('Arrow') || event.key.toLowerCase()==='a')) return;
        const selection = window.getSelection();
        selectWord(event.target === documentRoot ? wordBodyParagraph(selection?.focusNode ?? null) : event.target, selection);
        if (event.shiftKey || (event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a') showWordFormatBar();
        else closeWordFormatBar?.();
      }
    }, { signal: viewEvents.signal });
    // On mouseup inside a backward multi-paragraph selection Chromium may still
    // report the old range. Reconcile the collapse once the native caret settles.
    window.document.addEventListener('selectionchange', () => {
      const prior = wordTarget.revisionRange;
      if (!prior || prior.start.paragraphId === prior.end.paragraphId || wordTarget.cellRange ||
          !wordEditable() || paperInput.composing || wordStoryEdit) return;
      const active = window.document.activeElement;
      if (active !== documentRoot && !(active instanceof HTMLElement && active.isContentEditable && documentRoot.contains(active))) return;
      const selection = window.getSelection();
      if (!selection?.isCollapsed || !selection.rangeCount) return;
      const owner = wordBodyParagraph(selection.focusNode);
      if (owner && documentRoot.contains(owner)) selectWord(owner, selection);
    }, { signal: viewEvents.signal });
  }
  function clearWordInactiveSelection(): void {
    if (wordInactiveHighlight && CSS.highlights?.get('word-paper-inactive') === wordInactiveHighlight) {
      CSS.highlights.delete('word-paper-inactive');
    }
    wordInactiveHighlight = undefined;
  }
  documentRoot.addEventListener('focusout', () => {
    if (document?.format !== 'docx' || !CSS.highlights) return;
    const selection = window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed || !editorUI.get('docx').wordPaperSelection(documentRoot)) return;
    const range = selection.getRangeAt(0).cloneRange();
    queueMicrotask(() => {
      if (documentRoot.contains(window.document.activeElement) || !documentRoot.contains(range.startContainer)) return;
      CSS.highlights.set('word-paper-inactive', wordInactiveHighlight = new Highlight(range));
    });
  }, { signal: viewEvents.signal });
  documentRoot.addEventListener('focusin', clearWordInactiveSelection, { signal: viewEvents.signal });
  let wordFocusBeforeTool: { range: WordHistorySelection; revision: number } | undefined;
  documentRoot.addEventListener('keydown', event => {
    if (document?.format !== 'docx' || event.key !== 'F7' || event.defaultPrevented || event.isComposing
      || paperInput.composing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey
      || !(event.target instanceof HTMLElement) || event.target.closest('input,textarea,select,dialog')) return;
    event.preventDefault();
    if (!event.repeat) scanWordSpelling(ribbon);
  }, { signal: viewEvents.signal });
  host.addEventListener('keydown', event => {
    if (document?.format !== 'docx' || event.key !== 'F6' || event.isComposing || paperInput.composing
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
  viewEvents.signal.addEventListener('abort', clearWordInactiveSelection, { once: true });
  documentRoot.addEventListener('input', () => closeWordFormatBar?.());
  documentRoot.addEventListener('mousedown', event => {
    if (document?.format !== 'docx' || !wordEditable() || event.detail !== 3 || event.button !== 0
      || event.shiftKey || event.altKey || event.metaKey || event.ctrlKey || !(event.target instanceof Element)
      || event.target.closest('button, input, select, [data-word-picture], [data-word-equation-ordinal]')) return;
    const paragraph = wordBodyParagraph(event.target);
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
      const next = location && wordBodyParagraph(location.startContainer);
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
    if(event.detail===2 && event.button===0 && document?.format==='pdf' && !pdfFilling && event.target instanceof Element){
      const picked=pdfReader?.contextWidget(event.target,event.clientX,event.clientY);
      if(picked){
        event.preventDefault();
        const {page,field,widget}=picked;
        pdfTarget={page,field:{...field,widget},fieldWidgets:[{field,widget}]};
        syncRibbon();renderInspector();openFieldProperties();return;
      }
    }
  },true);
  documentRoot.addEventListener('dblclick', event => {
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
    const paragraph = wordInputTarget(event.target);
    if (paragraph && !documentRoot.isContentEditable && !(event.target instanceof HTMLTextAreaElement)) editWordParagraph(paragraph);
  });
  function wordFloatingDrawingKey(event: KeyboardEvent, object: HTMLElement): boolean {
    const anchor = object.dataset.wordFloatingAnchor;
    if (!anchor || event.defaultPrevented || (event.target !== object && event.target !== documentRoot)
      || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return false;
    if (event.key === 'Escape') return placeWordRange?.(editorUI.get('docx').wordParagraphSelection(anchor, 0, 0), true) ?? false;
    if (documentRoot.hasAttribute('data-word-floating-moving')
      || !object.matches(':is([data-word-picture],[data-word-native-shape],[data-word-text-box]):not([data-word-connector])')) return false;
    const word = obj(snapshot.word);
    if (word.trackChanges === true || obj(obj(word.settings).documentProtection).enforcement === true) return false;
    const position = editorUI.get('docx').wordFloatingPlacement(object);
    const page = object.closest<HTMLElement>('.office-page');
    if (!position || !page) return false;
    const x = event.key === 'ArrowLeft' ? -1 : event.key === 'ArrowRight' ? 1 : 0;
    const y = event.key === 'ArrowUp' ? -1 : event.key === 'ArrowDown' ? 1 : 0;
    if (!x && !y) return false;
    const nextX = position.x + x * 4 / 3;
    const nextY = position.y + y * 4 / 3;
    const withinPage = x ? nextX >= 0 && nextX <= page.offsetWidth - position.width
      : nextY >= 0 && nextY <= page.offsetHeight - position.height;
    if (withinPage && !event.repeat) command({ command: editorUI.get('docx').wordFloatingPositionCommand(position, x ? { x: nextX } : { y: nextY }) });
    return true;
  }
  documentRoot.addEventListener('keydown', event => {
    if (document?.format !== 'docx' || event.isComposing || paperInput.composing || event.keyCode === 229) return;
    if (event.target===documentRoot && wordEditable() && !wordStoryEdit && !event.defaultPrevented
        && (event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey && event.key.toLowerCase()==='a') {
      event.preventDefault();
      event.stopPropagation();
      selectWordScope('all');
      return;
    }
    // Crop owns Enter before the ordinary picture-selection handler can consume it.
    if (pictureCrop && (event.key === 'Escape' || event.key === 'Enter')
      && (event.target === documentRoot || event.target instanceof Node && pictureCrop.frame.contains(event.target))) {
      event.preventDefault();
      event.stopPropagation();
      if (event.key === 'Escape' && pictureCrop.editor.cancelDrag()) return;
      if (event.key === 'Escape' && pictureCrop.editor.ratio) { closeWordPictureCrop(); return }
      applyWordPictureCrop();
      return;
    }
    if (document?.format === 'docx' && equations.move(event)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (document?.format === 'docx' && wordTableSelectionKey(event)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    const selectedObject = ':is([data-word-picture],[data-word-graphic],[data-word-equation-ordinal])[data-selected]';
    const object = event.target instanceof Element && (event.target.closest<HTMLElement>(selectedObject)
      ?? (event.target === documentRoot && window.getSelection()?.isCollapsed ? documentRoot.querySelector<HTMLElement>(selectedObject) : null));
    if (object && document?.format === 'docx' && !pictureCrop && object.hasAttribute('data-word-text-box')
      && (event.key === 'Enter' || event.key === 'F2') && !event.defaultPrevented
      && (event.target === object || event.target === documentRoot)
      && !event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey && editWordTextBox(object)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (document?.format === 'docx' && event.key === 'Enter' && !event.ctrlKey && !event.metaKey && !event.altKey
      && event.target instanceof HTMLElement && event.target.isContentEditable
      && (event.target === documentRoot || event.target.hasAttribute('data-word-paper-text'))) {
      const range = editorUI.get('docx').wordPaperSelection(documentRoot);
      if (range) {
        event.preventDefault();
        event.stopPropagation();
        applyWordPaperInput({ type: event.shiftKey ? 'insertLineBreak' : 'insertParagraph', text: '', range });
        return;
      }
    }
    if (document?.format === 'docx' && wordEditable() && !event.defaultPrevented && !object
      && (navigator.platform.startsWith('Mac') ? event.metaKey && !event.ctrlKey : event.ctrlKey && !event.metaKey)
      && !event.altKey && !event.shiftKey && ['1','5','2'].includes(event.key) && event.target===documentRoot) {
      const selected=wordQuickSelection(undefined,false,true);
      if (!selected) return;
      const {start,end}=selected.range;
      const word=obj(snapshot.word), first=wordNodes.get(start.paragraphId);
      const {aligned,paragraphCommand}=editorUI.get('docx').wordFormattingTarget(list(word.blocks),first,selected.range,start.offset,end.offset);
      if (!aligned.length || start.paragraphId!==end.paragraphId && aligned.length<selected.parts.length
        || !editorUI.get('docx').wordRangeAllowed(word,selected.parts)) return;
      event.preventDefault();
      event.stopPropagation();
      const update=paragraphCommand({lineRule:'auto',lineSpacing:event.key==='5'?1.5:Number(event.key)});
      if (!event.repeat && update) app.act(()=>tools.dispatch(update));
      return;
    }
    if (document?.format==='docx' && event.target===documentRoot && wordEditable() && !object && !event.defaultPrevented) {
      const mac=navigator.platform.startsWith('Mac');
      const primary=mac ? event.metaKey : event.ctrlKey;
      const key=event.code || 'Key'+event.key.toUpperCase();
      if(primary && !(mac?event.ctrlKey:event.metaKey) && event.shiftKey && !event.altKey
          && !event.isComposing && !paperInput.composing && (key==='KeyE'||key==='Digit7') && wordReview.mode==='markup'){
        const word=obj(snapshot.word);
        if(obj(obj(word.settings).documentProtection).enforcement)return;
        const ids=editorUI.get('docx').wordLogicalRevisions(list(word.revisions)).map(r=>text(r.id));
        if(key==='Digit7'&&!ids.length)return;
        event.preventDefault();
        event.stopPropagation();
        if(!event.repeat)app.act(()=>tools.dispatch(key==='KeyE'
          ?{kind:'word.setTrackChanges',enabled:!word.trackChanges}
          :{kind:'word.resolveRevisions',scope:{ids},resolution:'accept'}));
        return;
      }
      if(primary && !(mac?event.ctrlKey:event.metaKey) && !event.shiftKey && key==='KeyP' && !event.isComposing && !paperInput.composing) {
        event.preventDefault();
        event.stopPropagation();
        if (!event.repeat) app.act(()=>printWordDocument(undefined,event.altKey?'preview':'print'));
        return;
      }
      if(primary && !(mac?event.ctrlKey:event.metaKey) && !event.shiftKey && !event.altKey && event.key==='Enter' && !event.isComposing) {
        const selected=wordQuickSelection(undefined,false,true);
        const word=obj(snapshot.word),start=selected?.range.start,end=selected?.range.end;
        if(selected && start && end && start.paragraphId===end.paragraphId && start.offset===end.offset
          && !word.trackChanges && !obj(obj(word.settings).documentProtection).enforcement && editorUI.get('docx').wordRangeAllowed(word,selected.parts)
          && list(word.blocks).some(p=>p.type==='paragraph'&&p.id===start.paragraphId&&!p.parentContentControlId)){
          event.preventDefault();
          event.stopPropagation();
          if(!event.repeat)app.act(()=>tools.dispatch({kind:'word.insertHardBreak',breakType:'page',
            paragraphId:start.paragraphId,offset:start.offset}));
          return;
        }
      }
      const special=primary && !event.shiftKey && key==='KeyV' && (mac ? event.ctrlKey && !event.altKey : event.altKey && !event.metaKey);
      const plain=primary && event.shiftKey && key==='KeyV' && (mac ? event.altKey && !event.ctrlKey : !event.altKey && !event.metaKey);
      if (plain || special) {
        const selected=wordQuickSelection(undefined,false,true);
        const at=selected && wordClipboardSelection(selected.range);
        if (selected && at) {
          event.preventDefault();
          event.stopPropagation();
          if (event.repeat) return;
          const anchor=selected.anchor();
          closeWordFormatBar?.();
          if (special) app.act(()=>wordPasteSpecial(documentRoot,false,selected,anchor));
          else app.act(async()=>{if(await prepareWordQuickAction(selected))await pasteWord('plain',undefined,at,selected.range)});
          return;
        }
      }
      if (primary && !(mac?event.ctrlKey:event.metaKey) && !event.shiftKey &&
          (event.altKey ? key==='KeyM' : key==='KeyD'||key==='KeyK')) {
        const selected=wordQuickSelection();
        const dialog=selected && wordSelectionDialogs(selected).find(item=>item.shortcut?.endsWith(key.slice(-1)));
        if (dialog) {
          event.preventDefault();
          event.stopPropagation();
          if (!event.repeat) { closeWordFormatBar?.(); dialog.run?.() }
          return;
        }
      }
    }
    const strikeKey=event.shiftKey && event.key.toLowerCase()==='x';
    const scriptKey=event.code==='Equal'||event.key==='='||event.shiftKey && event.key==='+';
    if (document?.format === 'docx' && wordEditable() && !object && !event.defaultPrevented && !event.isComposing && !paperInput.composing
      && (navigator.platform.startsWith('Mac') ? event.metaKey && !event.ctrlKey : event.ctrlKey && !event.metaKey)
      && !event.altKey && (strikeKey || scriptKey || !event.shiftKey && ['b', 'i', 'u'].includes(event.key.toLowerCase()))
      && event.target === documentRoot) {
      const selected = wordQuickSelection(undefined, false, true);
      if (!selected) return;
      const collapsed = selected.range.start.paragraphId === selected.range.end.paragraphId
        && selected.range.start.offset === selected.range.end.offset;
      const formatting = editorUI.get('docx').wordRunFormatting(selected.parts, collapsed ? wordTyping?.format ?? {} : undefined, editorUI.get('docx').wordRangeAllowed(obj(snapshot.word),selected.parts));
      const key = event.key.toLowerCase();
      event.preventDefault();
      event.stopPropagation();
      if (event.repeat || !formatting.canFormat) return;
      const position=event.shiftKey?'superscript':'subscript';
      if (scriptKey) editorUI.get('docx').lastWordFormat(tools).script=position;
      const changes = strikeKey ? formatting.patch({strike:!formatting.formats.every(r=>r.strike || r.doubleStrike), doubleStrike:false})
        : scriptKey ? formatting.patch({verticalAlign:formatting.uniform('verticalAlign') && formatting.format.verticalAlign===position?'baseline':position})
        : key === 'u' ? formatting.toggleUnderline() : formatting.toggle(key === 'b' ? 'bold' : 'italic');
      if (changes) app.act(() => tools.dispatch(changes));
      return;
    }
    if (wordEditable() && document?.format === 'docx' && (event.key === 'Enter' || event.key === ' ')
      && event.target instanceof HTMLElement && event.target.matches('[data-word-picture][role="group"]')) {
      event.preventDefault();
      selectWord(event.target);
      return;
    }
    if (object && wordEditable() && document?.format === 'docx' && !pictureCrop) {
      if (object.dataset.wordDiagramNode && ['Escape', 'Delete', 'Backspace'].includes(event.key)) {
        event.preventDefault();
        event.stopPropagation();
        if (event.key === 'Escape') {
          editorUI.get('docx').clearDiagramNode(object);
          object.focus({ preventScroll: true });
          selectWord(object);
          syncRibbon();
        }
        return;
      }
      if (wordFloatingDrawingKey(event, object)) {
        event.preventDefault();
        event.stopPropagation();
        return;
      }
      const drawingId = object.dataset.wordPicture ?? object.dataset.wordGraphic;
      const mathId = event.target === object ? object.querySelector('math[data-word-math]')?.getAttribute('data-word-math') : undefined;
      if (mathId && (event.key === 'Delete' || event.key === 'Backspace')) {
        event.preventDefault();
        event.stopPropagation();
        const wordParagraph = object.closest<HTMLElement>('[data-paragraph]');
        const paragraphId = wordParagraph?.dataset.paragraph;
        const offset = wordParagraph && object.parentNode
          ? editorUI.get('docx').wordSourceOffset(wordParagraph, { node: object.parentNode, offset: Array.prototype.indexOf.call(object.parentNode.childNodes, object) }) : 0;
        const caret = paragraphId ? editorUI.get('docx').wordParagraphSelection(paragraphId, offset, offset) : undefined;
        app.act(() => applyCommand({ command: { kind: 'word.deleteMath', mathId } }, undefined, { before: caret, after: caret }));
        return;
      }
      if (drawingId && (event.key === 'Delete' || event.key === 'Backspace') && obj(snapshot.word).trackChanges !== true) {
        event.preventDefault();
        event.stopPropagation();
        command({ command: { kind: 'word.deleteDrawing', drawingId } });
        return;
      }
      const exitGraphic = event.key === 'Escape' && object.matches('[data-word-chart],[data-word-diagram]');
      if (event.key === 'ArrowLeft' || event.key === 'ArrowRight' || exitGraphic) {
        const right = event.key !== 'ArrowLeft';
        const paragraph = object.closest<HTMLElement>('[data-paragraph]');
        const anchor = object.dataset.wordFloatingAnchor;
        if (paragraph?.hasAttribute('data-word-paper-text')) {
          event.preventDefault();
          documentRoot.focus({ preventScroll: true });
          const range = window.document.createRange();
          if (right) range.setStartAfter(object); else range.setStartBefore(object);
          range.collapse(true);
          const selection = window.getSelection();
          selection?.removeAllRanges();
          selection?.addRange(range);
          selectWord(paragraph, selection);
          return;
        }
        if (anchor) {
          event.preventDefault();
          const offset = right ? text(wordNodes.get(anchor)?.text).length : 0;
          placeWordRange?.(editorUI.get('docx').wordParagraphSelection(anchor, offset, offset), true);
          return;
        }
        if (object.matches('[data-word-text-box],[data-word-chart],[data-word-diagram]')) {
          // A paragraph containing just an inline drawing may have no editable text of its own.
          event.preventDefault();
          const cell = object.closest('[data-word-cell]');
          const candidates = [...documentRoot.querySelectorAll<HTMLElement>('p[data-word-paper-text][data-paragraph]')]
            .filter(p => p.closest('[data-word-cell]') === cell &&
              !p.closest('.word-page-story,.word-page-notes,[data-word-graphic],[data-word-repeated-header],[hidden]'));
          const next = (right ? candidates : candidates.reverse()).find(p =>
            !p.contains(object) && !!(object.compareDocumentPosition(p) & (right ? Node.DOCUMENT_POSITION_FOLLOWING : Node.DOCUMENT_POSITION_PRECEDING)));
          const destination = next ?? (exitGraphic ? candidates.at(-1) : undefined);
          if (destination?.dataset.paragraph) {
            const offset = next && right ? editorUI.get('docx').wordFragmentStart(destination) : editorUI.get('docx').wordFragmentEnd(destination);
            placeWordRange?.(editorUI.get('docx').wordParagraphSelection(destination.dataset.paragraph,offset,offset),true);
          } else if (exitGraphic) {
            object.removeAttribute('data-selected');
            documentRoot.focus({ preventScroll: true });
            selectWord(object.closest<HTMLElement>('[data-paragraph]') ?? undefined);
          }
          return;
        }
      }
    }
    if (document?.format === 'docx' && wordEditable() && event.target === documentRoot
      && !event.altKey && !event.metaKey && !event.ctrlKey && !event.shiftKey
      && (event.key === 'Backspace' || event.key === 'Delete')) {
      const range = editorUI.get('docx').wordPaperSelection(documentRoot);
      if (range) {
        event.preventDefault();
        event.stopPropagation();
        applyWordPaperInput({ type: event.key === 'Backspace' ? 'deleteContentBackward' : 'deleteContentForward', text: '', range });
        return;
      }
    }
    // Locating a hit moves focus out of the modeless Find window and back
    // to the page. Escape still dismisses Find before exiting the story.
    if (wordSearch?.open && event.key === 'Escape' && !event.isComposing && !paperInput.composing
      && !event.defaultPrevented && (event.target === documentRoot ||
        event.target instanceof HTMLElement && !!event.target.closest('[data-paragraph]'))) {
      event.preventDefault();
      event.stopPropagation();
      wordSearch.close();
      return;
    }
    if (event.target === documentRoot && event.key === 'Escape') {
      if (wordEditable() && !event.defaultPrevented && !wordStoryEdit && !wordTarget.cellRange
          && !wordFormatBrush && !wordTableBorderMode && !wordBoxTool && !pictureCrop && !grouping.boxActive()) {
        const range=editorUI.get('docx').wordPaperSelection(documentRoot);
        if (range && (range.start.paragraphId!==range.end.paragraphId || range.start.offset!==range.end.offset)) {
          event.preventDefault();
          closeWordFormatBar?.();
          wordCopySelection?.clear();
          const focus=range.backward?range.start:range.end;
          placeWordRange?.({start:focus,end:focus},true);
          return;
        }
      }
      if (wordStoryEdit) {
        event.preventDefault();
        closeWordPageStory();
        return;
      }
      const frame = wordBodyParagraph(window.getSelection()?.focusNode ?? null)?.closest<HTMLElement>('[data-word-text-edit]');
      if (frame) {
        event.preventDefault();
        window.getSelection()?.removeAllRanges();
        frame.focus({ preventScroll: true });
        selectWord(frame);
        return;
      }
    }
    if (event.target === documentRoot && /^(Arrow|Home|End|Page|Tab)/u.test(event.key)) {
      paperInteraction++;
      wordTyping = undefined;
      const next = wordEditable() ? editorUI.get('docx').moveWordPaperBoundary(documentRoot, event) : undefined;
      if (next) {
        selectWord(next, window.getSelection());
        return;
      }
      if (wordEditable() && event.shiftKey && !event.altKey && !event.ctrlKey && !event.metaKey
        && (event.key === 'ArrowLeft' || event.key === 'ArrowRight')) {
        const selection = window.getSelection();
        if (selection && editorUI.get('docx').wordPaperSelection(documentRoot)) {
          const direction=event.key === 'ArrowLeft' ? 'left' : 'right';
          const {anchorNode,anchorOffset,focusNode,focusOffset}=selection;
          if (anchorNode && focusNode && wordBodyParagraph(anchorNode)!==wordBodyParagraph(focusNode)) {
            // Blink can reverse an existing backward range across editable
            // blocks. Move only its active end and retain the user's anchor.
            selection.collapse(focusNode,focusOffset);
            selection.modify('move',direction,'character');
            selection.setBaseAndExtent(anchorNode,anchorOffset,selection.focusNode??focusNode,
              selection.focusNode?selection.focusOffset:focusOffset);
          } else selection.modify('extend',direction,'character');
          event.preventDefault();
          return;
        }
      }
      if (event.shiftKey && /^(Arrow|Home|End|Page)/u.test(event.key)) {
        const selection = window.getSelection();
        if (selection?.direction === 'none' && !selection.isCollapsed && selection.anchorNode && selection.focusNode && editorUI.get('docx').wordPaperSelection(documentRoot)) {
          selection.setBaseAndExtent(selection.anchorNode, selection.anchorOffset, selection.focusNode, selection.focusOffset);
        }
      }
    }
    if (event.key === 'F2' && editWordTextBox(event.target)) {
      event.preventDefault();
      return;
    }
    if (event.key === 'F2' && event.target === documentRoot) {
      const paragraph = wordBodyParagraph(window.getSelection()?.focusNode ?? null);
      if (paragraph?.hasAttribute('data-inline-editable')) {
        event.preventDefault();
        editWordParagraph(paragraph);
        return;
      }
    }
    if (event.key === 'Escape' && wordFormatBrush) {
      setWordFormatBrush();
      event.preventDefault();
      return;
    }
    if (event.key === 'Escape' && !event.isComposing && wordEditable() && wordTarget.table?.id) {
      const id = CSS.escape(text(wordTarget.table.id));
      const selected = documentRoot.querySelector<HTMLTableElement>('table[data-word-table="' + id + '"]');
      const outer = editorUI.get('docx').wordCell(selected?.parentElement);
      const range = editorUI.get('docx').wordCellRange(outer, outer, true);
      if (outer && range) {
        event.preventDefault();
        window.getSelection()?.removeAllRanges();
        documentRoot.focus({ preventScroll: true });
        selectWord(outer, undefined, { start: 0, end: 0 }, range);
        showWordTableSelectionTools();
        return;
      }
    }
    if (event.key === 'Tab' && wordEditable() && event.target instanceof Element
      && (event.target === documentRoot || !event.target.closest('input,textarea,select,[contenteditable]'))) {
      const owner = event.target === documentRoot ? wordBodyParagraph(window.getSelection()?.focusNode ?? null) : event.target;
      const current = owner && editorUI.get('docx').wordCell(owner);
      const tableId = current?.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable;
      if (current && tableId) {
        const positions = editorUI.get('docx').wordTableCells(documentRoot, tableId);
        const index = positions.findIndex(cell => cell.dataset.wordCell === current.dataset.wordCell);
        const next = index >= 0 ? positions[index + (event.shiftKey ? -1 : 1)] : undefined;
        if (next) {
          event.preventDefault();
          const page = Number(next.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
          if (page && page !== wordPage) openPage?.(page);
          const target = next.querySelector<HTMLElement>('[data-inline-editable]') ?? next;
          const paragraphId = target.dataset.paragraph;
          if (paragraphId && placeWordRange?.(editorUI.get('docx').wordParagraphSelection(paragraphId, 0, 0), true)) return;
          if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
          target.focus({ preventScroll: true });
          target.scrollIntoView({ block: 'nearest' });
        }
        if (!next && !event.shiftKey && index >= 0 && index === positions.length - 1
          && obj(obj(obj(snapshot.word).settings).documentProtection).enforcement !== true) {
          const rowId = current.closest<HTMLElement>('tr[data-word-row]')?.dataset.wordRow;
          if (rowId) {
            event.preventDefault();
            if (!event.repeat) command({ editInsertedTableRow: true,
              command: { kind: 'word.insertTableRow', tableId, referenceRowId: rowId, position: 'after' } });
          }
        }
        if (event.defaultPrevented) return;
      }
    }
    if (event.target === documentRoot && event.key === 'Tab' && !event.ctrlKey && !event.metaKey && !event.altKey
      && wordEditable() && !wordTarget.table) {
      const range = editorUI.get('docx').wordPaperSelection(documentRoot);
      if (range) {
        const { start, end } = range;
        const block = wordNodes.get(start.paragraphId);
        if (start.paragraphId === end.paragraphId && start.offset === 0 && end.offset === 0 && block?.numberingId) {
          const word = obj(snapshot.word);
          if (word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true) {
            const numbering = list(obj(word.numbering).instances).find(item => item.id === block.numberingId);
            const delta = event.shiftKey ? -1 : 1;
            if (list(numbering?.levels).some(level => level.index === number(block.numberingLevel) + delta)) {
              event.preventDefault();
              command({ command: { kind: 'word.editList', action: 'level', delta, startParagraphId: start.paragraphId, endParagraphId: end.paragraphId } });
              return;
            }
          }
        }
        if (!event.shiftKey) {
          event.preventDefault();
          applyWordPaperInput({ type: 'insertText', text: '\t', range });
          return;
        }
      }
    }
    if (event.key === 'Enter' && !event.isComposing && event.target instanceof HTMLElement && event.target.matches('.word-equation-linear')) {
      event.preventDefault();
      const address = equations.address(event.target);
      app.act(() => equations.switchView(false, address));
      return;
    }
    if (event.key === 'Enter' && !event.isComposing && event.target instanceof HTMLElement && event.target.hasAttribute('data-word-equation-ordinal')) {
      event.preventDefault();
      selectWord(event.target);
      syncRibbon();
      officeRibbon.activate('equation');
      return;
    }
    if (event.key === 'Enter' && !event.isComposing && equations?.editSlot(event.target)) { event.preventDefault(); return }
    const target = event.key === 'Enter' && event.target instanceof HTMLElement && editorUI.get('docx').wordPageStoryTarget(event.target);
    if (target) {
      event.preventDefault();
      wordPageEditor.enter(event.target as HTMLElement, target);
      return;
    }
    const paragraph = wordInputTarget(event.target);
    if (!paragraph || event.target !== paragraph || event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return;
    const starting = Array.from(event.key).length === 1;
    if (event.key !== 'F2' && (!starting || documentRoot.isContentEditable)) return;
    event.preventDefault();
    editWordParagraph(paragraph, starting ? event.key : undefined);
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
  function slideCanvas(base: Fields, item: Fields, deferBackground = false, slidesUI = editorUI.get('pptx')): HTMLDivElement {
    const surface = element('div', 'slide-surface');
    if (typeof item.id === 'string') surface.dataset.slideId = item.id;
    if (item.hidden) { surface.dataset.hiddenSlide = ''; surface.setAttribute('aria-label', app.tr('slideHidden')) }
    const { width, height } = slidesUI.slideDimensions(base, item);
    surface.style.aspectRatio = String(width / height);
    if (!deferBackground) slideBackground(surface, item, { width, height }, pictureUrl, slidesUI);
    return surface;
  }
  function slideBackground(surface: HTMLElement, item: Fields, size: { width: number; height: number }, resource: (key: string) => Promise<string>, slidesUI: typeof import('@mokrew/growth.document.pptx/ui'), signal?: AbortSignal): void {
    const fill = obj(obj(item.background).fill);
    if (fill.kind) slidesUI.paintSlideBackground(surface, fill, size, resource, signal);
    else surface.style.background = color(item.background);
  }
  async function renderSlidePage(base: Fields, item: Fields, thumbnail: boolean | 'companion', paper: HTMLElement,
    signal: AbortSignal, revision: number, astRevision?: number, navigate?: (index: number) => void): Promise<void> {
    delete paper.dataset.documentRevision;
    delete paper.dataset.astRevision;
    if (astRevision !== undefined) paper.dataset.projectedAstRevision = String(astRevision);
    const work = presentationMedia.resources.assets(signal, revision, astRevision, undefined, thumbnail !== 'companion');
    slideSurface(base, item, thumbnail, undefined, paper, navigate, work);
    if (!thumbnail && paper.dataset.documentPage) {
      slideCommentMarkerStates.delete(paper);
      paintSlideCommentMarkers(paper, item, Number(paper.dataset.documentPage));
    }
    await work.ready();
    paper.dataset.documentRevision = String(revision);
    if (astRevision !== undefined) paper.dataset.astRevision = String(astRevision);
    if (!thumbnail && paper === currentSlideSurface()) {
      syncSlideMotionPath();
      slideRecovery.restore(paper);
      if (slideMasterFocusReturn === item.id && !slideMasterSelection && document?.mode === 'edit' && !signal.aborted) {
        slideMasterFocusReturn = undefined;
        if (window.document.activeElement === window.document.body) focusCurrentSlide(paper);
      }
    }
  }
  function nextSlideSelection(key: string, additive: boolean): string[] {
    if (!additive) return [key];
    return shapeIds.includes(key) ? shapeIds.filter(id => id !== key) : [...shapeIds, key];
  }
  function setSlidePathTarget(shapeId?: string): void {
    slidePathControls?.abort();
    slidePathTarget = undefined;
    if (!shapeId || shapeIds.length !== 1 || shapeIds[0] !== shapeId) return;
    const node = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(shapeId) + '"]');
    const reveal = node && slidePathEditors.get(node);
    if (!reveal) return;
    slidePathTarget = { slideId: currentSlide().id, shapeId };
    reveal();
  }
  function leaveSlidePathEditing(): boolean {
    if (!slidePathTarget) return false;
    const surface = currentSlideSurface();
    const shape = surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(slidePathTarget.shapeId) + '"]');
    setSlidePathTarget();
    (shape ?? surface)?.focus({ preventScroll: true });
    syncRibbon();
    return true;
  }
  function startSelectedSlideCrop(): void {
    if (document?.format !== 'pptx' || document.mode !== 'edit' || slideMasterSelection || shapeIds.length !== 1 || !request) return;
    const item = currentSlide();
    const shape = editorUI.get('pptx').slideTargets(list(item.elements)).find(({ shape }) => shape.id === shapeIds[0])?.shape;
    const surface = documentRoot.querySelector<HTMLElement>('.slide-surface[data-document-page="' + (slide + 1) + '"]:not([hidden])');
    const node = shape && surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(text(shape.id)) + '"]');
    if (shape?.type !== 'image' || !node || !surface) return;
    closeSlideCrop?.();
    closeSlideCrop = editorUI.get('pptx').startSlidePictureCrop(app, node, surface, item, shape, request.signal,
      mutation => command({ command: mutation }));
  }
  function paintSlideSelection(surface: Element | null, ids: readonly string[], cell?: string, cellEnd?: string): void {
    const selected: HTMLElement[] = [];
    for (const shape of surface?.querySelectorAll<HTMLElement>('[data-slide-shape]') ?? []) {
      const active = ids.includes(shape.dataset.slideShape ?? '');
      shape.classList.toggle('office-active-object', active);
      slideChartControls.get(shape)?.sync();
      presentationMedia.activation(shape)?.(active && ids.length === 1);
      if (active) selected.push(shape);
    }
    for (const candidate of surface?.querySelectorAll<HTMLElement>('[data-slide-cell][aria-selected]') ?? []) {
      if (candidate.dataset.slideCell !== cell) candidate.removeAttribute('aria-selected');
      candidate.removeAttribute('data-slide-cell-range');
    }
    const activeCell = cell ? surface?.querySelector('[data-slide-cell="' + CSS.escape(cell) + '"]') : undefined;
    const range = cellEnd ? editorUI.get('pptx').slideTableRange(editorUI.get('pptx').selectedSlideTable(currentSlide(), ids), cell, cellEnd) : undefined;
    const table = range && activeCell?.closest('table');
    if (table) editorUI.get('pptx').paintSlideTableRange(table, range);
    else activeCell?.setAttribute('aria-selected', 'true');
    if (surface === documentRoot) {
      for (const page of documentRoot.querySelectorAll('.slide-surface')) slideSelectionFrames.get(page)?.([]);
    } else if (surface) slideSelectionFrames.get(surface)?.(selected, ids.at(-1));
    paintSlideDiagramSelection(surface);
  }

  function paintSlideDiagramSelection(surface: Element | null = currentSlideSurface()): void {
    const selection = slideDiagramSelection?.slideId === currentSlide().id ? slideDiagramSelection : undefined;
    for (const node of surface?.querySelectorAll<HTMLButtonElement>('[data-slide-diagram-node]') ?? []) {
      const owner = node.closest<HTMLElement>('[data-slide-shape]')?.dataset.slideShape;
      node.setAttribute('aria-pressed', String(Boolean(selection && selection.shapeId === owner && selection.nodeId === node.dataset.slideDiagramNode)));
    }
  }

  function selectSlideDiagramNode(page: Fields, shape: Fields, nodeId: string): void {
    if (page.id !== currentSlide().id || shapeIds.length !== 1 || shapeIds[0] !== shape.id) return;
    const changed = slideDiagramSelection?.nodeId !== nodeId;
    slideDiagramSelection = { slideId: page.id, shapeId: shape.id, nodeId };
    paintSlideDiagramSelection();
    if (changed) scheduleRibbon();
    slidePanels.syncDiagram(shape, nodeId);
  }

  function setSlideSelection(ids: string[], surface: Element | null, cell?: string, cellEnd?: string, chart?: ChartElement, pivot = cell): void {
    slideSearch.forget();
    slideTextToolbarFrame.cancel();
    closeSlideTools?.();
    const changed = shapeIds.length !== ids.length || ids.some((id, index) => shapeIds[index] !== id);
    if (changed || cell !== slideCell || cellEnd !== slideCellEnd || chartElementKey(chart) !== chartElementKey(slideChartElement))
      slideSelectionChoice++;
    if (changed) {
      closeSlideCrop?.();
      stopSlidePreview();
    }
    if (slideTableTool && (ids.length !== 1 || ids[0] !== slideTableTool.shapeId)) stopSlideTableTool();
    if (slideInspector === 'animation' && !properties.hidden) {
      const effects = list(currentSlide().animations).filter(effect => ids.includes(text(effect.targetShapeId)));
      if (!effects.some(effect => effect.id === activeSlideAnimation)) {
        activeSlideAnimation = ids.length === 1 ? text(effects[0]?.id) || undefined : undefined;
      }
    }
    if (slidePathTarget && (ids.length !== 1 || ids[0] !== slidePathTarget.shapeId)) setSlidePathTarget();
    slideCell = cell;
    slideCellEnd = cellEnd;
    tablePivot = pivot;
    slideChartElement = chart;
    if (slideDiagramSelection && (slideDiagramSelection.slideId !== currentSlide().id || ids.length !== 1
      || ids[0] !== slideDiagramSelection.shapeId)) slideDiagramSelection = undefined;
    shapeIds = ids;
    slidePanels.revealObjects();
    if (ids.length) localStorage.setItem(slideSelectionKey, JSON.stringify({ slideId: currentSlide().id, ids, cell, cellEnd }));
    else localStorage.removeItem(slideSelectionKey);
    slideTextRange = undefined;
    updateSlideRulers?.();
    paintSlideSelection(surface, ids, cell, cellEnd);
    syncRibbon();
  }
  function selectSlideShape(node: HTMLElement, cell: string | undefined, toggle = false): void {
    const ids = nextSlideSelection(node.dataset.slideShape!, toggle);
    setSlideSelection(ids, node.closest('.slide-surface'), ids.length === 1 && ids[0] === node.dataset.slideShape ? cell : undefined);
  }

  function focusSlideShape(surface: HTMLElement, node: HTMLElement, cell?: HTMLElement | null): void {
    const primary = shapeIds.at(-1);
    const target = shapeIds.includes(node.dataset.slideShape ?? '') ? cell ?? node
      : primary ? surface.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(primary) + '"]') : undefined;
    (target ?? surface).focus({ preventScroll: true });
  }

  function leaveSlideSelection(surface: HTMLElement): void {
    const nodes = [...surface.querySelectorAll<HTMLElement>('[data-slide-shape].office-active-object')];
    const parent = nodes[0] && editorUI.get('pptx').slideParentGroup(nodes[0]);
    const target = slideCell && nodes.length === 1 ? nodes[0]
      : parent && nodes.every(node => editorUI.get('pptx').slideParentGroup(node) === parent) ? parent : undefined;
    setSlideSelection(target?.dataset.slideShape ? [target.dataset.slideShape] : [], surface);
    (target ?? surface).focus({ preventScroll: true });
  }
  function focusSlideTableCell(table: Fields, surface: Element | null, row: number, column: number, edit = false): void {
    const rows = list(table.rows);
    const atRow = Math.min(row, rows.length - 1);
    const atColumn = Math.min(column, list(table.columns).length - 1);
    const cell = rows.flatMap(item => list(item.cells)).find(item => !item.horizontalMerge && !item.verticalMerge
      && number(item.row) <= atRow && atRow < number(item.row) + Math.max(1, number(item.rowSpan))
      && number(item.column) <= atColumn && atColumn < number(item.column) + Math.max(1, number(item.columnSpan)));
    const id = text(cell?.id);
    setSlideSelection([text(table.id)], surface, id || undefined);
    const target = id ? surface?.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(id) + '"]') : undefined;
    target?.focus({ preventScroll: true });
    if (edit && target) slideCellEditors.get(target)?.();
  }
  function slideSurface(base: Fields, item: Fields, thumbnail: boolean | 'print' | 'companion' | 'transition' = false,
    actionInShow?: (action: Fields, node: HTMLElement, hover: boolean) => void, surface: HTMLElement = slideCanvas(base, item),
    companionNavigate?: (index: number) => void, work?: SlideAssetScope, mediaLifetime?: AbortSignal,
    showAudio?: ReturnType<typeof slideShowAudio>, slidesUI = editorUI.get('pptx')): HTMLElement {
    const presenting = !!actionInShow;
    const staticPreview = Boolean(thumbnail) && thumbnail !== 'companion' && !presenting;
    const documentSurface = !thumbnail && !presenting;
    const editingSignal = documentSurface ? work?.signal ?? request?.signal : undefined;
    const { width, height } = slidesUI.slideDimensions(base, item);
    const resourceUrl = work?.url ?? pictureUrl;
    if (work) slideBackground(surface, item, { width, height }, resourceUrl, slidesUI, work.signal);
    const slides = list(base.slides);
    const markersByShape = new Map<string, { id: string; order: number }[]>();
    if (documentSurface && document?.mode === 'edit' && !slideMasterSelection) {
      for (const [index, effect] of list(item.animations).entries()) {
        const target = text(effect.targetShapeId);
        const markers = markersByShape.get(target) ?? [];
        markers.push({ id: text(effect.id), order: index + 1 });
        markersByShape.set(target, markers);
      }
    }
    const placeShape = slidesUI.mountSlideScene(surface, { width, height }, {
      app, base, item, slides, staticPreview, documentSurface, printing: thumbnail === 'print', actionInShow,
      navigate: page => (companionNavigate ?? openPage)?.(page),
      submit: documentSurface && document?.format === 'pptx' && document.mode === 'edit'
        ? mutation => command({ command: mutation }) : undefined,
      work, pictureUrl: resourceUrl, editingSignal, slideTypography,
      lifetime: work?.signal ?? request?.signal,
      measure: documentSurface ? async (command, signal) => {
        const revision = document?.revision;
        const plan = await get({ view: 'presentation-frame-text', revision, command }, signal);
        if (!signal.aborted && document?.revision === revision && plan.document.revision === revision) return plan.content.frame;
      } : undefined,
      master: Boolean(slideMasterSelection), media: presentationMedia, mediaLifetime, showAudio,
      get disposed() { return disposed },
    }, {
      editing: !thumbnail && document?.mode === 'edit',
      transition: thumbnail === 'transition',
      placing: shape => shape === slideTextPlacement?.shape,
      cell({ shape, node }, { table, td, cellId, tableTextStyle, cellParagraphs, plain, canEditCell, protectedCell, renderCell, change }, editable) {
        slideCellTextFormats.set(td, tableTextStyle);
        if (editable && item.id === currentSlide().id && shapeIds.includes(text(shape.id)) && slideCell === cellId)
          td.setAttribute('aria-selected', 'true');
        if (editable) {
          if (canEditCell && !protectedCell) slideTextPreviews.set(td, { paragraphs: cellParagraphs, inheritedFormat: tableTextStyle, render: renderCell });
          td.tabIndex = -1;
          const editCell = (initial?: SlideTextEntry) => {
            if (shapeIds.length !== 1 || shapeIds[0] !== shape.id || slideCell !== cellId || slideCellEnd) selectSlideShape(node, cellId);
            if (!canEditCell) {
              inlineText(td, app.tr('text'), plain, () => {}, undefined, { textBox: td, readOnly: true });
              return;
            }
            const address = { slideId: text(item.id), shapeId: text(shape.id), cellId };
            const ownsRange = () => slideTextRange?.slideId === address.slideId
              && slideTextRange.shapeId === address.shapeId && slideTextRange.cellId === address.cellId;
            const editor = slidesUI.editSlideInline({
              root: td, owner: td, label: app.tr('text'), paragraphs: cellParagraphs, inheritedFormat: tableTextStyle, render: renderCell,
              initial: initial ?? (ownsRange() ? slideTextRange : undefined), signal: request?.signal, protectedRuns: protectedCell,
              ...slideRecovery.options(address, cellParagraphs, async (paragraphs, slideTextSource) => {
                const command = change(paragraphs);
                if (command) await applyCommand({ slideTextSource, command });
              }),
              select: (range, showToolbar) => selectSlideTextRange(surface, { ...address, ...range },
                () => td.matches('[data-slide-inline-editor]') ? td : null, showToolbar),
              retainFocus: target => slideClipboard.retainFocus(target, td),
              pasteChoices: (mode, change) => slideClipboard.showChoices(td, mode, change),
              nextCell: backward => {
                const cells = [...table.querySelectorAll<HTMLTableCellElement>('[data-slide-cell]')];
                const next = cells[cells.indexOf(td) + (backward ? -1 : 1)]?.dataset.slideCell;
                if (!next) return undefined;
                return () => app.act(async () => {
                  await pendingMutation;
                  if (document?.mode !== 'edit' || currentSlide().id !== item.id) return;
                  const target = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(next) + '"]');
                  const owner = target?.closest<HTMLElement>('[data-slide-shape]');
                  if (target && owner) {
                    selectSlideShape(owner, next);
                    slideCellEditors.get(target)?.();
                  }
                });
              },
              close: cancelled => {
                slideInlineEditors.delete(td);
                resumeSlideProjection();
                if (!ownsRange()) return;
                closeSlideTools?.();
                if (cancelled) slideTextRange = undefined;
                paintSlideTextRange();
                scheduleRibbon();
              },
            });
            if (editor) slideInlineEditors.set(td, editor);
          };
          slideCellEditors.set(td, editCell);
          td.addEventListener('dblclick', event => {
            event.stopPropagation();
            if (!td.hasAttribute('data-slide-inline-editor')) editCell();
          });
          td.addEventListener('keydown', event => {
            if (event.target !== td || td.hasAttribute('data-slide-inline-editor') || event.isComposing
              || item.id !== currentSlide().id || drawingTool || slideBrush) return;
            if ((event.ctrlKey || event.metaKey) && !event.altKey && event.key.toLowerCase() === 'a') {
              const cells = table.querySelectorAll<HTMLElement>('[data-slide-cell]');
              const first = cells[0], last = cells[cells.length - 1];
              if (!first || !last) return;
              setSlideSelection([text(shape.id)], surface, first.dataset.slideCell, first !== last ? last.dataset.slideCell : undefined);
              first.focus({ preventScroll: true });
            } else if (event.ctrlKey || event.metaKey || event.altKey) return;
            else if (event.key === 'Delete' || event.key === 'Backspace') {
              if (slideCell !== cellId || shapeIds[0] !== shape.id) selectSlideShape(node, cellId);
              if (!event.repeat) app.act(slideClipboard.clearCells);
            } else if (event.key === 'Enter' || event.key === 'F2') editCell();
            else return;
            event.preventDefault();
            event.stopPropagation();
          });
        }
      },
      table({ shape, node }, { table, resize }) {
        if (item.id === currentSlide().id && shapeIds.length === 1 && shapeIds[0] === shape.id && slideCellEnd)
          slidesUI.paintSlideTableRange(table, slidesUI.slideTableRange(shape, slideCell, slideCellEnd));
        if (editingSignal && documentSurface && !slideMasterSelection) slidesUI.mountSlideTableRange(table, shape, editingSignal,
          event => item.id === currentSlide().id && !drawingTool && !slideBrush && !currentSlideInlineEditor()
            && slidesUI.slideGroupTarget(node, event.altKey) === node, (anchor, end) => {
            if (item.id !== currentSlide().id) return;
            setSlideSelection([text(shape.id)], surface, anchor, end);
            activeSlideCell()?.focus({ preventScroll: true });
          });
        if (editingSignal && documentSurface && !slideMasterSelection) {
          const mount = (tool: SlideTableTool) => slidesUI.mountSlideTableTool(app, node, surface, item, shape, tool, editingSignal, () => {
            stopSlideTableTool();
            syncRibbon();
          }, mutation => applyCommand({ command: mutation }));
          slideTableToolMounts.set(node, mount);
          const activeTool = slideTableTool;
          if (activeTool && activeTool.slideId === item.id && activeTool.shapeId === shape.id)
            stopTableToolOverlay = mount(activeTool.tool);
        }
        if (editingSignal && documentSurface && !slideMasterSelection) slidesUI.mountSlideTableResize(app, node, table, surface, item, shape, editingSignal,
          () => item.id !== currentSlide().id || Boolean(drawingTool || slideBrush || currentSlideInlineEditor()), () => {
            if (item.id === currentSlide().id && !shapeIds.includes(text(shape.id))) setSlideSelection([text(shape.id)], surface);
          }, resize, mutation => applyCommand({ command: mutation }));
      },
      chart({ shape, node }, theme, editingSignal) {
        const active = () => currentSlide().id === item.id && shapeIds.length === 1 && shapeIds[0] === shape.id;
        slideChartControls.set(node, slidesUI.mountSlideChartControls(app, node, surface, shape, theme, editingSignal, {
          active,
          allowed: event => currentSlide().id === item.id && !drawingTool && !slideBrush && !slideTableTool
            && slidesUI.slideGroupTarget(node, event.altKey) === node,
          current: () => active() ? slideChartElement : undefined,
          select: element => setSlideSelection([text(shape.id)], surface, undefined, undefined, element),
          commit: (element, position) => applyCommand({ command: { kind: 'presentation.setChartElementPosition',
            slideId: item.id, shapeId: shape.id, element, position } }),
        }));
      },
      diagram({ shape, node }, nodeId, control) {
        control.setAttribute('aria-pressed', String(slideDiagramSelection?.slideId === item.id && slideDiagramSelection?.shapeId === shape.id
          && slideDiagramSelection?.nodeId === nodeId));
        control.addEventListener('click', event => {
          event.stopPropagation();
          if (currentSlide().id !== item.id) openPage?.(list(base.slides).findIndex(page => page.id === item.id) + 1);
          if (currentSlide().id !== item.id) return;
          const target = slidesUI.slideGroupTarget(node, event.altKey);
          if (shapeIds.length !== 1 || shapeIds[0] !== shape.id) selectSlideShape(target, undefined);
          if (target !== node) focusSlideShape(surface, target);
          selectSlideDiagramNode(item, shape, nodeId);
        });
        control.addEventListener('contextmenu', event => {
          if (currentSlide().id !== item.id || slidesUI.slideGroupTarget(node,event.altKey) !== node) return;
          event.preventDefault();
          event.stopPropagation();
          if (shapeIds.length !== 1 || shapeIds[0] !== shape.id) selectSlideShape(node,undefined);
          selectSlideDiagramNode(item,shape,nodeId);
          if (slideInspector !== 'diagram' || !show('properties')) toggleSlideInspector('diagram');
          slidePanels.diagramMenu(event);
        });
      },
      insert({ shape, node }, anchor, kind) {
        selectSlideShape(node, undefined);
        anchor.focus({ preventScroll: true });
        slidesUI.openSlideContentPicker(view, anchor, kind, command => tools.dispatch({ ...command, slideId: item.id, placeholderId: shape.id }),obj(obj(item.theme).colors));
      },
      text({ shape, node, rect, source, axisRatio, geometry, vector, lineShape, paintRotation, wordArt }, layout) {
        const { textBox, paragraphs, selectable, canEditText, shapeText, protectedText, inlineParagraphs, textCommand, renderShapeText } = layout;
        const placement = shape === slideTextPlacement?.shape ? slideTextPlacement : undefined;
        let syncResizeHandles: (() => void) | undefined;
        if (canEditText && !protectedText) slideTextPreviews.set(node, { paragraphs: inlineParagraphs, render: renderShapeText });
        if (selectable && !placement) {
          node.tabIndex = 0;
          if (editingSignal && shape.type==='image' && !slideMasterSelection && !obj(shape.locks).noCrop) {
            node.addEventListener('dblclick',event=>{
              if (event.target instanceof Element && event.target.closest('button,a,input,textarea,[data-slide-cropping]')) return;
              if (slidesUI.slideGroupTarget(node,event.altKey)!==node || event.shiftKey || event.metaKey || event.ctrlKey) return;
              event.preventDefault();
              event.stopPropagation();
              closeSlideTools?.();
              selectSlideShape(node,undefined);
              startSelectedSlideCrop();
            });
          }
          if (editingSignal && shape.type === 'embedded-object' && !slideMasterSelection) {
            slidesUI.mountSlideEmbeddedObject({
              app, anchor:node, surface, page:item, shape, signal:editingSignal, get,
              session:() => document,
              isCurrent:() => currentSlide().id === item.id,
              apply:command => applyCommand({ command }),
              activate() {
                if (shapeIds.length !== 1 || !shapeIds.includes(text(shape.id))) selectSlideShape(node, undefined);
                closeSlideTools?.();
              },
            });
          }
          if (editingSignal && vector && geometry.kind === 'custom' && !obj(shape.locks).noEditPoints) {
            const reveal = () => {
              if (editingSignal.aborted) return;
              slidePathControls?.abort();
              const controls = new AbortController();
              slidePathControls = controls;
              const signal = AbortSignal.any([editingSignal, controls.signal]);
              node.dataset.slidePointEdit = '';
              signal.addEventListener('abort', () => {
                delete node.dataset.slidePointEdit;
                if (slidePathControls === controls) slidePathControls = undefined;
              }, { once: true });
              const target = slidePathTarget;
              slidesUI.mountSlidePathPoints(app, node, vector, shape, signal, {
                selection: target?.selection,
                remember: selection => { if (target) target.selection = selection },
                commit: async change => {
                  await pendingMutation;
                  signal.throwIfAborted();
                  await applyCommand({ command: { kind: 'presentation.editShapePath', slideId: item.id, shapeId: shape.id, ...change } });
                },
              });
            };
            slidePathEditors.set(node,reveal);
            if (slidePathTarget?.slideId === item.id && slidePathTarget?.shapeId === shape.id) reveal();
          }
          node.dataset.slideShape = text(shape.id);
          node.classList.toggle('office-active-object', shapeIds.includes(text(shape.id)) && item.id === currentSlide().id);
          const activateMedia = presentationMedia.activation(node);
          if (activateMedia) queueMicrotask(() => {
            if (node.isConnected && node.classList.contains('office-active-object') && shapeIds.length === 1
              && node.closest('.slide-surface') === currentSlideSurface()) activateMedia(true);
          });
          node.addEventListener('click', event => {
            if (!(event.target instanceof Element) || event.target.closest('video, audio, textarea, button, [data-slide-inline-editor]')) return;
            event.stopPropagation();
            if (item.id !== currentSlide().id) {
              openPage?.(list(base.slides).findIndex(selected => selected.id === item.id) + 1);
            }
            if (slideBrush) {
              const cellId = event.target.closest<HTMLElement>('[data-slide-cell]')?.dataset.slideCell;
              selectSlideShape(node, cellId);
              app.act(() => useSlideBrush(item, shape, cellId));
              return;
            }
            const additive = event.shiftKey || event.metaKey || event.ctrlKey;
            const target = slidesUI.slideGroupTarget(node, event.altKey);
            if (target !== node) {
              selectSlideShape(target, undefined, additive);
              if (event.detail) focusSlideShape(surface, target);
              showSlideQuickTools(surface);
              return;
            }
            const cell = event.target.closest<HTMLElement>('[data-slide-cell]');
            selectSlideShape(node, cell?.dataset.slideCell, additive);
            const editText = cell ? slideCellEditors.get(cell) : slideTextEditors.get(node);
            const writable = cell ?? textBox;
            if (event.detail && !additive && !drawingTool && !wordArt && editText && writable.contains(event.target)
              && !event.target.closest('[data-slide-text-protected]')) {
              const caret = window.document.caretPositionFromPoint(event.clientX, event.clientY);
              const glyph = event.target.closest('[data-slide-text-offset]');
              const offset = writable.hasAttribute('data-slide-empty-text') ? 0 : caret && glyph?.contains(caret.offsetNode)
                ? slideTextOffset(node, caret.offsetNode, caret.offset) : undefined;
              if (offset !== undefined) {
                editText({ start: offset, end: offset });
                return;
              }
            }
            if (event.detail) focusSlideShape(surface, node, !additive ? cell : undefined);
            showSlideQuickTools(surface);
          });
          const animationMarkers = markersByShape.get(text(shape.id));
          if (animationMarkers) slidesUI.mountSlideAnimationMarkers(app, node, animationMarkers, animationId =>
            selectSlideAnimation(animationId, text(shape.id)));
          if (editingSignal && !slideMasterSelection) slidesUI.mountSlideMove(node, surface, item, shape, { width, height }, obj(base.viewProperties), editingSignal,
            () => item.id === currentSlide().id ? shapeIds : [],
            ids => { if (item.id === currentSlide().id) setSlideSelection(ids, surface) },
            () => Boolean(slideBrush || drawingTool || slideSorter?.dialog.open || slidePlayer?.active?.dialog.open
              || node.querySelector('textarea, [data-slide-inline-editor]')
              || node.matches('[data-slide-cropping], [data-slide-point-edit]')),
            () => slidePageChoice, () => { if (!ruler.hidden) updateSlideRulers?.() },
            mutation => command({ command: mutation }));
          if (editingSignal && !slideMasterSelection && !shape.groupCompensation && !lineShape) {
            slidesUI.mountSlideRotate(app, node, surface, shape, editingSignal, axisRatio, paintRotation, degrees => applyCommand({
              command: { kind: 'presentation.setShapeTransform', slideId: item.id, shapeId: shape.id, bounds: rect, rotation: degrees },
            }));
          }
          if (editingSignal && vector && lineShape) void slidesUI.mountSlideConnectorHandles(app, node, surface, vector, shape, item,
            { width, height }, editingSignal, edit => command({ command: { ...edit, slideId: item.id, shapeId: shape.id } }));
          if (editingSignal && vector) void slidesUI.mountSlideAdjustmentHandles(app, node, vector, shape, editingSignal, (handle,values) =>
            command({ command: { kind: 'presentation.setShapeAdjustment', slideId: item.id, shapeId: shape.id, handle, values } }));
          if (editingSignal && !shape.groupCompensation && !lineShape) syncResizeHandles = slidesUI.mountSlideResizeHandles(app, node, surface, shape, editingSignal,
            resize => tools.dispatch(shape.type === 'table' ? slidesUI.slideTableResizeCommand(item, shape, resize.bounds) : {
              kind: 'presentation.setShapeTransform', slideId: item.id, shapeId: shape.id, ...resize,
            }), shape.type === 'table' ? { minimum: () => slidesUI.slideTableResizeMinimum(node, shape),
              label: ['按比例分配行列，文字保持原字号', 'Scale rows and columns proportionally and keep the text size'] } : undefined,
            source==='slide' && typeof shape.id==='string' && obj(item.textFrames)[shape.id] ? async (bounds,signal)=>{
              const revision=document?.revision;
              const plan=await get({view:'presentation-frame-resize',revision,
                command:{kind:'presentation.setShapeTransform',slideId:item.id,shapeId:shape.id,bounds}},signal);
              if (document?.revision===revision && plan.document.revision===revision) return plan.content.frame;
            } : undefined);
        }
        if (canEditText && typeof item.id === 'string' && typeof shape.id === 'string') {
          const slideId = item.id, shapeId = shape.id;
          node.tabIndex = 0;
          node.dataset.inlineEditable = '';
          node.dataset.slideShape = shape.id;
          const stillPlacedHere = () => placement && !disposed && surface.isConnected && surface === currentSlideSurface()
            && slidePageChoice === placement.pageChoice && slideSelectionChoice === placement.selectionChoice;
          const commit = async (edited: Fields[], slideTextSource?: SlideTextSource) => {
            if (placement) {
              try {
                await applyCommand({ slidePlacementBefore: placement.before, command: {
                  kind: 'presentation.addTextShape', slideId, bounds: placement.bounds, paragraphs: slidesUI.slideAuthoredParagraphs(edited),
                  ...(obj(obj(placement.shape.textBody).properties).vertical==='east-asian-vertical'?{vertical:'east-asian-vertical'}:{}),
                } });
              } catch (error) {
                if (stillPlacedHere()) restoreSlideNativeSelection(placement.before);
                throw error;
              }
              return;
            }
            let command=textCommand(edited,slideId,shapeId);
            if (!command) return;
            const priorTarget=slideFitTarget;
            if(reviewingFit(slideId,shapeId) && document && request) {
              const revision=document.revision,signal=request.signal;
              const plan=await get({view:'presentation-text-fit',command,revision},signal);
              const selection=await slidesUI.confirmSlideTextFit(app,plan.content,signal,async target=>
                (await get({view:'presentation-text-fit',command,revision,target},signal)).content);
              const {choice}=selection;
              if(choice==='cancel')throw new Error(local(['保留了本次文字草稿。','The text draft was retained.']));
              if(plan.document.revision!==revision || selection.plan.revision!==plan.content.revision || document?.revision!==revision)throw new Error(local(['文本框已变化，请重新核对。','Review the updated text frame.']));
              slideFitTarget=choice==='adjust'?selection.target:undefined;
              if(choice==='adjust') command=slideFitTarget?{...command,fitTarget:slideFitTarget}:obj(selection.plan.combined);
              reviewSlideFit=undefined;
            }
            try {
              await applyCommand({slideTextSource,command});
            } catch(error) {
              slideFitTarget=priorTarget;
              throw error;
            }
          };
          const select = ({ start, end }: { start: number; end: number }, showToolbar = true) => selectSlideTextRange(surface,
            { slideId, shapeId, start, end }, () => node.querySelector<HTMLElement>('[data-slide-inline-editor], .document-inline-input'), showToolbar);
          const close = (cancelled: boolean) => {
            slideInlineEditors.delete(textBox);
            if (placement && slideTextPlacement === placement) {
              const committed = textBox.hasAttribute('data-slide-text-committing');
              const restore = stillPlacedHere() && !committed;
              const focus = restore && (cancelled || node.contains(window.document.activeElement));
              slideTextPlacement = undefined;
              node.remove();
              if (!committed && !cancelled && placement.recovery) slideRecovery.forget(placement.recovery);
              if (restore) restoreSlideNativeSelection(placement.before);
              if (focus) {
                const prior = shapeIds.at(-1);
                const target = prior ? surface.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(prior) + '"]') : undefined;
                (target ?? surface).focus({ preventScroll: true });
              }
              scheduleRibbon();
            }
            resumeSlideProjection();
            closeSlideTools?.();
            if (cancelled && slideTextRange?.slideId === slideId && slideTextRange.shapeId === shapeId) slideTextRange = undefined;
            paintSlideTextRange();
          };
          const edit = (range?: SlideTextEntry) => {
            const initial = range ?? (slideTextRange?.slideId === slideId && slideTextRange.shapeId === shapeId ? slideTextRange : undefined);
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
            const editor = slidesUI.editSlideInline({
              root: textBox, owner: node, label: app.tr('text'), paragraphs: inlineParagraphs,
              initial, render: renderShapeText, ...slideRecovery.options({ slideId, shapeId }, inlineParagraphs, commit, placement?.bounds),
              ...(placement ? { shouldCommit: ({ paragraphs }: SlideInlineDraft) => paragraphs.some(paragraph =>
                list(paragraph.runs).some(run => text(run.text).trim())) } : {}),
              select, close, signal: placement ? editingSignal : request?.signal, protectedRuns: protectedText,
              retainFocus: target => slideClipboard.retainFocus(target, textBox),
              pasteChoices: (mode, change) => slideClipboard.showChoices(textBox, mode, change),
            });
            if (editor) slideInlineEditors.set(textBox, editor);
          };
          slideTextEditors.set(node, edit);
          if (placement) {
            node.dataset.slideTextPlacement = '';
            node.classList.add('office-active-object');
          } else {
            node.addEventListener('dblclick', event => {
              if (event.target instanceof Element && event.target.closest('button, a, textarea, [data-slide-text-protected], [data-slide-inline-editor]')) return;
              event.stopPropagation();
              if (slidesUI.slideParentGroup(node) && (shapeIds.length !== 1 || shapeIds[0] !== shapeId)) return;
              edit();
            });
            node.addEventListener('keydown', event => {
              if (event.target !== node || event.isComposing || drawingTool || slideBrush) return;
              const startsTyping = !protectedText && !shapeText && !event.ctrlKey && !event.metaKey && !event.altKey
                && Array.from(event.key).length === 1;
              if (event.key !== 'F2' && event.key !== 'Enter' && !startsTyping) return;
              event.preventDefault();
              event.stopPropagation();
              if (shapeIds.length !== 1 || shapeIds[0] !== shapeId) selectSlideShape(node, undefined);
              edit(startsTyping ? { start: 0, end: 0, insert: event.key } : undefined);
            });
          }
        }
        return syncResizeHandles;
      },
    });
    if (documentSurface) syncWordFontWarning();
    if (!thumbnail && !presenting && document?.mode === 'edit') {
      if (editingSignal) {
        const placeTextBox = (bounds: SlideTextBoxBounds, recovery?: FailedSlideText, vertical=false) => {
          if (surface !== currentSlideSurface() || document?.mode !== 'edit' || slideMasterSelection || editingSignal.aborted) return;
          currentSlideInlineEditor()?.finish();
          const before = slideNativeSelection();
          if (!before || before.slideId !== item.id) return;
          setSlideSelection([], surface);
          const shape = { type: 'shape', id: recovery?.address.shapeId ?? 'text-placement:' + crypto.randomUUID(),
            bounds, textBox: true, fill: { kind: 'none' }, textBody: { ...(vertical?{properties:{vertical:'east-asian-vertical'}}:{}),paragraphs: [{ runs: [{ text: '' }] }] } };
          slideTextPlacement = { shape, slideId: before.slideId, bounds, before, pageChoice: slidePageChoice,
            selectionChoice: slideSelectionChoice, recovery };
          const node = placeShape(shape);
          if (node) slideTextEditors.get(node)?.();
        };
        slideTextBoxPlacers.set(surface, placeTextBox);
        slideInkLayers.set(surface, slidesUI.mountSlideInk(surface, { width, height }, editingSignal, {
          tool: () => {
            if (item.id !== currentSlide().id) return;
            if (drawingTool?.kind === 'ink' || drawingTool?.kind === 'inkHighlighter') return 'pen';
            if (drawingTool?.kind === 'inkEraser') return 'eraser';
          },
          brush: () => drawingTool?.kind === 'inkHighlighter' ? slideInkHighlighter : slideInkPen,
          commit: stroke => command({ command: slidesUI.slideInkCommand(text(item.id), { width, height }, stroke) }),
          erase: event => {
            const shapeId = slidesUI.slideInkHit(surface, event);
            if (shapeId) command({ command: { kind: 'presentation.eraseInk', slideId: item.id, shapeId } });
          },
        }));
        slideFreeform.set(surface, slidesUI.mountSlideFreeform(surface, { width, height }, editingSignal, () => {
          const kind = drawingTool?.kind;
          return item.id === currentSlide().id && (kind === 'freeform' || kind === 'curve') ? kind : undefined;
        }, (tool, drawing) => {
          configureSlideTool();
          command({ command: { kind: 'presentation.addShape', slideId: item.id, ...drawing,
            name: tool === 'curve' ? local(['曲线', 'Curve']) : local(['自由路径', 'Freeform']) } });
        }));
        slidesUI.mountSlideDrawingTool(surface, { width, height }, editingSignal, () => item.id === currentSlide().id ? drawingTool : undefined,
          (tool, bounds, flips) => {
            configureSlideTool();
            if (tool.kind === 'textBox') {
              placeTextBox(bounds,undefined,tool.vertical);
              return;
            }
            const geometry = tool.kind === 'preset' ? { kind: 'presentation.addShape', preset: tool.preset }
              : tool.kind === 'connector' ? { kind: 'presentation.addConnector', preset: tool.preset ?? 'straightConnector1', ...flips }
              : tool.kind === 'table' ? { kind: 'presentation.addTable', rows: tool.rows, columns: tool.columns,
                ...(tool.headerScheme ? { headerScheme: tool.headerScheme } : {}) } : undefined;
            if (geometry) command({ command: { ...geometry, slideId: item.id, bounds }, editInsertedTable: tool.kind === 'table' });
          }, () => configureSlideTool());
        const active = () => item.id === currentSlide().id && !drawingTool && !slideBrush;
        slidesUI.mountSlideCanvasTouch(surface, editingSignal, active);
        slideHoverReset.set(surface, slidesUI.mountSlideCanvasHover(surface, editingSignal, active));
        slideSelectionFrames.set(surface, slidesUI.mountSlideSelectionFrame(app, surface, item, { width, height }, editingSignal, {
          active: () => active() && document?.mode === 'edit' && !slideMasterSelection
            && surface === currentSlideSurface() && surface.dataset.documentRevision === String(document.revision)
            && !slideSorter?.dialog.open && !slidePlayer?.active?.dialog.open,
          begin: () => { closeSlideTools?.(); slideHoverReset.get(surface)?.() },
          commit: mutation => applyCommand({ command: mutation }),
        }));
        if (item.id === currentSlide().id && shapeIds.length > 1) paintSlideSelection(surface, shapeIds);
        slidesUI.mountSlideCanvasSelection(surface, item, editingSignal, active,
          () => shapeIds, (ids, backgroundClick) => {
            if (backgroundClick && leaveSlidePathEditing()) return;
            setSlideSelection(ids, surface);
            showSlideQuickTools(surface);
          },
          () => leaveSlideSelection(surface),
          (event, ids, dx, dy) => slideKeyboardNudge.move(event, surface, item, { width, height }, ids, dx, dy),
          ids => app.act(() => deleteSlideObjects(item.id, ids)),
          shapeIds => command({ command: { kind: 'presentation.duplicateShapes', slideId: item.id, shapeIds,
            dx: 127_000, dy: 127_000 } }));
        if (active()) slideKeyboardNudge.project(surface, item, { width, height });
      }
      const view = obj(base.viewProperties);
      if (editingSignal) slidesUI.mountSlideGrid(surface, view, { width, height }, editingSignal);
      slidesUI.mountSlideGuides(app, surface, view, { width, height }, editingSignal,
        editingSignal && !slideMasterSelection ? mutation => command({ command: mutation }) : undefined,
        () => followSlideGuides ? item : undefined);
    }
    return surface;
  }

  function renderSlideNotes(): void {
    if (!notes.hidden) notesPane.show(currentSlide(), document?.mode === 'edit');
  }

  let inspectingPdfSignatures = false;

  async function protectPdf(): Promise<void> {
    const active = request?.signal;
    if (!document || !active || active.aborted) return;
    const result = await get({ view: 'security', policy:true, revision:document.revision }, active);
    const state = result.content as { encrypted: boolean; access?: PdfReadAccess };
    editorUI.get('pdf').openPdfProtection(app, scope, result.document, state, active, path => app.openPath(path, tab.workspaceId, undefined, tab));
  }

  async function inspectPdfSignatures(): Promise<void> {
    const signal = request?.signal;
    if (!signal || inspectingPdfSignatures || window.document.querySelector('.pdf-signatures-dialog[open]')) return;
    inspectingPdfSignatures = true;
    try {
      const result = await get({ view: 'signatures' }, signal);
      signal.throwIfAborted();
      editorUI.get('pdf').showPdfSignatures(app, result.document.name, result.content, signal, () =>
        editorUI.get('pdf').openPdfSigning(app, scope, result.document, signal, path => app.openPath(path, tab.workspaceId, undefined, tab)),
        (reference,signedRevision,page,revisionSignal) =>
          get({view:'signed-revision',reference,signedRevision,page,revision:result.document.revision},revisionSignal).then(result=>result.content));
    } finally { inspectingPdfSignatures = false }
  }

  let sheetLanguage = app.language;
  function content(continued?: ResumePapers): void {
    slideSearch?.clear();
    mountedSlidePages = undefined;
    if (slideViewport && slideViewport.mode === document?.mode) slideViewport.remember();
    slideViewport = undefined;
    slideNavigationView = undefined;
    const restoreSheetFocus = document?.format === 'xlsx' && document.mode === 'edit'
      && window.document.activeElement?.matches('.worksheet-scroll, .worksheet-grid[data-entry-mode="ready"] .worksheet-cell-input')
      && documentRoot.contains(window.document.activeElement);
    if (document?.format === 'xlsx' && document.mode !== 'edit') sheetActions.reset();
    const wordViewport = document?.format === 'docx' ? wordViewportToRestore ?? wordViewportAnchor() : undefined;
    if (document?.format === 'docx') {
      paperInput.cancel();
      previewWordFont();
      wrapPreview.clear();
      clearWordInactiveSelection();
    }
    placeWordRange = undefined;
    focusedWordField = undefined;
    focusedWordControl = undefined;
    wordViewportToRestore = undefined;
    wordSearch?.invalidate();
    request?.abort();
    clearWordTableBorderTool = undefined;
    refreshWordRulers = undefined;
    refreshWordFormattingMarks = undefined;
    wordSpelling = undefined;
    updateSlideRulers = undefined;
    const controller = new AbortController();
    request = controller;
    const editable = document?.mode === 'edit';
    if (document?.format==='pdf') pdfFind.refresh(controller.signal);
    closeSlideViewOptions?.();
    slideReadPageView.replaceChildren();
    // Keep the footer sized while the slide viewport restores its scroll position.
    if (document?.format !== 'pptx' || !editable || slideMasterSelection) {
      slideEditPageView.replaceChildren();
      slideStatusTools.replaceChildren();
    }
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
    pdfAttachments.replaceChildren();
    pdfBookmarkPane.replaceChildren();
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
    wordCaretPage = undefined;
    editableWordFragments = undefined;
    wordWindow = undefined;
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
            select: selectWordCells,
            selectionFinished: showWordTableSelectionTools,
          });
        } else if (wordTableBorderMode) setWordTableBorderMode();
        const flowMode = editable ? (outlineTools.enabled() ? 'outline' : wordWebEditing ? 'web' : undefined)
          : wordLayout !== 'pages' ? wordLayout : undefined;
        documentRoot.setAttribute('role', 'document');
        documentRoot.setAttribute('aria-label', document.name);
        documentRoot.dataset.wordReviewMode = wordReview.displayMode;
        if (wordEditable()) editorUI.get('docx').wordPaperSelectionBand(documentRoot, controller.signal, {
          enabled: () => wordEditable() && !wordStoryEdit && !wordBoxTool && !pictureCrop && !wordFormatBrush,
          selectParagraph: paragraphId => {
            const paragraph = wordNodes.get(paragraphId);
            if (!paragraph) return;
            placeWordRange?.(editorUI.get('docx').wordParagraphSelection(paragraphId, 0, text(paragraph.text).length), true);
            showWordFormatBar();
          },
          selectionChanged: paragraph => {
            selectWord(paragraph, window.getSelection());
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
        if (wordEditable()) installWordTextDrag(controller.signal);
        if (wordEditable() && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true) {
          editorUI.get('docx').mountWordFloatingMove(documentRoot, controller.signal, {
            enabled: () => wordEditable() && !wordStoryEdit && !wordBoxTool && !pictureCrop && !wordFormatBrush && !wordTableBorderMode,
            revision: () => document?.revision,
            select: node => selectWord(node),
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
          if (paperInput.composing || !node.isConnected) return;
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
          clearPaperPositions();
          void window.document.fonts.ready.then(()=>{
            if (!controller.signal.aborted && measuredDuringFontLoad && wordPapers===pages) refreshWordFontMetrics();
          });
        }
        schedulePaperPositions();
        mountWordNoteParagraphs(pages, word);
        const noteTarget = editorUI.get('docx').wordReadingOrder(pages, id, local, wordEditable());
        for (const region of pages.flatMap(page => [...page.querySelectorAll<HTMLElement>('[data-word-story]')])) {
          const header = region.dataset.wordStory === 'header';
          if (!wordEditable()) region.setAttribute('role', header ? 'doc-pageheader' : 'doc-pagefooter');
          region.setAttribute('aria-label', local(wordEditable() ? (header ? ['编辑页眉', 'Edit header'] : ['编辑页脚', 'Edit footer'])
            : (header ? ['页眉', 'Header'] : ['页脚', 'Footer'])));
        }
        const pagesView = !flowMode ? mountDocumentPages(app, documentRoot, pageTools, pages, {
          initial: wordPage, signal: controller.signal, modeKey: savedWord + ':mode',
          mountZoomStatus: editorUI.get('docx').mountWordZoomStatus,
          paperZoomToolbar: editable ? wordStatusTools : undefined,
          papers: pages.map(page => ({
            width: parseFloat(page.style.inlineSize), height: parseFloat(page.style.minBlockSize), label: page.dataset.pageLabel,
          })),
          select: index => {
            const changed = wordPage !== index;
            wordPage = index;
            wordSection = (editable && sectionAt(wordFocusElement())) || pages[index - 1]?.dataset.section || undefined;
            localStorage.setItem(savedWord, String(index));
            wordWindow?.select(index);
            wordNav.select(index);
            // A reveal can dispatch a delayed scroll after selectWord. Only
            // switch back to the reading position when the viewport moves on.
            if (wordCaretPage && (wordCaretPage.scrollTop !== documentRoot.scrollTop
              || wordPapers[wordCaretPage.index - 1]?.closest('[hidden]'))) wordCaretPage = undefined;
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
          const focused = wordFocusElement()?.closest<HTMLElement>('.office-page');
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
                undefined, selection && { before: selection, after: selection }));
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
          const focus = wordFocusElement();
          const id = focus && paper?.contains(focus) ? sectionAt(focus) : paper?.dataset.section;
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
            return band && bands?.includes(band) ? band : bands?.find(item => item.dataset.wordSection === wordSection) ?? bands?.[0];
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
          selectWord(owner, selection);
          return true;
        };
        const jumpToParagraph = (node: HTMLElement) => {
          pagesView?.jump(pageOf(node));
          node=stream?.resolve(node)??node;
          editorUI.get('docx').revealWordOutline(node, documentRoot);
          node.scrollIntoView({ block: 'nearest' });
          selectWord(node);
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
          word, wordPage, wordSection, signal: controller.signal, editing: editable,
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
          const cells = previousCells && retained && wordNodes.has(previousCells.startCellId) && wordNodes.has(previousCells.endCellId)
            ? previousCells : undefined;
          selectWord(picture || graphic || selected || undefined, undefined, retained, cells);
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
          statusViews.mount(wordStatusTools);
          wordSpelling = editorUI.get('docx').mountWordSpelling(documentRoot, controller.signal, id => wordNodes.get(id), defaultWordLocale,
            wordSpellingCache, obj(obj(word.settings).flags), ignored,liveSpelling);
        }
        wordHistorySelection = undefined;
        restoreWordSelection = false;
        break;
      }
      case 'xlsx': {
        sheetLanguage = app.language;
        const revision = document.revision;
        const { source: workbook, tabCommands, duplicateName, finalized, initial, reservedNames, calculation } =
          editorUI.get('xlsx').workbookView(obj(snapshot.workbook), {
            signal: controller.signal, revision, storage: savedSheet, editable, request: get, dispatch: tools.dispatch,
          });
        const source = {
          ...workbook, current: () => sheet, picture: pic, pictureUrl,
          comparisonChanged: () => sheetView?.refreshComparison(), focusPrimary: () => sheetView?.focus(),
        };
        if (!editable) groupedSheetIds = [];
        const restoreSelection = sheetHistoryAnchor?.navigation === sheetNavigationVersion ? sheetHistoryAnchor.selection : undefined;
        sheetHistoryAnchor = undefined;
        const pictureMenu = editorUI.get('xlsx').sheetPictureContext(sheetHost,()=>sheetTarget,fields=>source.read(fields,controller.signal),
          change=>sheetView?.pickLocalRange(change),pictureUrl);
        app.worksheetBeforeSave.set(id,flushWorkbookZoom);
        sheetView = editorUI.get('xlsx').mountSheetView(app, documentRoot, pageTools, {
          circledValidationSheets,zoomEdits,
          spell:window.mokrew?.checkSpelling?(anchor,selection)=>checkSheetSpelling(anchor,selection):undefined,
          ...source, reservedNames, initial, calculation,
          retainDrawing:sheetDrawingRestore, companion: mode => companion?.open(mode), companionControls:()=>companion, compareTo: own => companion?.compareTo(own),
          auditFormula: sheetActions.audit.run,
          statusTools: sheetStatusTools, ...(editable && !finalized ? { numberFormat: editSheetCellFormat } : {}),
          editable: editable && !finalized, signal: controller.signal, finalized,
          ...(editable && finalized ? {resumeEditing:()=>tools.dispatch({kind:'workbook.setFinal',final:false})} : {}),
          storage: savedSheet, select: index => {
            if (sheet !== index) sheetNavigationVersion++;
            sheet = index;
            localStorage.setItem(savedSheet, String(index));
            companion?.primaryChanged();
            renderInspector();
          },
          commit: sheetActions.commit,
          ...(editable ? { group:{sheets:groupedSheetIds,changed:ids=>{groupedSheetIds=ids}} } : {}),
          clipboardSource: sheetClipboard.source,
          clearClipboardSource: sheetClipboard.clear,
          downloadAttachment: downloadSheetAttachment,
          pictureMenu,
          cellMenu:(anchor,cell,selection) => {
            const reference = documentReferenceAt(cell);
            editorUI.get('xlsx').sheetCellMenu(tools,anchor,selection,{...sheetActions.protection(selection.sheet),readOnly:!editable||finalized},sheetClipboard,
              () => editSheetCellFormat(cell,selection),sheetPalette(selection),reference ? {
                label:app.tr('addToConversation'),icon:'link',run:() => app.act(() => addDocumentReference(reference)),
              } : undefined,pictureMenu(selection.sheet,selection.ranges??[selection.range]),
              editable&&!finalized?sheetMenuExtras?.(cell,selection,()=>sheetView?.pickExistingText(cell)):undefined);
          },

          ...(editable && !finalized ? {
            copyNative:sheetClipboard.copy, cutNative:sheetClipboard.cut, pasteNative:() => sheetClipboard.paste('all'),
            copyChart:sheetClipboard.copyChart,
            editHyperlink:(anchor,sheetId,range,link)=>editorUI.get('xlsx').editSheetHyperlink(tools,anchor,sheetId,range,link),
            clearCells:selection => editorUI.get('xlsx').clearSheetSelection(tools,selection),
            quickFormat:selection => editorUI.get('xlsx').sheetQuickFormat(tools,selection,sheetActions.protection(selection.sheet),sheetPalette(selection)),
            toggleFilter:()=>toggleSheetFilter?.(),
            painter:{ active:() => Boolean(sheetActions.painter), cancel:sheetActions.cancelPainting, apply:sheetActions.paint },
            transfer:sheetActions.transfer,
            fill:sheetActions.dragFill,smartFill:gesture=>sheetActions.smartFill(sheetTarget,gesture),
          } : {}),
          commitValue: (sheetId, cell, value) => applyCommand({ command: { kind: 'sheet.setCell', sheet: sheetId, cell, value } }),
          selected: value => {
            sheetTarget = value; sheetPresence.notify(); scheduleRibbon();
            if(editable&&!finalized)pivotReportSelection(value);
          },
          traces: editable ? sheetActions.audit.traces : [], ...(editable ? {clearTrace:sheetActions.audit.clear} : {}),
          openLocalLink: path => app.openPath(path, tab.workspaceId, undefined, tab),
          openAnnotation: (anchor, sheetId, cell) => showSheetAnnotations(anchor, 'view', { sheet: sheetId, cell }),
          chartAction:name=>{
            officeRibbon.activate('drawing');
            const control=ribbon.querySelector<HTMLButtonElement>('.office-ribbon-body button[aria-label="'+CSS.escape(name)+'"]');
            control?.click();
          },
          drawing: value => {
            if (selectedDrawing === value) return;
            const sameDrawing=selectedDrawing?.id===value?.id;
            if(value&&!selectedDrawing)sheetBeforeDrawing=officeRibbon.current();
            const panel=workspace.querySelector('.sheet-chart-format-panel');
            panel?.remove();
            selectedDrawing = value;
            if (value) {
              const last=officeRibbon.current();
              syncRibbon();
              const chart=value.chart&&ribbon.querySelector('[data-office-tab="chartDesign"]');
              const keep=sameDrawing&&['chartDesign','drawing','chartText'].includes(last)&&ribbon.querySelector('[data-office-tab="'+last+'"]');
              officeRibbon.activate(value.slicer?'slicer':value.editingText?'drawingText':
                chart?keep?last:'chartDesign':'drawing');
              if(panel&&value.chart&&value.partKind!=='axis'&&value.partKind!=='grid'){
                if(!ribbon.querySelector('[data-format-chart]'))officeRibbon.activate('drawing');
                ribbon.querySelector<HTMLButtonElement>('[data-format-chart]')?.click();
              }
            } else if(sheetBeforeDrawing){
              const restore=sheetBeforeDrawing;
              sheetBeforeDrawing=undefined;
              syncRibbon();
              officeRibbon.activate(restore);
            } else scheduleRibbon();
          },
          ...(editable ? { axisCommand: command => tools.dispatch(command) } : {}),
          ...(editable ? { resizeTable:(sheetId,tableId,range)=>tools.dispatch({kind:'sheet.manageStructuredTable',action:'resize',sheetId,tableId,range}) } : {}),
          tabCommands,
          ...(editable ? {sheetTools:(anchor,item,named)=>editorUI.get('xlsx').openTabMenu({
            view:sheetHost,commands:tabCommands,order:sheets(),finalized,duplicateName,copyTo:copySheetToWorkbook,
            theme:obj(obj(snapshot.workbook).theme),tabSize:()=>sheetView?.tabSize()??12,setTabSize:n=>sheetView?.setTabSize(n),
          },anchor,item,named)} : {}),
        });
        if (restoreSelection) sheetView.restoreSelection(restoreSelection);
        sheetPresence.notify();
        // Restore the object after the cell selection. Restoring cells clears object focus.
        const retained=sheetDrawingRestore;
        sheetDrawingRestore = undefined;
        sheetView.setPainter(sheetActions.painter);
        if (retained) sheetView.restoreDrawing();
        else if (restoreSheetFocus) sheetView.focus();
        companion = editorUI.get('xlsx').createSheetCompanion(app,center,savedSheet + ':companion',source);
        break;
      }
      case 'pptx': {
        if (editable) documentRoot.removeAttribute('role');
        else documentRoot.setAttribute('role', 'document');
        documentRoot.setAttribute('aria-label', document.name);
        const { revision, astRevision } = document;
        const base = obj(snapshot.presentation);
        if (editable && slideMasterSelection) {
          editorUI.get('pptx').mountSlideMasterView(app, base, navContent, documentRoot, slideMasterSelection, tools, controller.signal,
            item => slideSurface(base, item, true), switchSlideMaster, shapeId => {
              if (slideMasterSelection) slideMasterSelection.shapeId = shapeId;
              syncRibbon();
            });
          syncDisplay();
          break;
        }
        slideMasterSelection = undefined;
        const size = obj(base.slideSize);
        const slides = list(base.slides);
        const select = element('select', 'slide-picker');
        select.setAttribute('aria-label', app.tr('slideNavigator'));
        select.append(...slides.map((item, index) => new Option(String(index + 1) + ' ' + editorUI.get('pptx').slideTitle(item), String(index + 1))));
        const pages = slides.map(item => slideCanvas(base, item, true));
        const mounted = { revision, astRevision, pending:0, pages };
        mountedSlidePages = mounted;
        const paintPage = async (item:Fields, thumbnail:boolean, paper:HTMLElement, signal:AbortSignal) => {
          mounted.pending++;
          try { await renderSlidePage(base, item, thumbnail, paper, signal, mounted.revision, astRevision) }
          finally { mounted.pending-- }
        };
        if (editable) updateSlideRulers = editorUI.get('pptx').mountSlideRulers(app, ruler, center, documentRoot, () => pages[slide], size,
          () => shapeIds, controller.signal);
        const pagesView = mountDocumentPages(app, documentRoot, pageTools, pages, {
          initial: slide + 1, signal: controller.signal, modeKey: savedSlide + (editable ? ':edit-mode' : ':mode'), defaultMode: editable ? 'single' : 'continuous',
          populate: (index, signal) => paintPage(slides[index - 1]!, false, pages[index - 1]!, signal),
          cancelObsoletePages: !editable,
          rememberSlideViewport: true,
          initialSlideViewport: slideModeViewport,
          slideWorkspace: editable, slideZoomTools: editable ? slideZoomTools : undefined,
          slideSize: { width: (number(size.width) || 12_192_000) / 9525, height: (number(size.height) || 6_858_000) / 9525 },
          beforeSelect: number => {
            const previous = pages[number - 1];
            deactivateSlideInteractions(previous);
            if (!editable || !previous) return;
            const pageId = text(slides[number - 1]?.id);
            const saved = slideTextPlacement?.slideId === pageId ? slideTextPlacement.before
              : { ids: shapeIds, cell: slideCell, cellEnd: slideCellEnd, chart: slideChartElement };
            if (pageId && saved.ids.length) slidePageSelections.set(pageId, { ...saved, ids: [...saved.ids] });
            else slidePageSelections.delete(pageId);
            slideHoverReset.get(previous)?.();
            const editor = previous.querySelector<HTMLElement>('[data-slide-inline-editor]');
            if (editor) slideInlineEditors.get(editor)?.finish();
          },
          select: index => {
            const changed = slide !== index - 1;
            if (changed) {
              slidePageChoice++;
              slideSearch.forget();
              slideMasterFocusReturn = undefined;
            }
            const previous = changed ? pages[slide] : undefined;
            slide = index - 1;
            slideRecovery.pageChanged(slides[slide]?.id);
            if (editable) for (const [pageIndex, surface] of pages.entries()) {
              surface.toggleAttribute('data-slide-animation-current', pageIndex === slide);
            }
            select.value = String(index);
            localStorage.setItem(savedSlide, String(slide));
            const activeSlideId = text(slides[slide]?.id);
            if (document?.path && activeSlideId) localStorage.setItem(slideBookmark(document.path), activeSlideId);
            for (const item of navContent.querySelectorAll<HTMLElement>('[data-slide-number]')) {
              if (Number(item.dataset.slideNumber) === index) item.setAttribute('aria-current', 'page');
              else item.removeAttribute('aria-current');
            }
            if (changed) {
              slideNavigationView?.pageChanged(index);
              selectSlideSection(undefined);
              if (slidePathTarget) setSlidePathTarget();
              const remembered = editable ? slidePageSelections.get(text(slides[slide]?.id)) : undefined;
              const restored = remembered && availableSlideSelection(slides[slide]!, remembered);
              shapeIds = restored ? restored.ids : [];
              slideCell = restored ? restored.cell : undefined;
              slideCellEnd = restored ? restored.cellEnd : undefined;
              slideChartElement = restored ? restored.chart : undefined;
              activeSlideAnimation = undefined;
              syncSlideMotionPath();
              if (editable && shapeIds.length) localStorage.setItem(slideSelectionKey,
                JSON.stringify({ slideId: slides[slide]?.id, ids: shapeIds, cell: slideCell, cellEnd: slideCellEnd }));
              else if (editable) localStorage.removeItem(slideSelectionKey);
              slideTextRange = undefined;
              paintSlideTextRange();
              paintSlideSelection(documentRoot, []);
              if (shapeIds.length) paintSlideSelection(pages[slide] ?? null, shapeIds, slideCell, slideCellEnd);
              if (previous?.contains(window.document.activeElement)) documentRoot.focus({ preventScroll: true });
              renderSlideNotes();
              if (drawingTool) configureSlideTool(undefined, slideBrush);
              else scheduleRibbon();
            }
            syncSlideSummary();
            updateSlideRulers?.();
          },
        });
        const jumpToSlide = (index: number) => pagesView.jump(index);
        select.addEventListener('change', () => jumpToSlide(Number(select.value)));
        pageTools.append(select);
        const slidePageView = pageTools.querySelectorAll('.page-mode-controls, .slide-zoom-controls');
        if (editable) {
          slideEditPageView.replaceChildren(...slidePageView);
          slideStatusTools.replaceChildren(...pageTools.querySelectorAll(':scope > .page-controls'), slideNotesButton, slideReviewButton,
            slideStatusSorter, slideReadPresent, slideStatusStart, slideEditPageView, slideEditMore);
        } else slideReadPageView.append(...slidePageView, select);
        openPage = jumpToSlide;
        slideViewport = { mode: document.mode, remember: pagesView.rememberViewport, preserve: pagesView.preserveViewport,
          measure: pagesView.measureViewport };
        if (slideSection && !list(base.sections).some(section => section.id === slideSection)) slideSection = undefined;
        function selectSlideSection(id: string | undefined): void {
          if (slideSection === id) return;
          slideSection = id;
          for (const header of navContent.querySelectorAll<HTMLElement>('[data-slide-section]')) {
            if (header.dataset.slideSection === id) header.setAttribute('aria-current', 'true');
            else header.removeAttribute('aria-current');
          }
          scheduleRibbon();
        }
        const roster = editorUI.get('pptx').slideRosterSignature(list(base.slides).map(page => text(page.id)), list(base.sections));
        slideNavigationView = editorUI.get('pptx').mountSlideNavigation(app, navigation, navContent, base, {
          key: savedSlide, current: () => slide, signal: controller.signal,
          jump: index => { selectSlideSection(undefined); jumpToSlide(index) },
          ...(editable ? { activeSection: () => slideSection, selectSection: selectSlideSection,
            edit: {
              selection: slidePageSelection, present: () => presentSlides('current'), importFromFile: importSlidesFromFile,
              apply: async (commands, intent) => { await editSlideRoster(commands, roster, intent) },
              copy: async (ids, active) => { await copySlidePages(ids, active) },
              cut: (ids, active) => cutSlidePages(ids, active, roster),
              paste: position => pasteSlidePages(position, roster),
              formatBackground: anchor => slideContext?.formatBackground(anchor),
              saveBackground: slideOutput.background,
              replaceBackground: (anchor, ids, active) => {
                const before = document?.revision;
                chooseFile(['更换背景图片', 'Change background picture'], anchor, ['png', 'jpg', 'jpeg', 'gif'], async data => {
                  const background = { mode: 'stretch', mimeType: data.mime, dataBase64: data.base64 };
                  await editSlideRoster(ids.map(slideId => ({ kind: 'presentation.setSlideBackgroundImage', slideId, background })),
                    roster, { kind: 'retain', active }, before);
                });
              },
            },
          } : {}),
          thumbnail: item => {
            const paper = slideCanvas(base, item, true);
            return { paper, render: signal => paintPage(item, true, paper, signal) };
          },
        });
        renderSlideNotes();
        break;
      }
      case 'pdf': {
        pdfViewLanguage = app.language;
        const viewerRevision = document.revision;
        const viewerAstRevision = obj(snapshot.astRevision);
        pdfLayers.render(snapshot, editable);
        editorUI.get('pdf').mountPdfAttachments(pdfAttachments,list(snapshot.attachments),obj(obj(snapshot.catalogResources).collection),
          (filename,resource)=>app.act(async () => {
            const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource, revision:viewerRevision }, controller.signal);
            controller.signal.throwIfAborted();
            const bytes = decodeBase64(asset.base64);
            const url = URL.createObjectURL(new Blob([bytes], { type: asset.mime }));
            const download = element('a');
            download.href = url;
            download.download = filename;
            download.click();
            setTimeout(() => URL.revokeObjectURL(url), 2000);
          }),closedPdfAttachmentFolders, {
            signal:controller.signal,
            load: async resource => {
              const asset=await app.api<{ mime:string; base64:string }>('document.resource', {...scope,resource,revision:viewerRevision},controller.signal);
              return asset.mime==='image/png' ? 'data:image/png;base64,'+asset.base64 : '';
            },
          });
        pdfDraftDirty=false;
        refreshPdfSaveStatus();
        pdfReader = editorUI.get('pdf').mountPdfReader(app, documentRoot, pageTools, {
          draftChanged:dirty=>{
            if (controller.signal.aborted || dirty===pdfDraftDirty) return;
            pdfDraftDirty=dirty;
            refreshPdfSaveStatus();
          },
          continuousAnnotations:()=>repeatPdfComments,
          context:editable && !snapshot.pdfCertifiedFill && snapshot.pdfLegacyPageReorderOnly!==true ? pdfContext : undefined,
          print:()=>app.act(()=>printDocument()),
          exitTool:()=>app.act(async()=>{
            const fill=pdfFilling;
            const tool=documentRoot.dataset.pdfTool;
            await pdfReader?.commitTextEdit();
            await pendingMutation;
            if(disposed || document?.format!=='pdf' || document.mode!=='edit') return;
            pdfTarget={page:pdf};
            pdfLinkEditing=false;
            if(tool==='form' && !fill && pdfReturnToFill) {
              pdfFilling=true;
              pdfReturnToFill=false;
            } else {
              if(tool==='fill') { pdfFilling=false;pdfReturnToFill=false }
              officeRibbon.activate('home');
            }
            syncRibbon();
            documentRoot.focus({preventScroll:true});
          }),
          drawingChanged:scheduleRibbon,
          readClassicModel: async (annotationId,assetRef,signal)=>
            (await get({view:'model-preview',annotationId,assetRef},signal)).content,
          openClassicModelWindow: openPdfSpecialAnnotations,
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
            return pdfToolForTab(ribbon.querySelector<HTMLElement>('[data-office-tab][aria-selected="true"]')?.dataset.officeTab);
          },
          navigation: navContent,
          offerOcr:editable&&obj(snapshot.pdfAccess).copy!==false?(region:boolean)=>{
            showPdfInspector('ocr');
            if(region)pdfOcr?.selectRegion();
          }:undefined,
          openSignatures:()=>app.act(inspectPdfSignatures),
          bookmarks:{pane:pdfBookmarkPane,expanded:pdfBookmarkExpansion,
            ...(editable && snapshot.pdfCertifiedAnnotationsOnly!==true && snapshot.pdfLegacyPageReorderOnly!==true
              && obj(snapshot.pdfAccess).modify!==false ? {edit:(edit:Fields)=>{
                const location=pdfReader?.location();
                return applyCommand({edit},location ? {page:location.page,group:selectedPdfPages(),location} : undefined);
              }} : {})},
          commentPopups:pdfCommentVisibility,
          ...(editable ? { selectThumbnail: selectPdfThumbnail } : {}),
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
              applyPdfBrush(value);
            },
            resetFieldAction: (fieldName, widgetId) => command({ edit: { operation: 'executeFormAction', fieldName, widgetId } }),
            fillField: (fieldName, value) => applyCommand({ edit: { operation: 'setFormFieldValue', fieldName, value } }),
            formFocus: { get: () => pdfWidgetFocus, set: widget => { pdfWidgetFocus = widget } },
            advanceFormFocus: (from,to) => { if (pdfWidgetFocus===from) pdfReader?.focusFormWidget(to) },
            transformWidget: (field, widget, placement) => applyCommand({ edit: {
              operation: 'updateFormField', fieldId: field.id, widgetId: widget.id,
              x: placement.x, y: placement.y, width: placement.width, height: placement.height,
            } }),
            writeFreeText:obj(snapshot.pdfAccess).annotate!==false ? change=>change.operation==='addFreeTextAnnotation'
              ? addPlacedPdfAnnotation(change) : applyCommand({edit:change}) : undefined,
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
            exitLinkMode:()=>setPdfLinkEditing(false),
            annotationSelection: () => pdfTarget.annotation ?? (pdfTarget.field ? obj(pdfTarget.field.widget) : undefined),
            editAnnotationVertices:(pageNumber,annotation,geometry)=>command({edit:{
              operation:'updateShapeAnnotation',pageNumber,annotationId:annotation.id,geometry,
            }}),
            annotationBatch:()=>pdfReviewVisible && show('properties') && snapshot.pdfCertifiedAnnotationsOnly!==true
              && obj(snapshot.pdfAccess).annotate!==false ? selectedPdfAnnotations : undefined,
            objectSelection: () => pdfTarget,
            showObjectClips:()=>pdfObjectsVisible && pdfClipOutlines && show('properties'),
            editText: (edit,target) => {
              if (document?.revision !== viewerRevision) return Promise.reject(new Error(local(
                ['PDF 已修改，请重新选择文字','The PDF changed. Select the text again.'])));
              return applyCommand({edit},target ? {page:target.page,group:selectedPdfPages(),location:pdfReader?.location(),target} : undefined);
            },
            chooseReplacementFont(anchor,draft,source,target,signal,restore) {
              chooseFile(['选择可嵌入的 TrueType 字体','Choose an embeddable TrueType font'],anchor,['ttf'],async file=>{
                if (signal.aborted || document?.revision!==viewerRevision) return;
                editorUI.get('pdf').showPdfEmbeddedFont(tools,file,draft,target,source,measurePdfReplacement,{signal,restore});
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
            cropImage:obj(snapshot.pdfAccess).modify!==false ? cropPdfImage : undefined,
            replaceImage:obj(snapshot.pdfAccess).modify!==false ? replacePdfImage : undefined,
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
          signatures.append(button(local(['数字签名', 'Digital signatures']), () => app.act(inspectPdfSignatures), 'signature'));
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
    if (!wordEditable() || !placeWordRange || !wordHistorySelection || paperInput.composing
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
    wordSpelling?.refresh();
    const paints=ribbonPaints;
    placeWordRange(wordHistorySelection, true);
    schedulePaperPositions();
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
    updateIconButton(pdfBookmarksButton,local(['书签导航','Bookmark navigation']),'book-open');
    for (const {control,caption,glyph} of pdfNavigationButtons) updateIconButton(control,local(caption),glyph);
    pdfNavigationGrip.setAttribute('aria-label',local(['调整 PDF 导航窗格宽度','Resize PDF navigation pane']));
    pdfFind.relabel(()=>{controls();content()});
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
      wordFold = word.mountWordPropertyFold(propertiesTitle, inspector, local, () => {
        const range = currentWordRange();
        syncDisplay();
        if (range) placeWordRange?.(range, false);
      });
      wordSearch = word.createWordSearch({
        app, host, documentRoot, signal: viewEvents.signal, tools, wordTarget, wordNodes, wordEditable,
        currentWordRange, visibleWordAnchor,
        word: () => obj(snapshot.word), revision: () => document?.revision, editingStory: () => wordStoryEdit,
        navigationFind: () => wordNav.mode === 'find' && !navigation.hidden ? wordNav.find : undefined,
        refreshNavigation: () => wordNav.refreshSearch(),
        place: range => placeWordRange?.(range, true),
        stream: () => wordWindow, page: () => wordPage, papers: () => wordPapers,
        openPage: page => openPage?.(page), selectComment: id => wordComments.select(id),
        found: value => { lastFoundText = value; }, edit: command => applyCommand({ command }),
      });
      wordPageEditor = word.createWordPageEditor({
        app, host, documentRoot, wordView, currentWordRange, wordEditable, wordFocusElement,
        word: () => obj(snapshot.word), editing: () => wordStoryEdit, pages: () => wordPapers,
        page: () => wordPage, section: () => wordSection,
        paragraphIndex: id => wordPageStoryParagraphs.get(id)?.index,
        register(id,block,target,index) {
          wordNodes.set(id, { ...block, id });
          wordPageStoryParagraphs.set(id, { target, index });
        },
        select: (id,offset) => { wordHistorySelection = editorUI.get('docx').wordParagraphSelection(id,offset,offset); },
        enter(region, editing, id, offset) {
          wordSearch.changeStory(region);
          wordTyping = undefined;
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
        app, host, navigation, navContent, documentRoot, savedWord, wordEditable, currentWordRange, selectWordCells,
        edit: (command, range) => applyCommand({ command }, undefined, range && { before: range, after: range }),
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
      mountWordSelection();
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
          selectWord(node);
          officeRibbon.activate('picture');
        },
        cells: (first,last) => {
          const range=editorUI.get('docx').wordCellRange(first,last,true);
          if (range) selectWordCells(last,range);
        },
      });
      ignored = ignoredSpellings.get(tab) ?? editorUI.get('docx').wordSpellingIgnores(app);
      previewTableBorder = editorUI.get('docx').wordTableBorderPreview(documentRoot);
      equations = word.createWordEquationEditor({
        app, tools, documentRoot, wordNodes, word: () => obj(snapshot.word), wordEditable, applyCommand,
        selection: () => selectedEquation, term: () => selectedTerm,
        place: range => Boolean(placeWordRange?.(range, true)),
        page: page => { if (page !== wordPage) openPage?.(page) },
        select: selectWord, refresh: () => content(),
        activate: () => { syncRibbon(); officeRibbon.activate('equation') },
      });
      wordReview = editorUI.get('docx').createWordReview(app, app.storage(':word-review:' + id), documentRoot, value => app.act(async () => {
        commitInput();
        await pendingMutation;
        if (!document || document.format !== 'docx') return;
        const revision = document.revision;
        const range = editorUI.get('docx').wordPaperSelection(documentRoot) ?? visibleWordTextRange();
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
        await applyCommand({ command: { kind: 'word.resolveRevision', revisionId, resolution } }, undefined, range ? {
          before: editorUI.get('docx').wordParagraphSelection(range.paragraphId, range.start, range.end),
          after: editorUI.get('docx').wordParagraphSelection(range.paragraphId, range.start, range.after),
        } : undefined);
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
          applyCommand, command, selectWord, syncRibbon, activateDiagram: () => officeRibbon.activate('word-diagram'),
          clipboardStyles: wordClipboardStyles, controls: mountWordPaperControls, boxParagraphId: editorUI.get('docx').wordBoxParagraphId,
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
        editableText:id=>{
          const block=wordNodes.get(id);
          if (!wordEditable() || wordStoryEdit || !block || block.type!=='paragraph' || block.parentContentControlId ||
              wordNoteParagraphs.has(id) || wordPageStoryParagraphs.has(id) || wordTextBoxParagraphs.has(id) ||
              obj(obj(obj(snapshot.word).settings).documentProtection).enforcement ||
              !editorUI.get('docx').isWordTextEditable(list(block.runs))) return;
          return text(block.text);
        },
        replaceText:async(id,before,after)=>{
          await commitInlineWordInput();
          await pendingMutation;
          const block=wordNodes.get(id);
          if (!wordEditable() || !block || text(block.text)!==before || !editorUI.get('docx').isWordTextEditable(list(block.runs)) ||
              obj(obj(obj(snapshot.word).settings).documentProtection).enforcement) {
            throw new Error(local(['原段落已更改，请重新定位后输入。','The paragraph changed. Select the text again.']));
          }
          const edit=wordTextMutation(id,before,after);
          if (edit) await applyCommand({command:edit});
        },
        prepare: async () => { await commitInlineWordInput(); await pendingMutation },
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
      liveSpelling = editorUI.get('docx').wordLiveSpelling(app,()=>{
        if (document?.format!=='docx')return;
        wordSpelling?.refresh();wordStatus?.refresh();scheduleRibbon();
      });
      wordStatus = editorUI.get('docx').installWordStatusMenu(app,bar,wordPageStatus,wordCountStatus,()=>{
        const page=wordPapers[(wordCaretPage?.index??wordPage)-1];
        return {
          page,sections:list(obj(snapshot.word).sections).map(s=>text(s.id)),
          section:wordCaretPage?sectionAt(wordFocusElement())??page?.dataset.wordSection:page?.dataset.wordSection,
          track:obj(snapshot.word).trackChanges===true,
          enabled:document?.format==='docx' && document.mode==='edit' && !wordPageStatus.hidden,
        };
      },anchor=>{
        const target=anchor.dataset.wordStatus;
        if(target==='number')locateWordTarget(anchor);
        else wordView.wordNavigationPane?.(target==='section'?'sections':'outline');
      },openWordCount,wordFileReturn,liveSpelling);
      liveSpelling.listen(viewEvents.signal);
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
          selectWord(next, window.getSelection());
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
      statusViews = editorUI.get('docx').wordViewShortcuts(app,{
        layout:switchWordEditLayout,writing:beginWriting,full:()=>wordView.wordFullScreen?.(),
        tone:()=>{wordTone.click();syncRibbon()},
        read:()=>({
          mode:wordWebEditing?'web':outlineTools.enabled()?'outline':'pages',
          warm:wordPaperTone,focus:!!writing,fullscreen:window.document.fullscreenElement===host,inStory:!!wordStoryEdit,
        }),
      });
      paperInput = editorUI.get('docx').bindWordPaperInput(documentRoot, viewEvents.signal, {
        input: key=>applyWordPaperInput(key,wordStatus.overtype()),
        restore: range => { placeWordRange?.(range) },
        history: direction => command({ direction }),
      });
    }
    if (format === 'xlsx') {
      const shared: SelectionHost = {
        app, host, ribbon, sheets, commitInput, scheduleRibbon, read: get,
        get document() { return document },
        get selection() { return sheetTarget },
        get grid() { return sheetView },
        get signal() { return request?.signal },
        get workbook() { return obj(snapshot.workbook) },
        get pending() { return pendingMutation },
        dispatch: command => tools.dispatch(command),
        write: (command, selection, input) => applyCommand({ command }, undefined, undefined, selection, input),
      };
      const ui = editorUI.get('xlsx');
      sheetInspector = ui.createSheetInspector(shared, inspector, local);
      sheetActions = ui.createSheetSelectionActions(shared);
      sheetSearch = ui.createSheetSearch(shared, {
        find, documentRoot,
        openPage: page => openPage?.(page),
        found: query => { lastFoundText = query },
      });
      copySheetToWorkbook = ui.createSheetTransfer(shared, tab, scope, viewEvents.signal);
      sheetClipboard = ui.createSheetClipboard(app,{
        current: () => document?.format === 'xlsx' ? {
          id,revision:document.revision,cursor:document.cursor,clipboardVersion:document.clipboardVersion,
        } : undefined,
        selection: () => sheetTarget,
        layout: sheetId => sheets().find(item=>item.id === sheetId)?.layout as SheetLayout | undefined,
        sheetName: sheetId => text(sheets().find(item=>item.id===sheetId)?.name) || undefined,
        signal: () => request?.signal,
        read: async (sheet,range,trimAxisExtent,includeHidden=true) => text((await get({view:'selection-copy',sheet,ranges:[range],includeHidden,trimAxisExtent},request?.signal)).content.text),
        picture:async(sheet,source,choice)=>{
          const signal=request?.signal??viewEvents.signal;
          const page=(await get({view:'camera',sheet,source},signal)).content as unknown as SheetCameraPage;
          const native=sheets().find(item=>item.id===sheet);
          const settings=obj(native?.printSettings);
          const view=choice.print ? {...page,gridLines:obj(settings.options).gridLines===true,
            monochrome:obj(settings.pageSetup).blackAndWhite===true,
            cameraDrawings:page.cameraDrawings.filter(item=>item.drawing.printObject!==false)} : page;
          return editorUI.get('xlsx').worksheetPicture(view,pictureUrl,signal,choice.bitmap);
        },
        exportSource: async (sheet,range,tableAppearance) => (await get({view:'foreign-clipboard',sheet,range,tableAppearance},request?.signal)).content.content,
        foreignPaste: async fields => list((await get({view:'foreign-paste',...fields},request?.signal)).content.commands),
        dispatch: (command,area) => applyCommand({command},undefined,undefined,{
          sheet:area.sheet, active:area.active, origin:area.start, extent:area.end, additional:area.additional ?? [], pane:sheetView?.selectionAnchor()?.pane,
          visibleRange:area.visibleRange,
        }),
        changed: () => { sheetView?.refreshClipboard(); scheduleRibbon() },
        offerChoice: choice => sheetView?.offerPasteChoice(choice),
        message: (zh,en) => local([zh,en]),
      });
      zoomEdits = editorUI.get('xlsx').worksheetZoomEdits();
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
      rtdFeed = editorUI.get('xlsx').createSheetRtdFeed({ signal: viewEvents.signal,
        async update(payload) { await get({ view: 'rtd-feed', payload, connection: rtdConnection }, viewEvents.signal) },
        async read(path) {
          const inspected = await invoke(app, 'file_inspect', { path }, scope.workspace, viewEvents.signal);
          if (number(obj(inspected.value).size) > 262_144) throw new Error('Real-time data source is unavailable');
          const source = await app.fileText({ path, encoding: 'utf-8' }, { workspace: scope.workspace }, viewEvents.signal);
          return source.text;
        },
        changed() { sheetView?.refreshLiveValues() },
      });
    }
    if (format === 'pptx') {
      slidePanels = editorUI.get('pptx').createSlideInspector({
        app, documentRoot, properties, propertiesTitle, inspector, lifetime: viewEvents.signal,
        currentSlide, comments: slideCommentSelection, locateComment: locateSlideComment,
        get signal() { return request?.signal },
        get pending() { return pendingMutation },
        get editable() { return !disposed && document?.mode === 'edit' },
        get pane() { return slideInspector },
        get master() { return slideMasterSelection },
        get context() { return slideContext },
        get presentation() { return obj(snapshot.presentation) },
        get fileName() { return document?.name ?? '' },
        get index() { return slide },
        get selection() { return shapeIds },
        get diagram() { return slideDiagramSelection },
        select: (id, additive) => setSlideSelection(nextSlideSelection(id, additive), currentSlideSurface()),
        selectDiagram: selectSlideDiagramNode,
        write: command => applyCommand({ command }),
        showObjects: () => toggleSlideInspector('objects'),
        refresh: renderInspector, refreshRibbon: syncRibbon, syncMarkers: syncSlideCommentMarkers,
        animation: {
          get active() { return activeSlideAnimation },
          preview: previewSlideAnimation, select: selectSlideAnimation, write: editSlideAnimation,
          stop: () => stopSlidePreview('animation'), path: syncSlideMotionPath, update: syncSlidePreviewControls,
        },
      });
      slideSearch = editorUI.get('pptx').createSlideSearch({
        app, documentRoot, lifetime: viewEvents.signal, read: get, reload: load, flush: flushSlideEdits,
        get document() { return document },
        get signal() { return request?.signal },
        get snapshotRevision() { return snapshot.revision },
        get page() { return slide + 1 },
        get pageChoice() { return slidePageChoice },
        get slideId() { return text(currentSlide().id) },
        get shapes() { return shapeIds },
        get cell() { return slideCell },
        openPage: page => openPage?.(page),
        selectShape: selectSlideShape,
        found: query => { lastFoundText = query },
        edit: command => applyCommand({ command }),
      });
      presentationMedia = editorUI.get('pptx').createPresentationMedia({
        app, documentRoot, ribbon, currentSlideSurface,
        selection: () => shapeIds,
        navigate: index => openPage?.(index),
        pictureUrl,
        chooseVideo: (label, anchor, run) => chooseFile(label, anchor, ['mp4', 'webm'], run),
        version: () => document,
        read: (resource, revision, signal) => app.api('document.resource', { ...scope, resource, revision }, signal),
      });
      slideOutput = editorUI.get('pptx').createSlideOutput({
        app, tab, scope, documentRoot, currentSlide, pictureUrl, lifetime: viewEvents.signal,
        resources: presentationMedia.resources,
        get document() { return document },
        get snapshot() { return snapshot },
        get signal() { return request?.signal },
        get pending() { return pendingMutation },
        get position() { return slide },
        flush: flushSlideEdits,
        image: run => runSlideTask('image', run),
        render: (deck, page, work) => slideSurface(deck, page, 'print', undefined, slideCanvas(deck,page,true), undefined, work),
      });
      slideClipboard = editorUI.get('pptx').createSlideClipboardSelection({
        app, ribbon, currentSlide, currentSlideSurface, currentSlideInlineEditor, activeSlideCell,
        get editable() { return !disposed && document?.mode === 'edit' },
        get slide() { return slide },
        get shapes() { return shapeIds },
        get cell() { return slideCell },
        get cellEnd() { return slideCellEnd },
        cellEditors: slideCellEditors, inlineEditors: slideInlineEditors,
        inheritedFormat: node => slideTextPreviews.get(node)?.inheritedFormat,
        capture: captureSlideOverlay, edit: command => applyCommand({command}),
        pages: {
          thumbnail: clipboardSlideThumbnail, roster: slideClipboardRoster,
          get selection() { return slidePageSelection.ids },
          copy: copySlidePages, cut: cutSlidePages, paste: pasteSlidePages,
        },
        objects: {copy: copySlideObjects, cut: cutSlideObjects, paste: pasteSlideObjects},
      });
      slideRecovery = editorUI.get('pptx').createSlideTextRecovery({
        app, id, jumpToNativeSlide, currentSlideSurface, selectSlideShape,
        textEditors: slideTextEditors, cellEditors: slideCellEditors, textBoxPlacers: slideTextBoxPlacers,
        get editable() { return !disposed && document?.mode === 'edit' },
        get presentation() { return obj(snapshot.presentation) },
        changed() { if (!disposed) syncSlideDraftStatus() },
      });
      officeRibbon.attachSlides(editorUI.get('pptx').slideRibbonSettings);
      notesPane = editorUI.get('pptx').mountSlideNotesPane(app, notes, (slideId, paragraphTexts, expectedParagraphTexts) => applyCommand({
        command: { kind: 'presentation.setNotesText', slideId, paragraphTexts, expectedParagraphTexts },
      }), viewEvents.signal);
      slideKeyboardNudge = editorUI.get('pptx').mountSlideKeyboardNudge(viewEvents.signal, mutation => {
        app.act(() => applyCommand({ command: mutation }));
      });
      slideSystem = editorUI.get('pptx').presentationSystemMenu(app,host,{
        active:()=>document?.format==='pptx'&&app.activeEditorFile()?.resource===id,
        state:()=>({
          editable:document?.mode==='edit',writing:!editorUI.get('pptx').finalPresentation(obj(snapshot.presentation))&&!slideMasterSelection,
          slide:!!currentSlide().id,canUndo:!!document?.canUndo,canRedo:!!document?.canRedo,
          ink:!!inkTargets(false).length,deckInk:!!inkTargets(true).length,
        }),
        files:fileCommands,windows:()=>app.presentationWindows(),close:()=>app.closePresentationTab(tab),
        commandGroups:officeRibbon.commandGroups,trigger:officeRibbon.runCommand,search:officeRibbon.search,
        textBox:vertical=>configureSlideTool({kind:'textBox',vertical}),
        deleteInk:all=>app.act(async()=>{
          const commands=inkTargets(all);
          if(commands.length)await applyCommand({command:commands.length===1?commands[0]:{kind:'document.batch',commands}});
        }),mode,undo,redo,
      });
    }
    if (format === 'pdf') {
      pdfLayers = editorUI.get('pdf').createPdfLayers(app, load, edit => applyCommand({ edit }));
      navigation.append(pdfLayers.root);
      pdfOutput = editorUI.get('pdf').createPdfOutput({
        app, read: get, lifetime: viewEvents.signal,
        get document() { return document },
        get snapshot() { return snapshot },
        get signal() { return request?.signal },
        get pending() { return pendingMutation },
        get page() { return pdf },
        commit: () => pdfReader?.commitTextEdit(),
      });
      pdfFind = editorUI.get('pdf').createPdfSearch({
        app, documentRoot, find, lifetime:viewEvents.signal, read:get,
        get document() { return document?.format==='pdf' ? document : undefined },
        get snapshot() { return snapshot },
        get reader() { return pdfReader },
        get signal() { return request?.signal },
        found(query) { lastFoundText=query },
        openPage(page) { openPage?.(page) },
        async apply(edit) { await applyCommand({edit}) },
      });
      workspace.append(pdfFind.root);
      pdfReadingQuality.before(pdfFind.navigation,pdfFind.source);
      pdfContext = editorUI.get('pdf').createPdfContext(local);
      host.insertBefore(pdfContext.root, ruler);
      pdfQueue = new (editorUI.get('pdf').PdfWorkQueue)();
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
        const inline = currentSlideInlineEditor();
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
      if (changed && !textOnly) { pictures?.clear(); presentationMedia?.resources.reset() }
      const thumbnailFocus = value.document.format === 'pptx' ? focusedSlideThumbnail() : undefined;
      const canvasFocus = value.document.format === 'pptx' && window.document.activeElement instanceof HTMLElement
        && documentRoot.contains(window.document.activeElement) ? window.document.activeElement.dataset : undefined;
      if (value.document.format === 'pptx') {
        if (value.document.path && document?.path!==value.document.path) editorUI.get('pptx').rememberPresentation(app,tab,value.document.path);
        const current = !document && value.document.path && localStorage.getItem(savedSlide) === null
          ? localStorage.getItem(slideBookmark(value.document.path)) : text(currentSlide().id);
        const slides = list(obj(value.content.presentation).slides);
        const index = slides.findIndex(item => item.id === current);
        // Clamp a deleted last page before mounting the workspace. The
        // automatic clamp must not count as a new user navigation and
        // suppress restoring the thumbnail focus after a roster command.
        slide = index >= 0 ? index : Math.min(slide, Math.max(0, slides.length - 1));
        if (!document && value.document.mode === 'edit') {
          try {
            const selected = obj(JSON.parse(localStorage.getItem(slideSelectionKey) ?? '{}'));
            const target = slides[slide];
            if (target && selected.slideId === target.id && Array.isArray(selected.ids)) {
              const available = new Set(editorUI.get('pptx').slideTargets(list(target.elements)).map(({ shape }) => text(shape.id)));
              shapeIds = selected.ids.filter((id: unknown): id is string => typeof id === 'string' && available.has(id));
              if (shapeIds.length === 1) {
                slideCell = text(selected.cell) || undefined;
                slideCellEnd = text(selected.cellEnd) || undefined;
              }
            }
          } catch { /* Ignore a damaged selection record. */ }
        }
        if (value.document.mode === 'edit') {
          const selected = availableSlideSelection(slides[slide] ?? {}, {
            ids: shapeIds, cell: slideCell, cellEnd: slideCellEnd, chart: slideChartElement,
          }, true);
          shapeIds = selected.ids;
          slideCell = selected.cell;
          slideCellEnd = selected.cellEnd;
          slideChartElement = selected.chart;
        }
      }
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
        && value.document.revision === movement.to && wordEditable() && !paperInput.composing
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
            wordSelectionHistory.set(value.document.cursor, { before: range, after: wordHistorySelection });
          }
        }
      }
      const sameWordView = patch && document?.mode === 'edit' && value.document.mode === 'edit'
        && document.path === value.document.path && document.format === 'docx' && value.document.format === 'docx'
        && wordTarget.paragraph?.id === textUpdate?.paragraph && wordTarget.start === wordTarget.end;
      if (value.document.format === 'docx' && value.document.path && document?.path !== value.document.path && tab.localFile)
        editorUI.get('docx').rememberWordDocument(app, tab.workspaceId, value.document.path);
      if (wordSuggestionsOpen && (value.document.revision!==document?.revision
          || value.document.mode!=='edit' || value.document.id!==document?.id)) app.popups.close();
      document = value.document;
      snapshot = value.content;
      wordMarkupRevision = document.format === 'docx' && markup ? document.revision : undefined;
      if (patch) documentRoot.dataset.wordParagraphRevision = String(document.revision);
      else delete documentRoot.dataset.wordParagraphRevision;
      if (document.format === 'pptx') {
        slidePlayer?.active?.syncSource();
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
        pdfFilling=restored.filling;
        pdfReadNavigation=restored.section;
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
      if (sameTab && !await pdfFind.restore(restored.search,sameRevision,controller.signal)) return;
      revealDocumentReference();
      if (document.format==='xlsx' && document.mode==='edit') {
        sheetSearch.resume(id);
      }
      if (thumbnailFocus) slideNavigationView?.sync(thumbnailFocus);
      if (changed) {
        if (slideCompanion?.dialog.open) slideCompanion.refresh();
        if (slideSorter?.dialog.open) slideSorter.refresh();
      }
      if (canvasFocus?.slideCell || canvasFocus?.slideShape || canvasFocus?.documentPage) {
        const surface = documentRoot.querySelector<HTMLElement>('.slide-surface[data-document-page="' + (slide + 1) + '"]:not([hidden])');
        const cell = canvasFocus.slideCell && surface?.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(canvasFocus.slideCell) + '"]');
        const shape = canvasFocus.slideShape && [...surface?.querySelectorAll<HTMLElement>('[data-slide-shape]') ?? []]
          .find(item => item.dataset.slideShape === canvasFocus.slideShape);
        (cell || shape || surface)?.focus({ preventScroll: true });
      }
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
    if (document?.format === 'docx' && active === documentRoot) return paperInput.composing;
    // Restoring focus after undo or Tab must not pin an unedited widget to
    // an old AST revision when another editor publishes a new value.
    if (document?.format === 'pdf' && active && !pdfReader?.hasTextEdit() && pdfReader?.canRefreshWidget(active)) return false;
    return Boolean(sheetView?.hasDraft() || pdfReader?.hasTextEdit() || document?.format === 'pptx' && currentSlideInlineEditor() || active instanceof HTMLElement && host.contains(active)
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
      const hadSlideEditor = document.format === 'pptx' && Boolean(currentSlideInlineEditor());
      const from = document.revision;
      const state = await app.api<View & {wordPositionChanges?:readonly WordPositionChange[]}>('document.status',
        { ...scope, checkSource, keepDraft, ...(document.format==='docx' ? {wordFromRevision:from} : {}) });
      if (disposed) return;
      if (checkSource) {
        sourceDeferred = keepDraft && state.sourceState === 'changed';
        const message = state.sourceState === 'missing' ? app.tr('fileMissingOnDisk')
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
          if (currentSlideInlineEditor()) observeSlideRevision(state);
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
        if (document.format === 'xlsx') sheetActions.audit.clear();
        if (lostSlideEdit) {
          const editor = currentSlideInlineEditor();
          const surface = currentSlideSurface();
          document = { ...document, mode: 'read' };
          editor?.retainDraft();
          deactivateSlideInteractions(surface);
          if (drawingTool || slideBrush) configureSlideTool();
          request?.abort();
          controls();
          renderSlideNotes();
        }
        if (state.cursor !== document.cursor) {
          if (document.format === 'docx') { wordSelectionHistory.clear(); wordRevisionHistory.clear() }
          if (document.format === 'xlsx') sheetHistory.clear();
          if (document.format === 'pptx') slideSelectionHistory.clear();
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
      const range = wordEditable() ? editorUI.get('docx').wordPaperSelection(documentRoot) : visibleWordTextRange();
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
    preserveDockLayout: preserveWordDockLayout,
    get pendingWordExit() {
      if(document?.format!=='docx')return;
      return async()=>{
        await pendingMutation;
        // A system composition must not be committed by stealing focus for
        // an exit prompt. Keep the candidate and its input client intact.
        if(paperInput.composing)return 'composing' as const;
        if(equations.changed)return 'draft' as const;
        return 'ready' as const;
      };
    },
    get preserveCloseSelection() {
      if (document?.format !== 'docx' || !wordEditable()) return;
      return () => {
        const revision = document?.revision;
        const range = editorUI.get('docx').wordPaperSelection(documentRoot) ?? visibleWordTextRange();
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
    preserveViewport: () => slideViewport?.preserve(),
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
      slideViewport?.remember();
      if(document?.format==='pdf' && pdfReader){
        pdfTabViews.set(tab,{id,revision:document.revision,mode:document.mode,ribbon:officeRibbon.selectedTab,target:pdfTarget,location:pdfReader.location(),
          section:pdfReadNavigation,filling:pdfFilling,search:pdfFind.capture()});
      }
      closeSlideViewOptions?.();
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
      clearPaperPositions(true);
      disposed = true;
      slideFormattingPopup?.dismiss();
      slideChartDataPopup?.dismiss();
      slideChartToolPopup?.dismiss();
      app.observeFiles(host, []);
      cancelSlidePreviewRetry();
      loadController?.abort();
      wordPair?.stop();
      closeWordFormatBar?.();
      closeWordPasteResult?.();
      closeWordPictureCrop(false);
      wordCopySelection?.clear();
      if (wordSuggestionsOpen) app.popups.close();
      viewEvents.abort();
      if (rtdFeed?.current()) void get({ view: 'rtd-feed', payload: null, connection: rtdConnection }).catch(() => undefined);
      sheetSearch?.pause(id);
      sheetActions?.reset();
      request?.abort();
      pdfOcr?.dispose();
      pdfScan?.dispose();
      pdfComparison?.dispose();
      wordComparison?.dispose();
      cancelAnimationFrame(ribbonFrame);
      slideSystem?.dispose();
      officeRibbon.dispose();
      slidePlayer?.active?.close();
      printPreviews.dispose();
      editorUI.detach();
      for (const face of wordTypography?.faces ?? []) window.document.fonts.delete(face);
      for (const face of slideTypography?.faces ?? []) window.document.fonts.delete(face);
      pictures?.clear();
      presentationMedia?.resources.dispose();
    },
  };
}
