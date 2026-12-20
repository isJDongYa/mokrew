import docxMenus from './docx-menu-scenarios.cjs';
import assert from 'node:assert/strict';
import { execFile, spawn } from 'node:child_process';
import { once } from 'node:events';
import { createHash } from 'node:crypto';
import { appendFileSync, copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { promisify } from 'node:util';
import { unzipSync, zipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { checkWindowHeaders } from './check-window-headers.mjs';
import { checkPptxPictureAppearanceDesktop, checkPptxPicturesDesktop, checkPptxPictureResourcesDesktop,
  pptxPictureAstFixtures } from './check-pptx-picture-ast-desktop.mjs';

const app = resolve(process.argv[2] ?? '.');
const bundled = process.platform === 'darwin' && app.endsWith('.app');
const pdfWeb = process.env.MOKREW_PDF_WEB_EXECUTABLE;
const tree = bundled ? join(app, 'Contents/Resources/app')
  : process.env.MOKREW_DOCUMENT_TREE ? resolve(process.env.MOKREW_DOCUMENT_TREE)
    : fileURLToPath(new URL('../dist/tree', import.meta.url));
const program = pdfWeb ?? process.env.MOKREW_ELECTRON ?? (bundled ? join(app, 'Contents/MacOS/mokrew') : resolve('node_modules/electron/dist',
  process.platform === 'darwin' ? 'Electron.app/Contents/MacOS/Electron' : process.platform === 'win32' ? 'electron.exe' : 'electron'));
assert.ok(existsSync(program), 'Electron executable unavailable');
if (process.env.MOKREW_PPTX_SCENARIO === 'engineSave') {
  (await import('./pptx-save-probes.mjs')).installPptxSaveProbe();
}
const { Host } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/transport.js')).href);
const directory = mkdtempSync(join(process.env.MOKREW_TEST_DESKTOP_TEMP_DIR ?? tmpdir(), 'mokrew-desktop-'));
const profile = join(directory, 'profile');
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(directory, 'mokrew');
// Keep a focused DOCX regression independent of other worktrees' desktop
// services. The host and its Electron child share only this run's lock.
if (process.env.MOKREW_DOCX_SCENARIO_ONLY==='1' && !process.env.MOKREW_TEST_RUNTIME_LOCK_PORT) {
  const probe=createServer().listen(0,'127.0.0.1');
  await once(probe,'listening');
  process.env.MOKREW_TEST_RUNTIME_LOCK_PORT=String(probe.address().port);
  await new Promise(resolve=>probe.close(resolve));
}
const hostStart = performance.timeOrigin + performance.now();
const host = await Host.open(join(directory, 'state'));
const hostReady = performance.timeOrigin + performance.now();
const environment = {
  ...process.env, MOKREW_DATA_DIR: host.runtime.store.directory, MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '',
};
delete environment.ELECTRON_RUN_AS_NODE;
let child;
let launchedPid;
let socket;
let modelServer;
let logs = '';
try {
  const project = join(realpathSync(directory), 'Project files');
  const nested = join(project, 'A new workspace');
  const texts = ['brief.txt', 'notes.md'];
  mkdirSync(nested, { recursive: true });
  for (const name of texts) writeFileSync(join(project, name), 'Fixture for ' + name);
  const fixtureDirectory = process.env.MOKREW_TEST1_DIR || process.env.MOKREW_TEST_FIXTURES;
  const mediaFixture = fixtureDirectory ? resolve(fixtureDirectory) : fileURLToPath(new URL('../../../test_echo_code/test1/', import.meta.url));
  const markdownFixture = join(project, 'code', 'all_features.md');
  mkdirSync(join(project, 'code'));
  mkdirSync(join(project, 'files'));
  copyFileSync(join(mediaFixture, 'code', 'all_features.md'), markdownFixture);
  for (const name of ['monalisa-500x500.jpg', 'monalisa-500x500.png', '1416529-sd_640_360_30fps.mp4']) {
    copyFileSync(join(mediaFixture, 'files', name), join(project, 'files', name));
  }
  const documents = [
    ['docx', 'docx-02-mixed-sections.docx', '.office-page', '布局'],
    ['xlsx', 'xlsx-06-frozen-panes-merged-grid.xlsx', '.worksheet-window[data-fixed-rows][data-fixed-columns]', '公式'],
    ['pptx', 'pptx-07-tables-and-charts.pptx', '.slide-surface .office-chart', '动画'],
    ['pdf', 'pdf-03-multipage-acroform.pdf', 'canvas.pdf-page', '填写并签名'],
  ];
  for (const [format, name] of documents) copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', format, name), join(project, name));
  const checklist = process.env.MOKREW_DOCUMENT_CHECKLIST === '1';
  const pdfLegacyScope = process.env.MOKREW_PDF_LEGACY_CHECKLIST;
  const pdfLegacyChecklist = !checklist && ['1', 'reader', 'review', 'ocr', 'editableOcr', 'marks',
    'redaction', 'cleanup', 'appearance', 'signing', 'timestamp', 'signatureValidation', 'unlock', 'scan', 'form', 'native'].includes(pdfLegacyScope);
  const pdfLegacyOnly = scope => checklist || pdfLegacyChecklist && ['1', scope].includes(pdfLegacyScope);
  const pdfLegacyLayerFixture = process.env.MOKREW_PDF_LEGACY_LAYER_FIXTURE;
  const checkpoint35 = process.env.MOKREW_DOCUMENT_CHECKLIST === '35';
  const {utilityMenus,fileMenus,editMenus,viewMenus,pageMenus,tableMenus,textMenus,nativeMenus}=docxMenus;
  const docxSource = process.env.MOKREW_DOCUMENT_CHECKLIST === '36';
  const docxScenarios = [];
  const docxBatch = process.env.MOKREW_DOCUMENT_CHECKLIST;
  const docxScenarioOnly = process.env.MOKREW_DOCX_SCENARIO_ONLY === '1' && Boolean(process.env.MOKREW_DOCX_SCENARIO);
  if (['37', '38', '39', '40', '41', '42', '43', '44', '45', '46'].includes(docxBatch)) {
    const modules = docxBatch === '37' ? {
      editing: ['./check-docx-editing-desktop.mjs', 'editingFixtures', 'checkDocxEditing'],
      quickEditing: ['./check-docx-editing-desktop.mjs', 'quickEditingFixtures', 'checkDocxQuickEditing'],
      fields: ['./check-docx-fields-desktop.mjs', 'fieldsFixtures', 'checkDocxFields'],
      repeatedHeaders: ['./check-docx-table-roundtrip-desktop.mjs', 'repeatedHeaderFixtures', 'checkDocxRepeatedHeaders'],
      sparseTable: ['./check-docx-table-roundtrip-desktop.mjs', 'sparseTableFixtures', 'checkDocxSparseTable'],
      tableLayout: ['./check-docx-table-roundtrip-desktop.mjs', 'tableLayoutFixtures', 'checkDocxTableLayout'],
      floatingPictures: ['./check-docx-drawing-roundtrip-desktop.mjs', 'floatingPictureFixtures', 'checkDocxFloatingPictures'],
      pictures: ['./check-docx-drawing-roundtrip-desktop.mjs', 'nativePictureFixtures', 'checkDocxNativePictures'],
      package: ['./check-docx-package-desktop.mjs', 'packageFixtures', 'checkDocxPackage'],
      reader: ['./check-docx-reader-desktop.mjs', 'readerFixtures', 'checkDocxReader'],
      imposition: ['./check-docx-paper-assets-desktop.mjs', 'impositionFixtures', 'checkDocxImposition'],
      pageAssets: ['./check-docx-paper-assets-desktop.mjs', 'pageAssetFixtures', 'checkDocxPageAssets'],
      paperNavigation: ['./check-docx-paper-assets-desktop.mjs', 'paperNavFixtures', 'checkDocxPaperNavigation'],
      astSelection: ['./check-docx-projection-desktop.mjs', 'astSelectionFixtures', 'checkDocxAstSelection'],
      astProjection: ['./check-docx-projection-desktop.mjs', 'astProjectionFixtures', 'checkDocxAstProjection'],
      math: ['./check-docx-math-desktop.mjs', 'mathFixtures', 'checkDocxMath'],
      layout: ['./check-docx-layout-desktop.mjs', 'layoutFixtures', 'checkDocxLayout'],
    } : docxBatch === '38' ? {
      ocWrapRich: ['./check-docx-oc-controls-desktop.mjs','ocGridFixtures','ocWrapRich'],
      ocSingleLine: ['./check-docx-oc-controls-desktop.mjs','ocGridFixtures','ocPasteText'],
      ocMultiline: ['./check-docx-oc-controls-desktop.mjs','ocGridFixtures','ocPasteText'],
      ocText: ['./check-docx-oc-controls-desktop.mjs','ocTextFixtures','ocText'],
      ocDesign: ['./check-docx-oc-controls-desktop.mjs','ocDesignFixtures','ocDesign'],
      ocEntry: ['./check-docx-oc-controls-desktop.mjs','ocEntryFixtures','ocEntry'],
      ocDate: ['./check-docx-oc-controls-desktop.mjs','ocDateFixtures','ocDate'],
      ocDrop: ['./check-docx-oc-controls-desktop.mjs','ocDropFixtures','ocDrop'],
      ocCheck: ['./check-docx-oc-controls-desktop.mjs','ocCheckFixtures','ocCheck'],
      ocPhotoPrompt: ['./check-docx-oc-controls-desktop.mjs','ocPhotoPromptFixtures','ocPhoto'],
      ocPhoto: ['./check-docx-oc-controls-desktop.mjs','ocPhotoFixtures','ocPhoto'],
      ocBlock: ['./check-docx-oc-controls-desktop.mjs','ocBlockFixtures','ocBlock'],
      ocRepeat: ['./check-docx-oc-controls-desktop.mjs','ocRepeatFixtures','ocRepeat'],
      ocNamespace: ['./check-docx-oc-controls-desktop.mjs','ocNamespaceFixtures','ocNamespace'],
      ocGrid: ['./check-docx-oc-controls-desktop.mjs','ocGridFixtures','ocGrid'],
      ocMetrics: ['./check-docx-oc-controls-desktop.mjs','ocMetricsFixtures','ocMetrics'],
      chart: ['./check-docx-chart-desktop.mjs', 'chartFixtures', 'checkDocxChart'],
      paperChartParts: ['./check-docx-chart-desktop.mjs', 'chartFixtures', 'checkDocxPaperChartParts'],
      input: ['./check-docx-input-desktop.mjs', 'inputFixtures', 'checkDocxInput'],
      paperInput: ['./check-docx-paper-input-desktop.mjs', 'paperInputFixtures', 'checkDocxPaperInput'],
      paperRegions: ['./check-docx-paper-regions-desktop.mjs', 'paperRegionFixtures', 'checkDocxPaperRegions'],
      paperTableEdges: ['./check-docx-paper-regions-desktop.mjs', 'paperRegionFixtures', 'checkDocxPaperTableEdges'],
      paperRowLimits: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxPaperRowLimits'],
      paperColumnEdges: ['./check-docx-paper-regions-desktop.mjs', 'paperRegionFixtures', 'checkDocxPaperColumnEdges'],
      paperSectionColumns: ['./check-docx-visual-desktop.mjs', 'paperSectionColumnFixtures', 'checkDocxPaperSectionColumns'],
      paperParagraphSurface: ['./check-docx-visual-desktop.mjs', 'paperParagraphSurfaceFixtures', 'checkDocxPaperParagraphSurface'],
      paperRibbon: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperRibbon'],
      paperStatusTools: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperStatusTools'],
      paperLocale: ['./check-docx-visual-desktop.mjs', 'paperLocaleFixtures', 'checkDocxPaperLocale'],
      paperContextMenu: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperContextMenu'],
      paperCollectedRanges: ['./check-docx-visual-desktop.mjs', 'paperCollectedRangeFixtures', 'checkDocxPaperCollectedRanges'],
      paperHint: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperHint'],
      paperPasteSplit: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperPasteSplit'],
      paperToolbarTargets: ['./check-docx-visual-desktop.mjs', 'paperToolbarTargetFixtures', 'checkDocxPaperToolbarTargets'],
      paperVirtualSelection: ['./check-docx-visual-desktop.mjs', 'paperLongFixture', 'checkDocxPaperVirtualSelection'],
      paperInputLoad: ['./check-docx-visual-desktop.mjs', 'paperLongFixture', 'checkDocxPaperInputLoad'],
      paperDock: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperDock'],
      paperAuthoredTheme: ['./check-docx-visual-desktop.mjs', 'paperThemeFixtures', 'checkDocxPaperAuthoredTheme'],
      paperOverlayTheme: ['./check-docx-visual-desktop.mjs', 'paperOverlayThemeFixtures', 'checkDocxPaperOverlayTheme'],
      paperFieldMarks: ['./check-docx-visual-desktop.mjs', 'paperFieldMarkFixtures', 'checkDocxPaperFieldMarks'],
      paperColorPalette: ['./check-docx-visual-desktop.mjs', 'paperColorPaletteFixtures', 'checkDocxPaperColorPalette'],
      paperFontCombo: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperFontCombo'],
      paperFontMacIme: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperFontMacIme'],
      paperStyleGallery: ['./check-docx-visual-desktop.mjs', 'paperStyleGalleryFixtures', 'checkDocxPaperStyleGallery'],
      paperAuthoredTyping: ['./check-docx-visual-desktop.mjs', 'paperStyleGalleryFixtures', 'checkDocxPaperAuthoredTyping'],
      paperGridlines: ['./check-docx-visual-desktop.mjs', 'paperGridlineFixtures', 'checkDocxPaperGridlines'],
      paperScrolling: ['./check-docx-visual-desktop.mjs', 'paperThemeFixtures', 'checkDocxPaperScrolling'],
      paperSelection: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperSelection'],
      paperShortcuts: ['./check-docx-visual-desktop.mjs', 'paperShortcutFixtures', 'checkDocxPaperShortcuts'],
      paperKeyboardAccess: ['./check-docx-visual-desktop.mjs', 'paperKeyboardFixtures', 'checkDocxPaperKeyboardAccess'],
      paperHeadingTree: ['./check-docx-visual-desktop.mjs', 'paperHeadingTreeFixtures', 'checkDocxPaperHeadingTree'],
      paperMixedChapter: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxPaperMixedChapter'],
      paperHeadingFold: ['./check-docx-visual-desktop.mjs', 'paperHeadingTreeFixtures', 'checkDocxPaperHeadingFold'],
      paperTripleBounds: ['./check-docx-visual-desktop.mjs', 'paperTripleFixtures', 'checkDocxPaperTripleBounds'],
      paperSelectionBand: ['./check-docx-visual-desktop.mjs', 'paperSelectionBandFixtures', 'checkDocxPaperSelectionBand'],
      paperWordSelection: ['./check-docx-visual-desktop.mjs', 'paperWordSelectionFixtures', 'checkDocxPaperWordSelection'],
      paperList: ['./check-docx-visual-desktop.mjs', 'paperListFixtures', 'checkDocxPaperList'],
      paperFormattingMarks: ['./check-docx-visual-desktop.mjs', 'paperFormattingMarkFixtures', 'checkDocxPaperFormattingMarks'],
      paperBreakControls: ['./check-docx-visual-desktop.mjs', 'paperFormattingMarkFixtures', 'checkDocxPaperBreakControls'],
      paperBookmarks: ['./check-docx-visual-desktop.mjs', 'paperBookmarkFixtures', 'checkDocxPaperBookmarks'],
      paperCommentCards: ['./check-docx-visual-desktop.mjs', 'paperCommentCardFixtures', 'checkDocxPaperCommentCards'],
      paperTrackedEditing: ['./check-docx-visual-desktop.mjs', 'paperReviewNavigationFixtures', 'checkDocxPaperTrackedEditing'],
      paperTextDrag: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperTextDrag'],
      paperInlineObjects: ['./check-docx-visual-desktop.mjs', 'paperInlineObjectFixtures', 'checkDocxPaperInlineObjects'],
      paperInlineRanges: ['./check-docx-visual-desktop.mjs', 'paperInlineRangeFixtures', 'checkDocxPaperInlineRanges'],
      paperSpellingMarks: ['./check-docx-visual-desktop.mjs', 'paperSpellingFixtures', 'checkDocxPaperSpellingMarks'],
      paperGrammar: ['./check-docx-visual-desktop.mjs', 'paperSpellingFixtures', 'checkDocxPaperGrammar'],
      paperInlineEquation: ['./check-docx-visual-desktop.mjs', 'paperInlineEquationFixtures', 'checkDocxPaperInlineEquation'],
      paperEquationSlots: ['./check-docx-visual-desktop.mjs', 'paperEquationSlotFixtures', 'checkDocxPaperEquationSlots'],
      paperHyperlink: ['./check-docx-visual-desktop.mjs', 'paperHyperlinkFixtures', 'checkDocxPaperHyperlink'],
      paperNotes: ['./check-docx-visual-desktop.mjs', 'paperNoteFixtures', 'checkDocxPaperNotes'],
      paperContentWidgets: ['./check-docx-visual-desktop.mjs', 'paperContentWidgetFixtures', 'checkDocxPaperContentWidgets'],
      paperPlaceholder: ['./check-docx-visual-desktop.mjs', 'paperPlaceholderFixtures', 'checkDocxPaperPlaceholder'],
      paperPermissions: ['./check-docx-visual-desktop.mjs', 'paperPermissionFixtures', 'checkDocxPaperPermissions'],
      paperReviewNavigation: ['./check-docx-visual-desktop.mjs', 'paperReviewNavigationFixtures', 'checkDocxPaperReviewNavigation'],
      paperInspector: ['./check-docx-visual-desktop.mjs', 'paperInspectorFixtures', 'checkDocxPaperInspector'],
      paperRangeSpacing: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperRangeSpacing'],
      paperPaintWords: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperPaintWords'],
      paperTable: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperTable'],
      paperTableMore: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperTableMore'],
      paperTableHandles: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxPaperTableHandles'],
      paperTableMinimum: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxPaperTableMinimum'],
      paperTableMoveScope: ['./check-docx-visual-desktop.mjs', 'paperTableMoveScopeFixtures', 'checkDocxPaperTableMoveScope'],
      paperFloatingTableMove: ['./check-docx-visual-desktop.mjs', 'paperFloatingTableMoveFixtures', 'checkDocxPaperFloatingTableMove'],
      coreTextBoxEdges: ['./check-docx-visual-desktop.mjs','coreTextBoxEdgeFixtures','checkDocxCoreTextBoxEdges'],
      coreColumns: ['./check-docx-visual-desktop.mjs','paperSectionColumnFixtures','checkDocxCoreColumns'],
      coreClusters: ['./check-docx-visual-desktop.mjs','paperLocaleFixtures','checkDocxCoreClusters'],
      coreLineBreaks: ['./check-docx-visual-desktop.mjs','coreLineBreakFixtures','checkDocxCoreLineBreaks'],
      coreOverlayTargets: ['./check-docx-visual-desktop.mjs','paperPictureFixtures','checkDocxCoreOverlayTargets'],
      coreScaling: ['./check-docx-details-desktop.mjs','scaleFixtures','checkScaling'],
      coreDecimal: ['./check-docx-details-desktop.mjs','decimalFixtures','checkDecimal'],
      coreLineTrace: ['./check-docx-details-desktop.mjs','traceFixtures','checkLineTrace'],
      coreCollected: ['./check-docx-details-desktop.mjs','rangeFixtures','checkCollected'],
      coreRelocate: ['./check-docx-details-desktop.mjs','relocateFixtures','checkRelocate'],
      coreOffscreen: ['./check-docx-details-desktop.mjs','offscreenFixtures','checkOffscreen'],
      coreBand: ['./check-docx-details-desktop.mjs','bandFixtures','checkBand'],
      coreNavigation: ['./check-docx-details-desktop.mjs','navigationFixtures','checkNavigation'],
      coreGridPitch: ['./check-docx-flow-metrics-desktop.mjs','gridFiles','checkGridPitch'],
      coreInitial: ['./check-docx-flow-metrics-desktop.mjs','initialFiles','checkInitial'],
      coreFloatClearance: ['./check-docx-flow-metrics-desktop.mjs','gridFiles','checkFloatClearance'],
      coreBookTargets: ['./check-docx-anchor-layout-desktop.mjs','bookFiles','checkBookTargets'],
      coreReturnToBody: ['./check-docx-anchor-layout-desktop.mjs','storyFiles','checkReturnToBody'],
      coreLines: ['./check-docx-core-surfaces-desktop.mjs','lineFiles','checkMargins'],
      coreFrames: ['./check-docx-core-surfaces-desktop.mjs','frameFiles','checkFrames'],
      coreLegacyFlags: ['./check-docx-core-surfaces-desktop.mjs','flagFiles','checkCompatibility'],
      coreFormula: ['./check-docx-core-surfaces-desktop.mjs','formulaFiles','checkFormula'],
      coreJobSubset: ['./check-docx-jobs-desktop.mjs','bookletFiles','checkSubset'],
      coreJobRange: ['./check-docx-jobs-desktop.mjs','rangeFiles','checkRange'],
      coreJobBooklet: ['./check-docx-jobs-desktop.mjs','bookletFiles','checkBooklet'],
      coreJobReview: ['./check-docx-jobs-desktop.mjs','reviewFiles','checkReview'],
      coreJobDevice: ['./check-docx-jobs-desktop.mjs','deviceFiles','checkDevice'],
      coreTransfer: ['./check-docx-core-surfaces-desktop.mjs','clipFiles','checkTransfer'],
      inspectionCopies: ['./check-docx-inspection-copies-desktop.mjs','files','copies'],
      sessionClose: ['./check-docx-session-close-desktop.mjs','files','closeSession'],
      tablePictureOverlap: ['./check-docx-page-geometry-desktop.mjs','floatFixtures','tablePictureOverlap'],
      tableAnchorMove: ['./check-docx-table-anchor-desktop.mjs','files','tableAnchorMove'],
      storyDirection: ['./check-docx-story-flow-desktop.mjs','files','direction'],
      storyOverflow: ['./check-docx-story-flow-desktop.mjs','files','overflow'],
      storyGap: ['./check-docx-story-flow-desktop.mjs','files','gap'],
      coreStoryChain: ['./check-docx-core-surfaces-desktop.mjs','chainFiles','checkChain'],
      coreSpoken: ['./check-docx-core-surfaces-desktop.mjs','orderFiles','checkSpoken'],
      coreCellEdges: ['./check-docx-core-surfaces-desktop.mjs','edgeFiles','checkEdges'],
      verticalMath: ['./check-docx-core-surfaces-desktop.mjs','chainFiles','verticalMath'],
      coreVertical: ['./check-docx-core-surfaces-desktop.mjs','chainFiles','checkVertical'],
      coreComposite: ['./check-docx-core-surfaces-desktop.mjs','compositeFiles','checkComposite'],
      coreMatrix: ['./check-docx-reference-matrix-desktop.mjs','matrixFiles','checkMatrix'],
      coreContentsWidth: ['./check-docx-reference-matrix-desktop.mjs','contentsFiles','checkContentsWidth'],
      coreWindowCycles: ['./check-docx-reference-matrix-desktop.mjs','cycleFiles','checkWindowCycles'],
      coreTableZoom: ['./check-docx-visual-desktop.mjs','paperTableHandleFixtures','checkDocxCoreTableZoom'],
      corePageAssets: ['./check-docx-paper-assets-desktop.mjs','pageAssetFixtures','checkDocxPageAssets'],
      coreImposition: ['./check-docx-paper-assets-desktop.mjs','impositionFixtures','checkDocxImposition'],
      coreMixedBaseline: ['./check-docx-details-desktop.mjs','baselineFixtures','checkMixedBaseline'],
      coreNoteShift: ['./check-docx-details-desktop.mjs','noteShiftFixtures','checkNoteShift'],
      coreNoteNotice: ['./check-docx-details-desktop.mjs','noteShiftFixtures','checkNoteNotice'],
      coreSearchablePdf: ['./check-docx-searchable-pdf-desktop.mjs','pdfFixtures','checkSearchablePdf'],
      corePdfProjection: ['./check-docx-pdf-projection-desktop.mjs','paperPictureFixtures','checkProjection'],
      coreThemePrint: ['./check-docx-theme-print-desktop.mjs','paperPictureFixtures','checkDocxThemePrint'],
      coreSectionInstances: ['./check-docx-section-instances-desktop.mjs','sectionFieldFixtures','checkSectionFields'],
      corePageLimits: ['./check-docx-page-geometry-desktop.mjs','limitFixtures','checkPageLimits'],
      coreTableFlow: ['./check-docx-page-geometry-desktop.mjs','tableFixtures','checkTableFlow'],
      coreFloatingFlow: ['./check-docx-page-geometry-desktop.mjs','floatFixtures','checkFloatFlow'],
      coreHeaderFlow: ['./check-docx-page-geometry-desktop.mjs','headerFixtures','checkHeaderFlow'],
      topHeaderEntry: ['./check-docx-header-closure-desktop.mjs','entryFixtures','checkHeaderEntry'],
      headerThreeSections: ['./check-docx-header-closure-desktop.mjs','sharedHeaderFixtures','checkThreeSections'],
      headerMissingFirst: ['./check-docx-header-closure-desktop.mjs','sharedHeaderFixtures','checkMissingFirst'],
      headerMissingEven: ['./check-docx-header-closure-desktop.mjs','sharedHeaderFixtures','checkMissingEven'],
      headerMissingDefault: ['./check-docx-header-closure-desktop.mjs','sharedHeaderFixtures','checkMissingDefault'],
      headerTallFooter: ['./check-docx-header-closure-desktop.mjs','footerGeometryFixtures','checkTallFooter'],
      storyLifecycle: ['./check-docx-story-paper-desktop.mjs','book','lifecycle'],
      storyOffsets: ['./check-docx-story-paper-desktop.mjs','book','offsets'],
      storyOptions: ['./check-docx-story-paper-desktop.mjs','book','options'],
      storyNavigation: ['./check-docx-story-links-desktop.mjs','tidal','navigation'],
      storyRestart: ['./check-docx-story-paper-desktop.mjs','mixed','restart'],
      storyLifecycleMixed: ['./check-docx-story-paper-desktop.mjs','mixed','lifecycleMixed'],
      storyOffsetsMixed: ['./check-docx-story-paper-desktop.mjs','mixed','offsetsMixed'],
      storyOptionsMixed: ['./check-docx-story-paper-desktop.mjs','mixed','optionsMixed'],
      storyUnlinkHeader: ['./check-docx-story-links-desktop.mjs','tidal','unlinkHeader'],
      storyUnlinkFooter: ['./check-docx-story-links-desktop.mjs','tidal','unlinkFooter'],
      storyDeleteHere: ['./check-docx-story-links-desktop.mjs','tidal','deleteHere'],
      storyDeleteAll: ['./check-docx-story-links-desktop.mjs','tidal','deleteAll'],
      storyTidalVariants: ['./check-docx-story-variants-desktop.mjs','tidal','run'],
      storyPaperMenu: ['./check-docx-story-paper-desktop.mjs','book','paperMenu'],
      storyPaperMenuMixed: ['./check-docx-story-paper-desktop.mjs','mixed','paperMenuMixed'],
      storyDeleteSection: ['./check-docx-story-links-desktop.mjs','tidal','deleteSection'],
      storyPaperSpan: ['./check-docx-story-paper-desktop.mjs','book','paperSpan'],
      storyPaperLayout: ['./check-docx-story-paper-desktop.mjs','mixed','paperLayout'],
      paragraphLayoutEnds: ['./check-docx-context-alignment-desktop.mjs','paragraphLayoutAlignmentFixtures','paragraphLayoutEnds'],
      storyMathDetails: ['./check-docx-math-details-desktop.mjs','fixtures','run'],
      pointCell: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointPie: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointLevel: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointGuid: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointBubble: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      domainProperty: ['./check-docx-domain-property-desktop.mjs','files','domainProperties'],
      vmlSize: ['./check-docx-vml-resize-desktop.mjs','files','checkVmlResize'],
      vmlPosition: ['./check-docx-vml-position-desktop.mjs','files','vmlPosition'],
      vmlPreset: ['./check-docx-vml-position-desktop.mjs','files','vmlPreset'],
      vendorPreserve: ['./check-docx-legacy-ownership-desktop.mjs','vendor','vendorPreserve'],
      mirrorOn: ['./check-docx-mirror-desktop.mjs','files','mirrorOn'],
      edgesCollapsed: ['./check-docx-border-exception-desktop.mjs','files','edgesCollapsed'],
      edgesSeparated: ['./check-docx-border-exception-desktop.mjs','files','edgesSeparated'],
      resourceHistory: ['./check-docx-history-resources-desktop.mjs','files','resourceHistory'],
      rowCopy: ['./check-docx-row-identities-desktop.mjs','files','rowCopy'],
      rowConflict: ['./check-docx-row-identities-desktop.mjs','files','rowConflict'],
      floatToPage: ['./check-docx-floating-column-desktop.mjs','files','floatToPage'],
      floatToColumn: ['./check-docx-floating-column-desktop.mjs','files','floatToColumn'],
      floatBreakOn: ['./check-docx-floating-break-desktop.mjs','files','floatBreakOn'],
      floatBreakOff: ['./check-docx-floating-break-desktop.mjs','files','floatBreakOff'],
      mirrorOff: ['./check-docx-mirror-desktop.mjs','files','mirrorOff'],
      tableModern: ['./check-docx-table-compatibility-desktop.mjs','files','tableModern'],
      tableDefaults: ['./check-docx-table-compatibility-desktop.mjs','files','tableDefaults'],
      copyHistory: ['./check-docx-copy-history-desktop.mjs','fixtures','copyHistory'],
      pasteBody: ['./check-docx-table-paste-desktop.mjs','input','pasteBody'],
      pasteCells: ['./check-docx-table-paste-desktop.mjs','register','pasteCells'],
      mixedLegacyAnchors: ['./check-docx-legacy-ownership-desktop.mjs','archived','mixedLegacyAnchors'],
      equationSimple: ['./check-docx-equation-fields-desktop.mjs','samples','simple'],
      equationComplex: ['./check-docx-equation-fields-desktop.mjs','samples','complex'],
      intrinsicFields: ['./check-docx-intrinsic-fields-desktop.mjs','files','checkIntrinsicFields'],
      runningReference: ['./check-docx-running-reference-desktop.mjs','files','checkRunningReference'],
      extendedSymbol: ['./check-docx-extended-symbol-desktop.mjs','files','checkExtendedSymbol'],
      typeLigatures: ['./check-docx-ligature-desktop.mjs','files','checkLigatures'],
      typeLegacy: ['./check-docx-ligature-desktop.mjs','files','checkLigatures'],
      statusOvertype: ['./check-docx-status-reading-desktop.mjs','book','statusOvertype'],
      statusCount: ['./check-docx-status-reading-desktop.mjs','book','statusCount'],
      statusTrack: ['./check-docx-status-reading-desktop.mjs','book','statusTrack'],
      statusPosition: ['./check-docx-status-reading-desktop.mjs','book','statusPosition'],
      statusPages: ['./check-docx-status-reading-desktop.mjs','book','statusPages'],
      statusSpelling: ['./check-docx-status-reading-desktop.mjs','spelling','statusSpelling'],
      statusIgnored: ['./check-docx-status-reading-desktop.mjs','spelling','statusIgnored'],
      statusTone: ['./check-docx-status-reading-desktop.mjs','themeBook','statusTone'],
      statusModes: ['./check-docx-status-reading-desktop.mjs','book','statusModes'],
      statusWriting: ['./check-docx-status-reading-desktop.mjs','book','statusWriting'],
      statusScreen: ['./check-docx-status-reading-desktop.mjs','book','statusScreen'],
      statusBackup: ['./check-docx-status-reading-desktop.mjs','book','statusBackup'],
      statusNumbers: ['./check-docx-status-reading-desktop.mjs','labelled','statusNumbers'],
      statusSections: ['./check-docx-status-reading-desktop.mjs','sections','statusSections'],
      statusZoom: ['./check-docx-status-scale-desktop.mjs','book','statusZoom'],
      statusSlider: ['./check-docx-status-scale-desktop.mjs','book','statusSlider'],
      statusFit: ['./check-docx-status-scale-desktop.mjs','book','statusFit'],
      statusOrientation: ['./check-docx-status-scale-desktop.mjs','book','statusOrientation'],
      developer: ['./check-docx-developer-desktop.mjs','book','developer'],
      designer: ['./check-docx-developer-desktop.mjs','files','designer'],
      controlNoGroup: ['./check-docx-control-links-desktop.mjs','book','checkNoGroup'],
      controlGroup: ['./check-docx-control-links-desktop.mjs','files','checkGroup'],
      controlUngroup: ['./check-docx-control-links-desktop.mjs','existing','checkUngroup'],
      controlFormat: ['./check-docx-control-links-desktop.mjs','lockFiles','formatControl'],
      controlDigest: ['./check-docx-binding-checksum-desktop.mjs','files','checkBindingChecksum'],
      controlCreated: ['./check-docx-control-links-desktop.mjs','files','checkCreated'],
      controlLinked: ['./check-docx-control-links-desktop.mjs','files','checkLinked'],
      controlProperties: ['./check-docx-control-links-desktop.mjs','files','checkControlProperties'],
      commandHosts: ['./check-docx-command-hosts-desktop.mjs','files','checkDrawingHosts'],
      linksProof: ['./check-docx-print-text-links-desktop.mjs','files','checkTextLinks'],
      pointMap: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointLabel: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointExplode: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointNegative: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointMarker: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointFill: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointDisplay: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      pointNumeric: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      ...docxScenarioOnly&&Object.fromEntries(['Mixed','Plain','Auto','Transpose','TextTab','TextComma','TextParagraph'].map(key=>['ribbonGrid'+key,
        ['./check-docx-grid-ribbon.mjs','ribbonFixtures','gridRibbon']])),
      ...docxScenarioOnly&&Object.fromEntries(utilityMenus.map(name=>[name,
        ['./check-docx-menu-utilities-desktop.mjs', ['nativeToolSpell','nativeToolLanguage'].includes(name)?'reviewProofing':
          name==='nativeToolCompare'?'pair':name==='nativeToolTrack'?'changes':'book','checkNativeTool']])),
      ...docxScenarioOnly&&Object.fromEntries(fileMenus.map(name=>[name,
        ['./check-docx-menu-files-desktop.mjs',name==='nativeFileSetup'?'mixed':'book','checkNativeFile']])),
      ...docxScenarioOnly&&Object.fromEntries(editMenus.map(name=>[name,
        ['./check-docx-menu-edit-desktop.mjs','book','checkNativeEdit']])),
      ...docxScenarioOnly&&Object.fromEntries(viewMenus.map(name=>[name,
        ['./check-docx-menu-views-desktop.mjs',name==='nativeViewNoNote'?'mixed':name==='nativeViewFlow'?'webObjects':name==='nativeViewReview'||name==='nativeViewMarkup'?'changes':'book','checkNativeViews']])),
      ...docxScenarioOnly&&Object.fromEntries(textMenus.map(name=>[name,
        ['./check-docx-paragraph-ribbon-desktop.mjs','book','checkNativeParagraphs']])),
      ...docxScenarioOnly&&Object.fromEntries(tableMenus.map(name=>[name,
        ['./check-docx-menu-table-desktop.mjs','ribbonFixtures','checkNativeTable']])),
      ...docxScenarioOnly&&Object.fromEntries(docxMenus.insertMenus.map(name=>[name,
        ['./check-docx-menu-insert-desktop.mjs','book','checkNativeInsert']])),
      ...docxScenarioOnly&&Object.fromEntries(pageMenus.map(name=>[name,
        ['./check-docx-menu-pages-desktop.mjs','book','checkNativePages']])),
      pointAxis: ['./check-docx-chart-points-desktop.mjs','files','checkChartPoints'],
      chartAxisRepair: ['./check-docx-chart-axes-desktop.mjs','chartFixtures','repairAxis'],
      localFonts: ['./check-docx-local-fonts-desktop.mjs','handbook','localFonts'],
      localFontTip: ['./check-docx-local-fonts-desktop.mjs','handbook','localFontTip'],
      longFontName: ['./check-docx-local-fonts-desktop.mjs','handbook','longFontName'],
      fontPicker: ['./check-docx-font-picker-desktop.mjs','book','picker'],
      fontMissing: ['./check-docx-font-picker-desktop.mjs','book','missing'],
      fontFamilyFaces: ['./check-docx-font-picker-desktop.mjs','book','faces'],
      throughMenu: ['./check-docx-anchor-flow-desktop.mjs','notchFixtures','checkThroughMenu'],
      anchorWrapFlow: ['./check-docx-anchor-flow-desktop.mjs','wrapFixtures','checkWrapFlow'],
      anchorMirrorFlow: ['./check-docx-anchor-flow-desktop.mjs','mirrorFixtures','checkMirrorFlow'],
      paragraphDraft: ['./check-docx-paragraph-dialog-desktop.mjs','fixtures','draft'],
      paragraphIndents: ['./check-docx-paragraph-dialog-desktop.mjs','fixtures','indents'],
      paragraphSpacing: ['./check-docx-paragraph-dialog-desktop.mjs','fixtures','spacing'],
      tableSurface: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkSurface'],
      tableSurfaceSelection: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkSelection'],
      tableSurfaceSplit: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkSplit'],
      tableSurfaceInsert: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkInsert'],
      tableSurfaceDelete: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkDelete'],
      tableSurfaceProperties: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkProperties'],
      tableSurfaceClip: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkClip'],
      ribbonComments: ['./check-docx-review-ribbon-desktop.mjs','commentFixtures','checkRibbonComments'],
      ribbonResolve: ['./check-docx-review-ribbon-desktop.mjs','resolveFixtures','checkRibbonResolve'],
      ribbonBatch: ['./check-docx-review-ribbon-desktop.mjs','batchFixtures','checkRibbonBatch'],
      ribbonTracking: ['./check-docx-review-ribbon-desktop.mjs','trackingFixtures','checkRibbonTracking'],
      ribbonDisplay: ['./check-docx-review-ribbon-desktop.mjs','displayFixtures','checkRibbonDisplay'],
      ribbonReject: ['./check-docx-review-ribbon-desktop.mjs','resolveFixtures','checkRibbonReject'],
      fontCheckDraft: ['./check-docx-font-drafts-desktop.mjs','book','checkDraft'],
      fontCheckScript: ['./check-docx-font-drafts-desktop.mjs','book','checkScript'],
      fontCheckColor: ['./check-docx-font-drafts-desktop.mjs','book','checkColor'],
      fontCheckDefault: ['./check-docx-font-drafts-desktop.mjs','book','checkDefault'],
      fontCheckEffects: ['./check-docx-font-drafts-desktop.mjs','book','checkEffects'],
      fontCheckBaseline: ['./check-docx-font-drafts-desktop.mjs','book','checkBaseline'],
      fontCheckSize: ['./check-docx-font-drafts-desktop.mjs','book','checkSize'],
      fontCheckSizeMenu: ['./check-docx-font-drafts-desktop.mjs','book','checkSizeMenu'],
      fontCheckBidi: ['./check-docx-font-drafts-desktop.mjs','book','checkBidi'],
      fontCheckFace: ['./check-docx-font-drafts-desktop.mjs','book','checkFace'],
      fontCheckCase: ['./check-docx-font-drafts-desktop.mjs','book','checkCase'],
      ribbonBatchReject: ['./check-docx-review-ribbon-desktop.mjs','batchFixtures','checkRibbonBatchReject'],
      ribbonCommentAdd: ['./check-docx-review-ribbon-desktop.mjs','addCommentFixtures','checkRibbonCommentAdd'],
      paragraphGrid: ['./check-docx-paragraph-dialog-desktop.mjs','fixtures','grid'],
      paragraphBaseline: ['./check-docx-paragraph-dialog-desktop.mjs','fixtures','baseline'],
      tableSurfaceBands: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkBands'],
      tableSurfaceShift: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkShift'],
      tableSurfaceGeometry: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkGeometry'],
      paragraphDirection: ['./check-docx-paragraph-dialog-desktop.mjs','fixtures','direction'],
      reviewDefaults: ['./check-docx-review-ribbon-desktop.mjs','reviewDefaults','checkReviewDefaults'],
      reviewMarkup: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewMarkup'],
      reviewCommentFilter: ['./check-docx-review-ribbon-desktop.mjs','reviewComments','checkReviewCommentFilter'],
      reviewOptions: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewOptions'],
      reviewDates: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewDates'],
      reviewAcceptCurrent: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewAcceptCurrent'],
      reviewAcceptFormats: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewAcceptFormats'],
      reviewAcceptVisible: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewAcceptVisible'],
      reviewAcceptAll: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewAcceptAll'],
      reviewRejectCurrent: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewRejectCurrent'],
      reviewRejectFormats: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewRejectFormats'],
      reviewRejectVisible: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewRejectVisible'],
      reviewRejectAll: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewRejectAll'],
      reviewLanguage: ['./check-docx-review-ribbon-desktop.mjs','reviewProofing','checkReviewLanguage'],
      reviewSpelling: ['./check-docx-review-ribbon-desktop.mjs','reviewProofing','checkReviewSpelling'],
      reviewBatchLayout: ['./check-docx-review-ribbon-desktop.mjs','batchFixtures','checkBatchLayout'],
      reviewCorrection: ['./check-docx-review-targets-desktop.mjs','proofing','checkCorrection'],
      ownedSettings: ['./check-docx-settings-owners-desktop.mjs','sample','checkSettingOwners'],
      markBook: ['./check-docx-mark-final-desktop.mjs','handbook','checkHandbook'],
      markReview: ['./check-docx-mark-final-desktop.mjs','reviewed','checkReview'],
      reviewFinalize: ['./check-docx-review-targets-desktop.mjs','finalDoc','checkFinalize'],
      reviewInk: ['./check-docx-review-targets-desktop.mjs','ink','checkInk'],
      reviewInkPages: ['./check-docx-review-targets-desktop.mjs','ink','checkInkPages'],
      reviewPaneLayout: ['./check-docx-review-ribbon-desktop.mjs','reviewChanges','checkReviewPaneLayout'],
      ribbonFilters: ['./check-docx-review-ribbon-desktop.mjs','displayFixtures','checkRibbonFilters'],
      fontCheckHidden: ['./check-docx-font-drafts-desktop.mjs','book','checkHidden'],
      fontCheckMark: ['./check-docx-font-drafts-desktop.mjs','book','checkMark'],
      tableSurfaceAlign: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkAlignment'],
      tableSurfaceQuick: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkQuick'],
      ribbonProtect: ['./check-docx-review-ribbon-desktop.mjs','protectFixtures','checkRibbonProtect'],
      paragraphShading: ['./check-docx-paragraph-borders-desktop.mjs','fixtures','shading'],
      paragraphEdges: ['./check-docx-paragraph-borders-desktop.mjs','fixtures','edges'],
      paragraphShared: ['./check-docx-paragraph-borders-desktop.mjs','fixtures','shared'],
      paragraphBorderDialog: ['./check-docx-paragraph-borders-desktop.mjs','fixtures','dialog'],
      fontCheckParagraphMarks: ['./check-docx-font-drafts-desktop.mjs','book','checkParagraphMarks'],
      fontCheckTheme: ['./check-docx-font-drafts-desktop.mjs','book','checkTheme'],
      ribbonNavigation: ['./check-docx-review-ribbon-desktop.mjs','batchFixtures','checkRibbonNavigation'],
      ribbonMoves: ['./check-docx-review-ribbon-desktop.mjs','batchFixtures','checkRibbonMoves'],
      tableSurfaceRowCopy: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkRowCopy'],
      fontCheckUnderline: ['./check-docx-font-drafts-desktop.mjs','book','checkUnderline'],
      fontCheckStrike: ['./check-docx-font-drafts-desktop.mjs','book','checkStrike'],
      fontCheckPosition: ['./check-docx-font-drafts-desktop.mjs','book','checkPosition'],
      fontCheckLineColor: ['./check-docx-font-drafts-desktop.mjs','book','checkLineColor'],
      fontCheckMarker: ['./check-docx-font-drafts-desktop.mjs','book','checkMarker'],
      fontCheckInk: ['./check-docx-font-drafts-desktop.mjs','book','checkInk'],
      ribbonCommentSteps: ['./check-docx-review-ribbon-desktop.mjs','threadFixtures','checkRibbonCommentSteps'],
      tableMiniSize: ['./check-docx-table-mini-desktop.mjs','surfaceFiles','miniSize'],
      tableMiniPaint: ['./check-docx-table-mini-desktop.mjs','surfaceFiles','miniPaint'],
      tableMiniEdges: ['./check-docx-table-mini-desktop.mjs','surfaceFiles','miniEdges'],
      tableMiniSpace: ['./check-docx-table-mini-desktop.mjs','surfaceFiles','miniSpace'],
      tableMiniRich: ['./check-docx-table-mini-desktop.mjs','surfaceFiles','miniRich'],
      ribbonCellBox: ['./check-docx-grid-tools-desktop.mjs','surfaceFiles','ribbonCellBox'],
      tableOptionWrap: ['./check-docx-table-options-desktop.mjs','optionFiles','tableOptionWrap'],
      tableOptionBorder: ['./check-docx-table-options-desktop.mjs','optionFiles','tableOptionBorder'],
      tableOptionMargins: ['./check-docx-table-options-desktop.mjs','optionFiles','tableOptionMargins'],
      popupFit: ['./check-docx-table-popup-desktop.mjs','surfaceFiles','popupFit'],
      popupSplit: ['./check-docx-table-popup-desktop.mjs','surfaceFiles','popupSplit'],
      popupAlt: ['./check-docx-table-popup-desktop.mjs','surfaceFiles','popupAlt'],
      popupHandle: ['./check-docx-table-popup-desktop.mjs','surfaceFiles','popupHandle'],
      popupDirection: ['./check-docx-table-popup-desktop.mjs','surfaceFiles','popupDirection'],
      popupList: ['./check-docx-table-popup-desktop.mjs','surfaceFiles','popupList'],
      popupStyle: ['./check-docx-table-popup-desktop.mjs','surfaceFiles','popupStyle'],
      tableSurfaceAuto: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkAuto'],
      tableSurfaceDistribute: ['./check-docx-table-surface-desktop.mjs','surfaceFiles','checkDistribute'],
      ribbonCommentPane: ['./check-docx-review-ribbon-desktop.mjs','threadFixtures','checkRibbonCommentPane'],
      tableRibbonContext: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkContext'],
      tableRibbonRows: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkRows'],
      tableRibbonColumns: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkColumns'],
      tableRibbonRemove: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkRemove'],
      tableRibbonMerge: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkMerge'],
      tableRibbonHeaders: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkHeaders'],
      tableRibbonFlow: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkFlow'],
      tableRibbonSizes: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkSizes'],
      tableRibbonProperties: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkProperties'],
      tableRibbonAlign: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkAlign'],
      tableRibbonPen: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkPen'],
      tableRibbonFit: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkFit'],
      tableRibbonStyleBorder: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkStyleBorder'],
      tsBorders: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsBorders'],
      tsShared: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsShared'],
      tsFill: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsFill'],
      tsContext: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsContext'],
      tsStyle: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsStyle'],
      tsRows: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsRows'],
      tsColumns: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsColumns'],
      tsCatalog: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsCatalog'],
      tsPen: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsPen'],
      tsPrint: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsPrint'],
      ribbonToc: ['./check-docx-reference-ribbon-desktop.mjs','tocFixtures','checkRibbonToc'],
      ribbonLevels: ['./check-docx-reference-ribbon-desktop.mjs','levelFixtures','checkRibbonLevels'],
      ribbonRefresh: ['./check-docx-reference-ribbon-desktop.mjs','tocFixtures','checkRibbonRefresh'],
      ribbonFootnotes: ['./check-docx-reference-ribbon-desktop.mjs','footFixtures','checkRibbonFootnotes'],
      ribbonEndnotes: ['./check-docx-reference-ribbon-desktop.mjs','endFixtures','checkRibbonEndnotes'],
      ribbonNoteOptions: ['./check-docx-reference-ribbon-desktop.mjs','noteFixtures','checkRibbonNoteOptions'],
      captionOrder: ['./check-docx-reference-ribbon-desktop.mjs','chapterFixtures','checkCaptionOrder'],
      chapterCaption: ['./check-docx-reference-ribbon-desktop.mjs','chapterFixtures','checkChapterCaption'],
      ribbonCaption: ['./check-docx-reference-ribbon-desktop.mjs','captionFixtures','checkRibbonCaption'],
      ribbonXref: ['./check-docx-reference-ribbon-desktop.mjs','xrefFixtures','checkRibbonXref'],
      tableRibbonWide: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkWide'],
      miniCopy: ['./check-docx-mini-ribbon-desktop.mjs','book','checkCopy'],
      miniPaste: ['./check-docx-mini-ribbon-desktop.mjs','book','checkPaste'],
      miniOptions: ['./check-docx-mini-ribbon-desktop.mjs','book','checkOptions'],
      miniFamily: ['./check-docx-mini-ribbon-desktop.mjs','book','checkFamily'],
      miniSize: ['./check-docx-mini-ribbon-desktop.mjs','book','checkSize'],
      miniGrow: ['./check-docx-mini-ribbon-desktop.mjs','book','checkGrow'],
      miniShrink: ['./check-docx-mini-ribbon-desktop.mjs','book','checkShrink'],
      miniCut: ['./check-docx-mini-ribbon-desktop.mjs','book','checkCut'],
      miniBrush: ['./check-docx-mini-ribbon-desktop.mjs','book','checkBrush'],
      miniBold: ['./check-docx-mini-ribbon-desktop.mjs','book','checkBold'],
      miniItalic: ['./check-docx-mini-ribbon-desktop.mjs','book','checkItalic'],
      miniUnderline: ['./check-docx-mini-ribbon-desktop.mjs','book','checkUnderline'],
      miniMark: ['./check-docx-mini-ribbon-desktop.mjs','book','checkMark'],
      miniMarkOptions: ['./check-docx-mini-ribbon-desktop.mjs','book','checkMarkOptions'],
      miniColor: ['./check-docx-mini-ribbon-desktop.mjs','book','checkColor'],
      miniColorOptions: ['./check-docx-mini-ribbon-desktop.mjs','book','checkColorOptions'],
      miniSpacing: ['./check-docx-mini-ribbon-desktop.mjs','book','checkSpacing'],
      miniAlign: ['./check-docx-mini-ribbon-desktop.mjs','book','checkAlign'],
      miniPlain: ['./check-docx-mini-ribbon-desktop.mjs','book','checkPlain'],
      miniSpecial: ['./check-docx-mini-ribbon-desktop.mjs','book','checkSpecial'],
      miniContextBrush: ['./check-docx-mini-ribbon-desktop.mjs','book','checkContextBrush'],
      miniContextComment: ['./check-docx-mini-ribbon-desktop.mjs','book','checkContextComment'],
      miniContextFont: ['./check-docx-mini-ribbon-desktop.mjs','book','checkContextFont'],
      miniContextParagraph: ['./check-docx-mini-ribbon-desktop.mjs','book','checkContextParagraph'],
      miniContextLink: ['./check-docx-mini-ribbon-desktop.mjs','book','checkContextLink'],
      ribbonNoteRules: ['./check-docx-reference-ribbon-desktop.mjs','ruleFixtures','checkRibbonNoteRules'],
      ribbonNoteMarks: ['./check-docx-reference-ribbon-desktop.mjs','endFixtures','checkRibbonNoteMarks'],
      ribbonFigures: ['./check-docx-reference-ribbon-desktop.mjs','endFixtures','checkRibbonFigures'],
      ribbonAppearance: ['./check-docx-reference-ribbon-desktop.mjs','levelFixtures','checkRibbonAppearance'],
      tableRibbonTransform: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkTransform'],
      tableRibbonShift: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkShift'],
      tableRibbonMeta: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkMeta'],
      tableRibbonSort: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkSort'],
      tableRibbonFormula: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkFormula'],
      tableRibbonDirection: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkDirection'],
      tableRibbonStyles: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkStyles'],
      tableRibbonFloating: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkFloating'],
      miniSource: ['./check-docx-mini-ribbon-desktop.mjs','book','checkSource'],
      miniDestination: ['./check-docx-mini-ribbon-desktop.mjs','book','checkDestination'],
      miniPlainMenu: ['./check-docx-mini-ribbon-desktop.mjs','book','checkPlainMenu'],
      miniPlainShortcut: ['./check-docx-mini-ribbon-desktop.mjs','book','checkPlainShortcut'],
      miniDefaults: ['./check-docx-mini-ribbon-desktop.mjs','book','checkDefaults'],
      tableRibbonLayout: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkLayout'],
      tableRibbonRowProps: ['./check-docx-table-ribbon-desktop.mjs','ribbonFixtures','checkRowProps'],
      tsWeight: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsWeight'],
      tsCompound: ['./check-docx-table-style-ribbon-desktop.mjs','fixtures','tsCompound'],
      miniRich: ['./check-docx-mini-ribbon-desktop.mjs','book','checkRich'],
      miniPersistent: ['./check-docx-mini-ribbon-desktop.mjs','book','checkPersistent'],
      closeDiscard: ['./check-docx-close-prompt-desktop.mjs','fixtures','checkDiscard'],
      closeKeys: ['./check-docx-close-prompt-desktop.mjs','fixtures','checkKeys'],
      closeBlock: ['./check-docx-close-prompt-desktop.mjs','fixtures','checkBlock'],
      tabCloseSingle: ['./check-docx-tab-close-desktop.mjs','fixtures','checkSingle'],
      tabCloseOther: ['./check-docx-tab-close-desktop.mjs','fixtures','checkOther'],
      tabCloseAll: ['./check-docx-tab-close-desktop.mjs','fixtures','checkAll'],
      wordTabSave: ['./check-docx-tab-ribbon-desktop.mjs','fixtures','checkSave'],
      wordTabProperties: ['./check-docx-tab-ribbon-desktop.mjs','fixtures','checkProperties'],
      wordTabHistory: ['./check-docx-tab-ribbon-desktop.mjs','fixtures','checkHistory'],
      wordTabImages: ['./check-docx-tab-ribbon-desktop.mjs','fixtures','checkImages'],
      wordTabLocation: ['./check-docx-tab-ribbon-desktop.mjs','fixtures','checkLocation'],
      wordTabAccess: ['./check-docx-tab-ribbon-desktop.mjs','fixtures','checkAccess'],
      wordDefaultTemplate: ['./check-docx-default-template-desktop.mjs','fixtures','check'],
      galleryGlyphs: ['./check-docx-gallery-states-desktop.mjs','book','glyphs'],
      speechAccess: ['./check-docx-speech-access-desktop.mjs','files','speechAccess'],
      galleryStates: ['./check-docx-gallery-states-desktop.mjs','stateFiles','states'],
      galleryStyles: ['./check-docx-gallery-states-desktop.mjs','book','styles'],
      galleryHints: ['./check-docx-gallery-states-desktop.mjs','hintFiles','hints'],
      layoutEditions: ['./check-docx-grid-breaks-desktop.mjs','kinsokuFiles','layoutEditions'],
      gridBreaks: ['./check-docx-grid-breaks-desktop.mjs','kinsokuFiles','gridBreaks'],
      gridSettings: ['./check-docx-grid-settings-desktop.mjs','gridFiles','gridSettings'],
      panelHandoff: ['./check-docx-keyboard-units-desktop.mjs','handoffFiles','handoff'],
      nativeViewTone: ['./check-docx-preferences-desktop.mjs','book','nativeViewTone'],
      nativeFilePreferences: ['./check-docx-preferences-desktop.mjs','book','nativeFilePreferences'],
      contextBackground: ['./check-docx-context-background-desktop.mjs','book','contextBackground'],
      wordPreferences: ['./check-docx-preferences-desktop.mjs','book','wordPreferences'],
      keyboardMenus: ['./check-docx-keyboard-units-desktop.mjs','book','keyboard'],
      marginUnits: ['./check-docx-keyboard-units-desktop.mjs','mixed','units'],
      gridUnits: ['./check-docx-grid-spacing-desktop.mjs','gridFiles','units'],
      gridUnitsTable: ['./check-docx-grid-spacing-desktop.mjs','gridFiles','unitsTable'],
      manuscript: ['./check-docx-grid-cells-desktop.mjs','book','manuscript'],
      envelope3: ['./check-docx-envelope-desktop.mjs','book','three'],
      envelope56: ['./check-docx-envelope-desktop.mjs','book','fiveSix'],
      envelope7: ['./check-docx-envelope-desktop.mjs','book','seven'],
      envelope9: ['./check-docx-envelope-desktop.mjs','book','nine'],
      textBoxGallery: ['./check-docx-insert-gallery-desktop.mjs','book','boxes'],
      iconGallery: ['./check-docx-insert-gallery-desktop.mjs','book','icons'],
      recommendedParagraph: ['./check-docx-recommended-desktop.mjs','book','paragraph'],
      recommendedWatermark: ['./check-docx-recommended-desktop.mjs','book','watermark'],
      recommendedToc: ['./check-docx-recommended-desktop.mjs','book','contents'],
      recommendedMiddle: ['./check-docx-recommended-desktop.mjs','book','contentsMiddle'],
      stylePriority: ['./check-docx-priority-desktop.mjs','named','priority'],
      stylePriorityDigit: ['./check-docx-priority-desktop.mjs','named','digit'],
      stylePriorityOrder: ['./check-docx-priority-desktop.mjs','vendor','fixOrder'],
      imagePages: ['./check-docx-export-images-desktop.mjs','book','checkImagePages'],
      imageReview: ['./check-docx-export-images-desktop.mjs','review','checkImageReview'],
      wordTabSaveAs: ['./check-docx-tab-ribbon-desktop.mjs','fixtures','checkSaveAs'],
      tabClosePin: ['./check-docx-tab-close-desktop.mjs','fixtures','checkPin'],
      tabCloseRight: ['./check-docx-tab-close-desktop.mjs','fixtures','checkRight'],
      rbBlankPortrait: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbBlankPortrait'],
      rbBlankLandscape: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbBlankLandscape'],
      rbPage: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbPage'],
      rbColumn: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbColumn'],
      rbLine: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbLine'],
      rbNext: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbNext'],
      rbContinuous: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbContinuous'],
      rbOdd: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbOdd'],
      rbEven: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbEven'],
      rbNative: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbNative'],
      rbNormal: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbNormal'],
      rbNormalEnd: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbNormalEnd'],
      rbMixedWide: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbMixedWide'],
      rbMixedTall: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbMixedTall'],
      rbParity: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbParity'],
      coverLattice: ['./check-docx-built-in-covers-desktop.mjs','book','coverLattice'],
      coverChecks: ['./check-docx-built-in-covers-desktop.mjs','book','coverChecks'],
      coverSunrise: ['./check-docx-built-in-covers-desktop.mjs','book','coverSunrise'],
      coverBlocks: ['./check-docx-built-in-covers-desktop.mjs','book','coverBlocks'],
      coverStandard: ['./check-docx-built-in-covers-desktop.mjs','book','coverStandard'],
      coverMinimal: ['./check-docx-built-in-covers-desktop.mjs','headers','coverMinimal'],
      coverMonochrome: ['./check-docx-built-in-covers-desktop.mjs','book','coverMonochrome'],
      coverNote: ['./check-docx-built-in-covers-desktop.mjs','book','coverNote'],
      rbCover: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbCover'],
      tableGridInput: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkInput'],
      tableGridKeys: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkKeys'],
      tableGridDrag: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkDrag'],
      tableGridMerge: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkMerge'],
      tableGridClear: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkClear'],
      tableGridProtected: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkProtected'],
      tableGridScroll: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkScroll'],
      tableGridRepeat: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkRepeat'],
      tableGridSplit: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkSplit'],
      tableGridBands: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkBands'],
      tableGridMany: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkMany'],
      tableGridNested: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkNested'],
      tableGridSparse: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkSparse'],
      tableGridSole: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkSole'],
      tableGridMove: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkMove'],
      tableGridPlus: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkPlus'],
      tableGridResize: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkResize'],
      tableGridMinimum: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkMinimum'],
      tableGridPaint: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkPaint'],
      tableGridFormat: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkFormat'],
      tableGridContext: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkContext'],
      tableGridTall: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkTall'],
      tableGridCopy: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkCopy'],
      tableGridFloat: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkFloat'],
      tableGridRuler: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkRuler'],
      numberHeader: ['./check-docx-story-presets-desktop.mjs','book','numberHeader'],
      numberFooter: ['./check-docx-story-presets-desktop.mjs','book','numberFooter'],
      numberMirror: ['./check-docx-story-presets-desktop.mjs','book','numberMirror'],
      facingNumbers: ['./check-docx-story-presets-desktop.mjs','facing','facingNumbers'],
      numberOptions: ['./check-docx-story-presets-desktop.mjs','book','numberOptions'],
      storyItems: ['./check-docx-story-presets-desktop.mjs','both','storyItems'],
      storyLinkOptions: ['./check-docx-story-presets-desktop.mjs','both','storyLinkOptions'],
      storyDeleteOptions: ['./check-docx-story-presets-desktop.mjs','both','storyDeleteOptions'],
      storyAutoText: ['./check-docx-story-presets-desktop.mjs','both','storyAutoText'],
      storyRuleOptions: ['./check-docx-story-presets-desktop.mjs','both','storyRuleOptions'],
      storyRuleTidal: ['./check-docx-story-presets-desktop.mjs','tidal','storyRuleTidal'],
      storyPhoto: ['./check-docx-story-presets-desktop.mjs','photoFixtures','storyPhoto'],
      storyPageTab: ['./check-docx-story-presets-desktop.mjs','mixed','storyPageTab'],
      storyPageTarget: ['./check-docx-story-presets-desktop.mjs','tidal','storyPageTarget'],
      wordQuickMenu: ['./check-docx-quick-access-desktop.mjs','book','checkMenu'],
      wordQuickNames: ['./check-docx-quick-access-desktop.mjs','book','checkNames'],
      wordQuickAuto: ['./check-docx-quick-access-desktop.mjs','book','checkAuto'],
      wordQuickCenter: ['./check-docx-quick-access-desktop.mjs','book','checkCenter'],
      wordQuickHistory: ['./check-docx-quick-access-desktop.mjs','book','checkHistory'],
      wordQuickSave: ['./check-docx-quick-access-desktop.mjs','book','checkSave'],
      wordQuickPrint: ['./check-docx-quick-access-desktop.mjs','book','checkPrint'],
      wordQuickPreview: ['./check-docx-quick-access-desktop.mjs','book','checkPreview'],
      wordQuickPdf: ['./check-docx-quick-access-desktop.mjs','book','checkPdf'],
      wordQuickDirect: ['./check-docx-quick-access-desktop.mjs','book','checkDirect'],
      wordQuickLayout: ['./check-docx-quick-access-desktop.mjs','book','checkLayout'],
      wordQuickOpen: ['./check-docx-quick-access-desktop.mjs','book','checkOpen'],
      wordQuickNew: ['./check-docx-quick-access-desktop.mjs','book','checkNew'],
      wordQuickFilePrint: ['./check-docx-quick-access-desktop.mjs','book','checkFilePrint'],
      wordQuickFilePreview: ['./check-docx-quick-access-desktop.mjs','book','checkFilePreview'],
      wordQuickFileSave: ['./check-docx-quick-access-desktop.mjs','book','checkFileSave'],
      rbLayoutSplit: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbLayoutSplit'],
      wordQuickFileNew: ['./check-docx-quick-access-desktop.mjs','book','checkFileNew'],
      wordQuickPlus: ['./check-docx-quick-access-desktop.mjs','book','checkPlus'],
      storyFields: ['./check-docx-story-presets-desktop.mjs','both','storyFields'],
      tableGridDimensions: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkDimensions'],
      tableGridMergedPlus: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkMergedPlus'],
      wordQuickSaveAs: ['./check-docx-quick-access-desktop.mjs','book','checkSaveAs'],
      rbColumnEdges: ['./check-docx-ribbon-breaks-desktop.mjs','fixtures','rbColumnEdges'],
      tableGridPopover: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkPopover'],
      tableGridPaste: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkPaste'],
      tableGridScope: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkScope'],
      tableGridGuides: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkGuides'],
      tableGridScopeBlocked: ['./check-docx-table-grid-desktop.mjs','gridFixtures','checkScopeBlocked'],
      wordQuickTabs: ['./check-docx-quick-access-desktop.mjs','pair','checkTabs'],
      imagePaperSelect: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkSelect'],
      imagePaperCrop: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkCrop'],
      imagePaperCropPair: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkCropPair'],
      imagePaperCorner: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkCorner'],
      imagePaperHeight: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkHeight'],
      imagePaperWidth: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkWidth'],
      imagePaperRotate: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkRotate'],
      imagePaperReplace: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkReplace'],
      imagePaperChange: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkChange'],
      imagePaperWrap: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkWrap'],
      imagePaperSide: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkSide'],
      imagePaperColor: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkColor'],
      imagePaperContext: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkContext'],
      imagePaperInline: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkInline'],
      imagePaperQuick: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkQuick'],
      imagePaperDrop: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkDrop'],
      imagePaperPreview: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkPreview'],
      imagePaperStyle: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkStyle'],
      imagePaperAnchor: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkAnchor'],
      imagePaperLocked: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkLocked'],
      imagePaperBack: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkBack'],
      imagePaperRatio: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkRatio'],
      chapterOrder: ['./check-docx-view-ribbon-desktop.mjs','chapter','chapterOrder'],
      chapterHeading: ['./check-docx-view-ribbon-desktop.mjs','chapter','chapterHeading'],
      chapterJump: ['./check-docx-view-ribbon-desktop.mjs','nav','chapterJump'],
      chapterDisplay: ['./check-docx-view-ribbon-desktop.mjs','longBook','chapterDisplay'],
      chapterSection: ['./check-docx-view-ribbon-desktop.mjs','mixed','chapterSection'],
      continuousJoin: ['./check-docx-section-joins-desktop.mjs','mixed','continuousJoin'],
      parityJoin: ['./check-docx-section-joins-desktop.mjs','mixed','parityJoin'],
      chapterNumbers: ['./check-docx-chapter-numbers-desktop.mjs','mixed','chapterNumbers'],
      columnFrames: ['./check-docx-column-frames-desktop.mjs','floatFixtures','columnFrames'],
      columnTable: ['./check-docx-column-frames-desktop.mjs','book','columnTable'],
      columnSpan: ['./check-docx-column-frames-desktop.mjs','book','columnSpan'],
      turnSheets: ['./check-docx-page-navigation-desktop.mjs','labelled','turnSheets'],
      paperEdges: ['./check-docx-page-navigation-desktop.mjs','edges','paperEdges'],
      outlineDisplay: ['./check-docx-view-ribbon-desktop.mjs','book','outlineDisplay'],
      outlineLevels: ['./check-docx-view-ribbon-desktop.mjs','book','outlineLevels'],
      outlineMoves: ['./check-docx-view-ribbon-desktop.mjs','book','outlineMoves'],
      outlineToc: ['./check-docx-view-ribbon-desktop.mjs','book','outlineToc'],
      viewPaper: ['./check-docx-view-ribbon-desktop.mjs','mixed','viewPaper'],
      viewWidth: ['./check-docx-view-ribbon-desktop.mjs','mixed','viewWidth'],
      viewWriting: ['./check-docx-view-ribbon-desktop.mjs','longBook','viewWriting'],
      viewWeb: ['./check-docx-view-ribbon-desktop.mjs','webObjects','viewWeb'],
      viewSplit: ['./check-docx-view-ribbon-desktop.mjs','longBook','viewSplit'],
      viewRuler: ['./check-docx-view-ribbon-desktop.mjs','ruler','viewRuler'],
      viewZoom: ['./check-docx-view-ribbon-desktop.mjs','zoomObjects','viewZoom'],
      viewSingle: ['./check-docx-view-ribbon-desktop.mjs','facing','viewSingle'],
      viewNavigation: ['./check-docx-view-ribbon-desktop.mjs','nav','viewNavigation'],
      eqBlank: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqPlacement'],
      eqTexPair: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqPlacement'],
      eqTex: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqPlacement'],
      eqScience: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqPlacement'],
      eqPhysics: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqPlacement'],
      eqChemistry: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqPlacement'],
      eqRepair: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqPlacement'],
      nativeInsertEquation: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqPlacement'],
      nativeInsertTex: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqPlacement'],
      eqInsert: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqInsert'],
      eqDefault: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqDefault'],
      eqTwin: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqTwin'],
      eqBoundary: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqBoundary'],
      eqDelete: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqDelete'],
      eqContext: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqContext'],
      eqNested: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqNested'],
      eqConvert: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqConvert'],
      eqSymbols: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqSymbols'],
      eqGreek: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqGreek'],
      eqRecipes: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqRecipes'],
      eqFractions: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqFractions'],
      eqScripts: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqScripts'],
      eqRoots: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqRoots'],
      eqIntegral: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqIntegral'],
      eqContour: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqContour'],
      eqSums: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqSums'],
      eqProducts: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqProducts'],
      eqBrackets: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqBrackets'],
      eqFunctions: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqFunctions'],
      eqAccent: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqAccent'],
      eqLimits: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqLimits'],
      eqOperators: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqOperators'],
      eqMatrix: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqMatrix'],
      eqSparse: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqSparse'],
      eqFormats: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqFormats'],
      findRun: ['./check-docx-find-ribbon-desktop.mjs','book','findRun'],
      pasteListSource: ['./check-docx-list-paste-desktop.mjs','pair','pasteListSource'],
      pasteListDestination: ['./check-docx-list-paste-desktop.mjs','pair','pasteListDestination'],
      listFlow: ['./check-docx-list-flow-desktop.mjs','fixtures','listFlow'],
      listSectionReset: ['./check-docx-list-flow-desktop.mjs','fixtures','listSectionReset'],
      saveClock: ['./check-docx-savedate-desktop.mjs','samples','saveClock'],
      saveClockLocked: ['./check-docx-savedate-desktop.mjs','samples','saveClockLocked'],
      listStandard: ['./check-docx-list-levels-desktop.mjs','fixtures','listStandard'],
      listExtensions: ['./check-docx-list-levels-desktop.mjs','fixtures','listExtensions'],
      permissionSpans: ["./check-docx-permission-spans-desktop.mjs","sources","checkPermissions"],
      findStories: ['./check-docx-find-ribbon-desktop.mjs','searchStory','findStories'],
      findReview: ['./check-docx-find-ribbon-desktop.mjs','searchReview','findReview'],
      findScope: ['./check-docx-find-ribbon-desktop.mjs','cedar','findScope'],
      findGuard: ['./check-docx-find-ribbon-desktop.mjs','guard','findGuard'],
      gotoPage: ['./check-docx-find-ribbon-desktop.mjs','book','gotoPage'],
      gotoSection: ['./check-docx-find-ribbon-desktop.mjs','sections','gotoSection'],
      gotoNote: ['./check-docx-find-ribbon-desktop.mjs','notes','gotoNote'],
      gotoMark: ['./check-docx-find-ribbon-desktop.mjs','marks','gotoMark'],
      gotoComment: ['./check-docx-find-ribbon-desktop.mjs','comments','gotoComment'],
      viewMarkup: ['./check-docx-view-ribbon-desktop.mjs','reviewSamples','viewMarkup'],
      viewCompare: ['./check-docx-view-ribbon-desktop.mjs','pair','viewCompare'],
      viewGrid: ['./check-docx-view-ribbon-desktop.mjs','gridSamples','viewGrid'],
      eqDrag: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqDrag'],
      viewTableGrid: ['./check-docx-view-ribbon-desktop.mjs','tableBook','viewTableGrid'],
      viewCopyMarks: ['./check-docx-view-ribbon-desktop.mjs','markSample','viewCopyMarks'],
      viewBoundaryMarks: ['./check-docx-view-ribbon-desktop.mjs','guideSample','viewBoundaryMarks'],
      viewPanes: ['./check-docx-view-ribbon-desktop.mjs','book','viewPanes'],
      viewTone: ['./check-docx-view-ribbon-desktop.mjs','themeBook','viewTone'],
      imagePaperDims: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkDims'],
      imagePaperFlip: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkFlip'],
      imagePaperMasks: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkMasks'],
      imagePaperInsert: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkInsert'],
      scopeSelect: ['./check-docx-find-ribbon-desktop.mjs','book','scopeSelect'],
      scopeFrame: ['./check-docx-find-ribbon-desktop.mjs','frames','scopeFrame'],
      scopeMatch: ['./check-docx-find-ribbon-desktop.mjs','book','scopeMatch'],
      scopePicture: ['./check-docx-find-ribbon-desktop.mjs','book','scopePicture'],
      scopeTable: ['./check-docx-find-ribbon-desktop.mjs','book','scopeTable'],
      scopePane: ['./check-docx-find-ribbon-desktop.mjs','book','scopePane'],
      imagePaperTransfer: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkTransfer'],
      flowPopup: ['./check-docx-paragraph-ribbon-desktop.mjs','asian','flowPopup'],
      flowSpaces: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowSpaces'],
      flowBreaks: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowBreaks'],
      flowIndent: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowIndent'],
      flowHang: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowHang'],
      flowClean: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowClean'],
      flowDelete: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowDelete'],
      flowInsert: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowInsert'],
      flowSeparate: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowSeparate'],
      flowConvert: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowConvert'],
      flowExpand: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowExpand'],
      flowGroup: ['./check-docx-paragraph-ribbon-desktop.mjs','basin','flowGroup'],
      flowAlign: ['./check-docx-paragraph-ribbon-desktop.mjs','basin','flowAlign'],
      flowRotate: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowRotate'],
      flowWrap: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowWrap'],
      flowLayers: ['./check-docx-paragraph-ribbon-desktop.mjs','gantry','flowLayers'],
      eqNumber: ['./check-docx-equation-assistant-desktop.mjs','fixtures','eqNumber'],
      imagePaperMotion: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkMotion'],
      imagePaperCallout: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkCallout'],
      flowRemoveLines: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowRemoveLines'],
      flowTrim: ['./check-docx-paragraph-ribbon-desktop.mjs','book','flowTrim'],
      flowInline: ['./check-docx-paragraph-ribbon-desktop.mjs','inlineGroup','flowInline'],
      imagePaperOutline: ['./check-docx-picture-paper-desktop.mjs','outlineFiles','checkOutline'],
      flowChoose: ['./check-docx-paragraph-ribbon-desktop.mjs','basin','flowChoose'],
      flowSpin: ['./check-docx-paragraph-ribbon-desktop.mjs','basin','flowSpin'],
      flowStack: ['./check-docx-paragraph-ribbon-desktop.mjs','gantry','flowStack'],
      boxPaperCreate: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkCreate'],
      boxPaperLeft: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkLeft'],
      boxPaperRight: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkRight'],
      boxPaperWide: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkWide'],
      boxPaperTall: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkTall'],
      boxPaperSelect: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkSelect'],
      boxPaperFlow: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkFlow'],
      boxPaperNext: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkNext'],
      boxPaperMove: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkMove'],
      boxPaperTurn: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkTurn'],
      boxPaperLink: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkLink'],
      boxNumbered: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkBoxNumbered'],
      boxThree: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkBoxThree'],
      boxInsets: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkBoxInsets'],
      boxArt: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkBoxArt'],
      boxPaperVertical: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkVertical'],
      pwInitials: ['./check-docx-writing-layout-desktop.mjs','fixtures','pwInitials'],
      pwColumns: ['./check-docx-writing-layout-desktop.mjs','fixtures','pwColumns'],
      pwOdd: ['./check-docx-writing-layout-desktop.mjs','fixtures','pwOdd'],
      pwLines: ['./check-docx-writing-layout-desktop.mjs','fixtures','pwLines'],
      pwBorders: ['./check-docx-writing-layout-desktop.mjs','fixtures','pwBorders'],
      pwHints: ['./check-docx-writing-layout-desktop.mjs','fixtures','pwHints'],
      pwCover: ['./check-docx-writing-layout-desktop.mjs','fixtures','pwCover'],
      pwTheme: ['./check-docx-writing-layout-desktop.mjs','fixtures','pwTheme'],
      pwSymbols: ['./check-docx-writing-layout-desktop.mjs','fixtures','pwSymbols'],
      qtAdvance: ['./check-docx-field-engine-desktop.mjs','cases','qtAdvance'],
      qtCount: ['./check-docx-field-engine-desktop.mjs','cases','qtCount'],
      qsCheck: ['./check-docx-review-controls-desktop.mjs','boxFiles','qsCheck'],
      qsCombo: ['./check-docx-review-controls-desktop.mjs','boxFiles','qsCombo'],
      qsDrop: ['./check-docx-review-controls-desktop.mjs','dateFiles','qsDrop'],
      qsDate: ['./check-docx-review-controls-desktop.mjs','dateFiles','qsDate'],
      qsRepeat: ['./check-docx-review-controls-desktop.mjs','repeatFiles','qsRepeat'],
      mergeWorkbook: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergeWorkbook'],
      artTransform: ['./check-docx-art-gallery-desktop.mjs','book','artTransform'],
      insertParagraph: ['./check-docx-insert-paragraph-desktop.mjs','book','insertParagraph'],
      cornerMenu: ['./check-docx-corner-menu-desktop.mjs','files','cornerMenu'],
      dropThenBold: ['./check-docx-selection-tools-desktop.mjs','book','dropThenBold'],
      additiveUnderline: ['./check-docx-selection-tools-desktop.mjs','selectionFixtures','additiveUnderline'],
      outputQueue: ['./check-docx-document-output-desktop.mjs','files','outputQueue'],
      outputPages: ['./check-docx-document-output-desktop.mjs','files','outputPages'],
      outputRanges: ['./check-docx-document-output-desktop.mjs','files','outputRanges'],
      outputRetry: ['./check-docx-document-output-desktop.mjs','files','outputRetry'],
      outputCancel: ['./check-docx-document-output-desktop.mjs','files','outputCancel'],
      outputSections: ['./check-docx-document-output-desktop.mjs','files','outputSections'],
      outputTable: ['./check-docx-document-output-desktop.mjs','files','outputTable'],
      outputHeadings: ['./check-docx-document-output-desktop.mjs','files','outputHeadings'],
      outputSectionTitles: ['./check-docx-document-output-desktop.mjs','files','outputSectionTitles'],
      outputOrder: ['./check-docx-document-output-desktop.mjs','files','outputOrder'],
      outputMixed: ['./check-docx-document-output-desktop.mjs','files','outputMixed'],
      outputContents: ['./check-docx-document-output-desktop.mjs','files','outputContents'],
      outputAuto: ['./check-docx-document-output-desktop.mjs','files','outputAuto'],
      outputControls: ['./check-docx-document-output-desktop.mjs','files','outputControls'],
      nativeViewNoteRules: ['./check-docx-menu-views-desktop.mjs','noteRuleFiles','checkNativeViews'],
      themeIdentity: ['./check-docx-theme-identity-desktop.mjs','book','identity'],
      reviewBalloons: ['./check-docx-review-ribbon-desktop.mjs','reviewBalloons','checkReviewBalloons'],
      diagramExtensions: ['./check-docx-diagram-extensions-desktop.mjs','book','branches'],
      screenShapes: ['./check-docx-screen-capture-desktop.mjs','book','screenShapes'],
      screenDenied: ['./check-docx-screen-capture-desktop.mjs','book','screenDenied'],
      screenWords: ['./check-docx-screen-capture-desktop.mjs','book','screenWords'],
      imageText: ['./check-docx-image-text-desktop.mjs','book','imageText'],
      imageDocument: ['./check-docx-image-text-desktop.mjs','book','imageDocument'],
      localImageText: ['./check-docx-image-text-desktop.mjs','book','localImageText'],
      newImageText: ['./check-docx-image-text-desktop.mjs','book','newImageText'],
      pictureText: ['./check-docx-image-text-desktop.mjs','book','pictureText'],
      bookPdfImport: ['./check-docx-pdf-conversion-desktop.mjs','book','bookPdfImport'],
      localPdfImport: ['./check-docx-pdf-conversion-desktop.mjs','book','localPdfImport'],
      nativeWindowDock: ['./check-docx-workspace-windows-desktop.mjs','transfer','nativeDockWindow'],
      nativeWindowBottom: ['./check-docx-workspace-windows-desktop.mjs','transfer','nativeBottom'],
      nativeWindowTransfer: ['./check-docx-workspace-windows-desktop.mjs','transfer','nativeTransfer'],
      nativeWindowLayout: ['./check-docx-workspace-windows-desktop.mjs','transfer','nativeLayout'],
      nativeWindowCascade: ['./check-docx-workspace-windows-desktop.mjs','transfer','nativeCascade'],
      nativeWindowSame: ['./check-docx-workspace-windows-desktop.mjs','book','nativeSame'],
      wordMove: ['./check-docx-workspace-windows-desktop.mjs','transfer','move'],
      wordTile: ['./check-docx-workspace-windows-desktop.mjs','transfer','tile'],
      wordArrange: ['./check-docx-workspace-windows-desktop.mjs','pair','arrange'],
      wordCascade: ['./check-docx-workspace-windows-desktop.mjs','transfer','cascade'],
      tabContext: ['./check-docx-tab-close-desktop.mjs','fixtures','checkTabContext'],
      ribbonContext: ['./check-docx-corner-menu-desktop.mjs','book','ribbonContext'],
      nativeFileIdentity: ['./check-docx-tab-close-desktop.mjs','fixtures','checkNativeIdentity'],
      memberExtensions: ['./check-docx-member-extensions-desktop.mjs','book','remove'],
      chartTable: ['./check-docx-chart-table-desktop.mjs','book','table'],
      npPasswords: ['./check-docx-pdf-permissions-desktop.mjs','book','npPasswords'],
      npRights: ['./check-docx-pdf-permissions-desktop.mjs','book','npRights'],
      npMultiple: ['./check-docx-native-pdf-desktop.mjs','folderFixtures','npMultiple'],
      npFolders: ['./check-docx-native-pdf-desktop.mjs','folderFixtures','npFolders'],
      inkRecognition: ['./check-docx-ink-recognition-desktop.mjs','book','remove'],
      otherFormats: ['./check-docx-save-formats-desktop.mjs','fixtures','otherFormats'],
      webSplitEdit: ['./check-docx-view-ribbon-desktop.mjs','book','webSplitEdit'],
      verticalSplitEdit: ['./check-docx-view-ribbon-desktop.mjs','book','verticalSplitEdit'],
      chartAnnotations: ['./check-docx-chart-extensions-desktop.mjs','book','annotations'],
      fileCompression: ['./check-docx-document-compression-desktop.mjs','fixtures','fileCompression'],
      toolCompression: ['./check-docx-document-compression-desktop.mjs','fixtures','toolCompression'],
      nativeWindowHorizontal: ['./check-docx-view-ribbon-desktop.mjs','book','nativeWindowSplit'],
      nativeWindowVertical: ['./check-docx-view-ribbon-desktop.mjs','book','nativeWindowSplit'],
      nativeWindowCompare: ['./check-docx-view-ribbon-desktop.mjs','dualBook','nativeWindowCompare'],
      modelLocal: ['./check-docx-model-object-desktop.mjs','book','local'],
      modelPoster: ['./check-docx-model-object-desktop.mjs','book','missing'],
      thesis: ['./check-docx-thesis-desktop.mjs','book','thesis'],
      nativeFlowThesis: ['./check-docx-thesis-desktop.mjs','book','nativeFlowThesis'],
      legacyPreconditions: ['./check-docx-developer-desktop.mjs','book','legacyPreconditions'],
      macroLimits: ['./check-docx-package-limits-desktop.mjs','macroFiles','macroLimits'],
      signedLimits: ['./check-docx-package-limits-desktop.mjs','signedFiles','signedLimits'],
      mergeEnvelope: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergeEnvelope'],
      mergeDirectory: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergeDirectory'],
      mergeOutput: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergeOutput'],
      mergePrint: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergePrint'],
      mergeAlias: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergeAlias'],
      mergeGreeting: ['./check-docx-mail-merge-navigation-desktop.mjs','letter','mergeGreeting'],
      mergeShade: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergeShade'],
      mergeInsert: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergeInsert'],
      mergeSelect: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergeSelect'],
      mergeDisconnect: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergeDisconnect'],
      mergeNavigate: ['./check-docx-mail-merge-navigation-desktop.mjs','stations','mergeNavigate'],
      fillMerge: ['./check-docx-mail-merge-desktop.mjs','promptTemplates','checkFillMerge'],
      formAuthor: ['./check-docx-interactive-fields-desktop.mjs','interactiveFieldFixtures','checkFormAuthor'],
      formProtected: ['./check-docx-interactive-fields-desktop.mjs','interactiveFieldFixtures','checkFormProtected'],
      autoText: ['./check-docx-interactive-fields-desktop.mjs','interactiveFieldFixtures','checkAutoText'],
      autoTextList: ['./check-docx-interactive-fields-desktop.mjs','interactiveFieldFixtures','checkAutoTextList'],
      qsPrompt: ['./check-docx-review-controls-desktop.mjs','promptFiles','qsPrompt'],
      qrFormatCaret: ['./check-docx-input-command-desktop.mjs','fixtures','qrFormatCaret'],
      qrPictureCopy: ['./check-docx-picture-commands-desktop.mjs','copies','duplicate'],
      qrPictureOrder: ['./check-docx-picture-commands-desktop.mjs','layers','order'],
      qrPaperStandard: ['./check-docx-paper-catalog-desktop.mjs','book','standard'],
      qrPaperFormats: ['./check-docx-paper-catalog-desktop.mjs','book','formats'],
      qrPaperSmall: ['./check-docx-paper-catalog-desktop.mjs','book','small'],
      qrPaperNormal: ['./check-docx-paper-catalog-desktop.mjs','book','normal'],
      qrPaperWide: ['./check-docx-paper-catalog-desktop.mjs','book','wide'],
      qrPaperFloatMargins: ['./check-docx-paper-catalog-desktop.mjs','floats','floatMargins'],
      qrPaperCustom: ['./check-docx-paper-catalog-desktop.mjs','book','custom'],
      qrPaperTurns: ['./check-docx-paper-catalog-desktop.mjs','book','turns'],
      qrPaperSections: ['./check-docx-paper-catalog-desktop.mjs','mixed','sections'],
      qrColumnsTwo: ['./check-docx-paper-catalog-desktop.mjs','book','two'],
      qrColumnsChosen: ['./check-docx-paper-catalog-desktop.mjs','book','chosen'],
      qrColumnsThree: ['./check-docx-paper-catalog-desktop.mjs','report','three'],
      qrTocManualPage: ['./check-docx-contents-gallery-desktop.mjs','book','manualPage'],
      qrTocManualInline: ['./check-docx-contents-gallery-desktop.mjs','book','manualInline'],
      qrTocOnePage: ['./check-docx-contents-gallery-desktop.mjs','book','onePage'],
      qrTocTwoPage: ['./check-docx-contents-gallery-desktop.mjs','book','twoPage'],
      qrTocThreePage: ['./check-docx-contents-gallery-desktop.mjs','book','threePage'],
      qrTocOneInline: ['./check-docx-contents-gallery-desktop.mjs','book','oneInline'],
      qrTocTwoInline: ['./check-docx-contents-gallery-desktop.mjs','book','twoInline'],
      qrTocThreeInline: ['./check-docx-contents-gallery-desktop.mjs','book','threeInline'],
      qrTocRemovePage: ['./check-docx-contents-gallery-desktop.mjs','book','removePage'],
      qrTocRemoveInline: ['./check-docx-contents-gallery-desktop.mjs','book','removeInline'],
      qrTocCustomPage: ['./check-docx-contents-gallery-desktop.mjs','book','customPage'],
      qrTocCustomInline: ['./check-docx-contents-gallery-desktop.mjs','book','customInline'],
      qrTocFourth: ['./check-docx-contents-gallery-desktop.mjs','book','fourth'],
      qrTocFifth: ['./check-docx-contents-gallery-desktop.mjs','book','fifth'],
      qrTocSixth: ['./check-docx-contents-gallery-desktop.mjs','book','sixth'],
      qrTocSeventh: ['./check-docx-contents-gallery-desktop.mjs','book','seventh'],
      qrTocEighth: ['./check-docx-contents-gallery-desktop.mjs','book','eighth'],
      qrTocNinth: ['./check-docx-contents-gallery-desktop.mjs','book','ninth'],
      qrTocLevelOne: ['./check-docx-contents-gallery-desktop.mjs','book','levelOne'],
      qrTocLevelTwo: ['./check-docx-contents-gallery-desktop.mjs','book','levelTwo'],
      qrTocLevelThree: ['./check-docx-contents-gallery-desktop.mjs','book','levelThree'],
      qrTocLevelBody: ['./check-docx-contents-gallery-desktop.mjs','book','levelBody'],
      qrTocStyled: ['./check-docx-contents-styles-desktop.mjs','guide','updateStyled'],
      qrThemePreset: ['./check-docx-theme-gallery-desktop.mjs','theme','preset'],
      qrThemePalettes: ['./check-docx-theme-gallery-desktop.mjs','theme','palettes'],
      qrThemeFonts: ['./check-docx-theme-gallery-desktop.mjs','theme','fonts'],
      qrThemeEffects: ['./check-docx-theme-gallery-desktop.mjs','theme','effects'],
      qrLayoutPage: ['./check-docx-ribbon-breaks-desktop.mjs','layoutBook','qrLayoutPage'],
      qrLayoutColumn: ['./check-docx-ribbon-breaks-desktop.mjs','layoutBook','qrLayoutColumn'],
      qrLayoutLine: ['./check-docx-ribbon-breaks-desktop.mjs','layoutBook','qrLayoutLine'],
      qrLayoutNext: ['./check-docx-ribbon-breaks-desktop.mjs','layoutBook','qrLayoutNext'],
      qrLayoutOrigins: ['./check-docx-ribbon-breaks-desktop.mjs','layoutHeaders','qrLayoutOrigins'],
      qrLayoutContinuous: ['./check-docx-ribbon-breaks-desktop.mjs','layoutBook','qrLayoutContinuous'],
      qrLayoutEven: ['./check-docx-ribbon-breaks-desktop.mjs','layoutBook','qrLayoutEven'],
      qrLayoutOdd: ['./check-docx-ribbon-breaks-desktop.mjs','layoutBook','qrLayoutOdd'],
      qrLinesContinuous: ['./check-docx-line-choices-desktop.mjs','book','continuous'],
      qrLinesExceptions: ['./check-docx-line-choices-desktop.mjs','book','exceptions'],
      qrLinesPage: ['./check-docx-line-choices-desktop.mjs','book','page'],
      qrLinesSection: ['./check-docx-line-choices-desktop.mjs','book','section'],
      qrFlowUpright: ['./check-docx-direction-choices-desktop.mjs','flow','upright'],
      qrFlowSideways: ['./check-docx-direction-choices-desktop.mjs','flow','sideways'],
      qrFlowSection: ['./check-docx-direction-choices-desktop.mjs','flow','section'],
      qrFlowBox: ['./check-docx-direction-choices-desktop.mjs','boxes','box'],
      qrFlowCell: ['./check-docx-direction-choices-desktop.mjs','cells','cell'],
      qrBgGradients: ['./check-docx-background-desktop.mjs','normal','gradients'],
      qrBgTheme: ['./check-docx-background-desktop.mjs','normal','theme'],
      qrBgStandard: ['./check-docx-background-desktop.mjs','normal','standard'],
      qrBgMore: ['./check-docx-background-desktop.mjs','normal','more'],
      qrBgPicture: ['./check-docx-background-desktop.mjs','normal','picture'],
      qrBgOther: ['./check-docx-background-desktop.mjs','normal','other'],
      qrBgClear: ['./check-docx-background-desktop.mjs','normal','clear'],
      qrBgGallery: ['./check-docx-background-desktop.mjs','normal','gallery'],
      qrBgPresets: ['./check-docx-background-desktop.mjs','normal','presets'],
      qrBgCustom: ['./check-docx-background-desktop.mjs','normal','custom'],
      nativeInsertWatermark: ['./check-docx-background-desktop.mjs','normal','menuWatermark'],
      nativeInsertRemoveWatermark: ['./check-docx-background-desktop.mjs','multi','remove'],
      qrBgRemove: ['./check-docx-background-desktop.mjs','multi','remove'],
      qrInputBreak: ['./check-docx-input-command-desktop.mjs','fixtures','qrInputBreak'],
      qrStopTest: ['./check-docx-restrictions-desktop.mjs','fixtures','qrStopTest'],
      qrStopOpen: ['./check-docx-restrictions-desktop.mjs','fixtures','qrStopOpen'],
      qrRanges: ['./check-docx-restrictions-desktop.mjs','fixtures','qrRanges'],
      qrForms: ['./check-docx-restrictions-desktop.mjs','fixtures','qrForms'],
      qrTracking: ['./check-docx-restrictions-desktop.mjs','fixtures','qrTracking'],
      qrReadOnly: ['./check-docx-restrictions-desktop.mjs','fixtures','qrReadOnly'],
      qcSameNotes: ['./check-docx-story-command-desktop.mjs','noteFixtures','qcSameNotes'],
      qcLongNote: ['./check-docx-story-command-desktop.mjs','noteFixtures','qcLongNote'],
      qcHeader: ['./check-docx-command-layout-desktop.mjs','fixtures','qcHeader'],
      qcEdges: ['./check-docx-command-layout-desktop.mjs','fixtures','qcEdges'],
      qcAutoFit: ['./check-docx-command-layout-desktop.mjs','fixtures','qcAutoFit'],
      qcResize: ['./check-docx-command-layout-desktop.mjs','fixtures','qcResize'],
      qcFloat: ['./check-docx-command-layout-desktop.mjs','fixtures','qcFloat'],
      npFile: ['./check-docx-native-pdf-desktop.mjs','fixtures','npFile'],
      npTools: ['./check-docx-native-pdf-desktop.mjs','fixtures','npTools'],
      npQuick: ['./check-docx-native-pdf-desktop.mjs','fixtures','npQuick'],
      npMixed: ['./check-docx-native-pdf-desktop.mjs','fixtures','npMixed'],
      npNormal: ['./check-docx-native-pdf-desktop.mjs','fixtures','npNormal'],
      npRange: ['./check-docx-native-pdf-desktop.mjs','fixtures','npRange'],
      npJob: ['./check-docx-native-pdf-desktop.mjs','fixtures','npJob'],
      npZoom: ['./check-docx-native-pdf-desktop.mjs','fixtures','npZoom'],
      npCurrent: ['./check-docx-native-pdf-desktop.mjs','fixtures','npCurrent'],
      npSelect: ['./check-docx-native-pdf-desktop.mjs','fixtures','npSelect'],
      npInk: ['./check-docx-native-pdf-desktop.mjs','fixtures','npInk'],
      npSettings: ['./check-docx-native-pdf-desktop.mjs','fixtures','npSettings'],
      npComments: ['./check-docx-native-pdf-desktop.mjs','fixtures','npComments'],
      npLinks: ['./check-docx-native-pdf-desktop.mjs','fixtures','npLinks'],
      npQuality: ['./check-docx-native-pdf-desktop.mjs','fixtures','npQuality'],
      npMarkup: ['./check-docx-native-pdf-desktop.mjs','fixtures','npMarkup'],
      npNotes: ['./check-docx-native-pdf-desktop.mjs','fixtures','npNotes'],
      npEndnotes: ['./check-docx-native-pdf-desktop.mjs','fixtures','npEndnotes'],
      npExternal: ['./check-docx-native-pdf-desktop.mjs','fixtures','npExternal'],
      npRead: ['./check-docx-native-pdf-desktop.mjs','fixtures','npRead'],
      npQueue: ['./check-docx-native-pdf-desktop.mjs','fixtures','npQueue'],
      npRename: ['./check-docx-native-pdf-desktop.mjs','fixtures','npRename'],
      npInfo: ['./check-docx-native-pdf-desktop.mjs','fixtures','npInfo'],
      npStyles: ['./check-docx-native-pdf-desktop.mjs','fixtures','npStyles'],
      npLevels: ['./check-docx-native-pdf-desktop.mjs','fixtures','npLevels'],
      npRefresh: ['./check-docx-native-pdf-desktop.mjs','fixtures','npRefresh'],
      npAlpha: ['./check-docx-native-pdf-desktop.mjs','fixtures','npAlpha'],
      npSkip: ['./check-docx-native-pdf-desktop.mjs','fixtures','npSkip'],
      npCustom: ['./check-docx-native-pdf-desktop.mjs','fixtures','npCustom'],
      npNamed: ['./check-docx-native-pdf-desktop.mjs','fixtures','npNamed'],
      nlPaper: ['./check-docx-layout-details-desktop.mjs','fixtures','nlPaper'],
      nlLayout: ['./check-docx-layout-details-desktop.mjs','fixtures','nlLayout'],
      nlLayoutLinked: ['./check-docx-layout-details-desktop.mjs','fixtures','nlLayoutLinked'],
      nlBorders: ['./check-docx-layout-details-desktop.mjs','fixtures','nlBorders'],
      nlChapter: ['./check-docx-layout-details-desktop.mjs','fixtures','nlChapter'],
      nlChapterToc: ['./check-docx-layout-details-desktop.mjs','fixtures','nlChapterToc'],
      nlDeleteOnly: ['./check-docx-layout-details-desktop.mjs','fixtures','nlDeleteOnly'],
      nlDeleteSections: ['./check-docx-layout-details-desktop.mjs','fixtures','nlDeleteSections'],
      nlHandles: ['./check-docx-layout-details-desktop.mjs','fixtures','nlHandles'],
      nlGrid: ['./check-docx-layout-details-desktop.mjs','fixtures','nlGrid'],
      nlColumns: ['./check-docx-layout-details-desktop.mjs','fixtures','nlColumns'],
      nlBordersFirst: ['./check-docx-layout-details-desktop.mjs','fixtures','nlBordersFirst'],
      nlBordersRest: ['./check-docx-layout-details-desktop.mjs','fixtures','nlBordersRest'],
      nlBackground: ['./check-docx-layout-details-desktop.mjs','fixtures','nlBackground'],
      nlWatermark: ['./check-docx-layout-details-desktop.mjs','fixtures','nlWatermark'],
      nlImageWatermark: ['./check-docx-layout-details-desktop.mjs','fixtures','nlImageWatermark'],
      nlClearWatermark: ['./check-docx-layout-details-desktop.mjs','fixtures','nlClearWatermark'],
      nlManuscript: ['./check-docx-layout-details-desktop.mjs','fixtures','nlManuscript'],
      nlLineNos: ['./check-docx-layout-details-desktop.mjs','fixtures','nlLineNos'],
      nlLineExceptions: ['./check-docx-layout-details-desktop.mjs','fixtures','nlLineExceptions'],
      nlTheme: ['./check-docx-layout-details-desktop.mjs','fixtures','nlTheme'],
      nlContents: ['./check-docx-layout-details-desktop.mjs','fixtures','nlContents'],
      nlLineHeight: ['./check-docx-layout-details-desktop.mjs','fixtures','nlLineHeight'],
      nlCompact: ['./check-docx-layout-details-desktop.mjs','fixtures','nlCompact'],
      nlOutline: ['./check-docx-layout-details-desktop.mjs','fixtures','nlOutline'],
      nlTextFlow: ['./check-docx-layout-details-desktop.mjs','fixtures','nlTextFlow'],
      bulletCards: ['./check-docx-home-lists-desktop.mjs','book','bulletCards'],
      numberCards: ['./check-docx-home-lists-desktop.mjs','book','numberCards'],
      listRemove: ['./check-docx-home-lists-desktop.mjs','book','listRemove'],
      listHierarchy: ['./check-docx-home-lists-desktop.mjs','book','listHierarchy'],
      listCustom: ['./check-docx-home-lists-desktop.mjs','book','listCustom'],
      styleCards: ['./check-docx-home-lists-desktop.mjs','book','styleCards'],
      styleCreate: ['./check-docx-home-lists-desktop.mjs','book','styleCreate'],
      styleClear: ['./check-docx-home-lists-desktop.mjs','book','styleClear'],
      namedPane: ['./check-docx-home-lists-desktop.mjs','named','namedPane'],
      namedUpdate: ['./check-docx-home-lists-desktop.mjs','named','namedUpdate'],
      boxPaperMulti: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkMulti'],
      penTheme: ['./check-docx-pen-choices-desktop.mjs','book','penTheme'],
      penRed: ['./check-docx-pen-choices-desktop.mjs','book','penRed'],
      penCustom: ['./check-docx-pen-choices-desktop.mjs','book','penCustom'],
      tableDiagonal: ['./check-docx-pen-choices-desktop.mjs','book','tableDiagonal'],
      calcSum: ['./check-docx-quick-ranges-desktop.mjs','book','calcSum'],
      calcAverage: ['./check-docx-quick-ranges-desktop.mjs','book','calcAverage'],
      calcMax: ['./check-docx-quick-ranges-desktop.mjs','book','calcMax'],
      calcMin: ['./check-docx-quick-ranges-desktop.mjs','book','calcMin'],
      tableDraw: ['./check-docx-insert-designs-desktop.mjs','book','tableDraw'],
      tableDesign: ['./check-docx-insert-designs-desktop.mjs','book','tableDesign'],
      tableTheme: ['./check-docx-insert-designs-desktop.mjs','book','tableTheme'],
      tableContent: ['./check-docx-insert-designs-desktop.mjs','book','tableContent'],
      panelGrid: ['./check-docx-insert-panel-desktop.mjs','book','checkGrid'],
      panelMatrix: ['./check-docx-insert-panel-desktop.mjs','book','checkMatrix'],
      panelMore: ['./check-docx-insert-panel-desktop.mjs','book','checkMore'],
      panelConvert: ['./check-docx-insert-panel-desktop.mjs','book','checkConvert'],
      panelRecent: ['./check-docx-insert-panel-desktop.mjs','book','checkRecent'],
      panelUnit: ['./check-docx-insert-panel-desktop.mjs','book','checkUnit'],
      panelGreek: ['./check-docx-insert-panel-desktop.mjs','book','checkGreek'],
      panelMarks: ['./check-docx-insert-panel-desktop.mjs','book','checkMarks'],
      panelBoxes: ['./check-docx-insert-panel-desktop.mjs','book','checkBoxes'],
      panelSymbol: ['./check-docx-insert-panel-desktop.mjs','book','checkSymbol'],
      panelNumber: ['./check-docx-insert-panel-desktop.mjs','book','checkNumber'],
      panelStatic: ['./check-docx-insert-panel-desktop.mjs','book','checkStatic'],
      panelDynamic: ['./check-docx-insert-panel-desktop.mjs','book','checkDynamic'],
      panelFixed: ['./check-docx-insert-panel-desktop.mjs','reservoir','checkFixed'],
      panelWindow: ['./check-docx-insert-panel-desktop.mjs','reservoir','checkWindow'],
      panelContents: ['./check-docx-insert-panel-desktop.mjs','reservoir','checkContents'],
      panelSubset: ['./check-docx-insert-panel-desktop.mjs','mixed','checkSubset'],
      styleSets: ['./check-docx-home-lists-desktop.mjs','setBooks','styleSets'],
      boxPaperToken: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkToken'],
      boxPaperHosts: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkHosts'],
      listAuto: ['./check-docx-home-lists-desktop.mjs','book','listAuto'],
      panelLink: ['./check-docx-insert-panel-desktop.mjs','book','checkLink'],
      panelWrite: ['./check-docx-insert-panel-desktop.mjs','book','checkWrite'],
      panelMark: ['./check-docx-insert-panel-desktop.mjs','book','checkMark'],
      panelDate: ['./check-docx-insert-panel-desktop.mjs','registers','checkDate'],
      panelComment: ['./check-docx-insert-panel-desktop.mjs','review','checkComment'],
      listOffline: ['./check-docx-home-lists-desktop.mjs','book','listOffline'],
      panelPicture: ['./check-docx-insert-panel-desktop.mjs','pictures','checkPicture'],
      panelGallery: ['./check-docx-insert-panel-desktop.mjs','pictures','checkGallery'],
      panelDateField: ['./check-docx-insert-panel-desktop.mjs','registers','checkDateField'],
      panelCodes: ['./check-docx-insert-panel-desktop.mjs','fieldFiles','checkCodes'],
      panelCountBox: ['./check-docx-insert-panel-desktop.mjs','storyInput','checkCountBox'],
      panelCountFoot: ['./check-docx-insert-panel-desktop.mjs','storyInput','checkCountFoot'],
      panelCountEnd: ['./check-docx-insert-panel-desktop.mjs','storyInput','checkCountEnd'],
      panelCountBody: ['./check-docx-insert-panel-desktop.mjs','countRows','checkCountBody'],
      panelCountTable: ['./check-docx-insert-panel-desktop.mjs','countRows','checkCountTable'],
      ooShape: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkShape'],
      ooWire: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkWire'],
      ooJoin: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkJoin'],
      ooChart: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkChart'],
      ooLegend: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkLegend'],
      ooPoint: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkPoint'],
      ooDiagram: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkDiagram'],
      chartCell: ['./check-docx-chart-gallery-desktop.mjs','trackingInputs','trackPoints'],
      chartSlot: ['./check-docx-chart-gallery-desktop.mjs','trackingInputs','trackPoints'],
      chartStyles: ['./check-docx-chart-gallery-desktop.mjs','chartFixtures','chartStyles'],
      objectAdd: ['./check-docx-object-files-desktop.mjs','samples','checkObjectFiles'],
      objectNew: ['./check-docx-object-files-desktop.mjs','registry','checkObjectFiles'],
      objectEdit: ['./check-docx-object-files-desktop.mjs','reservoir','checkObjectFiles'],
      batchRight: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchRotateAll: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchSelectTools: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchCropTools: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchSizeTools: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      picturesAll: ['./check-docx-picture-output-desktop.mjs','register','checkPictureOutput'],
      picturesUnique: ['./check-docx-picture-output-desktop.mjs','book','checkPictureOutput'],
      picturesList: ['./check-docx-picture-output-desktop.mjs','book','checkPictureOutput'],
      picturesPng: ['./check-docx-picture-output-desktop.mjs','book','checkPictureOutput'],
      picturesJpeg: ['./check-docx-picture-output-desktop.mjs','book','checkPictureOutput'],
      picturesRename: ['./check-docx-picture-output-desktop.mjs','book','checkPictureOutput'],
      picturesVisible: ['./check-docx-picture-output-desktop.mjs','book','checkPictureOutput'],
      picturesLetter: ['./check-docx-picture-output-desktop.mjs','book','checkPictureOutput'],
      picturesWatermark: ['./check-docx-picture-output-desktop.mjs','book','checkPictureOutput'],
      picturesProof: ['./check-docx-picture-output-desktop.mjs','book','checkPictureOutput'],
      pictureCaption: ['./check-docx-picture-links-desktop.mjs','book','checkPictureLink'],
      pictureLink: ['./check-docx-picture-links-desktop.mjs','book','checkPictureLink'],
      retouchKey: ['./check-docx-picture-retouch-desktop.mjs','book','checkRetouch'],
      retouchEdge: ['./check-docx-picture-retouch-desktop.mjs','book','checkRetouch'],
      retouchMany: ['./check-docx-picture-retouch-desktop.mjs','book','checkRetouch'],
      retouchLines: ['./check-docx-picture-retouch-desktop.mjs','book','checkRetouch'],
      retouchSharp: ['./check-docx-picture-retouch-desktop.mjs','book','checkRetouch'],
      batchSingle: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchAll: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchKeep: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchDiscard: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchSelect: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchSize: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchCrop: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      batchTurn: ['./check-docx-picture-batch-desktop.mjs','samples','checkPictureBatch'],
      insertPair: ['./check-docx-insert-file-desktop.mjs','small','checkInsertFile'],
      insertMany: ['./check-docx-insert-file-desktop.mjs','mixed','checkInsertFile'],
      insertPictures: ['./check-docx-insert-file-desktop.mjs','illustrated','checkInsertFile'],
      nativeInsertRuby: ['./check-docx-menu-typography-desktop.mjs','handbook','checkNativeTypography'],
      nativeInsertEnclose: ['./check-docx-menu-typography-desktop.mjs','handbook','checkNativeTypography'],
      nativeInsertCombine: ['./check-docx-menu-typography-desktop.mjs','handbook','checkNativeTypography'],
      nativeInsertDouble: ['./check-docx-menu-typography-desktop.mjs','handbook','checkNativeTypography'],
      nativeInsertPaperSolid: ['./check-docx-menu-background-desktop.mjs','handbook','checkPaperInk'],
      nativeInsertPaperDrop: ['./check-docx-menu-background-desktop.mjs','handbook','checkPaperInk'],
      nativeInsertPaperGradient: ['./check-docx-menu-background-desktop.mjs','handbook','checkPaperInk'],
      nativeInsertPaperTexture: ['./check-docx-menu-background-desktop.mjs','handbook','checkPaperInk'],
      nativeInsertPaperPattern: ['./check-docx-menu-background-desktop.mjs','handbook','checkPaperInk'],
      nativeInsertPaperPhoto: ['./check-docx-menu-background-desktop.mjs','handbook','checkPaperInk'],
      nativeInsertRefNotes: ['./check-docx-menu-references-desktop.mjs','book','checkReferenceMenu'],
      nativeInsertRefCaption: ['./check-docx-menu-references-desktop.mjs','book','checkReferenceMenu'],
      nativeInsertRefCross: ['./check-docx-menu-references-desktop.mjs','book','checkReferenceMenu'],
      nativeInsertRefContents: ['./check-docx-menu-references-desktop.mjs','book','checkReferenceMenu'],
      nativeInsertRefIndex: ['./check-docx-menu-references-desktop.mjs','book','checkReferenceMenu'],
      indexUnavailable: ['./check-docx-index-stories-desktop.mjs','samples','checkIndexStories'],
      bibliographyAuthors: ['./check-docx-bibliography-desktop.mjs','bibliographyFixtures','checkSourceEdits'],
      selectionTargets: ['./check-docx-field-selection-desktop.mjs','samples','selectionTargets'],
      nestedRefresh: ['./check-docx-field-selection-desktop.mjs','samples','nestedRefresh'],
      nativeInsertFieldPrint: ['./check-docx-field-selection-desktop.mjs','samples','showAndPrint'],
      ...Object.fromEntries(['cleanupText','cleanupIndent','cleanupStructure'].map(name=>[name,
        ['./check-docx-cleanup-desktop.mjs','cedar','mixedCleanup']])),
      marginButtons: ['./check-docx-paragraph-span-desktop.mjs','book','marginButtons'],
      tabStopOwner: ['./check-docx-paragraph-span-desktop.mjs','book','tabStopOwner'],
      spanMarks: ['./check-docx-paragraph-span-desktop.mjs','samples','spanMarks'],
      spanSort: ['./check-docx-paragraph-span-desktop.mjs','samples','spanSort'],
      spanShade: ['./check-docx-paragraph-span-desktop.mjs','samples','spanShade'],
      spanEdges: ['./check-docx-paragraph-span-desktop.mjs','samples','spanEdges'],
      profileScope: ['./check-docx-field-selection-desktop.mjs','samples','profileAndScope'],
      authorityTables: ['./check-docx-index-stories-desktop.mjs','samples','checkIndexStories'],
      indexRefresh: ['./check-docx-index-stories-desktop.mjs','samples','checkIndexStories'],
      ribbonIndexMarks: ['./check-docx-index-stories-desktop.mjs','samples','checkIndexStories'],
      nativeInsertIndexMarks: ['./check-docx-index-stories-desktop.mjs','samples','checkIndexStories'],
      ribbonIndex: ['./check-docx-menu-references-desktop.mjs','book','checkReferenceMenu'],
      glyphShadow: ['./check-docx-glyph-effects-desktop.mjs','handbook','glyphShadow'],
      glyphGlow: ['./check-docx-glyph-effects-desktop.mjs','handbook','glyphGlow'],
      glyphReflection: ['./check-docx-glyph-effects-desktop.mjs','handbook','glyphReflection'],
      glyphColors: ['./check-docx-glyph-effects-desktop.mjs','handbook','glyphColors'],
      glyphGradient: ['./check-docx-glyph-effects-desktop.mjs','handbook','glyphGradient'],
      gvml: ['./check-docx-gvml-desktop.mjs','sources','gvml'],
      drawingCanvas: ['./check-docx-canvas-desktop.mjs','book','checkCanvas'],
      nativeInsertPicture: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkInsert'],
      nativeInsertArt: ['./check-docx-art-gallery-desktop.mjs','book','artGallery'],
      nativeInsertHorizontal: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkLeft'],
      nativeInsertVertical: ['./check-docx-box-paper-desktop.mjs','boxPaperFiles','checkRight'],
      nativeInsertCanvas: ['./check-docx-canvas-desktop.mjs','book','checkCanvas'],
      nativeInsertFile: ['./check-docx-insert-file-desktop.mjs','illustrated','checkInsertFile'],
      nativeInsertObject: ['./check-docx-object-files-desktop.mjs','samples','checkObjectFiles'],
      nativeInsertChart: ['./check-docx-chart-gallery-desktop.mjs','book','chartTypes'],
      chartTypes: ['./check-docx-chart-gallery-desktop.mjs','book','chartTypes'],
      chartDesign: ['./check-docx-chart-gallery-desktop.mjs','chartFixtures','chartDesign'],
      localSmart: ['./check-docx-local-diagrams-desktop.mjs','processInputs','localSmart'],
      localFlow: ['./check-docx-local-diagrams-desktop.mjs','flowInputs','localFlow'],
      retainedDiagram: ['./check-docx-local-diagrams-desktop.mjs','mindInputs','retainedDiagram'],
      localMind: ['./check-docx-local-diagrams-desktop.mjs','mindInputs','localMind'],
      processPair: ['./check-docx-local-diagrams-desktop.mjs','blank','processPair'],
      processFull: ['./check-docx-local-diagrams-desktop.mjs','blank','processFull'],
      flowPair: ['./check-docx-local-diagrams-desktop.mjs','blank','flowPair'],
      flowFull: ['./check-docx-local-diagrams-desktop.mjs','blank','flowFull'],
      mindPair: ['./check-docx-local-diagrams-desktop.mjs','blank','mindPair'],
      mindFull: ['./check-docx-local-diagrams-desktop.mjs','blank','mindFull'],
      treeActions: ['./check-docx-object-routing-desktop.mjs','routingFiles','treeActions'],
      ooTree: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkTree'],
      ooLocal: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkLocal'],
      ooArrow: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkArrow'],
      ooPath: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkPath'],
      ooLayer: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkLayer'],
      ooCanvas: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkCanvas'],
      goHome: ['./check-docx-ribbon-surface-desktop.mjs','files','checkHome'],
      goCaptions: ['./check-docx-ribbon-surface-desktop.mjs','files','checkCaptions'],
      goNarrow: ['./check-docx-ribbon-surface-desktop.mjs','narrowFiles','checkNarrow'],
      ooArt: ['./check-docx-object-routing-desktop.mjs','routingFiles','checkArt'],
      goBackdrop: ['./check-docx-ribbon-surface-desktop.mjs','files','checkBackdrop'],
      goSweep: ['./check-docx-ribbon-surface-desktop.mjs','narrowFiles','checkSweep'],
      goFocus: ['./check-docx-ribbon-surface-desktop.mjs','focusFiles','checkFocus'],
      goSides: ['./check-docx-ribbon-surface-desktop.mjs','files','checkSides'],
      localMenus: ['./check-docx-local-scope-desktop.mjs','localScopeFixtures','checkLocalMenus'],
      localLinks: ['./check-docx-local-links-desktop.mjs','localWritingFixtures','checkFileAndMail'],
      staleSpelling: ['./check-docx-review-assistance-desktop.mjs','reviewAssistanceFixtures','checkStaleSpelling'],
      goThemeRange: ['./check-docx-ribbon-surface-desktop.mjs','narrowFiles','checkThemeRange'],
      goEdges: ['./check-docx-ribbon-surface-desktop.mjs','files','checkEdges'],
      goPaint: ['./check-docx-ribbon-surface-desktop.mjs','files','checkPaint'],
      goReflow: ['./check-docx-ribbon-surface-desktop.mjs','registerFiles','checkReflow'],
      goOverlay: ['./check-docx-t408-desktop.mjs','t408Fixtures','checkToolTheme'],
      fileDetails: ['./check-docx-file-safety-desktop.mjs','files','checkDetails'],
      ...docxScenarioOnly&&Object.fromEntries(docxMenus.historyMenus.map(name=>[name,
        ['./check-docx-file-safety-desktop.mjs','files','checkNativeHistory']])),
      fileRecovery: ['./check-docx-file-safety-desktop.mjs','files','checkRecovery'],
      fileHistory: ['./check-docx-file-safety-desktop.mjs','files','checkHistory'],
      countHandbook: ['./check-docx-review-targets-desktop.mjs','book','checkSelectedCount'],
      countDesk: ['./check-docx-review-targets-desktop.mjs','table','checkSelectedCount'],
      countMarked: ['./check-docx-review-targets-desktop.mjs','changes','checkSelectedCount'],
      reviewPassword: ['./check-docx-file-safety-desktop.mjs','files','checkReviewPassword'],
      reviewPhrases: ['./check-docx-review-phrases-desktop.mjs','sample','checkPhrases'],
      filePassword: ['./check-docx-file-safety-desktop.mjs','files','checkPassword'],
      tableEdgeSources: ['./check-docx-table-constraints-desktop.mjs','constraintFiles','checkEdgeSources'],
      tableNestedWidths: ['./check-docx-table-constraints-desktop.mjs','constraintFiles','checkNestedWidths'],
      toolHandoff: ['./check-docx-t411-desktop.mjs','toolHandoffFixtures','checkToolHandoff'],
      nativeReplacement: ['./check-docx-native-paper-desktop.mjs','bodyFiles','checkReplacement'],
      nativeStyled: ['./check-docx-native-paper-desktop.mjs','bodyFiles','checkStyled'],
      nativeZoom: ['./check-docx-native-paper-desktop.mjs','bodyFiles','checkZoom'],
      nativeVertical: ['./check-docx-box-paper-desktop.mjs','verticalFiles','checkNativeVertical'],
      nativeRegions: ['./check-docx-native-paper-desktop.mjs','regionFiles','checkRegions'],
      nativeModeReturn: ['./check-docx-native-paper-desktop.mjs','bodyFiles','checkModeReturn'],
      nativeReflow: ['./check-docx-native-paper-desktop.mjs','reflowFiles','checkReflow'],
      mathNarrowFlow: ['./check-docx-mixed-math-desktop.mjs','mathNarrowFiles','checkMathNarrowFlow'],
      mathObjectWindow: ['./check-docx-mixed-math-desktop.mjs','mathWindowFiles','checkMathObjectWindow'],
      pageWindowAnchors: ['./check-docx-page-window-anchors-desktop.mjs','anchorWindowFiles','checkPageWindowAnchors'],
      floatCrossing: ['./check-docx-float-reach-desktop.mjs','reachFiles','checkFloatCrossing'],
      floatAnchors: ['./check-docx-float-reach-desktop.mjs','reachFiles','checkFloatAnchors'],
      headerNumbersTidal: ['./check-docx-header-closure-desktop.mjs','sharedHeaderFixtures','checkNumbersTidal'],
      headerNumbersBook: ['./check-docx-header-closure-desktop.mjs','storyBookFixtures','checkNumbersBook'],
      headerNumbersMixed: ['./check-docx-header-closure-desktop.mjs','storyMixedFixtures','checkNumbersMixed'],
      headerSwitchBook: ['./check-docx-header-closure-desktop.mjs','storyBookFixtures','checkSwitchBook'],
      headerSwitchMixed: ['./check-docx-header-closure-desktop.mjs','storyMixedFixtures','checkSwitchMixed'],
      coreTypeMetrics: ['./check-docx-type-metrics-desktop.mjs','typeFixtures','checkTypeMetrics'],
      coreParagraphMetrics: ['./check-docx-type-metrics-desktop.mjs','spacingFixtures','checkSpacing'],
      coreBidiFlow: ['./check-docx-type-metrics-desktop.mjs','bidiFixtures','checkBidi'],
      coreNoteFlow: ['./check-docx-page-geometry-desktop.mjs','noteFixtures','checkNoteFlow'],
      corePageNumbers: ['./check-docx-page-geometry-desktop.mjs','numberFixtures','checkNumbers'],
      coreLedgerNumbers: ['./check-docx-page-geometry-desktop.mjs','ledgerFixtures','checkLedgerNumbers'],
      corePaperUnits: ['./check-docx-output-metrics-desktop.mjs','unitFixtures','checkOutput'],
      coreFloatUnits: ['./check-docx-output-metrics-desktop.mjs','floatFixtures','checkFloatOutput'],
      coreWidths: ['./check-docx-type-metrics-desktop.mjs','widthFixtures','checkWidths'],
      corePunctuation: ['./check-docx-type-metrics-desktop.mjs','cjkFixtures','checkPunctuation'],
      coreVisualDiff: ['./check-docx-comparison-desktop.mjs','visualDiffFixtures','checkDocxVisualDiff'],
      coreDetachedPages: ['./check-docx-visual-desktop.mjs','coreDetachedFixtures','checkDocxCoreDetachedPages'],
      corePageStories: ['./check-docx-visual-desktop.mjs', 'corePageStoryFixtures', 'checkDocxCorePageStories'],
      corePictureGeometry: ['./check-docx-visual-desktop.mjs', 'paperPictureFixtures', 'checkDocxCorePictureGeometry'],
      coreInputBurst: ['./check-docx-visual-desktop.mjs', 'corePageTypingFixtures', 'checkDocxCoreInputBurst'],
      paperMixedBurst: ['./check-docx-visual-desktop.mjs', 'corePageTypingFixtures', 'checkDocxPaperMixedBurst'],
      corePageTyping: ['./check-docx-visual-desktop.mjs', 'corePageTypingFixtures', 'checkDocxCorePageTyping'],
      corePageAnchor: ['./check-docx-visual-desktop.mjs', 'corePageTypingFixtures', 'checkDocxCorePageAnchor'],
      coreActors: ['./check-docx-visual-desktop.mjs', 'coreActorFixtures', 'checkDocxCoreActors'],
      coreNested: ['./check-docx-visual-desktop.mjs', 'paperNestedTableFixtures', 'checkDocxCoreNested'],
      paperNestedTable: ['./check-docx-visual-desktop.mjs', 'paperNestedTableFixtures', 'checkDocxPaperNestedTable'],
      paperTableInsertTargets: ['./check-docx-visual-desktop.mjs', 'paperTableInsertFixtures', 'checkDocxPaperTableInsertTargets'],
      paperTableMerge: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxPaperTableMerge'],
      paperTableBorderTool: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxPaperTableBorderTool'],
      paperTableBorderPanel: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxPaperTableBorderPanel'],
      paperTableTab: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxPaperTableTab'],
      paperCellEditing: ['./check-docx-visual-desktop.mjs', 'paperCellEditingFixtures', 'checkDocxPaperCellEditing'],
      paperTableScroll: ['./check-docx-visual-desktop.mjs', 'paperTableScrollFixtures', 'checkDocxPaperTableScroll'],
      paperLongTableGuides: ['./check-docx-visual-desktop.mjs', 'paperTableScrollFixtures', 'checkDocxPaperLongTableGuides'],
      paperRepeatedHeader: ['./check-docx-visual-desktop.mjs', 'paperTableScrollFixtures', 'checkDocxPaperRepeatedHeader'],
      paperFormatPainter: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperFormatPainter'],
      paperStory: ['./check-docx-visual-desktop.mjs', 'paperStoryFixtures', 'checkDocxPaperStory'],
      paperStoryDistances: ['./check-docx-visual-desktop.mjs', 'paperStoryFixtures', 'checkDocxPaperStoryDistances'],
      paperReflow: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperReflow'],
      paperRejectedInput: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperRejectedInput'],
      paperBox: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperBox'],
      paperExistingBox: ['./check-docx-visual-desktop.mjs', 'paperExistingBoxFixtures', 'checkDocxPaperExistingBox'],
      paperLinkedBox: ['./check-docx-visual-desktop.mjs', 'paperLinkedBoxFixtures', 'checkDocxPaperLinkedBox'],
      paperPicture: ['./check-docx-visual-desktop.mjs', 'paperPictureFixtures', 'checkDocxPaperPicture'],
      paperCrop: ['./check-docx-visual-desktop.mjs', 'paperPictureFixtures', 'checkDocxPaperCrop'],
      paperFloating: ['./check-docx-visual-desktop.mjs', 'paperFloatingFixtures', 'checkDocxPaperFloating'],
      paperAnchorReflow: ['./check-docx-visual-desktop.mjs', 'paperFloatingFixtures', 'checkDocxPaperAnchorReflow'],
      paperFloatingMove: ['./check-docx-visual-desktop.mjs', 'paperFloatingMoveFixtures', 'checkDocxPaperFloatingMove'],
      paperFloatingEdge: ['./check-docx-visual-desktop.mjs', 'paperFloatingEdgeFixtures', 'checkDocxPaperFloatingEdge'],
      paperFloatingResize: ['./check-docx-visual-desktop.mjs', 'paperFloatingFixtures', 'checkDocxPaperFloatingResize'],
      paperObjectPane: ['./check-docx-visual-desktop.mjs', 'paperObjectPaneFixtures', 'checkDocxPaperObjectPane'],
      paperShapeAdjustment: ['./check-docx-visual-desktop.mjs', 'paperShapeAdjustmentFixtures', 'checkDocxPaperShapeAdjustment'],
      paperShapeHits: ['./check-docx-visual-desktop.mjs', 'paperShapeHitFixtures', 'checkDocxPaperShapeHits'],
      paperShapeBox: ['./check-docx-visual-desktop.mjs', 'paperShapeHitFixtures', 'checkDocxPaperShapeBox'],
      paperShapeTransform: ['./check-docx-visual-desktop.mjs', 'paperShapeHitFixtures', 'checkDocxPaperShapeTransform'],
      paperPathPoints: ['./check-docx-visual-desktop.mjs', 'paperShapeAdjustmentFixtures', 'checkDocxPaperPathPoints'],
      paperConnector: ['./check-docx-visual-desktop.mjs', 'paperConnectorFixtures', 'checkDocxPaperConnector'],
      paperMacIme: ['./check-docx-visual-desktop.mjs', 'paperMacImeFixtures', 'checkDocxPaperMacIme'],
      paperImeProjection: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperImeProjection'],
      paperProjection: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperProjection'],
      paperNativeWindow: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperNativeWindow'],
      paperTouch: ['./check-docx-visual-desktop.mjs', 'paperTouchFixtures', 'checkDocxPaperTouch'],
      paperRuler: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperRuler'],
      paperTableRuler: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxPaperTableRuler'],
      paperRepeatedRuler: ['./check-docx-visual-desktop.mjs', 'paperTableScrollFixtures', 'checkDocxPaperRepeatedRuler'],
      paperTableIntersection: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxPaperTableIntersection'],
      paperGeometryTransactions: ['./check-docx-visual-desktop.mjs', 'paperGeometryFixtures', 'checkDocxPaperGeometryTransactions'],
      paperTableBandReorder: ['./check-docx-visual-desktop.mjs', 'paperTableBandFixtures', 'checkDocxPaperTableBandReorder'],
      paperBandSelection: ['./check-docx-visual-desktop.mjs', 'paperBandSelectionFixtures', 'checkDocxPaperBandSelection'],
      paperMargins: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperMargins'],
      paperMixedRuler: ['./check-docx-visual-desktop.mjs', 'paperFormattingMarkFixtures', 'checkDocxPaperMixedRuler'],
      paperCleanup: ['./check-docx-visual-desktop.mjs', 'paperCleanupFixtures', 'checkDocxPaperCleanup'],
      paperPersistence: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperPersistence'],
      paperCaretBoundaries: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperCaretBoundaries'],
      paperGlyphHits: ['./check-docx-visual-desktop.mjs', 'paperGlyphHitFixtures', 'checkDocxPaperGlyphHits'],
      paperKeyboardLines: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperKeyboardLines'],
      localClipboard: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxLocalClipboard'],
      localLayout: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxLocalLayout'],
      localSettings: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxLocalSettings'],
      localTable: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxLocalTable'],
      localNavigation: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalNavigation'],
      localNumber: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalNumber'],
      localOutline: ['./check-docx-visual-desktop.mjs', 'paperHeadingTreeFixtures', 'checkDocxLocalOutline'],
      localReferences: ['./check-docx-visual-desktop.mjs', 'paperHeadingTreeFixtures', 'checkDocxLocalReferences'],
      localLists: ['./check-docx-visual-desktop.mjs', 'paperListFixtures', 'checkDocxLocalLists'],
      localRegionPaste: ['./check-docx-visual-desktop.mjs', 'localPasteFixtures', 'checkDocxLocalRegionPaste'],
      localReview: ['./check-docx-visual-desktop.mjs', 'localReviewFixtures', 'checkDocxLocalReview'],
      localTypography: ['./check-docx-visual-desktop.mjs', 'localTypographyFixtures', 'checkDocxLocalTypography'],
      localSections: ['./check-docx-visual-desktop.mjs', 'localSectionFixtures', 'checkDocxLocalSections'],
      localTableStructure: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxLocalTableStructure'],
      localHandbook: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalHandbook'],
      localCalculate: ['./check-docx-visual-desktop.mjs', 'paperCellEditingFixtures', 'checkDocxLocalCalculate'],
      localNotes: ['./check-docx-visual-desktop.mjs', 'paperNoteFixtures', 'checkDocxLocalNotes'],
      localCaption: ['./check-docx-visual-desktop.mjs', 'paperNoteFixtures', 'checkDocxLocalCaption'],
      localPages: ['./check-docx-visual-desktop.mjs', 'paperInsertFixtures', 'checkDocxLocalPages'],
      localSymbol: ['./check-docx-visual-desktop.mjs', 'paperInsertFixtures', 'checkDocxLocalSymbol'],
      localFinal: ['./check-docx-visual-desktop.mjs', 'paperInsertFixtures', 'checkDocxLocalFinal'],
      localSplit: ['./check-docx-visual-desktop.mjs', 'localOutlineFixtures', 'checkDocxLocalSplit'],
      localSideBySide: ['./check-docx-visual-desktop.mjs', 'localCompareFixtures', 'checkDocxLocalSideBySide'],
      localFloatingSettings: ['./check-docx-visual-desktop.mjs', 'paperFloatingTableMoveFixtures', 'checkDocxLocalFloatingSettings'],
      localPagePaint: ['./check-docx-visual-desktop.mjs', 'localPagePaintFixtures', 'checkDocxLocalPagePaint'],
      localDeleteScope: ['./check-docx-visual-desktop.mjs', 'paperCommentCardFixtures', 'checkDocxLocalDeleteScope'],
      localVisibleReview: ['./check-docx-visual-desktop.mjs', 'localReviewFixtures', 'checkDocxLocalVisibleReview'],
      localReviewOrientation: ['./check-docx-visual-desktop.mjs', 'paperReviewNavigationFixtures', 'checkDocxLocalReviewOrientation'],
      localProofing: ['./check-docx-visual-desktop.mjs', 'paperSpellingFixtures', 'checkDocxLocalProofing'],
      localProtectionModes: ['./check-docx-visual-desktop.mjs', 'paperPermissionFixtures', 'checkDocxLocalProtectionModes'],
      localAutoMark: ['./check-docx-visual-desktop.mjs', 'localAutoMarkFixtures', 'checkDocxLocalAutoMark'],
      localIndexEntries: ['./check-docx-visual-desktop.mjs', 'localIndexFixtures', 'checkDocxLocalIndexEntries'],
      localNoteScope: ['./check-docx-visual-desktop.mjs', 'localNumberedNoteFixtures', 'checkDocxLocalNoteScope'],
      localDiagramNode: ['./check-docx-visual-desktop.mjs', 'localNodeFixtures', 'checkDocxLocalDiagramNode'],
      localCaptionOrder: ['./check-docx-visual-desktop.mjs', 'paperNoteFixtures', 'checkDocxLocalCaptionOrder'],
      localCrossModes: ['./check-docx-visual-desktop.mjs', 'paperNoteFixtures', 'checkDocxLocalCrossModes'],
      localCrossNumbers: ['./check-docx-visual-desktop.mjs', 'localNumberReferenceFixtures', 'checkDocxLocalCrossNumbers'],
      localCompositionFocus: ['./check-docx-visual-desktop.mjs', 'localCompositionFocusFixtures', 'checkDocxLocalCompositionFocus'],
      localImeReflow: ['./check-docx-visual-desktop.mjs', 'localImeReflowFixtures', 'checkDocxLocalImeReflow'],
      nativeCompositionCommands: ['./check-docx-visual-desktop.mjs','localTypographyFixtures','checkDocxNativeCompositionCommands'],
      localCompositionCommands: ['./check-docx-visual-desktop.mjs', 'localTypographyFixtures', 'checkDocxLocalCompositionCommands'],
      localHorizontalIme: ['./check-docx-visual-desktop.mjs', 'paperLinkedBoxFixtures', 'checkDocxLocalHorizontalIme'],
      localWriting: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalWriting'],
      localHeader: ['./check-docx-visual-desktop.mjs', 'paperInsertFixtures', 'checkDocxLocalHeader'],
      localPicture: ['./check-docx-visual-desktop.mjs', 'paperPictureFixtures', 'checkDocxLocalPicture'],
      localMixedFace: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalMixedFace'],
      localCjk: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalCjk'],
      localGrid: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalGrid'],
      localParagraphs: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalParagraphs'],
      localLines: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalLines'],
      localGoContents: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalGoContents'],
      localImport: ['./check-docx-visual-desktop.mjs', 'paperImportFixtures', 'checkDocxLocalImport'],
      localPins: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalPins'],
      localZoom: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalZoom'],
      localCell: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalCell'],
      localTransfer: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalTransfer'],
      localEquation: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalEquation'],
      localMathGallery: ['./check-docx-visual-desktop.mjs', 'paperEquationSlotFixtures', 'checkDocxLocalMathGallery'],
      localDrag: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalDrag'],
      localUnits: ['./check-docx-visual-desktop.mjs', 'localParagraphFixtures', 'checkDocxLocalUnits'],
      localVertical: ['./check-docx-visual-desktop.mjs', 'localPasteFixtures', 'checkDocxLocalVertical'],
      localGrips: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalGrips'],
      localFindFlags: ['./check-docx-visual-desktop.mjs', 'localFindFixtures', 'checkDocxLocalFindFlags'],
      localNoteMark: ['./check-docx-visual-desktop.mjs', 'paperNoteFixtures', 'checkDocxLocalNoteMark'],
      localFindSpecial: ['./check-docx-visual-desktop.mjs', 'localFindFixtures', 'checkDocxLocalFindSpecial'],
      localGuardedReplace: ['./check-docx-visual-desktop.mjs', 'paperPermissionFixtures', 'checkDocxLocalGuardedReplace'],
      localGripStyles: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalGripStyles'],
      localSeamGrips: ['./check-docx-visual-desktop.mjs', 'localParagraphFixtures', 'checkDocxLocalSeamGrips'],
      localPlace: ['./check-docx-visual-desktop.mjs', 'paperInlineObjectFixtures', 'checkDocxLocalPlace'],
      basicShapes: ['./check-docx-shape-drawing-desktop.mjs','book','basicShapes'],
      shapeCorners: ['./check-docx-shape-drawing-desktop.mjs','book','shapeCorners'],
      shapeArrows: ['./check-docx-shape-drawing-desktop.mjs','book','shapeArrows'],
      shapeMath: ['./check-docx-shape-drawing-desktop.mjs','book','shapeMath'],
      shapeStars: ['./check-docx-shape-drawing-desktop.mjs','book','shapeStars'],
      manualPicture: ['./check-docx-manual-picture-desktop.mjs','floatFixtures','manualPicture'],
      shapeLines: ['./check-docx-shape-drawing-desktop.mjs','book','shapeLines'],
      repeatDrawing: ['./check-docx-shape-drawing-desktop.mjs','guides','repeatDrawing'],
      titleCase: ['./check-docx-character-width-desktop.mjs','handbook','titleCase'],
      mixedCase: ['./check-docx-character-width-desktop.mjs','multilingual','mixedCase'],
      titleEnclose: ['./check-docx-east-layout-desktop.mjs','handbook','titleEnclose'],
      titleCombine: ['./check-docx-east-layout-desktop.mjs','handbook','titleCombine'],
      titleDouble: ['./check-docx-east-layout-desktop.mjs','handbook','titleDouble'],
      mixedEast: ['./check-docx-east-layout-desktop.mjs','typography','mixedEast'],
      mixedVertical: ['./check-docx-east-layout-desktop.mjs','typography','mixedVertical'],
      titleReading: ['./check-docx-character-width-desktop.mjs','handbook','titleReading'],
      mixedReading: ['./check-docx-character-width-desktop.mjs','typography','mixedReading'],
      titleScale: ['./check-docx-character-width-desktop.mjs','handbook','titleScale'],
      titleFit: ['./check-docx-character-width-desktop.mjs','handbook','titleFit'],
      titleBorder: ['./check-docx-character-width-desktop.mjs','handbook','titleBorder'],
      shapeFlowchart: ['./check-docx-shape-drawing-desktop.mjs','book','shapeFlowchart'],
      shapeCallout: ['./check-docx-shape-drawing-desktop.mjs','book','shapeCallout'],
      localShapeGallery: ['./check-docx-shape-gallery-desktop.mjs','galleryFixtures','checkShapeGallery'],
      localCropTop: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalCropTop'],
      localGroupParts: ['./check-docx-visual-desktop.mjs', 'paperShapeHitFixtures', 'checkDocxLocalGroupParts'],
      localPermissionTools: ['./check-docx-visual-desktop.mjs', 'paperPermissionFixtures', 'checkDocxLocalPermissionTools'],
      localNarrow: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalNarrow'],
      localSpacing: ['./check-docx-visual-desktop.mjs', 'localCharacterFixtures', 'checkDocxLocalSpacing'],
      localUpdateStyle: ['./check-docx-visual-desktop.mjs', 'localCharacterFixtures', 'checkDocxLocalUpdateStyle'],
      localCountMargins: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalCountMargins'],
      localScripts: ['./check-docx-visual-desktop.mjs', 'localFindFixtures', 'checkDocxLocalScripts'],
      localClear: ['./check-docx-visual-desktop.mjs', 'localCharacterFixtures', 'checkDocxLocalClear'],
      localCutPaths: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxLocalCutPaths'],
      localCombined: ['./check-docx-visual-desktop.mjs', 'localCharacterFixtures', 'checkDocxLocalCombined'],
      localSizes: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalSizes'],
      localTableStyles: ['./check-docx-visual-desktop.mjs', 'localTableStyleFixtures', 'checkDocxLocalTableStyles'],
      localTableSizes: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxLocalTableSizes'],
      localLayoutDialog: ['./check-docx-visual-desktop.mjs', 'paperTableMoveScopeFixtures', 'checkDocxLocalLayoutDialog'],
      localBreakRules: ['./check-docx-visual-desktop.mjs', 'localParagraphFixtures', 'checkDocxLocalBreakRules'],
      localPagePositions: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalPagePositions'],
      localContexts: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalContexts'],
      localOutlineReturn: ['./check-docx-visual-desktop.mjs', 'localOutlineFixtures', 'checkDocxLocalOutlineReturn'],
      localSpecialClipboard: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxLocalSpecialClipboard'],
      localClipboardList: ['./check-docx-visual-desktop.mjs', 'localClipboardListFixtures', 'checkDocxLocalClipboardList'],
      localOverlayModes: ['./check-docx-visual-desktop.mjs', 'localOverlayFixtures', 'checkDocxLocalOverlayModes'],
      localNavigationEdit: ['./check-docx-visual-desktop.mjs', 'localNavigationEditFixtures', 'checkDocxLocalNavigationEdit'],
      localCjkBreaks: ['./check-docx-visual-desktop.mjs', 'localCharacterFixtures', 'checkDocxLocalCjkBreaks'],
      referenceAlignment: ['./check-docx-reference-alignment-desktop.mjs','referenceAlignmentFixtures','checkDocxReferenceAlignment'],
      viewAlignment: ['./check-docx-view-alignment-desktop.mjs','viewAlignmentFixtures','checkDocxViewAlignment'],
      surfaceAlignment: ['./check-docx-layout-alignment-desktop.mjs','surfaceAlignmentFixtures','checkDocxSurfaceAlignment'],
      layoutAlignment: ['./check-docx-layout-alignment-desktop.mjs','layoutAlignmentFixtures','checkDocxLayoutAlignment'],
      topPaintOptions: ['./check-docx-painter-alignment-desktop.mjs','paintOptionFixtures','checkDocxPaintOptions'],
      manuscriptAlignment: ['./check-docx-context-alignment-desktop.mjs','manuscriptAlignmentFixtures','manuscriptAlignment'],
      controlAlignment: ['./check-docx-context-alignment-desktop.mjs','controlAlignmentFixtures','controlAlignment'],
      insertAlignment: ['./check-docx-context-alignment-desktop.mjs','insertAlignmentFixtures','insertAlignment'],
      topPainterAlignment: ['./check-docx-painter-alignment-desktop.mjs','painterAlignmentFixtures','checkDocxPainterAlignment'],
      topTableAlignment: ['./check-docx-table-alignment-desktop.mjs','tableAlignmentFixtures','checkDocxTableAlignment'],
      paragraphLayoutAlignment: ['./check-docx-context-alignment-desktop.mjs','paragraphLayoutAlignmentFixtures','paragraphLayoutAlignment'],
      equationAlignment: ['./check-docx-context-alignment-desktop.mjs','equationAlignmentFixtures','equationAlignment'],
      textBoxAlignment: ['./check-docx-context-alignment-desktop.mjs','textBoxAlignmentFixtures','textBoxAlignment'],
      pictureTone: ['./check-docx-picture-effects-desktop.mjs','fixtures','pictureTone'],
      pictureLight: ['./check-docx-picture-effects-desktop.mjs','fixtures','pictureLight'],
      pictureContrast: ['./check-docx-picture-effects-desktop.mjs','fixtures','pictureContrast'],
      pictureOutline: ['./check-docx-picture-effects-desktop.mjs','fixtures','pictureOutline'],
      pictureSizeDialog: ['./check-docx-picture-effects-desktop.mjs','fixtures','pictureSizeDialog'],
      pictureDepth: ['./check-docx-picture-effects-desktop.mjs','fixtures','pictureDepth'],
      pictureReflection: ['./check-docx-picture-effects-desktop.mjs','fixtures','pictureReflection'],
      pictureAlpha: ['./check-docx-picture-effects-desktop.mjs','fixtures','pictureAlpha'],
      wordCharacteristics: ['./check-docx-linked-settings-desktop.mjs','registerFiles','wordCharacteristics'],
      retainedMedia: ['./check-docx-linked-settings-desktop.mjs','mediaFiles','retainedMedia'],
      legacyFields: ['./check-docx-legacy-field-copy-desktop.mjs','files','legacyFields'],
      referencedIndex: ['./check-docx-referenced-index-desktop.mjs','files','index'],
      scriptFonts: ['./check-docx-script-fonts-desktop.mjs','files','mixedFonts'],
      directTheme: ['./check-docx-theme-desktop.mjs','directFiles','direct'],
      surfaceColors: ['./check-docx-border-surfaces-desktop.mjs','files','surfaces'],
      drawingEditions: ['./check-docx-drawing-editions-desktop.mjs','files','editions'],
      linkedFrames: ['./check-docx-linked-settings-desktop.mjs','framesFiles','linkedFrames'],
      linkedTransform: ['./check-docx-linked-settings-desktop.mjs','transformFiles','linkedTransform'],
      linkedHeader: ['./check-docx-linked-settings-desktop.mjs','headerFiles','linkedHeader'],
      displayIme: ['./check-docx-native-displays-desktop.mjs','files','displayIme'],
      nativeReconversion: ['./check-docx-native-displays-desktop.mjs','files','nativeReconversion'],
      textExtensions: ['./check-docx-text-extensions-desktop.mjs','fixtures','textExtensions'],
      vectorRepair: ['./check-docx-picture-sources-desktop.mjs','vectorFiles','vectorRepair'],
      pictureSources: ['./check-docx-picture-sources-desktop.mjs','fixtures','pictureSources'],
      pictureRepair: ['./check-docx-picture-sources-desktop.mjs','fixtures','pictureRepair'],
      pictureCenterResize: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkCenterResize'],
      pictureRotatedHits: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkRotatedHits'],
      pictureQuickText: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkQuickText'],
      pictureQuickStrip: ['./check-docx-picture-paper-desktop.mjs','paperPictureFiles','checkQuickStrip'],
      presetArrows: ['./check-docx-preset-limits-desktop.mjs','guides','checkVerticalArrows'],
      presetPaths: ['./check-docx-preset-limits-desktop.mjs','guides','checkCompositePaths'],
      presetAxes: ['./check-docx-preset-limits-desktop.mjs','guides','checkPresetAxes'],
      mixedAlign: ['./check-docx-group-operations-desktop.mjs','shapes','mixedAlign'],
      iconTheme: ['./check-docx-vector-edit-desktop.mjs','vectorIconFixtures','iconTheme'],
      sharedIcons: ['./check-docx-vector-edit-desktop.mjs','vectorIconFixtures','sharedIcons'],
      artGallery: ['./check-docx-art-gallery-desktop.mjs','book','artGallery'],
      artPlacement: ['./check-docx-art-gallery-desktop.mjs','station','artPlacement'],
      lockedCoordinates: ['./check-docx-group-operations-desktop.mjs','lockedCanvas','lockedCoordinates'],
      customCoordinates: ['./check-docx-group-operations-desktop.mjs','customGuides','customCoordinates'],
      nestedMove: ['./check-docx-group-operations-desktop.mjs','nested','nestedMove'],
      groupCaption: ['./check-docx-group-operations-desktop.mjs','shapes','groupCaption'],
      mixedGroup: ['./check-docx-group-operations-desktop.mjs','shapes','mixedGroup'],
      pictureGroup: ['./check-docx-group-operations-desktop.mjs','images','pictureGroup'],
      pictureReferences: ['./check-docx-picture-arrange-desktop.mjs','fixtures','checkPictureReferences'],
      pictureSizes: ['./check-docx-picture-arrange-desktop.mjs','fixtures','checkPictureSizes'],
      pictureStacks: ['./check-docx-picture-arrange-desktop.mjs','fixtures','checkPictureLayers'],
      pictureGrid: ['./check-docx-picture-arrange-desktop.mjs','fixtures','checkPictureGrid'],
      pictureArrangement: ['./check-docx-picture-arrange-desktop.mjs','fixtures','checkPictureArrangement'],
      pictureCropAlignment: ['./check-docx-picture-alignment-desktop.mjs','pictureCropAlignmentFixtures','pictureCropAlignment'],
      pictureStyleAlignment: ['./check-docx-picture-alignment-desktop.mjs','pictureStyleAlignmentFixtures','pictureStyleAlignment'],
      pictureWrapAlignment: ['./check-docx-picture-alignment-desktop.mjs','pictureWrapAlignmentFixtures','pictureWrapAlignment'],
      topEffects: ['./check-docx-controls-desktop.mjs', 'effectFixtures', 'topEffects'],
      topFontEffectsD027: ['./check-docx-controls-desktop.mjs', 'effectFixtures', 'topFontEffectsD027'],
      topInventory: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topInventory'],
      topFootSteps: ['./check-docx-controls-desktop.mjs', 'noteFlowFixtures', 'topFootSteps'],
      topEndSteps: ['./check-docx-controls-desktop.mjs', 'noteFlowFixtures', 'topEndSteps'],
      topShade: ['./check-docx-controls-desktop.mjs', 'eastAsianFixtures', 'topShade'],
      topConversion: ['./check-docx-controls-desktop.mjs', 'localTypographyFixtures', 'topConversion'],
      topGlyph: ['./check-docx-controls-desktop.mjs', 'effectFixtures', 'topGlyph'],
      topBlankPair: ['./check-docx-controls-desktop.mjs', 'paperInsertFixtures', 'topBlankPair'],
      topSort: ['./check-docx-controls-desktop.mjs', 'sortFixtures', 'topSort'],
      topRhythm: ['./check-docx-controls-desktop.mjs', 'rhythmFixtures', 'topRhythm'],
      topReturn: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topReturn'],
      topUnits: ['./check-docx-controls-desktop.mjs', 'localTypographyFixtures', 'topUnits'],
      topCellFill: ['./check-docx-controls-desktop.mjs', 'localTableStyleFixtures', 'topCellFill'],
      topControlImage: ['./check-docx-controls-desktop.mjs', 'controlPictureFixtures', 'topControlImage'],
      topNewDraft: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topNewDraft'],
      topLayoutOptions: ['./check-docx-controls-desktop.mjs', 'eastAsianFixtures', 'topLayoutOptions'],
      topDraftPlus: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topDraftPlus'],
      topSetGallery: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topSetGallery'],
      topInkPage: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topInkPage'],
      topFitWidth: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topFitWidth'],
      topSectionFlow: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topSectionFlow'],
      topSeparators: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topSeparators'],
      topContentsPage: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topContentsPage'],
      topCapture: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topCapture'],
      topArrange: ['./check-docx-controls-desktop.mjs', 'paperFloatingFixtures', 'topArrange'],
      topTwoWindows: ['./check-docx-controls-desktop.mjs', 'localCompareFixtures', 'topTwoWindows'],
      topWindows: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topWindows'],
      topQuickPrint: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topQuickPrint'],
      topLocalDiagrams: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topLocalDiagrams'],
      topFigures: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topFigures'],
      topPaint: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topPaint'],
      topStops: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topStops'],
      topSortKeys: ['./check-docx-controls-desktop.mjs', 'localWordFixtures', 'topSortKeys'],
      topSplitKeyboard: ['./check-docx-top-desktop.mjs','localWordFixtures','checkDocxTopSplitKeyboard'],
      ...Object.fromEntries(['initialRestore','initialMargin'].map(name=>[name,
        ['./check-docx-drop-cap-desktop.mjs','samples','dropVariants']])),
      cjkBoundary: ['./check-docx-text-breaks-desktop.mjs','kinsokuFiles','checkCjkBoundary'],
      latinWords: ['./check-docx-text-breaks-desktop.mjs','bidirectionalFiles','checkLatinWords'],
      quickForms: ['./check-docx-bookmark-places-desktop.mjs','book','checkDocParts'],
      quickText: ['./check-docx-bookmark-places-desktop.mjs','book','checkDocParts'],
      localDocParts: ['./check-docx-bookmark-places-desktop.mjs','form','checkDocParts'],
      savedDocParts: ['./check-docx-bookmark-places-desktop.mjs','library','checkDocParts'],
      bookmarkPlaces: ['./check-docx-bookmark-places-desktop.mjs','book','checkBookmarkPlaces'],
      referencePlaces: ['./check-docx-bookmark-places-desktop.mjs','reference','checkBookmarkPlaces'],
      mixedDirections: ['./check-docx-paragraph-directions-desktop.mjs','mixed','mixedDirections'],
      webNavigation: ['./check-docx-tools-views-desktop.mjs','book','webNavigation'],
      ...Object.fromEntries(['toolsMixed','toolsEast'].map(name=>[name,
        ['./check-docx-tools-views-desktop.mjs','mixed','toolsView']])),
      proofContext: ['./check-docx-tools-proofing-desktop.mjs','samples','proofContext'],
      ...Object.fromEntries(['toolsSpell','toolsGrammar','toolsSpacing','toolsShift'].map(name=>[name,
        ['./check-docx-tools-proofing-desktop.mjs','samples','toolsProofing']])),
      topSpellCheck: ['./check-docx-proofing-desktop.mjs','proofingFixtures','checkDocxTopSpellCheck'],
      topOriginalMarkup: ['./check-docx-top-desktop.mjs', 'countRevisionFixtures', 'checkDocxTopOriginalMarkup'],
      topStyleAlignment: ['./check-docx-named-styles-desktop.mjs','namedStyleFixtures','checkDocxStyleAlignment'],
      topRevisionScopes: ['./check-docx-top-desktop.mjs', 'countRevisionFixtures', 'checkDocxTopRevisionScopes'],
      topAccept: ['./check-docx-top-desktop.mjs', 'countRevisionFixtures', 'checkDocxTopAccept'],
      topCountMultilingual: ['./check-docx-top-desktop.mjs', 'topCountLanguages', 'checkDocxTopCountMultilingual'],
      topCountRevision: ['./check-docx-top-desktop.mjs', 'countRevisionFixtures', 'checkDocxTopCountRevision'],
      topCountSelection: ['./check-docx-top-desktop.mjs', 'topSizeFixtures', 'checkDocxTopCountSelection'],
      topCount: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopCount'],
      topStyles: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopStyles'],
      topFindOptions: ['./check-docx-top-desktop.mjs', 'topFindFixtures', 'checkDocxTopFindOptions'],
      topSizeInputD011: ['./check-docx-top-desktop.mjs', 'topSizeInputD011Fixtures', 'checkDocxTopSizeInputD011'],
      topSizeMenuD008: ['./check-docx-top-desktop.mjs', 'topSizeMenuD008Fixtures', 'checkDocxTopSizeMenuD008'],
      topFoldD015: ['./check-docx-top-desktop.mjs', 'topFoldD015Fixtures', 'checkDocxTopFoldD015'],
      topSizeMenu: ['./check-docx-top-desktop.mjs', 'topSizeFixtures', 'checkDocxTopSizeMenu'],
      topSizeSteps: ['./check-docx-top-desktop.mjs', 'topSizeFixtures', 'checkDocxTopSizeSteps'],
      topFont: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopFont'],
      topSplit: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopSplit'],
      topBullets: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopBullets'],
      topMargins: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopMargins'],
      topBorders: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopBorders'],
      topPresets: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopPresets'],
      topNotes: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopNotes'],
      topAgent: ['./check-docx-top-desktop.mjs', 'agentOriginals', 'checkDocxTopAgent'],
      topHistory: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopHistory'],
      topRows: ['./check-docx-top-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxTopRows'],
      topParagraph: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopParagraph'],
      topComparisonReport: ['./check-docx-review-edits-desktop.mjs','reviewEditFixtures','checkDocxComparisonReport'],
      topCompare: ['./check-docx-review-edits-desktop.mjs','reviewEditFixtures','checkDocxComparison'],
      t002File: ['./check-docx-t002-desktop.mjs','t002Fixtures','checkDocxT002'],
      topOpenDocument: ['./check-docx-t005-desktop.mjs','t005Fixtures','checkT005OpenDocument'],
      t006Save: ['./check-docx-t006-desktop.mjs','t006SaveFixtures','checkDocxT006Save'],
      t007SaveAs: ['./check-docx-t007-desktop.mjs','t007SaveAsFixtures','checkDocxT007SaveAs'],
      coreJobT009: ['./check-docx-t009-desktop.mjs','t009Fixtures','checkDocxT009'],
      t010Print: ['./check-docx-t010-desktop.mjs','t010Fixtures','checkDocxT010'],
      t011History: ['./check-docx-t011-desktop.mjs','t011Fixtures','checkDocxT011'],
      t016Tabs: ['./check-docx-t016-desktop.mjs','t016Fixtures','checkDocxT016'],
      t017Overflow: ['./check-docx-t017-desktop.mjs','t017Fixtures','checkDocxT017'],
      t019Paint: ['./check-docx-t019-desktop.mjs','t019Fixtures','checkDocxT019'],
      t021Paste: ['./check-docx-t021-desktop.mjs','t021Fixtures','checkDocxT021'],
      t021Transfer: ['./check-docx-t021-desktop.mjs','transferFixtures','checkDocxT021Transfer'],
      t022PasteMenu: ['./check-docx-t022-desktop.mjs','t022Fixtures','checkDocxT022'],
      t023Special: ['./check-docx-t023-desktop.mjs','t023Fixtures','checkDocxT023'],
      t025Cut: ['./check-docx-t025-desktop.mjs','t025Fixtures','checkDocxT025'],
      t026Copy: ['./check-docx-t026-desktop.mjs','t026Fixtures','checkDocxT026'],
      t028Clear: ['./check-docx-t028-desktop.mjs','t028Fixtures','checkDocxT028'],
      t029FontInput: ['./check-docx-t029-desktop.mjs','t029Fixtures','checkDocxT029'],
      t030FontMenu: ['./check-docx-t030-desktop.mjs','t030Fixtures','checkDocxT030'],
      t033Grow: ['./check-docx-t033-desktop.mjs','t033Fixtures','checkDocxT033'],
      t036Formatting: ['./check-docx-t036-desktop.mjs','t036Fixtures','checkDocxT036'],
      t098Styles: ['./check-docx-t098-desktop.mjs','t098Fixtures','checkDocxT098'],
      t101Gallery: ['./check-docx-t101-desktop.mjs','t101Fixtures','checkDocxT101'],
      t101Actions: ['./check-docx-t101-actions-desktop.mjs','t101ActionFixtures','checkDocxT101Actions'],
      t155Presets: ['./check-docx-t155-desktop.mjs','t155Fixtures','checkDocxT155'],
      t156Top: ['./check-docx-t156-desktop.mjs','t156Fixtures','checkDocxT156'],
      t157Bottom: ['./check-docx-t157-desktop.mjs','t157Fixtures','checkDocxT157'],
      t158Left: ['./check-docx-width-desktop.mjs','sectionFiles','checkDocxT158'],
      t159Right: ['./check-docx-width-desktop.mjs','rightFiles','checkDocxT159'],
      t160Fields: ['./check-docx-width-desktop.mjs','sectionFiles','checkDocxT160'],
      t161Orientation: ['./check-docx-t161-desktop.mjs','t161Fixtures','checkDocxT161'],
      t162Paper: ['./check-docx-t162-desktop.mjs','t162Fixtures','checkDocxT162'],
      t163Columns: ['./check-docx-t163-desktop.mjs','t163Fixtures','checkDocxT163'],
      t165Setup: ['./check-docx-t165-desktop.mjs','t165Fixtures','checkDocxT165'],
      t166Binding: ['./check-docx-t166-desktop.mjs','t166Fixtures','checkDocxT166'],
      t047Marker: ['./check-docx-t047-desktop.mjs','t047Fixtures','checkDocxT047'],
      t049Color: ['./check-docx-t049-desktop.mjs','t049Fixtures','checkDocxT049'],
      t053Faces: ['./check-docx-t053-desktop.mjs','t053Fixtures','checkDocxT053'],
      t060Lists: ['./check-docx-t060-desktop.mjs','t060Fixtures','checkDocxT060'],
      t065Numbering: ['./check-docx-t065-desktop.mjs','t065Fixtures','checkDocxT065'],
      t064Outline: ['./check-docx-t064-desktop.mjs','t064Fixtures','checkDocxT064'],
      t068Indent: ['./check-docx-t068-desktop.mjs','t068Fixtures','checkDocxT068'],
      t071Marks: ['./check-docx-t071-desktop.mjs','t071Fixtures','checkDocxT071'],
      t075Align: ['./check-docx-t075-desktop.mjs','t075Fixtures','checkDocxT075'],
      t086Outline: ['./check-docx-t086-desktop.mjs','t086Fixtures','checkDocxT086'],
      t088Paragraph: ['./check-docx-t088-desktop.mjs','t088Fixtures','checkDocxT088'],
      t404Tabs: ['./check-docx-t404-desktop.mjs','t404Fixtures','checkDocxT404'],
      t405Width: ['./check-docx-t405-desktop.mjs','t405Fixtures','checkDocxT405'],
      t406Hit: ['./check-docx-t406-desktop.mjs','t406Fixtures','checkDocxT406'],
      t407Popups: ['./check-docx-t407-desktop.mjs','t407Fixtures','checkDocxT407'],
      t408Tools: ['./check-docx-t408-desktop.mjs','t408Fixtures','checkDocxT408'],
      t409Selection: ['./check-docx-t409-desktop.mjs','t409Fixtures','checkDocxT409'],
      t300Developer: ['./check-docx-t300-desktop.mjs','t300Fixtures','checkDocxT300'],
      t410Input: ['./check-docx-t410-desktop.mjs','t410Fixtures','checkDocxT410'],
      t411Commands: ['./check-docx-t411-desktop.mjs','t411Fixtures','checkDocxT411'],
      t412Reflow: ['./check-docx-t412-desktop.mjs','t412Fixtures','checkDocxT412'],
      t413Dock: ['./check-docx-t413-desktop.mjs','t413Fixtures','checkDocxT413'],
      t414Locks: ['./check-docx-t414-desktop.mjs','t414Fixtures','checkDocxT414'],
      t415Theme: ['./check-docx-t415-desktop.mjs','t415Fixtures','checkDocxT415'],
      t416Target: ['./check-docx-t416-desktop.mjs','t416Fixtures','checkDocxT416'],
      t417Agent: ['./check-docx-t417-desktop.mjs','t417Fixtures','checkDocxT417'],
      rqPaper: ['./check-docx-read-paper-desktop.mjs','readPaperFixtures','checkDocxReadPaper'],
      paperSelectionRace: ['./check-docx-read-paper-desktop.mjs','readPaperFixtures','checkSelectionRace'],
      paperContextClipboard: ['./check-docx-context-clipboard-desktop.mjs','contextClipboardFixtures','checkContextClipboard'],
      rqFonts: ['./check-docx-read-paper-desktop.mjs','readFontFixtures','checkDocxReadFonts'],
      t418Preview: ['./check-docx-t418-desktop.mjs','t418Fixtures','checkDocxT418'],
      topFiles: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopFiles'],
      topImages: ['./check-docx-top-desktop.mjs', 'topImageFixtures', 'checkDocxTopImages'],
      topBreaks: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopBreaks'],
      topReview: ['./check-docx-top-desktop.mjs', 'paperReviewNavigationFixtures', 'checkDocxTopReview'],
      topComments: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopComments'],
      topReplace: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopReplace'],
      topColumns: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopColumns'],
      topView: ['./check-docx-top-desktop.mjs', 'topViewFixtures', 'checkDocxTopView'],
      topStory: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopStory'],
      topEquation: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopEquation'],
      topCross: ['./check-docx-top-desktop.mjs', 'topCrossFixtures', 'checkDocxTopCross'],
      topMixed: ['./check-docx-top-desktop.mjs', 'mixedFontFixtures', 'checkDocxTopMixed'],
      topTabs: ['./check-docx-top-desktop.mjs', 'topTabFixtures', 'checkDocxTopTabs'],
      topLong: ['./check-docx-top-desktop.mjs', 'longTopFixtures', 'checkDocxTopLong'],
      topSelectionLink: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopSelectionLink'],
      topCrossEmphasis: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopCrossEmphasis'],
      topUnderline: ['./check-docx-top-desktop.mjs', 'topSizeFixtures', 'checkDocxTopUnderline'],
      topLineColor: ['./check-docx-top-desktop.mjs', 'topSizeFixtures', 'checkDocxTopLineColor'],
      topCharacterSpacing: ['./check-docx-top-desktop.mjs', 'topSizeFixtures', 'checkDocxTopCharacterSpacing'],
      topBoldMixed: ['./check-docx-top-desktop.mjs', 'mixedFontFixtures', 'checkDocxTopBoldMixed'],
      topScriptMixed: ['./check-docx-top-desktop.mjs', 'mixedFontFixtures', 'checkDocxTopScriptMixed'],
      topScript: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopScript'],
      topSectionMargins: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopSectionMargins'],
      topEndFlow: ['./check-docx-top-desktop.mjs', 'noteFlowFixtures', 'checkDocxTopEndFlow'],
      topFootFlow: ['./check-docx-top-desktop.mjs', 'noteFlowFixtures', 'checkDocxTopFootFlow'],
      topCountExtras: ['./check-docx-top-desktop.mjs', 'countExtraFixtures', 'checkDocxTopCountExtras'],
      topRibbon: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopRibbon'],
      topLinks: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopLinks'],
      topPanels: ['./check-docx-top-desktop.mjs', 'localWordFixtures', 'checkDocxTopPanels'],
      localRibbonHome: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalRibbonHome'],
      localRibbonPage: ['./check-docx-visual-desktop.mjs', 'localSectionFixtures', 'checkDocxLocalRibbonPage'],
      localRibbonPicture: ['./check-docx-visual-desktop.mjs', 'paperPictureFixtures', 'checkDocxLocalRibbonPicture'],
      localPictureEdges: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalPictureEdges'],
      localTablePager: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxLocalTablePager'],
      localRibbonFocus: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalRibbonFocus'],
      localLinkSelection: ['./check-docx-visual-desktop.mjs', 'localCharacterFixtures', 'checkDocxLocalLinkSelection'],
      localTableRange: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxLocalTableRange'],
      localQuickPreview: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalQuickPreview'],
      localKeyboardMenus: ['./check-docx-visual-desktop.mjs', 'localFindFixtures', 'checkDocxLocalKeyboardMenus'],
      localSearchOrigins: ['./check-docx-visual-desktop.mjs', 'localSearchOrigins', 'checkDocxLocalSearchOrigins'],
      localIrregularRanges: ['./check-docx-visual-desktop.mjs', 'localIrregularTables', 'checkDocxLocalIrregularRanges'],
      localUnequalColumns: ['./check-docx-visual-desktop.mjs', 'paperSectionColumnFixtures', 'checkDocxLocalUnequalColumns'],
      localControlBoundaries: ['./check-docx-visual-desktop.mjs', 'localBoundaryFixtures', 'checkDocxLocalControlBoundaries'],
      localListRanges: ['./check-docx-visual-desktop.mjs', 'paperListFixtures', 'checkDocxLocalListRanges'],
      localCrossTargets: ['./check-docx-visual-desktop.mjs', 'localTargetFixtures', 'checkDocxLocalCrossTargets'],
      localWholePages: ['./check-docx-visual-desktop.mjs', 'localWholeFixtures', 'checkDocxLocalWholePages'],
      localObjectAnchors: ['./check-docx-visual-desktop.mjs', 'paperFloatingFixtures', 'checkDocxLocalObjectAnchors'],
      localContentsPreview: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalContentsPreview'],
      localFooterLinks: ['./check-docx-visual-desktop.mjs', 'localWholeFixtures', 'checkDocxLocalFooterLinks'],
      localCropPositions: ['./check-docx-visual-desktop.mjs', 'localCropFixtures', 'checkDocxLocalCropPositions'],
      localGridModes: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalGridModes'],
      localCellLayout: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalCellLayout'],
      localTransposePreview: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalTransposePreview'],
      localContentsScope: ['./check-docx-visual-desktop.mjs', 'paperHeadingTreeFixtures', 'checkDocxLocalContentsScope'],
      localFontDiscovery: ['./check-docx-visual-desktop.mjs', 'localTypographyFixtures', 'checkDocxLocalFontDiscovery'],
      localFontSources: ['./check-docx-visual-desktop.mjs', 'localFontSourceFixtures', 'checkDocxLocalFontSources'],
      localCleanSelection: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalCleanSelection'],
      localCleanBoundaries: ['./check-docx-visual-desktop.mjs', 'localWordFixtures', 'checkDocxLocalCleanBoundaries'],
      localHeaderHeights: ['./check-docx-visual-desktop.mjs', 'paperTableScrollFixtures', 'checkDocxLocalHeaderHeights'],
      localCellInheritance: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxLocalCellInheritance'],
      localAutoFitWidths: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxLocalAutoFitWidths'],
      localSortRows: ['./check-docx-visual-desktop.mjs', 'paperCellEditingFixtures', 'checkDocxLocalSortRows'],
      localFormulaScope: ['./check-docx-visual-desktop.mjs', 'paperCellEditingFixtures', 'checkDocxLocalFormulaScope'],
      localTransferEdges: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalTransferEdges'],
      localGuardedCollection: ['./check-docx-visual-desktop.mjs', 'paperCollectedRangeFixtures', 'checkDocxLocalGuardedCollection'],
      localReplacementRevision: ['./check-docx-visual-desktop.mjs', 'localFindFixtures', 'checkDocxLocalReplacementRevision'],
      localFindStories: ['./check-docx-visual-desktop.mjs', 'localFindFixtures', 'checkDocxLocalFindStories'],
      localGoToAnchors: ['./check-docx-visual-desktop.mjs', 'localGoToFixtures', 'checkDocxLocalGoToAnchors'],
      localTablePen: ['./check-docx-visual-desktop.mjs', 'localTableStyleFixtures', 'checkDocxLocalTablePen'],
      localCellDirections: ['./check-docx-visual-desktop.mjs', 'paperTableHandleFixtures', 'checkDocxLocalCellDirections'],
      localSeparatorMenu: ['./check-docx-visual-desktop.mjs', 'paperInsertFixtures', 'checkDocxLocalSeparatorMenu'],
      localMirrorSpreads: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalMirrorSpreads'],
      localStoryFocus: ['./check-docx-visual-desktop.mjs', 'paperStoryFixtures', 'checkDocxLocalStoryFocus'],
      localPictureReplace: ['./check-docx-visual-desktop.mjs', 'paperInlineObjectFixtures', 'checkDocxLocalPictureReplace'],
      localBoxLayers: ['./check-docx-visual-desktop.mjs', 'paperLinkedBoxFixtures', 'checkDocxLocalBoxLayers'],
      localShapePlacement: ['./check-docx-visual-desktop.mjs', 'paperShapeAdjustmentFixtures', 'checkDocxLocalShapePlacement'],
      localOutlineChapters: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalOutlineChapters'],
      localOutlineContents: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalOutlineContents'],
      localPrintGuides: ['./check-docx-visual-desktop.mjs', 'paperFormatFixtures', 'checkDocxLocalPrintGuides'],
      localEquationCaption: ['./check-docx-visual-desktop.mjs', 'localObjectCaptionFixtures', 'checkDocxLocalEquationCaption'],
      localDateFields: ['./check-docx-visual-desktop.mjs', 'localDateFieldFixtures', 'checkDocxLocalDateFields'],
      localBuildingBlocks: ['./check-docx-visual-desktop.mjs', 'localGalleryFixtures', 'checkDocxLocalBuildingBlocks'],
      paperPasteResult: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperPasteResult'],
      paperGraphemes: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperGraphemes'],
      paperLigature: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperLigature'],
      paperWritingDirections: ['./check-docx-visual-desktop.mjs', 'paperWritingDirectionFixtures', 'checkDocxPaperWritingDirections'],
      paperWhitespace: ['./check-docx-visual-desktop.mjs', 'paperVisualFixtures', 'checkDocxPaperWhitespace'],
      multiCitation: ['./check-docx-reference-ribbon-desktop.mjs','citationFixtures','checkCitationSources'],
      bibliography: ['./check-docx-bibliography-desktop.mjs', 'bibliographyFixtures', 'checkDocxBibliography'],
      attachedTemplate: ['./check-docx-auxiliary-desktop.mjs','attachedTemplateFiles','checkAttachedTemplate'],
      masterReference: ['./check-docx-auxiliary-desktop.mjs','masterFiles','checkMasterReference'],
      auxiliary: ['./check-docx-auxiliary-desktop.mjs', 'wordAuxiliaryFixtures', 'checkDocxAuxiliary'],
      references: ['./check-docx-reference-entries-desktop.mjs', 'referenceEntryFixtures', 'checkDocxReferenceEntries'],
      contents: ['./check-docx-heading-contents-desktop.mjs', 'headingContentsFixtures', 'checkDocxHeadingContents'],
      find: ['./check-docx-find-desktop.mjs', 'findFixtures', 'checkDocxFind'],
    } : docxBatch === '39' ? {
      diagram: ['./check-docx-diagram-desktop.mjs', 'diagramFixtures', 'checkDocxDiagram'],
      annotations: ['./check-docx-caption-notes-desktop.mjs', 'captionNoteFixtures', 'checkDocxCaptionNotes'],
      typography: ['./check-docx-typography-desktop.mjs', 'typographyFixtures', 'checkDocxTypography'],
      inspection: ['./check-docx-inspection-desktop.mjs', 'wordInspectionFixtures', 'checkDocxInspection'],
      fieldcontext: ['./check-docx-field-context-desktop.mjs', 'fieldContextFixtures', 'checkDocxFieldContext'],
      fieldprofile: ['./check-docx-field-profile-desktop.mjs', 'fieldProfileFixtures', 'checkDocxFieldProfile'],
      history: ['./check-docx-history-desktop.mjs', 'historyFixtures', 'checkDocxHistory'],
    } : docxBatch === '40' ? {
      print: ['./check-docx-print-desktop.mjs', 'printFixtures', 'checkDocxPrint'],
      versions: ['./check-docx-versions-desktop.mjs', 'wordVersionFixtures', 'checkDocxVersions'],
      paired: ['./check-docx-paired-desktop.mjs', 'pairedFixtures', 'checkDocxPaired'],
      proofing: ['./check-docx-proofing-desktop.mjs', 'proofingFixtures', 'checkDocxProofing'],
      interactive: ['./check-docx-interactive-fields-desktop.mjs', 'interactiveFieldFixtures', 'checkDocxInteractiveFields'],
      directives: ['./check-docx-field-directives-desktop.mjs', 'fieldDirectiveFixtures', 'checkDocxFieldDirectives'],
      trilingual: ['./check-docx-trilingual-desktop.mjs', 'trilingualFixtures', 'checkDocxTrilingual'],
      mailmerge: ['./check-docx-mail-merge-desktop.mjs', 'mailMergeFixtures', 'checkDocxMailMerge'],
    } : docxBatch === '41' ? {
      textboxes: ['./check-docx-text-boxes-desktop.mjs', 'textBoxFixtures', 'checkDocxTextBoxes'],
      conformance: ['./check-docx-conformance-desktop.mjs', 'wordConformanceFixtures', 'checkDocxConformance'],
      headers: ['./check-docx-header-variants-desktop.mjs', 'wordHeaderVariantFixtures', 'checkDocxHeaderVariants'],
      legacyMedia: ['./check-docx-legacy-media-desktop.mjs', 'wordLegacyMediaFixtures', 'checkDocxLegacyMedia'],
      gridTable: ['./check-docx-grid-table-desktop.mjs', 'gridTableFixtures', 'checkDocxGridTable'],
      tableBorders: ['./check-docx-table-borders-desktop.mjs', 'tableBorderFixtures', 'checkDocxTableBorders'],
      themes: ['./check-docx-theme-desktop.mjs', 'themeFixtures', 'checkDocxTheme'],
      namedStyles: ['./check-docx-named-styles-desktop.mjs', 'namedStyleFixtures', 'checkDocxNamedStyles'],
      numbering: ['./check-docx-numbering-desktop.mjs', 'numberingFixtures', 'checkDocxNumbering'],
      strictStyleParts: ['./check-docx-named-styles-desktop.mjs', 'strictNewStyleFixtures', 'checkDocxStrictNewStyleParts'],
      linkedFields: ['./check-docx-linked-fields-desktop.mjs', 'linkedFieldFixtures', 'checkDocxLinkedFields'],
      database: ['./check-docx-database-desktop.mjs', 'databaseFixtures', 'checkDocxDatabase'],
      controls: ['./check-docx-control-design-desktop.mjs', 'controlDesignFixtures', 'checkDocxControlDesign'],
      geometry: ['./check-docx-group-geometry-desktop.mjs', 'wordGroupGeometryFixtures', 'checkDocxGroupGeometry'],
      watermark: ['./check-docx-watermark-desktop.mjs', 'watermarkFixtures', 'checkDocxWatermark'],
      recipientConflict: ['./check-docx-recipient-rules-desktop.mjs', 'invalidRecipientFixtures', 'checkInvalidRecipientBinding'],
      recipient: ['./check-docx-recipient-rules-desktop.mjs', 'recipientRuleFixtures', 'checkDocxRecipientRules'],
    } : docxBatch === '42' ? {
      ...(process.env.MOKREW_DOCX_SCENARIO==='flow417' ? {
        flow417: ['./check-docx-flow-desktop.mjs','flowFixtures','checkDocxFlow'],
      } : {}),
      coreKeepRules: ['./check-docx-break-constraints-desktop.mjs','breakFixtures','checkKeepRules'],
      corePageMarkers: ['./check-docx-break-constraints-desktop.mjs','breakFixtures','checkPageMarkers'],
      coreBreakCommands: ['./check-docx-break-constraints-desktop.mjs','breakCommandFixtures','checkBreakCommands'],
      coreMergeDetach: ['./check-docx-recipient-rules-desktop.mjs','mergeDetachFixtures','checkDocxMergeDetach'],
      coreFieldFormats: ['./check-docx-fields-desktop.mjs','formatFixtures','checkFieldFormats'],
      coreNoteOccupancy: ['./check-docx-note-pagination-desktop.mjs','occupancyFixtures','checkNoteOccupancy'],
      coreNoteTall: ['./check-docx-note-pagination-desktop.mjs','occupancyFixtures','checkNoteTall'],
      coreNoteScopes: ['./check-docx-note-pagination-desktop.mjs','scopesFixtures','checkNoteScopes'],
      blank: ['./check-docx-blank-desktop.mjs', 'blankDocxFixtures', 'checkDocxBlank'],
      versions: ['./check-docx-versions-desktop.mjs', 'wordVersionFixtures', 'checkDocxVersions'],
      reviewCount: ['./check-docx-review-count-desktop.mjs', 'reviewCountFixtures', 'checkDocxReviewCount'],
      selection: ['./check-docx-selection-desktop.mjs', 'selectionFixtures', 'checkDocxSelection'],
      draftRecovery: ['./check-docx-draft-recovery-desktop.mjs', 'draftRecoveryFixtures', 'checkDocxDraftRecovery'],
      sessionDraft: ['./check-docx-draft-recovery-desktop.mjs', 'draftRecoveryFixtures', 'checkDocxSessionDraft'],
      compatibility: ['./check-docx-legacy-layout-desktop.mjs', 'wordLegacyLayoutFixtures', 'checkDocxLegacyLayout'],
      vmlanchors: ['./check-docx-vml-anchors-desktop.mjs', 'wordVmlAnchorFixtures', 'checkDocxVmlAnchors'],
      pagination: ['./check-docx-field-pagination-desktop.mjs', 'fieldPaginationFixtures', 'checkDocxFieldPagination'],
      coreRoundtrip: ['./check-docx-core-desktop.mjs', 'coreFixtures', 'checkDocxCoreRoundtrip'],
      coreMacIme: ['./check-docx-core-desktop.mjs', 'historyFixtures', 'checkDocxSystemPinyin'],
      coreComposition: ['./check-docx-core-desktop.mjs', 'historyFixtures', 'checkDocxCoreComposition'],
      coreHistory: ['./check-docx-core-desktop.mjs', 'historyFixtures', 'checkDocxCoreHistory'],
      coreDependencies: ['./check-docx-core-desktop.mjs', 'dependencyFixtures', 'checkDocxCoreDependencies'],
      coreReflow: ['./check-docx-core-desktop.mjs', 'reflowFixtures', 'checkDocxCoreReflow'],
      coreReflowEdges: ['./check-docx-core-desktop.mjs', 'reflowEdgeFixtures','checkReflowEdges'],
      sharedCommand: ['./check-docx-shared-command-desktop.mjs', 'sharedCommandFixtures', 'checkDocxSharedCommand'],
      structure: ['./check-docx-structure-desktop.mjs', 'structureFixtures', 'checkDocxStructure'],
      pageStories: ['./check-docx-page-stories-desktop.mjs', 'pageStoryFixtures', 'checkDocxPageStories'],
      nativeNotes: ['./check-docx-note-ast-desktop.mjs', 'noteAstFixtures', 'checkDocxNoteAst'],
      cover: ['./check-docx-cover-page-desktop.mjs', 'coverPageFixtures', 'checkDocxCoverPage'],
      protectedCommands: ['./check-docx-protected-commands-desktop.mjs', 'protectedCommandFixtures', 'checkDocxProtectedCommands'],
      inspection: ['./check-docx-inspection-desktop.mjs', 'wordInspectionFixtures', 'checkDocxInspection'],
      assistance: ['./check-docx-review-assistance-desktop.mjs', 'reviewAssistanceFixtures', 'checkDocxReviewAssistance'],
      toolbarPins: ['./check-docx-toolbar-actions-desktop.mjs','toolbarFiles','checkPins'],
      toolbarBrush: ['./check-docx-painter-alignment-desktop.mjs','brushFixtures','checkPersistentPainter'],
      localWindowSplit: ['./check-docx-view-ribbon-desktop.mjs','longBook','checkLocalWindowSplit'],
      localCommandTargets: ['./check-docx-toolbar-actions-desktop.mjs','toolbarFiles','checkLocalCommandTargets'],
      toolbarSearch: ['./check-docx-toolbar-actions-desktop.mjs','toolbarFiles','checkCommandSelection'],
      nativeWordCreate: ['./check-docx-native-menu-desktop.mjs','createFixtures','checkCreate'],
      nativeWordFiles: ['./check-docx-native-menu-desktop.mjs','fixtures','checkFiles'],
      nativeWordLifecycle: ['./check-docx-native-menu-desktop.mjs','fixtures','checkLifecycle'],
      nativeWordMenu: ['./check-docx-native-menu-desktop.mjs','fixtures','checkMenus'],
      localScope: ['./check-docx-local-scope-desktop.mjs', 'localScopeFixtures', 'checkDocxLocalScope'],
      localWriting: ['./check-docx-local-writing-desktop.mjs', 'localWritingFixtures', 'checkLocalWriting'],
      localTextTable: ['./check-docx-local-text-table-desktop.mjs', 'localTextTableFixtures', 'checkLocalTextTable'],
      pencilActors: ['./check-docx-pencil-actors-desktop.mjs', 'pencilActorFixtures', 'checkPencilActors'],
      paperKeySteps: ['./check-docx-paper-keys-desktop.mjs', 'paperKeyStepFixtures', 'checkPaperKeySteps'],
      paperTailSave: ['./check-docx-paper-drafts-desktop.mjs', 'tailSaveFixtures', 'checkPaperTailSave'],
      paperTwoDrafts: ['./check-docx-paper-drafts-desktop.mjs', 'twoDraftFixtures', 'checkPaperTwoDrafts'],
      paperMixedStyles: ['./check-docx-paper-drafts-desktop.mjs', 'mixedStyleFixtures', 'checkPaperMixedStyles'],
      paperFirstLetter: ['./check-docx-paper-drafts-desktop.mjs', 'firstLetterFixtures', 'checkPaperFirstLetter'],
      paperCompoundLetters: ['./check-docx-paper-drafts-desktop.mjs', 'mixedStyleFixtures', 'checkPaperCompoundLetters'],
      paperReverseRuns: ['./check-docx-paper-ranges-desktop.mjs', 'mixedStyleFixtures', 'checkReverseRuns'],
      paperFloatWord: ['./check-docx-paper-ranges-desktop.mjs', 'wordRangeFixtures', 'checkFloatWord'],
      paperClusterSteps: ['./check-docx-paper-ranges-desktop.mjs', 'mixedStyleFixtures', 'checkClusterSteps'],
      paperGateBidi: ['./check-docx-paper-ranges-desktop.mjs', 'bidiFixtures', 'checkGateBidi'],
      paperPickWords: ['./check-docx-paper-ranges-desktop.mjs', 'wordPickFixtures', 'checkPickWords'],
      paperShortLine: ['./check-docx-paper-ranges-desktop.mjs', 'wordRangeFixtures', 'checkShortLine'],
      paperManualBoundary: ['./check-docx-paper-boundaries-desktop.mjs', 'longFixtures', 'checkManualBoundary'],
      paperListReturn: ['./check-docx-paper-boundaries-desktop.mjs', 'numberFixtures', 'checkListReturn'],
      paperDelayedLanding: ['./check-docx-paper-boundaries-desktop.mjs', 'longFixtures', 'checkDelayedLanding'],
      paperSelectionReturn: ['./check-docx-paper-boundaries-desktop.mjs', 'longFixtures', 'checkSelectionReturn'],
      paperThemeFocus: ['./check-docx-paper-boundaries-desktop.mjs', 'themeFocusFixtures', 'checkThemeFocus'],
      paperTransferDrag: ['./check-docx-paper-boundaries-desktop.mjs', 'transferFixtures', 'checkTransferDrag'],
      tablePageFlow: ['./check-docx-table-page-flow-desktop.mjs', 'tablePageFlowFixtures', 'checkTablePageFlow'],
      paperCutRange: ['./check-docx-paper-transfer-desktop.mjs', 'cutFixtures', 'checkCutRange'],
      paperStyleTransfer: ['./check-docx-paper-transfer-desktop.mjs', 'styleFixtures', 'checkStyleTransfer'],
      paperStyleDestinations: ['./check-docx-paper-transfer-desktop.mjs', 'styleFixtures', 'checkStyleDestinations'],
      paperPasteSwitch: ['./check-docx-paper-transfer-desktop.mjs', 'cutFixtures', 'checkPasteSwitch'],
      paperSpecialCancel: ['./check-docx-paper-transfer-desktop.mjs', 'cutFixtures', 'checkSpecialCancel'],
      paperLocalStyleReuse: ['./check-docx-paper-transfer-desktop.mjs', 'localStyleFixtures', 'checkLocalStyleReuse'],
      paperStyleOverrides: ['./check-docx-style-paste-desktop.mjs', 'stylePasteFixtures', 'checkStylePaste'],
      paperCardFollow: ['./check-docx-card-follow-desktop.mjs', 'cardFollowFixtures', 'checkCardFollow'],
      paperCardResolve: ['./check-docx-card-follow-desktop.mjs', 'cardFollowFixtures', 'checkCardResolve'],
      paperTrackFilter: ['./check-docx-edit-review-desktop.mjs', 'trackFilterFixtures', 'checkTrackFilter'],
      paperNoteLocate: ['./check-docx-note-flow-desktop.mjs', 'noteLocateFixtures', 'checkNoteLocate'],
      paperNoteNumber: ['./check-docx-note-flow-desktop.mjs', 'noteNumberFixtures', 'checkNoteNumber'],
      paperHeadingAfter: ['./check-docx-heading-after-desktop.mjs', 'afterFixtures', 'checkHeadingAfter'],
      paperHeadingHidden: ['./check-docx-heading-after-desktop.mjs', 'hiddenFixtures', 'checkHeadingHidden'],
      paperOverlapCopy: ['./check-docx-paper-transfer-desktop.mjs', 'overlapFixtures', 'checkOverlapCopy'],
      paperPromptAnswer: ['./check-docx-interactive-fields-desktop.mjs', 'interactiveFieldFixtures', 'checkPromptAnswer'],
      paperMergeReset: ['./check-docx-mail-merge-desktop.mjs', 'resetFixtures', 'checkMergeReset'],
      paperBrokenRef: ['./check-docx-interactive-fields-desktop.mjs', 'brokenRefFixtures', 'checkBrokenRef'],
      paperTripleDrag: ['./check-docx-band-edges-desktop.mjs', 'tripleDragFixtures', 'checkTripleDrag'],
      paperBandEdge: ['./check-docx-band-edges-desktop.mjs', 'bandEdgeFixtures', 'checkBandEdge'],
      paperCancelDrag: ['./check-docx-paper-boundaries-desktop.mjs', 'transferFixtures', 'checkCancelDrag'],
      paperMoveComment: ['./check-docx-comment-move-desktop.mjs', 'moveCommentFixtures', 'checkMoveComment'],
      paperNoteFlow: ['./check-docx-note-flow-desktop.mjs', 'noteFlowFixtures', 'checkNoteFlow'],
      paperTrackViews: ['./check-docx-edit-review-desktop.mjs', 'trackViewFixtures', 'checkTrackViews'],
      paperTrackSteps: ['./check-docx-edit-review-desktop.mjs', 'trackStepFixtures', 'checkTrackSteps'],
      paperRegionTransfer: ['./check-docx-region-transfer-desktop.mjs', 'regionTransferFixtures', 'checkRegionTransfer'],
      paperHeaderReturn: ['./check-docx-region-transfer-desktop.mjs', 'headerReturnFixtures', 'checkHeaderReturn'],
      paperFooterSearch: ['./check-docx-region-transfer-desktop.mjs', 'headerReturnFixtures', 'checkFooterSearch'],
      paperHeaderDefault: ['./check-docx-region-transfer-desktop.mjs', 'defaultHeaderFixtures', 'checkHeaderDefault'],
      paperFieldReference: ['./check-docx-region-transfer-desktop.mjs', 'fieldReferenceFixtures', 'checkFieldReference'],
      paperEmptyFooter: ['./check-docx-region-transfer-desktop.mjs', 'emptyFooterFixtures', 'checkEmptyFooter'],
      paperFormChoices: ['./check-docx-form-steps-desktop.mjs', 'formStepFixtures', 'checkFormChoices'],
      paperFormBreak: ['./check-docx-form-steps-desktop.mjs', 'formStepFixtures', 'checkFormBreak'],
      paperFormDate: ['./check-docx-form-steps-desktop.mjs', 'formStepFixtures', 'checkFormDate'],
      paperFormGuard: ['./check-docx-form-steps-desktop.mjs', 'formGuardFixtures', 'checkFormGuard'],
      paperControlEdges: ['./check-docx-control-boundaries-desktop.mjs','controlEdgeFixtures','checkControlEdges'],
      paperCrossGap: ['./check-docx-paper-boundaries-desktop.mjs', 'longFixtures', 'checkCrossGap'],
      paperKeepLineLanding: ['./check-docx-paper-boundaries-desktop.mjs', 'keepFixtures', 'checkKeepLineLanding'],
      paperColumnSteps: ['./check-docx-paper-boundaries-desktop.mjs', 'columnFixtures', 'checkColumnSteps'],
      paperSectionSteps: ['./check-docx-paper-boundaries-desktop.mjs', 'sectionFixtures', 'checkSectionSteps'],
      paperLineSeam: ['./check-docx-paper-drafts-desktop.mjs', 'lineSeamFixtures', 'checkPaperLineSeam'],
      paperZoomGlyphs: ['./check-docx-paper-drafts-desktop.mjs', 'zoomGlyphFixtures', 'checkPaperZoomGlyphs'],
      paperGuardedHits: ['./check-docx-visual-desktop.mjs', 'paperPermissionFixtures', 'checkDocxPaperGuardedHits'],
      paperSelectionHits: ['./check-docx-visual-desktop.mjs', 'localFindFixtures', 'checkDocxPaperSelectionHits'],
      handover: ['./check-docx-external-handover-desktop.mjs', 'handoverFixtures', 'checkDocxHandover'],
      reviewEdits: ['./check-docx-review-edits-desktop.mjs', 'reviewEditFixtures', 'checkDocxReviewEdits'],
      trackedMove: ['./check-docx-review-edits-desktop.mjs', 'reviewEditFixtures', 'checkDocxTrackedMove'],
    } : docxBatch === '43' ? {
      attachments: ['./check-docx-attachments-desktop.mjs', 'attachmentFixtures', 'checkDocxAttachments'],
      reviewers: ['./check-docx-reviewers-desktop.mjs', 'reviewerFixtures', 'checkDocxReviewers'],
      commentThreads: ['./check-docx-comment-threads-desktop.mjs', 'commentThreadFixtures', 'checkDocxCommentThreads'],
      stories: ['./check-docx-stories-desktop.mjs', 'wordStoryFixtures', 'checkDocxStories'],
      shapeGuides: ['./check-docx-shape-guides-desktop.mjs', 'wordShapeGuideFixtures', 'checkDocxShapeGuides'],
      diagramHierarchy: ['./check-docx-diagram-hierarchy-desktop.mjs', 'diagramHierarchyFixtures', 'checkDocxDiagramHierarchy'],
      transitional: ['./check-docx-transitional-records-desktop.mjs', 'wordTransitionalRecordFixtures', 'checkDocxTransitionalRecords'],
      inkPresentation: ['./check-docx-ink-presentation-desktop.mjs', 'inkPresentationFixtures', 'checkDocxInkPresentation'],
      ...(process.env.MOKREW_TEST_PRINTER ? { devicePrint: ['./check-docx-device-print-desktop.mjs', 'devicePrintFixtures', 'checkDocxDevicePrint'] } : {}),
    } : docxBatch === '44' ? {
      artBorders: ['./check-docx-annex-f-desktop.mjs', 'wordAnnexFArtFixtures', 'checkDocxAnnexFArt'],
      sourceLexicals: ['./check-docx-source-lexicals-desktop.mjs', 'wordSourceLexicalFixtures', 'checkDocxSourceLexicals'],
      wordArt: ['./check-docx-wordart-desktop.mjs', 'wordArtFixtures', 'checkDocxWordArt'],
      vectorIcons: ['./check-docx-vector-icons-desktop.mjs', 'vectorIconFixtures', 'checkDocxVectorIcons'],
      nativeGrouping: ['./check-docx-native-grouping-desktop.mjs', 'wordNativeGroupingFixtures', 'checkDocxNativeGrouping'],
    } : docxBatch === '45' ? {
      printFields: ['./check-docx-print-field-desktop.mjs', 'printFieldFixtures', 'checkDocxPrintFields'],
    } : {
      ...(process.env.MOKREW_DOCX_SCENARIO==='offlineFields' ? {
        offlineFields: ['./check-docx-field-views-desktop.mjs','offlineFiles','checkOfflineFields'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='threadSections' ? {
        threadSections: ['./check-docx-field-views-desktop.mjs','threadFiles','checkThreadSections'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='lockedViews' ? {
        lockedViews: ['./check-docx-field-views-desktop.mjs','lockedFiles','checkLockedViews'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='paritySheets' ? {
        paritySheets: ['./check-docx-print-parity-desktop.mjs','parityFiles','checkParitySheets'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='kinsokuGrid' ? {
        kinsokuGrid: ['./check-docx-text-breaks-desktop.mjs','kinsokuFiles','checkKinsokuGrid'],
      } : {}),
      ...(['paperBase','paperNote','paperWidth'].includes(process.env.MOKREW_DOCX_SCENARIO) ? {
        [process.env.MOKREW_DOCX_SCENARIO]: ['./check-docx-paper-causes-desktop.mjs','paperInputs','checkPaperCauses'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='printTargets' ? {
        printTargets: ['./check-docx-print-targets-desktop.mjs','targetFiles','checkPrintTargets'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='tabLine' ? {
        tabLine: ['./check-docx-text-breaks-desktop.mjs','tabAlignmentFiles','checkTabLine'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='bidirectionalHits' ? {
        bidirectionalHits: ['./check-docx-text-breaks-desktop.mjs','bidirectionalFiles','checkBidirectionalHits'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='floatFeedback' ? {
        floatFeedback: ['./check-docx-text-breaks-desktop.mjs','anchorFiles','checkFloatFeedback'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='fontCoverage' ? {
        fontCoverage: ['./check-docx-font-coverage-desktop.mjs','coverageFiles','checkFontCoverage'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='balancedColumns' ? {
        balancedColumns: ['./check-docx-balanced-columns-desktop.mjs','columnFiles','checkBalancedColumns'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='noteFragment' ? {
        noteFragment: ['./check-docx-note-fragment-desktop.mjs','attachmentFiles','checkNoteFragment'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='releasePage' ? {
        releasePage: ['./check-docx-viewport-desktop.mjs','releaseFiles','checkReleasePage'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='anchorContour' ? {
        anchorContour: ['./check-docx-text-breaks-desktop.mjs','anchorFiles','checkAnchorContour'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='chartMissingBook' ? {
        chartMissingBook: ['./check-docx-embedded-rejection-desktop.mjs','chartFiles','checkWithoutCalculation'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='runExtension' ? {
        runExtension: ['./check-docx-run-extension-desktop.mjs','runFiles','checkRunExtension'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='dualViewDraft' ? {
        dualViewDraft: ['./check-docx-shared-viewport-desktop.mjs','dualFiles','checkSharedViewport'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='printAfterClose' ? {
        printAfterClose: ['./check-docx-retained-print-desktop.mjs','printFiles','checkPrintLifetime'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='verticalTrial' ? {
        verticalTrial: ['./check-docx-vertical-trial-desktop.mjs','verticalFiles','checkVerticalTrial'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='routeBaseline' ? {
        routeBaseline: ['./check-docx-route-baseline-desktop.mjs','routeFiles','checkRouteBaseline'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='keepEnvelope' ? {
        keepEnvelope: ['./check-docx-paragraph-geometry-desktop.mjs','keepFiles','checkKeepEnvelope'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='rowEnvelope' ? {
        rowEnvelope: ['./check-docx-paragraph-geometry-desktop.mjs','nestedFiles','checkRowEnvelope'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='nestedEnvelope' ? {
        nestedEnvelope: ['./check-docx-paragraph-geometry-desktop.mjs','nestedFiles','checkNestedEnvelope'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='noteContinuation' ? {
        noteContinuation: ['./check-docx-note-pagination-desktop.mjs','occupancyFixtures','checkNoteContinuation'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='conditionalBranch' ? {
        conditionalBranch: ['./check-docx-paragraph-geometry-desktop.mjs','conditionalFiles','checkConditionalBranch'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='bookmarkEdges' ? {
        bookmarkEdges: ['./check-docx-paragraph-geometry-desktop.mjs','conditionalFiles','checkBookmarkEdges'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='orderedContinuation' ? {
        orderedContinuation: ['./check-docx-paragraph-geometry-desktop.mjs','orderedFiles','checkOrderedContinuation'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='formulaBoundary' ? {
        formulaBoundary: ['./check-docx-paragraph-geometry-desktop.mjs','numeratorFiles','checkFormulaBoundary'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='comparePagePaths' ? {
        comparePagePaths: ['./check-docx-continuation-desktop.mjs','checkpointFiles','checkPageCheckpoint'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='pageCheckpoint' ? {
        pageCheckpoint: ['./check-docx-continuation-desktop.mjs','checkpointFiles','checkPageCheckpoint'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='visibleBudget' ? {
        visibleBudget: ['./check-docx-continuation-desktop.mjs','flowFiles','checkVisibleBudget'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='mergedPageFlow' ? {
        mergedPageFlow: ['./check-docx-table-page-flow-desktop.mjs','tablePageFlowFixtures','checkMergedPageFlow'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='resumeTables' ? {
        resumeTables: ['./check-docx-resume-desktop.mjs','resumeFiles','checkResumeTables'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='resumeChain' ? {
        resumeChain: ['./check-docx-resume-desktop.mjs','resumeFiles','checkResumeChain'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='fieldFeedback' ? {
        fieldFeedback: ['./check-docx-field-feedback-desktop.mjs','fieldPaginationFixtures','checkWordFieldFeedback'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='numberInvalidation' ? {
        numberInvalidation: ['./check-docx-restarted-pages-desktop.mjs','numberFixtures','checkNumberInvalidation'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='fontTasks' ? {
        fontTasks: ['./check-docx-font-tasks-desktop.mjs','fontTaskFiles','checkFontTasks'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='crossPageSelection' ? {
        crossPageSelection: ['./check-docx-cross-page-selection-desktop.mjs','crossPageFiles','checkCrossPageSelection'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='storyAddresses' ? {
        storyAddresses: ['./check-docx-story-addresses-desktop.mjs','storyAddressFiles','checkStoryAddresses'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='parallelOutput' ? {
        parallelOutput: ['./check-docx-progress-desktop.mjs','progressFiles','checkWordParallelOutput'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='sourceChanges' ? {
        sourceChanges: ['./check-docx-source-changes-desktop.mjs','edgeSourceFiles','checkSourceChanges'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='permissionEdges' ? {
        permissionEdges: ['./check-docx-source-changes-desktop.mjs','edgePermissionFiles','checkPermissionEdges'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='ownerImages' ? {
        ownerImages: ['./check-docx-source-changes-desktop.mjs','edgeImageFiles','checkOwnerImages'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='fieldDigits' ? {
        fieldDigits: ['./check-docx-field-pagination-desktop.mjs','fieldPaginationFixtures','checkDocxFieldDigits'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='resumeStyles' ? {
        resumeStyles: ['./check-docx-resume-desktop.mjs','resumeStyleFiles','checkResumeStyles'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='wordProgress' ? {
        wordProgress: ['./check-docx-progress-desktop.mjs','progressFiles','checkWordProgress'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='wordProfile' ? {
        wordProfile: ['./check-docx-boundaries-desktop.mjs','boundaryFiles','checkWordLayoutProfile'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='wordBoundary' ? {
        wordBoundary: ['./check-docx-boundaries-desktop.mjs','boundaryFiles','checkWordBoundary'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='clusterBoundary' ? {
        clusterBoundary: ['./check-docx-boundaries-desktop.mjs','boundaryFiles','checkClusterBoundary'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='restartedPages' ? {
        restartedPages: ['./check-docx-restarted-pages-desktop.mjs','numberFixtures','checkRestartedPages'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='deletedAnchor' ? {
        deletedAnchor: ['./check-docx-deleted-anchor-desktop.mjs','certificate','checkDeletedAnchor'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='relayRevision' ? {
        relayRevision: ['./check-docx-relay-revisions-desktop.mjs','relayFiles','checkRelayDesktop'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='noteRevision' ? {
        noteRevision: ['./check-docx-note-revision-desktop.mjs','noteFiles','checkAddNote'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='storyRevisions' ? {
        storyRevisions: ['./check-docx-story-revisions-desktop.mjs','storyInputs','checkStoryRevisions'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='fieldRevisions' ? {
        fieldRevisions: ['./check-docx-field-revisions-desktop.mjs','fixtures','checkFieldRevisions'],
      } : {}),
      sourceAttributes: ['./check-docx-source-attributes-desktop.mjs', 'wordSourceAttributeFixtures', 'checkDocxSourceAttributes'],
      ...(process.env.MOKREW_DOCX_SCENARIO==='ownerRoundtrip' ? {
        ownerRoundtrip: ['./check-docx-owner-roundtrip-desktop.mjs', 'ownershipFiles', 'checkOwnerRoundtrip'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='interopReview' ? {
        interopReview: ['./check-docx-interop-desktop.mjs', 'interopFixtures', 'checkInteropReview'],
      } : {}),
      ...(process.env.MOKREW_DOCX_SCENARIO==='session417' ? {
        session417: ['./check-docx-session-desktop.mjs', 'sessionFixtures', 'checkSession417'],
      } : {}),
      astFidelity: ['./check-docx-ast-fidelity-desktop.mjs', 'astFidelityFixtures', 'checkDocxAstFidelity'],
      evidencePipeline: ['./check-docx-evidence-desktop.mjs', 'evidenceFixtures', 'checkDocxEvidence'],
      vendorExtension: ['./check-docx-vendor-extension-desktop.mjs', 'vendorExtensionFixtures', 'checkDocxVendorExtension'],
      ...(process.env.MOKREW_VOICEOVER_SIGNAL_DIR ? { voiceOver: ['./check-docx-voiceover-desktop.mjs', 'wordVoiceOverFixtures', 'checkDocxVoiceOver'] } : {}),
    };
    const scenario = process.env.MOKREW_DOCX_SCENARIO;
    assert.ok(!scenario || Object.hasOwn(modules, scenario), 'Unknown DOCX desktop scenario');
    for (const [path, fixtureExport, checkExport] of scenario ? [modules[scenario]] : Object.values(modules)) {
      const module = await import(path);
      for (const name of module[fixtureExport]) {
        copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'docx', name), join(project, name));
      }
      if (checkExport === 'checkPresetAxes') module.prepareAxisCopies(project);
      if (checkExport === 'checkDocxTopAgent' || checkExport === 'checkDocxT417') {
        copyFileSync(join(project, module.agentOriginals[0]), join(project, module.agentCopyName));
      }
      docxScenarios.push(module[checkExport]);
    }
  }
  if (docxBatch === '37' && (!process.env.MOKREW_DOCX_SCENARIO || process.env.MOKREW_DOCX_SCENARIO === 'tableLayout')) {
    const { makeWrappedRowSample } = await import('./check-docx-table-roundtrip-desktop.mjs');
    makeWrappedRowSample(project);
  }
  const docxSourceNames = ['docx-36-north-weir-package-ledger.docx', 'docx-37-canal-service-notice-strict.docx',
    'docx-38-intake-typography-log.docx', 'docx-39-west-reach-calibration-release.docx'];
  const docxInfrastructureName = 'sample1-infrastructure-e2e.docx';
  const docxBoundControlsName = 'sample1-content-controls-e2e.docx';
  if (docxBatch === '41' && (!process.env.MOKREW_DOCX_SCENARIO || process.env.MOKREW_DOCX_SCENARIO === 'controls')) {
    copyFileSync(join(mediaFixture, '__echoink_docx_e2e__', docxBoundControlsName), join(project, docxBoundControlsName));
  }
  if (docxBatch === '37' && (!process.env.MOKREW_DOCX_SCENARIO || process.env.MOKREW_DOCX_SCENARIO === 'paperNavigation')) {
    const { navContentsFixture } = await import('./check-docx-paper-assets-desktop.mjs');
    copyFileSync(join(mediaFixture, '__echoink_docx_e2e__', navContentsFixture), join(project, navContentsFixture));
  }
  if (docxSource) {
    for (const name of docxSourceNames) copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'docx', name), join(project, name));
    for (const name of [docxInfrastructureName, docxBoundControlsName]) copyFileSync(join(mediaFixture, '__echoink_docx_e2e__', name), join(project, name));
  }
  const savedChecklistSamples = process.env.MOKREW_CHECKLIST_SAVED;
  const xlsxScenarios = [];
  if (process.env.MOKREW_XLSX_SCENARIO) {
    const modules = {
      styles: ['./check-xlsx-styles-desktop.mjs', 'xlsxStyleFixtures', 'checkXlsxStyles'],
      styleContext: ['./check-xlsx-styles-desktop.mjs', 'xlsxStyleFixtures', 'checkXlsxStyleContext'],
      cellPaint: ['./check-xlsx-cell-paint-desktop.mjs', 'cellPaintFixtures', 'checkCellPaint'],
      cellEdges: ['./check-xlsx-cell-edges-desktop.mjs', 'cellEdgeFixtures', 'checkCellEdges'],
      fontPalette: ['./check-xlsx-font-palette-desktop.mjs', 'fontPaletteFixtures', 'checkXlsxFontPalette'],
      formatPickers: ['./check-xlsx-styles-desktop.mjs', 'xlsxStyleFixtures', 'checkXlsxFormatPickers'],
      quickFormat: ['./check-xlsx-styles-desktop.mjs', 'xlsxStyleFixtures', 'checkXlsxQuickFormat'],
      formulas: ['./check-xlsx-scalar-functions-desktop.mjs', 'xlsxFormulaFixtures', 'checkXlsxFormulas'],
      standardExamples: ['./check-xlsx-standard-catalog-desktop.mjs', 'xlsxStandardExampleFixtures', 'checkXlsxStandardExamples'],
      standardFamilies: ['./check-xlsx-standard-catalog-desktop.mjs', 'xlsxStandardFamilyFixtures', 'checkXlsxStandardFamilies'],
      standardStatistics: ['./check-xlsx-standard-catalog-desktop.mjs', 'xlsxStandardStatisticsFixtures', 'checkXlsxStandardStatistics'],
      coordinates: ['./check-xlsx-standard-catalog-desktop.mjs', 'xlsxCoordinateFormulaFixtures', 'checkXlsxCoordinateFormulas'],
      eastAsianFormulas: ['./check-xlsx-east-asian-formulas-desktop.mjs', 'eastAsianFormulaFixtures', 'checkXlsxEastAsianFormulas'],
      matrixFormulas: ['./check-xlsx-matrix-formulas-desktop.mjs', 'matrixFormulaFixtures', 'checkXlsxMatrixFormulas'],
      scientificFormulas: ['./check-xlsx-scientific-formulas-desktop.mjs', 'scientificFormulaFixtures', 'checkXlsxScientificFormulas'],
      structure: ['./check-xlsx-structure-desktop.mjs', 'xlsxStructureFixtures', 'checkXlsxStructure'],
      values: ['./check-xlsx-value-types-desktop.mjs', 'xlsxValueTypeFixtures', 'checkXlsxValueTypes'],
      packageOpc: ['./check-xlsx-package-desktop.mjs', 'xlsxPackageFixtures', 'checkXlsxPackage'],
      packageSecurity: ['./check-xlsx-package-security-desktop.mjs', 'xlsxPackageSecurityFixtures', 'checkXlsxPackageSecurity'],
      compatibility: ['./check-xlsx-compatibility-desktop.mjs', 'xlsxCompatibilityFixtures', 'checkXlsxCompatibility'],
      schema: ['./check-xlsx-schema-desktop.mjs', 'xlsxSchemaFixtures', 'checkXlsxSchema'],
      printing: ['./check-xlsx-print-desktop.mjs', 'xlsxPrintFixtures', 'checkXlsxPrint'],
      overflow: ['./check-xlsx-overflow-desktop.mjs', 'xlsxOverflowFixtures', 'checkXlsxOverflow'],
      tableRules: ['./check-xlsx-local-navigation-desktop.mjs', 'localFixtures', 'checkTableRules'],
      localNavigationTools: ['./check-xlsx-local-navigation-desktop.mjs', 'localFixtures', 'checkLocalTools'],
      localPaper: ['./check-xlsx-local-navigation-desktop.mjs', 'localPaperFixtures', 'checkLocalPaper'],
      localLocate: ['./check-xlsx-local-navigation-desktop.mjs', 'localLocateFixtures', 'checkLocalLocate'],
      viewControls: ['./check-xlsx-view-controls-desktop.mjs','viewControlFixtures','checkViewControls'],
      localViews: ['./check-xlsx-local-navigation-desktop.mjs', 'localFixtures', 'checkLocalViews'],
      localFormatting: ['./check-xlsx-local-navigation-desktop.mjs', 'localFixtures', 'checkLocalFormatting'],
      localRibbon: ['./check-xlsx-local-navigation-desktop.mjs', 'localFixtures', 'checkLocalRibbon'],
      localFilters: ['./check-xlsx-local-navigation-desktop.mjs', 'localFixtures', 'checkLocalFilters'],
      localBrush: ['./check-xlsx-local-navigation-desktop.mjs', 'localFixtures', 'checkLocalBrush'],
      localRules: ['./check-xlsx-local-navigation-desktop.mjs', 'localFixtures', 'checkLocalRules'],
      localNavigation: ['./check-xlsx-local-navigation-desktop.mjs', 'localFixtures', 'checkLocalNavigation'],
      localExperience: ['./check-xlsx-local-experience-desktop.mjs', 'localFixtures', 'checkLocalExperience'],
      workbench: ['./check-xlsx-workbench-desktop.mjs', 'xlsxWorkbenchFixtures', 'checkXlsxWorkbench'],
      editing: ['./check-xlsx-editing-desktop.mjs', 'xlsxEditingFixtures', 'checkXlsxEditing'],
      workbookDraft: ['./check-xlsx-editing-desktop.mjs', 'xlsxEditingFixtures', 'checkXlsxDraftLifecycle'],
      visualInput: ['./check-xlsx-visual-input-desktop.mjs', 'xlsxVisualInputFixtures', 'checkXlsxVisualInput'],
      visualGroup: ['./check-xlsx-visual-group-desktop.mjs', 'xlsxVisualGroupFixtures', 'checkXlsxVisualGroup'],
      visualMode: ['./check-xlsx-visual-mode-desktop.mjs', 'xlsxVisualModeFixtures', 'checkXlsxVisualMode'],
      visualReferences: ['./check-xlsx-visual-references-desktop.mjs', 'xlsxVisualReferenceFixtures', 'checkXlsxVisualReferences'],
      formulaAdjustments: ['./check-xlsx-visual-references-desktop.mjs', 'xlsxVisualReferenceFixtures', 'checkXlsxFormulaAdjustments'],
      visualCreate: ['./check-xlsx-visual-create-desktop.mjs', 'xlsxVisualCreateFixtures', 'checkXlsxVisualCreate'],
      visualMultiline: ['./check-xlsx-visual-multiline-desktop.mjs', 'xlsxVisualMultilineFixtures', 'checkXlsxVisualMultiline'],
      visualNavigation: ['./check-xlsx-visual-navigation-desktop.mjs', 'xlsxVisualNavigationFixtures', 'checkXlsxVisualNavigation'],
      visualTransfer: ['./check-xlsx-visual-transfer-desktop.mjs', 'xlsxVisualTransferFixtures', 'checkXlsxVisualTransfer'],
      frozenTransfer: ['./check-xlsx-visual-transfer-desktop.mjs', 'xlsxFrozenTransferFixtures', 'checkXlsxFrozenTransfer'],
      insertTransfer: ['./check-xlsx-visual-transfer-desktop.mjs', 'xlsxInsertTransferFixtures', 'checkXlsxInsertTransfer'],
      cellAxes: ['./check-xlsx-visual-transfer-desktop.mjs', 'xlsxCellAxisFixtures', 'checkXlsxCellAxes'],
      axisReorder: ['./check-xlsx-visual-transfer-desktop.mjs', 'xlsxAxisReorderFixtures', 'checkXlsxAxisReorder'],
      chartClipboard: ['./check-xlsx-chart-authoring-desktop.mjs', 'xlsxChartClipboardFixtures', 'checkXlsxChartClipboard'],
      chartParts: ['./check-xlsx-chart-authoring-desktop.mjs', 'chartAuthoringFixtures', 'checkXlsxChartParts'],
      visualTypes: ['./check-xlsx-visual-types-desktop.mjs', 'xlsxVisualTypesFixtures', 'checkXlsxVisualTypes'],
      visualMerge: ['./check-xlsx-visual-merge-desktop.mjs', 'xlsxVisualMergeFixtures', 'checkXlsxVisualMerge'],
      visualOverflow: ['./check-xlsx-visual-geometry-desktop.mjs', 'xlsxVisualOverflowFixtures', 'checkXlsxVisualOverflow'],
      visualDirection: ['./check-xlsx-visual-geometry-desktop.mjs', 'xlsxVisualDirectionFixtures', 'checkXlsxVisualDirection'],
      localeLayout: ['./check-xlsx-visual-geometry-desktop.mjs', 'xlsxLocaleLayoutFixtures', 'checkXlsxLocaleLayout'],
      visualGridlines: ['./check-xlsx-visual-geometry-desktop.mjs', 'xlsxVisualGridlinesFixtures', 'checkXlsxVisualGridlines'],
      visualDimensions: ['./check-xlsx-visual-geometry-desktop.mjs', 'xlsxVisualDimensionsFixtures', 'checkXlsxVisualDimensions'],
      autoFitContext: ['./check-xlsx-visual-geometry-desktop.mjs', 'xlsxAutoFitContextFixtures', 'checkXlsxAutoFitContext'],
      numericProperties: ['./check-xlsx-visual-geometry-desktop.mjs', 'xlsxVisualDimensionsFixtures', 'checkXlsxNumericProperties'],
      visualWrappedHeight: ['./check-xlsx-visual-geometry-desktop.mjs', 'xlsxVisualOverflowFixtures', 'checkXlsxWrappedHeight'],
      visualGestures: ['./check-xlsx-visual-gestures-desktop.mjs', 'xlsxVisualGestureFixtures', 'checkXlsxVisualGestures'],
      accessibleSelection: ['./check-xlsx-visual-geometry-desktop.mjs', 'xlsxAccessibleSelectionFixtures', 'checkXlsxAccessibleSelection'],
      visualScroll: ['./check-xlsx-visual-scroll-desktop.mjs', 'xlsxVisualScrollFixtures', 'checkXlsxVisualScroll'],
      dragAtWorksheetLimit: ['./check-xlsx-visual-scroll-desktop.mjs', 'xlsxSparseScrollFixtures', 'checkXlsxDragAtWorksheetLimit'],
      sheetPresence: ['./check-xlsx-presence-desktop.mjs', 'xlsxPresenceFixtures', 'checkXlsxPresence'],
      nativeViewport: ['./check-xlsx-paired-desktop.mjs', 'xlsxPairedFixtures', 'checkXlsxNativeViewport'],
      touchSelection: ['./check-xlsx-visual-scroll-desktop.mjs', 'xlsxVisualScrollFixtures', 'checkXlsxTouchSelection'],
      sparseScroll: ['./check-xlsx-visual-scroll-desktop.mjs', 'xlsxSparseScrollFixtures', 'checkXlsxSparseScroll'],
      visualTabs: ['./check-xlsx-visual-tabs-desktop.mjs', 'xlsxVisualTabFixtures', 'checkXlsxVisualTabs'],
      presets: ['./check-xlsx-preset-styles-desktop.mjs', 'xlsxPresetStyleFixtures', 'checkXlsxPresetStyles'],
      metadataFormulas: ['./check-xlsx-metadata-formulas-desktop.mjs', 'metadataFormulaFixtures', 'checkXlsxMetadataFormulas'],
      revisionHistory: ['./check-xlsx-revision-history-desktop.mjs', 'xlsxRevisionHistoryFixtures', 'checkXlsxRevisionHistory'],
      protection: ['./check-xlsx-protection-desktop.mjs', 'xlsxProtectionFixtures', 'checkXlsxProtection'],
      workbookWindows: ['./check-xlsx-workbook-windows-desktop.mjs', 'workbookWindowFixtures', 'checkWorkbookWindows'],
      pairedViews: ['./check-xlsx-paired-desktop.mjs', 'xlsxPairedFixtures', 'checkXlsxPaired'],
      toolEntries: ['./check-xlsx-tool-entries-desktop.mjs', 'toolEntryFixtures', 'checkToolEntries'],
      queryFilter: ['./check-xlsx-query-filter-desktop.mjs','queryFilterFixtures','checkQueryFilter'],
      splitImport: ['./check-xlsx-pane-controls-desktop.mjs','splitImportFixtures','checkSplitImport'],
      splitSelection: ['./check-xlsx-pane-controls-desktop.mjs','paneControlFixtures','checkSplitSelection'],
      ...(process.env.MOKREW_XLSX_SCENARIO==='frozenBoundaries' ? {
        frozenBoundaries: ['./check-xlsx-pane-controls-desktop.mjs','paneControlFixtures','checkFrozenBoundaries'],
      } : {}),
      paneControls: ['./check-xlsx-pane-controls-desktop.mjs','paneControlFixtures','checkPaneControls'],
      visualSplit: ['./check-xlsx-paired-desktop.mjs', 'xlsxPairedFixtures', 'checkXlsxSplit'],
      selectionInput: ['./check-xlsx-selection-input-desktop.mjs', 'xlsxSelectionInputFixtures', 'checkXlsxSelectionInput'],
      selectionConditions: ['./check-xlsx-selection-conditions-desktop.mjs', 'xlsxSelectionConditionFixtures', 'checkXlsxSelectionConditions'],
      selectionClipboard: ['./check-xlsx-selection-clipboard-desktop.mjs', 'xlsxSelectionClipboardFixtures', 'checkXlsxSelectionClipboard'],
      axisClipboard: ['./check-xlsx-selection-clipboard-desktop.mjs', 'xlsxAxisClipboardFixtures', 'checkXlsxAxisClipboard'],
      pasteSpecial: ['./check-xlsx-paste-special-desktop.mjs', 'xlsxPasteSpecialFixtures', 'checkXlsxPasteSpecial'],
      dispatchFill: ['./check-xlsx-fill-series-desktop.mjs', 'dispatchFillFixtures', 'checkDispatchFill'],
      reviewRanges: ['./check-xlsx-review-ranges-desktop.mjs','reviewRangesFixtures','checkReviewRanges'],
      querySampleConnection: ['./check-xlsx-query-sample-desktop.mjs','querySampleFixtures','checkQuerySampleConnection'],
      querySample: ['./check-xlsx-query-sample-desktop.mjs','querySampleFixtures','checkQuerySample'],
      queryRebind: ['./check-xlsx-query-rebind-desktop.mjs','queryRebindFixtures','checkQueryRebind'],
      zoom: ['./check-xlsx-zoom-desktop.mjs','zoomFixtures','checkZoom'],
      zoomGeometry: ['./check-xlsx-zoom-geometry-desktop.mjs','zoomGeometryFixtures','checkZoomGeometry'],
      zoomPersistence: ['./check-xlsx-zoom-persistence-desktop.mjs','zoomSaveFixtures','checkZoomSave'],
      taskPane: ['./check-xlsx-task-pane-desktop.mjs','taskPaneFixtures','checkTaskPane'],
      zoomSelection: ['./check-xlsx-zoom-selection-desktop.mjs','selectionZoomFixtures','checkSelectionZoom'],
      queryRetarget: ['./check-xlsx-query-retarget-desktop.mjs','queryRetargetFixtures','checkQueryRetarget'],
      queryOutputs: ['./check-xlsx-query-outputs-desktop.mjs','queryOutputsFixtures','checkQueryOutputs'],
      localQueries: ['./check-xlsx-local-queries-desktop.mjs','localQueryFixtures','checkLocalQueries'],
      subtotalUI: ['./check-xlsx-subtotal-desktop.mjs','subtotalFixtures','checkSubtotal'],
      outline: ['./check-xlsx-outline-desktop.mjs','outlineFixtures','checkOutline'],
      splitWizard: ['./check-xlsx-split-wizard-desktop.mjs','splitWizardFixtures','checkSplitWizard'],
      editLinks: ['./check-xlsx-edit-links-desktop.mjs','editLinksFixtures','checkEditLinks'],
      lookupEntry: ['./check-xlsx-lookup-entry-desktop.mjs','lookupEntryFixtures','checkLookupEntry'],
      consolidateUI: ['./check-xlsx-consolidate-desktop.mjs','consolidateFixtures','checkConsolidate'],
      validAlerts: ['./check-xlsx-validity-desktop.mjs','validationFixtures','checkValidationAlerts'],
      validConditions: ['./check-xlsx-validity-desktop.mjs','validationFixtures','checkValidationConditions'],
      validCircles: ['./check-xlsx-validity-desktop.mjs','validationFixtures','checkValidationCircles'],
      validLists: ['./check-xlsx-validity-desktop.mjs','validationFixtures','checkValidationLists'],
      validSource: ['./check-xlsx-validity-desktop.mjs','validationFixtures','checkValidationSource'],
      dateExchange: ['./check-xlsx-date-exchange-desktop.mjs', 'dateExchangeFixtures', 'checkDateExchange'],
      fillDirections: ['./check-xlsx-fill-options-desktop.mjs', 'fillControlsFixtures', 'checkFillDirections'],
      fillDialog: ['./check-xlsx-fill-options-desktop.mjs', 'fillControlsFixtures', 'checkFillDialog'],
      fillGrouped: ['./check-xlsx-fill-options-desktop.mjs', 'fillControlsFixtures', 'checkAcrossSheets'],
      fillSeries: ['./check-xlsx-fill-series-desktop.mjs', 'xlsxFillSeriesFixtures', 'checkXlsxFillSeries'],
      sheetReview: ['./check-xlsx-review-desktop.mjs', 'xlsxReviewFixtures', 'checkXlsxReview'],
      reviewMarker: ['./check-xlsx-review-desktop.mjs', 'xlsxReviewMarkerFixtures', 'checkXlsxReviewMarker'],
      reviewRibbon: ['./check-xlsx-review-desktop.mjs', 'xlsxReviewRibbonFixtures', 'checkXlsxReviewRibbon'],
      noteLayout: ['./check-xlsx-review-desktop.mjs', 'xlsxNoteLayoutFixtures', 'checkXlsxNoteLayout'],
      pivotFormulas: ['./check-xlsx-pivot-formulas-desktop.mjs', 'pivotFormulaFixtures', 'checkXlsxPivotFormulas'],
      sourceAttributes: ['./check-xlsx-source-attributes-desktop.mjs', 'xlsxSourceAttributeFixtures', 'checkXlsxSourceAttributes'],
      sourceElements: ['./check-xlsx-source-elements-desktop.mjs', 'xlsxSourceElementFixtures', 'checkXlsxSourceElements'],
      embeddedObjects: ['./check-xlsx-embedded-objects-desktop.mjs', 'xlsxEmbeddedObjectFixtures', 'checkXlsxEmbeddedObjects'],
      pivotMetadata: ['./check-xlsx-pivot-metadata-desktop.mjs', 'pivotMetadataFixtures', 'checkXlsxPivotMetadata'],
      standardParts: ['./check-xlsx-standard-parts-desktop.mjs', 'xlsxStandardPartFixtures', 'checkXlsxStandardParts'],
      printNavigation: ['./check-xlsx-print-navigation-desktop.mjs', 'xlsxPrintNavigationFixtures', 'checkXlsxPrintNavigation'],
      paginationParity: ['./check-xlsx-pagination-parity-desktop.mjs', 'xlsxPaginationParityFixtures', 'checkXlsxPaginationParity'],
      pageBoundaries: ['./check-xlsx-page-boundaries-desktop.mjs', 'xlsxPageBoundaryFixtures', 'checkXlsxPageBoundaries'],
      nativeWriteback: ['./check-xlsx-native-writeback-desktop.mjs', 'xlsxNativeWritebackFixtures', 'checkXlsxNativeWriteback'],
      ...(process.env.MOKREW_XLSX_SCENARIO==='session417' ? {
        session417: ['./check-xlsx-session-desktop.mjs', 'sessionFixtures', 'checkSession417'],
      } : {}),
      ...(process.env.MOKREW_XLSX_SCENARIO==='widthRevisions' ? {
        widthRevisions: ['./check-xlsx-width-revisions-desktop.mjs','widthFixtures','checkWidthRevisions'],
      } : {}),
      ...(process.env.MOKREW_XLSX_SCENARIO==='storage' ? {
        storage: ['./check-xlsx-storage-desktop.mjs','storageFixtures','checkStorage'],
      } : {}),
      ...(process.env.MOKREW_XLSX_SCENARIO==='workbookEvents' ? {
        workbookEvents: ['./check-xlsx-book-events-desktop.mjs','workbookEventFixtures','checkWorkbookEvents'],
      } : {}),
      ...(process.env.MOKREW_XLSX_SCENARIO==='ruleEvents' ? {
        ruleEvents: ['./check-xlsx-rule-events-desktop.mjs','ruleEventFixtures','checkRuleEvents'],
      } : {}),
      ...(process.env.MOKREW_XLSX_SCENARIO==='viewportRecycle' ? {
        viewportRecycle: ['./check-xlsx-viewport-recycling-desktop.mjs','recyclingFixtures','checkRecycling'],
      } : {}),
      ...(process.env.MOKREW_XLSX_SCENARIO==='handoff' ? {
        handoff: ['./check-xlsx-handoff-desktop.mjs','handoffFixtures','checkHandoff'],
      } : {}),
      ...(process.env.MOKREW_XLSX_SCENARIO==='valueLayout' ? {
        valueLayout: ['./check-xlsx-value-layout-desktop.mjs','layoutValueFixtures','checkValueLayout'],
      } : {}),
      ...(process.env.MOKREW_XLSX_SCENARIO==='derived' ? {
        derived: ['./check-xlsx-derived-desktop.mjs','derivedFixtures','checkDerived'],
      } : {}),
      ...(process.env.MOKREW_XLSX_SCENARIO==='linked' ? {
        linked: ['./check-xlsx-linked-desktop.mjs','linkedFixtures','checkLinked'],
      } : {}),
      ...(process.env.MOKREW_XLSX_SCENARIO==='evaluation' ? {
        evaluation: ['./check-xlsx-recalculation-desktop.mjs','spreadsheetEvaluationFixtures','checkSpreadsheetEvaluation'],
      } : {}),
      astPipeline: ['./check-xlsx-ast-pipeline-desktop.mjs', 'xlsxAstPipelineFixtures', 'checkXlsxAstPipeline'],
      revisionRender: ['./check-xlsx-revision-render-desktop.mjs', 'xlsxRevisionRenderFixtures', 'checkXlsxRevisionRender'],
      viewportRevision: ['./check-xlsx-revision-render-desktop.mjs', 'xlsxRevisionRenderFixtures', 'checkXlsxViewportRevision'],
      resourceRender: ['./check-xlsx-resource-render-desktop.mjs', 'xlsxResourceRenderFixtures', 'checkXlsxResourceRender'],
      coreCommands: ['./check-xlsx-core-commands-desktop.mjs', 'xlsxCoreCommandFixtures', 'checkXlsxCoreCommands'],
      tableEdit: ['./check-xlsx-table-edit-desktop.mjs','tableEditFixtures','checkTableEdit'],
      tableStyles: ['./check-xlsx-table-styles-desktop.mjs','tableStylesFixtures','checkTableStyles'],
      tableRecommendations: ['./check-xlsx-table-styles-desktop.mjs','tableStylesFixtures','checkTableRecommendations'],
      nameBoxRange: ['./check-xlsx-name-box-desktop.mjs','nameBoxFixtures','checkNameBoxRange'],
      frozenHandoff: ['./check-xlsx-frozen-handoff-desktop.mjs','frozenFixtures','checkFrozenHandoff'],
      diagramPaths: ['./check-xlsx-diagram-paths-desktop.mjs','diagramFixtures','checkFlowchart'],
      mindmapPaths: ['./check-xlsx-diagram-paths-desktop.mjs','diagramFixtures','checkMindmap'],
      bookGuard: ['./check-xlsx-book-guards-desktop.mjs','guardFixtures','checkBookGuard'],
      localMacros: ['./check-xlsx-book-guards-desktop.mjs','macroFixtures','checkLocalMacros'],
      watermarks: ['./check-xlsx-watermarks-desktop.mjs','watermarkFixtures','checkWatermarks'],
      picturePlacement: ['./check-xlsx-picture-placement-desktop.mjs','placementFixtures','checkPicturePlacement'],
      tilePlacement: ['./check-xlsx-picture-placement-desktop.mjs','placementFixtures','checkSheetBackground'],
      pictureGeometry: ['./check-xlsx-picture-geometry-desktop.mjs','pictureGeometryFixtures','checkPictureGeometry'],
      pictureCrop: ['./check-xlsx-picture-geometry-desktop.mjs','pictureGeometryFixtures','checkPictureCrop'],
      clearMenu: ['./check-xlsx-cell-strokes-desktop.mjs','strokeFixtures','checkClearMenu'],
      linePen: ['./check-xlsx-cell-strokes-desktop.mjs','strokeFixtures','checkLinePen'],
      clipboardSettings: ['./check-xlsx-clipboard-tools-desktop.mjs','clipboardToolFixtures','checkClipboardSettings'],
      clipboardPicture: ['./check-xlsx-clipboard-tools-desktop.mjs','clipboardToolFixtures','checkClipboardPicture'],
      painterOptions: ['./check-xlsx-painter-options-desktop.mjs','painterFixtures','checkPainterOptions'],
      tabTransfer: ['./check-xlsx-worksheet-transfer-desktop.mjs','xlsxWorksheetTransferFixtures','checkTabTransfer'],
      visibleClipboard: ['./check-xlsx-grid-fill-desktop.mjs','fillFixtures','checkVisibleClipboard'],
      fillHandles: ['./check-xlsx-grid-fill-desktop.mjs','fillFixtures','checkFillHandles'],
      fillSuggestion: ['./check-xlsx-grid-fill-desktop.mjs','fillFixtures','checkFillSuggestion'],
      drawingSelection: ['./check-xlsx-object-selection-desktop.mjs','drawingFixtures','checkDrawingSelection'],
      drawingPrintable: ['./check-xlsx-object-selection-desktop.mjs','drawingFixtures','checkDrawingPrintable'],
      drawingGroups: ['./check-xlsx-object-selection-desktop.mjs','drawingFixtures','checkDrawingGroups'],
      drawingAlignment: ['./check-xlsx-object-selection-desktop.mjs','drawingFixtures','checkDrawingAlignment'],
      searchControls: ['./check-xlsx-search-tabs-desktop.mjs','searchFixtures','checkSearchControls'],
      searchScope: ['./check-xlsx-search-tabs-desktop.mjs','searchFixtures','checkSearchScope'],
      stylesNamed: ['./check-xlsx-style-coordination-desktop.mjs','styleFixtures','checkStylesNamed'],
      stylesTables: ['./check-xlsx-style-coordination-desktop.mjs','styleFixtures','checkStylesTables'],
      rulesHighlights: ['./check-xlsx-conditional-menu-desktop.mjs','ruleFixtures','checkRulesHighlights'],
      rulesRanges: ['./check-xlsx-conditional-menu-desktop.mjs','ruleFixtures','checkRulesRanges'],
      rulesRanking: ['./check-xlsx-conditional-menu-desktop.mjs','ruleFixtures','checkRulesRanking'],
      rulesGallery: ['./check-xlsx-conditional-menu-desktop.mjs','ruleFixtures','checkRulesGallery'],
      rulesManager: ['./check-xlsx-conditional-menu-desktop.mjs','ruleFixtures','checkRulesManager'],
      statusValues: ['./check-xlsx-status-tools-desktop.mjs','statusFixtures','checkStatusValues'],
      statusGrouping: ['./check-xlsx-status-tools-desktop.mjs','statusFixtures','checkStatusGrouping'],
      statusView: ['./check-xlsx-status-tools-desktop.mjs','statusFixtures','checkStatusView'],
      tabEssentials: ['./check-xlsx-tab-actions-desktop.mjs','tabFixtures','checkTabEssentials'],
      tabMenus: ['./check-xlsx-tab-actions-desktop.mjs','tabFixtures','checkTabMenus'],
      tabDisplay: ['./check-xlsx-tab-actions-desktop.mjs','tabFixtures','checkTabDisplay'],
      tabPositions: ['./check-xlsx-tab-actions-desktop.mjs','tabFixtures','checkTabPositions'],
      tabNarrow: ['./check-xlsx-tab-actions-desktop.mjs','tabFixtures','checkTabNarrow'],
      axisSizing: ['./check-xlsx-axes-menu-desktop.mjs','axisFixtures','checkAxisSizing'],
      axisInsert: ['./check-xlsx-axes-menu-desktop.mjs','axisFixtures','checkAxisInsert'],
      axisRemove: ['./check-xlsx-axes-menu-desktop.mjs','axisFixtures','checkAxisRemove'],
      axisShift: ['./check-xlsx-axes-menu-desktop.mjs','axisFixtures','checkAxisShift'],
      axisVisible: ['./check-xlsx-axes-menu-desktop.mjs','axisFixtures','checkAxisVisible'],
      conversionMenu: ['./check-xlsx-conversions-desktop.mjs','conversionFixtures','checkConversionMenu'],
      caseMenu: ['./check-xlsx-conversions-desktop.mjs','conversionFixtures','checkCaseMenu'],
      cellSpacing: ['./check-xlsx-cell-alignment-desktop.mjs','alignmentFixtures','checkCellSpacing'],
      numberPalette: ['./check-xlsx-home-numbers-desktop.mjs','numberFixtures','checkNumberPalette'],
      numberDates: ['./check-xlsx-home-numbers-desktop.mjs','numberFixtures','checkNumberDates'],
      numberKinds: ['./check-xlsx-home-numbers-desktop.mjs','numberFixtures','checkNumberKinds'],
      clipboardCut: ['./check-xlsx-clipboard-tools-desktop.mjs','clipboardToolFixtures','checkClipboardCut'],
      clipboardBlock: ['./check-xlsx-clipboard-tools-desktop.mjs','clipboardToolFixtures','checkClipboardBlock'],
      clipboardModes: ['./check-xlsx-clipboard-tools-desktop.mjs','clipboardToolFixtures','checkClipboardModes'],
      mergeSettings: ['./check-xlsx-merge-actions-desktop.mjs','mergeActionFixtures','checkMergeSettings'],
      mergeRows: ['./check-xlsx-merge-actions-desktop.mjs','mergeActionFixtures','checkMergeRows'],
      mergeArea: ['./check-xlsx-merge-actions-desktop.mjs','mergeActionFixtures','checkMergeArea'],
      mergeConflict: ['./check-xlsx-merge-actions-desktop.mjs','mergeActionFixtures','checkMergeConflict'],
      cellStrokes: ['./check-xlsx-cell-strokes-desktop.mjs','strokeFixtures','checkCellStrokes'],
      cellAngle: ['./check-xlsx-cell-strokes-desktop.mjs','strokeFixtures','checkCellAngle'],
      shapeText: ['./check-xlsx-shape-text-desktop.mjs','shapeTextFixtures','checkShapeText'],
      pictureStyles: ['./check-xlsx-picture-styles-desktop.mjs','pictureStylesFixtures','checkPictureStyles'],
      imageBoundary: ['./check-xlsx-tool-boundary-desktop.mjs','toolBoundaryFixtures','checkImageBoundary'],
      toolBoundary: ['./check-xlsx-tool-boundary-desktop.mjs','toolBoundaryFixtures','checkToolBoundary'],
      pageImages: ['./check-xlsx-page-images-desktop.mjs', 'pageImagesFixtures', 'checkPageImages'],
      imageTables: ['./check-xlsx-image-tables-desktop.mjs', 'imageTableFixtures', 'checkImageTables'],
      localTools: ['./check-xlsx-local-tools-desktop.mjs', 'localToolsFixtures', 'checkLocalTools'],
      ribbonFit: ['./check-xlsx-ribbon-fit-desktop.mjs', 'ribbonFitFixtures', 'checkRibbonFit'],
      fileTools: ['./check-xlsx-file-tools-desktop.mjs', 'fileToolsFixtures', 'checkFileTools'],
      filePanel: ['./check-xlsx-file-panel-desktop.mjs', 'filePanelFixtures', 'checkFilePanel'],
      astEditor: ['./check-xlsx-ast-editor-desktop.mjs', 'xlsxAstEditorFixtures', 'checkXlsxAstEditor'],
      historyCleanup: ['./check-xlsx-history-cleanup-desktop.mjs', 'xlsxHistoryCleanupFixtures', 'checkXlsxHistoryCleanup'],
      foreignClipboard: ['./check-xlsx-foreign-clipboard-desktop.mjs', 'xlsxForeignClipboardFixtures', 'checkXlsxForeignClipboard'],
      authoredExtensions: ['./check-xlsx-authored-extensions-desktop.mjs', 'xlsxAuthoredExtensionFixtures', 'checkXlsxAuthoredExtensions'],
      pivotLinked: ['./check-xlsx-pivot-linked-desktop.mjs', 'pivotLinkedFixtures', 'checkXlsxPivotLinked'],
      cutRange: ['./check-xlsx-cut-range-desktop.mjs', 'xlsxCutRangeFixtures', 'checkXlsxCutRange'],
      worksheetBranches: ['./check-xlsx-worksheet-branches-desktop.mjs', 'branchFixtures', 'checkWorksheetBranches'],
      dataTypeIcons: ['./check-xlsx-data-icons-desktop.mjs', 'xlsxDataIconFixtures', 'checkXlsxDataIcons'],
      advancedFilter: ['./check-xlsx-advanced-filter-desktop.mjs','xlsxAdvancedFilterFixtures','checkXlsxAdvancedFilter'],
      filterPanel: ['./check-xlsx-filter-panel-desktop.mjs', 'xlsxFilterPanelFixtures', 'checkXlsxFilterPanel'],
      duplicateRows: ['./check-xlsx-duplicate-controls-desktop.mjs','duplicateFixtures','checkDupRows'],
      duplicateReport: ['./check-xlsx-duplicate-controls-desktop.mjs','duplicateFixtures','checkDupReport'],
      duplicateRules: ['./check-xlsx-duplicate-controls-desktop.mjs','duplicateFixtures','checkDupRules'],
      sortControls: ['./check-xlsx-sort-controls-desktop.mjs','xlsxSortControlsFixtures','checkXlsxSortControls'],
      dataRibbon: ['./check-xlsx-data-ribbon-desktop.mjs','xlsxDataRibbonFixtures','checkXlsxDataRibbon'],
      filterRefresh: ['./check-xlsx-filter-refresh-desktop.mjs', 'xlsxFilterRefreshFixtures', 'checkXlsxFilterRefresh'],
      dynamicArrays: ['./check-xlsx-dynamic-arrays-desktop.mjs', 'xlsxDynamicArraysFixtures', 'checkXlsxDynamicArrays'],
      spillInterop: ['./check-xlsx-spill-interop-desktop.mjs', 'xlsxSpillInteropFixtures', 'checkXlsxSpillInterop'],
      externalData: ['./check-xlsx-external-data-desktop.mjs', 'xlsxExternalDataFixtures', 'checkXlsxExternalData'],
      pivotRendering: ['./check-xlsx-pivot-rendering-desktop.mjs', 'pivotRenderingFixtures', 'checkXlsxPivotRendering'],
      pivotHierarchy: ['./check-xlsx-pivot-hierarchy-desktop.mjs', 'pivotHierarchyFixtures', 'checkXlsxPivotHierarchy'],
      pivotConnections: ['./check-xlsx-pivot-hierarchy-desktop.mjs', 'pivotConnectionFixtures', 'checkXlsxPivotConnections'],
      pivotGroups: ['./check-xlsx-pivot-rendering-desktop.mjs', 'pivotRenderingFixtures', 'checkXlsxPivotGroups'],
      findReplace: ['./check-xlsx-find-replace-desktop.mjs', 'xlsxFindReplaceFixtures', 'checkXlsxFindReplace'],
      validatedReplace: ['./check-xlsx-find-replace-desktop.mjs', 'xlsxValidatedReplaceFixtures', 'checkXlsxValidatedReplace'],
      analysisSources: ['./check-xlsx-analysis-source-desktop.mjs', 'xlsxAnalysisSourceFixtures', 'checkXlsxAnalysisSource'],
      smartFill: ['./check-xlsx-smart-fill-desktop.mjs', 'xlsxSmartFillFixtures', 'checkXlsxSmartFill'],
      chartAuthoring: ['./check-xlsx-chart-authoring-desktop.mjs', 'chartAuthoringFixtures', 'checkXlsxChartAuthoring'],
      lexicalArrays: ['./check-xlsx-lexical-arrays-desktop.mjs', 'xlsxLexicalArraysFixtures', 'checkXlsxLexicalArrays'],
      csvImport: ['./check-xlsx-csv-import-desktop.mjs', 'xlsxCsvImportFixtures', 'checkXlsxCsvImport'],
      pasteAll: ['./check-xlsx-paste-all-desktop.mjs', 'xlsxPasteAllFixtures', 'checkXlsxPasteAll'],
      chartViewport: ['./check-xlsx-chart-viewport-desktop.mjs', 'xlsxChartViewportFixtures', 'checkXlsxChartViewport'],
      retainedPictures: ['./check-xlsx-retained-pictures-desktop.mjs','retainedPictureFixtures','checkRetainedPictures'],
      retainedDrawings: ['./check-xlsx-retained-drawings-desktop.mjs','retainedDrawingFixtures','checkRetainedDrawings'],
      nativeShapes: ['./check-xlsx-native-shapes-desktop.mjs', 'nativeShapeFixtures', 'checkXlsxNativeShapes'],
      formControls: ['./check-xlsx-form-controls-desktop.mjs', 'formCheckboxFixtures', 'checkXlsxFormControls'],
      camera: ['./check-xlsx-camera-desktop.mjs', 'cameraFixtures', 'checkXlsxCamera'],
      worksheetAttachments: ['./check-xlsx-worksheet-attachments-desktop.mjs', 'worksheetAttachmentFixtures', 'checkXlsxWorksheetAttachments'],
      chartDashboard: ['./check-xlsx-chart-dashboard-desktop.mjs', 'chartDashboardFixtures', 'checkXlsxChartDashboard'],
      formulaSteps: ['./check-xlsx-formula-steps-desktop.mjs', 'xlsxFormulaStepsFixtures', 'checkXlsxFormulaSteps'],
      formulaGroups: ['./check-xlsx-formula-groups-desktop.mjs', 'xlsxFormulaGroupFixtures', 'checkXlsxFormulaGroups'],
      sheetFinancial: ['./check-xlsx-sheet-financial-desktop.mjs', 'xlsxSheetFinancialFixtures', 'checkXlsxSheetFinancial'],
      financialErrors: ['./check-xlsx-financial-errors-desktop.mjs', 'xlsxFinancialErrorFixtures', 'checkXlsxFinancialErrors'],
      spelling: ['./check-xlsx-spelling-desktop.mjs', 'xlsxSpellingFixtures', 'checkXlsxSpelling'],
      localCube: ['./check-xlsx-local-cube-desktop.mjs', 'xlsxLocalCubeFixtures', 'checkXlsxLocalCube'],
      rtd: ['./check-xlsx-rtd-desktop.mjs', 'rtdFixtures', 'checkXlsxRtd'],
      solver: ['./check-xlsx-solver-desktop.mjs', 'xlsxSolverFixtures', 'checkXlsxSolver'],
      pivotRevision: ['./check-xlsx-pivot-revision-desktop.mjs', 'xlsxPivotRevisionFixtures', 'checkXlsxPivotRevision'],
      pivotDateGroups: ['./check-xlsx-pivot-date-groups-desktop.mjs', 'xlsxPivotDateGroupFixtures', 'checkXlsxPivotDateGroups'],
      slicerExchange: ['./check-xlsx-slicer-exchange-desktop.mjs', 'slicerExchangeFixtures', 'checkSlicerExchange'],
      slicerChoices: ['./check-xlsx-slicer-choices-desktop.mjs', 'slicerChoicesFixtures', 'checkSlicerChoices'],
      pivotSlicerInsert: ['./check-xlsx-pivot-slicer-insertion-desktop.mjs', 'xlsxPivotSlicerInsertionFixtures', 'checkXlsxPivotSlicerInsertion'],
      pivotSlicerFilter: ['./check-xlsx-pivot-slicer-filter-desktop.mjs', 'xlsxPivotSlicerFilterFixtures', 'checkXlsxPivotSlicerFilter'],
      pivotTimeline: ['./check-xlsx-pivot-timeline-desktop.mjs', 'xlsxPivotTimelineFixtures', 'checkXlsxPivotTimeline'],
      worksheetTransfer: ['./check-xlsx-worksheet-transfer-desktop.mjs', 'xlsxWorksheetTransferFixtures', 'checkXlsxWorksheetTransfer'],
      chartSheet: ['./check-xlsx-chart-sheet-desktop.mjs', 'xlsxChartSheetFixtures', 'checkXlsxChartSheet'],
      compoundRevisions: ['./check-xlsx-compound-revisions-desktop.mjs', 'xlsxCompoundRevisionFixtures', 'checkXlsxCompoundRevisions'],
      movedReferences: ['./check-xlsx-moved-references-desktop.mjs', 'xlsxMovedReferenceFixtures', 'checkXlsxMovedReferences'],
      miniCharts: ['./check-xlsx-mini-charts-desktop.mjs', 'miniChartFixtures', 'checkXlsxMiniCharts'],
      directionalCells: ['./check-xlsx-directional-cells-desktop.mjs', 'xlsxDirectionalCellFixtures', 'checkXlsxDirectionalCells'],
      whatIf: ['./check-xlsx-what-if-desktop.mjs', 'xlsxWhatIfFixtures', 'checkXlsxWhatIf'],
      sheetDistribution: ['./check-xlsx-sheet-distribution-desktop.mjs', 'xlsxSheetDistributionFixtures', 'checkXlsxSheetDistribution'],
      worksheetImages: ['./check-xlsx-worksheet-images-desktop.mjs', 'worksheetImageFixtures', 'checkXlsxWorksheetImages'],
      worksheetImageHit: ['./check-xlsx-worksheet-images-desktop.mjs', 'worksheetImageHitFixtures', 'checkXlsxWorksheetImageHit'],
      rangeRules: ['./check-xlsx-range-rules-desktop.mjs', 'xlsxRangeRuleFixtures', 'checkXlsxRangeRules'],
      validationOverlay: ['./check-xlsx-range-rules-desktop.mjs', 'xlsxValidationOverlayFixtures', 'checkXlsxValidationOverlay'],
      conditionalManager: ['./check-xlsx-range-rules-desktop.mjs', 'xlsxConditionalManagerFixtures', 'checkXlsxConditionalManager'],
      futureFunctions: ['./check-xlsx-future-functions-desktop.mjs', 'xlsxFutureFunctionFixtures', 'checkXlsxFutureFunctions'],
      definedNames: ['./check-xlsx-names-desktop.mjs', 'xlsxNameFixtures', 'checkXlsxNames'],
      offlineFormulas: ['./check-xlsx-offline-formulas-desktop.mjs', 'xlsxOfflineFormulaFixtures', 'checkXlsxOfflineFormulas'],
      drawingSources: ['./check-xlsx-drawing-sources-desktop.mjs', 'drawingSourceFixtures', 'checkXlsxDrawingSources'],
      sheetAnalysis: ['./check-xlsx-sheet-analysis-desktop.mjs', 'xlsxSheetAnalysisFixtures', 'checkXlsxSheetAnalysis'],
      editorIsolation: ['./check-xlsx-editor-isolation-desktop.mjs', 'xlsxEditorIsolationFixtures', 'checkXlsxEditorIsolation'],
      cellDiagnostics: ['./check-xlsx-cell-diagnostics-desktop.mjs', 'xlsxCellDiagnosticFixtures', 'checkXlsxCellDiagnostic'],
      errorMarkers: ['./check-xlsx-cell-diagnostics-desktop.mjs', 'xlsxErrorMarkerFixtures', 'checkXlsxErrorMarkers'],
      sortFilter: ['./check-xlsx-sort-and-filters-desktop.mjs', 'xlsxSortFilterFixtures', 'checkXlsxSortFilter'],
      filterMonths: ['./check-xlsx-sort-and-filters-desktop.mjs', 'xlsxFilterMonthFixtures', 'checkXlsxFilterMonths'],
      compatibilityLexicals: ['./check-xlsx-compatibility-lexicals-desktop.mjs', 'xlsxCompatibilityLexicalFixtures', 'checkXlsxCompatibilityLexicals'],
      referenceApps: ['./check-xlsx-reference-apps-desktop.mjs', 'xlsxReferenceAppFixtures', 'checkXlsxReferenceApps'],
      finalInterop: ['./check-xlsx-final-interop-desktop.mjs', 'xlsxFinalInteropFixtures', 'checkXlsxFinalInterop'],
      ...(process.env.MOKREW_VOICEOVER_SIGNAL_DIR ? { voiceOver: ['./check-xlsx-voiceover-desktop.mjs', 'xlsxVoiceOverFixtures', 'checkXlsxVoiceOver'] } : {}),
      chartFormat: ['./check-xlsx-chart-format-desktop.mjs', 'chartFormatFixtures', 'checkXlsxChartFormat'],
      linkedWorkbooks: ['./check-xlsx-linked-workbooks-desktop.mjs', 'xlsxLinkedWorkbookFixtures', 'checkXlsxLinkedWorkbooks'],
      sheetOps: ['./check-xlsx-sheet-ops-desktop.mjs', 'xlsxSheetOpsFixtures', 'checkXlsxSheetOps'],
      structuredTables: ['./check-xlsx-structured-table-desktop.mjs', 'xlsxStructuredTableFixtures', 'checkXlsxStructuredTable'],
      tableResize: ['./check-xlsx-structured-table-desktop.mjs', 'xlsxStructuredTableFixtures', 'checkXlsxTableResize'],
      specializedCharts: ['./check-xlsx-specialized-charts-desktop.mjs', 'specializedChartFixtures', 'checkXlsxSpecializedCharts'],
      xmlMaps: ['./check-xlsx-xml-maps-desktop.mjs', 'xlsxXmlMapFixtures', 'checkXlsxXmlMaps'],
      formulaPriority: ['./check-xlsx-formula-priority-desktop.mjs', 'xlsxFormulaPriorityFixtures', 'checkXlsxFormulaPriority'],
      formulaWorkbench: ['./check-xlsx-formula-workbench-desktop.mjs', 'xlsxFormulaWorkbenchFixtures', 'checkXlsxFormulaWorkbench'],
      formulaTracing: ['./check-xlsx-formula-workbench-desktop.mjs', 'xlsxFormulaWorkbenchFixtures', 'checkXlsxFormulaTracing'],
    };
    for (const scenario of new Set(process.env.MOKREW_XLSX_SCENARIO.split(','))) {
      assert.ok(Object.hasOwn(modules, scenario), 'Unknown XLSX desktop scenario: ' + scenario);
      const [path, fixtureExport, checkExport] = modules[scenario];
      const module = await import(path);
      for (const fixture of module[fixtureExport]) {
        // A generated fixture belongs to the disposable project only.
        if (typeof fixture.create === 'function') {
          await fixture.create(join(project, fixture.name));
          continue;
        }
        // Mutating scenarios can request separate workbooks from the same original.
        const {source,name}=typeof fixture==='string'?{source:fixture,name:fixture}:fixture;
        copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'xlsx', source), join(project, name));
      }
      xlsxScenarios.push(module[checkExport]);
    }
  }
  const pptxScenarios = [];
  if (process.env.MOKREW_PPTX_SCENARIO) {
    const modules = {
      malformedPptx: ['./check-pptx-external-exceptions-desktop.mjs','malformedPptxSamples','checkMalformedPptx'],
      ...(process.env.MOKREW_PPTX_WAV_MANIFEST ? {
        externalWaveReview: ['./check-pptx-external-wave-desktop.mjs','waveFixtures','checkExternalWaveReview'],
        externalWaveEnd: ['./check-pptx-external-wave-end-desktop.mjs','waveEndFixtures','checkExternalWaveEnd'],
      } : {}),
      ...(process.env.MOKREW_PPTX_EXTERNAL_CONTROLS ? {
        handoffDiagnostics: ['./check-pptx-handoff-diagnostics-desktop.mjs','diagnosticFixtures','checkHandoffDiagnostics'],
      } : {}),
      package: ['./check-pptx-package-desktop.mjs', 'pptxPackageFixtures', 'checkPptxPackageDesktop'],
      ribbonTransitions: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonTransitions'],
      ribbonTable: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonTable'],
      ribbonView: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonView'],
      ribbonReview: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonReview'],
      ribbonInsert: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonInsert'],
      ribbonParagraph: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonParagraph'],
      ribbonDrawing: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonDrawing'],
      packageHandoff: ['./check-pptx-menu-desktop.mjs','systemMenuSamples','checkPackageHandoff'],
      nativeBar: ['./check-pptx-menu-desktop.mjs','systemMenuSamples','checkNativeBar'],
      nativeBarEdit: ['./check-pptx-menu-desktop.mjs','systemMenuSamples','checkNativeBarEdit'],
      nativeBarShow: ['./check-pptx-menu-desktop.mjs','systemMenuSamples','checkNativeBarShow'],
      nativeWindow: ['./check-pptx-menu-desktop.mjs','windowSamples','checkNativeWindow'],
      nativePackage: ['./check-pptx-menu-desktop.mjs','systemMenuSamples','checkPackageHandoff'],
      nativeMasters: ['./check-pptx-menu-desktop.mjs','menuMasterSamples','checkNativeMasters'],
      nativeInsert: ['./check-pptx-menu-desktop.mjs','systemMenuSamples','checkNativeInsert'],
      nativeInk: ['./check-pptx-menu-desktop.mjs','systemMenuSamples','checkNativeInk'],
      nativeMenus: ['./check-pptx-menu-desktop.mjs','systemMenuSamples','checkPptxSystemMenus'],
      ribbonTools: ['./check-pptx-ribbon-targets-desktop.mjs','ribbonObjects','checkRibbonTools'],
      ribbonSettings: ['./check-pptx-ribbon-targets-desktop.mjs','ribbonObjects','checkRibbonSettings'],
      ribbonHome: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonHome'],
      ribbonObjects: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonObjects'],
      ribbonEffects: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonEffects'],
      ribbonGallery: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonGallery'],
      ribbonLinks: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonLinks'],
      ribbonDesign: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonDesign', 'checkRibbonDesign'],
      ribbonBackground: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonBackground'],
      ribbonShow: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonShow'],
      ribbonChart: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonChart'],
      ribbonFiles: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonPictures', 'checkRibbonFiles'],
      ribbonChinese: ['./check-pptx-ribbon-targets-desktop.mjs','ribbonObjects','checkRibbonChinese'],
      ribbonSpelling: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonSpelling'],
      reviewPictureResources: ['./check-pptx-review-extensions-desktop.mjs', 'reviewPictureFixtures', 'checkReviewPictures'],
      reviewExtensions: ['./check-pptx-review-extensions-desktop.mjs', 'reviewExtensionFixtures', 'checkReviewExtensions'],
      ribbonProof: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonProof'],
      ribbonLocal: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonLocal'],
      ribbonModes: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonModes'],
      ribbonRecord: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonRecord'],
      ribbonBuild: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonPictures', 'checkRibbonBuild'],
      ribbonRoster: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonRoster'],
      ribbonTiming: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonObjects', 'checkRibbonTiming'],
      ribbonPlayback: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonMedia', 'checkRibbonPlayback'],
      ribbonMedia: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonMedia', 'checkRibbonMedia'],
      ribbonStyle: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonPictures', 'checkRibbonStyle'],
      pictureBudget: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonPictures', 'checkPictureBudgetDesktop'],
      ribbonPictures: ['./check-pptx-ribbon-targets-desktop.mjs', 'ribbonPictures', 'checkRibbonPictures'],
      masters: ['./check-pptx-masters-desktop.mjs', 'pptxMastersFixtures', 'checkPptxMastersDesktop'],
      smartartPlaceholder: ['./check-pptx-smartart-placeholder-desktop.mjs', 'pptxDiagramSlotFixtures', 'checkPptxDiagramSlotDesktop'],
      verticalSlots: ['./check-pptx-master-design-desktop.mjs', 'pptxMasterDesignFixtures', 'checkPptxVerticalSlotsDesktop'],
      masterSlots: ['./check-pptx-master-design-desktop.mjs', 'pptxMasterDesignFixtures', 'checkPptxMasterSlotsDesktop'],
      masterRoster: ['./check-pptx-master-design-desktop.mjs', 'pptxMasterDesignFixtures', 'checkPptxMasterRosterDesktop'],
      masterDesign: ['./check-pptx-master-design-desktop.mjs', 'pptxMasterDesignFixtures', 'checkPptxMasterDesignDesktop'],
      layoutReferences: ['./check-pptx-master-design-desktop.mjs', 'pptxLayoutReferenceFixtures', 'checkPptxLayoutReferencesDesktop'],
      objects: ['./check-pptx-objects-desktop.mjs', 'pptxObjectsFixtures', 'checkPptxObjectsDesktop'],
      transitionClock: ['./check-pptx-transitions-desktop.mjs', 'pptxTransitionFixtures', 'checkPptxTransitionClockDesktop'],
      transitionPresets: ['./check-pptx-transitions-desktop.mjs', 'pptxPresetFixtures', 'checkPptxTransitionPresetsDesktop'],
      transitions: ['./check-pptx-transitions-desktop.mjs', 'pptxTransitionFixtures', 'checkPptxTransitionsDesktop'],
      transitionCompatibility: ['./check-pptx-transition-compatibility-desktop.mjs',
        'pptxTransitionCompatibilityFixtures', 'checkPptxTransitionCompatibilityDesktop'],
      transitionMissing: ['./check-pptx-transition-sound-desktop.mjs', 'pptxTransitionSoundFixtures', 'checkPptxUnavailableSoundDesktop'],
      transitionCues: ['./check-pptx-transition-sound-desktop.mjs', 'pptxTransitionSoundFixtures', 'checkPptxTransitionCuesDesktop'],
      transitionSound: ['./check-pptx-transition-sound-desktop.mjs', 'pptxTransitionSoundFixtures', 'checkPptxTransitionSoundDesktop'],
      timing: ['./check-pptx-timing-desktop.mjs', 'pptxTimingFixtures', 'checkPptxTimingDesktop'],
      strictTiming: ['./check-pptx-strict-timing-desktop.mjs', 'pptxStrictTimingFixtures', 'checkPptxStrictTimingDesktop'],
      transitionalVerifier: ['./check-pptx-modify-verifier-lifecycle-desktop.mjs',
        'pptxTransitionalVerifierFixtures', 'checkPptxTransitionalVerifierDesktop'],
      verifierCopies: ['./check-pptx-modify-verifier-lifecycle-desktop.mjs','portableVerifierCopies','checkVerifierCopies'],
      modifyVerifierLifecycle: ['./check-pptx-modify-verifier-lifecycle-desktop.mjs',
        'pptxModifyVerifierLifecycleFixtures', 'checkPptxModifyVerifierLifecycleDesktop'],
      lockScope: ['./check-pptx-permissions-desktop.mjs', 'pptxLockScopeFixtures', 'checkPptxLockScopeDesktop'],
      selectionPane: ['./check-pptx-selection-pane-desktop.mjs', 'pptxSelectionPaneFixtures', 'checkPptxSelectionPaneDesktop'],
      smallObjects: ['./check-pptx-selection-pane-desktop.mjs', 'pptxSmallObjectsFixtures', 'checkPptxSmallObjectsDesktop'],
      selectionRename: ['./check-pptx-selection-pane-desktop.mjs', 'pptxSelectionRenameFixtures', 'checkPptxSelectionRenameDesktop'],
      selectionReorder: ['./check-pptx-selection-pane-desktop.mjs', 'pptxSelectionReorderFixtures', 'checkPptxSelectionReorderDesktop'],
      canvasMarquee: ['./check-pptx-selection-pane-desktop.mjs', 'pptxMarqueeFixtures', 'checkPptxMarqueeDesktop'],
      smartGuides: ['./check-pptx-slide-guides-desktop.mjs', 'pptxSmartGuideFixtures', 'checkPptxSmartGuidesDesktop'],
      viewZoom: ['./check-pptx-slide-guides-desktop.mjs', 'pptxGuideSettingsFixtures', 'checkPptxViewZoomDesktop'],
      guideFollow: ['./check-pptx-slide-guides-desktop.mjs', 'pptxGuideSettingsFixtures', 'checkPptxGuideFollowDesktop'],
      guideSettings: ['./check-pptx-slide-guides-desktop.mjs', 'pptxGuideSettingsFixtures', 'checkPptxGuideSettingsDesktop'],
      guideAppearance: ['./check-pptx-guide-appearance-desktop.mjs', 'pptxGuideAppearanceFixtures', 'checkPptxGuideAppearanceDesktop'],
      slideSizePolicies: ['./check-pptx-slide-size-desktop.mjs','pptxSlideSizeFixtures','checkSlideSizePoliciesDesktop'],
      paletteGallery: ['./check-pptx-themes-desktop.mjs','pptxThemeFixtures','checkPptxPaletteGalleryDesktop'],
      slideSize: ['./check-pptx-slide-size-desktop.mjs', 'pptxSlideSizeFixtures', 'checkPptxSlideSizeDesktop'],
      geometryProperties: ['./check-pptx-geometry-properties-desktop.mjs', 'pptxGeometryPropertiesFixtures', 'checkPptxGeometryPropertiesDesktop'],
      drawingConstraints: ['./check-pptx-drawing-constraints-desktop.mjs', 'pptxDrawingConstraintsFixtures', 'checkPptxDrawingConstraintsDesktop'],
      shapeTurns: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeAlignmentFixtures', 'checkPptxShapeTurnsDesktop'],
      shapeMenus: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeAlignmentFixtures', 'checkPptxShapeMenusDesktop'],
      homeShapePaint: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxHomeShapeFixtures', 'checkPptxHomeShapePaintDesktop'],
      graphicInsert: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeAlignmentFixtures', 'checkPptxGraphicInsertDesktop'],
      shapeEffectGallery: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeAlignmentFixtures', 'checkPptxShapeEffectGalleryDesktop'],
      textEffectGallery: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeAlignmentFixtures', 'checkPptxTextEffectGalleryDesktop'],
      shapeCaret: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeThemeFixtures', 'checkPptxShapeCaretDesktop'],
      shapeTextPaint: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeThemeFixtures', 'checkPptxShapeTextPaintDesktop'],
      shapeSample: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeThemeFixtures', 'checkPptxShapeSampleDesktop'],
      shapeThemes: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeThemeFixtures', 'checkPptxShapeThemesDesktop'],
      shapeWords: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeAlignmentFixtures', 'checkPptxShapeWordsDesktop'],
      shapeColors: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapePresetFixtures', 'checkPptxShapeColorsDesktop'],
      shapePreset: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapePresetFixtures', 'checkPptxShapePresetDesktop'],
      shapeHandles: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeAlignmentFixtures', 'checkPptxShapeHandlesDesktop'],
      shapeAlign: ['./check-pptx-shape-geometry-desktop.mjs', 'pptxShapeAlignmentFixtures', 'checkPptxShapeAlignDesktop'],
      shapeGallery: ['./check-pptx-shape-gallery-desktop.mjs', 'pptxShapeGalleryFixtures', 'checkPptxShapeGalleryDesktop'],
      lineEndpoints: ['./check-pptx-line-endpoints-desktop.mjs', 'pptxLineEndpointsFixtures', 'checkPptxLineEndpointsDesktop'],
      adjustmentControls: ['./check-pptx-adjustment-controls-desktop.mjs', 'pptxAdjustmentControlsFixtures', 'checkPptxAdjustmentControlsDesktop'],
      drawingRestrictions: ['./check-pptx-permissions-desktop.mjs', 'pptxDrawingRestrictionsFixtures', 'checkPptxDrawingRestrictionsDesktop'],
      permissionChange: ['./check-pptx-permissions-desktop.mjs', 'pptxPermissionChangeFixtures', 'checkPptxPermissionChangeDesktop'],
      designPreview: ['./check-pptx-auxiliary-masters-desktop.mjs', 'pptxAuxiliaryMastersFixtures', 'checkPptxDesignPreviewDesktop'],
      designFromFile: ['./check-pptx-auxiliary-masters-desktop.mjs','pptxDesignTemplatesFixtures','checkDesignFromFileDesktop'],
      designTemplates: ['./check-pptx-auxiliary-masters-desktop.mjs', 'pptxDesignTemplatesFixtures', 'checkPptxDesignTemplatesDesktop'],
      masterBackground: ['./check-pptx-auxiliary-masters-desktop.mjs', 'pptxAuxiliaryMastersFixtures', 'checkPptxMasterBackgroundDesktop'],
      viewReturn: ['./check-pptx-auxiliary-masters-desktop.mjs', 'pptxAuxiliaryMastersFixtures', 'checkPptxViewReturnDesktop'],
      masterThemes: ['./check-pptx-auxiliary-masters-desktop.mjs', 'pptxAuxiliaryMastersFixtures', 'checkPptxMasterThemesDesktop'],
      masterPaper: ['./check-pptx-auxiliary-masters-desktop.mjs', 'pptxAuxiliaryMastersFixtures', 'checkPptxMasterPaperDesktop'],
      masterVisibility: ['./check-pptx-auxiliary-masters-desktop.mjs', 'pptxAuxiliaryMastersFixtures', 'checkPptxMasterVisibilityDesktop'],
      auxiliaryMasters: ['./check-pptx-auxiliary-masters-desktop.mjs', 'pptxAuxiliaryMastersFixtures', 'checkPptxAuxiliaryMastersDesktop'],
      packageEditing: ['./check-pptx-package-editing-desktop.mjs', 'pptxPackageEditingFixtures', 'checkPptxPackageEditingDesktop'],
      textFlow: ['./check-pptx-text-flow-desktop.mjs', 'pptxTextFlowFixtures', 'checkPptxTextFlowDesktop'],
      slideTabs: ['./check-pptx-slide-tabs-desktop.mjs', 'pptxSlideTabFixtures', 'checkPptxSlideTabsDesktop'],
      textRanges: ['./check-pptx-text-ranges-desktop.mjs', 'pptxTextRangeFixtures', 'checkPptxTextRanges'],
      formatControls: ['./check-pptx-format-controls-desktop.mjs', 'pptxFormatControlFixtures', 'checkPptxFormatControlsDesktop'],
      toggleControls: ['./check-pptx-format-controls-desktop.mjs', 'pptxToggleFixtures', 'checkPptxTogglesDesktop'],
      inlineLayout: ['./check-pptx-inline-layout-desktop.mjs', 'pptxInlineLayoutFixtures', 'checkPptxInlineLayout'],
      cellTextFormat: ['./check-pptx-cell-text-format-desktop.mjs', 'pptxCellTextFormatFixtures', 'checkPptxCellTextFormatDesktop'],
      tablePen: ['./check-pptx-table-menu-desktop.mjs', 'tableTrackFixtures', 'checkPptxTablePenDesktop'],
      tableOptions: ['./check-pptx-table-menu-desktop.mjs', 'tableOptionFixtures', 'checkPptxTableOptionsDesktop'],
      tableText: ['./check-pptx-table-menu-desktop.mjs', 'tableTrackFixtures', 'checkPptxTableTextDesktop'],
      tableDirection: ['./check-pptx-table-menu-desktop.mjs', 'tableTrackFixtures', 'checkPptxTableDirectionDesktop'],
      tableAppearance: ['./check-pptx-table-menu-desktop.mjs', 'tableAppearanceFixtures', 'checkPptxTableAppearanceDesktop'],
      tablePosition: ['./check-pptx-table-menu-desktop.mjs', 'tableTrackFixtures', 'checkPptxTablePositionDesktop'],
      tableMargins: ['./check-pptx-table-menu-desktop.mjs', 'tableTrackFixtures', 'checkPptxTableMarginsDesktop'],
      tableMerge: ['./check-pptx-table-menu-desktop.mjs', 'tableTrackFixtures', 'checkPptxTableMergeDesktop'],
      tableInsert: ['./check-pptx-table-menu-desktop.mjs', 'tableTrackFixtures', 'checkPptxTableInsertDesktop'],
      tableBorders: ['./check-pptx-table-menu-desktop.mjs', 'tableTrackFixtures', 'checkPptxTableBordersDesktop'],
      tablePicker: ['./check-pptx-table-menu-desktop.mjs', 'pptxTablePickerFixtures', 'checkPptxTablePickerDesktop'],
      tableDimensions: ['./check-pptx-table-canvas-desktop.mjs', 'pptxTableCanvasFixtures', 'checkPptxTableDimensionsDesktop'],
      tableRange: ['./check-pptx-table-canvas-desktop.mjs', 'pptxTableCanvasFixtures', 'checkPptxTableRangeDesktop'],
      tableTools: ['./check-pptx-table-canvas-desktop.mjs', 'pptxTableCanvasFixtures', 'checkPptxTableToolsDesktop'],
      editRecovery: ['./check-pptx-edit-recovery-desktop.mjs', 'pptxEditRecoveryFixtures', 'checkPptxEditRecoveryDesktop'],
      linkedRange: ['./check-pptx-linked-range-desktop.mjs','linkedRangeFixtures','checkLinkedRange'],
      protectedInline: ['./check-pptx-protected-inline-desktop.mjs', 'pptxProtectedInlineFixtures', 'checkPptxProtectedInline'],
      protectedContexts: ['./check-pptx-protected-inline-desktop.mjs', 'pptxProtectedContextFixtures', 'checkPptxProtectedContexts'],
      placeholderText: ['./check-pptx-placeholder-text-desktop.mjs', 'pptxPlaceholderTextFixtures', 'checkPptxPlaceholderText'],
      contentPlaceholder: ['./check-pptx-content-placeholder-desktop.mjs', 'pptxContentPlaceholderFixtures', 'checkPptxContentPlaceholderDesktop'],
      homeCharacters: ['./check-pptx-home-editing-desktop.mjs','homeFormatFixtures','checkPptxHomeCharactersDesktop'],
      homeParagraphs: ['./check-pptx-home-editing-desktop.mjs','homeFormatFixtures','checkPptxHomeParagraphsDesktop'],
      homeFonts: ['./check-pptx-home-editing-desktop.mjs','homeFontFixtures','checkPptxHomeFontsDesktop'],
      homeSpacing: ['./check-pptx-home-editing-desktop.mjs','homeFormatFixtures','checkPptxHomeSpacingDesktop'],
      homePaint: ['./check-pptx-home-editing-desktop.mjs','homeFormatFixtures','checkPptxHomePaintDesktop'],
      homeDirection: ['./check-pptx-home-editing-desktop.mjs','homeFlowFixtures','checkPptxHomeDirectionDesktop'],
      homeBaseline: ['./check-pptx-home-editing-desktop.mjs','homeFlowFixtures','checkPptxHomeBaselineDesktop'],
      homeConvert: ['./check-pptx-home-editing-desktop.mjs','homeConvertFixtures','checkPptxHomeConvertDesktop'],
      homeLines: ['./check-pptx-home-editing-desktop.mjs','homeListFixtures','checkPptxHomeLinesDesktop'],
      homeList: ['./check-pptx-home-editing-desktop.mjs','homeListFixtures','checkPptxHomeListDesktop'],
      homeIndent: ['./check-pptx-home-editing-desktop.mjs','homeListFixtures','checkPptxHomeIndentDesktop'],
      homeInk: ['./check-pptx-home-editing-desktop.mjs','homeFormatFixtures','checkPptxHomeInkDesktop'],
      homeReset: ['./check-pptx-home-editing-desktop.mjs','homeFormatFixtures','checkPptxHomeResetDesktop'],
      homeFamilies: ['./check-pptx-home-editing-desktop.mjs','homeFormatFixtures','checkPptxHomeFamiliesDesktop'],
      homeFlow: ['./check-pptx-home-editing-desktop.mjs','homeFlowFixtures','checkPptxHomeFlowDesktop'],
      homeSearch: ['./check-pptx-home-editing-desktop.mjs','homeSearchFixtures','checkPptxHomeSearchDesktop'],
      homeSelect: ['./check-pptx-home-editing-desktop.mjs','homeSelectFixtures','checkPptxHomeSelectDesktop'],
      textSearch: ['./check-pptx-text-search-desktop.mjs', 'pptxTextSearchFixtures', 'checkPptxTextSearchDesktop'],
      replaceSearchMatch: ['./check-pptx-text-search-desktop.mjs', 'pptxSingleReplacementFixtures', 'checkPptxSingleReplacementDesktop'],
      media: ['./check-pptx-media-desktop.mjs', 'pptxMediaFixtures', 'checkPptxMediaDesktop'],
      mediaEditing: ['./check-pptx-media-desktop.mjs', 'pptxMediaEditingFixtures', 'checkPptxMediaEditingDesktop'],
      mediaFidelity: ['./check-pptx-media-fidelity-desktop.mjs', 'pptxMediaFidelityFixtures', 'checkPptxMediaFidelityDesktop'],
      mediaReplacement: ['./check-pptx-media-replacement-desktop.mjs', 'pptxMediaReplacementFixtures', 'checkPptxMediaReplacementDesktop'],
      mediaTrim: ['./check-pptx-media-trim-desktop.mjs', 'pptxMediaTrimFixtures', 'checkPptxMediaTrimDesktop'],
      metadata: ['./check-pptx-metadata-desktop.mjs', 'pptxMetadataFixtures', 'checkPptxMetadataDesktop'],
      print: ['./check-pptx-print-desktop.mjs', 'pptxPrintFixtures', 'checkPptxPrintDesktop'],
      pageProof: ['./check-pptx-print-desktop.mjs', 'pptxPageProofFixtures', 'checkPptxPageProofDesktop'],
      printOptions: ['./check-pptx-print-desktop.mjs', 'pptxPrintOptionFixtures', 'checkPptxPrintOptionsDesktop'],
      publishOutput: ['./check-pptx-print-desktop.mjs', 'pptxOutputFixtures', 'checkPptxOutputDesktop'],
      printMatrix: ['./check-pptx-print-desktop.mjs', 'pptxPrintFixtures', 'checkPptxPrintMatrixDesktop'],
      printPaper: ['./check-pptx-print-desktop.mjs', 'pptxPaperPrintFixtures', 'checkPptxPaperPrintDesktop'],
      printNative: ['./check-pptx-print-desktop.mjs', 'pptxPrintFixtures', 'checkPptxNativePrintDesktop'],
      printDevice: ['./check-pptx-printer-desktop.mjs', 'pptxPrintFixtures', 'checkPptxPrintDeviceDesktop'],
      printTheme: ['./check-pptx-print-desktop.mjs', 'pptxPrintFixtures', 'checkPptxPrintThemeDesktop'],
      themes: ['./check-pptx-themes-desktop.mjs', 'pptxThemeFixtures', 'checkPptxThemesDesktop'],
      colorPicker: ['./check-pptx-themes-desktop.mjs', 'pptxThemeFixtures', 'checkPptxColorPickerDesktop'],
      comments: ['./check-pptx-comments-desktop.mjs', 'pptxCommentsFixtures', 'checkPptxCommentsDesktop'],
      commentMonikers: ['./check-pptx-comment-monikers-desktop.mjs', 'pptxCommentMonikersFixtures', 'checkPptxCommentMonikersDesktop'],
      catalog: ['./check-pptx-catalog-desktop.mjs', 'pptxCatalogFixtures', 'checkPptxCatalogDesktop'],
      relationshipCoverage: ['./check-pptx-relationships-desktop.mjs', 'pptxRelationshipFixtures', 'checkPptxRelationshipsDesktop'],
      embeddedFonts: ['./check-pptx-embedded-fonts-desktop.mjs', 'pptxEmbeddedFontFixtures', 'checkPptxEmbeddedFontsDesktop'],
      localization: ['./check-pptx-localization-desktop.mjs', 'pptxLocalizationFixtures', 'checkPptxLocalizationDesktop'],
      slideTouch: ['./check-pptx-touch-desktop.mjs', 'pptxTouchFixtures', 'checkPptxTouchDesktop'],
      styleGallery: ['./check-pptx-style-gallery-desktop.mjs', 'pptxStyleGalleryFixtures', 'checkPptxStyleGalleryDesktop'],
      layoutGallery: ['./check-pptx-style-gallery-desktop.mjs', 'pptxLayoutGalleryFixtures', 'checkPptxLayoutStyleGalleryDesktop'],
      nativeDisplays: ['./check-pptx-native-displays-desktop.mjs', 'pptxNativeDisplayFixtures', 'checkPptxNativeDisplaysDesktop'],
      nativeAudience: ['./check-pptx-native-displays-desktop.mjs', 'pptxNativeDisplayFixtures', 'checkPptxNativeAudienceDesktop'],
      focusShortcuts: ['./check-pptx-focus-shortcuts-desktop.mjs', 'pptxFocusShortcutFixtures', 'checkPptxFocusShortcutsDesktop'],
      fontMtx: ['./check-pptx-font-mtx-desktop.mjs', 'pptxFontMtxFixtures', 'checkPptxFontMtxDesktop'],
      bidiWrap: ['./check-pptx-bidi-wrap-desktop.mjs', 'bidiWrapFixtures', 'checkBidiWrap'],
      paragraphBidi: ['./check-pptx-paragraph-seams-desktop.mjs', 'pptxBidiFixture', 'checkPptxBidi'],
      paragraphEnds: ['./check-pptx-paragraph-seams-desktop.mjs', 'pptxParagraphSeamFixtures', 'checkPptxParagraphEnds'],
      formulaStrict: ['./check-pptx-equation-geometry-desktop.mjs', 'pptxMathGeometryFixtures', 'checkPptxStrictMathGeometry'],
      formulaTransitional: ['./check-pptx-equation-geometry-desktop.mjs', 'pptxMathGeometryFixtures', 'checkPptxTransitionalMathGeometry'],
      formulaInline: ['./check-pptx-equation-geometry-desktop.mjs', 'pptxMathGeometryFixtures', 'checkPptxInlineMathGeometry'],
      officeMath: ['./check-pptx-office-math-desktop.mjs', 'pptxOfficeMathFixtures', 'checkPptxOfficeMathDesktop'],
      backgroundExport: ['./check-pptx-backgrounds-desktop.mjs','pptxBackgroundExportFixtures','checkPptxBackgroundExportDesktop'],
      backgrounds: ['./check-pptx-backgrounds-desktop.mjs', 'pptxBackgroundFixtures', 'checkPptxBackgroundsDesktop'],
      paper: ['./check-pptx-paper-fields-desktop.mjs', 'pptxPaperFixtures', 'checkPptxPaperFieldsDesktop'],
      audioNarration: ['./check-pptx-narration.mjs', 'narrationFixtures', 'checkPptxNarration'],
      openingSettings: ['./check-pptx-opening-settings.mjs', 'openingSettingsFixtures', 'checkPptxOpeningSettings'],
      notesGuides: ['./check-pptx-notes-page-desktop.mjs', 'notesGuideFixtures', 'checkPptxNotesGuides'],
      notesPage: ['./check-pptx-notes-page-desktop.mjs', 'pptxNotesPageFixtures', 'checkPptxNotesPageDesktop'],
      scopeAudit: ['./check-pptx-file-actions-desktop.mjs','fileScopeFixtures','checkPptxScopeDesktop'],
      uiBenchmark: ['./check-pptx-ui-performance-desktop.mjs','uiPerformanceFixtures','checkPptxUiPerformance'],
      fileOpen: ['./check-pptx-file-actions-desktop.mjs','fileActionFixtures','checkPptxFileOpenDesktop'],
      filePrint: ['./check-pptx-file-actions-desktop.mjs','filePrintFixtures','checkPptxFilePrintDesktop'],
      fileHistory: ['./check-pptx-file-actions-desktop.mjs','fileActionFixtures','checkPptxFileHistoryDesktop'],
      fileTabs: ['./check-pptx-file-actions-desktop.mjs','fileActionFixtures','checkPptxFileTabsDesktop'],
      ...(process.platform==='darwin' && process.env.MOKREW_PPTX_SCENARIO==='fileClose'?{fileClose:['./check-pptx-file-actions-desktop.mjs','fileActionFixtures','checkPptxFileCloseDesktop']}:{}),
      fileCopy: ['./check-pptx-file-actions-desktop.mjs','fileActionFixtures','checkPptxFileCopyDesktop'],
      lifecycle: ['./check-pptx-lifecycle-desktop.mjs', 'pptxLifecycleFixtures', 'checkPptxLifecycleDesktop'],
      slideRoster: ['./check-pptx-slide-roster-desktop.mjs', 'pptxSlideRosterFixtures', 'checkPptxSlideRosterDesktop'],
      astRender: ['./check-pptx-ast-render-desktop.mjs', 'pptxAstRenderFixtures', 'checkPptxAstRenderDesktop'],
      ...(process.env.MOKREW_PPTX_SCENARIO==='textFitRevisions' ? {
        textFitRevisions: ['./check-pptx-fit-desktop.mjs','fitFixtures','checkFitRevisions'],
      } : {}),
      ...(process.env.MOKREW_PPTX_SCENARIO==='dragRevision' ? {
        dragRevision: ['./check-pptx-drag-revision-desktop.mjs','dragSamples','checkDragRevision'],
      } : {}),
      ...(process.env.MOKREW_PPTX_SCENARIO==='sceneRevisions' ? {
        sceneRevisions: ['./check-pptx-scene-revisions-desktop.mjs','sceneSamples','checkSceneRevisions'],
      } : {}),
      ...(process.env.MOKREW_PPTX_SCENARIO==='showClicks' ? {
        showClicks:['./check-pptx-playback-revisions-desktop.mjs','playbackSamples','checkShowClicks'],
      } : {}),
      ...(process.env.MOKREW_PPTX_SCENARIO==='outputOrigins' ? {
        outputOrigins:['./check-pptx-output-origins-desktop.mjs','playbackSamples','checkOutputOrigins'],
      } : {}),
      ...(process.env.MOKREW_PPTX_SCENARIO==='showRevision' ? {
        showRevision:['./check-pptx-playback-revisions-desktop.mjs','playbackSamples','checkShowRevision'],
      } : {}),
      ...(process.env.MOKREW_PPTX_SCENARIO==='workbookInputs' ? {
        workbookInputs:['./check-pptx-workbook-inputs-desktop.mjs','sourceSamples','checkWorkbookInputs'],
      } : {}),
      ...(process.env.MOKREW_PPTX_SCENARIO==='masterInheritance' ? {
        masterInheritance:['./check-pptx-master-inheritance-desktop.mjs','masterPairFiles','checkMasterInheritance'],
      } : {}),
      ...(process.env.MOKREW_PPTX_SCENARIO==='ownerRevisions' ? {
        ownerRevisions:['./check-pptx-owner-revisions-desktop.mjs','ownerSamples','ownerDesktop'],
      } : {}),
      ...(process.env.MOKREW_PPTX_SCENARIO==='markerStages' ? {
        markerStages: ['./check-pptx-marker-desktop.mjs','markerFixtures','checkMarker'],
      } : {}),
      ...(process.env.MOKREW_PPTX_SCENARIO==='session417' ? {
        session417: ['./check-pptx-session-desktop.mjs', 'sessionFixtures', 'checkSession417'],
      } : {}),
      astIO: ['./check-pptx-ast-io-desktop.mjs', 'pptxAstIoFixtures', 'checkPptxAstIoDesktop'],
      compilerModes: ['./check-pptx-compiler-modes-desktop.mjs', 'pptxCompilerModeFixtures', 'checkPptxCompilerModesDesktop'],
      savedSlideView: ['./check-pptx-presentation-graph-desktop.mjs', 'pptxViewStateFixtures', 'checkPptxSavedViewDesktop'],
      presentationGraph: ['./check-pptx-presentation-graph-desktop.mjs', 'pptxPresentationGraphFixtures', 'checkPptxPresentationGraphDesktop'],
      drawingTree: ['./check-pptx-drawing-tree-desktop.mjs', 'pptxDrawingTreeFixtures', 'checkPptxDrawingTreeDesktop'],
      nativeTables: ['./check-pptx-native-tables-desktop.mjs', 'pptxNativeTableFixtures', 'checkPptxNativeTablesDesktop'],
      tableStyleLayers: ['./check-pptx-table-style-layers-desktop.mjs', 'pptxTableStyleLayersFixtures', 'checkPptxTableStyleLayersDesktop'],
      tableStylePresence: ['./check-pptx-table-style-presence-desktop.mjs', 'pptxTableStylePresenceFixtures', 'checkPptxTableStylePresenceDesktop'],
      drawingInsertions: ['./check-pptx-drawing-insertions-desktop.mjs', 'pptxDrawingInsertionFixtures', 'checkPptxDrawingInsertionsDesktop'],
      freeform: ['./check-pptx-freeform-desktop.mjs', 'pptxFreeformFixtures', 'checkPptxFreeformDesktop'],
      wireOverlap: ['./check-pptx-grouped-text-desktop.mjs', 'pptxLayeredHitFixtures', 'checkPptxWireOverlapDesktop'],
      layeredHit: ['./check-pptx-grouped-text-desktop.mjs', 'pptxLayeredHitFixtures', 'checkPptxLayeredHitDesktop'],
      groupedText: ['./check-pptx-grouped-text-desktop.mjs', 'pptxGroupedTextFixtures', 'checkPptxGroupedTextDesktop'],
      slideCoordinates: ['./check-pptx-grouped-text-desktop.mjs', 'pptxGroupedTextFixtures', 'checkPptxSlideCoordinatesDesktop'],
      canvasKeyboard: ['./check-pptx-grouped-text-desktop.mjs', 'pptxGroupedTextFixtures', 'checkPptxCanvasKeyboardDesktop'],
      directEditing: ['./check-pptx-direct-editing-desktop.mjs', 'pptxDirectEditingFixtures', 'checkPptxDirectEditingDesktop'],
      canvasInteraction: ['./check-pptx-canvas-interaction-desktop.mjs', 'pptxCanvasInteractionFixtures', 'checkPptxCanvasInteractionDesktop'],
      contextMenu: ['./check-pptx-context-menu-desktop.mjs', 'pptxContextMenuFixtures', 'checkPptxContextMenuDesktop'],
      tooltips: ['./check-pptx-tooltips-desktop.mjs', 'pptxTooltipFixtures', 'checkPptxTooltipsDesktop'],
      drawingOrder: ['./check-pptx-drawing-order-desktop.mjs', 'pptxDrawingOrderFixtures', 'checkPptxDrawingOrderDesktop'],
      appearanceAreas: ['./check-pptx-static-previews-desktop.mjs', 'pptxAppearanceFixtures', 'checkPptxAppearanceAreas'],
      staticPreviews: ['./check-pptx-static-previews-desktop.mjs', 'pptxStaticPreviews', 'checkStaticPreviews'],
      oleFallback: ['./check-pptx-ole-fallback-desktop.mjs', 'pptxOleFallbackFixtures', 'checkPptxOleFallbackDesktop'],
      oleAttachments: ['./check-pptx-attachments-desktop.mjs', 'pptxAttachmentsFixtures', 'checkPptxAttachmentsDesktop'],
      svgPaint: ['./check-pptx-svg-paint-desktop.mjs', 'pptxSvgPaintFixtures', 'checkPptxSvgPaintDesktop'],
      slideNotes: ['./check-pptx-slide-notes-desktop.mjs', 'pptxSlideNotesFixtures', 'checkPptxSlideNotesDesktop'],
      diagrams: ['./check-pptx-diagrams-desktop.mjs', 'pptxDiagramFixtures', 'checkPptxDiagramsDesktop'],
      diagramDirection: ['./check-pptx-diagrams-desktop.mjs', 'pptxDiagramFixtures', 'checkPptxDiagramDirectionDesktop'],
      diagramBranches: ['./check-pptx-diagrams-desktop.mjs', 'pptxDiagramFixtures', 'checkPptxDiagramBranchesDesktop'],
      diagramConvert: ['./check-pptx-diagrams-desktop.mjs', 'pptxDiagramFixtures', 'checkPptxDiagramConvertDesktop'],
      diagramInsert: ['./check-pptx-diagrams-desktop.mjs', 'pptxDiagramFixtures', 'checkPptxDiagramInsertDesktop'],
      diagramFormat: ['./check-pptx-diagrams-desktop.mjs', 'pptxDiagramFixtures', 'checkPptxDiagramFormatDesktop'],
      diagramGallery: ['./check-pptx-diagrams-desktop.mjs', 'pptxDiagramFixtures', 'checkPptxDiagramGalleryDesktop'],
      drawingDiagrams: ['./check-pptx-drawing-diagrams-desktop.mjs', 'drawingDiagramFixtures', 'checkPptxDrawingDiagramsDesktop'],
      diagramMenu: ['./check-pptx-diagrams-desktop.mjs', 'pptxDiagramMenuFixtures', 'checkPptxDiagramMenuDesktop'],
      startup: ['./check-pptx-startup-desktop.mjs', 'pptxStartupFixtures', 'checkPptxStartupDesktop'],
      showReference: ['./check-pptx-show-reference-desktop.mjs', 'pptxShowReferenceFixtures', 'checkPptxShowReferenceDesktop'],
      keyframes: ['./check-pptx-keyframes-desktop.mjs', 'pptxKeyframeFixtures', 'checkPptxKeyframesDesktop'],
      animationDirections: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxAnimationDirectionsDesktop'],
      animationText: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxAnimationTextDesktop'],
      animationPane: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxAnimationPaneDesktop'],
      animationBrush: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationBrushFixtures', 'checkPptxAnimationBrushDesktop'],
      animationPaths: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxAnimationPathsDesktop'],
      animationRelative: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxRelativeMotionDesktop'],
      animationRepeat: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxEmphasisRepeatDesktop'],
      animationCount: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxCountDesktop'],
      animationExit: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxExitDesktop'],
      animationEntrance: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxEntranceDesktop'],
      animationEmphasis: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxEmphasisDesktop'],
      animationGallery: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxAnimationGalleryDesktop'],
      animationScopes: ['./check-pptx-animation-scopes-desktop.mjs', 'pptxAnimationScopeFixtures', 'checkPptxAnimationScopesDesktop'],
      animationEdit: ['./check-pptx-animation-edit-desktop.mjs', 'pptxAnimationEditFixtures', 'checkPptxAnimationEditDesktop'],
      bookmarkClock: ['./check-pptx-playback-core-desktop.mjs', 'pptxBookmarkClockFixtures', 'checkPptxBookmarkClockDesktop'],
      latePreview: ['./check-pptx-late-preview-desktop.mjs', 'pptxLatePreviewFixtures', 'checkPptxLatePreviewDesktop'],
      playbackStates: ['./check-pptx-playback-core-desktop.mjs', 'pptxPlaybackCoreFixtures', 'checkPptxPlaybackStatesDesktop'],
      showPause: ['./check-pptx-show-navigation-desktop.mjs', 'pptxShowPauseFixtures', 'checkPptxShowPauseDesktop'],
      showRace: ['./check-pptx-show-navigation-desktop.mjs', 'pptxShowPauseFixtures', 'checkPptxMediaAdvanceDesktop'],
      agentPerformance: ['./check-pptx-agent-performance-desktop.mjs','agentBenchFixtures','checkAgentBenchmarkDesktop'],
      showZoom: ['./check-pptx-zoom-desktop.mjs','pptxZoomFixtures','showZoom'],
      staleZoom: ['./check-pptx-zoom-desktop.mjs','pptxZoomFixtures','unavailableZoom'],
      showRoute: ['./check-pptx-show-navigation-desktop.mjs', 'pptxShowNavigationFixtures', 'checkPptxShowRouteDesktop'],
      showInk: ['./check-pptx-show-ink-desktop.mjs', 'pptxShowInkFixtures', 'checkPptxShowInkDesktop'],
      pictureTiles: ['./check-pptx-tiles-desktop.mjs', 'pptxTileFixtures', 'checkPptxTilesDesktop'],
      showExtensions: ['./check-pptx-show-modes-desktop.mjs', 'showExtensionFixtures', 'checkShowExtensions'],
      showFirstFrame: ['./check-pptx-show-modes-desktop.mjs', 'pptxShowModeFixtures', 'checkShowFirstFrame'],
      showPrivateView: ['./check-pptx-show-modes-desktop.mjs', 'pptxShowModeFixtures', 'checkShowPrivateView'],
      ...(process.platform==='darwin'?{showRecording: ['./check-pptx-show-modes-desktop.mjs', 'pptxShowModeFixtures', 'checkShowRecording']}:{}),
      showFlags: ['./check-pptx-show-modes-desktop.mjs', 'pptxShowModeFixtures', 'checkShowFlags'],
      showModes: ['./check-pptx-show-modes-desktop.mjs', 'pptxShowModeFixtures', 'checkShowModes'],
      showMenu: ['./check-pptx-show-navigation-desktop.mjs', 'pptxShowNavigationFixtures', 'checkPptxShowMenuDesktop'],
      showClock: ['./check-pptx-show-navigation-desktop.mjs', 'pptxShowNavigationFixtures', 'checkPptxShowClockDesktop'],
      showNavigation: ['./check-pptx-show-navigation-desktop.mjs', 'pptxShowNavigationFixtures', 'checkPptxShowNavigationDesktop'],
      playbackCore: ['./check-pptx-playback-core-desktop.mjs', 'pptxPlaybackCoreFixtures', 'checkPptxPlaybackCoreDesktop'],
      animationBounce: ['./check-pptx-animation-edit-desktop.mjs', 'pptxAnimationBookmarkFixtures', 'checkPptxBounce'],
      animationBookmark: ['./check-pptx-animation-edit-desktop.mjs', 'pptxAnimationBookmarkFixtures', 'checkPptxAnimationBookmarkDesktop'],
      deleteShapeTiming: ['./check-pptx-delete-shape-timing-desktop.mjs', 'pptxDeleteShapeTimingFixtures', 'checkPptxDeleteShapeTimingDesktop'],
      legacyVml: ['./check-pptx-vml-desktop.mjs', 'pptxVmlFixtures', 'checkPptxVmlDesktop'],
      editorControls: ['./check-pptx-editor-controls-desktop.mjs', 'pptxEditorControlFixtures', 'checkPptxEditorControlsDesktop'],
      narrowHome: ['./check-pptx-editor-controls-desktop.mjs', 'pptxEditorControlFixtures', 'checkPptxNarrowHomeDesktop'],
      visualTheme: ['./check-pptx-visual-theme-desktop.mjs', 'pptxVisualThemeFixtures', 'checkPptxVisualThemeDesktop'],
      themeContinuity: ['./check-pptx-theme-continuity-desktop.mjs', 'pptxThemeContinuityFixtures', 'checkPptxThemeContinuityDesktop'],
      macIme: ['./check-pptx-macos-ime-desktop.mjs', 'pptxMacImeFixtures', 'checkPptxMacImeDesktop'],
      macToolbarIme: ['./check-pptx-macos-ime-desktop.mjs', 'pptxMacImeFixtures', 'checkPptxMacToolbarImeDesktop'],
      macModeIme: ['./check-pptx-macos-ime-desktop.mjs', 'pptxMacImeFixtures', 'checkPptxMacModeImeDesktop'],
      macCoordinateIme: ['./check-pptx-macos-ime-desktop.mjs', 'pptxMacCoordinateImeFixtures', 'checkPptxMacCoordinateImeDesktop'],
      macListIme: ['./check-pptx-macos-ime-desktop.mjs', 'pptxMacListImeFixtures', 'checkPptxMacListImeDesktop'],
      macNoteIme: ['./check-pptx-macos-ime-desktop.mjs', 'pptxMacNoteImeFixtures', 'checkPptxMacNoteImeDesktop'],
      workbench: ['./check-pptx-workbench-desktop.mjs', 'pptxWorkbenchFixtures', 'checkPptxWorkbenchDesktop'],
      newAndView: ['./check-pptx-new-and-view-desktop.mjs', 'pptxNewViewFixtures', 'checkPptxNewAndViewDesktop'],
      splitButton: ['./check-pptx-split-button-desktop.mjs', 'pptxSplitButtonFixtures', 'checkPptxSplitButtonDesktop'],
      slideStatus: ['./check-pptx-status-desktop.mjs', 'pptxStatusFixtures', 'checkPptxStatusDesktop'],
      shapeAdjustments: ['./check-pptx-shape-adjustments-desktop.mjs', 'pptxShapeAdjustmentsFixtures', 'checkPptxShapeAdjustmentsDesktop'],
      mediaFallback: ['./check-pptx-media-fallback-desktop.mjs', 'pptxMediaFallbackFixtures', 'checkPptxMediaFallbackDesktop'],
      presenter: ['./check-pptx-presenter-desktop.mjs', 'pptxPresenterFixtures', 'checkPptxPresenterDesktop'],
      presenterTheme: ['./check-pptx-presenter-desktop.mjs', 'pptxPresenterFixtures', 'checkPptxPresenterThemeDesktop'],
      diagramStructure: ['./check-pptx-diagram-structure-desktop.mjs', 'pptxDiagramStructureFixtures', 'checkPptxDiagramStructureDesktop'],
      diagramNodePane: ['./check-pptx-diagram-structure-desktop.mjs', 'pptxDiagramStructureFixtures', 'checkPptxDiagramNodePaneDesktop'],
      shapePathPoints: ['./check-pptx-path-points-desktop.mjs', 'pptxPathPointsFixtures', 'checkPptxPathPointsDesktop'],
      pathEditing: ['./check-pptx-path-editing-desktop.mjs', 'pptxPathPointsFixtures', 'checkPptxPathEditingDesktop'],
      shapeCombine: ['./check-pptx-shape-merge-desktop.mjs', 'pptxShapeMergeFixtures', 'checkPptxShapeCombineDesktop'],
      shapeFragment: ['./check-pptx-shape-merge-desktop.mjs', 'pptxShapeMergeFixtures', 'checkPptxShapeFragmentDesktop'],
      shapeMerge: ['./check-pptx-shape-merge-desktop.mjs', 'pptxShapeMergeFixtures', 'checkPptxShapeMergeDesktop'],
      diagramSplit: ['./check-pptx-diagram-split-desktop.mjs', 'pptxDiagramSplitFixtures', 'checkPptxDiagramSplitDesktop'],
      diagramStyle: ['./check-pptx-diagram-style-desktop.mjs', 'pptxDiagramStyleFixtures', 'checkPptxDiagramStyleDesktop'],
      viewTiling: ['./check-pptx-companion-sorter-desktop.mjs', 'pptxTileFixtures', 'checkPptxTilingDesktop'],
      companionSorter: ['./check-pptx-companion-sorter-desktop.mjs', 'pptxCompanionSorterFixtures', 'checkPptxCompanionSorterDesktop'],
      sorterSections: ['./check-pptx-sorter-sections-desktop.mjs', 'pptxSorterSectionFixtures', 'checkPptxSorterSectionsDesktop'],
      slideViewing: ['./check-pptx-slide-viewing-desktop.mjs', 'pptxSlideViewingFixtures', 'checkPptxSlideViewingDesktop'],
      canvasPosition: ['./check-pptx-canvas-position-desktop.mjs', 'pptxCanvasPositionFixtures', 'checkPptxCanvasPositionDesktop'],
      homeCut: ['./check-pptx-clipboard-routes-desktop.mjs', 'pptxCutFixtures', 'checkPptxHomeCutDesktop'],
      textClipboard: ['./check-pptx-clipboard-routes-desktop.mjs', 'pptxTextClipboardFixtures', 'checkPptxTextClipboardDesktop'],
      pageClipboard: ['./check-pptx-clipboard-routes-desktop.mjs', 'pptxPageClipboardFixtures', 'checkPptxPageClipboardDesktop'],
      shapeEditing: ['./check-pptx-shape-editing-desktop.mjs', 'pptxShapeEditingFixtures', 'checkPptxShapeEditingDesktop'],
      dragCopy: ['./check-pptx-object-gestures-desktop.mjs', 'pptxDragCopyFixtures', 'checkPptxDragCopyDesktop'],
      keyboardNudge: ['./check-pptx-object-gestures-desktop.mjs', 'pptxKeyboardNudgeFixtures', 'checkPptxKeyboardNudgeDesktop'],
      slideViewport: ['./check-pptx-slide-viewport-desktop.mjs', 'pptxSlideViewportFixtures', 'checkPptxSlideViewportDesktop'],
      slideScrollControls: ['./check-pptx-slide-scroll-gestures-desktop.mjs', 'pptxSlideScrollFixtures', 'checkPptxSlideScrollControlsDesktop'],
      slideEdgeDrag: ['./check-pptx-slide-scroll-gestures-desktop.mjs', 'pptxSlideScrollFixtures', 'checkPptxSlideEdgeDragDesktop'],
      slideWorkspace: ['./check-pptx-slide-workspace-desktop.mjs', 'pptxSlideWorkspaceFixtures', 'checkPptxSlideWorkspaceDesktop'],
      frameScheduling: ['./check-pptx-frame-scheduling-desktop.mjs', 'pptxFrameSchedulingFixtures', 'checkPptxFrameSchedulingDesktop'],
      slideSwitch: ['./check-pptx-slide-switch-desktop.mjs', 'pptxSlideSwitchFixtures', 'checkPptxSlideSwitchDesktop'],
      slideSwitchCrop: ['./check-pptx-slide-switch-desktop.mjs', 'pptxSlideSwitchCropFixtures', 'checkPptxSlideSwitchCropDesktop'],
      slideSwitchMedia: ['./check-pptx-slide-switch-desktop.mjs', 'pptxSlideSwitchMediaFixtures', 'checkPptxSlideSwitchMediaDesktop'],
      slideSwitchMode: ['./check-pptx-slide-switch-desktop.mjs', 'pptxSlideSwitchFixtures', 'checkPptxModeSwitchDesktop'],
      slideHandles: ['./check-pptx-slide-handles-desktop.mjs', 'pptxSlideHandlesFixtures', 'checkPptxSlideHandlesDesktop'],
      selectionTransform: ['./check-pptx-selection-transform-desktop.mjs', 'pptxSelectionTransformFixtures', 'checkPptxSelectionTransformDesktop'],
      slideResizePolicies: ['./check-pptx-slide-handles-desktop.mjs', 'pptxResizePolicyFixtures', 'checkPptxResizePolicyDesktop'],
      textResizeFit: ['./check-pptx-resize-layout-desktop.mjs', 'pptxTextResizeFixtures', 'checkPptxTextResizeDesktop'],
      chartResizeLimit: ['./check-pptx-resize-layout-desktop.mjs', 'pptxChartResizeFixtures', 'checkPptxChartResizeLimitDesktop'],
      slideRelationships: ['./check-pptx-slide-relationships-desktop.mjs', 'pptxSlideRelationshipFixtures', 'checkPptxSlideRelationshipsDesktop'],
      slideJumps: ['./check-pptx-slide-jumps-desktop.mjs', 'pptxSlideJumpFixtures', 'checkPptxSlideJumpsDesktop'],
      thumbnailMove: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailMoveFixtures', 'checkPptxThumbnailMoveDesktop'],
      thumbnailGridEdge: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailMoveFixtures', 'checkPptxThumbnailGridEdgeDesktop'],
      thumbnailSections: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailSectionFixtures', 'checkPptxThumbnailSectionsDesktop'],
      thumbnailBackground: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailBackgroundFixtures', 'checkPptxThumbnailBackgroundDesktop'],
      thumbnailTextKeys: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailMoveFixtures', 'checkPptxThumbnailTextKeysDesktop'],
      canvasKeys: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailMoveFixtures', 'checkPptxCanvasKeysDesktop'],
      homeSections: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxHomeSectionFixtures', 'checkPptxHomeSectionsDesktop'],
      textBrush: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxBrushTextFixtures', 'checkPptxBrushTextDesktop'],
      homeBrush: ['./check-pptx-format-brush-desktop.mjs', 'pptxFormatBrushFixtures', 'checkPptxFormatBrushDesktop'],
      homeLayout: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxHomeLayoutFixtures', 'checkPptxHomeLayoutDesktop'],
      homePaste: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxHomePasteFixtures', 'checkPptxHomePasteDesktop'],
      homeTemplate: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxHomeTemplateFixtures', 'checkPptxHomeTemplateDesktop'],
      thumbnailInsert: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailSectionFixtures', 'checkPptxThumbnailInsertDesktop'],
      thumbnailBounds: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailMoveFixtures', 'checkPptxThumbnailBoundsDesktop'],
      statusNavigation: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailMoveFixtures', 'checkPptxStatusNavigationDesktop'],
      thumbnailKeys: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailMoveFixtures', 'checkPptxThumbnailKeysDesktop'],
      thumbnailActions: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailSectionFixtures', 'checkPptxThumbnailActionsDesktop'],
      sectionContext: ['./check-pptx-slide-thumbnails-desktop.mjs','pptxThumbnailSectionFixtures','checkPptxSectionContextDesktop'],
      thumbnailSorter: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailSorterFixtures', 'checkPptxThumbnailSorterDesktop'],
      thumbnailMarkers: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailMarkerFixtures', 'checkPptxThumbnailMarkersDesktop'],
      thumbnailPane: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailMoveFixtures', 'checkPptxThumbnailPaneDesktop'],
      thumbnailCurrent: ['./check-pptx-slide-thumbnails-desktop.mjs', 'pptxThumbnailMoveFixtures', 'checkPptxThumbnailCurrentDesktop'],
      shapeLink: ['./check-pptx-shape-link-desktop.mjs', 'pptxShapeLinkFixtures', 'checkPptxShapeLinkDesktop'],
      audioFade: ['./check-pptx-media-transport-desktop.mjs', 'pptxTransportFixtures', 'checkPptxAudioFadeDesktop'],
      videoTracks: ['./check-pptx-media-transport-desktop.mjs', 'pptxTrackFixtures', 'checkPptxVideoTracksDesktop'],
      linkedVideo: ['./check-pptx-media-transport-desktop.mjs', 'pptxLinkedFixtures', 'checkPptxLinkedVideoDesktop'],
      videoBounds: ['./check-pptx-media-transport-desktop.mjs', 'pptxTransportFixtures', 'checkPptxVideoBoundsDesktop'],
      mediaContext: ['./check-pptx-media-transport-desktop.mjs', 'pptxTransportFixtures', 'checkPptxMediaContextDesktop'],
      audioSpan: ['./check-pptx-media-transport-desktop.mjs', 'pptxTransportFixtures', 'checkPptxAudioSpanDesktop'],
      ...(process.platform==='darwin' && process.env.MOKREW_PPTX_SCENARIO==='captureDenied' ? {captureDenied:['./check-pptx-extra-insert-desktop.mjs','extraInsertFixtures','checkPptxCaptureDeniedDesktop']} : {}),
      ...(process.platform==='darwin' ? {captureCards: ['./check-pptx-extra-insert-desktop.mjs', 'extraInsertFixtures', 'checkPptxCaptureCardsDesktop'],captureCancel: ['./check-pptx-extra-insert-desktop.mjs', 'extraInsertFixtures', 'checkPptxCaptureCancelDesktop']} : {}),
      insertPictures: ['./check-pptx-extra-insert-desktop.mjs', 'insertPictureFixtures', 'checkPptxInsertPicturesDesktop'],
      insertPages: ['./check-pptx-extra-insert-desktop.mjs', 'insertPageFixtures', 'checkPptxInsertPagesDesktop'],
      insertGlyph: ['./check-pptx-extra-insert-desktop.mjs', 'extraInsertFixtures', 'checkPptxInsertGlyphDesktop'],
      noteAttachment: ['./check-pptx-extra-insert-desktop.mjs', 'extraInsertFixtures', 'checkPptxNoteAttachmentDesktop'],
      drawingSettings: ['./check-pptx-action-settings-desktop.mjs', 'drawingActionSettingsFixtures', 'checkPptxDrawingActionSettingsDesktop'],
      drawingActions: ['./check-pptx-drawing-actions-desktop.mjs', 'pptxDrawingActionFixtures', 'checkPptxDrawingActionsDesktop'],
      customShows: ['./check-pptx-custom-shows-desktop.mjs', 'pptxCustomShowFixtures', 'checkPptxCustomShowsDesktop'],
      dirtySlideCopy: ['./check-pptx-dirty-slide-copy-desktop.mjs', 'pptxDirtySlideCopyFixtures', 'checkPptxDirtySlideCopyDesktop'],
      groupDuplication: ['./check-pptx-group-duplication-desktop.mjs', 'pptxGroupDuplicationFixtures', 'checkPptxGroupDuplicationDesktop'],
      imageOnly: ['./check-pptx-image-only-desktop.mjs', 'pptxImageOnlyFixtures', 'checkPptxImageOnlyDesktop'],
      largeGeometry: ['./check-pptx-large-geometry-desktop.mjs', 'pptxLargeGeometryFixtures', 'checkPptxLargeGeometryDesktop'],
      ink: ['./check-pptx-ink-desktop.mjs', 'pptxInkFixtures', 'checkPptxInkDesktop'],
      inkTools: ['./check-pptx-ink-tools-desktop.mjs', 'pptxInkFixtures', 'checkPptxInkToolsDesktop'],
      diagramPicker: ['./check-pptx-diagram-picker-desktop.mjs', 'pptxDiagramCreateFixtures', 'checkPptxDiagramPickerDesktop'],
      diagramCreate: ['./check-pptx-diagram-create-desktop.mjs', 'pptxDiagramCreateFixtures', 'checkPptxDiagramCreateDesktop'],
      capture: ['./check-pptx-capture-desktop.mjs', 'pptxCaptureFixtures', 'checkPptxCaptureDesktop'],
      connectorAnchors: ['./check-pptx-connector-anchors-desktop.mjs', 'pptxConnectorAnchorsFixtures', 'checkPptxConnectorAnchorsDesktop'],
      crossGroupConnectors: ['./check-pptx-cross-group-connectors-desktop.mjs', 'pptxCrossGroupConnectorFixtures', 'checkPptxCrossGroupConnectorsDesktop'],
      transitionalCompatibility: ['./check-pptx-transitional-compatibility-desktop.mjs', 'pptxTransitionalCompatibilityFixtures', 'checkPptxTransitionalCompatibilityDesktop'],
      wordArt: ['./check-pptx-wordart-desktop.mjs', 'pptxWordArtFixtures', 'checkPptxWordArtDesktop'],
      shapeAppearance: ['./check-pptx-shape-appearance-desktop.mjs', 'pptxShapeAppearanceFixtures', 'checkPptxShapeAppearanceDesktop'],
      pictureCrop: ['./check-pptx-picture-crop-desktop.mjs', 'pptxPictureCropFixtures', 'checkPptxPictureCropDesktop'],
      visualCrop: ['./check-pptx-visual-crop-desktop.mjs', 'pptxVisualCropFixtures', 'checkPptxVisualCropDesktop'],
      visualCropContrast: ['./check-pptx-visual-crop-desktop.mjs', 'pptxCropContrastFixtures', 'checkPptxCropContrastDesktop'],
      pictureEffectsExport: ['./check-pptx-picture-ast-desktop.mjs','pptxPictureExportFixtures','checkPptxPictureExportDesktop'],
      pictureAst: ['./check-pptx-picture-ast-desktop.mjs', 'pptxPictureAstFixtures', 'checkPptxPicturesDesktop'],
      pictureResources: ['./check-pptx-picture-ast-desktop.mjs', 'pptxPictureResourcesFixtures', 'checkPptxPictureResourcesDesktop'],
      slideImport: ['./check-pptx-import-slides-desktop.mjs', 'pptxSlideImportFixtures', 'checkPptxImportSlidesDesktop'],
      pictureAppearance: ['./check-pptx-picture-ast-desktop.mjs', 'pptxPictureAppearanceFixtures', 'checkPptxPictureAppearanceDesktop'],
      pictureAuthorProperties: ['./check-pptx-picture-author-properties-desktop.mjs', 'pptxPictureAuthorPropertiesFixtures', 'checkPptxPictureAuthorPropertiesDesktop'],
      pictureColourEffects: ['./check-pptx-picture-colour-effects-desktop.mjs', 'pptxPictureColourEffectsFixtures', 'checkPptxPictureColourEffectsDesktop'],
      scene3d: ['./check-pptx-scene3d-desktop.mjs', 'pptxScene3dFixtures', 'checkPptxScene3dDesktop'],
      visualReference: ['./check-pptx-visual-reference-desktop.mjs', 'pptxVisualReferenceFixtures', 'checkPptxVisualReferenceDesktop'],
      slideLayoutAst: ['./check-pptx-layout-ast-desktop.mjs', 'pptxLayoutAstFixtures', 'checkPptxLayoutAstDesktop'],
      reviewActions: ['./check-pptx-review-actions-desktop.mjs', 'pptxReviewActionsFixtures', 'checkPptxReviewActionsDesktop'],
      characterPaint: ['./check-pptx-text-paint-desktop.mjs', 'pptxTextPaintFixtures', 'checkPptxTextPaintDesktop'],
      chartCompatibility: ['./check-pptx-chart-compatibility-desktop.mjs', 'pptxChartCompatibilityFixtures', 'checkPptxChartCompatibilityDesktop'],
      chartSeries: ['./check-pptx-native-chart-series-desktop.mjs', 'pptxNativeChartSeriesFixtures', 'checkPptxNativeChartSeriesDesktop'],
      chartAppearance: ['./check-pptx-native-chart-appearance-desktop.mjs', 'pptxNativeChartAppearanceFixtures', 'checkPptxNativeChartAppearanceDesktop'],
      chartEditing: ['./check-pptx-native-chart-editing-desktop.mjs', 'pptxNativeChartEditingFixtures', 'checkPptxNativeChartEditingDesktop'],
      sharedChartData: ['./check-pptx-chart-data-boundary-desktop.mjs', 'sharedChartFixtures', 'checkSharedChartDataDesktop'],
      chartDataBoundary: ['./check-pptx-chart-data-boundary-desktop.mjs', 'pptxChartDataBoundaryFixtures', 'checkPptxChartDataBoundaryDesktop'],
      chartTypeMenu: ['./check-pptx-chart-elements-desktop.mjs', 'pptxChartElementFixtures', 'checkPptxChartTypeMenuDesktop'],
      chartTypeXY: ['./check-pptx-chart-elements-desktop.mjs', 'pptxChartXYFixtures', 'checkPptxChartTypeXYDesktop'],
      chartTypeStock: ['./check-pptx-chart-elements-desktop.mjs', 'pptxChartStockFixtures', 'checkPptxChartTypeStockDesktop'],
      chartTypePie: ['./check-pptx-chart-elements-desktop.mjs', 'pptxChartElementFixtures', 'checkPptxChartTypePieDesktop'],
      chartSourceMenu: ['./check-pptx-chart-elements-desktop.mjs', 'pptxChartElementFixtures', 'checkPptxChartSourceMenuDesktop'],
      chartSelection: ['./check-pptx-chart-elements-desktop.mjs', 'pptxChartElementFixtures', 'checkPptxChartSelectionDesktop'],
      chartCaptions: ['./check-pptx-chart-elements-desktop.mjs', 'pptxChartElementFixtures', 'checkPptxChartCaptionsDesktop'],
      chartLabels: ['./check-pptx-chart-elements-desktop.mjs', 'pptxChartElementFixtures', 'checkPptxChartLabelsDesktop'],
      chartGrids: ['./check-pptx-chart-elements-desktop.mjs', 'pptxChartElementFixtures', 'checkPptxChartGridsDesktop'],
      chartAnalysis: ['./check-pptx-chart-elements-desktop.mjs', 'pptxChartElementFixtures', 'checkPptxChartAnalysisDesktop'],
      chartPointFormat: ['./check-pptx-handoff-point-desktop.mjs', 'pointFixtures', 'checkPointFormat'],
      chartCanvas: ['./check-pptx-chart-canvas-desktop.mjs', 'pptxChartCanvasFixtures', 'checkPptxChartCanvasDesktop'],
      chartFamilyFilters: ['./check-pptx-chart-filters-desktop.mjs', 'pptxChartFilterFixtures', 'checkPptxChartFiltersDesktop'],
      chartLocalTools: ['./check-pptx-chart-canvas-desktop.mjs', 'pptxChartCanvasFixtures', 'checkPptxChartLocalToolsDesktop'],
      overlayBoundary: ['./check-pptx-overlay-boundary-desktop.mjs', 'pptxOverlayBoundaryFixtures', 'checkPptxOverlayBoundaryDesktop'],
      chartOwnership: ['./check-pptx-chart-ownership-desktop.mjs', 'pptxChartOwnershipFixtures', 'checkPptxChartOwnershipDesktop'],
      fileVideo: ['./check-pptx-narration-video-desktop.mjs', 'fileVideoFixtures', 'checkPptxFileVideoDesktop'],
      narrationVideo: ['./check-pptx-narration-video-desktop.mjs', 'pptxNarrationVideoFixtures', 'checkPptxNarrationVideoDesktop'],
      engineSave: ['./check-pptx-engine-save-desktop.mjs', 'saveInputs', 'checkEngineSave'],
      engineSession: ['./check-pptx-engine-session-desktop.mjs', 'sessionInputs', 'checkEngineSession'],
      engineMediaPlayback: ['./check-pptx-engine-media-desktop.mjs', 'mediaInputs', 'checkEngineMediaPlayback'],
      qrExport: ['./check-pptx-qr-export-desktop.mjs', 'pptxQrExportFixtures', 'checkPptxQrExportDesktop'],
      pictureCleanup: ['./check-pptx-picture-processing-desktop.mjs', 'pptxPictureProcessingFixtures', 'checkPptxPictureProcessingDesktop'],
      pictureProcessing: ['./check-pptx-picture-processing-desktop.mjs', 'pptxPictureProcessingFixtures', 'checkPptxPictureProcessingDesktop'],
      horizontalHandoff: ['./check-pptx-horizontal-handoff.mjs', 'horizontalHandoff', 'checkHorizontalHandoff'],
      externalHandoff: ['./check-pptx-external-handoff-desktop.mjs', 'externalHandoffFixtures', 'checkPptxExternalHandoff'],
      handoffUiStages: ['./check-pptx-handoff-ui-stages-desktop.mjs', 'handoffUiFixtures', 'checkHandoffUiStages'],
      pageImages: ['./check-pptx-page-images-desktop.mjs', 'pageImageFixtures', 'checkPptxPageImagesDesktop'],
      pageImageEdges: ['./check-pptx-page-images-desktop.mjs', 'pageImageFixtures', 'checkPptxPageImageEdgesDesktop'],
      pictureLuminance: ['./check-pptx-picture-style-desktop.mjs','pictureStyleFixtures','checkPptxPictureLuminanceDesktop'],
      pictureEffectsLocal: ['./check-pptx-picture-style-desktop.mjs','pictureStyleFixtures','checkPptxPictureEffectsDesktop'],
      pictureControls: ['./check-pptx-picture-style-desktop.mjs','pictureStyleFixtures','checkPptxPictureControlsDesktop'],
      pictureScope: ['./check-pptx-picture-style-desktop.mjs','pictureStyleFixtures','checkPptxPictureScopeDesktop'],
      pictureLocal: ['./check-pptx-picture-style-desktop.mjs','pictureStyleFixtures','checkPptxPictureLocalDesktop'],
      picturePaint: ['./check-pptx-picture-style-desktop.mjs','pictureStyleFixtures','checkPptxPicturePaintDesktop'],
      pictureColor: ['./check-pptx-picture-style-desktop.mjs','pictureStyleFixtures','checkPptxPictureColorDesktop'],
      pictureCarousel: ['./check-pptx-picture-carousel-desktop.mjs','carouselFixtures','checkPptxPictureCarouselDesktop'],
      pictureLayout: ['./check-pptx-picture-batch-desktop.mjs', 'pptxPictureBatchFixtures', 'checkPptxPictureLayoutDesktop'],
      presentationAssembly: ['./check-pptx-assembly-desktop.mjs', 'assemblyFixtures', 'checkPptxAssemblyDesktop'],
      colorMapping: ['./check-pptx-themes-desktop.mjs', 'pptxThemeFixtures', 'checkPptxColorMappingDesktop'],
      packageCompression: ['./check-pptx-compress-presentation-desktop.mjs', 'compressionFixtures', 'checkPptxCompressionDesktop'],
      pictureOptions: ['./check-pptx-picture-batch-desktop.mjs', 'pptxPictureBatchFixtures', 'checkPptxPictureOptionsDesktop'],
      pictureExport: ['./check-pptx-picture-batch-desktop.mjs', 'pptxPictureBatchFixtures', 'checkPptxPictureExportDesktop'],
      pictureDeck: ['./check-pptx-picture-batch-desktop.mjs', 'pptxPictureBatchFixtures', 'checkPptxPictureDeckDesktop'],
      pictureBatch: ['./check-pptx-picture-batch-desktop.mjs', 'pptxPictureBatchFixtures', 'checkPptxPictureBatchDesktop'],
      characterEffects: ['./check-pptx-text-effects-desktop.mjs', 'pptxTextEffectsFixtures', 'checkPptxTextEffectsDesktop'],
      chartPicker: ['./check-pptx-chart-families-desktop.mjs', 'pptxChartFamilyFixtures', 'checkPptxChartPickerDesktop'],
      chartFamilies: ['./check-pptx-chart-families-desktop.mjs', 'pptxChartFamilyFixtures', 'checkPptxChartFamiliesDesktop'],
      annexH: ['./check-pptx-annex-h-desktop.mjs', 'pptxAnnexHFixtures', 'checkPptxAnnexHDesktop'],
      voiceOver: ['./check-pptx-voiceover-desktop.mjs', 'pptxVoiceOverFixtures', 'checkPptxVoiceOverDesktop'],
      accessibility: ['./check-pptx-accessibility-desktop.mjs', 'pptxAccessibilityFixtures', 'checkPptxAccessibilityDesktop'],
      vendorInterop: ['./check-pptx-vendor-interop-desktop.mjs', 'pptxVendorInteropFixtures', 'checkPptxVendorInteropDesktop'],
      renderRecovery: ['./check-pptx-render-recovery-desktop.mjs', 'pptxRenderRecoveryFixtures', 'checkPptxRenderRecoveryDesktop'],
      nativeModel3d: ['./check-pptx-native-model3d-desktop.mjs', 'pptxNativeModel3dFixtures', 'checkPptxNativeModel3dDesktop'],
      lateFrame: ['./check-pptx-late-frame-desktop.mjs', 'lateFrameFixtures', 'checkLateFrame'],
      slideWindows: ['./check-pptx-view-pair-desktop.mjs', 'slideWindowsFixtures', 'checkSlideWindows'],
      taskLifetime: ['./check-pptx-task-lifetime-desktop.mjs', 'taskLifetimeFixtures', 'checkTaskLifetime'],
      chartAlone: ['./check-pptx-workbook-inputs-desktop.mjs', 'sourceSamples', 'checkChartAlone'],
      sceneBoundaries: ['./check-pptx-scene-boundaries-desktop.mjs','sceneBoundaryFixtures','checkSceneBoundariesDesktop'],
      wordArtBoundaries: ['./check-pptx-wordart-boundaries-desktop.mjs','wordArtBoundaryFixtures','checkWordArtBoundariesDesktop'],
      routeBaseline: ['./check-pptx-route-baseline-desktop.mjs','routeFixtures','checkRouteBaseline'],
      showCapture: ['./check-pptx-frame-export-desktop.mjs','frameFixtures','checkFrameExport'],
      mediaArrival: ['./check-pptx-media-arrival-desktop.mjs','mediaArrivalFixtures','checkMediaArrivalDesktop'],
      expressionFlow: ['./check-pptx-expression-flow-desktop.mjs', 'expressionFlowFixtures', 'checkExpressionFlow'],
      flowViews: ['./check-pptx-flow-views-desktop.mjs', 'flowViewFixtures', 'checkFlowViews'],
      measureEnvironment: ['./check-pptx-measurement-desktop.mjs', 'measureSamples', 'checkMeasurement'],
      fixedTextCopy: ['./check-pptx-fixed-text-desktop.mjs', 'fitCopyFixtures', 'checkFixedTextCopy'],
      conventionalPaths: ['./check-pptx-external-paths-desktop.mjs', 'conventionalPathFixtures', 'checkConventionalPaths'],
      dependencyBundle: ['./check-pptx-dependency-bundle-desktop.mjs', 'pptxDependencyBundleFixtures', 'checkPptxDependencyBundleDesktop'],
      vmlSourceValues: ['./check-pptx-vml-source-values-desktop.mjs', 'pptxVmlSourceValueFixtures', 'checkPptxVmlSourceValuesDesktop'],
      vmlGroupClip: ['./check-pptx-vml-group-clip-desktop.mjs', 'pptxVmlGroupClipFixtures', 'checkPptxVmlGroupClipDesktop'],
      powerPointMediaTiming: ['./check-pptx-powerpoint-media-timing-desktop.mjs', 'pptxPowerPointMediaTimingFixtures', 'checkPptxPowerPointMediaTimingDesktop'],
    };
    for (const scenario of new Set(process.env.MOKREW_PPTX_SCENARIO.split(','))) {
      assert.ok(Object.hasOwn(modules, scenario), 'Unknown PPTX desktop scenario: ' + scenario);
      const [path, fixtureExport, checkExport] = modules[scenario];
      const module = await import(path);
      for (const name of module[fixtureExport]) {
        copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'pptx', name), join(project, basename(name)));
      }
      pptxScenarios.push(module[checkExport]);
      if (scenario==='ownerRevisions') module.prepareOwnerCopies(project);
      if (scenario==='masterInheritance') module.preparePair(project);
      if (scenario==='workbookInputs'||scenario==='chartAlone') module.prepareDependent(project);
      if (scenario==='uiBenchmark') module.prepareUiPerformance(project);
      if (scenario==='externalWaveReview') module.prepareExternalWaveReview(project);
      if (scenario==='externalWaveEnd') module.prepareExternalWaveEnd(project);
      if (scenario==='handoffDiagnostics') module.prepareHandoffDiagnostics(project);
    }
  }
  const pdfScenarios = [];
  if (process.env.MOKREW_PDF_SCENARIO) {
    const modules = {
      ...(process.env.MOKREW_PDF_SCENARIO==='releasedCopy' ? {
        releasedCopy: ['./check-pdf-release-desktop.mjs','releaseFixtures','checkRelease'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='copyChoices' ? {
        copyChoices: ['./check-pdf-copy-choices-desktop.mjs','copyChoicesFixtures','checkCopyChoices'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='certifiedFill' ? {
        certifiedFill: ['./check-pdf-certified-fill-desktop.mjs','certifiedFillFiles','checkCertifiedFill'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='regionReports' ? {
        regionReports: ['./check-pdf-region-desktop.mjs','areaFixtures','checkRegionReports'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='printSave' ? {
        printSave: ['./check-pdf-print-save-desktop.mjs','printSaveFixtures','checkPrintSave'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='copyOrigin' ? {
        copyOrigin: ['./check-pdf-copy-source-desktop.mjs','copyOriginFixtures','checkCopyOrigin'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='organizedCopy' ? {
        organizedCopy: ['./check-pdf-organized-copy-desktop.mjs','organizedFixtures','checkOrganizedCopy'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='linkedHighlight' ? {
        linkedHighlight: ['./check-pdf-markup-pairs-desktop.mjs','linkedSample','checkLinkedHighlight'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='rotatedHighlight' ? {
        rotatedHighlight: ['./check-pdf-markup-pairs-desktop.mjs','rotatedSample','checkRotatedHighlight'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='graphicsRevisions' ? {
        graphicsRevisions: ['./check-pdf-graphics-desktop.mjs','graphicsSamples','checkGraphics'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='rotatedInstance' ? {
        rotatedInstance: ['./check-pdf-rotated-instance-desktop.mjs','rotatedInstances','checkRotatedInstance'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='formTextRevision' ? {
        formTextRevision: ['./check-pdf-form-text-desktop.mjs','formTextSamples','checkFormText'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='sourceRevision' ? {
        sourceRevision: ['./check-pdf-revision-desktop.mjs','samples','verifyRevision'],
      } : {}),
      ...(process.env.MOKREW_PDF_SCENARIO==='session417' ? {
        session417: ['./check-pdf-session-desktop.mjs', 'sessionFixtures', 'checkSession417'],
      } : {}),
      pdfAst: ['./check-pdf-ast-desktop.mjs', 'pdfAstFixtures', 'checkPdfAstDesktop'],
      pdfKeepText: ['./check-pdf-core-text-desktop.mjs', 'pdfCoreTextFixtures', 'checkPdfKeepTextDesktop'],
      pdfFlowText: ['./check-pdf-core-text-desktop.mjs', 'pdfCoreTextFixtures', 'checkPdfFlowTextDesktop'],
      pdfDirectEdit: ['./check-pdf-direct-edit-desktop.mjs', 'pdfDirectEditFixtures', 'checkPdfDirectEditDesktop'],
      pdfLocalKeep: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalKeepDesktop'],
      pdfLocalFlow: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalFlowDesktop'],
      pdfLocalSearch: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalSearchDesktop'],
      pdfLocalHits: ['./check-pdf-local-desktop.mjs', 'pdfLocalHitsFixtures', 'checkPdfLocalHitsDesktop'],
      pdfLocalGrid: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalGridDesktop'],
      pdfLocalReview: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalReviewDesktop'],
      pdfLocalQuote: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalQuoteDesktop'],
      pdfLocalDirect: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalDirectDesktop'],
      pdfLocalPlace: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalPlaceDesktop'],
      pdfLocalPicture: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalPictureDesktop'],
      pdfLocalForm: ['./check-pdf-local-desktop.mjs', 'pdfLocalFormFixtures', 'checkPdfLocalFormDesktop'],
      pdfLocalHidden: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalHiddenDesktop'],
      pdfLocalOverlap: ['./check-pdf-local-desktop.mjs', 'pdfLocalFormFixtures', 'checkPdfLocalOverlapDesktop'],
      pdfLocalMarked: ['./check-pdf-local-desktop.mjs', 'pdfLocalMarkedFixtures', 'checkPdfLocalMarkedDesktop'],
      pdfLocalClose: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalCloseDesktop'],
      pdfLocalBoundary: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalBoundaryDesktop'],
      pdfLocalContext: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalContextDesktop'],
      pdfLocalObjects: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalObjectsDesktop'],
      pdfLocalLayers: ['./check-pdf-local-desktop.mjs', 'pdfLocalLayersFixtures', 'checkPdfLocalLayersDesktop'],
      pdfBatchOcr: ['./check-pdf-local-desktop.mjs', 'pdfBatchOcrFixtures', 'checkPdfBatchOcrDesktop'],
      pdfRegionText: ['./check-pdf-local-desktop.mjs', 'pdfRegionTextFixtures', 'checkPdfRegionTextDesktop'],
      pdfLocalRegion: ['./check-pdf-local-desktop.mjs', 'pdfLocalRegionFixtures', 'checkPdfLocalRegionDesktop'],
      pdfLocalGridRoute: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalGridRouteDesktop'],
      pdfLocalReading: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalReadingDesktop'],
      pdfLocalPager: ['./check-pdf-local-desktop.mjs', 'pdfLocalPagerFixtures', 'checkPdfLocalPagerDesktop'],
      pdfLocalKeys: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalKeysDesktop'],
      pdfLocalTools: ['./check-pdf-local-desktop.mjs', 'pdfLocalToolsFixtures', 'checkPdfLocalToolsDesktop'],
      pdfLocalReplace: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalReplaceDesktop'],
      pdfLocalTable: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalTableDesktop'],
      pdfLocalSplit: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalSplitDesktop'],
      pdfLocalIndex: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalIndexDesktop'],
      pdfLocalRotate: ['./check-pdf-local-desktop.mjs', 'pdfLocalPhotosFixtures', 'checkPdfLocalRotateDesktop'],
      pdfLocalSwap: ['./check-pdf-local-desktop.mjs', 'pdfLocalPhotosFixtures', 'checkPdfLocalSwapDesktop'],
      pdfLocalReviewScope: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalReviewScopeDesktop'],
      pdfLocalReviewEmpty: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalReviewEmptyDesktop'],
      pdfLocalReviewTime: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalReviewTimeDesktop'],
      pdfLocalReviewFocus: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalReviewFocusDesktop'],
      pdfLocalSuggest: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalSuggestDesktop'],
      pdfLocalCaret: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalCaretDesktop'],
      pdfLocalCallout: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalCalloutDesktop'],
      pdfLocalContinuous: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalContinuousDesktop'],
      pdfLocalPin: ['./check-pdf-local-desktop.mjs', 'pdfLocalPinFixtures', 'checkPdfLocalPinDesktop'],
      pdfLocalSize: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalSizeDesktop'],
      pdfLocalSizeH: ['./check-pdf-local-desktop.mjs', 'pdfLocalFormFixtures', 'checkPdfLocalSizeHDesktop'],
      pdfLocalDecoration: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalDecorationDesktop'],
      pdfLocalBrush: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalBrushDesktop'],
      pdfLocalLayout: ['./check-pdf-local-desktop.mjs', 'pdfLocalLayoutFixtures', 'checkPdfLocalLayoutDesktop'],
      pdfLocalView: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalViewDesktop'],
      pdfLocalArrange: ['./check-pdf-local-desktop.mjs', 'pdfLocalHitsFixtures', 'checkPdfLocalArrangeDesktop'],
      pdfLocalAngles: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalAnglesDesktop'],
      pdfLocalEdges: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalEdgesDesktop'],
      pdfLocalBox: ['./check-pdf-local-desktop.mjs', 'pdfLocalHitsFixtures', 'checkPdfLocalBoxDesktop'],
      pdfLocalSymbols: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalSymbolsDesktop'],
      pdfLocalFont: ['./check-pdf-local-desktop.mjs', 'pdfLocalLayoutFixtures', 'checkPdfLocalFontDesktop'],
      pdfLocalLines: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalLinesDesktop'],
      pdfLocalLink: ['./check-pdf-local-desktop.mjs', 'pdfLocalFormFixtures', 'checkPdfLocalLinkDesktop'],
      pdfLocalRectangle: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalRectangleDesktop'],
      pdfLocalLast: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalLastDesktop'],
      pdfLocalRanges: ['./check-pdf-local-desktop.mjs', 'pdfLocalRangesFixtures', 'checkPdfLocalRangesDesktop'],
      pdfLocalCut: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalCutDesktop'],
      pdfLocalReverse: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalReverseDesktop'],
      pdfLocalLabels: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalLabelsDesktop'],
      pdfLocalLabelDrafts: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalLabelDraftsDesktop'],
      pdfLocalWater: ['./check-pdf-local-desktop.mjs', 'pdfLocalSearchFixtures', 'checkPdfLocalWaterDesktop'],
      pdfLocalField: ['./check-pdf-local-desktop.mjs', 'pdfLocalFormFixtures', 'checkPdfLocalFieldDesktop'],
      pdfLocalLimits: ['./check-pdf-local-desktop.mjs', 'pdfLocalFormFixtures', 'checkPdfLocalLimitsDesktop'],
      pdfLocalValidation: ['./check-pdf-local-desktop.mjs', 'pdfLocalValidationFixtures', 'checkPdfLocalValidationDesktop'],
      pdfLocalActions: ['./check-pdf-local-desktop.mjs', 'pdfLocalActionsFixtures', 'checkPdfLocalActionsDesktop'],
      pdfLocalBatch: ['./check-pdf-local-desktop.mjs', 'pdfLocalBatchFixtures', 'checkPdfLocalBatchDesktop'],
      pdfLocalData: ['./check-pdf-local-desktop.mjs', 'pdfLocalDataFixtures', 'checkPdfLocalDataDesktop'],
      pdfLocalDate: ['./check-pdf-local-desktop.mjs', 'pdfLocalFormFixtures', 'checkPdfLocalDateDesktop'],
      pdfLocalPlaceBody: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalPlaceBodyDesktop'],
      pdfLocalPlaceField: ['./check-pdf-local-desktop.mjs', 'pdfLocalDataFixtures', 'checkPdfLocalPlaceFieldDesktop'],
      pdfReturnedWidth: ['./check-pdf-returned-width-desktop.mjs', 'pdfReturnedWidthFixtures', 'checkPdfReturnedWidthDesktop'],
      pdfOcrDrop: ['./check-pdf-ocr-drop-desktop.mjs', 'pdfOcrDropFixtures', 'checkPdfOcrDropDesktop'],
      pdfOcrCommit: ['./check-pdf-local-desktop.mjs', 'pdfOcrCommitFixtures', 'checkPdfOcrCommitDesktop'],
      pdfEditableLine: ['./check-pdf-local-desktop.mjs', 'pdfEditableLineFixtures', 'checkPdfEditableLineDesktop'],
      pdfLocalOcr: ['./check-pdf-local-desktop.mjs', 'pdfLocalOcrFixtures', 'checkPdfLocalOcrDesktop'],
      pdfLocalFieldPrint: ['./check-pdf-local-desktop.mjs', 'pdfLocalFormFixtures', 'checkPdfLocalFieldPrintDesktop'],
      pdfLocalProtection: ['./check-pdf-local-desktop.mjs', 'pdfLocalProtectionFixtures', 'checkPdfLocalProtectionDesktop'],
      pdfLocalResources: ['./check-pdf-local-desktop.mjs', 'pdfLocalResourcesFixtures', 'checkPdfLocalResourcesDesktop'],
      pdfLocalExtract: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalExtractDesktop'],
      pdfOfficeBatch: ['./check-pdf-local-desktop.mjs', 'pdfOfficeBatchFixtures', 'checkPdfOfficeBatchDesktop'],
      pdfLocalDeskew: ['./check-pdf-local-desktop.mjs', 'pdfLocalDeskewFixtures', 'checkPdfLocalDeskewDesktop'],
      pdfLocalPlayback: ['./check-pdf-local-desktop.mjs', 'pdfLocalHitsFixtures', 'checkPdfLocalPlaybackDesktop'],
      pdfLocalTabs: ['./check-pdf-local-desktop.mjs', 'pdfLocalTabsFixtures', 'checkPdfLocalTabsDesktop'],
      pdfLocalBoxTools: ['./check-pdf-local-desktop.mjs', 'pdfLocalTextFixtures', 'checkPdfLocalBoxToolsDesktop'],
      pdfLocalScale: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalScaleDesktop'],
      pdfLocalErase: ['./check-pdf-local-desktop.mjs', 'pdfLocalEraseFixtures', 'checkPdfLocalEraseDesktop'],
      pdfLocalExchange: ['./check-pdf-local-desktop.mjs', 'pdfLocalReviewFixtures', 'checkPdfLocalExchangeDesktop'],
      pdfLocalMixedArrange: ['./check-pdf-local-desktop.mjs', 'pdfLocalPhotosFixtures', 'checkPdfLocalMixedArrangeDesktop'],
      pdfCoreInline: ['./check-pdf-inline-appearance-desktop.mjs', 'pdfInlineAppearanceFixtures', 'checkPdfCoreInlineDesktop'],
      pdfInlineAppearance: ['./check-pdf-inline-appearance-desktop.mjs', 'pdfInlineAppearanceFixtures', 'checkPdfInlineAppearanceDesktop'],
      pdfModeRouting: ['./check-pdf-mode-routing-desktop.mjs', 'pdfModeRoutingFixtures', 'checkPdfModeRoutingDesktop'],
      pdfClipboardRouting: ['./check-pdf-mode-routing-desktop.mjs', 'pdfModeRoutingFixtures', 'checkPdfClipboardRoutingDesktop'],
      pdfModeDrafts: ['./check-pdf-mode-routing-desktop.mjs', 'pdfModeRoutingFixtures', 'checkPdfModeDraftsDesktop'],
      pdfModeHover: ['./check-pdf-mode-routing-desktop.mjs', 'pdfModeHoverFixtures', 'checkPdfModeHoverDesktop'],
      pdfViewPair: ['./check-pdf-view-lifetime-desktop.mjs','viewLifetimeFixtures','checkPdfViewPair'],
      pdfPrintLifetime: ['./check-pdf-view-lifetime-desktop.mjs','viewLifetimeFixtures','checkPdfPrintLifetime'],
      pdfMixedPrint: ['./check-pdf-view-lifetime-desktop.mjs','mixedPrintFixtures','checkPdfMixedPrint'],
      pdfOccludedPrint: ['./check-pdf-view-lifetime-desktop.mjs','occludedPrintFixtures','checkPdfOccludedPrint'],
      pdfSharedWidget: ['./check-pdf-shared-widget-desktop.mjs','sharedWidgetFixtures','checkSharedWidget'],
      pdfCoreDesign: ['./check-pdf-form-validation-desktop.mjs','pdfCoreDesignFixtures','checkPdfCoreDesignDesktop'],
      pdfFormCalculations: ['./check-pdf-form-validation-desktop.mjs', 'pdfFormCalculationFixtures', 'checkPdfFormCalculationsDesktop'],
      pdfTextResize: ['./check-pdf-direct-edit-desktop.mjs', 'pdfTextResizeFixtures', 'checkPdfTextResizeDesktop'],
      pdfMixedStyleDraft: ['./check-pdf-inline-appearance-desktop.mjs', 'pdfInlineAppearanceFixtures', 'checkPdfMixedStyleDraftDesktop'],
      pdfMixedStyleToolbar: ['./check-pdf-inline-appearance-desktop.mjs', 'pdfInlineAppearanceFixtures', 'checkPdfMixedStyleToolbarDesktop'],
      pdfTextStyleCombos: ['./check-pdf-inline-appearance-desktop.mjs', 'pdfInlineAppearanceFixtures', 'checkPdfTextStyleCombosDesktop'],
      pdfCaretNavigation: ['./check-pdf-inline-appearance-desktop.mjs', 'pdfCaretNavigationFixtures', 'checkPdfCaretNavigationDesktop'],
      pdfNativeQuarterTurns: ['./check-pdf-viewport-desktop.mjs', 'pdfNativeQuarterTurnFixtures', 'checkPdfNativeQuarterTurnsDesktop'],
      pdfPageJumpHistory: ['./check-pdf-viewport-desktop.mjs', 'pdfViewportFixtures', 'checkPdfPageJumpHistoryDesktop'],
      pdfPhysicalScreens: ['./check-pdf-viewport-desktop.mjs','pdfViewportFixtures','checkPdfScreensDesktop'],
      pdfNativeScrolling: ['./check-pdf-viewport-desktop.mjs', 'pdfViewportFixtures', 'checkPdfNativeScrollingDesktop'],
      pdfCompactDock: ['./check-pdf-mode-routing-desktop.mjs', 'pdfModeRoutingFixtures', 'checkPdfCompactDockDesktop'],
      pdfPageReorder: ['./check-pdf-page-reorder-desktop.mjs', 'pdfPageReorderFixtures', 'checkPdfPageReorderDesktop'],
      pdfPageRotation: ['./check-pdf-page-rotation-desktop.mjs', 'pdfPageRotationFixtures', 'checkPdfPageRotationDesktop'],
      pdfPageCrop: ['./check-pdf-page-crop-desktop.mjs', 'pdfPageCropFixtures', 'checkPdfPageCropDesktop'],
      pdfSearch: ['./check-pdf-search-desktop.mjs', 'pdfSearchFixtures', 'checkPdfSearchDesktop'],
      pdfCoreTextExport: ['./check-pdf-text-export-desktop.mjs','pdfCoreTextExportFixtures','checkPdfCoreTextExportDesktop'],
      pdfCoreClean: ['./check-pdf-clean-scope-desktop.mjs','pdfCoreCleanFixtures','checkPdfCoreCleanDesktop'],
      pdfCoreVision: ['./check-pdf-core-vision-desktop.mjs','pdfCoreVisionFixtures','checkPdfCoreVisionDesktop'],
      pdfCoreOcrRange: ['./check-pdf-ocr-mixed-desktop.mjs','pdfCoreOcrRangeFixtures','checkPdfCoreOcrRangeDesktop'],
      pdfMixedOcr: ['./check-pdf-ocr-mixed-desktop.mjs', 'pdfMixedOcrFixtures', 'checkPdfMixedOcrDesktop'],
      pdfTextMarkup: ['./check-pdf-text-markup-desktop.mjs', 'pdfTextMarkupFixtures', 'checkPdfTextMarkupDesktop'],
      pdfFieldPlacement: ['./check-pdf-field-placement-desktop.mjs', 'pdfFieldPlacementFixtures', 'checkPdfFieldPlacementDesktop'],
      pdfNumericProperties: ['./check-pdf-field-placement-desktop.mjs', 'pdfFieldPlacementFixtures', 'checkPdfNumericPropertiesDesktop'],
      pdfFormInteraction: ['./check-pdf-form-interaction-desktop.mjs', 'pdfFormInteractionFixtures', 'checkPdfFormInteractionDesktop'],
      pdfFormActionSignature: ['./check-pdf-form-interaction-desktop.mjs', 'pdfFormActionSignatureFixtures', 'checkPdfFormActionSignatureDesktop'],
      pdfSignaturePlacement: ['./check-pdf-form-interaction-desktop.mjs', 'pdfSignaturePlacementFixtures', 'checkPdfSignaturePlacementDesktop'],
      pdfLinkEdit: ['./check-pdf-link-edit-desktop.mjs', 'pdfLinkEditFixtures', 'checkPdfLinkEditDesktop'],
      pdfExternalLinks: ['./check-pdf-link-edit-desktop.mjs', 'pdfExternalLinkFixtures', 'checkPdfExternalLinksDesktop'],
      pdfAnnotationPlacement: ['./check-pdf-annotation-placement-desktop.mjs', 'pdfAnnotationPlacementFixtures', 'checkPdfAnnotationPlacementDesktop'],
      pdfAnnotationLocks: ['./check-pdf-annotation-placement-desktop.mjs', 'pdfAnnotationLockFixtures', 'checkPdfAnnotationLocksDesktop'],
      pdfAnnotationSplitPermissions: ['./check-pdf-annotation-placement-desktop.mjs', 'pdfAnnotationLockFixtures', 'checkPdfAnnotationSplitPermissionsDesktop'],
      pdfReviewWorkflow: ['./check-pdf-review-workflow-desktop.mjs', 'pdfReviewWorkflowFixtures', 'checkPdfReviewWorkflowDesktop'],
      pdfTextRotation: ['./check-pdf-text-rotation-desktop.mjs', 'pdfTextRotationFixtures', 'checkPdfTextRotationDesktop'],
      pdfLocale: ['./check-pdf-locale-desktop.mjs', 'pdfLocaleFixtures', 'checkPdfLocaleDesktop'],
      pdfStampGallery: ['./check-pdf-stamp-gallery-desktop.mjs', 'pdfStampGalleryFixtures', 'checkPdfStampGalleryDesktop'],
      pdfCoreStartup: ['./check-pdf-core-fields-desktop.mjs', 'pdfCoreStartupFixtures', 'checkPdfCoreStartupDesktop'],
      pdfCorePermissions: ['./check-pdf-accessible-reading-desktop.mjs', 'pdfCorePermissionsFixtures', 'checkPdfCorePermissionsDesktop'],
      pdfCoreFields: ['./check-pdf-core-fields-desktop.mjs', 'pdfCoreFieldsFixtures', 'checkPdfCoreFieldsDesktop'],
      pdfCoreMatrices: ['./check-pdf-vector-objects-desktop.mjs','pdfFormObjectFixtures','checkPdfCoreMatricesDesktop'],
      pdfCoreOblique: ['./check-pdf-core-oblique-desktop.mjs','pdfCoreObliqueFixtures','checkPdfCoreObliqueDesktop'],
      pdfCoreMasks: ['./check-pdf-core-oblique-desktop.mjs','pdfCoreMasksFixtures','checkPdfCoreMasksDesktop'],
      pdfCoreTableEdges: ['./check-pdf-core-table-edges-desktop.mjs','pdfCoreTableEdgesFixtures','checkPdfCoreTableEdgesDesktop'],
      pdfCoreTables: ['./check-pdf-core-fields-desktop.mjs', 'pdfCoreTablesFixtures', 'checkPdfCoreTablesDesktop'],
      pdfFormValidation: ['./check-pdf-form-validation-desktop.mjs', 'pdfFormValidationFixtures', 'checkPdfFormValidationDesktop'],
      pdfPolygon: ['./check-pdf-polygon-desktop.mjs', 'pdfPolygonFixtures', 'checkPdfPolygonDesktop'],
      pdfTextGroup: ['./check-pdf-text-group-desktop.mjs', 'pdfTextGroupFixtures', 'checkPdfTextGroupDesktop'],
      pdfObjectClipping: ['./check-pdf-object-clipping-desktop.mjs', 'pdfObjectClippingFixtures', 'checkPdfObjectClippingDesktop'],
      pdfComplexText: ['./check-pdf-complex-text-desktop.mjs', 'pdfComplexTextFixtures', 'checkPdfComplexTextDesktop'],
      pdfFieldGroup: ['./check-pdf-field-group-desktop.mjs', 'pdfFieldGroupFixtures', 'checkPdfFieldGroupDesktop'],
      pdfFormTabOrder: ['./check-pdf-field-group-desktop.mjs', 'pdfFormTabOrderFixtures', 'checkPdfFormTabOrderDesktop'],
      pdfLineTools: ['./check-pdf-line-tools-desktop.mjs', 'pdfLineToolsFixtures', 'checkPdfLineToolsDesktop'],
      pdfInteractionTiming: ['./check-pdf-interaction-timing-desktop.mjs', 'pdfInteractionTimingFixtures', 'checkPdfInteractionTimingDesktop'],
      viewport: ['./check-pdf-viewport-desktop.mjs', 'pdfViewportFixtures', 'checkPdfViewportDesktop'],
      stationery: ['./check-pdf-stationery-desktop.mjs', 'pdfStationeryFixtures', 'checkPdfStationeryDesktop'],
      pageSurfaces: ['./check-pdf-page-surfaces-desktop.mjs', 'pdfPageSurfaceFixtures', 'checkPdfPageSurfacesDesktop'],
      nativeControls: ['./check-pdf-native-controls-desktop.mjs', 'pdfNativeControlFixtures', 'checkPdfNativeControlsDesktop'],
      pdfNestedImage: ['./check-pdf-picture-edit-desktop.mjs', 'pdfNestedImageFixtures', 'checkPdfNestedImageDesktop'],
      pictureEdit: ['./check-pdf-picture-edit-desktop.mjs', 'pdfPictureEditFixtures', 'checkPdfPictureEditDesktop'],
      pdfInPlacePictureEditing: ['./check-pdf-picture-edit-desktop.mjs', 'pdfPictureEditFixtures', 'checkPdfInPlacePictureEditingDesktop'],
      pdfWorkbench: ['./check-pdf-workbench-desktop.mjs', 'pdfWorkbenchFixtures', 'checkPdfWorkbenchDesktop'],
      pdfOutputForms: ['./check-pdf-print-layout-desktop.mjs','pdfOutputFormsFixtures','checkPdfOutputFormsDesktop'],
      pdfCoreCoordinates: ['./check-pdf-core-coordinates-desktop.mjs', 'pdfCoreCoordinatesFixtures', 'checkPdfCoreCoordinatesDesktop'],
      pdfCoreAppearances: ['./check-pdf-core-appearances-desktop.mjs', 'pdfCoreAppearanceFixtures', 'checkPdfCoreAppearancesDesktop'],
      pdfCoreTaggedCopy: ['./check-pdf-page-import-desktop.mjs','pdfCoreTaggedCopyFixtures','checkPdfCoreTaggedCopyDesktop'],
      pdfCoreReplacement: ['./check-pdf-page-import-desktop.mjs','pdfCoreReplacementFixtures','checkPdfCoreReplacementDesktop'],
      pdfCorePages: ['./check-pdf-core-pages-desktop.mjs', 'pdfCorePagesFixtures', 'checkPdfCorePagesDesktop'],
      pdfCoreReading: ['./check-pdf-core-reading-desktop.mjs', 'pdfCoreReadingFixtures', 'checkPdfCoreReadingDesktop'],
      pdfCoreLineMetrics: ['./check-pdf-core-lines-desktop.mjs', 'pdfCoreLineFixtures', 'checkPdfCoreLineMetricsDesktop'],
      pdfCoreFallback: ['./check-pdf-core-metrics-desktop.mjs', 'pdfCoreMissingFixtures', 'checkPdfCoreFallbackDesktop'],
      pdfCoreClearance: ['./check-pdf-core-metrics-desktop.mjs', 'pdfCoreClearanceFixtures', 'checkPdfCoreClearanceDesktop'],
      pdfCoreMissing: ['./check-pdf-core-metrics-desktop.mjs', 'pdfCoreMissingFixtures', 'checkPdfCoreMissingDesktop'],
      pdfCoreGlyphRanges: ['./check-pdf-core-metrics-desktop.mjs', 'pdfCoreGlyphRangesFixtures', 'checkPdfCoreGlyphRangesDesktop'],
      pdfCorePublic: ['./check-pdf-core-public-desktop.mjs','pdfCorePublicFixtures','checkPdfCorePublicDesktop'],
      pdfCorePublicHoldout: ['./check-pdf-core-public-desktop.mjs','pdfCorePublicHoldoutFixtures','checkPdfCorePublicHoldoutDesktop'],
      pdfCoreBoxes: ['./check-pdf-core-boxes-desktop.mjs','pdfCoreBoxesFixtures','checkPdfCoreBoxesDesktop'],
      pdfCorePaper: ['./check-pdf-core-paper-desktop.mjs', 'pdfCorePaperFixtures', 'checkPdfCorePaperDesktop'],
      pdfCorePrint: ['./check-pdf-print-layout-desktop.mjs', 'pdfCorePrintFixtures', 'checkPdfCorePrintDesktop'],
      pdfPrintLayout: ['./check-pdf-print-layout-desktop.mjs', 'pdfPrintLayoutFixtures', 'checkPdfPrintLayoutDesktop'],
      pdfBatchPrint: ['./check-pdf-batch-print-desktop.mjs', 'pdfBatchPrintFixtures', 'checkPdfBatchPrintDesktop'],
      pdfPrinter: ['./check-pdf-printer-desktop.mjs', 'pdfPrinterFixtures', 'checkPdfPrinterDesktop'],
      pdfCertificate: ['./check-pdf-certificate-desktop.mjs', 'pdfCertificateFixtures', 'checkPdfCertificateDesktop'],
      pdfCertificateSeed: ['./check-pdf-signed-revision-desktop.mjs', 'pdfCertificateSeedFixtures', 'checkPdfCertificateSeedDesktop'],
      pdfExplicitSigningPolicy: ['./check-pdf-signed-revision-desktop.mjs', 'pdfExplicitSigningPolicyFixtures', 'checkPdfExplicitSigningPolicyDesktop'],
      pdfCoreFlatten: ['./check-pdf-page-copies-desktop.mjs','pdfCoreFlattenFixtures','checkPdfCoreFlattenDesktop'],
      pageCopies: ['./check-pdf-page-copies-desktop.mjs', 'pdfPageCopyFixtures', 'checkPdfPageCopiesDesktop'],
      pdfDrafts: ['./check-pdf-drafts-desktop.mjs', 'pdfDraftFixtures', 'checkPdfDraftsDesktop'],
      pdfSessionDraft: ['./check-pdf-drafts-desktop.mjs', 'pdfDraftFixtures', 'checkPdfSessionDraftDesktop'],
      pdfCreation: ['./check-pdf-creation-desktop.mjs', 'pdfCreationFixtures', 'checkPdfCreationDesktop'],
      pdfPreservation: ['./check-pdf-preservation-desktop.mjs', 'pdfPreservationFixtures', 'checkPdfPreservationDesktop'],
      pdfNativeNavigation: ['./check-pdf-native-navigation-desktop.mjs', 'pdfNativeNavigationFixtures', 'checkPdfNativeNavigationDesktop'],
      pdfBookmarkPane: ['./check-pdf-native-navigation-desktop.mjs', 'pdfBookmarkPaneFixtures', 'checkPdfBookmarkPaneDesktop'],
      pdfBookmarkEditing: ['./check-pdf-native-navigation-desktop.mjs', 'pdfBookmarkPaneFixtures', 'checkPdfBookmarkEditingDesktop'],
      pdfLayerPanel: ['./check-pdf-native-navigation-desktop.mjs', 'pdfLayerPanelFixtures', 'checkPdfLayerPanelDesktop'],
      pdfThumbnailNavigation: ['./check-pdf-native-navigation-desktop.mjs', 'pdfThumbnailNavigationFixtures', 'checkPdfThumbnailNavigationDesktop'],
      pdfDragSelection: ['./check-pdf-native-navigation-desktop.mjs', 'pdfNativeNavigationFixtures', 'checkPdfDragSelectionDesktop'],
      pdfCrossPageSelection: ['./check-pdf-cross-page-selection-desktop.mjs', 'pdfCrossPageSelectionFixtures', 'checkPdfCrossPageSelectionDesktop'],
      pdfReaderGlyphs: ['./check-pdf-cross-page-selection-desktop.mjs', 'pdfReaderGlyphFixtures', 'checkPdfReaderGlyphsDesktop'],
      pdfCanvasTools: ['./check-pdf-canvas-tools-desktop.mjs', 'pdfCanvasToolsFixtures', 'checkPdfCanvasToolsDesktop'],
      pdfInkAndFields: ['./check-pdf-ink-and-fields-desktop.mjs', 'pdfInkAndFieldFixtures', 'checkPdfInkAndFieldsDesktop'],
      pdfTouchInput: ['./check-pdf-ink-and-fields-desktop.mjs','pdfPenPressureFixtures','checkPdfTouchDesktop'],
      pdfPenPressure: ['./check-pdf-ink-and-fields-desktop.mjs', 'pdfPenPressureFixtures', 'checkPdfPenPressureDesktop'],
      pdfPageImport: ['./check-pdf-page-import-desktop.mjs', 'pdfPageImportFixtures', 'checkPdfPageImportDesktop'],
      pdfFormMerge: ['./check-pdf-form-merge-desktop.mjs', 'pdfFormMergeFixtures', 'checkPdfFormMergeDesktop'],
      pdfRegionSplit: ['./check-pdf-region-split-desktop.mjs', 'pdfRegionSplitFixtures', 'checkPdfRegionSplitDesktop'],
      pdfTranslation: ['./check-pdf-translation-desktop.mjs', 'pdfTranslationFixtures', 'checkPdfTranslationDesktop'],
      pdfClipboard: ['./check-pdf-translation-desktop.mjs', 'pdfClipboardFixtures', 'checkPdfClipboardDesktop'],
      pdfFindReplace: ['./check-pdf-translation-desktop.mjs', 'pdfFindReplaceFixtures', 'checkPdfFindReplaceDesktop'],
      pdfTextStyle: ['./check-pdf-text-style-desktop.mjs', 'pdfTextStyleFixtures', 'checkPdfTextStyleDesktop'],
      pdfCoreStandard: ['./check-pdf-core-standard-desktop.mjs','pdfCoreStandardFixtures','checkPdfCoreStandardDesktop'],
      pdfCoreShaping: ['./check-pdf-core-shaping-desktop.mjs','pdfCoreShapingFixtures','checkPdfCoreShapingDesktop'],
      pdfEmbeddedFont: ['./check-pdf-embedded-font-desktop.mjs', 'pdfEmbeddedFontFixtures', 'checkPdfEmbeddedFontDesktop'],
      pdfCoreParagraphs: ['./check-pdf-text-block-layout-desktop.mjs', 'pdfCoreParagraphsFixtures', 'checkPdfCoreParagraphsDesktop'],
      pdfTextBlock: ['./check-pdf-text-block-layout-desktop.mjs', 'pdfTextBlockFixtures', 'checkPdfTextBlockDesktop'],
      pdfFormatBrush: ['./check-pdf-format-brush-desktop.mjs', 'pdfFormatBrushFixtures', 'checkPdfFormatBrushDesktop'],
      pdfImageTransform: ['./check-pdf-image-transform-desktop.mjs', 'pdfImageTransformFixtures', 'checkPdfImageTransformDesktop'],
      pdfKeyboard: ['./check-pdf-editor-safety-desktop.mjs', 'pdfEditorSafetyFixtures', 'checkPdfKeyboardDesktop'],
      pdfIsolation: ['./check-pdf-editor-safety-desktop.mjs', 'pdfEditorSafetyFixtures', 'checkPdfIsolationDesktop'],
      syntax: ['./check-pdf-syntax-desktop.mjs', 'pdfSyntaxFixtures', 'checkPdfSyntaxDesktop'],
      signedRevision: ['./check-pdf-signed-revision-desktop.mjs', 'pdfSignedRevisionFixtures', 'checkPdfSignedRevisionDesktop'],
      pdfStaticQuality: ['./check-pdf-signed-revision-desktop.mjs', 'pdfStaticQualityFixtures', 'checkPdfStaticQualityDesktop'],
      certificationScope: ['./check-pdf-signed-revision-desktop.mjs', 'pdfCertificationScopeFixtures', 'checkPdfCertificationScopeDesktop'],
      actionRegistry: ['./check-pdf-action-registry-desktop.mjs', 'pdfActionRegistryFixtures', 'checkPdfActionRegistryDesktop'],
      fastWebCopy: ['./check-pdf-fast-web-copy-desktop.mjs', 'pdfFastWebFixtures', 'checkPdfFastWebDesktop'],
      resourceCleanup: ['./check-pdf-resource-cleanup-desktop.mjs', 'pdfResourceCleanupFixtures', 'checkPdfResourceCleanupDesktop'],
      annotationAppearances: ['./check-pdf-annotation-appearance-registry-desktop.mjs', 'pdfAnnotationAppearanceRegistryFixtures', 'checkPdfAnnotationAppearanceRegistryDesktop'],
      measurementCalibration: ['./check-pdf-measurement-desktop.mjs', 'pdfMeasurementFixtures', 'checkPdfMeasurementDesktop'],
      catalog: ['./check-pdf-catalog-desktop.mjs', 'pdfCatalogFixtures', 'checkPdfCatalogDesktop'],
      catalogStructures: ['./check-pdf-catalog-structures-desktop.mjs', 'pdfCatalogStructuresFixtures', 'checkPdfCatalogStructuresDesktop'],
      pdfCip4Contacts: ['./check-pdf-catalog-structures-desktop.mjs', 'pdfCip4ContactsFixtures', 'checkPdfCip4ContactsDesktop'],
      tagEditing: ['./check-pdf-tag-editing-desktop.mjs', 'pdfTagEditingFixtures', 'checkPdfTagEditingDesktop'],
      taggedPages: ['./check-pdf-tagged-pages-desktop.mjs', 'pdfTaggedPagesFixtures', 'checkPdfTaggedPagesDesktop'],
      taggedPageOrder: ['./check-pdf-tagged-page-order-desktop.mjs', 'pdfTaggedPageOrderFixtures', 'checkPdfTaggedPageOrderDesktop'],
      legacyRc4PageOrder: ['./check-pdf-legacy-page-reorder-desktop.mjs', 'pdfLegacyPageReorderFixtures', 'checkPdfLegacyPageReorderDesktop'],
      profiles: ['./check-pdf-profiles-desktop.mjs', 'pdfProfileFixtures', 'checkPdfProfilesDesktop'],
      profileInspection: ['./check-pdf-profile-inspection-desktop.mjs', 'pdfProfileInspectionFixtures', 'checkPdfProfileInspectionDesktop'],
      structureHierarchy: ['./check-pdf-hierarchy-desktop.mjs', 'pdfHierarchyFixtures', 'checkPdfHierarchyDesktop'],
      pdfXDeclarations: ['./check-pdf-x-declarations-desktop.mjs', 'pdfXDeclarationFixtures', 'checkPdfXDeclarationsDesktop'],
      pdfVtParts: ['./check-pdf-vt-parts-desktop.mjs', 'pdfVtFixtures', 'checkPdfVtPartsDesktop'],
      pdfType1: ['./check-pdf-type1-desktop.mjs', 'pdfType1Fixtures', 'checkPdfType1Desktop'],
      pdfOutputProof: ['./check-pdf-output-proof-desktop.mjs', 'pdfOutputProofFixtures', 'checkPdfOutputProofDesktop'],
      pdfProcessScreenProof: ['./check-pdf-process-screen-proof-desktop.mjs', 'pdfProcessScreenProofFixtures', 'checkPdfProcessScreenProofDesktop'],
      pdfAttachmentPresentation: ['./check-pdf-attachment-presentation-desktop.mjs', 'pdfAttachmentPresentationFixtures', 'checkPdfAttachmentPresentationDesktop'],
      pdfCollectionFolderPresentation: ['./check-pdf-collection-folder-presentation-desktop.mjs', 'pdfCollectionFolderPresentationFixtures', 'checkPdfCollectionFolderPresentationDesktop'],
      pdfAlternateImages: ['./check-pdf-alternate-images-desktop.mjs', 'pdfAlternateImageFixtures', 'checkPdfAlternateImagesDesktop'],
      pdfStencilSoftMask: ['./check-pdf-stencil-soft-mask-desktop.mjs', 'pdfStencilSoftMaskFixtures', 'checkPdfStencilSoftMaskDesktop'],
      pdfSpecialAnnotations: ['./check-pdf-special-annotations-desktop.mjs', 'pdfSpecialAnnotationFixtures', 'checkPdfSpecialAnnotationsDesktop'],
      pdfEmbeddedMedia: ['./check-pdf-embedded-media-desktop.mjs', 'pdfEmbeddedMediaFixtures', 'checkPdfEmbeddedMediaDesktop'],
      pdfLegacyMedia: ['./check-pdf-arlington-legacy-media-desktop.mjs', 'pdfLegacyMediaFixtures', 'checkPdfLegacyMediaDesktop'],
      pdfPopup: ['./check-pdf-arlington-popup-desktop.mjs', 'pdfPopupFixtures', 'checkPdfPopupDesktop'],
      pdfExternalXref: ['./check-pdf-external-xref-desktop.mjs', 'pdfExternalXrefFixtures', 'checkPdfExternalXrefDesktop'],
      pdfEmbeddedNavigation: ['./check-pdf-arlington-remaining-desktop.mjs', 'pdfEmbeddedNavigationFixtures', 'checkPdfEmbeddedNavigationDesktop'],
      pdfLayoutAttributes: ['./check-pdf-arlington-remaining-desktop.mjs', 'pdfLayoutAttributeFixtures', 'checkPdfLayoutAttributeDesktop'],
      pdfPrintOverlays: ['./check-pdf-arlington-remaining-desktop.mjs', 'pdfPrintOverlayFixtures', 'checkPdfPrintOverlayDesktop'],
      pdfLegacyForm: ['./check-pdf-legacy-form-desktop.mjs', 'pdfLegacyFormFixtures', 'checkPdfLegacyFormDesktop'],
      pdfPrintDestinations: ['./check-pdf-print-tagged-destination-desktop.mjs', 'pdfPrintDestinationsFixtures', 'checkPdfPrintDestinationsDesktop'],
      pdfModelPreview: ['./check-pdf-3d-preview-desktop.mjs', 'pdfModelPreviewFixtures', 'checkPdfModelPreviewDesktop'],
      pdfClassic3d: ['./check-pdf-classic-3d-desktop.mjs', 'pdfClassic3dFixtures', 'checkPdfClassic3dDesktop'],
      pdfClassic3dNodes: ['./check-pdf-classic-3d-desktop.mjs', 'pdfClassic3dNodeFixtures', 'checkPdfClassic3dNodeDesktop'],
      pdfClassic3dAnimation: ['./check-pdf-classic-3d-desktop.mjs', 'pdfClassic3dAnimationFixtures', 'checkPdfClassic3dAnimationDesktop'],
      pdfClassic3dGeoreference: ['./check-pdf-classic-3d-desktop.mjs', 'pdfClassic3dGeoreferenceFixtures', 'checkPdfClassic3dGeoreferenceDesktop'],
      pdfCoreAlignment: ['./check-pdf-core-alignment-desktop.mjs','pdfCoreAlignmentFixtures','checkPdfCoreAlignmentDesktop'],
      pdfCoreVertical: ['./check-pdf-core-vertical-desktop.mjs','pdfCoreVerticalFixtures','checkPdfCoreVerticalDesktop'],
      pdfCoreQueue: ['./check-pdf-queue-desktop.mjs','pdfCoreQueueFixtures','checkPdfCoreQueueDesktop'],
      pdfCoreSlides: ['./check-pdf-pptx-conversion-desktop.mjs','pdfCoreSlideFixtures','checkPdfCoreSlidesDesktop'],
      pdfPptxConversion: ['./check-pdf-pptx-conversion-desktop.mjs', 'pdfPptxConversionFixtures', 'checkPdfPptxConversionDesktop'],
      pdfXlsxConversion: ['./check-pdf-xlsx-conversion-desktop.mjs', 'pdfXlsxConversionFixtures', 'checkPdfXlsxConversionDesktop'],
      pdfCoreWord: ['./check-pdf-docx-conversion-desktop.mjs','pdfCoreWordFixtures','checkPdfCoreWordDesktop'],
      pdfDocxConversion: ['./check-pdf-docx-conversion-desktop.mjs', 'pdfDocxConversionFixtures', 'checkPdfDocxConversionDesktop'],
      pdfLinkedContents: ['./check-pdf-linked-contents-desktop.mjs', 'pdfLinkedContentsFixtures', 'checkPdfLinkedContentsDesktop'],
      pdfHistoricalEngineering: ['./check-pdf-historical-engineering-desktop.mjs', 'pdfHistoricalEngineeringFixtures', 'checkPdfHistoricalEngineeringDesktop'],
      pdfConformanceCopy: ['./check-pdf-conformance-copy-desktop.mjs', 'pdfConformanceCopyFixtures', 'checkPdfConformanceCopyDesktop'],
      printProfiles: ['./check-pdf-print-profiles-desktop.mjs', 'pdfPrintProfileFixtures', 'checkPdfPrintProfilesDesktop'],
      graphicsOperators: ['./check-pdf-graphics-operators-desktop.mjs', 'pdfGraphicsOperatorFixtures', 'checkPdfGraphicsOperatorsDesktop'],
      textOperators: ['./check-pdf-text-operators-desktop.mjs', 'pdfTextOperatorFixtures', 'checkPdfTextOperatorsDesktop'],
      colorShadings: ['./check-pdf-color-shadings-desktop.mjs', 'pdfColorShadingFixtures', 'checkPdfColorShadingsDesktop'],
      imageCodecs: ['./check-pdf-image-codecs-desktop.mjs', 'pdfImageCodecFixtures', 'checkPdfImageCodecsDesktop'],
      transparency: ['./check-pdf-transparency-desktop.mjs', 'pdfTransparencyFixtures', 'checkPdfTransparencyDesktop'],
      iccIntents: ['./check-pdf-icc-intents-desktop.mjs', 'pdfIccIntentFixtures', 'checkPdfIccIntentsDesktop'],
      cidFonts: ['./check-pdf-cid-fonts-desktop.mjs', 'pdfCidFontFixtures', 'checkPdfCidFontsDesktop'],
      pdfClusterSelection: ['./check-pdf-cluster-selection-desktop.mjs','pdfClusterSelectionFixtures','checkPdfClusterSelectionDesktop'],
      pdfContinuedContent: ['./check-pdf-continued-content-desktop.mjs','pdfContinuedContentFixtures','checkPdfContinuedContentDesktop'],
      readingOrder: ['./check-pdf-reading-order-desktop.mjs', 'pdfReadingOrderFixtures', 'checkPdfReadingOrderDesktop'],
      fontFallback: ['./check-pdf-font-fallback-desktop.mjs', 'pdfFontFallbackFixtures', 'checkPdfFontFallbackDesktop'],
      glyphHit: ['./check-pdf-glyph-hit-desktop.mjs', 'pdfGlyphHitFixtures', 'checkPdfGlyphHitDesktop'],
      accessibleReading: ['./check-pdf-accessible-reading-desktop.mjs', 'pdfAccessibleReadingFixtures', 'checkPdfAccessibleReadingDesktop'],
      pdfNativeAccessibility: ['./check-pdf-accessible-reading-desktop.mjs', 'pdfAccessibleReadingFixtures', 'checkPdfNativeAccessibilityDesktop'],
      pdfVoiceOver: ['./check-pdf-accessible-reading-desktop.mjs', 'pdfAccessibleReadingFixtures', 'checkPdfVoiceOverDesktop'],
      pdfLateTile: ['./check-pdf-late-tile-desktop.mjs', 'pdfLateTileFixtures', 'checkPdfLateTileDesktop'],
      pdfCoreTileSwitch: ['./check-pdf-raster-tiles-desktop.mjs', 'pdfCoreTileSwitchFixtures', 'checkPdfCoreTileSwitchDesktop'],
      rasterTiles: ['./check-pdf-raster-tiles-desktop.mjs', 'pdfRasterTileFixtures', 'checkPdfRasterTilesDesktop'],
      pathHit: ['./check-pdf-path-hit-desktop.mjs', 'pdfPathHitFixtures', 'checkPdfPathHitDesktop'],
      annexQ: ['./check-pdf-annex-q-desktop.mjs', 'pdfAnnexQFixtures', 'checkPdfAnnexQDesktop'],
      overprint: ['./check-pdf-overprint-desktop.mjs', 'pdfOverprintFixtures', 'checkPdfOverprintDesktop'],
      pdfArrangeObjects: ['./check-pdf-vector-objects-desktop.mjs','pdfVectorFixtures','checkPdfArrangeDesktop'],
      vectorObjects: ['./check-pdf-vector-objects-desktop.mjs', 'pdfVectorFixtures', 'checkPdfVectorDesktop'],
      vectorAppearance: ['./check-pdf-vector-objects-desktop.mjs', 'pdfVectorAppearanceFixtures', 'checkPdfVectorAppearanceDesktop'],
      formObjects: ['./check-pdf-vector-objects-desktop.mjs', 'pdfFormObjectFixtures', 'checkPdfFormObjectsDesktop'],
      objectPicks: ['./check-pdf-object-picks-desktop.mjs', 'pdfObjectPickFixtures', 'checkPdfObjectPicksDesktop'],
      selectionHistory: ['./check-pdf-selection-history-desktop.mjs', 'pdfSelectionHistoryFixtures', 'checkPdfSelectionHistoryDesktop'],
      macIme: ['./check-pdf-ime-desktop.mjs', 'pdfImeFixtures', 'checkPdfImeDesktop'],
      macInlineIme: ['./check-pdf-ime-desktop.mjs', 'pdfImeFixtures', 'checkPdfInlineImeDesktop'],
      macToolbarIme: ['./check-pdf-ime-desktop.mjs', 'pdfToolbarImeFixtures', 'checkPdfToolbarImeDesktop'],
      chromiumImeCommit: ['./check-pdf-ime-desktop.mjs', 'pdfImeFixtures', 'checkPdfImeCommitReplay'],
      pdfImeCancellationReplay: ['./check-pdf-ime-desktop.mjs', 'pdfImeFixtures', 'checkPdfImeCancellationReplay'],
    };
    for (const scenario of new Set(process.env.MOKREW_PDF_SCENARIO.split(','))) {
      assert.ok(Object.hasOwn(modules, scenario), 'Unknown PDF desktop scenario: ' + scenario);
      const [path, fixtureExport, checkExport] = modules[scenario];
      const module = await import(path);
      for (const fixture of module[fixtureExport]) {
        const [name, destination] = Array.isArray(fixture) ? fixture : [fixture, basename(fixture)];
        copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'pdf', name), join(project, destination));
      }
      pdfScenarios.push(module[checkExport]);
    }
  }
  const savedReadingOrderFixture = 'pptx-27-saved-reading-order.pptx';
  const checklistDocuments = [
    ['docx', 'docx-03-repeated-table-headers.docx'],
    ['docx', 'docx-07-fields-drawing-math.docx'],
    ['docx', 'docx-09-section-paper-settings.docx'],
    ['docx', 'docx-10-section-columns-and-breaks.docx'],
    ['docx', 'docx-11-section-caret.docx'],
    ['docx', 'docx-12-footnotes-across-pages.docx'],
    ['docx', 'docx-13-facing-zoom-and-labels.docx'],
    ['docx', 'docx-14-embedded-font-and-paragraph-flow.docx'],
    ['docx', 'docx-15-paragraph-pagination.docx'],
    ['docx', 'docx-16-character-formatting.docx'],
    ['docx', 'docx-17-paragraph-surfaces-and-tabs.docx'],
    ['docx', 'docx-18-named-style-inheritance.docx'],
    ['docx', 'docx-19-operating-procedures-numbering.docx'],
    ['docx', 'docx-20-reservoir-table-register.docx'],
    ['docx', 'docx-21-valve-handover-table-layout.docx'],
    ['docx', 'docx-22-relay-cabinet-stories.docx'],
    ['docx', 'docx-23-valve-marker-pictures.docx'],
    ['docx', 'docx-24-gantry-clearance-anchors.docx'],
    ['docx', 'docx-25-relief-valve-review.docx'],
    ['docx', 'docx-26-tide-gate-revision-batches.docx'],
    ['docx', 'docx-27-spillway-relay-comment-threads.docx'],
    ['docx', 'docx-28-auxiliary-relay-original.docx'],
    ['docx', 'docx-28-auxiliary-relay-revised.docx'],
    ['docx', 'docx-29-gate-signal-handoff-accessible-order.docx'],
    ['docx', 'docx-30-actuator-release-print-layout.docx'],
    ['docx', 'docx-31-yard-switchgear-booklet.docx'],
    ['docx', 'docx-32-river-gate-asset-register.docx'],
    ['docx', 'docx-33-reservoir-flow-equations.docx'],
    ['docx', 'docx-34-intake-calibration-worksheet.docx'],
    ['docx', 'comparison-34-corrected-calibration.docx'],
    ['docx', 'comparison-31-native-book-fold-reverse.docx'],
    ['xlsx', 'xlsx-01-operations-workbook.xlsx'],
    ['xlsx', 'xlsx-02-sparse-grid-last-cell.xlsx'],
    ['xlsx', 'xlsx-04-tables-validation-review.xlsx'],
    ['xlsx', 'xlsx-05-formula-references-and-errors.xlsx'],
    ['xlsx', 'xlsx-09-calendar-cases.xlsx'],
    ['xlsx', 'xlsx-10-formula-auditing.xlsx'],
    ['xlsx', 'xlsx-11-formula-entry.xlsx'],
    ['xlsx', 'xlsx-12-criteria-and-products.xlsx'],
    ['xlsx', 'xlsx-13-typed-statistics-and-pairs.xlsx'],
    ['xlsx', 'xlsx-14-order-statistics.xlsx'],
    ['xlsx', 'xlsx-15-distribution-and-regression.xlsx'],
    ['xlsx', 'xlsx-16-engineering-conversions.xlsx'],
    ['xlsx', 'xlsx-17-probability-distributions.xlsx'],
    ['xlsx', 'xlsx-18-financial-schedules.xlsx'],
    ['xlsx', 'xlsx-19-bonds-and-treasury-securities.xlsx'],
    ['xlsx', 'xlsx-20-database-functions.xlsx'],
    ['xlsx', 'xlsx-21-lookup-and-reference.xlsx'],
    ['xlsx', 'xlsx-22-sheet-views-and-panes.xlsx'],
    ['xlsx', 'xlsx-23-number-formats-and-preview.xlsx'],
    ['xlsx', 'xlsx-24-axis-geometry-and-visibility.xlsx'],
    ['xlsx', 'xlsx-24b-axis-geometry-arial.xlsx'],
    ['xlsx', 'xlsx-25-merge-anchors-and-edit-policy.xlsx'],
    ['xlsx', 'xlsx-26-metadata-merge-and-split.xlsx'],
    ['xlsx', 'xlsx-27-text-layout-and-auto-fit.xlsx'],
    ['xlsx', 'xlsx-28-rtl-worksheet-and-split-view.xlsx'],
    ['xlsx', 'comparison-28-rtl-worksheet-and-split-view.xlsx'],
    ['xlsx', 'xlsx-29-pressure-register-filters.xlsx'],
    ['xlsx', 'comparison-29-pressure-register-filters.xlsx'],
    ['xlsx', 'unfiltered-29-pressure-register-filters.xlsx'],
    ['xlsx', 'xlsx-30-validation-release-register.xlsx'],
    ['xlsx', 'comparison-30-validation-release-register.xlsx'],
    ['xlsx', 'unvalidated-30-validation-release-register.xlsx'],
    ['xlsx', 'xlsx-31-cold-chain-rule-priorities.xlsx'],
    ['xlsx', 'comparison-31-cold-chain-rule-priorities.xlsx'],
    ['xlsx', 'range-edited-31-cold-chain-rule-priorities.xlsx'],
    ['xlsx', 'removed-31-cold-chain-rule-priorities.xlsx'],
    ['xlsx', 'unformatted-31-cold-chain-rule-priorities.xlsx'],
    ['xlsx', 'xlsx-32-manifest-and-deposit-ledger.xlsx'],
    ['xlsx', 'comparison-32-manifest-and-deposit-ledger.xlsx'],
    ['xlsx', 'deduplicated-32-manifest-and-deposit-ledger.xlsx'],
    ['xlsx', 'xlsx-32b-classic-conditional-icons.xlsx'],
    ['xlsx', 'xlsx-33-tide-transfer-record-form.xlsx'],
    ['xlsx', 'appended-33-tide-transfer-record-form.xlsx'],
    ['xlsx', 'blocked-33-tide-transfer-record-form.xlsx'],
    ['xlsx', 'xlsx-34-transfer-rollups-and-cleanup.xlsx'],
    ['xlsx', 'expected-34-transfer-rollups-and-cleanup.xlsx'],
    ['xlsx', 'blocked-34-transfer-rollups-and-cleanup.xlsx'],
    ['pptx', 'pptx-05-hidden-slides-and-notes.pptx'],
    ['pptx', 'pptx-06-embedded-pictures-and-links.pptx'],
    ['pptx', 'pptx-08-slide-transitions.pptx'],
    ['pptx', 'pptx-09-native-show-settings.pptx'],
    ['pptx', 'pptx-10-saved-view-and-guides.pptx'],
    ['pptx', 'pptx-11-zoom-navigation.pptx'],
    ['pptx', 'pptx-12-native-text-search.pptx'],
    ['pptx', 'pptx-13-native-text-replacement.pptx'],
    ['pptx', 'pptx-14-sections-outline-and-notes.pptx'],
    ['pptx', 'pptx-15-section-organization.pptx'],
    ['pptx', 'pptx-16-cross-file-slide-import.pptx'],
    ['pptx', 'pptx-17-master-layout-design.pptx'],
    ['pptx', 'pptx-18-canvas-geometry-and-groups.pptx'],
    ['pptx', 'pptx-19-object-clipboard-and-trigger.pptx'],
    ['pptx', 'pptx-20-object-painters-and-drawing.pptx'],
    ['pptx', 'pptx-21-text-ranges-symbols-and-fields.pptx'],
    ['pptx', 'pptx-22-paragraph-properties-and-lists.pptx'],
    ...pptxPictureAstFixtures.map(name => ['pptx', name]),
    ['pptx', 'pptx-24-picture-colour-and-luminance.pptx'],
    ['pptx', 'pptx-25-picture-sources-and-vector-graphics.pptx'],
    ['pptx', 'regressions/pptx-90-icon-paint-and-shared-vector-resources.pptx'],
    ['pptx', 'pptx-27-decorative-reading-order-and-group-layers.pptx'],
    ['pptx', 'pptx-28-native-table-valve-handover.pptx'],
    ['pptx', 'pptx-29-native-table-selection-and-margins.pptx'],
    ['pptx', 'pptx-30-native-table-borders-fills-and-style-presets.pptx'],
    ['pptx', 'pptx-31-native-chart-workbooks-and-series-ranges.pptx'],
    ['pptx', 'pptx-32-native-chart-layout-style-and-labels.pptx'],
    ['pptx', 'pptx-33-native-chart-series-axes-and-data-table.pptx'],
    ['pptx', 'pptx-34-native-picture-batch-and-export.pptx'],
    ['pdf', 'pdf-01-operations-report.pdf'],
    ['pdf', 'pdf-02-page-boxes-rotation-labels.pdf'],
    ['pdf', 'pdf-04-annotations-and-attachment.pdf'],
    ['pdf', 'pdf-09-page-organization.pdf'],
    ['pdf', 'pdf-10-facing-pages.pdf'],
    ['pdf', 'pdf-11-native-presentation.pdf'],
    ['pdf', 'pdf-12-presentation-layers.pdf'],
    ['pdf', 'pdf-13-actions-and-annotation-properties.pdf'],
    ['pdf', 'pdf-14-form-tree-and-validation.pdf'],
    ['pdf', 'pdf-15-widget-tab-order.pdf'],
    ['pdf', 'pdf-16-form-field-design.pdf'],
    ['pdf', 'pdf-17-field-data-and-flatten.pdf'],
    ['pdf', 'pdf-18-annotation-review-and-measurement.pdf'],
    ['pdf', 'pdf-19-annotation-exchange.pdf'],
    ['pdf', 'pdf-20-scanned-registration-and-ocr.pdf'],
    ['pdf', 'pdf-21-scan-adjustments-and-export.pdf'],
    ['pdf', 'pdf-22-berth-intake-original.pdf'],
    ['pdf', 'comparison-22-berth-intake-revision.pdf'],
    ['pdf', 'pdf-23-mixed-scan-image-reference.pdf'],
    ['pdf', 'pdf-24-editable-scan-register.pdf'],
    ['pdf', 'pdf-25-release-review-redaction-marks.pdf'],
    ['pdf', 'pdf-ui-118-hidden-visible-20261212-a9f3.pdf'],
    ['pdf', 'pdf-26-native-removal-and-revisions.pdf'],
    ['pdf', 'pdf-27-rotated-text-and-native-ocr-redaction.pdf'],
    ['pdf', 'pdf-28-native-path-difference.pdf'],
    ['pdf', 'pdf-29-shared-image-and-soft-mask.pdf'],
    ['pdf', 'comparison-29-shared-form-jpeg-and-packed-samples.pdf'],
    ['pdf', 'pdf-30-signature-fields-and-appearances.pdf'],
    ['pdf', 'comparison-30-certified-first-revision.pdf'],
    ['pdf', 'comparison-30-certified-and-approved.pdf'],
    ['pdf', 'comparison-30-modified-signed-bytes.pdf'],
    ['pdf', 'comparison-30-extra-gap-with-valid-cms.pdf'],
    ['pdf', 'comparison-30-cades-and-field-lock.pdf'],
    ['pdf', 'comparison-30-certified-no-changes.pdf'],
    ['pdf', 'comparison-30-relisted-older-signature.pdf'],
    ['pdf', 'comparison-30-replaced-older-signature.pdf'],
    ['pdf', 'signature-30-blue-review.png'],
    ['pdf', 'signature-30-green-review.png'],
    ['pdf', 'pdf-31-control-room-signoff.pdf'],
    ['pdf', 'comparison-31-locked-dispatch-field.pdf'],
    ['pdf', 'pdf-32-embedded-rfc3161-timestamp.pdf'],
    ['pdf', 'comparison-32-document-timestamp.pdf'],
    ['pdf', 'comparison-32-unrelated-signature-timestamp.pdf'],
    ['pdf', 'comparison-32-indexed-dss.pdf'],
    ['pdf', 'comparison-32-malformed-dss.pdf'],
    ['pdf', 'comparison-33-authorized-delegated-ocsp.pdf'],
    ['pdf', 'comparison-33-document-timestamp-archived-proof.pdf'],
    ['pdf', 'comparison-33-forged-status-proof.pdf'],
    ['pdf', 'comparison-33-marked-revocation-proof.pdf'],
    ['pdf', 'comparison-33-no-verified-time.pdf'],
    ['pdf', 'comparison-33-nonmatching-validation-time.pdf'],
    ['pdf', 'comparison-33-revoked-after-verified-time.pdf'],
    ['pdf', 'comparison-33-unauthorized-ocsp-signer.pdf'],
    ['pdf', 'pdf-33-offline-signature-validation.pdf'],
    ['pdf', 'pdf-34-calibration-packet-protection.pdf'],
    ['pdf', 'comparison-34-aes128-calibration-packet.pdf'],
    ['pdf', 'comparison-34-rc4-calibration-packet.pdf'],
    ['pdf', 'comparison-34-r6-explicit-crypt-filters.pdf'],
  ];
  const checkpoint35Documents = [
    ['docx', 'docx-35-intake-operation-ledger.docx'],
    ['xlsx', 'xlsx-35-native-range-pivot.xlsx'],
    ['xlsx', 'comparison-35-native-range-pivot.xlsx'],
    ['xlsx', 'blocked-35-native-range-pivot.xlsx'],
    ['pptx', 'pptx-35-picture-native-glow-shadow-reflection.pptx'],
    ['pdf', 'pdf-35-canal-survey-page-tree.pdf'],
    ['pdf', 'comparison-35-pages-parent-cycle.pdf'],
    ['pdf', 'comparison-35-pages-self-parent.pdf'],
    ['pdf', 'comparison-35-pages-inner-count-mismatch.pdf'],
    ['pdf', 'comparison-35-pages-root-count-mismatch.pdf'],
  ];
  if (checklist || checkpoint35) {
    const fixtures = checklist ? [...checklistDocuments, ...checkpoint35Documents] : checkpoint35Documents;
    for (const [format, name] of fixtures) {
      copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', format, name), join(project, basename(name)));
    }
    for (const id of ['e257', 'e258', 'e259']) {
      copyFileSync(join(project, 'pptx-35-picture-native-glow-shadow-reflection.pptx'), join(project, 'pptx-35-' + id + '.pptx'));
    }
  } else if (pdfLegacyChecklist) {
    for (const [format, name] of checklistDocuments) {
      if (format === 'pdf') copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', format, name), join(project, name));
    }
  }
  if (checklist || process.env.MOKREW_PPTX_SCENARIO?.split(',').includes('nativeTables')) {
    const { preparePptxNativeTableCopies } = await import('./check-pptx-native-tables-desktop.mjs');
    preparePptxNativeTableCopies(project);
  }
  if (process.env.MOKREW_PPTX_SCENARIO?.split(',').includes('slideImport')) {
    const { preparePptxSlideImportCopies } = await import('./check-pptx-import-slides-desktop.mjs');
    preparePptxSlideImportCopies(project);
  }
  if (process.env.MOKREW_PPTX_SCENARIO?.split(',').includes('transitions')) {
    const { preparePptxMorphFallback } = await import('./check-pptx-transitions-desktop.mjs');
    preparePptxMorphFallback(project);
  }
  if (process.env.MOKREW_PPTX_SCENARIO?.split(',').includes('transitionMissing')) {
    const { preparePptxMissingSoundCopies } = await import('./check-pptx-transition-sound-desktop.mjs');
    await preparePptxMissingSoundCopies(project);
  }
  if (process.env.MOKREW_PPTX_SCENARIO?.split(',').includes('homeLayout')) {
    const { preparePptxLayoutTest } = await import('./check-pptx-slide-thumbnails-desktop.mjs');
    preparePptxLayoutTest(project);
  }
  if (process.env.MOKREW_PPTX_SCENARIO?.split(',').includes('canvasKeys')) {
    const { preparePptxTitleCopy } = await import('./check-pptx-slide-thumbnails-desktop.mjs');
    preparePptxTitleCopy(project);
  }
  if (process.env.MOKREW_PPTX_SCENARIO?.split(',').includes('scopeAudit')) {
    const { preparePptxScopeCopies } = await import('./check-pptx-file-actions-desktop.mjs');
    preparePptxScopeCopies(project);
  }
  if (process.env.MOKREW_PPTX_SCENARIO?.split(',').includes('sectionContext')) {
    const { preparePptxSectionMenuCopies } = await import('./check-pptx-slide-thumbnails-desktop.mjs');
    preparePptxSectionMenuCopies(project);
  }
  if (process.env.MOKREW_PPTX_SCENARIO?.split(',').some(scene => ['pictureBatch','pictureExport','pictureOptions','pictureDeck'].includes(scene))) {
    const { preparePptxPictureBatchCopies } = await import('./check-pptx-picture-batch-desktop.mjs');
    preparePptxPictureBatchCopies(project);
  }
  if (checklist) {
    copyFileSync(join(project, 'pptx-27-decorative-reading-order-and-group-layers.pptx'), join(project, savedReadingOrderFixture));
    copyFileSync(join(project, 'pptx-31-native-chart-workbooks-and-series-ranges.pptx'), join(project, 'pptx-31-round-trip.pptx'));
    copyFileSync(join(project, 'pptx-32-native-chart-layout-style-and-labels.pptx'), join(project, 'pptx-32-round-trip.pptx'));
    copyFileSync(join(project, 'pptx-33-native-chart-series-axes-and-data-table.pptx'), join(project, 'pptx-33-round-trip.pptx'));
    copyFileSync(join(project, 'pptx-34-native-picture-batch-and-export.pptx'), join(project, 'pptx-34-round-trip.pptx'));
  }
  if (checklist || pdfLegacyChecklist) {
    copyFileSync(join(project, 'pdf-30-signature-fields-and-appearances.pdf'), join(project, 'pdf-30-reopened-signature-appearance.pdf'));
    for (const name of ['rsa-test-identity.p12', 'ec-test-identity.p12'])
      copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'pdf', 'signing-31', name), join(project, name));
    const scans = join(project, 'scan-23-images');
    mkdirSync(scans);
    for (const name of ['01-intake-gray.jpg', '02-route-overlay.png', '03-release-turned.jpg', '04-final-review.webp']) {
      copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'pdf', 'scan-23-images', name), join(scans, name));
    }
    const pdfEnginePath = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
    const { createPdf2DocumentSession } = await import(pathToFileURL(join(pdfEnginePath, 'editing/pdfDocumentSession.js')));
    const { createPdfIncrementalUpdate } = await import(pathToFileURL(join(pdfEnginePath, 'document/pdfDocumentModel.js')));
    const { pdfName, pdfStream } = await import(pathToFileURL(join(pdfEnginePath, 'editing/pdfSessionMutationValues.js')));
    const originalScan = 'pdf-23-mixed-scan-image-reference.pdf';
    const model = createPdf2DocumentSession(originalScan, readFileSync(join(project, originalScan))).ast().model;
    writeFileSync(join(project, 'partially-damaged-scan.pdf'), createPdfIncrementalUpdate(model, { objects: [
      { ref: model.getPages()[0].dict.entries.Contents,
        value: pdfStream(Buffer.from('broken flate stream'), { Filter: pdfName('FlateDecode') }) },
    ] }));
    copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'pdf', 'pdf-17-field-import.xfdf'), join(project, 'pdf-17-field-import.xfdf'));
    copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'pdf', 'pdf-19-review-exchange.xfdf'), join(project, 'pdf-19-review-exchange.xfdf'));
    writeFileSync(join(project, 'clearance.txt'), 'Gate 4 / Clearance verified\n');
    if (pdfLegacyChecklist && pdfLegacyLayerFixture) copyFileSync(pdfLegacyLayerFixture, join(project, 'screen-and-print-layers.pdf'));
  }
  if (checklist) {
    const vectorGraphic = 'pptx-25-replacement-route.svg';
    copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'pptx', vectorGraphic), join(project, vectorGraphic));
    const sourcePictureSlide = unzipSync(readFileSync(join(project, 'pptx-23-picture-editing-and-shared-assets.pptx')));
    writeFileSync(join(project, 'replacement-pressure-diagram.png'), sourcePictureSlide['ppt/media/image5.png']);
    const { makeWrappedRowSample } = await import('./check-docx-table-roundtrip-desktop.mjs');
    makeWrappedRowSample(project);
    for (const theme of ['source', 'destination']) copyFileSync(join(project, 'pptx-15-section-organization.pptx'), join(project, 'reuse-slides-' + theme + '.pptx'));
    if (savedChecklistSamples) for (const name of ['screen-and-print-layers.pdf', 'slide-hover-link.pptx']) {
      copyFileSync(join(savedChecklistSamples, name), join(project, name));
    }
    const linkedWord = 'sample1-note-special-stories-e2e.docx';
    copyFileSync(join(mediaFixture, '__echoink_docx_e2e__', linkedWord), join(project, linkedWord));
    const original = unzipSync(readFileSync(join(mediaFixture, 'files', 'sample1.pptx')));
    const transform = /<a:xfrm(?:\s[^>]*)?>[\s\S]*?<\/a:xfrm>/u;
    const title = xml => [...xml.matchAll(/<p:sp(?:\s[^>]*)?>[\s\S]*?<\/p:sp>/gu)]
      .map(match => match[0]).find(shape => /<p:ph\b[^>]*\btype="title"/u.test(shape));
    const editTitle = (entries, path, change) => {
      const xml = Buffer.from(entries[path]).toString();
      const shape = title(xml);
      assert.ok(shape && transform.test(shape));
      entries[path] = Buffer.from(xml.replace(shape, change(shape)));
    };
    const setIndex = shape => shape.replace('<p:ph type="title"/>', '<p:ph type="title" idx="5"/>');
    editTitle(original, 'ppt/slides/slide2.xml', shape => setIndex(shape).replace(transform, ''));
    const differentLayout = { ...original };
    editTitle(differentLayout, 'ppt/slideLayouts/slideLayout2.xml', shape =>
      setIndex(shape).replace('x="1523880" y="1122480"', 'x="1117600" y="1524000"'));
    editTitle(original, 'ppt/slideLayouts/slideLayout2.xml', shape => setIndex(shape).replace(transform, ''));
    writeFileSync(join(project, 'layout-source.pptx'), zipSync(differentLayout));
    writeFileSync(join(project, 'master-source.pptx'), zipSync(original));
  }
  const workspaceStart = performance.timeOrigin + performance.now();
  const workspace = await host.runtime.dispatch('workspace.add', { name: 'Desktop workspace alias', path: project });
  const workspaceAdded = performance.timeOrigin + performance.now();
  if (checklist || pdfLegacyChecklist) {
    const savedFixture = async (name, command) => {
      const { id } = await host.runtime.dispatch('document.open', { workspace: workspace.id, path: join(project, name) });
      await host.runtime.dispatch('document.mode', { id, edit: true });
      await host.runtime.dispatch('document.command', { id, command });
      await host.runtime.dispatch('document.save', { id });
      await host.runtime.dispatch('document.discard', { id });
    };
    if (checklist) await savedFixture('xlsx-01-operations-workbook.xlsx', { kind: 'workbook.upsertDefinedName', name: 'ReadingWindow', formula: "'Readings'!$B$4:$C$6" });
    await savedFixture('pdf-01-operations-report.pdf', { kind: 'pdf.addNamedDestination', name: 'Measured output',
      pageNumber: 4, fit: 'XYZ', parameters: [36, 728, 1.25] });
  }
  await host.runtime.dispatch('workspace.select', { id: workspace.id });
  const firstChat = await host.runtime.dispatch('session.new', { name: 'Desktop fixture session', workspace: workspace.id });
  const secondChat = await host.runtime.dispatch('session.new', { name: 'Desktop second session', workspace: workspace.id });
  const nativeXlsxVoiceOver = process.env.MOKREW_VOICEOVER_SIGNAL_DIR && process.env.MOKREW_XLSX_SCENARIO === 'voiceOver';
  const focusedXlsx = nativeXlsxVoiceOver || process.env.MOKREW_XLSX_SCENARIO_ONLY === '1' && xlsxScenarios.length > 0;
  const nativeVoiceOver = nativeXlsxVoiceOver || process.env.MOKREW_VOICEOVER_SIGNAL_DIR
    && (docxBatch === '46' && process.env.MOKREW_DOCX_SCENARIO === 'voiceOver'
      || process.env.MOKREW_PPTX_SCENARIO === 'voiceOver' || process.env.MOKREW_PDF_SCENARIO === 'pdfVoiceOver');
  const nativeAudience = process.env.MOKREW_PPTX_SCENARIO === 'presenter' && process.env.MOKREW_PPTX_AUDIENCE_DISPLAY;
  const nativeIme = process.env.MOKREW_PDF_SCENARIO?.split(',').some(name => ['macIme','macInlineIme','macToolbarIme'].includes(name));
  const visiblePdf = process.env.MOKREW_PDF_DESKTOP_VISIBLE === '1' && Boolean(process.env.MOKREW_PDF_SCENARIO);
  const nativePptxIme = ['macIme', 'macToolbarIme', 'macModeIme', 'macCoordinateIme', 'macListIme', 'macNoteIme'].includes(process.env.MOKREW_PPTX_SCENARIO);
  const nativeThumbnailMove = process.env.MOKREW_PPTX_SCENARIO?.split(',').some(name => name === 'thumbnailMove' || name === 'thumbnailGridEdge');
  const nativeSlideDialogs = ['nativeBar','nativeBarEdit','nativeBarShow','nativeWindow','nativePackage','nativeMasters','nativeInsert','nativeInk','nativeMenus','fileClose','overlayBoundary', 'printNative', 'captureDenied', 'captureCancel', 'captureCards', 'pictureCarousel', 'showRecording', 'nativeDisplays', 'nativeAudience'].includes(process.env.MOKREW_PPTX_SCENARIO);
  const uiBenchmark=process.env.MOKREW_PPTX_SCENARIO==='uiBenchmark';
  const visibleDesktop = nativeVoiceOver || nativeAudience || nativeIme || nativePptxIme || nativeThumbnailMove || nativeSlideDialogs
    || ((uiBenchmark || process.env.MOKREW_PPTX_SCENARIO==='showPause') && process.env.MOKREW_UI_VISIBLE==='1');
  const nativeXlsxIme = process.env.MOKREW_XLSX_MACOS_IME_HELPER && process.env.MOKREW_XLSX_SCENARIO?.split(',').includes('visualInput');
  const nativeXlsxWindow = focusedXlsx && process.env.MOKREW_XLSX_NATIVE_WINDOW === '1';
  const docxPinyin = docxScenarioOnly && (['coreMacIme','paperImeProjection','nativeCompositionCommands'].includes(process.env.MOKREW_DOCX_SCENARIO)
    || (process.env.MOKREW_TEST_DESKTOP_VISIBLE === '1' && !!process.env.MOKREW_DOCX_MACOS_IME_HELPER
      && ['displayIme','nativeReconversion','t410Input','t411Commands','t412Reflow','toolHandoff','nativeReplacement','nativeRegions','nativeModeReturn',
        'nativeStyled','nativeZoom','nativeVertical','nativeReflow','paperMacIme','paperFontMacIme'].includes(process.env.MOKREW_DOCX_SCENARIO)));
  const visible = visiblePdf || visibleDesktop || docxPinyin || process.env.MOKREW_TEST_DESKTOP_VISIBLE === '1' || nativeVoiceOver || nativeAudience || nativeIme || nativePptxIme || nativeXlsxIme || nativeXlsxWindow;
  const fixedDocxScale=docxScenarioOnly && ['corePaperUnits','coreFloatUnits'].includes(process.env.MOKREW_DOCX_SCENARIO);
  const renderScale=process.env.MOKREW_DOCX_RENDER_SCALE==='2'?2:1;
  const args = [...(visible ? [] : ['--headless']), ...(fixedDocxScale?['--force-device-scale-factor='+renderScale]:[]),
    ...(!visible&&/^word(?:Tile|Arrange|Cascade|Move)$/u.test(process.env.MOKREW_DOCX_SCENARIO)||process.env.MOKREW_XLSX_SCENARIO?.split(',').includes('workbookWindows')&&!nativeXlsxWindow?['--screen-info={1728x1080}']:[]),
    '--disable-gpu', '--remote-debugging-port=0', '--user-data-dir=' + profile];
  // Hidden windows otherwise throttle requestAnimationFrame to one frame per second.
  // Keep the same paint cadence as the visible editor without taking macOS focus.
  if (docxScenarioOnly && !visible) args.push('--disable-background-timer-throttling',
    '--disable-backgrounding-occluded-windows', '--disable-renderer-backgrounding');
  if (docxScenarioOnly && process.env.MOKREW_DOCX_SCENARIO.startsWith('coreJob')) {
    assert.ok(!bundled,'Print capture requires an isolated test launcher');
    environment.MOKREW_TEST_CAPTURE_ENTRY=pathToFileURL(join(tree,'desktop.js')).href;
    args.unshift(resolve('scripts/docx-capture-main.cjs'));
  } else if (!bundled && docxScenarioOnly && nativeMenus.has(process.env.MOKREW_DOCX_SCENARIO) && savedChecklistSamples) {
    environment.MOKREW_TEST_CAPTURE_ENTRY=pathToFileURL(join(tree,'desktop.js')).href;
    args.unshift(resolve('scripts/docx-menu-driver.cjs'));
  } else if (!bundled && docxScenarioOnly && process.env.MOKREW_DOCX_SCENARIO === 'localScope' && savedChecklistSamples) {
    environment.MOKREW_TEST_CAPTURE_ENTRY=pathToFileURL(join(tree,'desktop.js')).href;
    args.unshift(resolve('scripts/docx-menu-inspection.cjs'));
  } else if (pdfWeb) args.push('--no-first-run','--no-default-browser-check',host.address.url);
  else if (!bundled) args.unshift(app);
  // For unbundled PPTX benchmarks only. fileArguments treats absolute
  // paths after the switches as launch files unless a separator is present.
  if (uiBenchmark && !bundled && process.env.MOKREW_UI_NO_LAUNCH_FILE === '1') args.push('--');
  const launchServices = bundled && (nativeVoiceOver || nativeIme || process.env.MOKREW_PPTX_SCENARIO==='captureDenied'
    || docxScenarioOnly && process.env.MOKREW_DOCX_SCENARIO==='screenDenied') && process.env.MOKREW_TEST_LAUNCH_SERVICES === '1';
  const desktopLaunchTime=performance.timeOrigin+performance.now();
  if (launchServices) {
    const keys = ['MOKREW_DEFAULT_WORKSPACE_DIR','MOKREW_DATA_DIR','MOKREW_RUNTIME_URL','MOKREW_RUNTIME_TOKEN','MOKREW_TEST_RUNTIME_LOCK_PORT'].filter(k=>k in environment);
    const variables = keys.flatMap(key=>['--env',key+'='+environment[key]]);
    child = spawn('/usr/bin/open',['-n','-W','-a',app,...variables,'--args',...args],{
      env:environment,stdio:['ignore','ignore','pipe'],
    });
    launchedPid = await until(async()=>{
      const {stdout}=await promisify(execFile)('/bin/ps',['-axww','-o','pid=,command=']);
      const exact=stdout.split('\n').map(line=>/^\s*(\d+)\s+(.+)$/u.exec(line)).find(match=>
        match?.[2]?.startsWith(program+' ') && match[2].includes('--user-data-dir='+profile));
      return exact && Number(exact[1]);
    },'LaunchServices isolated application PID');
  } else {
    child = spawn(program,args,{env:environment,stdio:['ignore','ignore','pipe']});
  }
  const desktopPid = launchedPid ?? child.pid;
  child.stderr.on('data', chunk => { logs = (logs + chunk).slice(-2300) });
  const marker = join(profile, 'DevToolsActivePort');
  async function connectDesktop() {
    const port = await until(() => existsSync(marker) && readFileSync(marker, 'utf8').split(/\r?\n/)[0], 'Desktop debugging port');
    const http = 'http://127.0.0.1:' + port;
    const page = await until(async () => (await fetch(http + '/json/list', { signal: AbortSignal.timeout(1000) }).then(res => res.json()))
      .find(page => page.type === 'page' && page.url === host.address.url + '/'), 'Electron window on the existing runtime');
    socket = new WebSocket(page.webSocketDebuggerUrl);
    await once(socket, 'open', { signal: AbortSignal.timeout(8000) });
    return http;
  }
  const http = await connectDesktop();
  let id = 0;
  const call = (method, params, sessionId) => {
    const request = ++id;
    return new Promise((resolve, reject) => {
      const timedOut = setTimeout(() => { socket.removeEventListener('message', answer); reject(new Error('Window script timed out: ' + method)) }, uiBenchmark?60000:8000);
      const answer = event => {
        const message = JSON.parse(event.data);
        if (message.id !== request) return;
        clearTimeout(timedOut); socket.removeEventListener('message', answer);
        if (message.error) reject(new Error(message.error.message));
        else resolve(message.result);
      };
      socket.addEventListener('message', answer);
      socket.send(JSON.stringify({ id: request, method, params, sessionId }));
    });
  };
  const cdpEvent = method => new Promise((resolve, reject) => {
    const receive = event => {
      const message = JSON.parse(event.data);
      if (message.method !== method) return;
      clearTimeout(timeout);
      socket.removeEventListener('message', receive);
      resolve(message.params);
    };
    const timeout = setTimeout(() => {
      socket.removeEventListener('message', receive);
      reject(new Error('Missing Chromium event: ' + method));
    }, 8000);
    socket.addEventListener('message', receive);
  });
  const evaluate = async expression => {
    const reply = await call('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true });
    if (reply.exceptionDetails) throw new Error(reply.exceptionDetails.exception?.description ?? reply.exceptionDetails.text);
    return reply.result.value;
  };
  const autoFocusVoiceOver = nativeVoiceOver && process.env.MOKREW_VOICEOVER_PAUSE_READY !== '1';
  if (autoFocusVoiceOver || nativeXlsxWindow || nativeIme && !process.env.MOKREW_PDF_MACOS_IME_FOCUS_DIR) {
    await call('Page.bringToFront');
    await promisify(execFile)('/usr/bin/osascript', [
      '-e', 'tell application id "com.apple.systemevents" to set frontmost of (first application process whose unix id is ' + desktopPid + ') to true',
    ], { timeout: 8000 });
  }
  const resize = (width, height) => call('Emulation.setDeviceMetricsOverride', {
    width, height, screenWidth: width, screenHeight: height, deviceScaleFactor: 1, mobile: false,
  });
  const recordDocx = (action, detail = {}) => {
    if (!docxScenarioOnly || !savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples,{recursive:true});
    appendFileSync(join(savedChecklistSamples,'desktop-trace.jsonl'), JSON.stringify({
      at:new Date().toISOString(), action, ...detail,
    })+'\n');
  };
  const sha256 = path => createHash('sha256').update(readFileSync(path)).digest('hex');
  if (docxScenarioOnly && savedChecklistSamples) {
    const built = ['growth.document.docx/dist/engine/docxRuntime/session.js','growth.web/dist/ui/document-view.js',
      'growth.documents/dist/documents.js'].map(name=>join(tree,'node_modules/@mokrew',name));
    recordDocx('launch',{program, tree, pid:child.pid, driverPid:process.pid, profile, project,
      input:docxPinyin?'macOS Pinyin via guarded native keyboard helper':
        docxScenarioOnly&&nativeMenus.has(process.env.MOKREW_DOCX_SCENARIO)?'macOS application menu via accessibility and guarded Command shortcuts':
        'Electron CDP and workbench events, no physical keyboard or system IME',
      scenario:process.env.MOKREW_DOCX_SCENARIO, components:Object.fromEntries(built.filter(existsSync).map(p=>[p,sha256(p)]))});
  }
  const shot = async name => {
    if (!process.env.MOKREW_TEST_SCREENSHOTS) return;
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => resolve(true))))');
    const capture = await call('Page.captureScreenshot', { format: 'png' });
    const frame=join(process.env.MOKREW_TEST_SCREENSHOTS, 'desktop-' + name + '.png');
    writeFileSync(frame, Buffer.from(capture.data, 'base64'));
    if (docxScenarioOnly) recordDocx('screenshot',{file:basename(frame),sha256:sha256(frame)});
  };
  const directPdfEditor = process.env.MOKREW_PDF_SCENARIO === 'pdfDirectEdit'
    || process.env.MOKREW_PDF_SCENARIO_ONLY === '1' && pdfScenarios.length > 0;
  if (pdfWeb) await resize(1280, 900);
  const initialDocks = pdfWeb ? 'document.querySelector(".dock[data-window=sessions]")'
    : directPdfEditor || pdfLegacyChecklist
    ? 'document.querySelector(".dock[data-window=sessions]") && document.querySelector(".dock[data-window=editor]")'
    : 'document.querySelectorAll(".dock").length === 2';
  const expectedPreload = pdfWeb ? '!window.mokrew' : 'window.mokrew';
  const focusedPptx = process.env.MOKREW_PPTX_SCENARIO_ONLY === '1' && pptxScenarios.length > 0;
  try {
    if (fixedDocxScale && renderScale===2)await resize(1570,910);
    const workbenchReady = docxScenarioOnly || focusedPptx || directPdfEditor
      ? 'document.querySelector("#activity [data-rail-view=files]")'
      : focusedXlsx ? 'document.querySelectorAll(".dock").length > 0' : initialDocks;
    await until(() => evaluate(`Boolean(${expectedPreload} && (${workbenchReady}) && document.body.innerText.includes("Desktop fixture session"))`),
      'Desktop workbench data and preload identity');
  } catch (error) {
    console.error(await evaluate(`({
      preload: Boolean(window.mokrew),
      docks: document.querySelectorAll('.dock').length,
      scripts: [...document.scripts].map(script => new URL(script.src, location.href).pathname),
      workbench: document.body?.innerText.slice(0, 400),
    })`));
    await shot('workbench-startup-failure');
    throw error;
  }
  const ui = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';
  const toggleMax = active => evaluate(`
    ${ui('[data-window=editor] .dock-nav-menu')}.click();
    ${ui(active
      ? '[role=menuitem]:is([aria-label="最大化"],[aria-label="Maximize"])'
      : '[role=menuitem]:is([aria-label="取消最大化"],[aria-label="Exit maximized Dock"])')}?.click()
  `);
  const openOffice = async (name, surface, timeout) => {
    const file = ui('.file-row[aria-label="' + name + '"]');
    await until(() => evaluate('Boolean(' + file + ')'), 'visible checklist file ' + name);
    if (docxScenarioOnly && savedChecklistSamples && existsSync(join(project,name)))
      recordDocx('open-file-tree',{file:join(project,name),sha256:sha256(join(project,name)),surface});
    await evaluate(file + '.click()');
    const active = ui('.tab[data-active=true] button[aria-label="' + name + '"]');
    const ready = 'Boolean(' + active + ' && ' + ui('.document-pane ' + surface) + ')';
    try {
      await until(() => evaluate(ready), 'checklist surface ' + name, timeout);
    } catch (error) {
      const diagnostic = await evaluate(`({
        tab: document.querySelector('.tab[data-active=true] button')?.getAttribute('aria-label'),
        notice: document.querySelector('#notice')?.innerText,
        document: document.querySelector('.document-pane')?.innerText.slice(0, 500),
      })`).catch(() => undefined);
      if (!diagnostic) throw error;
      throw new Error(`${error.message} (${JSON.stringify(diagnostic)})`, { cause: error });
    }
    await toggleMax(true);
    await until(() => evaluate('document.querySelectorAll(".dock").length === 1 && ' + ready), 'expanded checklist surface ' + name, timeout);
  };
  const click = selector => evaluate(ui(selector) + '.click()');
  const mousePoint = selector => evaluate(`(() => {
    const element = ${ui(selector)};
    const b = element.getBoundingClientRect();
    const x = b.x + b.width / 2, y = b.y + b.height / 2;
    const hit = document.elementFromPoint(x, y);
    if (!element.contains(hit)) throw new Error('Pointer target is obscured: ' + ${JSON.stringify(selector)} + ' at ' + x + ',' + y + ' by ' + hit?.tagName + '.' + hit?.className + ' in ' + innerWidth + 'x' + innerHeight);
    return { x, y };
  })()`);
  const mouseClick = async selector => {
    const at = await mousePoint(selector);
    recordDocx('mouse-click',{selector,...at});
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount: 1 });
  };
  const valueOf = (selector, value) => evaluate(`(() => {
    const control = ${ui(selector)};
    control.value = ${JSON.stringify(value)};
    control.dispatchEvent(new Event('change', { bubbles: true }));
  })()`);
  const pressEnter = (selector, value) => evaluate(`(() => {
    const input = ${ui(selector)};
    input.focus();
    input.value = ${JSON.stringify(value)};
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
  })()`);
  const hit = async (label, selector) => {
    await until(() => evaluate('Boolean(' + ui(selector) + ')'), label);
    recordDocx('click',{label,selector});
    await click(selector);
  };
  const passed = (...ids) => {
    recordDocx('verified',{ids});
    console.log('Checklist UI ' + ids.join(' '));
  };
  const waitForForm = () => until(() => evaluate('!' + ui('.form-popover')), 'the edit form closes after the fresh revision loads');
  const activeDocument = () => evaluate(`${ui('[data-view=document] .tab[data-active=true]')}.dataset.documentId`);
  const referenceDraft = async (anyDraft = false) => (await host.runtime.dispatch('workbench.list'))
    .filter(item => item.kind === 'composer' && (anyDraft || item.workspaceId === workspace.id && !item.sessionId))
    .flatMap(item => item.value.references ?? []);
  const saveDocument = async (timeout) => {
    const id = await activeDocument();
    recordDocx('save',{id});
    const pending = ui('[data-view=document] .tab[data-active=true] .tab-dirty:not([hidden])');
    await until(() => evaluate('Boolean(' + pending + ')'), 'the editor displays the unsaved native revision');
    await click('.office-quick-actions button[aria-label="保存"]');
    await until(async () => !(await host.runtime.dispatch('document.status', { id })).dirty && await evaluate('!' + pending),
      'the editor reloads the saved native revision', timeout);
    await waitForForm();
  };
  const readable = async label => {
    await click('button.document-mode[aria-label="只读"]');
    await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), label);
  };

  const gridValue = async (query, address, expected) => {
    const tab = '.worksheet-tab[aria-label="' + query + '"]';
    let actual;
    await until(async () => {
      actual = await evaluate(`(() => {
        const tab = ${ui(tab)};
        if (tab?.getAttribute('aria-selected') !== 'true') { tab?.click(); return }
        return ${ui('td[data-cell="' + address + '"]')}?.textContent.trim();
      })()`);
      return actual !== undefined && (expected === undefined || actual === expected);
    }, 'cell ' + query + '!' + address);
    return actual;
  };

  const reopenSavedOffice = async (name, surface, option) => {
    const timeout = typeof option === 'number' ? option : undefined;
    const beforeDiscard = typeof option === 'function' ? option : undefined;
    if (docxScenarioOnly && savedChecklistSamples && existsSync(join(project,name)))
      recordDocx('reopen',{file:join(project,name),sha256:sha256(join(project,name)),surface});
    const id = await activeDocument();
    const before = await host.runtime.dispatch('document.status', { id });
    const title = '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
    await toggleMax(false);
    await hit('close the saved tab for ' + name, title + ' ~ .tab-close');
    await until(() => evaluate('!' + ui(title)), 'saved tab removed for ' + name);
    if (beforeDiscard) await beforeDiscard(id);
    await host.runtime.dispatch('document.discard', { id });
    if (/\.pptx$/i.test(name)) {
      // Presentation sessions remember the last active slide. Tests inspecting
      // a specific page must navigate there using the reopened reader.
      const requested = /\.pptx$/i.test(name) && surface.match(/\[data-document-page=["']?(\d+)["']?\]/);
      await openOffice(name, requested ? '.slide-surface' : surface);
      const pptxEditor = '.document-pane[data-office-format="pptx"] button.document-mode[aria-label="只读"]';
      if (await evaluate(`Boolean(${ui(pptxEditor)})`)) {
        await readable('switch the saved presentation to reader mode');
      }
      await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'saved file reopened in the reader');
      assert.notEqual(await activeDocument(), id);
      if (requested) {
        const field = '.document-reading-controls:not([hidden]) input[aria-label="页码"]';
        if (await evaluate(ui(field) + '?.value') !== requested[1]) await valueOf(field, requested[1]);
        await until(() => evaluate('Boolean(' + ui('.document-pane ' + surface) + ')'), 'requested page of reopened ' + name);
      }
      return;
    }
    // A saved DOCX may reopen in edit mode, which always mounts pages before
    // switching to the source's web or outline reading layout.
    const waitForReader = docxScenarioOnly && surface.includes('data-word-layout');
    await openOffice(name, waitForReader ? '.document-body .office-page' : surface, timeout);
    if (docxScenarioOnly && await evaluate('Boolean(' + ui('button.document-mode[aria-label="只读"]') + ')')) {
      await readable('switch the reopened DOCX to reading mode');
    }
    if (before.format === 'pdf' && await evaluate('Boolean(' + ui('button.document-mode[aria-label="只读"]') + ')')) {
      await readable('reopen the saved PDF with its reading controls');
    }
    const reopened = await activeDocument();
    assert.notEqual(reopened, id);
    if (/\.xls[xm]$/iu.test(name) && (await host.runtime.dispatch('document.status', { id: reopened })).mode === 'edit') {
      await readable('saved worksheet opened from disk and switched to the reader');
    } else {
      await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'saved file reopened in the reader');
    }
    await until(() => evaluate('Boolean(' + ui(surface) + ')'), 'the saved document surface has painted in the reader');
    if (waitForReader) await until(() => evaluate('Boolean(' + ui('.document-pane ' + surface) + ')'), 'source reading layout ' + name);
  };

  const pathPicker = 'document.querySelector(".path-picker[open]")';
  const pickerListing = pathPicker + '?.querySelector(".path-picker-list")';
  const pickerShortcuts = pathPicker + '?.querySelector(".path-picker-locations")';
  const pickerHeader = pathPicker + '?.querySelector(".path-picker-header")';
  const pickerAddress = pathPicker + '?.querySelector(".path-picker-toolbar input")';
  const pickerRow = path => pathPicker + '?.querySelector(' + JSON.stringify('.path-picker-row[data-path=' + JSON.stringify(path) + ']') + ')';
  const pickerButton = label => pathPicker + '?.querySelector(' + JSON.stringify('button[aria-label=' + JSON.stringify(label) + ']') + ')';
  const waitForFolder = path => until(() => evaluate(`${pickerAddress}?.value === ${JSON.stringify(path)}
    && ${pickerListing}?.getAttribute('aria-busy') === 'false'`), 'picker lists ' + path);

  const homeFor = async id => {
    const create='[data-workspace="'+id+'"] .tree-create';
    if (!await evaluate('Boolean('+ui(create)+')')) await rail('sessions');
    await hit('return to the workspace home',create);
    await until(()=>evaluate('document.querySelector(".session-workspace-select")?.value === '+JSON.stringify(id)),
      'select the expected home workspace');
  };
  const selectChat = id => evaluate(`document.querySelector(${JSON.stringify('[data-session="' + id + '"] .tree-label')}).click()`);
  const rail = view => evaluate(`document.querySelector(${JSON.stringify('#activity [data-rail-view="' + view + '"]')}).click()`);
  const nativeDocxVoiceOver = nativeVoiceOver && process.env.MOKREW_DOCX_SCENARIO === 'voiceOver';
    const openPeer=()=>{
      const peerProfile=join(directory,'peer');
      const parameters=args.map(arg=>arg==='--user-data-dir='+profile?'--user-data-dir='+peerProfile:arg);
      assert.ok(parameters.includes('--headless'));
      const instance=spawn(program,parameters,{env:environment,stdio:'ignore'});
      return {instance,marker:join(peerProfile,'DevToolsActivePort')};
    };
  const nativePptxVoiceOver = nativeVoiceOver && process.env.MOKREW_PPTX_SCENARIO === 'voiceOver';
  const focusedDocx = docxScenarioOnly || nativeDocxVoiceOver || docxBatch === '41' && process.env.MOKREW_DOCX_SCENARIO === 'strictStyleParts'
    || docxBatch === '46' && process.env.MOKREW_DOCX_SCENARIO === 'vendorExtension'
    || docxBatch === '37' && process.env.MOKREW_DOCX_SCENARIO === 'quickEditing';
  const workspaceReferences = async () => (await host.runtime.dispatch('workbench.list'))
    .filter(item => item.kind === 'composer' && item.workspaceId === workspace.id).flatMap(item => item.value.references ?? []);
  const nativePptxScenario = nativePptxIme || nativePptxVoiceOver || nativeAudience;
  if (focusedDocx || directPdfEditor || nativeIme || nativePptxScenario || focusedPptx || focusedXlsx
    || nativeVoiceOver && process.env.MOKREW_PDF_SCENARIO === 'pdfVoiceOver') {
    const workbenchReady = performance.timeOrigin + performance.now();
    await hit('open the isolated fixture file tree', '#activity [data-rail-view="files"]');
    const focused = focusedDocx ? docxScenarios : focusedXlsx ? xlsxScenarios : nativePptxScenario || focusedPptx ? pptxScenarios : pdfScenarios;
    // Restart only the isolated DOCX test client. The runtime and temporary user profile stay the same.
    const restartDocxWindow = async () => {
      assert.ok(docxScenarioOnly && !launchServices && child?.pid);
      const pid = child.pid;
      socket.close();
      const stopped = once(child, 'exit', { signal: AbortSignal.timeout(10000) });
      child.kill('SIGTERM');
      await stopped;
      rmSync(marker, { force: true });
      child = spawn(program, args, { env: environment, stdio: ['ignore','ignore','pipe'] });
      child.stderr.on('data', chunk => { logs = (logs + chunk).slice(-2300) });
      assert.notEqual(child.pid, pid);
      await connectDesktop();
      await until(() => evaluate('Boolean(window.mokrew && document.querySelector("#activity [data-rail-view=files]"))'),
        'isolated DOCX client restarted with the original profile');
      if (!await evaluate('Boolean(' + ui('#activity [data-rail-view=files][aria-pressed=true]') + ')')) {
        await hit('restore fixture tree', '#activity [data-rail-view="files"]');
      }
      await until(() => evaluate('Boolean(' + ui('.file-row') + ')'), 'restored DOCX sample list');
    };
    for (const checkNative of focused) {
      await checkNative({openPeer, firstChat, openOffice, activeDocument, reopenSavedOffice, saveDocument, restartDocxWindow,
      captureNativeMenu: !bundled && docxScenarioOnly && process.env.MOKREW_DOCX_SCENARIO === 'localScope' && !!savedChecklistSamples,
      evaluate, until, shot, passed, hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call,
      pressEnter, mouseClick, mousePoint, secondChat, rail, selectChat, homeFor, ui, mediaFixture, waitForForm, readable, workspace, gridValue, tree, desktopPid, debugHttp: http,
      ...(process.env.MOKREW_PPTX_SCENARIO==='engineSession' ? {
        startup: { processStart: performance.timeOrigin, hostStart, hostReady, workspaceStart, workspaceAdded,
          desktopLaunchTime, workbenchReady },
      } : {}),
      ...(uiBenchmark?{desktopLaunchTime,visibleDesktop,restartUiDesktop:async()=>{
        assert.ok(uiBenchmark&&!bundled&&process.env.MOKREW_UI_BENCH_CASE?.startsWith('recovery:'));
        assert.ok(profile&&child.spawnargs.includes('--user-data-dir='+profile)&&child.spawnargs.includes(app));
        if(visibleDesktop)assert.equal(await evaluate('document.visibilityState'),'visible');
        assert.ok(!launchedPid&&child.pid===desktopPid&&child.exitCode===null);
        const ended=once(child,'exit');socket.close();
        // Confine the abrupt exit to the dedicated Electron process we own.
        child.kill('SIGKILL');await ended;
        rmSync(marker,{force:true});
        child=spawn(program,args,{env:environment,stdio:['ignore','ignore','pipe']});
        child.stderr.on('data',chunk=>{logs=(logs+chunk).slice(-2300)});
        const next=await until(()=>existsSync(marker)&&readFileSync(marker,'utf8').split(/\r?\n/u)[0],'replacement desktop debugger');
        const pages='http://127.0.0.1:'+next+'/json/list';
        const view=await until(async()=>(await fetch(pages,{signal:AbortSignal.timeout(1000)}).then(r=>r.json()))
          .find(p=>p.type==='page'&&p.url===host.address.url+'/'),'replacement window on existing runtime');
        socket=new WebSocket(view.webSocketDebuggerUrl);
        await once(socket,'open',{signal:AbortSignal.timeout(8000)});
        if(!visibleDesktop)await resize(1536,960);
        await until(()=>evaluate('Boolean(window.mokrew&&document.querySelector("#connection")?.hidden&&document.querySelector("#activity [data-rail-view=files]"))'),'rejoined runtime');
        if(visibleDesktop)assert.equal(await evaluate('document.visibilityState'),'visible');
        return child.pid;
      }}:{}),
      pathPicker, pickerAddress, pickerRow, pickerButton, waitForFolder, cdpEvent, referenceDraft: focusedXlsx ? workspaceReferences : () => referenceDraft(true) });
      if (focusedXlsx && await evaluate(`document.querySelectorAll('.dock').length === 1 && Boolean(${ui('[data-window=editor] .dock-nav-menu')})`)) {
        await toggleMax(false);
      }
    }
  } else {
    await checkWorkbench();
  }
  async function checkWorkbench() {
  if (pdfLegacyChecklist) {
    await resize(1280, 900);
    await hit('open the PDF regression file tree', '#activity [data-rail-view="files"]');
    await checkLegacyPdf();
    return;
  }
  const centerDock = await evaluate('document.querySelector("[data-view=session]").dataset.dock');
  assert.equal(await evaluate('document.querySelector("#connection").hidden'), true);
  assert.deepEqual(await evaluate('[...document.querySelectorAll("#activity .rail-utility button")].map(button => button.dataset.railView)'), ['account']);
  assert.ok(await evaluate('Boolean(document.querySelector("#activity .account-avatar .icon"))'), 'the signed-out desktop client uses the default avatar');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 24, y: 360 });
  assert.deepEqual(await evaluate('[...document.querySelectorAll(".dock-nav-menu")].map(menu => getComputedStyle(menu).opacity)'), ['1', '1']);
  assert.deepEqual(await evaluate(`['#activity', '.tabrow:not([hidden])', '#status'].map((selector, index) => {
    const box = document.querySelector(selector).getBoundingClientRect();
    return index === 0 ? box.width : box.height;
  })`), [48, 34, 24]);
  const addWorkspace = 'document.querySelector(\'[data-window=sessions] > .window-header button[aria-label="添加工作区"]\')';
  const singleTreeToolbar = () => evaluate(`(() => {
    const action = ${addWorkspace};
    const bar = action.closest('.window-header');
    const header = bar.getBoundingClientRect();
    const tree = bar.nextElementSibling.querySelector('.tree').getBoundingClientRect();
    const button = action.getBoundingClientRect();
    return header.height === 34 && Math.abs(tree.top - header.bottom) < 1
      && button.top >= header.top && button.bottom <= header.bottom && button.right <= header.right;
  })()`);
  assert.equal(await singleTreeToolbar(), true, 'the session tree starts directly below its single toolbar');
  const groupLabel = id => evaluate(`document.querySelector(${JSON.stringify('.workspace-row[data-workspace="' + id + '"] .tree-label')}).textContent`);
  const permissionButton = '.composer-permission';
  const currentPermission = () => evaluate(ui(permissionButton) + '?.dataset.mode');
  const setPermission = async (label, mode) => {
    await hit('open the conversation permission menu', permissionButton + ':not(:disabled)');
    assert.deepEqual(await evaluate('[...document.querySelectorAll(\'.menu [role="menuitemradio"]\')].map(button => button.textContent.trim())'), ['只读', '授权', '完全']);
    assert.equal(await evaluate('document.querySelectorAll(\'.menu [role="menuitemradio"][aria-checked="true"]\').length'), 1);
    await hit('select ' + label, '.menu [role="menuitemradio"][aria-label="' + label + '"]');
    await until(async () => await currentPermission() === mode, 'the composer displays ' + label);
  };
  assert.equal(await groupLabel(host.runtime.snapshot().defaultWorkspaceId), 'mokrew');
  assert.equal(await groupLabel(workspace.id), 'Project files');
  assert.equal(await evaluate('document.querySelector("[data-window=session] .window-title").textContent'), '会话首页');
  assert.equal(await evaluate('document.querySelector(".session-workspace-select").value'), host.runtime.snapshot().defaultWorkspaceId);
  await shot('chat-home');
  const pickerBounds = () => evaluate(`${pathPicker}.getBoundingClientRect().toJSON()`);
  const shortcutsVisible = () => evaluate(`Boolean(${pickerShortcuts}?.getClientRects().length)`);
  const visibleHeaderItems = () => evaluate(`[...${pickerHeader}.children]
    .filter(item => item.getClientRects().length).map(item => item.tagName)`);
  const listingFillsBody = () => evaluate(`${pickerListing}.getBoundingClientRect().width
    === ${pathPicker}.querySelector('.path-picker-body').getBoundingClientRect().width`);
  const grip = pickerButton('调整选择窗口大小');
  const dragPicker = async (dx, dy) => {
    const rect = await evaluate(`${grip}.getBoundingClientRect().toJSON()`);
    const x = Math.round(rect.x + rect.width / 2);
    const y = Math.round(rect.y + rect.height / 2);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', x, y, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: x + dx, y: y + dy, buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: x + dx, y: y + dy, button: 'left', clickCount: 1 });
    return pickerBounds();
  };
  await resize(1240, 830);
  await until(() => evaluate('innerWidth === 1240 && innerHeight === 830'), 'test window for the resizable picker');
  await evaluate(`${addWorkspace}.focus(); ${addWorkspace}.click()`);
  await waitForFolder(project);
  assert.equal(await evaluate(`${pathPicker}.getAttribute('aria-label')`), '选择工作区目录');
  assert.equal(await evaluate(`${pickerRow(join(project, texts[0]))}.getAttribute('aria-disabled')`), 'true');
  assert.ok(await evaluate(`${pathPicker}.querySelectorAll('.path-picker-place').length > 2`));
  await evaluate(`${pickerRow(nested)}.click()`);
  assert.equal(await evaluate(`getComputedStyle(${pathPicker}).borderRadius`), '10px');
  await shot('workspace-picker');
  const initial = await pickerBounds();
  const corner = await evaluate(`${grip}.getBoundingClientRect().toJSON()`);
  assert.ok(corner.left >= initial.left && corner.left <= initial.left + 8
    && corner.top >= initial.top && corner.top <= initial.top + 8, 'the resize grip sits in the upper-left corner');
  assert.ok(corner.right < await evaluate(`${pickerHeader}.getBoundingClientRect().left`));
  const large = await dragPicker(-64, -42);
  assert.deepEqual([large.width, large.height], [initial.width + 128, initial.height + 84]);
  assert.deepEqual(await evaluate('[innerWidth, innerHeight]'), [1240, 830]);
  assert.ok(large.left > 0 && large.top > 0 && large.right < 1240 && large.bottom < 830);
  assert.equal(await shortcutsVisible(), true);
  assert.deepEqual(await visibleHeaderItems(), ['H2', 'SPAN', 'BUTTON']);
  await shot('workspace-picker-expanded');
  const small = await dragPicker(258, 124);
  assert.deepEqual([small.width, small.height], [large.width - 516, large.height - 248]);
  assert.equal(await shortcutsVisible(), false, 'the chooser hides shortcuts based on its own width');
  assert.equal(await listingFillsBody(), true, 'the compact list uses the space from the hidden sidebar');
  assert.deepEqual(await visibleHeaderItems(), ['H2', 'BUTTON'], 'the compact title bar shows only its title and close control');
  assert.equal(await evaluate(`${pickerHeader}.querySelector('h2 .icon').getClientRects().length`), 0);
  await dragPicker(-76, 0);
  assert.equal(await shortcutsVisible(), true, 'widening the chooser restores its shortcuts');
  await dragPicker(76, 0);
  assert.equal(await evaluate(`${pickerRow(nested)}.getAttribute('aria-selected')`), 'true');
  await evaluate(`${grip}.focus()`);
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'ArrowRight', windowsVirtualKeyCode: 39 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'ArrowRight', windowsVirtualKeyCode: 39 });
  const adjusted = await pickerBounds();
  assert.deepEqual([adjusted.width, adjusted.height], [small.width + 24, small.height]);
  await shot('workspace-picker-compact');
  await evaluate(`${pickerRow(nested)}.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))`);
  await waitForFolder(nested);
  await evaluate(`${pickerButton('上级目录')}.click()`);
  await waitForFolder(project);
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  await until(() => evaluate(`!${pathPicker}`), 'Escape dismisses the picker');
  assert.equal(await evaluate(`document.activeElement === ${addWorkspace}`), true);
  assert.equal(host.runtime.snapshot().workspaces.some(item => item.path === nested), false);
  await evaluate(`${addWorkspace}.click()`);
  await waitForFolder(project);
  assert.deepEqual(await pickerBounds(), adjusted, 'the next opening restores the chosen size');
  await evaluate(`${pickerRow(nested)}.click(); ${pickerButton('选择此目录')}.click()`);
  const added = await until(() => host.runtime.snapshot().workspaces.find(item => item.path === nested), 'confirmed workspace');
  await until(() => groupLabel(added.id), 'added workspace displays the folder name');
  assert.equal(await groupLabel(added.id), 'A new workspace');
  await host.runtime.dispatch('workspace.select', { id: workspace.id });
  await assert.rejects(host.runtime.dispatch('workspace.browse', { path: host.runtime.store.directory }), /运行端数据目录/u);
  await assert.rejects(host.runtime.dispatch('resource.import', { path: host.runtime.store.paths.app }), /运行端数据目录/u);

  await selectChat(firstChat.id);
  assert.equal(await evaluate('document.querySelector("[data-window=session] .window-title").textContent'), 'Desktop fixture session');
  await evaluate('document.querySelector(".composer-attach").click()');
  await evaluate(`document.querySelector('[role=menuitem][aria-label="引用文件"]').click()`);
  await waitForFolder(project);
  assert.equal(await evaluate(`${pathPicker}.getAttribute('aria-label')`), '选择引用文件');
  assert.equal(await evaluate(`${pathPicker}.querySelector('.path-picker-device') === null`), true);
  const row = name => pickerRow(join(project, name));
  await evaluate(`${row(texts[0])}.click(); ${row(texts[1])}.dispatchEvent(new MouseEvent('click', { bubbles: true, metaKey: true }))`);
  assert.equal(await evaluate(`${pickerListing}.querySelectorAll('[aria-selected="true"]').length`), texts.length);
  await shot('attachment-picker');
  await evaluate(`${pickerButton('添加引用')}.click()`);
  await until(() => evaluate(`!${pathPicker} && document.querySelectorAll('.composer-attachment').length === ${texts.length}`),
    'selected files are linked in the chat draft');
  const chosenFiles = await until(async () => (await host.runtime.dispatch('workbench.list'))
    .find(item => item.kind === 'composer' && item.sessionId === firstChat.id && item.value.references?.length === texts.length),
  'the draft stores both selected paths');
  assert.deepEqual(chosenFiles.value.references.map(item => [item.kind, item.path]).sort(),
    texts.map(name => ['file', join(project, name)]).sort());
  assert.equal(host.runtime.snapshot().resources.some(item => texts.includes(item.name) && item.workspaceId === workspace.id), false);
  await selectChat(secondChat.id);
  assert.equal(await evaluate('document.querySelectorAll(".composer-attachment").length'), 0);
  await selectChat(firstChat.id);
  assert.deepEqual(await evaluate('[...document.querySelectorAll(".composer-attachment")].map(chip => chip.dataset.hint).sort()'), texts);
  await evaluate('document.querySelectorAll(".composer-attachment > button:last-child").forEach(control => control.click())');
  const dockWindow = dock => evaluate(`document.querySelector(${JSON.stringify('.dock[data-dock="' + dock + '"]')})?.dataset.window`);
  await rail('files');
  assert.equal(await dockWindow(1), 'files');
  await checkWindowHeaders(evaluate);
  await rail('search');
  assert.equal(await dockWindow(1), 'search');
  await checkWindowHeaders(evaluate);
  assert.equal(await evaluate('Boolean(document.querySelector("[data-window=files]"))'), false);
  await evaluate(`(() => {
    const query = document.querySelector('.search-form input[type=search]');
    query.value = 'Fixture for';
    query.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await until(() => evaluate('document.querySelectorAll(".search-result-list button.search-hit").length === 2'),
    'the bundled search view lists the matching files');
  assert.deepEqual(await evaluate('[...document.querySelectorAll(".search-location")].map(path => path.textContent)'), texts);
  await rail('search');
  assert.equal(await dockWindow(1), undefined);
  await rail('sessions');
  assert.equal(await dockWindow(1), 'sessions');
  await evaluate(`document.querySelector('#activity [data-rail-view=search]').dispatchEvent(new KeyboardEvent('keydown', {
    key: 'ContextMenu', bubbles: true, cancelable: true,
  }))`);
  assert.equal(await evaluate('document.querySelectorAll("[role=menu] [role=menuitem]").length'), 8);
  await evaluate('document.querySelector(\'[role=menuitem][aria-label="Dock 8"]\').click()');
  assert.equal(await dockWindow(8), 'search');
  assert.equal(await dockWindow(1), 'sessions');
  await rail('account');
  assert.equal(await evaluate('document.querySelector(".management-home").firstElementChild.querySelector(".account-identity strong")?.textContent'), '未登录');
  await hit('open the Dock layouts from the management home', '[data-management-focus=module-layout]');
  await hit('restore the default Dock placement', '.management-layout button[aria-label=恢复默认布局]');
  await hit('return to the workbench', '.management-header button:last-child');
  assert.equal(await dockWindow(1), 'sessions');
  assert.equal(await dockWindow(centerDock), 'session');
  assert.equal(await dockWindow(8), undefined);
  assert.equal(await evaluate('Boolean(document.querySelector("[role=menu]"))'), false);
  await rail('search');
  assert.equal(await dockWindow(1), 'search');
  await rail('sessions');
  await selectChat(firstChat.id);
  await shot('workbench');
  assert.ok(await evaluate(`(() => {
    const composer = document.querySelector('.composer');
    const editor = composer.querySelector('textarea');
    return editor.clientHeight === 88 && composer.offsetHeight >= 148 && getComputedStyle(composer).borderRadius === '24px'
      && Boolean(composer.querySelector('.attachments + textarea')) && composer.dataset.phase === 'idle';
  })()`), 'the desktop uses the same rounded composer and top attachment area');
  const managementBounds = () => evaluate(`(() => {
    const shell = document.querySelector('.management-shell').getBoundingClientRect();
    const header = document.querySelector('.management-header').getBoundingClientRect();
    return [shell.x, shell.y, shell.width, header.height];
  })()`);
  await resize(1440, 900);
  await until(() => evaluate('innerWidth === 1440'), 'wide desktop workbench');
  await evaluate('document.querySelector("#activity [data-rail-view=account]").click()');
  assert.equal(await evaluate('document.querySelector(".management").getAttribute("aria-modal")'), 'true');
  assert.equal(await evaluate('document.querySelector("[data-view=session]").dataset.dock'), centerDock);
  assert.deepEqual(await managementBounds(), [160, 16, 1120, 42], 'center management home and cap its width to match Workspace');
  assert.deepEqual(await evaluate(`['.management-module', '.management-module-icon'].map(selector =>
    document.querySelector(selector).getBoundingClientRect().height)`), [66, 34]);
  await shot('management-wide');
  await evaluate('document.querySelector(".management-home [data-management-focus=module-computer]").click()');
  await until(() => evaluate('document.querySelectorAll(".management-computer .environment-rows .environment-row").length === 4'),
    'the desktop operations panel reports four native capabilities');
  assert.match(await evaluate('document.querySelector(".management-computer .environment-host").textContent'), /^(macOS|Windows|Linux)$/u);
  await shot('computer-use-wide');
  await evaluate('document.querySelector(".management-header button:first-child").click()');
  await evaluate('document.querySelector(".management-home button[aria-label=环境]").click()');
  const environmentGroup = kind => 'document.querySelector(' + JSON.stringify('[data-program-kind="' + kind + '"]') + ')';
  const programKinds = () => evaluate('[...document.querySelectorAll(".environment-row[data-program-kind]")].map(row=>row.dataset.programKind).sort()');
  await until(() => evaluate('document.querySelectorAll(".environment-row").length >= 3'
    + ' && Boolean(' + environmentGroup('node') + '?.querySelector(".environment-path"))'),
  'the management center lists executable paths grouped by program family');
  const initialProgramKinds = await programKinds();
  assert.ok(initialProgramKinds.includes('node') && initialProgramKinds.includes('shell'));
  await shot('environment-wide');
  const defaultNode = environmentGroup('node') + '.querySelector(\'button[aria-label="设为默认"]\')';
  await evaluate(defaultNode + '.click()');
  await until(() => host.runtime.store.read().environment?.defaults.node, 'the family default is saved on the runtime');
  const resetNode = environmentGroup('node') + '.querySelector(\'button[aria-label="恢复自动"]\')';
  await until(() => evaluate('Boolean(' + resetNode + ' && !' + resetNode + '.disabled)'), 'the default can be reset');
  await evaluate(resetNode + '.click()');
  await until(() => !host.runtime.store.read().environment?.defaults.node, 'automatic selection is restored');
  await until(() => evaluate('!document.querySelector(".environment-scope").disabled && !document.querySelector(".environment-rows").inert'), 'the runtime report is refreshed');
  await evaluate('document.querySelector(".environment-scope").value = ' + JSON.stringify(workspace.id)
    + '; document.querySelector(".environment-scope").dispatchEvent(new Event("change"))');
  await until(async()=>await evaluate('!document.querySelector(".environment-rows").inert')
    && JSON.stringify(await programKinds()) === JSON.stringify(initialProgramKinds), 'the program inventory stays intact in workspace scope');
  if (process.platform === 'darwin') {
    await evaluate(environmentGroup('shell') + '.querySelector(\'button[aria-label="添加程序…"]\').click()');
    await until(() => evaluate('Boolean(' + pickerAddress + ')'), 'environment programs use the common runtime file picker');
    await evaluate('(() => { const field = ' + pickerAddress + '; field.value = "/bin/sh"; field.form.requestSubmit() })()');
    await until(() => evaluate('Boolean(' + pickerButton('验证并登记') + ' && !' + pickerButton('验证并登记') + '.disabled)'),
      'typing a program path selects the executable');
    await evaluate(pickerButton('验证并登记') + '.click()');
    await until(() => evaluate('!' + pathPicker), 'the validated program closes the picker');
    assert.ok(host.runtime.store.read().environment.registrations.some(item => item.kind === 'shell' && item.path === '/bin/sh'));
    assert.equal(host.runtime.store.read().environment.workspaces[workspace.id]?.shell, undefined);
    const remove = environmentGroup('shell') + '.querySelector(\'[data-program-path="/bin/sh"] button[aria-label="移除手动登记"]\')';
    await evaluate(remove + '.click()');
    await until(() => !host.runtime.store.read().environment.registrations.some(item => item.path === '/bin/sh'), 'the manual registration can be removed');
  }
  await resize(440, 695);
  await until(() => evaluate('innerWidth === 440'), 'narrow environment manager');
  assert.ok(await evaluate('document.querySelector(".management-environment").scrollWidth'
    + ' === document.querySelector(".management-environment").clientWidth'), 'environment rows fit the narrow manager');
  await shot('environment-narrow');
  await resize(1440, 900);
  await until(() => evaluate('innerWidth === 1440'), 'restore the wide management frame');
  await evaluate('document.querySelector(".management-header button:first-child").click()');
  await evaluate('document.querySelector(".management-home button[aria-label=设置]").click()');
  await evaluate('document.querySelector(".settings-tabs button[aria-label=常规]").click()');
  assert.deepEqual(await managementBounds(), [160, 16, 1120, 42], 'settings share the same centered frame');
  assert.deepEqual(await evaluate(`(() => {
    const nav = document.querySelector('.settings-tabs');
    const field = document.querySelector('.settings-content select');
    const save = document.querySelector('.management-footer .primary-button');
    return [nav.clientWidth, nav.firstElementChild.offsetHeight, field.offsetWidth, save.getBoundingClientRect().right];
  })()`), [220, 40, 280, 1256]);
  await shot('settings-wide');
  await resize(1024, 830);
  await until(() => evaluate('innerWidth === 1024'), 'management at the old Workspace reference width');
  assert.deepEqual(await managementBounds(), [16, 16, 992, 42], 'management fits the window with desktop gutters');
  await evaluate('document.querySelector(".theme-options button[aria-label=浅色]").click()');
  await evaluate('document.querySelector(".management-footer .primary-button").click()');
  await until(() => evaluate('document.documentElement.dataset.theme === "light"'), 'Desktop applies the saved light theme');
  await resize(440, 695);
  await until(() => evaluate('innerWidth === 440 && document.querySelectorAll(".dock").length === 1'), 'compact Desktop layout in light mode');
  assert.deepEqual(await managementBounds(), [12, 12, 416, 40]);
  await until(() => evaluate('document.querySelector(".settings-tabs").getAttribute("aria-orientation") === "horizontal"'), 'compact settings navigation');
  await shot('narrow-light');
  await evaluate('document.querySelector(".theme-options button[aria-label=深色]").click()');
  await evaluate('document.querySelector(".management-footer .primary-button").click()');
  await until(() => evaluate('document.documentElement.dataset.theme === "dark"'), 'Desktop applies the saved dark theme');
  await evaluate('document.querySelector(".management-header button[aria-label=关闭管理中心]").click()');
  await evaluate('document.querySelector("#activity button[aria-label=会话树]").click()');
  assert.ok(await evaluate('document.querySelector(".workspace-row").getBoundingClientRect().right <= 440'));
  assert.equal(await singleTreeToolbar(), true, 'the session tree toolbar fits the compact window');
  await shot('narrow-dark');
  await evaluate(`${addWorkspace}.click()`);
  await waitForFolder(project);
  assert.ok((await pickerBounds()).width <= 440);
  assert.equal(await shortcutsVisible(), false, 'the chooser also hides shortcuts in a narrow main window');
  assert.deepEqual(await visibleHeaderItems(), ['H2', 'BUTTON']);
  assert.equal(await listingFillsBody(), true);
  await shot('workspace-picker-narrow');
  await evaluate(`${pickerButton('取消')}.click()`);
  await resize(1280, 820);
  await until(() => evaluate('innerWidth === 1280 && document.querySelectorAll(".dock").length === 2'), 'Desktop restores both Docks at full width');
  await evaluate('document.querySelector("#activity button[aria-label=终端]").click()');
  assert.equal(await evaluate('document.querySelectorAll(".dock").length'), 3);
  await until(() => evaluate('Boolean(document.querySelector(".terminal-pane .xterm"))'), 'terminal mounts in the desktop renderer');
  await rail('editor');
  assert.equal(await evaluate('document.querySelectorAll(".dock").length'), 4);
  assert.ok(await evaluate(`(() => {
    const center = document.querySelector('[data-view=session]').getBoundingClientRect();
    const terminal = document.querySelector('[data-view=terminal]').getBoundingClientRect();
    const right = document.querySelector('[data-window=editor]').getBoundingClientRect();
    return Math.abs(right.bottom - terminal.top) < 1 && Math.abs(right.left - terminal.left) < 1
      && Math.abs(right.width - terminal.width) < 1 && Math.abs(center.right - right.left) < 1
      && Math.abs(center.bottom - terminal.bottom) < 1;
  })()`), 'the desktop stacks the terminal below the editor when the editor opens later');
  const terminalHeader = 'document.querySelector(".terminal-header")';
  await checkWindowHeaders(evaluate);
  const addTerminal = () => evaluate(`(() => {
    const button = ${terminalHeader}.querySelector('button[aria-label=新建终端]');
    button.focus();
    button.click();
  })()`);
  const terminalFor = session => host.runtime.snapshot().terminals.find(item => item.sessionId === session);
  await addTerminal();
  const primaryTerminal = await until(() => terminalFor(firstChat.id), 'terminal created for the first chat');
  assert.equal(primaryTerminal.cwd, project);
  await until(() => evaluate(`Boolean(${terminalHeader}.querySelector('[data-terminal-id="${primaryTerminal.id}"]'))`), 'terminal tab is shown in the toolbar');
  await until(() => evaluate('document.activeElement?.matches(".terminal-pane .xterm-helper-textarea")'),
    'a manually opened terminal accepts input immediately');
  await checkWindowHeaders(evaluate);
  await shot('terminal-right');
  await selectChat(secondChat.id);
  assert.equal(await evaluate(`${terminalHeader}.querySelectorAll('.terminal-tab').length`), 0);
  await addTerminal();
  const secondaryTerminal = await until(() => terminalFor(secondChat.id), 'terminal created for the second chat');
  assert.notEqual(secondaryTerminal.id, primaryTerminal.id);
  await assert.rejects(host.runtime.dispatch('terminal.read', { id: primaryTerminal.id, session: secondChat.id }), /不属于当前会话/u);
  await host.runtime.dispatch('terminal.write', { id: primaryTerminal.id, session: firstChat.id,
    input: "printf '%s%s\\n' 'desktop-background' '-ok'\r" });
  await until(async () => (await host.runtime.dispatch('terminal.read', { id: primaryTerminal.id, session: firstChat.id }))
    .data.includes('desktop-background-ok'), 'the first terminal receives output after switching away');
  assert.equal(terminalFor(firstChat.id).active, true);
  await selectChat(firstChat.id);
  await until(() => evaluate(`document.querySelector('.terminal-pane .xterm-rows')?.textContent.includes('desktop-background-ok')`),
    'returning to the chat restores the running terminal and its output');
  assert.equal(await evaluate(`${terminalHeader}.querySelectorAll('.terminal-tab').length`), 1);
  await evaluate(`${terminalHeader}.querySelector('.terminal-tab .tab-close').click()`);
  await until(() => !terminalFor(firstChat.id), 'closing the terminal tab removes it from its chat');

  const defaultId = host.runtime.snapshot().defaultWorkspaceId;
  await homeFor(workspace.id);
  await host.runtime.dispatch('template.save', { id: 'review-prompt', name: '代码审查', category: '开发',
    purpose: '检查版本变更和缺陷', tags: ['Git', '评审'], body: 'Focus on concrete risks.' });
  await host.runtime.dispatch('template.save', { id: 'api-prompt', name: '接口评审', category: '开发',
    tags: ['评审'], body: 'Check request shape.' });
  await host.runtime.dispatch('template.save', { id: 'editing-prompt', name: '文档润色', category: '写作',
    tags: ['Git', '评审'], body: 'Preserve the author voice.' });
  const countBeforeTemplate = (await host.runtime.dispatch('session.list')).length;
  await evaluate('document.querySelector(".session-template-button").click()');
  await until(() => evaluate(`['review-prompt', 'api-prompt', 'editing-prompt'].every(id =>
    document.querySelector('.template-picker[open] [data-template-id="' + id + '"]'))`), 'the homepage template picker loads the three test templates');
  await evaluate(`[...document.querySelectorAll('.template-categories button')].find(item => item.textContent === '开发').click();
    [...document.querySelectorAll('.template-tag-filter')].find(item => item.textContent === 'Git').click();
    [...document.querySelectorAll('.template-tag-filter')].find(item => item.textContent === '评审').click();`);
  assert.deepEqual(await evaluate('[...document.querySelectorAll(".template-row")].map(row => row.dataset.templateId)'), ['review-prompt']);
  await evaluate(`(() => {
    const search = document.querySelector('.template-picker input');
    search.value = '故障';
    search.dispatchEvent(new Event('input'));
  })()`);
  assert.equal(await evaluate('document.querySelectorAll(".template-row").length'), 0);
  await evaluate(`(() => {
    const search = document.querySelector('.template-picker input');
    search.value = '版本变更';
    search.dispatchEvent(new Event('input'));
    document.querySelector('[data-template-id="review-prompt"]').click();
  })()`);
  await until(() => evaluate('!document.querySelector(".template-picker[open]") && document.querySelector(".session-template-button").textContent.includes("代码审查")'), 'the homepage shows the chosen template');
  assert.equal((await host.runtime.dispatch('session.list')).length, countBeforeTemplate);
  await homeFor(defaultId);
  assert.match(await evaluate('document.querySelector(".session-template-button").textContent'), /默认系统提示词/u);
  await homeFor(workspace.id);
  assert.match(await evaluate('document.querySelector(".session-template-button").textContent'), /代码审查/u);
  await selectChat(firstChat.id);
  assert.equal(await evaluate('Boolean(document.querySelector(".session-template-button"))'), false);
  await homeFor(workspace.id);
  console.log('Desktop verified the searchable system prompt picker, category and tag filters, and homepage-only selection');
  assert.equal(await currentPermission(), 'read-only');
  await setPermission('完全', 'full');
  await homeFor(defaultId);
  assert.equal(await currentPermission(), 'read-only');
  await homeFor(workspace.id);
  assert.equal(await currentPermission(), 'full');
  const homeTerminal = id => host.runtime.snapshot().terminals.find(item => item.homeWorkspaceId === id);
  const terminalTabs = () => evaluate('[...document.querySelectorAll(".terminal-tab")].map(tab => tab.dataset.terminalId)');
  const editorValue = () => evaluate('document.querySelector(".editor-pane .monaco-editor") ? monaco.editor.getModels()[0]?.getValue() : undefined');
  const openNotes = async () => {
    await rail('files');
    const notes = 'document.querySelector(\'.file-row[aria-label="notes.md"]\')';
    await until(() => evaluate(`Boolean(${notes})`), 'the file tree is available while the home is open');
    await until(() => evaluate(`${notes}.querySelector('img.file-icon')?.naturalWidth > 0`), 'file tree artwork is bundled in the app');
    await evaluate(`${notes}.click()`);
    await until(editorValue, 'the home opens an editable file');
    assert.equal(await evaluate(`${notes}.getAttribute('aria-current')`), 'true', 'the tree marks the open file');
  };
  const chatCount = (await host.runtime.dispatch('session.list')).length;
  await homeFor(workspace.id);
  assert.deepEqual(await terminalTabs(), []);
  await addTerminal();
  const projectTerminal = await until(() => homeTerminal(workspace.id), 'project home owns a terminal');
  assert.equal(projectTerminal.cwd, project);
  await openNotes();
  const checkTabPaint = async (label, selector) => {
    const tab = `document.querySelector(${JSON.stringify(selector)})`;
    await until(() => evaluate(`Boolean(${tab})`), 'the active ' + label + ' tab is visible');
    const leaveTab = () => call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 24, y: 320 });
    const paint = () => evaluate(`(async () => {
      const surface = ${tab};
      await Promise.allSettled(surface.getAnimations().map(animation => animation.finished));
      const { backgroundColor, boxShadow } = getComputedStyle(surface);
      return [backgroundColor, boxShadow];
    })()`);
    await leaveTab();
    const [background, underline] = await paint();
    const hoverColors = [];
    for (const part of ['.title', '.tab-close']) {
      const control = `${tab}.querySelector(${JSON.stringify(part)})`;
      const point = await evaluate(`(() => {
        const { x, y, width, height } = ${control}.getBoundingClientRect();
        return { x: x + width / 2, y: y + height / 2 };
      })()`);
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
      await until(() => evaluate(`${control}.matches(':hover')`), 'the pointer hovers the ' + label + ' tab control');
      const [hover, activeUnderline] = await paint();
      await shot(label + '-tab-hover-' + part.slice(1));
      assert.equal(await evaluate(`getComputedStyle(${control}).backgroundColor`), 'rgba(0, 0, 0, 0)');
      assert.notEqual(hover, background, 'hovering changes the whole selected ' + label + ' tab background');
      assert.equal(activeUnderline, underline, 'hovering keeps the full ' + label + ' tab underline');
      hoverColors.push(hover);
    }
    assert.equal(hoverColors[0], hoverColors[1], 'the title and close button share the same tab hover');
    await leaveTab();
    assert.deepEqual(await paint(), [background, underline], 'the ' + label + ' tab returns to its selected state');
  };
  if (!nativeVoiceOver) {
    await checkTabPaint('editor', '[data-file-tab][data-active=true]');
    await checkTabPaint('terminal', '.terminal-tab[data-active=true]');
    await evaluate('document.documentElement.dataset.theme = "light"');
    await checkTabPaint('editor-light', '[data-file-tab][data-active=true]');
    await checkTabPaint('terminal-light', '.terminal-tab[data-active=true]');
    await evaluate('document.documentElement.dataset.theme = "dark"');
  }
  const desktopPreview = [
    '# Packaged preview', '', '$y=x^2$', '',
    '```mermaid', 'flowchart LR', '  Draft --> Preview', '```', '',
  ].join('\n');
  await evaluate(`monaco.editor.getModels()[0].setValue(${JSON.stringify(desktopPreview)})`);
  await evaluate('document.querySelector(\'.editor-toolbar [aria-label="预览 Markdown"]\').click()');
  await until(() => evaluate(`(() => {
    const article = document.querySelector('.markdown-preview-content');
    return article?.querySelector('h1 .markdown-heading-content')?.textContent === 'Packaged preview'
      && article.querySelector('.katex') && article.querySelector('.markdown-diagram')?.naturalWidth > 0;
  })()`), 'Markdown, math and Mermaid render from the installed app using the current draft');
  await evaluate('document.querySelector(\'.editor-toolbar [aria-label="显示源文件"]\').click()');
  assert.equal(await editorValue(), desktopPreview);
  await evaluate('monaco.editor.getModels()[0].setValue("# Unsaved project home file")');
  await homeFor(defaultId);
  assert.deepEqual(await terminalTabs(), []);
  assert.equal(await evaluate('document.querySelectorAll("[data-window=editor] [data-file-tab]").length'), 0);
  await addTerminal();
  const defaultTerminal = await until(() => homeTerminal(defaultId), 'default workspace home owns a terminal');
  assert.equal(defaultTerminal.cwd, host.runtime.snapshot().workspaces.find(item => item.id === defaultId).path);
  assert.notEqual(defaultTerminal.id, projectTerminal.id);
  assert.deepEqual((await host.runtime.dispatch('terminal.list', { homeWorkspace: workspace.id })).map(item => item.id), [projectTerminal.id]);
  await assert.rejects(host.runtime.dispatch('terminal.read', { id: projectTerminal.id, homeWorkspace: defaultId }), /不属于当前会话/u);
  await assert.rejects(host.runtime.dispatch('terminal.read', { id: projectTerminal.id, session: secondChat.id }), /不属于当前会话/u);
  await openNotes();
  assert.equal(await editorValue(), '# Unsaved project home file', 'opening the same file in the default home reuses the unsaved buffer');
  assert.equal(readFileSync(join(project, 'notes.md'), 'utf8'), 'Fixture for notes.md');
  await host.runtime.dispatch('terminal.write', { id: projectTerminal.id, homeWorkspace: workspace.id,
    input: "printf '%s%s\\n' 'desktop-home' '-ok'\r" });
  await until(async () => (await host.runtime.dispatch('terminal.read', { id: projectTerminal.id, homeWorkspace: workspace.id }))
    .data.includes('desktop-home-ok'), 'the project home terminal runs in the background');
  await homeFor(workspace.id);
  await until(async () => await editorValue() === '# Unsaved project home file', 'returning to a workspace home restores its unsaved file');
  await until(() => evaluate('document.querySelector(".terminal-pane .xterm-rows")?.textContent.includes("desktop-home-ok")'),
    'returning to a workspace home restores its running terminal');
  assert.deepEqual(await terminalTabs(), [projectTerminal.id]);
  await selectChat(secondChat.id);
  assert.deepEqual(await terminalTabs(), [secondaryTerminal.id]);
  assert.equal(await evaluate('document.querySelectorAll("[data-window=editor] [data-file-tab]").length'), 0);
  await homeFor(defaultId);
  assert.deepEqual(await terminalTabs(), [defaultTerminal.id]);
  await until(async () => await editorValue() === '# Unsaved project home file', 'the default home restores the shared file draft');
  assert.equal((await host.runtime.dispatch('session.list')).length, chatCount);

  await rail('terminal');
  assert.ok(await evaluate(`!document.querySelector('[data-dock="4"]')
    && Math.abs(document.querySelector('[data-window="editor"]').getBoundingClientRect().bottom
      - document.querySelector('#docks').getBoundingClientRect().bottom) < 1`), 'the empty lower Dock folds into the editor');
  assert.equal(await evaluate('typeof window.process === "undefined" && typeof window.require?.resolve === "undefined"'), true);
  await homeFor(workspace.id);
  if (!(await evaluate('Boolean(document.querySelector("[data-window=files]"))'))) await rail('files');
  const fileScope = 'document.querySelector("[aria-label=文件工作区]")';
  await evaluate(`${fileScope}.value = ${JSON.stringify(workspace.id)};
    ${fileScope}.dispatchEvent(new Event('change', { bubbles: true }))`);
  const codeRow = 'document.querySelector(\'.file-row[aria-label="code"]\')';
  await until(() => evaluate(`Boolean(${codeRow})`), 'Markdown fixture directory');
  await evaluate(codeRow + '.click()');
  const markdownRow = 'document.querySelector(\'.file-row[aria-label="all_features.md"]\')';
  await until(() => evaluate(`Boolean(${markdownRow})`), 'Markdown fixture in the file tree');
  await evaluate(markdownRow + '.click()');
  await until(() => evaluate('monaco.editor.getModels()[0]?.getValue().includes("24. Video")'), 'Markdown media fixture source');
  await evaluate('document.querySelector(\'.editor-toolbar [aria-label="预览 Markdown"]\').click()');
  await evaluate('document.querySelector(\'.markdown-preview-content img[alt="alt text"]\').scrollIntoView({ block: "center" })');
  await until(() => evaluate(`['alt text', 'alt with title', 'reference image'].every(alt => {
    const image = document.querySelector('.markdown-preview-content img[alt="' + alt + '"]');
    return image?.naturalWidth === 500 && image.currentSrc.startsWith('blob:');
  })`), 'all three relative images in section 5');
  const cover = 'document.querySelector(".markdown-video-link")';
  await evaluate(cover + '.scrollIntoView({ block: "center" })');
  await until(() => evaluate(`${cover}.querySelector('img').naturalWidth === 500`), 'the local video cover in section 24');
  const coverCenter = await evaluate(`(() => {
    const box = ${cover}.getBoundingClientRect();
    return { x: box.left + box.width / 2, y: box.top + box.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...coverCenter, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...coverCenter, button: 'left', clickCount: 1 });
  await until(() => evaluate(`(() => {
    const player = document.querySelector('video.markdown-local-video');
    return player?.controls && player.videoWidth === 640 && player.currentTime > 0 && !player.paused;
  })()`), 'clicking the local MP4 cover plays the video in the installed app');
  await evaluate('window.fixtureVideo = document.querySelector("video.markdown-local-video");'
    + ' document.querySelector(\'.editor-toolbar [aria-label="显示源文件"]\').click()');
  assert.ok(await evaluate('window.fixtureVideo.paused && !window.fixtureVideo.hasAttribute("src") && !window.fixtureVideo.isConnected'));
  const outside = join(realpathSync(directory), 'outside.jpg');
  copyFileSync(join(project, 'files', 'monalisa-500x500.jpg'), outside);
  const inspectMedia = (path, workspaceOnly) => host.runtime.dispatch('tool.invoke', { name: 'file_inspect', workspace: workspace.id, input: {
    path, relativeTo: markdownFixture, preview: true, workspaceOnly,
  } });
  await assert.rejects(inspectMedia('../../outside.jpg', true), /自动预览只能读取工作区内/u);
  assert.equal((await inspectMedia('../../outside.jpg', false)).value?.path, outside, 'an explicit file selection can read outside the workspace');
  if (process.platform !== 'win32') {
    symlinkSync(outside, join(project, 'code', 'outside-link.jpg'));
    await assert.rejects(inspectMedia('outside-link.jpg', true), /自动预览只能读取工作区内/u);
  }

  await resize(1280, 900);
  const referenceMenuItem = '[role="menuitem"][aria-label="添加到会话"]';
  await evaluate(`(() => {
    const editor = monaco.editor.getEditors().find(item => item.getModel()?.getValue().includes('24. Video'));
    editor.setSelection(new monaco.Range(1, 1, 1, 7));
    editor.getAction('mokrew.reference-selection').run();
  })()`);
  const savedText = await until(async () => (await referenceDraft()).find(ref => ref.kind === 'text'), 'the source editor contributes a text reference');
  assert.deepEqual(savedText.start, { line: 1, column: 1 });
  assert.deepEqual(savedText.end, { line: 1, column: 7 });
  assert.equal(savedText.excerpt, undefined);
  assert.equal(savedText.path, markdownFixture);
  for (const [format, name, surface, tab] of documents) {
    const row = ui('.file-row[aria-label="' + name + '"]');
    await until(() => evaluate('Boolean(' + row + ')'), 'desktop document fixture ' + name);
    await evaluate(row + '.click()');
    await until(() => evaluate('Boolean(' + ui('.document-pane ' + surface) + ')'), 'desktop preview renders ' + name);
    await toggleMax(true);
    await until(() => evaluate(`document.querySelectorAll('.dock').length === 1 && ${ui('.document-reading-controls:not([hidden])')}`),
      'wide desktop reading toolbar for ' + name);
    if (format === 'xlsx') {
      await until(() => evaluate(`Boolean(${ui('.worksheet-cross-merge td[data-cell=A1]')})
        && document.querySelectorAll('.worksheet-window td[data-cell=A1]').length === 1`), 'a merged title spans the freeze line once');
    }
    await shot('office-' + format + '-read');
    await evaluate(ui('button.document-mode[aria-label="编辑"]') + '.click()');
    await until(() => evaluate(`Boolean(${ui('.document-ribbon:not([hidden]) [role=tab][aria-label="' + tab + '"]')})`),
      'wide desktop editing ribbon for ' + name);
    if (format === 'pdf') {
      const id = await evaluate(`${ui('[data-view=document] .tab[data-active=true]')}.dataset.documentId`);
      const read = async () => (await host.runtime.dispatch('document.preview', { id, page: 1, homeWorkspace: workspace.id })).content;
      assert.ok((await read()).renderResources.glyphPaths.length > 0, 'standard fonts paint native PDF glyph outlines');
      await evaluate(ui('[role=tab][aria-label="填写并签名"]') + '.click()');
      await evaluate(ui('.office-ribbon-body button[aria-label="填写字段"]') + '.click()');
      const shift = ui('.office-properties select[aria-label="shift"]');
      assert.deepEqual(await evaluate(`Array.from(${shift}.options, option => option.value)`), ['AM', 'PM']);
      await evaluate(`${shift}.value = 'PM'; ${shift}.dispatchEvent(new Event('change', { bubbles: true }))`);
      await until(async () => (await read()).formFields.find(field => field.name === 'shift').value === 'PM', 'native PDF radio group writes its selected state');
      await until(() => evaluate(`Boolean(${ui('.office-quick-actions button[aria-label="撤销"]:not(:disabled)')})`), 'native PDF edit is undoable');
      await evaluate(ui('.office-quick-actions button[aria-label="撤销"]') + '.click()');
      await until(async () => (await read()).formFields.find(field => field.name === 'shift').value === 'AM', 'native PDF radio group restores its prior state');
      await evaluate(ui('[role=tab][aria-label="开始"]') + '.click()');
    }
    const target = { docx: '.document-pane [data-paragraph]', xlsx: '.document-pane td.worksheet-active-cell',
      pptx: '.document-pane .slide-surface:not([hidden]) [data-slide-shape]',
      pdf: '.document-pane .pdf-stage[data-page="1"] [data-office-pdf-text]' }[format];
    await until(() => evaluate(`Boolean(${ui(target)})`), 'actual editor selection for ' + format);
    if (format === 'pptx') await mouseClick(target);
    await evaluate(`(() => {
      const kind = ${JSON.stringify(format)};
      const selected = ${ui(target)};
      if (kind === 'docx' || kind === 'pdf') {
        const find = document.createTreeWalker(selected, NodeFilter.SHOW_TEXT);
        let text = find.nextNode();
        while (text && !text.textContent.trim()) text = find.nextNode();
        if (text) {
          const range = document.createRange();
          range.setStart(text, 0);
          range.setEnd(text, Math.min(8, text.length));
          window.getSelection().removeAllRanges();
          window.getSelection().addRange(range);
        }
      }
      const area = selected.getBoundingClientRect();
      if (kind === 'pdf') selected.dispatchEvent(new PointerEvent('pointerup', { bubbles: true,
        clientX: area.left + 3, clientY: area.top + 3 }));
      selected.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, button: 2,
        clientX: area.left + 3, clientY: area.top + 3 }));
    })()`);
    await until(() => evaluate(`Boolean(${ui(referenceMenuItem)})`), 'reference command for ' + format);
    await evaluate(`${ui(referenceMenuItem)}.click()`);
    const captured = await until(async () => (await referenceDraft()).find(ref => ref.kind === 'document' && ref.anchor.format === format),
      'workspace draft contains the native selection for ' + format);
    assert.ok(captured.documentId && Number.isInteger(captured.revision));
    assert.equal(captured.excerpt, undefined);
    if (format === 'docx') assert.ok(captured.anchor.start?.paragraphId || captured.anchor.nodes?.length);
    if (format === 'xlsx') assert.ok(captured.anchor.sheet && captured.anchor.ranges.length);
    if (format === 'pptx') assert.ok(captured.anchor.slideId && captured.anchor.shapes.length);
    if (format === 'pdf') {
      assert.ok(captured.anchor.page === 1 && captured.anchor.targets?.length);
      const address = captured.anchor.targets.find(target => target.type === 'text')?.address;
      assert.equal(typeof address?.nodeId, 'string', 'the selected PDF text has a stable content node identity');
      const result = await host.runtime.dispatch('document.preview', { id: captured.documentId, view: 'pdf-agent-ast',
        selector: { scope: 'node', nodeId: address.nodeId } });
      assert.equal(result.content.documentId, address.documentId);
      assert.equal(result.content.revision, address.revision);
      assert.equal(result.content.node.nodeId, address.nodeId);
      assert.ok(['Tj', 'TJ', "'", '"'].includes(result.content.node.operator));
      assert.equal(address.textOperandIndex, 0);
      assert.deepEqual(captured.anchor.text, { start:0, end:8 });
      passed('PDF-R404','PDF-R405');
    }
    await shot('office-' + format + '-edit');
    await evaluate(ui('button.document-mode[aria-label="只读"]') + '.click()');
    await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'desktop returns to read mode');
    await toggleMax(false);
  }
  console.log('Desktop opened all four document formats and switched between the reader and the wide edit ribbon');
  const referenceSkill = join(host.runtime.store.paths.skills, 'reference-fixture');
  mkdirSync(referenceSkill, { recursive: true });
  writeFileSync(join(referenceSkill, 'SKILL.md'), '---\nname: Reference fixture skill\ndescription: Check the cited evidence.\n---\nVerify native selections.\n');
  await evaluate(`(() => {
    const editor = document.querySelector('.composer textarea');
    editor.focus();
    editor.value = '/reffix'; editor.setSelectionRange(7, 7);
    editor.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
  })()`);
  await until(() => evaluate(`Boolean(${ui('[data-skill-reference="reference-fixture"]')})`), 'the slash command finds a global skill');
  await evaluate(`${ui('[data-skill-reference="reference-fixture"]')}.click()`);
  await until(async () => (await referenceDraft()).some(ref => ref.kind === 'skill' && ref.id === 'reference-fixture'), 'the selected skill persists in the draft');
  assert.equal(await evaluate('document.querySelector(".composer textarea").value'), '');
  await evaluate(`(() => {
    const editor = document.querySelector('.composer textarea');
    editor.value = '@code/allft'; editor.setSelectionRange(editor.value.length, editor.value.length);
    editor.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
  })()`);
  const typedPath = '[data-reference-path$="all_features.md"]';
  await until(() => evaluate(`Boolean(${ui(typedPath)})`), 'desktop completes a workspace path at the caret');
  await evaluate(`${ui(typedPath)}.click()`);
  await until(async () => (await referenceDraft()).some(ref => ref.kind === 'file' && ref.path === markdownFixture), 'desktop persists the typed file reference');
  await evaluate(`(() => {
    const row = [...document.querySelectorAll('.file-row')].find(row => row.textContent.trim() === 'files');
    const dataTransfer = new DataTransfer();
    row.dispatchEvent(new DragEvent('dragstart', { bubbles: true, dataTransfer }));
    document.querySelector('.composer').dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer }));
  })()`);
  await until(async () => (await referenceDraft()).some(ref => ref.kind === 'directory' && ref.path.endsWith('/files')), 'dragging the directory creates a live reference');
  assert.equal((await referenceDraft()).filter(ref => ref.kind === 'document').length, 4);
  const docReference = (await referenceDraft()).find(ref => ref.kind === 'document' && ref.anchor.format === 'docx');
  const [revalidated] = await host.runtime.dispatch('reference.validate', { workspace: workspace.id, references: [docReference] });
  assert.equal(revalidated.selectionVersion, docReference.selectionVersion, 'switching reader mode preserves the selection version');
  await evaluate(`${ui('.composer-attachment[data-reference-kind="document"] .composer-reference-open')}.click()`);
  await until(() => evaluate(`${ui('[data-view=document] .tab[data-active=true]')}?.dataset.documentId === ${JSON.stringify(docReference.documentId)}`),
    'the unchanged document reference reopens its editor');
  await evaluate(`[...document.querySelectorAll('.composer-attachment[data-reference-kind] > button:last-child')].forEach(button => button.click())`);
  await until(async () => (await referenceDraft()).length === 0, 'each reference can be removed from the draft');
  console.log('Desktop verified native references for DOCX, XLSX, PPTX and PDF, slash skills, and folder drag-and-drop');

  const docxContext = { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call, pressEnter, mouseClick, mousePoint, ui, mediaFixture,
    waitForForm, readable, desktopPid, workspace, waitForFolder, pickerRow, pickerButton, pathPicker, pickerAddress, tree };
  for (const checkDocx of docxScenarios) await checkDocx(docxContext);

  for (const checkXlsx of xlsxScenarios) {
    await checkXlsx({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
      hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call, pressEnter, mouseClick, mousePoint, ui, mediaFixture,
      waitForForm, readable, gridValue, tree, desktopPid, referenceDraft, debugHttp: http });
    if (await evaluate(`document.querySelectorAll('.dock').length === 1 && Boolean(${ui('[data-window=editor] .dock-nav-menu')})`)) {
      await toggleMax(false);
    }
  }

  const pptxDesktopContext = { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call, pressEnter, mouseClick, ui, mediaFixture,
    waitForForm, readable, tree, desktopPid, referenceDraft, mousePoint, cdpEvent, debugHttp: http,
    pathPicker, pickerAddress, pickerRow, pickerButton, waitForFolder };
  for (const checkPptx of pptxScenarios) {
    await checkPptx(pptxDesktopContext);
    if (await evaluate(`document.querySelectorAll('.dock').length === 1 && Boolean(${ui('[data-window=editor] .dock-nav-menu')})`)) {
      await toggleMax(false);
    }
  }
  for (const checkPdf of pdfScenarios) {
    await checkPdf({ openPeer, openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
      hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call, pressEnter, mouseClick, ui, mediaFixture,
      waitForForm, readable, tree, desktopPid, workspace, firstChat, secondChat, selectChat, homeFor, rail });
    if (await evaluate(`document.querySelectorAll('.dock').length === 1 && Boolean(${ui('[data-window=editor] .dock-nav-menu')})`)) {
      await toggleMax(false);
    }
  }

  if (docxSource) {
    const paper = '.document-body .office-page[data-document-page="1"]';
    const paragraphFor = prefix => `Array.from(document.querySelectorAll('.document-body .office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)}))`;
    const select = async (prefix, start, end) => {
      await until(() => evaluate(`(() => {
      const p = ${paragraphFor(prefix)};
      if (!p) return false;
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      let a, b, source, offset = 0;
      while ((source = walker.nextNode())) {
        const next = offset + source.length;
        if (!a && next > ${start}) a = [source, ${start} - offset];
        if (next >= ${end}) { b = [source, ${end} - offset]; break }
        offset = next;
      }
      if (!a || !b) return false;
      const range = document.createRange(); range.setStart(...a); range.setEnd(...b);
      const selection = getSelection(); selection.removeAllRanges(); selection.addRange(range);
      p.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
      return selection.toString() === p.textContent.slice(${start}, ${end}) && p.classList.contains('office-active-object');
      })()`), 'select native Word text: ' + prefix);
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    };
    const editBold = async (prefix, start, end, before) => {
      if (!(await evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')'))) {
        await hit('enter Word edit mode', 'button.document-mode[aria-label="编辑"]');
      }
      await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')'), 'show the Word edit ribbon');
      if (before) await before();
      await hit('open Word Home ribbon', '[role=tab][aria-label="开始"]');
      await select(prefix, start, end);
      await hit('change bold on the selected native range', '.document-ribbon button[aria-label^="加粗"]:not(:disabled)');
      await saveDocument();
    };
    const expectVisible = (prefix, condition, label) => until(() => evaluate(`(() => {
      const p = ${paragraphFor(prefix)};
      return Boolean(p && p.getBoundingClientRect().height > 0 && (${condition}));
    })()`), label);
    const ledgerNames = ['Approved gate datum: 4.72 m', 'Readings checked against pier benchmark D4.', 'Release desk: river control, channel 16.'];
    const [ledgerName, strictName, typographyName, permitName] = docxSourceNames;
    await openOffice(ledgerName, paper);
    const readLedger = async changed => {
      for (const label of ledgerNames) await expectVisible(label, `p.textContent === ${JSON.stringify(label)}`, 'selected MCE text ' + label);
      await expectVisible('North Weir | Field Ledger', "getComputedStyle(p.firstElementChild).fontWeight === '700' && getComputedStyle(p.firstElementChild).color === 'rgb(20, 83, 97)'", 'relocated styles paint the ledger title');
      const content = await evaluate(ui(paper) + '.innerText');
      assert.doesNotMatch(content, /retired|Fallback datum|secondary choice|Do not publish|Superseded service line/i);
      await expectVisible('Procedure', "p.querySelector('a').href === 'https://example.org/Inspection%20Notes?gate=04&station=NW#Approval'", 'the authored external URI is used by the painted link');
      if (changed) await expectVisible('Approved gate datum', "p.firstElementChild.textContent === 'Approved' && getComputedStyle(p.firstElementChild).fontWeight === '700'", 'the saved active branch paints the edited range in bold');
    };
    await readLedger(false);
    const properties = async () => {
      await hit('open Word View ribbon', '.document-ribbon [role=tab][aria-label="视图"]');
      await hit('open the DOCX property drawer', '.document-ribbon button[aria-label="属性窗格"]');
      await until(() => evaluate(`['North Weir Field Ledger','River Works','Gate acceptance readings','River Operations Desk','Transitional','NW-04 Gate Datum','2025-01-22T09:30:00Z','rSlip'].every(value => [...document.querySelectorAll('.office-property')].some(row => row.innerText.includes(value)))`), 'paint core, extended, custom, and unresolved relationship properties');
      await shot('docx-36-package-properties');
    };
    await editBold('Approved gate datum', 0, 8, properties);
    if (savedChecklistSamples) copyFileSync(join(project, ledgerName), join(savedChecklistSamples, 'desktop-' + ledgerName));
    await reopenSavedOffice(ledgerName, paper);
    await readLedger(true);
    const diskLedger = unzipSync(readFileSync(join(project, ledgerName)));
    assert.match(Buffer.from(diskLedger['manuscript/pages/field-ledger.xml']).toString(), /old:grade="A"[^>]*>[\s\S]*?<w:b[^>]*\/>[\s\S]*?Approved/u);
    await shot('docx-36-package-reopened');
    await toggleMax(false);

    await openOffice(strictName, paper);
    await expectVisible('Canal Service Notice', "getComputedStyle(p).textAlign === 'center'", 'the root-level Strict notice paints its own alignment');
    await expectVisible('Safety desk', "p.querySelector('a').href === 'https://example.org/canal#service'", 'Strict part relationship paints a usable hyperlink');
    await editBold('Inspection window', 19, 29);
    await reopenSavedOffice(strictName, paper);
    await expectVisible('Inspection window', "[...p.children].some(run => run.textContent.includes('east canal') && getComputedStyle(run).fontWeight === '700')", 'saved Strict run styles are painted after reopening');
    assert.match(Buffer.from(unzipSync(readFileSync(join(project, strictName)))['brief.xml']).toString(), /http:\/\/purl\.oclc\.org\/ooxml\/wordprocessingml\/main/u);
    await shot('docx-37-strict-reopened');
    await toggleMax(false);

    await openOffice(typographyName, paper);
    const readTypography = async () => {
      await expectVisible('Head pressure', "getComputedStyle(p.children[0]).fontWeight === '700' && getComputedStyle(p.children[1]).fontStyle === 'italic' && getComputedStyle(p.children[2]).textDecorationStyle === 'double'", 'bold italic and double underline remain distinct');
      await expectVisible('South  crest', "p.textContent === 'South  crest   stable' && getComputedStyle(p.firstElementChild).fontFamily.includes('Menlo') && getComputedStyle(p.firstElementChild).letterSpacing === '1.66667px'", 'preserved space and tracking paint with the explicit ASCII font');
      await expectVisible('Earlier reading', "getComputedStyle(p.children[0]).textDecorationLine === 'line-through' && getComputedStyle(p.children[1]).textDecorationStyle === 'double' && getComputedStyle(p.children[2]).backgroundColor === 'rgb(255, 255, 0)' && getComputedStyle(p.children[3]).backgroundColor === 'rgb(201, 220, 226)'", 'single and double strike, highlight and cleared highlight with shading paint independently');
      await expectVisible('Gate certificate', "getComputedStyle(p.children[0]).borderTopColor === 'rgb(20, 83, 97)' && parseFloat(getComputedStyle(p.children[0]).borderTopWidth) > 0 && parseFloat(getComputedStyle(p.children[1]).top) < -4 && p.children[1].lang === 'en-GB'", 'run border, vertical shift and proofing language are applied to the rendered text');
      await expectVisible('H2O', "getComputedStyle(p.children[1]).verticalAlign === 'sub' && getComputedStyle(p.children[3]).verticalAlign === 'super'", 'super and subscript paint independently');
      await expectVisible('Inspection crest', "parseFloat(getComputedStyle(p.children[0]).webkitTextStrokeWidth) > 0 && [...p.children].slice(1).every(run => getComputedStyle(run).textShadow !== 'none')", 'classic outline, shadow and relief effects paint on their original runs');
      await expectVisible('Field Desk', "getComputedStyle(p.children[0]).fontFamily.includes('Georgia') && !p.innerText.includes('unpublished')", 'theme fonts paint and hidden text stays out of the reading surface');
      await expectVisible('East bank log', "getComputedStyle(p.querySelector('[data-word-font-role=eastAsia]')).fontFamily.includes('Hiragino Sans') && p.querySelector('[data-word-font-role=eastAsia]').lang === 'ja-JP'", 'mixed East Asian text uses its font and language independently');
      await expectVisible('معايرة', "p.dir === 'rtl' && p.children[0].dir === 'rtl' && p.children[1].dir === 'ltr'", 'run and paragraph bidi semantics are both painted');
      await expectVisible('Read marker', "p.querySelector('ruby rt').textContent === 'shuǐ wèi' && p.querySelector('ruby rt').getBoundingClientRect().height > 0", 'the pinyin ruby annotation has a real layout box');
      await expectVisible('FIELD ', "Boolean(p.querySelector('[data-word-tab]')) && [...p.children].some(run => run.innerText === 'Ω' && getComputedStyle(run).fontFamily.includes('Symbol')) && p.textContent.includes('Valve‑04')", 'tab, displayed Omega symbol and nonbreaking hyphen reach the paper');
      await expectVisible('First-line offset', "getComputedStyle(p).textAlign === 'center' && parseFloat(getComputedStyle(p).textIndent) > 18 && parseFloat(getComputedStyle(p).marginInlineStart) > 26 && parseFloat(getComputedStyle(p).marginTop) > 9", 'paragraph alignment indents and point spacing affect the measured page');
      await expectVisible('Suspended reference', "getComputedStyle(p).textIndent.startsWith('-') && p.dataset.wordLineRule === 'exact'", 'hanging indentation and exact line height are distinct');
      await expectVisible('Final entry', "p.closest('[data-document-page]').dataset.documentPage === '2' && p.dataset.wordLineRule === 'atLeast' && p.style.hyphens === 'manual'", 'page-break-before, minimum line height and hyphenation override take effect');
      await expectVisible('Intake 04 | Approved annex', "Number(p.closest('[data-document-page]').dataset.documentPage) > 2", 'the final annex renders after the hard page break');
    };
    await readTypography();
    await editBold('Intake 04 | Typography and Log', 0, 9);
    await reopenSavedOffice(typographyName, paper);
    await readTypography();
    await expectVisible('Intake 04 | Typography and Log', "getComputedStyle(p.firstElementChild).fontWeight === '700'", 'the edited typography header is bold after reopening');
    await shot('docx-38-typography-reopened');
    await toggleMax(false);

    const enterWordEdit = async () => {
      await hit('enter Word edit mode', 'button.document-mode[aria-label="编辑"]');
      await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')'), 'show the Word edit ribbon');
    };
    const setControl = async (title, value) => {
      await hit('open Developer tools', '.document-ribbon [role=tab][aria-label="开发工具"]');
      await hit('edit a native Word content control', 'button[aria-label="修改控件内容"]:not(:disabled)');
      await evaluate(`(() => {
        const form = document.querySelector('.form-popover form');
        const choices = form.querySelector('select[aria-label="内容控件"]');
        const choice = [...choices.options].find(option => option.textContent.includes(${JSON.stringify(title)}));
        if (!choice) throw new Error('Missing content control');
        choices.value = choice.value;
        form.querySelector('[aria-label="值"]').value = ${JSON.stringify(value)};
        form.requestSubmit();
      })()`);
      await waitForForm();
    };
    const webSurface = '.document-body article[data-word-layout="web"]';
    await openOffice(permitName, webSurface);
    const readPermit = async decision => {
      await expectVisible('Permit:', "p.querySelector('[data-word-content-control=plain-text]').innerText === 'R-620'", 'plain text control paints its field value');
      await expectVisible('Reviewed:', "p.querySelector('[data-word-content-control=date]').innerText === '22 Jan 2025'", 'the authored date cache renders');
      await expectVisible('Decision:', `p.querySelector('[data-word-content-control=combo-box]').innerText === ${JSON.stringify(decision)}`, 'combo box paints its saved display value');
      await expectVisible('Isolated:', "p.querySelector('[data-word-content-control=checkbox]').innerText === '☒'", 'the checkbox paints its selected glyph');
      await expectVisible('Instructions:', "[...p.querySelectorAll('[data-word-content-control=rich-text]')].map(n => [getComputedStyle(n).fontWeight,getComputedStyle(n).fontStyle]).flat().join(',') === '700,normal,400,italic'", 'rich text control retains two styles');
      await expectVisible('Endorsement:', "p.innerText.includes('M. Adebayo')", 'the grouped control displays its nested field');
      await expectVisible('Signed release copy', "p.innerText === 'Signed release copy retained for seven days.'", 'the building-block content remains visible');
      await expectVisible('Legacy despatch office:', "p.innerText.endsWith('East dispatch')", 'the legacy field paints its cached current value');
      await expectVisible('Clearance:', "p.innerText === 'Clearance: Release recorded'", 'the parent field paints its cache without leaking the nested instruction cache');
      await expectVisible('Effective station code:', "p.innerText === 'Effective station code: WR-12 / retained reading'", 'an unavailable variable keeps its valid cached result');
      await until(() => evaluate(`Boolean(document.querySelector('.office-page [data-word-content-control="picture"] img')?.naturalWidth > 0)`), 'the picture control decodes its actual image');
      await until(() => evaluate(`(() => {
        const chunk = '[data-word-alt-chunk="word/afchunk/release-note.html"]';
        return document.querySelector(chunk + ' td')?.innerText === 'Desk'
          && [...document.querySelectorAll(chunk + ' span')].some(run => run.innerText === 'Check by 06:30' && getComputedStyle(run).fontWeight === '700');
      })()`), 'the altChunk paragraph styles and table render on paper');
    };
    await readPermit('Approved');
    await enterWordEdit();
    await setControl('Release decision', 'hold');
    const insertControl = async (buttonLabel, title, field, value) => {
      await select('Maintenance packet', 0, 3);
      await hit('open ' + buttonLabel, 'button[aria-label="' + buttonLabel + '"]:not(:disabled)');
      await evaluate(`(() => {
        const form = document.querySelector('.form-popover form');
        form.querySelector('[aria-label="标题"]').value = ${JSON.stringify(title)};
        form.querySelector('[aria-label=' + JSON.stringify(${JSON.stringify(field)}) + ']').value = ${JSON.stringify(value)};
        form.requestSubmit();
      })()`);
      await waitForForm();
    };
    await insertControl('文本控件', 'Dispatch memo', '初始内容', 'Check relief line');
    await insertControl('日期控件', 'Restock date', '日期', '2026-03-12');
    await insertControl('下拉控件', 'Inspection outcome', '选项（逗号分隔）', 'Proceed, Hold');
    await saveDocument();
    await reopenSavedOffice(permitName, webSurface);
    await readPermit('Hold');
    for (const phrase of ['Check relief line', '2026-03-12', 'Proceed']) await expectVisible(phrase, 'true', 'the inserted native control reopens with ' + phrase);
    const permitXml = Buffer.from(unzipSync(readFileSync(join(project, permitName)))['word/document.xml']).toString();
    assert.match(permitXml, /w:lastValue="hold"/u);
    assert.match(permitXml, /w:fullDate="2026-03-12T00:00:00Z"/u);
    await shot('docx-39-controls-reopened');
    await toggleMax(false);

    await openOffice(docxInfrastructureName, webSurface);
    await expectVisible('Demonstration of DOCX support', 'true', 'the existing infrastructure fixture renders its first page');
    await editBold('Demonstration of DOCX support', 0, 5, async () => {
      await hit('open Word View ribbon', '.document-ribbon [role=tab][aria-label="视图"]');
      await hit('show the mail merge source paths and document variable properties', '.document-ribbon button[aria-label="属性窗格"]');
      await until(() => evaluate(`['contacts.xml','header.txt','word/webSettings.xml','APAC'].every(value => [...document.querySelectorAll('.office-property')].some(row => row.innerText.includes(value)))`), 'the old test1 source paths and variables are readable as document properties');
    });
    await reopenSavedOffice(docxInfrastructureName, webSurface);
    await expectVisible('Demonstration of DOCX support', 'true', 'the original infrastructure fixture reopens after native editing');
    await toggleMax(false);
    await openOffice(docxBoundControlsName, webSurface);
    const boundParagraphs = expected => until(() => evaluate(`(() => {
      const paragraphs = [...document.querySelectorAll('.document-body .office-page p[data-paragraph]')];
      return ${JSON.stringify([expected, 'Book', 'Pen'])}.every(value => paragraphs.some(p => p.innerText === value && p.getBoundingClientRect().height > 0));
    })()`), 'paint the binding value and both repeat items');
    await boundParagraphs('Ada');
    await enterWordEdit();
    await setControl('客户名称', 'Lin');
    await saveDocument();
    await reopenSavedOffice(docxBoundControlsName, webSurface);
    await boundParagraphs('Lin');
    assert.match(Buffer.from(unzipSync(readFileSync(join(project, docxBoundControlsName)))['customXml/item1.xml']).toString(), /<c:name>Lin<\/c:name>/u);
    await toggleMax(false);
    if (savedChecklistSamples) for (const name of [...docxSourceNames, docxInfrastructureName, docxBoundControlsName]) {
      copyFileSync(join(project, name), join(savedChecklistSamples, 'desktop-' + name));
    }
    console.log('DOCX painted the source-package, typography, settings and control witnesses before and after native save and disk reopen');
  }

  if (checklist || checkpoint35) {

    // DOCX-35-PAGE-SURFACES-BEGIN
    {
      const name = 'docx-35-intake-operation-ledger.docx';
      const output = process.env.MOKREW_DOCX_MARGINS_DIR ?? savedChecklistSamples;
      const reading = '.document-body .office-page[data-document-page]';
      const printed = 'dialog.word-print-preview[open] .word-print-sheets .office-page';
      const paper = index => '.office-page[data-document-page="' + index + '"]';
      const paragraph = id => '[data-paragraph="word:para:' + id + '"]';
      const details = selector => evaluate(`[...document.querySelectorAll(${JSON.stringify(selector)})].map(page => {
        const border = page.querySelector(':scope > .word-page-border');
        return {
          size: [page.style.inlineSize,page.style.minBlockSize],
          color: page.style.backgroundColor,
          border: border && {
            edge: border.dataset.wordPageBorder,
            layer: border.dataset.wordBorderLayer,
            top: border.style.top,
            left: border.style.left,
            strokes:['Top','Left','Bottom','Right'].map(side => border.style['border'+side+'Style']),
            width: border.style.borderTopWidth,
            ink: border.style.borderTopColor,
          },
          labels:[...page.querySelectorAll('[data-word-line-number]')].map(mark=>[
            Number(mark.dataset.wordLineNumber), mark.dataset.wordLineSource, Number.parseFloat(mark.style.left), Number.parseFloat(mark.style.top),
          ]),
        };
      })`);
      const values = pages => pages.map(page => page.labels.map(line => line[0]));
      const within = pages => pages.every(page => page.labels.every((line,i)=>i===0 || line[3]>page.labels[i-1][3]));
      const reloadWord = async mode => {
        await click('button.document-mode[aria-label="' + mode + '"]');
        await until(() => evaluate(`Boolean(${ui(mode === '编辑' ? '.document-ribbon:not([hidden])' : '.document-reading-controls:not([hidden])')})`), 'Word print layout uses the requested mode');
      };
      const form = async (caption, fields) => {
        await hit('Open ' + caption, 'button[aria-label="' + caption + '"]:not(:disabled)');
        await until(() => evaluate('Boolean(' + ui('.form-popover') + ')'), 'Word paper form appears');
        await evaluate(`(() => {
          const form = document.querySelector('.form-popover form');
          for (const [name,value] of Object.entries(${JSON.stringify(fields)})) {
            const control = form.querySelector('[aria-label="'+name+'"]');
            if (!control) throw new Error('Missing field ' + name);
            control.value = value;
          }
          form.requestSubmit();
        })()`);
        await waitForForm();
      };
      await resize(1536,960);
      await openOffice(name,paper(4));
      const initial = await details(reading);
      assert.deepEqual(initial.map(page=>page.size),[['816px','1056px'],['816px','1056px'],['1056px','816px'],['1056px','816px']]);
      assert.deepEqual(values(initial),[[],[],[9,10],[9,10,11]]);
      assert.equal(initial[0].border.strokes[0],'solid');
      assert.equal(initial[2].border.edge,'text');
      await reloadWord('编辑');
      await evaluate(`${ui(paragraph('35000101'))}.focus({preventScroll:true})`);
      await hit('Word paper design controls','[role=tab][aria-label="设计"]');
      await valueOf('input[type=color][aria-label="页面颜色"]','#eef5fa');
      await until(async ()=>(await details(reading)).every(page=>page.color==='rgb(238, 245, 250)'), 'native page background updates every current paper');
      await form('页边框',{
        '应用边':'all','页边框线型':'dashed','页边框颜色':'#1f5980','页边框宽度（pt）':'1.5',
        '页边框间距（pt）':'15','页边框测量基准':'page','页边框显示范围':'firstPage','页边框图层':'front',
      });
      await until(async () => (await details(reading))[0]?.border?.strokes[0] === 'dashed', 'selected native section shows updated styles');
      const framed = await details(reading);
      assert.deepEqual(framed[0].border,{
        edge:'page',layer:'front',top:'20px',left:'20px',strokes:['dashed','dashed','dashed','dashed'],width:'1.5pt',ink:'rgb(31, 89, 128)',
      });
      assert.equal(framed[1].border,null);
      assert.deepEqual(framed[2].border,initial[2].border);
      assert.deepEqual(framed[3].border,initial[3].border);
      await hit('Word section layout controls','[role=tab][aria-label="布局"]');
      await form('行号设置',{'起始行号':'4','行号显示间隔':'1','行号与正文间距（pt）':'10','行号重启位置':'newPage'});
      await until(async ()=>JSON.stringify(values(await details(reading)))===JSON.stringify([[4,5,6,8,9],[4,5,6],[9,10],[9,10,11]]),
        'actual wrapping, new-page starts, and table suppression are reflected by native labels');
      const byPage=await details(reading);
      assert.ok(within(byPage));
      assert.deepEqual(byPage[0].labels.map(line=>line[1]),
        ['word:para:35000101','word:para:35000101','word:para:35000101','word:para:35000103','word:para:35000103']);
      assert.ok(byPage[0].labels.every(line=>Math.abs(line[2]-(96-40/3))<.05));
      await shot('checklist-docx-35-restart-page');
      await saveDocument();
      if (output) copyFileSync(join(project,name),join(output,'desktop-per-page.docx'));
      await reopenSavedOffice(name,paper(4));
      await until(async () => JSON.stringify(await details(reading)) === JSON.stringify(byPage), 'the reopened paper preserves its borders, color and page restarts');
      await reloadWord('编辑');
      await evaluate(`${ui(paragraph('35000101'))}.focus({preventScroll:true})`);
      await hit('Word section layout controls','[role=tab][aria-label="布局"]');
      await hit('Word line numbers menu','button[aria-label="行号"]:not(:disabled)');
      await hit('restart line numbers only at the next section','[role=menuitem][aria-label="每节重新开始"]');
      await until(async ()=>JSON.stringify(values(await details(reading)))===JSON.stringify([[4,5,6,8,9],[10,11,12],[9,10],[9,10,11]]),
        'next page keeps numbering in the current section, and other section retains its original policy');
      const bySection=await details(reading);
      assert.ok(within(bySection));
      assert.deepEqual(bySection.slice(2),byPage.slice(2));
      await saveDocument();
      if (output) copyFileSync(join(project,name),join(output,'desktop-per-section.docx'));
      await reopenSavedOffice(name,paper(4));
      await until(async () => JSON.stringify(await details(reading)) === JSON.stringify(bySection), 'the reopened paper preserves its section restarts');
      await hit('open the actual Word print preview','button[aria-label="打印预览"]');
      await until(async ()=>(await details(printed)).length===4,'four rendered print pages retain section margins');
      const print = await details(printed);
      assert.deepEqual(values(print),values(bySection));
      assert.deepEqual(print.map(page=>page.border),bySection.map(page=>page.border));
      await evaluate(`(() => {
        const toggle=document.querySelector('dialog.word-print-preview [data-word-print-option="background"]');
        toggle.checked=true;
        toggle.dispatchEvent(new Event('change',{bubbles:true}));
      })()`);
      await until(() => evaluate(`[...document.querySelectorAll('.word-print-paper')].every(page=>page.style.backgroundColor==='rgb(238, 245, 250)')`),
        'native document page color is independently selectable in print');
      await evaluate(`(() => {
        const original = URL.createObjectURL;
        const click = HTMLAnchorElement.prototype.click;
        const files = new Map();
        URL.createObjectURL = function(blob) {
          const url = original.call(this,blob);
          if (blob.type === 'application/pdf') files.set(url,blob);
          return url;
        };
        HTMLAnchorElement.prototype.click = function() {
          const blob = files.get(this.href);
          if (!blob || !this.download.endsWith('.pdf')) return click.call(this);
          URL.createObjectURL = original;
          HTMLAnchorElement.prototype.click = click;
          const reader = new FileReader();
          reader.onload = () => { window.__docx35Pdf = reader.result.split(',')[1] };
          reader.readAsDataURL(blob);
        };
      })()`);
      await hit('export new margins as actual PDF','dialog.word-print-preview[open] [data-word-print-export-pdf]:not(:disabled)');
      await until(() => evaluate('Boolean(window.__docx35Pdf)'),'native DOCX print PDF bytes');
      const bytes=Buffer.from(await evaluate('window.__docx35Pdf'),'base64');
      assert.ok(bytes.subarray(0,5).equals(Buffer.from('%PDF-')));
      if (output) writeFileSync(join(output,'desktop-print.pdf'),bytes);
      await evaluate(`${ui('dialog.word-print-preview[open]')}.close()`);
      passed('DOCX-E130','DOCX-E131','DOCX-E133','DOCX-E134');
      await toggleMax(false);
      await resize(1280,900);
    }
    // DOCX-35-PAGE-SURFACES-END

    // XLSX-NATIVE-PIVOT-BEGIN
    {
      const master='xlsx-35-native-range-pivot.xlsx';
      const comparison='comparison-35-native-range-pivot.xlsx';
      const blocked='blocked-35-native-range-pivot.xlsx';
      const dialog='.sheet-pivot-tool';
      const key=label=>dialog+' [aria-label='+JSON.stringify(label)+']';
      const submit=dialog+' button[type=submit]';
      const set=(label,value)=>valueOf(key(label),value);
      const preview=(cell,expected)=>until(()=>evaluate(ui(dialog+' [data-pivot-preview-cell='+JSON.stringify(cell)+']')+'?.textContent === '+JSON.stringify(String(expected))),
        'pivot preview '+cell+' equals '+String(expected));
      const edit=async()=>{
        await hit('pivot worksheet editor','button.document-mode[aria-label="编辑"]');
        await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'editable pivot worksheet');
      };
      const configure=async()=>{
        await hit('Insert ribbon','.document-ribbon-tabs [role=tab][aria-label="插入"]');
        await hit('native PivotTable insert','[data-office-command="数据透视表"]');
        await until(()=>evaluate('Boolean('+ui(dialog)+')'),'native pivot dialog');
        await set('源范围','B4:E12');
        await until(()=>evaluate('Boolean('+ui(key('行字段')+' option[value="0"]')+')'),'visible row/column/value choices');
        const target=await evaluate('Array.from('+ui(key('目标工作表'))+'.options).find(option=>option.text === "Shift recap")?.value');
        assert.ok(target);
        await set('目标工作表',target);
        await set('目标首格','B5');
        await set('透视表名称','HarborShiftPivot');
        await set('列字段','1');
        await set('值字段','2');
        await preview('E10',102);
      };
      const reset=async()=>{await toggleMax(false);await until(()=>evaluate('document.querySelectorAll(".dock").length > 1'),'restore dock layout')};
      await resize(1700,1010);
      await openOffice(master,'.worksheet-grid');
      await edit();
      await gridValue('Harbor readings','B5','Alder');
      await configure();
      await preview('C10',59);
      await preview('D10',43);
      await shot('xlsx-35-native-pivot-preview');
      await click(submit);
      await waitForForm();
      await gridValue('Shift recap','B7','Alder');
      await gridValue('Shift recap','E10','102');
      await saveDocument();
      await reopenSavedOffice(master,'.worksheet-grid');
      await gridValue('Shift recap','C10','59');
      await gridValue('Shift recap','D10','43');
      await gridValue('Shift recap','E10','102');
      const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
      const actual=createXlsxDocumentSession(master,readFileSync(join(project,master)));
      const expected=createXlsxDocumentSession(comparison,readFileSync(join(project,comparison)));
      const data=actual.ast().workbook.advancedData;
      const [pivot]=data.pivotTables;
      const [cache]=data.pivotCacheDefinitions;
      const calc=expected.ast().workbook.advancedData;
      assert.equal(pivot.name,calc.pivotTables[0].name);
      assert.equal(pivot.location.reference,'B5:E10');
      assert.equal(cache.source.reference,'B4:E12');
      assert.equal(cache.records.rows.length,8);
      assert.deepEqual(cache.records.rows[6],['Cove','Night',14,null]);
      assert.equal(cache.records.rows[0][3],true);
      assert.deepEqual(cache.source,calc.pivotCacheDefinitions[0].source);
      if (savedChecklistSamples) copyFileSync(join(project,master),join(savedChecklistSamples,'xlsx-35-ui-native-pivot.xlsx'));
      await shot('xlsx-35-native-pivot-saved');

      await reset();
      await openOffice(comparison,'.worksheet-grid');
      await gridValue('Shift recap','C10','59');
      await gridValue('Shift recap','D10','43');
      await gridValue('Shift recap','E10','102');
      await reset();
      await openOffice(blocked,'.worksheet-grid');
      await edit();
      await gridValue('Harbor readings','B5','Alder');
      await configure();
      await until(()=>evaluate(ui(dialog+' [role=status]')+'?.textContent.includes("D8")'),'pivot rejects existing values in its native rectangle');
      assert.equal(await evaluate(ui(submit)+'.disabled'),true);
      assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
      await click(key('关闭'));
      await reset();
      await resize(1280,900);
      passed('XLSX-P218','XLSX-P219','XLSX-E209');
    }
    // XLSX-NATIVE-PIVOT-END

    // PPTX-PICTURE-SHAPE-EFFECTS-BEGIN
    {
      const master = 'pptx-35-picture-native-glow-shadow-reflection.pptx';
      const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
      const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const action = label => hit(label,caption(label) + ':not(:disabled)');
      const model = async () => {
        const active = await activeDocument();
        return (await host.runtime.dispatch('document.preview',{ id:active,view:'workbench' })).content.presentation.slides[0];
      };
      const form = async (label, values) => {
        const control = ui(caption(label) + ':not(:disabled)');
        await until(() => evaluate(`(() => {
          if (!document.querySelector('.form-popover')) ${control}?.click();
          const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
          if (!form) return false;
          for (const [title,text] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label=' + JSON.stringify(title) + ']').value = text;
          form.requestSubmit();
          return true;
        })()`), 'open and submit ' + label);
      };
      const screenshotPixels = async () => {
        const shot = await call('Page.captureScreenshot',{format:'png'});
        const image = await loadImage(Buffer.from(shot.data,'base64'));
        const canvas = createCanvas(image.width,image.height);
        const ctx = canvas.getContext('2d');
        ctx.drawImage(image,0,0);
        return ctx.getImageData(0,0,image.width,image.height);
      };
      const snapshotArea = async selector => evaluate(`(() => {
        const rect = ${ui(selector)}.getBoundingClientRect();
        return { x:rect.left,y:rect.top,right:rect.right,bottom:rect.bottom,width:rect.width,height:rect.height };
      })()`);
      const changes = (before,after,box,difference=28) => {
        let changed=0;
        for (let y=Math.round(box.y); y<Math.round(box.bottom); y++) {
          for (let x=Math.round(box.x); x<Math.round(box.right); x++) {
            const at=(y*before.width+x)*4;
            if (Math.abs(before.data[at]-after.data[at])+Math.abs(before.data[at+1]-after.data[at+1])
              +Math.abs(before.data[at+2]-after.data[at+2])>difference) changed++;
          }
        }
        return changed;
      };
      const output = savedChecklistSamples ?? process.env.MOKREW_TEST_SCREENSHOTS;
      await resize(1690,1050);
      const css = id => paper + ' [data-slide-text-object$=' + JSON.stringify(':' + id) + ']';
      const bitmap = id => ui(css(id) + ' .slide-picture-frame > img:not([data-picture-reflection] img)');
      const waitBitmaps = (target, control) => until(() => evaluate(`${bitmap(target.id)}?.naturalWidth > 0 && ${bitmap(control.id)}?.naturalWidth > 0`), 'source bitmaps loaded');
      const readFirstSlide = async () => {
        const reader = '.document-reading-controls';
        await hit('read one slide at a time', reader + ' button[aria-label="单页查看"]');
        await hit('read at a stable actual size', reader + ' button[aria-label="原始大小"]');
        await valueOf(reader + ' .page-controls input[aria-label="页码"]', '1');
        await until(() => evaluate(`${ui(reader + ' input[data-zoom]')}?.value === '100%' && Boolean(${ui(paper)})`), 'the first slide is visible at 100%');
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
      };
      const cases = [
        ['E256','outerShdw','图片阴影',{'半径（pt）':'8','效果颜色':'#192b58','不透明度 (%)':'85','距离（pt）':'14','方向（°）':'45'},
          '[data-picture-shadow]',r => ({x:r.right+5,y:r.y+90,right:r.right+26,bottom:r.bottom-30}),500],
        ['E257','softEdge','图片软边',{'半径（pt）':'18'},
          '[data-picture-soft-edge]',r => ({x:r.x+4,y:r.y+70,right:r.x+16,bottom:r.bottom-70}),500],
        ['E258','glow','图片辉光',{'半径（pt）':'18','效果颜色':'#e57135','不透明度 (%)':'95'},
          '[data-picture-glow]',r => ({x:r.x-16,y:r.y+50,right:r.x-3,bottom:r.bottom-60}),225],
        ['E259','reflection','图片倒影',{'半径（pt）':'2','不透明度 (%)':'55','距离（pt）':'5','倒影范围 (%)':'65'},
          '[data-picture-reflection] img',r => ({x:r.x+60,y:r.bottom+13,right:r.right-60,bottom:r.bottom+70}),1700],
      ];
      for (const [id,type,controlName,values,marker,witness,minimum] of cases) {
        const name = id === 'E256' ? master : 'pptx-35-' + id.toLowerCase() + '.pptx';
        await openOffice(name,paper);
        const [target,control] = (await model()).elements.filter(item => item.type === 'image');
        const focused = css(target.id);
        assert.equal(target.resourceId,control.resourceId);
        await readFirstSlide();
        await waitBitmaps(target,control);
        const readRect = await snapshotArea(focused);
        const readBefore = await screenshotPixels();
        await hit('edit presentation',caption('编辑') + '.document-mode');
        await hit('select an editable picture',focused + '[data-slide-shape]');
        await hit('picture format','[role=tab][aria-label="图片格式"]');
        await waitBitmaps(target,control);
        const rect = await snapshotArea(focused);
        const peer = await snapshotArea(css(control.id));
        const controlBox = {x:peer.x+12,y:peer.y+12,right:peer.right-12,bottom:peer.bottom-12};
        const before = await screenshotPixels();
        await form(controlName,values);
        const effect = await until(async () => (await model()).elements.find(item => item.id === target.id)?.effects?.find(entry => entry.type === type),
          'native ' + type + ' appears for the selected picture');
        await until(() => evaluate('Boolean(' + ui(focused + ' ' + marker) + ')'),'rendered ' + type + ' marker');
        let after;
        const desktopWitness = witness(rect);
        await until(async () => {
          after = await screenshotPixels();
          return changes(before,after,desktopWitness)>minimum;
        }, 'visible pixels change for ' + type + ' beyond the expected minimum');
        assert.equal(changes(before,after,controlBox,12),0,'the raster-sharing control is unchanged');
        if (id === 'E257') {
          const core = {x:rect.x+50,y:rect.y+50,right:rect.right-50,bottom:rect.bottom-50};
          assert.ok(changes(before,after,core,12)<30,'the visible picture interior stays sharp');
        }
        if (id === 'E259') {
          const farther = { ...desktopWitness,y:rect.bottom+102,bottom:rect.bottom+159 };
          assert.ok(changes(before,after,desktopWitness) > changes(before,after,farther)*1.35,
            'the visible mirrored image progressively fades away from the original');
        }
        await saveDocument();
        if (output) copyFileSync(join(project,name),join(output,'pptx-35-ui-' + id.toLowerCase() + '.pptx'));
        await shot('checklist-pptx-35-' + id.toLowerCase());
        if (id === 'E256') {
          await hit('object tools','[role=tab][aria-label="对象格式"]');
          await evaluate(`(() => {
            const click = HTMLAnchorElement.prototype.click, create = URL.createObjectURL;
            const assets = new Map();
            URL.createObjectURL = function(blob) { const url = create.call(this,blob); assets.set(url,blob); return url };
            window.restoreObjectExport = () => { HTMLAnchorElement.prototype.click = click; URL.createObjectURL = create };
            HTMLAnchorElement.prototype.click = function() {
              if (!this.download || !assets.has(this.href)) return click.call(this);
              window.pictureExport = assets.get(this.href).arrayBuffer().then(data => ({ name:this.download,bytes:Array.from(new Uint8Array(data)) }));
            };
          })()`);
          await action('导出选中对象图片');
          const exported = await until(() => evaluate('window.pictureExport'),'native object PNG export completes with the picture style');
          await evaluate('window.restoreObjectExport()');
          assert.equal(exported.name,'Sensor effect target.png');
          const bytes = Buffer.from(exported.bytes);
          const bitmap = await loadImage(bytes);
          const canvas = createCanvas(bitmap.width,bitmap.height);
          const context = canvas.getContext('2d');
          context.drawImage(bitmap,0,0);
          const pixels = context.getImageData(0,0,canvas.width,canvas.height).data;
          let shadowPixels = 0;
          for (let sample=0; sample<pixels.length; sample+=4) {
            if (pixels[sample]<55 && pixels[sample+1]<51 && pixels[sample+2]>76 && pixels[sample+3]>45) shadowPixels++;
          }
          assert.ok(shadowPixels>100,'the PNG retains the authored blue shadow');
          if (output) writeFileSync(join(output,'pptx-35-ui-e256-shadow-export.png'),bytes);
        }
        await reopenSavedOffice(name,paper);
        await readFirstSlide();
        await waitBitmaps(target,control);
        await until(() => evaluate('Boolean(' + ui(focused + ' ' + marker) + ')'), 'the saved ' + type + ' is visible after reopening');
        const reopened = (await model()).elements.find(item => item.id === target.id);
        assert.deepEqual(reopened.effects.find(item => item.type === type),effect);
        assert.deepEqual(reopened.effects.filter(item => item.type !== type),target.effects);
        assert.deepEqual(reopened.bounds,target.bounds);
        assert.equal(reopened.resourceId,control.resourceId);
        assert.deepEqual(await snapshotArea(focused),readRect);
        assert.deepEqual([readRect.width,readRect.height],[rect.width,rect.height], 'reader and editor use the same measured picture scale');
        await until(async () => changes(readBefore,await screenshotPixels(),witness(readRect)) > minimum,
          'visible pixels for ' + type + ' still change after a fresh open');
        await shot('checklist-pptx-35-' + id.toLowerCase() + '-reopened');
        await toggleMax(false);
        passed('PPTX-'+id);
      }
      await resize(1280,900);
    }
    // PPTX-PICTURE-SHAPE-EFFECTS-END

    // PDF-35-PAGE-TREE-BEGIN
    {
      const name = 'pdf-35-canal-survey-page-tree.pdf';
      const labels = ['FIELD CALIBRATION', 'CONTROL CHECK', 'FINAL HANDOFF'];
      const addedText = 'Canal handoff verified';
      const canvas = number => '.pdf-stage[data-page="' + number + '"] canvas.pdf-page';
      const pageInput = '.document-reading-controls .page-controls input[aria-label="页码"]';
      const title = 'Canal survey 35 - three independent physical pages';
      const author = 'Survey desk';
      const original = readFileSync(join(project, name));
      await resize(1420,980);
      await openOffice(name, canvas(1));
      const id = await activeDocument();
      const details = (await host.runtime.dispatch('document.preview', { id, page: 1 })).content;
      assert.equal(details.documentInfo.Title,title);
      assert.equal(details.documentInfo.Author,author);
      const textLayer = index => '.pdf-stage[data-page="' + index + '"] .pdf-text';
      const see = (index, caption) => until(() => evaluate(`${ui(textLayer(index))}?.textContent.includes(${JSON.stringify(caption)})`),
        'physical page ' + index + ' shows ' + caption);
      await see(1, labels[0]);
      for (const mode of ['连续查看','单页查看']) {
        await hit('set PDF viewing mode ' + mode, '.document-reading-controls button[aria-label="' + mode + '"]');
        await until(() => evaluate(`${ui('.document-reading-controls button[aria-label="' + mode + '"]')}?.getAttribute('aria-pressed') === 'true'`), mode);
        for (const [index, label] of labels.entries()) {
          await valueOf(pageInput, String(index+1));
          await see(index+1,label);
        }
      }
      await valueOf(pageInput, '1');
      await see(1, 'Blue layer must cover red where they overlap.');
      const pixels = () => evaluate(`(() => {
        const node = ${ui(canvas(1))};
        if (!node?.width || !node.height) return;
        const context = node.getContext('2d');
        return [58,108,198].map(y => [...context.getImageData(Math.round(102 / 230 * node.width), Math.round(y / 330 * node.height), 1, 1).data]);
      })()`);
      const match = (value, expected) => value.every((channel,index)=>Math.abs(channel-expected[index])<=3);
      const orderedPaint = () => until(async () => {
        const [red,overlap,blue]=await pixels() ?? [];
        return red && match(red,[217,56,38,255]) && match(blue,[46,97,171,255]) && match(overlap,blue);
      }, 'overlapping Contents are painted in the original order');
      await orderedPaint();
      await shot('checklist-pdf-35-page-tree-contents');
      await hit('edit the native PDF', 'button.document-mode[aria-label="编辑"]');
      await hit('open PDF editing tools', '[role=tab][aria-label="编辑"]');
      await hit('open authored PDF Info properties', '.document-ribbon button[aria-label="文档属性"]');
      const field = label => '.form-popover input[aria-label=' + JSON.stringify(label) + ']';
      await until(() => evaluate(`${ui(field('标题'))}?.value === ${JSON.stringify(title)} && ${ui(field('作者'))}?.value === ${JSON.stringify(author)}`),
        'authored Info title and author appear in the PDF properties form');
      await shot('checklist-pdf-35-info');
      await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
      await waitForForm();
      await hit('open native PDF text insertion', '.document-ribbon button[aria-label="添加文字"]');
      await until(() => evaluate('Boolean(' + ui(field('文字')) + ')'), 'PDF text insertion form');
      await valueOf(field('文字'), addedText);
      await valueOf(field('颜色'), '#000000');
      await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
      await waitForForm();
      await saveDocument();
      const saved = readFileSync(join(project, name));
      assert.ok(saved.length > original.length);
      assert.deepEqual(saved.subarray(0, original.length), original);
      if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pdf-35-ui-round-trip.pdf'), saved);
      await reopenSavedOffice(name, canvas(1));
      await see(1, labels[0]);
      await see(1, addedText);
      await orderedPaint();
      await shot('checklist-pdf-35-round-trip');
      for (const [index, label] of labels.slice(1).entries()) {
        await valueOf(pageInput, String(index + 2));
        await see(index + 2, label);
      }
      passed('PDF-P078','PDF-P079','PDF-P089','PDF-P090','PDF-P102');
      await toggleMax(false);
      for (const [file, message] of [
        ['comparison-35-pages-parent-cycle.pdf','cycle in Parent references at object 7 0'],
        ['comparison-35-pages-inner-count-mismatch.pdf','(1 declared, 2 found)'],
        ['comparison-35-pages-self-parent.pdf','cycle in Parent references at object 7 0'],
        ['comparison-35-pages-root-count-mismatch.pdf','(5 declared, 3 found)'],
      ]) {
        const path = join(project,file);
        const bytes = readFileSync(path);
        await hit('open damaged page tree sample ' + file, '.file-row[aria-label="' + file + '"]');
        await until(() => evaluate(`${ui('#notice')}?.textContent.includes(${JSON.stringify(message)})`), 'reader identifies ' + message);
        assert.deepEqual(readFileSync(path),bytes);
      }
      passed('PDF-P080','PDF-P081');
      await resize(1280,900);
    }
    // PDF-35-PAGE-TREE-END
  }

  if (checklist) {
    const { checkDocxRelayPageStories } = await import('./check-docx-page-stories-desktop.mjs');
    await checkDocxRelayPageStories({ openOffice, reopenSavedOffice, saveDocument, resize, evaluate, until, hit,
      click, mousePoint, valueOf, ui, call, passed, shot, project, savedChecklistSamples, toggleMax, host, activeDocument, tree });

    const { checkDocxNativePictures, checkDocxFloatingPictures } = await import('./check-docx-drawing-roundtrip-desktop.mjs');
    await checkDocxNativePictures(docxContext);

    await checkDocxFloatingPictures(docxContext);

    {
      const { checkDocxRevisionColors, checkDocxRevisionBatches } = await import('./check-docx-review-edits-desktop.mjs');
      await checkDocxRevisionColors(docxContext);
      await checkDocxRevisionBatches(docxContext);
    }

    {
      const { checkDocxCommentThreads } = await import('./check-docx-comment-threads-desktop.mjs');
      await checkDocxCommentThreads({ openOffice, reopenSavedOffice, saveDocument, activeDocument, host, evaluate,
        until, shot, passed, hit, toggleMax, resize, project, savedChecklistSamples, ui, waitForForm });
    }

    {
      const { checkDocxComparison } = await import('./check-docx-review-edits-desktop.mjs');
      await checkDocxComparison(docxContext);
    }

    // DOCX-29 reading sequence across body headings, fragmented table headers and native footnotes.
    {
      const name = 'docx-29-gate-signal-handoff-accessible-order.docx';
      const body = '.document-body[role="document"]';
      const pages = '.office-page[data-document-page]';
      const headerNames = ['Handoff field', 'Readout evidence', 'Release state', 'Shift log', 'Door indicator'];
      const tableLabel = 'Signal verification register';
      const references = ['footnote:7', 'footnote:18', 'footnote:41'];
      const reference = id => `[data-word-note-ref="${id}"]`;
      const backlink = id => `[data-word-note-back="${id}"]`;
      const axTree = async () => {
        const { root } = await call('DOM.getDocument', { depth: 0 });
        const { nodeId } = await call('DOM.querySelector', { nodeId: root.nodeId, selector: body });
        const { node } = await call('DOM.describeNode', { nodeId });
        const { nodes } = await call('Accessibility.getFullAXTree');
        const index = new Map(nodes.map(node => [node.nodeId, node]));
        const start = nodes.find(item => item.backendDOMNodeId === node.backendNodeId);
        assert.ok(start && !start.ignored, 'Word body is exposed in Chromium AX');
        const gather = node => node ? [
          ...(!node.ignored ? [{ name: node.name?.value, role: node.role?.value, description: node.description?.value }] : []),
          ...(node.childIds ?? []).flatMap(child => gather(index.get(child))),
        ] : [];
        return gather(start);
      };
      const press = async key => {
        const windowsVirtualKeyCode = key === 'Enter' ? 13 : 9;
        for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
      };
      const keyRoundTrip = async (id, para) => {
        const focus = field => evaluate(`document.activeElement.dataset.${field}`);
        await evaluate(`${ui(body)}.focus()`);
        await press('Tab');
        assert.equal(await focus('wordNoteRef'), id);
        await press('Enter');
        await until(async () => await focus('wordNoteBack') === id, 'Enter follows the footnote reference');
        await press('Enter');
        await until(async () => await focus('wordNoteRef') === id, 'Enter follows the backlink to its exact Word source');
        assert.equal(await evaluate('document.activeElement.closest("[data-paragraph]").dataset.paragraph'), para);
      };
      await resize(1536, 960);
      await openOffice(name, pages + '[data-document-page="2"]');
      await until(() => evaluate(`document.querySelectorAll('${body} th[scope="col"]').length >= 10`), 'paginated Word tables expose native headers');
      await call('Accessibility.enable');
      const spoken = await axTree();
      const ordered = spoken.filter(({ role, name }) => role === 'heading' || role === 'table' && name === tableLabel);
      assert.deepEqual(ordered.map(({ name, role }) => [name, role]), [
        ['1. Verification sequence', 'heading'], [tableLabel, 'table'], [tableLabel, 'table'], ['2. Final handoff', 'heading'],
      ]);
      assert.ok(ordered.filter(item => item.role === 'table').every(item => /two readout checks/u.test(item.description)));
      assert.deepEqual(spoken.filter(item => item.role === 'columnheader').map(item => item.name), [...headerNames, ...headerNames]);
      const spokenIds = spoken.filter(item => /^(脚注|返回脚注引用) [123]$/u.test(item.name ?? '')
        && ['link', 'doc-noteref', 'doc-backlink'].includes(item.role));
      assert.deepEqual(spokenIds.map(item => item.name), ['脚注 1', '返回脚注引用 1', '脚注 2', '脚注 3', '返回脚注引用 2', '返回脚注引用 3']);
      const data = await evaluate(`(() => {
        const source = ${ui(body)};
        const tables = Array.from(source.querySelectorAll('table[aria-label]'));
        const rows = tables.flatMap(table => Array.from(table.tBodies[0]?.rows || []));
        const late = rows.find(row => row.cells[0].textContent.includes('Door proving'));
        const ids = Array.from(source.querySelectorAll('[id]'), node => node.id);
        const headers = [...late.cells].map(cell => cell.headers.split(/\\s+/).map(id => {
          const header = document.getElementById(id);
          return header.closest('table') === late.closest('table') && header.textContent.trim();
        }));
        const notes = Array.from(source.querySelectorAll('a[data-word-note-ref]'), ref => {
          const entry = document.getElementById(ref.hash.slice(1));
          return [ref.dataset.wordNoteRef, ref.textContent, ref.getAttribute('role'), entry.getAttribute('role'),
            entry.querySelector('a').getAttribute('aria-label'), entry.querySelector('.word-note-content').children.length];
        });
        return { rows: rows.length, duplicate: ids.length !== new Set(ids).size,
          structure: tables.map(table => [table.tHead.rows.length, table.tHead.rows[0].cells[0].rowSpan, table.tHead.rows[0].cells[1].colSpan]),
          headers, notes };
      })()`);
      assert.deepEqual(data, { rows: 25, duplicate: false, structure: [[2, 2, 2], [2, 2, 2]],
        headers: [['Handoff field'], ['Readout evidence', 'Shift log'], ['Readout evidence', 'Door indicator'], ['Release state']],
        notes: references.map((id, index) => [id, String(index + 1), 'doc-noteref', 'doc-footnote', '返回脚注引用 ' + (index + 1), index === 0 ? 2 : 1]),
      });
      await keyRoundTrip('footnote:7', 'word:para:29A00003');
      await hit('switch the accessible Word reader to single-page mode', '.page-mode-controls button:nth-child(2)');
      await valueOf('.page-controls input[type="number"]', '2');
      await until(() => evaluate(`!${ui(pages + '[data-document-page="2"]')}.hidden && ${ui(pages + '[data-document-page="1"]')}.hidden`),
        'page two is the only active page');
      const secondPage = await axTree();
      assert.equal(secondPage.filter(item => item.role === 'table' && item.name === tableLabel).length, 1);
      assert.deepEqual(secondPage.filter(item => item.role === 'columnheader').map(item => item.name), headerNames);
      assert.ok(await evaluate(`!${ui(reference('footnote:18'))}.closest('.office-page').hidden && !${ui(backlink('footnote:18'))}.closest('.office-page').hidden`));
      await keyRoundTrip('footnote:18', 'word:para:29A000BA');
      await shot('checklist-docx-29-reading-order');
      await call('Accessibility.disable');
      passed('DOCX-R065');
      await toggleMax(false);
      await resize(1280, 900);
    }

    // DOCX-30 print ranges, native review options and reader pagination.
    {
      const name = 'docx-30-actuator-release-print-layout.docx';
      const preview = '.word-print-preview';
      const papers = preview + ' .word-print-paper';
      const ready = () => evaluate(`Boolean(${ui(preview + ' [data-word-print]')}) && !${ui(preview + ' [data-word-print]')}.disabled`);
      const pageOutline = selector => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(selector)}), page => {
        const content = page.classList.contains('office-page') ? page : page.querySelector('.office-page');
        return {
          source: Number(page.dataset.documentPage ?? page.dataset.wordPrintPage),
          label: page.dataset.pageLabel ?? page.dataset.wordPrintLabel,
          dimensions: [parseFloat(content.style.inlineSize) * .75, parseFloat(content.style.minBlockSize) * .75],
          pageField: content.querySelector('[data-word-page-field="PAGE"]')?.textContent,
          rows: Array.from(content.querySelectorAll('tr'), row => row.cells[0].textContent.trim()),
          body: content.querySelector('.word-section-flow')?.textContent.replace(/\\s+/gu, ' ').trim(),
        };
      })`);
      const waitPapers = (expected, label) => until(async () => await ready() && JSON.stringify(
        await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(papers)}), page => Number(page.dataset.wordPrintPage))`))
        === JSON.stringify(expected), label);
      const checkOption = key => click(`${preview} [data-word-print-option="${key}"]`);
      await resize(1536, 960);
      await openOffice(name, '.office-page[data-document-page="5"]');
      const reading = await pageOutline('.document-body .office-page[data-document-page]');
      assert.deepEqual(reading.map(page => [page.label, page.pageField]), ['iii', 'iv', '21', '22', '105'].map(label => [label, label]));
      assert.deepEqual(reading.map(page => page.dimensions.map(n => Math.round(n))),
        [[612, 792], [612, 792], [842, 595], [842, 595], [612, 792]]);
      assert.ok(reading[0].rows.some(row => row.startsWith('TR-01')) && reading[1].rows.some(row => row.startsWith('TR-24')) && reading[0].rows[0] === reading[1].rows[0]);
      await valueOf('.page-controls input[type="number"]', '4');
      await hit('open Word print preview from the reading toolbar', '.document-reading-controls [aria-label="打印预览"]');
      await waitPapers([1, 2, 3, 4, 5], 'Word print preview is ready');
      assert.deepEqual(await pageOutline(papers), reading, 'same review settings reuse rendered reader pagination');
      assert.ok(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(papers)})).every(page => getComputedStyle(page).backgroundColor === 'rgb(255, 255, 255)')`));
      const tableFill = () => evaluate(`getComputedStyle(${ui(papers + ' tbody td[style*="background"]')}).backgroundColor`);
      const fill = await tableFill();
      assert.notEqual(fill, 'rgba(0, 0, 0, 0)');
      await checkOption('background');
      await until(() => evaluate(`getComputedStyle(${ui(papers)}).backgroundColor === 'rgb(237, 244, 246)'`), 'document background appears in preview');
      assert.equal(await tableFill(), fill, 'table cell fill survives either background preference');
      assert.deepEqual(await pageOutline(papers), reading, 'background changes preserve reader pagination');
      await valueOf(preview + ' [data-word-print-scope]', 'current');
      await waitPapers([4], 'current physical page 4');
      assert.equal((await pageOutline(papers))[0].label, '22');
      await valueOf(preview + ' [data-word-print-scope]', 'range');
      for (const invalid of ['', '0', '6', '4-2', '2,,4', 'iv']) {
        await evaluate(`(() => {
          const input = ${ui(preview + ' [data-word-print-range]')};
          input.value = ${JSON.stringify(invalid)};
          input.dispatchEvent(new Event('input'));
        })()`);
        await until(() => evaluate(`Boolean(${ui(preview + ' [data-word-print-range][aria-invalid]')})`), 'invalid physical range is rejected');
        assert.equal(await ready(), false);
      }
      await evaluate(`(() => {
        const input = ${ui(preview + ' [data-word-print-range]')};
        input.value = '5,2,4-5,2';
        input.dispatchEvent(new Event('input'));
      })()`);
      await waitPapers([2, 4, 5], 'selected range is deduplicated in physical order');
      assert.deepEqual(await pageOutline(papers), [reading[1], reading[3], reading[4]]);
      const allText = () => evaluate(`${ui(preview + ' .word-print-sheets')}.textContent.replace(/\\s+/gu, ' ')`);
      assert.match(await allText(), /14:20.*14:35.*OBSERVATION COPY.*RELEASE COPY/u);
      assert.doesNotMatch(await allText(), /BRAVO PROOF|BRIEFING NOTE|PANEL ALPHA/u);
      await checkOption('revisions');
      await until(async () => /^((?!14:20|OBSERVATION COPY).)*14:35.*RELEASE COPY/u.test(await allText()), 'final print projection is independent');
      assert.deepEqual((await pageOutline(papers)).map(page => page.label), ['iv', '22', '105']);
      await checkOption('comments');
      await until(async () => /BRAVO PROOF/u.test(await allText()), 'selected page receives its comment');
      assert.doesNotMatch(await allText(), /14:20|OBSERVATION COPY|BRIEFING NOTE/u);
      assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(preview + ' [data-word-print-comment]')}), note =>
        [note.closest('[data-word-print-page]').dataset.wordPrintPage, note.dataset.wordPrintComment])`), [['4', '12']]);
      await checkOption('revisions');
      await until(async () => /14:20.*14:35.*OBSERVATION COPY.*RELEASE COPY.*BRAVO PROOF/u.test(await allText()), 'revisions and comments can print together');
      assert.ok(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(papers + ' [data-word-revision]')})).some(node => getComputedStyle(node).textDecorationLine === 'line-through')`));
      await shot('checklist-docx-30-print-layout');
      assert.equal(await evaluate('typeof window.mokrew.wordPrint'), 'function');
      const html = await evaluate(ui(preview + ' .word-print-sheets') + '.innerHTML');
      assert.deepEqual([...html.matchAll(/data-word-print-label="([^"]+)"/gu)].map(match => match[1]), ['iv', '22', '105']);
      assert.match(html, /BRAVO PROOF/u);
      assert.doesNotMatch(html, /BRIEFING NOTE|PANEL ALPHA/u);
      const capturePdf = async (filename, expectedLabels) => {
        await evaluate(`(() => {
          window.__wordPrintPdf = undefined;
          const create = URL.createObjectURL;
          const click = HTMLAnchorElement.prototype.click;
          const download = new Map();
          URL.createObjectURL = function(blob) {
            const url = create.call(this, blob);
            if (blob.type === 'application/pdf') download.set(url, blob);
            return url;
          };
          HTMLAnchorElement.prototype.click = function() {
            const blob = download.get(this.href);
            if (!blob || !this.download.endsWith('.pdf')) return click.call(this);
            URL.createObjectURL = create;
            HTMLAnchorElement.prototype.click = click;
            const data = new FileReader();
            data.addEventListener('load', () => {
              window.__wordPrintPdf = { name: this.download, data: data.result.split(',')[1] };
            });
            data.readAsDataURL(blob);
          };
        })()`);
        await click(preview + ' [data-word-print-export-pdf]');
        await until(() => evaluate('Boolean(window.__wordPrintPdf)'), 'native Word PDF reached the Save as PDF download');
        const result = await evaluate('window.__wordPrintPdf');
        assert.equal(result.name, name.replace(/\.docx$/u, '.pdf'));
        const bytes = Buffer.from(result.data, 'base64');
        assert.ok(bytes.subarray(0, 5).equals(Buffer.from('%PDF-')));
        const { parsePdfDocumentModel } = await import(pathToFileURL(join(tree,
          'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentModel.js')).href);
        const { extractPdfPageLabels } = await import(pathToFileURL(join(tree,
          'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfPageLabelStructure.js')).href);
        const pdf = parsePdfDocumentModel(bytes);
        assert.deepEqual(extractPdfPageLabels(pdf).pageLabels.map(page => page.label), expectedLabels);
        assert.deepEqual(pdf.getPages().map(({ mediaBox }) => {
          const [left, bottom, right, top] = mediaBox;
          return [right - left, top - bottom].map(n => Math.round(n));
        }), expectedLabels.map(label => label === '21' || label === '22' ? [842, 595] : [612, 792]));
        if (filename) writeFileSync(filename, bytes);
      };
      await capturePdf(process.env.MOKREW_WORD_RANGE_PDF, ['iv', '22', '105']);
      await checkOption('background');
      await checkOption('comments');
      await checkOption('revisions');
      await until(async () => await ready() && /14:35.*RELEASE COPY/u.test(await allText())
        && !/14:20|OBSERVATION COPY|BRAVO PROOF/u.test(await allText()), 'print export can use a clean paper projection');
      await capturePdf(process.env.MOKREW_WORD_RANGE_NO_BACKGROUND_PDF, ['iv', '22', '105']);
      passed('DOCX-R071');
      await click(preview + ' [aria-label="关闭"]');
      assert.deepEqual(await pageOutline('.document-body .office-page[data-document-page]'), reading, 'printing leaves the native review and reader untouched');
      passed('DOCX-R066', 'DOCX-R067', 'DOCX-R068', 'DOCX-R070');
      await toggleMax(false);
      await resize(1280, 900);
    }

    const { checkDocxEmbeddedFlow } = await import('./check-docx-layout-desktop.mjs');
    await checkDocxEmbeddedFlow(docxContext);


    {
      const { checkDocxImposition, checkDocxPageAssets } = await import('./check-docx-paper-assets-desktop.mjs');
      await checkDocxImposition(docxContext);
      await checkDocxPageAssets(docxContext);
    }

    const { checkDocxMath } = await import('./check-docx-math-desktop.mjs');
    await checkDocxMath(docxContext);


    const { checkDocxCharacterFormat } = await import('./check-docx-layout-desktop.mjs');
    await checkDocxCharacterFormat(docxContext);

    const { checkDocxTableLayout, checkDocxSparseTable, checkDocxRepeatedHeaders } = await import('./check-docx-table-roundtrip-desktop.mjs');
    await checkDocxTableLayout(docxContext);

    await checkDocxSparseTable(docxContext);

    {
      const { checkDocxNumbering } = await import('./check-docx-numbering-desktop.mjs');
      await checkDocxNumbering({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, click, ui,
        shot, passed, toggleMax, project, savedChecklistSamples, waitForForm });
    }

    {
      const { checkDocxNamedStyles } = await import('./check-docx-named-styles-desktop.mjs');
      await checkDocxNamedStyles({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, click, ui,
        shot, passed, valueOf, toggleMax, resize, project, savedChecklistSamples, host, activeDocument, waitForForm });
    }

    const { checkDocxParagraphSurfaces } = await import('./check-docx-layout-desktop.mjs');
    await checkDocxParagraphSurfaces(docxContext);

    const { checkDocxParagraphPagination } = await import('./check-docx-layout-desktop.mjs');
    await checkDocxParagraphPagination(docxContext);


    await openOffice('docx-02-mixed-sections.docx', '.office-page');
    const wordPage = await evaluate(ui('.office-page[data-section="word:section:0"]') + '.dataset.documentPage');
    await valueOf('.document-reading-controls input[type=number]', wordPage);
    await click('button.document-mode[aria-label="编辑"]');
    await hit('Word layout ribbon', '[role=tab][aria-label="布局"]');
    await hit('native section page numbering control', 'button[aria-label="设置本节页码"]');
    await evaluate(`(() => { const input = ${ui('.form-popover input[type=number]')}; input.value = '17'; input.form.requestSubmit() })()`);
    const wordLabel = '.office-page[data-section="word:section:0"] [data-word-page-field="PAGE"]';
    await until(() => evaluate(ui(wordLabel) + '?.textContent === "17"'), 'Word PAGE field uses the section restart value');
    await saveDocument();
    const nativeWord = unzipSync(readFileSync(join(project, 'docx-02-mixed-sections.docx')));
    assert.match(Buffer.from(nativeWord['word/document.xml']).toString(), /<w:pgNumType w:start="17"\s*\/>/u);
    await click('button.document-mode[aria-label="只读"]');
    await until(() => evaluate(ui(wordLabel) + '?.textContent === "17"'), 'reading mode honors the saved Word page number');
    passed('DOCX-R044', 'DOCX-E142');
    await toggleMax(false);

    const { checkDocxSectionPaper } = await import('./check-docx-layout-desktop.mjs');
    await checkDocxSectionPaper(docxContext);

    const wordSections = 'docx-10-section-columns-and-breaks.docx';
    await openOffice(wordSections, '.word-section-flow[data-columns="2"]');
    const wordSheet = page => '.office-page[data-document-page="' + page + '"]';
    const columnBand = '.word-section-flow[data-word-section="word:section:1"]';
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("[data-blank-section-page]"), node => Number(node.dataset.documentPage))'), [2, 5]);
    assert.match(await evaluate(ui(wordSheet(3)) + '.textContent'), /Odd page · field record/u);
    assert.match(await evaluate(ui(wordSheet(6)) + '.textContent'), /Even page · archive/u);
    passed('DOCX-R039');
    assert.ok(await evaluate(`(() => {
      const band = ${ui(wordSheet(1) + ' ' + columnBand)};
      const intro = [...band.parentElement.querySelectorAll(':scope > p')].find(p => p.textContent.startsWith('Intro remains above'));
      return intro.getBoundingClientRect().bottom <= band.getBoundingClientRect().top;
    })()`));
    passed('DOCX-R040');
    assert.ok(await evaluate(`(() => {
      const band = ${ui(columnBand)};
      const [left, right] = band.children;
      const a = left.getBoundingClientRect(); const b = right.getBoundingClientRect();
      const zoom = Number(band.closest('.office-page').style.zoom || 1);
      return left.textContent.includes('Column A') && right.textContent.includes('Column B')
        && Math.abs(a.width / zoom - 190 * 4 / 3) < 0.2 && Math.abs(b.width / zoom - 260 * 4 / 3) < 0.2
        && Math.abs((b.left - a.right) / zoom - 34 * 4 / 3) < 0.2;
    })()`));
    passed('DOCX-R041');
    assert.deepEqual(await evaluate(`[1, 3, 4].map(page => document.querySelector('.office-page[data-document-page="' + page + '"] > header').textContent)`),
      ['FIELD NOTES · FIRST PAGE','FIELD NOTES · ODD PAGE','FIELD NOTES · EVEN PAGE']);
    assert.deepEqual(await evaluate(`[1, 3, 4].map(page => document.querySelector('.office-page[data-document-page="' + page + '"] > footer').textContent)`),
      ['Technical record · cover','Technical record','Technical record · even']);
    passed('DOCX-R042','DOCX-R043');
    await shot('checklist-docx-section-columns');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('Word layout tab with editable sections', '[role=tab][aria-label="布局"]');
    const sectionDoc = await activeDocument();
    const wordSnapshot = async () => (await host.runtime.dispatch('document.preview', { id: sectionDoc })).content.word;
    const caretIn = async (needle, offset) => evaluate(`(async () => {
      const paragraph = [...document.querySelectorAll('.office-page p[data-paragraph]')].find(p => p.textContent === ${JSON.stringify(needle)});
      if (!paragraph) throw new Error('Missing body paragraph ' + ${JSON.stringify(needle)});
      const text = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
      let offset = ${offset}, node;
      while (node = text.nextNode()) { if (offset <= node.length) break; offset -= node.length }
      const range = document.createRange();
      range.setStart(node, offset); range.collapse(true);
      getSelection().removeAllRanges(); getSelection().addRange(range);
      paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
      await new Promise(resolve => requestAnimationFrame(resolve));
    })()`);
    const undoWord = async () => {
      await hit('undo the current Word operation', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await until(() => evaluate('Boolean(' + ui('.office-quick-actions button[aria-label="重做"]:not(:disabled)') + ')'), 'undo reloads the Word editor');
    };
    for (const [commandLabel, tab, type, repeats, check] of [
      ['分页符','插入','page',1,'DOCX-E116'], ['空白页','插入','page',2,'DOCX-E117'], ['分栏符','布局','column',1,'DOCX-E118'],
    ]) {
      await hit('open the Word break command tab', '[role=tab][aria-label="' + tab + '"]');
      await caretIn('Column A · calibration checks', 8);
      await hit('insert ' + commandLabel + ' at the caret', 'button[aria-label="' + commandLabel + '"]:not(:disabled)');
      const expected = 'Column A' + '\n'.repeat(repeats) + ' · calibration checks';
      await until(async () => (await wordSnapshot()).blocks.some(block => block.text === expected && block.runs.filter(run => run.break?.kind === type).length === repeats),
        'the native Word break is written at the caret');
      await until(() => evaluate('!' + ui('.office-page p[data-paragraph].office-active-object') + ' || !' + ui('.office-page p[data-paragraph].office-active-object') + '?.textContent?.includes("Column A · calibration checks")'),
        'the split paragraph is painted');
      await undoWord();
      await until(async () => (await wordSnapshot()).blocks.some(block => block.text === 'Column A · calibration checks'), 'the original text is restored');
      passed(check);
    }
    await hit('Word section break tab', '[role=tab][aria-label="布局"]');
    for (const [label, type, check] of [['连续','continuous','DOCX-E119'], ['下一页','nextPage','DOCX-E120'],
      ['奇数页','oddPage','DOCX-E121'], ['偶数页','evenPage','DOCX-E122']]) {
      await caretIn('Section boundary anchor', 23);
      await hit('open section break selector', 'button[aria-label="分节符"]');
      await hit('insert ' + type + ' section', '[role=menuitem][aria-label="' + label + '"]');
      await until(async () => {
        const sections = (await wordSnapshot()).sections;
        return sections.length === 6 && sections[1].pageLayout.sectionStart === type;
      }, 'the inserted section starts with ' + type);
      await until(() => evaluate('Boolean(' + ui('.office-quick-actions button[aria-label="重做"]:disabled') + ')'), 'the fresh section is visible');
      await undoWord();
      await until(async () => (await wordSnapshot()).sections.length === 5, 'undo restores the original section ranges');
      passed(check);
    }
    await caretIn('Column A · calibration checks', 8);
    const columnsForm = async (count, spacing) => {
      await hit('open section-specific column layout', 'button[aria-label="分栏"]');
      await evaluate(`(() => {
        const form = ${ui('.form-popover form')};
        form.querySelector('[aria-label="栏数"]').value = ${JSON.stringify(String(count))};
        form.querySelector('[aria-label="间距（pt）"]').value = ${JSON.stringify(String(spacing))};
        form.requestSubmit();
      })()`);
      await waitForForm();
    };
    await columnsForm(2, 50);
    await until(() => evaluate(`Math.abs(parseFloat(${ui(columnBand + ' .word-column')}.style.marginInlineEnd) - 50 * 4 / 3) < 0.2`),
      'the changed gap appears in the selected continuous section');
    assert.equal((await wordSnapshot()).sections[1].pageLayout.columns.items[0].spacing, 50);
    passed('DOCX-E128');
    await columnsForm(3, 26);
    await until(() => evaluate(ui(columnBand) + '?.dataset.columns === "3"'), 'changed column count appears on the same physical page');
    assert.deepEqual((await wordSnapshot()).sections.slice(0, 3).map(section => section.pageLayout.columns.count), [1, 3, 1]);
    passed('DOCX-E129');
    await caretIn('Section boundary anchor', 23);
    await hit('inspect the layout before removing a section break', 'button[aria-label="删除分节符"]:not(:disabled)');
    await until(() => evaluate('Boolean(' + ui('[role=menuitem][aria-label="合并后的纸张 · 612 × 792 pt · 3 栏"]:disabled') + ')'), 'the merge previews the retained paper and column layout');
    await hit('merge the sections using the described layout', '[role=menuitem][aria-label="合并并保留后节版式"]');
    await until(async () => (await wordSnapshot()).sections.length === 4, 'two native section ranges merge');
    assert.equal((await wordSnapshot()).sections[0].pageLayout.columns.count, 3);
    await saveDocument();
    passed('DOCX-E123');
    await readable('layout edits round-trip into the Word reader');
    await toggleMax(false);

    const { checkDocxExplicitBreaks } = await import('./check-docx-layout-desktop.mjs');
    await checkDocxExplicitBreaks(docxContext);

    await checkDocxRepeatedHeaders(docxContext);
    await openOffice('docx-07-fields-drawing-math.docx', '.word-note-marker');
    assert.ok(await evaluate(`(() => {
      const marker = ${ui('.word-note-marker')};
      const story = ${ui('.word-page-notes')};
      const body = marker.closest('.office-page');
      return body === story.closest('.office-page') && marker.textContent === '1'
        && story.textContent.includes('Fixture note 01 records the source calibration window.')
        && marker.getBoundingClientRect().bottom < story.getBoundingClientRect().top;
    })()`));
    assert.ok(await evaluate(`(() => {
      const fraction = ${ui('math mfrac')};
      const [top, bottom] = fraction.children;
      return top.textContent === 'x+y' && bottom.textContent === '2'
        && top.getBoundingClientRect().top < bottom.getBoundingClientRect().top;
    })()`), 'Word math renders a stacked fraction from native operands');
    await click('.word-note-marker');
    assert.equal(await evaluate('document.activeElement.dataset.wordNoteBack'), 'footnote:1');
    await click('[data-word-note-back="footnote:1"]');
    assert.equal(await evaluate('document.activeElement.dataset.wordNoteRef'), 'footnote:1');
    passed('DOCX-R017');
    await evaluate(ui('.word-note-marker') + '.closest("p").scrollIntoView({ block: "center" })');
    await resize(760, 900);
    await until(() => evaluate(`(() => {
      if (innerWidth !== 760) return false;
      const marker = ${ui('.word-note-marker')};
      const paper = marker.closest('.office-page');
      const paragraph = marker.closest('p').getBoundingClientRect();
      const viewport = ${ui('.document-body')}.getBoundingClientRect();
      return Number(paper.style.zoom) < 1 && paragraph.top >= viewport.top && paragraph.bottom <= viewport.bottom;
    })()`), 'the same Word paragraph stays in view when its dock gets narrower');
    passed('DOCX-R013');
    await resize(1280, 900);
    await until(() => evaluate('innerWidth === 1280'), 'restore the wide Word editor');
    await shot('checklist-docx-footnote');
    await click('.document-reading-controls button[aria-label="文档导航"]');
    const heading = '.office-nav:not([hidden]) [data-word-heading="word:para:E0000008"]';
    await hit('document outline displays the source heading', heading);
    await until(() => evaluate(`(() => {
      const paragraph = ${ui('.office-page [data-paragraph="word:para:E0000008"]')};
      const area = ${ui('.document-body')}.getBoundingClientRect();
      const target = paragraph.getBoundingClientRect();
      return paragraph.textContent.trim() === '公式与数据来源' && target.top >= area.top && target.bottom <= area.bottom;
    })()`), 'heading navigation scrolls to its own paragraph');
    passed('DOCX-R014');
    await hit('native named bookmark appears in the document navigation', '.office-nav [data-word-bookmark="QAChart"]');
    assert.equal(await evaluate('getSelection().toString()'), '校准趋势图');
    passed('DOCX-R018');
    await click('.document-reading-controls button[aria-label="文档导航"]');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('Word insert ribbon', '[role=tab][aria-label="插入"]');
    await evaluate(`(async () => {
      const heading = ${ui('.office-page [data-paragraph="word:para:E0000000"]')};
      const node = document.createTreeWalker(heading, NodeFilter.SHOW_TEXT).nextNode();
      const range = document.createRange();
      range.setStart(node, 3); range.collapse(true);
      getSelection().removeAllRanges(); getSelection().addRange(range);
      heading.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
      await new Promise(resolve => requestAnimationFrame(resolve));
    })()`);
    await hit('Word bookmark at caret', 'button[aria-label="书签"]:not(:disabled)');
    await evaluate(`(() => { const input = ${ui('.form-popover input[aria-label="书签名"]')}; input.value = 'DesktopCaret'; input.form.requestSubmit(); })()`);
    const caretDoc = await activeDocument();
    const newBookmark = await until(async () => {
      const { content } = await host.runtime.dispatch('document.preview', { id: caretDoc });
      return content.word.bookmarks.find(item => item.name === 'DesktopCaret');
    }, 'collapsed caret is recorded as the native bookmark location');
    assert.deepEqual([newBookmark.startParagraphId, newBookmark.startOffset, newBookmark.endOffset], ['word:para:E0000000', 3, 3]);
    await saveDocument();
    assert.match(Buffer.from(unzipSync(readFileSync(join(project, 'docx-07-fields-drawing-math.docx')))['word/document.xml']).toString(),
      /字段与<\/w:t><\/w:r><w:bookmarkStart w:id="(\d+)" w:name="DesktopCaret"\s*\/><w:bookmarkEnd w:id="\1"\s*\/>/u);
    passed('DOCX-E200');
    await hit('Word references ribbon', '[role=tab][aria-label="引用"]');
    const noteDoc = await activeDocument();
    for (const [label, type, id] of [['脚注', 'footnote', 'DOCX-E205'], ['尾注', 'endnote', 'DOCX-E206']]) {
      await hit('Word native note form ' + type, 'button[aria-label="' + label + '"]:not(:disabled)');
      const marker = 'Desktop QA ' + type;
      await evaluate(`(() => {
        const field = ${ui('.form-popover textarea')};
        field.value = ${JSON.stringify(marker)}; field.form.requestSubmit();
      })()`);
      await until(async () => {
        const { content } = await host.runtime.dispatch('document.preview', { id: noteDoc });
        return content.word[type + 's'].some(note => note.text === marker);
      }, 'native Word note was added to the document');
      await until(() => evaluate(ui('.document-body') + '.textContent.includes(' + JSON.stringify(marker) + ')'), 'note appears on the paper');
      passed(id);
    }
    const noteLabels = await evaluate(`Array.from(document.querySelectorAll('.word-note-marker[data-word-note-ref^="footnote:"]'), marker => marker.textContent)`);
    assert.deepEqual(noteLabels, ['1', '2']);
    passed('DOCX-V016');
    await saveDocument();
    await click('button.document-mode[aria-label="只读"]');
    await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'return Word to read mode');
    await toggleMax(false);
    const tocLink = 'a[data-word-bookmark-ref="_Toc359077852"]';
    await openOffice('sample1-note-special-stories-e2e.docx', '.office-page ' + tocLink);
    const tocDoc = await activeDocument();
    const { content: toc } = await host.runtime.dispatch('document.preview', { id: tocDoc });
    const tocTarget = toc.word.bookmarks.find(item => item.name === '_Toc359077852');
    assert.ok(tocTarget);
    await click(tocLink);
    await until(() => evaluate(`(() => {
      const heading = ${ui('.office-page [data-paragraph="' + tocTarget.startParagraphId + '"]')};
      if (!heading || heading.textContent.trim() !== 'Text Formatting') return false;
      const row = heading.getBoundingClientRect();
      const area = ${ui('.document-body')}.getBoundingClientRect();
      return row.top >= area.top && row.bottom <= area.bottom;
    })()`), 'the native table-of-contents link jumps to the matching heading');
    passed('DOCX-R016');
    await toggleMax(false);

    await openOffice('docx-12-footnotes-across-pages.docx', '.word-page-notes');
    await until(() => evaluate(ui('.office-page') + '?.style.zoom === "1"'), 'the footnote document fits the expanded editor');
    const footnoteLayout = await evaluate(`(() => {
      const papers = Array.from(document.querySelectorAll('.document-pages .office-page'));
      const continuation = Array.from(document.querySelectorAll('[data-word-footnote-continuation]'));
      const short = document.querySelector('[data-word-note-back="footnote:1"]');
      const long = document.querySelector('[data-word-note-back="footnote:2"]');
      const number = node => Number(node.closest('.office-page').dataset.documentPage);
      const notes = [long.closest('.word-note-entry'), ...continuation].map(entry => entry.querySelector('.word-note-content').textContent).join('');
      const zoom = node => Number(node.closest('.office-page').style.zoom) || 1;
      return { sizes: papers.map(paper => paper.getBoundingClientRect().height / zoom(paper)),
        shortOnReference: number(short) === number(document.querySelector('[data-word-note-ref="footnote:1"]')),
        longOnReference: number(long) === number(document.querySelector('[data-word-note-ref="footnote:2"]')),
        continuation: continuation.map(entry => {
          const rule = entry.parentElement.querySelector('[data-word-note-separator="continuation-separator"]');
          const line = rule?.querySelector('.word-note-rule');
          return { page: number(entry), label: rule?.textContent,
            width: line?.getBoundingClientRect().width / zoom(entry), height: line?.getBoundingClientRect().height / zoom(entry) };
        }),
        oneBacklink: document.querySelectorAll('[data-word-note-back="footnote:2"]').length === 1,
        overlaps: papers.flatMap(paper => {
          const region = paper.querySelector('.word-page-notes');
          if (!region) return [];
          const notes = region.getBoundingClientRect();
          const header = paper.querySelector('header.word-page-story')?.getBoundingClientRect();
          const footer = paper.querySelector('footer.word-page-story')?.getBoundingClientRect();
          const outside = Array.from(paper.children).filter(node => !node.matches('.word-page-story, .word-page-notes'))
            .map(node => node.getBoundingClientRect().bottom - notes.top);
          const overlap = { page: number(paper), header: header ? header.bottom - notes.top : 0,
            footer: footer ? notes.bottom - footer.top : 0, body: Math.max(0, ...outside) };
          return Math.max(overlap.header, overlap.footer, overlap.body) > 1 ? [overlap] : [];
        }),
        complete: notes.includes('START-OF-LONG-NOTE.') && notes.includes('END-OF-LONG-PARAGRAPH.')
          && notes.includes('Continuation paragraph 5.') && notes.includes('END-OF-LONG-NOTE.'),
        labels: Array.from(notes.matchAll(/calibration-(\\d{3})/gu), match => Number(match[1])),
        mainEnd: papers.some(page => page.textContent.includes('END-OF-MAIN-STORY.')),
      };
    })()`);
    assert.ok(footnoteLayout.sizes.length > 5 && footnoteLayout.sizes.every(height => Math.abs(height - 672) < 1), JSON.stringify(footnoteLayout.sizes));
    assert.ok(footnoteLayout.shortOnReference && footnoteLayout.longOnReference && footnoteLayout.oneBacklink, JSON.stringify(footnoteLayout));
    assert.deepEqual(footnoteLayout.overlaps, []);
    assert.ok(footnoteLayout.mainEnd);
    passed('DOCX-R045');
    assert.ok(footnoteLayout.continuation.length > 2);
    assert.ok(footnoteLayout.continuation.every(({ width, height, label }) => width > 400 && height >= 1 && label === 'Calibration footnote continued'));
    assert.ok(footnoteLayout.continuation.every(({ page }, index) => !index || page === footnoteLayout.continuation[index - 1].page + 1));
    passed('DOCX-R046');
    assert.ok(footnoteLayout.complete);
    assert.deepEqual(footnoteLayout.labels, Array.from({ length: 108 }, (_, index) => index + 1));
    passed('DOCX-V109');
    await evaluate(ui('[data-word-note-separator="continuation-separator"]') + '.scrollIntoView({block:"center"})');
    await shot('checklist-docx-footnote-continuation');
    await toggleMax(false);

    {
      await openOffice('docx-13-facing-zoom-and-labels.docx', '.office-page[data-document-page="4"]');
      const wordPager = '.document-reading-controls .page-controls input[type=number]';
      const wordZoomTools = '.word-zoom-controls';
      const wordZoom = wordZoomTools + ' input[data-zoom]';
      const papers = '.document-pages[data-word-pages]';
      const wordPaper = page => papers + ' [data-document-page="' + page + '"]';
      const paperZoom = () => evaluate(ui(wordPaper(1)) + '?.style.zoom');
      const paperGeometry = () => evaluate(`(() => {
        const area = ${ui('.document-body')};
        const style = getComputedStyle(area);
        const bounds = Array.from(document.querySelectorAll(${JSON.stringify(papers + ' > .office-page')}), page => {
          const r = page.getBoundingClientRect();
          return [r.width, r.height];
        });
      const sections = Array.from(document.querySelectorAll(${JSON.stringify(papers + ' > .office-page')}), page => page.dataset.section);
      return { bounds, sections, width: area.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight),
          height: area.clientHeight - parseFloat(style.paddingTop) - parseFloat(style.paddingBottom) };
      })()`);
      await hit('use the actual physical size of the mixed Word pages', wordZoomTools + ' button[aria-label="原始大小"]');
      await until(async () => await paperZoom() === '1', 'Word 100 percent canvas');
      const raw = await paperGeometry();
      const paperSizes = { 'word:section:0': [624, 912], 'word:section:1': [979.2, 652.8], 'word:section:2': [691.2, 960] };
      assert.equal(raw.bounds.length, 4, 'section logs fit on the same four pages as the independent Writer rendering');
      assert.deepEqual([...new Set(raw.sections)], Object.keys(paperSizes));
      assert.ok(raw.bounds.every((paper, index) => paper.every((dimension, axis) => Math.abs(dimension - paperSizes[raw.sections[index]][axis]) < 1)));
      passed('DOCX-R005', 'DOCX-R010');
      const landscape = raw.sections.indexOf('word:section:1');
      await valueOf(wordPager, String(landscape + 1));
      await until(() => evaluate(ui('.word-page-label:not([hidden])') + '?.textContent === "xix"'), 'the landscape section shows its original Roman label');
      passed('DOCX-R007');
      await click(wordZoomTools + ' button[aria-label="适应宽度"]');
      let sized = await paperGeometry();
      assert.ok(Math.abs(sized.bounds[landscape][0] - sized.width) < 1.5, JSON.stringify(sized));
      passed('DOCX-R008');
      await click(wordZoomTools + ' button[aria-label="适应整页"]');
      sized = await paperGeometry();
      assert.ok(sized.bounds.every(([width, height]) => width < sized.width + 1.5 && height < sized.height + 1.5));
      assert.ok(Math.abs(sized.bounds.at(-1)[1] - sized.height) < 1.5 || Math.abs(sized.bounds[landscape][0] - sized.width) < 1.5);
      passed('DOCX-R009');
      await valueOf(wordZoom, '163%');
      assert.equal(await paperZoom(), '1.63');
      passed('DOCX-R011');
      const checkpoint = '(Array.from(document.querySelectorAll(".office-page p")).find(node => node.textContent.startsWith("V-LOG-15")))';
      const checkpointPage = await evaluate(checkpoint + '.closest(".office-page").dataset.documentPage');
      await valueOf(wordPager, checkpointPage);
      await evaluate(`(() => {
        const area = ${ui('.document-body')};
        area.scrollTop += ${checkpoint}.getBoundingClientRect().top - area.getBoundingClientRect().top - 80;
      })()`);
      await until(() => evaluate(ui(wordPager) + '.value === ' + JSON.stringify(checkpointPage)), 'the anchor page is selected before switching mode');
      const checkpointOffset = () => evaluate(checkpoint + '.getBoundingClientRect().top - ' + ui('.document-body') + '.getBoundingClientRect().top');
      const beforeMode = await checkpointOffset();
      assert.ok(beforeMode > 10 && beforeMode < raw.height, 'the anchor paragraph is visible before switching');
      await click('.document-reading-controls button[aria-label="单页查看"]');
      await until(() => evaluate(`(() => {
        const viewport = ${ui('.document-body')};
        const paragraph = ${checkpoint};
        const top = paragraph.getBoundingClientRect().top - viewport.getBoundingClientRect().top;
        const anchorScroll = viewport.scrollTop + top - ${beforeMode};
        const nearest = Math.max(0, Math.min(anchorScroll, viewport.scrollHeight - viewport.clientHeight));
        return ${ui(wordPager)}.value === ${JSON.stringify(checkpointPage)} && top >= 0
          && top + paragraph.offsetHeight < viewport.clientHeight && Math.abs(viewport.scrollTop - nearest) < 3;
      })()`), 'Word single-page mode retains the original paragraph within the scrollable page');
      passed('DOCX-R012');
      await valueOf(wordPager, '1');
      await click('.document-reading-controls button[aria-label="对页"]');
      await click(wordZoomTools + ' button[aria-label="适应宽度"]');
      const left = page => ui(wordPaper(page)) + '.getBoundingClientRect().left';
      assert.ok(await evaluate(`!${ui(wordPaper(1))}.hidden && !${ui(wordPaper(2))}.hidden &&
        ${ui(wordPaper(3))}.hidden && ${left(1)} < ${left(2)}`));
      passed('DOCX-R003');
      await click('.document-reading-controls button[aria-label="独立封面"]');
      assert.ok(await evaluate(`Boolean(${ui('.document-spread:not([hidden]) > .document-spread-spacer:first-child')} &&
        !${ui(wordPaper(1))}.hidden && ${ui(wordPaper(2))}.hidden)`));
      await valueOf(wordPager, '2');
      assert.ok(await evaluate(`${ui(wordPaper(1))}.hidden && !${ui(wordPaper(2))}.hidden &&
        !${ui(wordPaper(3))}.hidden && ${left(2)} < ${left(3)}`));
      passed('DOCX-R004');
      await valueOf(wordPager, String(landscape + 1));
      await shot('checklist-docx-mixed-facing');
      await toggleMax(false);
    }

    await openOffice('xlsx-01-operations-workbook.xlsx', '.worksheet-grid');
    for (const sheet of ['Stations', 'Readings', 'Summary']) {
      await click('.worksheet-tab[aria-label="' + sheet + '"]');
      await until(() => evaluate(ui('.worksheet-tab[aria-label="' + sheet + '"]') + '.getAttribute("aria-selected") === "true"'),
        'worksheet tab ' + sheet);
    }
    passed('XLSX-R001');
    await pressEnter('.worksheet-formula > input:first-child', 'readingwindow');
    await until(() => evaluate(ui('.worksheet-tab[aria-label="Readings"]') + '.getAttribute("aria-selected") === "true"'
      + ' && ' + ui('.worksheet-formula > input:first-child') + '.value === "B4:C6"'), 'case-insensitive named range jumps across sheets');
    passed('XLSX-R005');
    await toggleMax(false);
    const findSheet = async (query, mode) => {
      await click('button[aria-label="工作表查找选项"]');
      await evaluate(`(() => {
        const form = ${ui('.form-popover form')};
        form.querySelector('input').value = ${JSON.stringify(query)};
        form.querySelector('select').value = ${JSON.stringify(mode)};
        form.requestSubmit();
      })()`);
    };
    await openOffice('xlsx-02-sparse-grid-last-cell.xlsx', '.worksheet-grid');
    assert.equal(await evaluate('Boolean(' + ui('td[data-cell="XFD1048576"]') + ')'), false);
    await findSheet('SPARSE END / XFD1048576', 'value');
    await hit('search finds a cell outside the loaded grid', '[role=menuitem][aria-label="Distant cells!XFD1048576"]');
    await until(() => evaluate(ui('td.worksheet-active-cell[data-cell="XFD1048576"]') + '?.textContent.includes("SPARSE END")'), 'sparse result becomes the active cell');
    passed('XLSX-R020', 'XLSX-R023');
    await toggleMax(false);
    await openOffice('xlsx-05-formula-references-and-errors.xlsx', '.worksheet-grid');
    await findSheet('SUM(Inputs!B4:B6)', 'formula');
    await hit('formula text result', '[role=menuitem][aria-label="Calculations!C4"]');
    await until(() => evaluate(ui('.worksheet-formula-input') + '.value === "=SUM(Inputs!B4:B6)"'), 'formula source remains visible');
    passed('XLSX-R021');
    await findSheet('28', 'value');
    await hit('cross-sheet result address', '[role=menuitem][aria-label="Inputs!B5"]');
    await until(() => evaluate(ui('.worksheet-tab[aria-label="Inputs"]') + '.getAttribute("aria-selected") === "true"'
      + ' && ' + ui('.worksheet-formula > input:first-child') + '.value === "B5"'), 'a clicked result opens the real sheet and address');
    passed('XLSX-R024');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('Excel formulas ribbon', '[role=tab][aria-label="公式"]');
    const calcSettings = 'select[aria-label="计算方式"]';
    await until(() => evaluate('Boolean(' + ui(calcSettings) + ')'), 'calculation mode control');
    const workbookId = await activeDocument();
    await valueOf(calcSettings, 'manual');
    await until(async () => (await host.runtime.dispatch('document.status', { id: workbookId })).dirty, 'manual calc mode persists through the command endpoint');
    await pressEnter('.worksheet-formula > input:first-child', 'B5');
    await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === "B5"'), 'select formula input');
    await pressEnter('.worksheet-formula-input', '50');
    await until(() => evaluate(ui('td[data-cell="B5"]') + '.textContent.trim() === "50"'), 'update the formula input');
    assert.equal(await gridValue('Calculations', 'C4'), '55');
    await hit('calculate the visible worksheet', 'button[aria-label="重算当前工作表"]');
    await until(() => evaluate(ui('td[data-cell="C4"]') + '.textContent.trim() === "77"'), 'current sheet recalculation publishes the fresh cache');
    passed('XLSX-E165');
    await gridValue('Inputs', 'B5');
    await pressEnter('.worksheet-formula > input:first-child', 'B5');
    await pressEnter('.worksheet-formula-input', '61');
    await until(() => evaluate(ui('td[data-cell="B5"]') + '.textContent.trim() === "61"'), 'second manual edit');
    await hit('calculate all worksheets', 'button[aria-label="重新计算"]');
    await gridValue('Calculations', 'C4', '88');
    passed('XLSX-E164');
    await valueOf(calcSettings, 'auto');
    await until(() => evaluate(ui(calcSettings) + '?.value === "auto"'), 'automatic calculation selected');
    await gridValue('Inputs', 'B5');
    await pressEnter('.worksheet-formula > input:first-child', 'B5');
    await pressEnter('.worksheet-formula-input', '25');
    await until(() => evaluate(ui('td[data-cell="B5"]') + '.textContent.trim() === "25"'), 'automatic input written');
    await gridValue('Calculations', 'C4', '52');
    passed('XLSX-E163', 'XLSX-E170');
    await hit('show formulas in worksheet grid', 'button[aria-label="显示公式"]');
    await until(() => evaluate(ui('td[data-cell="C4"]') + '?.textContent.includes("SUM(Inputs!B4:B6)")'), 'formula text replaces value in the grid');
    await click('button[aria-label="显示公式"]');
    await until(() => evaluate(ui('td[data-cell="C4"]') + '?.textContent.trim() === "52"'), 'show formula toggle restores the resulting value');
    passed('XLSX-E162');
    await saveDocument();
    await click('button.document-mode[aria-label="只读"]');
    await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'return XLSX to read mode');
    await toggleMax(false);
    const calendar = 'xlsx-09-calendar-cases.xlsx';
    await openOffice(calendar, '.worksheet-grid');
    assert.equal(await gridValue('Calendar cases', 'B4'), '');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('calendar calculations in the Excel ribbon', '[role=tab][aria-label="公式"]');
    await hit('calculate uncached calendar formulas', 'button[aria-label="重新计算"]');
    await gridValue('Calendar cases', 'B4', '1986');
    await gridValue('Calendar cases', 'B13', '21');
    await gridValue('Calendar cases', 'B14', '22');
    await saveDocument();
    assert.match(Buffer.from(unzipSync(readFileSync(join(project, calendar)))['xl/worksheets/sheet1.xml']).toString(),
      /<c r="B4"><f>YEAR\(30000\)<\/f><v>1986<\/v><\/c>/u);
    await readable('saved calendar results reopen in the reader');
    await gridValue('Calendar cases', 'B4', '1986');
    await toggleMax(false);

    const auditWorkbook = 'xlsx-10-formula-auditing.xlsx';
    const auditSheet = 'Reference audit';
    await openOffice(auditWorkbook, '.worksheet-grid');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('formula auditing ribbon', '[role=tab][aria-label="公式"]');
    await hit('recalculate the workbook with the authored table', 'button[aria-label="重新计算"]');
    await gridValue(auditSheet, 'B4', '17');
    await gridValue(auditSheet, 'B7', '91');
    const selectAuditCell = async address => {
      await pressEnter('.worksheet-formula > input:first-child', address);
      await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === ' + JSON.stringify(address)), 'select ' + address + ' for auditing');
      await evaluate('new Promise(resolve => requestAnimationFrame(resolve))');
    };
    await selectAuditCell('B4');
    await hit('mark cells supplying inputs to the selected formula', 'button[aria-label="追踪引用单元格"]:not(:disabled)');
    await until(() => evaluate('Boolean(' + ui('td[data-cell="B3"][data-formula-trace~="precedents"]') + ')'), 'the referenced input is marked in the grid');
    passed('XLSX-E158');
    await hit('go to the referenced range on another sheet', '[role=menuitem][aria-label="Q2 data!B4:B6"]');
    await until(() => evaluate(ui('.worksheet-tab[aria-label="Q2 data"]') + '?.getAttribute("aria-selected") === "true"'
      + ' && Boolean(' + ui('td[data-cell="B4"][data-formula-trace~="precedents"]') + ') && '
      + ui('.worksheet-formula > input:first-child') + '?.value === "B4:B6"'), 'the other physical sheet and referenced range are selected');
    passed('XLSX-E160');
    await gridValue(auditSheet, 'B3', '7');
    await selectAuditCell('B3');
    await hit('mark formulas that depend on the selected input', 'button[aria-label="追踪从属单元格"]:not(:disabled)');
    await until(() => evaluate('Boolean(' + ui('td[data-cell="B4"][data-formula-trace~="dependents"]') + ')'), 'the dependent formula is highlighted');
    await hit('locate the dependent formula', '[role=menuitem][aria-label="Reference audit!B4"]');
    await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === "B4"'), 'the dependent formula can be opened from the result');
    passed('XLSX-E159');
    await hit('remove formula trace marks', 'button[aria-label="清除公式追踪"]:not(:disabled)');
    await until(() => evaluate('!' + ui('td[data-formula-trace]')), 'both trace colors are cleared');
    await hit('find formula error values', 'button[aria-label="错误检查"]:not(:disabled)');
    await hit('open the formula containing the division error', '[role=menuitem][aria-label="Reference audit!B24 · #DIV/0!"]');
    await until(() => evaluate(ui('.worksheet-formula > input:first-child') + '?.value === "B24"'
      + ' && ' + ui('.worksheet-formula-input') + '?.value === "=1/0"'), 'error navigation selects the original formula');
    passed('XLSX-E161');
    await saveDocument();
    const auditXml = Buffer.from(unzipSync(readFileSync(join(project, auditWorkbook)))['xl/worksheets/sheet1.xml']).toString();
    assert.match(auditXml, /<c r="B7"><f>SUM\('Q1 data:Q3 data'!B4:B6\)<\/f><v>91<\/v><\/c>/u);
    await readable('saved audited workbook reopens in read mode');
    await toggleMax(false);

    await openOffice('xlsx-04-tables-validation-review.xlsx', '.worksheet-grid');
    await findSheet('confirmed against field inventory', 'annotation');
    await hit('thread reply search result', '[role=menuitem][aria-label="Review!F4"]');
    await until(() => evaluate(ui('.worksheet-formula > input:first-child') + '.value === "F4"'), 'comment search selects the cell');
    passed('XLSX-R022');
    await toggleMax(false);

    const formulaEntryFile = 'xlsx-11-formula-entry.xlsx';
    const formulaInput = '.worksheet-formula-input';
    await openOffice(formulaEntryFile, '.worksheet-grid');
    await click('button.document-mode[aria-label="编辑"]');
    await until(() => evaluate(ui(formulaInput) + '?.readOnly === false'), 'the workbook formula bar is editable');
    await pressEnter('.worksheet-formula > input:first-child', 'D4');
    await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === "D4"'), 'select the destination formula cell');
    await evaluate(`(() => {
      const bar = ${ui(formulaInput)};
      bar.focus(); bar.value = '=SUM('; bar.setSelectionRange(5, 5);
    })()`);
    await mouseClick('.worksheet-tab[aria-label="Shift\'s notes"]');
    await gridValue("Shift's notes", 'B5', '39');
    const pickFrom = await mousePoint('td[data-cell="B3"]');
    const pickTo = await mousePoint('td[data-cell="B5"]');
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...pickFrom, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...pickTo, buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...pickTo, button: 'left', clickCount: 1 });
    const inFormula = expression => evaluate(ui(formulaInput) + '.value === ' + JSON.stringify(expression));
    assert.ok(await inFormula("=SUM('Shift''s notes'!B3:B5"));
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("td[data-formula-point]"), td => td.dataset.cell)'), ['B3','B4','B5']);
    const f4 = { key: 'F4', code: 'F4', windowsVirtualKeyCode: 115 };
    for (const reference of ['$B$3:$B$5', 'B$3:B$5', '$B3:$B5', 'B3:B5', '$B$3:$B$5']) {
      await call('Input.dispatchKeyEvent', { type: 'keyDown', ...f4 });
      await call('Input.dispatchKeyEvent', { type: 'keyUp', ...f4 });
      assert.ok(await inFormula("=SUM('Shift''s notes'!" + reference), 'Excel-style absolute and relative reference cycle');
    }
    await shot('checklist-xlsx-point-reference');
    const completedFormula = "=SUM('Shift''s notes'!$B$3:$B$5)";
    await pressEnter(formulaInput, completedFormula);
    await gridValue('Dispatch', 'D4', '73');
    await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === "D5"'), 'Enter advanced in the originating worksheet');
    await pressEnter('.worksheet-formula > input:first-child', 'D4');
    await until(() => inFormula(completedFormula), 'the formula belongs to the originating worksheet and cell');
    await saveDocument();
    const pickedXml = Buffer.from(unzipSync(readFileSync(join(project, formulaEntryFile)))['xl/worksheets/sheet1.xml']).toString();
    assert.match(pickedXml, /<f>SUM\('Shift''s notes'!\$B\$3:\$B\$5\)<\/f><v>73<\/v>/u);
    passed('XLSX-E150', 'XLSX-E151');
    await readable('the picked formula round-trips in the reader');
    await toggleMax(false);

    const criteriaWorkbook = 'xlsx-12-criteria-and-products.xlsx';
    await openOffice(criteriaWorkbook, '.worksheet-grid');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('Excel formulas ribbon for the criteria workbook', '[role=tab][aria-label="公式"]');
    await hit('recalculate criteria and arrays', 'button[aria-label="重新计算"]');
    await gridValue('Averages', 'G2', '25');
    await gridValue('Quotas', 'G3', '2');
    await gridValue('Thresholds', 'G9', '27');
    await gridValue('Range checks', 'G2', '113');
    await gridValue('Range checks', 'G3', '1048569');
    await gridValue('Range checks', 'G18', '42');
    await pressEnter('.worksheet-formula > input:first-child', 'B4');
    await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === "B4"'), 'select a reading from the expanded result area');
    await pressEnter('.worksheet-formula-input', '33');
    await gridValue('Range checks', 'G5', '19');
    await gridValue('Range checks', 'G13', '57');
    await saveDocument();
    const criteriaData = Buffer.from(unzipSync(readFileSync(join(project, criteriaWorkbook)))['xl/worksheets/sheet6.xml']).toString();
    assert.match(criteriaData, /r="G13"[^>]*><f>SUMIF\(A2:A6,"\*pass\*",B2\)<\/f><v>57<\/v>/u);
    passed('XLSX-V048', 'XLSX-V084', 'XLSX-V335', 'XLSX-V337');
    await shot('checklist-xlsx-conditional-criteria');
    await readable('the criteria workbook is readable after saving');
    await toggleMax(false);

    const statisticsWorkbook = 'xlsx-13-typed-statistics-and-pairs.xlsx';
    await openOffice(statisticsWorkbook, '.worksheet-grid');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('statistical formulas ribbon', '[role=tab][aria-label="公式"]');
    await hit('recalculate the statistical fixtures', 'button[aria-label="重新计算"]');
    await gridValue('Statistics', 'D3', '5.5');
    for (const [tab, address, expected] of [
      ['Statistics', 'D7', 6.906666667], ['Statistics', 'D9', 5.444454702],
      ['Statistics', 'D21', 23.72902583], ['Statistics', 'D22', 21.66153785],
      ['Statistics', 'D23', 2683.2], ['Statistics', 'D24', 2146.56],
      ['Pairs', 'D2', -55], ['Pairs', 'D4', 521], ['Pairs', 'D6', 79], ['Pairs', 'D9', 97],
    ]) {
      const result = await gridValue(tab, address);
      assert.ok(Math.abs(Number(result) - expected) < 5e-8, tab + '!' + address + ' = ' + result);
    }
    await saveDocument();
    const cachedStatistics = unzipSync(readFileSync(join(project, statisticsWorkbook)));
    const pairsXml = Buffer.from(cachedStatistics['xl/worksheets/sheet2.xml']).toString();
    assert.match(pairsXml, /r="D9"[^>]*><f>SUMXMY2\(A:A,B:B\)<\/f><v>97<\/v>/u);
    passed('XLSX-V047', 'XLSX-V117', 'XLSX-V163', 'XLSX-V328', 'XLSX-V330', 'XLSX-V340', 'XLSX-V341', 'XLSX-V367', 'XLSX-V369');
    await shot('checklist-xlsx-typed-statistics');
    await readable('typed statistics remain available in preview after writing the source package');
    await toggleMax(false);

    // Reference-based order statistics.
    {
      const name = 'xlsx-14-order-statistics.xlsx';
      await openOffice(name, '.worksheet-grid');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open formulas for rank and percentiles', '[role=tab][aria-label="公式"]');
      await hit('calculate order statistics in the native workbook', 'button[aria-label="重新计算"]');
      await until(async () => (await host.runtime.dispatch('document.status', { id: await activeDocument() })).dirty, 'statistical formula caches change');
      for (const [address, expected] of [['C5', 5], ['C7', 3], ['C9', 1.9], ['C11', .066], ['C13', 3.5], ['C14', 3]]) {
        await until(async () => Number(await gridValue('Distribution review', address)) === expected, 'grid displays ' + address + ' after calculation');
      }
      await saveDocument();
      const sheet = Buffer.from(unzipSync(readFileSync(join(project, name)))['xl/worksheets/sheet1.xml']).toString();
      assert.match(sheet, /r="C20"[^>]*><f>_xlfn\.PERCENTRANK\.EXC\([^<]+<\/f><v>0\.381<\/v>/u);
      passed('XLSX-V217', 'XLSX-V276', 'XLSX-V277', 'XLSX-V292', 'XLSX-V297', 'XLSX-V323');
      await shot('checklist-xlsx-order-statistics');
      await toggleMax(false);
    }
    // End of order statistics checks.

    {
      const name = 'xlsx-15-distribution-and-regression.xlsx';
      await openOffice(name, '.worksheet-grid');
      await gridValue('Statistics', 'A1', 'Dispatch statistics');
      assert.equal(await gridValue('Statistics', 'D5'), '');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show statistical workbook calculation controls', '[role=tab][aria-label="公式"]');
      await hit('calculate the uncached distribution and regression cases', 'button[aria-label="重新计算"]');
      const checkNumber = (address, value) => until(async () => {
        const actual = await gridValue('Statistics', address);
        return actual !== '' && Math.abs(Number(actual) - value) < 1e-8;
      }, 'display calculated value in Statistics!' + address);
      for (const [address, value] of [['D5', 4.075], ['D9', -.459896681], ['D11', -.405321309], ['D13', 10.60725309], ['D17', 9]]) {
        await checkNumber(address, value);
      }
      await pressEnter('.worksheet-formula > input:first-child', 'D27');
      await checkNumber('D27', 12.25);
      await checkNumber('D29', 17);
      await pressEnter('.worksheet-formula > input:first-child', 'D35');
      await gridValue('Statistics', 'D35', '#NUM!');
      await saveDocument();
      const sheet = Buffer.from(unzipSync(readFileSync(join(project, name)))['xl/worksheets/sheet1.xml']).toString();
      assert.match(sheet, /r="A1"[^>]*t="str"[^>]*><(?:\w+:)?v>Dispatch statistics<\/(?:\w+:)?v>/u);
      assert.match(sheet, /r="D29"[^>]*><(?:\w+:)?f>[^<]+<\/(?:\w+:)?f><(?:\w+:)?v>17<\/(?:\w+:)?v>/u);
      console.log('Desktop recalculates and saves the new statistical formula workbook');
      await shot('checklist-xlsx-regression-and-distributions');
      await toggleMax(false);
    }

    {
      const name = 'xlsx-16-engineering-conversions.xlsx';
      await openOffice(name, '.worksheet-grid');
      await gridValue('Number systems', 'A1', 'Register conversions');
      assert.equal(await gridValue('Number systems', 'C10'), '');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show engineering workbook calculation controls', '[role=tab][aria-label="公式"]');
      await hit('recalculate the engineering workbook', 'button[aria-label="重新计算"]');
      await gridValue('Number systems', 'C10', '0001');
      await gridValue('Number systems', 'C13', 'FFFFFFFE00');
      await gridValue('Complex values', 'C5', '-3.5+19.6i');
      await gridValue('Complex values', 'C6', '3.5-19.6j');
      await saveDocument();
      const cached = unzipSync(readFileSync(join(project, name)));
      assert.match(Buffer.from(cached['xl/worksheets/sheet1.xml']).toString(), /r="C10"[^>]*t="str"[^>]*><(?:\w+:)?f>BIN2HEX\(1,4\)<\/(?:\w+:)?f><(?:\w+:)?v>0001<\/(?:\w+:)?v>/u);
      assert.match(Buffer.from(cached['xl/worksheets/sheet2.xml']).toString(), /r="C6"[^>]*t="str"[^>]*><(?:\w+:)?f>COMPLEX\(3\.5,-19\.6,"j"\)<\/(?:\w+:)?f><(?:\w+:)?v>3\.5-19\.6j<\/(?:\w+:)?v>/u);
      console.log('Desktop recalculates and saves the engineering formula workbook');
      await shot('checklist-xlsx-engineering-conversions');
      await toggleMax(false);
    }

    {
      const name = 'xlsx-17-probability-distributions.xlsx';
      await openOffice(name, '.worksheet-grid');
      await gridValue('Distributions', 'A1', 'Probability distributions');
      assert.equal(await gridValue('Distributions', 'C5'), '');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show probability workbook calculation controls', '[role=tab][aria-label="公式"]');
      await hit('recalculate the probability workbook', 'button[aria-label="重新计算"]');
      await gridValue('Distributions', 'C5', '0.75');
      await until(async () => Math.abs(Number(await gridValue('Significance tests', 'C5')) - .477878344488724) < 5e-8,
        'show the calculated chi-square right-tail probability');
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project, name)));
      assert.match(Buffer.from(saved['xl/worksheets/sheet1.xml']).toString(), /r="C5"[^>]*><(?:\w+:)?f>BETADIST\(0\.5,1,2\)<\/(?:\w+:)?f><(?:\w+:)?v>0\.75<\/(?:\w+:)?v>/u);
      console.log('Desktop recalculates and saves the probability formula workbook');
      await shot('checklist-xlsx-probability-distributions');
      await toggleMax(false);
    }

    {
      const name = 'xlsx-18-financial-schedules.xlsx';
      await openOffice(name, '.worksheet-grid');
      await gridValue('Cash and rates', 'A1', 'Cash flow and annuity calculations');
      assert.equal(await gridValue('Cash and rates', 'C5'), '');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show finance workbook calculation controls', '[role=tab][aria-label="公式"]');
      await hit('recalculate the finance workbook', 'button[aria-label="重新计算"]');
      await gridValue('Cash and rates', 'C5', '-11135.23');
      await gridValue('Asset depreciation', 'C5', '186083.33');
      await gridValue('Coupon dates', 'C11', '2007-05-15');
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project, name)));
      assert.match(Buffer.from(saved['xl/worksheets/sheet3.xml']).toString(), /r="C11"[^>]*><(?:\w+:)?f>COUPNCD\(DATE\(2007,1,25\),DATE\(2008,11,15\),2,1\)<\/(?:\w+:)?f><(?:\w+:)?v>39217<\/(?:\w+:)?v>/u);
      console.log('Desktop recalculates and saves the finance formula workbook');
      await shot('checklist-xlsx-financial-schedules');
      await toggleMax(false);
    }

    {
      const name = 'xlsx-19-bonds-and-treasury-securities.xlsx';
      await openOffice(name, '.worksheet-grid');
      await gridValue('Coupon bonds', 'A1', 'Coupon bonds');
      assert.equal(await gridValue('Coupon bonds', 'C5'), '');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show the securities workbook calculation controls', '[role=tab][aria-label="公式"]');
      await hit('recalculate the securities workbook', 'button[aria-label="重新计算"]');
      await gridValue('Coupon bonds', 'C5', '94.6344');
      await gridValue('Discount securities', 'C15', '9.4151%');
      await gridValue('Irregular coupons', 'C11', '99.8783');
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project, name)));
      assert.match(Buffer.from(saved['xl/worksheets/sheet3.xml']).toString(), /r="C11"[^>]*><(?:\w+:)?f>ODDLPRICE\(DATE\(2008,2,7\),DATE\(2008,6,15\),DATE\(2007,10,15\),0\.0375,0\.0405,100,2,0\)<\/(?:\w+:)?f><(?:\w+:)?v>99\.878/u);
      console.log('Desktop recalculates and saves native bond and Treasury formulas');
      await shot('checklist-xlsx-bonds-and-treasury-securities');
      await toggleMax(false);
    }

    {
      const name = 'xlsx-20-database-functions.xlsx';
      await openOffice(name, '.worksheet-grid');
      await gridValue('Reference cases', 'A1', 'Orchard database functions');
      assert.equal(await gridValue('Reference cases', 'C5'), '');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show database workbook calculation controls', '[role=tab][aria-label="公式"]');
      await hit('recalculate the database workbook', 'button[aria-label="重新计算"]');
      await gridValue('Reference cases', 'C5', '12');
      await gridValue('Filter behavior', 'C7', 'Pear?');
      await gridValue('Filter behavior', 'C24', '34');
      await gridValue('Orchard', 'J2', '9');
      await pressEnter('.worksheet-formula > input:first-child', 'J2');
      await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === "J2"'), 'select the criterion threshold');
      await pressEnter('.worksheet-formula-input', '11');
      await gridValue('Orchard', 'J2', '11');
      await gridValue('Filter behavior', 'C24', '14');
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project, name)));
      const xml = Buffer.from(saved['xl/worksheets/sheet2.xml']).toString();
      assert.match(xml, /r="C24"[^>]*><(?:\w+:)?f>DSUM\(Orchard!A4:E10,(?:"|&quot;)Yield(?:"|&quot;),Orchard!H1:H2\)<\/(?:\w+:)?f><(?:\w+:)?v>14<\/(?:\w+:)?v>/u);
      console.log('Desktop recalculates and saves native database formulas after a criterion edit');
      await shot('checklist-xlsx-database-functions');
      await toggleMax(false);
    }

    {
      const name = 'xlsx-21-lookup-and-reference.xlsx';
      await openOffice(name, '.worksheet-grid');
      await gridValue('Reference cases', 'A1', 'Lookup and reference functions');
      assert.equal(await gridValue('Reference cases', 'C5'), '');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show the lookup workbook calculation controls', '[role=tab][aria-label="公式"]');
      await hit('recalculate the lookup workbook', 'button[aria-label="重新计算"]');
      await gridValue('Reference cases', 'C5', '$G$5');
      await gridValue('Lookup behavior', 'C5', '12');
      await gridValue('Lookup behavior', 'C13', '10');
      await gridValue('Lookup behavior', 'C14', '22');
      await gridValue("Feed's inputs", 'B2', '10');
      await pressEnter('.worksheet-formula > input:first-child', 'B2');
      await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === "B2"'), 'select the dynamic reference target');
      await pressEnter('.worksheet-formula-input', '50');
      await gridValue("Feed's inputs", 'B2', '50');
      await gridValue('Lookup behavior', 'C13', '50');
      await gridValue('Lookup behavior', 'C14', '62');
      await gridValue('Lookup behavior', 'C15', '51');
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project, name)));
      const xml = Buffer.from(saved['xl/worksheets/sheet2.xml']).toString();
      assert.match(xml, /r="C13"[^>]*><(?:\w+:)?f>INDIRECT\([^<]*\)<\/(?:\w+:)?f><(?:\w+:)?v>50<\/(?:\w+:)?v>/u);
      assert.match(xml, /r="C14"[^>]*><(?:\w+:)?f>SUM\(OFFSET\([^<]*\)\)<\/(?:\w+:)?f><(?:\w+:)?v>62<\/(?:\w+:)?v>/u);
      console.log('Desktop refreshes dynamic lookup targets and saves the original native formulas');
      await shot('checklist-xlsx-lookup-and-reference');
      await toggleMax(false);
    }

    {
      const name = 'xlsx-22-sheet-views-and-panes.xlsx';
      const grid = '.worksheet-grid';
      const scroller = `${grid} .worksheet-scroll`;
      const field = '.worksheet-formula > input:first-child';
      const tab = title => `.worksheet-tab[aria-label="${title}"]`;
      const fixedRows = `${grid} .worksheet-window[data-fixed-rows]`;
      const fixedColumns = `${grid} .worksheet-window[data-fixed-columns]`;
      const fixedCorner = `${fixedRows}[data-fixed-columns] td[data-cell="A2"]`;
      const scroll = () => evaluate(`[${ui(scroller)}.scrollLeft, ${ui(scroller)}.scrollTop]`);
      const nameBox = () => evaluate(`${ui(field)}.value`);
      const changeTab = async title => {
        await hit(`switch to ${title}`, tab(title));
        await until(() => evaluate(`${ui(tab(title))}?.getAttribute('aria-selected') === 'true'`), `${title} is the active worksheet`);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      const go = async (selection, end = selection) => {
        await pressEnter(field, selection);
        await until(() => evaluate(`${ui('td.worksheet-active-cell')}?.dataset.cell === ${JSON.stringify(end)} && ${ui(field)}.value === ${JSON.stringify(selection)}`), `worksheet selects ${selection}`);
      };
      const position = selector => evaluate(`(() => { const cell = ${ui(selector)}; const box = cell?.getBoundingClientRect(); return box && [box.left,box.top]; })()`);
      const border = () => evaluate(`getComputedStyle(${ui('td[data-cell="C4"]')}).borderBottomColor`);
      await resize(1536, 960);
      await openOffice(name, grid);
      await gridValue('Readings', 'A2', 'Northern yard');
      const hiddenBorder = await border();
      assert.equal(await evaluate(`${ui(grid)}.dataset.gridlines`), 'false');
      assert.equal(hiddenBorder, 'rgba(0, 0, 0, 0)');
      await until(() => evaluate(`Boolean(${ui(fixedCorner)})`), 'the authored two-axis pane paints');
      const corner = await position(fixedCorner);
      await evaluate(`${ui(scroller)}.scrollTo(431, 683)`);
      await until(() => evaluate(`${ui(scroller)}.scrollLeft > 400 && ${ui(scroller)}.scrollTop > 650
        && +${ui('.worksheet-window:not([data-fixed-rows]):not([data-fixed-columns])')}.dataset.startRow > 20`), 'the main sheet viewport scrolls independently');
      const after = await position(fixedCorner);
      assert.ok(corner.every((coordinate, axis) => Math.abs(after[axis] - coordinate) < 1), 'the frozen intersection stays in the same screen position');
      passed('XLSX-R006');
      await go('M44:O45', 'O45');
      assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('td[aria-selected="true"]'), item => item.dataset.cell).sort()`),
        ['M44', 'M45', 'N44', 'N45', 'O44', 'O45']);
      const readingScroll = await scroll();
      assert.ok(readingScroll.every(offset => offset > 0));
      await gridValue('Review', 'A2', 'Eastern depot');
      assert.equal(await evaluate(`${ui(grid)}.dataset.gridlines`), 'true');
      assert.notEqual(await border(), hiddenBorder);
      passed('XLSX-R010');
      await go('M70:N71', 'N71');
      const reviewScroll = await scroll();
      assert.notDeepEqual(reviewScroll, readingScroll);
      await changeTab('Readings');
      await until(async () => (await scroll()).every((offset, axis) => Math.abs(offset - readingScroll[axis]) < 1), 'the Readings viewport restores after switching away');
      await until(async () => await nameBox() === 'M44:O45' && await evaluate(`${ui('td.worksheet-active-cell')}?.dataset.cell === 'O45'`), 'the anchored range and active cell restore');
      assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('td[aria-selected="true"]'), item => item.dataset.cell).sort()`),
        ['M44', 'M45', 'N44', 'N45', 'O44', 'O45']);
      await shot('checklist-xlsx-pane-scroll-selection');
      await changeTab('Review');
      await until(async () => (await scroll()).every((offset, axis) => Math.abs(offset - reviewScroll[axis]) < 1), 'the second viewport also restores independently');
      await until(async () => await nameBox() === 'M70:N71' && await evaluate(`${ui('td.worksheet-active-cell')}?.dataset.cell === 'N71'`), 'the second worksheet retains its own range');
      passed('XLSX-R015','XLSX-R016');

      await changeTab('Readings');
      await click('button.document-mode[aria-label="编辑"]');
      const view = () => hit('open worksheet view controls', '[role=tab][aria-label="视图"]');
      const freeze = async label => {
        await view();
        await hit('open pane options', 'button[aria-label="冻结窗格"]');
        await hit(label, `[role=menuitem][aria-label="${label}"]`);
      };
      const savedPart = part => Buffer.from(unzipSync(readFileSync(join(project, name)))[part]).toString();
      const viewXml = () => savedPart('xl/worksheets/sheet1.xml');
      const pane = () => viewXml().match(/<(?:\w+:)?pane\b[^>]*>/u)?.[0];
      await go('A5');
      await freeze('冻结至第4行');
      await until(() => evaluate(`Boolean(${ui(fixedRows)}) && !${ui(fixedColumns)}`), 'four rows are pinned without freezing columns');
      await saveDocument();
      assert.match(pane(), /ySplit="4"/u);
      assert.match(pane(), /topLeftCell="A5"/u);
      passed('XLSX-E141');
      await view();
      await evaluate(`(() => {
        const nameBox = ${ui(field)};
        nameBox.focus();
        nameBox.value = 'G1';
        nameBox.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
      })()`);
      await until(()=>evaluate(ui(field)+".value==='G1'"),'active cell for freezing columns');
      await freeze('冻结至F列');
      await until(() => evaluate(`!${ui(fixedRows)} && Boolean(${ui(fixedColumns)})`), 'six columns are pinned without freezing rows');
      await saveDocument();
      assert.match(pane(), /xSplit="6"/u);
      assert.match(pane(), /topLeftCell="G1"/u);
      passed('XLSX-E142');
      await freeze('取消冻结窗格');
      await until(() => evaluate(`!${ui(fixedRows)} && !${ui(fixedColumns)}`), 'all frozen regions disappear');
      await saveDocument();
      assert.equal(pane(), undefined);
      passed('XLSX-E143');
      await view();
      await hit('toggle the current sheet headings', 'button[aria-label="行号列标"]');
      await until(() => evaluate(`${ui(grid)}.dataset.headings === 'false'
        && getComputedStyle(${ui('.worksheet-column-heads')}).visibility === 'hidden'
        && getComputedStyle(${ui('.worksheet-row-heads')}).visibility === 'hidden'`), 'both row and column headings are hidden');
      await saveDocument();
      assert.match(viewXml(), /showRowColHeaders="(?:false|0)"/u);
      passed('XLSX-E144');

      const home = () => hit('show the worksheet controls', '[role=tab][aria-label="开始"]');
      const unhide = async title => {
        await home();
        await hit('show eligible hidden worksheets', 'button[aria-label="取消隐藏"]');
        assert.ok(!await evaluate(`Boolean(${ui('[role=menuitem][aria-label="Restricted controls"]')})`));
        await hit(`unhide ${title}`, `[role=menuitem][aria-label="${title}"]`);
        await until(() => evaluate(`Boolean(${ui(tab(title))})`), `${title} becomes visible`);
      };
      const hide = async title => {
        await changeTab(title);
        await home();
        await hit(`hide ${title}`, 'button[aria-label="隐藏工作表"]:not(:disabled)');
        await until(() => evaluate(`!${ui(tab(title))}`), `${title} is removed from the tab bar`);
      };
      await unhide('Archive');
      await gridValue('Archive', 'A1', 'Archive index');
      await hide('Review');
      await hide('Archive');
      await home();
      await until(() => evaluate(`${ui('button[aria-label="隐藏工作表"]')}?.disabled === true`), 'the last visible worksheet cannot be hidden');
      await unhide('Archive');
      await saveDocument();
      const workbook = savedPart('xl/workbook.xml');
      const record = title => workbook.match(new RegExp('<(?:\\w+:)?sheet\\b(?=[^>]*name="' + title + '")[^>]*>', 'u'))?.[0];
      assert.match(record('Review'), /state="hidden"/u);
      assert.doesNotMatch(record('Archive'), /state="(?:hidden|veryHidden)"/u);
      assert.match(record('Restricted controls'), /state="veryHidden"/u);
      const saved = readFileSync(join(project, name));
      const reopenedPath = join(project, 'sheet-views-reopened.xlsx');
      writeFileSync(reopenedPath, saved);
      const opened = await host.runtime.dispatch('document.open', { workspace: workspace.id, path: reopenedPath });
      const reopened = (await host.runtime.dispatch('document.preview', { id: opened.id, view: 'workbench' })).content.workbook;
      assert.deepEqual(reopened.sheets.map(item => [item.name, item.state]), [
        ['Readings', 'visible'], ['Review', 'hidden'], ['Archive', 'visible'], ['Restricted controls', 'veryHidden'],
      ]);
      assert.equal(reopened.sheets[0].view.showRowColumnHeaders, false);
      assert.equal(reopened.sheets[0].view.pane, undefined);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-xlsx-sheet-views-saved.xlsx'), saved);
      passed('XLSX-E115','XLSX-E116');
      await shot('checklist-xlsx-view-and-tab-controls');
      await toggleMax(false);
      await resize(1280, 900);
    }

    {
      const name = 'xlsx-23-number-formats-and-preview.xlsx';
      const code = 'input[aria-label="格式代码"]';
      const example = 'output[aria-label="格式预览"]';
      const submit = '.form-popover button[type="submit"]';
      const field = '.worksheet-formula > input:first-child';
      const formulaBar = '.worksheet-formula-input';
      const format = '#,##0.00;[Red](#,##0.00);"-";"Ref: "@';
      const go = async (selection, end = selection) => {
        await pressEnter(field, selection);
        await until(() => evaluate(`${ui('td.worksheet-active-cell')}?.dataset.cell === ${JSON.stringify(end)}`),
          `worksheet selects ${selection}`);
      };
      const inputCode = value => evaluate(`(() => {
        const control = ${ui(code)};
        control.value = ${JSON.stringify(value)};
        control.dispatchEvent(new Event('input', { bubbles: true }));
      })()`);
      const previewed = (text, red) => until(() => evaluate(`${ui(example)}?.value === ${JSON.stringify(text)}
        && !${ui(submit)}?.disabled && (${ui(example)}?.style.color === "rgb(255, 0, 0)") === ${red}`),
        'the live preview updates without submitting');
      await resize(1536, 960);
      await openOffice(name, '.worksheet-grid');
      for (const [id, expected] of [
        ['R037', { C5: 'Montag, 4. März 2024', C6: 'lundi 4 mars 2024', C7: '2024年3月4日 星期一', C21: 'M' }],
        ['R038', { C8: '30:00:00' }],
        ['R039', { C9: '2 1/4', C10: '4/8' }],
        ['R040', { C11: '€1,234.50', C17: '€1200.00' }],
        ['R041', { C12: '3.5%' }],
        ['R042', { C13: '1.23E+05' }],
        ['R043', { C14: '(1,234.50)', C19: '-', C20: '' }],
        ['R044', { C15: 'Ref: AX-19', C16: '@KEY', C22: 'Raw text' }],
      ]) {
        for (const [address, text] of Object.entries(expected)) await gridValue('Format cases', address, text);
        if (id === 'R043') assert.equal(await evaluate(`getComputedStyle(${ui('td[data-cell="C14"]')}).color`), 'rgb(255, 0, 0)');
        if (id === 'R044') {
          await go('C15');
          assert.equal(await evaluate(`${ui(formulaBar)}.value`), 'AX-19');
        }
        passed('XLSX-' + id);
      }
      await shot('checklist-xlsx-number-format-ledger');
      await gridValue('Format editor', 'B5', '-1234.5');
      await hit('edit a number format in the native spreadsheet editor', 'button.document-mode[aria-label="编辑"]');
      await hit('show format controls', '[role=tab][aria-label="开始"]');
      await evaluate(`(() => {
        const nameBox = ${ui(field)};
        nameBox.focus();
        nameBox.value = 'B5:C5';
        nameBox.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
        ${ui('button[aria-label="自定义格式"]')}.click();
      })()`);
      await until(() => evaluate(`Boolean(${ui(code)})`), 'the number format editor opens');
      await inputCode(format);
      await previewed('(617.25)', true);
      await inputCode('0.000');
      await previewed('-617.250', false);
      await inputCode('"unterminated');
      await until(() => evaluate(`${ui(submit)}?.disabled === true && ${ui('.form-popover [role=status]')}?.textContent === '格式代码无效'`),
        'malformed formats stay unapplied');
      const id = await activeDocument();
      const status = () => host.runtime.dispatch('document.status', { id });
      assert.equal((await status()).dirty, false);
      assert.equal(await gridValue('Format editor', 'B5'), '-1234.5');
      await inputCode(format);
      await previewed('(617.25)', true);
      await shot('checklist-xlsx-live-number-format');
      passed('XLSX-E097');
      await hit('apply the validated format to both selected cells', submit + ':not(:disabled)');
      await waitForForm();
      await gridValue('Format editor', 'B5', '(1,234.50)');
      await gridValue('Format editor', 'C5', '(617.25)');
      assert.equal(await evaluate(`${ui(formulaBar)}.value`), '=B5/2');
      await saveDocument();
      const saved = readFileSync(join(project, name));
      const reopenedPath = join(project, 'number-formats-reopened.xlsx');
      writeFileSync(reopenedPath, saved);
      const opened = await host.runtime.dispatch('document.open', { workspace: workspace.id, path: reopenedPath });
      const workbook = (await host.runtime.dispatch('document.preview', { id: opened.id, view: 'workbench' })).content.workbook;
      const reopened = (await host.runtime.dispatch('document.preview', { id: opened.id, view: 'grid',
        sheet: workbook.sheets[1].id, rowStart: 5, rowCount: 1, columnStart: 2, columnCount: 2 })).content.rows[0].cells;
      assert.deepEqual(reopened.map(cell => [cell.style.numberFormat, cell.value]), [[format, '(1,234.50)'], [format, '(617.25)']]);
      assert.equal(reopened[0].style.fontWeight, 700);
      assert.equal(reopened[1].style.fontStyle, 'italic');
      assert.equal(reopened[1].formulaBarValue, '=B5/2');
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-xlsx-number-formats-saved.xlsx'), saved);
      passed('XLSX-E092');
      await toggleMax(false);
      await resize(1280, 900);
    }

    await (await import('./check-xlsx-visual-geometry-desktop.mjs')).checkXlsxVisualDimensions({
      activeDocument, call, evaluate, gridValue, hit, host, mousePoint, openOffice, passed, pressEnter, project, reopenSavedOffice, resize, savedChecklistSamples, saveDocument, shot, toggleMax, ui, until, valueOf,
    });

    await (await import('./check-xlsx-visual-merge-desktop.mjs')).checkXlsxVisualMerge({
      activeDocument, call, evaluate, gridValue, hit, host, mousePoint, openOffice, passed, pressEnter, project,
      reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, tree, ui, until,
    }, false);

    await (await import('./check-xlsx-visual-geometry-desktop.mjs')).checkXlsxVisualOverflow({
      activeDocument, call, evaluate, gridValue, hit, host, openOffice, passed, pressEnter, project, resize, saveDocument, shot, toggleMax, tree, ui, until,
    });

    await (await import('./check-xlsx-visual-geometry-desktop.mjs')).checkXlsxVisualDirection({
      call, evaluate, gridValue, hit, mouseClick, openOffice, passed, pressEnter, resize, shot, toggleMax, ui, until, valueOf,
    });

    // XLSX-NATIVE-FILTER-BEGIN
    {
      const original = 'xlsx-29-pressure-register-filters.xlsx';
      const compared = 'comparison-29-pressure-register-filters.xlsx';
      const editing = 'unfiltered-29-pressure-register-filters.xlsx';
      const grid = '.worksheet-grid';
      const bar = '.worksheet-formula-input';
      const field = '.worksheet-formula > input:first-child';
      const cell = address => `td[data-cell="${address}"]`;
      const filterButton = column => `button.worksheet-filter-button[aria-label="筛选 ${column} 列"]`;
      const rowNumbers = async () => evaluate(`Array.from(document.querySelectorAll('.worksheet-window td[data-column="2"]'))
        .map(node => Number(node.dataset.row)).filter(row => row >= 5 && row <= 18).sort((a,b) => a-b)`);
      const rows = async (expected, label) => until(async () => JSON.stringify(await rowNumbers()) === JSON.stringify(expected), label);
      const rectangle = address => evaluate(ui(cell(address)) + '.getBoundingClientRect().toJSON()');
      const allFiltered = [5,9,10,13,15,17];
      const statusOnly = [5,8,9,10,11,13,15,17,18];
      const manualOnly = [5,7,8,9,10,11,12,13,15,16,17,18];
      const stillManual = [2,6,14,21];
      await resize(1536, 960);
      await openOffice(original, grid);
      await rows(allFiltered, 'canonical AutoFilter rows in their original positions');
      assert.equal(await gridValue('Pressure register', 'B9'), 'WU-070');
      const offset = await rectangle('B9');
      assert.ok(Math.abs((await rectangle('B5')).bottom - offset.top) < 1);
      assert.ok(Math.abs((await rectangle('B15')).bottom - (await rectangle('B17')).top) < 1);
      assert.ok(Math.abs((await rectangle('B15')).height - 34*4/3) < 1);
      assert.equal(await evaluate(`Boolean(${ui(cell('D4') + ' .worksheet-filter-indicator')} && ${ui(cell('F4') + ' .worksheet-filter-indicator')})`), true);
      const pinned = await rectangle('B4');
      await evaluate(ui('.worksheet-scroll') + '.scrollTop = 50');
      await until(async () => Math.abs((await rectangle('B4')).top - pinned.top) < 1, 'filter headers stay pinned during grid scrolling');
      await evaluate(ui('.worksheet-scroll') + '.scrollTop = 0');
      await hit('show filtered print preview', '.document-reading-controls button[aria-label="打印预览"]');
      await until(() => evaluate(`Boolean(${ui('.sheet-paper-grid td[title="B17"]')})`), 'print uses the filtered row positions');
      assert.equal(await evaluate(`Boolean(${ui('.sheet-paper-grid td[title="B8"]')})`), false);
      assert.equal(await evaluate(ui('.sheet-paper-grid td[title="B9"]') + '.textContent'), 'WU-070');
      await shot('checklist-xlsx-auto-filter-paper');
      await toggleMax(false);
      await openOffice(compared, grid);
      await rows(statusOnly, 'single-column control restores precisely its saved rows');
      const restored = await rectangle('B9');
      assert.ok(Math.abs(restored.top - offset.top - 32*4/3) < 1);
      assert.equal(await gridValue('Pressure register', 'B22'), 'OUTSIDE-B22');
      passed('XLSX-R012');
      await toggleMax(false);

      await openOffice(editing, grid);
      await rows(manualOnly, 'unfiltered workbook retains its independent manual hides');
      await hit('edit worksheet filter rules', 'button.document-mode[aria-label="编辑"]');
      await until(() => evaluate(`Boolean(${ui(filterButton('D'))} && ${ui(filterButton('F'))})`), 'worksheet native filter controls loaded');
      const form = '.form-popover';
      const input = label => `${form} [aria-label="${label}"]`;
      const menu = async (column, label) => {
        await hit('filter menu for ' + column, filterButton(column));
        await hit(label, `[role=menuitem][aria-label="${label}"]:not(:disabled)`);
      };
      const submit = async () => hit('apply worksheet filter form', `${form} button[type="submit"]:not(:disabled)`);
      await menu('D', '按值筛选');
      await evaluate(ui(input('保留值（每行一个）')) + '.value = "Released"');
      await valueOf(input('保留空白'), 'yes');
      await submit();
      await rows(statusOnly, 'D filter passes Released, absent blanks and formula-result blanks');
      const between = async (min, max, expected) => {
        await menu('F', '按数值区间筛选');
        await valueOf(input('最小值（含）'), min);
        await valueOf(input('最大值（含）'), max);
        await submit();
        await rows(expected, 'data row screen after numeric filter ' + min + '–' + max);
      };
      await between('60', '90', allFiltered);
      const doc = await activeDocument();
      const state = () => host.runtime.dispatch('document.status', { id:doc });
      assert.equal((await state()).cursor, 2);
      const heading = index => `.worksheet-row-heads > [data-index="${index}"]`;
      assert.equal(await evaluate(ui(heading(9)) + '.textContent'), '9');
      assert.equal(await evaluate(ui(heading(15)) + '.textContent'), '15');
      assert.equal(await evaluate(`Boolean(${ui(heading(13) + ' .worksheet-hidden-axis')})`), false);
      assert.equal(await evaluate(`Boolean(${ui(heading(15) + ' .worksheet-hidden-axis[data-first="14"]')})`), true);
      await pressEnter(field, 'F5');
      await until(() => evaluate(ui(bar) + '.value === "=60+5"'), 'filtered numeric formula remains editable');
      await shot('checklist-xlsx-auto-filter-grid');
      await between('65', '85', [5,9,15]);
      await hit('undo restricted pressure', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await rows(allFiltered, 'undo restores inclusive pressure endpoints in the grid');
      await hit('redo restricted pressure', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
      await rows([5,9,15], 'redo restores the stricter range');
      await hit('undo to canonical range', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await rows(allFiltered, 'ready to clear pressure only');
      await menu('F', '清除本列筛选');
      await rows(statusOnly, 'clearing F preserves the D filter and the overlapped manual hide');
      assert.equal(await evaluate(ui(filterButton('D')) + '.dataset.filtered'), 'true');
      assert.equal(await evaluate(ui(filterButton('F')) + '.dataset.filtered'), 'false');
      assert.ok(Math.abs((await rectangle('B8')).height - 32*4/3) < 1);
      assert.equal(await gridValue('Pressure register','B18'), 'WU-199');
      await saveDocument();
      const halfway = readFileSync(join(project,editing));
      const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree,
        'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
      const model = bytes => [...createXlsxDocumentSession(editing,bytes).ast().worksheets.values()][0];
      assert.deepEqual(model(halfway).autoFilter.columns.map(({columnId}) => columnId), [2]);
      assert.deepEqual(model(halfway).rows.filter(row=>row.hidden).map(row=>row.index), [2,6,7,12,14,16,21]);
      assert.equal(model(halfway).cells.find(cell=>cell.reference==='F5').formula.text,'60+5');
      assert.equal(model(halfway).cells.find(cell=>cell.reference==='D17').formula.text,'""');
      await menu('D', '清除本列筛选');
      await rows(manualOnly, 'clearing D leaves only independently hidden rows');
      await saveDocument();
      const final = readFileSync(join(project,editing));
      assert.equal(model(final).properties.filterMode,false);
      assert.deepEqual(model(final).rows.filter(row=>row.hidden).map(row=>row.index), stillManual);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'xlsx-29-desktop-cleared-once.xlsx'), halfway);
      passed('XLSX-E190', 'XLSX-E191');
      await toggleMax(false);
      await resize(1280, 900);
    }
    // XLSX-NATIVE-FILTER-END
    // XLSX-NATIVE-VALIDATION-BEGIN
    {
      const original = 'xlsx-30-validation-release-register.xlsx';
      const compared = 'comparison-30-validation-release-register.xlsx';
      const creating = 'unvalidated-30-validation-release-register.xlsx';
      const grid = '.worksheet-grid';
      const bar = '.worksheet-formula-input';
      const address = '.worksheet-formula > input:first-child';
      const picker = '.sheet-validation-picker:not([hidden])';
      const prompt = '.sheet-validation-prompt:not([hidden])';
      const config = '.sheet-validation-dialog';
      const alert = '.sheet-validation-alert';
      const openData = async () => {
        await click('.document-ribbon-tabs [role="tab"][aria-label="数据"]');
        await hit('data validation ribbon tool', '[data-office-command="数据验证"]');
        await until(() => evaluate('Boolean(' + ui(config) + ')'), 'validation configuration popover');
      };
      const cell = async ref => {
        await pressEnter(address, ref);
        await until(() => evaluate('Boolean(' + ui('td[data-cell="' + ref + '"].worksheet-active-cell') + ')'), 'select cell ' + ref);
      };
      const popupText = async content => until(() => evaluate(ui(prompt) + '?.textContent.includes(' + JSON.stringify(content) + ')'), 'input message ' + content);
      const dropdown = async names => {
        await until(() => evaluate('Boolean(' + ui(picker) + ')'), 'list validation drop-down');
        await mouseClick(picker);
        const items = await until(async () => {
          const choices = await evaluate('Array.from(document.querySelectorAll(\'[role="menuitem"]\'), item => item.getAttribute("aria-label"))');
          return names.every(option => choices.includes(option)) && choices;
        }, 'validation option set ' + names.join(','));
        assert.deepEqual(items, names);
      };
      const expectedCell = (ref,value) => gridValue('Release register',ref,value);
      const enter = async (ref, value, severity) => {
        await cell(ref);
        await pressEnter(bar, value);
        if (severity) await until(() => evaluate('Boolean(' + ui(alert + '[data-severity="' + severity + '"]') + ')'), severity + ' alert at ' + ref);
      };
      const inputByLabel = label => config + ' [aria-label="' + label + '"]';
      const confirm = async () => {
        await click(config + ' button[type="submit"]');
        await waitForForm();
      };
      const id = () => activeDocument();
      const status = async () => host.runtime.dispatch('document.status', { id: await id() });
      const editMode = async () => {
        await hit('enter spreadsheet edit mode', 'button.document-mode[aria-label="编辑"]');
        await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'editable spreadsheet formula bar');
      };
      const focusForm = selector => click(config + ' [role=tab][aria-label="' + selector + '"]');
      const nativePath = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
      const { createXlsxDocumentSession } = await import(pathToFileURL(nativePath).href);
      const reopen = name => createXlsxDocumentSession(name, readFileSync(join(project, name)));
      const rule = (session, match) => [...session.ast().worksheets.values()][0].dataValidations.find(match);
      async function resetMax() { await toggleMax(false); await until(() => evaluate('document.querySelectorAll(".dock").length > 1'), 'restore dock layout') }

      await resize(1760, 1030);
      await openOffice(original, grid);
      await editMode();
      await cell('B5');
      await popupText('Review status');
      await dropdown(['Ready','Hold','Blocked']);
      await click('[role=menuitem][aria-label="Hold"]');
      await expectedCell('B5','Hold');
      await cell('C6');
      await popupText('Inspection method');
      await dropdown(['Hydrostatic','Visual, assisted','液压','Witness test']);
      await click('[role=menuitem][aria-label="液压"]');
      await expectedCell('C6','液压');
      await cell('K11');
      await dropdown(['Digital gauge','Torque wrench','Depth probe']);
      await evaluate('document.dispatchEvent(new KeyboardEvent("keydown",{key:"Escape",bubbles:true}))');
      await cell('L11');
      await popupText('Alternate instrument');
      assert.equal(await evaluate('Boolean(' + ui(picker) + ')'),false);
      await enter('L11','Other instrument','stop');
      await click(alert + ' button[aria-label="取消"]');
      await expectedCell('L11','Hand gauge');
      await enter('D7','80','stop');
      await click(alert + ' button[aria-label="重试"]');
      await until(() => evaluate(ui(bar) + '.value === "80"'), 'failed value stays available to correct');
      await pressEnter(bar,'67');
      await expectedCell('D7','67');
      await enter('D11','79','stop');
      await click(alert + ' button[aria-label="取消"]');
      await expectedCell('D11','75');
      await enter('D5','=80+2','stop');
      await click(alert + ' button[aria-label="取消"]');
      await expectedCell('D5','70');
      await enter('D5','=70+10');
      await expectedCell('D5','80');

      const unchangedForWarning = (await status()).revision;
      await enter('E5','99','warning');
      await shot('xlsx-30-warning');
      await click(alert + ' button[aria-label="取消"]');
      assert.equal((await status()).revision,unchangedForWarning);
      await expectedCell('E5','42');
      await enter('E5','99','warning');
      await click(alert + ' button[aria-label="仍然输入"]');
      await expectedCell('E5','99');
      await enter('F5','LONG-LABEL-000','information');
      await click(alert + ' button[aria-label="确认"]');
      await expectedCell('F5','LONG-LABEL-000');
      await enter('F11','LONG-LABEL-000');
      await expectedCell('F11','LONG-LABEL-000');
      await popupText('Auxiliary label');
      await cell('K8');
      assert.equal(await evaluate('Boolean(' + ui(prompt) + ')'),false);
      await gridValue('Prompt policy','B4','Hold');
      await cell('B4');
      assert.equal(await evaluate('Boolean(' + ui(prompt) + ')'),false);
      await expectedCell('C5','Hydrostatic');
      await cell('C5');
      await openData();
      await focusForm('输入提示');
      await valueOf(inputByLabel('提示标题'),'核验方法 / Method');
      await valueOf(inputByLabel('提示内容'),'从受控清单中选择。\nChoose a controlled inspection method.');
      await shot('xlsx-30-prompt-config');
      await confirm();
      await popupText('核验方法 / Method');
      await shot('xlsx-30-prompt');
      await cell('E5');
      await openData();
      await focusForm('错误警告');
      await valueOf(inputByLabel('警告级别'),'information');
      await confirm();
      await enter('E5','98','information');
      await click(alert + ' button[aria-label="确认"]');
      await expectedCell('E5','98');
      await saveDocument();
      const saved = reopen(original);
      assert.equal(rule(saved,r => r.promptTitle === '核验方法 / Method').prompt,'从受控清单中选择。\nChoose a controlled inspection method.');
      assert.equal(rule(saved,r => r.promptTitle === 'Torque window').errorStyle,'information');
      assert.equal(rule(saved,r => r.source === 'x14').uid,'{5EC38DA3-30B6-4983-9266-65D288C00B52}');
      assert.equal((await status()).legacyFallbackCount ?? 0,0);
      await resetMax();

      await openOffice(compared,grid);
      await editMode();
      await cell('B11');
      await dropdown(['Ready','Hold','Escalate']);
      await click('[role=menuitem][aria-label="Escalate"]');
      await expectedCell('B11','Escalate');
      await enter('D11','79');
      await expectedCell('D11','79');
      await cell('C7');
      await popupText('核验方法 / Method');
      await resetMax();

      await openOffice(creating,grid);
      await editMode();
      await cell('B5');
      assert.equal(await evaluate('Boolean(' + ui(picker) + ')'),false);
      await openData();
      await valueOf(inputByLabel('应用范围'),'B5:B8 B11:B12');
      await valueOf(inputByLabel('列表来源'),'Ready,Hold,Blocked');
      await confirm();
      await cell('B12');
      await dropdown(['Ready','Hold','Blocked']);
      await click('[role=menuitem][aria-label="Blocked"]');
      await expectedCell('B12','Blocked');
      await cell('D5');
      await openData();
      await valueOf(inputByLabel('应用范围'),'D5:D8 D11:D12');
      await valueOf(inputByLabel('规则类型'),'custom');
      await valueOf(inputByLabel('验证公式'),'=AND(ISNUMBER(D5),D5>=$G5,D5<=$H5)');
      await confirm();
      await enter('D6','79','stop');
      await click(alert + ' button[aria-label="取消"]');
      await expectedCell('D6','90');
      await enter('D11','76');
      await expectedCell('D11','76');
      await saveDocument();
      const newRules = reopen(creating);
      assert.deepEqual(rule(newRules,r => r.formula1 === '"Ready,Hold,Blocked"').ranges,['B5:B8','B11:B12']);
      assert.deepEqual(rule(newRules,r => r.formula1 === 'AND(ISNUMBER(D5),D5>=$G5,D5<=$H5)').ranges,['D5:D8','D11:D12']);
      await resetMax();
      await resize(1280, 900);
      passed('XLSX-E192','XLSX-E193','XLSX-E194','XLSX-E195','XLSX-P156','XLSX-P157','XLSX-P158','XLSX-P159');
    }
    // XLSX-NATIVE-VALIDATION-END

    // XLSX-CONDITIONAL-FORMATTING-BEGIN
    {
      const original = 'xlsx-31-cold-chain-rule-priorities.xlsx';
      const comparison = 'comparison-31-cold-chain-rule-priorities.xlsx';
      const reranged = 'range-edited-31-cold-chain-rule-priorities.xlsx';
      const removed = 'removed-31-cold-chain-rule-priorities.xlsx';
      const creating = 'unformatted-31-cold-chain-rule-priorities.xlsx';
      const grid = '.worksheet-grid';
      const manager = '.sheet-conditional-manager';
      const address = '.worksheet-formula > input:first-child';
      const formulaBar = '.worksheet-formula-input';
      const td = cell => 'td[data-cell="' + cell + '"]';
      const query = cell => ui(td(cell));
      const operation = name => manager + ' button[aria-label="' + name + '"]';
      const controls = name => manager + ' [aria-label="' + name + '"]';
      const focus = async cell => {
        await pressEnter(address,cell);
        await until(() => evaluate('Boolean(' + ui(td(cell) + '.worksheet-active-cell') + ')'), 'selected CF cell ' + cell);
      };
      const openManager = async () => {
        await hit('activate spreadsheet Home ribbon', '.document-ribbon-tabs [role=tab][aria-label="开始"]');
        await hit('open conditional formatting', '[data-office-command="条件格式"]');
        await until(() => evaluate('Boolean(' + ui(manager) + ')'), 'conditional formatting rules manager');
      };
      const editMode = async () => {
        await hit('editable rules grid', 'button.document-mode[aria-label="编辑"]');
        await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'editable sheet formula bar');
      };
      const resetMax = async () => {
        await toggleMax(false);
        await until(() => evaluate('document.querySelectorAll(".dock").length > 1'), 'restore workspace docks');
      };
      const colorAt = cell => evaluate(query(cell) + ' && getComputedStyle(' + query(cell) + ').backgroundColor');
      const inkAt = cell => evaluate(query(cell) + ' && getComputedStyle(' + query(cell) + '.querySelector(".worksheet-cell-text")).color');
      const style = (cell,background) => until(async () => await colorAt(cell) === background,'conditional fill ' + cell + ' ' + background);
      const status = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
      const applied = cell => evaluate(query(cell) + '?.dataset.conditionalPreview');
      const colors = { hot:'rgb(245, 182, 177)', watch:'rgb(255, 224, 155)', good:'rgb(206, 240, 217)',
        normal:'rgb(240, 243, 250)', newFill:'rgb(210, 231, 250)', defective:'rgb(20, 77, 141)' };
      const readGrid = async name => {
        await openOffice(name,grid);
        await until(() => evaluate('Boolean(' + query('D5') + ')'), 'visible conditional grid');
      };
      const selectRule = label => click(manager + ' [role="option"][aria-label=' + JSON.stringify(label) + ']');
      const module = join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
      const { createXlsxDocumentSession } = await import(pathToFileURL(module).href);
      const persisted = name => {
        const workbook = createXlsxDocumentSession(name,readFileSync(join(project,name)));
        assert.deepEqual(workbook.ast().parseDiagnostics,[]);
        return [...workbook.ast().worksheets.values()][0].conditionalFormattingRules;
      };

      await resize(1760,1030);
      await readGrid(original);
      await style('D5',colors.hot);
      await style('D6',colors.watch);
      await style('D8',colors.hot);
      await style('D9',colors.watch);
      await style('D10',colors.good);
      assert.equal(await inkAt('D5'),'rgb(0, 0, 0)');
      assert.equal(await inkAt('D6'),colors.defective);
      assert.equal(await inkAt('D10'),colors.defective);
      await editMode();
      await focus('D5');
      await openManager();
      const initialRevision=(await status()).revision;
      await click(operation('预览规则范围'));
      await until(async () => await applied('D5')==='applied' && await applied('D14')==='covered', 'differentiate applied and covered conditional cells');
      assert.equal(await applied('D12'),undefined);
      assert.equal(await applied('D13'),'applied');
      await shot('xlsx-31-range-preview');
      await click(operation('关闭'));
      assert.equal((await status()).revision,initialRevision);
      assert.equal(await applied('D5'),undefined);
      await openManager();
      await selectRule('≥ 8');
      await click(operation('提高优先级'));
      await waitForForm();
      await style('D5',colors.watch);
      assert.equal(await inkAt('D5'),'rgb(0, 0, 0)');
      await style('D8',colors.hot);
      await saveDocument();
      assert.equal(persisted(original)[0].dxfId,1);
      await resetMax();

      await readGrid(comparison);
      await style('D5',colors.watch);
      assert.equal(await inkAt('D5'),'rgb(0, 0, 0)');
      await style('D8',colors.hot);
      await resetMax();
      await readGrid(reranged);
      await style('D11',colors.watch);
      await style('D13',colors.normal);
      assert.equal(await inkAt('D11'),colors.defective);
      await resetMax();
      await readGrid(removed);
      await style('D8',colors.normal);
      assert.equal(await inkAt('D8'),colors.defective);
      await resetMax();

      await readGrid(creating);
      await style('D5',colors.normal);
      await editMode();
      await focus('D5');
      await openManager();
      await click(operation('新建规则'));
      await valueOf(controls('应用范围'),'D5:D11 D13:D14');
      await valueOf(controls('公式或比较值'),'=AND($B5="Hold",ISNUMBER($D5),$D5>$E5)');
      await click(manager + ' button[type=submit]');
      await waitForForm();
      await style('D5', colors.newFill);
      await style('D6', colors.normal);
      await style('D13', colors.newFill);
      await saveDocument();
      assert.deepEqual(persisted(creating)[0].ranges,['D5:D11','D13:D14']);
      assert.equal(persisted(creating)[0].dxfId,6);
      await openManager();
      await click(operation('编辑规则'));
      await valueOf(controls('应用范围'),'D5:D10 D14');
      await click(manager + ' button[type=submit]');
      await waitForForm();
      await style('D11',colors.normal);
      await style('D5',colors.newFill);
      await saveDocument();
      assert.deepEqual(persisted(creating)[0].ranges,['D5:D10','D14']);
      await openManager();
      await click(operation('删除规则'));
      await waitForForm();
      await style('D5',colors.normal);
      await saveDocument();
      assert.equal(persisted(creating).length,0);

      await gridValue('Carrier scorecard','B7','45');
      assert.equal(await evaluate(ui(td('B7')+' .worksheet-conditional-bar')+'.dataset.percentage'),'45');
      assert.equal(await evaluate(ui(td('D7')+' .worksheet-conditional-icon')+'.dataset.iconIndex'),'1');
      assert.equal(await evaluate(query('D7')+'.textContent.trim()'),'');
      await style('C5','rgb(248, 105, 107)');
      await style('C7','rgb(255, 235, 132)');
      await style('C9','rgb(99, 190, 123)');
      await shot('xlsx-31-scorecard');
      await focus('B6');
      await pressEnter(formulaBar,'40');
      await gridValue('Carrier scorecard','B7','65');
      await until(() => evaluate(ui(td('B7')+' .worksheet-conditional-bar')+'?.dataset.percentage === "65"'),'bar updates after dependent formula calculation');
      await click('button.document-mode[aria-label="只读"]');
      await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'read-only conditional scorecard');
      await hit('open conditional print page', '.document-reading-controls button[aria-label="打印预览"]');
      await until(() => evaluate('Boolean(' + ui('.sheet-paper-grid td[title="B7"] .worksheet-conditional-bar') + ')'),'conditional effects paint in print preview');
      await shot('xlsx-31-print-scorecard');
      await resetMax();
      await resize(1280,900);
      passed('XLSX-E196','XLSX-E197','XLSX-E198','XLSX-E199','XLSX-E200','XLSX-R046','XLSX-R047','XLSX-R048','XLSX-R049','XLSX-R050');
    }
    // XLSX-CONDITIONAL-FORMATTING-END
    // XLSX-DATA-TOOLS-BEGIN
    {
      const original='xlsx-32-manifest-and-deposit-ledger.xlsx';
      const comparison='comparison-32-manifest-and-deposit-ledger.xlsx';
      const deduplicated='deduplicated-32-manifest-and-deposit-ledger.xlsx';
      const popup='.sheet-data-tool';
      const field=label=>popup+' [aria-label='+JSON.stringify(label)+']';
      const type=index=>popup+' select[data-data-split-type="'+index+'"]';
      const data='.document-ribbon-tabs [role=tab][aria-label="数据"]';
      const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
      const tableText=()=>evaluate(ui(popup+' .sheet-data-preview')+'?.textContent');
      const message=fragment=>until(()=>evaluate(ui(popup+' .sheet-data-status')+'?.textContent.includes('+JSON.stringify(fragment)+')'),fragment);
      const inputAt=ref=>popup+' [data-data-split-cell="'+ref+'"]';
      const edit=async()=>{
        await hit('edit XLSX grid mode','button.document-mode[aria-label="编辑"]');
        await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'editable worksheet toolbar');
      };
      const openTool=async name=>{
        await hit('active Data ribbon',data);
        await hit('open '+name,'[data-office-command='+JSON.stringify(name)+']');
        await until(()=>evaluate('Boolean('+ui(popup)+')'),'data tool preview');
      };
      const close=()=>click(field('关闭'));
      const waitStyle=()=>until(()=>evaluate('Boolean('+ui('[data-data-key-column="7"]')+')'),'duplicate key selection');
      const choices=values=>values.reduce((prior,[sel,value])=>prior.then(()=>valueOf(sel,value)),Promise.resolve());
      const reset=async()=>{ await toggleMax(false);await until(()=>evaluate('document.querySelectorAll(".dock").length > 1'),'restore dock layout') };
      await resize(1800,1020);
      await openOffice(original,'.worksheet-grid');
      await edit();
      await openTool('分列');
      const splitInput=(name,value)=>evaluate(`(()=>{
        const el=`+ui(field(name))+`;el.value=`+JSON.stringify(value)+`;el.dispatchEvent(new Event('input',{bubbles:true}));
      })()`);
      const splitPreview=async()=>{
        await splitInput('源范围','B5:B10');
        await click(field('下一步'));
        await until(()=>evaluate('Boolean('+ui(inputAt('B5'))+')'),'read source');
        if(!await evaluate(ui(field('逗号'))+'.checked'))await click(field('逗号'));
        await click(field('下一步'));
        await splitInput('目标首格','D5');
      };
      await splitPreview();
      await message('待分列行数 6');
      assert.match(await tableText(),/Dock, east/u);
      assert.match(await tableText(),/Gate "A"/u);
      assert.match(await tableText(),/line one\nline two/u);
      const revision=(await status()).revision;
      await splitInput('目标首格','D6');
      await message('I11');
      await click(field('完成'));
      await until(()=>evaluate('Boolean('+ui(popup+' [role=alertdialog]:not([hidden])')+')'),'confirm split overwrite');
      await click(field('否'));
      assert.equal((await status()).revision,revision);
      await openTool('分列');
      await splitInput('源范围','B12');
      await message('Unclosed quote');
      assert.equal((await status()).revision,revision);
      await splitPreview();
      await message('待分列行数 6');
      await valueOf(type(2),'number');
      await until(()=>evaluate(ui(inputAt('F5'))+'?.dataset.dataSplitKind === "number"'),'preview typed number');
      await valueOf(type(3),'date');
      await until(()=>evaluate(ui(inputAt('G5'))+'?.dataset.dataSplitKind === "date"'),'preview typed date');
      await valueOf(type(5),'logical');
      await until(()=>evaluate(ui(inputAt('I6'))+'?.dataset.dataSplitKind === "boolean"'),'preview typed boolean');
      await shot('xlsx-32-split-preview');
      await click(popup+' button[type=submit]');
      await until(()=>evaluate('Boolean('+ui(popup+' [role=alertdialog]:not([hidden])')+')'),'formatted output confirmation');
      await click(field('是'));
      await until(()=>evaluate('!'+ui(popup)),'split wizard closes');
      await gridValue('Inbound records','D5','00017');
      await gridValue('Inbound records','E5','Dock, east');
      await gridValue('Inbound records','H8','=2+3');
      await gridValue('Inbound records','J5','24.50');
      await saveDocument();
      const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
      let reopened = createXlsxDocumentSession32(original);
      const sheet=(session,index)=>[...session.ast().worksheets.values()][index];
      const cell=(session,index,ref)=>sheet(session,index).cells.find(item=>item.reference===ref);
      assert.equal(cell(reopened,0,'H8').formula,undefined);
      assert.equal(cell(reopened,0,'G5').content.kind,'date');

      await gridValue('Deposit ledger','B6','PK-17');
      await openTool('检查重复值');
      await valueOf(field('源范围'),'B6:B18');
      await message('重复值组数 4');
      assert.ok(await evaluate('Boolean('+ui(field('B18'))+')'));
      assert.ok(await evaluate('Boolean('+ui(field('B12'))+')'));
      const preInspect=(await status()).revision;
      await shot('xlsx-32-duplicate-inspection');
      await click(field('B7'));
      await until(()=>evaluate('Boolean('+ui('td[data-cell="B7"].worksheet-active-cell')+')'),'inspection links to a matching cell');
      assert.equal((await status()).revision,preInspect);

      await openTool('删除重复项');
      await valueOf(field('源范围'),'B5:H18');
      await waitStyle();
      await message('删除 0');
      for(const offset of [2,4,5,6,7]) {
        await click('[data-data-key-column="'+offset+'"]');
        await until(()=>evaluate('!'+ui('[data-data-key-column="'+offset+'"]')+'?.checked'),'exclude non-key column '+offset);
      }
      await message('删除 4');
      await shot('xlsx-32-selected-dedup-keys');
      await click(popup+' button[type=submit]');
      await waitForForm();
      await gridValue('Deposit ledger','C7','M. Dean');
      await gridValue('Deposit ledger','J6','132');
      await gridValue('Deposit ledger','A7','LINE-7');
      await saveDocument();
      reopened=createXlsxDocumentSession32(original);
      assert.equal(cell(reopened,1,'G7').formula.text,'E7*2+$K$3');
      assert.equal(sheet(reopened,1).cellPresentations.get('H7').resolvedStyle.fill.foreground.rgb,'FFFFF0CB');
      assert.equal(cell(reopened,1,'B15')?.content,undefined);
      await reset();
      await openOffice(comparison,'.worksheet-grid');
      await gridValue('Inbound records','J5','24.50');
      await reset();
      await openOffice(deduplicated,'.worksheet-grid');
      await gridValue('Deposit ledger','C7','M. Dean');
      await gridValue('Deposit ledger','J6','132');
      await reset();
      await resize(1280,900);
      passed('XLSX-E201','XLSX-E202','XLSX-E203');

      function createXlsxDocumentSession32(filename) {
        return createXlsxDocumentSession(filename,readFileSync(join(project,filename)));
      }
    }
    // XLSX-DATA-TOOLS-END
    // XLSX-RECORD-FORM-BEGIN
    {
      const master='xlsx-33-tide-transfer-record-form.xlsx';
      const reference='appended-33-tide-transfer-record-form.xlsx';
      const blocked='blocked-33-tide-transfer-record-form.xlsx';
      const form='.sheet-record-form';
      const control=label=>form+' [aria-label='+JSON.stringify(label)+']';
      const submit=form+' button[type=submit]';
      const value=label=>evaluate(ui(control(label))+'?.value');
      const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
      const message=(fragment)=>until(()=>evaluate(ui(form+' [role=status]')+'?.textContent.includes('+JSON.stringify(fragment)+')'),fragment);
      const edit=async()=>{
        await hit('record-form worksheet edit mode','button.document-mode[aria-label="编辑"]');
        await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'worksheet is editable');
      };
      const openForm=async range=>{
        await hit('record form Data ribbon','.document-ribbon-tabs [role=tab][aria-label="数据"]');
        await hit('open record form','[data-office-command="录入记录单"]');
        await until(()=>evaluate('Boolean('+ui(form)+')'),'record form opens');
        await valueOf(control('数据范围'),range);
        await click(control('读取区域'));
      };
      const set=async entries=>{for(const [name,value] of entries) await valueOf(control(name),value)};
      const reset=async()=>{await toggleMax(false); await until(()=>evaluate('document.querySelectorAll(".dock").length > 1'),'restore worksheet desktop layout')};
      const ready=label=>until(()=>evaluate('Boolean('+ui(control(label))+')'),'record field '+label);
      await resize(1780,1000);
      await openOffice(master,'.worksheet-grid');
      await edit();
      await gridValue('Intake staging','B5','00071');
      await openForm('B4:F6');
      await ready('Request ID');
      assert.equal(await evaluate(ui(control('Mass'))+'.type'),'number');
      assert.equal(await evaluate(ui(control('Scheduled'))+'.type'),'date');
      await click(control('上一条记录'));
      assert.equal(await value('Request ID'),'00072');
      assert.equal(await value('Processed'),'false');
      await click(control('新记录'));
      await set([['Request ID','00007'],['Mass','11.25'],['Processed','false'],['Scheduled','2026-02-03'],['Notes','Follow up on next shift']]);
      await shot('xlsx-33-plain-entry-form');
      await click(submit);
      await waitForForm();
      await gridValue('Intake staging','B7','00007');
      await gridValue('Intake staging','E7','2026-02-03');

      await gridValue('Tide transfer log','B7','00039');
      await openForm('C6');
      await ready('Manifest ID');
      assert.equal(await evaluate(ui(control('Charge'))+'.readOnly'),true);
      await click(control('上一条记录'));
      assert.equal(await value('Manifest ID'),'00039');
      assert.equal(await value('Charge'),'100');
      await click(control('新记录'));
      const record=[['Manifest ID','00044'],['Berth','East C'],['Received','2026-02-02'],
        ['Pallets','0'],['Released','false'],['Notes','Second shift\nSeals intact.']];
      await set(record);
      const revision=(await status()).revision;
      await click(submit);
      await message('Invalid pallets');
      assert.equal((await status()).revision,revision);
      assert.equal(await value('Manifest ID'),'00044');
      await valueOf(control('Pallets'),'7');
      await shot('xlsx-33-table-entry-form');
      await click(submit);
      await waitForForm();
      await gridValue('Tide transfer log','B8','00044');
      await gridValue('Tide transfer log','G8','$87.50');
      await gridValue('Tide transfer log','B9','TOTAL');
      await gridValue('Tide transfer log','E9','23');
      await gridValue('Tide transfer log','G9','$287.50');
      await saveDocument();

      const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
      const openSheet=(name,index)=>[...createXlsxDocumentSession(name,readFileSync(join(project,name))).ast().worksheets.values()][index];
      for (const name of [master,reference]) {
        const log=openSheet(name,0);
        const at=address=>log.cells.find(cell=>cell.reference===address);
        assert.equal(log.tables[0].range,'B4:H9');
        assert.equal(log.tables[0].totalsRowCount,1);
        assert.equal(at('G8').formula.text,'TideTransfer[@Pallets]*$K$2');
        assert.equal(at('F8').content.value,false);
        assert.equal(at('K5').content.value,287.5);
        assert.equal(at('G9').content.value,287.5);
      }
      assert.equal(openSheet(master,1).tables.length,0);
      if (savedChecklistSamples) copyFileSync(join(project,master),join(savedChecklistSamples,'xlsx-33-ui-appended.xlsx'));
      await reset();
      await openOffice(blocked,'.worksheet-grid');
      await edit();
      await openForm('C6');
      await ready('Manifest ID');
      await message('H9');
      assert.equal(await evaluate(ui(submit)+'.disabled'),true);
      assert.equal((await status()).dirty,false);
      await shot('xlsx-33-occupied-destination');
      await click(control('关闭'));
      await reset();
      await resize(1280,900);
      passed('XLSX-E207','XLSX-E208');
    }
    // XLSX-RECORD-FORM-END

    // XLSX-ANALYSIS-TOOLS-BEGIN
    {
      const master='xlsx-34-transfer-rollups-and-cleanup.xlsx';
      const expected='expected-34-transfer-rollups-and-cleanup.xlsx';
      const blocked='blocked-34-transfer-rollups-and-cleanup.xlsx';
      const panel='.sheet-analysis-tool';
      const control=name=>panel+' [aria-label='+JSON.stringify(name)+']';
      const previewCell=cell=>panel+' [data-analysis-cell='+JSON.stringify(cell)+']';
      const submit=panel+' button[type=submit]';
      const preValue=(cell,expected)=>until(()=>evaluate(ui(previewCell(cell))+'?.textContent === '+JSON.stringify(String(expected))),
        'preview '+cell+' equals '+String(expected));
      const previewText=(value)=>until(()=>evaluate(ui(panel+' [role=status]')+'?.textContent.includes('+JSON.stringify(value)+')'),value);
      const set=async (name,value)=>valueOf(control(name),value);
      const tick=name=>click(control(name));
      const fieldChecked=(index)=>panel+' [data-analysis-column="'+index+'"]';
      const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
      const keep=suffix=>{
        if (savedChecklistSamples) copyFileSync(join(project,master),join(savedChecklistSamples,'xlsx-34-ui-'+suffix+'.xlsx'));
      };
      const edit=async()=>{
        await hit('worksheet analysis mode','button.document-mode[aria-label="编辑"]');
        await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'editable worksheet analysis');
      };
      const openTool=async label=>{
        await hit('analysis Data ribbon','.document-ribbon-tabs [role=tab][aria-label="数据"]');
        await hit('open '+label,'[data-office-command='+JSON.stringify(label)+']');
        await until(()=>evaluate('Boolean('+ui(panel)+')'),label+' dialog');
      };
      const setSheet=async (index,name)=>{
        const select=control('来源工作表 '+index);
        const id=await evaluate('Array.from('+ui(select)+'.options).find(option=>option.textContent==='+JSON.stringify(name)+')?.value');
        assert.ok(id,'source worksheet '+name);
        await valueOf(select,id);
      };
      const configureConsolidation=async()=>{
        await set('目标首格','B5');
        await setSheet(1,'North run');
        await set('来源范围 1','B4:D7');
        await setSheet(2,"O'Keefe Wharf");
        await set('来源范围 2','E5:G8');
        await tick('使用首行标签');
        await tick('使用首列标签');
        await preValue('C6',19);
      };
      const reset=async()=>{await toggleMax(false);await until(()=>evaluate('document.querySelectorAll(".dock").length > 1'),'return from widened worksheet editor');};
      await resize(1800,1020);
      await openOffice(master,'.worksheet-grid');
      await edit();
      await gridValue('Route board','B5','Cedar');
      await openTool('分类汇总');
      await click(control('生成独立汇总报表'));
      await set('源范围','B4:F10');
      await set('目标首格','K5');
      await until(()=>evaluate('Boolean('+ui(fieldChecked(3))+')'),'available summary columns');
      await click(fieldChecked(3));
      await click(fieldChecked(4));
      await click(fieldChecked(2));
      await set('汇总方式','AVERAGE');
      await preValue('M9',6);
      await preValue('K15','Grand Total');
      await shot('xlsx-34-category-subtotals');
      await click(submit);
      await waitForForm();
      await gridValue('Route board','M15','7.00');
      await gridValue('Route board','N15','3.58');
      await saveDocument();
      keep('categorized');

      const before=(await state()).revision;
      await openTool('清理预览');
      await set('源范围','F4:F10');
      await tick('转为小写');
      await set('查找文本','--');
      await set('替换为','-');
      await tick('替换文本');
      await tick('将数字文本转为数值');
      await previewText('需清理 4');
      assert.equal(await evaluate(ui(panel+' [data-cleanup-cell="F5"] td:nth-child(3)')+'.textContent'),'ced-17');
      assert.equal(await evaluate(ui(panel+' [data-cleanup-cell="F10"] td:nth-child(3)')+'.textContent'),'4.5');
      assert.equal(await evaluate('Boolean('+ui(panel+' [data-cleanup-cell="F6"],'+panel+' [data-cleanup-cell="F9"]')+')'),false);
      await shot('xlsx-34-cleanup-preview');
      await click(control('F5'));
      await until(()=>evaluate('Boolean('+ui('td[data-cell="F5"].worksheet-active-cell')+')'),'cleanup review leads to the original cell');
      assert.equal((await state()).revision,before);

      await gridValue('Combined report','B2','Combined receiving report');
      await openTool('合并计算');
      await configureConsolidation();
      await preValue('D7',12);
      await preValue('B9','Delta');
      await shot('xlsx-34-category-consolidation');
      await click(submit);
      await waitForForm();
      await gridValue('Combined report','C6','19');
      await gridValue('Combined report','D7','12');
      await saveDocument();
      keep('label-consolidation');
      await openTool('合并计算');
      await set('目标首格','G5');
      await setSheet(1,'North run');
      await set('来源范围 1','C5:D7');
      await setSheet(2,"O'Keefe Wharf");
      await set('来源范围 2','F6:G8');
      await preValue('G5',16);
      await preValue('H6',15);
      await click(submit);
      await waitForForm();
      await gridValue('Combined report','H6','15');
      await saveDocument();
      keep('position-consolidation');

      const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
      const reopen=name=>createXlsxDocumentSession(name,readFileSync(join(project,name)));
      for (const sample of [master,expected]) {
        const [board,,,report]=[...reopen(sample).ast().worksheets.values()];
        const at=(sheet,ref)=>sheet.cells.find(cell=>cell.reference===ref);
        assert.equal(at(board,'M15').formula.text,'SUBTOTAL(1,M6:M14)');
        assert.equal(at(board,'M15').content.value,7);
        assert.equal(at(report,'C6').formula.text,"SUM('North run'!C5,'O''Keefe Wharf'!G7)");
        assert.equal(at(report,'C6').content.value,19);
        assert.equal(at(report,'H6').content.value,15);
      }
      await reset();
      await openOffice(blocked,'.worksheet-grid');
      await edit();
      await gridValue('Combined report','C6','Occupied output cell');
      await openTool('合并计算');
      await configureConsolidation();
      await previewText('C6');
      assert.ok(await evaluate(ui(submit)+'.disabled'));
      assert.equal((await state()).dirty,false);
      await click(control('关闭'));
      await reset();
      await resize(1280,900);
      passed('XLSX-E204','XLSX-E205','XLSX-E206');
    }
    // XLSX-ANALYSIS-TOOLS-END

    // XLSX-CLASSIC-ICONS-BEGIN
    {
      const name='xlsx-32b-classic-conditional-icons.xlsx';
      const rowSets=[
        '3Arrows','3ArrowsGray','3Flags','3TrafficLights1','3TrafficLights2','3Signs','3Symbols','3Symbols2',
        '4Arrows','4ArrowsGray','4RedToBlack','4Rating','4TrafficLights','5Arrows','5ArrowsGray','5Rating','5Quarters',
      ];
      const shapes=[
        ['arrow','arrow','arrow'],['arrow','arrow','arrow'],['flag','flag','flag'],['light','light','light'],['framedLight','framedLight','framedLight'],
        ['diamond','triangle','light'],['symbol','symbol','symbol'],['plainSymbol','plainSymbol','plainSymbol'],
        ['arrow','arrow','arrow','arrow'],['arrow','arrow','arrow','arrow'],['light','light','light','light'],
        ['rating','rating','rating','rating'],['light','light','light','light'],
        ['arrow','arrow','arrow','arrow','arrow'],['arrow','arrow','arrow','arrow','arrow'],
        ['rating','rating','rating','rating','rating'],['quarters','quarters','quarters','quarters','quarters'],
      ];
      await resize(1880,1030);
      await openOffice(name,'.worksheet-grid td[data-cell="B24"]');
      await until(()=>evaluate('Boolean('+ui('.worksheet-grid td[data-cell="L21"] .worksheet-conditional-icon')+')'),'rightmost icon tier');
      await shot('xlsx-32b-classic-icons');
      const motif=await evaluate(`(() => Object.fromEntries([...document.querySelectorAll('.worksheet-grid td[data-cell]')].map(cell=>{
        const icon=cell.querySelector('.worksheet-conditional-icon');
        if(!icon) return [cell.dataset.cell,null];
        const part=icon.firstElementChild, tag=icon.dataset.iconShape, css=getComputedStyle(part);
        return [cell.dataset.cell,{
          set:icon.dataset.iconSet, index:Number(icon.dataset.iconIndex), shape:tag,
          angle:icon.dataset.iconAngle, baseColor:icon.style.getPropertyValue('--worksheet-icon-color'),
          progress:icon.dataset.iconProgress, visual:css.clipPath, paint:css.backgroundImage,
          visible:part.getBoundingClientRect().height > 1 && part.getBoundingClientRect().width > 1,
          value:cell.querySelector('.worksheet-cell-text')?.textContent ?? null,
          bars:part.querySelectorAll('span[data-filled]').length, mark:part.textContent,
        }];
      })))()`);
      for(const [position,set] of rowSets.entries()) {
        const row=position+5;
        const count=Number(set[0]);
        const normal=Array.from({length:count},(_,index)=>motif[String.fromCharCode(66+index)+row]);
        const reverse=Array.from({length:count},(_,index)=>motif[String.fromCharCode(72+index)+row]);
        assert.deepEqual(normal.map(icon=>icon.shape),shapes[position],set);
        assert.equal(new Set(normal.map(icon=>JSON.stringify([icon.shape,icon.angle,icon.baseColor,icon.progress,icon.mark]))).size,count,set);
        for(const [index,icon] of normal.entries()) {
          assert.equal(icon.index,index,set);
          assert.equal(icon.set,set);
          assert.equal(icon.visible,true,set);
          assert.equal(icon.value,null,set);
          assert.ok(reverse[index],set+' reversed icon '+index+' missing');
          assert.equal(reverse[index].index,count-index-1,set);
          assert.equal(reverse[index].value,String(index*10),set);
        }
      }
      assert.deepEqual(['B13','C13','D13','E13'].map(cell=>motif[cell].angle),['180','135','45','0']);
      assert.equal(motif.B14.baseColor,motif.E14.baseColor);
      assert.deepEqual(['B15','C15','D15','E15'].map(cell=>motif[cell].baseColor),['#25282a','#9b9fa1','#ed9195','#c9352d']);
      assert.deepEqual(['B16','C16','D16','E16'].map(cell=>motif[cell].bars),[1,2,3,4]);
      assert.deepEqual(['B20','C20','D20','E20','F20'].map(cell=>motif[cell].bars),[0,1,2,3,4]);
      assert.deepEqual(['B23','C23','D23','E23','F23'].map(cell=>motif[cell].index),[0,1,1,1,2]);
      assert.equal(motif.J23.index,1);
      assert.equal(motif.J23.value,'80');
      for(const cell of ['B24','C24','E24']) assert.equal(motif[cell],null,cell);
      await hit('show icon printing preview','.document-reading-controls button[aria-label="打印预览"]');
      await until(()=>evaluate('Boolean('+ui('.sheet-paper-grid td[title="E13"] [data-icon-angle="0"]')+')'),'classic arrows preserve their shape in print');
      await until(()=>evaluate('Boolean('+ui('.sheet-paper-grid td[title="C10"] [data-icon-shape="triangle"]')+')'),'sign geometry survives print');
      await shot('xlsx-32b-classic-icons-print');
      passed('XLSX-R050');
      await toggleMax(false);
      await resize(1280,900);
    }
    // XLSX-CLASSIC-ICONS-END


    // Slide thumbnails, sections, outline and notes.
    {
      const name = 'pptx-14-sections-outline-and-notes.pptx';
      await openOffice(name, '.slide-surface[data-document-page="1"] .slide-shape');
      await hit('switch to one slide at a time', '.document-reading-controls button[aria-label="单页查看"]');
      await hit('open presentation thumbnails in reading mode', 'button[aria-label="幻灯片导航"]');
      const row = page => `.office-nav-item[data-slide-number="${page}"]`;
      const page = number => `.slide-surface[data-document-page="${number}"]:not([hidden])`;
      const active = number => evaluate(`${ui('.slide-picker')}?.value === '${number}' && Boolean(${ui(page(number))})`);
      await until(() => evaluate(ui(row(2) + ' .slide-surface .slide-shape') + ' !== null'), 'thumbnail paints the authored slide');
      await click(row(2));
      await until(() => active(2), 'clicking thumbnail two selects slide two');
      passed('PPTX-R004');
      const section = '.office-slide-section-title[aria-label="Calibration floor"]';
      await click(section);
      assert.ok(await evaluate(`${ui(section)}.getAttribute('aria-expanded') === 'false' && ${ui(row(2))}.parentElement.hidden`));
      assert.ok(await evaluate('!' + ui(row(5)) + '.parentElement.hidden'));
      passed('PPTX-R005');
      await click('.office-slide-nav-modes button[aria-label="大纲"]');
      await hit('native title placeholder rather than source part name', row(4) + '[aria-label="Report the observation"]');
      await until(() => active(4), 'outline title selects slide four');
      passed('PPTX-R006');
      await click('button[aria-label="显示讲者备注"]');
      const editor = '.office-notes:not([hidden]) textarea[aria-label="讲者备注"]';
      await until(() => evaluate(`${ui(editor)}?.readOnly && ${ui(editor)}.value.startsWith('Speaker note 4 / Report the observation.')`), 'notes pane follows selected native notes part');
      await hit('select the second native note paragraph', '.office-notes:not([hidden]) [data-note-paragraph="2"]');
      await until(() => evaluate(`(() => {
        const note = ${ui(editor)};
        return document.activeElement === note && note.value.slice(note.selectionStart, note.selectionEnd) ===
          'Use the station identifier to confirm the handoff.';
      })()`), 'notes pane focuses the selected native paragraph');
      passed('PPTX-R007');
      await evaluate(`${ui('.document-body')}.focus(); ${ui('.document-body')}.dispatchEvent(new KeyboardEvent('keydown', { key: 'PageUp', bubbles: true }));`);
      await until(() => active(3), 'Page Up selects the previous slide');
      const hidden = page(3) + '[data-hidden-slide]';
      await until(() => evaluate(`${ui(hidden)}?.getAttribute('aria-label') && getComputedStyle(${ui(hidden)}, '::after').content !== 'none'`), 'preview marks the hidden slide');
      passed('PPTX-R008');
      await evaluate(`${ui('.document-body')}.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true }));`);
      await until(() => active(4), 'Right Arrow selects the following slide');
      passed('PPTX-R009');
      await click('button.document-mode[aria-label="编辑"]');
      await until(() => evaluate(`${ui(editor)}?.readOnly === false`), 'notes are editable on the selected slide');
      await click('.office-slide-nav-modes button[aria-label="缩略图"]');
      assert.ok(await evaluate(`!${ui('.office-nav')}.hidden && ${ui(row(4) + ' .slide-surface')} !== null`));
      passed('PPTX-E032');
      assert.ok(await evaluate(ui(row(2)) + '.parentElement.hidden'));
      await click(section);
      assert.ok(await evaluate(`!${ui(row(2))}.parentElement.hidden && ${ui(section)}.getAttribute('aria-expanded') === 'true'`));
      passed('PPTX-E034');
      await click('.office-slide-nav-modes button[aria-label="大纲"]');
      assert.ok(await evaluate(`${ui(row(4))}.textContent.includes('Report the observation') && !${ui(row(4) + ' .slide-surface')}`));
      passed('PPTX-E033');
      const updated = 'Handoff verified from the editor.\nNext visit at 14:00.';
      await evaluate(`${ui(editor)}.focus(); ${ui(editor)}.select()`);
      await call('Input.insertText', { text: updated });
      await evaluate(`${ui(editor)}.blur()`);
      await saveDocument();
      const saved = Buffer.from(unzipSync(readFileSync(join(project, name)))['ppt/notesSlides/notesSlide4.xml']).toString();
      assert.match(saved, /Handoff verified from the editor\.[\s\S]*Next visit at 14:00\./u);
      passed('PPTX-E035');
      await shot('checklist-pptx-outline-and-notes');
      await toggleMax(false);
    }
    // End of slide navigation checks.

    for (const [name, nativeX, nativeY, id] of [
      ['layout-source.pptx', 1117600, 1524000, 'PPTX-R024'],
      ['master-source.pptx', 1523880, 1122480, 'PPTX-R025'],
    ]) {
      await openOffice(name, '.slide-surface[data-document-page="2"]');
      await valueOf('.slide-picker', '2');
      await until(() => evaluate(`Array.from(document.querySelectorAll('.slide-surface[data-document-page="2"] .slide-shape'))
        .some(shape => shape.textContent.trim() === 'Second page')`), 'render the selected slide with its inherited layout');
      const [slideText, left, top] = await evaluate(`(() => {
        const slide = ${ui('.slide-surface[data-document-page="2"]')};
        const title = [...slide.querySelectorAll('.slide-shape')].find(shape => shape.textContent.trim() === 'Second page');
        return [slide.textContent, parseFloat(title.style.left), parseFloat(title.style.top)];
      })()`);
      assert.match(slideText, /Second page/u);
      assert.doesNotMatch(slideText, /Click to edit Master|<#>/u);
      assert.ok(Math.abs(left - nativeX / 12192000 * 100) < 0.01);
      assert.ok(Math.abs(top - nativeY / 6858000 * 100) < 0.01);
      passed(id);
      await toggleMax(false);
    }
    await shot('checklist-pptx-layout');

    const guidanceDeck = 'pptx-10-saved-view-and-guides.pptx';
    const guideSlide = '.slide-surface[data-document-page="1"]';
    await openOffice(guidanceDeck, guideSlide);
    assert.equal(await evaluate('Boolean(' + ui(guideSlide + ' .office-slide-guide') + ')'), false);
    await click('button.document-mode[aria-label="编辑"]');
    await hit('slide tools for the native guides and grid', '[role=tab][aria-label="视图"]');
    const slideGrid = guideSlide + ' .office-slide-grid';
    const gridButton = 'button[aria-label="网格"]';
    await hit('show the slide grid', gridButton);
    await until(() => evaluate(`(() => {
      const grid = ${ui(slideGrid)};
      const [width, height] = grid.style.backgroundSize.split(' ').map(parseFloat);
      return getComputedStyle(grid).display === 'block' && Math.abs(width - 7.5) < .001 && Math.abs(height - 20 / 3) < .001;
    })()`), 'visible grid uses the authored horizontal and vertical spacing');
    await click(gridButton);
    await until(() => evaluate('getComputedStyle(' + ui(slideGrid) + ').display === "none"'), 'grid can be hidden again');
    passed('PPTX-E115');
    await click(gridButton);
    const verticalGuide = guideSlide + ' .office-slide-guide[data-orientation="vertical"]';
    assert.equal(await evaluate(ui(verticalGuide) + '.style.left'), '15%');
    await hit('choose the authored vertical guide to position', 'button[aria-label="设置参考线位置"]:not(:disabled)');
    await hit('use the current guide value', '[role=menuitem][aria-label="垂直 · 144 pt"]');
    await evaluate(`(() => {
      const input = ${ui('.form-popover input[aria-label="位置（pt）"]')};
      if (input.value !== '144') throw new Error('Guide form did not load the current coordinate');
      input.value = '168'; input.form.requestSubmit();
    })()`);
    await until(() => evaluate(ui(verticalGuide) + '?.style.left === "17.5%"'), 'guide moves to the edited point on the slide');
    await saveDocument();
    const guideParts = () => unzipSync(readFileSync(join(project, guidanceDeck)));
    assert.match(Buffer.from(guideParts()['ppt/viewProps.xml']).toString(), /<p:guide orient="vert" pos="1344"\s*\/>/u);
    passed('PPTX-E116');

    const guideId = await activeDocument();
    const movingShape = guideSlide + ' [data-slide-shape="5"]';
    const snapped = async () => (await host.runtime.dispatch('document.preview', { id: guideId })).content.presentation.slides[0].elements.find(item => item.id === '5').bounds;
    const initialBounds = await snapped();
    assert.equal(initialBounds.x, 3200400);
    const dragFrom = await evaluate(`(() => {
      const node = ${ui(movingShape)};
      const shape = node.getBoundingClientRect();
      const x = shape.x + shape.width / 2, y = shape.y + shape.height / 2;
      if (document.elementFromPoint(x, y)?.closest('[data-slide-shape]') !== node) throw new Error('QA shape is not visible');
      window.checklistSlideDrag = [];
      const watch = new AbortController();
      for (const type of ['pointerdown', 'pointermove', 'pointerup', 'pointercancel', 'gotpointercapture', 'lostpointercapture', 'dragstart']) {
        window.addEventListener(type, e => {
          const target = e.target instanceof Element ? e.target.closest('[data-slide-shape]')?.dataset.slideShape : undefined;
          window.checklistSlideDrag.push([type, e.clientX, e.clientY, e.buttons, target, node.isConnected, node.style.translate]);
          if (type === 'pointerup' || type === 'pointercancel') watch.abort();
        }, { capture: true, signal: watch.signal });
      }
      return { x, y, delta: (2133600 - 3200400) / 12192000 * node.closest('.slide-surface').getBoundingClientRect().width };
    })()`);
    const { x: dragX, y: dragY, delta } = dragFrom;
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', x: dragX, y: dragY, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: dragX - 9, y: dragY, buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: dragX + delta + 3, y: dragY, buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: dragX + delta + 3, y: dragY, button: 'left', clickCount: 1 });
    try {
      await until(async () => (await snapped()).x === 2133600, 'pointer drag near the guide snaps the left edge to the exact native coordinate');
    } catch (cause) {
      throw new Error(JSON.stringify({ dragFrom, events: await evaluate('window.checklistSlideDrag'), bounds: await snapped(),
        notice: await evaluate('document.querySelector("#notice")?.textContent') }), { cause });
    }
    assert.deepEqual(await snapped(), { ...initialBounds, x: 2133600 });
    await saveDocument();
    assert.match(Buffer.from(guideParts()['ppt/slides/slide1.xml']).toString(), /<a:off x="2133600" y="1965960"\s*\/>/u);
    passed('PPTX-E117');
    await shot('checklist-pptx-grid-guides');
    await readable('the slide keeps the moved shape when returning to the reader');
    assert.equal(await evaluate('Boolean(' + ui(guideSlide + ' .office-slide-guide') + ')'), false);
    await toggleMax(false);

    const portraitDeck = 'pptx-11-zoom-navigation.pptx';
    const portraitSlide = '.slide-surface[data-document-page="2"]';
    const controlsPortrait = '.slide-zoom-controls';
    await openOffice(portraitDeck, portraitSlide);
    await click('button.document-mode[aria-label="编辑"]');
    await hit('show the slide zoom controls in the View ribbon', '[role=tab][aria-label="视图"]');
    await until(() => evaluate('Boolean(' + ui('.slide-picker') + ' && ' + ui(controlsPortrait) + ')'), 'the slide editing navigation is ready');
    await valueOf('.slide-picker', '2');
    await until(() => evaluate('!' + ui(portraitSlide) + '.hidden'), 'show the second slide in single-page editing');
    const slideGeometry = () => evaluate(`(() => {
      const viewport = ${ui('.document-body')};
      const frame = viewport.getBoundingClientRect();
      const room = getComputedStyle(viewport);
      const b = ${ui(portraitSlide)}.getBoundingClientRect();
      return { width: b.width, height: b.height,
        roomWidth: viewport.clientWidth - parseFloat(room.paddingLeft) - parseFloat(room.paddingRight),
        roomHeight: viewport.clientHeight - parseFloat(room.paddingTop) - parseFloat(room.paddingBottom),
        anchor: [(frame.left + viewport.clientWidth / 2 - b.left) / b.width, (frame.top + viewport.clientHeight / 2 - b.top) / b.height] };
    })()`);
    const widthFit = controlsPortrait + ' button[aria-label="适应宽度"]';
    await click(widthFit);
    let layout = await slideGeometry();
    assert.ok(Math.abs(layout.width - layout.roomWidth) < 1 && layout.height > layout.roomHeight);
    passed('PPTX-R010');
    await click(controlsPortrait + ' button[aria-label="适应整页"]');
    layout = await slideGeometry();
    assert.ok(Math.abs(layout.height - layout.roomHeight) < 1 && layout.width < layout.roomWidth);
    passed('PPTX-R011');
    await click(controlsPortrait + ' button[aria-label="原始大小"]');
    layout = await slideGeometry();
    assert.ok(Math.abs(layout.width - 864) < 1 && Math.abs(layout.height - 1152) < 1);
    passed('PPTX-R012');
    const slideZoom = controlsPortrait + ' input[data-zoom]';
    await valueOf(slideZoom, '170%');
    await evaluate(`(() => {
      const viewport = ${ui('.document-body')};
      viewport.scrollLeft = (viewport.scrollWidth - viewport.clientWidth) * .34;
      viewport.scrollTop = (viewport.scrollHeight - viewport.clientHeight) * .54;
    })()`);
    const anchor = (await slideGeometry()).anchor;
    await valueOf(slideZoom, '220%');
    layout = await slideGeometry();
    assert.ok(Math.abs(layout.width - 864 * 2.2) < 1);
    assert.ok(layout.anchor.every((coordinate, axis) => Math.abs(coordinate - anchor[axis]) < .005));
    assert.equal(await evaluate(ui('.slide-picker') + '.value'), '2');
    passed('PPTX-R013');
    await click(widthFit);
    await resize(1050, 825);
    await until(async () => {
      const narrowed = await slideGeometry();
      return Math.abs(narrowed.width - narrowed.roomWidth) < 1 && narrowed.width < 1000
        && await evaluate(ui('.slide-picker') + '?.value === "2"');
    }, 'the selected slide stays selected while the editor dock gets narrower');
    passed('PPTX-R015');
    await shot('checklist-pptx-zoom-portrait');
    await resize(1280, 900);
    await until(() => evaluate('innerWidth === 1280'), 'restore the wide slide editor');
    await readable('the zoomed slide goes back to the reader');
    await toggleMax(false);

    const { checkPptxTextSearchDesktop } = await import('./check-pptx-text-search-desktop.mjs');
    if (!pptxScenarios.includes(checkPptxTextSearchDesktop)) {
      await checkPptxTextSearchDesktop(pptxDesktopContext);
    }

    await openOffice('pptx-07-tables-and-charts.pptx', '.slide-picker');
    await valueOf('.slide-picker', '2');
    await click('button.document-mode[aria-label="编辑"]');
    const shape = '.slide-surface[data-document-page="2"] [data-slide-shape]:has(.office-chart)';
    await hit('editable native chart object', shape);
    await hit('contextual chart tab', '[role=tab][aria-label="图表工具"]');
    await hit('edit the embedded chart source', 'button[aria-label="编辑图表数据"]:not(:disabled)');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      const name = form.querySelector('input[aria-label="系列 1 · 名称"]');
      const firstValue = form.querySelector('input[aria-label="系列 1 · 数值 · 1"]');
      name.value = 'Desktop readings';
      firstValue.value = '137';
      form.requestSubmit();
    })()`);
    const chartId = await activeDocument();
    await until(async () => {
      const { content } = await host.runtime.dispatch('document.preview', { id: chartId });
      return content.presentation.slides[1].elements.find(item => item.type === 'chart').series[0].values[0] === 137;
    }, 'embedded chart edited through the ribbon');
    await saveDocument();
    const deck = unzipSync(readFileSync(join(project, 'pptx-07-tables-and-charts.pptx')));
    const sourceChart = Buffer.from(deck['ppt/slides/charts/chart1.xml']).toString();
    assert.ok(sourceChart.includes('Desktop readings') && sourceChart.includes('<c:v>137</c:v>'));
    assert.ok(Buffer.from(unzipSync(deck['ppt/embeddings/fixture-chart-1.xlsx'])['xl/worksheets/sheet1.xml']).includes('>137</'));
    passed('PPTX-E245', 'PPTX-E246');
    await click('button.document-mode[aria-label="只读"]');
    await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'return edited PowerPoint to read mode');
    await toggleMax(false);

    const openShow = async name => {
      await openOffice(name, '.slide-surface[data-document-page="1"]');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('PowerPoint show ribbon', '[role=tab][aria-label="放映"]');
    };
    const showContains = text => until(() => evaluate(ui('.office-slideshow[open] .office-slideshow-stage') + '?.textContent.includes('
      + JSON.stringify(text) + ')'), 'show plays ' + text);
    const showNext = () => click('.office-slideshow[open] .office-slideshow-controls button[aria-label="下一页"]');
    const closeShow = () => click('.office-slideshow[open] .office-slideshow-controls button[aria-label="关闭"]');
    {
      const name = 'pptx-15-section-organization.pptx';
      await openOffice(name, '.slide-surface[data-document-page="1"]');
      await click('button.document-mode[aria-label="编辑"]');
      const home = '[role=tab][aria-label="开始"]';
      const show = '[role=tab][aria-label="放映"]';
      const slideRow = title => `.office-nav .office-nav-item[aria-label^="${title}"]`;
      const choose = async title => {
        await hit('select ' + title, slideRow(title));
        await until(() => evaluate(ui(slideRow(title)) + '?.getAttribute("aria-current") === "page"'), title + ' is current');
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      const startShow = async () => {
        await hit('open the presentation tools', show);
        await hit('play original slide order', 'button[aria-label="从头放映"]');
        await showContains('Arrival checks');
        await showNext();
      };
      await hit('show the slide organization tools', home);
      await choose('Survey the gate');
      await hit('hide the selected slide', 'button[aria-label="隐藏幻灯片"]:not(:disabled)');
      await until(() => evaluate(`Boolean(${ui(slideRow('Survey the gate') + ' [data-hidden-slide]')})`), 'the thumbnail marks the hidden slide');
      await startShow();
      await showContains('Configure test channel');
      await closeShow();
      passed('PPTX-E049');
      await click(home);
      await choose('Survey the gate');
      await hit('unhide the selected slide', 'button[aria-label="取消隐藏幻灯片"]:not(:disabled)');
      await until(() => evaluate(`!${ui(slideRow('Survey the gate') + ' [data-hidden-slide]')}`), 'the thumbnail drops the hidden marker');
      await startShow();
      await showContains('Survey the gate');
      await closeShow();
      passed('PPTX-E050');
      await click(home);
      await choose('Survey the gate');
      const headings = () => evaluate(`Array.from(document.querySelectorAll('.office-nav .office-slide-section-title'), item => item.getAttribute('aria-label'))`);
      const group = caption => evaluate(`Array.from(${ui('.office-nav .office-slide-section-title[aria-label="' + caption + '"]')}?.nextElementSibling?.children ?? [],
        item => item.getAttribute('aria-label').split(' · ')[0])`);
      const check = async (read, expected, label) => until(async () => JSON.stringify(await read()) === JSON.stringify(expected), label);
      const sectionMenu = label => hit('open section menu', 'button[aria-label="管理分节"]:not(:disabled)')
        .then(() => hit(label, '[role=menuitem][aria-label="' + label + '"]'));
      const setName = async value => {
        await evaluate(`(() => {
          const input = ${ui('.form-popover input[aria-label="节名称"]')};
          input.value = ${JSON.stringify(value)}; input.form.requestSubmit();
        })()`);
        await waitForForm();
      };
      await hit('split the selected section', 'button[aria-label="新建分节"]');
      await setName('Prep bay');
      await check(headings, ['Intake', 'Prep bay', 'Calibration', 'Review'], 'new section splits the original section in the navigation pane');
      assert.deepEqual(await group('Intake'), ['Arrival checks']);
      assert.deepEqual(await group('Prep bay'), ['Survey the gate']);
      passed('PPTX-E051');
      await sectionMenu('重命名分节');
      await setName('Preparation');
      await check(headings, ['Intake', 'Preparation', 'Calibration', 'Review'], 'renamed section retains its original slide');
      assert.deepEqual(await group('Preparation'), ['Survey the gate']);
      passed('PPTX-E052');
      await sectionMenu('分节下移');
      await check(headings, ['Intake', 'Calibration', 'Preparation', 'Review'], 'section reorder moves its slides');
      assert.equal(await evaluate(ui(slideRow('Survey the gate')) + '.dataset.slideNumber'), '4');
      assert.equal(await evaluate(ui(slideRow('Survey the gate')) + '.getAttribute("aria-current")'), 'page');
      passed('PPTX-E053');
      await sectionMenu('合并到上一节');
      await check(() => group('Calibration'), ['Configure test channel', 'Verify the new channel', 'Survey the gate'], 'merged section lists all native slide identities');
      assert.deepEqual(await headings(), ['Intake', 'Calibration', 'Review']);
      passed('PPTX-E054');
      const dropMark = await evaluate(`(() => {
        const source = ${ui(slideRow('Survey the gate'))};
        const target = ${ui(slideRow('Record the handoff'))};
        const dataTransfer = new DataTransfer();
        const fire = (node, name) => node.dispatchEvent(new DragEvent(name, { dataTransfer, bubbles: true, cancelable: true }));
        fire(source, 'dragstart'); fire(target, 'dragover');
        const mark = target.dataset.slideDrop;
        fire(target, 'drop'); fire(source, 'dragend');
        return mark;
      })()`);
      assert.equal(dropMark, 'after');
      await check(() => group('Review'), ['Record the handoff', 'Survey the gate', 'Release the station'], 'dropping a thumbnail moves the actual slide into its destination section');
      assert.equal(await evaluate(ui(slideRow('Survey the gate')) + '.getAttribute("aria-current")'), 'page');
      passed('PPTX-E047');
      await hit('show the new slide layouts', 'button[aria-label="新建幻灯片选项"]');
      await hit('insert the layout chosen from the source package', '[role=menuitem][aria-label="Title Only"]');
      const rowSix = '.office-nav .office-nav-item[data-slide-number="6"]';
      await hit('select the inserted blank slide', rowSix + ':not([aria-label="Release the station"])');
      const layout = 'button[aria-label="版式"]';
      await hit('inspect the layout of the added slide', layout);
      await until(() => evaluate(`Boolean(${ui('.office-slide-layout-current[aria-label="Title Only"]')}) && ${ui(rowSix)}?.getAttribute('aria-current') === 'page'`), 'new slide actually uses the chosen layout');
      await click('.office-slide-layout-current');
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      passed('PPTX-E045');
      await hit('remove the selected slide', 'button[aria-label="删除幻灯片"]:not(:disabled)');
      await check(() => group('Review'), ['Record the handoff', 'Survey the gate', 'Release the station'], 'deleted slide is removed from the section and page list');
      await saveDocument();
      const deck = unzipSync(readFileSync(join(project, name)));
      assert.match(Buffer.from(deck['ppt/presentation.xml']).toString(), /id="paper-copy"/u);
      assert.ok(!deck['ppt/slides/slide7.xml'], 'inserted slide part was removed when the slide was deleted');
      passed('PPTX-E048');
      await shot('checklist-pptx-section-organization');
      await toggleMax(false);
    }
    for (const [theme, color] of [['source', '21, 96, 130'], ['destination', '79, 129, 189']]) {
      const name = 'reuse-slides-' + theme + '.pptx';
      const canvas = '.document-body .slide-surface[data-document-page="2"]:not([hidden])';
      await openOffice(name, '.slide-surface[data-document-page="1"]');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open slide import tools', '[role=tab][aria-label="开始"]');
      await hit('open the new slide menu', 'button[aria-label="新建幻灯片选项"]');
      await hit('choose slides from another native deck', '[role=menuitem][aria-label="从文稿插入幻灯片"]');
      await waitForFolder(project);
      const source = pickerRow(join(project, 'pptx-16-cross-file-slide-import.pptx'));
      await until(() => evaluate(`Boolean(${source})`), 'file picker lists the actual source presentation');
      await evaluate(`${source}.click(); ${pickerButton('确认')}.click()`);
      await until(() => evaluate(`!${pathPicker}`), 'import file dialog closes successfully');
      const gallery = '.office-slide-import-dialog[open]';
      const themeControl = gallery + ' select[aria-label="主题"]';
      await until(() => evaluate(`Boolean(${ui(themeControl)})`), 'source thumbnail picker shows the theme choices');
      await valueOf(themeControl, theme);
      for (const page of [1, 2]) await hit('select source slide ' + page, gallery + ` [data-import-slide-number="${page}"]`);
      await hit('insert two selected source slides', gallery + ' button[aria-label="插入"]:not(:disabled)');
      const selector = '.office-nav .office-nav-item[aria-label="Source control desk"][aria-current=page]';
      await until(() => evaluate(`Boolean(${ui(selector)}) && ${ui(canvas)}?.textContent.includes('Source control desk')`), 'the first copied slide is selected in the actual presentation');
      await until(() => evaluate(`Array.from(${ui(canvas)}?.querySelectorAll('.slide-shape, .office-slide-geometry > path') ?? [])
        .some(shape => {
          const style = getComputedStyle(shape);
          return style.backgroundColor === 'rgb(${color})' || style.fill === 'rgb(${color})';
        })`), theme + ' theme paints the swatch on the imported slide');
      await saveDocument();
      passed(theme === 'source' ? 'PPTX-E056' : 'PPTX-E057');
      if (theme === 'source') {
        await readable('open inserted slides in reading mode');
        const action = canvas + ' .office-slide-link[aria-label="Open handoff record"]';
        await hit('follow the re-mapped imported shape hyperlink', action);
        await until(() => evaluate(`${ui('.slide-picker')}?.value === '3' && ${ui('.document-body .slide-surface[data-document-page="3"]:not([hidden])')}?.textContent.includes('Handoff record')`), 'the copied slide links to its new destination page');
        passed('PPTX-E055', 'PPTX-E058');
        await shot('checklist-pptx-import-source-theme');
      } else {
        await hit('return to the first slide to empty its original section', '.office-nav .office-nav-item[data-slide-number="1"]');
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
        await hit('create a section from the first slide', 'button[aria-label="新建分节"]');
        const sectionName = '.form-popover input[aria-label="节名称"]';
        await evaluate(`${ui(sectionName)}.value = 'Intake slides'; ${ui(sectionName)}.form.requestSubmit()`);
        await waitForForm();
        const empty = '.office-nav .office-slide-section-title[aria-label="Intake"]';
        await hit('select the original section after moving its last slide', empty);
        await until(() => evaluate(`${ui(empty)}?.getAttribute('aria-current') === 'true' && ${ui(empty)}.nextElementSibling.hidden`), 'empty section is independently selectable');
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
        await hit('manage the empty section independently', 'button[aria-label="管理分节"]:not(:disabled)');
        await hit('rename the selected empty section', '[role=menuitem][aria-label="重命名分节"]');
        assert.equal(await evaluate(`${ui(sectionName)}.value`), 'Intake');
        await evaluate(`${ui(sectionName)}.value = 'Empty intake'; ${ui(sectionName)}.form.requestSubmit()`);
        await waitForForm();
        await until(() => evaluate(`Boolean(${ui('.office-nav .office-slide-section-title[aria-label="Empty intake"][aria-current=true]')})`), 'selected section identity persists after native rename and re-render');
        await saveDocument();
        await shot('checklist-pptx-empty-section');
      }
      await toggleMax(false);
    }
    {
      const name = 'pptx-17-master-layout-design.pptx';
      await openOffice(name, '.slide-surface[data-document-page="1"]');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open the slide view controls', '[role=tab][aria-label="视图"]');
      await hit('begin master design', 'button[aria-label="幻灯片母版"]:not(:disabled)');
      const row = (name, kind = 'layout') => '.office-master-nav [data-master-kind="' + kind + '"][aria-label="' + name + '"]';
      const expectElement = async (selector, description) => until(() => evaluate(`Boolean(${ui(selector)})`), description);
      const activeDesign = (name, kind) => row(name, kind) + '[aria-current=page]';
      const chooseDesign = async (caption, kind) => {
        await hit('select ' + caption, row(caption, kind));
        await expectElement(activeDesign(caption, kind), caption + ' is selected in the design view');
      };
      const control = label => 'button[aria-label="' + label + '"]:not(:disabled)';
      const input = label => '.form-popover input[aria-label="' + label + '"]';
      const nameDesign = async (action, label, name) => {
        await hit(action, control(action));
        await evaluate(`(() => { const field = ${ui(input(label))}; field.value = ${JSON.stringify(name)}; field.form.requestSubmit() })()`);
        await waitForForm();
      };
      const layoutCanvas = '.office-master-paper[aria-label="版式画布"]';
      const deckId = await activeDocument();
      const previewDeck = async () => (await host.runtime.dispatch('document.preview', { id: deckId, view: 'workbench' })).content.presentation;
      await expectElement(activeDesign('Dispatch master', 'master'), 'the current slide’s real master opens by identity');
      await expectElement('.office-master-paper[aria-label="母版画布"] .slide-shape', 'the native master and its placeholders render');
      assert.equal(await evaluate(ui('button[aria-label="删除母版"]') + '.disabled'), true);
      await nameDesign('新增母版', '母版名称', 'Night shift master');
      await chooseDesign('Night shift master', 'master');
      passed('PPTX-E060');
      await nameDesign('重命名母版', '母版名称', 'Night shift design');
      await expectElement(activeDesign('Night shift design', 'master'), 'rename preserves the active native master');
      passed('PPTX-E062');
      await hit('set the unused master preservation flag', control('保留母版'));
      await expectElement(control('保留母版') + '[aria-pressed=true]', 'preserved native master control remains selected');
      passed('PPTX-E064');
      await nameDesign('复制母版', '母版名称', 'Shift backup');
      await chooseDesign('Shift backup', 'master');
      passed('PPTX-E061');
      await hit('delete only the unused copy', control('删除母版'));
      await until(() => evaluate(`!${ui(row('Shift backup', 'master'))}`), 'the unused copied master is gone');
      passed('PPTX-E063');
      await chooseDesign('Calibration master', 'master');
      await nameDesign('新增版式', '版式名称', 'Calibration chart');
      await chooseDesign('Calibration chart');
      passed('PPTX-E065');
      await hit('move its declaration before the previous layout', control('版式上移'));
      await until(() => evaluate(`${ui(activeDesign('Calibration chart'))}?.nextElementSibling?.getAttribute('aria-label') === 'Calibration worksheet'`),
        'the native layout declaration is shown in the new order');
      passed('PPTX-E066');
      await nameDesign('重命名版式', '版式名称', 'Calibration diagram');
      await expectElement(activeDesign('Calibration diagram'), 'layout remains selected after rename');
      await expectElement(layoutCanvas, 'selected native layout is shown as the master view canvas');
      passed('PPTX-E067');
      await hit('add a native layout placeholder', control('添加占位符'));
      await evaluate(`(() => { const form = ${ui('.form-popover form')};
        form.querySelector('select').value = 'body';
        for (const [index, value] of ['32','56','270','175'].entries()) form.querySelectorAll('input')[index].value = value;
        form.requestSubmit();
      })()`);
      await waitForForm();
      await expectElement(layoutCanvas + ' .office-master-placeholder[data-placeholder-type="body"]', 'native body placeholder appears on the layout');
      passed('PPTX-E069');
      await hit('select the new placeholder on the page', layoutCanvas + ' .office-master-placeholder[data-placeholder-type="body"]');
      await hit('edit its native placeholder bounds and type', control('调整占位符'));
      await evaluate(`(() => { const form = ${ui('.form-popover form')};
        form.querySelector('select').value = 'chart';
        for (const [index, value] of ['130','170','370','150'].entries()) form.querySelectorAll('input')[index].value = value;
        form.requestSubmit();
      })()`);
      await waitForForm();
      const chart = layoutCanvas + ' .office-master-placeholder[data-placeholder-type="chart"][aria-pressed=true]';
      await expectElement(chart, 'placeholder type change retains selection by native shape ID');
      await until(async () => {
        const deck = await previewDeck();
        const design = deck.layouts.find(part => part.name === 'Calibration diagram');
        const expected = 1651000 / deck.slideSize.width * 100;
        return design?.elements[0]?.bounds.x === 1651000 && await evaluate(
          `Math.abs(parseFloat(${ui(chart)}.style.left) - ${expected}) < .01`);
      }, 'new placeholder position moves in both the native model and canvas');
      passed('PPTX-E070', 'PPTX-E071');
      await shot('checklist-pptx-master-layout-design');
      await chooseDesign('Calibration worksheet');
      await hit('delete the unused selected layout', control('删除版式'));
      await until(() => evaluate(`!${ui(row('Calibration worksheet'))}`), 'the unused layout row disappears');
      passed('PPTX-E068');
      await chooseDesign('Dispatch master', 'master');
      await hit('edit the selected master font scheme', control('母版字体方案'));
      await evaluate(`(() => { const form = ${ui('.form-popover form')};
        form.querySelector('input[aria-label="字体方案名称"]').value = 'Shift typography';
        form.querySelector('input[aria-label="标题西文字体"]').value = 'Georgia';
        form.querySelector('input[aria-label="正文西文字体"]').value = 'Arial';
        form.requestSubmit();
      })()`);
      await waitForForm();
      await hit('close master design and return to slides', control('关闭母版视图'));
      await expectElement('.slide-surface[data-document-page="1"]:not([hidden])', 'master close restores the original selected page');
      passed('PPTX-E059');
      await until(() => evaluate(`Array.from(${ui('.slide-surface[data-document-page="1"]:not([hidden])')}?.querySelectorAll('.slide-shape span') ?? [])
        .some(node => node.textContent === 'Arrival checks' && getComputedStyle(node).fontFamily.includes('Georgia'))`),
        'the selected slide theme resolves its heading font in the actual canvas');
      passed('PPTX-E072');
      await hit('open current slide layout controls', '[role=tab][aria-label="开始"]');
      const before = await previewDeck();
      assert.equal(before.slides[0].directElements[0].transformExplicit, true);
      await hit('reset the selected slide placeholder to its layout', control('重置占位符位置'));
      await until(async () => {
        const deck = await previewDeck();
        const title = deck.slides[0].elements[0];
        const selector = '.slide-surface[data-document-page="1"]:not([hidden]) [data-slide-shape="' + title.id + '"]';
        const expected = title.bounds.x / deck.slideSize.width * 100;
        return deck.slides[0].directElements[0].transformExplicit === false && title.text === 'Arrival checks'
          && await evaluate(`Math.abs(parseFloat(${ui(selector)}?.style.left) - ${expected}) < .01`);
      }, 'the authored direct transform is gone while the slide title persists');
      passed('PPTX-E074');
      const choice = before.layouts.find(layout => layout.name === 'Title and Content' && layout.master.name === 'Dispatch master');
      await hit('open the layout gallery', 'button[aria-label="版式"]');
      await hit('choose the Dispatch master layout thumbnail', '.office-slide-layout-option[data-layout-part=' + JSON.stringify(choice.partPath) + ']');
      await until(async () => {
        const deck = await previewDeck();
        return deck.slides[0].layout.partPath === choice.partPath && deck.slides[0].elements[0].text === 'Arrival checks';
      }, 'choosing a different layout modifies the selected slide’s relationship');
      await saveDocument();
      passed('PPTX-E073');
      await toggleMax(false);
    }
    // PPTX-CANVAS-BEGIN
    {
      const name = 'pptx-18-canvas-geometry-and-groups.pptx';
      const paper = (page = 1) => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      await until(() => evaluate(`Boolean(${ui('.file-row[aria-label="' + name + '"]')})`), 'PPTX canvas sample in the file tree');
      await openOffice(name, paper());
      await click('button.document-mode[aria-label="编辑"]');
      const deckId = await activeDocument();
      const deck = async () => (await host.runtime.dispatch('document.preview', { id: deckId, view: 'workbench' })).content.presentation;
      const models = async (page = 1) => (await deck()).slides[page - 1].elements;
      const original = await models();
      const names = ['Intake gate', 'Process check', 'Release bay'];
      const ids = names.map(name => original.find(shape => shape.name === name).id);
      const [intake] = ids;
      const node = (id, page = 1) => paper(page) + ' [data-slide-shape="' + id + '"]';
      const source = async () => (await models()).find(shape => shape.id === intake);
      const visible = selector => evaluate(`Boolean(${ui(selector)})`);
      const tab = name => hit(name, '[role=tab][aria-label="' + name + '"]');
      const control = name => 'button[aria-label="' + name + '"]:not(:disabled)';
      const action = name => hit(name, control(name));
      const menu = async (name, choice) => { await action(name); await hit(choice, '[role=menuitem][aria-label="' + choice + '"]:not(:disabled)') };
      const selected = (page = 1) => evaluate(`Array.from(${ui(paper(page))}?.querySelectorAll('[data-slide-shape].office-active-object') ?? [],
        item => item.dataset.slideShape)`);
      const choose = async id => { await hit('select ' + id, node(id)); await until(async () => (await selected()).includes(id), 'the intended drawing is selected') };
      const waitObject = async (predicate, caption) => until(async () => predicate(await source()), caption);
      const slideIds = async () => (await models()).map(shape => shape.id);
      const closeSide = () => hit('close the canvas side pane', '.office-properties:not([hidden]) ' + control('关闭窗格'));
      const geometry = label => '.office-slide-geometry input[aria-label="' + label + '"]';
      const expectGeometry = (label, value) => until(() => evaluate(`Math.abs(${ui(geometry(label))}?.valueAsNumber - ${value}) < .001`),
        'the position and size pane reflects the fresh slide revision');
      const drag = async (from, to) => {
        await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
        await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, buttons: 1 });
        await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
      };
      const nudge = () => evaluate(`(() => {
        const shape = ${ui(node(intake))}; shape.focus({ preventScroll: true });
        shape.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true }));
      })()`);
      await until(() => visible(node(intake)), 'editable canvas shape appears');
      await mouseClick(node(intake));
      await until(async () => (await selected()).join() === intake, 'a real pointer click selects one native drawing');
      passed('PPTX-E089');
      {
        const at = await mousePoint(node(intake));
        for (const clickCount of [1, 2]) {
          await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount });
          await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount });
        }
        const editor = node(intake) + ' textarea.document-inline-input';
        await until(() => visible(editor), 'double click opens the existing text box inline');
        await pressEnter(editor, 'Intake north');
        await until(() => evaluate(`${ui(node(intake))}?.textContent === 'Intake north'`), 'native text update reloads in the drawing');
        passed('PPTX-E092');
      }
      const beforeNudge = (await source()).bounds.x;
      await nudge();
      await waitObject(shape => shape.bounds.x === beforeNudge + 12700, 'one arrow moves by one point');
      await tab('视图');
      await action('属性窗格');
      const checkedX = (beforeNudge + 12700) / 12700;
      await expectGeometry('左（pt）', checkedX);
      passed('PPTX-E093');
      for (const [label, key, points] of [['左（pt）', 'x', 85.5], ['上（pt）', 'y', 156.25],
        ['宽（pt）', 'width', 157.5], ['高（pt）', 'height', 61.125]]) {
        await valueOf(geometry(label), points);
        await waitObject(shape => shape.bounds[key] === Math.round(points * 12700), 'the precise position or size is in the source model');
        await expectGeometry(label, points);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      }
      passed('PPTX-E094', 'PPTX-E095');
      const handle = node(intake) + ' button[data-direction=se]';
      let last = (await source()).bounds;
      let at = await mousePoint(handle);
      await drag(at, { x: at.x + 22, y: at.y + 16 });
      await waitObject(shape => shape.bounds.width > last.width && shape.bounds.height > last.height
        && shape.bounds.x === last.x && shape.bounds.y === last.y, 'dragging the control point resizes about the fixed corner');
      await expectGeometry('宽（pt）', (await source()).bounds.width / 12700);
      passed('PPTX-E096');
      await action('锁定宽高比');
      await until(() => visible('.office-slide-geometry ' + control('锁定宽高比') + '[aria-pressed=true]'), 'the loaded ratio lock is shown');
      last = (await source()).bounds;
      at = await mousePoint(handle);
      await drag(at, { x: at.x + 24, y: at.y + 4 });
      await waitObject(shape => shape.locks.noChangeAspect && shape.bounds.width > last.width
        && Math.abs(shape.bounds.height - last.height * shape.bounds.width / last.width) <= 1, 'resize preserves the saved ratio');
      await expectGeometry('宽（pt）', (await source()).bounds.width / 12700);
      passed('PPTX-E097');
      await closeSide();
      await tab('对象格式');
      await action('旋转');
      await evaluate(`(() => { const input = ${ui('.form-popover input[aria-label="角度"]')}; input.value = '18.375'; input.form.requestSubmit() })()`);
      await waitForForm();
      await waitObject(shape => shape.rotation === 18.375, 'fractional rotation is kept in the native object');
      passed('PPTX-E098');
      for (const [label, prop, id] of [['水平翻转', 'flipHorizontal', 'PPTX-E099'], ['垂直翻转', 'flipVertical', 'PPTX-E100']]) {
        await action(label);
        await until(() => visible(control(label) + '[aria-pressed=true]'), 'the flip control reflects native saved geometry');
        assert.equal((await source())[prop], true);
        passed(id);
      }
      await action('选择窗格');
      const row = '.office-slide-object-row[data-slide-object="' + intake + '"]';
      await hit('rename the current object in the selection pane', row + ' ' + control('重命名对象'));
      await evaluate(`(() => { const input = ${ui('.form-popover input[aria-label="对象名称"]')}; input.value = 'Intake north marker'; input.form.requestSubmit() })()`);
      await waitForForm();
      await until(() => visible(row + ' button[aria-label="Intake north marker"]'), 'selection pane reads the renamed native object');
      passed('PPTX-E101');
      const beforeLock = (await source()).bounds;
      await hit('lock the object position', row + ' ' + control('锁定对象位置'));
      await until(() => visible(row + ' ' + control('锁定对象位置') + '[aria-pressed=true]'), 'the position lock is checked');
      await nudge();
      assert.deepEqual((await source()).bounds, beforeLock);
      passed('PPTX-E102');
      await hit('unlock the object position', row + ' ' + control('锁定对象位置'));
      await until(() => visible(row + ' ' + control('锁定对象位置') + '[aria-pressed=false]'), 'the lock is cleared');
      await hit('hide the drawing', row + ' ' + control('隐藏对象'));
      await until(async () => !(await visible(node(intake))) && await visible(row + ' ' + control('显示对象')), 'the hidden shape persists in the pane but leaves the canvas');
      passed('PPTX-E103');
      await hit('show the drawing again', row + ' ' + control('显示对象'));
      await until(() => visible(node(intake)), 'the native drawing returns');
      await shot('checklist-pptx-selection-pane');
      await closeSide();
      await choose(intake);
      for (const [label, order, id] of [
        ['上移一层', (i, n) => i + 1, 'PPTX-E104'], ['下移一层', (i, n) => i - 1, 'PPTX-E105'],
        ['置于顶层', (i, n) => n - 1, 'PPTX-E106'], ['置于底层', () => 0, 'PPTX-E107'],
      ]) {
        const before = await slideIds(), position = order(before.indexOf(intake), before.length);
        await menu('图层顺序', label);
        await until(() => evaluate(`Array.from(${ui(paper())}.querySelectorAll(':scope > [data-slide-shape]'))[${position}]?.dataset.slideShape === '${intake}'`),
          'the editor reloads the exact drawing order');
        assert.equal((await slideIds()).indexOf(intake), position);
        passed(id);
      }
      await tab('开始');
      const limits = await evaluate(`(() => {
        const rects = ${JSON.stringify(ids.map(id => node(id)))}.map(selector => document.querySelector(selector).getBoundingClientRect());
        const left = Math.min(...rects.map(r => r.left)) - 7, top = Math.min(...rects.map(r => r.top)) - 7;
        const right = Math.max(...rects.map(r => r.right)) + 7, bottom = Math.max(...rects.map(r => r.bottom)) + 7;
        const corners = [{ x: left, y: top }, { x: right, y: top }, { x: right, y: bottom }, { x: left, y: bottom }];
        const start = corners.findIndex(({ x, y }) => document.elementFromPoint(x, y) === ${ui(paper())});
        if (start < 0) throw new Error('The marquee needs an empty starting point on the slide');
        return [corners[start], corners[(start + 2) % 4]];
      })()`);
      await drag(...limits);
      await until(async () => (await selected()).sort().join() === [...ids].sort().join(), 'the marquee selects precisely the three framed objects');
      passed('PPTX-E090');
      const boxes = async () => (await models()).filter(shape => ids.includes(shape.id)).map(shape => shape.bounds);
      for (const [label, key, size, id] of [
        ['水平分布', 'x', 'width', 'PPTX-E113'], ['垂直分布', 'y', 'height', 'PPTX-E114'],
        ['左对齐', 'x', '', 'PPTX-E110'], ['水平居中', 'x', 'width', 'PPTX-E111'],
      ]) {
        const position = rect => rect[key] + (size && label === '水平居中' ? rect[size] / 2 : 0);
        await menu('对齐对象', label);
        await until(async () => {
          const rects = await boxes();
          const intakeShape = await source();
          const angle = intakeShape.rotation * Math.PI / 180;
          const r = intakeShape.bounds;
          const w = Math.abs(Math.cos(angle)) * r.width + Math.abs(Math.sin(angle)) * r.height;
          const h = Math.abs(Math.sin(angle)) * r.width + Math.abs(Math.cos(angle)) * r.height;
          const active = (await models()).filter(shape => ids.includes(shape.id)).map(shape => shape.id === intake
            ? { x: r.x + (r.width - w) / 2, y: r.y + (r.height - h) / 2, width: w, height: h } : shape.bounds);
          const ordered = active.sort((a, b) => a[key] - b[key]);
          const p = ordered.map(position);
          return rects.length === 3 && (label.endsWith('分布')
            ? Math.abs((p[1] - p[0] - ordered[0][size]) - (p[2] - p[1] - ordered[1][size])) <= 2
            : Math.max(...p) - Math.min(...p) <= 2);
        }, 'drawing geometry matches ' + label);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
        passed(id);
      }
      await action('组合');
      const addedGroup = async () => (await models()).find(shape => shape.type === 'group' && shape.children.length === 3);
      await until(async () => { const group = await addedGroup(); return group && await visible(node(group.id) + '.office-active-object') }, 'the new group is selected without losing child identities');
      const assembled = await addedGroup();
      assert.deepEqual(assembled.children.map(child => child.id).sort(), [...ids].sort());
      passed('PPTX-E108');
      await menu('对齐对象', '相对页面水平居中');
      await until(async () => {
        const group = await addedGroup();
        return group && Math.abs(group.bounds.x + group.bounds.width / 2 - (await deck()).slideSize.width / 2) <= 1;
      }, 'the group is centered relative to the authored page size');
      passed('PPTX-E112');
      await hit('open the original child group', '.office-nav .office-nav-item[data-slide-number="2"]');
      const group = (await models(2)).find(shape => shape.name === 'Interlock assembly');
      const child = group.children[0];
      await hit('pick the group', node(child.id, 2));
      await until(async () => (await selected(2)).join() === group.id, 'first click selects the group');
      await hit('pick a selected group’s child', node(child.id, 2));
      await until(async () => (await selected(2)).join() === child.id, 'second click selects the nested member');
      passed('PPTX-E091');
      const center = selector => evaluate(`(() => { const r = ${ui(selector)}.getBoundingClientRect(); return [r.x + r.width / 2, r.y + r.height / 2] })()`);
      const pivot = await center(node(child.id, 2));
      await hit('select the group via its child', node(child.id, 2));
      await action('选择窗格');
      await hit('select the actual transformed group', '.office-slide-object-row[data-slide-object="' + group.id + '"] ' + control(group.name));
      await closeSide();
      await action('取消组合');
      await until(() => visible(paper(2) + ' > [data-slide-shape="' + child.id + '"]'), 'ungrouping brings child shapes back to the slide tree');
      const after = await center(node(child.id, 2));
      assert.ok(Math.hypot(after[0] - pivot[0], after[1] - pivot[1]) < 1, 'the rotated mirrored child retains its rendered center');
      passed('PPTX-E109');
      await saveDocument();
      await shot('checklist-pptx-canvas-native-groups');
      await toggleMax(false);
    }
    // PPTX-CANVAS-END
    // PPTX-CLIPBOARD-BEGIN
    {
      const name = 'pptx-19-object-clipboard-and-trigger.pptx';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const shapeNode = (page, id) => paper(page) + ' [data-slide-shape="' + id + '"]';
      const activeButton = label => 'button[aria-label="' + label + '"]:not(:disabled)';
      const tab = label => hit(label, '[role=tab][aria-label="' + label + '"]');
      const action = label => hit(label, activeButton(label));
      const exists = selector => evaluate(`Boolean(${ui(selector)})`);
      const model = async id => (await host.runtime.dispatch('document.preview', { id, view: 'workbench' })).content.presentation;
      const originals = ['Transfer trigger', 'Transfer destination', 'Transfer path', 'Transfer diagram'];
      const pick = (deck, page) => originals.map(name => deck.slides[page - 1].elements.find(item => item.name === name));
      const navigate = index => hit('change slide', '.office-nav .office-nav-item[data-slide-number="' + index + '"]');
      await until(() => exists('.file-row[aria-label="' + name + '"]'), 'PPTX clipboard fixture in the explorer');
      await openOffice(name, paper(1));
      await action('编辑');
      const sourceId = await activeDocument();
      const from = await model(sourceId);
      const source = pick(from, 1);
      const triggerSelector = shapeNode(1, source[0].id);
      await hit('select the drawing whose position is checked', triggerSelector);
      await tab('视图');
      await action('标尺');
      const rulerMatches = () => evaluate(`(() => {
        const slide = ${ui(paper(1))}?.getBoundingClientRect();
        const drawing = ${ui(triggerSelector)}?.getBoundingClientRect();
        const horizontal = ${ui('.office-slide-ruler-x:not([hidden])')};
        const vertical = ${ui('.office-slide-ruler-y:not([hidden])')};
        if (!slide || !drawing || !horizontal?.clientWidth || !vertical?.clientHeight) return false;
        return [
          [horizontal, 'left', slide.left, drawing.left, slide.width, ${from.slideSize.width}],
          [vertical, 'top', slide.top, drawing.top, slide.height, ${from.slideSize.height}],
        ].every(([track, axis, start, expected, size, emu]) => {
          const base = track.getBoundingClientRect()[axis];
          const zero = parseFloat(track.querySelector('[data-ruler-inches="0"]')?.style[axis]);
          const inch = parseFloat(track.querySelector('[data-ruler-inches="1"]')?.style[axis]);
          const marker = parseFloat(track.querySelector('[data-ruler-object-inches]')?.style[axis]);
          return Math.abs(zero + base - start) <= 1 && Math.abs(inch - zero - size * 914400 / emu) <= 1
            && Math.abs(marker + base - expected) <= 1;
        });
      })()`);
      await until(rulerMatches, 'ruler origins, spacing, and object indicators match the native slide');
      await valueOf('.slide-zoom-controls input[data-zoom]', '77%');
      await until(async () => await evaluate(`${ui('.slide-zoom-controls input[data-zoom]')}?.value === '77%'`) && await rulerMatches(),
        'both ruler axes update to the magnified canvas');
      passed('PPTX-E118');
      await shot('checklist-pptx-native-rulers');

      for (const item of source.slice(1)) {
        await evaluate(`${ui(shapeNode(1, item.id))}.dispatchEvent(new MouseEvent('click', { bubbles: true, shiftKey: true }))`);
      }
      await tab('开始');
      await action('复制');
      await until(() => exists(activeButton('粘贴')), 'the native clipboard is ready');
      await navigate(2);
      await action('粘贴');
      const reloaded = async id => {
        const deck = await model(id);
        const objects = pick(deck, 2);
        if (objects.some(item => !item)) return false;
        return await evaluate(`${JSON.stringify(objects.map(item => shapeNode(2, item.id)))}.every(selector => document.querySelector(selector)?.classList.contains('office-active-object'))`) && objects;
      };
      const copied = await until(() => reloaded(sourceId), 'same-deck native objects render selected on the destination slide');
      assert.equal(copied[0].text, 'Release');
      await saveDocument();
      passed('PPTX-E119');
      await toggleMax(false);

      await openOffice('pptx-18-canvas-geometry-and-groups.pptx', '.slide-surface:not([hidden])');
      if (!(await exists(activeButton('只读')))) await action('编辑');
      const targetId = await activeDocument();
      await navigate(2);
      await tab('开始');
      await action('粘贴');
      const transferred = await until(() => reloaded(targetId), 'cross-deck native objects render in the new presentation');
      const [trigger, destination, connection, image] = transferred;
      await until(() => evaluate(`${ui(shapeNode(2, image.id) + ' img')}?.naturalWidth === 288`), 'original embedded image data loads in the new deck');
      assert.equal(image.clickAction.target, 'https://example.org/dispatch');
      passed('PPTX-E120');
      assert.deepEqual([connection.startConnection.shapeId, connection.endConnection.shapeId], [trigger.id, destination.id]);
      await saveDocument();
      passed('PPTX-E123');
      await tab('放映');
      await action('从当前页放映');
      const cue = id => '.office-slideshow[open] [data-presentation-shape="' + id + '"]';
      await until(() => evaluate(`${ui(cue(trigger.id))}?.getAttribute('role') === 'button' && ${ui(cue(destination.id))}?.style.opacity === '0'`),
        'the pasted entrance animation waits for the pasted trigger object');
      await mouseClick(cue(trigger.id));
      await until(() => evaluate(`${ui(cue(destination.id))}?.style.opacity === '1' && ${ui(cue(destination.id))}.getAnimations().length > 0`),
        'the newly mapped click object triggers the correct pasted animation');
      passed('PPTX-E124');
      await until(() => evaluate(`Number(getComputedStyle(${ui(cue(destination.id))}).opacity) > .99`), 'the pasted effect completes visibly');
      await shot('checklist-pptx-object-clipboard-trigger');
      await hit('close the slide show', '.office-slideshow[open] ' + activeButton('关闭'));
      await toggleMax(false);
    }
    // PPTX-CLIPBOARD-END
    // PPTX-PAINTERS-BEGIN
    {
      const name = 'pptx-20-object-painters-and-drawing.pptx';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const node = (page, id) => paper(page) + ' [data-slide-shape="' + id + '"]';
      const nav = index => hit('navigate to slide ' + index, '.office-nav [data-slide-number="' + index + '"]');
      const control = label => 'button[aria-label="' + label + '"]:not(:disabled)';
      const tab = label => hit(label, '[role=tab][aria-label="' + label + '"]');
      const action = label => hit(label, control(label));
      const visible = selector => evaluate(`Boolean(${ui(selector)})`);
      await until(() => visible('.file-row[aria-label="' + name + '"]'), 'PPTX painter fixture in explorer');
      await openOffice(name, paper(1));
      await action('编辑');
      const deckId = await activeDocument();
      const deck = async () => (await host.runtime.dispatch('document.preview', { id: deckId, view: 'workbench' })).content.presentation;
      const slide = async page => (await deck()).slides[page - 1];
      const original = (await slide(1)).elements.find(item => item.name === 'Release design');
      const receiving = (await slide(2)).elements.find(item => item.name === 'Receiving target');
      const target = node(2, receiving.id);
      const check = async description => until(() => visible(description), 'canvas drawing ' + description);
      await check(node(1, original.id));
      await mouseClick(node(1, original.id));
      await tab('开始');
      await action('格式刷');
      await until(() => visible('.document-body[data-slide-brush=format]'), 'format painter stays active');
      await nav(2);
      await check(target);
      await mouseClick(target);
      await until(() => evaluate(`Boolean(${ui(target)}?.style.boxShadow) && !${ui('.document-body[data-slide-brush]')}`),
        'the applied shadow appears on the same ellipse and the format brush exits');
      const painted = (await slide(2)).elements.find(item => item.id === receiving.id);
      assert.deepEqual([painted.fill, painted.line, painted.effects], [original.fill, original.line, original.effects]);
      assert.deepEqual([painted.geometry, painted.bounds, painted.text], [receiving.geometry, receiving.bounds, receiving.text]);
      passed('PPTX-E121');
      await shot('checklist-pptx-shape-format-painter');

      await nav(1);
      await check(node(1, original.id));
      await mouseClick(node(1, original.id));
      await tab('动画');
      await action('动画刷');
      await nav(2);
      await mouseClick(target);
      await until(async () => (await slide(2)).animations[0].targetShapeId === receiving.id &&
        (await slide(2)).animations[0].durationMs === 860 && !await visible('.document-body[data-slide-brush]'), 'animation painter preserves effect order and duration');
      await saveDocument();
      await tab('放映');
      await action('从当前页放映');
      const picture = '.office-slideshow[open] [data-presentation-shape="' + receiving.id + '"]';
      await until(() => evaluate(`${ui(picture)}?.style.opacity === '0'`), 'the painted receiving object waits for the slide cue');
      await hit('play the painted cue', '.office-slideshow[open] ' + control('下一页'));
      await until(() => evaluate(`${ui(picture)}?.getAnimations().some(animation => animation.effect.getTiming().duration === 860
        && animation.effect.getTiming().delay === 120)`), 'the native fade runs using the original time and delay');
      await until(() => evaluate(`Number(getComputedStyle(${ui(picture)}).opacity) > .99`), 'the painted shape completes its reveal');
      await hit('exit the slide show', '.office-slideshow[open] ' + control('关闭'));
      passed('PPTX-E122');

      const drag = async (fromX, fromY, toX, toY) => {
        const rect = await evaluate(`${ui(paper(2))}.getBoundingClientRect().toJSON()`);
        const from = { x: rect.left + rect.width * fromX, y: rect.top + rect.height * fromY };
        const to = { x: rect.left + rect.width * toX, y: rect.top + rect.height * toY };
        await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
        await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, buttons: 1 });
        await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
      };
      await tab('插入');
      await action('文本框');
      await drag(.10, .68, .38, .77);
      const textEdit = paper(2) + ' [data-slide-shape].office-active-object textarea.document-inline-input';
      await until(() => evaluate(`document.activeElement === ${ui(textEdit)}`), 'the newly drawn box receives the text caret');
      await pressEnter(textEdit, 'Confirm the dispatch seal');
      const insertedNote = async () => (await slide(2)).elements.find(item => item.text === 'Confirm the dispatch seal');
      const note = await until(async () => {
        const item = await insertedNote();
        return item?.textBox && await evaluate(`${ui(node(2, item.id))}?.textContent === 'Confirm the dispatch seal'`) && item;
      }, 'the typed text is written into an editable native box');
      const size = (await deck()).slideSize;
      assert.ok(Math.abs(note.bounds.x / size.width - .10) < .003 && Math.abs(note.bounds.y / size.height - .68) < .003);
      assert.ok(Math.abs(note.bounds.width / size.width - .28) < .003 && Math.abs(note.bounds.height / size.height - .09) < .003);
      passed('PPTX-E125');
      await action('形状');
      await hit('pick the ellipse preset', '[role=menuitem][aria-label="椭圆"]');
      await drag(.09, .31, .26, .47);
      const newShape = await until(async () => {
        const item = (await slide(2)).elements.find(item => item.id !== receiving.id && item.geometry?.preset === 'ellipse');
        return item && await visible(node(2, item.id) + '[data-shape-preset=ellipse]') && item;
      }, 'a second oval appears with its actual native preset');
      assert.ok(Math.abs(newShape.bounds.width / size.width - .17) < .003);
      passed('PPTX-E168');
      await action('连接线');
      await drag(.76, .68, .49, .83);
      const line = await until(async () => {
        const item = (await slide(2)).elements.find(item => item.type === 'connector');
        return item && await visible(node(2, item.id) + ' svg.office-slide-connector > path[d]') && item;
      }, 'the native connector renders with its endpoint direction');
      assert.deepEqual([line.flipHorizontal, line.flipVertical], [true, false]);
      assert.ok(Math.abs(line.bounds.width / size.width - .27) < .003);
      await saveDocument();
      passed('PPTX-E174');
      await shot('checklist-pptx-native-drawing-insertions');
      await toggleMax(false);
    }
    // PPTX-PAINTERS-END
    const { checkPptxTextRanges } = await import('./check-pptx-text-ranges-desktop.mjs');
    if (!pptxScenarios.includes(checkPptxTextRanges)) {
      await checkPptxTextRanges({ activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project,
        readable, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForForm });
    }
    if (!pptxScenarios.includes(checkPptxPicturesDesktop)) {
      await checkPptxPicturesDesktop(pptxDesktopContext);
    }
    if (!pptxScenarios.includes(checkPptxPictureAppearanceDesktop)) {
      await checkPptxPictureAppearanceDesktop(pptxDesktopContext);
    }
    if (!pptxScenarios.includes(checkPptxPictureResourcesDesktop)) {
      await checkPptxPictureResourcesDesktop(pptxDesktopContext);
    }
    const { checkPptxSvgPaintDesktop } = await import('./check-pptx-svg-paint-desktop.mjs');
    if (!pptxScenarios.includes(checkPptxSvgPaintDesktop)) {
      await checkPptxSvgPaintDesktop(pptxDesktopContext);
    }
    // PPTX-READING-ORDER-BEGIN
    {
      const name = 'pptx-27-decorative-reading-order-and-group-layers.pptx';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const showPaper = '.office-slideshow[open] .office-slideshow-stage .slide-surface';
      const object = (page, id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
      const row = id => '[data-slide-object="' + id + '"][data-slide-reading-order]';
      const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const edit = async () => {
        await hit('edit reading order deck', caption('编辑') + '.document-mode');
        await until(() => evaluate('Boolean(' + ui('.document-body [data-slide-shape="66"]') + ')'), 'editable PowerPoint canvas');
      };
      const review = () => hit('PowerPoint review ribbon', '[role=tab][aria-label="审阅"]');
      const panel = () => hit('PowerPoint Reading Order', caption('阅读顺序'));
      const trigger = (id, label) => evaluate(`(() => { const control = ${ui(row(id) + ' ' + caption(label))}; control.focus(); control.click() })()`);
      const paintOrder = page => evaluate(`[...${ui(paper(page))}.children].filter(node => node.dataset.slideTextObject?.startsWith('slide:'))
        .map(node => node.dataset.slideTextObject.slice(6)).join(',')`);
      const paneOrder = () => evaluate(`[...document.querySelectorAll('[data-slide-reading-order]')]
        .filter(row => row.dataset.slideReadingOrder).map(row => row.dataset.slideObject).join(',')`);
      const waitOrder = (page, drawn, spoken) => until(async () => await paintOrder(page) === drawn && await paneOrder() === spoken,
        'native objects and numbered reading order converge on slide ' + page);
      const navigate = async page => {
        if (await evaluate('Boolean(' + ui('.slide-picker') + ')')) await valueOf('.slide-picker', String(page));
        else await hit('navigate to slide ' + page, '.office-nav [data-slide-number="' + page + '"]');
        await until(() => evaluate('Boolean(' + ui(paper(page)) + ')'), 'visible slide ' + page);
      };
      const axTree = async selector => {
        const { root } = await call('DOM.getDocument', { depth: 0 });
        const { nodeId } = await call('DOM.querySelector', { nodeId: root.nodeId, selector });
        assert.ok(nodeId, selector);
        const { node } = await call('DOM.describeNode', { nodeId });
        const { nodes } = await call('Accessibility.getFullAXTree');
        const index = new Map(nodes.map(node => [node.nodeId, node]));
        const start = nodes.find(item => item.backendDOMNodeId === node.backendNodeId);
        const gather = item => item ? [
          ...(!item.ignored && item.name?.value ? [{ name: item.name.value, role: item.role?.value }] : []),
          ...(item.childIds ?? []).flatMap(id => gather(index.get(id))),
        ] : [];
        return gather(start);
      };
      const ordered = async (selector, captions) => {
        const entries = await axTree(selector);
        const actual = entries.filter(item => ['StaticText', 'image', 'link'].includes(item.role) && captions.includes(item.name)).map(item => item.name);
        assert.deepEqual(actual, captions);
        return entries;
      };
      const overlapPixel = async deck => {
        const clip = await evaluate(`(() => {
          const box = ${ui(deck)}.getBoundingClientRect();
          return { x: Math.round(box.left + box.width * 620 / 1281), y: Math.round(box.top + box.height * 407 / 720),
            width: 1, height: 1, scale: 1 };
        })()`);
        const captured = await call('Page.captureScreenshot', { format: 'png', clip });
        const canvas = createCanvas(1, 1);
        const context = canvas.getContext('2d');
        context.drawImage(await loadImage(Buffer.from(captured.data, 'base64')), 0, 0, 1, 1);
        return [...context.getImageData(0, 0, 1, 1).data];
      };
      const route = 'Main concourse route guide with an inset key for Gate A.';
      const closure = 'Temporary closure overlay: South crossing closed.';
      const badge = 'Decorative gate badge';
      const note = 'The closure only affects the south crossing.';
      const gateB = 'At Gate B confirm that the green indicator remains visible.';
      const stairs = 'At the north stairs, clear the landing and open the access doors.';
      const gatePicture = 'The dashed path approaches Gate A from the lower left.';
      const gateLink = 'Gate A picture legend';
      const originalArchive = unzipSync(readFileSync(join(project, name)));
      await resize(1660, 1000);
      await openOffice(name, paper(1));
      await call('Accessibility.enable');
      assert.equal(await evaluate(ui(object(1, '23')) + '.getAttribute("aria-hidden")'), 'true');
      await until(() => evaluate(ui(object(1, '23') + ' img') + '?.naturalWidth > 0'), 'decorative badge is still rendered');
      const initial = await ordered(paper(1), [route, closure, note]);
      assert.ok(!initial.some(item => [badge, 'Main concourse', 'South crossing closed'].includes(item.name)), 'the grouped text and decorative picture are skipped');
      assert.deepEqual(await overlapPixel(paper(1)), [203, 91, 67, 255]);
      await edit();
      await hit('select an authored decorative object', object(1, '23'));
      await hit('format the authored decorative object', '[role=tab][aria-label="对象格式"]');
      const mark = caption('标记为装饰性');
      assert.equal(await evaluate(ui(mark) + '.getAttribute("aria-pressed")'), 'true');
      await click(mark);
      await until(() => evaluate(ui(mark) + '?.getAttribute("aria-pressed") === "false"'), 'format ribbon reflects the new decorative state');
      await review();
      await panel();
      await waitOrder(1, '66,29,99,43,22,23,59', '66,29,43,22,23,59');
      assert.equal(await evaluate(ui(row('99') + ' ' + caption('提到前面朗读')) + '.disabled'), true);
      assert.equal(await evaluate(ui(row('66') + ' ' + caption('提到前面朗读')) + '.disabled'), true);
      assert.equal(await evaluate(ui(row('59') + ' ' + caption('放到后面朗读')) + '.disabled'), true);
      assert.match(await evaluate(ui('.office-slide-order-note') + '.textContent'), /重叠/u);
      await trigger('22', '提到前面朗读');
      await waitOrder(1, '66,29,99,22,43,23,59', '66,29,22,43,23,59');
      assert.equal(await evaluate('document.activeElement.closest("[data-slide-reading-order]")?.dataset.slideObject'), '22');
      await hit('restore the prior reading order', '.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
      await waitOrder(1, '66,29,99,43,22,23,59', '66,29,43,22,23,59');
      await hit('redo the reading order', '.office-quick-actions ' + caption('重做') + ':not(:disabled)');
      await waitOrder(1, '66,29,99,22,43,23,59', '66,29,22,43,23,59');
      await shot('checklist-pptx-27-reading-order');
      await navigate(2);
      await waitOrder(2, '66,29,99,27,74,82,36,58,53', '66,29,27,82,36,58,53');
      await trigger('82', '提到前面朗读');
      await waitOrder(2, '66,29,99,82,27,74,36,58,53', '66,29,82,27,36,58,53');
      await readable('read mode exposes the same assistive and drawing order');
      await ordered(paper(2), [stairs, gateB, gateLink, gatePicture]);
      assert.equal(await evaluate(ui(object(2, '58')) + '.tabIndex'), 0);
      await evaluate(`(() => { const link = ${ui(object(2, '58'))}; link.focus(); link.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true })) })()`);
      await until(() => evaluate(ui('.slide-picker') + '.value === "3"'), 'informative illustration keeps keyboard activation');
      await ordered(paper(3), ['Blue gate icon with a dashed pedestrian route.']);
      await navigate(1);
      await ordered(paper(1), [closure, route, badge, note]);
      assert.deepEqual(await overlapPixel(paper(1)), [24, 124, 124, 255]);
      await edit();
      await navigate(2);
      await review();
      if (!await evaluate('Boolean(' + ui('.office-slide-order-note') + ')')) await panel();
      await waitOrder(2, '66,29,99,82,27,74,36,58,53', '66,29,82,27,36,58,53');
      await trigger('58', '标记为装饰性');
      await waitOrder(2, '66,29,99,82,27,74,36,58,53', '66,29,82,27,36,53');
      await hit('slide show tab for accessibility verification', '[role=tab][aria-label="放映"]');
      await hit('start slide show for accessibility verification', caption('从头放映'));
      await ordered(showPaper, [closure, route, badge, note]);
      await showNext();
      const hidden = await ordered(showPaper, [stairs, gateB]);
      assert.ok(!hidden.some(item => [gatePicture, gateLink].includes(item.name)));
      assert.equal(await evaluate(ui(showPaper + ' [data-presentation-shape="58"]') + '.tabIndex'), -1);
      await click(showPaper + ' [data-presentation-shape="58"]');
      await ordered(showPaper, ['Blue gate icon with a dashed pedestrian route.']);
      await closeShow();
      await saveDocument();
      const saved = readFileSync(join(project, name));
      const archive = unzipSync(saved);
      assert.deepEqual(Object.keys(originalArchive).sort(), Object.keys(archive).sort());
      assert.deepEqual(Object.keys(archive).filter(part => !Buffer.from(archive[part]).equals(Buffer.from(originalArchive[part]))).sort(),
        ['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml']);
      const reopenedName = savedReadingOrderFixture;
      writeFileSync(join(project, reopenedName), saved);
      await toggleMax(false);
      await openOffice(reopenedName, paper(1));
      await ordered(paper(1), [closure, route, badge, note]);
      await navigate(2);
      const savedAx = await ordered(paper(2), [stairs, gateB]);
      assert.ok(!savedAx.some(item => [gatePicture, gateLink].includes(item.name)));
      const id = await activeDocument();
      const savedDeck = (await host.runtime.dispatch('document.preview', { id, view: 'workbench' })).content.presentation;
      assert.equal(savedDeck.slides[1].elements.find(shape => shape.id === '58').description, gatePicture);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, reopenedName), saved);
      await call('Accessibility.disable');
      passed('PPTX-E206', 'PPTX-E207');
      await toggleMax(false);
      await resize(1280, 900);
    }
    // PPTX-READING-ORDER-END
    const { checkPptxNativeTablesDesktop } = await import('./check-pptx-native-tables-desktop.mjs');
    if (!pptxScenarios.includes(checkPptxNativeTablesDesktop)) {
      await checkPptxNativeTablesDesktop({ activeDocument, evaluate, hit, host, openOffice, passed, project, readable, reopenSavedOffice,
        resize, saveDocument, shot, toggleMax, ui, until, valueOf });
    }
    // PPTX-CHART-SOURCE-BEGIN
    {
      const name = 'pptx-31-native-chart-workbooks-and-series-ranges.pptx';
      const reopened = 'pptx-31-round-trip.pptx';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const chartCss = page => paper(page) + ' .slide-shape:has(.office-chart)';
      const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const tab = label => hit(label,'[role=tab][aria-label=' + JSON.stringify(label) + ']');
      const page = async number => {
        const nav = '.office-nav [data-slide-number="' + number + '"]';
        await hit('select slide ' + number,nav);
        await until(() => evaluate('Boolean(' + ui(nav + '[aria-current="page"]') + ' && ' + ui(paper(number)) + ')'),'selected native chart page');
      };
      const nativeChart = async number => {
        const id = await activeDocument();
        const view = await host.runtime.dispatch('document.preview',{ id,view:'workbench' });
        return view.content.presentation.slides[number-1].elements.find(shape => shape.type === 'chart');
      };
      const action = async (label, values) => {
        await hit(label,caption(label) + ':not(:disabled)');
        await evaluate(`(() => {
          const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
          for (const [title,text] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label=' + JSON.stringify(title) + ']').value = text;
          form.requestSubmit();
        })()`);
      };
      const choose = async (pageNumber) => {
        await hit('select the native chart',chartCss(pageNumber));
        await tab('图表工具');
      };
      const save = async (suffix) => {
        await saveDocument();
        const destination = savedChecklistSamples ?? process.env.MOKREW_TEST_SCREENSHOTS;
        if (destination) copyFileSync(join(project,name),join(destination,'pptx-31-ui-' + suffix + '.pptx'));
      };
      const undo = () => hit('undo last chart edit','.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
      const raster = pageNumber => evaluate(ui(chartCss(pageNumber) + ' canvas') + '.toDataURL()');
      await resize(1690,1050);
      await openOffice(name,paper(1));
      await hit('enter editable presentation',caption('编辑') + '.document-mode');
      await until(() => evaluate('Boolean(' + ui(paper(1) + ' [data-slide-shape]') + ')'),'editable slide is ready');
      await tab('插入');
      await action('图表',{
        '类型':'bar','标题':'Post-maintenance duration','系列名称':'Minutes',
        '类目（逗号分隔）':'Bay A,Bay B,Bay C','数值（逗号分隔）':'32,27,41',
      });
      await until(async () => (await nativeChart(1))?.sourceWorkbook?.kind === 'embedded','inserted chart references an editable workbook');
      await until(() => evaluate('Boolean(' + ui(chartCss(1)) + ')'),'inserted chart is on the slide canvas');
      assert.deepEqual((await nativeChart(1)).series[0].values,[32,27,41]);
      await save('e237');
      await shot('checklist-pptx-31-insert-chart');
      await choose(1);
      await action('编辑图表数据',{'系列 1 · 数值 · 1':'37'});
      await until(async () => (await nativeChart(1)).series[0].values[0] === 37,'editable inserted chart data updates');
      await save('e237-edited');
      passed('PPTX-E237');
      await undo();
      await until(async () => (await nativeChart(1))?.series[0].values[0] === 32,'undo restores the inserted workbook value');
      await undo();
      await until(async () => !(await nativeChart(1)),'undo removes just the initial insertion');
      await page(2);
      await choose(2);
      const column = await raster(2);
      await evaluate(`(() => {
        const control = document.querySelector('select[aria-label="图表类型"]');
        control.value = 'line'; control.dispatchEvent(new Event('change',{bubbles:true}));
      })()`);
      await until(async () => (await nativeChart(2)).chartType === 'line','native series is converted to line');
      await until(async () => await raster(2) !== column,'canvas redraws the former column plot as a line');
      await save('e238');
      await shot('checklist-pptx-31-convert-line');
      passed('PPTX-E238');
      await undo();
      await until(async () => (await nativeChart(2)).chartType === 'bar','undo restores native column plot');
      await choose(2);
      const current = await raster(2);
      await action('系列源区域',{'系列':'0','数值区域（含工作表名）':"'Review Data'!$D$2:$D$4"});
      await until(async () => (await nativeChart(2)).series[0].values[0] === 46,'actual workbook values feed the selected cache');
      assert.equal((await nativeChart(2)).series[0].valueFormula,"'Review Data'!$D$2:$D$4");
      await until(async () => await raster(2) !== current,'canvas redraws new numeric range');
      await save('e239');
      await shot('checklist-pptx-31-retarget-data');
      copyFileSync(join(project,name),join(project,reopened));
      await toggleMax(false);
      await openOffice(reopened,paper(1));
      await page(2);
      assert.deepEqual((await nativeChart(2)).series[0].values,[46,47,58]);
      passed('PPTX-E239');
      await toggleMax(false);
      await resize(1280,900);
    }
    // PPTX-CHART-SOURCE-END
    // PPTX-CHART-APPEARANCE-BEGIN
    {
      const name = 'pptx-32-native-chart-layout-style-and-labels.pptx';
      const reopened = 'pptx-32-round-trip.pptx';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const chartCss = page => paper(page) + ' .slide-shape:has(.office-chart)';
      const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const page = async number => {
        const nav = '.office-nav [data-slide-number="' + number + '"]';
        await hit('select slide ' + number,nav);
        await until(() => evaluate('Boolean(' + ui(nav + '[aria-current="page"]') + ' && ' + ui(paper(number)) + ')'),'chart slide active');
      };
      const appearance = async number => {
        const id = await activeDocument();
        const view = await host.runtime.dispatch('document.preview',{ id,view:'workbench' });
        return view.content.presentation.slides[number-1].elements.find(shape => shape.type === 'chart').chartAppearance;
      };
      const form = async (label, values) => {
        await hit(label,caption(label) + ':not(:disabled)');
        await evaluate(`(() => {
          const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
          for (const [title,text] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label=' + JSON.stringify(title) + ']').value = text;
          form.requestSubmit();
        })()`);
      };
      const select = (label,value) => evaluate(`(() => {
        const control = ${ui('select[aria-label=' + JSON.stringify(label) + ']')};
        control.value = ${JSON.stringify(value)}; control.dispatchEvent(new Event('change',{bubbles:true}));
      })()`);
      const choose = async number => {
        await page(number);
        await hit('select native chart',chartCss(number));
        await hit('chart tools','[role=tab][aria-label="图表工具"]');
      };
      const save = async suffix => {
        await saveDocument();
        const destination = savedChecklistSamples ?? process.env.MOKREW_TEST_SCREENSHOTS;
        if (destination) copyFileSync(join(project,name),join(destination,'pptx-32-ui-' + suffix + '.pptx'));
      };
      const undo = () => hit('undo chart appearance edit','.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
      const raster = number => evaluate(ui(chartCss(number) + ' canvas') + '.toDataURL()');
      const run = async (number,id,operation,changed,initial) => {
        await choose(number);
        const before = await raster(number);
        await operation();
        await until(async () => changed(await appearance(number)),id + ' projected in chart AST');
        await until(async () => await raster(number) !== before,id + ' visible in renderer');
        await save(id);
        await shot('checklist-pptx-32-' + id);
        if (initial) {
          await undo();
          await until(async () => initial(await appearance(number)),id + ' undo restores original appearance');
        }
      };
      await resize(1690,1050);
      await openOffice(name,paper(1));
      await hit('edit presentation',caption('编辑') + '.document-mode');
      await until(() => evaluate('Boolean(' + ui(paper(1) + ' [data-slide-shape]') + ')'),'editable slide ready');
      await run(2,'e240',() => select('图表布局','compact'),a => a.layout?.width === .65,a => !a.layout);
      passed('PPTX-E240');
      await run(2,'e241',() => select('图表预设样式','26'),a => a.style === 26,a => a.style === 10);
      passed('PPTX-E241');
      await run(2,'e242',() => form('分类轴标题',{'标题内容':'Inspection batch'}),a => a.axisTitles.category === 'Inspection batch',a => !a.axisTitles.category);
      assert.equal((await appearance(2)).axisTitles.value,'Pressure (kPa)');
      passed('PPTX-E242');
      await run(2,'e243-remove',() => select('图例','none'),a => !a.legend,a => a.legend?.position === 'b');
      await run(3,'e243-add',() => select('图例','r'),a => a.legend?.position === 'r',a => !a.legend);
      passed('PPTX-E243');
      await run(2,'e244',() => form('编辑数据标签',{'标签位置':'outEnd','显示数值':'yes','显示系列名称':'yes','显示类别名称':'no','分隔方式':'newline'}),
        a => a.labels?.showSeries && a.labels.separator === '\n',a => a.labels?.position === 'ctr');
      await run(2,'e244-point',() => form('编辑单点标签',{'数据点':'0:2','标签内容':'Witness check'}),
        a => a.series[0].points[0]?.text === 'Witness check');
      copyFileSync(join(project,name),join(project,reopened));
      await toggleMax(false);
      await openOffice(reopened,paper(1));
      await page(2);
      assert.equal((await appearance(2)).series[0].points[0].text,'Witness check');
      passed('PPTX-E244');
      await toggleMax(false);
      await resize(1280,900);
    }
    // PPTX-CHART-APPEARANCE-END
    // PPTX-CHART-SERIES-AXES-BEGIN
    {
      const name = 'pptx-33-native-chart-series-axes-and-data-table.pptx';
      const reopened = 'pptx-33-round-trip.pptx';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const chartCss = page => paper(page) + ' .slide-shape:has(.office-chart)';
      const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const page = async number => {
        const nav = '.office-nav [data-slide-number="' + number + '"]';
        await hit('select slide ' + number,nav);
        await until(() => evaluate('Boolean(' + ui(nav + '[aria-current="page"]') + ' && ' + ui(paper(number)) + ')'),'chart slide active');
      };
      const chartShape = async number => {
        const id = await activeDocument();
        const view = await host.runtime.dispatch('document.preview',{ id,view:'workbench' });
        return view.content.presentation.slides[number-1].elements.find(shape => shape.type === 'chart');
      };
      const form = async (label, values) => {
        await hit(label,caption(label) + ':not(:disabled)');
        await evaluate(`(() => {
          const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
          for (const [title,text] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label=' + JSON.stringify(title) + ']').value = text;
          form.requestSubmit();
        })()`);
      };
      const select = (label,value) => evaluate(`(() => {
        const control = ${ui('select[aria-label=' + JSON.stringify(label) + ']')};
        control.value = ${JSON.stringify(value)}; control.dispatchEvent(new Event('change',{bubbles:true}));
      })()`);
      const choose = async number => {
        await page(number);
        await hit('select native chart',chartCss(number));
        await hit('chart tools','[role=tab][aria-label="图表工具"]');
      };
      const save = async suffix => {
        await saveDocument();
        const destination = savedChecklistSamples ?? process.env.MOKREW_TEST_SCREENSHOTS;
        if (destination) copyFileSync(join(project,name),join(destination,'pptx-33-ui-' + suffix + '.pptx'));
      };
      const undo = () => hit('undo chart appearance edit','.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
      const raster = number => evaluate(ui(chartCss(number) + ' canvas') + '.toDataURL()');
      const run = async (number,id,operation,changed,initial) => {
        await choose(number);
        const before = await raster(number);
        await operation();
        await until(async () => changed(await chartShape(number)),id + ' projected in chart AST');
        await until(async () => await raster(number) !== before,id + ' visible in renderer');
        await save(id);
        await shot('checklist-pptx-33-' + id);
        if (initial) {
          await undo();
          await until(async () => initial(await chartShape(number)),id + ' undo restores original appearance');
        }
      };
      await resize(1690,1050);
      await openOffice(name,paper(1));
      await hit('edit presentation',caption('编辑') + '.document-mode');
      await until(() => evaluate('Boolean(' + ui(paper(1) + ' [data-slide-shape]') + ')'),'editable slide ready');
      await run(2,'e264',() => form('新增数据系列',{'名称单元格（含工作表名）':"'Review Data'!$D$1",
        '数值区域（含工作表名）':"'Review Data'!$D$2:$D$4"}),c => c.series[2]?.name === 'Corrected' && c.series[2].values[2] === 58,
        c => c.series.length === 2);
      passed('PPTX-E264');
      await run(3,'e265',() => form('系列标记',{'系列':'0','标记形状':'triangle','标记尺寸（磅）':'9'}),
        c => c.chartAppearance.series[0].marker.symbol === 'triangle' && c.chartAppearance.series[0].marker.size === 9,
        c => c.chartAppearance.series[0].marker.symbol === 'circle');
      passed('PPTX-E265');
      await run(3,'e266',() => select('数值轴刻度','10'),c => c.chartAppearance.scale.logBase === 10,
        c => c.chartAppearance.scale.logBase === undefined);
      passed('PPTX-E266');
      await run(2,'e267',() => hit('add minor gridlines',caption('辅助网格线')),c => c.chartAppearance.minorGridlines?.dash === 'sysDot',
        c => !c.chartAppearance.minorGridlines);
      await run(3,'e267-remove',() => hit('remove minor gridlines',caption('辅助网格线')),c => !c.chartAppearance.minorGridlines,
        c => c.chartAppearance.minorGridlines?.color === '839B9F');
      passed('PPTX-E267');
      await run(2,'e268',() => form('图表数据表',{'显示数据表':'yes','水平边框':'yes','垂直边框':'yes','外边框':'yes','图例键':'yes'}),
        c => c.chartAppearance.dataTable?.keys);
      copyFileSync(join(project,name),join(project,reopened));
      await toggleMax(false);
      await openOffice(reopened,paper(1));
      await page(2);
      assert.deepEqual((await chartShape(2)).chartAppearance.dataTable,{horizontal:true,vertical:true,outline:true,keys:true});
      passed('PPTX-E268');
      await toggleMax(false);
      await resize(1280,900);
    }
    // PPTX-CHART-SERIES-AXES-END
    // PPTX-BATCH-PICTURE-BEGIN
    {
      const name = 'pptx-34-native-picture-batch-and-export.pptx';
      const reopenName = 'pptx-34-round-trip.pptx';
      const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
      const shapeNode = id => paper + ' [data-slide-shape="' + id + '"]';
      const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const target = () => evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(paper +
        ' [data-slide-shape].office-active-object') + '),node=>node.dataset.slideShape)');
      const model = async () => {
        const id = await activeDocument();
        const view = await host.runtime.dispatch('document.preview',{ id,view:'workbench' });
        return view.content.presentation.slides;
      };
      const previewPictures = async () => (await model())[0].elements.filter(item => item.type === 'image');
      const form = async (label, values) => {
        await hit(label,caption(label) + ':not(:disabled)');
        await evaluate(`(() => {
          const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
          for (const [title,text] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label=' + JSON.stringify(title) + ']').value = text;
          form.requestSubmit();
        })()`);
      };
      const destination = savedChecklistSamples ?? process.env.MOKREW_TEST_SCREENSHOTS;
      const copy = (source,suffix) => { if (destination) copyFileSync(join(project,source),join(destination,'pptx-34-ui-' + suffix + '.pptx')); };
      const save = async suffix => { await saveDocument(); copy(name,suffix); };
      await resize(1690,1050);
      await openOffice(name,paper);
      await hit('edit presentation',caption('编辑') + '.document-mode');
      const source = await previewPictures();
      const [a,b,untouched] = source;
      assert.deepEqual(source.map(item => item.name),['Intake lineup','Filter lineup','Shared photo control']);
      assert.equal(a.resourceId,untouched.resourceId);
      const choose = async () => {
        await hit('select first picture',shapeNode(a.id));
        await evaluate(`${ui(shapeNode(b.id))}.dispatchEvent(new MouseEvent('click',{bubbles:true,shiftKey:true}))`);
        await until(async () => (await target()).sort().join(',') === [a.id,b.id].sort().join(','),'exactly two selected pictures');
        await hit('picture ribbon','[role=tab][aria-label="图片格式"]');
      };
      const undo = async () => {
        await hit('undo picture batch','.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
        await until(async () => (await previewPictures()).every((item,index) =>
          item.resourceId === source[index].resourceId && (item.rotation ?? 0) === (source[index].rotation ?? 0)),
          'undo restores original resource bindings and transforms');
      };
      await choose();
      await form('批量旋转',{'每张旋转角度（°）':'90'});
      await until(async () => (await previewPictures()).slice(0,2).every((item,index) => item.rotation === 90
        && JSON.stringify(item.bounds) === JSON.stringify(source[index].bounds)), 'two freshly rotated pictures retain anchor geometry');
      await until(() => evaluate(`${ui(shapeNode(a.id))}.style.transform.includes('90')`),'the chosen picture rotates visibly');
      await save('e248');
      await shot('checklist-pptx-34-e248');
      passed('PPTX-E248');
      await undo();
      const resourcesChanged = async () => {
        const pictures = await previewPictures();
        return pictures[0].resourceId !== a.resourceId && pictures[1].resourceId !== b.resourceId
          && pictures[2].resourceId === untouched.resourceId;
      };
      const rasterImage = id => shapeNode(id) + ' img';
      const imgSource = id => evaluate(ui(rasterImage(id)) + '?.currentSrc');
      await choose();
      const before = await imgSource(a.id);
      await form('批量校正倾斜',{'校正角度（°，−20 到 20）':'-7'});
      await until(resourcesChanged,'deskew selects two new native raster parts');
      await until(async () => { const rendered = await imgSource(a.id); return rendered?.startsWith('data:') && rendered !== before; },
        'deskew changes the painted image');
      await save('e249');
      await shot('checklist-pptx-34-e249');
      passed('PPTX-E249');
      await undo();
      await choose();
      await form('批量添加水印',{'水印文字':'QA 17B','水印不透明度 (%)':'70'});
      await until(resourcesChanged,'watermark selects two new native raster parts');
      await until(async () => { const rendered = await imgSource(a.id); return rendered?.startsWith('data:') && rendered !== before; },
        'watermark changes the painted image');
      await save('e250');
      await shot('checklist-pptx-34-e250');
      passed('PPTX-E250');
      await undo();

      // Observe the actual browser download without touching the user's Downloads folder.
      await evaluate(`(() => {
        const original = HTMLAnchorElement.prototype.click, create = URL.createObjectURL;
        const assets = new Map();
        URL.createObjectURL = function(blob) {
          const url = create.call(this,blob);
          assets.set(url,blob);
          return url;
        };
        globalThis.restorePictureDownload = () => { HTMLAnchorElement.prototype.click = original; URL.createObjectURL = create; };
        HTMLAnchorElement.prototype.click = function() {
          if (!this.download || !this.href.startsWith('blob:')) return original.call(this);
          const blob = assets.get(this.href);
          window.pictureDownload = blob.arrayBuffer().then(data => ({
            name: this.download, mime: blob.type, data: Array.from(new Uint8Array(data)),
          }));
          assets.delete(this.href);
        };
      })()`);
      const exportPictures = async (filename,suffix,settings) => {
        await evaluate('window.pictureDownload = undefined');
        await form('导出所选图片',settings);
        const asset = await until(() => evaluate('window.pictureDownload'),'the picture export produces a browser download');
        assert.equal(asset.name,filename);
        await waitForForm();
        if (destination) writeFileSync(join(destination,'pptx-34-ui-' + suffix + '-' + filename),Buffer.from(asset.data));
        return Buffer.from(asset.data);
      };
      await choose();
      const saveIsUnchanged = async () => {
        const id = await activeDocument();
        const state = await host.runtime.dispatch('document.status',{ id });
        assert.equal(state.revision,exportRevision);
      };
      const exportRevision = (await host.runtime.dispatch('document.status',{ id:await activeDocument() })).revision;
      const sources = unzipSync(await exportPictures('slide-pictures.zip','e252-e253',{'输出格式':'source','文件命名':'original'}));
      assert.deepEqual(Object.keys(sources).sort(),['Filter lineup.jpg','Intake lineup.png']);
      const renamed = unzipSync(await exportPictures('slide-pictures.zip','e254-e255',{
        '输出格式':'image/webp','文件命名':'numbered','序号前缀':'Audit 17B',
      }));
      assert.deepEqual(Object.keys(renamed).sort(),['Audit 17B-01.webp','Audit 17B-02.webp']);
      assert.ok(Object.values(renamed).every(value => Buffer.from(value).subarray(8,12).toString() === 'WEBP'));
      await hit('select a single JPEG for direct conversion',shapeNode(b.id));
      await until(async () => (await target()).join() === b.id,'one image remains selected');
      await hit('single picture ribbon','[role=tab][aria-label="图片格式"]');
      const single = await exportPictures('Filter lineup.png','e254-single',{'输出格式':'image/png','文件命名':'original'});
      assert.equal(single.subarray(1,4).toString(),'PNG');
      await saveIsUnchanged();
      await evaluate('window.restorePictureDownload()');
      passed('PPTX-E252','PPTX-E253','PPTX-E254','PPTX-E255');

      await choose();
      await form('拼接所选图片',{'拼接方向':'horizontal','新图片名称':'Pump pair panorama'});
      const panorama = await until(async () => (await previewPictures()).find(item => item.name === 'Pump pair panorama'),'native stitched picture appears');
      assert.equal((await previewPictures()).length,4);
      assert.ok(panorama.bounds.y > Math.max(...source.map(item => item.bounds.y+item.bounds.height)),
        'the new panorama uses a clear band rather than covering the original pictures');
      await until(() => evaluate(ui(rasterImage(panorama.id)) + '?.naturalWidth === 680'), 'two raster images render within one picture');
      await save('e251');
      await shot('checklist-pptx-34-e251');
      copyFileSync(join(project,name),join(project,reopenName));
      await toggleMax(false);
      await openOffice(reopenName,paper);
      const reopened = await previewPictures();
      assert.equal(reopened.find(item => item.name === 'Pump pair panorama').resourceId,panorama.resourceId);
      assert.deepEqual(reopened.slice(0,3).map(item => item.resourceId),source.map(item => item.resourceId));
      passed('PPTX-E251');
      await toggleMax(false);
      await resize(1280,900);
    }
    // PPTX-BATCH-PICTURE-END

    await openShow('pptx-05-hidden-slides-and-notes.pptx');
    await hit('open presentation from the start', 'button[aria-label="从头放映"]');
    await showContains('Section A opening');
    passed('PPTX-R049');
    await showNext();
    await showContains('Section A main');
    await showNext();
    await showContains('Section B opening');
    passed('PPTX-R052');
    await closeShow();
    await hit('select the authored hidden slide', '.office-nav [data-slide-number="3"]');
    await until(() => evaluate(ui('.office-nav [data-slide-number="3"]') + '?.getAttribute("aria-current") === "page"'), 'selected hidden page');
    await hit('start the show from a selected page', 'button[aria-label="从当前页放映"]');
    await showContains('Hidden verification slide');
    passed('PPTX-R050');
    await closeShow();
    await hit('custom show menu', 'button[aria-label="放映指定方案"]');
    await hit('select the saved custom show', '[role=menuitem][aria-label="Short briefing"]');
    await showContains('Section A opening');
    assert.equal(await evaluate(ui('.office-slideshow[open] .office-slideshow-controls > span') + '?.textContent'), '1 / 3');
    await showNext();
    await showContains('Section B opening');
    await showNext();
    await showContains('Section B final');
    passed('PPTX-R051');
    await closeShow();
    await click('button.document-mode[aria-label="只读"]');
    await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'return show fixture to read mode');
    await toggleMax(false);

    const showFixture = 'pptx-09-native-show-settings.pptx';
    await openShow(showFixture);
    const fileSlide = (page) => '.office-nav [data-slide-number="' + page + '"]';
    await hit('select the editor slide to return to', fileSlide(5));
    await until(() => evaluate(ui(fileSlide(5)) + '?.getAttribute("aria-current") === "page"'), 'editor remembers the selected slide');
    await hit('begin the saved slide interval', 'button[aria-label="从头放映"]');
    await showContains('Section A main');
    await showNext();
    await showContains('Section B opening');
    await showNext();
    await showContains('Section A main');
    const gotoSlide = '.office-slideshow[open] select[aria-label="跳转幻灯片"]';
    assert.deepEqual(await evaluate('Array.from(' + ui(gotoSlide) + '.options, option => option.text.split(" · ")[0])'), ['2', '4']);
    await valueOf(gotoSlide, '1');
    await showContains('Section B opening');
    passed('PPTX-E313');
    const showStage = '.office-slideshow[open] .office-slideshow-stage';
    const blankColor = () => evaluate('getComputedStyle(' + ui(showStage) + ', "::after").backgroundColor');
    await click('.office-slideshow[open] button[aria-label="黑屏"]');
    assert.equal(await blankColor(), 'rgb(0, 0, 0)');
    await click('.office-slideshow[open] button[aria-label="白屏"]');
    assert.equal(await blankColor(), 'rgb(255, 255, 255)');
    passed('PPTX-R067');
    await closeShow();
    await until(() => evaluate('!' + ui('.office-slideshow[open]') + ' && ' + ui(fileSlide(5)) + '?.getAttribute("aria-current") === "page"'),
      'ending the show returns to the originally selected editor slide');
    passed('PPTX-R068');
    await hit('presentation settings are editable from the ribbon', 'button[aria-label="设置放映"]');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      if (form.querySelector('[aria-label="放映范围"]').value !== 'range') throw new Error('Saved range is missing');
      form.querySelector('[aria-label="起始页"]').value = '4';
      form.querySelector('[aria-label="结束页"]').value = '5';
      form.requestSubmit();
    })()`);
    const pptxId = await activeDocument();
    const showProperties = async () => (await host.runtime.dispatch('document.preview', { id: pptxId })).content.presentation;
    await until(async () => (await showProperties()).showProperties.selection.start === 4, 'the saved range updates in the presentation AST');
    await waitForForm();
    await hit('disable looping from the ribbon', 'button[aria-label="循环播放"][aria-pressed="true"]');
    await until(async () => (await showProperties()).showProperties.loop === false, 'the native loop flag is switched off');
    await until(() => evaluate('Boolean(' + ui('button[aria-label="循环播放"][aria-pressed="false"]') + ')'), 'the ribbon displays the new loop state');
    await hit('make a new custom PowerPoint show', 'button[aria-label="新建放映方案"]');
    const fillShow = async (name, pages) => evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      form.querySelector('[aria-label="名称"]').value = ${JSON.stringify(name)};
      form.querySelector('[aria-label="页号（逗号分隔）"]').value = ${JSON.stringify(pages)};
      form.requestSubmit();
    })()`);
    await fillShow('Desktop custom order', '5，2，1');
    await until(async () => (await showProperties()).customShows.some(show => show.name === 'Desktop custom order'), 'the new show is in the native custom list');
    await waitForForm();
    await hit('edit the authored custom PowerPoint show', 'button[aria-label="编辑放映方案"]:not(:disabled)');
    await hit('open the new custom show editor', '[role=menuitem][aria-label="Desktop custom order"]');
    await fillShow('Desktop reordered', '4, 1');
    await until(async () => {
      const presentation = await showProperties();
      const custom = presentation.customShows.find(show => show.name === 'Desktop reordered');
      return JSON.stringify(custom?.slideIds) === JSON.stringify([presentation.slides[3].id, presentation.slides[0].id]);
    }, 'the custom show edit reorders the listed slide objects');
    await saveDocument();
    const showParts = unzipSync(readFileSync(join(project, showFixture)));
    assert.match(Buffer.from(showParts['ppt/presProps.xml']).toString(), /<p:showPr\b[^>]*\bloop="0"[^>]*>[\s\S]*?<p:sldRg st="4" end="5"/u);
    assert.match(Buffer.from(showParts['ppt/presentation.xml']).toString(), /name="Desktop reordered"/u);
    passed('PPTX-E306', 'PPTX-E307', 'PPTX-E308', 'PPTX-E309');
    await readable('saved slide arrangement returns to the reader');
    await toggleMax(false);

    await openShow('pptx-08-slide-transitions.pptx');
    await hit('select the native timed slide', '.office-nav [data-slide-number="2"]');
    await until(() => evaluate(ui('.office-nav [data-slide-number="2"]') + '?.getAttribute("aria-current") === "page"'), 'selected timed page');
    await hit('start timed slide', 'button[aria-label="从当前页放映"]');
    await showContains('Push transition');
    const timerStart = Date.now();
    await showContains('Wipe transition');
    assert.ok(Date.now() - timerStart >= 3100, 'timed native transition should not skip immediately');
    passed('PPTX-R054');
    await closeShow();
    await click('button.document-mode[aria-label="只读"]');
    await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'return timed presentation to read mode');
    await toggleMax(false);

    await openOffice('pptx-06-embedded-pictures-and-links.pptx', '.office-slide-link[role=link]');
    assert.equal(await evaluate(`(() => {
      const original = window.open;
      let target;
      window.open = url => { target = url };
      try { ${ui('.office-slide-link[role=link]')}.click() } finally { window.open = original }
      return target;
    })()`), 'https://example.com/');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('select the linked shape in edit mode', '.slide-surface[data-document-page="1"] [data-slide-shape="6"]');
    await hit('object format ribbon', '[role=tab][aria-label="对象格式"]');
    await hit('whole shape link dialog', 'button[aria-label="对象超链接"]');
    await evaluate(`(() => {
      const input = ${ui('.form-popover input[aria-label="网址"]')};
      input.value = 'https://example.org/checklist';
      input.form.querySelector('[aria-label="屏幕提示"]').value = 'Open checklist';
      input.form.requestSubmit();
    })()`);
    const deckId = await activeDocument();
    const getShape = async () => (await host.runtime.dispatch('document.preview', { id: deckId })).content.presentation.slides[0].elements.find(item => item.id === '6');
    await until(async () => (await getShape()).clickAction.target === 'https://example.org/checklist', 'whole shape external link is in the native model');
    await saveDocument();
    passed('PPTX-E303');
    await hit('alternative text editor', 'button[aria-label="替代文字"]');
    await evaluate(`(() => {
      const field = ${ui('.form-popover textarea[aria-label="说明"]')};
      field.value = 'Reference card';
      field.form.querySelector('[aria-label="标题"]').value = 'Reference';
      field.form.requestSubmit();
    })()`);
    await until(async () => (await getShape()).description === 'Reference card', 'object description is stored separately from slide text');
    await saveDocument();
    passed('PPTX-E205');
    await hit('object click target dialog', 'button[aria-label="单击跳转到幻灯片"]');
    await evaluate(`(() => {
      const input = ${ui('.form-popover select')};
      input.value = '257'; input.form.requestSubmit();
    })()`);
    await until(async () => (await getShape()).clickAction.kind === 'slide', 'new object click target is an internal native slide relationship');
    await saveDocument();
    await click('button.document-mode[aria-label="只读"]');
    await hit('activate the slide-specific hyperlink in read mode', '.slide-surface[data-document-page="1"] .office-slide-link');
    await until(() => evaluate(ui('.slide-picker') + '?.value === "2"'), 'shape link opens exactly the requested slide');
    passed('PPTX-E302');
    await toggleMax(false);

    if (savedChecklistSamples) {
      await openShow('slide-hover-link.pptx');
      await hit('play the copy with native hover action', 'button[aria-label="从头放映"]');
      await showContains('Embedded artwork and links');
      await evaluate(`${ui('.office-slideshow[open] .office-slideshow-stage [data-presentation-shape="6"]')}.dispatchEvent(new PointerEvent('pointermove', { bubbles: true }))`);
      await showContains('Picture size and selection');
      await closeShow();
      await click('button.document-mode[aria-label="只读"]');
      await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'return hover sample to read mode');
      await toggleMax(false);
    }

  }

  await checkLegacyPdf();
  async function checkLegacyPdf() {
  const pageField = '.document-reading-controls input[type=number]';
  const atPage = number => evaluate(ui(pageField) + '.value === "' + number + '"');
  if (pdfLegacyOnly('native')) {
    await openOffice('pdf-01-operations-report.pdf', 'canvas.pdf-page');
    await click('button[aria-label="书签"]');
    await hit('PDF bookmark target menu', '[role=menuitem][aria-label="Calibration record"]');
    await until(() => atPage(7), 'bookmark jumps to its real page');
    passed('PDF-R009');
    await click('button[aria-label="返回上一位置"]');
    await until(() => atPage(1), 'PDF history returns from bookmark');
    await click('button[aria-label="前往下一位置"]');
    await until(() => atPage(7), 'PDF history reopens bookmark location');
    passed('PDF-R011');
    await click('button[aria-label="命名目标"]');
    await hit('named destination in the reader', '[role=menuitem][aria-label="Measured output"]');
    await until(() => atPage(4), 'named PDF target jumps to page 4');
    assert.equal(await evaluate(ui('.document-reading-controls input[data-zoom]') + '.value'), '125%');
    passed('PDF-R010');
    assert.equal(await evaluate('Boolean(' + ui('.pdf-stage[data-page="10"] canvas') + ')'), false);
    await pressEnter('.document-reading-controls input[type=search]', 'PDF MASTER END');
    await until(() => evaluate('getSelection().toString() === "PDF MASTER END"'), 'PDF search selects an initially undrawn page');
    await until(() => evaluate('Boolean(' + ui('.pdf-stage[data-page="10"] canvas.pdf-page') + '?.width)'), 'paint the initially undrawn page when search makes it visible');
    passed('PDF-R030');
    await click('.document-reading-controls button[aria-label="放大"]');
    await until(() => evaluate(ui('.document-reading-controls input[data-zoom]') + '.value === "135%"'), 'zoom after selecting PDF search result');
    await until(() => evaluate('getSelection().toString() === "PDF MASTER END"'), 'rerasterization keeps the found text selected');
    passed('PDF-R062');
    await toggleMax(false);

    const readingGuide = 'pdf-10-facing-pages.pdf';
    const pdfPages = '.pdf-reader-row .pdf-stage:not([hidden])';
    const visiblePdfPages = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(pdfPages)}), page => +page.dataset.page)`);
    const selectedStory = page => '.pdf-stage[data-page="' + page + '"]';
    await openOffice(readingGuide, selectedStory(1) + ' canvas.pdf-page');
    assert.equal(await evaluate(ui('button[aria-label="对页"]') + '.getAttribute("aria-pressed")'), 'true');
    assert.deepEqual(await visiblePdfPages(), [1]);
    const separateCover = 'button[aria-label="独立封面"]';
    await hit('disable the isolated PDF cover', separateCover + '[aria-pressed="true"]');
    await until(async () => (await visiblePdfPages()).join(',') === '1,2', 'disabling the cover pairs physical pages 1 and 2');
    const leftOf = page => ui(selectedStory(page)) + '.getBoundingClientRect().left';
    assert.ok(await evaluate(leftOf(2) + ' < ' + leftOf(1)), 'the second physical page is to the left in a right-to-left spread');
    await until(() => evaluate('Boolean(' + ui(selectedStory(2) + ' canvas.pdf-page') + ')'), 'both sides render on the spread');
    await hit('advance by a spread', '.document-reading-controls button[aria-label="下一页"]:not(:disabled)');
    await until(async () => (await visiblePdfPages()).join(',') === '3,4' && await atPage(3), 'next page goes to the next spread, not the facing page');
    passed('PDF-R003');
    await hit('restore the isolated PDF cover', separateCover + '[aria-pressed="false"]');
    await until(async () => (await visiblePdfPages()).join(',') === '2,3' && await atPage(3), 'adding a cover regroups pages and keeps the selected page');
    await valueOf(pageField, '1');
    await until(async () => (await visiblePdfPages()).join(',') === '1' && await atPage(1), 'first page is isolated again');
    passed('PDF-R005');
    await hit('show all facing pages in a scrollable stack', 'button[aria-label="对页连续"]');
    await until(async () => (await visiblePdfPages()).length === 7, 'all seven pages remain present in paired rows');
    assert.equal(await evaluate('document.querySelectorAll(".pdf-reader-row").length'), 4);
    await evaluate(ui('.document-body') + '.scrollTop = ' + ui('.document-body') + '.scrollHeight');
    await until(async () => await atPage(7) && await evaluate(ui(selectedStory(7) + ' .pdf-text') + '?.textContent.includes("FACING PAGES END 07")'),
      'scrolling a facing document reaches and draws the last physical page');
    await shot('checklist-pdf-facing-pages');
    passed('PDF-R004');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('document layout tools', '[role=tab][aria-label="工具"]');
    await hit('change the layout written in the PDF catalog', 'button[aria-label="打开时的页面排列"]');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      const layout = form.querySelector('[aria-label="页面排列"]');
      const direction = form.querySelector('[aria-label="阅读方向"]');
      if (layout.value !== 'TwoPageLeft' || direction.value !== 'R2L') throw new Error('The native reading preferences are missing');
      layout.value = 'TwoColumnRight'; direction.value = 'L2R'; form.requestSubmit();
    })()`);
    await saveDocument();
    const facingPdf = readFileSync(join(project, readingGuide));
    assert.match(facingPdf.toString('latin1'), /\/PageLayout\s*\/TwoColumnRight/u);
    assert.match(facingPdf.toString('latin1'), /\/Direction\s*\/L2R/u);
    await readable('saved facing configuration is available to the reader');
    assert.ok(await evaluate(leftOf(6) + ' < ' + leftOf(7)), 'the visible pair switches to the saved left-to-right reading order');
    await toggleMax(false);

    const pdfPresentation = 'pdf-11-native-presentation.pdf';
    await openOffice(pdfPresentation, '.pdf-stage[data-page="2"] canvas.pdf-page');
    const pdfZoom = '.document-reading-controls input[data-zoom]';
    await until(async () => await atPage(2) && await evaluate(`(() => {
      const page = ${ui('.pdf-stage[data-page="2"]')};
      const area = ${ui('.document-body')};
      return ${ui(pdfZoom)}?.value === '125%' && Math.abs(page.getBoundingClientRect().top - area.getBoundingClientRect().top - 8) < 2;
    })()`), 'the authored PDF opening destination and zoom position the actual paper on fresh open');
    const scrollButton = '.document-reading-controls button[aria-label="自动滚动"]';
    const setScrollRate = async rate => {
      await hit('choose a continuous reading speed', '.document-reading-controls button[aria-label="滚动速度"]:not([hidden])');
      await hit('choose speed ' + rate, '[role=menuitem][aria-label="' + rate + ' 像素/秒"]');
    };
    await setScrollRate(30);
    await call('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-reduced-motion', value: 'no-preference' }] });
    const readerView = () => evaluate(`(() => {
      const area = ${ui('.document-body')};
      return { page: ${ui(pageField)}?.value, zoom: ${ui(pdfZoom)}?.value, top: area.scrollTop, width: area.clientWidth, height: area.clientHeight };
    })()`);
    const readingBefore = await readerView();
    const presentationButton = '.document-reading-controls button[aria-label="全屏放映"]';
    const inFullscreen = '.pdf-presentation:fullscreen';
    await mouseClick(presentationButton);
    const stage = inFullscreen + ' .pdf-presentation-stage';
    const playPage = number => stage + ' .pdf-presentation-page[data-page="' + number + '"] canvas';
    await until(() => evaluate('Boolean(' + ui(playPage(2)) + ' && ' + ui(stage) + '?.getAttribute("aria-busy") === "false")'), 'actual fullscreen starts from the reader page');
    passed('PDF-R020');
    const dwell = Date.now();
    await delay(850);
    assert.equal(await evaluate('Boolean(' + ui(playPage(3)) + ')'), false, 'the timed page remains visible until its active duration');
    await until(() => evaluate('Boolean(' + ui(playPage(3)) + '?.parentElement.getAnimations().length)'), 'the authored wipe animates when entering the next page');
    assert.ok(Date.now() - dwell >= 1850, 'PDF page dwell uses the file’s positive sample duration');
    await until(() => evaluate('Boolean(' + ui(playPage(3)) + ' && ' + ui(stage) + '?.getAttribute("aria-busy") === "false")'), 'the entered page finishes drawing and transitioning');
    assert.equal(await evaluate(ui(stage) + '.querySelectorAll("canvas").length'), 1);
    assert.ok(await evaluate(`(() => {
      const stage = ${ui(stage)}.getBoundingClientRect();
      const canvas = ${ui(playPage(3))};
      const view = canvas.getBoundingClientRect();
      return getComputedStyle(canvas).objectFit === 'contain' && Math.abs(view.width - stage.width) < 1 && Math.abs(view.height - stage.height) < 1;
    })()`), 'the whole PDF page fits within its full-screen stage');
    passed('PDF-R021');
    await shot('checklist-pdf-native-presentation');
    await mouseClick(inFullscreen + ' button[aria-label="退出全屏放映"]');
    await until(() => evaluate('!document.fullscreenElement && !document.querySelector(".pdf-presentation")'), 'close native full screen');
    await call('Emulation.setEmulatedMedia', { features: [] });
    try {
      await until(async () => {
        const view = await readerView();
        return view.page === readingBefore.page && view.zoom === readingBefore.zoom && Math.abs(view.top - readingBefore.top) < 3;
      }, 'the ordinary reader keeps the original page, zoom and scroll position');
    } catch (cause) {
      throw new Error(JSON.stringify({ readingBefore, readingAfter: await readerView() }), { cause });
    }
    await until(() => evaluate('document.visibilityState === "visible"'), 'return the reader to the foreground before checking automatic scrolling');
    assert.equal(await evaluate(ui(scrollButton) + '.getAttribute("aria-pressed")'), 'false');
    const scrollTop = () => evaluate(ui('.document-body') + '.scrollTop');
    const scrollFor = async duration => {
      const start = await scrollTop();
      await click(scrollButton);
      await evaluate(`(() => {
        const area = ${ui('.document-body')}, button = ${ui(scrollButton)};
        const samples = window.pdfScrollSamples = [];
        function sample(now) {
          if (window.pdfScrollSamples !== samples) return;
          samples.push([now, area.scrollTop, document.visibilityState, button.getAttribute('aria-pressed')]);
          if (samples.length < 180) requestAnimationFrame(sample);
        }
        sample(performance.now());
      })()`);
      await delay(duration);
      await click(scrollButton);
      const distance = (await scrollTop()) - start;
      const samples = await evaluate('(() => {const frames=window.pdfScrollSamples;delete window.pdfScrollSamples;return frames})()');
      console.log('PDF auto-scroll',JSON.stringify({start,distance,samples}));
      return distance;
    };
    const slowPixels = await scrollFor(450);
    assert.ok(slowPixels >= 5 && slowPixels <= 28, 'the 30 px/s continuous rhythm carries through fullscreen');
    passed('PDF-R022');
    await setScrollRate(240);
    const fastPixels = await scrollFor(450);
    assert.ok(fastPixels > slowPixels + 35 && fastPixels >= slowPixels * 3, 'the chosen speed changes the physical scrolling rate');
    passed('PDF-R023');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('open PDF page navigation from the home ribbon', '[role=tab][aria-label="开始"]');
    await until(() => evaluate('Boolean(' + ui('.office-page-tools input[type=number]') + ')'), 'PDF editing page controls');
    await valueOf('.office-page-tools input[type=number]', '3');
    await evaluate('new Promise(resolve => requestAnimationFrame(resolve))');
    await hit('edit native presentation properties', '[role=tab][aria-label="工具"]');
    await hit('set the selected page dwell', 'button[aria-label="设置页停留时间"]');
    await until(() => evaluate('Boolean(' + ui('.form-popover input[type=number]:enabled') + '?.form)'),
      'page dwell form mounted and editable');
    await evaluate(`(() => { const control = ${ui('.form-popover input[type=number]')};
      control.value = '1.75'; control.form.requestSubmit(); })()`);
    await waitForForm();
    const playedDoc = await activeDocument();
    const currentPdfModel = async () => (await host.runtime.dispatch('document.preview', { id: playedDoc, page: 3 })).content;
    await until(async () => (await currentPdfModel()).pageSizes[2].presentation.duration === 1.75, 'selected page has the new dwell');
    await hit('set a new page transition', 'button[aria-label="页面切换"]');
    await hit('select the push transition', '[role=menuitem][aria-label="推进"]');
    await until(()=>evaluate('Boolean('+ui('.form-popover form [aria-label="切换方向"]')+')'),'render PDF transition settings for the active page');
    await evaluate(`(() => { const form = ${ui('.form-popover form')};
      form.querySelector('input[type=number]').value = '0.45';
      form.querySelector('[aria-label="切换方向"]').value = '270'; form.requestSubmit(); })()`);
    await waitForForm();
    await until(async () => (await currentPdfModel()).pageSizes[2].presentation.transition.style === 'Push', 'selected page has the updated native transition');
    await hit('show PDF zoom in the home ribbon', '[role=tab][aria-label="开始"]');
    await valueOf('.office-page-tools input[data-zoom]', '160%');
    await hit('store the zoom using the PDF tools ribbon', '[role=tab][aria-label="工具"]');
    await hit('save the zoom from the current view', 'button[aria-label="保存当前缩放为打开视图"]');
    await until(async () => (await currentPdfModel()).openDestination.parameters[2] === 1.6, 'the opening zoom is saved as an XYZ destination');
    await saveDocument();
    const savedPdf = readFileSync(join(project, pdfPresentation)).toString('latin1');
    assert.match(savedPdf, /\/Dur\s+1\.75/u);
    assert.match(savedPdf, /\/S\s*\/Push[\s\S]*?\/Di\s+270/u);
    assert.match(savedPdf, /\/XYZ\s+null\s+null\s+1\.6/u);
    const savedModel = await currentPdfModel();
    assert.equal(savedModel.openDestination.pageNumber, 3);
    assert.equal(savedModel.pageSizes[2].presentation.steps.nodes.length, 3);
    passed('PDF-E134', 'PDF-E135', 'PDF-E136');
    await readable('saved presentation settings return to the reader');
    await toggleMax(false);

    await openOffice('pdf-12-presentation-layers.pdf', '.pdf-stage[data-page="1"] canvas.pdf-page');
    await mouseClick(presentationButton);
    const presented = number => evaluate(`Boolean(${ui(playPage(number))} && ${ui(stage)}?.getAttribute('aria-busy') === 'false')`);
    const pdfKey = async (key, code) => {
      await call('Input.dispatchKeyEvent', { type: 'keyDown', key, windowsVirtualKeyCode: code });
      await call('Input.dispatchKeyEvent', { type: 'keyUp', key, windowsVirtualKeyCode: code });
    };
    const colors = selector => evaluate(`(() => {
      const canvas = ${ui(selector)};
      if (!canvas) return null;
      const context = canvas.getContext('2d');
      return [100, 320].map(x => Array.from(context.getImageData(
        Math.floor(canvas.width * x / 420), Math.floor(canvas.height * 100 / 300), 1, 1).data));
    })()`);
    const isColor = (pixel, channel) => pixel && pixel[3] > 245 && pixel[channel] > 170
      && pixel[(channel + 1) % 3] < 40 && pixel[(channel + 2) % 3] < 40;
    const isWhite = pixel => pixel?.slice(0, 3).every(channel => channel > 245);
    const phase = async (red, green) => {
      if (!await presented(2)) return false;
      const pixels = await colors(playPage(2));
      return pixels && (red ? isColor(pixels[0], 0) : isWhite(pixels[0]))
        && (green ? isColor(pixels[1], 1) : isWhite(pixels[1]));
    };
    await until(() => presented(1), 'sub-page presentation opens on the entry paper');
    await pdfKey('ArrowRight', 39);
    await until(() => phase(true, false), 'native next-entry action shows only the red group on paper 2');
    await pdfKey('ArrowRight', 39);
    await until(() => phase(false, true), 'sub-page forward and radio exclusivity show only green on the same paper');
    await until(() => phase(true, true), 'node dwell and PreserveRB false reveal both layers before leaving paper 2');
    await mouseClick(inFullscreen + ' button[aria-label="按文档停留时间翻页"]');
    await pdfKey('ArrowLeft', 37);
    await until(() => phase(false, true), 'sub-page backward restores green without following a page link');
    await pdfKey('ArrowLeft', 37);
    await until(() => phase(true, false), 'sub-page previous returns to the first phase');
    await pdfKey('ArrowRight', 39);
    await until(() => phase(false, true), 'showing green again makes reader layer isolation observable');
    await shot('checklist-pdf-presentation-layers');
    await mouseClick(inFullscreen + ' button[aria-label="退出全屏放映"]');
    await until(() => evaluate('!document.fullscreenElement && !document.querySelector(".pdf-presentation")'), 'sub-page full screen closes');
    const readerPhase = '.pdf-stage[data-page="2"] canvas.pdf-page';
    await valueOf(pageField, '2');
    await until(async () => {
      const pixels = await colors(readerPhase);
      return pixels && isColor(pixels[0], 0) && (pixels[1][3] === 0 || isWhite(pixels[1]));
    }, 'PDF layer actions stay inside the presentation');
    passed('PDF-P240');
    await toggleMax(false);

    const actionPdf = 'pdf-13-actions-and-annotation-properties.pdf';
    await openOffice(actionPdf, '.pdf-stage[data-page="2"] canvas.pdf-page');
    await until(async () => await atPage(2) && await evaluate(ui(pdfZoom) + '?.value === "130%"'),
      'the real reader follows the original GoTo opening action');
    await valueOf(pageField, '1');
    await until(()=>atPage(1),'settle on the physical page containing the FitR link');
    const localLink = '.pdf-stage[data-page="1"]:not([hidden]) .pdf-internal-link[aria-label="跳到 PDF 第 3"]';
    await hit('the indirect annotation rectangle is a real link to page three', localLink);
    await until(() => atPage(3), 'activate the local FitR action normally');
    const markedCanvas = '.pdf-stage[data-page="3"] canvas.pdf-page';
    await until(() => evaluate(`(() => {
      const canvas = ${ui(markedCanvas)};
      if (!canvas) return false;
      const pixel = canvas.getContext('2d').getImageData(Math.floor(canvas.width * 140 / 510),
        Math.floor(canvas.height * (640 - 324) / 640), 1, 1).data;
      return pixel[0] < 35 && pixel[1] > 120 && pixel[1] < 160 && pixel[2] > 45 && pixel[2] < 70 && pixel[3] > 245;
    })()`), 'the chosen appearance state paints the original green vector in the indirect rectangle');
    passed('PDF-P228', 'PDF-P231', 'PDF-P232', 'PDF-P245', 'PDF-P252', 'PDF-P253');
    await shot('checklist-pdf-action-destination');
    await toggleMax(false);

    // Native AcroForm controls and page appearance.
    {
      const name = 'pdf-14-form-tree-and-validation.pdf';
      await openOffice(name, '.pdf-stage[data-page="1"] canvas.pdf-page');
      await valueOf(pageField, '2');
      await until(() => atPage(2), 'show the page containing the memo widget');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open form tools on the unsigned sample', '[role=tab][aria-label="填写并签名"]');
      await hit('show the native form fields', '.office-ribbon-body button[aria-label="填写字段"]');
      const id = await activeDocument();
      const form = async () => (await host.runtime.dispatch('document.preview', { id, page: 2 })).content.formFields;
      const equals = async (name, value) => (await form()).find(field => field.name === name)?.value === value;
      const memo = '.office-properties textarea[aria-label="inspection.memo"]';
      const checked = '.office-properties input[type=checkbox][aria-label="reviewed"]';
      const choice = '.office-properties select[aria-label="status"]';
      const radio = '.office-properties select[aria-label="shift"]';
      await until(() => evaluate(`${ui(memo)}?.value === 'Bay 07\\nOK' && ${ui(memo)}.dataset.maxLength === '12'`), 'combined widget inherits its multiline limit and shows decoded original text');
      const paper = '.pdf-stage[data-page="2"] canvas.pdf-page';
      const widgetPixels = () => evaluate(`(() => {
        const canvas = ${ui(paper)};
        if (!canvas?.width) return;
        const data = canvas.getContext('2d').getImageData(Math.floor(canvas.width * 54 / 612),
          Math.floor(canvas.height * 160 / 792), Math.max(1, Math.floor(canvas.width * 97 / 612)),
          Math.max(1, Math.floor(canvas.height * 69 / 792))).data;
        let hash = 0;
        for (let i = 0; i < data.length; i++) hash = Math.imul(hash ^ data[i], 16777619);
        return hash;
      })()`);
      await until(async () => (await widgetPixels()) !== undefined, 'memo widget is visible on page two');
      const originalAppearance = await widgetPixels();
      await valueOf(memo, 'QZ-7\nCHECK');
      await until(() => equals('inspection.memo', 'QZ-7\nCHECK'), 'multiline input reaches the native field value');
      passed('PDF-E167');
      await until(async () => (await widgetPixels()) !== undefined && await widgetPixels() !== originalAppearance, 'the edited widget repaints on the page');
      passed('PDF-E171');
      await evaluate(`${ui(memo)}.focus(); ${ui(memo)}.select();`);
      await call('Input.insertText', { text: '123456789012345' });
      assert.equal(await evaluate(ui(memo) + '.value'), '123456789012');
      await evaluate(`${ui(memo)}.dispatchEvent(new Event('change', { bubbles: true })); ${ui(memo)}.blur();`);
      await until(() => equals('inspection.memo', '123456789012'), 'the limited value reaches the native field');
      passed('PDF-E173');
      // A required field may have an invalid draft, but never a committed empty value.
      const committed = async () => {
        const {revision,cursor,historyNode,savedNode} = await host.runtime.dispatch('document.status',{id});
        return {revision,cursor,historyNode,savedNode,bytes:readFileSync(join(project,name))};
      };
      const limited = await committed();
      await hit('clear the real required memo', 'button[aria-label="清空 inspection.memo"]');
      await until(()=>evaluate(`${ui(memo)}?.value === '' && ${ui(memo)}.getAttribute('aria-invalid') === 'true'
        && !${ui(memo)}.closest('.office-form-row').querySelector('.office-form-error').hidden`),'empty required draft has an inline error');
      assert.ok(await equals('inspection.memo','123456789012'));
      assert.deepEqual(await committed(),limited);
      await shot('required-memo-draft');
      await valueOf(memo, 'Bay 12\nOK');
      await until(() => equals('inspection.memo', 'Bay 12\nOK'), 'replace empty value with a valid memo');
      await until(()=>evaluate(`${ui(memo)}?.getAttribute('aria-invalid') === 'false'
        && ${ui(memo)}.closest('.office-form-row').querySelector('.office-form-error').hidden`),'retire the required memo error after the valid revision');
      passed('PDF-E172');
      const valid = await committed();
      await click(checked);
      await until(() => evaluate(`!${ui(checked)}.checked && ${ui(checked)}.getAttribute('aria-invalid') === 'true'`),
        'required checkbox keeps Off as an invalid draft');
      assert.ok(await equals('reviewed','Yes'));
      assert.deepEqual(await committed(),valid);
      await click(checked);
      assert.ok(await evaluate(`${ui(checked)}.checked && ${ui(checked)}.getAttribute('aria-invalid') === 'false'`));
      assert.deepEqual(await committed(),valid);
      passed('PDF-E169');
      await valueOf(choice, 'R');
      await until(() => equals('status', 'R'), 'choice stores its declared export value');
      assert.equal(await evaluate(ui(choice) + '.selectedOptions[0].label'), 'Review complete');
      passed('PDF-E168');
      await hit('clear a single-select choice', 'button[aria-label="清空 status"]');
      await until(() => equals('status', undefined), 'choice is cleared without changing its options');
      passed('PDF-E174');
      await valueOf(radio, 'PM');
      await until(() => equals('shift', 'PM'), 'the radio group keeps one selected option');
      assert.deepEqual((await form()).find(field => field.name === 'shift').widgets.map(widget => widget.appearanceState), ['Off', 'PM']);
      passed('PDF-E170');
      await saveDocument();
      await shot('checklist-pdf-form-tree');
      await toggleMax(false);
    }
    // End of native form controls checks.

    // Add native AcroForm fields to the drawn page and modify an existing nested field.
    {
      const name = 'pdf-16-form-field-design.pdf';
      const canvas = page => `.pdf-stage[data-page="${page}"] canvas.pdf-page`;
      await openOffice(name, canvas(1));
      await evaluate(ui('button.document-mode[aria-label="编辑"]') + '?.click()');
      const formTab = '[role=tab][aria-label="填写并签名"]';
      await hit('open the PDF field design tools', formTab);
      const id = await activeDocument();
      const preview = async page => (await host.runtime.dispatch('document.preview', { id, page })).content;
      const find = async (name, page = 1) => (await preview(page)).formFields.find(item => item.name === name);
      const menuItem = label => `[role=menuitem][aria-label="${label}"]`;
      const setForm = values => until(() => evaluate(`(() => {
        const form = ${ui('.form-popover form')};
        if (!form) return false;
        for (const [label, value] of Object.entries(${JSON.stringify(values)})) {
          form.querySelector('[aria-label="' + label + '"]').value = value;
        }
        form.requestSubmit();
        return true;
      })()`), 'open and submit native PDF field properties '+Object.keys(values).join(', '));
      const point = async (x, y) => {
        await until(() => evaluate(`${ui(canvas(1))}?.width > 0`), 'the form design canvas is ready for placement');
        await evaluate(`(() => {
          const page = ${ui(canvas(1))};
          const rect = page.getBoundingClientRect();
          page.dispatchEvent(new PointerEvent('pointerup', { bubbles: true,
            clientX: rect.left + rect.width * ${x} / 612, clientY: rect.top + rect.height * (792 - ${y}) / 792 }));
        })()`);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      for (const [caption, name, type, widgets, entry, x, y, extra] of [
        ['文本域', 'Manifest', 'Tx', 1, 'E175', 55, 571],
        ['下拉选择域', 'Destination', 'Ch', 1, 'E176', 295, 571, { '选项（每行一个）': 'North route\nSouth route' }],
        ['复选框', 'Sealed', 'Btn', 1, 'E177', 55, 426],
        ['单选按钮组', 'Receiving', 'Btn', 2, 'E178', 277, 438, { '选项（每行一个）': 'Day\nNight' }],
        ['签名域', 'Approval', 'Sig', 1, 'E179', 55, 274],
        ['按钮', 'Followup', 'Btn', 1, 'E180', 349, 274, { '按钮文字': 'Follow up' }],
      ]) {
        await point(x, y);
        await hit('open the form field type menu', 'button[aria-label="添加表单字段"]');
        await hit('add ' + caption, menuItem(caption));
        await setForm({ '字段名': name, ...extra });
        await waitForForm();
        await until(async () => {
          const field = await find(name);
          return field?.type === type && field.widgets.length === widgets && field.widgets.every(widget => widget.appearance.normal.length);
        }, 'the ' + name + ' definition and its appearance enter the native page');
        passed('PDF-' + entry);
      }
      await saveDocument();
      await shot('checklist-pdf-created-form-fields');
      await readable('return to PDF reader to select the existing fields');
      await hit('keep the field-design page fixed while opening the side panel',
        '.document-reading-controls:not([hidden]) button[aria-label="单页查看"]');
      await valueOf(pageField, '2');
      await until(() => atPage(2), 'show the page with the original nested field');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show the existing PDF field design controls', formTab);
      await until(() => evaluate(`${ui(canvas(2))}?.width > 0`), 'the selected page finishes rasterizing in edit mode');
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      const edit = async (caption, fieldName, values) => {
        const latest = (await preview(2)).astRevision.revision;
        await until(() => evaluate(ui('.pdf-stage[data-page="2"]:not([hidden]) .pdf-surface')+
          '?.dataset.pdfRevision==='+JSON.stringify(String(latest))), 'display current field revision before '+caption);
        await hit(caption, `button[aria-label="${caption}"]:not(:disabled)`);
        await hit('select the native field ' + fieldName, menuItem(fieldName));
        await setForm(values);
        await waitForForm();
      };
      await edit('重命名字段', 'intake.reference', { '字段名': 'review' });
      await until(async () => Boolean(await find('intake.review', 2)), 'native qualified name changes');
      passed('PDF-E181');
      await edit('编辑字段默认值', 'intake.review', { '默认值': 'RUN-900' });
      await until(async () => (await find('intake.review', 2))?.defaultValue === 'RUN-900', 'native default is updated');
      assert.equal((await find('intake.review', 2)).value, 'RUN-418');
      await hit('reset field values to the changed default', 'button[aria-label="重置表单"]');
      await until(async () => (await find('intake.review', 2))?.value === 'RUN-900', 'reset uses the authored default');
      passed('PDF-E182');
      await edit('编辑字段说明', 'intake.review', { '字段说明': '到站清单' });
      await hit('show the field descriptions in the inspector', 'button[aria-label="填写字段"]');
      await until(() => evaluate(`Array.from(document.querySelectorAll('.office-form-row label')).some(label => label.textContent.includes('到站清单'))`), 'field inspector displays the authored alternate name');
      passed('PDF-E183');
      assert.equal((await find('intake.review', 2)).widgets[0].pageNumber, 2);
      await hit('open page navigation after showing the field inspector', '[role=tab][aria-label="开始"]');
      await valueOf('.office-page-tools input[type=number]', '2');
      await until(() => evaluate(`Boolean(${ui('.pdf-stage[data-page="2"]:not([hidden]) canvas.pdf-page')}?.width)`),
        'make the known page-2 widget visible again');
      await hit('return to the page-2 field design tools', formTab);
      await edit('调整字段尺寸', 'intake.review', { '宽度（pt）': '302.5', '高度（pt）': '44.25' });
      await until(async () => JSON.stringify((await find('intake.review', 2))?.widgets[0].rect) === '[55,517.75,357.5,562]', 'chosen Widget gets exact point dimensions');
      await saveDocument();
      await until(() => evaluate(`(() => {
        const page = ${ui(canvas(2))};
        const pixel = page.getContext('2d').getImageData(Math.floor(page.width * 331 / 612), Math.floor(page.height * (792 - 537) / 792), 1, 1).data;
        return pixel[2] > pixel[0] + 20;
      })()`), 'the resized native field appearance extends past its original edge');
      const bytes = readFileSync(join(project, name)).toString('latin1');
      assert.match(bytes, /\/T \(review\)/u);
      assert.match(bytes, /\/DV \(RUN-900\)/u);
      assert.match(bytes, /\/Rect \[55 517\.75 357\.5 562\]/u);
      passed('PDF-E184');
      await shot('checklist-pdf-edited-form-field');
      await toggleMax(false);
    }

  }

  if (checklist || pdfLegacyChecklist && ['1','review'].includes(pdfLegacyScope)) {
    // Native PDF review on a sample with authored annotations and selectable text on two pages.
    {
      const name = 'pdf-18-annotation-review-and-measurement.pdf';
      const canvas = page => `.pdf-stage[data-page="${page}"] canvas.pdf-page`;
      const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      const reviewButton = label => hit(label, `button[aria-label="${label}"]:not(:disabled)`);
      const form = async values => {
        await until(() => evaluate('Boolean(' + ui('.form-popover form') + ')'), 'PDF annotation editor opens');
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          for (const [label, value] of Object.entries(${JSON.stringify(values)})) {
            const control = form.querySelector('[aria-label="' + label + '"]');
            if (!control) throw new Error('Missing PDF annotation form field ' + label);
            control.value = value;
          }
          form.requestSubmit();
        })()`);
        await waitForForm();
        await settle();
      };
      const gesture = async events => {
        await until(()=>evaluate(ui(canvas(1))+'?.width > 0'),'remount the first review page after the last native edit');
        await evaluate(`(() => {
        const paper = ${ui(canvas(1))};
        const rect = paper.getBoundingClientRect();
        for (const [type, x, y] of ${JSON.stringify(events)}) {
          if (type === 'Enter') window.dispatchEvent(new KeyboardEvent('keydown', { key: type, bubbles: true }));
          else paper.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerId: 71, button: 0,
            clientX: rect.left + rect.width * x / 612, clientY: rect.top + rect.height * (792 - y) / 792 }));
        }
        })()`);
      };
      const drag = (start, finish, middle = []) => gesture([['pointerdown', ...start],
        ...middle.map(point => ['pointermove', ...point]), ['pointerup', ...finish]]);
      const drawn = mode => until(() => evaluate('Boolean(' + ui(`[data-pdf-drawing="${mode}"]`) + ')'), 'PDF drawing gesture is active');
      await resize(1600, 1000);
      await openOffice(name, canvas(1));
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open the native review ribbon', '[role=tab][aria-label="批注"]');
      await until(() => evaluate(`${ui(canvas(1))}?.width > 0`), 'the first review page is painted');
      await settle();
      const id = await activeDocument();
      const index = async () => (await host.runtime.dispatch('document.preview', { id, page: 1 })).content.annotationIndex;
      const named = async contents => (await index()).find(annotation => annotation.contents === contents);
      const annotation = async (label, predicate) => {
        const item = await until(async () => (await index()).find(predicate), label);
        assert.ok(item.appearance?.normal[0]?.ref, label + ': the native appearance exists');
        await settle();
        return item;
      };
      for (const [position, subtype, label] of [
        [140, 'Highlight', '高亮'], [141, 'Underline', '下划线'], [142, 'StrikeOut', '删除线'], [143, 'Squiggly', '波浪线'],
      ]) {
        await until(() => evaluate(`Boolean(${ui('.pdf-stage[data-page="1"] [data-office-pdf-text]')})`), 'the PDF text layer is selectable');
        await evaluate(`(() => {
          const page = ${ui('.pdf-stage[data-page="1"]')};
          const runs = [...page.querySelectorAll('[data-office-pdf-text]')];
          const start = runs.find(span => span.textContent.includes('Confirm the outbound label'));
          const end = runs.find(span => span.textContent.includes('Record the gate identifier'));
          const range = document.createRange();
          range.setStart(start.firstChild, 0);
          range.setEnd(end.firstChild, end.firstChild.length);
          const selection = window.getSelection();
          selection.removeAllRanges();
          selection.addRange(range);
          const rect = end.getBoundingClientRect();
          end.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, clientX: rect.left + 3, clientY: rect.top + 3 }));
        })()`);
        await settle();
        await reviewButton(label);
        const markup = await annotation('native ' + subtype + ' writes separate quads across selected lines',
          item => item.subtype === subtype && item.quadPoints?.length >= 16);
        const rightEdges = [];
        for (let i = 0; i < markup.quadPoints.length; i += 8) rightEdges.push(Math.max(...markup.quadPoints.slice(i, i + 8).filter((_, index) => index % 2 === 0)));
        for (const x of [196.072, 186.064]) {
          assert.ok(rightEdges.some(edge => Math.abs(x - edge) < 1), label + ': the highlight reaches the final glyph on each line');
        }
        passed('PDF-E' + position);
      }
      await evaluate('window.getSelection().removeAllRanges()');
      await gesture([['pointerup', 230, 515]]);
      const beforeShapes = new Set((await index()).map(item => item.id));
      await reviewButton('矩形标注');
      await annotation('new native rectangle', item => !beforeShapes.has(item.id) && item.subtype === 'Square');
      await gesture([['pointerup', 79, 479]]);
      await reviewButton('椭圆标注');
      await annotation('new native ellipse', item => item.subtype === 'Circle');
      passed('PDF-E144');
      await gesture([['pointerup', 260, 496]]);
      await reviewButton('文本框批注');
      await form({ '内容': 'Verify the loading mark' });
      await annotation('native free-text callout', item => item.subtype === 'FreeText' && item.contents === 'Verify the loading mark');
      passed('PDF-E145');
      await gesture([['pointerup', 564, 478]]);
      await reviewButton('便笺');
      await form({ '内容': '请核对出口', '作者': '复核人' });
      await annotation('Unicode note is available after native edit', item => item.subtype === 'Text' && item.contents === '请核对出口' && item.title === '复核人');
      passed('PDF-E146');
      await gesture([['pointerup', 390, 449]]);
      await reviewButton('图章');
      await form({ '图章类型': 'Draft', '说明': 'Draft reviewed' });
      await annotation('native draft stamp', item => item.subtype === 'Stamp' && item.iconName === 'Draft' && item.contents === 'Draft reviewed');
      passed('PDF-E147');
      await reviewButton('墨迹批注');
      await drawn('ink');
      await drag([120, 179], [155, 207], [[129, 201], [143, 195]]);
      await annotation('native ink preserves intermediate points', item => item.subtype === 'Ink' && item.inkList[0]?.length === 8);
      passed('PDF-E148');
      await reviewButton('箭头批注');
      await drawn('arrow');
      await drag([75, 315], [170, 346]);
      await annotation('native line has an open arrow end', item => item.subtype === 'Line' && item.lineEndings?.join(',') === 'None,OpenArrow');
      passed('PDF-E149');
      await reviewButton('插字符号');
      await drawn('annotation-point');
      await evaluate(`[...document.querySelectorAll('.pdf-stage[data-page="1"] [data-office-pdf-text]')].find(n=>n.textContent.includes('Record the gate identifier')).scrollIntoView({block:'center',inline:'nearest'})`);
      await settle();
      const gap=await evaluate(`(()=>{
        const span=[...document.querySelectorAll('.pdf-stage[data-page="1"] [data-office-pdf-text]')].find(n=>n.textContent.includes('Record the gate identifier'));
        const box=span.getBoundingClientRect();
        const x=box.left+box.width*.53,y=box.top+box.height/2;
        if(!document.elementFromPoint(x,y)?.closest('.pdf-stage[data-page="1"]'))throw new Error('Caret insertion gap is not visible');
        return {x,y};
      })()`);
      for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...gap,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
      await settle();
      await shot('pdf-review-inline-caret-gap');
      await form({ '插入文本': 'Insert the gate number' });
      await annotation('native caret and insert text', item => item.subtype === 'Caret' && item.contents === 'Insert the gate number');
      passed('PDF-E150');
      await gesture([['pointerup', 515, 462]]);
      await reviewButton('文件附件批注');
      await waitForFolder(project);
      const attachmentRow = pickerRow(join(project, 'clearance.txt'));
      await until(() => evaluate(`Boolean(${attachmentRow})`), 'the local attachment is listed');
      await evaluate(`${attachmentRow}.click(); ${pickerButton('确认')}.click()`);
      await until(() => evaluate(`!${pathPicker}`), 'the attachment was selected');
      await annotation('native FileAttachment exposes the embedded resource', item => item.subtype === 'FileAttachment' && item.fileAttachment?.filename === 'clearance.txt');
      passed('PDF-E151');
      await drag([74, 421], [160, 390]);
      await settle();
      await reviewButton('区域高亮');
      await annotation('native region highlight preserves the drawn rectangle', item => item.subtype === 'Highlight' && item.quadPoints?.length === 8
        && Math.abs(item.rect[0] - 74) < 1 && Math.abs(item.rect[1] - 390) < 1);
      passed('PDF-E152');
      await reviewButton('距离测量');
      await drawn('distance');
      await drag([220, 185], [328, 185]);
      await form({ '单位': 'cm', '每 72 个页面单位对应的长度': '9' });
      await annotation('native line measurement uses the authored calibration', item => item.subtype === 'Line' && item.measurement?.unitPerPoint === .125
        && Math.abs(item.measurement.value - 13.5) < .25);
      passed('PDF-E153');
      await reviewButton('面积测量');
      await drawn('area');
      await gesture([[210, 238], [306, 238], [306, 318], [210, 318]].map(point => ['pointerdown', ...point]).concat([['Enter']]));
      await form({ '每 72 个页面单位对应的长度': '9' });
      await annotation('native polygon measurement reports squared units', item => item.subtype === 'Polygon' && item.measurement?.unit === 'cm^2'
        && Math.abs(item.measurement.value - 120) < 1);
      passed('PDF-E154');
      await reviewButton('批注列表');
      const authors = '.pdf-review-list select[aria-label="筛选作者"]';
      await until(() => evaluate('Boolean(' + ui(authors) + ')'), 'the native review index appears');
      await valueOf(authors, 'Ada');
      const reviewRow = contents => '.pdf-review-row[data-pdf-review-annotation="' + contents + '"]';
      const chosen = async contents => reviewRow((await named(contents)).id);
      const first = await chosen('Check gate clearance');
      const second = await chosen('Review lift clearance');
      await until(() => evaluate(`document.querySelectorAll('.pdf-review-row').length === 2 && ${ui(first)} && ${ui(second)}`), 'Ada filter spans both pages');
      passed('PDF-E163');
      await click(first);
      await reviewButton('下一条批注');
      await until(() => evaluate(`${ui(second)}?.getAttribute('aria-current') === 'true' && Boolean(${ui('.pdf-stage[data-page="2"] .pdf-selected-annotation')})`),
        'next review annotation selects and reveals the second page');
      passed('PDF-E164');
      await valueOf(authors, '');
      const outline = await chosen('Handoff outline');
      await hit('select the authored outline', outline);
      await settle();
      await reviewButton('编辑批注');
      await form({ '颜色': '#1a66b3', '不透明度': '.45', '线宽': '3.5', '边框样式': 'D' });
      await annotation('outline color, opacity, width and dash update together', item => item.contents === 'Handoff outline'
        && item.color?.every((value, channel) => Math.abs(value - [26 / 255, .4, 179 / 255][channel]) < .0001)
        && item.opacity === .45 && item.borderStyle?.width === 3.5 && item.borderStyle?.style === 'D');
      passed('PDF-E155', 'PDF-E156', 'PDF-E158');
      await reviewButton('移动批注');
      await form({ '左位置': '390', '下位置': '345' });
      await annotation('the original outline moves to the specified page coordinates', item => item.contents === 'Handoff outline'
        && JSON.stringify(item.rect) === '[390,345,484,400]');
      passed('PDF-E157');
      await reviewButton('删除当前批注');
      await until(async () => !(await named('Handoff outline')), 'the selected outline is removed from the native page');
      passed('PDF-E162');
      await hit('select the original note to reply', first);
      const note = await named('Check gate clearance');
      await reviewButton('回复批注');
      await form({ '作者': 'E2E Reviewer', '回复内容': 'Lane verified' });
      await annotation('native reply retains its parent reference', item => item.contents === 'Lane verified' && item.inReplyToRef === note.ref);
      passed('PDF-E159');
      await reviewButton('解决批注');
      await form({ '作者': 'E2E Reviewer' });
      await until(async () => (await index()).some(item => item.inReplyToRef === note.ref && item.state === 'Completed'), 'the native review state becomes Completed');
      await until(() => evaluate(`${ui(first)}?.textContent.includes('已解决')`), 'the review card shows the resolved state');
      passed('PDF-E160');
      await reviewButton('重新打开批注');
      await form({ '作者': 'E2E Reviewer' });
      await until(async () => (await index()).some(item => item.inReplyToRef === note.ref && item.state === 'None'), 'the native review state is reopened');
      await until(() => evaluate(`Boolean(${ui(first)} && !${ui(first)}.textContent.includes('已解决'))`), 'the review card reflects the reopened state');
      passed('PDF-E161');
      await saveDocument();
      const bytes = readFileSync(join(project, name)).toString('latin1');
      assert.match(bytes, /\/IT \/LineDimension/u);
      assert.match(bytes, /\/IT \/PolygonDimension/u);
      assert.match(bytes, /\/State \(Completed\)/u);
      assert.match(bytes, /\/State \(None\)/u);
      await shot('checklist-pdf-annotation-review-and-measurement');
      await toggleMax(false);
      await resize(1280, 900);
    }

    // Native review interchange uses the real local picker and downloadable XFDF.
    {
      const name = 'pdf-19-annotation-exchange.pdf';
      const canvas = page => `.pdf-stage[data-page="${page}"] canvas.pdf-page`;
      const control = label => `button[aria-label="${label}"]:not(:disabled)`;
      await resize(1600, 1000);
      await openOffice(name, canvas(1));
      const original=readFileSync(join(project,name));
      const valid='pdf-19-review-exchange.xfdf',bad='pdf-19-review-invalid-page.xfdf';
      const targetCopy='pdf-19-annotation-roundtrip-input.pdf',exportCopy='pdf-19-annotation-roundtrip-export.xfdf';
      writeFileSync(join(project,targetCopy),original);
      writeFileSync(join(project,bad),readFileSync(join(project,valid),'utf8').replaceAll('page="1"','page="28"'));
      await evaluate(`${ui('button.document-mode[aria-label="编辑"]')}?.click()`);
      await hit('open PDF annotation exchange tools', '[role=tab][aria-label="批注"]');
      await until(() => evaluate(`${ui(canvas(1))}?.width > 0`), 'the review interchange target page is painted');
      const id = await activeDocument();
      const index = async () => (await host.runtime.dispatch('document.preview', { id:await activeDocument(),page:1 })).content.annotationIndex;
      const find = async name => (await index()).find(item => item.name === name);
      const annotationPreview='.pdf-annotation-import[open]';
      const applyImport=annotationPreview+' '+control('导入选定页的批注');
      async function chooseReview(filename) {
        await hit('choose an actual XFDF review file',control('导入批注'));
        await waitForFolder(project);
        const localReview=pickerRow(join(project,filename));
        await until(()=>evaluate(`Boolean(${localReview})`),'show the review file in the local picker');
        await evaluate(`${localReview}.click(); ${pickerButton('确认')}.click()`);
        await until(()=>evaluate(`Boolean(${ui(annotationPreview+' tbody tr')}) && !${pathPicker}`),'preview native annotation names, pages and authors');
      }
      await chooseReview(bad);
      await until(()=>evaluate(`Boolean(${ui(annotationPreview+' tr[data-result=conflict][data-page="29"]')})
        && ${ui(annotationPreview+' [role=status]')}?.textContent.includes('29') && !${ui(applyImport)}`),
        'explain the nonexistent page in the review data without writing it');
      assert.equal((await host.runtime.dispatch('document.status',{id})).cursor,0);
      await shot('pdf-xfdf-preview-invalid-page-scope');
      await hit('cancel the invalid XFDF import',annotationPreview+' '+control('取消'));
      await chooseReview(valid);
      await hit('exclude page two from the first import',annotationPreview+' input[aria-label="第 2 页"]');
      await until(()=>evaluate(`Boolean(${ui(annotationPreview+' tr[data-page="2"][data-excluded]')}) && Boolean(${ui(applyImport)})`),
        'show the exact selected import scope and the native name conflicts');
      await shot('pdf-xfdf-preview-one-page-and-author');
      await hit('apply only the first page of the native import',applyImport);
      await until(async () => (await find('nd-anchor'))?.contents === 'Verify Route D before release', 'the XFDF changes the native parent note');
      assert.equal(await find('nd-route'),undefined);
      await chooseReview(valid);
      await hit('exclude the already imported first page',annotationPreview+' input[aria-label="第 1 页"]');
      await hit('apply the second page of the native import',applyImport);
      await until(()=>find('nd-route'),'write only the second selected page');
      const parent = await find('nd-anchor');
      const reply = await find('nd-reply');
      assert.equal(reply.contents, '出口已核实 & logged');
      assert.equal(reply.inReplyToRef, parent.ref);
      assert.equal((await find('nd-route')).pageNumber, 2);
      await saveDocument();
      const stored = readFileSync(join(project, name)).toString('latin1');
      assert.match(stored, /\/NM \(nd-route\)/u);
      assert.match(stored, /\/IRT \d+ 0 R/u);
      passed('PDF-E165');
      await hit('open the imported review thread', control('批注列表'));
      const thread = `button[data-pdf-review-thread="${parent.id}"]`;
      const row = id => `.pdf-review-row[data-pdf-review-annotation="${id}"]`;
      await until(() => evaluate(`${ui(thread)}?.getAttribute('aria-expanded') === 'false' && !${ui(row(reply.id))}`), 'imported reply starts collapsed');
      await click(thread);
      await until(() => evaluate(`${ui(thread)}?.getAttribute('aria-expanded') === 'true' && Boolean(${ui(row(reply.id))})`), 'expanding the thread shows the native reply');
      await click(thread);
      await until(() => evaluate(`!${ui(row(reply.id))}`), 'collapsing the thread hides its children');
      await click(thread);
      await click(row(reply.id));
      passed('PDF-R070');
      await evaluate(`(() => {
        const original = HTMLAnchorElement.prototype.click;
        const makeUrl = URL.createObjectURL;
        const files = new Map();
        window.__mokrewReviewExports = [];
        URL.createObjectURL = function (file) {
          const url = makeUrl.call(URL, file);
          if (file.type === 'application/xfdf') files.set(url, file);
          return url;
        };
        HTMLAnchorElement.prototype.click = function () {
          if (!this.download.endsWith('-annotations.xfdf')) return original.call(this);
          files.get(this.href)?.text().then(text => window.__mokrewReviewExports.push({ name: this.download, text }));
        };
        window.__mokrewRestoreReviewDownload = () => {
          HTMLAnchorElement.prototype.click = original;
          URL.createObjectURL = makeUrl;
        };
      })()`);
      await hit('open the annotation export scopes', control('导出批注'));
      await hit('export the selected native reply', '[role=menuitem][aria-label="导出所选批注"]');
      await hit('confirm XFDF scope 1', '.pdf-annotation-export[open] button[aria-label="下载批注 XFDF"]');
      await until(() => evaluate('window.__mokrewReviewExports.length === 1'), 'the desktop exports the selected reply as XFDF');
      const one = (await evaluate('window.__mokrewReviewExports'))[0];
      assert.equal(one.name, 'pdf-19-annotation-exchange-annotations.xfdf');
      assert.match(one.text, /name="nd-reply"/u);
      assert.match(one.text, /inreplyto="nd-anchor"/u);
      assert.match(one.text, /name="nd-anchor"/u);
      assert.doesNotMatch(one.text, /name="nd-route"|name="nd-highlight"/u);
      const route = await find('nd-route');
      await hit('locate the imported route on page 2', row(route.id));
      await until(() => evaluate(`${ui(row(route.id))}?.getAttribute('aria-current') === 'true'
        && Boolean(${ui('.pdf-stage[data-page="2"] .pdf-selected-annotation')}) && ${ui(canvas(2))}?.width > 0`), 'choosing an annotation reveals its own page and geometry');
      passed('PDF-R071');
      await until(() => evaluate(`(() => {
        const page = ${ui(canvas(2))};
        const x = Math.round(300 / 612 * page.width);
        const y = Math.round((792 - 315) / 792 * page.height);
        const pixel = page.getContext('2d').getImageData(x, y, 1, 1).data;
        return pixel[2] > pixel[0] + 8 && pixel[0] > 150 && pixel[0] < 245;
      })()`), 'the imported polygon paints the fill color from its native appearance stream');
      passed('PDF-R069');
      await hit('choose a page-scoped XFDF export', control('导出批注'));
      await hit('export current selected page', '[role=menuitem][aria-label="导出所选页面的批注"]');
      await hit('confirm XFDF scope 2', '.pdf-annotation-export[open] button[aria-label="下载批注 XFDF"]');
      await until(() => evaluate('window.__mokrewReviewExports.length === 2'), 'the desktop exports only the selected page');
      const second = (await evaluate('window.__mokrewReviewExports'))[1].text;
      assert.match(second, /<line page="1"[^>]+name="nd-route"/u);
      assert.match(second, /<gesture>90,200;124,233;163,215<\/gesture>/u);
      assert.doesNotMatch(second, /<\w+ page="0"|name="nd-anchor"/u);
      await hit('show all reviewed page choices',control('导出批注'));
      await hit('export the full native annotation file','[role=menuitem][aria-label="导出全部批注"]');
      await hit('confirm XFDF scope 3', '.pdf-annotation-export[open] button[aria-label="下载批注 XFDF"]');
      await until(()=>evaluate('window.__mokrewReviewExports.length===3'),'generate the all-page XFDF export');
      const all=(await evaluate('window.__mokrewReviewExports'))[2].text;
      assert.match(all,/name="nd-route"/u);
      assert.match(all,/inreplyto="nd-anchor"/u);
      await evaluate('window.__mokrewRestoreReviewDownload()');
      if(savedChecklistSamples) {
        copyFileSync(join(project,name),join(savedChecklistSamples,'pdf-19-page-scoped-annotation-import-reopened.pdf'));
        writeFileSync(join(savedChecklistSamples,'pdf-19-all-native-comments.xfdf'),all);
      }
      await reopenSavedOffice(name,canvas(1));
      assert.equal((await find('nd-reply')).inReplyToRef,(await find('nd-anchor')).ref);
      assert.deepEqual((await find('nd-route')).rect,route.rect);
      assert.deepEqual(readFileSync(join(project,name)).subarray(0,original.length),original);
      const paperText=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'text',pageNumbers:[1,2]})).content.pages;
      const sourceBody=await paperText();
      writeFileSync(join(project,exportCopy),all);
      await toggleMax(false);
      await openOffice(targetCopy,canvas(1));
      await evaluate(`${ui('button.document-mode[aria-label="编辑"]')}?.click()`);
      await hit('reopen native review controls on the other actual copy','[role=tab][aria-label="批注"]');
      await chooseReview(exportCopy);
      await hit('reimport the complete exported XFDF into the other PDF',applyImport);
      await until(()=>find('nd-route'),'write exported native annotation geometry in the separate input copy');
      await saveDocument();
      await reopenSavedOffice(targetCopy,canvas(1));
      assert.deepEqual((await find('nd-route')).rect,route.rect);
      assert.deepEqual((await find('nd-route')).color,route.color);
      assert.equal((await find('nd-reply')).inReplyToRef,(await find('nd-anchor')).ref);
      assert.deepEqual(await paperText(),sourceBody);
      if(savedChecklistSamples) copyFileSync(join(project,targetCopy),join(savedChecklistSamples,'pdf-19-replayed-export-and-unchanged-page-text.pdf'));
      passed('PDF-E166');
      await shot('checklist-pdf-xfdf-native-interchange');
      await toggleMax(false);
      await resize(1280, 900);
    }

    // Create a new image-only PDF from the file navigator and save through the normal editor path.
    {
      const folder = join(project, 'scan-23-images');
      const names = ['01-intake-gray.jpg', '02-route-overlay.png', '03-release-turned.jpg', '04-final-review.webp'];
      const inputs = names.map(name => readFileSync(join(folder, name)));
      const folderRow = ui('.file-row[aria-label="scan-23-images"]');
      await until(() => evaluate(`Boolean(${folderRow})`), 'the full scan input packet is in the file tree');
      await evaluate(`${folderRow}.dispatchEvent(new MouseEvent('contextmenu', {bubbles: true, clientX: 130, clientY: 300}))`);
      await hit('start image conversion without a PDF document', '[role=menuitem][aria-label="图像转 PDF"]');
      await waitForFolder(project);
      await evaluate(`${pickerRow(folder)}.dispatchEvent(new MouseEvent('dblclick', {bubbles: true}))`);
      await waitForFolder(folder);
      for (const name of names) {
        await evaluate(`${pickerRow(join(folder, name))}.dispatchEvent(new MouseEvent('click', {bubbles: true, ctrlKey: true}))`);
      }
      await evaluate(`${pickerButton('确认')}.click()`);
      const dialog = '.pdf-compose-dialog[open]';
      const composer = ui(dialog);
      const thumb = `${composer}.querySelectorAll('.pdf-compose-paper img')`;
      await until(() => evaluate(`${composer}?.querySelectorAll('.pdf-compose-page').length === 4
        && [...${thumb}].every(image => image.complete && image.naturalWidth > 0)`), 'conversion shows all four decoded thumbnails');
      const order = () => evaluate(`[...${composer}.querySelectorAll('.pdf-compose-page')].map(row => row.dataset.source)`);
      assert.deepEqual(await order(), names);
      await click(dialog + ' button[aria-label="上移 · 03-release-turned.jpg"]');
      await click(dialog + ' button[aria-label="上移 · 03-release-turned.jpg"]');
      assert.deepEqual(await order(), [names[2], names[0], names[1], names[3]]);
      await valueOf(dialog + ' input[aria-label="图像 DPI"]', '144');
      await valueOf(dialog + ' input[aria-label="边距（pt）"]', '12');
      const name = 'desktop-composed-scan.pdf';
      await valueOf(dialog + ' input[aria-label="文件名"]', name);
      await shot('checklist-pdf-scan-compose');
      await click(dialog + ' button[aria-label="生成并打开 PDF"]');
      await until(() => evaluate(`!${composer} && Boolean(${ui('.tab[data-active=true] button[aria-label="' + name + '"]')})
        && Boolean(${ui('.document-pane canvas.pdf-page')})`), 'the generated PDF opens in the standard reader');
      const id = await activeDocument();
      const view = await host.runtime.dispatch('document.preview', { id, page: 1 });
      assert.equal(view.content.pageCount, 4);
      assert.deepEqual(view.content.pageSizes.map(page => [page.width, page.height]), [[364, 484], [384, 504], [504, 334], [434, 354]]);
      assert.equal(view.content.pages[0].textItems.length, 0);
      await click('button.document-mode[aria-label="编辑"]');
      await until(() => evaluate(`Boolean(${ui('.document-pane button.document-mode[aria-label="只读"]')})`), 'the native scan opens in edit mode');
      await evaluate(`${ui('.document-pane')}.dispatchEvent(new KeyboardEvent('keydown', {key: 's', metaKey: true, bubbles: true}))`);
      await waitForFolder(project);
      await evaluate(`${pickerButton('保存')}.click()`);
      const saved = join(project, name);
      await until(() => existsSync(saved), 'the scan is saved as a real PDF');
      assert.equal(readFileSync(saved).subarray(0, 8).toString(), '%PDF-1.7');
      for (const [index, image] of names.entries()) assert.deepEqual(readFileSync(join(folder, image)), inputs[index]);
      if (process.env.MOKREW_TEST_SCREENSHOTS) copyFileSync(saved, join(process.env.MOKREW_TEST_SCREENSHOTS, name));
      passed('PDF-E207');
    }

    // Exercise page-local failures and abort signals using the real four-page scan and its damaged copy.
    {
      const stage = page => '.pdf-stage[data-page="' + page + '"]';
      const bitmap = page => stage(page) + ' canvas.pdf-page';
      const retry = page => stage(page) + ' .pdf-page-error button[aria-label="重试此页"]';
      await openOffice('partially-damaged-scan.pdf', retry(1));
      if (await evaluate('Boolean(' + ui('button.document-mode[aria-label="只读"]') + ')')) {
        await readable('inspect the damaged document in the reader');
      }
      await valueOf('.document-reading-controls .page-controls input[aria-label="页码"]', '2');
      await until(() => evaluate(`Boolean(${ui(bitmap(2))})`), 'the next page renders even when the first content stream is damaged');
      passed('PDF-R031');
      await toggleMax(false);
      await openOffice('pdf-23-mixed-scan-image-reference.pdf', bitmap(1));
      await click('.document-reading-controls button[aria-label="单页查看"]');
      const navigate = page => valueOf('.document-reading-controls .page-controls input[aria-label="页码"]', String(page));
      await navigate(1);
      await until(() => evaluate(`${ui(stage(2))}.hidden && !${ui(bitmap(2))} && Boolean(${ui(bitmap(1))})`), 'second page has no retained raster in single-page mode');
      const id = await activeDocument();
      await evaluate(`(() => {
        const previous = window.fetch;
        const state = { failed: 0, recovered: 0, held: false, aborted: false };
        window.pdfPageRecoveryTest = state;
        window.fetchBeforePdfPageRecovery = previous;
        window.fetch = (url, options) => {
          if (url === '/api/action' && typeof options?.body === 'string') {
            const {action, args} = JSON.parse(options.body);
            if (action === 'document.preview' && args.id === ${JSON.stringify(id)} && args.view !== 'workbench') {
              if (args.page === 2) {
                if (state.failed === 0) { state.failed++; return Promise.reject(new TypeError('Temporary document page failure')); }
                state.recovered++;
              }
              if (args.page === 3) {
                state.held = true;
                return new Promise((resolve, reject) => {
                  const abort = () => { state.aborted = true; reject(options.signal.reason); };
                  if (options.signal?.aborted) abort();
                  else options.signal?.addEventListener('abort', abort, {once: true});
                });
              }
            }
          }
          return previous(url, options);
        };
      })()`);
      try {
        await navigate(2);
        await until(() => evaluate(`window.pdfPageRecoveryTest.failed === 1 && Boolean(${ui(retry(2))})`), 'retry is offered inside the one failed page');
        await click(retry(2));
        await until(() => evaluate(`Boolean(${ui(bitmap(2))}) && window.pdfPageRecoveryTest.recovered === 1`), 'only the failed page is rendered again');
        passed('PDF-R032');
        await navigate(3);
        await until(() => evaluate('window.pdfPageRecoveryTest.held'), 'third page request is still live');
        await navigate(4);
        await until(() => evaluate(`window.pdfPageRecoveryTest.aborted && Boolean(${ui(bitmap(4))}) && !${ui(bitmap(3))}`),
          'rapid navigation aborts the superseded page draw and leaves no stale canvas');
        passed('PDF-R029');
      } finally {
        await evaluate('window.fetch = window.fetchBeforePdfPageRecovery; delete window.fetchBeforePdfPageRecovery; delete window.pdfPageRecoveryTest');
      }
      await toggleMax(false);
    }

    // Compare real revisions with the native PDF renderer and position text changes on both pages.
    {
      const base = 'pdf-22-berth-intake-original.pdf';
      const revision = 'comparison-22-berth-intake-revision.pdf';
      const originalBytes = readFileSync(join(project, base));
      const revisionBytes = readFileSync(join(project, revision));
      await openOffice(base, 'canvas.pdf-page');
      const sourceView=await evaluate(`({id:${ui('[data-view=document] .tab[data-active=true]')}?.dataset.documentId,
        page:${ui('.pdf-page-status')}?.textContent,zoom:${ui('.pdf-zoom-status')}?.textContent})`);
      await hit('open the PDF comparison file picker from reading mode', '.document-reading-controls button[aria-label="比对 PDF"]');
      await waitForFolder(project);
      const candidate = pickerRow(join(project, revision));
      await until(() => evaluate(`Boolean(${candidate})`), 'the companion PDF revision is listed');
      await evaluate(`${candidate}.click(); ${pickerButton('确认')}.click()`);
      const comparison = 'document.querySelector(".pdf-compare-dialog[open]")';
      const side = (direction, number) => `${comparison}?.querySelector('.pdf-compare-sheet[data-side="${direction}"][data-page="${number}"]')`;
      const ready = (left, right) => until(() => evaluate(`Boolean(${side('before', left)}) && Boolean(${side('after', right)})
        && [...${comparison}.querySelectorAll(".pdf-compare-surface img")].every(image => image.complete && image.naturalWidth > 0)
        && ${comparison}.querySelector('.pdf-compare-content')?.getAttribute("aria-busy") === "false"`), 'both comparison screenshots rendered');
      const localButton = label => '.pdf-compare-dialog button[aria-label=' + JSON.stringify(label) + ']';
      await ready(1, 1);
      const words = `[...${comparison}.querySelectorAll('[data-change]')].find(node => node.textContent.includes('16') && node.textContent.includes('19'))`;
      await until(() => evaluate(`Boolean(${words})`), 'one numeric word changed within the native tally sentence');
      await evaluate(`${words}.click()`);
      const marks = await evaluate(`["before","after"].map(side => {
        const mark = ${comparison}.querySelector('[data-side="' + side + '"] .pdf-compare-mark');
        return mark ? { word: mark.title, left: parseFloat(mark.style.left), top: parseFloat(mark.style.top), width: parseFloat(mark.style.width) } : null;
      })`);
      assert.deepEqual(marks.map(item => item?.word), ['16', '19']);
      assert.ok(marks.every(item => item.left > 19 && item.left < 32 && item.top > 25 && item.top < 32 && item.width < 4));
      const painted = await evaluate(`["before","after"].map(side => {
        const sheet = ${comparison}.querySelector('[data-side="' + side + '"]');
        const image = sheet.querySelector('img');
        const mark = sheet.querySelector('.pdf-compare-mark');
        const scaler = (style, size) => Math.floor(parseFloat(style) * size / 100);
        const canvas = document.createElement('canvas');
        canvas.width = image.naturalWidth;
        canvas.height = image.naturalHeight;
        const context = canvas.getContext('2d');
        context.drawImage(image, 0, 0);
        const pixels = context.getImageData(scaler(mark.style.left, canvas.width), scaler(mark.style.top, canvas.height),
          scaler(mark.style.width, canvas.width), scaler(mark.style.height, canvas.height)).data;
        return pixels.filter((value, index) => index % 4 === 0 && value < 120).length;
      })`);
      assert.ok(painted.every(count => count > 25), 'Both embedded TrueType tally figures are actually painted');
      await shot('checklist-pdf-comparison-text');
      passed('PDF-E212', 'PDF-R044');
      const leftPage='.pdf-compare-dialog input[aria-label="原稿页码"]';
      const rightPage='.pdf-compare-dialog input[aria-label="对照页码"]';
      const compareSelection=localButton('比对所选页面');
      await valueOf(leftPage,'2');
      await hit('browse the source independently of its comparison',compareSelection);
      await ready(2,1);
      await valueOf(rightPage,'3');
      await hit('browse the comparison independently of its source',compareSelection);
      await ready(2,3);
      await shot('pdf-comparison-independent-page-navigation');
      await valueOf(leftPage,'1');
      await valueOf(rightPage,'1');
      await hit('return to the paired numerical change',compareSelection);
      await ready(1,1);
      await click(localButton('下一组页面'));
      await ready(2, 2);
      assert.equal(await evaluate(`${comparison}.querySelectorAll('[data-change]').length`), 0);
      await click(localButton('像素差异'));
      await until(() => evaluate(`${comparison}.querySelector('.pdf-compare-difference')?.naturalWidth > 0`), 'the graphic-only pixel difference is rendered');
      const gauge = await evaluate(`(() => {
        const picture = ${comparison}.querySelector('.pdf-compare-difference');
        const canvas = document.createElement('canvas');
        canvas.width = picture.naturalWidth;
        canvas.height = picture.naturalHeight;
        const ctx = canvas.getContext('2d');
        ctx.drawImage(picture, 0, 0);
        return Array.from(ctx.getImageData(375, 885, 1, 1).data);
      })()`);
      assert.deepEqual(gauge, [210, 56, 90, 255]);
      await shot('checklist-pdf-comparison-pixels');
      await click(localButton('像素差异'));
      await click(localButton('下一组页面'));
      await ready(3, 3);
      assert.ok(await evaluate(`${side('before', 3)}.querySelector("img").naturalWidth > ${side('before', 3)}.querySelector("img").naturalHeight`));
      await click(localButton('下一组页面'));
      await ready(0, 4);
      assert.equal(await evaluate(`${side('before', 0)}.querySelectorAll("img").length`), 0);
      assert.ok(await evaluate(`${comparison}.querySelector('[data-change]')?.textContent.includes('Release addendum')`));
      assert.ok(await evaluate(`${comparison}.querySelector('button[aria-label="下一组页面"]').disabled`));
      await click(localButton('关闭比对'));
      await until(()=>evaluate(`!${ui('.pdf-compare-dialog,.pdf-compare-mark,.pdf-compare-difference')}
        && ${ui('[data-view=document] .tab[data-active=true]')}?.dataset.documentId===${JSON.stringify(sourceView.id)}`),
        'remove the two comparison overlays and return to the original reader');
      assert.deepEqual(await evaluate(`[${ui('.pdf-page-status')}?.textContent,${ui('.pdf-zoom-status')}?.textContent]`),[sourceView.page,sourceView.zoom]);
      assert.equal((await host.runtime.dispatch('document.status',{id:sourceView.id})).dirty,false);
      assert.deepEqual(readFileSync(join(project, base)), originalBytes);
      assert.deepEqual(readFileSync(join(project, revision)), revisionBytes);
      const downloads=join(project,'comparison-print-output');
      mkdirSync(downloads,{recursive:true});
      const inspect=promisify(execFile);
      const rendered=[];
      const printDialog='dialog.pdf-print-preview[open]';
      const printExport=printDialog+' button[aria-label="导出打印版 PDF"]:enabled';
      await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
      for (const [label,name,pages] of [['original',base,3],['revision',revision,4]]) {
        if (name!==base) {
          await toggleMax(false);
          await openOffice(name,'canvas.pdf-page');
        }
        await hit('open the actual '+label+' PDF print preview','button[aria-label="打印预览"]:enabled');
        await until(()=>evaluate('Boolean('+ui(printExport)+')'),'load the output for the independent '+label+' source',30000);
        await valueOf(printDialog+' select[aria-label="输出纸张"]','original');
        await hit('export the '+label+' source to a real print file',printExport);
        const path=join(downloads,name.replace(/\.pdf$/u,'-print.pdf'));
        await until(()=>existsSync(path),'receive the generated print file from '+label,30000);
        const info=await inspect('pdfinfo',[path],{encoding:'utf8'});
        assert.match(info.stdout,new RegExp('^Pages:\\s+'+pages+'$','mu'));
        const prefix=join(downloads,label+'-graphic-witness');
        await inspect('pdftoppm',['-f','2','-l','2','-r','36','-singlefile','-png',path,prefix]);
        const decoded=await loadImage(prefix+'.png');
        const proof=createCanvas(decoded.width,decoded.height);
        const drawing=proof.getContext('2d');drawing.drawImage(decoded,0,0);
        rendered.push({width:decoded.width,height:decoded.height,pixels:drawing.getImageData(0,0,decoded.width,decoded.height).data});
        if(savedChecklistSamples) {
          copyFileSync(path,join(savedChecklistSamples,basename(path)));
          copyFileSync(prefix+'.png',join(savedChecklistSamples,label+'-printed-page-two.png'));
        }
        await hit('close the '+label+' print preview',printDialog+' button[aria-label="关闭"]');
        await until(()=>evaluate('!'+ui(printDialog)),'return from the '+label+' print preview');
      }
      assert.deepEqual([rendered[0].width,rendered[0].height],[rendered[1].width,rendered[1].height]);
      const changes=rendered[0].pixels.reduce((count,channel,index)=>count+Number(Math.abs(channel-rendered[1].pixels[index])>32),0);
      assert.ok(changes>75 && changes<rendered[0].pixels.length/4,'print outputs retain the graphic difference in the two native source pages');
      await call('Page.setDownloadBehavior',{behavior:'default'});
      assert.deepEqual(readFileSync(join(project,base)),originalBytes);
      assert.deepEqual(readFileSync(join(project,revision)),revisionBytes);
      passed('PDF-E211');
      await toggleMax(false);
    }

  }

  if (checklist || pdfLegacyChecklist && ['1','ocr'].includes(pdfLegacyScope)) {
    // Local recognition of scanned pages, followed by search and native PDF writeback.
    if (process.platform === 'darwin') {
      const name = 'pdf-20-scanned-registration-and-ocr.pdf';
      const canvas = page => `.pdf-stage[data-page="${page}"] canvas.pdf-page`;
      const scanButton = label => `.pdf-ocr-panel button[aria-label="${label}"]:not(:disabled)`;
      const card = page => `.pdf-ocr-page[data-ocr-page="${page}"]`;
      const language = '.pdf-ocr-panel select[aria-label="识别语言"]';
      const lines = page => evaluate(`Array.from(${ui(card(page))}?.querySelectorAll('textarea') ?? [], item => item.value)`);
      const done = page => until(() => evaluate(`${ui(card(page))}?.dataset.ocrStatus === 'done'`), 'native OCR finishes page ' + page, 60000);
      const spin = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      await resize(1600, 1000);
      await openOffice(name, canvas(1));
      await hit('fit the scanned page while its reading controls are visible','button[aria-label="适应整页"]');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open local scanned-page tools', '[role=tab][aria-label="工具"]');
      await hit('show the local OCR controls', 'button[aria-label="扫描识别"]');
      await until(() => evaluate(`Boolean(${ui(language + ' option[value="en-US"]')}) && Boolean(${ui(language + ' option[value="zh-Hans"]')})`), 'Vision exposes actual installed languages');
      await valueOf(language, 'en-US');
      await hit('recognize the full scanned arrival record', scanButton('识别当前页'));
      await done(1);
      assert.ok((await lines(1)).some(text => text.includes('OCR-DELTA-20')));
      assert.ok((await lines(1)).some(text => text.includes('pressure gauge')));
      passed('PDF-E191','PDF-E194');
      await hit('return to the first scanned sheet before drawing the OCR rectangle', '.office-nav [data-office-pdf-page="1"]');
      await until(() => evaluate(`${ui(canvas(1))}?.width > 0`), 'the first scanned page is painted before drawing');
      await evaluate(`(() => {
        const page = ${ui(canvas(1))};
        const box = page.getBoundingClientRect();
        for (const [type,x,y] of [['pointerdown',32,604],['pointerup',357,555]]) {
          page.dispatchEvent(new PointerEvent(type,{bubbles:true,button:0,pointerId:19,
            clientX:box.left+box.width*x/612,clientY:box.top+box.height*(792-y)/792}));
        }
      })()`);
      await spin();
      await hit('recognize a user-drawn rectangle only', scanButton('识别选区'));
      await done(1);
      assert.ok((await lines(1)).some(text => text.includes('OCR-DELTA-20')));
      assert.ok((await lines(1)).every(text => !text.includes('pressure gauge')));
      passed('PDF-E193');
      const blank=await until(()=>evaluate(`(() => {
        const paper=${ui(canvas(1))};
        if (!paper) return;
        const rect=paper.getBoundingClientRect(),stage=paper.closest('.pdf-stage');
        const points=[[.006,.71],[.032,.89]].map(([x,y])=>({x:rect.left+rect.width*x,y:rect.top+rect.height*y}));
        return points.every(({x,y})=>stage.contains(document.elementFromPoint(x,y))) && points;
      })()`),'expose the actual blank scanned margin');
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...blank[0],button:'left',buttons:1,clickCount:1});
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...blank[1],button:'left',buttons:1});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...blank[1],button:'left',clickCount:1});
      await hit('try OCR on the blank page margin',scanButton('识别选区'));
      await until(()=>evaluate(`${ui(card(1))}?.dataset.ocrStatus==='empty' && ${ui('.pdf-ocr-panel button[aria-label="写入可搜索文字层"]')}?.disabled`),
        'distinguish the area with no recognized characters from an editable text result');
      await shot('checklist-pdf-ocr-scan-margin-with-no-recognized-text');
      await valueOf(language, 'zh-Hans');
      await valueOf('.pdf-ocr-panel input[aria-label="页码范围"]', '1-2');
      await hit('send two pages to the local recognition queue', scanButton('识别指定页'));
      await until(() => evaluate(`Boolean(${ui(card(1))} && ${ui(card(2))})
        && (['queued','reading'].includes(${ui(card(2))}.dataset.ocrStatus) || ${ui(card(1))}.dataset.ocrStatus === 'reading')`),
      'both queued pages show their own recognition progress');
      passed('PDF-E200');
      await done(1);
      await done(2);
      assert.equal(await evaluate('document.querySelectorAll(".pdf-ocr-page").length'), 2);
      passed('PDF-E192');
      await until(() => evaluate('Boolean(' + ui(card(2) + ' [data-low-confidence]') + ')'), 'Vision confidence is shown on uncertain scan lines');
      passed('PDF-E201');
      const corrected = '码头检验记录 验收 RIVER-DELTA';
      const lineIndex = await evaluate(`(() => {
        const fields = [...${ui(card(2))}.querySelectorAll('textarea')];
        const line = fields.find(field => field.value === '码头检验记录');
        if (!line) throw new Error('Simplified Chinese title was not recognized');
        line.scrollIntoView({block:'center', inline:'nearest'});
        return line.dataset.ocrLine;
      })()`);
      const correction = card(2) + ' textarea[data-ocr-line="' + lineIndex + '"]';
      await mouseClick(correction);
      const ocrText = await evaluate(`(() => {
        const line = ${ui(correction)};
        line.value = ${JSON.stringify(corrected)};
        line.dispatchEvent(new Event('input',{bubbles:true}));
        return line.value;
      })()`);
      assert.equal(ocrText, corrected);
      await until(() => evaluate(`(() => {
        const hint = ${ui('.pdf-stage[data-page="2"] .pdf-ocr-region')};
        return hint && parseFloat(hint.style.left) > 6 && parseFloat(hint.style.left) < 8
          && parseFloat(hint.style.top) > 14 && parseFloat(hint.style.top) < 20;
      })()`), 'editing a recognized line scrolls to its actual region on the rotated page');
      passed('PDF-E202','PDF-E203','PDF-R058');
      await shot('checklist-pdf-scan-recognition');
      await hit('leave the highlighted OCR page','.office-nav [data-office-pdf-page="1"]');
      await until(()=>evaluate(`!${ui('.pdf-ocr-region')} && ${ui('.pdf-page-status')}?.textContent.startsWith('1 /')`),
        'clear the temporary OCR outline on a different active page');
      await mouseClick(correction);
      await until(()=>evaluate(`Boolean(${ui('.pdf-stage[data-page="2"] .pdf-ocr-region')})`),'restore the OCR range from the retained result');
      const footer='Inspection file NP-020 / Standard intake record';
      for (const [number,expected] of [[1,['Calibration marker OCR-DELTA-20',footer]],[2,['校准编号 ROTATED-PIER-20',footer]]]) {
        const selector=card(number)+' input[aria-label="已核对金额或编号"]';
        const disputed=await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(selector)}),e=>e.parentElement.nextElementSibling.querySelector('textarea').value)`);
        assert.deepEqual(disputed,expected);
        await evaluate(`document.querySelectorAll(${JSON.stringify(selector)}).forEach(e=>e.click())`);
      }
      await hit('write corrected text into the native PDF', scanButton('写入可搜索文字层'));
      const id = await activeDocument();
      const search = async query => (await host.runtime.dispatch('document.preview',{id, view:'search', query})).content.matches;
      await until(async () => (await search('RIVER-DELTA'))[0]?.source === 'ocr', 'native PDF search sees the corrected text');
      const projected = (await host.runtime.dispatch('document.preview',{id,page:2})).content.pages[0];
      const authored = projected.textItems.find(line => line.text === corrected);
      assert.equal(authored.glyphOutlineStatus, 'not-painted');
      assert.ok(authored.y > 745 && authored.y < 770);
      await hit('show the different native content tool','[role=tab][aria-label="编辑"]');
      await until(()=>evaluate(`(() => {
        const layer=${ui('.pdf-stage[data-page="2"] .pdf-text')};
        const recognized=[...layer?.querySelectorAll('[data-pdf-search-run]')??[]].find(item=>item.textContent.includes('RIVER-DELTA'));
        return recognized && !recognized.hasAttribute('data-pdf-inline-text-target') && !${ui('.pdf-ocr-region')};
      })()`),'keep the invisible recognized layer searchable and outside the native inline edit targets');
      await saveDocument();
      const stored = readFileSync(join(project,name)).toString('latin1');
      assert.match(stored,/\/EchoInkOCR true/u);
      assert.match(stored,/\/ToUnicode \d+ 0 R/u);
      assert.match(stored,/\b3 Tr\b/u);
      passed('PDF-E204');
      await hit('export text from the recognized current page tools', '[role=tab][aria-label="工具"]');
      await evaluate(`(() => {
        const click = HTMLAnchorElement.prototype.click;
        const url = URL.createObjectURL;
        const files = new Map();
        window.__mokrewPdfTextExports = [];
        URL.createObjectURL = function(blob) {
          const key = url.call(URL,blob);
          if (blob.type === 'text/plain') files.set(key,blob);
          return key;
        };
        HTMLAnchorElement.prototype.click = function() {
          if (!this.download.endsWith('.txt')) return click.call(this);
          files.get(this.href)?.text().then(text => window.__mokrewPdfTextExports.push({name:this.download,text}));
        };
        window.__mokrewRestoreTextExports = () => { URL.createObjectURL = url; HTMLAnchorElement.prototype.click = click };
      })()`);
      await hit('export the selected page text as a real file', 'button[aria-label="导出所选页面文字"]');
      await until(() => evaluate('window.__mokrewPdfTextExports.length === 1'), 'page text export downloads');
      const pageText = (await evaluate('window.__mokrewPdfTextExports'))[0];
      assert.ok(pageText.name.endsWith('-pages.txt'));
      assert.ok(pageText.text.includes(corrected));
      assert.ok(!pageText.text.includes('CARNATION') && !pageText.text.includes('Arrival inspection record'));
      passed('PDF-E208');
      await hit('open the document file menu', '.office-file-menu');
      await hit('export all selectable text as plain text', '[role=menuitem][aria-label="导出全文纯文本"]');
      await until(() => evaluate('window.__mokrewPdfTextExports.length === 2'), 'full plain text download exists');
      const all = (await evaluate('window.__mokrewPdfTextExports'))[1].text;
      assert.ok(all.includes(corrected) && all.includes('CARNATION'));
      await evaluate('window.__mokrewRestoreTextExports()');
      passed('PDF-E216');
      await click('button.document-mode[aria-label="只读"]');
      const mode = '.document-reading-controls button[aria-label="单页查看"]';
      await hit('make offscreen pages genuinely hidden', mode);
      const page = '.document-reading-controls input[type=number]';
      await valueOf(page, '1');
      await until(() => evaluate(`${ui('.pdf-stage[data-page="2"]')}?.hidden === true`), 'page 2 is initially offscreen');
      const find = '.document-reading-controls input[type=search]';
      await pressEnter(find, 'RIVER-DELTA');
      await until(() => evaluate('getSelection().toString() === "RIVER-DELTA" && Boolean('
        + ui('.document-search-source[data-text-source="ocr"]:not([hidden])') + ')'), 'offscreen OCR hit is drawn and marked as recognized text');
      await pressEnter(find, 'CARNATION');
      await until(() => evaluate('getSelection().toString() === "CARNATION" && Boolean('
        + ui('.document-search-source[data-text-source="native"]:not([hidden])') + ')'), 'native search hit is identified separately');
      passed('PDF-R063','PDF-V137');
      if (pdfLegacyScope==='ocr') {
        if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'pdf-20-mixed-ocr-reader-selection.pdf'));
        await reopenSavedOffice(name,canvas(1));
        await valueOf(page,'2');
        await hit('fit the reopened rotated OCR page','button[aria-label="适应整页"]');
        const glyph=async offset=>until(()=>evaluate(`(() => {
          const run=[...document.querySelectorAll('.pdf-stage[data-page="2"] .pdf-text span')]
            .find(span=>span.textContent===${JSON.stringify(corrected)});
          if (!run?.firstChild) return;
          const range=document.createRange();range.setStart(run.firstChild,${offset});range.setEnd(run.firstChild,${offset+1});
          const box=range.getBoundingClientRect(),x=box.left+box.width*.35,y=box.top+box.height*.52;
          if (run.contains(document.elementFromPoint(x,y))) return {x,y};
        })()`),'hit an actual OCR letter or Han glyph on the reopened page');
        const first=await glyph(0);
        const last=await glyph(corrected.indexOf('DELTA')+2);
        for (const clickCount of [1,2]) {
          await call('Input.dispatchMouseEvent',{type:'mousePressed',...first,button:'left',buttons:1,clickCount});
          if (clickCount===1) await call('Input.dispatchMouseEvent',{type:'mouseReleased',...first,button:'left',clickCount});
        }
        await until(()=>evaluate('getSelection().toString()==="码头"'),'select the actual OCR Chinese word');
        await call('Input.dispatchMouseEvent',{type:'mouseMoved',...last,buttons:1});
        await call('Input.dispatchMouseEvent',{type:'mouseReleased',...last,button:'left',clickCount:2});
        await until(()=>evaluate('getSelection().toString()==='+JSON.stringify(corrected)),'extend OCR word selection across Chinese and English on the real document');
        const copied = await evaluate(`(() => {
          const data = new DataTransfer();
          document.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));
          return data.getData('text/plain');
        })()`);
        assert.equal(copied,corrected);
        await shot('pdf-reopened-mixed-ocr-word-selection');
        assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
      }
      await toggleMax(false);
      await resize(1280, 900);
    }

  }

  if (pdfLegacyOnly('editableOcr')) {
    if (process.platform === 'darwin') {
      const name = 'pdf-24-editable-scan-register.pdf';
      const stage = '.pdf-stage[data-page="1"]';
      const canvas = stage + ' canvas.pdf-page';
      const control = label => `.pdf-ocr-panel button[aria-label="${label}"]:not(:disabled)`;
      const original = readFileSync(join(project, name));
      await resize(1600, 1000);
      await openOffice(name, canvas);
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show local OCR on the editable scan', '[role=tab][aria-label="工具"]');
      await hit('open editable scan recognition', 'button[aria-label="扫描识别"]');
      const language = '.pdf-ocr-panel select[aria-label="识别语言"]';
      await until(() => evaluate(`Boolean(${ui(language + ' option[value="en-US"]')})`), 'English recognition is installed');
      await valueOf(language, 'en-US');
      await evaluate(`(() => {
        const page = ${ui(canvas)};
        const box = page.getBoundingClientRect();
        for (const [type,x,y] of [['pointerdown',32,598],['pointerup',272,558]]) {
          page.dispatchEvent(new PointerEvent(type,{bubbles:true,button:0,pointerId:27,
            clientX:box.left+box.width*x/612,clientY:box.top+box.height*(792-y)/792}));
        }
      })()`);
      await hit('recognize exactly the selected line', control('识别选区'));
      const line = '.pdf-ocr-page[data-ocr-page="1"][data-ocr-status="done"] textarea[data-ocr-line="1"]';
      await until(() => evaluate(`/EDITABLE beam ABC-24/i.test(${ui(line)}?.value ?? '')`), 'the selected region yields the real reference line', 60000);
      const reviewed = 'Inspected beam QA-24';
      await evaluate(`(() => {
        const line = ${ui(line)};
        line.value = ${JSON.stringify(reviewed)};
        line.dispatchEvent(new InputEvent('input', { bubbles: true }));
      })()`);
      await hit('write the selected line as editable native text', control('写为可编辑文字'));
      const block = stage + ' [data-pdf-ocr-block]';
      await until(() => evaluate(`${ui(block)}?.textContent === ${JSON.stringify(reviewed)}`), 'the visible replacement is selectable in the PDF preview');
      await hit('open text editing controls', '[role=tab][aria-label="编辑"]');
      await evaluate(`(() => {
        const span = ${ui(block)};
        const rect = span.getBoundingClientRect();
        span.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, clientX: rect.left + 4, clientY: rect.top + 4 }));
      })()`);
      await hit('edit the generated text block', 'button[aria-label="编辑选中文字"]:not(:disabled)');
      const input = '.form-popover input[aria-label="文字"]';
      await until(() => evaluate(`${ui(input)}?.value === ${JSON.stringify(reviewed)}`), 'the form loads the original block text');
      const edited = 'Verified beam TÜV-24';
      await evaluate(`(() => {
        const entry = ${ui(input)};
        entry.value = ${JSON.stringify(edited)};
        entry.dispatchEvent(new InputEvent('input', { bubbles: true }));
      })()`);
      await click('.form-popover button[type="submit"]');
      await waitForForm();
      const id = await activeDocument();
      const find = async query => (await host.runtime.dispatch('document.preview', { id, view: 'search', query })).content.matches;
      await until(async () => (await find(edited))[0]?.source === 'ocr', 'the saved native text is already searchable before closing');
      assert.equal((await find(reviewed)).length, 0);
      await saveDocument();
      const stored = readFileSync(join(project, name));
      assert.deepEqual(stored.subarray(0, original.length), original, 'incremental write keeps the unchanged original bytes');
      assert.match(stored.subarray(original.length).toString('latin1'), /\/EchoInkOCRText\s+\(/u);
      await readable('the written block stays visible in read mode');
      await until(() => evaluate(`${ui(block)}?.textContent === ${JSON.stringify(edited)}`), 'the read-only renderer reopens the saved native block');
      await shot('checklist-pdf-editable-ocr');
      if (process.env.MOKREW_TEST_SCREENSHOTS) copyFileSync(join(project, name), join(process.env.MOKREW_TEST_SCREENSHOTS, 'pdf-24-desktop-editable.pdf'));
      passed('PDF-E205');
      await toggleMax(false);
      await resize(1280, 900);
    }

  }
  if (pdfLegacyOnly('marks')) {
    // PDF-25 redaction marks from native text and canvas input.
    {
      const name = 'pdf-25-release-review-redaction-marks.pdf';
      const stage = index => `.pdf-stage[data-page="${index}"]`;
      const surface = index => stage(index) + ' canvas.pdf-page';
      const control = caption => `button[aria-label="${caption}"]:not(:disabled)`;
      const protect = () => hit('open native redaction controls', '[role=tab][aria-label="保护"]');
      const home = () => hit('open navigation and PDF zoom controls', '[role=tab][aria-label="开始"]');
      const original = readFileSync(join(project, name));
      await resize(1600, 1000);
      await openOffice(name, surface(1));
      await click('button.document-mode[aria-label="编辑"]');
      await home();
      await hit('fit the original PDF page to the viewport', control('适应整页'));
      let id = await activeDocument();
      const status = () => host.runtime.dispatch('document.status', { id });
      const projectPage = async page => (await host.runtime.dispatch('document.preview', { id, page })).content;
      const marks = async page => (await projectPage(page)).pages[0].annotations.filter(item => item.subtype === 'Redact');
      async function point(page, x, y) {
        const info = (await projectPage(page)).pageSizes[page - 1];
        const [left, bottom, right, top] = info.cropBox;
        const raw = info.rotation === 90 ? [y - bottom, x - left] : [x - left, top - y];
        return evaluate(`(() => {
          const page = ${ui(stage(page))};
          const box = page.getBoundingClientRect();
          return { x: box.left + box.width * ${raw[0] * info.userUnit / info.width},
            y: box.top + box.height * ${raw[1] * info.userUnit / info.height} };
        })()`);
      }
      async function choose(page, x, y) {
        const at = await point(page, x, y);
        await until(() => evaluate(`Boolean(document.elementFromPoint(${at.x},${at.y})?.closest(${JSON.stringify(stage(page))}))`),
          'the redaction mark center is in the visible PDF canvas');
        await call('Input.dispatchMouseEvent', { type:'mousePressed', ...at, button:'left', buttons:1, clickCount:1 });
        await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...at, button:'left', buttons:0, clickCount:1 });
      }
      async function drag(page, start, end) {
        const a = await point(page, ...start), b = await point(page, ...end);
        await call('Input.dispatchMouseEvent', { type:'mousePressed', ...a, button:'left', buttons:1, clickCount:1 });
        await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...b, buttons:1 });
        await until(() => evaluate(`Boolean(${ui(stage(page) + ' .pdf-annotation-sketch[data-area="true"]')})`),
          'the canvas shows the pending rectangle with the real pointer');
        await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...b, button:'left', buttons:0, clickCount:1 });
      }
      const ready = page => until(() => evaluate(`Boolean(${ui(surface(page))}) && !${ui(stage(page))}.hidden`), 'readback of PDF page ' + page);
      const near = (actual, expected) => actual.length === expected.length && actual.every((n, index) => Math.abs(n - expected[index]) < 1);
      await protect();
      await until(() => evaluate(`Boolean(${ui(stage(1) + ' [data-office-pdf-text]')})`), 'the PDF has selectable native text');
      await evaluate(`(() => {
        const page = ${ui(stage(1))};
        const nodes = [...page.querySelectorAll('[data-office-pdf-text]')];
        const a = nodes.find(node => node.textContent === 'HARBOR PRIVATE ALPHA');
        const b = nodes.find(node => node.textContent === 'WIDE ENTRY FOR SECOND TARGET BETA');
        const range = document.createRange();
        range.setStart(a.firstChild, 7);
        range.setEnd(b.firstChild, 14);
        const selection = window.getSelection();
        selection.removeAllRanges();
        selection.addRange(range);
        const rect = b.getBoundingClientRect();
        b.dispatchEvent(new PointerEvent('pointerup', { bubbles:true, clientX:rect.left+4, clientY:rect.top+4 }));
      })()`);
      await hit('mark the actual multiline text selection', control('标记待遮盖文字'));
      const text = await until(async () => (await marks(1)).find(item => item.quadPoints), 'text selection becomes a PDF Redact annotation');
      assert.equal(text.contents, '待遮盖');
      assert.ok(text.quadPoints.length >= 16 && text.quadPoints.length % 8 === 0);
      assert.ok(text.rect[0] < 60 && text.rect[2] < 260 && text.rect[1] > 530 && text.rect[3] < 620);
      passed('PDF-E221');

      await until(() => evaluate(`Boolean(${ui('button[aria-label="标记待遮盖文字"]:disabled')}) && Boolean(${ui(surface(1))})`),
        'the completed text mark refreshes the page and clears the previous selection');
      await ready(1);
      await hit('draw a mark around the first graphic', control('标记待遮盖区域'));
      await drag(1, [68,292], [176,363]);
      const area = await until(async () => (await marks(1)).find(item => !item.quadPoints), 'the rectangle writes the native Redact entry');
      assert.ok(near(area.rect,[68,292,176,363]), JSON.stringify(area.rect));
      passed('PDF-E222');
      await ready(1);
      const areaOverlay = stage(1) + ' .pdf-redaction-mark[data-mark-id=' + JSON.stringify(area.id) + ']';
      await until(() => evaluate('Boolean(' + ui(areaOverlay) + '?.getClientRects().length)'), 'show the current PDF revision mark on the page');
      await hit('read the same file with an unapplied mark','button.document-mode[aria-label="只读"]');
      await until(()=>evaluate('!!'+ui('button.document-mode[aria-label="编辑"]')+' && !!'+ui(areaOverlay)+'?.getClientRects().length'),
        'show the pending mark while reading the same page');
      assert.equal(await evaluate(ui(areaOverlay+' title')+'.textContent'),'待遮盖');
      assert.match(await evaluate(ui('.pdf-pending-redactions')+'.textContent'),/待遮盖.+原文仍可读取/u);
      assert.equal(await evaluate('getComputedStyle('+ui(areaOverlay+' polygon')+').fill'),'none');
      const pendingSearch=await host.runtime.dispatch('document.preview',{id,view:'search',query:'HARBOR PRIVATE ALPHA'});
      assert.ok(pendingSearch.content.matches.some(hit=>hit.page===1));
      await shot('pdf-pending-mark-reading-original');
      await hit('return to editing without applying the mark','button.document-mode[aria-label="编辑"]');
      await protect();
      await hit('withdraw the pending area through history',control('撤销'));
      await until(async()=>!(await marks(1)).some(m=>m.id===area.id),'undo only the rectangle mark');
      await hit('restore the pending area through history',control('重做'));
      await until(async()=>(await marks(1)).some(m=>m.id===area.id),'redo the pending rectangle mark');
      assert.deepEqual(readFileSync(join(project,name)),original);
      await protect();
      await until(()=>evaluate('Boolean('+ui(areaOverlay)+'?.getClientRects().length)'),'redraw the area mark');
      await choose(1,115,326);
      const before = await status();
      const documentService=host.runtime.tree.startById('mokrew.documents');
      const committed=async()=>{
        const entry=documentService.get(id);
        const provider=await documentService.engine(entry);
        const content=await provider.project(id,{view:'pdf-agent-ast',selector:{scope:'text',page:1}});
        assert.ok(content.items.some(row=>row.text.includes('HARBOR PRIVATE ALPHA')));
        const annotations=await provider.project(id,{view:'pdf-agent-ast',selector:{scope:'annotations',page:1}});
        assert.ok(annotations.items.some(row=>row.annotation.id===area.id));
        return structuredClone({cursor:entry.cursor,cleanCursor:entry.cleanCursor,revision:entry.revision,
          version:entry.version,path:entry.path,history:documentService.history(entry),content,annotations});
      };
      const digest=(await import('node:crypto')).createHash;
      const hash=v=>digest('sha256').update(v).digest('hex');
      const beforeAppearance=await committed();
      const pdfEngine=host.runtime.tree.startById('mokrew.document.pdf');
      const frozen=pdfEngine.get(id).native.ast();
      await hit('preview redaction on the temporary rendered page', control('预览遮盖外观')).catch(async error => {
        const state = await evaluate(`({
          status: ${ui('.pdf-selection-status')}?.textContent,
          selected: ${ui('.pdf-selected-annotation')}?.dataset.annotationId,
          tool: ${ui('.pdf-document')}?.dataset.pdfTool,
        })`);
        throw new Error(error.message + ' ' + JSON.stringify({ area, state }), { cause: error });
      });
      const dialog = '.pdf-redaction-preview[open]';
      const image = dialog + ' img[data-side="preview"]';
      await until(() => evaluate(`${ui(image)}?.naturalWidth > 0`), 'the native redaction preview image decodes');
      const pixels = await evaluate(`(() => {
        return ['before', 'preview'].map(side => {
          const image = ${ui(dialog)}.querySelector('[data-side="' + side + '"]');
          const canvas = document.createElement('canvas');
          canvas.width = image.naturalWidth;
          canvas.height = image.naturalHeight;
          const context = canvas.getContext('2d');
          context.drawImage(image,0,0);
          return Array.from(context.getImageData(Math.round(111/612*canvas.width), Math.round(462/792*canvas.height),1,1).data);
        });
      })()`);
      assert.notDeepEqual(pixels[0], [0,0,0,255]);
      assert.deepEqual(pixels[1], [0,0,0,255]);
      assert.equal((await status()).revision, before.revision);
      assert.deepEqual(readFileSync(join(project,name)), original);
      await shot('checklist-pdf-redaction-appearance');
      await hit('close the temporary preview', dialog + ' ' + control('关闭预览'));
      await until(()=>evaluate('!'+ui(dialog)), 'temporary redaction view is dismissed');
      const afterAppearance=await committed();
      assert.deepEqual(afterAppearance,beforeAppearance);
      assert.equal(pdfEngine.get(id).native.ast(),frozen);
      const proof={source:hash(original),before:hash(JSON.stringify(beforeAppearance)),after:hash(JSON.stringify(afterAppearance)),
        sameRoot:true,cursor:beforeAppearance.cursor,clean:beforeAppearance.cleanCursor,revision:beforeAppearance.revision,
        beforeDisk:hash(original),afterDisk:hash(readFileSync(join(project,name))),pixels,steps:[]};
      assert.deepEqual(readFileSync(join(project,name)),original);
      console.log('Verified PDF-K-192 dismissed redaction preview preserves current text and annotation AST, both cursors, history, source path and bytes.');
      passed('PDF-E223');

      await home();
      const pageNumber = '.document-ribbon .page-controls input[aria-label="页码"]';
      await until(() => evaluate(`Boolean(${ui(pageNumber)})`), 'the editing page navigator is visible');
      await valueOf(pageNumber,'3');
      await ready(3);
      await protect();
      const rotated = (await marks(3))[0];
      await choose(3,103,433);
      await hit('arm drag-to-move for the pending mark on the rotated page', control('移动遮盖范围'));
      await drag(3, [103,433], [126,459]);
      const moved = await until(async () => {
        const [item] = await marks(3);
        return item?.id === rotated.id && near(item.rect, [81,440,181,481]) ? item : undefined;
      }, 'moving in the turned viewport changes the native page coordinates');
      assert.deepEqual(moved.appearance, rotated.appearance);
      passed('PDF-E224');

      await ready(3);
      const rotatedRevision = (await projectPage(3)).astRevision.revision;
      await until(() => evaluate(ui(stage(3) + ' .pdf-surface') + '?.dataset.pdfRevision === ' + JSON.stringify(String(rotatedRevision))),
        'paint the moved redaction mark at the current revision');
      await choose(3,126,459);
      await hit('withdraw only the selected pending mark', control('撤回遮盖标记'));
      await until(async () => !(await marks(3)).length, 'the selected native annotation was removed');
      assert.equal((await marks(1)).length, 2);
      assert.equal((await marks(2)).length, 3);
      await hit('undo the withdrawal', control('撤销'));
      await until(async () => (await marks(3))[0]?.id === rotated.id, 'undo restores the same pending mark');
      await hit('redo the withdrawal', control('重做'));
      await until(async () => !(await marks(3)).length, 'redo removes only the same pending mark');
      await saveDocument();
      const saved = readFileSync(join(project,name));
      assert.deepEqual(saved.subarray(0, original.length), original);
      const searchable = (await host.runtime.dispatch('document.preview',{ id, view:'search', query:'ROTATED BOUNDARY DELTA-25' })).content.matches;
      assert.deepEqual(searchable.map(match => match.page),[3]);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS,'pdf-25-desktop-marks.pdf'), saved);
      await reopenSavedOffice(name,surface(1));
      id = await activeDocument();
      await hit('edit the reopened mark copy','button.document-mode[aria-label="编辑"]');
      await home();
      await hit('fit the reopened page',control('适应整页'));
      await protect();
      const cold=async(phase,count)=>{
        await until(async()=>(await marks(1)).length===count,phase);
        const list=await marks(1);
        const target=list.find(mark=>near(mark.rect,[68,292,176,363]));
        assert.equal(Boolean(target),count===2);
        assert.equal(list.filter(mark=>mark.quadPoints).length,1);
        assert.equal((await marks(2)).length,3);
        const entry=documentService.get(id);
        const provider=await documentService.engine(entry);
        const material=await provider.project(id,{view:'pdf-agent-ast',selector:{scope:'text',page:1}});
        const lines=material.items.map(v=>v.text);
        assert.ok(lines.includes('HARBOR PRIVATE ALPHA'));
        if (proof.steps.length) assert.deepEqual(lines,proof.steps[0].lines);
        assert.deepEqual(readFileSync(join(project,name)),saved);
        proof.steps.push({phase,id,revision:entry.revision,cursor:entry.cursor,clean:entry.cleanCursor,lines,
          bytes:hash(saved),marks:list.map(m=>m.id)});
      };
      await cold('reopened',2);
      await ready(1);
      await choose(1,115,326);
      await hit('withdraw one mark after cold reopen',control('撤回遮盖标记'));
      await cold('withdraw',1);
      await hit('restore the reopened mark',control('撤销'));
      await cold('undo',2);
      await hit('redo cold withdrawal',control('重做'));
      await cold('redo',1);
      assert.deepEqual(proof.steps[0].marks,proof.steps[2].marks);
      assert.deepEqual(proof.steps[1].marks,proof.steps[3].marks);
      if(process.env.MOKREW_TEST_SCREENSHOTS)writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS,'marks.json'),JSON.stringify(proof,null,2));
      await hit('restore saved state',control('撤销'));
      await until(async()=>!(await status()).dirty,'restore the saved mark set');
      passed('PDF-E225');
      await toggleMax(false);
      await resize(1280, 900);
    }

    {
      const name='pdf-20-scanned-registration-and-ocr.pdf';
      const path=join(project,name);
      const original=readFileSync(path);
      const stage=page=>'.pdf-stage[data-page="'+page+'"]:not([hidden])';
      const canvas=page=>stage(page)+' canvas.pdf-page';
      const pager='.document-reading-controls:not([hidden]) input[aria-label="页码"]';
      const protect='[role=tab][aria-label="保护"]';
      await resize(1550,1000);
      await openOffice(name,canvas(1));
      if (await evaluate(`Boolean(${ui('button.document-mode[aria-label="只读"]')})`)) await readable('resume the opened scan in reading mode');
      await hit('fit the original scan','button[aria-label="适应整页"]');
      await until(()=>evaluate(`Boolean(${ui(pager)})`),'open the real scanned PDF navigation controls');
      await valueOf(pager,'2');
      await until(()=>evaluate(`Boolean(${ui(canvas(2))}) && ${ui('.pdf-page-status')}?.textContent.startsWith('2 / 3')`),
        'open the rotated source scan on the physical page');
      await hit('enable editing for the scan copy','button.document-mode[aria-label="编辑"]:enabled');
      await hit('show the scan’s redaction controls',protect);
      const before=await activeDocument();
      const state=()=>host.runtime.dispatch('document.status',{id:before});
      const projected=async(id=before)=>(await host.runtime.dispatch('document.preview',{id,page:2})).content.pages[0];
      const sourcePage=await projected();
      assert.equal(sourcePage.images.length,1);
      assert.equal(sourcePage.rotation,90);
      assert.equal(sourcePage.annotations.length,0);
      const revision=await state();
      const makePoint=async(x,y)=>until(()=>evaluate(`(() => {
        const paper=${ui(stage(2))}; if (!paper?.querySelector('canvas')) return;
        const b=paper.getBoundingClientRect(),x=b.left+b.width*${(y-16)/580},y=b.top+b.height*${(x-18)/756};
        return paper.contains(document.elementFromPoint(x,y)) && {x,y};
      })()`),'reach the marked pixel region on the rotated scan');
      const mark='.pdf-redaction-mark';
      const selectedBox=[120,360,248,442];
      async function draw() {
        await hit('mark actual scanned pixels for later review','button[aria-label="标记待遮盖区域"]:enabled');
        const start=await makePoint(120,442),end=await makePoint(248,360);
        await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
        await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
        await until(()=>evaluate(`Boolean(${ui(stage(2)+' .pdf-annotation-sketch[data-area=true]')})`),'draw the unfinished scan-area marker');
        await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
      }
      await draw();
      const pending=await until(async()=> (await projected()).annotations.find(item=>item.subtype==='Redact'),
        'write a rectangle marker and preserve the scanned resource');
      assert.ok(pending.rect.every((value,index)=>Math.abs(value-selectedBox[index])<.5),JSON.stringify(pending.rect));
      assert.equal((await state()).cursor,revision.cursor+1);
      await until(()=>evaluate(`Boolean(${ui(stage(2)+' '+mark)})`),'draw the pending markup separately on the rotated raster');
      await shot('checklist-pdf-rotated-scan-pending-redaction');
      await hit('undo the pending scan mark','button[aria-label="撤销"]:enabled');
      await until(async()=> !(await projected()).annotations.length,'undo the marker without touching the scan');
      await hit('redo the pending scan mark','button[aria-label="重做"]:enabled');
      await until(async()=> (await projected()).annotations.some(item=>item.id===pending.id),'restore the same native mark');
      assert.deepEqual(readFileSync(path),original);
      await saveDocument();
      if (process.env.MOKREW_TEST_SCREENSHOTS) copyFileSync(path,join(process.env.MOKREW_TEST_SCREENSHOTS,'pdf-20-scanned-pending-mark-reopened.pdf'));
      await reopenSavedOffice(name,'.pdf-stage canvas.pdf-page');
      await valueOf(pager,'2');
      await until(()=>evaluate(`Boolean(${ui(canvas(2))}) && ${ui('.pdf-page-status')}?.textContent.startsWith('2 / 3')`),
        'paint the native scan and saved annotation in the reopened reader');
      const reopened=await projected(await activeDocument());
      assert.deepEqual(reopened.annotations[0].rect,pending.rect);
      assert.deepEqual(reopened.images.map(item=>[item.resourceId,item.transform]),sourcePage.images.map(item=>[item.resourceId,item.transform]));
      await shot('checklist-pdf-rotated-scan-pending-redaction-reopened');
      await toggleMax(false);
    }
  }
  if (pdfLegacyOnly('cleanup')) {
    // PDF-26 creates a selective clean copy without editing its source.
    {
      const name = 'pdf-26-native-removal-and-revisions.pdf';
      const sourcePath = join(project, name);
      const original = readFileSync(sourcePath);
      await resize(1550,1000);
      await openOffice(name,'.pdf-stage[data-page="1"] canvas.pdf-page');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open the PDF protection tools','[role=tab][aria-label="保护"]');
      const id = await activeDocument();
      const before = await host.runtime.dispatch('document.status',{id});
      await hit('open the complete rewrite and cleanup options','button[aria-label="生成清理副本"]');
      const dialog = '.pdf-clean-copy[open]';
      const field = name => dialog + ' input[name="' + name + '"]';
      await until(() => evaluate(`Boolean(${ui(dialog)}) && ${ui(dialog + ' footer span')}.textContent.includes('2')`),
        'the dialog lists the original revision count');
      assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(field('attachment'))}).length`),2);
      const chooseScope=()=>evaluate(`(() => {
        const byName = [...document.querySelectorAll(${JSON.stringify(field('attachment'))})];
        const privateFile = byName.find(item => item.closest('label').textContent.includes('inspection-private.txt'));
        if (!privateFile.closest('label').textContent.includes('inspection-linked.txt')) throw new Error('Shared attachment alias missing');
        privateFile.click();
        ${ui(field('metadata') + '[value="PrivateMemo"]')}.click();
        ${ui(field('xmp'))}.click();
      })()`);
      await chooseScope();
      await evaluate(`(() => {
        const make = URL.createObjectURL;
        const click = HTMLAnchorElement.prototype.click;
        const assets = new Map();
        window.mokrewCleanCopyDownload = undefined;
        URL.createObjectURL = function(blob) {
          const url = make.call(URL,blob);
          if (blob.type === 'application/pdf') assets.set(url,blob);
          return url;
        };
        HTMLAnchorElement.prototype.click = function() {
          if (!this.download.endsWith('-clean.pdf')) return click.call(this);
          const asset = assets.get(this.href);
          if (!asset) throw new Error('Native PDF download did not supply a Blob');
          const filename = this.download;
          const reader = new FileReader();
          reader.onload = () => { window.mokrewCleanCopyDownload = { filename, base64: String(reader.result).split(',')[1] } };
          reader.readAsDataURL(asset);
        };
        window.mokrewRestoreCleanCopyDownload = () => { URL.createObjectURL = make; HTMLAnchorElement.prototype.click = click };
      })()`);
      await shot('checklist-pdf-clean-copy-options');
      await evaluate(`(() => {
        const original=window.fetch;
        const state={ready:false,delivered:false};
        window.mokrewCancelledCleanup=state;
        window.fetch=(url,options)=>{
          if (url!=='/api/action'||typeof options?.body!=='string') return original(url,options);
          const {action,args}=JSON.parse(options.body);
          if (action!=='document.preview'||args.id!==${JSON.stringify(id)}||args.view!=='clean-copy') return original(url,options);
          const issued=original(url,{...options,signal:undefined});
          void issued.then(async response=>{state.ready=(await response.clone().text()).includes('"base64"')});
          return new Promise((resolve,reject)=>{state.resume=()=>issued.then(response=>{state.delivered=true;resolve(response)},reject)});
        };
        state.restore=()=>{ window.fetch=original };
      })()`);
      await hit('prepare a real clean copy and hold the response',dialog + ' button[aria-label="下载 PDF 副本"]');
      await until(()=>evaluate('window.mokrewCancelledCleanup.ready'),'the host prepares the actual rewritten file');
      for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
      await evaluate('window.mokrewCancelledCleanup.resume(); window.mokrewCancelledCleanup.restore()');
      await until(()=>evaluate(`window.mokrewCancelledCleanup.delivered && !${ui(dialog)}`),'close the cancelled operation and deliver its late response');
      assert.equal(await evaluate('Boolean(window.mokrewCleanCopyDownload)'),false);
      assert.deepEqual(readFileSync(sourcePath),original);
      await hit('open a fresh cleanup scope after cancellation','button[aria-label="生成清理副本"]');
      await until(()=>evaluate(`Boolean(${ui(dialog)}) && document.querySelectorAll(${JSON.stringify(dialog+' input:checked')}).length===0`),
        'the new cleanup dialog has an independent selection');
      await chooseScope();
      await hit('download the newly rewritten clean PDF',dialog + ' button[aria-label="下载 PDF 副本"]');
      const report = await until(() => evaluate('window.mokrewCleanCopyDownload'),'the actual PDF Blob is downloaded');
      await evaluate('window.mokrewRestoreCleanCopyDownload()');
      await until(() => evaluate(`!${ui(dialog)}`),'the copy dialog closes');
      const output = Buffer.from(report.base64,'base64');
      assert.notDeepEqual(output.subarray(0,original.length),original);
      assert.equal(report.filename,'pdf-26-native-removal-and-revisions-clean.pdf');
      assert.deepEqual(readFileSync(sourcePath),original);
      assert.equal((await host.runtime.dispatch('document.status',{id})).revision,before.revision);
      const path = join(project,report.filename);
      writeFileSync(path,output);
      await toggleMax(false);
      await openOffice(report.filename,'.pdf-stage[data-page="1"] canvas.pdf-page');
      const opened=await activeDocument();
      assert.notEqual(opened,id);
      const content = (await host.runtime.dispatch('document.preview',{id:opened,page:2})).content;
      assert.equal(content.pageCount,3);
      assert.deepEqual(content.pageSizes[1].cropBox,[8,7,602,781]);
      assert.deepEqual(content.attachments.map(item=>item.filename),['release-checklist.txt']);
      const pdfPath = join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/editing/pdfDocumentSession.js');
      const { createPdf2DocumentSession } = await import(pathToFileURL(pdfPath).href);
      const model = createPdf2DocumentSession(report.filename,output).ast().model;
      assert.equal(model.xref.revisions.length,1);
      assert.equal(model.resolve(model.trailer.entries.Info).entries.PrivateMemo,undefined);
      assert.equal(model.catalog.entries.Metadata,undefined);
      assert.equal(model.getPages()[1].dict.entries.AF,undefined);
      assert.equal(model.getPages()[2].dict.entries.Annots,undefined);
      assert.deepEqual(model.getPages().map(page => page.inheritance.ancestors.length),[1,1,1]);
      await shot('checklist-pdf-clean-copy-reopened-from-file-tree');
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS,report.filename),output);
      passed('PDF-E231','PDF-E232','PDF-E233','PDF-E273');
      await toggleMax(false);
      await resize(1280,900);
    }

  }
  if (pdfLegacyOnly('redaction')) {
    // PDF-27 exercises text redaction through the protection ribbon and the actual download.
    {
      const dialog = 'dialog[aria-label="导出脱敏副本"][open]';
      const toggleMark = index => evaluate(`document.querySelectorAll(${JSON.stringify(dialog + ' input[type="checkbox"]')})[${index}].click()`);
      const save = dialog + ' button[aria-label="下载脱敏副本"]:not(:disabled)';
      const pdfPath = join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/editing/pdfDocumentSession.js');
      const { createPdf2DocumentSession } = await import(pathToFileURL(pdfPath).href);
      await resize(1570,1000);
      await evaluate(`(() => {
        const make = URL.createObjectURL;
        const click = HTMLAnchorElement.prototype.click;
        const assets = new Map();
        URL.createObjectURL = function(blob) {
          const url = make.call(URL,blob);
          if (blob.type === 'application/pdf') assets.set(url,blob);
          return url;
        };
        HTMLAnchorElement.prototype.click = function() {
          if (!this.download.endsWith('-redacted.pdf')) return click.call(this);
          const asset = assets.get(this.href);
          if (!asset) throw new Error('Redacted PDF download did not supply a Blob');
          const filename = this.download;
          const reader = new FileReader();
          reader.onload = () => { window.mokrewTextRedactionDownload = { filename, base64: String(reader.result).split(',')[1] } };
          reader.readAsDataURL(asset);
        };
        window.mokrewRestoreRedactionDownload = () => { URL.createObjectURL = make; HTMLAnchorElement.prototype.click = click };
      })()`);
      for (const sample of [
        { name:'pdf-26-native-removal-and-revisions.pdf', markCount:4, selected:[0,1,3], public:'RIGHT SURVIVES',
          secrets:['SECRET MID-26','ARRAY SENSITIVE-26','STRUCTURE ONLY SENSITIVE-26','TAGGED ALIAS SENSITIVE-26'] },
        { name:'pdf-27-rotated-text-and-native-ocr-redaction.pdf', markCount:5, selected:[0,1,2,3], blocked:4,
          message:'请选中整行 OCR 文字', public:'PUBLIC OCR LINE RETAINED-27',
          secrets:['ROTATE SECRET-27','SECOND TOKEN-27','HIDDEN OCR TOKEN-27','EDITABLE OCR TOKEN-27'] },
        { name:'pdf-28-native-path-difference.pdf', markCount:11, selected:[0,1,3,4,5,6,7,8,9], blocked:10,
          message:'共用内容流', public:'Public: mounting side', secrets:['STATION-28'],
          removedPaths:['80 300 420 180 re','64 420 m 140 490 230 380 320 455 c S','90 300 180 100 re W f'] },
        { name:'pdf-29-shared-image-and-soft-mask.pdf', markCount:3, selected:[0,1,2], blocked:1,
          message:'相同像素在其他位置仍然可见', public:'Public distribution copy', secrets:[] },
        { name:'comparison-29-shared-form-jpeg-and-packed-samples.pdf', markCount:4, selected:[0,1,2,3],
          public:'Reference view of the same JPEG', secrets:[] },
      ]) {
        const original = readFileSync(join(project,sample.name));
        await openOffice(sample.name,'.pdf-stage[data-page="1"] canvas.pdf-page');
        await evaluate(`${ui('button.document-mode[aria-label="编辑"]')}?.click()`);
        await hit('open the PDF protection tools','[role=tab][aria-label="保护"]');
        const id = await activeDocument();
        const before = await host.runtime.dispatch('document.status',{id});
        await evaluate('window.mokrewTextRedactionDownload = undefined');
        await hit('open the text-redaction mark selection','button[aria-label="导出脱敏副本"]:not(:disabled)');
        await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(dialog + ' input[type="checkbox"]')}).length === ${sample.markCount}`), 'all redaction marks are listed');
        const transfer = await evaluate(`Array.from(${ui(dialog + ' .pdf-redaction-transfer')}.querySelectorAll('dd'), node => node.textContent)`);
        assert.deepEqual(transfer,[sample.name+' · '+before.revision,sample.name.replace('.pdf','-redacted.pdf')]);
        if (sample.name.startsWith('pdf-26')) {
          await toggleMark(0);
          await hit('cancel from the mark selection',dialog+' button[aria-label="关闭"]');
          await until(()=>evaluate(`!${ui(dialog)}`),'cancel the pending redaction output');
          assert.equal(await evaluate('window.mokrewTextRedactionDownload'),undefined);
          assert.equal((await host.runtime.dispatch('document.status',{id})).revision,before.revision);
          assert.deepEqual(readFileSync(join(project,sample.name)),original);
          await hit('reopen the mark selection after cancellation','button[aria-label="导出脱敏副本"]:not(:disabled)');
          await until(()=>evaluate(`document.querySelectorAll(${JSON.stringify(dialog+' input[type=checkbox]')}).length===${sample.markCount}
            && document.querySelectorAll(${JSON.stringify(dialog+' input:checked')}).length===0`),'discard the cancelled mark selection');
          await evaluate(`(() => {
            const original=window.fetch;
            const state={ready:false,delivered:false};
            window.mokrewCancelledRedaction=state;
            window.fetch=(url,options)=>{
              if (url!=='/api/action'||typeof options?.body!=='string') return original(url,options);
              const {action,args}=JSON.parse(options.body);
              if (action!=='document.preview'||args.id!==${JSON.stringify(id)}||args.view!=='content-redacted-copy') return original(url,options);
              const issued=original(url,{...options,signal:undefined});
              void issued.then(async response=>{state.ready=(await response.clone().text()).includes('"digest"')});
              return new Promise((resolve,reject)=>{state.resume=()=>issued.then(response=>{state.delivered=true;resolve(response)},reject)});
            };
            state.restore=()=>{ window.fetch=original };
          })()`);
          for (const index of sample.selected) await toggleMark(index);
          await hit('prepare a real redacted result while its response is held', save);
          await until(()=>evaluate('window.mokrewCancelledRedaction.ready'),'the host generated the real result without a file download');
          await hit('cancel before the prepared result is delivered',dialog+' button[aria-label="关闭"]');
          await evaluate('window.mokrewCancelledRedaction.resume(); window.mokrewCancelledRedaction.restore()');
          await until(()=>evaluate('window.mokrewCancelledRedaction.delivered'),'deliver the real result to the cancelled dialog');
          assert.equal(await evaluate('Boolean(window.mokrewTextRedactionDownload)'),false);
          assert.equal((await host.runtime.dispatch('document.status',{id})).revision,before.revision);
          assert.deepEqual(readFileSync(join(project,sample.name)),original);
          await hit('reopen redaction after the cancelled host result','button[aria-label="导出脱敏副本"]:not(:disabled)');
          await until(()=>evaluate(`document.querySelectorAll(${JSON.stringify(dialog+' input[type=checkbox]')}).length===${sample.markCount}
            && document.querySelectorAll(${JSON.stringify(dialog+' input:checked')}).length===0`),'a fresh dialog has no stale marks or export result');
        }
        if (sample.blocked!==undefined) {
          await toggleMark(sample.blocked);
          await hit('attempt to export a mark requiring wider support',save);
          await until(() => evaluate(`(${ui(dialog + ' [role="status"]')}?.textContent ?? '').includes(${JSON.stringify(sample.message)})`),
            'the export stops and gives a reason before creating any PDF');
          assert.equal(await evaluate('window.mokrewTextRedactionDownload'),undefined);
          assert.ok(await evaluate(`(() => {
            const button = ${ui(save)}.getBoundingClientRect();
            return button.width >= 90 && button.height <= 40;
          })()`), 'the error stays visible without compressing or wrapping the download button');
          if(sample.name.startsWith('pdf-27')){
            const issue=await evaluate(ui(dialog+' [role=status]')+'.innerText');
            console.log('PDF-L135',issue);
            const page=Number(issue.match(/第 (\d+) 页/u)?.[1]);
            assert.ok(page>0);
            await shot('pdf-L135-incomplete-ocr');
            await hit('locate incomplete line on original page',dialog+' button[aria-label="返回问题标记"]');
            await until(()=>evaluate('!'+ui(dialog)+' && '+ui('.pdf-page-status')+'?.textContent.startsWith("'+page+' /")'),'return to the blocked page');
            await shot('pdf-L135-located');
            await hit('adjust the selection on the actual mark','button[aria-label="导出脱敏副本"]:enabled');
            await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(dialog+' input[type=checkbox]')+').length===5'),'choose the complete OCR marks');
            assert.deepEqual(await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(dialog+' input[type=checkbox]')+'),node=>node.checked)'),[false,false,false,false,true]);
          }
          await toggleMark(sample.blocked);
          assert.equal(await evaluate(`${ui(dialog + ' [role="status"]')}.hidden`),true);
        }
        for (const mark of sample.selected) await toggleMark(mark);
        await shot('checklist-pdf-redaction-' + sample.name.split('-').slice(0,2).join('-'));
        await hit('download the native text-redacted PDF copy',save);
        const report = await until(() => evaluate('window.mokrewTextRedactionDownload'),'the redacted PDF Blob reaches the download path');
        await until(() => evaluate(`!${ui(dialog)}`),'the fulfilled download dismisses the selection');
        const output = Buffer.from(report.base64,'base64');
        assert.equal(report.filename,sample.name.replace('.pdf','-redacted.pdf'));
        const model = createPdf2DocumentSession(report.filename,output).ast().model;
        assert.equal(model.xref.revisions.length,1);
        for (const path of sample.removedPaths ?? []) assert.equal(output.includes(Buffer.from(path)),false,path);
        for (const value of sample.secrets) {
          assert.equal(output.includes(Buffer.from(value)),false,value);
          assert.equal(output.includes(Buffer.from(value,'utf16le').swap16()),false,value);
        }
        const path = join(project,report.filename);
        writeFileSync(path,output);
        assert.equal((await host.runtime.dispatch('document.status',{id})).revision,before.revision);
        assert.deepEqual(readFileSync(join(project,sample.name)),original);
        await toggleMax(false);
        await openOffice(report.filename, 'canvas.pdf-page');
        const reopened = await activeDocument();
        assert.notEqual(reopened, id);
        await until(()=>evaluate(`Boolean(${ui('.pdf-copy-verification[data-pdf-copy-verification="pending"]:not([hidden])')})`),
          'show a verification-pending state only after opening the actual output').catch(async error=>{
          await shot('pdf-reopened-copy-verification-pending-failed');
          const loaded=await host.runtime.dispatch('document.status',{id:reopened});
          throw new Error(error.message+' '+JSON.stringify({name:loaded.name,mode:loaded.mode,dirty:loaded.dirty,revision:loaded.revision}),{cause:error});
        });
        await hit('verify the actual persisted PDF copy','button[aria-label="核验脱敏副本"]:enabled');
        await until(()=>evaluate(`Boolean(${ui('.pdf-copy-verification[data-pdf-copy-verification="verified"]')})`),
          'verify the bytes, page count, remaining marks and complete rewrite in the new document session');
        for (const query of sample.secrets) {
          const result = await host.runtime.dispatch('document.preview',{id:reopened,view:'search',query});
          assert.equal(result.content.matches.length,0,query);
        }
        const publicText = await host.runtime.dispatch('document.preview',{id:reopened,view:'search',query:sample.public});
        assert.ok(publicText.content.matches.length);
        if (sample.secrets.length) {
          const page=publicText.content.matches[0].page;
          const layer='.pdf-stage[data-page="'+page+'"] .pdf-text';
          if (!await evaluate(`Boolean(${ui(layer)})`)) {
            const pager='.document-reading-controls:not([hidden]) input[aria-label="页码"]';
            await valueOf(pager,String(page));
          }
          await until(()=>evaluate(`${ui(layer)}?.textContent.includes(${JSON.stringify(sample.public)})`),'draw the reopened page with retained public text');
          const copied=await evaluate(`(() => {
            const layer=${ui(layer)},selection=getSelection(),range=document.createRange();
            range.selectNodeContents(layer);
            selection.removeAllRanges(); selection.addRange(range);
            const clipboardData=new DataTransfer();
            document.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData}));
            selection.removeAllRanges();
            return clipboardData.getData('text/plain');
          })()`);
          assert.ok(copied.includes(sample.public));
          for (const secret of sample.secrets) assert.equal(copied.includes(secret),false,secret);
        }
        assert.deepEqual((await host.runtime.dispatch('document.preview',{
          id:reopened,view:'redacted-copy-verification',digest:'0'.repeat(64),
        })).content,{matches:false});
        await shot('checklist-pdf-redacted-reopened-' + sample.name.split('-').slice(0,2).join('-'));
        if (process.env.MOKREW_TEST_SCREENSHOTS) copyFileSync(path,join(process.env.MOKREW_TEST_SCREENSHOTS,report.filename));
        await toggleMax(false);
      }
      const layered='pdf-ui-118-hidden-visible-20261212-a9f3.pdf';
      const layeredPath=join(project,layered);
      const layeredBefore=readFileSync(layeredPath);
      const stage='.pdf-stage[data-page="1"]:not([hidden])';
      await openOffice(layered,stage+' canvas.pdf-page');
      await hit('fit the layered PDF in the current desktop view','button[aria-label="适应整页"]');
      await evaluate(`${ui('button.document-mode[aria-label="编辑"]')}?.click()`);
      await hit('show layered document protection','[role=tab][aria-label="保护"]');
      await hit('draw a pending region on the layered PDF','button[aria-label="标记待遮盖区域"]:enabled');
      const [from,to]=await evaluate(`(() => {
        const rect=${ui(stage)}.getBoundingClientRect();
        return [[.26,.32],[.56,.51]].map(([x,y])=>({x:rect.left+x*rect.width,y:rect.top+y*rect.height}));
      })()`);
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1});
      const layeredId=await activeDocument();
      const selected=await until(async()=>{
        const result=await host.runtime.dispatch('document.preview',{id:layeredId,view:'text-redaction-options'});
        return result.content.hasLayers && result.content.marks[0];
      },'locate the actual pending mark and recognize that the source contains optional layers');
      await until(()=>evaluate('Boolean('+ui(stage+' .pdf-redaction-mark[data-mark-id='+JSON.stringify(selected.annotationId)+']')+')'),
        'wait for the current rendered mark before opening the export dialog');
      await evaluate('window.mokrewTextRedactionDownload = undefined');
      await hit('inspect whether hidden layers can be permanently removed','button[aria-label="导出脱敏副本"]:enabled');
      await until(()=>evaluate(`${ui(dialog)}?.textContent.includes('同时检查可见与隐藏图层')`),'explain checking hidden layer content');
      if (!await evaluate(`${ui(dialog+' input[type=checkbox]')}?.checked`)) await toggleMark(0);
      await hit('export the selected visible and hidden layer content',save);
      const receipt=await until(()=>evaluate('window.mokrewTextRedactionDownload'),'download the layered copy');
      const bytes=Buffer.from(receipt.base64,'base64');
      const file=join(project,receipt.filename);
      writeFileSync(file,bytes);
      if (process.env.MOKREW_TEST_SCREENSHOTS) copyFileSync(file,join(process.env.MOKREW_TEST_SCREENSHOTS,receipt.filename));
      const planned=(await host.runtime.dispatch('document.preview',{id:layeredId,view:'content-redacted-copy',markIds:[selected.id]})).content;
      assert.ok(planned.glyphs>=20 && planned.paths>=1);
      await toggleMax(false);
      await openOffice(receipt.filename,stage+' canvas.pdf-page');
      const copyId=await activeDocument();
      assert.notEqual(copyId,layeredId);
      await hit('verify the reopened layered output','button[aria-label="核验脱敏副本"]:enabled');
      await until(()=>evaluate(`Boolean(${ui('.pdf-copy-verification[data-pdf-copy-verification="verified"]')})`),'verify actual layer content');
      const altered=structuredClone(planned.checks);
      altered[0].rendered='0'.repeat(64);
      const mismatch=(await host.runtime.dispatch('document.preview',{id:copyId,view:'redacted-copy-verification',digest:planned.digest,checks:altered})).content;
      assert.equal(mismatch.contentMatches,false);
      assert.deepEqual(mismatch.failedPages,[1]);
      await shot('checklist-pdf-layered-native-removed-and-reopened');
      assert.deepEqual(readFileSync(layeredPath),layeredBefore);
      await toggleMax(false);
      await evaluate('window.mokrewRestoreRedactionDownload()');
      passed('PDF-E226','PDF-E227','PDF-E228','PDF-E229','PDF-E230');
      await resize(1280,900);
    }

  }
  if (pdfLegacyOnly('appearance')) {
    // PDF-30 digital signature inspection and native unsigned widget appearances.
    {
      const dialog = '.pdf-signatures-dialog[open]';
      const control = 'button[aria-label="数字签名"]';
      const readPdf = '.pdf-stage[data-page="1"] canvas.pdf-page';
      await resize(1540, 960);
      const expectedTrust = process.env.MOKREW_TEST_SIGNATURE_TRUST === '1'
        ? '证书链受本机或启动配置的根证书信任' : '证书未获准用于 PDF 签名';
      const cases = [
        ['comparison-30-certified-and-approved.pdf', ['valid', 'valid']],
        ['comparison-30-modified-signed-bytes.pdf', ['invalid', 'invalid']],
        ['comparison-30-extra-gap-with-valid-cms.pdf', ['invalid', 'unsigned']],
        ['comparison-30-cades-and-field-lock.pdf', ['valid', 'unsigned']],
        ['comparison-30-certified-no-changes.pdf', ['valid', 'unsigned']],
        ['comparison-30-relisted-older-signature.pdf', ['valid', 'unsigned']],
        ['comparison-30-replaced-older-signature.pdf', ['unsigned', 'unsigned', 'valid']],
      ];
      for (const [name, expected] of cases) {
        await openOffice(name, readPdf);
        await until(() => evaluate('Boolean(' + ui(control) + ')'), 'digital signature reader tool is available');
        await evaluate(`${ui(control)}.click(); ${ui(control)}.click()`);
        await until(() => evaluate(`Boolean(document.querySelector(${JSON.stringify(dialog)}))`), 'signature inspection opens');
        assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(dialog)}).length`), 1);
        const details = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(dialog + ' .pdf-signature-entry')})).map(row => ({
          integrity:row.dataset.integrity, text:row.textContent, revision:row.dataset.revision,
          cells:Object.fromEntries([...row.querySelectorAll('[data-signature-detail]')].map(item => [item.dataset.signatureDetail,item.textContent]))
        }))`);
        assert.deepEqual(details.map(row => row.integrity), expected, name);
        assert.ok(details.filter(row => row.integrity === 'valid').every(row => row.cells.trust === expectedTrust), name);
        if (name.includes('and-approved')) {
          assert.equal(details[0].cells.revision, '2 / 3');
          assert.equal(details[0].cells.later, '签名后有 1 次修订');
          assert.equal(details[1].cells.revision, '3 / 3');
          assert.equal(details[1].cells.later, '无后续修订');
          assert.match(details[0].cells.permission, /填写表单.*添加签名/u);
          assert.equal(details[1].cells.permission, undefined);
          await evaluate(`document.querySelector(${JSON.stringify(dialog + ' details > summary')}).click()`);
          assert.match(await evaluate(`document.querySelector(${JSON.stringify(dialog + ' details[open]')}).textContent`), /Echo Ink Fixture Signer/u);
          await shot('checklist-pdf-30-signed-revisions');
        }
        if (name.includes('extra-gap')) assert.match(details[0].text, /字节范围无法对应/u);
        if (name.includes('cades')) {
          assert.match(details[0].cells.permission, /编辑批注/u);
          assert.match(details[0].text, /OperationsApproval/u);
        }
        if (name.includes('no-changes')) assert.equal(details[0].cells.permission, '禁止修改文档');
        if (name.includes('replaced')) assert.match(details[2].cells.attachment, /与当前表单域分离/u);
        await click(dialog + ' button[aria-label="关闭"]');
        await toggleMax(false);
      }

      const original = 'pdf-30-signature-fields-and-appearances.pdf';
      const reopened = 'pdf-30-reopened-signature-appearance.pdf';
      const initial = readFileSync(join(project, original));
      await openOffice(original, readPdf);
      await hit('enter edit mode for the unsigned field', 'button.document-mode[aria-label="编辑"]');
      const id = await activeDocument();
      const appearance = 'button[aria-label="设置签名域外观"]:not(:disabled)';
      async function chooseAppearance(filename) {
        await hit('signature tools ribbon', '[role=tab][aria-label="填写并签名"]');
        await hit('open editable signature field menu', appearance);
        await hit('select only the certification widget', '[role=menuitem][aria-label^="Certification signature"]');
        await until(() => evaluate('Boolean(' + pickerAddress + ')'), 'signature image picker opens');
        await evaluate(`(() => { const address = ${pickerAddress}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
        await waitForFolder(project);
        const row = pickerRow(join(project, filename));
        await until(() => evaluate('Boolean(' + row + ')'), 'the picker lists the signature image');
        await evaluate(`${row}.click(); ${pathPicker}.querySelector('.path-picker-accept').click()`);
        await until(() => evaluate('!' + pathPicker), 'widget image chosen');
      }
      const pdfFormat = pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentModel.js')).href;
      const { parsePdfDocumentModel } = await import(pdfFormat);
      const form = (bytes, index) => {
        const model = parsePdfDocumentModel(bytes);
        const acro = model.resolve(model.catalog.entries.AcroForm);
        const widget = model.resolve(model.resolve(acro.entries.Fields)[index]);
        const normal = model.resolve(model.resolve(widget.entries.AP).entries.N);
        return { model, widget, normal };
      };
      const originalSecond = form(initial, 1).normal.data;
      const pixels = () => evaluate(`${ui(readPdf)}.toDataURL('image/png')`);
      const noSignaturePicture = await pixels();
      await chooseAppearance('signature-30-blue-review.png');
      await until(async () => (await host.runtime.dispatch('document.status', { id })).dirty
        && await evaluate(`Boolean(${ui(readPdf)})`) && await pixels() !== noSignaturePicture, 'new native widget appearance is painted');
      await shot('checklist-pdf-30-editable-signature-appearance');
      await saveDocument();
      const first = readFileSync(join(project, original));
      assert.ok(first.subarray(0, initial.length).equals(initial));
      const firstForm = form(first, 0);
      assert.equal(firstForm.widget.entries.V, undefined);
      assert.match(firstForm.normal.data.toString('ascii'), /\/MokrewSignature Do/u);
      assert.deepEqual(form(first, 1).normal.data, originalSecond);
      writeFileSync(join(project, reopened), first);
      if (process.env.MOKREW_CHECKLIST_SAVED)
        writeFileSync(join(process.env.MOKREW_CHECKLIST_SAVED, 'pdf-30-ui-signature-appearance-first.pdf'), first);

      await toggleMax(false);
      await openOffice(reopened, readPdf);
      await evaluate(ui('button.document-mode[aria-label="编辑"]') + '?.click()');
      await chooseAppearance('signature-30-green-review.png');
      await saveDocument();
      const second = readFileSync(join(project, reopened));
      assert.ok(second.subarray(0, first.length).equals(first));
      const secondForm = form(second, 0);
      assert.equal(secondForm.widget.entries.V, undefined);
      assert.deepEqual(form(second, 1).normal.data, originalSecond);
      const pixelsOf = ({ model, normal }) =>
        model.resolve(normal.dict.entries.Resources.entries.XObject.entries.MokrewSignature).data;
      assert.notDeepEqual(pixelsOf(firstForm), pixelsOf(secondForm));
      if (process.env.MOKREW_CHECKLIST_SAVED)
        writeFileSync(join(process.env.MOKREW_CHECKLIST_SAVED, 'pdf-30-ui-signature-appearance-replaced.pdf'), second);
      passed('PDF-E234', 'PDF-E238', 'PDF-E239', 'PDF-E240');
      await toggleMax(false);
      await resize(1280, 900);
    }

  }
  if (pdfLegacyOnly('signing')) {
    // PDF-31 signed copies and persistent selectable PKCS #12 identities.
    {
      const name = 'pdf-31-control-room-signoff.pdf';
      const signedName = 'pdf-31-ui-certified.pdf';
      const cosignedName = 'pdf-31-ui-cosigned.pdf';
      const canvas = '.pdf-stage[data-page="1"] canvas.pdf-page';
      const inspector = '.pdf-signatures-dialog[open]';
      const signing = '.pdf-signing-dialog[open]';
      const action = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const field = (tag,label) => signing + ' ' + tag + '[aria-label=' + JSON.stringify(label) + ']';
      const selectLabel = (selector, label) => evaluate(`(() => {
        const input = ${ui(selector)};
        const option = [...input.options].find(item => item.label === ${JSON.stringify(label)});
        if (!option) throw new Error('Unavailable choice ' + ${JSON.stringify(label)});
        input.value = option.value;
        input.dispatchEvent(new Event('change', { bubbles: true }));
      })()`);
      const setField = (selector, value) => evaluate(`${ui(selector)}.value = ${JSON.stringify(value)}`);
      const chooseDirectory = async () => {
        await until(() => evaluate('Boolean(' + pickerAddress + ')'), 'signing path picker opens');
        await evaluate(`(() => { const address = ${pickerAddress}; address.value = ${JSON.stringify(project)};
          address.form.requestSubmit() })()`);
        await waitForFolder(project);
      };
      async function openSigning() {
        await hit('digital signature inspection', action('数字签名'));
        await hit('open the signing controls', inspector + ' ' + action('签署 PDF'));
        await until(() => evaluate('Boolean(' + ui(signing) + ')'), 'the signing modal loads the live revision');
      }
      async function importIdentity(file, password) {
        await hit('import PKCS #12', signing + ' ' + action('导入 PKCS #12'));
        await chooseDirectory();
        const row = pickerRow(join(project, file));
        await until(() => evaluate('Boolean(' + row + ')'), 'the selected test identity is visible');
        await evaluate(`${row}.click(); ${pathPicker}.querySelector('input[type="password"]').value = ${JSON.stringify(password)};
          ${pathPicker}.querySelector('.path-picker-accept').click()`);
        await until(() => evaluate('!' + pathPicker), 'encrypted signing identity imported');
      }
      async function submitCopy(file, unlock) {
        await setField(field('input','签名证书密码'), unlock);
        await hit('choose a new signed file location', signing + ' ' + action('保存签名副本') + ':not(:disabled)');
        await chooseDirectory();
        await evaluate(`(() => {
          const name = ${pathPicker}.querySelector('.path-picker-details input');
          name.value = ${JSON.stringify(file)};
          name.dispatchEvent(new Event('input', { bubbles:true }));
          ${pathPicker}.querySelector('.path-picker-accept').click();
        })()`);
      }
      async function saveCopy(file, unlock) {
        await submitCopy(file,unlock);
        const target = '.tab[data-active=true] button[aria-label=' + JSON.stringify(file) + ']';
        await until(() => evaluate('Boolean(' + ui(target) + ')'), 'saved signed PDF opens', 16000);
        await until(() => evaluate('!' + pathPicker + ' && !' + ui(signing) + ' && Boolean(' + ui(canvas) + ')'),
          'signed copy and modal complete');
        return readFileSync(join(project, file));
      }

      const base = readFileSync(join(project, name));
      await resize(1540, 960);
      await openOffice(name, canvas);
      await openSigning();
      await hit('the empty registry offers import', signing + ' ' + action('导入 PKCS #12'));
      await until(() => evaluate('Boolean(' + pickerAddress + ')'), 'initial signing identity picker opens');
      await evaluate(`${pickerButton('关闭')}.click()`);
      await until(() => evaluate('!' + pathPicker), 'the unused picker closes');
      await importIdentity('rsa-test-identity.p12', 'fixture-30-only');
      await importIdentity('ec-test-identity.p12', 'fixture-31-only');
      await selectLabel(field('select','已导入的证书'), 'Echo Ink Secondary Fixture Signer');
      await setField(field('input','证书名称'), 'Electrical commissioning EC');
      await hit('rename selected EC identity', signing + ' ' + action('保存证书名称'));
      await until(() => evaluate(`[...${ui(field('select','已导入的证书'))}.options].some(item => item.label === 'Electrical commissioning EC')`),
        'certificate public metadata updates');
      await shot('checklist-pdf-31-certificate-manager');
      await hit('switch to signing setup', signing + ' ' + action('签名设置'));
      await selectLabel(field('select','签名证书'), 'Echo Ink Fixture Signer');
      await selectLabel(field('select','签名域'), 'Operations certification');
      await selectLabel(field('select','签名类型'), '认证签名');
      await valueOf(field('select','认证权限'), '2');
      await setField(field('input','签名原因（可选）'), 'Desktop commissioning release');
      await shot('checklist-pdf-31-certification-settings');
      const failedName='pdf-31-test-incorrect-passphrase.pdf';
      const signingSource=await activeDocument();
      await submitCopy(failedName,'incorrect-fixture-passphrase');
      await until(()=>evaluate(`${pathPicker}?.querySelector('.path-picker-error:not([hidden])')?.textContent.trim()`),
        'the actual signing service rejects the incorrect test certificate passphrase');
      assert.equal(existsSync(join(project,failedName)),false);
      assert.deepEqual(readFileSync(join(project,name)),base);
      assert.equal(await activeDocument(),signingSource);
      await shot('checklist-pdf-31-signing-password-error');
      await evaluate(`${pickerButton('关闭')}.click()`);
      await until(()=>evaluate(`!${pathPicker} && Boolean(${ui(signing)})`),'cancel the failed output and return to the same selected signing field');
      const certified = await saveCopy(signedName, 'fixture-30-only');
      assert.ok(certified.subarray(0, base.length).equals(base));
      await openSigning();
      assert.deepEqual(await evaluate(`[...${ui(field('select','签名类型'))}.options].map(item => item.value)`), ['approval']);
      await selectLabel(field('select','签名证书'), 'Electrical commissioning EC');
      await selectLabel(field('select','签名域'), 'Electrical approval');
      const priorId=await activeDocument();
      const revisionOf=async()=>(await host.runtime.dispatch('document.status',{id:priorId})).revision;
      const priorSignedRevision=await revisionOf();
      await hit('cancel after choosing the second signing identity',signing+' '+action('关闭'));
      await until(()=>evaluate('!'+ui(signing)),'dismiss without creating a signed revision');
      assert.equal(await activeDocument(),priorId);
      assert.equal(await revisionOf(),priorSignedRevision);
      assert.deepEqual(readFileSync(join(project,signedName)),certified);
      assert.equal(existsSync(join(project,cosignedName)),false);
      await shot('pdf-cancel-second-identity');
      await openSigning();
      await selectLabel(field('select','签名证书'), 'Electrical commissioning EC');
      await selectLabel(field('select','签名域'), 'Electrical approval');
      const joined = await saveCopy(cosignedName, 'fixture-31-only');
      assert.ok(joined.subarray(0, certified.length).equals(certified));
      assert.deepEqual(readFileSync(join(project, name)), base);

      await hit('signed copy verification', action('数字签名'));
      await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(inspector + ' [data-integrity="valid"]')}).length === 2`),
        'two independent native signatures verify in the reader');
      const signatures = await evaluate(`[...document.querySelectorAll(${JSON.stringify(inspector + ' .pdf-signature-entry')})]
        .filter(row=>row.dataset.integrity==='valid').map(row=>[row.dataset.revision,row.textContent])`);
      assert.deepEqual(signatures.map(([revision])=>revision), ['2','3']);
      assert.match(signatures[0][1], /Echo Ink Fixture Signer/u);
      assert.match(signatures[1][1], /Echo Ink Secondary Fixture Signer/u);
      await shot('checklist-pdf-31-two-signatures');
      await hit('open management from signed document', inspector + ' ' + action('签署 PDF'));
      await hit('return to certificate manager', signing + ' ' + action('证书管理'));
      await selectLabel(field('select','已导入的证书'), 'Electrical commissioning EC');
      await hit('request local identity removal', signing + ' ' + action('移除证书'));
      await hit('commit local identity removal', signing + ' ' + action('确认移除'));
      await until(() => evaluate(`${ui(field('select','已导入的证书'))}.options.length === 1`), 'registry removes only selected identity');
      await hit('close signing tools', signing + ' ' + action('关闭'));
      if (process.env.MOKREW_CHECKLIST_SAVED) {
        writeFileSync(join(process.env.MOKREW_CHECKLIST_SAVED, signedName), certified);
        writeFileSync(join(process.env.MOKREW_CHECKLIST_SAVED, cosignedName), joined);
      }
      passed('PDF-E235','PDF-E236','PDF-E237');
      await toggleMax(false);
      await resize(1280, 900);
    }

  }
  if (pdfLegacyOnly('timestamp')) {
    // PDF-32-TIMESTAMP-BEGIN
    {
      const dialog = '.pdf-signatures-dialog[open]';
      const signing = '.pdf-signing-dialog[open]';
      const canvas = '.pdf-stage[data-page="1"] canvas.pdf-page';
      const action = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const detail = field => dialog + ' [data-signature-detail=' + JSON.stringify(field) + ']';
      const details = field => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(detail(field))}), item => item.textContent)`);
      const title = 'pdf-32-embedded-rfc3161-timestamp.pdf';
      const trust = process.env.MOKREW_TEST_SIGNATURE_TRUST === '1'
        ? '时间戳已验证，服务证书链受信任' : '时间戳字节校验通过，服务证书链未获信任';
      const invalid = '时间戳校验失败';
      await resize(1540,960);
      const inspect = () => hit('open digital signature inspection', action('数字签名'));
      for (const [name, statuses] of [
        [title,[trust]], ['comparison-32-document-timestamp.pdf',[trust,trust]],
        ['comparison-32-unrelated-signature-timestamp.pdf',[invalid]],
        ['comparison-32-indexed-dss.pdf',[trust]], ['comparison-32-malformed-dss.pdf',[trust]],
      ]) {
        await openOffice(name,canvas);
        await inspect();
        await until(() => evaluate('Boolean(' + ui(dialog) + ')'),'native signature inspection opens');
        assert.deepEqual(await details('timestamp-status'),statuses);
        if (name.includes('indexed-dss') || name.includes('malformed-dss')) {
          assert.deepEqual(await Promise.all(['dss-certs','dss-crls','dss-ocsp','dss-vri','dss-malformed'].map(details)),
            [['3'],['1'],['1'],['1'],name.includes('malformed') ? ['1'] : []]);
          await shot('checklist-pdf-32-validation-material-' + (name.includes('malformed') ? 'malformed' : 'indexed'));
        }
        if (name.includes('document-timestamp')) {
          assert.deepEqual(await details('revision'),['2 / 4','4 / 4']);
          assert.equal((await details('timestamp-time')).length,2);
          await shot('checklist-pdf-32-document-timestamp');
        }
        await hit('close timestamp details', dialog + ' ' + action('关闭'));
        await toggleMax(false);
      }
      passed('PDF-P074','PDF-P076');
      const authority = process.env.MOKREW_TEST_TIMESTAMP_AUTHORITY;
      if (authority) {
        const sourceName = 'pdf-31-control-room-signoff.pdf';
        const source = readFileSync(join(project,sourceName));
        const activePicker = () => until(() => evaluate('Boolean(' + pickerAddress + ')'),'timestamp save picker opens');
        const signingField = label => signing + ' [aria-label=' + JSON.stringify(label) + ']';
        const save = async name => {
          await valueOf(signingField('签名证书密码'),'fixture-30-only');
          await hit('save the PDF with a timestamp',signing + ' ' + action('保存签名副本'));
          await activePicker();
          await evaluate(`(() => { const address = ${pickerAddress}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
          await waitForFolder(project);
          await evaluate(`(() => {
            const target = ${pathPicker}.querySelector('.path-picker-details input');
            target.value = ${JSON.stringify(name)};
            target.dispatchEvent(new Event('input',{bubbles:true}));
            ${pathPicker}.querySelector('.path-picker-accept').click();
          })()`);
        };
        await openOffice(sourceName,canvas);
        await inspect();
        await hit('open PDF signature setup', dialog + ' ' + action('签署 PDF'));
        await hit('show optional timestamp controls',signing + ' .pdf-signing-timestamp summary');
        const endpoint = signingField('HTTPS 时间戳服务地址');
        await valueOf(endpoint,authority+'/wrong-nonce');
        await save('pdf-32-ui-invalid-timestamp.pdf');
        await until(() => evaluate(`${pathPicker}?.querySelector('.path-picker-error:not([hidden])')?.textContent.includes('不匹配')`),
          'the signer rejects a matching imprint with the wrong request nonce');
        assert.equal(existsSync(join(project,'pdf-32-ui-invalid-timestamp.pdf')),false);
        await evaluate(`${pickerButton('关闭')}.click()`);
        await until(() => evaluate('!' + pathPicker),'failed save closes without leaving the signing form');
        await valueOf(endpoint,authority+'/timestamp');
        await shot('checklist-pdf-32-timestamp-signing');
        const name = 'pdf-32-ui-timestamped.pdf';
        await save(name);
        const active = '.tab[data-active=true] button[aria-label=' + JSON.stringify(name) + ']';
        await until(() => evaluate(`Boolean(${ui(active)} && ${ui(canvas)}) && !${pathPicker}`),'the signed copy opens',24000);
        const actual = readFileSync(join(project,name));
        assert.deepEqual(actual.subarray(0,source.length),source);
        assert.deepEqual(readFileSync(join(project,sourceName)),source);
        await inspect();
        await until(() => evaluate('Boolean(' + ui(dialog) + ')'),'saved signed PDF displays its receipt');
        assert.deepEqual(await details('timestamp-status'),[trust]);
        assert.match((await details('timestamp-authority'))[0],/Echo Ink Synthetic Time Stamp Authority/u);
        await shot('checklist-pdf-32-timestamp-verified');
        await hit('close verified timestamp details',dialog + ' ' + action('关闭'));
        if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,name),actual);
        passed('PDF-E241');
        await toggleMax(false);
      }
      await resize(1280,900);
    }
    // PDF-32-TIMESTAMP-END
  }
  if (pdfLegacyOnly('signatureValidation')) {
    // PDF-33-LONG-TERM-VALIDATION-BEGIN
    if (process.env.MOKREW_TEST_SIGNATURE_TRUST === '1') {
      const dialog = '.pdf-signatures-dialog[open]';
      const stage = '.pdf-stage[data-page="1"] canvas.pdf-page';
      const detail = field => dialog + ' [data-signature-detail=' + JSON.stringify(field) + ']';
      const values = field => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(detail(field))}), item => item.textContent)`);
      const applicable = '验证材料可用于核对该签名修订';
      const unavailable = '现有材料不足以验证该签名修订';
      await resize(1540, 960);
      for (const [name,state,clock,extra] of [
        ['pdf-33-offline-signature-validation.pdf',applicable,'签名时间戳'],
        ['comparison-33-marked-revocation-proof.pdf','在可信时间点证书已吊销','签名时间戳',['validation-signature','证书已吊销']],
        ['comparison-33-revoked-after-verified-time.pdf',applicable,'签名时间戳',['validation-current','证书已吊销']],
        ['comparison-33-nonmatching-validation-time.pdf',unavailable,'签名时间戳',['validation-signature','材料不适用于该时间']],
        ['comparison-33-no-verified-time.pdf','缺少可验证的签名或文档时间戳',undefined],
        ['comparison-33-forged-status-proof.pdf',unavailable,'签名时间戳',['validation-signature','材料的签发者或签名校验失败']],
        ['comparison-33-document-timestamp-archived-proof.pdf',applicable,'文档时间戳'],
        ['comparison-33-authorized-delegated-ocsp.pdf',applicable,'文档时间戳'],
        ['comparison-33-unauthorized-ocsp-signer.pdf',unavailable,'文档时间戳',['validation-signature','材料的签发者或签名校验失败']],
      ]) {
        await openOffice(name,stage);
        await hit('open long-term validation status','button[aria-label="数字签名"]');
        await until(() => evaluate('Boolean('+ui(dialog)+')'),'the evaluated native validation material appears');
        assert.equal((await values('validation-evidence'))[0],state,name);
        assert.equal((await values('validation-time-source'))[0],clock,name);
        if (extra) assert.equal((await values(extra[0]))[0],extra[1],name);
        if (name.startsWith('pdf-33') || name.includes('revoked-after') || name.includes('forged'))
          await shot('checklist-pdf-33-' + name.replace('.pdf',''));
        await hit('close the validation report',dialog+' button[aria-label="关闭"]');
        await toggleMax(false);
      }
      passed('PDF-E242');
      await resize(1280,900);
    }
    // PDF-33-LONG-TERM-VALIDATION-END
  }
  if (pdfLegacyOnly('unlock')) {
    // PDF-34-PASSWORD-PROTECTION-BEGIN
    {
      const master = 'pdf-34-calibration-packet-protection.pdf';
      const name = 'pdf-34-ui-updated.pdf';
      const unlock = '.pdf-unlock-dialog[open]';
      const protection = '.pdf-protection-dialog[open]';
      const canvas = '.pdf-stage[data-page="1"] canvas.pdf-page';
      const control = (label, root = '') => root + ' button[aria-label=' + JSON.stringify(label) + ']';
      const field = (label, root = protection) => root + ' input[aria-label=' + JSON.stringify(label) + ']';
      const file = label => '.file-row[aria-label=' + JSON.stringify(label) + ']';
      const tab = label => '.tab[data-active=true] button[aria-label=' + JSON.stringify(label) + ']';
      const ready = label => until(() => evaluate(`Boolean(${ui(tab(label))} && ${ui(canvas)}) && !${ui(unlock)}`), 'the requested protected PDF renders');
      const enter = async password => {
        await until(() => evaluate('Boolean(' + ui(unlock) + ')'), 'the PDF requests an open password');
        await valueOf(field('打开密码',unlock), password);
        await hit('submit the PDF open password', unlock + ' button[aria-label="解锁"]:not(:disabled)');
      };
      const state = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'security' })).content.access;
      const close = label => hit('close protection modal', control('关闭',label));
      const before = readFileSync(join(project, master));
      await resize(1540,960);
      await hit('open encrypted PDF from the file tree', file(master));
      await enter('incorrect-credential');
      await until(() => evaluate(`${ui(unlock+' [role=status]')}?.textContent.includes('密码不正确')`), 'an incorrect password leaves the prompt open');
      await shot('checklist-pdf-34-wrong-password');
      await enter('synthetic-reader-34');
      await ready(master);
      await toggleMax(true);
      const access = await state();
      assert.deepEqual([access.authenticatedAs,access.method,access.copy], ['user','AESV3',false]);
      assert.equal(await evaluate(`Number(${ui('.pdf-stage[data-page="1"] .pdf-text')}?.childElementCount ?? 0)`),0);
      assert.equal(await evaluate(`${ui('button.document-mode')}?.disabled`),true);
      await until(()=>evaluate(`${ui('.pdf-inferred-reading-status[data-state="copy-restricted"]:not([hidden])')}?.textContent==='复制受限'`),
        'the live reader explains why native copy is unavailable');
      assert.match(await evaluate(`${ui('button.document-mode')}?.title`),/未授权编辑/u);
      const restrictedId=await activeDocument();
      await assert.rejects(()=>host.runtime.dispatch('document.preview',{id:restrictedId,view:'text'}),/不允许复制/u);
      assert.equal(await evaluate(`(() => {
        const paper=${ui(canvas)}, buffer=new DataTransfer(), range=document.createRange(), selection=getSelection();
        range.selectNode(paper);
        selection.removeAllRanges(); selection.addRange(range);
        paper.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:buffer}));
        selection.removeAllRanges();
        return buffer.getData('text/plain');
      })()`),'');
      await shot('checklist-pdf-34-copy-permission-in-reader');
      passed('PDF-P056','PDF-P058','PDF-P059','PDF-P065');

      await hit('record encrypted PDF protection settings', control('PDF 保护设置'));
      await until(() => evaluate(`Boolean(${ui(protection+' [data-pdf-credential-role="user"]')})`), 'user credentials and existing settings are displayed');
      await valueOf(field('当前所有者密码'), 'synthetic-reader-34');
      await valueOf(field('新打开密码（可选）'), '河闸运行Ⅸ\u00ad');
      await valueOf(field('新所有者密码'), 'Synthetic-Owner-34-new');
      await evaluate(`(() => {
        for (const input of ${ui(protection+' fieldset')}.querySelectorAll('input[type="checkbox"]'))
          input.checked = ['打印', '填写表单'].includes(input.getAttribute('aria-label'));
        ${ui(field('加密文档元数据'))}.checked = false;
      })()`);
      await shot('checklist-pdf-34-protection-settings');
      const save = async filename => {
        await hit('open the protected copy save picker', control('保存受保护副本',protection));
        await until(() => evaluate('Boolean(' + pickerAddress + ')'), 'the copy save chooser opens');
        await evaluate(`(() => { const address = ${pickerAddress}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
        await waitForFolder(project);
        await evaluate(`(() => {
          const target = ${pathPicker}.querySelector('.path-picker-details input');
          target.value = ${JSON.stringify(filename)};
          target.dispatchEvent(new Event('input',{bubbles:true}));
          ${pathPicker}.querySelector('.path-picker-accept').click();
        })()`);
      };
      await save(name);
      await until(() => evaluate(`${pathPicker}?.querySelector('.path-picker-error:not([hidden])')?.textContent.includes('owner password')`),
        'a PDF user password cannot change the protection');
      assert.equal(existsSync(join(project,name)),false);
      await evaluate(`${pickerButton('关闭')}.click()`);
      await until(() => evaluate('!' + pathPicker),'the rejected save leaves the protection form open');
      await valueOf(field('当前所有者密码'), 'synthetic-owner-34');
      await save(name);
      await enter('河闸运行IX');
      await ready(name);
      const changed = await state();
      assert.deepEqual([changed.authenticatedAs,changed.encryptMetadata,changed.print,changed.printHigh,changed.copy,changed.form],
        ['user',false,true,false,false,true]);
      const actual = readFileSync(join(project,name));
      assert.deepEqual(readFileSync(join(project,master)),before);
      assert.ok(actual.includes(Buffer.from('CALIBRATION PACKET XMP PDF34')));
      assert.equal(actual.includes(Buffer.from('fixture-id,operator')),false);
      if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,name),actual);
      passed('PDF-P062','PDF-P064','PDF-E243','PDF-E244');
      await toggleMax(false);

      for (const [filename,method] of [['comparison-34-aes128-calibration-packet.pdf','AESV2'], ['comparison-34-rc4-calibration-packet.pdf','RC4']]) {
        await hit('open other Standard encryption profile',file(filename));
        await enter('synthetic-owner-34');
        await ready(filename);
        const owner = await state();
        assert.deepEqual([owner.authenticatedAs,owner.method,owner.copy,owner.printHigh],['owner',method,true,true]);
        await hit('show owner identity in protection details', control('PDF 保护设置'));
        await until(() => evaluate(`Boolean(${ui(protection+' [data-pdf-credential-role="owner"]')})`),'owner credential level is displayed');
        await close(protection);
      }
      passed('PDF-P060');

      const mixed = 'comparison-34-r6-explicit-crypt-filters.pdf';
      await hit('open PDF with distinct default and explicit crypt filters',file(mixed));
      await enter('synthetic-owner-34');
      await ready(mixed);
      const id = await activeDocument();
      for (const [index, label] of ['AESV3 DEFAULT STREAM 34', 'AESV3 EXPLICIT STDCF 34', 'IDENTITY EXPLICIT STREAM 34'].entries()) {
        if (index) await valueOf('.document-reading-controls .page-controls input[aria-label="页码"]', String(index + 1));
        const page = `.pdf-stage[data-page="${index + 1}"]`;
        await until(() => evaluate(`${ui(page+' .pdf-text')}?.textContent.includes(${JSON.stringify(label)})`), `page ${index + 1} text from its respective crypt filter`);
      }
      const mixedSnapshot = (await host.runtime.dispatch('document.preview', { id, page: 1 })).content;
      assert.equal(mixedSnapshot.documentInfo.Title, 'PDF34 mixed encryption string stays clear');
      const [attachment] = mixedSnapshot.attachments;
      assert.equal(attachment.filename,'calibration-identity.csv');
      const resource = await host.runtime.dispatch('document.resource', { id, resource: attachment.resourceId });
      assert.equal(Buffer.from(resource.base64,'base64').toString(),'record,reading,disposition\nMIXED-34,37.4,checkpoint\n');
      passed('PDF-P061');
      await resize(1280,900);
    }
    // PDF-34-PASSWORD-PROTECTION-END


  }
  if (pdfLegacyOnly('scan')) {
    // Scan previews are nondestructive. Applying and exporting use the chosen physical pages.
    {
      const name = 'pdf-21-scan-adjustments-and-export.pdf';
      const sourcePath = join(project, name);
      const original = readFileSync(sourcePath);
      const panel = '.pdf-scan-panel';
      const preview = '.pdf-scan-preview[open]';
      const control = label => `${panel} [aria-label="${label}"]`;
      const action = label => `${panel} button[aria-label="${label}"]:not(:disabled)`;
      const status = `${panel} [role="status"]`;
      await resize(1600, 1000);
      await openOffice(name, '.pdf-stage[data-page="1"] canvas.pdf-page');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show PDF scan tools', '[role=tab][aria-label="工具"]');
      await hit('open PDF scan correction', 'button[aria-label="扫描校正"]');
      const id = await activeDocument();
      const initial = await host.runtime.dispatch('document.status', { id });
      const page = async (documentId, index) => (await host.runtime.dispatch('document.preview', { id: documentId, page: index })).content.pages[0];
      const source = await Promise.all([1, 2, 3].map(index => page(id, index)));
      const imageObject = item => item.images[0].resourceId.split(':').slice(1, 3).join(':');
      assert.equal(imageObject(source[0]), imageObject(source[1]), 'fixture shares a scan between pages 1 and 2');
      const filter = (label, value) => valueOf(control(label), value);
      const scanMetrics = async reason => {
        await hit(reason, action('预览校正'));
        await until(() => evaluate(`Array.from(${ui(preview)}?.querySelectorAll('img') ?? []).filter(image => image.complete && image.naturalWidth).length === 2`),
          'both native scan preview images are decoded', 30000);
        return evaluate(`(() => {
          const dialog = ${ui(preview)};
          const pixels = side => {
            const image = dialog.querySelector('img[data-side="' + side + '"]');
            const canvas = document.createElement('canvas');
            canvas.width = image.naturalWidth; canvas.height = image.naturalHeight;
            const paint = canvas.getContext('2d');
            paint.drawImage(image,0,0);
            return paint.getImageData(0,0,canvas.width,canvas.height);
          };
          const before = pixels('before'), after = pixels('after');
          const measure = ({data}) => {
            let blue = 0, red = 0;
            for (let i = 0; i < data.length; i += 4) {
              const [r,g,b] = [data[i],data[i+1],data[i+2]];
              if (b > Math.max(r,g) + 30 && Math.min(r,g) < 190) blue++;
              if (r > Math.max(g,b) + 30 && Math.min(g,b) < 190) red++;
            }
            return {blue,red};
          };
          let difference = 0;
          if (before.width === after.width && before.height === after.height) {
            for (let i = 0; i < before.data.length; i += 4) {
              if (Math.abs(before.data[i+1] - after.data[i+1]) > 10) difference++;
            }
          }
          return { before:[before.width,before.height], after:[after.width,after.height], difference,
            beforeInk:measure(before), afterInk:measure(after), removed:+dialog.dataset.removed,
            originalBytes:+dialog.dataset.originalBytes, outputBytes:+dialog.dataset.outputBytes };
        })()`);
      };
      const closeScan = async () => {
        await hit('dismiss scan preview', `${preview} button[aria-label="关闭预览"]`);
        await until(() => evaluate('!' + ui(preview)), 'scan preview closes');
      };
      await filter('页面旋转', '90');
      const turn = await scanMetrics('preview a 90 degree rotation');
      assert.ok(turn.before[0] < turn.before[1] && turn.after[0] > turn.after[1]);
      assert.deepEqual(turn.after, [...turn.before].reverse());
      passed('PDF-E195');
      await closeScan();
      await filter('页面旋转', '0');
      await filter('纠偏角度', '4.6');
      const deskew = await scanMetrics('preview deskew on the skewed image');
      assert.deepEqual(deskew.after, deskew.before);
      assert.ok(deskew.difference > 5000, 'deskew changes the scan pixels');
      passed('PDF-E196');
      await closeScan();
      await filter('纠偏角度', '0');
      await filter('去除标记', 'blue');
      const marks = await scanMetrics('preview removal of blue handwriting');
      assert.ok(marks.removed > 100 && marks.afterInk.blue < marks.beforeInk.blue / 5);
      assert.ok(marks.afterInk.red > marks.beforeInk.red * .8, 'the red note remains visible');
      await shot('checklist-pdf-scan-mark-removal');
      passed('PDF-E198');
      await closeScan();
      await filter('去除标记', 'none');
      await filter('JPEG 质量', '45');
      const low = await scanMetrics('preview stronger image compression');
      assert.ok(low.outputBytes > 0 && low.outputBytes < low.originalBytes);
      await closeScan();
      await filter('JPEG 质量', '85');
      const high = await scanMetrics('preview higher quality image compression');
      assert.ok(high.outputBytes > low.outputBytes && high.originalBytes === low.originalBytes);
      passed('PDF-E217');
      await closeScan();
      const fresh = await host.runtime.dispatch('document.status', { id });
      assert.equal(fresh.revision, initial.revision, 'previews never change the active document');
      assert.equal(fresh.dirty, false);
      assert.deepEqual(readFileSync(sourcePath), original);

      const downloads = join(directory, 'scan-downloads');
      mkdirSync(downloads);
      await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: downloads });
      const downloadName = name.replace(/\.pdf$/u, '-images.zip');
      const downloadPath = join(downloads, downloadName);
      const download = async label => {
        rmSync(downloadPath, { force: true });
        await hit(label, action(label));
        if (label==='导出页面图像') {
          const dialog='dialog.pdf-image-output[open]';
          await until(()=>evaluate('Boolean('+ui(dialog+' img[src]')+')'),'show the actual rendered output preview');
          await valueOf(dialog+' input[aria-label="分辨率 (dpi)"]','108');
          await valueOf(dialog+' select[aria-label="页面背景"]','transparent');
          await valueOf(dialog+' select[aria-label="输出颜色"]','gray');
          await valueOf(dialog+' input[aria-label="左裁剪 (pt)"]','10');
          await valueOf(dialog+' select[aria-label="顺时针旋转"]','180');
          await hit('hide document annotations on exported pages',dialog+' input[aria-label="真实批注"]');
          await hit('hide forms on exported pages',dialog+' input[aria-label="表单外观"]');
          await until(()=>evaluate('Boolean('+ui(dialog+' button[aria-label="导出 PNG"]:enabled')+')'),'preview cropped and rotated pages at 108 dpi');
          await shot('pdf-output-page-image-range-preview');
          await hit('download the configured PNG range',dialog+' button[aria-label="导出 PNG"]:enabled');
        }
        await until(() => existsSync(downloadPath), 'image archive is downloaded to the designated test directory', 30000);
        if (label==='提取原图') await until(() => evaluate(`${ui(status)}?.textContent === '已导出 2 张图像'`), 'export reports both selected images');
        if (process.env.MOKREW_TEST_SCREENSHOTS) copyFileSync(downloadPath,join(process.env.MOKREW_TEST_SCREENSHOTS,label+'.zip'));
        return unzipSync(readFileSync(downloadPath));
      };
      await evaluate(`(() => {
        const range = ${ui(control('页码范围'))};
        range.value = '1,3';
        range.dispatchEvent(new Event('input', { bubbles: true }));
      })()`);
      await filter('文件名模板', 'raw-{page}-{index}-{image}');
      const embedded = await download('提取原图');
      assert.deepEqual(Object.keys(embedded), ['raw-1-1-1.jpg', 'raw-3-2-1.jpg']);
      const { createHash } = await import('node:crypto');
      const hash = value => createHash('sha256').update(value).digest('hex');
      // Hash the embedded JPEG streams after removing their ASCII85 transfer encoding.
      assert.deepEqual(Object.values(embedded).map(hash), [
        '485567bfcfe4cdc84766b28a2bd4070543b5b54d2de91e0bf4c507fd02aac7cf',
        '494b105438471c00740c3c8175f9ce46d34747e55a2e1d3804f05344222909fd',
      ]);
      passed('PDF-E209');

      await filter('页面旋转', '90');
      await filter('纠偏角度', '4.6');
      await filter('去除标记', 'blue');
      await filter('JPEG 质量', '60');
      await hit('apply the same corrections to pages one and three', action('应用到指定页'));
      await until(() => evaluate(`${ui(status)}?.textContent === '已应用到 2 页'`), 'the scan adjustments complete on both selected pages', 30000);
      await saveDocument();
      const saved = readFileSync(sourcePath);
      assert.notDeepEqual(saved, original);
      const reopenedPath = join(project, 'scan21-reopened.pdf');
      writeFileSync(reopenedPath, saved);
      const reopened = await host.runtime.dispatch('document.open', { workspace: workspace.id, path: reopenedPath });
      const revised = await Promise.all([1, 2, 3].map(index => page(reopened.id, index)));
      assert.deepEqual(revised.map(item => item.rotation), [90, 0, 90]);
      for (const index of [0, 2]) assert.notEqual(imageObject(revised[index]), imageObject(source[index]));
      assert.equal(imageObject(revised[1]), imageObject(source[1]));
      for (const item of revised) assert.ok(item.textItems.some(line => line.text.includes('Native manifest SCAN21')));
      assert.ok(revised[0].annotations.length > 0, 'native annotation stays with the corrected page');
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-pdf-scan-adjustments-saved.pdf'), saved);
      passed('PDF-E199');

      await filter('文件名模板', 'page-{page}-job-{index}');
      const rendered = await download('导出页面图像');
      assert.deepEqual(Object.keys(rendered), ['page-1-job-1.png', 'page-3-job-2.png']);
      for (const bytes of Object.values(rendered)) {
        const png = Buffer.from(bytes);
        assert.equal(png.subarray(0, 8).toString('hex'), '89504e470d0a1a0a');
        assert.equal(png.readUInt32BE(png.indexOf(Buffer.from('pHYs'))+4),Math.round(108/.0254));
        const {createCanvas,loadImage}=await import('@napi-rs/canvas');
        const img=await loadImage(png);
        const ctx=createCanvas(img.width,img.height).getContext('2d');
        ctx.drawImage(img,0,0);
        const pixels=ctx.getImageData(0,0,img.width,img.height).data;
        let ink=0;
        for(let i=0;i<pixels.length;i+=4) {
          if (pixels[i]!==pixels[i+1]||pixels[i]!==pixels[i+2]) assert.fail('expected grayscale output');
          if (pixels[i]<200&&pixels[i+3]>128) ink++;
        }
        assert.ok(ink>500);
        assert.equal(png.readUInt32BE(16),Math.ceil(revised[0].width*1.5)-15);
        assert.ok(png.readUInt32BE(16) > png.readUInt32BE(20), 'each exported page shows its saved rotation');
      }
      assert.notDeepEqual(rendered['page-1-job-1.png'], rendered['page-3-job-2.png']);
      passed('PDF-E210','PDF-E220');
      await call('Page.setDownloadBehavior', { behavior: 'default' });
      await shot('checklist-pdf-scan-range-export');
      await toggleMax(false);
      await resize(1280, 900);
    }

  }
  if (pdfLegacyOnly('form')) {
    // Native PDF data interchange and selectively painting appearances into page content.
    {
      const name = 'pdf-17-field-data-and-flatten.pdf';
      const canvas = page => `.pdf-stage[data-page="${page}"] canvas.pdf-page`;
      const formTab = '[role=tab][aria-label="填写并签名"]';
      const visiblePage = async page => {
        await until(() => evaluate(`${ui(canvas(page))}?.width > 0`), 'PDF page ' + page + ' has a painted canvas');
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      await openOffice(name, canvas(1));
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show form data and actions', formTab);
      await visiblePage(1);
      const id = await activeDocument();
      const preview = async (params = {}) => (await host.runtime.dispatch('document.preview', { id, page: 1, ...params })).content;
      const fieldNamed = async name => (await preview()).formFields.find(field => field.name === name);
      const source=readFileSync(join(project,name));
      const initialRevision=(await host.runtime.dispatch('document.status',{id})).revision;
      const validData='pdf-17-field-import.xfdf';
      const invalidData='pdf-17-invalid-choice-preview.xfdf';
      writeFileSync(join(project,invalidData),readFileSync(join(project,validData),'utf8').replace('South route','Unlisted test route'));
      const importPreview='dialog[aria-label="预览表单导入"][open]';
      const importApply=importPreview+' button[aria-label="导入匹配字段"]';
      async function chooseData(filename) {
        await waitForFolder(project);
        const row=pickerRow(join(project,filename));
        await until(()=>evaluate(`Boolean(${row})`),'path picker lists the XFDF source '+filename);
        await evaluate(`${row}.click(); ${pickerButton('确认')}.click()`);
        await until(()=>evaluate(`!${pathPicker} && Boolean(${ui(importPreview)})`),'preview the exact XFDF input without editing the PDF');
      }
      await hit('choose the local XFDF data file', 'button[aria-label="导入表单数据"]');
      await chooseData(invalidData);
      await until(()=>evaluate(`${ui(importPreview+' tr[data-result=invalid]')}?.textContent.includes('Unlisted test route')
        && ${ui(importApply)}?.disabled`),'show an invalid choice and keep the scope uncommitted');
      assert.equal((await host.runtime.dispatch('document.status',{id})).revision,initialRevision);
      await hit('choose a corrected XFDF file from the same preview',importPreview+' button[aria-label="更换数据文件"]:enabled');
      await chooseData(validData);
      const table=await evaluate(`${ui(importPreview+' tbody')}.textContent`);
      assert.ok(table.includes('intake.manifestRef') && table.includes('RUN-200') && table.includes('RUN-787 & REVIEW'));
      assert.ok(table.includes('other.unknown') && table.includes('未找到字段'));
      assert.equal((await host.runtime.dispatch('document.status',{id})).revision,initialRevision);
      await shot('checklist-pdf-form-import-plan-matched-and-unmatched');
      await hit('confirm the matching fields from the preview',importApply+':enabled');
      await until(async () => (await fieldNamed('intake.manifestRef'))?.value === 'RUN-787 & REVIEW', 'the native nested field receives its qualified data');
      assert.deepEqual((await fieldNamed('labels')).value, ['Priority', 'Temperature']);
      assert.equal((await fieldNamed('receiving')).value, 'Day');
      assert.equal((await fieldNamed('intake.route')).value, 'N-2');
      passed('PDF-E187');

      await evaluate(`(() => {
        const original = HTMLAnchorElement.prototype.click;
        const makeUrl = URL.createObjectURL;
        const files = new Map();
        URL.createObjectURL = function (file) {
          const url = makeUrl.call(URL, file);
          if (file.type === 'application/xfdf') files.set(url, file);
          return url;
        };
        HTMLAnchorElement.prototype.click = function () {
          if (!this.download.endsWith('.xfdf')) return original.call(this);
          HTMLAnchorElement.prototype.click = original;
          URL.createObjectURL = makeUrl;
          const name = this.download;
          const file = files.get(this.href);
          file?.text().then(text => { window.__mokrewXfdfEvidence = { name, text } });
        };
      })()`);
      await hit('export the updated native XFDF values', 'button[aria-label="导出表单数据"]');
      await until(() => evaluate('Boolean(window.__mokrewXfdfEvidence)'), 'the desktop creates a downloadable XFDF blob');
      const exported = await evaluate('window.__mokrewXfdfEvidence');
      assert.equal(exported.name, 'pdf-17-field-data-and-flatten.xfdf');
      assert.match(exported.text, /<value>RUN-787 &amp; REVIEW<\/value>/u);
      assert.match(exported.text, /<field name="labels"><value>Priority<\/value><value>Temperature<\/value>/u);
      assert.doesNotMatch(exported.text, /name="route"/u);
      if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,exported.name),exported.text);
      passed('PDF-E188');

      await hit('choose an editable pushbutton', 'button[aria-label="配置表单动作"]:not(:disabled)');
      await hit('choose the native Follow up button', '[role=menuitem][aria-label="followup"]');
      await evaluate(`(() => {
        const form = ${ui('.form-popover form')};
        form.querySelector('select[aria-label="表单动作"]').value = 'include';
        form.querySelector('textarea[aria-label="限定字段名（每行一个）"]').value = 'intake.manifestRef';
        form.requestSubmit();
      })()`);
      await waitForForm();
      await hit('activate the authored button on the PDF page', '.pdf-stage[data-page="1"] button[data-pdf-form-action]');
      await until(async () => (await fieldNamed('intake.manifestRef'))?.value === 'RUN-200', 'the PDF button resets its selected field');
      assert.equal((await fieldNamed('destination')).value, 'South route');
      passed('PDF-E186');

      async function flatten(label, names) {
        await hit('select items for flattening', `.document-ribbon:not([hidden]) button[aria-label="${label}"]:enabled`);
        await until(()=>evaluate('Boolean('+ui('.form-popover form')+')'),'open the native flattening scope');
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          const chosen = ${JSON.stringify(names)};
          const matches = Array.from(form.querySelectorAll('.office-flatten-option')).filter(label => chosen.includes(label.dataset.flattenTarget));
          if (matches.length !== chosen.length) throw new Error('Flattening selection does not match the native labels');
          for (const label of matches) label.querySelector('input').click();
          form.requestSubmit();
        })()`);
        await waitForForm();
      }
      const actualCopy=name.replace('.pdf','-flattened.pdf');
      const targetCopy=join(project,actualCopy);
      const copyFields=['manifest','sealed','intake.manifestRef'];
      await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
      await flatten('导出字段扁平化副本',copyFields);
      await until(()=>existsSync(targetCopy),'write the actual flattened PDF as a separate file');
      await call('Page.setDownloadBehavior',{behavior:'default'});
      assert.ok(await fieldNamed('manifest'));
      assert.deepEqual(readFileSync(join(project,name)),source);
      if (savedChecklistSamples) copyFileSync(targetCopy,join(savedChecklistSamples,actualCopy));
      await toggleMax(false);
      await openOffice(actualCopy,canvas(1));
      const reopened=await activeDocument();
      assert.notEqual(reopened,id);
      const copyPage=(await host.runtime.dispatch('document.preview',{id:reopened,page:1})).content;
      assert.equal(copyPage.formFields.some(field=>copyFields.includes(field.name)),false);
      const liveField=copyPage.formFields.find(field=>field.name==='destination' && field.widgets.length);
      assert.ok(liveField);
      assert.ok(copyPage.pages[0].textItems.some(item=>item.text.includes('M-19 & Arrival')));
      await shot('checklist-pdf-form-flattened-copy-reopened');
      if (await evaluate(`Boolean(${ui('button.document-mode[aria-label="编辑"]')})`)) {
        await hit('edit the actual flattened copy','button.document-mode[aria-label="编辑"]');
      }
      await hit('show the remaining form fields in the copy',formTab);
      await hit('fill the surviving field in the copied PDF','button[aria-label="填写字段"]:enabled');
      const copyWidget='.pdf-stage[data-page="1"] .pdf-page-widget[data-pdf-widget='+JSON.stringify(liveField.widgets[0].id)+'] select';
      await until(()=>evaluate(`Boolean(${ui(copyWidget)})`),'mount the actual surviving choice control on the copied page');
      await valueOf(copyWidget,'North route');
      const destinationValue=async documentId=> (await host.runtime.dispatch('document.preview',{id:documentId,page:1})).content.formFields
        .find(field=>field.name==='destination')?.value;
      await until(async()=>await destinationValue(reopened)==='North route','fill only the remaining interactive field in the flattened copy');
      await saveDocument();
      await reopenSavedOffice(actualCopy,canvas(1));
      assert.equal(await destinationValue(await activeDocument()),'North route');
      if (savedChecklistSamples) copyFileSync(targetCopy,join(savedChecklistSamples,'pdf-17-flattened-copy-refilled.pdf'));
      await toggleMax(false);
      await openOffice(name,canvas(1));
      assert.equal(await activeDocument(),id);
      await hit('return to the editable original form tools',formTab);
      await flatten('展平字段',copyFields);
      await until(async () => !(await fieldNamed('manifest')) && !(await fieldNamed('sealed')) && !(await fieldNamed('intake.manifestRef')), 'only selected fields detach from the interactive form');
      assert.equal((await fieldNamed('intake.route')).value, 'N-2');
      await until(() => evaluate(`${ui('.pdf-stage[data-page="1"] .pdf-text')}?.textContent.includes('M-19 & Arrival')`), 'the removed field value is part of the painted page content');
      passed('PDF-E189');
      await shot('checklist-pdf-flattened-fields');
      await readable('switch to the page with annotations');
      await valueOf(pageField, '2');
      await until(() => atPage(2), 'select the page with the transformed annotation');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('show annotation tools for page two', '[role=tab][aria-label="批注"]');
      await visiblePage(2);
      const colors = () => evaluate(`(() => {
        const page = ${ui(canvas(2))};
        if (!page?.width) return;
        const pixels = page.getContext('2d');
        return [[397, 322], [449, 322], [490, 310]].map(([x, y]) => [...pixels.getImageData(
          Math.floor(page.width * x / 612), Math.floor(page.height * (792-y) / 792), 1, 1).data]);
      })()`);
      const before = await colors();
      assert.ok(before?.[0][1] > 100 && before[0][0] < 20 && before[1][0] > 240 && before[1][1] < 20, JSON.stringify(before));
      await flatten('展平批注', ['Rotated result stamp']);
      await until(async () => !(await preview({ page: 2 })).pages[0].annotations.some(item => item.contents === 'Rotated result stamp'), 'the native page drops the selected rotated annotation');
      await saveDocument();
      await visiblePage(2);
      assert.deepEqual(await colors(), before);
      const saved = readFileSync(join(project, name)).toString('latin1');
      assert.match(saved, /\/MokrewFlatten\d+ Do/u);
      passed('PDF-E190');
      await shot('checklist-pdf-flattened-annotation');
      await toggleMax(false);
    }

    {
      const name = 'pdf-15-widget-tab-order.pdf';
      await openOffice(name, '.pdf-stage[data-page="1"] canvas.pdf-page');
      await evaluate(`${ui('button.document-mode[aria-label="编辑"]')}?.click()`);
      await hit('show the PDF form order controls', '[role=tab][aria-label="填写并签名"]');
      await hit('open the actual widget fields', 'button[aria-label="填写字段"]');
      const fields = page => `.office-properties .office-form-row input[aria-label^="p${page}_"]`;
      const order = (page, suffixes) => until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(fields(page))}),
        control => control.getAttribute('aria-label').split('_').at(-1)).join('') === ${JSON.stringify(suffixes)}`),
        'PDF page ' + page + ' widget order is ' + suffixes);
      await order(1, 'dbca');
      await order(5, 'bdac');
      await hit('configure the current PDF page annotation order', 'button[aria-label="字段制表顺序"]:not(:disabled)');
      await evaluate(`(() => {
        const choice = ${ui('.form-popover select[aria-label="顺序"]')};
        choice.value = 'R'; choice.form.requestSubmit();
      })()`);
      await waitForForm();
      await order(1, 'abcd');
      await hit('reorder the native fields by number', 'button[aria-label="自定义字段顺序"]:not(:disabled)');
      await evaluate(`(() => {
        const form = ${ui('.form-popover form')};
        for (const [name, value] of Object.entries({ p1_a: '2', p1_b: '4', p1_c: '1', p1_d: '3' })) {
          form.querySelector('input[aria-label="' + name + '"]').value = value;
        }
        form.requestSubmit();
      })()`);
      await waitForForm();
      await order(1, 'cadb');
      await order(5, 'bdac');
      await saveDocument();
      const raw = readFileSync(join(project, name));
      assert.match(raw.subarray(readFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'pdf', name)).length).toString(), /\/Tabs\s*\/W/u);
      const saved = (await host.runtime.dispatch('document.preview', { id: await activeDocument(), page: 1 })).content;
      const first = saved.annotationTabOrders.find(row => row.pageNumber === 1);
      const widgetNames = new Map(saved.formFields.flatMap(field => field.widgets.map(widget => [widget.id, field.name])));
      assert.deepEqual(first.entries.map(row => widgetNames.get(row.id) ?? row.subtype), ['p1_c', 'p1_a', 'p1_d', 'p1_b', 'Link']);
      passed('PDF-E185');
      await shot('checklist-pdf-widget-tab-order');
      await toggleMax(false);
    }

  }

  if (checklist || pdfLegacyChecklist && ['1','reader'].includes(pdfLegacyScope)) {
    await openOffice('pdf-02-page-boxes-rotation-labels.pdf', 'button[data-pdf-page-label]');
    assert.equal(await evaluate(ui('button[data-pdf-page-label]') + '.textContent'), 'i');
    await click('button[aria-label="按页标签跳转"]');
    await evaluate(`(() => { const choice = ${ui('.form-popover select')};
      if (choice.options[2].textContent !== 'NB-8 · 3') throw new Error('Wrong logical PDF page label');
      choice.value = '3'; choice.form.requestSubmit();
    })()`);
    await until(() => atPage(3), 'logical page label selects physical page');
    passed('PDF-R007');
    await click('.document-reading-controls button[aria-label="缩略图"]');
    await hit('readonly PDF thumbnails', '.office-nav:not([hidden]) [data-office-pdf-page="2"] canvas');
    await until(() => atPage(2), 'thumbnail selects a rotated physical page');
    passed('PDF-R008');
    await shot('checklist-pdf-labels');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('PDF pages ribbon', '[role=tab][aria-label="页面"]');
    await hit('PDF native page label editor', 'button[aria-label="设置页标签"]');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      form.querySelector('select').value = 'A';
      form.querySelector('input[aria-label="前缀"]').value = 'QA-';
      form.querySelector('input[type=number]').value = '3';
      form.requestSubmit();
    })()`);
    const labelId = await activeDocument();
    await until(async () => (await host.runtime.dispatch('document.preview', { id: labelId, page: 1 })).content.pageLabels[1].label === 'QA-C',
      'PDF labels are updated in the native AST');
    await saveDocument();
    await click('button.document-mode[aria-label="只读"]');
    await until(() => evaluate(ui('.document-reading-controls [data-pdf-page-label]') + '?.textContent === "QA-C"'),
      'PDF reading mode shows new logical label');
    passed('PDF-E121');
    await toggleMax(false);
    const organization = 'pdf-09-page-organization.pdf';
    await openOffice(organization, '.pdf-stage[data-page="1"] canvas.pdf-page');
    await click('button.document-mode[aria-label="编辑"]');
    const organize = '.office-nav .pdf-organize-tools button[aria-label="组织页面"]';
    await hit('page organization is available above PDF thumbnails', organize);
    assert.equal(await evaluate(ui(organize) + '.getAttribute("aria-pressed")'), 'true');
    passed('PDF-E033');
    const thumb = page => '.office-nav [data-office-pdf-page="' + page + '"]';
    await hit('first page of the contiguous PDF selection', thumb(2));
    await evaluate(`${ui(thumb(4))}.dispatchEvent(new MouseEvent('click', { bubbles: true, shiftKey: true }))`);
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("[data-office-pdf-page][aria-pressed=true]"), thumb => Number(thumb.dataset.officePdfPage))'), [2, 3, 4]);
    passed('PDF-E043');
    await shot('checklist-pdf-organize');
    await hit('move the PDF selection as one operation', 'button[aria-label="移动选中页"]:not(:disabled)');
    await evaluate(`(() => { const input = ${ui('.form-popover input[type=number]')}; input.value = '3'; input.form.requestSubmit(); })()`);
    const pdfId = await activeDocument();
    const organizationSnapshot = async page => (await host.runtime.dispatch('document.preview', { id: pdfId, page })).content;
    await until(async () => (await organizationSnapshot(3)).pageLabels[1].label === 'CAL-9', 'PDF reordered native pages and page labels');
    await waitForForm();
    const ordered = await organizationSnapshot(3);
    assert.deepEqual(ordered.pageLabels.map(item => item.label), ['i', 'CAL-9', 'ii', 'DIVIDER', 'CAL-8', 'CAL-10']);
    assert.deepEqual(ordered.outline.map(item => [item.title, item.pageNumber]), [['Calibration bookmark', 5]]);
    assert.equal(ordered.pages[0].annotations[0].destination.pageNumber, 5);
    await until(() => evaluate(ui(thumb(2)) + '?.getAttribute("aria-pressed") === "false"'), 'thumbnails finish reloading after reorder');
    await click(thumb(2));
    await hit('duplicate an unlinked PDF page', 'button[aria-label="复制选中页"]:not(:disabled)');
    await until(async () => (await organizationSnapshot(3)).pageCount === 7, 'a new page is cloned into the file');
    const copiedPage = (await organizationSnapshot(3)).pages[0];
    assert.ok(copiedPage.textItems.some(run => String(run.text).includes('Log sheet')));
    await until(() => evaluate(ui(thumb(3)) + '?.getAttribute("aria-pressed") === "true"'), 'the copy is selected in the organizer');
    await hit('delete the cloned page from the PDF', 'button[aria-label="删除选中页"]:not(:disabled)');
    await hit('confirm the single cloned page in the deletion summary','[role=menuitem][aria-label="删除 1 个选中页"]');
    await until(async () => (await organizationSnapshot(3)).pageCount === 6, 'the selected page is deleted');
    await until(() => evaluate('!' + ui(thumb(7))), 'desktop thumbnails remove the deleted PDF page');
    await until(() => evaluate(ui(thumb(3)) + '?.getAttribute("aria-pressed") === "true"'), 'organizer has finished loading the document after deletion');
    await click(organize);
    await hit('navigate to the relocated rotated sheet', thumb(5));
    await until(() => evaluate(ui(thumb(5)) + '?.getAttribute("aria-current") === "page"'), 'selected rotated original page');
    const pdfStage = '.pdf-stage[data-page="5"]';
    const rasterRatio = () => evaluate(`(() => { const c = ${ui(pdfStage + ' canvas.pdf-page')}; return c?.width / c?.height })()`);
    const rotated = (await organizationSnapshot(5)).pages[0];
    assert.equal(rotated.rotation, 90);
    await until(async () => (await rasterRatio()) < 1, '90-degree Rotate renders a tall canvas on the wide original PDF sheet');
    await hit('PDF page settings tab', '[role=tab][aria-label="页面"]');
    const rotate = 'select[aria-label="旋转页面"]';
    await until(() => evaluate(ui(rotate) + '?.value === "90"'), 'the native page rotation is displayed');
    await valueOf(rotate, '180');
    await until(async () => (await organizationSnapshot(5)).pages[0].rotation === 180, 'the new rotation is written in the document');
    await until(async () => (await rasterRatio()) > 1, '180-degree Rotate restores a wide horizontal raster');
    passed('PDF-R035');
    await hit('edit the PDF media size without altering its crop', 'button[aria-label="页面尺寸"]');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      form.querySelector('[aria-label="宽度（页面单位）"]').value = '800';
      form.querySelector('[aria-label="高度（页面单位）"]').value = '620';
      form.requestSubmit();
    })()`);
    await until(async () => (await organizationSnapshot(5)).pages[0].mediaBox[2] === 804, 'the native MediaBox size has changed from its nonzero origin');
    await waitForForm();
    assert.deepEqual((await organizationSnapshot(5)).pages[0].cropBox, [34, 40, 760, 580]);
    await hit('edit the explicit PDF crop', 'button[aria-label="裁剪页面"]');
    await evaluate(`(() => { const input = ${ui('.form-popover input[aria-label="右"]')}; input.value = '744'; input.form.requestSubmit(); })()`);
    await until(async () => (await organizationSnapshot(5)).pages[0].cropBox[2] === 744, 'crop changes independently from paper size');
    assert.deepEqual((await organizationSnapshot(5)).pages[0].mediaBox, [4, 6, 804, 626]);
    await saveDocument();
    await readable('the reorganized PDF reopens in read mode');
    await valueOf(pageField, '3');
    await until(() => atPage(3), 'the link source page moved to its new position');
    await hit('follow the native PDF link after both pages have moved', '.pdf-stage[data-page="3"] .pdf-internal-link[aria-label$="5"]');
    await until(() => atPage(5), 'the native PDF link still targets Calibration');
    await until(() => evaluate(ui(pdfStage + ' .pdf-text') + '?.textContent.includes("Calibration")'), 'the linked page is the original target');
    assert.deepEqual((await organizationSnapshot(5)).pages[0].mediaBox, [4, 6, 804, 626]);
    passed('PDF-E103', 'PDF-E106', 'PDF-E108', 'PDF-E109', 'PDF-E110', 'PDF-E116', 'PDF-E117', 'PDF-E118');
    await toggleMax(false);
    await openOffice('pdf-04-annotations-and-attachment.pdf', 'canvas.pdf-page');
    await click('.document-reading-controls button[aria-label="附件"]');
    await until(() => evaluate('Boolean(' + ui('.office-nav:not([hidden]) .pdf-attachments:not([hidden]) [aria-label="fixture-reading.csv"]') + ')'),
      'the attachment filename is listed in the readonly PDF sidebar');
    passed('PDF-R024');
    await toggleMax(false);

    if (savedChecklistSamples && (!pdfLegacyChecklist || pdfLegacyLayerFixture)) {
      await openOffice('screen-and-print-layers.pdf', '.pdf-stage[data-page="1"] canvas.pdf-page');
      const layerOnPage = value => evaluate(ui('.pdf-stage[data-page="1"] .pdf-text') + '?.textContent.includes(' + JSON.stringify(value) + ')');
      await hit('reading-mode layer side pane', '.document-reading-controls button[aria-label="图层"]');
      const layer = name => '.office-nav:not([hidden]) .pdf-layers input[aria-label="' + name + '"]';
      const layersTitle = '.pdf-layer-section .pdf-layer-caption';
      await until(() => evaluate(ui(layersTitle) + '?.textContent === "Production layers" && ' + ui(layer('Required content')) + '?.disabled'),
        'saved layer tree preserves ordering, section title and locked state');
      assert.equal(await evaluate(ui(layer('Review overlay')) + '.checked'), true);
      assert.equal(await evaluate(ui(layer('Print overlay')) + '.checked'), false);
      passed('PDF-R025');
      assert.equal(await layerOnPage('SCREEN LAYER'), true);
      assert.equal(await layerOnPage('PRINT LAYER'), false);
      await click(layer('Print overlay'));
      await until(() => layerOnPage('PRINT LAYER'), 'preview repaints the selected layer');
      await until(() => layerOnPage('SINGLE GROUP'), 'single-member visibility follows layer state');
      assert.equal(await layerOnPage('NEGATED GROUP'), false);
      const layerDoc = await activeDocument();
      assert.equal((await host.runtime.dispatch('document.status', { id: layerDoc })).dirty, false);
      passed('PDF-R075');
      const inspectAnnotationPixels = selector => evaluate(`(() => {
        const image = ${ui(selector)};
        if (!image || image instanceof HTMLImageElement && (!image.complete || !image.naturalWidth)) return null;
        const canvas = document.createElement('canvas');
        canvas.width = image.naturalWidth || image.width;
        canvas.height = image.naturalHeight || image.height;
        const context = canvas.getContext('2d');
        context.drawImage(image, 0, 0);
        return [300, 340].map(x => Array.from(context.getImageData(Math.round(x / 612 * canvas.width),
          Math.round((792 - 630) / 792 * canvas.height), 1, 1).data));
      })()`);
      const screenPixels = await inspectAnnotationPixels('.pdf-stage[data-page="1"] canvas.pdf-page');
      assert.deepEqual(screenPixels, [[255, 0, 0, 255], [0, 0, 255, 255]]);
      passed('PDF-R072');
      await hit('open actual PDF print preview', '.document-reading-controls button[aria-label="打印预览"]');
      const previewSheet = '.office-print-preview[open] .office-print-sheets img:first-child';
      try {
        await until(async () => Boolean(await inspectAnnotationPixels(previewSheet)), 'the first printable page is decoded', 30_000);
      } catch (error) {
        throw new Error(error.message + ' ' + JSON.stringify(await evaluate(`({
          notice: ${ui('#notice')}?.textContent, progress: ${ui('.office-print-preview [role="status"]')}?.textContent,
          decoded: ${ui(previewSheet)}?.naturalWidth
        })`)), { cause: error });
      }
      assert.deepEqual(await inspectAnnotationPixels(previewSheet), [[0, 255, 0, 255], [255, 0, 255, 255]]);
      await until(() => evaluate('document.querySelectorAll(".office-print-preview[open] .office-print-sheets img").length === 10 && !'
        + ui('.office-print-preview .panel-toolbar button[aria-label="打印"]') + '?.disabled'), 'all printable pages are generated', 30_000);
      passed('PDF-R082', 'PDF-R083', 'PDF-V134');
      await shot('checklist-pdf-print-layers');
      await click('.office-print-preview .panel-toolbar button[aria-label="关闭"]');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('PDF default layer tool tab', '[role=tab][aria-label="工具"]');
      if (!await evaluate('Boolean(' + ui(layer('Review overlay')) + ')')) {
        await hit('editable PDF layer control', '.document-ribbon button[aria-label="图层"]');
      }
      await hit('edit the saved default PDF layer', layer('Review overlay'));
      await until(async () => {
        const { content } = await host.runtime.dispatch('document.preview', { id: layerDoc });
        const group = content.optionalContent.groups.find(item => item.name === 'Review overlay');
        return content.optionalContent.defaultConfig.off.includes(group.id);
      }, 'PDF AST writes the default layer state');
      await saveDocument();
      passed('PDF-E246');
      await click('button.document-mode[aria-label="只读"]');
      await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'return the layered PDF to read mode');
      await toggleMax(false);
    }
  }

  }
  const firstThought = 'Review the live reasoning panel.';
  const thoughtText = [firstThought, ...Array.from({ length: 12 }, (_, index) => 'Review step ' + (index + 1) + '.')].join('\n');
  const replyText = 'Verified in the desktop app.';
  const sharedApprovalFolder = join(project, 'Shared approved files');
  mkdirSync(sharedApprovalFolder);
  const sharedApprovalFile = join(sharedApprovalFolder, 'shared-desktop-approval.txt');
  const privateApprovalFile = join(project, 'private-desktop-approval.txt');
  const desktopApprovalDraft = 'Keep this draft while reviewing the operation.';
  const keepPeerRunning = 'Hold the desktop peer turn.';
  const stopDesktopPeer = 'Stop the desktop peer turn.';
  const desktopDiagnosticInput = 'Run the desktop diagnostic fixture.';
  const desktopDiagnosticMessage = 'Desktop fixture provider rejected this request.';
  let desktopPeerTurn;
  let approvalToolCalls = 0;
  let continueThought;
  let finishReply;
  let desktopDiagnosticRequests = 0;
  modelServer = createServer(async (request, response) => {
    if (request.url?.startsWith('/approval/v1/')) {
      try {
        if (request.url.endsWith('/models')) {
          response.writeHead(200, { 'content-type': 'application/json' });
          response.end(JSON.stringify({ data: [{ id: 'desktop-approval' }] }));
          return;
        }
        const chunks = [];
        for await (const chunk of request) chunks.push(chunk);
        const input = JSON.parse(Buffer.concat(chunks).toString());
        const last = input.messages.at(-1);
        const userText = last.role === 'user' && typeof last.content === 'string'
          ? last.content.split('\n\n[CURRENT PERMISSION MODE]\n')[0] : undefined;
        const completed = last.role === 'tool' || !input.tools;
        if (!completed && userText === keepPeerRunning) {
          response.writeHead(200, { 'content-type': 'text/event-stream' });
          response.flushHeaders();
          return;
        }
        const path = userText === 'Approve the shared desktop file.' ? sharedApprovalFile : privateApprovalFile;
        const operation = userText === stopDesktopPeer
          ? { name: 'session_stop', arguments: JSON.stringify({ session: secondChat.id, turnId: desktopPeerTurn }) }
          : { name: 'file_write', arguments: JSON.stringify({ path, mode: 'create', content: 'Authorized by the desktop fixture.' }) };
        const delta = completed ? { content: 'Desktop authorization checked.' } : {
          tool_calls: [{ index: 0, id: 'desktop-approval-' + ++approvalToolCalls, type: 'function', function: operation }],
        };
        const frames = [{ choices: [{ delta }] }, { choices: [{ delta: {}, finish_reason: completed ? 'stop' : 'tool_calls' }] }];
        response.writeHead(200, { 'content-type': 'text/event-stream' });
        response.end(frames.map(frame => 'data: ' + JSON.stringify(frame) + '\n\n').join('') + 'data: [DONE]\n\n');
      } catch (error) {
        response.writeHead(500, { 'content-type': 'application/json' });
        response.end(JSON.stringify({ error: { message: error.message } }));
      }
      return;
    }
    if (request.url === '/v1/models') {
      response.writeHead(200, { 'content-type': 'application/json' });
      response.end(JSON.stringify({ data: [{ id: 'desktop-reasoning', supports_reasoning: true }] }));
      return;
    }
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    if (Buffer.concat(chunks).toString().includes(desktopDiagnosticInput)) {
      if (++desktopDiagnosticRequests === 1) {
        response.writeHead(401, { 'content-type': 'application/json' });
        response.end(JSON.stringify({ error: { message: desktopDiagnosticMessage } }));
      } else {
        response.writeHead(200, { 'content-type': 'text/event-stream' });
        response.end([{ type: 'response.output_text.delta', delta: 'Desktop generation recovered.' }, { type: 'response.completed' }]
          .map(frame => 'data: ' + JSON.stringify(frame) + '\n\n').join(''));
      }
      return;
    }
    response.writeHead(200, { 'content-type': 'text/event-stream' });
    const write = value => response.write('data: ' + JSON.stringify(value) + '\n\n');
    write({ type: 'response.reasoning_summary_text.delta', output_index: 0, summary_index: 0, delta: firstThought });
    continueThought = () => write({ type: 'response.reasoning_summary_text.delta', output_index: 0, summary_index: 0,
      delta: thoughtText.slice(firstThought.length) });
    finishReply = () => {
      write({ type: 'response.output_text.delta', delta: replyText });
      write({ type: 'response.completed' });
      response.end();
    };
  });
  modelServer.listen(0, '127.0.0.1');
  await once(modelServer, 'listening');
  await host.runtime.dispatch('provider.set', { id: 'desktop-reasoning', protocol: 'openai-responses',
    url: 'http://127.0.0.1:' + modelServer.address().port + '/v1' });
  await host.runtime.dispatch('model.use', { session: firstChat.id, modelId: 'desktop-reasoning' });
  if (!(await evaluate('Boolean(document.querySelector("[data-window=sessions]"))'))) await rail('sessions');
  await until(() => evaluate(`Boolean(document.querySelector('[data-session="${firstChat.id}"] .tree-label'))`), 'chat tree for the reasoning check');
  await selectChat(firstChat.id);
  assert.equal(await currentPermission(), 'read-only');
  await host.runtime.dispatch('message.send', { session: firstChat.id, text: 'Test live desktop reasoning' });
  const activity = 'document.querySelector(".turn-activity")';
  const thought = 'document.querySelector(".assistant-thought")';
  const toggleThought = () => evaluate(`${activity}.querySelector('.activity-toggle').click()`);
  await until(() => evaluate(`${activity}?.hasAttribute('data-live')
    && ${activity}.querySelector('.activity-toggle').getAttribute('aria-expanded') === 'false'
    && !${thought} && !${activity}.textContent.includes(${JSON.stringify(firstThought)})`), 'one compact live entry without reasoning text');
  await toggleThought();
  assert.equal(await evaluate(`${thought}.querySelector('.assistant-thought-viewport').textContent`), firstThought);
  await toggleThought();
  await setPermission('完全', 'full');
  assert.equal((await host.runtime.dispatch('session.show', { id: firstChat.id })).permissionMode, 'full');
  assert.equal((await host.runtime.dispatch('session.show', { id: secondChat.id })).permissionMode, 'read-only');
  continueThought();
  await until(async () => (await host.runtime.dispatch('runtime.snapshot', {})).streams[firstChat.id]?.reasoning === thoughtText,
    'reasoning is retained while the activity stays closed');
  assert.ok(await evaluate(`${activity}.hasAttribute('data-live') && !${thought} && !document.querySelector('.messages .response')`));
  await shot('reasoning-live-collapsed');
  await toggleThought();
  assert.equal(await evaluate(`${thought}.querySelector('.assistant-thought-viewport').clientHeight`), 240);
  const scrollbar = await evaluate(`(() => {
    const view = ${thought}.querySelector('.assistant-thought-viewport');
    const bar = getComputedStyle(view, '::-webkit-scrollbar');
    const thumb = getComputedStyle(view, '::-webkit-scrollbar-thumb');
    return { overflow: view.scrollHeight > view.clientHeight, gutter: view.offsetWidth - view.clientWidth - parseFloat(getComputedStyle(view).borderInlineStartWidth),
      width: bar.width, inset: thumb.borderTopWidth, clip: thumb.backgroundClip };
  })()`);
  assert.ok(scrollbar.overflow && [0, 10].includes(scrollbar.gutter) && scrollbar.width === '10px'
    && ['2px', '3px'].includes(scrollbar.inset) && scrollbar.clip === 'padding-box',
  'the packaged conversation uses the thin scrollbar: ' + JSON.stringify(scrollbar));
  await toggleThought();
  finishReply();
  await until(() => evaluate(`!${thought} && !${activity}?.hasAttribute('data-live')
    && document.querySelector('.response')?.textContent === ${JSON.stringify(replyText)}`), 'completed reply keeps its reasoning folded');
  await until(() => evaluate(`document.querySelector('.user-row > .user-bubble')?.textContent === 'Test live desktop reasoning'
    && document.querySelector('.response + .turn-actions')?.querySelectorAll('button').length === 2`),
    'the packaged app shows separated user controls and whole-turn copy actions');
  assert.ok(await evaluate(`(() => {
    const user = document.querySelector('.user-row > .user-bubble');
    const reply = document.querySelector('.response');
    const style = getComputedStyle(reply);
    return style.fontSize === '16px' && style.backgroundColor === 'rgba(0, 0, 0, 0)' && style.paddingInlineStart === '0px'
      && getComputedStyle(user).fontSize === '15px'
      && Math.abs(reply.getBoundingClientRect().right - user.getBoundingClientRect().right) < 1;
  })()`), 'the packaged app aligns the right-hand user bubble with the full-width reply');
  await toggleThought();
  assert.equal(await evaluate(`${thought}.querySelector('.assistant-thought-viewport').textContent`), thoughtText);
  await selectChat(secondChat.id);
  assert.equal(await currentPermission(), 'read-only');
  await selectChat(firstChat.id);
  assert.equal(await currentPermission(), 'full');
  await setPermission('只读', 'read-only');
  assert.equal((await host.runtime.dispatch('session.show', { id: firstChat.id })).permissionMode, 'read-only');
  console.log('Desktop verified workspace draft permission choices and switching a running chat without affecting another chat');

  const diagnosticChat = await host.runtime.dispatch('session.new', { name: 'Desktop diagnostics', workspace: firstChat.workspaceId });
  await host.runtime.dispatch('model.use', { session: diagnosticChat.id, modelId: 'desktop-reasoning' });
  await until(() => evaluate(`Boolean(document.querySelector('[data-session="${diagnosticChat.id}"] .tree-label'))`), 'desktop diagnostic fixture appears');
  await selectChat(diagnosticChat.id);
  await host.runtime.dispatch('message.send', { session: diagnosticChat.id, text: desktopDiagnosticInput });
  await until(() => evaluate(`Boolean(document.querySelector('.turn-actions .turn-diagnostic[data-level=error]'))`), 'desktop shows the inline diagnostic');
  const failedTurnId = (await host.runtime.dispatch('session.show', { id: diagnosticChat.id })).turns.at(-1).id;
  const retryButton = 'button[aria-label="继续生成"]';
  const inlineRetry = `.turn[data-turn="${failedTurnId}"] .turn-actions ${retryButton}.message-action`;
  const retry = `document.querySelector(${JSON.stringify(inlineRetry)})`;
  const diagnosticText = `${retry}?.nextElementSibling?.querySelector('.turn-diagnostic-text')?.textContent ?? ''`;
  assert.ok((await evaluate(diagnosticText)).includes(desktopDiagnosticMessage));
  await delay(15_250);
  assert.ok((await evaluate(diagnosticText)).includes(desktopDiagnosticMessage), 'the open turn retains the error after the live notice expires');
  await selectChat(firstChat.id);
  await selectChat(diagnosticChat.id);
  await until(() => evaluate(`Boolean(${retry}?.querySelector('.icon'))`), 'desktop renders retry within the failed turn');
  const reopenedDiagnostic = await evaluate(diagnosticText);
  assert.match(reopenedDiagnostic, /^本轮失败/u);
  assert.ok(!reopenedDiagnostic.includes(desktopDiagnosticMessage), 'the saved outcome omits the live provider error');
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(retryButton)}).length`), 1);
  assert.equal(await evaluate(`${retry}.textContent`), '');
  assert.equal(await evaluate(`${retry}.hasAttribute('data-hint')`), false);
  await hit('retry the original desktop turn', inlineRetry);
  await until(() => evaluate(`document.querySelector('.messages .response')?.textContent === 'Desktop generation recovered.'`),
    'desktop resumes the failed step');
  assert.deepEqual((await host.runtime.dispatch('session.show', { id: diagnosticChat.id })).turns.map(turn => turn.id), [failedTurnId]);
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(retryButton)})`), null);
  await selectChat(firstChat.id);
  console.log('Desktop verified temporary diagnostics and continuation in the original conversation turn');

  await host.runtime.dispatch('provider.set', { id: 'desktop-approval', protocol: 'openai-chat',
    url: 'http://127.0.0.1:' + modelServer.address().port + '/approval/v1' });
  await host.runtime.dispatch('provider.use', { id: 'desktop-approval' });
  await host.runtime.dispatch('model.use', { session: firstChat.id, modelId: 'desktop-approval' });
  await setPermission('授权', 'approval');
  assert.equal((await host.runtime.dispatch('session.show', { id: firstChat.id })).permissionMode, 'approval');
  assert.equal((await host.runtime.dispatch('session.show', { id: secondChat.id })).permissionMode, 'read-only');
  const approvalCard = '[data-approval-card]:not([hidden])';
  const approvalComposer = '.composer textarea';
  const approvalRange = approvalCard + ' .session-approval-range';
  async function verifyDesktopApproval(text, path, target, scope) {
    const request = await host.runtime.dispatch('message.send', { session: firstChat.id, text });
    await until(() => evaluate(`Boolean(${ui(approvalCard)}) && ${ui(approvalComposer)}.disabled`), 'approval card blocks the composer')
      .catch(async error => {
        const { receipt, turn } = await host.runtime.dispatch('message.receipt', { requestId: request.requestId });
        throw new Error('Desktop approval fixture did not reach the permission prompt: ' + JSON.stringify({
          receipt: receipt.state, status: turn?.status, error: turn?.error,
          tools: turn?.steps.flatMap(step => (step.tools ?? []).map(call => ({ name: call.name, state: call.state, result: call.result?.text }))),
        }), { cause: error });
      });
    assert.equal(existsSync(path), false);
    assert.equal(await evaluate(`${ui(approvalComposer)}.value`), desktopApprovalDraft);
    const pendingId = () => host.runtime.sessions.status(request.requestId).turn.steps
      .flatMap(step => step.tools ?? []).find(tool => tool.state === 'permission')?.authorization?.id;
    const original = pendingId();
    assert.ok(original);
    await selectChat(secondChat.id);
    await until(() => evaluate(`!${ui(approvalCard)} && ${ui(approvalComposer)}?.disabled === false`), 'the second conversation remains editable');
    assert.ok(await evaluate(`Boolean(document.querySelector('[data-session="${firstChat.id}"] .tree-approval'))`));
    assert.notEqual(await evaluate(`${ui(approvalComposer)}.value`), desktopApprovalDraft);
    await mouseClick('[data-session="' + firstChat.id + '"] .tree-approval');
    await until(() => evaluate(`Boolean(${ui(approvalCard)}) && ${ui(approvalComposer)}.disabled`), 'returning restores the outstanding approval');
    assert.equal(pendingId(), original);
    assert.equal(existsSync(path), false);
    assert.equal(await evaluate(`${ui(approvalComposer)}.value`), desktopApprovalDraft);
    assert.ok(await evaluate(`${ui(approvalCard)}.textContent.includes(${JSON.stringify(basename(path))})`), 'the card presents the requested file');
    assert.deepEqual(await evaluate(`[...${ui(approvalCard)}.querySelectorAll('input:checked')].map(input => input.value)`), ['file', 'session']);
    assert.equal(await evaluate(`${ui(approvalRange)}.getAttribute('aria-expanded')`), 'false');
    assert.ok(await evaluate(`(() => {
      const card = ${ui(approvalCard)}.getBoundingClientRect();
      const timeline = ${ui('.session .timeline')}.getBoundingClientRect();
      return card.top >= timeline.bottom && !${ui('.composer')}.getClientRects().length;
    })()`), 'the review replaces the composer without covering the conversation');
    assert.equal(await evaluate(`${ui(approvalCard)}.textContent.includes('Authorized by the desktop fixture.')`), false);
    assert.equal(await evaluate(`Boolean(${ui(approvalCard)}.querySelector('details'))`), false);
    await mouseClick(approvalRange);
    for (const value of [target, scope]) await mouseClick(approvalCard + ' input[value="' + value + '"]');
    await mouseClick(approvalRange);
    assert.equal(await evaluate(`${ui(approvalCard)}.querySelector('.session-approval-hint').hidden`), scope === 'session');
    if (target === 'directory') {
      assert.equal(await evaluate(`${ui(approvalCard)}.querySelector('.session-approval-hint .session-approval-target').textContent`), sharedApprovalFolder);
      assert.ok(await evaluate(`${ui(approvalRange)}.textContent.includes(${JSON.stringify(workspace.name)})`));
    }
    await shot('approval-card-' + scope);
    const allow = approvalCard + ' button[data-approval-allow]:not(:disabled)';
    if (scope === 'session') {
      const dock = `${ui('.session[data-approval-pending]')}.closest('.dock')`;
      const height = await evaluate(`(() => { const dock = ${dock}; const height = dock.style.height; dock.style.height = '156px'; return height })()`);
      try {
        await until(() => evaluate(`(() => {
          const card = ${ui(approvalCard)}.getBoundingClientRect();
          const session = ${ui('.session[data-approval-pending]')}.getBoundingClientRect();
          const frame = ${ui(approvalCard)}.parentElement.getBoundingClientRect();
          return session.height < 150 && frame.top >= session.top && frame.bottom <= session.bottom && card.width <= session.width;
        })()`), 'the approval review scrolls within a shallow session Dock');
        await evaluate(`${ui(allow)}.scrollIntoView({ block: 'nearest' })`);
        await shot('approval-card-shallow');
        await mouseClick(allow);
      } finally {
        await evaluate(`${ui('.session')}.closest('.dock').style.height = ${JSON.stringify(height)}`);
      }
    } else await mouseClick(allow);
    const { turn } = await host.runtime.dispatch('message.wait', { requestId: request.requestId }, AbortSignal.timeout(12000));
    assert.equal(turn.status, 'complete');
    const tool = turn.steps.flatMap(step => step.tools ?? [])[0];
    assert.equal(tool.result.ok, true);
    assert.equal(readFileSync(path, 'utf8'), 'Authorized by the desktop fixture.');
    await until(() => evaluate(`!${ui(approvalCard)} && !${ui(approvalComposer)}.disabled`), 'approval unlocks the composer');
    assert.equal(await evaluate(`Boolean(document.querySelector('[data-session="${firstChat.id}"] .tree-approval'))`), false);
    assert.equal(await evaluate(`${ui(approvalComposer)}.value`), desktopApprovalDraft);
  }
  await evaluate(`(() => {
    const input = ${ui(approvalComposer)};
    input.value = ${JSON.stringify(desktopApprovalDraft)};
    input.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await verifyDesktopApproval('Approve the shared desktop file.', sharedApprovalFile, 'directory', 'workspace');
  await verifyDesktopApproval('Approve the private desktop file.', privateApprovalFile, 'file', 'session');
  const approvalRules = host.runtime.snapshot().approvals;
  const sharedRule = approvalRules.find(rule => rule.scope === 'workspace' && rule.workspaceId === workspace.id);
  const privateRule = approvalRules.find(rule => rule.scope === 'session' && rule.sessionId === firstChat.id);
  assert.equal(sharedRule?.target.value, sharedApprovalFolder);
  assert.equal(privateRule?.target.value, privateApprovalFile);
  await host.runtime.dispatch('model.use', { session: secondChat.id, modelId: 'desktop-approval' });
  const peerRequest = await host.runtime.dispatch('message.send', { session: secondChat.id, text: keepPeerRunning });
  await until(() => {
    desktopPeerTurn = host.runtime.sessions.status(peerRequest.requestId).turn?.id;
    return desktopPeerTurn;
  }, 'the target chat has its own active turn');
  const declinedStop = await host.runtime.dispatch('message.send', { session: firstChat.id, text: stopDesktopPeer });
  await until(() => evaluate(`Boolean(${ui(approvalCard + ' .session-approval-stop')})`), 'peer stop requests an ordinary scoped decision in Approval mode');
  assert.ok(await evaluate(`${ui(approvalCard + ' h3')}.textContent.includes(${JSON.stringify(secondChat.name)})`));
  assert.ok(await evaluate(`${ui('.session .timeline')}.innerText.includes(${JSON.stringify(secondChat.name)})`));
  assert.ok(await evaluate(`${ui(approvalCard)}.textContent.includes(${JSON.stringify(workspace.name + ' · ' + secondChat.name)})`));
  await mouseClick(approvalRange);
  assert.deepEqual(await evaluate(`[...${ui(approvalCard)}.querySelectorAll('input')].map(input => input.value)`), ['session', 'workspace']);
  await mouseClick(approvalCard + ' button[data-approval-deny]');
  await host.runtime.dispatch('message.wait', { requestId: declinedStop.requestId }, AbortSignal.timeout(12_000));
  assert.equal(host.runtime.sessions.status(peerRequest.requestId).turn.status, 'running');
  await until(() => evaluate(`!${ui(approvalCard)} && !${ui(approvalComposer)}.disabled`), 'denying the peer stop restores editing');
  assert.equal(await evaluate(`${ui(approvalComposer)}.value`), desktopApprovalDraft);
  await setPermission('完全', 'full');
  const requestToStop = await host.runtime.dispatch('message.send', { session: firstChat.id, text: stopDesktopPeer });
  const stopped = await host.runtime.dispatch('message.wait', { requestId: requestToStop.requestId }, AbortSignal.timeout(12_000));
  assert.equal(stopped.turn.steps.flatMap(step => step.tools ?? [])[0].authorization, undefined);
  assert.equal(stopped.turn.steps.flatMap(step => step.tools ?? [])[0].result.value.stopped, true);
  assert.equal(host.runtime.sessions.status(peerRequest.requestId).turn.status, 'stopped');
  assert.deepEqual(host.runtime.snapshot().approvals, approvalRules);
  await setPermission('授权', 'approval');
  console.log('Desktop verified peer stop denial in Approval mode and direct stopping in Full mode');
  await rail('approvals');
  assert.equal(await dockWindow(1), 'approvals');
  const approvalWorkspace = '[data-window=approvals] .workspace-picker select';
  await until(() => evaluate(`Boolean(${ui(approvalWorkspace)})`), 'the authorization tree has an independent workspace picker');
  await valueOf(approvalWorkspace, workspace.id);
  const sharedRuleRow = '[data-approval-rule="' + sharedRule.id + '"]';
  const privateRuleRow = '[data-approval-rule="' + privateRule.id + '"]';
  const workspaceBranch = '[data-approval-branch="workspace"]';
  const chatBranch = '[data-approval-session="' + firstChat.id + '"]';
  await until(() => evaluate(`Boolean(${ui(workspaceBranch + ' ' + sharedRuleRow)}) && Boolean(${ui(chatBranch + ' ' + privateRuleRow)})`),
    'the authorization tree separates shared rules from chat rules');
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(sharedRuleRow)}).length`), 1, 'the shared rule is shown exactly once');
  await shot('approval-tree');
  await valueOf(approvalWorkspace, host.runtime.snapshot().defaultWorkspaceId);
  await until(() => evaluate(`!${ui(sharedRuleRow)} && !${ui(privateRuleRow)}`), 'the other workspace has its own authorization tree');
  assert.equal(await evaluate(`${ui('[data-window=session] .window-title')}.textContent`), firstChat.name);
  await valueOf(approvalWorkspace, workspace.id);
  const revokeApproval = sharedRuleRow + ' button[data-approval-revoke]';
  await until(() => evaluate(`Boolean(${ui(revokeApproval)})`), 'the shared authorization has a revoke control');
  await mouseClick(revokeApproval);
  await until(() => !host.runtime.snapshot().approvals.some(rule => rule.id === sharedRule.id), 'revocation persists in the runtime');
  await until(() => evaluate(`!${ui(sharedRuleRow)} && Boolean(${ui(privateRuleRow)})`), 'revocation removes the shared rule without disturbing the private rule');
  console.log('Desktop verified inline approval, draft restoration, both scopes, shared tree, and revocation');
  const installedSkill = join(host.runtime.store.paths.skills, 'desktop-skill-fixture');
  const skillFile = join(installedSkill, 'SKILL.md');
  const referenceFile = join(installedSkill, 'references', 'guide.md');
  const workspaceSkill = join(project, '.mokrew', 'skills', 'desktop-workspace-skill');
  mkdirSync(join(installedSkill, 'references'), { recursive: true });
  mkdirSync(workspaceSkill, { recursive: true });
  writeFileSync(skillFile, '---\nname: Desktop global skill\ndescription: >-\n  A directory-based skill\n  with a reference.\n---\n\n[Guide](references/guide.md)\n');
  writeFileSync(referenceFile, '# Desktop skill reference\n');
  writeFileSync(join(workspaceSkill, 'SKILL.md'), '---\nname: Workspace-only skill\ndescription: Local scope\n---\n');
  await rail('skills');
  assert.equal(await dockWindow(1), 'skills');
  const skillRow = '[data-window=skills] [data-skill=desktop-skill-fixture]';
  await until(() => evaluate(`Boolean(${ui(skillRow)})`), 'the left skill Dock shows the global package');
  assert.equal(await evaluate(`${ui(skillRow + ' .skill-entry-description')}.textContent`), 'A directory-based skill with a reference.');
  assert.equal(await evaluate('Boolean(document.querySelector("[data-window=skills] .workspace-picker, [data-skill=desktop-workspace-skill]"))'), false);
  await mouseClick(skillRow + ' .skill-entry-open');
  await until(async () => (await editorValue())?.includes('[Guide](references/guide.md)'), 'SKILL.md opens in the normal editor');
  await evaluate('monaco.editor.getModels()[0].setValue(monaco.editor.getModels()[0].getValue() + "\\nEdited in the skill editor.\\n")');
  await mouseClick('[data-window=editor] .editor-toolbar button[aria-label="保存"]');
  await until(() => readFileSync(skillFile, 'utf8').includes('Edited in the skill editor.'), 'the normal editor saves to the global skill package');
  await mouseClick(skillRow + ' .skill-entry-disclosure');
  const references = '[data-window=skills] [data-skill-file=references] .skill-file-row';
  await until(() => evaluate(`Boolean(${ui(references)})`), 'the skill expands to its package directories');
  await mouseClick(references);
  const guide = '[data-window=skills] [data-skill-file="references/guide.md"] .skill-file-row';
  await until(() => evaluate(`Boolean(${ui(guide)})`), 'the reference directory lists its file');
  await mouseClick(guide);
  await until(async () => (await editorValue())?.includes('Desktop skill reference'), 'a supporting file opens in the normal editor');
  assert.equal(await dockWindow(1), 'skills');
  await shot('global-skills');
  await rail('skills');
  assert.equal(await dockWindow(1), undefined);
  console.log('Desktop verified the global skill Dock, directory expansion, and opening and saving package files in the editor');
  const exit = once(child, 'exit');
  child.kill();
  await Promise.race([exit, delay(3000)]);
  assert.equal((await host.runtime.dispatch('session.list'))[0].name, 'Desktop fixture session');
  if (bundled) {
    const data = join(directory, 'standalone');
    const id = 'ext.environment-fixture';
    const extension = join(data, 'data', 'extensions', 'enabled', id);
    mkdirSync(extension, { recursive: true });
    const entry = './fixture.mjs';
    writeFileSync(join(extension, 'package.json'), JSON.stringify({ name: id, version: '1.0.0', type: 'module', exports: entry }));
    writeFileSync(join(extension, 'growth.json'), JSON.stringify({
      id, version: '1.0.0', entry, isolation: 'process', environment: [], needs: [], dependencies: [],
      optionalDependencies: [], actions: ['probe'], provides: [
        { id: id + '.program', version: 1, interaction: 'call', operations: ['probe'] },
      ],
    }));
    writeFileSync(join(extension, 'fixture.mjs'),
      'export function start() { return { probe() { return { node: process.versions.node, isolated: !process.permission.has("net") } } } }');
    const source = [
      'const { RunningTree } = await import(' + JSON.stringify(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/startup.js')).href) + ');',
      'const runtime = new RunningTree(' + JSON.stringify(data) + ');',
      'try {',
      'const plugins = runtime.snapshot().extensions;',
      'if (!plugins.entries.some(plugin => plugin.id === ' + JSON.stringify(id) + ')) throw Error(plugins.errors.join("\\n"));',
      'const worker = await runtime.dispatch("growth.invoke", { growth: ' + JSON.stringify(id) + ', action: "probe" });',
      'const environment = (await runtime.dispatch("environment.list")).groups.find(group => group.kind === "node");',
      'console.log(JSON.stringify({ desktop: process.versions.electron, worker, environment }));',
      '} finally { await runtime.close() }',
    ].join('\n');
    const finderNode = '/opt/homebrew/bin/node';
    const path = process.execPath.startsWith('/opt/homebrew/') && existsSync(finderNode) ? '/usr/bin:/bin' : process.env.PATH;
    const result = await promisify(execFile)(program, ['--input-type=module', '-e', source], {
      env: { ...environment, PATH: path, ELECTRON_RUN_AS_NODE: '1' }, timeout: 25_000,
    });
    const check = JSON.parse(result.stdout);
    assert.ok(check.desktop);
    assert.ok(Number(check.worker.node.split('.')[0]) >= 26);
    assert.equal(check.worker.isolated, true);
    assert.ok(check.environment.programs.some(item => item.version === check.worker.node && item.isolated && item.active === 1));
    console.log('Packaged Electron launched a real isolated Growth with the detected environment Node');
  }
  console.log('Desktop verified the path picker, draft attachments, and isolated editors and terminals across chats and workspace homes');
  console.log('Desktop verified all_features.md relative images and local video playback');
  console.log('Desktop verified live reasoning, fold state and completed response in the app');
  }
} catch (error) {
  if (logs) console.error(logs);
  throw error;
} finally {
  if (modelServer) { modelServer.close(); modelServer.closeAllConnections() }
  socket?.close();
  if (launchedPid) {
    try { process.kill(launchedPid,'SIGTERM') } catch { /* The exact isolated app already exited. */ }
  }
  if (child && child.exitCode === null && child.signalCode === null) {
    const stopped = once(child, 'exit');
    child.kill('SIGKILL');
    await stopped;
  }
  await host.close();
  // Chromium helpers can finish writing their profile after the isolated
  // DOCX window exits. Keep cleanup strict after a bounded retry.
  rmSync(directory, { recursive: true, force: true,
    ...(process.env.MOKREW_DOCX_SCENARIO_ONLY === '1' ? {maxRetries:5,retryDelay:100} : {}) });
}

async function until(check, description, timeout = 10_000) {
  const time = Date.now() + timeout;
  while (Date.now() < time) {
    if (child?.exitCode !== null || child?.signalCode !== null) throw new Error('Desktop stopped before ' + description);
    try {
      const value = await check();
      if (value) return value;
    } catch { /* The debugging endpoint may still be starting. */ }
    await delay(80);
  }
  throw new Error(description + ' was not observed');
}
