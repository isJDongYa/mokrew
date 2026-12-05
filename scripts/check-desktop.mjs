import assert from 'node:assert/strict';
import { execFile, spawn } from 'node:child_process';
import { once } from 'node:events';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { promisify } from 'node:util';
import { unzipSync, zipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const app = resolve(process.argv[2] ?? '.');
const bundled = process.platform === 'darwin' && app.endsWith('.app');
const tree = bundled ? join(app, 'Contents/Resources/app')
  : process.env.MOKREW_DOCUMENT_TREE ? resolve(process.env.MOKREW_DOCUMENT_TREE)
    : fileURLToPath(new URL('../dist/tree', import.meta.url));
const program = process.env.MOKREW_ELECTRON ?? (bundled ? join(app, 'Contents/MacOS/mokrew') : resolve('node_modules/electron/dist',
  process.platform === 'darwin' ? 'Electron.app/Contents/MacOS/Electron' : process.platform === 'win32' ? 'electron.exe' : 'electron'));
assert.ok(existsSync(program), 'Electron executable unavailable');
const { Host } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/transport.js')).href);
const directory = mkdtempSync(join(tmpdir(), 'mokrew-desktop-'));
const profile = join(directory, 'profile');
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(directory, 'mokrew');
const host = await Host.open(join(directory, 'state'));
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
  const mediaFixture = process.env.MOKREW_TEST_FIXTURES ? resolve(process.env.MOKREW_TEST_FIXTURES)
    : fileURLToPath(new URL('../../../test_echo_code/test1/', import.meta.url));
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
  const wrappedRowName = 'word-table-wrapped-row.docx';
  const wrappedReference = 'Reading 01: Upstream valve position verified.';
  const wrappedText = wrappedReference + ' Review the hydraulic reading with the receiving operator.'.repeat(26);
  const makeWrappedRowSample = () => {
    const sample = unzipSync(readFileSync(join(project, 'docx-21-valve-handover-table-layout.docx')));
    const xml = Buffer.from(sample['word/document.xml']).toString();
    const anchor = '<w:t>' + wrappedReference + '</w:t>';
    assert.ok(xml.includes(anchor));
    sample['word/document.xml'] = Buffer.from(xml.replace(anchor, '<w:t>' + wrappedText + '</w:t>'));
    writeFileSync(join(project, wrappedRowName), zipSync(sample));
  };
  for (const [format, name] of documents) copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', format, name), join(project, name));
  const checklist = process.env.MOKREW_DOCUMENT_CHECKLIST === '1';
  const pdfLegacyScope = process.env.MOKREW_PDF_LEGACY_CHECKLIST;
  const pdfLegacyChecklist = !checklist && ['1', 'reader', 'review', 'ocr'].includes(pdfLegacyScope);
  const pdfLegacyLayerFixture = process.env.MOKREW_PDF_LEGACY_LAYER_FIXTURE;
  const checkpoint35 = process.env.MOKREW_DOCUMENT_CHECKLIST === '35';
  const docxSource = process.env.MOKREW_DOCUMENT_CHECKLIST === '36';
  const docxScenarios = [];
  const docxBatch = process.env.MOKREW_DOCUMENT_CHECKLIST;
  if (['37', '38', '39', '40', '41', '42', '43', '44', '45', '46'].includes(docxBatch)) {
    const modules = docxBatch === '37' ? {
      editing: ['./check-docx-editing-desktop.mjs', 'editingFixtures', 'checkDocxEditing'],
      fields: ['./check-docx-fields-desktop.mjs', 'fieldsFixtures', 'checkDocxFields'],
      package: ['./check-docx-package-desktop.mjs', 'packageFixtures', 'checkDocxPackage'],
      reader: ['./check-docx-reader-desktop.mjs', 'readerFixtures', 'checkDocxReader'],
    } : docxBatch === '38' ? {
      chart: ['./check-docx-chart-desktop.mjs', 'chartFixtures', 'checkDocxChart'],
      input: ['./check-docx-input-desktop.mjs', 'inputFixtures', 'checkDocxInput'],
      bibliography: ['./check-docx-bibliography-desktop.mjs', 'bibliographyFixtures', 'checkDocxBibliography'],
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
      linkedFields: ['./check-docx-linked-fields-desktop.mjs', 'linkedFieldFixtures', 'checkDocxLinkedFields'],
      database: ['./check-docx-database-desktop.mjs', 'databaseFixtures', 'checkDocxDatabase'],
      controls: ['./check-docx-control-design-desktop.mjs', 'controlDesignFixtures', 'checkDocxControlDesign'],
      geometry: ['./check-docx-group-geometry-desktop.mjs', 'wordGroupGeometryFixtures', 'checkDocxGroupGeometry'],
      watermark: ['./check-docx-watermark-desktop.mjs', 'watermarkFixtures', 'checkDocxWatermark'],
      recipient: ['./check-docx-recipient-rules-desktop.mjs', 'recipientRuleFixtures', 'checkDocxRecipientRules'],
    } : docxBatch === '42' ? {
      blank: ['./check-docx-blank-desktop.mjs', 'blankDocxFixtures', 'checkDocxBlank'],
      versions: ['./check-docx-versions-desktop.mjs', 'wordVersionFixtures', 'checkDocxVersions'],
      reviewCount: ['./check-docx-review-count-desktop.mjs', 'reviewCountFixtures', 'checkDocxReviewCount'],
      selection: ['./check-docx-selection-desktop.mjs', 'selectionFixtures', 'checkDocxSelection'],
      draftRecovery: ['./check-docx-draft-recovery-desktop.mjs', 'draftRecoveryFixtures', 'checkDocxDraftRecovery'],
      compatibility: ['./check-docx-legacy-layout-desktop.mjs', 'wordLegacyLayoutFixtures', 'checkDocxLegacyLayout'],
      vmlanchors: ['./check-docx-vml-anchors-desktop.mjs', 'wordVmlAnchorFixtures', 'checkDocxVmlAnchors'],
      pagination: ['./check-docx-field-pagination-desktop.mjs', 'fieldPaginationFixtures', 'checkDocxFieldPagination'],
      sharedCommand: ['./check-docx-shared-command-desktop.mjs', 'sharedCommandFixtures', 'checkDocxSharedCommand'],
      cover: ['./check-docx-cover-page-desktop.mjs', 'coverPageFixtures', 'checkDocxCoverPage'],
      protectedCommands: ['./check-docx-protected-commands-desktop.mjs', 'protectedCommandFixtures', 'checkDocxProtectedCommands'],
      inspection: ['./check-docx-inspection-desktop.mjs', 'wordInspectionFixtures', 'checkDocxInspection'],
      assistance: ['./check-docx-review-assistance-desktop.mjs', 'reviewAssistanceFixtures', 'checkDocxReviewAssistance'],
    } : docxBatch === '43' ? {
      attachments: ['./check-docx-attachments-desktop.mjs', 'attachmentFixtures', 'checkDocxAttachments'],
      reviewers: ['./check-docx-reviewers-desktop.mjs', 'reviewerFixtures', 'checkDocxReviewers'],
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
      sourceAttributes: ['./check-docx-source-attributes-desktop.mjs', 'wordSourceAttributeFixtures', 'checkDocxSourceAttributes'],
      ...(process.env.MOKREW_VOICEOVER_SIGNAL_DIR ? { voiceOver: ['./check-docx-voiceover-desktop.mjs', 'wordVoiceOverFixtures', 'checkDocxVoiceOver'] } : {}),
    };
    const scenario = process.env.MOKREW_DOCX_SCENARIO;
    assert.ok(!scenario || Object.hasOwn(modules, scenario), 'Unknown DOCX desktop scenario');
    for (const [path, fixtureExport, checkExport] of scenario ? [modules[scenario]] : Object.values(modules)) {
      const module = await import(path);
      for (const name of module[fixtureExport]) {
        copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'docx', name), join(project, name));
      }
      docxScenarios.push(module[checkExport]);
    }
  }
  const docxSourceNames = ['docx-36-north-weir-package-ledger.docx', 'docx-37-canal-service-notice-strict.docx',
    'docx-38-intake-typography-log.docx', 'docx-39-west-reach-calibration-release.docx'];
  const docxInfrastructureName = 'sample1-infrastructure-e2e.docx';
  const docxBoundControlsName = 'sample1-content-controls-e2e.docx';
  if (docxSource) {
    for (const name of docxSourceNames) copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'docx', name), join(project, name));
    for (const name of [docxInfrastructureName, docxBoundControlsName]) copyFileSync(join(mediaFixture, '__echoink_docx_e2e__', name), join(project, name));
  }
  const savedChecklistSamples = process.env.MOKREW_CHECKLIST_SAVED;
  const xlsxScenarios = [];
  if (process.env.MOKREW_XLSX_SCENARIO) {
    const modules = {
      styles: ['./check-xlsx-styles-desktop.mjs', 'xlsxStyleFixtures', 'checkXlsxStyles'],
      formulas: ['./check-xlsx-scalar-functions-desktop.mjs', 'xlsxFormulaFixtures', 'checkXlsxFormulas'],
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
      workbench: ['./check-xlsx-workbench-desktop.mjs', 'xlsxWorkbenchFixtures', 'checkXlsxWorkbench'],
      editing: ['./check-xlsx-editing-desktop.mjs', 'xlsxEditingFixtures', 'checkXlsxEditing'],
      presets: ['./check-xlsx-preset-styles-desktop.mjs', 'xlsxPresetStyleFixtures', 'checkXlsxPresetStyles'],
      metadataFormulas: ['./check-xlsx-metadata-formulas-desktop.mjs', 'metadataFormulaFixtures', 'checkXlsxMetadataFormulas'],
      revisionHistory: ['./check-xlsx-revision-history-desktop.mjs', 'xlsxRevisionHistoryFixtures', 'checkXlsxRevisionHistory'],
      protection: ['./check-xlsx-protection-desktop.mjs', 'xlsxProtectionFixtures', 'checkXlsxProtection'],
      pairedViews: ['./check-xlsx-paired-desktop.mjs', 'xlsxPairedFixtures', 'checkXlsxPaired'],
      selectionInput: ['./check-xlsx-selection-input-desktop.mjs', 'xlsxSelectionInputFixtures', 'checkXlsxSelectionInput'],
      selectionClipboard: ['./check-xlsx-selection-clipboard-desktop.mjs', 'xlsxSelectionClipboardFixtures', 'checkXlsxSelectionClipboard'],
      fillSeries: ['./check-xlsx-fill-series-desktop.mjs', 'xlsxFillSeriesFixtures', 'checkXlsxFillSeries'],
      sheetReview: ['./check-xlsx-review-desktop.mjs', 'xlsxReviewFixtures', 'checkXlsxReview'],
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
      historyCleanup: ['./check-xlsx-history-cleanup-desktop.mjs', 'xlsxHistoryCleanupFixtures', 'checkXlsxHistoryCleanup'],
      foreignClipboard: ['./check-xlsx-foreign-clipboard-desktop.mjs', 'xlsxForeignClipboardFixtures', 'checkXlsxForeignClipboard'],
      authoredExtensions: ['./check-xlsx-authored-extensions-desktop.mjs', 'xlsxAuthoredExtensionFixtures', 'checkXlsxAuthoredExtensions'],
      pivotLinked: ['./check-xlsx-pivot-linked-desktop.mjs', 'pivotLinkedFixtures', 'checkXlsxPivotLinked'],
      cutRange: ['./check-xlsx-cut-range-desktop.mjs', 'xlsxCutRangeFixtures', 'checkXlsxCutRange'],
      dynamicArrays: ['./check-xlsx-dynamic-arrays-desktop.mjs', 'xlsxDynamicArraysFixtures', 'checkXlsxDynamicArrays'],
      spillInterop: ['./check-xlsx-spill-interop-desktop.mjs', 'xlsxSpillInteropFixtures', 'checkXlsxSpillInterop'],
      externalData: ['./check-xlsx-external-data-desktop.mjs', 'xlsxExternalDataFixtures', 'checkXlsxExternalData'],
      pivotRendering: ['./check-xlsx-pivot-rendering-desktop.mjs', 'pivotRenderingFixtures', 'checkXlsxPivotRendering'],
      findReplace: ['./check-xlsx-find-replace-desktop.mjs', 'xlsxFindReplaceFixtures', 'checkXlsxFindReplace'],
      analysisSources: ['./check-xlsx-analysis-source-desktop.mjs', 'xlsxAnalysisSourceFixtures', 'checkXlsxAnalysisSource'],
      smartFill: ['./check-xlsx-smart-fill-desktop.mjs', 'xlsxSmartFillFixtures', 'checkXlsxSmartFill'],
      chartAuthoring: ['./check-xlsx-chart-authoring-desktop.mjs', 'chartAuthoringFixtures', 'checkXlsxChartAuthoring'],
      lexicalArrays: ['./check-xlsx-lexical-arrays-desktop.mjs', 'xlsxLexicalArraysFixtures', 'checkXlsxLexicalArrays'],
      csvImport: ['./check-xlsx-csv-import-desktop.mjs', 'xlsxCsvImportFixtures', 'checkXlsxCsvImport'],
      pasteAll: ['./check-xlsx-paste-all-desktop.mjs', 'xlsxPasteAllFixtures', 'checkXlsxPasteAll'],
      chartViewport: ['./check-xlsx-chart-viewport-desktop.mjs', 'xlsxChartViewportFixtures', 'checkXlsxChartViewport'],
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
      rangeRules: ['./check-xlsx-range-rules-desktop.mjs', 'xlsxRangeRuleFixtures', 'checkXlsxRangeRules'],
      futureFunctions: ['./check-xlsx-future-functions-desktop.mjs', 'xlsxFutureFunctionFixtures', 'checkXlsxFutureFunctions'],
      definedNames: ['./check-xlsx-names-desktop.mjs', 'xlsxNameFixtures', 'checkXlsxNames'],
      offlineFormulas: ['./check-xlsx-offline-formulas-desktop.mjs', 'xlsxOfflineFormulaFixtures', 'checkXlsxOfflineFormulas'],
      drawingSources: ['./check-xlsx-drawing-sources-desktop.mjs', 'drawingSourceFixtures', 'checkXlsxDrawingSources'],
      sheetAnalysis: ['./check-xlsx-sheet-analysis-desktop.mjs', 'xlsxSheetAnalysisFixtures', 'checkXlsxSheetAnalysis'],
      editorIsolation: ['./check-xlsx-editor-isolation-desktop.mjs', 'xlsxEditorIsolationFixtures', 'checkXlsxEditorIsolation'],
      cellDiagnostics: ['./check-xlsx-cell-diagnostics-desktop.mjs', 'xlsxCellDiagnosticFixtures', 'checkXlsxCellDiagnostic'],
      sortFilter: ['./check-xlsx-sort-and-filters-desktop.mjs', 'xlsxSortFilterFixtures', 'checkXlsxSortFilter'],
      compatibilityLexicals: ['./check-xlsx-compatibility-lexicals-desktop.mjs', 'xlsxCompatibilityLexicalFixtures', 'checkXlsxCompatibilityLexicals'],
      chartFormat: ['./check-xlsx-chart-format-desktop.mjs', 'chartFormatFixtures', 'checkXlsxChartFormat'],
      linkedWorkbooks: ['./check-xlsx-linked-workbooks-desktop.mjs', 'xlsxLinkedWorkbookFixtures', 'checkXlsxLinkedWorkbooks'],
      sheetOps: ['./check-xlsx-sheet-ops-desktop.mjs', 'xlsxSheetOpsFixtures', 'checkXlsxSheetOps'],
      structuredTables: ['./check-xlsx-structured-table-desktop.mjs', 'xlsxStructuredTableFixtures', 'checkXlsxStructuredTable'],
      specializedCharts: ['./check-xlsx-specialized-charts-desktop.mjs', 'specializedChartFixtures', 'checkXlsxSpecializedCharts'],
      xmlMaps: ['./check-xlsx-xml-maps-desktop.mjs', 'xlsxXmlMapFixtures', 'checkXlsxXmlMaps'],
      formulaWorkbench: ['./check-xlsx-formula-workbench-desktop.mjs', 'xlsxFormulaWorkbenchFixtures', 'checkXlsxFormulaWorkbench'],
    };
    for (const scenario of new Set(process.env.MOKREW_XLSX_SCENARIO.split(','))) {
      assert.ok(Object.hasOwn(modules, scenario), 'Unknown XLSX desktop scenario: ' + scenario);
      const [path, fixtureExport, checkExport] = modules[scenario];
      const module = await import(path);
      for (const name of module[fixtureExport]) {
        copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'xlsx', name), join(project, name));
      }
      xlsxScenarios.push(module[checkExport]);
    }
  }
  const pptxScenarios = [];
  if (process.env.MOKREW_PPTX_SCENARIO) {
    const modules = {
      package: ['./check-pptx-package-desktop.mjs', 'pptxPackageFixtures', 'checkPptxPackageDesktop'],
      masters: ['./check-pptx-masters-desktop.mjs', 'pptxMastersFixtures', 'checkPptxMastersDesktop'],
      objects: ['./check-pptx-objects-desktop.mjs', 'pptxObjectsFixtures', 'checkPptxObjectsDesktop'],
      transitions: ['./check-pptx-transitions-desktop.mjs', 'pptxTransitionFixtures', 'checkPptxTransitionsDesktop'],
      transitionSound: ['./check-pptx-transition-sound-desktop.mjs', 'pptxTransitionSoundFixtures', 'checkPptxTransitionSoundDesktop'],
      timing: ['./check-pptx-timing-desktop.mjs', 'pptxTimingFixtures', 'checkPptxTimingDesktop'],
      auxiliaryMasters: ['./check-pptx-auxiliary-masters-desktop.mjs', 'pptxAuxiliaryMastersFixtures', 'checkPptxAuxiliaryMastersDesktop'],
      packageEditing: ['./check-pptx-package-editing-desktop.mjs', 'pptxPackageEditingFixtures', 'checkPptxPackageEditingDesktop'],
      textFlow: ['./check-pptx-text-flow-desktop.mjs', 'pptxTextFlowFixtures', 'checkPptxTextFlowDesktop'],
      media: ['./check-pptx-media-desktop.mjs', 'pptxMediaFixtures', 'checkPptxMediaDesktop'],
      metadata: ['./check-pptx-metadata-desktop.mjs', 'pptxMetadataFixtures', 'checkPptxMetadataDesktop'],
      print: ['./check-pptx-print-desktop.mjs', 'pptxPrintFixtures', 'checkPptxPrintDesktop'],
      themes: ['./check-pptx-themes-desktop.mjs', 'pptxThemeFixtures', 'checkPptxThemesDesktop'],
      comments: ['./check-pptx-comments-desktop.mjs', 'pptxCommentsFixtures', 'checkPptxCommentsDesktop'],
      catalog: ['./check-pptx-catalog-desktop.mjs', 'pptxCatalogFixtures', 'checkPptxCatalogDesktop'],
      embeddedFonts: ['./check-pptx-embedded-fonts-desktop.mjs', 'pptxEmbeddedFontFixtures', 'checkPptxEmbeddedFontsDesktop'],
      fontMtx: ['./check-pptx-font-mtx-desktop.mjs', 'pptxFontMtxFixtures', 'checkPptxFontMtxDesktop'],
      officeMath: ['./check-pptx-office-math-desktop.mjs', 'pptxOfficeMathFixtures', 'checkPptxOfficeMathDesktop'],
      backgrounds: ['./check-pptx-backgrounds-desktop.mjs', 'pptxBackgroundFixtures', 'checkPptxBackgroundsDesktop'],
      paper: ['./check-pptx-paper-fields-desktop.mjs', 'pptxPaperFixtures', 'checkPptxPaperFieldsDesktop'],
      lifecycle: ['./check-pptx-lifecycle-desktop.mjs', 'pptxLifecycleFixtures', 'checkPptxLifecycleDesktop'],
      oleFallback: ['./check-pptx-ole-fallback-desktop.mjs', 'pptxOleFallbackFixtures', 'checkPptxOleFallbackDesktop'],
      oleAttachments: ['./check-pptx-attachments-desktop.mjs', 'pptxAttachmentsFixtures', 'checkPptxAttachmentsDesktop'],
      diagrams: ['./check-pptx-diagrams-desktop.mjs', 'pptxDiagramFixtures', 'checkPptxDiagramsDesktop'],
      animationEdit: ['./check-pptx-animation-edit-desktop.mjs', 'pptxAnimationEditFixtures', 'checkPptxAnimationEditDesktop'],
      legacyVml: ['./check-pptx-vml-desktop.mjs', 'pptxVmlFixtures', 'checkPptxVmlDesktop'],
      editorControls: ['./check-pptx-editor-controls-desktop.mjs', 'pptxEditorControlFixtures', 'checkPptxEditorControlsDesktop'],
      newAndView: ['./check-pptx-new-and-view-desktop.mjs', 'pptxNewViewFixtures', 'checkPptxNewAndViewDesktop'],
      shapeAdjustments: ['./check-pptx-shape-adjustments-desktop.mjs', 'pptxShapeAdjustmentsFixtures', 'checkPptxShapeAdjustmentsDesktop'],
      mediaFallback: ['./check-pptx-media-fallback-desktop.mjs', 'pptxMediaFallbackFixtures', 'checkPptxMediaFallbackDesktop'],
      presenter: ['./check-pptx-presenter-desktop.mjs', 'pptxPresenterFixtures', 'checkPptxPresenterDesktop'],
      diagramStructure: ['./check-pptx-diagram-structure-desktop.mjs', 'pptxDiagramStructureFixtures', 'checkPptxDiagramStructureDesktop'],
      shapePathPoints: ['./check-pptx-path-points-desktop.mjs', 'pptxPathPointsFixtures', 'checkPptxPathPointsDesktop'],
      shapeMerge: ['./check-pptx-shape-merge-desktop.mjs', 'pptxShapeMergeFixtures', 'checkPptxShapeMergeDesktop'],
      diagramSplit: ['./check-pptx-diagram-split-desktop.mjs', 'pptxDiagramSplitFixtures', 'checkPptxDiagramSplitDesktop'],
      diagramStyle: ['./check-pptx-diagram-style-desktop.mjs', 'pptxDiagramStyleFixtures', 'checkPptxDiagramStyleDesktop'],
      companionSorter: ['./check-pptx-companion-sorter-desktop.mjs', 'pptxCompanionSorterFixtures', 'checkPptxCompanionSorterDesktop'],
      slideRelationships: ['./check-pptx-slide-relationships-desktop.mjs', 'pptxSlideRelationshipFixtures', 'checkPptxSlideRelationshipsDesktop'],
      imageOnly: ['./check-pptx-image-only-desktop.mjs', 'pptxImageOnlyFixtures', 'checkPptxImageOnlyDesktop'],
      largeGeometry: ['./check-pptx-large-geometry-desktop.mjs', 'pptxLargeGeometryFixtures', 'checkPptxLargeGeometryDesktop'],
      ink: ['./check-pptx-ink-desktop.mjs', 'pptxInkFixtures', 'checkPptxInkDesktop'],
      diagramCreate: ['./check-pptx-diagram-create-desktop.mjs', 'pptxDiagramCreateFixtures', 'checkPptxDiagramCreateDesktop'],
      capture: ['./check-pptx-capture-desktop.mjs', 'pptxCaptureFixtures', 'checkPptxCaptureDesktop'],
      connectorAnchors: ['./check-pptx-connector-anchors-desktop.mjs', 'pptxConnectorAnchorsFixtures', 'checkPptxConnectorAnchorsDesktop'],
      transitionalCompatibility: ['./check-pptx-transitional-compatibility-desktop.mjs', 'pptxTransitionalCompatibilityFixtures', 'checkPptxTransitionalCompatibilityDesktop'],
      wordArt: ['./check-pptx-wordart-desktop.mjs', 'pptxWordArtFixtures', 'checkPptxWordArtDesktop'],
      shapeAppearance: ['./check-pptx-shape-appearance-desktop.mjs', 'pptxShapeAppearanceFixtures', 'checkPptxShapeAppearanceDesktop'],
      scene3d: ['./check-pptx-scene3d-desktop.mjs', 'pptxScene3dFixtures', 'checkPptxScene3dDesktop'],
      visualReference: ['./check-pptx-visual-reference-desktop.mjs', 'pptxVisualReferenceFixtures', 'checkPptxVisualReferenceDesktop'],
      reviewActions: ['./check-pptx-review-actions-desktop.mjs', 'pptxReviewActionsFixtures', 'checkPptxReviewActionsDesktop'],
      characterPaint: ['./check-pptx-text-paint-desktop.mjs', 'pptxTextPaintFixtures', 'checkPptxTextPaintDesktop'],
      chartCompatibility: ['./check-pptx-chart-compatibility-desktop.mjs', 'pptxChartCompatibilityFixtures', 'checkPptxChartCompatibilityDesktop'],
      narrationVideo: ['./check-pptx-narration-video-desktop.mjs', 'pptxNarrationVideoFixtures', 'checkPptxNarrationVideoDesktop'],
      qrExport: ['./check-pptx-qr-export-desktop.mjs', 'pptxQrExportFixtures', 'checkPptxQrExportDesktop'],
      pictureProcessing: ['./check-pptx-picture-processing-desktop.mjs', 'pptxPictureProcessingFixtures', 'checkPptxPictureProcessingDesktop'],
      characterEffects: ['./check-pptx-text-effects-desktop.mjs', 'pptxTextEffectsFixtures', 'checkPptxTextEffectsDesktop'],
      annexH: ['./check-pptx-annex-h-desktop.mjs', 'pptxAnnexHFixtures', 'checkPptxAnnexHDesktop'],
      voiceOver: ['./check-pptx-voiceover-desktop.mjs', 'pptxVoiceOverFixtures', 'checkPptxVoiceOverDesktop'],
      renderRecovery: ['./check-pptx-render-recovery-desktop.mjs', 'pptxRenderRecoveryFixtures', 'checkPptxRenderRecoveryDesktop'],
      nativeModel3d: ['./check-pptx-native-model3d-desktop.mjs', 'pptxNativeModel3dFixtures', 'checkPptxNativeModel3dDesktop'],
      dependencyBundle: ['./check-pptx-dependency-bundle-desktop.mjs', 'pptxDependencyBundleFixtures', 'checkPptxDependencyBundleDesktop'],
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
    }
  }
  const pdfScenarios = [];
  if (process.env.MOKREW_PDF_SCENARIO) {
    const modules = {
      pdfAst: ['./check-pdf-ast-desktop.mjs', 'pdfAstFixtures', 'checkPdfAstDesktop'],
      pdfDirectEdit: ['./check-pdf-direct-edit-desktop.mjs', 'pdfDirectEditFixtures', 'checkPdfDirectEditDesktop'],
      viewport: ['./check-pdf-viewport-desktop.mjs', 'pdfViewportFixtures', 'checkPdfViewportDesktop'],
      stationery: ['./check-pdf-stationery-desktop.mjs', 'pdfStationeryFixtures', 'checkPdfStationeryDesktop'],
      pageSurfaces: ['./check-pdf-page-surfaces-desktop.mjs', 'pdfPageSurfaceFixtures', 'checkPdfPageSurfacesDesktop'],
      nativeControls: ['./check-pdf-native-controls-desktop.mjs', 'pdfNativeControlFixtures', 'checkPdfNativeControlsDesktop'],
      pictureEdit: ['./check-pdf-picture-edit-desktop.mjs', 'pdfPictureEditFixtures', 'checkPdfPictureEditDesktop'],
      pdfWorkbench: ['./check-pdf-workbench-desktop.mjs', 'pdfWorkbenchFixtures', 'checkPdfWorkbenchDesktop'],
      pdfPrintLayout: ['./check-pdf-print-layout-desktop.mjs', 'pdfPrintLayoutFixtures', 'checkPdfPrintLayoutDesktop'],
      pdfBatchPrint: ['./check-pdf-batch-print-desktop.mjs', 'pdfBatchPrintFixtures', 'checkPdfBatchPrintDesktop'],
      pdfPrinter: ['./check-pdf-printer-desktop.mjs', 'pdfPrinterFixtures', 'checkPdfPrinterDesktop'],
      pdfCertificate: ['./check-pdf-certificate-desktop.mjs', 'pdfCertificateFixtures', 'checkPdfCertificateDesktop'],
      pdfCertificateSeed: ['./check-pdf-signed-revision-desktop.mjs', 'pdfCertificateSeedFixtures', 'checkPdfCertificateSeedDesktop'],
      pdfExplicitSigningPolicy: ['./check-pdf-signed-revision-desktop.mjs', 'pdfExplicitSigningPolicyFixtures', 'checkPdfExplicitSigningPolicyDesktop'],
      pageCopies: ['./check-pdf-page-copies-desktop.mjs', 'pdfPageCopyFixtures', 'checkPdfPageCopiesDesktop'],
      pdfDrafts: ['./check-pdf-drafts-desktop.mjs', 'pdfDraftFixtures', 'checkPdfDraftsDesktop'],
      pdfSessionDraft: ['./check-pdf-drafts-desktop.mjs', 'pdfDraftFixtures', 'checkPdfSessionDraftDesktop'],
      pdfCreation: ['./check-pdf-creation-desktop.mjs', 'pdfCreationFixtures', 'checkPdfCreationDesktop'],
      pdfPreservation: ['./check-pdf-preservation-desktop.mjs', 'pdfPreservationFixtures', 'checkPdfPreservationDesktop'],
      pdfNativeNavigation: ['./check-pdf-native-navigation-desktop.mjs', 'pdfNativeNavigationFixtures', 'checkPdfNativeNavigationDesktop'],
      pdfDragSelection: ['./check-pdf-native-navigation-desktop.mjs', 'pdfNativeNavigationFixtures', 'checkPdfDragSelectionDesktop'],
      pdfInkAndFields: ['./check-pdf-ink-and-fields-desktop.mjs', 'pdfInkAndFieldFixtures', 'checkPdfInkAndFieldsDesktop'],
      pdfPageImport: ['./check-pdf-page-import-desktop.mjs', 'pdfPageImportFixtures', 'checkPdfPageImportDesktop'],
      pdfFormMerge: ['./check-pdf-form-merge-desktop.mjs', 'pdfFormMergeFixtures', 'checkPdfFormMergeDesktop'],
      pdfRegionSplit: ['./check-pdf-region-split-desktop.mjs', 'pdfRegionSplitFixtures', 'checkPdfRegionSplitDesktop'],
      pdfTranslation: ['./check-pdf-translation-desktop.mjs', 'pdfTranslationFixtures', 'checkPdfTranslationDesktop'],
      pdfClipboard: ['./check-pdf-translation-desktop.mjs', 'pdfClipboardFixtures', 'checkPdfClipboardDesktop'],
      pdfFindReplace: ['./check-pdf-translation-desktop.mjs', 'pdfFindReplaceFixtures', 'checkPdfFindReplaceDesktop'],
      pdfTextStyle: ['./check-pdf-text-style-desktop.mjs', 'pdfTextStyleFixtures', 'checkPdfTextStyleDesktop'],
      pdfEmbeddedFont: ['./check-pdf-embedded-font-desktop.mjs', 'pdfEmbeddedFontFixtures', 'checkPdfEmbeddedFontDesktop'],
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
      pdfPptxConversion: ['./check-pdf-pptx-conversion-desktop.mjs', 'pdfPptxConversionFixtures', 'checkPdfPptxConversionDesktop'],
      pdfXlsxConversion: ['./check-pdf-xlsx-conversion-desktop.mjs', 'pdfXlsxConversionFixtures', 'checkPdfXlsxConversionDesktop'],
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
      readingOrder: ['./check-pdf-reading-order-desktop.mjs', 'pdfReadingOrderFixtures', 'checkPdfReadingOrderDesktop'],
      fontFallback: ['./check-pdf-font-fallback-desktop.mjs', 'pdfFontFallbackFixtures', 'checkPdfFontFallbackDesktop'],
      glyphHit: ['./check-pdf-glyph-hit-desktop.mjs', 'pdfGlyphHitFixtures', 'checkPdfGlyphHitDesktop'],
      accessibleReading: ['./check-pdf-accessible-reading-desktop.mjs', 'pdfAccessibleReadingFixtures', 'checkPdfAccessibleReadingDesktop'],
      pdfVoiceOver: ['./check-pdf-accessible-reading-desktop.mjs', 'pdfAccessibleReadingFixtures', 'checkPdfVoiceOverDesktop'],
      rasterTiles: ['./check-pdf-raster-tiles-desktop.mjs', 'pdfRasterTileFixtures', 'checkPdfRasterTilesDesktop'],
      pathHit: ['./check-pdf-path-hit-desktop.mjs', 'pdfPathHitFixtures', 'checkPdfPathHitDesktop'],
      annexQ: ['./check-pdf-annex-q-desktop.mjs', 'pdfAnnexQFixtures', 'checkPdfAnnexQDesktop'],
      overprint: ['./check-pdf-overprint-desktop.mjs', 'pdfOverprintFixtures', 'checkPdfOverprintDesktop'],
      vectorObjects: ['./check-pdf-vector-objects-desktop.mjs', 'pdfVectorFixtures', 'checkPdfVectorDesktop'],
      vectorAppearance: ['./check-pdf-vector-objects-desktop.mjs', 'pdfVectorAppearanceFixtures', 'checkPdfVectorAppearanceDesktop'],
      formObjects: ['./check-pdf-vector-objects-desktop.mjs', 'pdfFormObjectFixtures', 'checkPdfFormObjectsDesktop'],
      objectPicks: ['./check-pdf-object-picks-desktop.mjs', 'pdfObjectPickFixtures', 'checkPdfObjectPicksDesktop'],
      selectionHistory: ['./check-pdf-selection-history-desktop.mjs', 'pdfSelectionHistoryFixtures', 'checkPdfSelectionHistoryDesktop'],
      macIme: ['./check-pdf-ime-desktop.mjs', 'pdfImeFixtures', 'checkPdfImeDesktop'],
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
  const nativeTableCreatedFixture = 'pptx-28-create-table.pptx';
  const nativeTableOpenedFixture = 'pptx-28-reopened-table.pptx';
  const tableRangeReopened = 'pptx-29-reopened-range.pptx';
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
    ['pptx', 'pptx-23-picture-editing-and-shared-assets.pptx'],
    ['pptx', 'pptx-24-picture-colour-and-luminance.pptx'],
    ['pptx', 'pptx-25-picture-sources-and-vector-graphics.pptx'],
    ['pptx', 'pptx-26-icon-paint-and-shared-vector-resources.pptx'],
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
      copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', format, name), join(project, name));
    }
    for (const id of ['e257', 'e258', 'e259']) {
      copyFileSync(join(project, 'pptx-35-picture-native-glow-shadow-reflection.pptx'), join(project, 'pptx-35-' + id + '.pptx'));
    }
  } else if (pdfLegacyChecklist) {
    for (const [format, name] of checklistDocuments) {
      if (format === 'pdf') copyFileSync(join(mediaFixture, '__echoink_document_fixtures__', format, name), join(project, name));
    }
  }
  if (checklist) {
    copyFileSync(join(project, 'pptx-27-decorative-reading-order-and-group-layers.pptx'), join(project, savedReadingOrderFixture));
    for (const name of [nativeTableCreatedFixture,nativeTableOpenedFixture]) {
      copyFileSync(join(project, 'pptx-28-native-table-valve-handover.pptx'), join(project, name));
    }
    copyFileSync(join(project, 'pptx-29-native-table-selection-and-margins.pptx'), join(project, tableRangeReopened));
    copyFileSync(join(project, 'pptx-30-native-table-borders-fills-and-style-presets.pptx'), join(project, 'pptx-30-rounded-trip.pptx'));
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
    makeWrappedRowSample();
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
  const workspace = await host.runtime.dispatch('workspace.add', { name: 'Desktop workspace alias', path: project });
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
  const nativeVoiceOver = process.env.MOKREW_VOICEOVER_SIGNAL_DIR && (docxBatch === '46' && process.env.MOKREW_DOCX_SCENARIO === 'voiceOver'
    || process.env.MOKREW_PPTX_SCENARIO === 'voiceOver' || process.env.MOKREW_PDF_SCENARIO === 'pdfVoiceOver');
  const manualPdfVoiceOver = nativeVoiceOver && process.env.MOKREW_PDF_SCENARIO === 'pdfVoiceOver'
    && process.env.MOKREW_VOICEOVER_PAUSE_READY === '1';
  const nativeAudience = process.env.MOKREW_PPTX_SCENARIO === 'presenter' && process.env.MOKREW_PPTX_AUDIENCE_DISPLAY;
  const nativeIme = process.env.MOKREW_PDF_SCENARIO?.split(',').includes('macIme');
  const args = [...(nativeVoiceOver || nativeAudience || nativeIme ? [] : ['--headless']), '--disable-gpu', '--remote-debugging-port=0', '--user-data-dir=' + profile];
  if (!bundled) args.push(app);
  const launchServices = bundled && (nativeVoiceOver || nativeIme) && process.env.MOKREW_TEST_LAUNCH_SERVICES === '1';
  if (launchServices) {
    const keys = ['MOKREW_DEFAULT_WORKSPACE_DIR','MOKREW_DATA_DIR','MOKREW_RUNTIME_URL','MOKREW_RUNTIME_TOKEN'];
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
  const port = await until(() => existsSync(marker) && readFileSync(marker, 'utf8').split(/\r?\n/)[0], 'Desktop debugging port');
  const http = 'http://127.0.0.1:' + port;
  const page = await until(async () => (await fetch(http + '/json/list', { signal: AbortSignal.timeout(1000) }).then(res => res.json()))
    .find(page => page.type === 'page' && page.url === host.address.url + '/'), 'Electron window on the existing runtime');
  socket = new WebSocket(page.webSocketDebuggerUrl);
  await once(socket, 'open', { signal: AbortSignal.timeout(8000) });
  let id = 0;
  const call = (method, params) => {
    const request = ++id;
    return new Promise((resolve, reject) => {
      const timedOut = setTimeout(() => { socket.removeEventListener('message', answer); reject(new Error('Window script timed out: ' + method)) }, 8000);
      const answer = event => {
        const message = JSON.parse(event.data);
        if (message.id !== request) return;
        clearTimeout(timedOut); socket.removeEventListener('message', answer);
        if (message.error) reject(new Error(message.error.message));
        else resolve(message.result);
      };
      socket.addEventListener('message', answer);
      socket.send(JSON.stringify({ id: request, method, params }));
    });
  };
  const evaluate = async expression => {
    const reply = await call('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true });
    if (reply.exceptionDetails) throw new Error(reply.exceptionDetails.exception?.description ?? reply.exceptionDetails.text);
    return reply.result.value;
  };
  if (nativeVoiceOver && !manualPdfVoiceOver || nativeIme && !process.env.MOKREW_PDF_MACOS_IME_FOCUS_DIR) {
    await call('Page.bringToFront');
    await promisify(execFile)('/usr/bin/osascript', [
      '-e', 'tell application id "com.apple.systemevents" to set frontmost of (first application process whose unix id is ' + desktopPid + ') to true',
    ], { timeout: 8000 });
  }
  const resize = (width, height) => call('Emulation.setDeviceMetricsOverride', {
    width, height, screenWidth: width, screenHeight: height, deviceScaleFactor: 1, mobile: false,
  });
  const shot = async name => {
    if (!process.env.MOKREW_TEST_SCREENSHOTS) return;
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => resolve(true))))');
    const capture = await call('Page.captureScreenshot', { format: 'png' });
    writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'desktop-' + name + '.png'), Buffer.from(capture.data, 'base64'));
  };
  await until(() => evaluate('Boolean(window.mokrew && document.querySelectorAll(".dock").length === 2 && document.body.innerText.includes("Desktop fixture session"))'),
    'Desktop workbench data and preload identity');
  const ui = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';
  const toggleMax = active => evaluate(`${ui('[data-window=editor] .dock-nav-menu')}.click();
    ${ui('[role=menuitem][aria-label="' + (active ? '最大化' : '取消最大化') + '"]')}.click()`);
  const openOffice = async (name, surface) => {
    const file = ui('.file-row[aria-label="' + name + '"]');
    await until(() => evaluate('Boolean(' + file + ')'), 'visible checklist file ' + name);
    await evaluate(file + '.click()');
    const active = ui('.tab[data-active=true] button[aria-label="' + name + '"]');
    const ready = 'Boolean(' + active + ' && ' + ui('.document-pane ' + surface) + ')';
    await until(() => evaluate(ready), 'checklist surface ' + name);
    await toggleMax(true);
    await until(() => evaluate('document.querySelectorAll(".dock").length === 1 && ' + ready), 'expanded checklist surface ' + name);
  };
  const click = selector => evaluate(ui(selector) + '.click()');
  const mousePoint = selector => evaluate(`(() => {
    const element = ${ui(selector)};
    const b = element.getBoundingClientRect();
    const x = b.x + b.width / 2, y = b.y + b.height / 2;
    if (!element.contains(document.elementFromPoint(x, y))) throw new Error('Pointer target is obscured: ' + ${JSON.stringify(selector)});
    return { x, y };
  })()`);
  const mouseClick = async selector => {
    const at = await mousePoint(selector);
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
    await click(selector);
  };
  const passed = (...ids) => console.log('Checklist UI ' + ids.join(' '));
  const waitForForm = () => until(() => evaluate('!' + ui('.form-popover')), 'the edit form closes after the fresh revision loads');
  const activeDocument = () => evaluate(`JSON.parse(${ui('[data-view=document] .tab[data-active=true]')}.dataset.tabKey)[1]`);
  const saveDocument = async () => {
    const id = await activeDocument();
    const pending = ui('[data-view=document] .tab[data-active=true] .tab-dirty:not([hidden])');
    await until(() => evaluate('Boolean(' + pending + ')'), 'the editor displays the unsaved native revision');
    await click('.office-quick-actions button[aria-label="保存"]');
    await until(async () => !(await host.runtime.dispatch('document.status', { id })).dirty && await evaluate('!' + pending),
      'the editor reloads the saved native revision');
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

  const reopenSavedOffice = async (name, surface) => {
    const id = await activeDocument();
    const title = '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
    await toggleMax(false);
    await hit('close the saved tab for ' + name, title + ' ~ .tab-close');
    await until(() => evaluate('!' + ui(title)), 'saved tab removed for ' + name);
    await host.runtime.dispatch('document.discard', { id });
    await openOffice(name, surface);
    await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'saved file reopened in the reader');
    assert.notEqual(await activeDocument(), id);
  };

  const nativePptxVoiceOver = nativeVoiceOver && process.env.MOKREW_PPTX_SCENARIO === 'voiceOver';
  const directPdfEditor = process.env.MOKREW_PDF_SCENARIO === 'pdfDirectEdit'
    || process.env.MOKREW_PDF_SCENARIO_ONLY === '1' && pdfScenarios.length>0;
  if (directPdfEditor || nativeIme || nativePptxVoiceOver || nativeVoiceOver && process.env.MOKREW_PDF_SCENARIO === 'pdfVoiceOver') {
    await hit('open the isolated fixture file tree', '#activity [data-rail-view="files"]');
    for (const checkNative of nativePptxVoiceOver ? pptxScenarios : pdfScenarios) await checkNative({openOffice, activeDocument, reopenSavedOffice, saveDocument,
      evaluate, until, shot, passed, hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call,
      pressEnter, mouseClick, ui, mediaFixture, waitForForm, readable, gridValue, tree, desktopPid });
  } else {
  const centerDock = await evaluate('document.querySelector("[data-view=session]").dataset.dock');
  assert.equal(await evaluate('document.querySelector("#connection").hidden'), true);
  assert.equal(await evaluate('document.querySelector("#activity [data-rail-view=layout]").getAttribute("aria-label")'), '恢复默认布局');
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
  const selectChat = id => evaluate(`document.querySelector(${JSON.stringify('[data-session="' + id + '"] .tree-label')}).click()`);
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
  const pathPicker = 'document.querySelector(".path-picker[open]")';
  const pickerListing = pathPicker + '?.querySelector(".path-picker-list")';
  const pickerShortcuts = pathPicker + '?.querySelector(".path-picker-locations")';
  const pickerHeader = pathPicker + '?.querySelector(".path-picker-header")';
  const pickerAddress = pathPicker + '?.querySelector(".path-picker-toolbar input")';
  const pickerRow = path => pathPicker + '?.querySelector(' + JSON.stringify('.path-picker-row[data-path=' + JSON.stringify(path) + ']') + ')';
  const pickerButton = label => pathPicker + '?.querySelector(' + JSON.stringify('button[aria-label=' + JSON.stringify(label) + ']') + ')';
  const waitForFolder = path => until(() => evaluate(`${pickerAddress}?.value === ${JSON.stringify(path)}
    && ${pickerListing}?.getAttribute('aria-busy') === 'false'`), 'picker lists ' + path);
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
  const rail = view => evaluate(`document.querySelector(${JSON.stringify('#activity [data-rail-view="' + view + '"]')}).click()`);
  const dockWindow = dock => evaluate(`document.querySelector(${JSON.stringify('.dock[data-dock="' + dock + '"]')})?.dataset.window`);
  await rail('files');
  assert.equal(await dockWindow(1), 'files');
  await rail('search');
  assert.equal(await dockWindow(1), 'search');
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
  await rail('layout');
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
  await evaluate('document.querySelector("#activity [data-rail-view=settings]").click()');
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
  assert.equal(await evaluate('document.documentElement.dataset.theme'), 'light');
  await resize(440, 695);
  await until(() => evaluate('innerWidth === 440 && document.querySelectorAll(".dock").length === 1'), 'compact Desktop layout in light mode');
  assert.deepEqual(await managementBounds(), [12, 12, 416, 40]);
  await until(() => evaluate('document.querySelector(".settings-tabs").getAttribute("aria-orientation") === "horizontal"'), 'compact settings navigation');
  await shot('narrow-light');
  await evaluate('document.querySelector(".theme-options button[aria-label=深色]").click()');
  await evaluate('document.querySelector(".management-footer .primary-button").click()');
  assert.equal(await evaluate('document.documentElement.dataset.theme'), 'dark');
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
  assert.equal(await evaluate(`${terminalHeader}.getBoundingClientRect().height`), 28);
  const addTerminal = () => evaluate(`${terminalHeader}.querySelector('button[aria-label=新建终端]').click()`);
  const terminalFor = session => host.runtime.snapshot().terminals.find(item => item.sessionId === session);
  await addTerminal();
  const primaryTerminal = await until(() => terminalFor(firstChat.id), 'terminal created for the first chat');
  assert.equal(primaryTerminal.cwd, project);
  await until(() => evaluate(`Boolean(${terminalHeader}.querySelector('[data-terminal-id="${primaryTerminal.id}"]'))`), 'terminal tab is shown in the toolbar');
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

  const homeFor = async id => {
    if (await dockWindow(1) !== 'sessions') await rail('sessions');
    await evaluate(`document.querySelector(${JSON.stringify('[data-workspace="' + id + '"] .tree-create')}).click()`);
    assert.equal(await evaluate('document.querySelector(".session-workspace-select").value'), id);
  };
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
  await until(() => evaluate('document.querySelectorAll(".template-picker[open] .template-row").length === 3'), 'the homepage template picker loads all templates');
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
  assert.equal(await editorValue(), 'Fixture for notes.md', 'opening the same file in the default home has its own buffer');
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
  await until(async () => await editorValue() === 'Fixture for notes.md', 'the default home restores its own file');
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
  const referenceDraft = async () => (await host.runtime.dispatch('workbench.list'))
    .find(item => item.kind === 'composer' && item.workspaceId === workspace.id && !item.sessionId)?.value.references ?? [];
  const referenceMenuItem = '[role="menuitem"][aria-label="添加到会话"]';
  const textSelection = await evaluate(`(() => {
    const editor = monaco.editor.getEditors().find(item => item.getModel()?.getValue().includes('24. Video'));
    editor.setSelection(new monaco.Range(1, 1, 1, 7));
    const selected = editor.getModel().getValueInRange(editor.getSelection());
    editor.getAction('mokrew.reference-selection').run();
    return selected;
  })()`);
  const savedText = await until(async () => (await referenceDraft()).find(ref => ref.kind === 'text'), 'the source editor contributes a text reference');
  assert.deepEqual(savedText.start, { line: 1, column: 1 });
  assert.deepEqual(savedText.end, { line: 1, column: 7 });
  assert.equal(savedText.excerpt, textSelection);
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
      const id = await evaluate(`JSON.parse(${ui('[data-view=document] .tab[data-active=true]')}.dataset.tabKey)[1]`);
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
    editor.value = '/技能'; editor.setSelectionRange(3, 3);
    editor.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
  })()`);
  await until(() => evaluate(`Boolean(${ui('[data-skill-reference="reference-fixture"]')})`), 'the slash command finds a global skill');
  await evaluate(`${ui('[data-skill-reference="reference-fixture"]')}.click()`);
  await until(async () => (await referenceDraft()).some(ref => ref.kind === 'skill' && ref.id === 'reference-fixture'), 'the selected skill persists in the draft');
  assert.equal(await evaluate('document.querySelector(".composer textarea").value'), '');
  await evaluate(`(() => {
    const row = [...document.querySelectorAll('.file-row')].find(row => row.textContent.trim() === 'files');
    const dataTransfer = new DataTransfer();
    row.dispatchEvent(new DragEvent('dragstart', { bubbles: true, dataTransfer }));
    document.querySelector('.composer').dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer }));
  })()`);
  await until(async () => (await referenceDraft()).some(ref => ref.kind === 'directory' && ref.path.endsWith('/files')), 'dragging the directory creates a live reference');
  assert.equal((await referenceDraft()).filter(ref => ref.kind === 'document').length, 4);
  await evaluate(`${ui('.composer-attachment[data-reference-kind="document"] .composer-reference-open')}.click()`);
  await until(() => evaluate(`Boolean(${ui('.skill-reference-picker[open] .reference-excerpt')})`), 'an earlier revision opens its captured reference');
  await evaluate(`${ui('.skill-reference-picker[open] .path-picker-icon')}.click()`);
  await evaluate(`[...document.querySelectorAll('.composer-attachment[data-reference-kind] > button:last-child')].forEach(button => button.click())`);
  await until(async () => (await referenceDraft()).length === 0, 'each reference can be removed from the draft');
  console.log('Desktop verified native references for DOCX, XLSX, PPTX and PDF, slash skills, and folder drag-and-drop');

  for (const checkDocx of docxScenarios) {
    await checkDocx({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
      hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call, pressEnter, mouseClick, ui, mediaFixture,
      waitForForm, readable, desktopPid });
  }

  for (const checkXlsx of xlsxScenarios) {
    await checkXlsx({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
      hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call, pressEnter, mouseClick, ui, mediaFixture,
      waitForForm, readable, gridValue, tree, desktopPid });
    if (await evaluate(`document.querySelectorAll('.dock').length === 1 && Boolean(${ui('[data-window=editor] .dock-nav-menu')})`)) {
      await toggleMax(false);
    }
  }

  for (const checkPptx of pptxScenarios) {
    await checkPptx({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
      hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call, pressEnter, mouseClick, ui, mediaFixture,
      waitForForm, readable, tree, desktopPid });
    if (await evaluate(`document.querySelectorAll('.dock').length === 1 && Boolean(${ui('[data-window=editor] .dock-nav-menu')})`)) {
      await toggleMax(false);
    }
  }
  for (const checkPdf of pdfScenarios) {
    await checkPdf({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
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
    await openOffice(permitName, paper);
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
    await reopenSavedOffice(permitName, paper);
    await readPermit('Hold');
    for (const phrase of ['Check relief line', '2026-03-12', 'Proceed']) await expectVisible(phrase, 'true', 'the inserted native control reopens with ' + phrase);
    const permitXml = Buffer.from(unzipSync(readFileSync(join(project, permitName)))['word/document.xml']).toString();
    assert.match(permitXml, /w:lastValue="hold"/u);
    assert.match(permitXml, /w:fullDate="2026-03-12T00:00:00Z"/u);
    await shot('docx-39-controls-reopened');
    await toggleMax(false);

    await openOffice(docxInfrastructureName, paper);
    await expectVisible('Demonstration of DOCX support', 'true', 'the existing infrastructure fixture renders its first page');
    await editBold('Demonstration of DOCX support', 0, 5, async () => {
      await hit('open Word View ribbon', '.document-ribbon [role=tab][aria-label="视图"]');
      await hit('show the mail merge source paths and document variable properties', '.document-ribbon button[aria-label="属性窗格"]');
      await until(() => evaluate(`['contacts.xml','header.txt','word/webSettings.xml','APAC'].every(value => [...document.querySelectorAll('.office-property')].some(row => row.innerText.includes(value)))`), 'the old test1 source paths and variables are readable as document properties');
    });
    await reopenSavedOffice(docxInfrastructureName, paper);
    await expectVisible('Demonstration of DOCX support', 'true', 'the original infrastructure fixture reopens after native editing');
    await toggleMax(false);
    await openOffice(docxBoundControlsName, paper);
    const boundParagraphs = expected => until(() => evaluate(`(() => {
      const paragraphs = [...document.querySelectorAll('.document-body .office-page p[data-paragraph]')];
      return ${JSON.stringify([expected, 'Book', 'Pen'])}.every(value => paragraphs.some(p => p.innerText === value && p.getBoundingClientRect().height > 0));
    })()`), 'paint the binding value and both repeat items');
    await boundParagraphs('Ada');
    await enterWordEdit();
    await setControl('客户名称', 'Lin');
    await saveDocument();
    await reopenSavedOffice(docxBoundControlsName, paper);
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
    {
      const name = 'docx-22-relay-cabinet-stories.docx';
      const paper = page => '.office-page[data-document-page="' + page + '"]';
      const region = (page, story) => paper(page) + ' > ' + story;
      const dialog = '.word-story-dialog[open]';
      const control = label => dialog + ' [aria-label="' + label + '"]';
      const editable = dialog + ' fieldset:not(:disabled)';
      const shown = (selector, expected) => until(() => evaluate(`${ui(selector)}?.textContent.includes(${JSON.stringify(expected)})`),
        'Word page region shows ' + expected);
      const ready = () => until(() => evaluate('Boolean(' + ui(editable) + ')'), 'the Story editor reloads the native revision');
      const openStory = async (page, story, type = 'default') => {
        const target = region(page, story);
        await evaluate(`${ui(target)}.scrollIntoView({ block: 'center' })`);
        const at = await mousePoint(target);
        for (const clickCount of [1, 2]) {
          await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount });
          await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount });
        }
        await ready();
        assert.equal(await evaluate(`${ui(dialog)}.dataset.wordStory`), story);
        assert.equal(await evaluate(`${ui(dialog)}.dataset.wordStoryType`), type);
      };
      const setText = async value => {
        await evaluate(`(() => {
          const field = ${ui(control('内容'))};
          field.value = ${JSON.stringify(value)};
          field.dispatchEvent(new InputEvent('input', { bubbles: true }));
        })()`);
        await click(control('应用文字'));
        await ready();
      };
      const closeStory = async () => {
        await click(control('关闭'));
        await until(() => evaluate('!' + ui(dialog)), 'dismiss Word page story');
      };
      await openOffice(name, paper(4));
      assert.equal(await evaluate('document.querySelectorAll("[data-word-story]").length'), 0);
      await click('button.document-mode[aria-label="编辑"]');
      await until(() => evaluate('Boolean(' + ui(region(2, 'header') + '[data-word-story="header"]') + ')'), 'native Word page story hit areas');
      await openStory(2, 'header');
      assert.equal(await evaluate(`${ui(control('内容'))}.value`), 'Cabinet inspection · ');
      assert.equal(await evaluate(`${ui(control('链接到上一节'))}.checked`), false);
      passed('DOCX-E135');
      await click(control('链接到上一节'));
      await ready();
      await shown(region(2, 'header'), 'Relay inspection');
      assert.equal(await evaluate(`${ui(control('链接到上一节'))}.checked`), true);
      passed('DOCX-E137');
      await click(control('首页不同'));
      await ready();
      await valueOf(control('页面类型'), 'first');
      await setText('Inspection handover');
      await shown(region(2, 'header'), 'Inspection handover');
      await shown(region(3, 'header'), 'Relay inspection');
      passed('DOCX-E139');
      await closeStory();

      await openStory(3, 'footer');
      assert.equal(await evaluate(`${ui(control('内容'))}.value`), 'Service records · ');
      assert.equal(await evaluate(`${ui(control('链接到上一节'))}.checked`), true);
      passed('DOCX-E136');
      await click(control('链接到上一节'));
      await ready();
      assert.equal(await evaluate(`${ui(control('链接到上一节'))}.checked`), false);
      await setText('Section checks · ');
      await shown(region(1, 'footer'), 'Service records');
      await shown(region(3, 'footer'), 'Section checks');
      assert.equal(await evaluate(`${ui(region(3, 'footer') + ' a')}.getAttribute('href')`), 'https://example.com/relay-inspection-log');
      passed('DOCX-E138');
      await click(control('奇偶页不同'));
      await ready();
      await valueOf(control('页面类型'), 'even');
      await setText('Even inspection folio · ');
      await shown(region(3, 'footer'), 'Section checks');
      await shown(region(4, 'footer'), 'Even inspection folio');
      passed('DOCX-E140');
      await click(control('插入页码字段'));
      await ready();
      await shown(region(4, 'footer') + ' [data-word-page-field="PAGE"]', '4');
      await shot('checklist-docx-page-stories-dialog');
      await closeStory();
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project, name)));
      const source = unzipSync(readFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'docx', name)));
      assert.deepEqual(saved['word/footer1.xml'], source['word/footer1.xml']);
      assert.deepEqual(saved['word/_rels/footer2.xml.rels'], source['word/_rels/footer1.xml.rels']);
      assert.match(Buffer.from(saved['word/footer3.xml']).toString(), /<w:fldSimple w:instr=" PAGE ">/u);
      if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-22-desktop-saved.docx'));
      await click('[role=tab][aria-label="插入"]');
      await hit('Word ribbon page number shortcut', '.office-ribbon-body button[aria-label="页码"]');
      await ready();
      assert.equal(await evaluate(`document.activeElement === ${ui(control('插入页码字段'))}`), true);
      await closeStory();
      await readable('check the saved Word story in the normal reader');
      await shown(region(4, 'footer'), 'Even inspection folio · 4');
      passed('DOCX-E141');
      await toggleMax(false);
    }

    {
      const name = 'docx-23-valve-marker-pictures.docx';
      const picture = id => '[data-word-picture="' + id + '"]';
      const image = id => picture(id) + ' > .word-picture-surface > img';
      const inline = picture('1');
      const anchored = picture('2');
      const show = selector => evaluate(`${ui(selector)}.scrollIntoView({ block: 'center', inline: 'center' })`);
      const rasterPixel = async (selector, x, y) => {
        await show(selector);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
        const point = await evaluate(`(() => {
          const rect = ${ui(selector)}.getBoundingClientRect();
          return { x: Math.round(rect.left + rect.width * ${x}), y: Math.round(rect.top + rect.height * ${y}), width: window.innerWidth, height: window.innerHeight };
        })()`);
        const capture = await call('Page.captureScreenshot', { format: 'png' });
        const image = await loadImage(Buffer.from(capture.data, 'base64'));
        const canvas = createCanvas(1, 1);
        const context = canvas.getContext('2d');
        context.drawImage(image, Math.round(point.x * image.width / point.width), Math.round(point.y * image.height / point.height), 1, 1, 0, 0, 1, 1);
        return [...context.getImageData(0, 0, 1, 1).data].slice(0, 3);
      };
      const colorMatches = (actual, expected) => actual.every((channel, index) => Math.abs(channel - expected[index]) <= 5);
      const contentReady = id => until(() => evaluate(`${ui(image(id))}?.naturalWidth > 0`), 'Word picture has loaded its media');
      const select = async selector => {
        await show(selector);
        await mouseClick(selector);
        await until(() => evaluate(`Boolean(${ui(selector + '[data-selected]')}) && Boolean(${ui('[role=tab][aria-label="图片格式"][aria-selected="true"]')})`),
          'picture format tab follows the selected native drawing');
      };
      const form = async (label, values) => {
        await hit('open ' + label, 'button[aria-label="' + label + '"]:not(:disabled)');
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          for (const [name, value] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label="' + name + '"]').value = value;
          form.requestSubmit();
        })()`);
        await waitForForm();
      };
      const loadFile = async filename => {
        const directory = join(project, 'files');
        await until(() => evaluate('Boolean(' + pickerAddress + ')'), 'Word picture picker opens');
        await evaluate(`(() => { const address = ${pickerAddress}; address.value = ${JSON.stringify(directory)}; address.form.requestSubmit() })()`);
        await waitForFolder(directory);
        await evaluate(`${pickerRow(join(directory, filename))}.click(); ${pathPicker}.querySelector('.path-picker-accept').click()`);
        await until(() => evaluate('!' + pathPicker), 'Word image file chosen and imported');
      };
      await resize(1536, 960);
      await openOffice(name, inline);
      await contentReady('1');
      await contentReady('2');
      assert.equal(await evaluate(`${ui(image('1'))}.alt`), 'North inlet color reference');
      assert.equal(await evaluate(`${ui(image('2'))}.alt`), 'South bypass anchored reference');
      passed('DOCX-P251');
      assert.ok(await evaluate(`(() => {
        const frame = ${ui(inline)};
        return frame.parentElement.tagName === 'P'
          && frame.previousElementSibling.textContent === 'Check the reference '
          && frame.nextElementSibling.textContent === ' before closing the access panel.'
          && Math.abs(parseFloat(frame.style.width) - 169.92) < .01
          && Math.abs(parseFloat(frame.style.height) - 106.2) < .02
          && frame.style.verticalAlign === '5pt';
      })()`));
      passed('DOCX-P242');
      const green = await rasterPixel(inline, .1, .2);
      assert.ok(colorMatches(green, [33, 146, 103]), JSON.stringify(green));
      passed('DOCX-P250');
      await click('button.document-mode[aria-label="编辑"]');
      await until(() => evaluate('Boolean(' + ui(inline + ' .word-picture-resize') + ')'), 'picture edits and handles are available');
      await select(inline);
      await form('裁剪图片', { '左侧（%）': '50' });
      await contentReady('1');
      const amber = await rasterPixel(inline, .1, .2);
      assert.ok(colorMatches(amber, [230, 165, 44]), JSON.stringify(amber));
      passed('DOCX-E172', 'DOCX-R056');
      const startWidth = await evaluate(`parseFloat(${ui(inline)}.style.width)`);
      const handle = await mousePoint(inline + ' .word-picture-resize');
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...handle, button: 'left', buttons: 1, clickCount: 1 });
      const destination = { x: handle.x + 44, y: handle.y + 27 };
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...destination, button: 'left', buttons: 1 });
      assert.ok(await evaluate(`parseFloat(${ui(inline)}.style.width) > ${startWidth + 12}`));
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...destination, button: 'left', clickCount: 1 });
      await until(() => evaluate(`parseFloat(${ui(inline)}.style.width) > ${startWidth + 12} && Boolean(${ui(inline + '[data-selected]')})`),
        'picture width stays larger after the drag is saved to the model');
      await click('.office-quick-actions button[aria-label="撤销"]');
      await until(() => evaluate(`parseFloat(${ui(inline)}.style.width) === ${startWidth}`), 'picture resize undo restores the actual extent');
      await click('.office-quick-actions button[aria-label="重做"]');
      await until(() => evaluate(`parseFloat(${ui(inline)}.style.width) > ${startWidth + 12}`), 'picture resize redo restores the actual extent');
      passed('DOCX-E171');
      await form('旋转图片', { '角度（°）': '12.5' });
      await until(() => evaluate(`${ui(inline + ' .word-picture-surface')}?.style.transform === 'rotate(12.5deg)'`), 'rotated drawing is rendered');
      passed('DOCX-E173');
      await form('替代文本', { '图片说明': 'North inlet green & amber reference' });
      await until(() => evaluate(`${ui(image('1'))}?.alt === 'North inlet green & amber reference'`), 'updated alternative text comes from native AST');
      passed('DOCX-E177');
      await shot('checklist-docx-picture-properties');

      const originalData = await evaluate(`${ui(image('1'))}.src`);
      await select(anchored);
      await hit('replace a floating picture from the fixture media', 'button[aria-label="替换图片"]');
      await loadFile('monalisa-500x500.jpg');
      const replacementReady = () => evaluate(`(() => {
        const image = ${ui(image('2'))};
        return image?.naturalWidth === 500 && image.naturalHeight === 500
          && (image.currentSrc.startsWith('blob:') || image.currentSrc.startsWith('data:image/jpeg'));
      })()`);
      await until(replacementReady, 'only the selected drawing loads the replacement JPEG');
      assert.equal(await evaluate(`${ui(image('1'))}.src`), originalData);

      const gate = '(Array.from(document.querySelectorAll("p[data-paragraph]")).find(node => node.textContent === "Gate mark: north inlet approved"))';
      const at = await evaluate(`(() => {
        const paragraph = ${gate};
        paragraph.scrollIntoView({ block: 'center' });
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) if (walker.currentNode.data === 'north inlet approved') {
          const range = document.createRange();
          range.setStart(walker.currentNode, 6);
          range.collapse(true);
          const bounds = range.getBoundingClientRect();
          return { x: bounds.left, y: bounds.top + bounds.height / 2 };
        }
      })()`);
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1 });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount: 1 });
      assert.deepEqual(await evaluate(`(() => {
        const selection = window.getSelection();
        return [selection.anchorNode?.data, selection.anchorOffset, ${gate}.classList.contains('office-active-object')];
      })()`), ['north inlet approved', 6, true]);
      await hit('open the Word Insert ribbon', '[role=tab][aria-label="插入"]');
      await hit('insert a picture at the selected caret', 'button[aria-label="图片"]');
      await loadFile('monalisa-500x500.png');
      await until(() => evaluate(`(() => {
        const picture = ${gate}.querySelector('[data-word-picture]');
        return picture?.previousElementSibling?.textContent === 'north ' && picture?.nextElementSibling?.textContent === 'inlet approved';
      })()`), 'picture appears in the same paragraph between the exact text fragments');
      passed('DOCX-E169');
      await saveDocument();
      const output = unzipSync(readFileSync(join(project, name)));
      const xml = Buffer.from(output['word/document.xml']).toString();
      assert.match(xml, /<a:srcRect l="50000" t="5000" r="12500" b="10000"/u);
      assert.match(xml, /<a:xfrm rot="750000">/u);
      assert.match(xml, /descr="North inlet green &amp; amber reference"/u);
      const original = unzipSync(readFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'docx', name)));
      const anchor = xml => xml.match(/<wp:anchor\b[^>]*>[\s\S]*?<\/wp:anchor>/u)[0].replace(/<a:blip\b[^>]*>/u, '<a:blip>').replace(/\s+\/>/gu, '/>');
      assert.equal(anchor(xml), anchor(Buffer.from(original['word/document.xml']).toString()));
      assert.deepEqual(output['word/media/image1.png'], original['word/media/image1.png']);
      assert.deepEqual(Buffer.from(output['word/media/monalisa-500x500.jpg']), readFileSync(join(project, 'files', 'monalisa-500x500.jpg')));
      passed('DOCX-E170');
      if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-23-desktop-saved.docx'));
      await readable('the changed Word pictures reload in the normal reader');
      await contentReady('1');
      assert.equal(await evaluate(`${ui(image('1'))}.alt`), 'North inlet green & amber reference');
      await until(replacementReady, 'the saved JPEG decodes again in the normal reader');
      await toggleMax(false);
    }

    {
      const name = 'docx-24-gantry-clearance-anchors.docx';
      const fixture = (id, plane) => '[data-word-picture="' + id + '"]' + (plane ? '[data-word-wrap="' + plane + '"]' : '');
      const outline = fixture('1');
      const blue = fixture('2');
      const red = fixture('3');
      const green = fixture('4');
      const gray = fixture('5');
      const paragraph = prefix => `(Array.from(document.querySelectorAll('p[data-paragraph]')).find(p => p.textContent.startsWith(${JSON.stringify(prefix)})))`;
      const wrapText = paragraph('Observe the opening');
      const destination = paragraph('Transfer the survey marker');
      const reveal = selector => evaluate(`${ui(selector)}.scrollIntoView({ block: 'center', inline: 'center' })`);
      const nextFrame = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      const coordinate = async (selector, x, y) => {
        await reveal(selector);
        await nextFrame();
        return evaluate(`(() => {
          const b = ${ui(selector)}.getBoundingClientRect();
          return { x: Math.round(b.left + b.width * ${x}), y: Math.round(b.top + b.height * ${y}) };
        })()`);
      };
      const rgb = async (selector, x, y) => {
        const point = await coordinate(selector, x, y);
        const viewport = await evaluate('[innerWidth, innerHeight]');
        const capture = await call('Page.captureScreenshot', { format: 'png' });
        const image = await loadImage(Buffer.from(capture.data, 'base64'));
        const ctx = createCanvas(1, 1).getContext('2d');
        ctx.drawImage(image, Math.round(point.x * image.width / viewport[0]), Math.round(point.y * image.height / viewport[1]), 1, 1, 0, 0, 1, 1);
        return [...ctx.getImageData(0, 0, 1, 1).data].slice(0, 3);
      };
      const color = (actual, expected) => assert.ok(expected.every((channel, i) => Math.abs(channel - actual[i]) < 7), JSON.stringify(actual));
      const clickAt = async (selector, x = .5, y = .5) => {
        const point = await coordinate(selector, x, y);
        await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
        await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
      };
      const choose = async (selector, x = .5, y = .5) => {
        await clickAt(selector, x, y);
        await until(() => evaluate(`Boolean(${ui(selector + '[data-selected]')})`), 'select the visible floating image');
      };
      const hasMiddleWords = () => evaluate(`(() => {
        const rect = ${ui(outline)}.getBoundingClientRect();
        return [...${wrapText}.querySelectorAll('.word-wrap-line')].some(line => {
          const region = line.getBoundingClientRect();
          if (region.top < rect.top + 5 || region.bottom > rect.top + rect.height * .65) return false;
          return [...line.querySelectorAll('.word-wrap-interval')].some(part => {
            if (!part.textContent.trim()) return false;
            const range = document.createRange();
            range.selectNodeContents(part);
            return [...range.getClientRects()].some(box => box.width > 5
              && box.left > rect.left + rect.width * .29 && box.right < rect.left + rect.width * .71);
          });
        });
      })()`);
      const wrap = async (label, type, plane) => {
        await hit('Word picture wrap menu', 'button[aria-label="文字环绕"]');
        await hit(label, '[role="menuitem"][aria-label="' + label + '"]');
        const frame = ui(type === 'inline' ? outline + ':not([data-word-floating-anchor])' : fixture('1', type));
        await until(() => evaluate(plane ? `${frame}?.parentElement.dataset.wordFloatPlane === ${JSON.stringify(plane)}` : `Boolean(${frame})`),
          'native picture wraps as ' + type);
      };
      await resize(1536, 960);
      await openOffice(name, fixture('1', 'tight'));
      await until(() => evaluate(`${ui(outline + ' img')}?.naturalWidth > 0 && ${ui(blue + ' img')}?.naturalWidth > 0`), 'the Word anchor pictures have loaded');
      assert.ok(await evaluate(`(() => {
        const frame = ${ui(outline)}.getBoundingClientRect();
        const paper = ${ui(outline)}.closest('.office-page').getBoundingClientRect();
        const text = ${wrapText}.getBoundingClientRect();
        return Math.abs(frame.left + frame.width/2 - paper.left - paper.width/2) < 2 && Math.abs(frame.top - text.top) < 2;
      })()`));
      passed('DOCX-P243');
      const originalText = await evaluate(`${wrapText}.textContent`);
      assert.ok(originalText.startsWith('Observe the opening before moving') && originalText.endsWith('before reopening the route.'));
      assert.equal(await hasMiddleWords(), false);
      assert.ok(await evaluate(`[...${wrapText}.querySelectorAll('.word-wrap-line')].some(row => row.querySelectorAll('.word-wrap-interval').length === 2)`));
      passed('DOCX-P244');
      assert.equal(await evaluate(`${ui(gray)}.parentElement.dataset.wordFloatPlane`), 'behind');
      assert.equal(await evaluate(`${ui(blue)}.parentElement.dataset.wordFloatPlane`), 'front');
      color(await rgb(blue, .34, .5), [197, 57, 71]);
      color(await rgb(blue, .7, .5), [57, 137, 77]);
      passed('DOCX-P245');

      await click('button.document-mode[aria-label="编辑"]');
      await until(() => evaluate('Boolean(' + ui(outline + ' .word-picture-resize') + ')'), 'native floating picture editing is visible');
      await choose(outline, .15, .5);
      await wrap('穿越型', 'through');
      assert.equal(await hasMiddleWords(), true);
      assert.equal(await evaluate(`${wrapText}.textContent`), originalText);
      await shot('checklist-docx-concave-wrap');
      await wrap('上下型', 'top-bottom');
      assert.ok(await evaluate(`(() => {
        const box = ${ui(outline)}.getBoundingClientRect();
        const first = ${wrapText}.querySelector('.word-wrap-interval');
        return first && first.getBoundingClientRect().top >= box.bottom - 1;
      })()`));
      await wrap('四周型', 'square');
      assert.equal(await hasMiddleWords(), false);
      await wrap('衬于文字下方', 'none', 'behind');
      assert.equal(await evaluate(`${ui(outline)}.parentElement.dataset.wordFloatPlane`), 'behind');
      await wrap('浮于文字上方', 'none', 'front');
      assert.equal(await evaluate(`${ui(outline)}.parentElement.dataset.wordFloatPlane`), 'front');
      await wrap('嵌入型', 'inline');
      assert.equal(await evaluate(`${ui(outline)}.closest('p') === ${wrapText}`), true);
      for (let step = 0; step < 5; step++) {
        const undo = '.office-quick-actions button[aria-label="撤销"]';
        const sequence = ['none', 'none', 'square', 'top-bottom', 'through'];
        await hit('undo wrap removal', undo + ':not(:disabled)');
        const frame = ui(fixture('1', sequence[step]));
        await until(() => evaluate(step < 2
          ? `${frame}?.parentElement.dataset.wordFloatPlane === ${JSON.stringify(step ? 'behind' : 'front')}` : `Boolean(${frame})`),
        'restore previous wrapping from native history');
        await nextFrame();
      }
      assert.equal(await hasMiddleWords(), true);
      passed('DOCX-E174', 'DOCX-R053');

      await choose(blue, .12, .5);
      await hit('raise selected blue picture by exactly one layer', 'button[aria-label="上移一层"]:not(:disabled)');
      await until(() => evaluate(`Number(${ui(blue)}.style.zIndex) > Number(${ui(red)}.style.zIndex)
        && Number(${ui(blue)}.style.zIndex) < Number(${ui(green)}.style.zIndex)`), 'only neighboring foreground pictures exchange layers');
      color(await rgb(blue, .34, .5), [36, 117, 196]);
      color(await rgb(blue, .7, .5), [57, 137, 77]);
      passed('DOCX-E176');
      const oldAnchor = await evaluate(`${ui(blue)}.dataset.wordFloatingAnchor`);
      const newAnchor = await evaluate(`${destination}.dataset.paragraph`);
      const start = await coordinate(blue + ' .word-picture-anchor-handle', .5, .5);
      const end = await evaluate(`(() => { const b = ${destination}.getBoundingClientRect(); return {x: b.left + 22, y: b.top + b.height / 2}; })()`);
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, button: 'left', buttons: 1 });
      assert.ok(await evaluate(`${destination}.hasAttribute('data-word-anchor-target')`));
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
      await until(() => evaluate(`${ui(blue)}.dataset.wordFloatingAnchor === ${JSON.stringify(newAnchor)}`), 'drag changes the original owning paragraph');
      assert.equal(await evaluate(`${ui(red)}.dataset.wordFloatingAnchor`), oldAnchor);
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project, name)));
      const original = unzipSync(readFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'docx', name)));
      assert.deepEqual(saved['word/_rels/document.xml.rels'], original['word/_rels/document.xml.rels']);
      const xml = Buffer.from(saved['word/document.xml']).toString();
      assert.match(xml, /<wp:wrapThrough wrapText="bothSides">/u);
      const anchors = [...xml.matchAll(/<wp:anchor\b[^>]*>[\s\S]*?<\/wp:anchor>/gu)].map(match => match[0]);
      const moved = anchors.find(anchor => /<wp:docPr id="2"(?:\s|\/)/u.test(anchor));
      assert.match(moved, /^<wp:anchor\b[^>]*relativeHeight="200"(?:\s|>)/u);
      if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-24-desktop-saved.docx'));
      passed('DOCX-E175');
      await readable('native wrapping reopens in the normal reader');
      assert.equal(await hasMiddleWords(), true);
      await toggleMax(false);
    }

    // DOCX-25 revision review and individual native resolutions.
    {
      const name = 'docx-25-relief-valve-review.docx';
      const surface = '.document-body';
      const contents = () => evaluate(`${ui(surface)}.textContent`);
      const marker = id => `[data-word-revision="${id}"]`;
      const menu = label => `[role=menuitem][aria-label="${label}"]`;
      const displayMode = '[aria-label="修订显示"]';
      const reviewTab = '[role=tab][aria-label="审阅"]';
      const projected = mode => until(() => evaluate(`
        ${ui(surface)}?.dataset.wordReviewMode === ${JSON.stringify(mode)}
        && Boolean(${ui(surface + ' .office-page[data-document-page="2"]')})`), 'the two-page ' + mode + ' DOCX projection has mounted');
      const chooseMode = async (label, mode) => {
        await hit('open review display modes', displayMode + ':not(:disabled)');
        await hit('display ' + mode, menu(label));
        await projected(mode);
      };
      const paragraphText = value => evaluate(`Array.from(${ui(surface)}.querySelectorAll('[data-paragraph]')).some(node =>
        node.textContent === ${JSON.stringify(value)})`);
      const exportSaved = async id => {
        const path = join(project, 'review-reopened.docx');
        copyFileSync(join(project, name), path);
        const opened = await host.runtime.dispatch('document.open', { workspace: workspace.id, path });
        assert.notEqual(opened.id, id);
        const state = (await host.runtime.dispatch('document.preview', { id: opened.id })).content.word;
        assert.equal(state.revisions.some(item => ['410', '411'].includes(item.id)), false);
        assert.equal(state.comments[0].text, 'Keep the signed card with the inspection photographs.');
        assert.ok(state.revisions.some(item => item.type === 'insert' && item.text === ' daily'));
      };
      await resize(1536, 960);
      await openOffice(name, '.office-page');
      await projected('markup');
      await chooseMode('最终稿', 'final');
      assert.equal(await paragraphText('Joined instruction begins and ends at the isolation seal.'), true);
      assert.ok((await contents()).includes('Midday window 11:45') && !(await contents()).includes('Dawn window'));
      assert.ok((await contents()).includes('Added downstream inspection') && !(await contents()).includes('Retired bypass entry'));
      assert.equal(await evaluate(`${ui('p[data-paragraph]')}?.closest('.office-page')?.dataset.documentPage`), '1');
      passed('DOCX-R061');

      await chooseMode('原稿', 'original');
      assert.equal(await paragraphText('Route instruction begins and ends beside the status lamp.'), true);
      assert.ok((await contents()).includes('Dawn window 06:10') && !(await contents()).includes('Midday window'));
      assert.ok((await contents()).includes('Retired bypass entry') && !(await contents()).includes('Added downstream inspection'));
      passed('DOCX-R062');

      await chooseMode('标记视图', 'markup');
      const stableText = await contents();
      const css = selector => evaluate(`(() => {
        const mark = ${ui(selector)};
        const css = getComputedStyle(mark);
        return { visible: mark.dataset.wordRevisionVisible, color: css.color, decoration: css.textDecorationLine, caption: mark.title };
      })()`);
      const deletion = await css(marker('410'));
      const insertion = await css(marker('411'));
      assert.match(deletion.decoration, /line-through/u);
      assert.match(insertion.decoration, /underline/u);
      assert.match(deletion.caption, /Marta Chen/u);
      assert.match(insertion.caption, /Luis Reed/u);
      assert.equal(await evaluate(`${ui(marker('412'))}?.parentElement.textContent.trim()`), 'Joined instruction begins');
      assert.equal(await evaluate(`${ui(marker('413'))}?.closest('tr').textContent.includes('Added downstream inspection')`), true);
      assert.equal(await evaluate(`${ui(marker('417'))}?.textContent`), 'signal plate');
      passed('DOCX-R063');
      assert.notEqual(deletion.color, insertion.color);
      await hit('switch DOCX to edit mode', 'button.document-mode[aria-label="编辑"]');
      await hit('show Word review ribbon', reviewTab);
      await hit('open per-author marking controls', 'button[aria-label="修订作者"]:not(:disabled)');
      const authors = '.office-word-review-authors';
      await until(() => evaluate(`Boolean(${ui(authors + ' input[type="checkbox"]')})`), 'author checklist is ready');
      const marta = `${ui(authors)}.querySelectorAll('label')`;
      await evaluate(`Array.from(${marta}).find(label => label.textContent === 'Marta Chen').querySelector('input').click()`);
      assert.equal((await css(marker('410'))).visible, 'false');
      assert.equal((await css(marker('412'))).visible, 'false');
      assert.equal((await css(marker('411'))).visible, 'true');
      assert.equal(await contents(), stableText);
      passed('DOCX-E250');
      await evaluate(`Array.from(${marta}).find(label => label.textContent === 'Marta Chen').querySelector('input').click()`);
      const color = authors + ' input[aria-label="Marta Chen · 标记颜色"]';
      await evaluate(`(() => {
        const input = ${ui(color)};
        input.value = '#7032a1';
        input.dispatchEvent(new Event('input', { bubbles: true }));
      })()`);
      assert.equal((await css(marker('410'))).color, 'rgb(112, 50, 161)');
      assert.equal((await css(marker('412'))).color, 'rgb(112, 50, 161)');
      assert.equal((await css(marker('411'))).color, insertion.color);
      await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
      await chooseMode('最终稿', 'final');
      await chooseMode('标记视图', 'markup');
      assert.equal((await css(marker('410'))).color, 'rgb(112, 50, 161)');
      assert.equal((await css(marker('411'))).color, insertion.color);
      passed('DOCX-E251');

      const tracking = 'button[aria-label="修订"][aria-pressed]';
      await hit('enable Word tracking for a later edit', tracking + '[aria-pressed="false"]');
      const id = await activeDocument();
      const state = async () => (await host.runtime.dispatch('document.preview', { id })).content.word;
      await until(async () => (await state()).trackChanges && await evaluate(`Boolean(${ui(tracking + '[aria-pressed="true"]')})`),
        'file settings and ribbon both confirm change tracking');
      await evaluate(`Array.from(${ui(surface)}.querySelectorAll('p[data-inline-editable]')).find(node =>
        node.textContent === 'Log each verified reading.').dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))`);
      const inline = surface + ' textarea';
      await until(() => evaluate(`Boolean(${ui(inline)})`), 'tracked text editor opens on the untouched paragraph');
      await evaluate(`(() => {
        const editor = ${ui(inline)};
        editor.value = 'Log each verified reading daily.';
        editor.dispatchEvent(new Event('input', { bubbles: true }));
        editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
      })()`);
      await until(async () => (await state()).revisions.some(item => item.type === 'insert' && item.text === ' daily')
        && await evaluate(`Array.from(${ui(surface)}.querySelectorAll('[data-word-revision]')).some(mark => mark.textContent === ' daily')`),
        'subsequent text writes a native insertion and the page reflects the saved revision');
      passed('DOCX-E252');

      async function resolve(label, revisionId, targetId) {
        await until(() => evaluate(`Boolean(${ui(marker(targetId))})`), 'the exact revision is selectable');
        await evaluate(`${ui(marker(targetId))}.scrollIntoView({ block: 'center' })`);
        await mouseClick(marker(targetId));
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
        await hit('open ' + label, `button[aria-label="${label}"]:not(:disabled)`);
        const form = '.form-popover';
        const select = form + ' select[aria-label="修订"]';
        await until(() => evaluate(`Boolean(${ui(select)})`), 'individual revision form');
        assert.equal(await evaluate(`${ui(select)}.value`), revisionId);
        await hit('apply ' + label, form + ' button[type="submit"]');
        await waitForForm();
        await until(async () => !(await state()).revisions.some(item => item.id === revisionId)
          && await evaluate(`!${ui(marker(revisionId))}`), 'the exact revision disappears from the native document and the page');
      }
      await resolve('接受修订', '411', '411');
      assert.ok((await state()).revisions.some(item => item.id === '410'));
      assert.ok((await contents()).includes('Midday window 11:45'));
      passed('DOCX-E253');
      await resolve('拒绝修订', '410', '410');
      assert.ok((await contents()).includes('Dawn window 06:10') && (await contents()).includes('Midday window 11:45'));
      passed('DOCX-E254');
      await saveDocument();
      await exportSaved(id);
      if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-25-desktop-review.docx'));
      await shot('checklist-docx-review-modes');
      await toggleMax(false);
      await resize(1280, 900);
    }


    // DOCX-26 author batches, source selections and paired moves.
    {
      const name = 'docx-26-tide-gate-revision-batches.docx';
      const surface = '.document-body';
      const marker = id => `[data-word-revision="${id}"]:not([data-word-revision-badge])`;
      const menu = label => `[role=menuitem][aria-label="${label}"]`;
      const action = label => `button[aria-label="${label}"]:not(:disabled)`;
      const reviewTab = '[role=tab][aria-label="审阅"]';
      const group = id => `[data-word-move-group="${id}"]`;
      await resize(1536, 960);
      await openOffice(name, '.office-page[data-document-page="2"]');
      await hit('edit the tracked DOCX', 'button.document-mode[aria-label="编辑"]');
      await hit('open the review ribbon', reviewTab);
      const id = await activeDocument();
      const state = async () => (await host.runtime.dispatch('document.preview', { id })).content.word;
      const pending = async () => (await state()).revisions.map(item => item.id).sort();
      const initial = ['610','611','612','613','614','621','623','632','637'];
      assert.deepEqual(await pending(), initial);
      const status = () => host.runtime.dispatch('document.status', { id });
      const ready = (ids, evidence, description) => until(async () => JSON.stringify(await pending()) === JSON.stringify(ids)
        && await evaluate(evidence), description);
      const undo = async () => {
        await hit('undo one native revision action', '.office-quick-actions ' + action('撤销'));
        await ready(initial, 'Boolean(' + ui(marker('610')) + ') && Boolean(' + ui(marker('613')) + ')'
          + ' && Boolean(' + ui(marker('623')) + ')', 'one undo restores all source marks and the second page');
      };

      const beforeAuthor = (await status()).revision;
      await hit('list the exact revision authors and logical counts', action('按作者接受修订'));
      await until(() => evaluate('Boolean(' + ui(menu('marta chen · 1')) + ')'), 'case-distinct authors are independent');
      await hit('accept the three changes by Marta Chen', menu('Marta Chen · 3'));
      await ready(['611','613','614','632','637'], '!' + ui(marker('610')) + ' && !' + ui(marker('621')),
        'author accept removes only the exact author and both sides of her move');
      assert.equal((await status()).revision, beforeAuthor + 1);
      assert.equal((await state()).comments[0].text, 'Match this card to the calibration record before filing.');
      passed('DOCX-E255');
      await undo();

      const firstSelector = marker('611');
      const lastSelector = marker('613');
      await evaluate(`(() => {
        const first = ${ui(firstSelector)};
        const last = ${ui(lastSelector)};
        const selection = window.getSelection();
        selection.setBaseAndExtent(last.firstChild, 8, first.firstChild, 0);
        const bounds = first.getBoundingClientRect();
        first.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0, clientX: bounds.x + 1, clientY: bounds.y + 1 }));
      })()`);
      const beforeSelection = (await status()).revision;
      await hit('show the changes intersecting a reversed two-paragraph selection', action('拒绝选区修订'));
      await hit('reject the three intersecting revisions', menu('拒绝 3 条修订'));
      await ready(['610','614','621','623','632','637'], '!' + ui(marker('611')) + ' && !' + ui(marker('613')) + ' && Boolean(' + ui(marker('610')) + ')',
        'touching the previous mark leaves it pending and partially selected text is restored as whole changes');
      assert.equal((await status()).revision, beforeSelection + 1);
      assert.ok((await evaluate(ui(surface) + '.textContent')).includes('Use the west access door.'));
      passed('DOCX-E256');
      await undo();

      async function navigate(side, page, revision) {
        await hit('show both locations in the paired move list', action('成组处理移动'));
        await hit('locate the ' + side, group('632') + ' ' + action(side === 'source' ? '定位移动来源' : '定位移动目标'));
        const match = marker(revision) + '[data-word-revision-located]';
        await until(() => evaluate(`${ui(match)}?.closest('[data-document-page]')?.dataset.documentPage === ${JSON.stringify(page)}`),
          'the tracked move location is highlighted on page ' + page);
      }
      await navigate('source', '1', '632');
      await navigate('destination', '2', '637');
      await hit('open both native move groups', action('成组处理移动'));
      await hit('accept the complete inline move', group('621') + ' ' + action('接受整组移动'));
      await ready(['610','611','612','613','614','632','637'], '!' + ui(marker('621')) + ' && !' + ui(marker('623')),
        'accepting the inline move removes source and destination marks together');
      await hit('open the remaining move group', action('成组处理移动'));
      await hit('reject the complete paragraph move', group('632') + ' ' + action('拒绝整组移动'));
      await ready(['610','611','612','613','614'], '!' + ui(marker('632')) + ' && !' + ui(marker('637')),
        'rejecting the paragraph move restores only its source wording');
      const paragraph = text => (stateValue => stateValue.blocks.filter(item => item.type === 'paragraph' && item.text.includes(text)));
      assert.equal(paragraph('the counterweight transfer')(await state()).length, 1);
      assert.equal(paragraph('Photograph the handwheel')(await state()).length, 1);
      await saveDocument();
      const data = readFileSync(join(project, name));
      const xml = Buffer.from(unzipSync(data)['word/document.xml']).toString();
      assert.doesNotMatch(xml, /<w:move(?:From|To)/u);
      const reopened = join(project, 'review-batches-reopened.docx');
      copyFileSync(join(project, name), reopened);
      const newDoc = await host.runtime.dispatch('document.open', { workspace: workspace.id, path: reopened });
      const loaded = (await host.runtime.dispatch('document.preview', { id: newDoc.id })).content.word;
      assert.equal(loaded.revisions.filter(item => item.pairedRevisionId).length, 0);
      assert.equal(loaded.comments[0].text, 'Match this card to the calibration record before filing.');
      if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-26-desktop-moves.docx'));
      await shot('checklist-docx-26-revision-batches');
      passed('DOCX-E257');
      await toggleMax(false);
      await resize(1280, 900);
    }

    // DOCX-27 comment threads and source anchors.
    {
      const name = 'docx-27-spillway-relay-comment-threads.docx';
      const pane = '.word-comments';
      const paper = page => `.office-page[data-document-page="${page}"]`;
      const action = label => `button[aria-label="${label}"]:not(:disabled)`;
      const card = id => `[data-word-comment-thread="${id}"]`;
      const marker = id => `[data-word-comment-marker="${id}"]:not([hidden])`;
      const select = id => hit('locate comment ' + id, `[data-word-comment-locate="${id}"]`);
      const active = id => card(id) + '[data-word-comment-active="true"]';
      const assertActive = id => until(() => evaluate(`Boolean(${ui(active(id))})`), 'active Word comment ' + id);
      const next = () => hit('locate next source comment', pane + ' ' + action('下一条批注'));
      const previous = () => hit('locate previous source comment', pane + ' ' + action('上一条批注'));
      const filter = label => hit('show comments filter ' + label, pane + ' ' + action(label));
      const highlightText = () => evaluate(`Array.from(CSS.highlights.get('word-comment-selected') || [], mark => {
        const range = document.createRange();
        range.setStart(mark.startContainer, mark.startOffset);
        range.setEnd(mark.endContainer, mark.endOffset);
        return range.toString();
      })`);
      await resize(1536, 960);
      await openOffice(name, paper(2));
      await hit('show one Word page at a time', '.page-mode-controls button:nth-child(2)');
      await hit('open read-only comments', '.document-reading-controls ' + action('批注窗格'));
      const cardIds = () => evaluate(`Array.from(document.querySelectorAll('[data-word-comment-thread]'), card => card.dataset.wordCommentThread)`);
      assert.deepEqual(await cardIds(), ['42', '90']);
      await filter('全部');
      assert.deepEqual(await cardIds(), ['42', '14', '90', '7']);
      await next();
      await assertActive('42');
      assert.deepEqual(await highlightText(), ['blue relay card and read back the signed waybill']);
      await next();
      await assertActive('14');
      assert.deepEqual(await highlightText(), ['the signed waybill at the service desk']);
      await next();
      await assertActive('90');
      await until(() => evaluate(`!${ui(paper(2))}.hidden && ${ui(paper(1))}.hidden`), 'navigation jumps from page one to page two');
      await next();
      await assertActive('7');
      assert.deepEqual(await highlightText(), ['confirm the guard lock', 'before applying power']);
      await previous();
      await assertActive('90');
      passed('DOCX-E249');
      await select('42');
      await until(() => evaluate(`!${ui(paper(1))}.hidden && ${ui(paper(2))}.hidden && ${ui(marker('42'))}.getAttribute('aria-pressed') === 'true'`),
        'comment card scrolls to its visible range on page one');
      await hit('show continuous Word pages', '.page-mode-controls button:first-child');
      await select('90');
      await until(() => evaluate(`!${ui(paper(1))}.hidden && !${ui(paper(2))}.hidden && ${ui(marker('90'))}.getAttribute('aria-pressed') === 'true'`),
        'comment card keeps the correct anchor in continuous preview');
      assert.deepEqual(await highlightText(), ['the sealed bypass switch']);
      await hit('use the original margin marker', marker('42'));
      await assertActive('42');
      passed('DOCX-R064');
      await shot('checklist-docx-27-read-comments');

      await hit('edit the DOCX while the thread pane is open', '.document-mode[aria-label="编辑"]');
      await hit('open the Word review ribbon', '[role=tab][aria-label="审阅"]');
      const id = await activeDocument();
      const comments = async () => (await host.runtime.dispatch('document.preview', { id })).content.word.comments;
      const selected = '[data-paragraph="word:para:27000105"]';
      await evaluate(`(() => {
        const paragraph = ${ui(selected)};
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
        const at = target => {
          walker.currentNode = paragraph;
          while (walker.nextNode()) {
            const node = walker.currentNode;
            if (target <= node.length) return [node, target];
            target -= node.length;
          }
          throw new Error('Word comment selection is outside its source paragraph');
        };
        const range = window.getSelection();
        range.setBaseAndExtent(...at(65), ...at(30));
        const bounds = paragraph.getBoundingClientRect();
        paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0, clientX: bounds.x + 1, clientY: bounds.y + 1 }));
      })()`);
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      await hit('annotate the selected text across Word runs', action('新建批注'));
      const note = 'Check the spoken relay and waybill wording.';
      await evaluate(`(() => {
        const form = ${ui('.form-popover form')};
        const field = form.querySelector('textarea');
        field.value = ${JSON.stringify(note)};
        field.dispatchEvent(new Event('input', { bubbles: true }));
        form.requestSubmit();
      })()`);
      await waitForForm();
      await assertActive('91');
      const root = (await comments()).find(comment => comment.id === '91');
      assert.deepEqual([root.startOffset, root.endOffset, root.text], [30, 65, note]);
      assert.deepEqual(await highlightText(), ['relay card and read back the signed']);
      passed('DOCX-E244');

      await select('42');
      const input = card('42') + ' textarea';
      const reply = 'I checked the release sheet identifier against the register.';
      await evaluate(`${ui(input)}.value = ${JSON.stringify(reply)}; ${ui(input)}.dispatchEvent(new Event('input', { bubbles: true }));`);
      await hit('send a reply inside the selected thread', card('42') + ' ' + action('发送回复'));
      await until(async () => (await comments()).some(comment => comment.replyToCommentId === '42' && comment.text === reply)
        && await evaluate(`Boolean(${ui('[data-word-comment-reply="92"]')})`), 'native reply appears under its parent');
      passed('DOCX-E245');
      await hit('resolve just the selected thread', '[data-word-comment-resolve="42"]');
      await until(async () => (await comments()).find(comment => comment.id === '42').resolved
        && await evaluate(`${ui(card('42'))}.textContent.includes('已解决')`), 'the selected thread becomes resolved');
      await filter('未解决');
      assert.deepEqual(await cardIds(), ['91', '90']);
      passed('DOCX-E246');
      await filter('全部');
      await select('14');
      await hit('reopen the other resolved thread', '[data-word-comment-resolve="14"]');
      await until(async () => !(await comments()).find(comment => comment.id === '14').resolved
        && await evaluate(`Boolean(${ui(card('14') + ' textarea')})`), 'the reopened thread accepts replies again');
      passed('DOCX-E247');

      await select('42');
      await hit('open the individual reply deletion action', '[data-word-comment-reply="43"] ' + action('删除回复'));
      await hit('confirm deleting that reply', '[role=menuitem][aria-label="删除回复"]');
      await until(async () => {
        const current = await comments();
        return !current.some(comment => comment.id === '43') && current.find(comment => comment.id === '44')?.replyToCommentId === '42';
      }, 'deleting one reply keeps the root and its sibling');
      await hit('undo deleting the individual reply', '.office-quick-actions ' + action('撤销'));
      await until(async () => (await comments()).some(comment => comment.id === '43'), 'native undo restores the single reply');
      await hit('open the thread deletion action', card('42') + ' ' + action('删除批注线程'));
      await hit('confirm deleting that thread', '[role=menuitem][aria-label="删除批注线程"]');
      const remaining = c => !['42', '43', '44', '92'].some(removed => c.some(comment => comment.id === removed))
        && c.find(comment => comment.id === '18')?.replyToCommentId === '14'
        && c.find(comment => comment.id === '90')?.durableId === '7D27005A';
      await until(async () => remaining(await comments()) && !(await evaluate(`Boolean(${ui(card('42'))})`)), 'only the selected thread and its replies are removed');
      await hit('undo deleting the thread in a single native step', '.office-quick-actions ' + action('撤销'));
      await until(async () => (await comments()).some(comment => comment.id === '92'), 'native undo restores the reply and the whole thread');
      await hit('redo deleting the thread in a single native step', '.office-quick-actions ' + action('重做'));
      await until(async () => remaining(await comments()), 'native redo removes the same thread');
      await saveDocument();
      const reopened = join(project, 'word-comments-reopened.docx');
      copyFileSync(join(project, name), reopened);
      const reopenedDoc = await host.runtime.dispatch('document.open', { workspace: workspace.id, path: reopened });
      assert.ok(remaining((await host.runtime.dispatch('document.preview', { id: reopenedDoc.id })).content.word.comments));
      if (savedChecklistSamples) copyFileSync(reopened, join(savedChecklistSamples, 'docx-27-desktop-saved.docx'));
      await select('14');
      await shot('checklist-docx-27-edit-comments');
      passed('DOCX-E248');
      await toggleMax(false);
      await resize(1280, 900);
    }

    // DOCX-28 compare independent snapshots and merge only the chosen differences.
    {
      const source = 'docx-28-auxiliary-relay-original.docx';
      const revised = 'docx-28-auxiliary-relay-revised.docx';
      const sourceBytes = readFileSync(join(project, source));
      const revisedBytes = readFileSync(join(project, revised));
      const dialog = '.word-compare-dialog[open]';
      const change = id => dialog + ' [data-word-compare-change="word-change-' + id + '"]';
      const action = title => 'button[aria-label="' + title + '"]';
      const expected = ['text', 'text', 'insert-paragraph', 'delete-paragraph', 'run-format', 'paragraph-format', 'text'];
      const changes = () => evaluate(`Array.from(document.querySelectorAll('${dialog} [data-word-compare-change]'), item => item.dataset.kind)`);
      const choose = async toolbar => {
        await hit('open the Word comparison source picker', toolbar + ' ' + action('比对 DOCX'));
        await waitForFolder(project);
        const candidate = pickerRow(join(project, revised));
        await until(() => evaluate(`Boolean(${candidate})`), 'the revised DOCX is available in the workspace');
        await evaluate(`${candidate}.click(); ${pickerButton('确认')}.click()`);
        await until(async () => JSON.stringify(await changes()) === JSON.stringify(expected), 'the Word comparison shows seven independent changes');
      };
      await resize(1536, 960);
      await openOffice(source, '.office-page[data-document-page="2"]');
      await choose('.document-reading-controls');
      const id = await activeDocument();
      const located = () => evaluate(`Array.from(document.querySelectorAll('${dialog} mark[data-active="true"]'), mark => mark.textContent)`);
      await hit('locate the second difference in the same paragraph', change(2) + ' [data-word-compare-locate]');
      assert.deepEqual(await located(), ['blue', 'green']);
      await hit('locate the changed value in the two-page Word table', change(7) + ' [data-word-compare-locate]');
      assert.deepEqual(await located(), ['SR-18', 'SR-27']);
      const unit = dialog + ' select[aria-label="比对粒度"]';
      await valueOf(unit, 'character');
      await until(async () => (await changes()).length > expected.length, 'character comparison splits the word-level differences');
      await valueOf(unit, 'word');
      await until(async () => (await changes()).length === expected.length, 'word grouping restores exact terminology changes');
      assert.equal(await evaluate(`${ui(dialog + ' ' + action('合并所选差异'))}.disabled`), true);
      assert.deepEqual(readFileSync(join(project, source)), sourceBytes);
      assert.deepEqual(readFileSync(join(project, revised)), revisedBytes);
      await shot('checklist-docx-28-compare');
      await hit('close the read-only Word comparison', dialog + ' ' + action('关闭比对'));
      passed('DOCX-E258');

      await hit('edit the original DOCX to select changes for merge', '.document-mode[aria-label="编辑"]');
      await hit('switch to the review ribbon', '[role="tab"][aria-label="审阅"]');
      await choose('.office-ribbon-body');
      await hit('select only the new time', change(1) + ' input[type="checkbox"]');
      await hit('select only the changed character format', change(5) + ' input[type="checkbox"]');
      assert.equal(await evaluate(`document.querySelectorAll('${dialog} [data-word-compare-change] input:checked').length`), 2);
      await hit('merge only the two selected DOCX differences', dialog + ' ' + action('合并所选差异') + ':not(:disabled)');
      const word = async () => (await host.runtime.dispatch('document.preview', { id })).content.word;
      const schedule = word => word.blocks.find(block => block.id === 'word:para:28A00005');
      await until(async () => !(await evaluate(`Boolean(${ui(dialog)})`)) && schedule(await word()).text.includes('08:15, then file the blue'),
        'merged time refreshes the original Word preview and the unselected color stays blue');
      const content = await word();
      const emphasis = content.blocks.find(block => block.id === 'word:para:28A0000C').runs.find(run => run.text === 'Incoming operator initials');
      assert.ok(emphasis.bold && emphasis.italic);
      assert.deepEqual(content.revisions.map(revision => [revision.id, revision.author]), [['278', 'Dara Voss']]);
      assert.equal(content.blocks.find(block => block.type === 'table').rows[1].cells[1].blocks[0].text, 'SR-18');
      await hit('undo the selected merge', '.office-quick-actions ' + action('撤销') + ':not(:disabled)');
      await until(async () => schedule(await word()).text.includes('07:30, then file the blue'), 'one undo restores the original time and format');
      await hit('redo the exact native merge', '.office-quick-actions ' + action('重做') + ':not(:disabled)');
      await until(async () => schedule(await word()).text.includes('08:15, then file the blue'), 'native redo reapplies the same chosen differences');
      await saveDocument();
      const fresh = join(project, 'word-comparison-reopened.docx');
      copyFileSync(join(project, source), fresh);
      const copy = await host.runtime.dispatch('document.open', { workspace: workspace.id, path: fresh });
      const saved = (await host.runtime.dispatch('document.preview', { id: copy.id })).content.word;
      assert.match(schedule(saved).text, /08:15, then file the blue/u);
      assert.deepEqual(readFileSync(join(project, revised)), revisedBytes);
      if (savedChecklistSamples) copyFileSync(fresh, join(savedChecklistSamples, 'docx-28-desktop-saved.docx'));
      await shot('checklist-docx-28-merge');
      passed('DOCX-E259');
      await toggleMax(false);
      await resize(1280, 900);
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

    // Embedded Word fonts and authored paragraph flow.
    {
      const name = 'docx-14-embedded-font-and-paragraph-flow.docx';
      await openOffice(name, '.office-page[data-document-page="3"]');
      await hit('measure the original Word paper', '.word-zoom-controls button[aria-label="原始大小"]');
      await until(() => evaluate(ui('.office-page') + '?.style.zoom === "1"'), 'Word uses the physical paper width');
      const font = await evaluate(`(() => {
        const paper = ${ui('.office-page')};
        const runs = Array.from(paper.querySelectorAll('.word-run')).filter(run => run.textContent.startsWith('iiiiiiii'));
        const canvas = document.createElement('canvas').getContext('2d');
        return { size: [paper.offsetWidth, paper.offsetHeight],
          faces: Array.from(document.fonts).filter(face => face.loaded && face.status === 'loaded' && face.family.includes('mokrew Word Font')).length,
          runs: runs.map(run => {
            const range = document.createRange();
            range.selectNodeContents(run);
            const style = getComputedStyle(run);
            canvas.font = style.fontSize + ' ' + style.fontFamily;
            return { family: style.fontFamily, size: parseFloat(style.fontSize), length: run.textContent.length,
              advance: canvas.measureText(run.textContent).width,
              lines: new Set(Array.from(range.getClientRects(), rect => Math.round(rect.top))).size };
          }) };
      })()`);
      assert.deepEqual(font.size, [504, 600]);
      assert.equal(font.faces, 4);
      assert.ok(Math.abs(font.runs[0].size - 18) < .01, JSON.stringify(font));
      passed('DOCX-R029');
      assert.match(font.runs[0].family, /mokrew Word Font/u);
      assert.ok(Math.abs(font.runs[0].advance - (font.runs[0].size * .6 * font.runs[0].length)) < 2);
      assert.deepEqual(font.runs.map(run => run.lines), [2, 1]);
      passed('DOCX-R030');
      const paragraph = label => `(Array.from(document.querySelectorAll('.office-page p')).find(node => node.textContent.startsWith(${JSON.stringify(label)})))`;
      const onPage = label => evaluate(paragraph(label) + '?.closest(".office-page")?.dataset.documentPage');
      const select = async label => {
        await until(() => evaluate(`(() => {
          const p = ${paragraph(label)};
          if (!p?.hasAttribute('data-inline-editable')) return false;
          p.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
          return p.classList.contains('office-active-object');
        })()`), 'select the editable Word paragraph ' + label);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      assert.equal(await onPage('BAY CHECK 16'), '2');
      for (const suffix of ['A', 'B', 'C']) assert.equal(await onPage('HANDOFF CHAIN ' + suffix), '3');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('native Word layout ribbon', '[role=tab][aria-label="布局"]');
      await select('HANDOFF CHAIN A');
      await hit('disable the first paragraph’s keep-with-next flag', 'button[aria-label="与下段同页"][aria-pressed=true]:not(:disabled)');
      await until(async () => await onPage('HANDOFF CHAIN A') === '2' && await onPage('HANDOFF CHAIN B') === '3', 'turning off the native flag reflows the paragraph independently');
      passed('DOCX-R037');
      await hit('native paragraph controls', '[role=tab][aria-label="开始"]');
      await select('HANDOFF CHAIN B');
      await hit('Word allows editing spacing on the selected paragraph', 'button[aria-label="缩进与段距"]:not(:disabled)');
      await evaluate(`(() => {
        const before = ${ui('.form-popover input[aria-label="段前（pt）"]')};
        const after = ${ui('.form-popover input[aria-label="段后（pt）"]')};
        before.value = '7.5'; after.value = '16.25'; before.form.requestSubmit();
      })()`);
      await waitForForm();
      await until(() => evaluate(`(() => { const p = ${paragraph('HANDOFF CHAIN B')};
        return p?.style.marginTop === '7.5pt' && p.style.marginBottom === '16.25pt' })()`), 'authored before and after spacing appears in the paper view');
      await saveDocument();
      const edited = unzipSync(readFileSync(join(project, name)));
      assert.match(Buffer.from(edited['word/document.xml']).toString(), /w:before="150"[^>]*w:after="325"|w:after="325"[^>]*w:before="150"/u);
      passed('DOCX-E085', 'DOCX-E086');
      await shot('checklist-docx-embedded-font-and-paragraph-flow');
      await toggleMax(false);
    }
    // End of embedded Word font checks.

    // DOCX-31-IMPOSITION-BEGIN
    // DOCX-31 catalogue and paper imposition using source pages with visible native folios.
    {
      const name = 'docx-31-yard-switchgear-booklet.docx';
      const reverse = 'comparison-31-native-book-fold-reverse.docx';
      const preview = '.word-print-preview[open]';
      const sheet = preview + ' .word-print-sheet > .word-print-paper';
      const thumb = preview + ' .word-print-thumbnail';
      const paperMode = preview + ' [data-word-print-layout]';
      const bookBinding = preview + ' [data-word-print-binding]';
      const thumbSize = preview + ' [data-word-print-thumb-size]';
      const finish = preview + ' [data-word-print-export-pdf]';
      const ready = () => evaluate(`Boolean(${ui(finish)}) && !${ui(finish)}.disabled`);
      const markers = ['CEDAR', 'SPRUCE', 'POPLAR', 'WILLOW', 'BIRCH', 'MAPLE'];
      const folios = ['vii', 'viii', 'ix', '31', '32', '33'];
      const plan = () => evaluate(`[...document.querySelectorAll(${JSON.stringify(sheet)})].map(side => ({
        label: side.dataset.wordPrintLabel,
        dimensions: [parseFloat(side.style.inlineSize) * .75, parseFloat(side.style.blockSize) * .75].map(Math.round),
        face: side.dataset.wordPrintFace || '',
        sources: side.dataset.wordPrintOutputSide
          ? [...side.querySelectorAll(':scope > [data-word-print-source]')].map(slot => Number(slot.dataset.wordPrintSource) || null)
          : [Number(side.dataset.wordPrintPage)],
        slots: [...side.querySelectorAll('.office-page')].map(page => [
          [...page.querySelectorAll('p')].find(paragraph => paragraph.textContent.startsWith('PANEL '))?.textContent.slice(6),
          page.querySelector('[data-word-page-field="PAGE"]')?.textContent,
        ]),
      }))`);
      const expectSides = async (sources, labels, dimensions, face = false) => {
        await until(async () => await ready() && JSON.stringify((await plan()).map(side => side.sources)) === JSON.stringify(sources),
          'Word print plan arranges the selected logical pages on the expected physical surfaces');
        assert.deepEqual(await plan(), sources.map((pages, index) => ({
          label: labels[index], dimensions, face: face ? index % 2 ? 'back' : 'front' : '',
          sources: pages, slots: pages.filter(Boolean).map(page => [markers[page - 1], folios[page - 1]]),
        })));
      };
      const thumbWidth = () => evaluate(`${ui(thumb + ' .word-print-thumbnail-frame')}.getBoundingClientRect().width`);
      const clickPrintPreview = () => hit('open Word print preview from the reading toolbar',
        '.document-reading-controls [aria-label="打印预览"]');
      const setRange = async value => {
        await valueOf(preview + ' [data-word-print-scope]', 'range');
        await evaluate(`(() => {
          const range = ${ui(preview + ' [data-word-print-range]')};
          range.value = ${JSON.stringify(value)};
          range.dispatchEvent(new Event('input'));
        })()`);
      };
      const capture = async (mode, labels, dimension) => {
        await evaluate(`(() => {
          window.__wordImpositionPdf = undefined;
          const original = URL.createObjectURL;
          const click = HTMLAnchorElement.prototype.click;
          const files = new Map();
          URL.createObjectURL = function(blob) {
            const url = original.call(this, blob);
            if (blob.type === 'application/pdf') files.set(url, blob);
            return url;
          };
          HTMLAnchorElement.prototype.click = function() {
            const blob = files.get(this.href);
            if (!blob || !this.download.endsWith('.pdf')) return click.call(this);
            URL.createObjectURL = original;
            HTMLAnchorElement.prototype.click = click;
            const data = new FileReader();
            data.addEventListener('load', () => { window.__wordImpositionPdf = data.result.split(',')[1] });
            data.readAsDataURL(blob);
          };
        })()`);
        await click(finish);
        await until(() => evaluate('Boolean(window.__wordImpositionPdf)'), 'Word paper export generates native PDF bytes');
        const bytes = Buffer.from(await evaluate('window.__wordImpositionPdf'), 'base64');
        assert.ok(bytes.subarray(0, 5).equals(Buffer.from('%PDF-')));
        const { parsePdfDocumentModel } = await import(pathToFileURL(join(tree,
          'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentModel.js')).href);
        const { extractPdfPageLabels } = await import(pathToFileURL(join(tree,
          'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfPageLabelStructure.js')).href);
        const pdf = parsePdfDocumentModel(bytes);
        const pages = pdf.getPages();
        assert.equal(pages.length, labels.length);
        assert.deepEqual((extractPdfPageLabels(pdf).pageLabels.length ? extractPdfPageLabels(pdf).pageLabels.map(page => page.label)
          : pages.map((_, index) => String(index + 1))), labels);
        assert.deepEqual(pages.map(({ mediaBox }) => {
          const [left, bottom, right, top] = mediaBox;
          return [right - left, top - bottom].map(Math.round);
        }), labels.map(() => dimension));
        const directory = process.env.MOKREW_WORD_IMPOSITION_PDFS;
        if (directory) {
          mkdirSync(directory, { recursive: true });
          writeFileSync(join(directory, mode + '.pdf'), bytes);
        }
      };
      const portrait = [612, 792];
      const landscape = [792, 612];
      const left = [[null,1], [2,null], [6,3], [4,5]];
      const right = [[1,null], [null,2], [3,6], [5,4]];
      const one = [[1], [2], [3], [4], [5], [6]];
      const bookletLabels = ['1F', '1B', '2F', '2B'];
      await resize(1536, 960);
      await openOffice(name, '.office-page[data-document-page="6"]');
      await clickPrintPreview();
      await expectSides(one, folios, portrait);
      await until(() => evaluate(`Boolean(${ui(thumb + ' .word-print-thumbnail-paper .office-page')})`),
        'visible thumbnail contains the actual Word page');
      const raw = await plan();
      assert.equal(await thumbWidth(), 100);
      await valueOf(thumbSize, '64');
      await until(async () => await thumbWidth() === 64, 'small thumbnail width applied');
      await valueOf(thumbSize, '144');
      await until(async () => await thumbWidth() === 144, 'large thumbnail width applied');
      assert.deepEqual(await plan(), raw, 'thumbnail scale changes do not replace the print paper plan');
      await evaluate(`${ui(thumb + '[data-word-print-thumbnail="0"]')}.focus()`);
      await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'ArrowDown', code: 'ArrowDown', windowsVirtualKeyCode: 40 });
      await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'ArrowDown', code: 'ArrowDown', windowsVirtualKeyCode: 40 });
      assert.equal(await evaluate('document.activeElement.dataset.wordPrintThumbnail'), '1');
      await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
      await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
      await until(() => evaluate(`${ui(thumb + '[data-word-print-thumbnail="1"]')}.getAttribute('aria-current') === 'page'
        && ${ui(preview + ' .word-print-sheets')}.scrollTop > 0`), 'keyboard activation scrolls to the chosen paper side');
      await valueOf(paperMode, 'booklet');
      await expectSides(left, bookletLabels, landscape, true);
      assert.ok(await evaluate(`${ui(preview + ' .word-print-duplex')}.textContent.includes('短边')`));
      await valueOf(thumbSize, '100');
      await click(thumb + '[data-word-print-thumbnail="0"]');
      await shot('checklist-docx-31-left-booklet');
      await capture('booklet-left', bookletLabels, landscape);
      await valueOf(bookBinding, 'right');
      await expectSides(right, bookletLabels, landscape, true);
      await capture('booklet-right', bookletLabels, landscape);
      await valueOf(bookBinding, 'left');
      await setRange('2,4-6');
      await expectSides([[6,2],[4,5]], ['1F','1B'], landscape, true);
      await capture('booklet-subset', ['1F','1B'], landscape);
      await valueOf(preview + ' [data-word-print-scope]', 'all');
      await valueOf(paperMode, 'two');
      await expectSides([[1,2],[3,4],[5,6]], ['1','2','3'], landscape);
      await capture('two-per-side', ['1','2','3'], landscape);
      await valueOf(paperMode, 'four');
      await expectSides([[1,2,3,4],[5,6,null,null]], ['1','2'], portrait);
      await capture('four-per-side', ['1','2'], portrait);
      await resize(640, 720);
      await until(() => evaluate(`getComputedStyle(${ui(preview + ' .word-print-preview-body')}).flexDirection === 'column'`),
        'the thumbnail rail stays usable in the narrow layout');
      await valueOf(thumbSize, '64');
      await until(async () => await thumbWidth() === 64, 'small thumbnails remain usable in the narrow layout');
      await click(thumb + '[data-word-print-thumbnail="1"]');
      await until(() => evaluate(`${ui(thumb + '[data-word-print-thumbnail="1"]')}.getAttribute('aria-current') === 'page'`),
        'narrow thumbnail selection highlights the active print side');
      await shot('checklist-docx-31-four-up-thumbnails');
      await resize(1536, 960);
      await valueOf(paperMode, 'single');
      await expectSides(one, folios, portrait);
      assert.deepEqual(await plan(), raw, 'returning to one-page print reuses the original logical pagination');
      await click(preview + ' [aria-label="关闭"]');
      await toggleMax(false);
      await openOffice(reverse, '.office-page[data-document-page="6"]');
      await clickPrintPreview();
      await expectSides(right, bookletLabels, landscape, true);
      assert.equal(await evaluate(`${ui(paperMode)}.value`), 'booklet');
      assert.equal(await evaluate(`${ui(bookBinding)}.value`), 'right');
      await click(preview + ' [aria-label="关闭"]');
      passed('DOCX-R069', 'DOCX-R072');
      await toggleMax(false);
      await resize(1280, 900);
    }
    // DOCX-31-IMPOSITION-END
    {
      const name = 'docx-32-river-gate-asset-register.docx';
      await evaluate(`(() => {
        const delegate = window.__docx32Fetch = window.fetch.bind(window);
        window.__docx32Assets = [];
        window.fetch = (url,init) => {
          const request = typeof init?.body === 'string' && init.body.startsWith('{') ? JSON.parse(init.body) : undefined;
          if (request?.action === 'document.resource') {
            const name = request.args.resource;
            window.__docx32Assets.push(name);
            const hits = window.__docx32Assets.filter(item=>item===name).length;
            if ((name === 'word/media/image62.png' && hits === 1) || (name === 'word/fonts/facet-101.odttf' && hits === 2)) {
              return Promise.resolve(new Response(JSON.stringify({error:'Synthetic one-page image failure'}),{
                status:503,headers:{'Content-Type':'application/json'},
              }));
            }
          }
          return delegate(url,init);
        };
      })()`);
      await resize(1536, 960);
      const paper = page => '.office-page[data-document-page="' + page + '"]';
      const pageNumber = '.page-controls input[type="number"]';
      const body = '.document-body[role="document"]';
      const inspect = () => evaluate(`(() => {
        const body = document.querySelector(${JSON.stringify(body)});
        const papers = [...body.querySelectorAll('.office-page[data-document-page]')];
        const assets = window.__docx32Assets;
        const live = papers.filter(page => page.querySelector('p[data-paragraph]'));
        return {
          physical: papers.length,
          attached: live.map(page => Number(page.dataset.documentPage)),
          labels: [0,41,61,82,122].map(index => papers[index].dataset.pageLabel),
          sizes: [0,41,61,82,122].map(index => [papers[index].style.inlineSize,papers[index].style.minBlockSize]),
          visible: papers.filter(page => page.querySelector('img[src]')?.naturalWidth).map(page=>Number(page.dataset.documentPage)),
          state: papers.map(page => page.dataset.wordPageAssets ?? ''),
          images: assets.filter(path => path.includes('/media/')).map(path => Number(path.match(/image([0-9]+)\.png/u)[1])),
          fonts: assets.filter(path => path.includes('facet-')).length,
          paintFonts: assets.filter(path => path.includes('facet-')).slice(123).map(path => Number(path.match(/facet-([0-9]+)/u)[1])),
          actualFaces: [...document.fonts].filter(face => face.family.includes('mokrew Word Font')).length,
          text: Array.from(live, paper => paper.innerText.match(/End of register record RG-([0-9]+)/u)?.[1]),
          extent: body.scrollHeight,
        };
      })()`);
      const ready = page => until(() => evaluate(`Boolean(${ui(paper(page) + '[data-word-page-assets=ready] img[src]')}?.naturalWidth)`), 'Word image painted ' + page);
      await openOffice(name,paper(123));
      await valueOf('.word-zoom-controls input[data-zoom]','100%');
      await until(() => evaluate(`${ui(paper(1))}?.style.zoom === '1'`), 'Word long-document zoom has settled');
      await ready(1);
      await ready(2);
      const first = await inspect();
      assert.equal(first.physical,123);
      assert.equal(first.fonts,123 + first.paintFonts.length);
      assert.ok(first.paintFonts.includes(1) && first.paintFonts.includes(2) && first.paintFonts.every(page => page <= 4));
      assert.equal(first.actualFaces, first.attached.length);
      assert.ok(first.attached.length <= 4 && first.visible.includes(1) && first.visible.includes(2));

      assert.ok(first.images.includes(1) && first.images.includes(2) && first.images.every(page => page <= 4));
      assert.deepEqual(first.labels,['356','701','721','1201','1241']);
      await valueOf(pageNumber,'62');
      await until(() => evaluate(`Boolean(${ui(paper(62) + '[data-word-page-assets=failed] .word-page-retry')})`), 'one failed Word page offers retry');
      await ready(61);
      await ready(63);
      const failed = await inspect();

      assert.equal(failed.state[61], 'failed');
      assert.equal(failed.state.filter(state => state === 'failed').length, 1);
      assert.ok(!failed.attached.includes(1) && !failed.visible.includes(62));
      assert.equal(failed.actualFaces, failed.attached.length);
      assert.deepEqual(failed.images.filter(page => page >= 61 && page <= 63).sort(),[61,62,63]);
      assert.equal(failed.images.includes(123),false);
      assert.ok([61,62,63].every(page => failed.paintFonts.includes(page)) && !failed.paintFonts.includes(123));
      await shot('docx-32-retry');
      await click(paper(62) + ' .word-page-retry');
      await ready(62);
      const recovered = await inspect();
      assert.deepEqual(recovered.images.filter(page => page >= 61 && page <= 63).sort(),[61,62,62,63]);
      assert.ok(recovered.text.includes('062'));
      await valueOf(pageNumber,'101');
      await until(() => evaluate(`Boolean(${ui(paper(101) + '[data-word-page-assets=failed] .word-page-retry')} && ${ui(paper(101) + ' img[src]')}?.naturalWidth)`), 'failed embedded paint font leaves its page picture available');
      await ready(100);
      await ready(102);
      const fontFailure = await inspect();
      assert.equal(fontFailure.state.filter(state => state === 'failed').length,1);
      assert.equal(fontFailure.actualFaces,fontFailure.attached.length - 1);
      await click(paper(101) + ' .word-page-retry');
      await ready(101);
      const fontRecovery = await inspect();
      assert.deepEqual(fontRecovery.paintFonts.filter(page => page === 101),[101,101]);
      assert.deepEqual(fontRecovery.images.filter(page => page === 101),[101]);
      assert.equal(fontRecovery.actualFaces,fontRecovery.attached.length);
      await evaluate(`(() => { const body=${ui(body)}; body.scrollTop = body.scrollHeight })()`);
      await until(() => evaluate(`${ui(pageNumber)}.value === '123'`), 'Word continuous viewport ends on page 123');
      await ready(123);
      await ready(122);
      const end = await inspect();

      assert.equal(end.physical,123);
      assert.equal(end.extent,first.extent);
      assert.equal(end.actualFaces,end.attached.length);
      assert.ok(end.attached.length <= 4 && !end.attached.includes(1) && !end.attached.includes(62));
      assert.ok(end.visible.includes(123) && end.visible.includes(122));
      assert.ok(await evaluate(`!${ui(paper(62) + ' img')} && !${ui(paper(62) + ' [data-paragraph]')}`));
      await shot('docx-32-windowed-end');
      await click('.document-reading-controls button[aria-label="文档导航"]');
      await click('[data-word-bookmark="register_042"]');
      await ready(42);
      assert.equal(await evaluate(`${ui(pageNumber)}.value`),'42');
      const book = await inspect();
      assert.ok(book.attached.includes(42) && !book.attached.includes(123));
      const search = '.document-reading-controls input[type="search"]';
      await pressEnter(search,'End of register record RG-123');
      await until(() => evaluate(`${ui(pageNumber)}.value === '123' && window.getSelection().toString() === 'End of register record RG-123'`), 'Word full-document search jumps into reclaimed page and selects original text');
      await ready(123);
      await pressEnter(search,'End of register record');
      await until(() => evaluate(`${ui(pageNumber)}.value === '1' && window.getSelection().toString() === 'End of register record'`), 'Word find starts from the native first page');
      await valueOf(pageNumber,'83');
      await ready(83);
      await pressEnter(search,'End of register record');
      await until(() => evaluate(`${ui(pageNumber)}.value === '2' && window.getSelection().toString() === 'End of register record'`), 'Word find cursor survives evicting the previous match');
      await valueOf(pageNumber,'123');
      await ready(123);
      const preview = 'dialog.word-print-preview[open]';
      await hit('Word print range remains available after parking reader pages', '.document-reading-controls [aria-label="打印预览"]');
      await valueOf(preview + ' [data-word-print-scope]','range');
      await evaluate(`(() => {
        const range = ${ui(preview + ' [data-word-print-range]')};
        range.value = '42,123';
        range.dispatchEvent(new Event('input'));
      })()`);
      await until(() => evaluate(`!${ui(preview + ' [data-word-print-export-pdf]')}?.disabled
        && ${ui(preview + ' .word-print-status')}?.textContent === '2 / 123'`),'selected physical pages are prepared for native PDF output');
      assert.deepEqual(await evaluate(`[...${ui(preview + ' .word-print-sheets')}.querySelectorAll('[data-word-print-page]')].map(page =>
        [page.dataset.wordPrintPage,page.dataset.wordPrintLabel,Boolean(page.querySelector('img')?.naturalWidth)])`), [['42','701',true],['123','1241',true]]);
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
          reader.onload = () => { window.__docx32Output = reader.result.split(',')[1] };
          reader.readAsDataURL(blob);
        };
      })()`);
      await click(preview + ' [data-word-print-export-pdf]');
      await until(() => evaluate('Boolean(window.__docx32Output)'),'native DOCX range PDF bytes');
      const pdf = Buffer.from(await evaluate('window.__docx32Output'),'base64');
      assert.ok(pdf.subarray(0,5).equals(Buffer.from('%PDF-')));
      const output = process.env.MOKREW_DOCX_LONG_PDF;
      if (output) writeFileSync(output,pdf);
      await evaluate(`${ui(preview)}.close()`);
      await until(async () => { const afterPrint=await inspect(); return afterPrint.actualFaces === afterPrint.attached.length },'closing print reclaims non-reader fonts');
      await evaluate('window.fetch=window.__docx32Fetch; delete window.__docx32Fetch');
      const compact = ({state, ...value}) => value;
      console.log(JSON.stringify({first:compact(first), failed:compact(failed), recovered:compact(recovered), failedFont:compact(fontFailure), recoveredFont:compact(fontRecovery), end:compact(end), bookmarked:compact(book)}));
      passed('DOCX-R073', 'DOCX-R074', 'DOCX-R075');
      await toggleMax(false);
      await resize(1280, 900);
    }

    // DOCX-33-NATIVE-MATH-BEGIN
    {
      const name = 'docx-33-reservoir-flow-equations.docx';
      const paragraph = number => '[data-paragraph="word:para:' + (33000000 + number) + '"]';
      const formula = (number, child = '') => paragraph(number) + ' math' + (child ? ' ' + child : '');
      const term = number => paragraph(number) + ' mfrac [data-word-math-slot]';
      const page = '.page-controls input[type="number"]';
      await resize(1536,960);
      await openOffice(name, formula(1,'msqrt'));
      await until(() => evaluate(`Boolean(${ui(formula(3,'mmultiscripts mprescripts'))} && ${ui(formula(4,'mtable mtr:nth-child(2) mtd:nth-child(2)'))})`),
        'native pre-scripts and the Word matrix render on the physical first page');
      const layout = await evaluate(`(() => {
        const get = (source,path) => document.querySelector('[data-paragraph="word:para:'+source+'"] math '+path);
        const rows = [...get(33000006,'mtable').querySelectorAll('mtr')];
        const equals = rows.map(row => [...row.querySelectorAll('mo')].filter(mo => mo.textContent==='=').map(mo=>mo.getBoundingClientRect().left));
        return {
          radical: get(33000003,'mroot').textContent,
          radicalWidths: [
            get(33000003,'mroot').getBoundingClientRect().width,
            get(33000003,'mroot').firstElementChild.getBoundingClientRect().width,
          ],
          mathFont: getComputedStyle(get(33000003,'mroot')).fontFamily,
          hiddenRadical: get(33000001,'msqrt').textContent,
          prescripts:[...get(33000003,'mmultiscripts').children].map(node=>[node.tagName,node.textContent]),
          matrix: [...get(33000004,'mtable').querySelectorAll('mtr')].map(row=>[...row.children].map(cell=>cell.textContent)),
          delimiters: [...document.querySelectorAll('[data-paragraph="word:para:33000004"] mo[fence]')].map(mo=>mo.textContent),
          accent: get(33000004,'mover[accent="true"]').textContent,
          underline: get(33000004,'munder[accentunder="true"]').textContent,
          integral: get(33000005,'msub').textContent,
          sum: get(33000005,'munderover').textContent,
          alignment: rows.map(row=>[...row.children].map(cell=>cell.textContent)),
          equals,
          scriptSizes:[...document.querySelectorAll('[data-paragraph="word:para:33000007"] msup')].map(msup=>({
            depth: msup.children[1].style.getPropertyValue('math-depth'),
            explicitSize: msup.children[1].querySelector('[style*="font-size"]')?.style.fontSize || '',
          })),
        };
      })()`);
      assert.deepEqual(layout.radical,'flow3');
      assert.ok(layout.mathFont.includes('STIX Two Math') && layout.radicalWidths[0] > layout.radicalWidths[1]);
      assert.deepEqual(layout.scriptSizes,[{depth:'add(1)',explicitSize:''},{depth:'add(-1)',explicitSize:'18pt'}]);
      assert.equal(layout.hiddenRadical,'h+2');
      assert.deepEqual(layout.prescripts,[['mrow','C'],['mprescripts',''],['mrow','6'],['mrow','14']]);
      assert.deepEqual(layout.matrix,[['a','2'],['3','d']]);
      assert.deepEqual(layout.delimiters,['[',',',']']);
      assert.equal(layout.accent,'q̂');
      assert.equal(layout.underline,'t_');
      assert.equal(layout.integral,'∫0');
      assert.equal(layout.sum,'∑i=1N');
      assert.deepEqual(layout.alignment,[['Q','=R','','+L','=T'],['Total','=AB+CD','','+Loss','=T']]);
      assert.ok(layout.equals[0].every((left,index) => Math.abs(left - layout.equals[1][index]) < 1),
        JSON.stringify(layout.equals));
      await shot('checklist-docx-33-first-page');
      await valueOf(page,'2');
      await shot('checklist-docx-33-aligned-arrays');
      await valueOf(page,'1');
      await click('button.document-mode[aria-label="编辑"]');
      await until(() => evaluate(`Boolean(${ui(term(1))})`),'the DOCX editor exposes native term controls');
      const denominator = formula(1,'mfrac [data-word-math-slot="0.1.0.0"]');
      const reopenEdit = (source, value) => evaluate(`(() => {
        const term = ${ui(source)};
        term.focus();
        term.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true}));
        const field = document.querySelector('.form-popover input[aria-label="公式项内容"]');
        if (!field) throw new Error('equation term field did not open');
        field.value = ${JSON.stringify(value)};
        field.form.requestSubmit();
      })()`);
      await reopenEdit(denominator,'coefficient+5');
      await until(() => evaluate(`${ui(denominator)}?.textContent === 'coefficient+5' && !${ui('.form-popover')}`),
        'the selected denominator updates without replacing its native ancestor');
      assert.equal(await evaluate(`${ui(formula(2,'mfrac'))}.textContent.includes('coefficient+3')`),true);
      await evaluate(`(() => {
        const p = ${ui(paragraph(8))};
        p.scrollIntoView({block:'center'});
        p.focus({preventScroll:true});
        const range = document.createRange(); range.selectNodeContents(p); range.collapse(false);
        const selection=window.getSelection(); selection.removeAllRanges(); selection.addRange(range);
        p.dispatchEvent(new PointerEvent('pointerup',{bubbles:true}));
      })()`);
      await hit('show Word equation insert tools','[role=tab][aria-label="插入"]');
      await hit('insert a real OMML fraction template at the source caret', 'button[aria-label="分式"]:not(:disabled)');
      await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(formula(8,'[data-word-math-placeholder]'))}).length === 2`),
        'empty native fraction survives AST reprojection with two placeholders');
      await until(() => evaluate(`(() => {
        const target = ${ui(formula(8,'mfrac'))}.getBoundingClientRect();
        const viewport = document.querySelector('.document-body').getBoundingClientRect();
        return target.top >= viewport.top && target.bottom <= viewport.bottom;
      })()`), 'native equation insertion preserves the visible editable source anchor');
      await shot('checklist-docx-33-fraction-placeholders');
      const numerator = formula(8,'mfrac [data-word-math-slot="0.0.0.0"]');
      await reopenEdit(numerator,'sourceLevel');
      await until(() => evaluate(`${ui(numerator)}?.textContent === 'sourceLevel' && !${ui('.form-popover')}`),
        'typing into the first placeholder retains the other source placeholder');
      assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(formula(8,'[data-word-math-placeholder]'))}).length`),1);
      await saveDocument();
      const bytes=readFileSync(join(project,name));
      assert.equal(unzipSync(bytes)['word/document.xml'] instanceof Uint8Array,true);
      if (process.env.MOKREW_DOCX_MATH_SAVED) writeFileSync(process.env.MOKREW_DOCX_MATH_SAVED,bytes);
      await readable('switch from native equation editing back to professional MathML reading');
      await valueOf(page,'2');
      await until(() => evaluate(`${ui(formula(8,'mfrac'))}?.textContent === 'sourceLevel□'`),'saved math and the other placeholder both persist in Word preview');
      await shot('checklist-docx-33-native-math-saved');
      passed('DOCX-P264','DOCX-P265','DOCX-P266','DOCX-P267','DOCX-P268','DOCX-P269','DOCX-P270','DOCX-P271','DOCX-E195','DOCX-E196','DOCX-E199');
      await toggleMax(false);
      await resize(1280,900);
    }
    // DOCX-33-NATIVE-MATH-END

    // DOCX-34-LINEAR-MATH-BEGIN
    {
      const name = 'docx-34-intake-calibration-worksheet.docx';
      const equation = row => '[data-paragraph="word:para:' + (34000000 + row) + '"] [data-word-equation-ordinal="0"]';
      const linear = row => equation(row) + ' .word-equation-linear';
      const professional = row => equation(row) + ' math';
      const inputMode = 'button[aria-label="线性输入"]';
      const layoutMode = 'button[aria-label="专业排版"]';
      const source = '(v_(in)^2+a)/(√(3&H+1))';
      const corrected = '(v_(in)^2+b)/(√(3&H+4))';
      const amended = corrected + '+z^3';
      const originalBytes = readFileSync(join(project,name));
      await resize(1536,960);
      await openOffice(name,'.office-page mfrac');
      await click('button.document-mode[aria-label="编辑"]');
      const selectEquation = async row => {
        await until(() => evaluate(`Boolean(${ui(equation(row))})`),'editor equation anchor');
        await evaluate(`(() => {
          const target=${ui(equation(row))};
          target.scrollIntoView({block:'nearest'});
          target.focus({preventScroll:true});
        })()`);
        await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
        await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
        await until(() => evaluate(`Boolean(${ui('[role=tab][aria-label="公式工具"][aria-selected=true]')} && ${ui(inputMode)})`),'actual equation context tools');
      };
      const openLinear = async (row, value) => {
        await selectEquation(row);
        await mouseClick(inputMode);
        await until(() => evaluate(`${ui(linear(row))}?.value === ${JSON.stringify(value)}
          && document.activeElement === ${ui(linear(row))}
          && ${ui(inputMode)}?.getAttribute('aria-pressed') === 'true'`), 'editable canonical UnicodeMath is shown inline and focused');
      };
      const typeLinear = async (row, value) => {
        await evaluate(`${ui(linear(row))}.focus(); ${ui(linear(row))}.select()`);
        await call('Input.insertText', { text:value });
        await until(() => evaluate(`${ui(linear(row))}?.value === ${JSON.stringify(value)}`),'actual input event replaces selected UnicodeMath');
      };
      const state = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
      await openLinear(1,source);
      assert.equal((await state()).dirty,false);
      await shot('checklist-docx-34-linear');
      await mouseClick(layoutMode);
      await until(() => evaluate(`Boolean(${ui(professional(1) + ' mfrac mroot')} && !${ui(linear(1))}
        && ${ui(layoutMode)}?.getAttribute('aria-pressed') === 'true')`), 'professional mode restores the exact native nested structure without a write');
      assert.equal((await state()).dirty,false);
      assert.deepEqual(readFileSync(join(project,name)),originalBytes);
      await openLinear(3,'[\\matrix(a&2@3&d)]');
      await mouseClick(layoutMode);
      await until(() => evaluate(`Boolean(${ui(professional(3) + ' mtable mtr:nth-child(2) mtd:nth-child(2)')})`), 'reversible matrix and enclosing native brackets');
      await selectEquation(4);
      await mouseClick(inputMode);
      await until(() => evaluate(`document.body.innerText.includes('无法在线性显示中保留')
        && !${ui(linear(4))} && ${ui(professional(4) + ' mfrac')}?.getAttribute('linethickness') === '0'`),
        'unsupported unbarred fraction remains the original professional structure with a visible reason');
      assert.equal((await state()).dirty,false);
      await openLinear(1,source);
      await typeLinear(1,'x/(');
      await mouseClick(layoutMode);
      await until(() => evaluate(`${ui(linear(1))}?.getAttribute('aria-invalid') === 'true'
        && ${ui(linear(1))}.value === 'x/('`), 'a malformed formula retains the editable draft and makes no write');
      assert.equal((await state()).dirty,false);
      await typeLinear(1,corrected);
      await mouseClick(layoutMode);
      await until(() => evaluate(`Boolean(${ui(professional(1) + ' mfrac mroot')} &&
        ${ui(professional(1))}?.textContent.includes('H+4') &&
        !${ui(professional(1))}?.textContent.includes('+z3') &&
        ${ui(professional(2))}?.textContent.includes('H+1'))`),
        'valid linear edits build up native nested terms with the witness intact');
      assert.equal((await state()).dirty,true);
      await shot('checklist-docx-34-professional');
      await openLinear(1,corrected);
      await typeLinear(1,amended);
      await mouseClick('.office-quick-actions button[aria-label="保存"]');
      await until(async () => !(await state()).dirty && await evaluate(`Boolean(
        ${ui(professional(1))}?.textContent.endsWith('+z3') && !${ui(linear(1))})`),
        'Save commits the inline draft as a new native exponent and saves the original file');
      if (process.env.MOKREW_DOCX_LINEAR_SAVED) writeFileSync(process.env.MOKREW_DOCX_LINEAR_SAVED,readFileSync(join(project,name)));
      await openLinear(1,amended);
      await mouseClick(layoutMode);
      await readable('return to the native professional reading surface after saving');
      await until(() => evaluate(`Boolean(${ui('.office-page mfrac mroot')} && !${ui('.word-equation-linear')})`),
        'read-only mode paints the committed native equation');
      passed('DOCX-E197', 'DOCX-E198');
      await toggleMax(false);
      await resize(1280,900);
    }
    // DOCX-34-LINEAR-MATH-END


    {
      const name = 'docx-16-character-formatting.docx';
      await openOffice(name, '.office-page[data-document-page="1"]');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('Word character formatting controls', '[role=tab][aria-label="开始"]');
      const paragraph = `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent === 'START  alpha gauge omega  END'))`;
      await until(() => evaluate(`(() => {
        const p = ${paragraph};
        if (!p) return false;
        const runs = Array.from(p.querySelectorAll('.word-run'));
        const range = document.createRange();
        range.setStart(runs[0].firstChild, 7);
        range.setEnd(runs[2].firstChild, 5);
        const selection = window.getSelection();
        selection.removeAllRanges();
        selection.addRange(range);
        p.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
        return selection.toString() === 'alpha gauge omega' && p.classList.contains('office-active-object');
      })()`), 'select a real partial range across the styled and linked runs');
      const fontFamily = 'select[aria-label="字体"]';
      const fontSize = 'select[aria-label="字号"]';
      await until(() => evaluate(`${ui(fontFamily)}?.value === '混合' && ${ui(fontSize)}?.value === '混合'`), 'font controls report mixed native values');

      const expectRunStyle = (property, check) => until(() => evaluate(`(() => {
        const p = ${paragraph};
        const runs = Array.from(p?.querySelectorAll('.word-run') ?? []);
        if (runs.map(run => run.textContent).join('|') !== 'START  |alpha| gauge |omega|  END') return false;
        const appearances = runs.map(run => getComputedStyle(run)[${JSON.stringify(property)}]);
        return appearances.slice(1,4).every(value => ${check}) && appearances.filter((_, index) => index === 0 || index === 4).every(value => !(${check}));
      })()`), 'selected Word characters render changed ' + property + ' while both adjacent labels retain their values');
      const menu = async (selector, label) => {
        await hit('open ' + selector, 'button[aria-label="' + selector + '"]:not(:disabled)');
        await hit('choose ' + label, '[role=menuitem][aria-label="' + label + '"]:not([aria-disabled=true])');
      };
      const form = async (label, values) => {
        await hit('open ' + label, 'button[aria-label="' + label + '"]:not(:disabled)');
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          for (const [name, value] of Object.entries(${JSON.stringify(values)})) {
            form.querySelector('[aria-label="' + name + '"]').value = value;
          }
          form.requestSubmit();
        })()`);
        await waitForForm();
      };

      await valueOf(fontFamily, 'Georgia');
      await expectRunStyle('fontFamily', 'value.includes("Georgia")');
      passed('DOCX-E067');
      await valueOf(fontSize, '24');
      await expectRunStyle('fontSize', 'value === "32px"');
      passed('DOCX-E068');
      const toggle = async (label, property, value) => {
        await hit('toggle ' + label, 'button[aria-label="' + label + '"]:not(:disabled)');
        await until(() => evaluate(`(() => {
          const runs = Array.from(${paragraph}?.querySelectorAll('.word-run') ?? []);
          return runs.length === 5 && runs.slice(1,4).every(run => getComputedStyle(run)[${JSON.stringify(property)}].includes(${JSON.stringify(value)}));
        })()`), 'all three chosen segments render ' + label);
      };
      await toggle('加粗', 'fontWeight', '700');
      passed('DOCX-E069');
      await toggle('斜体', 'fontStyle', 'italic');
      passed('DOCX-E070');
      await menu('下划线样式', '双线');
      await expectRunStyle('textDecorationStyle', 'value === "double"');
      passed('DOCX-E071');
      await toggle('删除线', 'textDecorationLine', 'line-through');
      assert.ok(await evaluate(`(() => {
        const runs = Array.from(${paragraph}.querySelectorAll('.word-run'));
        return runs.slice(1, 4).every(run => getComputedStyle(run).textDecorationStyle === 'solid'
          && getComputedStyle(run.firstElementChild).textDecorationStyle === 'double');
      })()`), 'a solid strikethrough preserves the independent double underline');
      passed('DOCX-E072');
      await menu('文字效果', '上标');
      await expectRunStyle('verticalAlign', 'value === "super"');
      passed('DOCX-E073');
      await menu('文字效果', '下标');
      await expectRunStyle('verticalAlign', 'value === "sub"');
      passed('DOCX-E074');
      await form('字符间距', { '字距（pt）': '-1.25' });
      await expectRunStyle('letterSpacing', 'Math.abs(parseFloat(value) + 5/3) < .02');
      passed('DOCX-E075');
      await valueOf('input[aria-label="字体颜色"]', '#136ba3');
      await expectRunStyle('color', 'value === "rgb(19, 107, 163)"');
      passed('DOCX-E076');
      await menu('文字高亮', '黄色');
      await expectRunStyle('backgroundColor', 'value === "rgb(255, 255, 0)"');
      passed('DOCX-E077');
      await form('字形填充', { '填充颜色': '#7246ba' });
      await expectRunStyle('webkitTextFillColor', 'value === "rgb(114, 70, 186)"');
      passed('DOCX-E078');
      await form('字形描边', { '描边颜色': '#172351', '描边宽度（pt）': '.75' });
      await expectRunStyle('webkitTextStrokeWidth', 'value === "1px"');
      passed('DOCX-E079');
      await hit('align the original paragraph in its paper area', 'button[aria-label="居中"]:not(:disabled)');
      await until(() => evaluate(`${paragraph}?.style.textAlign === 'center'`), 'center paragraph alignment renders after native edit');
      passed('DOCX-E080');
      await form('缩进与段距', { '特殊缩进': 'first', '特殊缩进（pt）': '19.5', '左缩进（pt）': '30', '右缩进（pt）': '15' });
      await until(() => evaluate(`(() => {
        const p = ${paragraph};
        return p?.style.textIndent === '19.5pt' && p.style.marginLeft === '30pt' && p.style.marginRight === '15pt';
      })()`), 'paper shows the native first-line, left and right indentation');
      passed('DOCX-E081', 'DOCX-E083', 'DOCX-E084');
      await form('缩进与段距', { '特殊缩进': 'hanging', '特殊缩进（pt）': '22' });
      await until(() => evaluate(`${paragraph}?.style.textIndent === '-22pt'`), 'hanging indentation replaces the first-line value');
      await saveDocument();
      const doc = Buffer.from(unzipSync(readFileSync(join(project, name)))['word/document.xml']).toString();
      assert.match(doc, /<w:ind\b[^>]+w:hanging="440"/u);
      assert.doesNotMatch(doc, /<w:ind\b[^>]+w:firstLine="390"/u);
      assert.match(doc, /<w:hyperlink w:anchor="CalibrationProcedure">[\s\S]*<w14:textOutline\b[\s\S]*<w14:textFill>/u);
      passed('DOCX-E082');
      await shot('checklist-docx-character-formatting');
      await toggleMax(false);
    }

    {
      const name = 'docx-21-valve-handover-table-layout.docx';
      await openOffice(name, '.office-page[data-document-page="3"]');
      const p = prefix => `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)})))`;
      const row = prefix => `${p(prefix)}?.closest('[data-word-row]')`;
      const table = prefix => `${p(prefix)}?.closest('[data-word-table]')`;
      const pageOf = prefix => `Number(${p(prefix)}?.closest('.office-page')?.dataset.documentPage)`;
      const work = table('Task name');
      await until(() => evaluate(`(() => {
        const first = ${row('Reading 01')};
        const last = ${row('Reading 12')};
        const begin = ${pageOf('Reading 01')};
        const end = ${pageOf('Reading 12')};
        return first?.dataset.wordRow === last?.dataset.wordRow && first !== last && begin < end
          && first.dataset.wordRowFragment === 'start' && last.dataset.wordRowFragment === 'continuation'
          && last.closest('table').rows[0].textContent.includes('Recorded observations')
          && [...document.querySelectorAll('.office-page p[data-paragraph]')].filter(node => /^Reading [0-9]{2}:/u.test(node.textContent)).length === 12;
      })()`), 'a breakable native row continues across papers without losing paragraphs or its repeated table header');
      assert.ok(await evaluate(`${p('Primary seal check')}.closest('td').style.borderRightWidth === '0px'
        && ${p('Inspect the longest')}.closest('td').style.borderLeftColor === 'rgb(200, 83, 86)'`));
      const beforePage = await evaluate(pageOf('Reading 01'));
      await click('button.document-mode[aria-label="编辑"]');
      const select = async prefix => {
        await until(() => evaluate(`(() => {
          window.getSelection().removeAllRanges();
          const point = ${p(prefix)};
          if (!point) return false;
          point.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
          return point.classList.contains('office-active-object');
        })()`), 'select ' + prefix);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      const rectangle = async (first, last) => {
        await evaluate(`(() => {
          window.getSelection().removeAllRanges();
          ${p(first)}.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, button: 0 }));
          ${p(last)}.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0 }));
        })()`);
        await until(() => evaluate(`${work}.querySelectorAll('[data-word-cell-selected]').length === 2`), 'the actual two-cell selection is painted');
      };
      const tool = name => hit(name, 'button[aria-label="' + name + '"]:not(:disabled)');
      const tableTab = () => hit('open the Word table options', '[role=tab][aria-label="表格工具"]');
      await select('Reading 01');
      await tableTab();
      await tool('允许行跨页');
      await until(() => evaluate(`${pageOf('Reading 01')} > ${beforePage} && ${pageOf('Reading 01')} === ${pageOf('Reading 12')}
        && ${row('Reading 01')}.dataset.wordCanSplit === 'false' && !${row('Reading 01')}.hasAttribute('data-word-row-fragment')`),
        'turning off split moves the entire row onto the following paper');
      passed('DOCX-E162');

      await rectangle('Primary seal check', 'Deferred valve check');
      await tableTab();
      await tool('平均分布行');
      await until(() => evaluate(`${row('Primary seal check')}.style.height === '52pt'
        && ${row('Deferred valve check')}.style.height === '52pt'
        && ${row('Task name')}.style.height === '26pt'
        && Math.abs(${row('Primary seal check')}.getBoundingClientRect().height - ${row('Deferred valve check')}.getBoundingClientRect().height) < 1`),
        'selected native rows have equal visible height with their outer neighbors left alone');
      passed('DOCX-E158');

      await rectangle('Task name', 'Observation');
      await tool('平均分布列');
      await until(() => evaluate(`(() => {
        const sizes = [...${work}.querySelectorAll(':scope > colgroup > col')].map(col => col.style.width);
        return sizes.join(',') === '120pt,120pt,80pt,95pt';
      })()`), 'only the two selected logical columns become equal widths');
      passed('DOCX-E159');

      const fit = async option => {
        await tool('自动调整');
        await hit(option, '[role=menuitem][aria-label="' + option + '"]');
      };
      await select('Task name');
      await fit('根据内容调整');
      await until(() => evaluate(`! ${work}.style.width && ${work}.style.tableLayout === 'auto'
        && [...${work}.querySelectorAll(':scope > colgroup > col')].every(col => !col.style.width)`),
        'AutoFit contents releases fixed width preferences');
      const fitted = await evaluate(`${work}.getBoundingClientRect().width`);
      await fit('根据窗口调整');
      await until(() => evaluate(`${work}.style.width === '100%' && ${work}.getBoundingClientRect().width > ${fitted} + 2`),
        'AutoFit window fills the page content area');
      passed('DOCX-E161');

      await tool('表格外边框');
      await evaluate(`(() => {
        const form = ${ui('.form-popover form')};
        form.querySelector('[aria-label="线型"]').value = 'double';
        form.querySelector('[aria-label="线宽（pt）"]').value = '1.5';
        form.querySelector('[aria-label="边框颜色"]').value = '#445588';
        form.requestSubmit();
      })()`);
      await waitForForm();
      await until(() => evaluate(`${work}.style.borderTopStyle === 'double' && ${work}.style.borderLeftWidth === '1.5pt'
        && ${work}.style.borderRightColor === 'rgb(68, 85, 136)'`), 'all perimeter sides render the authored border edit');
      passed('DOCX-E163');

      await select('Deferred valve check');
      await tool('拆分表格');
      const lower = table('Deferred valve check');
      await until(() => evaluate(`${work}.rows.length === 2 && ${lower}.rows.length === 2 && ${work} !== ${lower}
        && ${work}.nextElementSibling?.tagName === 'P' && ${work}.nextElementSibling?.nextElementSibling === ${lower}`),
        'the selected row starts a new independently editable table below a separate paragraph');
      await saveDocument();
      const xml = Buffer.from(unzipSync(readFileSync(join(project, name)))['word/document.xml']).toString();
      assert.match(xml, /<w:cantSplit\s*\/>[\s\S]*?<w:t>Qualified reading row</u);
      assert.match(xml, /<w:insideH\b[^>]*w:val="dotted"/u);
      assert.match(xml, /<w:tblW w:w="5000" w:type="pct"\s*\/>|<w:tblW w:type="pct" w:w="5000"\s*\/>/u);
      passed('DOCX-E156');
      await evaluate(`${p('Task name')}?.scrollIntoView({ block: 'center' })`);
      await shot('checklist-docx-table-layout');
      await toggleMax(false);
      await openOffice(wrappedRowName, '.office-page[data-document-page="2"]');
      await until(() => evaluate(`(() => {
        const original = ${p('Reading 01')};
        if (!original) return false;
        const paragraphs = [...document.querySelectorAll('.office-page p[data-paragraph]')]
          .filter(node => node.dataset.paragraph === original.dataset.paragraph);
        const [prefix, continuation] = paragraphs;
        return paragraphs.length > 1 && prefix.closest('.office-page') !== continuation.closest('.office-page')
          && paragraphs.map(node => node.textContent).join('') === ${JSON.stringify(wrappedText)}
          && Number(continuation.dataset.wordFragmentStart) === prefix.textContent.length;
      })()`), 'one wrapped paragraph is divided at a line with its original text and source offset intact');
      await toggleMax(false);
    }

    {
      const name = 'docx-20-reservoir-table-register.docx';
      await openOffice(name, '.office-page[data-document-page="2"]');
      const p = prefix => `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)})))`;
      const cell = prefix => `${p(prefix)}?.closest('[data-word-cell]')`;
      const row = prefix => `${p(prefix)}?.closest('[data-word-row]')`;
      const table = prefix => `${p(prefix)}?.closest('[data-word-table]')`;
      const workTable = table('Work order');
      const fixedTable = table('Equipment');
      const countRows = (source, count) => until(() => evaluate(`${source}?.rows.length === ${count}`), 'table shows ' + count + ' rows');
      const countTracks = (source, count) => until(() => evaluate(`${source}?.querySelectorAll(':scope > colgroup > col').length === ${count}`), 'table shows ' + count + ' grid columns');
      await until(() => evaluate(`(() => {
        const sparse = ${row('Inlet result')};
        const current = ${cell('Inlet result')};
        return sparse?.cells.length === 4 && sparse.firstElementChild.hasAttribute('data-word-grid-gap')
          && sparse.lastElementChild.hasAttribute('data-word-grid-gap') && current.dataset.wordColumn === '1'
          && Math.abs(current.getBoundingClientRect().left - ${row('Equipment')}.cells[1].getBoundingClientRect().left) < 1;
      })()`), 'sparse rows preserve the geometry of both missing outer grid positions');
      passed('DOCX-P143');
      assert.ok(await evaluate(`${p('3 mm')}?.closest('table')?.parentElement === ${cell('Drain component')}`));
      passed('DOCX-P146');
      assert.ok(await evaluate(`${cell('Inlet result')}.style.paddingLeft === '16pt'
        && ${cell('Inlet result')}.style.paddingBottom === '13pt' && ${cell('Inlet clearance')}.style.paddingLeft === '11pt'`));
      passed('DOCX-P147');
      assert.ok(await evaluate(`${fixedTable}.style.tableLayout === 'fixed' && ${workTable}.style.tableLayout === 'auto'`));
      passed('DOCX-P148');
      assert.ok(await evaluate(`${row('Equipment')}.dataset.wordCanSplit === 'false' && ${row('Inlet result')}.dataset.wordCanSplit === 'true'`));
      passed('DOCX-P149');
      assert.ok(await evaluate(`${row('Equipment')}.hasAttribute('data-word-repeat-header') && !${row('Inlet result')}.hasAttribute('data-word-repeat-header')`));
      passed('DOCX-P150');
      assert.ok(await evaluate(`${cell('Intake')}.querySelector('.word-vertical-cell').style.writingMode === 'vertical-rl'`));
      passed('DOCX-P153');

      await click('button.document-mode[aria-label="编辑"]');
      const select = async (source, label) => {
        await until(() => evaluate(`(() => {
          window.getSelection().removeAllRanges();
          const node = ${source};
          if (!node) return false;
          node.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
          return node.classList.contains('office-active-object');
        })()`), 'select ' + label);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      const target = prefix => select(p(prefix), prefix);
      const hitButton = caption => hit(caption, 'button[aria-label="' + caption + '"]:not(:disabled)');
      const tableTab = () => hit('open the contextual table tab', '[role=tab][aria-label="表格工具"]');
      const submit = async (caption, values) => {
        await hitButton(caption);
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          for (const [label, value] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label="' + label + '"]').value = value;
          form.requestSubmit();
        })()`);
        await waitForForm();
      };
      await target('Insert a follow-up');
      await hit('open Insert', '[role=tab][aria-label="插入"]');
      await submit('表格', { '行数': '2', '列数': '4' });
      const newTable = `${p('Insert a follow-up')}?.nextElementSibling`;
      await countTracks(newTable, 4);
      await countRows(newTable, 2);
      passed('DOCX-E149');

      await target('Work order');
      await tableTab();
      await hitButton('下方插入行');
      await countRows(workTable, 5);
      assert.ok(await evaluate(`${workTable}.rows[1].cells.length === 3 && !${workTable}.rows[1].textContent.trim()`));
      passed('DOCX-E150');
      await select(`${workTable}.rows[1]?.cells[0]?.querySelector('p')`, 'the inserted empty table row');
      await hitButton('删除行');
      await countRows(workTable, 4);
      passed('DOCX-E152');

      await target('Equipment');
      await tableTab();
      await hitButton('左侧插入列');
      await countTracks(fixedTable, 5);
      assert.ok(await evaluate(`${row('Inlet result')}.cells[0].colSpan === 2 && ${cell('Inlet result')}.dataset.wordColumn === '2'`));
      passed('DOCX-E151');
      await select(`${row('Equipment')}.cells[0]?.querySelector('p')`, 'the inserted empty grid column');
      await hitButton('删除列');
      await countTracks(fixedTable, 4);
      assert.ok(await evaluate(`${cell('Inlet result')}.dataset.wordColumn === '1'`));
      passed('DOCX-E153');

      await target('Work order');
      await tableTab();
      await hitButton('重复标题行');
      await until(() => evaluate(`${row('Work order')}.hasAttribute('data-word-repeat-header')`), 'the selected leading row becomes a repeating header');
      passed('DOCX-E157');
      await target('Inlet result');
      await submit('单元格边距', { '左边距（pt）': '20', '右边距（pt）': '14', '上边距（pt）': '8', '下边距（pt）': '13' });
      await until(() => evaluate(`${cell('Inlet result')}.style.paddingLeft === '20pt' && ${cell('Inlet clearance')}.style.paddingLeft === '11pt'`),
        'cell margins update the selected physical grid cell only');
      passed('DOCX-E160');
      await target('Work order');
      await submit('单元格底纹', { '底纹颜色': '#d6e4c7' });
      await until(() => evaluate(`${cell('Work order')}.style.backgroundColor === 'rgb(214, 228, 199)'`), 'cell shading is repainted from its authored fill');
      passed('DOCX-E164');
      await target('Intake');
      await valueOf('select[aria-label="单元格文字方向"]', 'tbRlV');
      await until(() => evaluate(`${cell('Intake')}.querySelector('.word-vertical-cell').style.textOrientation === 'upright'`), 'native cell writing mode lays out upright glyphs');
      passed('DOCX-E165');

      await evaluate(`(() => {
        window.getSelection().removeAllRanges();
        ${p('North inlet task')}.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, button: 0 }));
        ${p('Seal clearance')}.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0 }));
      })()`);
      await until(() => evaluate(`${workTable}.querySelectorAll('[data-word-cell-selected]').length === 4`), 'dragging between two cells paints the selected rectangle');
      await hitButton('合并单元格');
      await until(() => evaluate(`(() => {
        const anchor = ${cell('North inlet task')};
        return anchor?.colSpan === 2 && anchor.rowSpan === 2 && anchor.textContent.includes('Gauge reading') && anchor.textContent.includes('Seal clearance');
      })()`), 'rectangular merge preserves all original paragraphs and both spans');
      passed('DOCX-E154');
      await target('North inlet task');
      await hitButton('拆分单元格');
      await until(() => evaluate(`${cell('North inlet task')}.rowSpan === 1 && ${cell('North inlet task')}.colSpan === 1`), 'unmerging restores the original native grid');
      await target('Field team');
      await submit('拆分单元格', { '拆分为几行': '2', '拆分为几列': '2' });
      await countTracks(workTable, 4);
      await countRows(workTable, 5);
      assert.ok(await evaluate(`${workTable}.rows[1].cells[0].rowSpan === 2 && ${cell('Field team')}.rowSpan === 1`));
      await saveDocument();
      const bytes = unzipSync(readFileSync(join(project, name)));
      const xml = Buffer.from(bytes['word/document.xml']).toString();
      assert.match(xml, /<w:textDirection w:val="tbRlV"/u);
      assert.match(xml, /<w:shd\b[^>]*w:fill="D6E4C7"/u);
      assert.match(xml, /<w:vMerge(?:\s[^>]*)?\s*\/>/u);
      assert.match(xml, /<w:tcMar>[\s\S]*?<w:left w:w="400"/u);
      passed('DOCX-E155');
      await evaluate(`${p('Work order')}?.scrollIntoView({ block: 'center' })`);
      await shot('checklist-docx-native-table-grid');
      await toggleMax(false);
    }

    {
      const name = 'docx-19-operating-procedures-numbering.docx';
      await openOffice(name, '.office-page[data-document-page="2"]');
      const p = prefix => `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)})))`;
      const label = prefix => `${p(prefix)}?.querySelector('.word-list-marker')?.dataset.listMarker`;
      await until(() => evaluate(`(() => {
        const paragraph = ${p('The overnight')};
        const bullet = paragraph?.querySelector('.word-list-marker img');
        return bullet?.complete && bullet.naturalWidth === 24 && bullet.style.width === '9pt'
          && getComputedStyle(bullet).width === '12px';
      })()`), 'authored PNG picture bullet is visible in read-only mode at its native size');
      assert.ok(await evaluate(`${label('一号泵')} === '三、' && ${label('二号泵')} === '四、' && ${label('Third inspection')} === 'iii.'`));
      passed('DOCX-P135', 'DOCX-P136');

      await click('button.document-mode[aria-label="编辑"]');
      await hit('open Word list tools', '[role=tab][aria-label="开始"]');
      const selectParagraph = async (firstPrefix, endPrefix = firstPrefix) => {
        await until(() => evaluate(`(() => {
          const first = ${p(firstPrefix)};
          const last = ${p(endPrefix)};
          if (!first || !last) return false;
          const selection = window.getSelection();
          selection.removeAllRanges();
          if (first !== last) {
            const range = document.createRange();
            range.setStart(first.querySelector('.word-run').firstChild, 5);
            range.setEnd(last.querySelector('.word-run').firstChild, 8);
            selection.addRange(range);
            if (!selection.toString().includes(${JSON.stringify(endPrefix.slice(0, 8))})) return false;
          }
          last.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
          return last.classList.contains('office-active-object');
        })()`), 'select DOCX paragraph range ' + firstPrefix + ' through ' + endPrefix);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      const listButton = async caption => hit(caption, 'button[aria-label="' + caption + '"]:not(:disabled)');
      const numberIs = (prefix, expected) => until(() => evaluate(`${label(prefix)} === ${JSON.stringify(expected)}`), prefix + ' appears with marker ' + expected);
      await selectParagraph('Draft note Alpha', 'Draft note Charlie');
      await listButton('项目符号');
      await numberIs('Draft note Alpha', '•');
      await numberIs('Draft note Bravo', '•');
      await numberIs('Draft note Charlie', '•');
      assert.ok(await evaluate(`!${label('The signed checklist')} && ${p('Draft note Alpha')}.style.marginLeft === '7pt'`));
      passed('DOCX-E106');

      await selectParagraph('Draft note Bravo', 'Draft note Charlie');
      await listButton('编号');
      await numberIs('Draft note Bravo', '1.');
      await numberIs('Draft note Charlie', '2.');
      assert.ok(await evaluate(`${label('Draft note Alpha')} === '•'`));
      passed('DOCX-E107');

      await selectParagraph('Confirm the suction');
      await listButton('提升列表级别');
      await numberIs('Confirm the suction', '2.');
      assert.ok(await evaluate(`${p('Confirm the suction')}.style.marginLeft === '24pt'`));
      passed('DOCX-E108');
      await selectParagraph('Confirm the suction');
      await listButton('降低列表级别');
      await numberIs('Confirm the suction', '1.A)');
      await selectParagraph('Confirm the suction');
      await listButton('降低列表级别');
      await numberIs('Confirm the suction', 'i.');
      assert.ok(await evaluate(`${p('Confirm the suction')}.style.marginLeft === '72pt'`));
      passed('DOCX-E109');

      await selectParagraph('Begin the external');
      await listButton('继续编号');
      await numberIs('Begin the external', '4.');
      await numberIs('Record the standby', '5.');
      passed('DOCX-E110');

      await selectParagraph('Record the standby');
      await listButton('重新编号');
      await evaluate(`(() => {
        const form = ${ui('.form-popover form')};
        form.querySelector('[aria-label="起始编号"]').value = '12';
        form.requestSubmit();
      })()`);
      await waitForForm();
      await numberIs('Record the standby', '12.');
      assert.ok(await evaluate(`${label('Begin the external')} === '4.'`));
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project, name)));
      const savedNumbering = Buffer.from(saved['word/numbering.xml']).toString();
      assert.match(savedNumbering, /<w:abstractNumId w:val="91"\s*\/>\s*<w:lvlOverride w:ilvl="0">\s*<w:startOverride w:val="12"/u);
      assert.match(savedNumbering, /<w:numFmt w:val="chineseCounting"/u);
      assert.ok(saved['word/media/commissioning-alert.png'].length > 80);
      passed('DOCX-E111');
      await evaluate(`${p('Confirm the suction')}?.scrollIntoView({ block: 'start' })`);
      await shot('checklist-docx-native-numbering');
      await toggleMax(false);
    }

    {
      const name = 'docx-18-named-style-inheritance.docx';
      await openOffice(name, '.office-page[data-document-page="1"]');
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open Word formatting controls', '[role=tab][aria-label="开始"]');
      const p = prefix => `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)})))`;
      const selectParagraph = async prefix => {
        await until(() => evaluate(`(() => {
          window.getSelection().removeAllRanges();
          const paragraph = ${p(prefix)};
          if (!paragraph) return false;
          paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
          return paragraph.classList.contains('office-active-object');
        })()`), 'select paragraph ' + prefix);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      const first = p('Transfer entry');
      const sibling = p('Sibling transfer entry');
      const unstyled = p('Unstyled dispatch');
      await until(() => evaluate(`(() => {
        const paragraph = ${first};
        const run = Array.from(paragraph?.querySelectorAll('.word-run') ?? []).find(node => node.textContent === 'reference reading');
        if (!run) return false;
        const range = document.createRange();
        range.setStart(run.firstChild, 0);
        range.setEnd(run.firstChild, 9);
        const selection = window.getSelection();
        selection.removeAllRanges();
        selection.addRange(range);
        paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
        return selection.toString() === 'reference' && paragraph.classList.contains('office-active-object');
      })()`), 'select only the first part of a named character span with local overrides');
      await until(() => evaluate(ui('select[aria-label="字号"]') + '?.value === "21"'), 'Word ribbon refreshes to the selected local font size');
      await hit('open character effects', 'button[aria-label="文字效果"]:not(:disabled)');
      await hit('clear direct character overrides', '[role=menuitem][aria-label="清除文字格式"]');
      await until(() => evaluate(`(() => {
        const runs = Array.from(${first}?.querySelectorAll('.word-run') ?? []);
        const selected = runs.find(run => run.textContent === 'reference');
        const remainder = runs.find(run => run.textContent === ' reading');
        if (!selected || !remainder) return false;
        const a = getComputedStyle(selected);
        const b = getComputedStyle(remainder);
        return a.color === 'rgb(99, 60, 150)' && a.fontStyle === 'italic' && Math.abs(parseFloat(a.fontSize) - 56/3) < .03
          && a.backgroundColor === 'rgba(0, 0, 0, 0)' && b.color === 'rgb(173, 49, 49)' && b.fontSize === '28px'
          && b.backgroundColor === 'rgb(255, 255, 0)';
      })()`), 'clearing direct overrides keeps the underlying named style and adjacent highlight');
      passed('DOCX-E100');

      const styleSelect = 'select[aria-label="段落样式"]';
      await selectParagraph('Unstyled dispatch');
      await valueOf(styleSelect, 'TransferNote');
      await until(() => evaluate(`(() => {
        const paragraph = ${unstyled};
        const run = paragraph?.querySelector('.word-run');
        return run && paragraph.style.marginLeft === '8pt' && paragraph.style.marginRight === '35pt'
          && getComputedStyle(run).color === 'rgb(35, 78, 110)';
      })()`), 'selecting a paragraph style updates the paper and keeps local right indentation');
      passed('DOCX-E101');

      await hit('open Word named style settings', '[role=tab][aria-label="设计"]');
      await hit('show malformed inherited styles', 'button[aria-label="样式继承问题"]');
      await until(() => evaluate('Boolean(' + ui('[role=menuitem][aria-label="FaultLoopA → FaultLoopB → FaultLoopA"]') + ')'),
        'the named style ribbon identifies the actual import cycle');
      await click('.document-pane .office-page');
      passed('DOCX-P130');

      const fillForm = async values => {
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          for (const [name, value] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label="' + name + '"]').value = value;
          form.requestSubmit();
        })()`);
        await waitForForm();
      };
      const modify = async (style, values) => {
        await hit('open named style modification', 'button[aria-label="修改样式"]');
        await hit('edit ' + style, '[role=menuitem][aria-label="' + style + ' · 段落"]');
        await fillForm(values);
      };
      await hit('create a native paragraph style', 'button[aria-label="新建样式"]');
      await fillForm({ '样式名称': 'Night Dispatch' });
      await until(() => evaluate('Boolean(' + ui(styleSelect + ' option[value="NightDispatch"]') + ')'), 'new style is offered immediately');
      await selectParagraph('Unstyled dispatch');
      await valueOf(styleSelect, 'NightDispatch');
      await until(() => evaluate(`${unstyled}?.style.marginRight === '35pt' && !${unstyled}.style.marginLeft`),
        'new paragraph style changes its adopted formatting and preserves the direct right indent');
      passed('DOCX-E102');

      await modify('MeasurementBase', { '样式字号（pt）': '20', '样式字体颜色（#RRGGBB）': '#0088C1', '样式段后距（pt）': '24' });
      await until(() => evaluate(`[ ${first}, ${sibling} ].every((p, index) => {
        const span = p?.querySelector('.word-run');
        const run = span && getComputedStyle(span);
        return run && Math.abs(parseFloat(run.fontSize) - 80/3) < .03 && run.color === 'rgb(0, 136, 193)'
          && p.style.marginBottom === (index ? '24pt' : '5pt');
      })`), 'editing the native parent style instantly restyles derived paragraphs with their local overrides');
      passed('DOCX-E104');

      await modify('TransferNote', { '父样式': 'ReleaseBase' });
      await until(() => evaluate(`[ ${first}, ${sibling} ].every(p => {
        const span = p?.querySelector('.word-run');
        const run = span && getComputedStyle(span);
        return run && run.fontFamily.includes('Georgia') && Math.abs(parseFloat(run.fontSize) - 68/3) < .03
          && run.fontStyle === 'italic' && p.style.marginLeft === '28pt';
      })`), 'changing the named parent applies the new font and layout live');
      passed('DOCX-E103');

      await hit('delete an unused native style', 'button[aria-label="删除未使用样式"]');
      await fillForm({ '要删除的样式': 'SpareJacket' });
      await until(() => evaluate('!' + ui(styleSelect + ' option[value="SpareJacket"]')), 'deleted style leaves the paragraph picker');
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project, name)));
      for (const part of ['word/styles.xml', 'word/stylesWithEffects.xml']) {
        const styles = Buffer.from(saved[part]).toString();
        assert.doesNotMatch(styles, /w:styleId="SpareJacket"/u);
        assert.match(styles, /w:styleId="NightDispatch"/u);
        assert.match(styles, /w:styleId="TransferNote"[^>]*>(?:(?!<\/w:style>)[\s\S])*?<w:basedOn w:val="ReleaseBase"/u);
      }
      passed('DOCX-E105');
      await shot('checklist-docx-named-styles');
      await toggleMax(false);
    }

    {
      const name = 'docx-17-paragraph-surfaces-and-tabs.docx';
      await openOffice(name, '.office-page[data-document-page="2"]');
      await hit('use the physical ruler scale', '.word-zoom-controls button[aria-label="原始大小"]');
      await until(() => evaluate(ui('.office-page') + '?.style.zoom === "1"'), 'the original paper is unscaled');
      const p = prefix => `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)})))`;
      const decimal = (prefix, position) => evaluate(`(() => {
        const paragraph = ${p(prefix)};
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
        for (let part = walker.nextNode(); part; part = walker.nextNode()) {
          const sign = part.data.indexOf(',');
          if (sign < 0) continue;
          const range = document.createRange();
          range.setStart(part, sign); range.setEnd(part, sign + 1);
          return Math.abs(range.getBoundingClientRect().left - paragraph.getBoundingClientRect().left - ${position * 4 / 3}) < 2;
        }
        return false;
      })()`);
      await until(async () => await decimal('Intake A', 156.25) && await decimal('Reference B', 156.25), 'different-width numbers align at the native comma radix');
      assert.ok(await evaluate(`(() => {
        const paragraph = ${p('Intake A')};
        const bar = paragraph.querySelector('[data-word-tab-bar]');
        const marker = paragraph.querySelector('[data-word-tab]');
        return marker.dataset.wordTabLeader === 'dot' && marker.getBoundingClientRect().width > 60
          && Math.abs(bar.getBoundingClientRect().left - paragraph.getBoundingClientRect().left - 308*4/3) < 2;
      })()`), 'the native leading and bar rule have a visible rendered extent');
      passed('DOCX-R035');
      const between = '[data-word-border-edge="between"]';
      const top = '[data-word-border-edge="top"]';
      assert.ok(await evaluate(`Boolean(${p('Observed pressure')}.querySelector(${JSON.stringify(between)}))
        && !${p('Repeat the reading')}.querySelector(${JSON.stringify(top)})`), 'equal adjacent native borders share their authored between stroke');
      passed('DOCX-P124');
      const select = async prefix => {
        await until(() => evaluate(`(() => {
          const paragraph = ${p(prefix)};
          if (!paragraph) return false;
          paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
          return paragraph.classList.contains('office-active-object');
        })()`), 'select Word paragraph ' + prefix);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      const surface = async (label, values) => {
        await hit(label, 'button[aria-label="' + label + '"]:not(:disabled)');
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          for (const [name, value] of Object.entries(${JSON.stringify(values)})) {
            form.querySelector('[aria-label="' + name + '"]').value = value;
          }
          form.requestSubmit();
        })()`);
        await waitForForm();
      };
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open paragraph formatting ribbon', '[role=tab][aria-label="开始"]');
      await select('Editable row');
      await surface('制表位', { '制表位位置（pt）': '144', '制表位对齐': 'decimal', '前导符': 'middleDot' });
      await until(() => decimal('Editable row', 144), 'changing the native tab stop changes the actual type position');
      assert.ok(await evaluate(`${p('Editable row')}.querySelector('[data-word-tab]').dataset.wordTabLeader === 'middleDot'`));
      passed('DOCX-E089');
      await select('Observed pressure');
      await surface('段落边框', { '边框位置': 'top', '边框样式': 'double', '边框宽度（pt）': '2.25', '距正文（pt）': '1', '边框颜色': '#197351' });
      await until(() => evaluate(`(() => {
        const first = ${p('Observed pressure')};
        const second = ${p('Repeat the reading')};
        return first.querySelector(${JSON.stringify(top)})?.style.borderTopStyle === 'double'
          && Boolean(second.querySelector(${JSON.stringify(top)})) && !first.querySelector(${JSON.stringify(between)});
      })()`), 'editing one neighboring border breaks the group and paints both outer sides');
      passed('DOCX-E090');
      await surface('段落底纹', { '底纹图案': 'pct25', '底纹背景色': '#fcf2d5', '底纹图案色': '#226e5e' });
      await until(() => evaluate(`${p('Observed pressure')}?.style.backgroundColor === 'rgb(252, 242, 213)'
        && ${p('Observed pressure')}.style.backgroundImage.startsWith('radial-gradient(')`), 'the paper shows both authored shading colors and the chosen pattern');
      passed('DOCX-E091');
      await select('درجة الحرارة');
      const directions = () => evaluate(`(() => {
        const paragraph = ${p('درجة الحرارة')};
        const runs = Array.from(paragraph.querySelectorAll('.word-run'));
        return { dir: paragraph.dir, mark: runs.map(run => run.dir), x: runs.map(run => run.getBoundingClientRect().x), text: paragraph.textContent };
      })()`);
      const ltr = await directions();
      assert.equal(ltr.dir, 'ltr');
      assert.deepEqual(ltr.mark, ['rtl', '', 'rtl']);
      assert.ok(ltr.x[0] < ltr.x[2]);
      await hit('change paragraph to right to left', 'button[aria-label="从右向左"]:not(:disabled)');
      await until(async () => (await directions()).dir === 'rtl', 'right to left paragraph direction takes effect');
      const rtl = await directions();
      assert.equal(rtl.text, ltr.text);
      assert.ok(rtl.x[0] > rtl.x[2]);
      passed('DOCX-E093', 'DOCX-R033');
      await shot('checklist-docx-paragraph-surfaces-and-tabs');

      await evaluate(`${p('Pressure gate')}.scrollIntoView({ block: 'center' })`);
      await select('Pressure gate');
      await hit('open column boundary controls', '[role=tab][aria-label="布局"]');
      const columnOf = prefix => evaluate(`(() => {
        const col = ${p(prefix)}?.closest('.word-column');
        return col ? Array.from(col.parentElement.children).indexOf(col) : -1;
      })()`);
      assert.equal(await columnOf('Pressure gate'), 0);
      await hit('set column break before selected paragraph', 'button[aria-label="段前分栏"]:not(:disabled)');
      await until(async () => await columnOf('Pressure gate') === 1 && await columnOf('Column tail record') === 1, 'the break moves the selected native paragraph to the next column');
      await select('Pressure gate');
      await hit('set column break after selected paragraph', 'button[aria-label="段后分栏"]:not(:disabled)');
      await until(async () => await columnOf('Pressure gate') === 1 && await columnOf('Column tail record') === 2, 'the next paragraph moves across the trailing boundary');
      await select('Pressure gate');
      await hit('remove the first native boundary', 'button[aria-label="段前分栏"][aria-pressed=true]');
      await until(async () => await columnOf('Pressure gate') === 0 && await columnOf('Column tail record') === 1, 'the trailing edge stays after clearing the leading edge');
      await select('Pressure gate');
      await hit('restore the leading boundary', 'button[aria-label="段前分栏"][aria-pressed=false]');
      await until(async () => await columnOf('Column tail record') === 2, 'both authored column breaks take effect in the original paper');
      await saveDocument();
      const source = Buffer.from(unzipSync(readFileSync(join(project, name)))['word/document.xml']).toString();
      assert.equal([...source.matchAll(/<w:br w:type="column"/gu)].length, 2);
      assert.match(source, /<w:tab w:val="decimal" w:pos="2880" w:leader="middleDot"/u);
      assert.match(source, /<w:shd w:val="pct25" w:color="226E5E" w:fill="FCF2D5"/u);
      passed('DOCX-E092');
      await evaluate(`${p('Pressure gate')}.scrollIntoView({ block: 'center' })`);
      await shot('checklist-docx-column-boundaries');
      await toggleMax(false);
    }

    // Verify actual line placement and edit the source behind a page fragment.
    {
      const name = 'docx-15-paragraph-pagination.docx';
      await openOffice(name, '.office-page[data-document-page="9"]');
      await hit('show original Word paper dimensions', '.word-zoom-controls button[aria-label="原始大小"]');
      await until(() => evaluate(ui('.office-page') + '?.style.zoom === "1"'), 'paragraph pagination uses original paper dimensions');
      const paragraphs = label => `Array.from(document.querySelectorAll('.office-page p')).filter(p => p.textContent.includes(${JSON.stringify(label)}))`;
      const groups = label => evaluate(`${paragraphs(label)}.map(p => [Number(p.closest('.office-page').dataset.documentPage),
        Array.from(p.textContent.matchAll(new RegExp(${JSON.stringify(label + ' (?:LINE )?([0-9]+)')}, 'gu')), match => Number(match[1]))])`);
      await until(async () => JSON.stringify(await groups('ORPHAN DEFAULT')) === '[[3,[1,2,3,4]]]', 'default Word widow control keeps a line off the previous page');
      assert.deepEqual(await groups('ORPHAN DISABLED'), [[4, [1]], [5, [2, 3, 4]]]);
      assert.deepEqual(await groups('WIDOW TAIL'), [[6, [1, 2]], [7, [3, 4]]]);
      passed('DOCX-R036');
      assert.deepEqual(await groups('STAY TOGETHER'), [[9, [1, 2, 3, 4]]]);
      const oversized = await groups('OVERSIZE PARAGRAPH');
      assert.ok(oversized.length > 1);
      assert.deepEqual(oversized.flatMap(([, lines]) => lines), Array.from({ length: 30 }, (_, index) => index + 1));
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open paragraph pagination controls', '[role=tab][aria-label="布局"]');
      const select = async label => {
        await until(() => evaluate(`(() => {
          const paragraph = ${paragraphs(label)}[0];
          if (!paragraph?.hasAttribute('data-paragraph')) return false;
          paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
          return paragraph.classList.contains('office-active-object');
        })()`), 'select Word paragraph ' + label);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      await select('STAY TOGETHER');
      await hit('disable Keep lines together on the selected paragraph', 'button[aria-label="段中不分页"][aria-pressed=true]');
      await until(async () => (await groups('STAY TOGETHER')).length === 2, 'native keep-lines changes are visible on two physical pages');
      assert.deepEqual((await groups('STAY TOGETHER')).map(([, lines]) => lines), [[1, 2], [3, 4]]);
      passed('DOCX-R038');
      await select('PAGE FLOW END');
      const setHeight = async (rule, points) => {
        await hit('open the authored paragraph line-height form', 'button[aria-label="设置行高"]:not(:disabled)');
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          form.querySelector('select[aria-label="规则"]').value = ${JSON.stringify(rule)};
          form.querySelector('input[aria-label="行高（pt）"]').value = ${JSON.stringify(points)};
          form.requestSubmit();
        })()`);
        await waitForForm();
      };
      const height = () => evaluate(`${paragraphs('PAGE FLOW END')}[0]?.getBoundingClientRect().height`);
      await setHeight('exact', '22.5');
      await until(() => evaluate(`(() => {
        const paragraph = ${paragraphs('PAGE FLOW END')}[0];
        return getComputedStyle(paragraph).lineHeight === '30px' && Math.abs(paragraph.getBoundingClientRect().height - 60) < 1;
      })()`), 'both lines of 22.5-point fixed spacing stay 30 CSS pixels even with taller characters');
      const fixedHeight = await height();
      await saveDocument();
      const savedXml = () => Buffer.from(unzipSync(readFileSync(join(project, name)))['word/document.xml']).toString();
      assert.match(savedXml(), /<w:spacing[^>]*w:line="450"[^>]*w:lineRule="exact"/u);
      passed('DOCX-E087');
      await select('PAGE FLOW END');
      await setHeight('atLeast', '14.25');
      await until(async () => await height() > fixedHeight, 'minimum spacing grows to fit the original 30-point text');
      const sourceOffset = await evaluate(`(() => {
        const fragment = ${paragraphs('Measurement-')}.find(p => Number(p.dataset.wordFragmentStart) > 0);
        if (!fragment) return;
        fragment.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
        return Number(fragment.dataset.wordFragmentStart);
      })()`);
      assert.ok(sourceOffset > 0, 'automatic line wrapping creates a continuation in a later page');
      const input = '.document-inline-input';
      await until(() => evaluate(`Boolean(${ui(input)})`), 'the continuation opens its native paragraph editor');
      const [source, caret] = await evaluate(`[${ui(input)}.value, ${ui(input)}.selectionStart]`);
      assert.equal(caret, sourceOffset);
      assert.match(source, /Measurement-001[\s\S]+Measurement-060/u);
      await evaluate(`(() => {
        const field = ${ui(input)};
        field.value = ${JSON.stringify(source.slice(0, caret) + 'Verified ' + source.slice(caret))};
        field.blur();
      })()`);
      await until(() => evaluate(`${paragraphs('Measurement-')}.some(p => p.textContent.includes('Verified'))`), 'changing a continuation reflows the same source paragraph');
      await saveDocument();
      assert.match(savedXml(), /<w:spacing[^>]*w:line="285"[^>]*w:lineRule="atLeast"/u);
      assert.match(savedXml(), /Measurement-001[\s\S]+Verified [\s\S]+Measurement-060/u);
      passed('DOCX-E088');
      await shot('checklist-docx-paragraph-pagination');
      await toggleMax(false);
    }
    // End of paragraph pagination checks.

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

    const wordPaper = 'docx-09-section-paper-settings.docx';
    await openOffice(wordPaper, '.office-page[data-section="word:section:1"]');
    const firstPaper = '.office-page[data-section="word:section:0"][data-document-page="1"]';
    await until(() => evaluate(ui(firstPaper) + '?.dataset.gutterSide === "left"'), 'odd Word page places the gutter on the binding edge');
    assert.ok(Math.abs(await evaluate('parseFloat(' + ui(firstPaper) + '.style.getPropertyValue("--page-left"))') - (47 + 18) * 4 / 3) < .001);
    const secondPaper = '.office-page[data-section="word:section:1"][data-document-page="2"]';
    assert.equal(await evaluate(ui(secondPaper) + '?.dataset.gutterSide'), 'left');
    assert.ok(Math.abs(await evaluate('parseFloat(' + ui(secondPaper) + '.style.getPropertyValue("--page-left"))') - (46 + 24) * 4 / 3) < .001);
    await valueOf('.document-reading-controls input[type=number]', '2');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('Word paper layout tab', '[role=tab][aria-label="布局"]');
    await hit('native Word binding gutter', 'button[aria-label="装订线"]');
    const wordGutter = '.form-popover input[aria-label="装订线宽度（pt）"]';
    assert.equal(await evaluate(ui(wordGutter) + '.value'), '24');
    await evaluate(`(() => { const input = ${ui(wordGutter)}; input.value = '36'; input.form.requestSubmit(); })()`);
    await until(() => evaluate(`Math.abs(parseFloat(${ui(secondPaper)}?.style.getPropertyValue('--page-left')) - (46+36)*4/3) < .001`), 'gutter updates the current section on paper');
    await saveDocument();
    assert.match(Buffer.from(unzipSync(readFileSync(join(project, wordPaper)))['word/document.xml']).toString(), /w:gutter="720"/u);
    await readable('saved Word gutter returns to the reader');
    passed('DOCX-E127');
    await toggleMax(false);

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

    const splitWord = 'docx-11-section-caret.docx';
    await openOffice(splitWord, '.office-page');
    assert.deepEqual(await evaluate(`(() => {
      const nodes = [...document.querySelectorAll('.office-page > p, .office-page .word-column > p')];
      const page = text => nodes.find(p => p.textContent.includes(text)).closest('.office-page').dataset.documentPage;
      return ['Earlier soft boundary stays', 'Text before the author break.', 'Explicit author break begins'].map(page);
    })()`), ['2', '2', '3']);
    passed('DOCX-R047');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('Word layout for a break inside a formatted run', '[role=tab][aria-label="布局"]');
    const caretText = 'Start check. Crossing gate crew logged evidence. Handoff checklist';
    await caretIn(caretText, caretText.indexOf('gate'));
    await hit('open the section break menu', 'button[aria-label="分节符"]:not(:disabled)');
    await hit('add a continuous break at the live caret', '[role=menuitem][aria-label="连续"]');
    await until(() => evaluate(`(() => {
      const paragraphs = [...document.querySelectorAll('.office-page p[data-paragraph]')];
      const prefix = paragraphs.find(p => p.textContent === 'Start check. Crossing ');
      const suffix = paragraphs.find(p => p.textContent.startsWith('gate crew logged evidence.'));
      return Boolean(prefix && suffix && prefix.closest('.office-page') === suffix.closest('.office-page') && suffix.querySelector('a[href="https://example.org/handoff"]'));
    })()`), 'the caret splits the bold run without moving continuous text off the page');
    await saveDocument();
    const splitPart = Buffer.from(unzipSync(readFileSync(join(project, splitWord)))['word/document.xml']).toString();
    assert.match(splitPart, /<w:t xml:space="preserve">Crossing <\/w:t>/u);
    assert.match(splitPart, /<w:bookmarkStart\b[^>]+HandoffGate[\s\S]+<w:t>gate crew<\/w:t>[\s\S]+<w:bookmarkEnd\b/u);
    await shot('checklist-word-section-caret');
    await readable('the saved caret split reopens in read mode');
    await toggleMax(false);

    await openOffice('docx-03-repeated-table-headers.docx', '.office-page table');
    const tables = await evaluate(`Array.from(document.querySelectorAll('.office-page > table'), table => ({
      rows: table.rows.length, header: table.rows[0].textContent, widths: table.querySelectorAll('col').length,
      horizontal: Boolean(table.querySelector('td[colspan="2"]')), vertical: Boolean(table.querySelector('td[rowspan="2"]')),
    }))`);
    assert.ok(tables.length > 1);
    assert.equal(tables.reduce((rows, table) => rows + table.rows - 1, 1), 119);
    assert.ok(tables.every(table => table.header === tables[0].header && table.widths === 4));
    assert.ok(tables.some(table => table.horizontal));
    assert.ok(tables.some(table => table.vertical));
    assert.match(await evaluate(ui('.document-body') + '.textContent'), /NB-118/u);
    passed('DOCX-R048', 'DOCX-R049', 'DOCX-R050');
    await shot('checklist-docx-table');
    await click('button.document-mode[aria-label="编辑"]');
    const postedTableHeader = JSON.stringify(tables[0].header);
    const headerCopies = () => evaluate(`Array.from(document.querySelectorAll('.office-page > table')).filter(table =>
      table.rows[0]?.textContent === ${postedTableHeader}).length`);
    const toggleTableHeader = async () => {
      await until(() => evaluate(`(() => {
        const table = document.querySelector('.office-page > table');
        const paragraph = table?.rows[0]?.querySelector('p[data-paragraph]');
        if (!paragraph) return false;
        paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
        return paragraph.classList.contains('office-active-object');
      })()`), 'select the first row of the long native table');
      await hit('activate the contextual table ribbon', '[role=tab][aria-label="表格工具"]');
      await hit('toggle whether the selected first row repeats', 'button[aria-label="重复标题行"]:not(:disabled)');
    };
    await toggleTableHeader();
    await until(async () => await headerCopies() === 1, 'the repetition flag removes duplicate headers on following pages');
    await toggleTableHeader();
    await until(async () => await headerCopies() > 1, 'the restored header flag duplicates the first row on following pages');
    await saveDocument();
    await readable('repeat-header state reopens in read mode');
    assert.ok(await headerCopies() > 1);
    await toggleMax(false);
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
    await until(() => evaluate(ui('.worksheet-formula > input:last-child') + '.value === "=SUM(Inputs!B4:B6)"'), 'formula source remains visible');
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
    await pressEnter('.worksheet-formula > input:last-child', '50');
    await until(() => evaluate(ui('td[data-cell="B5"]') + '.textContent.trim() === "50"'), 'update the formula input');
    assert.equal(await gridValue('Calculations', 'C4'), '55');
    await hit('calculate the visible worksheet', 'button[aria-label="重算当前工作表"]');
    await until(() => evaluate(ui('td[data-cell="C4"]') + '.textContent.trim() === "77"'), 'current sheet recalculation publishes the fresh cache');
    passed('XLSX-E165');
    await gridValue('Inputs', 'B5');
    await pressEnter('.worksheet-formula > input:first-child', 'B5');
    await pressEnter('.worksheet-formula > input:last-child', '61');
    await until(() => evaluate(ui('td[data-cell="B5"]') + '.textContent.trim() === "61"'), 'second manual edit');
    await hit('calculate all worksheets', 'button[aria-label="重新计算"]');
    await gridValue('Calculations', 'C4', '88');
    passed('XLSX-E164');
    await valueOf(calcSettings, 'auto');
    await until(() => evaluate(ui(calcSettings) + '?.value === "auto"'), 'automatic calculation selected');
    await gridValue('Inputs', 'B5');
    await pressEnter('.worksheet-formula > input:first-child', 'B5');
    await pressEnter('.worksheet-formula > input:last-child', '25');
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
      + ' && ' + ui('.worksheet-formula > input:last-child') + '?.value === "=1/0"'), 'error navigation selects the original formula');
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
    const formulaInput = '.worksheet-formula > input:last-child';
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
    await pressEnter('.worksheet-formula > input:last-child', '33');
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
      await pressEnter('.worksheet-formula > input:last-child', '11');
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
      await pressEnter('.worksheet-formula > input:last-child', '50');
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
      await freeze('冻结活动格上方和左侧');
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
        ${ui('button[aria-label="冻结窗格"]')}.click();
        ${ui('[role=menuitem][aria-label="冻结活动格上方和左侧"]')}.click();
      })()`);
      await until(() => evaluate(`!${ui(fixedRows)} && Boolean(${ui(fixedColumns)})`), 'six columns are pinned without freezing rows');
      await saveDocument();
      assert.match(pane(), /xSplit="6"/u);
      assert.match(pane(), /topLeftCell="G1"/u);
      passed('XLSX-E142');
      await freeze('取消冻结');
      await until(() => evaluate(`!${ui(fixedRows)} && !${ui(fixedColumns)}`), 'all frozen regions disappear');
      await saveDocument();
      assert.equal(pane(), undefined);
      passed('XLSX-E143');
      await view();
      await hit('toggle the current sheet headings', 'button[aria-label="行列标题"]');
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
      const formulaBar = '.worksheet-formula > input:last-child';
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

    {
      const name = 'xlsx-24-axis-geometry-and-visibility.xlsx';
      const grid = '.worksheet-grid';
      const field = '.worksheet-formula > input:first-child';
      const col = index => `.worksheet-column-heads > [data-index="${index}"]`;
      const row = index => `.worksheet-row-heads > [data-index="${index}"]`;
      const square = address => `td[data-cell="${address}"]`;
      const rectangle = selector => evaluate(`(() => {
        const target = ${ui(selector)};
        const box = target?.getBoundingClientRect();
        return box && { width: box.width, height: box.height };
      })()`);
      const measured = async (selector, axis, expected) => until(async () => {
        const extent = (await rectangle(selector))?.[axis];
        return extent !== undefined && Math.abs(extent - expected) < 1;
      }, `${selector} is ${expected}px along its ${axis}`);
      const open = file => openOffice(file, grid);
      const go = async (selection, active = selection) => {
        await pressEnter(field, selection);
        await until(() => evaluate(`${ui(field)}?.value === ${JSON.stringify(selection)} &&
          ${ui('.worksheet-active-cell')}?.dataset.cell === ${JSON.stringify(active)}`), 'worksheet selects ' + selection);
      };
      const saveGeometry = async () => {
        await evaluate(`${ui(grid)}.setAttribute('data-checklist-before-save', '')`);
        await saveDocument();
        await until(() => evaluate(`Boolean(${ui(grid + ':not([data-checklist-before-save]) ' + square('B5'))})`),
          'the saved worksheet remounts and paints its updated grid');
      };
      const pointerAt = selector => until(() => mousePoint(selector), 'pointer can reach ' + selector);
      await resize(1536, 960);
      await open('xlsx-24b-axis-geometry-arial.xlsx');
      await gridValue('Measurements', 'B5', '81');
      await measured(col(2), 'width', 100);
      await measured(square('B5'), 'width', 100);
      await toggleMax(false);
      await open(name);
      await gridValue('Measurements', 'B5', '81');
      await measured(col(2), 'width', 175);
      await measured(col(3), 'width', 175);
      await measured(square('B5'), 'width', 175);
      await measured(col(6), 'width', 157);
      passed('XLSX-R029');
      await measured(square('B5'), 'height', 43);
      await measured(square('B7'), 'height', 24);
      await measured(square('B8'), 'height', 17);
      assert.equal(await evaluate(`Boolean(${ui(row(6))} || ${ui(col(4))} || ${ui(square('D6'))})`), false);
      passed('XLSX-R030');

      await hit('enable workbook geometry edits', 'button.document-mode[aria-label="编辑"]');
      const id = await activeDocument();
      const status = () => host.runtime.dispatch('document.status', { id });
      await hit('show the workbook view ribbon', '[role=tab][aria-label="视图"]');
      const zoom = '.zoom-controls input[data-zoom]';
      await until(() => evaluate(`Boolean(${ui(zoom)})`), 'the zoom control is available');
      await valueOf(zoom, '125%');
      await until(() => evaluate(`${ui(grid)}.style.zoom === '1.25'`), 'grid zoom is set to 125 percent');
      await go('B5:C5', 'C5');
      const guide = '.worksheet-resize-guide:not([hidden])';
      const moveHandle = async (header, x, y, cancel = false) => {
        const at = await pointerAt(header + ' .worksheet-heading-resize');
        await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1 });
        const position = { x: at.x + x, y: at.y + y };
        await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...position, button: 'left', buttons: 1 });
        await until(() => evaluate(`Boolean(${ui(guide)})`), 'dragging an axis shows the live guide');
        if (cancel) {
          await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
          await until(() => evaluate(`!${ui(guide)}`), 'Escape cancels resize and clears the guide');
        }
        await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...position, button: 'left', buttons: 0, clickCount: 1 });
        await until(() => evaluate(`!${ui(guide)}`), 'the temporary resize guide is removed');
      };
      const original = await status();
      await moveHandle(col(2), 52.5, 0);
      await measured(col(2), 'width', 217 * 1.25);
      await measured(col(3), 'width', 175 * 1.25);
      await measured(square('B5'), 'width', 217 * 1.25);
      assert.equal((await status()).cursor, original.cursor + 1);
      await go('B5:C5', 'C5');
      await hit('undo one native column resize', 'button[aria-label="撤销"]:not(:disabled)');
      await measured(col(2), 'width', 175 * 1.25);
      assert.equal((await status()).dirty, false);
      await hit('redo one native column resize', 'button[aria-label="重做"]:not(:disabled)');
      await measured(col(2), 'width', 217 * 1.25);
      assert.equal(await evaluate(`${ui(field)}.value`), 'B5:C5');
      await saveGeometry();
      passed('XLSX-E123');

      await moveHandle(row(5), 0, 30, true);
      assert.equal((await status()).dirty, false);
      await measured(square('B5'), 'height', 43 * 1.25);
      await moveHandle(row(5), 0, 30);
      await measured(row(5), 'height', 67 * 1.25);
      await measured(square('B5'), 'height', 67 * 1.25);
      await measured(square('B8'), 'height', 17 * 1.25);
      assert.equal(await evaluate(`${ui(field)}.value`), 'B5:C5');
      await saveGeometry();
      passed('XLSX-E124');

      const visibility = async label => {
        await hit('show spreadsheet cell ribbon', '[role=tab][aria-label="开始"]');
        await hit('open row and column visibility commands', 'button[aria-label="行列可见性"]');
        await hit(label, `[role=menuitem][aria-label="${label}"]`);
      };
      const at = await pointerAt(row(7));
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'right', buttons: 2, clickCount: 1 });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'right', buttons: 0, clickCount: 1 });
      await hit('hide via the row heading context menu', '[role=menuitem][aria-label="隐藏第 7 行"]');
      await until(() => evaluate(`!${ui(row(7))} && !${ui(square('B7'))}`), 'row 7 no longer occupies the grid');
      await go('C5');
      await visibility('隐藏所选列');
      await until(() => evaluate(`!${ui(col(3))} && !${ui(square('C5'))}`), 'column C no longer occupies the grid');
      await saveGeometry();
      const hiddenFile = readFileSync(join(project, name));
      const reopened = async (filename, bytes) => {
        const path = join(project, filename);
        writeFileSync(path, bytes);
        const doc = await host.runtime.dispatch('document.open', { workspace: workspace.id, path });
        const view = async params => (await host.runtime.dispatch('document.preview', { id: doc.id, ...params })).content;
        const sheets = (await view({ view: 'workbench' })).workbook.sheets;
        const measured = (await view({ view: 'grid', sheet: sheets[0].id, rowStart: 5, rowCount: 3, columnStart: 2, columnCount: 3 })).rows.flatMap(row => row.cells);
        const audit = (await view({ view: 'grid', sheet: sheets[1].id, rowStart: 5, rowCount: 1, columnStart: 2, columnCount: 1 })).rows[0].cells[0];
        assert.equal(measured.find(cell => cell.ref === 'D6').value, '135');
        assert.equal(audit.formulaBarValue, '=Measurements!D6');
        assert.equal(audit.value, '135');
        return sheets[0].layout;
      };
      const hidden = await reopened('axis-geometry-hidden-copy.xlsx', hiddenFile);
      assert.ok(hidden.rows.find(row => row.row === 7).hidden);
      assert.ok(hidden.columns.find(col => col.min <= 3 && col.max >= 3).hidden);
      passed('XLSX-E127');

      await hit('reveal the adjacent hidden columns with the heading marker', '.worksheet-column-heads .worksheet-hidden-axis[data-first="3"][data-last="4"]');
      await gridValue('Measurements', 'D5', '40');
      await measured(col(4), 'width', 276 * 1.25);
      await pressEnter(field, 'A6:A7');
      await until(() => evaluate(`${ui(field)}?.value === 'A6:A7'`), 'the hidden row range is selected by address');
      await visibility('取消隐藏所选行');
      await gridValue('Measurements', 'D6', '135');
      await measured(row(6), 'height', 50 * 1.25);
      await saveGeometry();
      const saved = readFileSync(join(project, name));
      const restored = await reopened('axis-geometry-restored-copy.xlsx', saved);
      assert.deepEqual(restored.rows.filter(row => [5, 6].includes(row.row)).map(row => [row.height, row.hidden]), [[50.25, false], [37.5, false]]);
      assert.deepEqual(restored.columns.filter(col => col.min >= 2 && col.min <= 4).map(col => [col.width, Boolean(col.hidden)]),
        [[15.46484375, false], [12.5, false], [19.75, false]]);
      if (process.env.MOKREW_TEST_SCREENSHOTS) {
        writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-xlsx-axis-hidden.xlsx'), hiddenFile);
        writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-xlsx-axis-restored.xlsx'), saved);
      }
      passed('XLSX-E128');
      await shot('checklist-xlsx-axis-geometry');
      await toggleMax(false);
      await resize(1280, 900);
    }

    // XLSX-MERGES-BEGIN
    {
      const name = 'xlsx-25-merge-anchors-and-edit-policy.xlsx';
      const field = '.worksheet-formula > input:first-child';
      const formula = '.worksheet-formula > input:last-child';
      const cell = ref => 'td[data-cell="' + ref + '"]';
      const active = ref => '.worksheet-active-cell[data-cell="' + ref + '"]';
      const go = async (range, ref, shown = range) => {
        await pressEnter(field, range);
        await until(() => evaluate(`${ui(field)}?.value === ${JSON.stringify(shown)} && Boolean(${ui(active(ref))})`),
          `the selection ${range} identifies the edit cell ${ref}`);
      };
      const span = (ref, text, rows, columns) => until(() => evaluate(`(() => {
        const td = ${ui(cell(ref))};
        return td?.rowSpan === ${rows} && td?.colSpan === ${columns} && td.textContent === ${JSON.stringify(text)};
      })()`), `the anchor ${ref} paints once across ${rows} rows and ${columns} columns`);
      const scroller = '.worksheet-scroll';
      const ribbon = label => '.office-ribbon-body button[aria-label="' + label + '"]:not(:disabled)';
      const option = label => '[role=menuitem][aria-label="' + label + '"]:not([aria-disabled="true"])';
      const press = key => evaluate(`${ui(scroller)}.dispatchEvent(new KeyboardEvent('keydown', {
        key: ${JSON.stringify(key)}, bubbles: true,
      }))`);
      const inspect = async (id, sheet, request) => (await host.runtime.dispatch('document.preview', { id, sheet, ...request })).content;
      await resize(1536, 960);
      await openOffice(name, '.worksheet-grid');
      await gridValue('Layout', 'B5', 'P1 transfer clearance');
      await until(() => evaluate(`Boolean(${ui('.worksheet-cross-merge ' + cell('B5'))})
        && document.querySelectorAll(${JSON.stringify(cell('B5'))}).length === 1`), 'one anchor covers both freeze boundaries');
      await span('B9', 'Chain B', 3, 1);
      await hit('open the native worksheet print projection', '.document-reading-controls button[aria-label="打印预览"]');
      const paper = '.sheet-paper[data-document-page="1"] td[title="B5"]';
      await until(() => evaluate(`${ui(paper)}?.textContent === 'P1 transfer clearance'
        && ${ui(paper)}.rowSpan === 3 && ${ui(paper)}.colSpan === 3`), 'print retains the native anchor and its two spans');
      await hit('return to the worksheet grid', '.document-reading-controls button[aria-label="工作表网格"]');
      await until(() => evaluate(`Boolean(${ui(cell('G14'))})`), 'worksheet grid finishes repainting after print');
      await evaluate(`${ui(scroller)}.scrollTo(1200, 1000)`);
      await until(() => evaluate(`${ui(scroller)}?.scrollTop >= 950 && ${ui(scroller)}.scrollLeft >= 1150
        && ${ui(cell('G14'))}?.textContent === 'Distant survey corridor'`), 'the anchor value paints even when its real row and column are outside the grid window');
      passed('XLSX-R031');
      await hit('enable worksheet editing', 'button.document-mode[aria-label="编辑"]');
      await until(() => evaluate(`Boolean(${ui(field)} && ${ui('.worksheet-formula-editing')})`), 'edit formula bar is mounted');
      await go('C6', 'B5', 'B5');
      assert.equal(await evaluate(`${ui(formula)}.value`), 'P1 transfer clearance');
      await press('ArrowRight');
      await until(() => evaluate(`${ui(field)}?.value === 'E5' && Boolean(${ui(active('E5'))})`), 'the arrow passes the complete merged region');
      await go('D7', 'B5', 'B5');
      await press('F2');
      await until(() => evaluate(`${ui(cell('B5') + ' input')}?.value === 'P1 transfer clearance'`),
        'F2 opens the actual upper-left editor for a covered address');
      await pressEnter(cell('B5') + ' input', 'P1 transfer clearance reviewed');
      await gridValue('Layout', 'B5', 'P1 transfer clearance reviewed');
      assert.equal(await evaluate(`Boolean(${ui(cell('D7'))})`), false);
      passed('XLSX-E048');

      const id = await activeDocument();
      const status = () => host.runtime.dispatch('document.status', { id });
      await hit('show the home commands for merged selections', '[role=tab][aria-label="开始"]');
      const unmergeButton = ribbon('取消合并');
      await until(() => evaluate(`Boolean(${ui(unmergeButton)} && ${ui(active('B5'))})`), 'the original merged selection is active');
      const beforeUnmerge = await status();
      await evaluate(`(() => {
        const name = ${ui(field)};
        const control = ${ui(unmergeButton)};
        name.focus();
        name.value = 'B7:B10';
        name.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
        if (name.value !== 'B5:B10') throw new Error('The latest selection did not resolve to the expected range');
        control.click();
      })()`);
      await until(async () => {
        const result = await inspect(id, undefined, { view: 'workbench' });
        const ranges = result.workbook.sheets[0].merges.map(item => item.reference);
        return !ranges.includes('B5:D7') && !ranges.includes('B9:B11') && ranges.includes('F7:H7');
      }, 'the immediate unmerge command uses both ranges in the current selection');
      await span('B5', 'P1 transfer clearance reviewed', 1, 1);
      await go('B9', 'B9');
      await span('B9', 'Chain B', 1, 1);
      await go('F7', 'F7');
      await span('F7', 'Gate 12 dock window', 1, 3);
      assert.equal((await status()).cursor, beforeUnmerge.cursor + 1);
      assert.ok(await evaluate(`Boolean(${ui(cell('D7'))} && ${ui(cell('B10'))})`));
      passed('XLSX-E134');

      await gridValue('Editing', 'C5', '11');
      await go('B5:D6', 'D6');
      const beforeMerge = await status();
      const mergeButton = ribbon('合并单元格');
      const safe = option('其他单元格为空时合并');
      const keep = option('保留左上格并清空其他内容');
      await hit('open merge rules for the populated region', mergeButton);
      await until(() => evaluate(`Boolean(${ui(safe)} && ${ui(keep)})`), 'both merge rules are shown');
      await evaluate("document.dispatchEvent(new KeyboardEvent('keydown', {key:'Escape', bubbles:true}))");
      await until(() => evaluate(`!${ui(keep)}`), 'Escape closes the rule menu without a revision');
      assert.equal((await status()).cursor, beforeMerge.cursor);
      assert.equal(await gridValue('Editing', 'C5', '11'), '11');
      await hit('reopen the same merge rules', mergeButton);
      await hit('select the upper-left retention rule', keep);
      await span('B5', '74', 2, 3);
      assert.equal(await evaluate(`Boolean(${ui(cell('C5'))} || ${ui(cell('D5'))})`), false);
      await gridValue('Audit', 'B6', '0');
      await gridValue('Audit', 'B7', '0');
      await gridValue('Audit', 'B8', '74');
      await hit('undo the content-removing merge', 'button[aria-label="撤销"]:not(:disabled)');
      await gridValue('Audit', 'B8', '99');
      await gridValue('Editing', 'C5', '11');
      await hit('redo the merge with the same rule', 'button[aria-label="重做"]:not(:disabled)');
      await span('B5', '74', 2, 3);
      await go('B8:C8', 'C8');
      await hit('open merge rules for an empty covered cell', mergeButton);
      await hit('use the empty-only merge rule', safe);
      await span('B8', 'Ready for release', 1, 2);
      await saveDocument();
      const saved = readFileSync(join(project, name));
      const path = join(project, 'xlsx-25-reopened-copy.xlsx');
      writeFileSync(path, saved);
      const reopened = await host.runtime.dispatch('document.open', { workspace: workspace.id, path });
      const sheets = (await inspect(reopened.id, undefined, { view: 'workbench' })).workbook.sheets;
      assert.equal(sheets[0].merges.some(merge => merge.reference === 'B5:D7' || merge.reference === 'B9:B11'), false);
      assert.ok(sheets[0].merges.some(merge => merge.reference === 'F7:H7'));
      assert.ok(sheets[1].merges.some(merge => merge.reference === 'B5:D6' && merge.topLeftCell === 'B5'));
      assert.ok(sheets[1].merges.some(merge => merge.reference === 'B8:C8' && merge.topLeftCell === 'B8'));
      const audit = await inspect(reopened.id, sheets[2].id, { view: 'grid', rowStart: 5, rowCount: 5, columnStart: 2, columnCount: 1 });
      assert.deepEqual(audit.rows.map(row => String(row.cells[0].value)), ['74', '0', '0', '74', '11']);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'xlsx-25-desktop-saved.xlsx'), saved);
      passed('XLSX-E133');
      await shot('checklist-xlsx-merge-rules');
      await toggleMax(false);
      await resize(1280, 900);
    }
    // XLSX-MERGES-END

    // XLSX-METADATA-BEGIN
    {
      const name = 'xlsx-26-metadata-merge-and-split.xlsx';
      const field = '.worksheet-formula > input:first-child';
      const cell = ref => `td[data-cell="${ref}"]`;
      const active = ref => `.worksheet-active-cell[data-cell="${ref}"]`;
      const ribbon = label => `.office-ribbon-body button[aria-label="${label}"]:not(:disabled)`;
      const go = async (range, ref) => {
        await pressEnter(field, range);
        await until(() => evaluate(`Boolean(${ui(active(ref))})`), `metadata worksheet selects ${range}`);
      };
      const span = (ref, text, rows, columns) => until(() => evaluate(`(() => {
        const td = ${ui(cell(ref))};
        return td?.rowSpan === ${rows} && td?.colSpan === ${columns} && td.textContent.trim() === ${JSON.stringify(text)};
      })()`), `metadata anchor ${ref} spans ${rows} rows and ${columns} columns`);
      const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree,
        'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
      const inspect = (session, tab, ref) => [...session.ast().worksheets.values()][tab].cells.find(cell => cell.reference === ref);
      const types = block => block?.records.map(({ type, valueIndex }) => [type.name, valueIndex]);
      await resize(1536, 960);
      await openOffice(name, '.worksheet-grid');
      await gridValue('Treatment', 'B5', 'Anchor clearance');
      await gridValue('Treatment', 'C6', 'Support clamp');
      await gridValue('Shared', 'B8', 'Anchor clearance');
      await gridValue('Treatment', 'B9', 'Split review');
      passed('XLSX-P112', 'XLSX-P113');

      await hit('enable metadata worksheet editing', 'button.document-mode[aria-label="编辑"]');
      await until(() => evaluate(`Boolean(${ui('.worksheet-formula-editing')})`), 'metadata formula bar is editable');
      await hit('show merged cell commands for metadata', '[role=tab][aria-label="开始"]');
      await go('B5:D6', 'D6');
      await hit('show the metadata merge policy', ribbon('合并单元格'));
      await hit('keep the rich upper-left cell', '[role=menuitem][aria-label="保留左上格并清空其他内容"]');
      await span('B5', 'Anchor clearance', 2, 3);
      await gridValue('Audit', 'B5', '0');
      await gridValue('Audit', 'B6', '0');
      await gridValue('Audit', 'B7', '11');

      await gridValue('Treatment', 'B9', 'Split review');
      await go('B9', 'B9');
      await hit('unmerge the split-metadata fixture range', ribbon('取消合并'));
      await span('B9', 'Split review', 1, 1);
      await gridValue('Treatment', 'C9', '');
      await saveDocument();
      const saved = readFileSync(join(project, name));
      const reopened = createXlsxDocumentSession(name, saved);
      assert.deepEqual(types(inspect(reopened, 0, 'B5').metadata.cell), [['ReviewKeep', 0], ['ReviewReplicate', 0]]);
      assert.equal(inspect(reopened, 0, 'C6').metadata, undefined);
      assert.equal(inspect(reopened, 0, 'C6').styleIndex > 0, true);
      assert.equal(inspect(reopened, 1, 'B5').metadata.richValue.displayText, 'Anchor clearance');
      assert.deepEqual(['B5', 'B6', 'B7', 'B8', 'B9'].map(ref => inspect(reopened, 2, ref).content.value), [0, 0, 11, 11, true]);
      assert.equal(inspect(reopened, 2, 'G5').formula.kind, 'dynamicArray');
      passed('XLSX-E133');

      assert.equal(inspect(reopened, 0, 'B9').metadata.richValue.displayText, 'Split review');
      assert.deepEqual(types(inspect(reopened, 0, 'C9').metadata.cell), [['ReviewNeighbor', 0], ['ReviewReplicate', 0]]);
      assert.deepEqual(types(inspect(reopened, 0, 'C9').metadata.value), [['ValueNeighbor', 0], ['ValueReplicate', 1]]);
      assert.deepEqual(types(inspect(reopened, 0, 'C10').metadata.cell), [['ReviewReplicate', 0]]);
      assert.deepEqual(types(inspect(reopened, 0, 'C10').metadata.value), [['ValueReplicate', 1]]);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'xlsx-26-desktop-saved.xlsx'), saved);
      passed('XLSX-E134');
      await shot('checklist-xlsx-merge-metadata');
      await toggleMax(false);
      await resize(1280, 900);
    }
    // XLSX-METADATA-END

    // XLSX-TEXT-LAYOUT-BEGIN
    {
      const name = 'xlsx-27-text-layout-and-auto-fit.xlsx';
      const ref = address => `.worksheet-window td[data-cell="${address}"]`;
      const field = '.worksheet-formula > input:first-child';
      const formulaValue = '.worksheet-formula > input:last-child';
      const spill = address => `.worksheet-overflow-text[data-source-cell="${address}"]`;
      const lineText = address => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(ref(address) + ' .worksheet-cell-line')}), node => node.textContent)`);
      const cellRect = address => evaluate(ui(ref(address)) + '.getBoundingClientRect().toJSON()');
      const pixelImage = async () => {
        const { data } = await call('Page.captureScreenshot', { format: 'png' });
        const image = await loadImage(Buffer.from(data, 'base64'));
        const context = createCanvas(image.width, image.height).getContext('2d');
        context.drawImage(image, 0, 0);
        return context;
      };
      const ink = (image, rect, test, top = rect.top, bottom = rect.bottom) => {
        const x = Math.ceil(rect.left + 1);
        const y = Math.ceil(top + 1);
        const block = image.getImageData(x, y, Math.max(1, Math.floor(rect.right - 1) - x), Math.max(1, Math.floor(bottom - 1) - y));
        let count = 0;
        for (let index = 0; index < block.data.length; index += 4) {
          if (test(block.data[index], block.data[index + 1], block.data[index + 2])) count++;
        }
        return count;
      };
      const blue = (r, g, b) => r < 95 && g >= r + 12 && b >= g + 18;
      const red = (r, g, b) => r >= g + 28 && r >= b + 28 && g < 125;
      await resize(1536, 960);
      await openOffice(name, '.worksheet-grid');
      await gridValue('Overflow', 'B5', 'OPEN RUN 47 EAST SHIPPING RELEASE');
      const overflow = await evaluate(`Array.from(document.querySelectorAll('.worksheet-overflow-text'), node => node.dataset.sourceCell)`);
      for (const address of ['B5', 'E8', 'D9', 'B12', 'B13']) assert.ok(overflow.includes(address), address);
      for (const address of ['B6', 'B7', 'B10', 'B11']) assert.ok(!overflow.includes(address), address);
      assert.equal(overflow.filter(address => address === 'D9').length, 2);
      const initialInk = await pixelImage();
      for (const address of ['C5', 'D5', 'D8', 'C9', 'E9', 'C12', 'D13']) {
        assert.ok(ink(initialInk, await cellRect(address), blue) >= 4, address);
      }
      for (const address of ['C6', 'C7', 'C10', 'D11']) assert.equal(ink(initialInk, await cellRect(address), blue), 0, address);
      await shot('checklist-xlsx-text-overflow');
      const start = await evaluate(ui(spill('B5')) + '.getBoundingClientRect().left');
      const frozen = await cellRect('B5');
      await evaluate(ui('.worksheet-scroll') + '.scrollLeft = 90');
      await until(() => evaluate(`Math.abs(${ui(spill('B5'))}.getBoundingClientRect().left - ${start - 90}) < 1
        && Math.abs(${ui(ref('B5'))}.getBoundingClientRect().left - ${frozen.left}) < 1`),
      'overflow follows the virtual pane under the frozen columns');
      assert.match(await evaluate(ui(spill('B5')) + '.parentElement.style.clipPath'), /90px/);
      await evaluate(ui('.worksheet-scroll') + '.scrollLeft = 0');
      passed('XLSX-R032');

      await gridValue('Typography', 'B10', 'Hot / Cold');
      const wrapped = await lineText('B5');
      assert.ok(wrapped.length >= 2);
      assert.equal(wrapped.map(line => line.trim()).join(' '), 'Harbor clearance pending');
      assert.deepEqual(await lineText('C5'), ['Harbor', 'clearance']);
      assert.deepEqual(await lineText('D6'), ['Harbor', 'clearance']);
      assert.deepEqual(await lineText('B12'), ['Cold bay', 'HOT lane']);
      passed('XLSX-R033');
      assert.deepEqual(await lineText('D5'), ['Harbor clearance pending']);
      const scale = address => evaluate(`new DOMMatrixReadOnly(getComputedStyle(${ui(ref(address) + ' .worksheet-cell-text')}).transform).a`);
      assert.ok(await scale('D5') < 0.8);
      assert.equal(await scale('B6'), 1);
      assert.equal(await scale('D6'), 1);
      const shrinkBounds = await evaluate(ui(ref('D5') + ' .worksheet-cell-text') + '.getBoundingClientRect().toJSON()');
      assert.ok(shrinkBounds.right < (await cellRect('D5')).right);
      passed('XLSX-R034');
      const angle = address => evaluate(`(() => { const matrix = new DOMMatrixReadOnly(getComputedStyle(${ui(ref(address) + ' .worksheet-cell-text')}).transform);
        return Math.round(Math.atan2(matrix.b, matrix.a) * 180 / Math.PI); })()`);
      assert.deepEqual(await Promise.all(['B8', 'C8', 'D8', 'E8'].map(angle)), [-45, 45, -90, 90]);
      assert.deepEqual(await lineText('F8'), ['縦', 'A', 'B']);
      passed('XLSX-R035');
      const ruby = address => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(ref(address) + ' ruby')}), node => {
        const hint = node.querySelector('rt'), base = node.querySelector('.worksheet-cell-base');
        return [Number(node.dataset.start), Number(node.dataset.end), hint.textContent, base.textContent,
          hint.getBoundingClientRect().bottom <= base.getBoundingClientRect().top + 1];
      })`);
      assert.deepEqual(await ruby('C10'), [[0,2,'けんぴん','検品',true],[3,5,'きろく','記録',true]]);
      assert.deepEqual(await ruby('D10'), []);
      assert.deepEqual(await ruby('E10'), [[0,2,'とうきょう','東京',true],[3,4,'びん','便',true]]);
      assert.deepEqual(await ruby('F10'), []);
      assert.deepEqual(await ruby('B11'), [[1,3,'とうきょう','東京',true]]);
      await pressEnter(field, 'E10');
      assert.equal(await evaluate(ui(formulaValue) + '.value'), '東京 便');
      const typographyInk = await pixelImage();
      assert.ok(ink(typographyInk, await cellRect('B10'), red) >= 5);
      assert.ok(ink(typographyInk, await cellRect('B10'), blue) >= 5);
      await shot('checklist-xlsx-typography');
      passed('XLSX-R036');

      await gridValue('Fit audit', 'B7', '$3,298.40');
      await hit('edit the native text layout workbook', 'button.document-mode[aria-label="编辑"]');
      await hit('display worksheet Home commands', '[role=tab][aria-label="开始"]');
      const heading = (axis, index) => `.worksheet-${axis}-heads > [data-index="${index}"]`;
      const column = index => heading('column', index);
      const row = index => heading('row', index);
      const dimension = (selector, side) => evaluate(ui(selector) + '?.getBoundingClientRect().' + side);
      await until(() => evaluate(`Boolean(${ui('.worksheet-formula-editing')} && ${ui(column(3) + '[data-axis]')}
        && ${ui(row(10) + '[data-axis]')})`), 'fit audit headers are ready in editing mode');
      const widthB = await dimension(column(2), 'width');
      const widthC = await dimension(column(3), 'width');
      const row9 = await dimension(row(9), 'height');
      const row8 = await dimension(row(8), 'height');
      assert.ok(row8 > 28 && row9 > 60, JSON.stringify({ row8, row9 }));
      const id = await activeDocument();
      const state = () => host.runtime.dispatch('document.status', { id });
      await pressEnter(field, 'B5:C7');
      await until(() => evaluate(`Boolean(${ui(ref('C7') + '[aria-selected="true"]')})`), 'the selected rectangle includes B and C');
      await hit('open the worksheet AutoFit controls', '.office-ribbon-body button[aria-label="自动调整"]');
      await hit('measure the selected columns', '[role=menuitem][aria-label="按内容调整列宽"]');
      await until(async () => await dimension(column(2), 'width') > widthB + 20 && await dimension(column(3), 'width') < widthC - 20,
        'AutoFit grows the long column and shrinks the small column');
      assert.equal((await state()).cursor, 1);
      await pressEnter(field, 'F8:F10');
      await until(() => evaluate(`Boolean(${ui(ref('F10') + '[aria-selected="true"]')})`), 'the selected rectangle includes rows 8 through 10');
      await evaluate(`${ui(row(8))}.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true }))`);
      await hit('measure the selected rows from their header', '[role=menuitem][aria-label="按内容调整行高"]');
      await until(async () => await dimension(row(9), 'height') < row9 - 25, 'AutoFit shrinks excess row height');
      assert.equal((await state()).cursor, 2);
      assert.deepEqual(await lineText('F10'), ['North', 'East', 'South']);
      await hit('undo worksheet AutoFit row heights', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await until(async () => Math.abs(await dimension(row(9), 'height') - row9) < 1, 'undo restores the fixed row height');
      await hit('redo worksheet AutoFit row heights', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
      await until(async () => await dimension(row(9), 'height') < row9 - 25, 'redo restores the measured row height');
      await saveDocument();
      const saved = readFileSync(join(project, name));
      const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree,
        'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
      const reopen = createXlsxDocumentSession(name, saved);
      const fit = [...reopen.ast().worksheets.values()][2];
      assert.ok(fit.columnRanges.find(record => record.min === 2).width > 10);
      assert.ok(fit.columnRanges.find(record => record.min === 3).width < 22);
      assert.ok(fit.rows.find(record => record.index === 9).height < 30);
      assert.equal(fit.cells.find(record => record.reference === 'B7').content.value, 3298.4);
      await hit('switch the fitted sheet to read-only', 'button.document-mode[aria-label="只读"]');
      await hit('open the fitted sheet print preview', '.document-reading-controls button[aria-label="打印预览"]');
      await until(() => evaluate(`Boolean(${ui('.sheet-paper-grid td[title="F10"] .worksheet-cell-line:nth-child(3)')})`),
        'print preview uses the saved row and column geometry');
      const visibleOnPaper = await evaluate(`(() => {
        const cell = address => document.querySelector('.sheet-paper-grid td[title="' + address + '"] .worksheet-cell-content');
        const text = (address, selector) => cell(address).querySelector(selector).getBoundingClientRect();
        const wide = cell('B6').getBoundingClientRect();
        const tall = cell('F10').getBoundingClientRect();
        return [
          text('B6', '.worksheet-cell-base').right - wide.right,
          text('F10', '.worksheet-cell-line:last-child').bottom - tall.bottom,
          new DOMMatrixReadOnly(getComputedStyle(cell('B6').firstElementChild).transform).a,
        ];
      })()`);
      assert.ok(visibleOnPaper[0] <= 1 && visibleOnPaper[1] <= 1 && visibleOnPaper[2] < 1, JSON.stringify(visibleOnPaper));
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'xlsx-27-desktop-saved.xlsx'), saved);
      await shot('checklist-xlsx-auto-fit-print');
      passed('XLSX-E125', 'XLSX-E126');
      await toggleMax(false);
      await resize(1280, 900);
    }
    // XLSX-TEXT-LAYOUT-END

    // XLSX-PANE-DIRECTION-BEGIN
    {
      const canonical = 'xlsx-28-rtl-worksheet-and-split-view.xlsx';
      const control = 'comparison-28-rtl-worksheet-and-split-view.xlsx';
      const field = '.worksheet-formula > input:first-child';
      const bar = '.worksheet-formula > input:last-child';
      const grid = '.worksheet-grid';
      const scroll = '.worksheet-scroll';
      const td = address => `td[data-cell="${address}"]`;
      const visible = (pane, address) => pane + ' ' + td(address);
      const rect = selector => evaluate(ui(selector) + '?.getBoundingClientRect().toJSON()');
      const go = async (reference, active) => {
        await pressEnter(field, reference);
        await until(() => evaluate(`Boolean(${ui(td(active) + '.worksheet-active-cell')})`), 'grid selects ' + reference);
      };
      const setScroll = (selector, axis, value) => evaluate(ui(selector) + '.' + axis + ' = ' + value);
      const pressArrow = key => evaluate(`${ui(scroll)}.dispatchEvent(new KeyboardEvent('keydown', { key: ${JSON.stringify(key)}, bubbles: true }))`);
      await resize(1536, 960);
      await openOffice(canonical, grid);
      await gridValue('East Locks', 'A5', 'ORDER-A');
      await gridValue('East Locks', 'E5', 'ORDER-E');
      assert.equal(await evaluate(ui(grid) + '.dir'), 'rtl');
      assert.ok((await rect(td('A5'))).left > (await rect(td('B5'))).left);
      assert.ok((await rect('.worksheet-row-heads')).left >= (await rect(td('A5'))).right - 1);
      for (const [column, address] of [[1,'A5'],[2,'B5'],[3,'C5'],[4,'D5']]) {
        const header = await rect(`.worksheet-column-heads > [data-index="${column}"]`);
        assert.ok(Math.abs(header.right - (await rect(td(address))).right) < 2);
      }
      const frozenA = await rect(td('A2'));
      const movingE = await rect(td('E5'));
      await setScroll(scroll, 'scrollLeft', -85);
      await until(() => evaluate(`Math.abs(${ui(td('A2'))}.getBoundingClientRect().right - ${frozenA.right}) < 2
        && Math.abs(${ui(td('E5'))}.getBoundingClientRect().right - ${movingE.right + 85}) < 2`), 'RTL pins A/B to the right while the moving body travels right');
      await setScroll(scroll, 'scrollTop', 45);
      await until(() => evaluate(`Math.abs(${ui(td('A2'))}.getBoundingClientRect().top - ${frozenA.top}) < 2`), 'RTL keeps the native frozen rows at the top');
      assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(td('B3'))}).length`), 1);
      assert.equal(await evaluate(ui(td('B3')) + '.textContent'), 'GATE REVIEW B3');
      await setScroll(scroll, 'scrollLeft', 0);
      await setScroll(scroll, 'scrollTop', 0);
      await go('E9', 'E9');
      assert.equal(await evaluate(ui(bar) + '.value'), '=B8+C8*2');
      await pressArrow('ArrowLeft');
      assert.equal(await evaluate(ui(field) + '.value'), 'F9');
      await pressArrow('ArrowRight');
      assert.equal(await evaluate(ui(field) + '.value'), 'E9');
      await go('EastConnector', 'E9');
      assert.equal(await evaluate(ui(field) + '.value'), 'C7:E9');
      await hit('edit the RTL workbook for formula pointing', 'button.document-mode[aria-label="编辑"]');
      await until(() => evaluate(`Boolean(${ui('.worksheet-formula-editing')} && ${ui(td('C8'))})`), 'editable RTL grid is loaded');
      await go('E9', 'E9');
      await evaluate(`${ui(bar)}.focus(); ${ui(bar)}.value = '='; ${ui(bar)}.setSelectionRange(1,1)`);
      await mouseClick(td('C8'));
      assert.equal(await evaluate(ui(bar) + '.value'), '=C8');
      await evaluate(`${ui(bar)}.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true}))`);
      assert.equal(await evaluate(ui(bar) + '.value'), '=B8+C8*2');
      await hit('return the RTL workbook to read mode', 'button.document-mode[aria-label="只读"]');
      await until(() => evaluate(`Boolean(${ui('.worksheet-formula:not(.worksheet-formula-editing)')} && ${ui(td('H6'))}
        && ${ui(td('B6'))})`), 'the read-only RTL grid has repainted both sides');
      await gridValue('East Locks', 'A6', 'ميناء ٤٢ / Dock A6');
      await gridValue('East Locks', 'H6', 'PIN-LEFT-H6');
      const block = address => td(address) + ' .worksheet-cell-text';
      assert.equal(await evaluate(`getComputedStyle(${ui(block('A6'))}).direction`), 'rtl');
      assert.equal(await evaluate(`getComputedStyle(${ui(block('E6'))}).direction`), 'rtl');
      assert.ok((await rect(td('B6'))).right - (await rect(block('B6'))).right < 6);
      assert.ok((await rect(block('H6'))).left - (await rect(td('H6'))).left < 6);
      await shot('checklist-xlsx-rtl-grid');
      await resize(1050, 850);
      await go('K32', 'K32');
      await gridValue('East Locks', 'K32', 'NAV TARGET K32');
      const target = await rect(td('K32'));
      const frame = await rect(scroll);
      assert.ok(target.left >= frame.left - 1 && target.right <= frame.right - 40);
      await gridValue('West Locks', 'E10', '37');
      assert.equal(await evaluate(ui(grid) + '.dir'), 'ltr');
      assert.ok((await rect(td('A5'))).left < (await rect(td('B5'))).left);
      assert.ok((await rect('.worksheet-row-heads')).right <= (await rect(td('A5'))).left + 1);
      await go('E10', 'E10');
      assert.equal(await evaluate(ui(bar) + '.value'), "='East Locks'!E9+1");
      await gridValue('East Locks', 'K32', 'NAV TARGET K32');
      assert.equal(await evaluate(ui(field) + '.value'), 'K32');
      await resize(1536, 960);
      await hit('show paper for the RTL worksheet', '.document-reading-controls button[aria-label="打印预览"]');
      await until(() => evaluate(`Boolean(${ui('.sheet-paper-grid td[title="A5"]')})`), 'RTL print surface');
      const order = () => evaluate(`Array.from(document.querySelectorAll('.sheet-paper-grid thead th'))
        .sort((a,b) => a.getBoundingClientRect().left-b.getBoundingClientRect().left).map(cell=>cell.textContent)`);
      assert.deepEqual(await order(), ['H','G','F','E','D','C','B','A','']);
      assert.ok((await rect('.sheet-paper-grid td[title="A5"]')).left > (await rect('.sheet-paper-grid td[title="H5"]')).left);
      assert.ok((await rect('.sheet-paper-grid tr:nth-child(5) th')).left > (await rect('.sheet-paper-grid td[title="A5"]')).left);
      assert.equal(await evaluate(ui('.sheet-paper-grid td[title="B3"]') + '.textContent'), 'GATE REVIEW B3');
      await shot('checklist-xlsx-rtl-paper');
      await hit('show grid after checking paper direction', '.document-reading-controls button[aria-label="工作表网格"]');
      passed('XLSX-R011');

      const roles = ['topLeft','topRight','bottomLeft','bottomRight'];
      const pane = role => `.worksheet-pane[data-pane="${role}"]`;
      const scroller = role => pane(role) + ' ' + scroll;
      const offsets = () => evaluate(`[${roles.map(role => ui(scroller(role))).join(',')}].map(node=>[node.scrollLeft,node.scrollTop])`);
      const leading = () => evaluate(`[${roles.map(role => ui(pane(role))).join(',')}].map((node,index) => {
        const box = node.getBoundingClientRect();
        const column = index % 2 === 0 ? 44 : 2;
        const row = index < 2 ? 24 : 2;
        return document.elementFromPoint(box.left+column, box.top+row)?.closest('td[data-cell]')?.dataset.cell;
      })`);
      const readySplit = async (expected, active, size) => {
        await gridValue('Split Log', expected[3]);
        await until(async () => JSON.stringify(await leading()) === JSON.stringify(expected), 'split leading cells ' + expected.join(' / '));
        assert.equal(await evaluate(ui(pane(active) + '[data-active-pane]') + '?.dataset.pane'), active);
        const box = await rect(pane('topLeft'));
        assert.ok(Math.abs(box.width - size[0]) < 2 && Math.abs(box.height - size[1]) < 2, JSON.stringify(box));
      };
      await readySplit(['C7','H7','C27','H27'], 'bottomRight', [252,206]);
      assert.equal(await evaluate(ui(field) + '.value'), 'J31');
      assert.equal(await evaluate(ui(visible(pane('bottomRight'), 'J31') + '.worksheet-active-cell') + '.textContent'), 'S-J31');
      const baseline = await offsets();
      const point = await rect(scroller('bottomRight'));
      await call('Input.dispatchMouseEvent', {
        type:'mouseWheel', x:point.left+100, y:point.top+70, deltaX:0, deltaY:120,
      });
      await until(async () => {
        const now = await offsets();
        return now[2][1] > baseline[2][1] && now[2][1] === now[3][1] && now[0][1] === baseline[0][1] && now[1][1] === baseline[1][1];
      }, 'lower split scrolls vertically independently of the upper band');
      const upper = await rect(scroller('topLeft'));
      await call('Input.dispatchMouseEvent', {
        type:'mouseWheel', x:upper.left+100, y:upper.top+70, deltaX:125, deltaY:80,
      });
      await until(async () => {
        const now = await offsets();
        return now[0][0] > baseline[0][0] && now[0][0] === now[2][0]
          && now[0][1] > baseline[0][1] && now[0][1] === now[1][1]
          && now[1][0] === baseline[1][0] && now[3][0] === baseline[3][0]
          && now[3][1] > baseline[3][1] && now[3][1] === now[2][1];
      }, 'upper/left split scrolls without changing the opposite axes');
      const moved = await offsets();
      await gridValue('West Locks', 'A5', 'ORDER-A');
      await gridValue('Split Log', 'J31', 'S-J31');
      assert.deepEqual(await offsets(), moved);
      await shot('checklist-xlsx-split-positions');
      await toggleMax(false);
      await openOffice(control, grid);
      await gridValue('East Locks', 'A5', 'ORDER-A');
      assert.ok((await rect(td('A5'))).left < (await rect(td('B5'))).left);
      await readySplit(['E12','J12','E31','J31'], 'topRight', [200,246]);
      await shot('checklist-xlsx-split-differential');
      passed('XLSX-R007');
      await toggleMax(false);
      await resize(1280, 900);
    }
    // XLSX-PANE-DIRECTION-END

    // XLSX-NATIVE-FILTER-BEGIN
    {
      const original = 'xlsx-29-pressure-register-filters.xlsx';
      const compared = 'comparison-29-pressure-register-filters.xlsx';
      const editing = 'unfiltered-29-pressure-register-filters.xlsx';
      const grid = '.worksheet-grid';
      const bar = '.worksheet-formula > input:last-child';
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
      const bar = '.worksheet-formula > input:last-child';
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
      const formulaBar = '.worksheet-formula > input:last-child';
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
      await valueOf(field('源范围'),'B5:B10');
      await valueOf(field('目标首格'),'D5');
      await message('待分列行数 6');
      assert.match(await tableText(),/Dock, east/u);
      assert.match(await tableText(),/Gate "A"/u);
      assert.match(await tableText(),/line one\nline two/u);
      const revision=(await status()).revision;
      await valueOf(field('目标首格'),'D6');
      await message('I11');
      assert.equal(await evaluate(ui(popup+' button[type=submit]')+'.disabled'),true);
      await valueOf(field('源范围'),'B12');
      await message('Unclosed quote');
      assert.equal((await status()).revision,revision);
      await valueOf(field('源范围'),'B5:B10');
      await valueOf(field('目标首格'),'D5');
      await message('待分列行数 6');
      await valueOf(type(2),'number');
      await until(()=>evaluate(ui(inputAt('F5'))+'?.dataset.dataSplitKind === "number"'),'preview typed number');
      await valueOf(type(3),'date');
      await until(()=>evaluate(ui(inputAt('G5'))+'?.dataset.dataSplitKind === "date"'),'preview typed date');
      await valueOf(type(5),'logical');
      await until(()=>evaluate(ui(inputAt('I6'))+'?.dataset.dataSplitKind === "boolean"'),'preview typed boolean');
      await shot('xlsx-32-split-preview');
      await click(popup+' button[type=submit]');
      await waitForForm();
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
      await valueOf(editor, updated);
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

    await openOffice('pptx-12-native-text-search.pptx', '[data-document-page="1"] [data-slide-text-object]');
    const slideFindText = '.document-reading-controls input[type=search]';
    const slideFindButton = 'button[aria-label="全稿查找"]';
    const groupResult = '[role=menuitem][aria-label="Grouped calibration note"]';
    const tableResult = '[role=menuitem][aria-label="Hidden appendix results"]';
    const slideSearchQuery = 'calibration Ω-17';
    await valueOf(slideFindText, slideSearchQuery);
    assert.equal(await evaluate(`document.querySelectorAll('.document-pages :is([data-document-page="16"],[data-document-page="18"]) [data-slide-text-object]').length`), 0);
    await click(slideFindButton);
    await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(groupResult)}).length === 2 && Boolean(${ui(tableResult)})`),
      'results include both occurrences on unloaded slide 16 and the unloaded hidden appendix');
    assert.equal(await evaluate(`document.querySelectorAll('.document-pages [data-document-page="16"] [data-slide-text-object]').length`), 0);
    passed('PPTX-R016');
    const focusedSlideMatch = () => evaluate(`(() => {
      const selection = getSelection();
      const node = document.activeElement;
      return { page: node.closest('[data-document-page]')?.dataset.documentPage, cell: node.dataset.slideCell,
        text: selection.toString(), start: selection.anchorNode?.textContent, end: selection.focusNode?.textContent };
    })()`);
    await hit('click the first match across two differently formatted runs', groupResult);
    const located = await focusedSlideMatch();
    assert.deepEqual(located, { page: '16', text: 'Calibration Ω-17', start: 'Cali', end: 'bration Ω-17' });
    await click(slideFindButton);
    await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(groupResult)}).length === 2`), 'show the presentation results again');
    await evaluate(`document.querySelectorAll(${JSON.stringify(groupResult)})[1].click()`);
    assert.deepEqual(await focusedSlideMatch(), { page: '16', text: 'Calibration Ω-17', start: ' / Calibration Ω-17', end: ' / Calibration Ω-17' });
    await click(slideFindButton);
    await hit('click the hidden slide table result', tableResult);
    const locatedCell = await focusedSlideMatch();
    assert.equal(locatedCell.page, '18');
    assert.match(locatedCell.cell, /:cell:1:1$/u);
    assert.equal(locatedCell.text, 'CALIBRATION Ω-17');
    assert.ok(await evaluate('document.activeElement.closest(".slide-surface").hasAttribute("data-hidden-slide")'));
    passed('PPTX-R017', 'PPTX-R020');
    await shot('checklist-pptx-native-search');
    await click('button.document-mode[aria-label="编辑"]');
    await hit('show editing find controls', '[role=tab][aria-label="开始"]');
    await hit('search from the selected slide in edit mode', 'button[aria-label="查找"]');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      form.querySelector('input').value = ${JSON.stringify(slideSearchQuery)};
      form.requestSubmit();
    })()`);
    await until(() => evaluate(`Boolean(${ui(tableResult)}) && !${ui(groupResult)}`), 'current slide scope excludes other slides');
    await click(tableResult);
    assert.equal((await focusedSlideMatch()).page, '18');
    assert.ok(await evaluate('document.activeElement.getAttribute("aria-selected") === "true"'));
    passed('PPTX-E132');
    await readable('return from native slide search editing');
    await toggleMax(false);

    const replacementDeck = 'pptx-13-native-text-replacement.pptx';
    await openOffice(replacementDeck, '[data-document-page="1"] [data-slide-text-object]');
    const untouchedReplacements = unzipSync(readFileSync(join(project, replacementDeck)));
    await click('button.document-mode[aria-label="编辑"]');
    await hit('show slide text editing', '[role=tab][aria-label="开始"]');
    await hit('open the replace command', 'button[aria-label="替换文字"]');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      const [search, replacement] = form.querySelectorAll('input');
      search.value = 'calibration';
      replacement.value = 'Verification';
      form.requestSubmit();
    })()`);
    await waitForForm();
    const replaceDoc = await activeDocument();
    const replacedContent = async () => (await host.runtime.dispatch('document.preview', { id: replaceDoc })).content.presentation.slides;
    await until(async () => (await replacedContent())[2].elements.find(shape => shape.type === 'table').rows[1].cells[1].text === 'Verification accepted',
      'the edit covers both slides and table content');
    const editedSlides = await replacedContent();
    assert.equal(editedSlides[1].elements.find(shape => shape.type === 'group').children[0].text, 'Verification worksheet');
    assert.equal(editedSlides[0].elements.find(shape => shape.name === 'Reference label with text lock').text, 'Calibration controlled label');
    await saveDocument();
    const replacedPackage = unzipSync(readFileSync(join(project, replacementDeck)));
    const slide1Part = 'ppt/slides/slide1.xml';
    const slide1Rels = 'ppt/slides/_rels/slide1.xml.rels';
    const properties = bytes => Buffer.from(bytes).toString().match(/<a:rPr\b[^>]*(?:\/>|>[\s\S]*?<\/a:rPr>)/gu);
    assert.deepEqual(properties(replacedPackage[slide1Part]), properties(untouchedReplacements[slide1Part]));
    assert.equal(Buffer.from(replacedPackage[slide1Rels]).toString(), Buffer.from(untouchedReplacements[slide1Rels]).toString());
    passed('PPTX-E133', 'PPTX-E134');
    await shot('checklist-pptx-replace-text');
    await readable('open the new package revision in preview');
    await valueOf('.slide-picker', '3');
    await until(() => evaluate(ui('.slide-surface[data-document-page="3"] .office-slide-table') + '?.textContent.includes("Verification accepted")'),
      'the written table replacement renders');
    await toggleMax(false);

    await openOffice('pptx-07-tables-and-charts.pptx', '.slide-picker');
    await valueOf('.slide-picker', '2');
    await click('button.document-mode[aria-label="编辑"]');
    const shape = '.slide-surface[data-document-page="2"] [data-slide-shape]:has(.office-chart)';
    await hit('editable native chart object', shape);
    await hit('contextual chart tab', '[role=tab][aria-label="图表工具"]');
    await hit('edit the embedded chart source', 'button[aria-label="编辑图表数据"]:not(:disabled)');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      const name = form.querySelector('input[aria-label="系列 1 名称"]');
      const numbers = form.querySelector('textarea[aria-label^="系列 1 数值"]');
      name.value = 'Desktop readings';
      numbers.value = '137\\n38\\n50';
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
      await hit('show the new slide layouts', 'button[aria-label="新建幻灯片"]');
      await hit('insert the layout chosen from the source package', '[role=menuitem][aria-label="Title Only"]');
      const rowSix = '.office-nav .office-nav-item[data-slide-number="6"]';
      await hit('select the inserted blank slide', rowSix + ':not([aria-label="Release the station"])');
      const layout = 'select[aria-label="版式"]';
      await until(() => evaluate(`${ui(layout)}?.selectedOptions[0]?.label === 'Title Only' && ${ui(rowSix)}?.getAttribute('aria-current') === 'page'`), 'new slide actually uses the chosen layout');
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
      await hit('open the new slide menu', 'button[aria-label="新建幻灯片"]');
      await hit('choose slides from another native deck', '[role=menuitem][aria-label="从文稿插入幻灯片"]');
      const themeControl = '.form-popover select[aria-label="主题"]';
      await until(() => evaluate(`Boolean(${ui(themeControl)})`), 'slide import options are visible');
      await evaluate(`(() => {
        const choice = ${ui(themeControl)};
        choice.value = ${JSON.stringify(theme)};
        choice.form.querySelector('input').value = '1,2';
        choice.form.requestSubmit();
      })()`);
      await waitForFolder(project);
      const source = pickerRow(join(project, 'pptx-16-cross-file-slide-import.pptx'));
      await until(() => evaluate(`Boolean(${source})`), 'file picker lists the actual source presentation');
      await evaluate(`${source}.click(); ${pickerButton('确认')}.click()`);
      await until(() => evaluate(`!${pathPicker}`), 'import file dialog closes successfully');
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
      await valueOf('select[aria-label="版式"]', choice.partPath);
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
        return item && await visible(node(2, item.id) + ' svg.office-slide-connector line') && item;
      }, 'the native connector renders with its endpoint direction');
      assert.deepEqual([line.flipHorizontal, line.flipVertical], [true, false]);
      assert.ok(Math.abs(line.bounds.width / size.width - .27) < .003);
      await saveDocument();
      passed('PPTX-E174');
      await shot('checklist-pptx-native-drawing-insertions');
      await toggleMax(false);
    }
    // PPTX-PAINTERS-END
    // PPTX-TEXT-RANGES-BEGIN
    {
      const name = 'pptx-21-text-ranges-symbols-and-fields.pptx';
      const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
      const node = id => paper + ' [data-slide-shape="' + id + '"]';
      const control = label => 'button[aria-label="' + label + '"]:not(:disabled)';
      const tab = label => hit(label, '[role=tab][aria-label="' + label + '"]');
      const action = label => hit(label, control(label));
      const visible = selector => evaluate(`Boolean(${ui(selector)})`);
      await until(() => visible('.file-row[aria-label="' + name + '"]'), 'PPTX text fixture in explorer');
      await openOffice(name, paper);
      await action('编辑');
      const documentId = await activeDocument();
      const deck = async () => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' })).content.presentation;
      const source = async title => (await deck()).slides[0].elements.find(item => item.name === title);
      const note = await source('Working note');
      const stamp = await source('Evidence stamp');
      await until(() => visible(node(note.id)), 'the native mixed-script working note loads');
      await tab('开始');
      const runEditor = node(note.id) + ' textarea.document-inline-input';
      const at = await mousePoint(node(note.id));
      for (const clickCount of [1, 2]) {
        await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount });
        await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount });
      }
      await until(() => visible(runEditor), 'the inline text is available for real pointer selection');
      const points = await evaluate(`(() => {
        const input = ${ui(runEditor)};
        const style = getComputedStyle(input);
        const box = input.getBoundingClientRect();
        const context = document.createElement('canvas').getContext('2d');
        context.font = style.font;
        const left = box.left + parseFloat(style.borderLeftWidth) + parseFloat(style.paddingLeft);
        const y = box.top + parseFloat(style.borderTopWidth) + parseFloat(style.paddingTop) + parseFloat(style.fontSize) / 2;
        return [6, 8].map(index => ({ x: left + context.measureText(input.value.slice(0, index)).width, y }));
      })()`);
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...points[0], button: 'left', buttons: 1, clickCount: 1 });
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...points[1], button: 'left', buttons: 1 });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...points[1], button: 'left', clickCount: 1 });
      await until(() => evaluate(`${ui(runEditor)}?.selectionStart === 6 && ${ui(runEditor)}?.selectionEnd === 8`),
        'a mouse drag selects only AF across the native run boundary');
      passed('PPTX-E131');
      await shot('checklist-pptx-inline-mouse-selection');
      const segment = node(note.id) + ' [data-slide-text-offset="6"]';
      const rendered = (query, expected) => evaluate(`Boolean(${ui(segment)}) &&
        (${query.replaceAll('$span', ui(segment))}) === ${JSON.stringify(expected)}`);
      const styled = async (id, field, expected, run, css, cssExpected) => {
        await run();
        await until(async () => {
          const view = await source('Working note');
          const rows = view.textBody.paragraphs[0].runs;
          const selected = rows.filter(item => item.text === 'A' || item.text === 'F');
          return selected.length === 2 && selected.every(item => item[field] === expected) &&
            rows.find(item => item.text === 'S')?.[field] !== expected && rows.find(item => item.text === 'E')?.[field] !== expected &&
            await rendered(css, cssExpected);
        }, 'the selected native characters render ' + field + ' while the neighboring letters keep their style');
        passed('PPTX-E' + id);
      };
      await styled(135, 'fontFamily', 'Georgia', () => valueOf('select[aria-label="字体"]', 'Georgia'),
        "$span.style.fontFamily.includes('Georgia')", true);
      await until(() => evaluate("CSS.highlights.get('office-slide-selection')?.size === 2"), 'selection follows the exact offsets after reload');
      await styled(136, 'fontSize', 32, () => valueOf('select[aria-label="字号"]', '32'),
        "parseFloat($span.style.fontSize) > 3.3", true);
      await styled(137, 'bold', true, () => action('加粗'), '$span.style.fontWeight', 'bold');
      await styled(138, 'italic', true, () => action('斜体'), '$span.style.fontStyle', 'italic');
      await styled(139, 'underline', 'single', () => action('下划线'), "$span.style.textDecorationLine.includes('underline')", true);
      await styled(140, 'strike', 'sngStrike', () => action('删除线'), "$span.style.textDecorationLine.includes('line-through')", true);
      await styled(141, 'baseline', 30, () => action('上标'), '$span.style.verticalAlign', '30%');
      await styled(142, 'baseline', -25, () => action('下标'), '$span.style.verticalAlign', '-25%');
      await styled(143, 'spacing', 2.25, async () => {
        await action('字距');
        await evaluate(`(() => { const input = ${ui('.form-popover input[aria-label="字距（pt）"]')};
          input.value = '2.25'; input.form.requestSubmit(); })()`);
        await waitForForm();
      }, "parseFloat($span.style.letterSpacing) > 0", true);
      await styled(144, 'highlight', '#FFE188', () => valueOf('input[aria-label="文字高亮"]', '#ffe188'),
        '$span.style.backgroundColor', 'rgb(255, 225, 136)');
      await styled(145, 'color', '#623D88', () => valueOf('input[aria-label="文字颜色"]', '#623d88'),
        '$span.style.color', 'rgb(98, 61, 136)');
      assert.equal((await source('Working note')).text, note.text);

      await mouseClick(node(stamp.id));
      await tab('插入');
      await action('符号');
      await evaluate(`${ui('.form-popover input[aria-label="符号字符"]')}.form.requestSubmit()`);
      await waitForForm();
      await until(async () => (await source('Evidence stamp')).text.endsWith('Ω')
        && await evaluate(`${ui(node(stamp.id))}.textContent.endsWith('Ω')`), 'the Insert Symbol character is saved and rendered');
      passed('PPTX-E127');
      await action('日期字段');
      const field = node(stamp.id) + ' [data-slide-field="datetime1"]';
      await until(async () => await visible(field) && (await source('Evidence stamp')).textBody.paragraphs[0].runs.some(run =>
        run.fieldType === 'datetime1' && run.fieldId && /\d/u.test(run.text)), 'a native date field appears in the selected shape');
      await saveDocument();
      const saved = unzipSync(readFileSync(join(project, name)));
      assert.match(Buffer.from(saved['ppt/slides/slide1.xml']).toString(), /<a:fld\b[^>]*\btype="datetime1"/u);
      passed('PPTX-E128');
      await shot('checklist-pptx-rich-text-and-date-fields');
      await toggleMax(false);
    }
    // PPTX-TEXT-RANGES-END
    // PPTX-PARAGRAPHS-BEGIN
    {
      const name = 'pptx-22-paragraph-properties-and-lists.pptx';
      const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
      const node = id => paper + ' [data-slide-text-object="slide:' + id + '"]';
      const control = label => 'button[aria-label="' + label + '"]:not(:disabled)';
      const action = label => hit(label, control(label));
      await until(() => evaluate('Boolean(' + ui('.file-row[aria-label="' + name + '"]') + ')'), 'PPTX paragraph fixture in the explorer');
      await openOffice(name, paper);
      const documentId = await activeDocument();
      const model = async title => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' }))
        .content.presentation.slides[0].elements.find(item => item.name === title);
      const note = await model('Flow note');
      const steps = await model('Decision steps');
      const layout = node(note.id) + ' .slide-text-box';
      const paragraphs = id => node(id) + ' .slide-text-paragraph';
      const line = (id, index = 0) => paragraphs(id) + '[data-slide-paragraph="' + index + '"]';
      const markers = () => evaluate(`Array.from(${ui(node(steps.id))}?.querySelectorAll('.slide-paragraph-marker') || [], marker => marker.textContent)`);
      await until(async () => (await markers()).join(' ') === '3. 4. 7.', 'reader paints the authored numbering, continuation and restart');
      await action('编辑');
      await hit('powerpoint home ribbon', '[role=tab][aria-label="开始"]');
      const submit = async (name, values) => {
        await action(name);
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          for (const [label, value] of Object.entries(${JSON.stringify(values)})) {
            const control = [...form.elements].find(item => item.getAttribute('aria-label') === label);
            if (!control) throw new Error('Missing form field: ' + label);
            control.value = value;
          }
          form.requestSubmit();
        })()`);
        await waitForForm();
      };
      const selectText = async (id, start, end = start) => {
        await mouseClick(node(id));
        await evaluate(`(() => {
          const node = ${ui(node(id))}; node.focus({ preventScroll: true });
          node.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
          const input = node.querySelector('textarea');
          if (!input) throw new Error('No inline slide text editor');
          input.setSelectionRange(${start}, ${end});
          input.dispatchEvent(new Event('select', { bubbles: true }));
          input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
        })()`);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      await mouseClick(node(note.id));
      await submit('文本框边距', { '上边距（pt）': '18', '右边距（pt）': '21', '下边距（pt）': '11', '左边距（pt）': '23' });
      await until(async () => (await model('Flow note')).textBody.properties.leftInset === 23 && await evaluate(`(() => {
        const box = ${ui(layout)};
        const style = getComputedStyle(box);
        return parseFloat(style.paddingLeft) > parseFloat(style.paddingRight) &&
          parseFloat(style.paddingTop) > parseFloat(style.paddingBottom);
      })()`), 'asymmetric native insets affect the actual text layout');
      passed('PPTX-E157');
      const offsetTop = () => evaluate(`${ui(line(note.id))}.getBoundingClientRect().top - ${ui(layout)}.getBoundingClientRect().top`);
      const top = await offsetTop();
      await valueOf('select[aria-label="文字垂直对齐"]', 'bottom');
      await until(async () => (await model('Flow note')).textBody.properties.anchor === 'bottom' && (await offsetTop()) > top + 15,
        'vertical anchor moves the first paragraph down within the box');
      passed('PPTX-E158');
      await selectText(note.id, 8);
      await action('右对齐');
      await until(async () => (await model('Flow note')).textBody.paragraphs.map(item => item.alignment).join(' ') === 'right left' &&
        await evaluate(`getComputedStyle(${ui(line(note.id))}).textAlign === 'right'`), 'the active paragraph aligns right and its neighbor stays left');
      passed('PPTX-E159');
      await submit('段落缩进', { '左缩进（pt）': '34', '首行缩进（pt）': '-14' });
      await until(async () => (await model('Flow note')).textBody.paragraphs[0].indent === -14 && await evaluate(`(() => {
        const left = getComputedStyle(${ui(line(note.id))});
        return parseFloat(left.marginInlineStart) > 10 && parseFloat(left.textIndent) < -4;
      })()`), 'a hanging indent displays visibly in the selected paragraph');
      passed('PPTX-E160');
      await submit('行距', { '单位': 'points', '行距数值': '26.75' });
      await until(async () => (await model('Flow note')).textBody.paragraphs[0].lineSpacing?.value === 26.75 && await evaluate(`(() => {
        const height = getComputedStyle(${ui(line(note.id))}).lineHeight;
        return height.endsWith('px') && parseFloat(height) > 15;
      })()`), 'exact point spacing is applied to the selected paragraph lines');
      passed('PPTX-E162');
      await selectText(note.id, 5, note.text.indexOf('\nKeep the evening'));
      await action('清除文字格式');
      await until(async () => {
        const [prefix, range, , lineBreak, stamp] = (await model('Flow note')).textBody.paragraphs[0].runs;
        const selected = line(note.id) + ' [data-slide-text-offset="5"]';
        return prefix?.bold && range?.text === 'quay labels' && range.bold === undefined && range.hyperlink?.target === 'https://example.com/routes/18'
          && lineBreak.break && stamp.fieldType === 'datetime1' && await evaluate(`Boolean(${ui(selected)}) &&
          getComputedStyle(${ui(selected)}).fontWeight === '400' && getComputedStyle(${ui(selected)}).fontFamily.includes('Arial')`);
      }, 'cleared text returns to inherited styles while the link and the date field stay native');
      passed('PPTX-E167');
      await selectText(steps.id, 0, 'Verify manifest\nCheck trailer seal'.length);
      await submit('编号', { '编号样式': 'romanUcPeriod', '起始编号（留空续编）': '5' });
      await until(async () => (await markers()).join(' ') === 'V. VI. 7.', 'edited numbering continues across two selected paragraphs with an untouched restart below');
      passed('PPTX-E165');
      await selectText(steps.id, 36);
      await submit('项目符号', { '符号字符': '◆' });
      await until(async () => (await markers()).join(' ') === 'V. VI. ◆' &&
        (await model('Decision steps')).textBody.paragraphs[2].bullet.character === '◆' && await evaluate(`
        [...${ui(node(steps.id))}.querySelectorAll('.slide-text-paragraph')].every(paragraph => {
          const marker = paragraph.querySelector('.slide-paragraph-marker');
          const text = paragraph.querySelector('[data-slide-text-offset]');
          return text.getBoundingClientRect().left - marker.getBoundingClientRect().right >= 4;
        })`), 'the selected paragraph paints the authored character bullet and each marker leaves room for the text');
      passed('PPTX-E166');
      await saveDocument();
      const saved = readFileSync(join(project, name));
      const xml = Buffer.from(unzipSync(saved)['ppt/slides/slide1.xml']).toString();
      assert.match(xml, /<a:buAutoNum\b[^>]*type="romanUcPeriod" startAt="5"/u);
      assert.match(xml, /<a:buChar\b[^>]*char="◆"/u);
      assert.match(xml, /<a:fld\b[^>]*type="datetime1"/u);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-pptx-22-desktop-saved.pptx'), saved);
      await shot('checklist-pptx-paragraph-edit');
      await readable('read-only slide after native paragraph edits');
      await until(async () => (await markers()).join(' ') === 'V. VI. ◆', 'the continuous reader reflects the saved native list');
      await hit('switch to the single-page slide reader', '.document-reading-controls button[aria-label="单页查看"]');
      await until(async () => (await markers()).join(' ') === 'V. VI. ◆', 'the single-page reader reflects the saved native list');
      await shot('checklist-pptx-paragraph-properties-and-lists');
      await toggleMax(false);
    }
    // PPTX-PARAGRAPHS-END
    // PPTX-PICTURES-BEGIN
    {
      const name = 'pptx-23-picture-editing-and-shared-assets.pptx';
      const pictureFile = 'replacement-pressure-diagram.png';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const node = (page, id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
      const image = (page, id) => node(page, id) + ' .slide-picture-frame > img';
      const action = label => hit(label, 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
      const tab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
      await until(() => evaluate(`Boolean(${ui('.file-row[aria-label="' + name + '"]')})`), 'PPTX picture fixture with shared assets is listed');
      await openOffice(name, paper(1));
      const documentId = await activeDocument();
      const deck = async () => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' })).content.presentation;
      const picture = async (page, name) => (await deck()).slides[page - 1].elements.find(item => item.name === name);
      const installed = await picture(1, 'Gauge original');
      const spare = await picture(1, 'Gauge spare');
      const locked = await picture(1, 'Gauge locked');
      const original = readFileSync(join(project, name));
      const fullImage = (page, id, width) => evaluate(`Boolean(${ui(image(page, id))}?.naturalWidth === ${width})`);
      await until(() => fullImage(1, installed.id, 576), 'reader paints the authored original image');
      await action('编辑');
      const selectPage = page => hit('select slide ' + page, '.office-nav [data-slide-number="' + page + '"]');
      const chooseImage = async caption => {
        await action(caption);
        await waitForFolder(project);
        const row = pickerRow(join(project, pictureFile));
        await until(() => evaluate(`Boolean(${row})`), 'file selector lists the test1 image extracted from the sample');
        await evaluate(`${row}.click(); ${pickerButton('确认')}.click()`);
        await until(() => evaluate(`!${pathPicker}`), 'selected image loads into the presentation');
      };
      const submit = async (caption, values) => {
        await action(caption);
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          for (const [label, value] of Object.entries(${JSON.stringify(values)})) {
            const field = [...form.elements].find(field => field.getAttribute('aria-label') === label);
            if (!field) throw new Error('Missing picture form field: ' + label);
            field.value = value;
          }
          form.requestSubmit();
        })()`);
        await waitForForm();
      };
      await selectPage(2);
      await tab('插入');
      await chooseImage('图片');
      await until(async () => {
        const inserted = await picture(2, pictureFile);
        return inserted?.type === 'image' && Math.abs(inserted.bounds.width / inserted.bounds.height - 1.5) < .001
          && await fullImage(2, inserted.id, 540);
      }, 'insertion fits and embeds the original aspect ratio in the visible slide');
      passed('PPTX-E187');

      await selectPage(1);
      await mouseClick(node(1, installed.id));
      await tab('图片格式');
      await chooseImage('替换图片');
      await until(async () => {
        const ready = await picture(1, 'Gauge original');
        return ready.resourceId !== installed.resourceId && await fullImage(1, ready.id, 540) && await fullImage(1, spare.id, 576);
      }, 'shared resource replacement changes only the chosen image on the canvas');
      const replaced = await picture(1, 'Gauge original');
      for (const key of ['id', 'bounds', 'crop', 'rotation', 'flipHorizontal', 'title', 'description', 'clickAction']) {
        assert.deepEqual(replaced[key], installed[key], 'image replacement preserves ' + key);
      }
      passed('PPTX-E189');
      await submit('裁剪', { '左 (%)': '22', '上 (%)': '12.75', '右 (%)': '10', '下 (%)': '4' });
      await until(async () => (await picture(1, 'Gauge original')).crop.top === 12.75 && await evaluate(`(() => {
        const picture = ${ui(image(1, installed.id))};
        return Number.parseFloat(picture.style.width) > 146 && Number.parseFloat(picture.style.left) < -32
          && getComputedStyle(picture.parentElement).overflow === 'hidden';
      })()`), 'native crop percentages shift and clip the actual image inside its anchor');
      passed('PPTX-E190');

      await submit('图片边框', { '边框颜色': '#8a3260', '边框宽度（pt）': '5.25', '线型': 'dash' });
      const outline = node(1, installed.id) + ' .slide-picture-outline';
      await until(async () => (await picture(1, 'Gauge original')).line?.width === 5.25 && await evaluate(`(() => {
        const node = ${ui(outline)};
        const css = getComputedStyle(node);
        return css.borderTopStyle === 'dashed' && css.borderTopColor === 'rgb(138, 50, 96)' && parseFloat(css.borderTopWidth) > 3;
      })()`), 'the native picture border paints its color, geometric thickness and dashed style');
      passed('PPTX-E197');
      await submit('图片透明度', { '透明度 (%)': '37.5' });
      await until(async () => (await picture(1, 'Gauge original')).transparency === 37.5 && await evaluate(`
        getComputedStyle(${ui(image(1, installed.id))}).opacity === '0.625' && getComputedStyle(${ui(outline)}).opacity === '1'`),
      'native opacity changes the image while its border stays solid');
      passed('PPTX-E198');

      const at = await mousePoint(node(1, spare.id));
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1, modifiers: 8 });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount: 1, modifiers: 8 });
      await tab('图片格式');
      await submit('批量裁剪', { '左 (%)': '28', '上 (%)': '6', '右 (%)': '14', '下 (%)': '5' });
      await until(async () => {
        const [a, b, c] = await Promise.all(['Gauge original', 'Gauge spare', 'Gauge locked'].map(name => picture(1, name)));
        return a.crop.left === 28 && b.crop.left === 28 && c.crop.left === 0 && await evaluate(`
          Number.parseFloat(${ui(image(1, a.id))}.style.width) > 171 && Number.parseFloat(${ui(image(1, b.id))}.style.width) > 171
          && ${ui(image(1, locked.id))}.style.width === '100%'`);
      }, 'only the two selected image frames receive the batch crop');
      passed('PPTX-E191');
      await saveDocument();
      const saved = readFileSync(join(project, name));
      const zip = unzipSync(saved);
      const slideXml = Buffer.from(zip['ppt/slides/slide1.xml']).toString();
      assert.equal([...slideXml.matchAll(/<a:srcRect\b[^>]*l="28000"/gu)].length, 2);
      assert.match(slideXml, /<a:alphaModFix\b[^>]*amt="62500"/u);
      assert.match(slideXml, /<a:ln\b[^>]*w="66675"/u);
      assert.deepEqual(zip['ppt/media/image.png'], unzipSync(original)['ppt/media/image.png']);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-pptx-23-desktop-saved.pptx'), saved);
      await shot('checklist-pptx-picture-editing');
      await readable('read saved picture edits on the canvas');
      await until(async () => await fullImage(1, installed.id, 540) && await fullImage(1, spare.id, 576), 'reader preserves both distinct image resources');
      await toggleMax(false);
    }
    // PPTX-PICTURES-END
    // PPTX-PICTURE-APPEARANCE-BEGIN
    {
      const name = 'pptx-24-picture-colour-and-luminance.pptx';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const node = (page, id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
      const image = (page, id) => node(page, id) + ' .slide-picture-frame > img';
      const action = label => hit(label, 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
      const tab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
      await until(() => evaluate(`Boolean(${ui('.file-row[aria-label="' + name + '"]')})`), 'PPTX colour sample is listed');
      await openOffice(name, paper(1));
      const documentId = await activeDocument();
      const deck = async () => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' })).content.presentation;
      const picture = async (page, name) => (await deck()).slides[page - 1].elements.find(item => item.name === name);
      const working = await picture(1, 'Working plate');
      const reference = await picture(1, 'Local control');
      assert.equal(working.resourceId, reference.resourceId);
      const original = readFileSync(join(project, name));
      const pixels = (page, id, locations) => evaluate(`(() => {
        const bitmap = ${ui(image(page, id))};
        if (!bitmap?.complete || bitmap.naturalWidth !== 480) return [];
        const canvas = document.createElement('canvas');
        canvas.width = bitmap.naturalWidth; canvas.height = bitmap.naturalHeight;
        const context = canvas.getContext('2d');
        context.drawImage(bitmap, 0, 0);
        return ${JSON.stringify(locations)}.map(([x,y]) => Array.from(context.getImageData(x,y,1,1).data));
      })()`);
      const baseline = await until(async () => {
        const samples = await pixels(1, working.id, [[20, 20], [140, 20], [260, 20], [20, 180]]);
        return samples.length === 4 && samples;
      }, 'the source effect swatches are visible');
      assert.deepEqual(baseline[0], [255, 0, 255, 255]);
      assert.ok(baseline[1][3] > 120 && baseline[1][3] < 135);
      const submit = async (caption, values) => {
        await action(caption);
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          for (const [label, value] of Object.entries(${JSON.stringify(values)})) {
            const control = [...form.elements].find(item => item.getAttribute('aria-label') === label);
            if (!control) throw new Error('Missing image appearance control: ' + label);
            control.value = value;
          }
          form.requestSubmit();
        })()`);
        await waitForForm();
      };
      await action('编辑');
      const selectable = node(1, working.id) + '[data-slide-shape]';
      await until(() => evaluate(`Boolean(${ui(selectable)})`), 'the picture is selectable in edit mode');
      await mouseClick(selectable);
      await tab('图片格式');
      await submit('设置透明色', { '目标颜色': '#ff00ff', '匹配不透明度 (%)': '100' });
      await until(async () => {
        const sample = await pixels(1, working.id, [[20, 20], [140, 20], [260, 20]]);
        const peer = await pixels(1, reference.id, [[20, 20]]);
        return sample[0]?.[3] === 0 && sample[1]?.join() === baseline[1].join()
          && sample[2]?.join() === baseline[2].join() && peer[0]?.join() === baseline[0].join();
      }, 'the opaque key is transparent while the same RGB at a different alpha and the shared peer stay visible');
      await submit('设置透明色', { '目标颜色': '#ff00ff', '匹配不透明度 (%)': String(baseline[1][3] * 100 / 255) });
      await until(async () => {
        const sample = await pixels(1, working.id, [[20, 20], [140, 20]]);
        return sample[0]?.[3] === 255 && sample[1]?.[3] === 0;
      }, 'an explicit translucent key matches only that alpha and replaces the previous key');
      await submit('设置透明色', { '目标颜色': '#ff00ff', '匹配不透明度 (%)': '100' });
      passed('PPTX-E192');
      await submit('图片亮度', { '亮度 (%)': '20' });
      const neutral = [[20, 180], [140, 180], [260, 180], [380, 180]];
      const measured = async () => (await pixels(1, working.id, neutral)).map(value => value[0]);
      await until(async () => (await measured()).join() === '83,147,211,255', 'brightness visibly shifts the original grayscale pixels');
      passed('PPTX-E193');
      await submit('图片对比度', { '对比度 (%)': '30' });
      await until(async () => (await measured()).join() === '53,144,235,255', 'combined contrast and brightness regenerate the visible pixels in the Office order');
      const rendered = await picture(1, 'Working plate');
      assert.deepEqual(rendered.pictureEffects.find(effect => effect.kind === 'lum'), { kind: 'lum', brightness: 20, contrast: 30 });
      passed('PPTX-E194');
      await saveDocument();
      const saved = readFileSync(join(project, name));
      const zip = unzipSync(saved);
      const xml = Buffer.from(zip['ppt/slides/slide1.xml']).toString();
      assert.match(xml, /<a:clrChange\b[^>]*useA="1"/u);
      assert.match(xml, /<a:lum\b[^>]*bright="20000" contrast="30000"/u);
      assert.deepEqual(zip['ppt/media/image.png'], unzipSync(original)['ppt/media/image.png']);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-pptx-24-desktop-saved.pptx'), saved);
      await shot('checklist-pptx-picture-colour');
      await readable('read the saved picture appearance');
      await until(async () => (await measured()).join() === '53,144,235,255', 'the reader uses the same saved adjusted pixels');
      await valueOf('.slide-picker', '2');
      const imported = await picture(2, 'Imported luminance plate');
      await until(async () => {
        const sample = await pixels(2, imported.id, [[20, 20], [140, 20]]);
        const crop = await evaluate(`parseFloat(${ui(image(2, imported.id))}?.style.left) > 8`);
        return crop && sample[0]?.[3] === 153 && Math.abs(sample[1]?.[3] - 77) <= 1
          && [85, 207, 194].every((channel, index) => Math.abs(sample[0][index] - channel) <= 1);
      }, 'an independently authored image shows signed source crop and both native opacity steps');
      passed('PPTX-P174', 'PPTX-P175');
      await shot('checklist-pptx-imported-picture-effects');
      await toggleMax(false);
    }
    // PPTX-PICTURE-APPEARANCE-END
    // PPTX-PICTURE-RESOURCES-BEGIN
    {
      const name = 'pptx-25-picture-sources-and-vector-graphics.pptx';
      const svg = 'pptx-25-replacement-route.svg';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const node = (page, id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
      const image = (page, id) => node(page, id) + ' .slide-picture-frame > img';
      const action = label => hit(label, 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
      const tab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
      const measure = (selector, axis) => evaluate(`${ui(selector)}?.getBoundingClientRect().${axis}`);
      await resize(1660, 1000);
      await until(() => evaluate(`Boolean(${ui('.file-row[aria-label="' + name + '"]')})`), 'PPTX picture resources sample is listed');
      await openOffice(name, paper(1));
      const documentId = await activeDocument();
      const deck = async () => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' })).content.presentation;
      const picture = async (page, name) => (await deck()).slides[page - 1].elements.find(item => item.name === name);
      const north = await picture(1, 'North marker');
      const cached = await picture(1, 'Cached supplier image');
      const missing = await picture(1, 'Pending supplier image');
      const ellipse = await picture(1, 'Status seal');
      const photo = await picture(2, 'Rendition plate');
      const peer = await picture(2, 'Repeated north marker');
      const svgLink = await picture(2, 'Linked SVG proof');
      const title = await picture(1, 'Title');
      const raster = async (page, id, mime) => until(() => evaluate(`(() => {
        const bitmap = ${ui(image(page,id))};
        return bitmap?.complete && bitmap.naturalWidth > 0 && bitmap.src.startsWith(${JSON.stringify('data:' + mime)});
      })()`), 'the expected ' + mime + ' image paints for ' + id);
      await raster(1, north.id, 'image/svg+xml');
      await raster(1, cached.id, 'image/png');
      assert.equal(await evaluate(`${ui(image(1,cached.id))}.title`), 'https://example.com/pump/record-17.png');
      const placeholder = node(1, missing.id) + ' .office-slide-thumbnail-media';
      await until(() => evaluate(`${ui(placeholder)}?.textContent === "链接图片"`), 'a linked-only image shows its readable placeholder');
      assert.equal(await evaluate(`${ui(placeholder)}.title`), '../supplier/awaiting-proof.png');
      assert.equal(await evaluate('performance.getEntriesByType("resource").some(item => /example\\.com\\/pump/u.test(item.name))'), false);
      passed('PPTX-P172');
      await valueOf('.slide-picker', '2');
      await raster(2, peer.id, 'image/svg+xml');
      await raster(2, svgLink.id, 'image/png');
      passed('PPTX-P173');
      await valueOf('.slide-picker', '1');
      await action('编辑');
      const selectPage = page => hit('select slide ' + page, '.office-nav [data-slide-number="' + page + '"]');
      const select = async (page, item, ribbon) => {
        const selector = node(page, item.id) + '[data-slide-shape]';
        await until(() => evaluate(`Boolean(${ui(selector)})`), 'the object is selectable on the active page');
        await evaluate(`${ui(selector)}.scrollIntoView({block:'nearest',inline:'nearest'})`);
        const point = await until(() => mousePoint(selector), 'the selected picture is hit-testable after layout');
        await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
        await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
        await tab(ribbon);
      };
      await evaluate(`(() => {
        const click = HTMLAnchorElement.prototype.click;
        const createObjectURL = URL.createObjectURL;
        const captured = new Map();
        window._slideDownloads = [];
        URL.createObjectURL = function(blob) {
          const url = createObjectURL.call(URL, blob);
          if (blob.type.startsWith('image/')) captured.set(url, blob);
          return url;
        };
        HTMLAnchorElement.prototype.click = function() {
          const blob = captured.get(this.href);
          if (!blob || !this.download) return click.call(this);
          window._slideDownloads.push({ name: this.download, mime: blob.type, blob });
        };
        window._restoreSlideDownloads = () => { URL.createObjectURL = createObjectURL; HTMLAnchorElement.prototype.click = click };
      })()`);
      const download = async (label, index, filename) => {
        await action(label);
        await until(() => evaluate(`window._slideDownloads[${index}]?.name === ${JSON.stringify(filename)}`),
          'the object command downloads ' + filename);
      };
      const exported = index => evaluate(`(async () => {
        const item = window._slideDownloads[${index}];
        const bmp = await createImageBitmap(item.blob);
        const canvas = document.createElement('canvas');
        canvas.width = bmp.width;
        canvas.height = bmp.height;
        const context = canvas.getContext('2d', { willReadFrequently: true });
        context.drawImage(bmp,0,0);
        const rgba = (x,y) => Array.from(context.getImageData(x,y,1,1).data);
        const dark = context.getImageData(0,0,bmp.width,bmp.height).data.filter(
          (value,index,bytes) => index%4 === 0 && value < 80 && bytes[index+3] > 128).length;
        return { width:bmp.width, height:bmp.height, center:rgba(Math.floor(bmp.width/2),Math.floor(bmp.height/2)), edge:rgba(0,0), dark,
          left:rgba(Math.round(bmp.width*.20), Math.round(bmp.height*.28)) };
      })()`);
      await select(1, north, '图片格式');
      await raster(1, north.id, 'image/svg+xml');
      await download('下载图片源文件', 0, 'North marker.svg');
      assert.match(await evaluate('window._slideDownloads[0].blob.text()'), /width="240" height="120"/u);
      await tab('对象格式');
      await download('导出选中对象图片', 1, 'North marker.png');
      const picturePng = await exported(1);
      assert.ok(picturePng.width > 150 && picturePng.height > 90);
      assert.ok(picturePng.left[1] >= 100 && picturePng.left[1] <= 130 && picturePng.left[2] < 125, JSON.stringify(picturePng));
      assert.ok(picturePng.width / picturePng.height < 1.9, 'the PNG uses the cropped 350 × 195 object only');
      await select(1, ellipse, '对象格式');
      await download('导出选中对象图片', 2, 'Status seal.png');
      const ellipsePng = await exported(2);
      assert.ok(Math.abs(ellipsePng.width / ellipsePng.height - 1) < .04);
      assert.deepEqual(ellipsePng.center, [223,171,80,255]);
      assert.equal(ellipsePng.edge[3], 0, 'outside the ellipse remains transparent');
      await select(1, title, '对象格式');
      await download('导出选中对象图片', 3, 'Title.png');
      const titlePng = await exported(3);
      assert.ok(titlePng.dark > 100, 'native text is painted in the exported object');
      await evaluate('window._restoreSlideDownloads()');
      passed('PPTX-E200');

      await select(1, north, '图片格式');
      const prior = await measure(node(1, north.id), 'width');
      await action('还原原始尺寸');
      await until(async () => (await picture(1, north.name)).bounds.width === 2286000 && (await measure(node(1,north.id), 'width')) < prior * .80,
        'restoring SVG size updates both native xfrm and canvas');
      assert.deepEqual((await picture(1,north.name)).crop, north.crop);
      await selectPage(2);
      await select(2, photo, '图片格式');
      await action('还原原始尺寸');
      await until(async () => (await picture(2, photo.name)).bounds.width === photo.naturalSize.width, 'restore uses the photo layer DPI');
      passed('PPTX-E199');

      await select(2, peer, '图片格式');
      assert.equal(await evaluate(`${ui('button[aria-label="还原原始尺寸"]')}?.disabled`), true, 'an authored aspect lock prevents changing its ratio');
      const chooseVector = async label => {
        await action(label);
        await until(() => evaluate('Boolean(' + pickerAddress + ')'), 'SVG picker opens');
        await evaluate(`(() => { const address = ${pickerAddress}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
        await waitForFolder(project);
        const row = pickerRow(join(project, svg));
        await until(() => evaluate('Boolean(' + row + ')'), 'picker lists the test1 SVG file');
        await evaluate(`${row}.click(); ${pathPicker}.querySelector('.path-picker-accept').click()`);
        await until(() => evaluate('!' + pathPicker), 'SVG chosen and native transaction completed');
      };
      await selectPage(1);
      await select(1, north, '图片格式');
      await chooseVector('替换矢量图形');
      await until(async () => (await picture(1, north.name))?.pictureSources.vector.resourceId !== north.pictureSources.vector.resourceId,
        'the same graphic has the replacement asset');
      assert.deepEqual((await picture(1,north.name)).crop, north.crop);
      passed('PPTX-E202');
      await tab('插入');
      await chooseVector('矢量图形');
      const inserted = await until(() => picture(1, svg), 'the newly inserted native vector object appears');
      await raster(1, inserted.id, 'image/svg+xml');
      const savedSvg = readFileSync(join(project, svg));
      await saveDocument();
      const saved = readFileSync(join(project, name));
      const zip = unzipSync(saved);
      for (const edited of [await picture(1, north.name), inserted]) {
        assert.deepEqual(Buffer.from(zip[edited.pictureSources.vector.resourceId]), savedSvg);
        const png = await loadImage(Buffer.from(zip[edited.pictureSources.fallbackResourceId]));
        const canvas = createCanvas(1, 1);
        const context = canvas.getContext('2d');
        context.drawImage(png, 30, 30, 1, 1, 0, 0, 1, 1);
        assert.deepEqual([...context.getImageData(0, 0, 1, 1).data], [112,70,136,255]);
      }
      assert.deepEqual((await picture(2,peer.name)).pictureSources, peer.pictureSources);
      const packedOriginal = unzipSync(readFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'pptx', name)));
      for (const part of [peer.resourceId, peer.pictureSources.vector.resourceId, photo.pictureSources.original.resourceId]) {
        assert.deepEqual(zip[part], packedOriginal[part]);
      }
      assert.match(Buffer.from(zip['ppt/slides/_rels/slide1.xml.rels']).toString(), /TargetMode="External"/u);
      assert.match(Buffer.from(zip['ppt/slides/slide2.xml']).toString(), /<a14:imgLayer r:embed="rIdOriginalBitmap">/u);
      passed('PPTX-P177', 'PPTX-E201');
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-pptx-25-desktop-saved.pptx'), saved);
      await shot('checklist-pptx-picture-resources');
      await toggleMax(false);
      await resize(1280, 900);
    }
    // PPTX-PICTURE-RESOURCES-END
    // PPTX-VECTOR-PAINT-BEGIN
    {
      const name = 'pptx-26-icon-paint-and-shared-vector-resources.pptx';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const node = (page, id) => paper(page) + ' [data-slide-text-object="slide:' + id + '"]';
      const image = (page, id) => node(page, id) + ' .slide-picture-frame > img';
      const button = caption => 'button[aria-label=' + JSON.stringify(caption) + ']:not(:disabled)';
      await resize(1780, 1000);
      await openOffice(name, paper(1));
      const documentId = await activeDocument();
      const deck = async () => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' })).content.presentation;
      const picture = async (page, name) => (await deck()).slides[page - 1].elements.find(item => item.name === name);
      const working = await picture(1, 'Working gate icon');
      const same = await picture(1, 'Same slide peer');
      const theme = await picture(1, 'Theme outline peer');
      const peer = await picture(2, 'Cross slide peer');
      const initial = readFileSync(join(project, name));
      const originalArchive = unzipSync(initial);
      const readPixel = (selector, x, y) => evaluate(`(() => {
        const source = ${ui(selector)};
        if (!source?.complete || !source.naturalWidth) return [];
        const canvas = document.createElement('canvas');
        canvas.width = 288;
        canvas.height = 176;
        const context = canvas.getContext('2d', { willReadFrequently: true });
        context.drawImage(source, 0, 0, canvas.width, canvas.height);
        return Array.from(context.getImageData(${x}, ${y}, 1, 1).data);
      })()`);
      const expectedPixel = async (shape, xy, rgba, label) => until(async () => {
        const result = await readPixel(image(1, shape.id), ...xy);
        return result.length === 4 && rgba.every((channel, index) => Math.abs(result[index] - channel) <= 2);
      }, label);

      const fillBefore = [233, 221, 200, 255];
      const fillAfter = [224, 92, 79, 255];
      const strokeBefore = [55, 103, 124, 255];
      const strokeAfter = [100, 62, 137, 255];
      const body = [65, 94], route = [58, 127];
      await expectedPixel(working, body, fillBefore, 'authored CSS provides the input shape fill');
      await expectedPixel(working, route, strokeBefore, 'currentColor supplies the authored dashed stroke');
      await hit('open SVG paint editing', 'button.document-mode[aria-label="编辑"]');
      const tab = '[role=tab][aria-label="图片格式"]';
      const selectGraphic = async () => {
        const selector = node(1, working.id) + '[data-slide-shape]';
        await until(() => evaluate(`Boolean(${ui(selector)})`), 'the SVG picture enters edit mode before selection');
        const point = await until(() => mousePoint(selector), 'native graphic can be hit after its page mounts');
        await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
        await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
        await hit('open the picture format ribbon', tab);
      };
      const change = async (title, values) => {
        await hit(title, button(title));
        await until(() => evaluate('Boolean(' + ui('.form-popover form') + ')'), 'open the SVG paint form');
        await evaluate(`(() => {
          const form = document.querySelector('.form-popover form');
          for (const [name, value] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label="' + name + '"]').value = value;
          form.requestSubmit();
        })()`);
      };
      await selectGraphic();
      await change('图标填充', { '填充颜色': '#e05c4f' });
      await expectedPixel(working, body, fillAfter, 'native SVG fill takes precedence over authored class color');
      await expectedPixel(working, [101, 67], fillAfter, 'the graphic fill recolors a painted gradient without losing its definition');
      await expectedPixel(working, [228, 55], fillAfter, 'inherited currentColor uses the edited fill');
      await expectedPixel(working, route, strokeBefore, 'filling the graphic leaves its stroke unchanged');
      await expectedPixel(same, body, fillBefore, 'same-slide picture with shared source retains its original fill');
      const filled = await picture(1, working.name);
      assert.notDeepEqual(filled.pictureSources, working.pictureSources);
      assert.deepEqual(filled.crop, working.crop);
      assert.deepEqual(filled.bounds, working.bounds);
      assert.deepEqual(filled.clickAction, working.clickAction);
      await hit('undo SVG fill', button('撤销'));
      await expectedPixel(working, body, fillBefore, 'undo restores the authored graphic');
      await hit('redo SVG fill', button('重做'));
      await expectedPixel(working, body, fillAfter, 'redo restores the same saved SVG appearance');
      await saveDocument();
      const filledFile = readFileSync(join(project, name));
      passed('PPTX-E203');

      await selectGraphic();
      await change('图标描边', { '描边颜色': '#643e89', '描边宽度（SVG 单位）': '8' });
      await expectedPixel(working, route, strokeAfter, 'SVG outline recolors the existing open dashed path');
      await expectedPixel(working, [101, 67], fillAfter, 'stroke width mutation keeps the previously edited fill');
      await expectedPixel(same, route, strokeBefore, 'other pictures retain their original outline');
      const stroked = await picture(1, working.name);
      for (const [page, previous] of [[1, same], [1, theme], [2, peer]]) {
        assert.deepEqual(await picture(page, previous.name), previous, previous.name);
      }
      assert.deepEqual(stroked.crop, working.crop);
      assert.deepEqual(stroked.bounds, working.bounds);
      assert.deepEqual(stroked.clickAction, working.clickAction);
      await saveDocument();
      const final = readFileSync(join(project, name));
      const packed = unzipSync(final);
      const originalVector = working.pictureSources.vector.resourceId;
      const originalFallback = working.pictureSources.fallbackResourceId;
      for (const part of [originalVector, originalFallback, 'ppt/slides/slide2.xml', 'ppt/slides/slide3.xml',
        'ppt/slides/_rels/slide2.xml.rels', 'ppt/slides/_rels/slide3.xml.rels']) {
        assert.deepEqual(packed[part], originalArchive[part], part);
      }
      const afterVector = Buffer.from(packed[stroked.pictureSources.vector.resourceId]).toString();
      assert.match(afterVector, /id="upper-bolt"[^>]*fill:#e05c4f !important/u);
      assert.match(afterVector, /id="route"[^>]*stroke:#643e89 !important;stroke-width:8 !important/u);
      assert.doesNotMatch(afterVector, /id="(?:clip-geometry|latch-mask-hole)"[^>]* !important/u);
      assert.match(afterVector, /id="meter"[^>]*fill="url\(#display\) #438f80"/u);
      assert.match(afterVector, /stroke-dasharray="11 6"/u);
      const png = await loadImage(Buffer.from(packed[stroked.pictureSources.fallbackResourceId]));
      const canvas = createCanvas(288, 176);
      const context = canvas.getContext('2d');
      context.drawImage(png, 0, 0, 288, 176);
      const rgba = ([x, y]) => [...context.getImageData(x, y, 1, 1).data];
      assert.deepEqual(rgba([101, 67]), fillAfter, 'the synchronized compatibility raster has the selected fill');
      assert.deepEqual(rgba(route), strokeAfter, 'the compatibility raster has the selected stroke');
      const reopenedPath = join(project, 'pptx-26-saved-check.pptx');
      writeFileSync(reopenedPath, final);
      const reopened = await host.runtime.dispatch('document.open', { workspace: workspace.id, path: reopenedPath });
      const savedDeck = (await host.runtime.dispatch('document.preview', { id: reopened.id, view: 'workbench' })).content.presentation;
      const reopenedGraphic = savedDeck.slides[0].elements.find(item => item.name === working.name);
      assert.deepEqual(reopenedGraphic.pictureSources, stroked.pictureSources);
      assert.deepEqual(reopenedGraphic.bounds, working.bounds);
      if (process.env.MOKREW_TEST_SCREENSHOTS) {
        writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-pptx-26-desktop-fill.pptx'), filledFile);
        writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'checklist-pptx-26-desktop-styled.pptx'), final);
      }
      await shot('checklist-pptx-26-graphic-paint');
      passed('PPTX-E204');
      await toggleMax(false);
      await resize(1280, 900);
    }
    // PPTX-VECTOR-PAINT-END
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
    // PPTX-NATIVE-TABLE-BEGIN
    {
      const name = 'pptx-28-native-table-valve-handover.pptx';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const table = page => paper(page) + ' .office-slide-table';
      const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const ribbonTab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
      const ready = async (page, rows, columns) => until(() => evaluate(`(() => {
        const table = ${ui(table(page))};
        return table?.rows.length === ${rows} && table?.querySelectorAll('col').length === ${columns};
      })()`), 'the current slide displays a ' + rows + '×' + columns + ' native table');
      const edit = async () => {
        await hit('enter editable presentation', caption('编辑') + '.document-mode');
        await until(() => evaluate('Boolean(' + ui('.document-body [data-slide-shape]') + ')'), 'the presentation edit surface is ready');
      };
      const page = async index => {
        const nav = '.office-nav [data-slide-number="' + index + '"]';
        await hit('select slide ' + index, nav);
        await until(() => evaluate('Boolean(' + ui(nav + '[aria-current="page"]') + ' && ' + ui(paper(index)) + ')'),
          'slide ' + index + ' is the active editor page');
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      const cell = async (row, column, id = 6, pageNumber = 1) => hit('select table cell in row ' + (row + 1),
        paper(pageNumber) + ' [data-slide-cell="' + id + ':cell:' + row + ':' + column + '"]');
      const archive = path => unzipSync(readFileSync(path));
      const originalPath = join(project, name);
      const source = archive(originalPath);
      const assertChanges = (path, part) => {
        const edited = archive(path);
        assert.deepEqual(Object.keys(edited).sort(), Object.keys(source).sort());
        assert.deepEqual(Object.keys(edited).filter(key => !Buffer.from(edited[key]).equals(Buffer.from(source[key]))), [part]);
        return Buffer.from(edited[part]).toString();
      };
      const capture = (file, path) => {
        if (process.env.MOKREW_TEST_SCREENSHOTS) copyFileSync(path, join(process.env.MOKREW_TEST_SCREENSHOTS, file));
      };
      await resize(1690, 1050);
      await openOffice(nativeTableCreatedFixture, paper(1));
      await edit();
      await page(2);
      await ribbonTab('插入');
      await hit('open original native table insertion dialog', caption('表格'));
      await evaluate(`(() => {
        const rows = ${ui('.form-popover input[aria-label="行数"]')};
        rows.value = '3'; rows.form.querySelector('[aria-label="列数"]').value = '4'; rows.form.requestSubmit()
      })()`);
      await ready(2,3,4);
      await until(() => evaluate('document.activeElement.matches("td[data-slide-cell$=\\":0:0\\"]")'), 'new table focuses its first blank cell');
      await saveDocument();
      const createdPath = join(project, nativeTableCreatedFixture);
      assert.match(assertChanges(createdPath, 'ppt/slides/slide2.xml'), /<a:graphicData uri="http:\/\/schemas\.openxmlformats\.org\/drawingml\/2006\/table"><a:tbl>/u);
      capture('pptx-28-ui-e223.pptx', createdPath);
      await hit('select the first saved table cell', table(2) + ' td');
      await evaluate(`(() => {
        const cell = ${ui(table(2) + ' td')};
        cell.focus(); cell.dispatchEvent(new KeyboardEvent('keydown',{ key:'F2', bubbles:true }));
        const inline = cell.querySelector('textarea.document-inline-input');
        inline.value = 'Witness recorded';
        inline.dispatchEvent(new KeyboardEvent('keydown',{ key:'Enter', bubbles:true, cancelable:true }));
      })()`);
      await until(() => evaluate(ui(table(2) + ' td') + '?.textContent === "Witness recorded"'), 'native inserted table cell supports editing');
      await saveDocument();
      assert.match(assertChanges(createdPath, 'ppt/slides/slide2.xml'), /<a:t>Witness recorded<\/a:t>/u);
      passed('PPTX-E223');
      await shot('checklist-pptx-28-create-table');
      await toggleMax(false);
      await openOffice(name, paper(1));
      await edit();
      await ready(1,5,5);
      const editUi = async (row, col, label) => {
        await cell(row,col);
        await ribbonTab('表格工具');
        await hit(label, caption(label) + ':not(:disabled)');
      };
      const undoTrack = (rows, cols) => hit('undo native grid change', '.office-quick-actions ' + caption('撤销') + ':not(:disabled)')
        .then(() => ready(1,rows,cols));
      const focus = (row,col) => until(() => evaluate(`document.activeElement.dataset.slideCell === "6:cell:${row}:${col}"`),
        'focus follows the new logical table track');
      const anchor = () => evaluate('Array.from(' + ui('[data-slide-cell="6:cell:1:1"]')
        + '?.children ?? [], paragraph => paragraph.textContent).join("\\n")');
      await editUi(1,3,'向下插入行');
      await ready(1,6,5);
      await focus(2,3);
      assert.equal(await evaluate(ui('[data-slide-cell="6:cell:1:1"]') + '.rowSpan'),3);
      await undoTrack(5,5);
      await hit('redo native row edit', '.office-quick-actions ' + caption('重做') + ':not(:disabled)');
      await ready(1,6,5);
      await saveDocument();
      assert.match(assertChanges(originalPath, 'ppt/slides/slide1.xml'), /<a:ext cx="7686675" cy="3867150"\/>/u);
      capture('pptx-28-ui-e224.pptx', originalPath);
      passed('PPTX-E224');
      await shot('checklist-pptx-28-row-through-merge');
      await undoTrack(5,5);
      await editUi(3,1,'向右插入列');
      await ready(1,5,6);
      await focus(3,2);
      assert.equal(await evaluate(ui('[data-slide-cell="6:cell:1:1"]') + '.colSpan'),3);
      await saveDocument();
      assert.match(assertChanges(originalPath, 'ppt/slides/slide1.xml'), /<a:gridCol w="809625">/u);
      capture('pptx-28-ui-e225.pptx', originalPath);
      passed('PPTX-E225');
      await undoTrack(5,5);
      await editUi(1,3,'删除行');
      await ready(1,4,5);
      assert.match(await anchor(), /WEST BAY\s+Pressure isolated/u);
      assert.equal(await evaluate(ui('[data-slide-cell="6:cell:1:1"]') + '.colSpan'), 2);
      await saveDocument();
      const deletedRow = assertChanges(originalPath, 'ppt/slides/slide1.xml');
      assert.match(deletedRow, /<a:ext cx="7686675" cy="2457450"\/>/u);
      assert.doesNotMatch(deletedRow, /<a:t>N\. Chen<\/a:t>/u);
      capture('pptx-28-ui-e226.pptx', originalPath);
      passed('PPTX-E226');
      await undoTrack(5,5);
      await editUi(3,1,'删除列');
      await ready(1,5,4);
      assert.match(await anchor(), /WEST BAY\s+Pressure isolated/u);
      assert.equal(await evaluate(ui('[data-slide-cell="6:cell:1:1"]') + '.rowSpan'),2);
      await saveDocument();
      const deletedColumn = assertChanges(originalPath, 'ppt/slides/slide1.xml');
      assert.doesNotMatch(deletedColumn, /<a:t>Tag set<\/a:t>/u);
      assert.match(deletedColumn, /<a:gridCol w="3295650">/u);
      capture('pptx-28-ui-e227.pptx', originalPath);
      copyFileSync(originalPath, join(project,nativeTableOpenedFixture));
      await toggleMax(false);
      await openOffice(nativeTableOpenedFixture, paper(1));
      await ready(1,5,4);
      await edit();
      await page(3);
      await cell(0,0,6,3);
      await ribbonTab('表格工具');
      assert.equal(await evaluate(ui(caption('删除行')) + '.disabled && ' + ui(caption('删除列')) + '.disabled'),true);
      await cell(0,0,7,3);
      assert.equal(await evaluate(ui(caption('向上插入行')) + '.disabled || ' + ui(caption('向左插入列')) + '.disabled'),false);
      await readable('edited native table deck returns to read mode');
      passed('PPTX-E227');
      await toggleMax(false);
      await resize(1280, 900);
    }
    // PPTX-NATIVE-TABLE-END
    // PPTX-TABLE-RANGE-BEGIN
    {
      const name = 'pptx-29-native-table-selection-and-margins.pptx';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const cell = (page,row,col) => paper(page) + ' [data-slide-cell="6:cell:' + row + ':' + col + '"]';
      const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const tab = () => hit('table tools ribbon', '[role=tab][aria-label="表格工具"]');
      const page = async index => {
        const nav = '.office-nav [data-slide-number="' + index + '"]';
        await hit('select slide ' + index, nav);
        await until(() => evaluate('Boolean(' + ui(nav + '[aria-current="page"]') + ' && ' + ui(paper(index)) + ')'),
          'slide ' + index + ' is the active editor page');
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      };
      const set = async (label, fields) => {
        await hit(label, caption(label) + ':not(:disabled)');
        await evaluate(`(() => {
          const values = ${JSON.stringify(fields)};
          const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
          for (const [label,value] of Object.entries(values)) form.querySelector('[aria-label=' + JSON.stringify(label) + ']').value = value;
          form.requestSubmit();
        })()`);
      };
      const undoGrid = async predicate => {
        await hit('undo native table edit', '.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
        await until(() => evaluate(predicate), 'table returns to its authored grid');
      };
      const path = join(project,name);
      const old = unzipSync(readFileSync(path));
      const save = async (code, slide) => {
        await saveDocument();
        const bytes = readFileSync(path);
        const changed = unzipSync(bytes);
        assert.deepEqual(Object.keys(changed).sort(), Object.keys(old).sort());
        assert.deepEqual(Object.keys(old).filter(key => !Buffer.from(changed[key]).equals(Buffer.from(old[key]))),
          ['ppt/slides/slide' + slide + '.xml']);
        if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'pptx-29-ui-e' + code + '.pptx'), bytes);
      };
      await resize(1690,1050);
      await openOffice(name,paper(1));
      await hit('enter editable presentation',caption('编辑') + '.document-mode');
      await until(() => evaluate('Boolean(' + ui(paper(1) + ' [data-slide-shape="6"]') + ')'), 'native table edit surface is mounted');
      await hit('select bottom-right merge corner',cell(1,2,3));
      await tab();
      await set('合并到单元格',{'目标行 × 列':'6:cell:1:1'});
      const merged = ui(cell(1,1,1));
      await until(() => evaluate(merged + '?.rowSpan === 2 && ' + merged + '?.colSpan === 3'), 'reverse-corner merge spans two rows and three columns');
      const contents = ['Pressure stable','Seal verified','WO record','Barrier fitted','Rotor isolated','Mate confirmed'];
      const appearance = await evaluate(`(() => {
        const lines = Array.from(${merged}.querySelectorAll(':scope > .slide-table-paragraph'));
        return lines.map(line => {
          const style = getComputedStyle(line.firstElementChild);
          return { text:line.textContent, weight:style.fontWeight, color:style.color, top:line.getBoundingClientRect().top };
        });
      })()`);
      assert.deepEqual(appearance.map(line => line.text), contents);
      assert.deepEqual(appearance.map(line => line.weight), ['700','400','400','400','400','700']);
      assert.equal(appearance[5].color, 'rgb(155, 74, 50)');
      assert.ok(appearance.slice(1).every((line,index) => line.top > appearance[index].top));
      assert.deepEqual(await evaluate(`(() => {
        const cell = ${merged};
        const link = cell.querySelector('a');
        const click = new MouseEvent('click',{ bubbles:true, cancelable:true, detail:1 });
        link.dispatchEvent(click);
        return [link.href, link.target, link.rel, click.defaultPrevented, cell.getAttribute('aria-selected')];
      })()`), ['https://example.org/intake/work-order-2917','_blank','noopener noreferrer',true,'true']);
      assert.deepEqual(await evaluate(`(() => {
        const cell = ${merged};
        cell.dispatchEvent(new KeyboardEvent('keydown',{ key:'F2', bubbles:true }));
        const inline = cell.querySelector('textarea.document-inline-input');
        const state = [inline.readOnly, inline.value.split('\\n')];
        inline.dispatchEvent(new KeyboardEvent('keydown',{ key:'Escape', bubbles:true, cancelable:true }));
        return state;
      })()`), [true,contents]);
      await save(228,1);
      await shot('checklist-pptx-29-merge-rich-cells');
      passed('PPTX-E228');
      await undoGrid(merged + '?.rowSpan === 1');
      await page(2);
      await hit('select native two-by-three merge root',cell(2,1,1));
      await tab();
      await hit('split the native merged area',caption('拆分合并单元格') + ':not(:disabled)');
      const peer = ui(cell(2,2,3));
      await until(() => evaluate('Boolean(' + peer + ')'), 'the old covered cell becomes selectable');
      assert.equal(await evaluate(ui(cell(2,3,0)) + '.rowSpan'), 2);
      await save(229,2);
      passed('PPTX-E229');
      await undoGrid('!(' + peer + ')');
      const id = await activeDocument();
      const table = async () => (await host.runtime.dispatch('document.preview',{ id,view:'workbench' })).content.presentation.slides[1].elements.find(shape => shape.type === 'table');
      await hit('select the table','' + cell(2,2,5));
      await tab();
      await set('分布行高',{'起点':'6:row:1','终点':'6:row:3'});
      await until(async () => (await table()).rows[1].height === 1003301, 'selected row heights share the exact native total');
      await save(230,2);
      passed('PPTX-E230');
      await hit('undo selected row distribution','.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
      await until(async () => (await table()).rows[1].height === 1038225, 'row height roundtrip through undo');
      await hit('select the table again',cell(2,2,5));
      await tab();
      await set('分布列宽',{'起点':'6:column:3','终点':'6:column:1'});
      await until(async () => (await table()).columns[1].width === 1504951, 'selected columns share the exact native total');
      await save(231,2);
      passed('PPTX-E231');
      await hit('undo selected column distribution','.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
      await until(async () => (await table()).columns[1].width === 1447800, 'column width roundtrip through undo');
      await hit('select witness cell',cell(2,2,5));
      await tab();
      await set('单元格边距',{'左（pt）':'0','右（pt）':'18.75','上（pt）':'13.5','下（pt）':'0'});
      const padding = () => evaluate(`(() => { const node = ${ui(cell(2,2,5))}; const style=getComputedStyle(node);
        return [style.paddingLeft,style.paddingBottom,parseFloat(style.paddingTop)] })()`);
      await until(async () => (await padding())[0] === '0px', 'the native zero left margin is visible on the canvas');
      assert.equal((await padding())[1],'0px');
      assert.ok((await padding())[2] > 10);
      await save(232,2);
      copyFileSync(path,join(project,tableRangeReopened));
      await toggleMax(false);
      await openOffice(tableRangeReopened,paper(1));
      await until(() => evaluate('Boolean(' + ui(cell(2,2,5)) + ')'), 'reopened canvas exposes the saved witness cell');
      assert.equal((await padding())[0],'0px');
      await shot('checklist-pptx-29-cell-margins');
      passed('PPTX-E232');
      await toggleMax(false);
      await resize(1280,900);
    }
    // PPTX-TABLE-RANGE-END
    // PPTX-TABLE-PAINT-BEGIN
    {
      const name = 'pptx-30-native-table-borders-fills-and-style-presets.pptx';
      const style = '{4979EA45-A50F-4C83-9EFB-151D836DB509}';
      const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
      const cell = (page,row,col,shape = 6) => paper(page) + ' [data-slide-cell="' + shape + ':cell:' + row + ':' + col + '"]';
      const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
      const properties = (page,label) => paper(page) + ' [data-slide-shape="6"] [data-slide-table-border="' + label + '"]';
      const mode = async () => {
        await hit('enter editable presentation',caption('编辑') + '.document-mode');
        await until(() => evaluate('Boolean(' + ui('.document-body [data-slide-shape="6"]') + ')'), 'editable native table is mounted');
      };
      const tab = () => hit('table tools ribbon', '[role=tab][aria-label="表格工具"]');
      const brightness = (page,row,col,shape) => evaluate('getComputedStyle(' + ui(cell(page,row,col,shape)) + ').backgroundColor');
      const waitColor = (page,row,col,color) => until(async () => await brightness(page,row,col) === color, 'selected table displays ' + color);
      const page = async index => {
        const nav = '.office-nav [data-slide-number="' + index + '"]';
        await hit('select slide ' + index, nav);
        await until(() => evaluate('Boolean(' + ui(nav + '[aria-current="page"]') + ' && ' + ui(paper(index)) + ')'),
          'slide ' + index + ' is active');
      };
      const set = async (label, fields) => {
        await hit(label, caption(label) + ':not(:disabled)');
        await evaluate(`(() => {
          const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
          for (const [label,value] of Object.entries(${JSON.stringify(fields)})) {
            const input = form.querySelector('[aria-label=' + JSON.stringify(label) + ']');
            input.value = value;
          }
          form.requestSubmit();
        })()`);
      };
      const selectPreset = id => evaluate(`(() => {
        const choices = document.querySelector('select[aria-label="预设表格样式"]');
        choices.value = ${JSON.stringify(id)};
        choices.dispatchEvent(new Event('change',{bubbles:true}));
      })()`);
      const undo = () => hit('undo native paint edit', '.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
      const path = join(project,name);
      const original = unzipSync(readFileSync(path));
      const save = async (code,pageNumber) => {
        await saveDocument();
        const bytes = readFileSync(path);
        const changed = unzipSync(bytes);
        assert.deepEqual(Object.keys(changed).sort(), Object.keys(original).sort());
        assert.deepEqual(Object.keys(original).filter(key => !Buffer.from(changed[key]).equals(Buffer.from(original[key]))),
          ['ppt/slides/slide' + pageNumber + '.xml']);
        if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'pptx-30-ui-' + code + '.pptx'), bytes);
      };
      await resize(1690,1050);
      await openOffice(name,paper(1));
      await mode();
      await hit('select merged isolation record',cell(1,1,1));
      await tab();
      await waitColor(1,1,1,'rgb(221, 233, 243)');
      await set('单元格边框',{'边框位置':'outside','线型':'dash','线宽（pt）':'2.5','边框颜色':'#aa3056'});
      const outline = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(paper(1) + ' [data-slide-table-border][stroke="#AA3056"]')}), node => ({
        edge:node.dataset.slideTableBorder,dash:getComputedStyle(node).strokeDasharray,width:parseFloat(getComputedStyle(node).strokeWidth)
      }))`);
      await until(async () => (await outline()).length === 8, 'all four native merged sides show two dashed segments');
      const borderEdges = (await outline()).map(segment => segment.edge);
      assert.deepEqual(borderEdges.sort(),['h:1:1','h:1:2','h:3:1','h:3:2','v:1:1','v:1:3','v:2:1','v:2:3']);
      assert.ok((await outline()).every(segment => segment.dash !== 'none' && segment.width > 2.5));
      assert.equal(await evaluate(ui(properties(1,'h:2:1')) + ' === null'),true);
      await save('e233',1);
      await shot('checklist-pptx-30-merged-outline');
      passed('PPTX-E233');
      await undo();
      await until(async () => (await outline()).length === 0, 'undo removes dashed merged border');
      await hit('select merged cell after the undo',cell(1,1,1));
      await tab();
      await set('单元格边框',{'边框位置':'outside','线型':'none'});
      await until(() => evaluate(ui(properties(1,'v:1:1')) + ' === null'), 'an explicit no-border suppresses the inherited line');
      await save('e233-none',1);
      await undo();
      await until(() => evaluate('Boolean(' + ui(properties(1,'v:1:1')) + ')'), 'undo restores the inherited border');
      await hit('select fill target',cell(1,1,1));
      await tab();
      await set('单元格填充',{'填充方式':'theme','主题色':'accent4'});
      await waitColor(1,1,1,'rgb(169, 220, 232)');
      await save('e234',1);
      await shot('checklist-pptx-30-theme-fill');
      passed('PPTX-E234');
      await undo();
      await waitColor(1,1,1,'rgb(221, 233, 243)');
      await hit('select no-fill target',cell(1,1,1));
      await tab();
      await set('单元格填充',{'填充方式':'none'});
      await waitColor(1,1,1,'rgba(0, 0, 0, 0)');
      await save('e234-none',1);
      await undo();
      await waitColor(1,1,1,'rgb(221, 233, 243)');
      await hit('select a custom fill target',cell(1,1,1));
      await tab();
      await set('单元格填充',{'填充方式':'rgb','颜色':'#a9dce8'});
      await waitColor(1,1,1,'rgb(169, 220, 232)');
      await save('e234-rgb',1);
      await undo();
      await waitColor(1,1,1,'rgb(221, 233, 243)');
      await page(2);
      await hit('select the main native table',cell(2,1,1));
      await tab();
      await waitColor(2,0,0,'rgb(35, 111, 120)');
      assert.equal(await brightness(2,2,3), 'rgb(246, 220, 171)');
      assert.equal(await evaluate('Array.from(document.querySelectorAll("select[aria-label=预设表格样式] option")).find(o => o.value === ' + JSON.stringify(style) + ').textContent'), 'Outage review');
      await selectPreset(style);
      await waitColor(2,0,0,'rgb(115, 80, 155)');
      assert.equal(await brightness(2,1,1), 'rgb(215, 230, 201)');
      assert.equal(await brightness(2,2,3), 'rgb(246, 220, 171)');
      const header = await evaluate('getComputedStyle(' + ui(cell(2,0,1) + ' .slide-table-paragraph > span') + ').color');
      assert.equal(header,'rgb(255, 255, 255)');
      await save('e235',2);
      await shot('checklist-pptx-30-style-preset');
      passed('PPTX-E235');
      await undo();
      await waitColor(2,0,0,'rgb(35, 111, 120)');
      await page(3);
      await hit('select the painted witness register',cell(3,1,1));
      await tab();
      await waitColor(3,1,1,'rgb(246, 220, 171)');
      assert.match(await evaluate('getComputedStyle(' + ui(cell(3,3,2)) + ').backgroundImage'), /repeating-linear-gradient/u);
      assert.equal(await evaluate('Boolean(' + ui(properties(3,'diag-down:3:3')) + ')'),true);
      const witness = ui(cell(3,3,3));
      const rich = () => evaluate(`(() => {
        const cell = ${witness};
        return [getComputedStyle(cell).paddingLeft, getComputedStyle(cell).verticalAlign, getComputedStyle(cell.querySelector('span')).fontStyle,
           ${ui(cell(3,4,1) + ' a')}.href, getComputedStyle(${ui(cell(3,1,0,8))}).backgroundColor];
      })()`);
      const controls = ['0px','bottom','italic','https://example.org/permits/382','rgb(246, 220, 171)'];
      assert.deepEqual(await rich(), controls);
      await hit('clear native table paint',caption('清除直接样式') + ':not(:disabled)');
      await waitColor(3,1,1,'rgb(221, 233, 243)');
      assert.equal(await brightness(3,2,3),'rgb(255, 255, 255)');
      assert.equal(await evaluate('getComputedStyle(' + ui(cell(3,3,2)) + ').backgroundImage'),'none');
      assert.equal(await evaluate('Boolean(' + ui(properties(3,'diag-down:3:3')) + ')'),false);
      assert.deepEqual(await rich(),controls);
      await save('e236',3);
      await shot('checklist-pptx-30-clear-paint');
      passed('PPTX-E236');
      const reopened = 'pptx-30-rounded-trip.pptx';
      copyFileSync(path,join(project,reopened));
      await toggleMax(false);
      await openOffice(reopened,paper(1));
      await page(3);
      await waitColor(3,1,1,'rgb(221, 233, 243)');
      await toggleMax(false);
      await resize(1280,900);
    }
    // PPTX-TABLE-PAINT-END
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
      await action('编辑图表数据',{'系列 1 数值（每行一项）':'37\n27\n41'});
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

  const pageField = '.document-reading-controls input[type=number]';
  const atPage = number => evaluate(ui(pageField) + '.value === "' + number + '"');
  if (checklist || pdfLegacyChecklist && pdfLegacyScope === '1') {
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
      await delay(duration);
      await click(scrollButton);
      return (await scrollTop()) - start;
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
    await evaluate(`(() => { const control = ${ui('.form-popover input[type=number]')};
      control.value = '1.75'; control.form.requestSubmit(); })()`);
    await waitForForm();
    const playedDoc = await activeDocument();
    const currentPdfModel = async () => (await host.runtime.dispatch('document.preview', { id: playedDoc, page: 3 })).content;
    await until(async () => (await currentPdfModel()).pageSizes[2].presentation.duration === 1.75, 'selected page has the new dwell');
    await hit('set a new page transition', 'button[aria-label="页面切换"]');
    await hit('select the push transition', '[role=menuitem][aria-label="推进"]');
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
    const localLink = '.pdf-stage[data-page="1"] .pdf-internal-link';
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
      await hit('clear the real required memo', 'button[aria-label="清空 inspection.memo"]');
      await until(() => equals('inspection.memo', ''), 'clear writes an empty text field');
      assert.ok(await evaluate(`${ui(memo)}.getAttribute('aria-invalid') === 'true'
        && !${ui(memo)}.closest('.office-form-row').querySelector('.office-form-error').hidden`));
      await valueOf(memo, 'Bay 12\nOK');
      await until(() => equals('inspection.memo', 'Bay 12\nOK'), 'replace empty value with a valid memo');
      assert.ok(await evaluate(`${ui(memo)}.getAttribute('aria-invalid') === 'false'
        && ${ui(memo)}.closest('.office-form-row').querySelector('.office-form-error').hidden`));
      passed('PDF-E172');
      await click(checked);
      await until(() => equals('reviewed', 'Off'), 'checkbox stores its off appearance state');
      assert.equal(await evaluate(ui(checked) + '.checked'), false);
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
      await click('button.document-mode[aria-label="编辑"]');
      const formTab = '[role=tab][aria-label="填写并签名"]';
      await hit('open the PDF field design tools', formTab);
      const id = await activeDocument();
      const preview = async page => (await host.runtime.dispatch('document.preview', { id, page })).content;
      const find = async (name, page = 1) => (await preview(page)).formFields.find(item => item.name === name);
      const menuItem = label => `[role=menuitem][aria-label="${label}"]`;
      const setForm = values => evaluate(`(() => {
        const form = ${ui('.form-popover form')};
        for (const [label, value] of Object.entries(${JSON.stringify(values)})) {
          form.querySelector('[aria-label="' + label + '"]').value = value;
        }
        form.requestSubmit();
      })()`);
      const point = async (x, y) => {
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
      const gesture = events => evaluate(`(() => {
        const paper = ${ui(canvas(1))};
        const rect = paper.getBoundingClientRect();
        for (const [type, x, y] of ${JSON.stringify(events)}) {
          if (type === 'Enter') window.dispatchEvent(new KeyboardEvent('keydown', { key: type, bubbles: true }));
          else paper.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerId: 71, button: 0,
            clientX: rect.left + rect.width * x / 612, clientY: rect.top + rect.height * (792 - y) / 792 }));
        }
      })()`);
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
      await gesture([['pointerup', 338, 490]]);
      await reviewButton('插字符号');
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
      await click('button.document-mode[aria-label="编辑"]');
      await hit('open PDF annotation exchange tools', '[role=tab][aria-label="批注"]');
      await until(() => evaluate(`${ui(canvas(1))}?.width > 0`), 'the review interchange target page is painted');
      await hit('choose XFDF review notes', control('导入批注'));
      await waitForFolder(project);
      const localReview = pickerRow(join(project, 'pdf-19-review-exchange.xfdf'));
      await until(() => evaluate(`Boolean(${localReview})`), 'the real XFDF attachment appears in the picker');
      await evaluate(`${localReview}.click(); ${pickerButton('确认')}.click()`);
      const id = await activeDocument();
      const index = async () => (await host.runtime.dispatch('document.preview', { id, page: 1 })).content.annotationIndex;
      const find = async name => (await index()).find(item => item.name === name);
      await until(async () => (await find('nd-anchor'))?.contents === 'Verify Route D before release', 'the XFDF changes the native parent note');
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
      await until(() => evaluate('window.__mokrewReviewExports.length === 2'), 'the desktop exports only the selected page');
      const second = (await evaluate('window.__mokrewReviewExports'))[1].text;
      assert.match(second, /<line page="1"[^>]+name="nd-route"/u);
      assert.match(second, /<gesture>90,200;124,233;163,215<\/gesture>/u);
      assert.doesNotMatch(second, /<\w+ page="0"|name="nd-anchor"/u);
      await evaluate('window.__mokrewRestoreReviewDownload()');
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
      assert.deepEqual(readFileSync(join(project, base)), originalBytes);
      assert.deepEqual(readFileSync(join(project, revision)), revisionBytes);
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
      await hit('write corrected text into the native PDF', scanButton('写入可搜索文字层'));
      const id = await activeDocument();
      const search = async query => (await host.runtime.dispatch('document.preview',{id, view:'search', query})).content.matches;
      await until(async () => (await search('RIVER-DELTA'))[0]?.source === 'ocr', 'native PDF search sees the corrected text');
      const projected = (await host.runtime.dispatch('document.preview',{id,page:2})).content.pages[0];
      const authored = projected.textItems.find(line => line.text === corrected);
      assert.equal(authored.glyphOutlineStatus, 'not-painted');
      assert.ok(authored.y > 745 && authored.y < 770);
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
      await toggleMax(false);
      await resize(1280, 900);
    }

  }

  if (checklist || pdfLegacyChecklist && pdfLegacyScope === '1') {
    // Convert one real OCR selection to visible editable PDF content.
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
      const id = await activeDocument();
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
      await choose(1,115,326);
      const before = await status();
      await hit('preview redaction on the temporary rendered page', control('预览遮盖外观'));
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
      passed('PDF-E225');
      await toggleMax(false);
      await resize(1280, 900);
    }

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
      await evaluate(`(() => {
        const byName = [...document.querySelectorAll(${JSON.stringify(field('attachment'))})];
        const privateFile = byName.find(item => item.closest('label').textContent.includes('inspection-private.txt'));
        if (!privateFile.closest('label').textContent.includes('inspection-linked.txt')) throw new Error('Shared attachment alias missing');
        privateFile.click();
        ${ui(field('metadata') + '[value="PrivateMemo"]')}.click();
        ${ui(field('xmp'))}.click();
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
      const opened = await host.runtime.dispatch('document.open',{workspace:workspace.id,path});
      const content = (await host.runtime.dispatch('document.preview',{id:opened.id,page:2})).content;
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
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS,report.filename),output);
      passed('PDF-E231','PDF-E232','PDF-E233','PDF-E273');
      await toggleMax(false);
      await resize(1280,900);
    }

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
        const reopened = await host.runtime.dispatch('document.open',{workspace:workspace.id,path});
        for (const query of sample.secrets) {
          const result = await host.runtime.dispatch('document.preview',{id:reopened.id,view:'search',query});
          assert.equal(result.content.matches.length,0,query);
        }
        const publicText = await host.runtime.dispatch('document.preview',{id:reopened.id,view:'search',query:sample.public});
        assert.ok(publicText.content.matches.length);
        assert.equal((await host.runtime.dispatch('document.status',{id})).revision,before.revision);
        assert.deepEqual(readFileSync(join(project,sample.name)),original);
        if (process.env.MOKREW_TEST_SCREENSHOTS) copyFileSync(path,join(process.env.MOKREW_TEST_SCREENSHOTS,report.filename));
        await toggleMax(false);
      }
      await evaluate('window.mokrewRestoreRedactionDownload()');
      passed('PDF-E226','PDF-E227','PDF-E228','PDF-E229','PDF-E230');
      await resize(1280,900);
    }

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
      await hit('reopen widget appearance in edit mode', 'button.document-mode[aria-label="编辑"]');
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
      async function saveCopy(file, unlock) {
        await setField(field('input','签名证书密码'), unlock);
        await hit('choose a new signed file location', signing + ' ' + action('保存签名副本') + ':not(:disabled)');
        await chooseDirectory();
        await evaluate(`(() => {
          const name = ${pathPicker}.querySelector('.path-picker-details input');
          name.value = ${JSON.stringify(file)};
          name.dispatchEvent(new Event('input', { bubbles:true }));
          ${pathPicker}.querySelector('.path-picker-accept').click();
        })()`);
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
      const certified = await saveCopy(signedName, 'fixture-30-only');
      assert.ok(certified.subarray(0, base.length).equals(base));
      await openSigning();
      assert.deepEqual(await evaluate(`[...${ui(field('select','签名类型'))}.options].map(item => item.value)`), ['approval']);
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
          const measure = ({data,width}) => {
            let blue = 0, red = 0, contrast = 0;
            for (let i = 0; i < data.length; i += 4) {
              const [r,g,b] = [data[i],data[i+1],data[i+2]];
              if (b > Math.max(r,g) + 30 && Math.min(r,g) < 190) blue++;
              if (r > Math.max(g,b) + 30 && Math.min(g,b) < 190) red++;
              if (i % (width*4)) contrast += Math.abs(g - data[i-3]);
            }
            return {blue,red,contrast};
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
      await filter('锐化强度', '80');
      const sharpen = await scanMetrics('preview raster sharpening');
      assert.ok(sharpen.difference > 100 && sharpen.afterInk.contrast > sharpen.beforeInk.contrast);
      passed('PDF-E197');
      await closeScan();
      await filter('锐化强度', '0');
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
        await until(() => existsSync(downloadPath), 'image archive is downloaded to the designated test directory', 30000);
        await until(() => evaluate(`${ui(status)}?.textContent === '已导出 2 张图像'`), 'export reports both selected images');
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
      await filter('锐化强度', '45');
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
        assert.ok(png.readUInt32BE(16) > png.readUInt32BE(20), 'each exported page shows its saved rotation');
      }
      assert.notDeepEqual(rendered['page-1-job-1.png'], rendered['page-3-job-2.png']);
      passed('PDF-E210','PDF-E220');
      await call('Page.setDownloadBehavior', { behavior: 'default' });
      await shot('checklist-pdf-scan-range-export');
      await toggleMax(false);
      await resize(1280, 900);
    }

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
      await hit('choose the local XFDF data file', 'button[aria-label="导入表单数据"]');
      await waitForFolder(project);
      const xfdfRow = pickerRow(join(project, 'pdf-17-field-import.xfdf'));
      await until(() => evaluate(`Boolean(${xfdfRow})`), 'path picker lists the actual XFDF sample');
      await evaluate(`${xfdfRow}.click(); ${pickerButton('确认')}.click()`);
      await until(() => evaluate(`!${pathPicker}`), 'the selected XFDF data file is imported');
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
        await hit('select items for flattening', `button[aria-label="${label}"]`);
        await evaluate(`(() => {
          const form = ${ui('.form-popover form')};
          const chosen = ${JSON.stringify(names)};
          const matches = Array.from(form.querySelectorAll('.office-flatten-option')).filter(label => chosen.includes(label.textContent));
          if (matches.length !== chosen.length) throw new Error('Flattening selection does not match the native labels');
          for (const label of matches) label.querySelector('input').click();
          form.requestSubmit();
        })()`);
        await waitForForm();
      }
      await flatten('展平字段', ['manifest', 'sealed', 'intake.manifestRef']);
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
      await click('button.document-mode[aria-label="编辑"]');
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
  let desktopPeerTurn;
  let approvalToolCalls = 0;
  let continueThought;
  let finishReply;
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
        const completed = last.role === 'tool' || !input.tools;
        if (!completed && last.content === keepPeerRunning) {
          response.writeHead(200, { 'content-type': 'text/event-stream' });
          response.flushHeaders();
          return;
        }
        const path = last.content === 'Approve the shared desktop file.' ? sharedApprovalFile : privateApprovalFile;
        const operation = last.content === stopDesktopPeer
          ? { name: 'session_stop', arguments: JSON.stringify({ session: secondChat.id, turnId: desktopPeerTurn }) }
          : { name: 'file_write', arguments: JSON.stringify({ path, content: 'Authorized by the desktop fixture.' }) };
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
    request.resume();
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
  const thought = 'document.querySelector(".assistant-thought")';
  await until(() => evaluate(`${thought}?.hasAttribute('data-live')
    && ${thought}.querySelector('.assistant-thought-viewport').textContent === ${JSON.stringify(firstThought)}
    && ${thought}.querySelector('.assistant-thought-expand').hidden`), 'short reasoning is visible without an expand button');
  await setPermission('完全', 'full');
  assert.equal((await host.runtime.dispatch('session.show', { id: firstChat.id })).permissionMode, 'full');
  assert.equal((await host.runtime.dispatch('session.show', { id: secondChat.id })).permissionMode, 'read-only');
  continueThought();
  await until(() => evaluate(`${thought}?.hasAttribute('data-live') && !${thought}.hasAttribute('data-expanded')
    && ${thought}.querySelector('.assistant-thought-viewport').clientHeight === 112
    && ${thought}.querySelector('.assistant-thought-viewport').textContent === ${JSON.stringify(thoughtText)}
    && !${thought}.querySelector('.assistant-thought-expand').hidden
    && !document.querySelector('.messages .response')`), 'the installed app displays live reasoning in a compact preview');
  const scrollbar = await evaluate(`(() => {
    const view = ${thought}.querySelector('.assistant-thought-viewport');
    const bar = getComputedStyle(view, '::-webkit-scrollbar');
    const thumb = getComputedStyle(view, '::-webkit-scrollbar-thumb');
    return { overflow: view.scrollHeight > view.clientHeight, gutter: view.offsetWidth - view.clientWidth,
      width: bar.width, inset: thumb.borderTopWidth, clip: thumb.backgroundClip };
  })()`);
  assert.ok(scrollbar.overflow && [0, 10].includes(scrollbar.gutter) && scrollbar.width === '10px'
    && ['2px', '3px'].includes(scrollbar.inset) && scrollbar.clip === 'padding-box',
  'the packaged conversation uses the thin scrollbar: ' + JSON.stringify(scrollbar));
  await shot('reasoning-live-collapsed');
  const toggleThought = () => evaluate(`${thought}.querySelector('.assistant-thought-expand').click()`);
  await toggleThought();
  assert.equal(await evaluate(`${thought}.querySelector('.assistant-thought-viewport').clientHeight`), 240);
  await toggleThought();
  finishReply();
  await until(() => evaluate(`!${thought}?.hasAttribute('data-expanded') && !${thought}?.hasAttribute('data-live')
    && document.querySelector('.response')?.textContent === ${JSON.stringify(replyText)}`), 'completed reply keeps its reasoning folded');
  await until(() => evaluate(`document.querySelector('.user-row > .user-bubble')?.textContent === 'Test live desktop reasoning'
    && document.querySelector('.response + .turn-actions')?.querySelectorAll('button').length === 2`),
    'the packaged app shows separated user controls and whole-turn copy actions');
  await toggleThought();
  assert.equal(await evaluate(`${thought}.querySelector('.assistant-thought-viewport').textContent`), thoughtText);
  await selectChat(secondChat.id);
  assert.equal(await currentPermission(), 'read-only');
  await selectChat(firstChat.id);
  assert.equal(await currentPermission(), 'full');
  await setPermission('只读', 'read-only');
  assert.equal((await host.runtime.dispatch('session.show', { id: firstChat.id })).permissionMode, 'read-only');
  console.log('Desktop verified workspace draft permission choices and switching a running chat without affecting another chat');

  await host.runtime.dispatch('provider.set', { id: 'desktop-approval', protocol: 'openai-chat',
    url: 'http://127.0.0.1:' + modelServer.address().port + '/approval/v1' });
  await host.runtime.dispatch('model.use', { session: firstChat.id, modelId: 'desktop-approval' });
  await setPermission('授权', 'approval');
  assert.equal((await host.runtime.dispatch('session.show', { id: firstChat.id })).permissionMode, 'approval');
  assert.equal((await host.runtime.dispatch('session.show', { id: secondChat.id })).permissionMode, 'read-only');
  const approvalCard = '[data-approval-card]:not([hidden])';
  const approvalComposer = '.composer textarea';
  const approvalTarget = approvalCard + ' select[name=target]';
  const approvalScope = approvalCard + ' select[name=scope]';
  async function verifyDesktopApproval(text, path, target, scope) {
    const request = await host.runtime.dispatch('message.send', { session: firstChat.id, text });
    await until(() => evaluate(`Boolean(${ui(approvalCard)}) && ${ui(approvalComposer)}.disabled`), 'approval card blocks the composer');
    assert.equal(existsSync(path), false);
    assert.equal(await evaluate(`${ui(approvalComposer)}.value`), desktopApprovalDraft);
    assert.ok(await evaluate(`${ui(approvalCard)}.textContent.includes(${JSON.stringify(basename(path))})`), 'the card presents the requested file');
    assert.deepEqual(await evaluate(`[${ui(approvalTarget)}.value, ${ui(approvalScope)}.value]`), ['file', 'session']);
    assert.ok(await evaluate(`(() => {
      const card = ${ui(approvalCard)}.getBoundingClientRect();
      const timeline = ${ui('.session .timeline')}.getBoundingClientRect();
      const composer = ${ui('.composer')}.getBoundingClientRect();
      return card.top < timeline.bottom && card.bottom > composer.top && card.bottom < composer.bottom;
    })()`), 'the card spans the bottom of the conversation and the top of the composer');
    await valueOf(approvalTarget, target);
    await valueOf(approvalScope, scope);
    await shot('approval-card-' + scope);
    const allow = approvalCard + ' button[data-approval-allow]:not(:disabled)';
    if (scope === 'session') {
      const dock = `${ui('.session[data-approval-pending]')}.closest('.dock')`;
      const height = await evaluate(`(() => { const dock = ${dock}; const height = dock.style.height; dock.style.height = '156px'; return height })()`);
      try {
        await until(() => evaluate(`(() => {
          const card = ${ui(approvalCard)}.getBoundingClientRect();
          const session = ${ui('.session[data-approval-pending]')}.getBoundingClientRect();
          return session.height < 150 && card.top >= session.top && card.bottom <= session.bottom;
        })()`), 'the approval card fits a shallow session Dock');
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
  await setPermission('完全', 'full');
  const requestToStop = await host.runtime.dispatch('message.send', { session: firstChat.id, text: stopDesktopPeer });
  await until(() => evaluate(`${ui(approvalCard)}?.textContent.includes('确认停止其他会话')`), 'peer stop requests one-time confirmation in Full mode');
  assert.ok(await evaluate(`${ui(approvalCard)}.textContent.includes(${JSON.stringify(workspace.name + ' · ' + secondChat.name)})`));
  assert.equal(await evaluate(`${ui(approvalCard)}.querySelectorAll('.session-approval-select:not([hidden])').length`), 0);
  assert.equal(host.runtime.sessions.status(peerRequest.requestId).turn.status, 'running');
  await mouseClick(approvalCard + ' button[data-approval-allow]');
  const stopped = await host.runtime.dispatch('message.wait', { requestId: requestToStop.requestId }, AbortSignal.timeout(12_000));
  assert.equal(stopped.turn.steps.flatMap(step => step.tools ?? [])[0].result.value.stopped, true);
  assert.equal(host.runtime.sessions.status(peerRequest.requestId).turn.status, 'stopped');
  assert.deepEqual(host.runtime.snapshot().approvals, approvalRules);
  await setPermission('授权', 'approval');
  console.log('Desktop verified explicit one-time confirmation for stopping an independent chat');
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
  console.log('Desktop verified the overlaid authorization card, draft lock, both scopes, shared tree, and revocation');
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
  rmSync(directory, { recursive: true, force: true });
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
