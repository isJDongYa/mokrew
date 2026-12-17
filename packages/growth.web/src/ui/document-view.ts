import { openSheetFormulaSteps } from './sheet-formula-steps.js';
import type { ConversationReference, OfficeAnchor } from '@mokrew/contracts/references';
import { openSheetSpelling, type SpellingPage } from './sheet-spelling.js';
import { openSheetSolver, type SheetSolverPlan } from './sheet-solver.js';
import { openSheetWhatIf } from './sheet-what-if.js';
import { openSheetFormulaGroup } from './sheet-formula-group.js';
import type { WorkbookXmlMap, WorkbookXmlValueCommand } from '@mokrew/contracts/spreadsheet-package';
import type { WordRevisionRange } from '@mokrew/document/docx/revision-selection';
import { sheetAddress, sheetColumn } from '@mokrew/document/sheet-layout';
import { officeSourceVersionViews, pdfSaveConflictCode, pptxSaveConflictCode, wordSaveConflictCode, xlsxSaveConflictCode } from '@mokrew/contracts/document-version';
import type { DocumentEntry } from '@mokrew/growth.documents/documents';
import { toolOwnerArgs } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, cursor, element, icon, input, updateIconButton, type MenuAction } from './dom.js';
import { invoke } from './panels.js';
import { openPathPicker } from './path-picker.js';
import { createOfficeRibbon, OfficeTools, officeLabel } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import { navigationItem } from './office-workbench.js';
import type { OfficeDisplay, OfficeFile, OfficeView, PdfSelection, SheetSelection, SheetSelectionEdit, SheetFillEdit, WordSelection } from './office-workbench.js';
import { wordRibbon } from './office-word.js';
import { isWordTextEditable, wordSelectionFormatBar, wordTextFormatMenu, type WordFormatRange } from './word-format-controls.js';
import { createWordCopySelection, readWordClipboard, setWordClipboardStyle, wordClipboardEvent, wordClipboardMarkup, wordPasteCommands } from './word-clipboard.js';
import type { WordClipboardData, WordClipboardStyle, WordPasteMode } from './word-clipboard.js';
import { openSheetFindReplace } from './sheet-find-replace.js';
import { openSheetSmartFill } from './sheet-smart-fill.js';
import type { SheetFindHit } from './sheet-find-replace.js';
import { openWordAdvancedFind, wordFindFormatting, wordFindMatches } from './word-advanced-find.js';
import type { WordFindGroup, WordFindHit } from './word-advanced-find.js';
import { paintWordDropCaps, paintWordEastAsianLayout, wordVerticalParagraph } from './word/render/word-typography-layout.js';
import { createWordPairedView } from './word-paired-view.js';
import { createWordComments } from './word-comments.js';
import { wordReadingOrder } from './word-reading-order.js';
import { countWordText, findWordText, plainWordSelection, revealWordOutline, showWordCount, wordOutlineFlow, wordReaderThumbnails } from './word-reading-tools.js';
import { openWordComparison } from './word-compare-dialog.js';
import { confirmOfficeDraftRestore, openOfficeFileVersions, saveOfficeVersionCopy } from './word-file-versions.js';
import type { WordSourceVersions } from '@mokrew/contracts/document-version';
import { openWordConformanceDialog } from './word-conformance-dialog.js';
import type { WordComparison } from './word-compare-dialog.js';
import { createWordReview } from './word-review.js';
import { createWordReviewAssistance } from './word-review-assistance.js';
import { correctWordOnInput, openWordAutoCorrect, wordProofingLanguage, wordProofingLocale, wordProofingRange } from './word-proofing.js';
import { wordAuxiliaryProperties } from './word-package-info.js';
import { openOfficeSchemaValidation } from './word-schema-dialog.js';
import { renderWordEmbeddedObject } from './word-embedded-object.js';
import { renderWordInk } from './word-ink.js';
import { wordColumnResize } from './word-column-resize.js';
import { wordTableContextActions } from './word-table-tools.js';
import { showWordSelectionSlides, wordSelectionSlides } from './word-presentation-preview.js';
import { renderWordVmlShape } from './word-vml-shape.js';
import { openOfficeCustomProperties, openWordDocumentInspection } from './word-document-inspection.js';
import { sheetRibbon } from './office-sheet.js';
import { clearSheetSelection, sheetCellMenu, sheetQuickFormat, sheetSelectionStyle } from './sheet-edit-controls.js';
import { openWorkbookPackageInspection } from './workbook-package-inspection.js';
import { openPresentationPackageInspection } from './presentation-package-inspection.js';
import { composeSlideComment, mountSlideComments } from './slide-comments.js';
import type { SlideCommentTarget } from './slide-comments.js';
import { openWorkbookSourceCompatibility } from './workbook-source-compatibility.js';
import type { SheetAuditAction } from './office-sheet.js';
import { slideNotes, slidesRibbon } from './office-slides.js';
import type { SlideContextControls } from './office-slides.js';
import { openSlideCompanion, openSlideSorter } from './slide-workbench-views.js';
import { playSlideTransition, previewPullUsesPreviousSlide } from './slide-transition-player.js';
import { playSlideEffect, slideEffectDuration, supportedSlideEffect } from './slide-animation-playback.js';
import { mountSlideAnimationMarkers, mountSlideAnimationPane } from './slide-animation-pane.js';
import { mountSlideMediaPlayback } from './office-slide-media.js';
import { mountSlidePathPoints } from './slide-path-point-controls.js';
import { mountSlideConnectorHandles } from './slide-connector-controls.js';
import { mountSlidePresenter, selectSlideAudience } from './slide-presenter.js';
import type { SlideAudience } from './slide-presenter.js';
import { mountSlideInk, slideInkCommand } from './slide-ink.js';
import type { SlidePointerTool, SlideStroke } from './slide-ink.js';
import { openSlideCapture, showSlideOcr } from './slide-capture.js';
import { slideReadingText, slideSpelling } from './slide-review.js';
import { exportSlideVideo } from './slide-video.js';
import { openSlideTimingInspection } from './slide-timing-inspection.js';
import { mountSlideAdjustmentHandles, mountSlideCanvasSelection, mountSlideDrawingTool, mountSlideGeometry, mountSlideObjectList, mountSlideReadingOrder, mountSlideResizeHandles, slideSelectionRoots, slideTargets } from './slide-canvas-controls.js';
import type { SlideDrawingTool, SlideInspector } from './slide-canvas-controls.js';
import { mountSlideGuides, mountSlideMove, mountSlideRotate } from './slide-canvas-geometry.js';
import { mountSlideTableResize } from './slide-table-resize.js';
import { startSlidePictureCrop } from './slide-picture-crop.js';
import { mountSlideRulers } from './slide-ruler.js';
import { configureSlideTextBox, fitSlideTextBox, observeSlideTextLayout, slideNumberLabel } from './slide-text-layout.js';
import { prepareSlideTabs, type SlideTabLayout } from './slide-tabs.js';
import { slideShapeGeometry } from './slide-shape-geometry.js';
import { slideWordArt } from './slide-word-art.js';
import { slideVmlClipRegion } from './slide-vml-clip.js';
import { paintSlideText, waitForSlideTextPaint } from './slide-text-paint.js';
import { mountSlideTextScene, paintSlideTextEffects } from './slide-text-effects.js';
import { renderSlidePictureEffects, slidePictureNeedsRaster } from './slide-picture-effects.js';
import { mountPptxDrawing3d } from './pptx-drawing-3d.js';
import { mountPptxDrawingShapeEffects, mountPptxPictureShapeEffects } from './pptx-picture-shape-effects.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { exportSlideObjectImage, slidePictureResources, slideSvgFile } from './slide-picture-resources.js';
import { openPptxDependencyBundle } from './pptx-dependency-bundle.js';
import { openPptxPictureBackgroundPreview } from './pptx-picture-background.js';
import { decodePictureData } from './pptx-picture-batch.js';
import type { PictureExportSettings } from './pptx-picture-batch.js';
import { slideSvgPaintTargets } from './slide-svg-paint.js';
import type { SlideSvgPaint } from './slide-svg-paint.js';
import { mountSlideNavigation, slideTitle } from './slide-navigation.js';
import type { SlidePageSelection } from './slide-navigation.js';
import { mountSlideMasterView, slideMasterRibbon } from './slide-master-view.js';
import type { SlideMasterSelection } from './slide-master-view.js';
import { openSlideNotesPage, openSlidePrintPreview } from './slide-print-view.js';
import { showPdfProfileInspection } from './pdf-profile-inspection.js';
import { pdfProofableOutputIntent, showPdfOutputProof } from './pdf-output-proof.js';
import { showPdfProcessScreenProof } from './pdf-process-screen-proof.js';
import { PdfWorkQueue, pdfWorkFor, type PdfWork } from './pdf-work-queue.js';
import { showPdfCleanCopy } from './pdf-clean-copy.js';
import { createPdfSearchPane, type PdfSearchResults } from './pdf-search-pane.js';
import { openPdfFindReplace } from './pdf-find-replace.js';
import type { PdfReplacementMatch } from './pdf-find-replace.js';
import { showPdfImageReplacement, type PdfImageFit } from './pdf-image-replacement.js';
import { showPdfAnnotationImport, showPdfAnnotationExport, type PdfAnnotationImportPreview } from './pdf-annotation-import.js';
import { showPdfFastWebCopy } from './pdf-fast-web-copy.js';
import { showPdfConformanceCopy } from './pdf-conformance-copy.js';
import { showPdfTextBlockLayout } from './pdf-text-block-layout.js';
import { showPdfResourceCleanup } from './pdf-resource-cleanup.js';
import type { PdfCleanCopyOptions } from './pdf-clean-copy.js';
import { showPdfRedactionPreview, showPdfRedactedCopy } from './office-pdf-redaction.js';
import type { PdfRedactionMark } from './office-pdf-redaction.js';
import { pdfRedactedCopyProof, rememberPdfRedactedCopy } from './office-pdf-redaction.js';
import { showPdfFormImport, type PdfFormImportPreview } from './pdf-form-import-preview.js';
import { createPdfContext } from './pdf-context.js';
import { pdfRibbon } from './office-pdf.js';
import { pdfEditableAnnotation } from './office-pdf-annotations.js';
import { showPdfSpecialAnnotations } from './office-pdf-catalog.js';
import { mountPdfAttachments } from './pdf-attachments.js';
import { showPdfPptxConversion } from './pdf-pptx-conversion.js';
import { showPdfDocxConversion } from './pdf-docx-conversion.js';
import { showPdfXlsxConversion } from './pdf-xlsx-conversion.js';
import { detachPdfOutput, mountPdfPrintLayout, type PdfPrintSource } from './pdf-print-layout.js';
import { showPdfFillPlacement } from './pdf-fill-placement.js';
import { showPdfFieldEditor } from './pdf-field-editor.js';
import { pdfObjectProperties } from './pdf-object-properties.js';
import { pdfNativeEditNotice } from './pdf-inline-text.js';
import { mountPdfObjectPanel } from './pdf-object-panel.js';
import { showPdfSignatures } from './pdf-signatures.js';
import { openPdfSigning } from './pdf-signing.js';
import { showPdfSignatureAppearance } from './pdf-signature-appearance.js';
import { openPdfProtection, openOfficePackageProtection, requestDocumentPassword } from './pdf-protection.js';
import { pptxModifyPasswordRequiredCode } from '@mokrew/contracts/presentation-protection';
import type { PdfReadAccess } from '@mokrew/contracts/document-engine';
import { mountPdfFormFields, orderPdfFormFields } from './pdf-form-controls.js';
import { renderOfficeChart } from './office-chart.js';
import { renderWordChart } from './word-chart.js';
import { renderWordDiagram, renderWordShapeGroup } from './word-diagram.js';
import { renderWordShape } from './word-shape-geometry.js';
import { wordCanGroup, wordGroupSelection } from './word-grouping.js';
import { renderWordTextBox, wordTextBoxFlows } from './word-text-box.js';
import { exportSheetPrintPdf, exportSheetSelectionImage, officeArchive, printOfficePages } from './office-print.js';
import type { PrintablePage } from './office-print.js';
import { renderSheetPaper, resolveSheetPaper } from './sheet-print-view.js';
import { captureSheetCamera, type SheetCameraPage } from './sheet-camera.js';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { openSheetFormulaFreeze } from './sheet-formula-freeze.js';
import { openSheetNumberFormat } from './sheet-number-format.js';
import { openSheetCellFormat } from './sheet-cell-format.js';
import { parseSheetDateEntry, type SheetDateOrder } from './sheet-date-entry.js';
import { createSheetClipboard } from './sheet-clipboard.js';
import type { SheetLayout } from '@mokrew/document/sheet-layout';
import { openSheetDataValidation, promptSheetValidation } from './sheet-validation.js';
import type { SheetValidationRule } from './sheet-validation.js';
import { openSheetDataTool } from './sheet-data-tools.js';
import { openSheetWorkbookSplit } from './sheet-workbook-split.js';
import { openSheetRecordForm } from './sheet-record-form.js';
import { openSheetAnalysisTool } from './sheet-analysis-tools.js';
import { openSheetPivot } from './sheet-pivot-tool.js';
import { openSheetPivotFields } from './sheet-pivot-fields.js';
import { openPivotSlicerInsertion } from './sheet-pivot-slicer-editor.js';
import { createSheetRtdFeed } from './sheet-rtd-feed.js';
import { openSheetPivotDetails } from './sheet-pivot-details.js';
import { openSheetRevisionHistory } from './sheet-revision-history.js';
import { openSheetReview } from './sheet-review.js';
import type { SheetReviewRequest } from './sheet-review.js';
import type { Anchor } from './dom.js';
import { openSheetConditionalFormatting } from './sheet-conditional-format.js';
import type { SheetConditionalRule } from './sheet-conditional-format.js';
import { inlineText, replaceRunText, textReplacement } from './document-inline.js';
import { mountDocumentPages } from './document-pages.js';
import type { Panel } from './panels.js';
import { showPdfEmbeddedFont } from './pdf-embedded-font.js';
import { mountPdfReader, renderPdfPrintPage } from './pdf-reader.js';
import type { PdfCanvasTool, PdfViewLocation } from './pdf-reader.js';
import type { PdfTextMarkup } from './pdf-text-markup.js';
import { enablePdfPageReorder } from './pdf-page-reorder.js';
import { mountPdfReview, pdfReviewAnnotations } from './pdf-review-panel.js';
import type { PdfReviewDisplay } from './pdf-review-panel.js';
import { showPdfBatchOutput, pdfRangeCaption } from './pdf-batch-output.js';
import { createPdfOcrPanel, pdfPageRange, showPdfRegionText } from './pdf-ocr-panel.js';
import { showPdfPageImportPreview } from './pdf-page-import-preview.js';
import type { PdfPageImportPreview } from './pdf-page-import-preview.js';
import type { PdfOcrBox, PdfOcrResult } from './pdf-ocr-panel.js';
import { showPdfImageOutput } from './pdf-image-output.js';
import { createPdfScanPanel } from './pdf-scan-panel.js';
import type { ScanExport, ScanPrepared, ScanPreview } from './pdf-scan-panel.js';
import { openPdfComparison } from './pdf-compare-dialog.js';
import type { PdfComparison } from './pdf-compare-dialog.js';
import { openPdfScanComposer } from './pdf-scan-composer.js';
import { mountSheetView, type SheetGestureFill, type SheetRangeTransfer, type SheetViewAnchor } from './sheet-view.js';
import { createSheetCompanion } from './sheet-companion.js';
import type { SheetTrace } from './sheet-view.js';
import type { Workbench } from './web.js';
import { wordPages } from './word/render/word-pages.js';
import { isWordFillControl, openWordProtectedControl } from './word-control-design.js';
import { createWordMailMerge, type WordMailMerge } from './word-mail-merge.js';
import { readWordFieldProfile } from './word-field-profile.js';
import { settleWordPagination, wordFieldPagination } from './word/render/word-field-pagination.js';
import { wordPageWindow } from './word-page-window.js';
import { wordRulers } from './word-ruler.js';
import { openWordPrintPreview } from './word-print-view.js';
import type { WordFloatingFrame } from './word/render/word-floating-layout.js';
import { prepareWordFloatingTable } from './word/render/word-floating-table.js';
import { renderWordWatermark } from './word-watermark.js';
import { renderWordPicture, wordPictureCrop } from './word-picture.js';
import { openWordPageStory, wordPageStoryTarget } from './word-page-story.js';
import type { WordPageStory } from './word-page-story.js';
import { wordFragmentEnd, wordFragmentStart, wordSourceOffset, wordTextPoint } from './word/render/word-paragraph-flow.js';
import { decorateWordRun } from './word-run-decoration.js';
import { renderWordListMarker, selectedWordListRange } from './word-list-marker.js';
import { wordTableCellContent, wordTableGap, wordTableSize } from './word-table-appearance.js';
import { resolveWordTableBorders } from './word-table-borders.js';
import type { WordTableCellBorderSource } from './word-table-borders.js';
import { paintWordCellRange, wordCell, wordCellRange, wordTableMetrics } from './word-table-selection.js';
import { paintWordShading, prepareWordParagraphSurface } from './word/render/word-paragraph-surface.js';
import { layoutWordTabs, prepareWordTabs } from './word/render/word-tabs.js';
import { renderWordMath, wordMathFont, wordMathNode, wordMathSlot } from './word-math.js';
import { wordEquationModes } from './word-equation-mode.js';
import type { WordEquationAddress } from './word-equation-mode.js';
import { missingWordFonts, paintWordRunFonts, readWordTypography, wordFontFamily } from './word-typography.js';
import type { WordTypography } from './word-typography.js';
import { paintSlideTypeface, readSlideTypography } from './slide-typography.js';
import type { SlideTypography } from './slide-typography.js';
import { slideTableAppearance } from './slide-table-appearance.js';
import { exportSlideBackgroundImage, paintSlideBackground, slidePaintCss, waitForSlideBackgrounds } from './slide-background.js';
import { slideNotesDocument } from './slide-notes-document.js';
import { mountSlideNotesPane } from './slide-notes-pane.js';

type View = Omit<DocumentEntry, 'history' | 'password' | 'modifyPasswordCredential' | 'pending' | 'peerDiskVersion'> & { dirty: boolean; canUndo: boolean; canRedo: boolean;
  sourceState?: 'missing' | 'changed';
  astRevision?: number;
  peerChanges?: { drafts: number; saved: boolean } };
type Fields = Record<string, unknown>;
const obj = (value: unknown): Fields => value && typeof value === 'object' && !Array.isArray(value) ? value as Fields : {};
const list = (value: unknown): Fields[] => Array.isArray(value) ? value.map(obj) : [];
const number = (v: unknown) => typeof v === 'number' && Number.isFinite(v) ? v : 0;
const text = (v: unknown): string => typeof v === 'string' ? v : (typeof v === 'number' || typeof v === 'boolean') ? String(v) : '';
const color = (value: unknown) => {
  const properties = obj(value);
  const hex = text(value) || text(properties.rgb ?? properties.hex ?? properties.resolved ?? properties.value ?? properties.color);
  return /^#?[0-9A-F]{6}$/i.test(hex) ? '#' + hex.replace(/^#/, '') : '';
};
const points = (value: unknown): string => typeof value === 'number' && Number.isFinite(value) ? value + 'pt' : '';
type WordRender = { word: Fields; markup: boolean; printing: boolean; deferredImages: boolean; floats: Map<string, WordFloatingFrame>;
  textBoxFlows: ReturnType<typeof wordTextBoxFlows>; webLayout?: boolean };

function officeLinkTarget(value: string): string | undefined {
  try {
    const url = new URL(value);
    if (['http:', 'https:', 'mailto:'].includes(url.protocol)) return url.href;
  } catch { /* Only absolute links can be opened. */ }
}

function applySlideParagraphStyle(line: HTMLElement, paragraph: Fields, pointSize: (value: number) => string, textFit = false): void {
  const align = text(paragraph.align ?? paragraph.alignment);
  if (['left', 'right', 'center', 'justify'].includes(align)) line.style.textAlign = align;
  if (['justify-low', 'distributed', 'thai-distributed'].includes(align)) line.style.textAlign = 'justify';
  if (align === 'distributed' || align === 'thai-distributed') line.style.textAlignLast = 'justify';
  if (paragraph.rightToLeft === true || paragraph.rightToLeft === false) line.dir = paragraph.rightToLeft ? 'rtl' : 'ltr';
  if (paragraph.eastAsianLineBreak === false) line.style.wordBreak = 'keep-all';
  else line.style.lineBreak = 'strict';
  if (paragraph.latinLineBreak === true) line.style.overflowWrap = 'anywhere';
  if (paragraph.hangingPunctuation === true) line.style.setProperty('hanging-punctuation', 'allow-end');
  const defaults = obj(paragraph.defaultRunProperties);
  const language = text(defaults.language) || list(paragraph.runs).map(run => text(run.language)).find(Boolean);
  if (language) line.lang = language;
  const lineFont = list(paragraph.runs).reduce((largest, run) => Math.max(largest, number(run.fontSize ?? defaults.fontSize)),
    number(defaults.fontSize));
  if (lineFont) line.style.fontSize = pointSize(lineFont);
  const spacing = obj(paragraph.lineSpacing);
  const height = spacing.kind === 'percent' ? String(number(spacing.value) / 100)
    : spacing.kind === 'points' ? pointSize(number(spacing.value)) : '';
  if (height) line.style.lineHeight = textFit ? 'calc(' + height + ' * var(--slide-line-scale, 1))' : height;
  const before = obj(paragraph.spaceBefore);
  const after = obj(paragraph.spaceAfter);
  if (before.kind === 'points') line.style.marginBlockStart = pointSize(number(before.value));
  if (after.kind === 'points') line.style.marginBlockEnd = pointSize(number(after.value));
}

function applySlideRunStyle(segment: HTMLElement, run: Fields, defaults: Fields, pointSize: (value: number) => string,
  typography?: SlideTypography, resource?: (id: string) => Promise<string>): void {
  const authored = { ...run, ...obj(run.format), ...obj(run.style) };
  const style = { ...defaults, ...authored };
  if (typeof style.language === 'string') segment.lang = style.language;
  if (typeof style.rightToLeft === 'boolean') {
    segment.dir = style.rightToLeft ? 'rtl' : 'ltr';
    segment.style.unicodeBidi = 'isolate';
  }
  if (typeof style.bold === 'boolean') segment.style.fontWeight = style.bold ? 'bold' : 'normal';
  if (typeof style.italic === 'boolean') segment.style.fontStyle = style.italic ? 'italic' : 'normal';
  const decorations = [];
  if (style.underline && style.underline !== 'none') decorations.push('underline');
  if (style.strike === 'sngStrike' || style.strike === 'dblStrike') decorations.push('line-through');
  if (decorations.length) segment.style.textDecorationLine = decorations.join(' ');
  else if (style.underline === 'none') segment.style.textDecorationLine = 'none';
  if (style.strike === 'dblStrike' || style.underline === 'double') segment.style.textDecorationStyle = 'double';
  const font = text(authored.resolvedFontFamily ?? authored.fontFamily ?? authored.typeface ?? obj(authored.font).latin
    ?? defaults.resolvedFontFamily ?? defaults.fontFamily);
  if (font) paintSlideTypeface(segment,font,typography);
  const fontSize = number(style.fontSize ?? style.fontSizePt);
  const baseline = number(style.baseline);
  if (fontSize > 0) segment.style.fontSize = pointSize(fontSize * (baseline ? .65 : 1));
  else if (baseline) segment.style.fontSize = '.65em';
  if (baseline) segment.style.verticalAlign = baseline + '%';
  if (number(style.spacing)) segment.style.letterSpacing = pointSize(number(style.spacing));
  const ink = color(style.color ?? style.fill);
  if (ink) segment.style.color = ink;
  const highlight = color(style.highlight);
  if (highlight) segment.style.backgroundColor = highlight;
  if (resource) paintSlideText(segment, style, pointSize, resource);
  paintSlideTextEffects(segment, style, pointSize);
}

function slideTextNeedsNativeEdit(paragraphs: Fields[]): boolean {
  return paragraphs.some(paragraph => list(paragraph.runs).some(run =>
    run.math || run.field || run.fieldType || run.fieldId || run.hyperlink || run.href || run.break));
}

function wordTableAppearance(node: HTMLElement, source: Fields, fallback: Fields = {}): void {
  const shading = obj(source.shading);
  const fill = color(shading.pattern === 'solid' ? shading.color ?? shading.fill : shading.fill);
  if (fill) node.style.backgroundColor = fill;
  const borders = obj(source.borders);
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const border = obj(borders[side] ?? fallback[side]);
    if (!border.style) continue;
    const stroke = String(border.style);
    if (stroke === 'nil' || stroke === 'none') {
      node.style.setProperty('border-' + side, '0');
      continue;
    }
    const style = stroke === 'double' || stroke === 'triple' ? 'double'
      : stroke.toLowerCase().includes('dash') ? 'dashed' : stroke === 'dotted' ? 'dotted' : 'solid';
    node.style.setProperty('border-' + side, (points(border.size) || '0.5pt') + ' ' + style + ' ' + (color(border.color) || 'currentColor'));
  }
}

type SearchCursor = Pick<Range, 'endContainer' | 'endOffset'>;
type WordHistorySelection = WordRevisionRange & { backward?: boolean };
type PdfNavigationSection = 'thumbnails' | 'bookmarks' | 'attachments' | 'layers';
// Switching editor tabs unmounts the previous panel. Keep projections only while that tab and revision are alive.
const pdfTabViews=new WeakMap<Tab,{
  id:string; revision:View['revision']; mode:View['mode']; ribbon:string; target:PdfSelection; location?:PdfViewLocation;
  filling:boolean; section?:PdfNavigationSection; search?:PdfSearchResults; pendingMatch?:{query:string;index:number};
  pane:ReturnType<ReturnType<typeof createPdfSearchPane>['state']>;
}>();
const officePendingPanels = new WeakMap<Workbench, Map<string, Promise<void>>>();
type WordSelectionChange = { before?: WordHistorySelection; after?: WordHistorySelection };
type WordQuickSelection = {
  range: WordHistorySelection;
  parts: WordFormatRange[];
  plain: string;
  html: string;
  anchor: () => DOMRect | undefined;
};
type SlideTextRange = { slideId: string; shapeId: string; start: number; end: number };
type SlideNativeSelection = { slideId: string; ids: string[]; cell?: string; range?: SlideTextRange };
type SlideSelectionChange = { before?: SlideNativeSelection; after?: SlideNativeSelection };
type WordViewportAnchor = { id: string; offset: number; top: number };
type WordLayout = 'pages' | 'web' | 'outline';

function* wordBodyText(blocks: Fields[]): Generator<string> {
  for (const block of blocks) {
    if (block.type === 'paragraph') yield text(block.text);
    else if (block.type === 'table') {
      for (const row of list(block.rows)) for (const cell of list(row.cells)) yield* wordBodyText(list(cell.blocks));
    } else if (block.type === 'alt-chunk') yield* wordBodyText(list(block.blocks));
  }
}

function documentMatch(root: Node | readonly Node[], query: string, previous?: SearchCursor, exact?: { offset: number; length: number },
  reveal?: (start: Text, end: Text) => void): Range | undefined {
  const chunks: { node: Text; start: number }[] = [];
  let plain = '';
  for (const parent of root instanceof Node ? [root] : root) {
    const walker = window.document.createTreeWalker(parent, NodeFilter.SHOW_TEXT, {
      acceptNode: node => node.parentElement?.closest('button,select,textarea') || !node.textContent
        ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT,
    });
    while (walker.nextNode()) {
      const node = walker.currentNode as Text;
      chunks.push({ node, start: plain.length });
      plain += node.data;
    }
  }
  const matcher = new RegExp(Array.from(query, character => '.*+?^$()[]{}|\\'.includes(character) ? '\\' + character : character).join(''), 'giu');
  const before = previous ? chunks.find(chunk => chunk.node === previous.endContainer) : undefined;
  if (previous && before) matcher.lastIndex = before.start + previous.endOffset;
  if (exact) matcher.lastIndex = exact.offset;
  let found = matcher.exec(plain);
  if (exact && (found?.index !== exact.offset || found?.[0].length !== exact.length)) found = null;
  if (!found && before && !exact) { matcher.lastIndex = 0; found = matcher.exec(plain) }
  if (!found) return undefined;
  const start = chunks.findLast(chunk => chunk.start <= found!.index)!;
  const end = chunks.findLast(chunk => chunk.start < found!.index + found![0].length)!;
  reveal?.(start.node, end.node);
  const range = window.document.createRange();
  range.setStart(start.node, found.index - start.start);
  range.setEnd(end.node, found.index + found[0].length - end.start);
  return range;
}

const slideClipboard = new WeakMap<Workbench, { origin: string; ready: Promise<string> }>();

function pdfSelectionCaption(selection: PdfSelection): Caption | undefined {
  const fields=selection.fieldWidgets?.length ?? 0;
  if (fields>1) return ['已选 '+fields+' 个字段',fields+' fields selected'];
  const blocks=selection.textBlocks?.length ?? 0;
  if (blocks>1) return ['已选 '+blocks+' 个文字块',blocks+' text blocks selected'];
  const count=selection.objects?.length ?? 0;
  if (count>1) return ['已选 ' + count + ' 个对象', count + ' objects selected'];
  if (selection.field) return ['表单字段', 'Form field'];
  if (selection.annotation) {
    if(selection.annotation.subtype==='Link')return ['链接','Link'];
    const flags=number(selection.annotation.flags);
    if (flags & 64) return ['只读批注','Read-only annotation'];
    if (flags & 128) return ['批注已锁定','Locked annotation'];
    if (flags & 512) return ['批注内容已锁定','Annotation contents locked'];
    return ['批注', 'Annotation'];
  }
  if (selection.text) return selection.text.source === 'ocr' ? ['识别文字', 'Recognized text'] : ['原生文字', 'Native text'];
  if (selection.image) return ['图片', 'Image'];
  if (selection.form) return ['复用图形', 'Form XObject'];
  if (selection.path) return ['自由路径','Drawing path'];
  if (selection.selectedArea) return ['区域', 'Area'];
}

export function createDocumentView(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const id = tab.resource!;
  const local = (caption: Caption) => officeLabel(app, caption);
  host.classList.add('document-pane');
  const bar = element('div', 'actions panel-toolbar editor-toolbar document-toolbar');
  const status = element('div', 'editor-status');
  const sourceStatus = element('span', 'editor-source-status');
  sourceStatus.hidden = true;
  sourceStatus.setAttribute('role', 'status');
  let observedPath = tab.path;
  let sourcePending = false;
  let sourceDeferred = false;
  let checking = false;
  app.observeFiles(host, observedPath ? [{ kind: 'file', path: observedPath }] : []);
  const actions = element('div', 'editor-tools');
  const format = element('span', 'document-format');
  const wordPageStatus = element('span', 'word-page-status');
  const wordCountStatus = element('span', 'word-count-status');
  const wordDirtyStatus = element('span', 'word-dirty-status');
  const sheetDirtyStatus = element('span', 'sheet-dirty-status');
  const slideDirtyStatus = element('span', 'slide-dirty-status');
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
  const slideStatusTools = element('div', 'slide-status-tools office-page-tools');
  sheetDirtyStatus.hidden = sheetStatusTools.hidden = slideDirtyStatus.hidden = slideStatusTools.hidden = true;
  slideDirtyStatus.setAttribute('role', 'status');
  sheetDirtyStatus.setAttribute('role', 'status');
  wordDirtyStatus.setAttribute('role', 'status');
  const pdfSearchSource = element('span', 'document-search-source muted');
  pdfSearchSource.setAttribute('role', 'status');
  pdfSearchSource.hidden = true;
  const pdfFindNavigation = element('div','pdf-find-navigation');
  const pdfFindCount = element('span','pdf-find-count');
  pdfFindCount.setAttribute('role','status');
  const pdfPreviousMatch = button(local(['上一处匹配','Previous match']),()=>app.act(()=>stepPdfSearch(find.value,-1)),'chevron-left');
  const pdfNextMatch = button(local(['下一处匹配','Next match']),()=>app.act(()=>stepPdfSearch(find.value,1)),'chevron-right');
  pdfFindNavigation.hidden=true;
  const clearPdfFindButton=button(local(['清除 PDF 查找','Clear PDF search']),()=>{
    clearPdfSearch(true);
    (find.isConnected ? find : pdfFindAnchor)?.focus({preventScroll:true});
  },'x');
  pdfFindNavigation.append(pdfFindCount,pdfPreviousMatch,pdfNextMatch,clearPdfFindButton);
  const ribbon = element('div', 'document-ribbon');
  const reading = element('div', 'panel-toolbar pdf-reading-toolbar document-reading-controls');
  const pageTools = element('div', 'office-page-tools pdf-reading-toolbar');
  const workspace = element('div', 'office-workspace');
  const center = element('div', 'office-center');
  const notes = element('div', 'office-notes');
  notes.id = 'pptx-notes-' + crypto.randomUUID();
  notes.setAttribute('role', 'region');
  notes.setAttribute('aria-label', officeLabel(app, ['讲者备注', 'Speaker notes']));
  const notesPane = mountSlideNotesPane(app, notes, (slideId, paragraphTexts, expectedParagraphTexts) => applyCommand({
    command: { kind: 'presentation.setNotesText', slideId, paragraphTexts, expectedParagraphTexts },
  }));
  const ruler = element('div', 'office-ruler');
  ribbon.hidden = reading.hidden = ruler.hidden = true;
  const documentRoot = element('div', 'document-body');
  const wordCopySelection = createWordCopySelection(app, documentRoot);
  const grouping = wordGroupSelection(documentRoot, active => {
    syncRibbon();
    if (active) officeRibbon.activate('word-shapes');
  });
  const navigation = element('aside', 'office-side office-nav');
  const properties = element('aside', 'office-side office-properties');
  const navContent = element('div', 'office-side-content');
  const pdfBookmarkPane = element('div','office-side-content pdf-bookmark-pane');
  const pdfBookmarkExpansion = new Map<string,boolean>();
  const pdfCommentVisibility=new Map<string,boolean>();
  const pdfAttachments = element('div', 'office-side-content pdf-attachments');
  const closedPdfAttachmentFolders = new Set<number>();
  const pdfLayers = element('div', 'office-side-content pdf-layers');
  const inspector = element('div', 'office-side-content');
  center.append(documentRoot, notes);
  workspace.append(navigation, center, properties);
  const find = input(app.tr('search'), '', 'search');
  const findField = element('label', 'tool-field document-find');
  findField.append(icon('search'), find);
  const savedPage = app.storage(':document-page:' + id);
  const savedSheet = app.storage(':document-sheet:' + id);
  const savedSlide = app.storage(':document-slide:' + id);
  const savedWord = app.storage(':document-word-page:' + id);
  const wordLayoutKey = savedWord + ':layout';
  const wordLayoutPreference = localStorage.getItem(wordLayoutKey);
  let wordLayout: WordLayout = wordLayoutPreference === 'web' || wordLayoutPreference === 'outline' ? wordLayoutPreference : 'pages';
  const wordToneKey = savedWord + ':paper-tone';
  let wordPaperTone = localStorage.getItem(wordToneKey) === 'warm';
  let wordNavMode: 'outline' | 'pages' = localStorage.getItem(savedWord + ':nav-pane') === 'pages' ? 'pages' : 'outline';
  const collapsedHeadings = new Set<string>();
  const seededCollapse = new Set<string>();
  let wordViewportToRestore: WordViewportAnchor | undefined;
  let wordEditAnchor: WordViewportAnchor | undefined;
  let restoreWordSelection = false;
  let wordHistorySelection: WordHistorySelection | undefined;
  const wordViewSelectionKey = app.storage(':word-view-range:' + id);
  const wordSelectionHistory = new Map<number, WordSelectionChange>();
  let refreshWordRulers: (() => void) | undefined;
  let wordSearchHighlight: Highlight | undefined;
  let wordSearchDialog: HTMLDialogElement | undefined;
  let sheetSearchDialog: HTMLDialogElement | undefined;
  let smartFillDialog: HTMLDialogElement | undefined;
  let wordFormatBrush: Fields | undefined;
  let closeWordFormatBar: (() => void) | undefined;
  let wordFindStory: { name: string; page: string; note?: string } | undefined;
  const displayKey = app.storage(':office-display:' + id);
  const display: Partial<Record<OfficeDisplay, boolean>> = {};
  try { Object.assign(display, JSON.parse(localStorage.getItem(displayKey) ?? '{}')) } catch { /* Default editor panels. */ }
  const scope = { id, workspace: tab.workspaceId, ...toolOwnerArgs(tab) };
  let document: View | undefined;
  let snapshot: Fields = {};
  let wordTypography: WordTypography | undefined;
  let slideTypography: SlideTypography | undefined;
  let wordPapers: HTMLElement[] = [];
  let wordFieldCodes = false;
  let wordWindow: ReturnType<typeof wordPageWindow> | undefined;
  let disposed = false;
  let loadController: AbortController | undefined;
  let busy = false;
  let watchSlideAfterLoad = false;
  let slidePreviewRetry: number | undefined;
  let slidePreviewRetryDelay = 100;
  let switchingMode = false;
  let pdf = Math.max(1, Math.floor(Number(localStorage.getItem(savedPage))) || 1);
  let sheet = Math.max(0, Number(localStorage.getItem(savedSheet)) || 0);
  let slide = Math.max(0, Number(localStorage.getItem(savedSlide)) || 0);
  let wordPage = Math.max(1, Number(localStorage.getItem(savedWord)) || 1);
  let wordSection: string | undefined;
  let openPage: ((index: number) => void) | undefined;
  const wordTarget: WordSelection = {};
  let selectedEquation: WordEquationAddress | undefined;
  const equationModes = wordEquationModes(officeLabel(app, ['UnicodeMath 线性公式', 'Linear UnicodeMath equation']));
  let jumpToWordRevision: ((ids: string[]) => HTMLElement | undefined) | undefined;
  const wordReview = createWordReview(app, app.storage(':word-review:' + id), documentRoot, value => app.act(async () => {
    commitInput();
    await pendingMutation;
    wordReview.setMode(value);
    await load();
  }));
  let wordMailMerge: WordMailMerge | undefined;
  let wordDesignMode = false;
  const wordFormsProtected = () => {
    const protection = obj(obj(obj(snapshot.word).settings).documentProtection);
    return protection.enforcement === true && protection.edit === 'forms';
  };
  const wordEditable = () => document?.mode === 'edit' && wordReview.mode === 'markup'
    && !wordMailMerge?.previewing && !wordFormsProtected();

  const wordComments = createWordComments(app, documentRoot, {
    editable: wordEditable,
    changeVisibility: () => { syncDisplay(); scheduleRibbon(); },
    write: native => applyCommand({ command: native }),
  });
  workspace.append(wordComments.pane);
  const wordAssistance = createWordReviewAssistance(app, scope.session, {
    changed: () => { syncDisplay(); scheduleRibbon() },
    canWrite: revision => document?.revision === revision && wordEditable()
      && obj(obj(obj(snapshot.word).settings).documentProtection).enforcement !== true,
    write: native => applyCommand({ command: native }),
  });
  workspace.append(wordAssistance.pane);
  const wordPair = createWordPairedView(app,center,documentRoot,savedWord+':second-view',{
    render: viewport => renderWordPapers(obj(snapshot.word),viewport,wordReview.mode === 'markup',true,true),
    readAsset: (resource, signal) => app.api('document.resource',{...scope,resource},signal),
    available: () => document?.format === 'docx',
    changed: () => { syncDisplay(); scheduleRibbon() },
  });
  const wordPairButton = wordPair.button();
  const wordNodes = new Map<string, Fields>();
  const wordPictures = new Map<string, Fields>();
  let pictureCrop: { drawingId: string; frame: HTMLElement; editor: NonNullable<ReturnType<typeof wordPictureCrop>> } | undefined;
  const wordGraphics = new Map<string, Fields>();
  const wordCarets = new WeakMap<HTMLElement, number>();
  let sheetTarget: SheetSelection | undefined;
  const sheetHistory = new Map<number, { before?: SheetViewAnchor; after?: SheetViewAnchor }>();
  let sheetHistoryAnchor: SheetViewAnchor | undefined;
  let sheetTraces: SheetTrace[] = [];
  let selectedDrawing: Fields | undefined;
  let shapeIds: string[] = [];
  const slideSelectionHistory = new Map<number, SlideSelectionChange>();
  let slideViewport: { mode: View['mode']; remember: () => void } | undefined;
  let slideEditorSelection: SlideNativeSelection | undefined;
  let slideCompanion: ReturnType<typeof openSlideCompanion> | undefined;
  let slideSorter: ReturnType<typeof openSlideSorter> | undefined;
  const slideSelectionKey = savedSlide + ':selection';
  let slideInspector: SlideInspector = 'properties';
  let activeSlideAnimation: string | undefined;
  const slideCommentSelection = { author: '', active: '' };
  let slideCell: string | undefined;
  let slideSection: string | undefined;
  const slidePageSelection: SlidePageSelection = { ids: new Set() };
  let slideMasterSelection: SlideMasterSelection | undefined;
  let updateSlideRulers: (() => void) | undefined;
  let drawingTool: SlideDrawingTool | undefined;
  let keepSlideInk = false;
  let slideBrush: { kind: 'format' | 'animation'; slideId: unknown; shapeId: string; ready: Promise<string> } | undefined;
  const slideTextEditors = new WeakMap<HTMLElement, () => void>();
  const slidePathEditors = new WeakMap<HTMLElement, () => void>();
  let slidePathTarget: { slideId: unknown; shapeId: string } | undefined;
  let slideTextRange: SlideTextRange | undefined;
  let closeSlideCrop: (() => void) | undefined;
  let slideContext: SlideContextControls | undefined;
  let closeSlideTools: (() => void) | undefined;
  let slideshow: HTMLDialogElement | undefined;
  let printPreview: HTMLDialogElement | undefined;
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
  function samePdfEditorNode(previous: unknown, current: unknown): boolean {
    const left = obj(previous), right = obj(current);
    return typeof left.nodeId === 'string' && left.documentId === right.documentId && left.nodeId === right.nodeId
      && left.streamIndex === right.streamIndex && left.textOperandIndex === right.textOperandIndex;
  }
  function refreshPdfSelection(page: number, projection: Fields): void {
    const prior = pdfReselect;
    if (!prior || page !== prior.page) return;
    pdfReselect = undefined;
    if (prior.image) {
      const image = list(projection.images).find(item => samePdfEditorNode(prior.image?.editTarget, item.editTarget)
        || typeof prior.image?.occurrenceId === 'string' && prior.image.occurrenceId === item.occurrenceId);
      if (image) pdfTarget = {page,image};
    } else if (prior.text) {
      const items = list(projection.textItems);
      if (prior.nativeTextRange && prior.textStyleRanges?.length) {
        const locate=({item,offset}: {item:Fields;offset:number})=>{
          const survivor=items.find(text=>samePdfEditorNode(item.editTarget,text.editTarget));
          if (survivor?.text===item.text && survivor && offset<=String(survivor.text).length) return {item:survivor,offset};
          const editedRange=prior.textStyleRanges?.find(range=>samePdfEditorNode(range.text.editTarget,item.editTarget));
          if (survivor && editedRange && survivor.text===String(item.text).slice(editedRange.start,editedRange.end)
            && offset>=editedRange.start && offset<=editedRange.end) {
            return {item:survivor,offset:offset-editedRange.start};
          }
          if (typeof item.textBlockId!=='string' || typeof item.textBlockStart!=='number') return;
          const position=item.textBlockStart+offset;
          const run=items.find(text=>text.textBlockId===item.textBlockId && typeof text.textBlockStart==='number'
            && typeof text.text==='string' && position>=text.textBlockStart && position<=text.textBlockStart+text.text.length);
          if (run) return {item:run,offset:position-number(run.textBlockStart)};
        };
        const anchor=locate(prior.nativeTextRange.anchor),focus=locate(prior.nativeTextRange.focus);
        if (anchor && focus) {
          const a=items.indexOf(anchor.item),b=items.indexOf(focus.item);
          const [first,last]=a<b || a===b && anchor.offset<=focus.offset ? [anchor,focus] : [focus,anchor];
          const ranges=items.slice(Math.min(a,b),Math.max(a,b)+1).flatMap(text=>{
            if (typeof text.text!=='string') return [];
            const start=text===first.item ? first.offset : 0;
            const end=text===last.item ? last.offset : text.text.length;
            return end>start ? [{text,start,end}] : [];
          });
          if (ranges[0]) {
            pdfTarget={page,text:ranges[0].text,selectedText:true,textStyleRanges:ranges,nativeTextRange:{anchor,focus}};
            return;
          }
        }
      }
      const exact = items.filter(item => item.text === prior.text?.text && item.x === prior.text?.x && item.y === prior.text?.y);
      const run = items.find(item => samePdfEditorNode(prior.text?.editTarget, item.editTarget))
        ?? items.find(item => typeof prior.text?.textBlockId === 'string' && item.textBlockId === prior.text.textBlockId)
        ?? (exact.length === 1 ? exact[0] : undefined);
      if (run) {
        const textRange = run.text === prior.text.text ? prior.textRange : undefined;
        const knownBlocks=list(projection.textBlocks);
        const textBlocks=prior.textBlocks?.flatMap(block=>{
          const fresh=knownBlocks.find(item=>item.id===block.id || samePdfEditorNode(block.target,item.target));
          return fresh ? [fresh] : [];
        });
        pdfTarget = {page,text:run,textBlocks,...(textRange ? {textRange,selectedText:true,nativeTextRange:prior.nativeTextRange} : {})};
      }
    } else if (prior.field) {
      const fields=list(snapshot.formFields);
      const widgets=list(projection.annotations);
      const field = fields.find(item=>item.id===prior.field?.id);
      const widgetId = obj(prior.field.widget).id;
      const widget=widgets.find(item=>item.id===widgetId);
      const fieldWidgets=prior.fieldWidgets?.flatMap(entry=>{
        const liveField=fields.find(item=>item.id===entry.field.id);
        const liveWidget=widgets.find(item=>item.id===entry.widget.id);
        return liveField && liveWidget ? [{field:liveField,widget:liveWidget}] : [];
      });
      if (field) pdfTarget = {page,fieldWidgets,field:{...field,...(widget ? {widget} : {})}};
    } else if (prior.annotation) {
      const annotation = list(projection.annotations).find(item=>item.id===prior.annotation?.id);
      if (annotation) pdfTarget = {page,annotation};
    }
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
      const selected = list(list(page.content.pages)[0]?.textItems).find(run => samePdfEditorNode(edit.target,run.editTarget));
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
  let pdfViewLanguage = app.language;
  let sheetView: ReturnType<typeof mountSheetView> | undefined;
  let sheetPainter: { sheetId: string; cell: string } | undefined;
  let sheetDrawingRestore: Parameters<typeof mountSheetView>[3]['retainDrawing'];
  let ribbonFrame = 0;
  let pdfRibbonMenu: {reader:typeof pdfReader; refresh:boolean}|undefined;
  let searchTick = 0;
  let searchKey = '';
  let searchIndex = -1;
  let pdfFindAnchor: HTMLElement | undefined;
  let pdfMatchSelection: Range | undefined;
  let pdfSearch: { query:string; matches:Fields[]; index:number; partial:boolean; truncated:boolean } | undefined;
  let pdfReadNavigation: PdfNavigationSection | undefined;
  const collapsedPdfLayers=new Set<string>();
  let pdfOrganizing = false;
  let pdfPagePivot: number | undefined;
  const pdfPageSelection = new Set<number>();
  const pdfLayerVisibility: Record<string, boolean> = {};
  let pendingMutation: Promise<void> = Promise.resolve();
  const pictures = new Map<string, Promise<string>>();
  const slideMediaSources = new Map<string, { url?: string; ready: Promise<string> }>();
  let slideMediaRequests = new AbortController();
  const pictureVariants = new Map<string, Promise<string>>();
  const slidePictureSources = new Map<string, string>();
  let request: AbortController | undefined;
  let sequence = 0;
  let lastMatch: SearchCursor | undefined;
  let lastQuery = '';
  let lastFoundText = '';
  bar.hidden = true;
  status.append(format, wordPageStatus, wordCountStatus, wordDirtyStatus, sheetDirtyStatus, slideDirtyStatus,
    pdfPageStatus, pdfZoomStatus, pdfZoomDown, pdfSlider, pdfZoomUp, pdfSelectionStatus, pdfDirtyStatus, sheetPeerStatus, pdfFindNavigation, pdfSearchSource,
    pdfReadingQuality, verifyPdfCopy, pdfCopyVerification, sourceStatus);
  bar.append(status, sheetStatusTools, slideStatusTools, actions);
  const pdfResults=createPdfSearchPane(local,{
    changed:query=>{find.value=query;clearPdfSearch()},
    find:(query,direction)=>app.act(()=>stepPdfSearch(query,direction)),
    move:(result,index)=>{
      if(pdfSearch===result)app.act(()=>locatePdfMatch(result,index,++searchTick,request?.signal));
    },
    restore:()=>{
      const active=documentRoot.querySelector<HTMLElement>('.pdf-inline-text-input,.pdf-free-text-editor textarea');
      (active ?? documentRoot).focus({preventScroll:true});
    },
    replace:startPdfFindReplace,
    label:page=>text(list(snapshot.pageLabels).find(entry=>entry.pageNumber===page)?.label),
  });
  workspace.append(pdfResults.root);
  documentRoot.addEventListener('click', () => {
    if (document?.format === 'pdf' && !pdfResults.root.hidden) pdfResults.pageClicked();
  });
  const pdfContext=createPdfContext(local);
  host.append(reading, ribbon, pdfContext.root, ruler, workspace, bar);
  find.addEventListener('keydown', event => {
    if (event.isComposing) return;
    if (event.key === 'Escape' && document?.format === 'pdf' && !pdfFindNavigation.hidden) {
      event.preventDefault();
      event.stopPropagation();
      clearPdfSearch(true);
      return;
    }
    if (event.key !== 'Enter') return;
    event.preventDefault();
    app.act(() => document?.format === 'pdf' ? stepPdfSearch(find.value,event.shiftKey ? -1 : 1) : findText(find.value));
  });
  find.addEventListener('input', () => {
    clearWordSearch();
    if (document?.format === 'pdf') {pdfResults.setQuery(find.value);clearPdfSearch()}
  });
  const pdfQueue=new PdfWorkQueue();
  const get = (fields: Fields = { page: pdf, view: 'workbench' }, signal?: AbortSignal,work?:PdfWork) => {
    const read=(cancellation?:AbortSignal)=>app.api<{ document: View; content: Fields }>('document.preview', {
      ...scope,
      ...(wordReview.mode === 'markup' ? {} : { reviewMode: wordReview.mode }),
      ...(document?.format === 'pdf' && hidePdfReview && !fields.print && (!fields.view || fields.view === 'workbench') ? {hideReview:true} : {}),
      ...(document?.format !== 'pdf' ? {} : document.mode === 'read'
        ? { layerVisibility: { ...pdfLayerVisibility } } : { baseLayerConfig: true, textHitGeometry: true }),
      ...fields,
    }, cancellation);
    if(document?.format!=='pdf')return read(signal);
    return pdfQueue.run(work??pdfWorkFor(fields),typeof fields.page==='number'?fields.page:undefined,signal,read);
  };

  const sheetClipboard = createSheetClipboard(app,{
    current: () => document?.format === 'xlsx' ? { id, revision:document.revision } : undefined,
    selection: () => sheetTarget,
    layout: sheetId => sheets().find(item=>item.id === sheetId)?.layout as SheetLayout | undefined,
    read: async (sheet, range) => text((await get({view:'selection-copy',sheet,ranges:[range],includeHidden:true},request?.signal)).content.text),
    exportSource: async (sheet,range) => (await get({view:'foreign-clipboard',sheet,range},request?.signal)).content.content,
    foreignPaste: async fields => list((await get({view:'foreign-paste',...fields},request?.signal)).content.commands),
    dispatch: command => applyCommand({command}),
    message: (zh,en) => local([zh,en]),
  });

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
    if (!wordEditable() || wordTarget.picture || wordTarget.chart || wordTarget.diagram) return undefined;
    const selection = window.getSelection();
    if (selection?.rangeCount && documentRoot.contains(selection.anchorNode) && documentRoot.contains(selection.focusNode)) {
      const range = selection.getRangeAt(0);
      const point = (node: Node, offset: number) => {
        const owner = (node instanceof Element ? node : node.parentElement)?.closest<HTMLElement>('p[data-paragraph]');
        return owner && !owner.closest('.word-page-story,.word-page-notes,[data-word-repeated-header]')
          ? { paragraphId: owner.dataset.paragraph!, offset: wordSourceOffset(owner,{ node, offset }) } : undefined;
      };
      const start = point(range.startContainer, range.startOffset);
      const end = point(range.endContainer, range.endOffset);
      if (start && end) return { start, end, backward: selection.direction === 'backward' };
    }
    if (wordTarget.revisionRange) return wordTarget.revisionRange;
    const id = text(wordTarget.paragraph?.id);
    if (id) return wordParagraphSelection(id,wordTarget.start ?? 0,wordTarget.end ?? 0);
  }
  function showWordAssistance(): void {
    if (document?.format !== 'docx') return;
    const input = window.document.activeElement;
    const selected = input instanceof HTMLTextAreaElement && documentRoot.contains(input) && input.matches('.document-inline-input')
      ? input.value.slice(input.selectionStart, input.selectionEnd) : plainWordSelection(documentRoot, window.getSelection());
    if (!selected.trim()) { wordAssistance.open(); return }
    const source = currentWordRange();
    const paragraph = source && wordNodes.get(source.start.paragraphId);
    const range = paragraph && source.start.paragraphId === source.end.paragraphId
      && isWordTextEditable(list(paragraph.runs)) && text(paragraph.text).slice(source.start.offset, source.end.offset) === selected
      ? { paragraphId: source.start.paragraphId, startOffset: source.start.offset, endOffset: source.end.offset } : undefined;
    wordAssistance.open({ text: selected, revision: document.revision, range });
  }
  function wordParagraphSelection(paragraphId: string, start: number, end: number): WordHistorySelection {
    return { start: { paragraphId, offset: start }, end: { paragraphId, offset: end } };
  }
  function applyCommand(data: Fields, selectedPdfPage?: number | { page:number; group:number[]; location?:PdfViewLocation; target?:PdfSelection },
    wordSelection?: WordSelectionChange, sheetSelection?: SheetViewAnchor): Promise<void> {
    const expected = document?.revision;
    const beforeSelection = document?.format === 'docx' && !data.direction ? wordSelection?.before ?? currentWordRange() : undefined;
    const beforeSheet = document?.format === 'xlsx' && !data.direction ? sheetView?.selectionAnchor() : undefined;
    const beforeSlide = document?.format === 'pptx' && !data.direction ? slideNativeSelection() : undefined;
    const beforePdf = document?.format === 'pdf' && !data.direction ? pdfHistoryAnchor() : undefined;
    const task = pendingMutation.then(async () => {
      if (!document || document.mode !== 'edit') return;
      const mutation = obj(data.command);
      const pdfEdit = document.format === 'pdf' ? obj(data.edit) : undefined;
      if (document.format === 'docx' && wordMailMerge?.previewing && !data.direction) {
        throw new Error(local(['退出合并预览后编辑原文档', 'Exit mail merge preview to edit the source document']));
      }
      if (document.format === 'docx' && wordReview.mode !== 'markup' && !data.direction
          && !['word.resolveRevision', 'word.setTrackChanges'].includes(text(mutation.kind))) {
        throw new Error(local(['切换到标记视图后继续编辑正文', 'Switch to All markup to edit the document text']));
      }
      const usesCommittedRange = ['presentation.formatTextRange', 'presentation.insertTextToken',
        'presentation.clearTextFormatting', 'presentation.setParagraphProperties', 'presentation.setTextBoxProperties'].includes(text(mutation.kind))
        || mutation.kind === 'presentation.setNotesText' && Array.isArray(mutation.expectedParagraphTexts);
      const usesCurrentGeometry = mutation.kind === 'presentation.nudgeShapes';
      const revision = data.direction || usesCommittedRange || usesCurrentGeometry || pdfEdit?.operation === 'setFormFieldValue'
        ? document.revision : expected;
      const beforeGroup = document.format === 'pptx' && mutation.kind === 'presentation.ungroupShape'
        ? slideTargets(list(currentSlide().elements)).find(({ shape }) => shape.id === mutation.shapeId)
        : undefined;
      const addsDrawing = ['presentation.pasteShapes', 'presentation.addTextShape', 'presentation.addShape', 'presentation.addConnector',
        'presentation.addImage', 'presentation.addTable', 'presentation.addAttachment'].includes(text(mutation.kind))
        || mutation.kind === 'presentation.processPictures' && mutation.mode === 'stitch';
      const beforePaste = document.format === 'pptx' && addsDrawing && mutation.slideId === currentSlide().id
        ? new Set(list(currentSlide().elements).map(shape => shape.id)) : undefined;
      const previousTableCell = slideCell;
      const beforeComments = document.format === 'docx' && mutation.kind === 'word.addComment'
        ? new Set(list(obj(snapshot.word).comments).map(comment => comment.id)) : undefined;
      const viewport = document.format === 'xlsx' && !data.direction ? sheetView?.formulaViewport() : undefined;
      const proposedMutation = viewport ? { ...mutation, formulaViewport: viewport } : mutation;
      let commandData = viewport ? { ...data, command: proposedMutation } : data;
      if (document.format === 'xlsx' && !data.direction && requiresDataValidation(mutation)) {
        const { content } = await get({ view: 'validateInput', command: proposedMutation }, request?.signal);
        const issues = list(content.issues);
        const rejected = issues.find(issue => issue.severity === 'stop');
        const issue = rejected ?? issues[0];
        if (issue) {
          const inTool = ['sheet.appendRecord', 'sheet.categorizedSubtotal', 'sheet.consolidateRanges', 'sheet.createPivotTable'].includes(text(mutation.kind));
          if (inTool && rejected) throw new Error([text(issue.title) || local(['输入不符合验证规则', 'Value does not meet validation rules']),
            text(issue.message), text(issue.cell)].filter(Boolean).join(' · '));
          const decision = await promptSheetValidation(app, { cell: text(issue.cell), title: text(issue.title),
            message: text(issue.message), severity: text(issue.severity),
            related: [...new Set(issues.filter(candidate => candidate.cell !== issue.cell)
              .map(candidate => text(candidate.cell)).filter(Boolean))] }, inTool);
          if (decision === 'retry' && mutation.kind === 'sheet.setCell') {
            const formula = text(obj(mutation.formula).text);
            sheetView?.retry(text(mutation.sheet), text(mutation.cell), formula ? '=' + formula : String(mutation.value ?? ''));
          }
          if (decision !== 'accepted' || rejected) {
            if (inTool) throw new Error(mutation.kind === 'sheet.appendRecord'
              ? local(['录入记录待修改', 'Revise the record before adding it'])
              : local(['请调整输出后重试', 'Revise the report output before retrying']));
            return;
          }
          commandData = { ...data, command: { ...proposedMutation, validationApproval: content.approval } };
        }
      }
      const previousCursor = document.cursor;
      const update = await app.api<View>(pdfEdit ? 'document.pdfEdit' : 'document.command', { ...scope, ...commandData, revision });
      if (pdfEdit && !data.direction && update.revision === document.revision) return;
      const movedWordCursor = document.format === 'docx' && update.cursor !== previousCursor;
      const movedSheetCursor = document.format === 'xlsx' && update.cursor !== previousCursor;
      const movedSlideCursor = document.format === 'pptx' && update.cursor !== previousCursor;
      const movedPdfCursor = document.format === 'pdf' && update.cursor !== previousCursor;
      const relocatedChart = movedSheetCursor && mutation.kind==='sheet.moveChartToSheet';
      if (relocatedChart) selectedDrawing=undefined;
      if (movedSheetCursor && data.direction === 'undo') sheetHistoryAnchor = sheetHistory.get(previousCursor)?.before;
      if (movedSheetCursor && data.direction === 'redo') sheetHistoryAnchor = sheetHistory.get(update.cursor)?.after;
      if (movedSheetCursor && ['sheet.setDrawingAnchor','sheet.setDrawingCrop'].includes(text(mutation.kind))) {
        sheetDrawingRestore = {sheet:text(mutation.sheetId),id:text(mutation.drawingId)};
      }
      if (movedSheetCursor && sheetSelection) sheetHistoryAnchor = sheetSelection;
      else if (movedSheetCursor && mutation.kind === 'workbook.moveSheet') sheetHistoryAnchor = beforeSheet;
      if (movedWordCursor && data.direction === 'undo') wordHistorySelection = wordSelectionHistory.get(previousCursor)?.before;
      if (movedWordCursor && data.direction === 'redo') wordHistorySelection = wordSelectionHistory.get(update.cursor)?.after;
      if (mutation.kind === 'presentation.insertTextToken' && slideTextRange && slideTextRange.shapeId === mutation.shapeId
        && slideTextRange.slideId === mutation.slideId) {
        const start = number(obj(mutation.range).start) + text(obj(mutation.token).text).length;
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
      await load();
      if (movedPdfCursor && beforePdf) {
        for (const cursor of pdfSelectionHistory.keys()) if (cursor >= update.cursor) pdfSelectionHistory.delete(cursor);
        const after=pdfHistoryAnchor();
        if (pdfReselect?.page===after.target.page) after.target=pdfReselect;
        pdfSelectionHistory.set(update.cursor, { before:beforePdf, after });
      }
      if (relocatedChart) {
        const destination=sheets().find(item=>item.kind==='chartSheet' && item.name===mutation.name);
        if (destination) sheetView?.activate(text(destination.id));
      }
      if (movedSheetCursor && mutation.kind === 'workbook.createChartDashboard') {
        const id = text(sheets().find(item => item.name === text(mutation.name).trim())?.id);
        if (id) {
          const origin = { row: 1, column: 1 };
          sheetView?.restoreSelection({ sheet: id, active: origin, origin, extent: origin, additional: [] });
        }
      }
      if (movedSheetCursor && !data.direction) {
        for (const cursor of sheetHistory.keys()) if (cursor >= update.cursor) sheetHistory.delete(cursor);
        sheetHistory.set(update.cursor, { before: beforeSheet, after: sheetView?.selectionAnchor() });
      }
      if (movedWordCursor && !data.direction) {
        if (disposed && wordSelection?.after) rememberWordRange(update.revision,wordSelection.after);
        for (const cursor of wordSelectionHistory.keys()) if (cursor >= update.cursor) wordSelectionHistory.delete(cursor);
        wordSelectionHistory.set(update.cursor, { before: beforeSelection, after: wordSelection?.after ?? currentWordRange() });
      }
      if (document?.format === 'docx' && ['word.insertMath', 'word.editMathSlot', 'word.writeMathLinear'].includes(text(mutation.kind))) {
        const paragraph = documentRoot.querySelector<HTMLElement>(`[data-paragraph="${CSS.escape(text(mutation.paragraphId))}"]`);
        const requestedSlot = mutation.kind === 'word.editMathSlot' && Array.isArray(mutation.path)
          ? paragraph?.querySelector(`[data-word-math-ordinal="${number(mutation.ordinal)}"] [data-word-math-slot="${mutation.path.map(number).join('.')}"]`)
          : undefined;
        const source = requestedSlot || paragraph;
        const page = Number(source?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
        if (page > 0 && page !== wordPage) openPage?.(page);
        source?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }
      if (beforeComments) {
        const added = list(obj(snapshot.word).comments).find(comment => !comment.replyToCommentId && !beforeComments.has(comment.id));
        if (added) wordComments.select(text(added.id));
      }
      if (movedSlideCursor && data.direction) {
        const anchor = data.direction === 'undo' ? slideSelectionHistory.get(previousCursor)?.before
          : slideSelectionHistory.get(update.cursor)?.after;
        if (anchor && !disposed) restoreSlideNativeSelection(anchor);
      }
      if (document.format === 'pptx' && mutation.slideId === currentSlide().id) {
        const shapes = slideTargets(list(currentSlide().elements));
        const ids = Array.isArray(mutation.shapeIds) ? new Set(mutation.shapeIds) : undefined;
        const grouped = mutation.kind === 'presentation.groupShapes' && ids
          ? shapes.find(({ shape }) => shape.type === 'group' && list(shape.children).length === ids.size
            && list(shape.children).every(child => ids.has(child.id)))?.shape
          : undefined;
        if (grouped || beforeGroup || beforePaste) {
          const surface = documentRoot.querySelector('.slide-surface[data-document-page="' + (slide + 1) + '"]');
          const after = grouped ? [text(grouped.id)] : beforeGroup ? list(beforeGroup.shape.children).map(child => {
            const target = shapes.find(({ shape }) => shape.id === child.id);
            const parent = target?.parent;
            return text(parent?.groupCompensation && parent.id !== beforeGroup.parent?.id ? parent.id : child.id);
          })
            : list(currentSlide().elements).filter(shape => !beforePaste?.has(shape.id)).map(shape => text(shape.id));
          if (mutation.kind === 'presentation.addTable' && after.length === 1) {
            focusSlideTableCell(shapes.find(({ shape }) => shape.id === after[0])!.shape, surface, 0, 0);
          } else setSlideSelection(after, surface);
          if (mutation.kind === 'presentation.addTextShape' && data.editInsertedShape === true && after.length === 1) {
            const node = surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(after[0]!) + '"]');
            if (node) slideTextEditors.get(node)?.();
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
        slideSelectionHistory.set(update.cursor, { before: beforeSlide, after: slideNativeSelection() });
      }
    });
    pendingMutation = task.catch(() => {});
    return task;
  }
  const command = (data: Fields) => app.act(() => applyCommand(data));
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
      || runs.some(run=>!Object.keys(obj(run.editTarget)).length || pdfNativeEditNotice(run))) {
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
    return range && range.end>range.start && range.end<=source.length && Object.keys(target).length && !pdfNativeEditNotice(pdfTarget.text)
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
      const run=list(page?.textItems).find(item=>samePdfEditorNode(selection.target,item.editTarget));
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
    if (event.key === 'Escape' && slidePathTarget) {
      setSlidePathTarget();
      syncRibbon();
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (event.key === 'Escape' && (drawingTool || slideBrush)) {
      event.preventDefault();
      event.stopPropagation();
      configureSlideTool();
      return;
    }
    if (document?.format !== 'pptx' || document.mode !== 'edit' || slideMasterSelection || event.isComposing
      || !(event.ctrlKey || event.metaKey) || event.altKey
      || event.target instanceof Element && event.target.closest('input,textarea,select,[contenteditable=true]')) return;
    const key = event.key.toLowerCase();
    const action = key === 'c' && shapeIds.length ? copySlideObjects : key === 'x' && shapeIds.length ? cutSlideObjects
      : key === 'v' && slideClipboard.has(app) ? pasteSlideObjects : undefined;
    if (!action) return;
    event.preventDefault();
    event.stopPropagation();
    app.act(action);
  });
  function commitInput(waitForNotes = false): Promise<void> | undefined {
    if (sheetView) { sheetView.commitInput(); return }
    const pending = document?.format === 'pptx' ? notesPane.flush() : undefined;
    if (pending && !waitForNotes) app.act(() => pending);
    const active = window.document.activeElement;
    if (active instanceof HTMLElement && host.contains(active)
      && active.matches('.document-inline-input, .office-properties :is(input, textarea, select)')) active.blur();
    return pending;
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
  const save = async () => {
    if (document?.format!=='pdf') return saveDocument();
    if (pdfSaving) return;
    pdfSaving=true;
    refreshPdfSaveStatus();
    try { await saveDocument() }
    finally {
      pdfSaving=false;
      refreshPdfSaveStatus();
    }
  };
  async function saveDocument() {
    await commitInput(true);
    if (document?.format === 'pdf') await pdfReader?.commitTextEdit();
    if (document?.format === 'docx') {
      await equationModes.commitAll(commands => applyCommand({ command: { kind: 'document.batch', commands } }));
    }
    await pendingMutation;
    try { await app.api('document.save', scope) }
    catch (error) {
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
      throw error;
    }
    await load();
  }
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
      app.saveDocumentAs(scope, { name, path: source.path }, load);
    }, undefined, 'primary-button');
    saveDraft.autofocus = true;
    choices.append(cancel, saveDraft);
    dialog.append(choices);
    dialog.addEventListener('close', () => dialog.remove(), { once: true });
    host.append(dialog);
    dialog.showModal();
  }
  host.addEventListener('keydown', event => {
    if ((!event.ctrlKey && !event.metaKey) || event.isComposing) return;
    const key = event.key.toLowerCase();
    if (document?.format==='pdf' && key==='f' && !event.altKey && !event.shiftKey) {
      event.preventDefault();
      openPdfResults(find.isConnected ? find : ribbon);
      return;
    }
    if (document?.mode !== 'edit') return;
    if (document.format === 'pdf' && !event.altKey && !event.shiftKey && (key === 'f' || key==='h')) {
      event.preventDefault();
      if (key==='h') startPdfFindReplace(); else searchForm(ribbon);
    } else if (document.format === 'xlsx' && !event.altKey && !event.shiftKey && (key === 'f' || key === 'h')) {
      event.preventDefault();
      openSheetSearch(key === 'h');
    } else if (document.format === 'xlsx' && key === 'e' && !event.altKey && !event.shiftKey
      && !(event.target instanceof Element && event.target.closest('input,textarea,select,[contenteditable]'))) {
      event.preventDefault();
      showSheetSmartFill();
    } else if (key === 's') {
      event.preventDefault();
      if (document.path && !event.shiftKey) app.act(save);
      else saveCurrentAs();
    } else if (!(event.target instanceof Element && event.target.closest('input,textarea,select,[contenteditable]')) && (key === 'z' || key === 'y')) {
      event.preventDefault();
      command({ direction: key === 'y' || event.shiftKey ? 'redo' : 'undo' });
    }
  });

  const mode = button(app.tr('edit'), () => app.act(switchDocumentMode), 'eye', 'document-mode');
  async function switchDocumentMode(preservePdfPosition=false): Promise<void> {
    if (!document || switchingMode || tab.readOnly) return;
    switchingMode = true;
    mode.setAttribute('aria-busy', 'true');
    try {
      await commitInput(true);
      if (document.format === 'pdf') await pdfReader?.commitTextEdit();
      await pendingMutation;
      const edit = document.mode === 'read';
      if (!edit) { sheetSearchDialog?.close(); smartFillDialog?.close() }
      if (document.format === 'docx') {
        if (edit) wordEditAnchor = wordViewportAnchor();
        else wordViewportToRestore = wordEditAnchor;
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
        if (!edit) slideEditorSelection = slideNativeSelection();
      }
      let updated: View | undefined;
      try {
        updated = await app.api<View>('document.mode', { ...scope, edit });
      } catch (error) {
        if (!edit || document.format !== 'pptx' || !(error instanceof Error)
          || !('code' in error) || error.code !== pptxModifyPasswordRequiredCode) throw error;
        const revision = document.revision;
        updated = await requestDocumentPassword(app, document.name, pptxModifyPasswordRequiredCode,
          (modifyPassword, signal) => app.api<View>('document.mode', { ...scope, edit, revision, modifyPassword }, signal),
          viewEvents.signal);
      }
      if (!updated || disposed) return;
      document = updated;
      app.rememberEditorMode(updated.format, updated.mode);
      if (previousPdfTarget) {
        if (!edit) pdfEditSelection = { revision: document.revision, target: previousPdfTarget };
        if (pdfRestoreLocation) pdf = pdfRestoreLocation.page;
        pdfTarget = restorePdfTarget?.page === pdf ? restorePdfTarget : { page: pdf };
      }
      await load();
      if (document.format === 'pptx' && edit && slideEditorSelection) restoreSlideNativeSelection(slideEditorSelection);
    } finally {
      switchingMode = false;
      mode.removeAttribute('aria-busy');
    }
  }
  const download = button(app.tr('download'), () => app.act(async () => {
    const saved = await app.api<{ id: string }>('document.download', scope);
    const url = await app.objectUrl(saved.id);
    const link = element('a'); link.href = url; link.download = document?.name ?? tab.name; link.click();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }), 'download');
  const copy = button(app.tr('copy'), () => app.act(async () => {
    const selection = window.getSelection();
    const selected = document?.format === 'docx' ? plainWordSelection(documentRoot, selection)
      : selection?.anchorNode && documentRoot.contains(selection.anchorNode) ? selection.toString() : '';
    const copied = selected || lastFoundText;
    if (copied) await navigator.clipboard.writeText(copied);
  }), 'copy');
  const viewEvents = new AbortController();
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
    if (document?.format !== 'docx' || event.target instanceof Element && event.target.closest('input,textarea,[contenteditable]')) return;
    if (!event.clipboardData) return;
    const selected = plainWordSelection(documentRoot, window.getSelection());
    if (!selected) return;
    event.clipboardData.setData('text/plain', selected);
    const html = wordClipboardMarkup(window.getSelection());
    if (html) event.clipboardData.setData('text/html', html);
    event.preventDefault();
  }, { signal: viewEvents.signal });
  function setWordFormatBrush(value?: Fields): void {
    wordFormatBrush = value;
    if (value) documentRoot.dataset.wordFormatBrush = '';
    else delete documentRoot.dataset.wordFormatBrush;
    scheduleRibbon();
  }
  function brushFormat(): Fields | undefined {
    const properties = wordFindFormatting(wordFindRuns(wordTarget.paragraph), wordTarget.start ?? 0, wordTarget.end ?? 0);
    if (!properties) return undefined;
    const { styleId: _styleId, ...read } = properties;
    if (typeof read.fontSize !== 'number') delete read.fontSize;
    if (read.color !== undefined && !/^#?[0-9a-f]{6}$/iu.test(text(read.color))) delete read.color;
    return Object.keys(read).length ? read : undefined;
  }
  function wordClipboardStyles(word = obj(snapshot.word)): WordClipboardStyle[] {
    return list(obj(word.styleSheet).styles).filter(item => typeof item.id === 'string' && typeof item.name === 'string') as WordClipboardStyle[];
  }
  function wordClipboardSelection() {
    const paragraphId = text(wordTarget.paragraph?.id);
    const multiple = wordTarget.revisionRange && wordTarget.revisionRange.start.paragraphId !== wordTarget.revisionRange.end.paragraphId;
    if (!paragraphId || multiple || !wordEditable() || obj(snapshot.word).trackChanges === true
      || !isWordTextEditable(list(wordTarget.paragraph?.runs))) return undefined;
    return { paragraphId, startOffset: wordTarget.start ?? 0, endOffset: wordTarget.end ?? text(wordTarget.paragraph?.text).length };
  }
  async function pasteWord(mode: WordPasteMode, clipboard?: WordClipboardData, selected = wordClipboardSelection(),
    before?: WordHistorySelection): Promise<void> {
    if (!selected) return;
    const revision = document?.revision;
    const source = clipboard ?? await readWordClipboard(mode);
    const edits = await wordPasteCommands(source, mode, selected, wordClipboardStyles());
    if (revision === document?.revision && edits.length) await applyCommand({ command: edits.length === 1 ? edits[0] : { kind: 'document.batch', commands: edits } },
      undefined, before && { before });
  }
  async function copyWordText(plain: string, html: string): Promise<void> {
    if (html) await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([plain], { type: 'text/plain' }),
      'text/html': new Blob([html], { type: 'text/html' }) })]);
    else await navigator.clipboard.writeText(plain);
  }
  async function cutWord(selected = wordClipboardSelection(), copied?: { plain: string; html: string }, before?: WordHistorySelection): Promise<void> {
    if (!selected || selected.startOffset === selected.endOffset) return;
    const revision = document?.revision;
    await copyWordText(copied?.plain ?? text(wordTarget.paragraph?.text).slice(selected.startOffset, selected.endOffset),
      copied?.html ?? wordClipboardMarkup(window.getSelection()));
    if (revision === document?.revision) {
      await applyCommand({ command: { kind: 'word.editTextSelection', ...selected, text: '' } }, undefined, before && { before });
    }
  }
  window.document.addEventListener('cut', event => {
    if (document?.format !== 'docx' || !event.clipboardData
      || event.target instanceof Element && event.target.closest('input,textarea,[contenteditable]')) return;
    const live = window.getSelection();
    if (!live?.anchorNode || !documentRoot.contains(live.anchorNode)) return;
    const owner = (live.anchorNode instanceof Element ? live.anchorNode : live.anchorNode.parentElement)?.closest('[data-paragraph]');
    if (owner) selectWord(owner, live);
    const selected = wordClipboardSelection();
    const plain = plainWordSelection(documentRoot, live);
    if (!selected || !plain || selected.startOffset === selected.endOffset) return;
    event.clipboardData.setData('text/plain', plain);
    event.clipboardData.setData('text/html', wordClipboardMarkup(live));
    event.preventDefault();
    command({ command: { kind: 'word.editTextSelection', ...selected, text: '' } });
  }, { signal: viewEvents.signal });
  documentRoot.addEventListener('paste', event => {
    if (document?.format !== 'docx' || !event.clipboardData || !wordEditable()
      || event.target instanceof Element && event.target.closest('input,textarea,[contenteditable]')) return;
    const owner = (event.target instanceof Element ? event.target : undefined)?.closest('[data-paragraph]');
    if (owner) selectWord(owner, window.getSelection());
    if (!wordClipboardSelection()) return;
    const input = wordClipboardEvent(event.clipboardData);
    if (!input.plain && !input.html && !input.images?.length) return;
    event.preventDefault();
    app.act(() => pasteWord('source', input));
  }, { signal: viewEvents.signal });
  copy.addEventListener('pointerdown', event => event.preventDefault());
  actions.append(copy, download, mode);

  const defaultWordLocale = () => text(obj(obj(snapshot.word).defaultLanguage).language);
  function selectedWordLocale(): string {
    return wordProofingLocale(wordTarget.paragraph, wordTarget.start ?? 0, defaultWordLocale());
  }
  function wordSuggestionTarget() {
    const range = wordClipboardSelection();
    if (!range || !window.mokrew?.wordSuggestions) return undefined;
    const candidate = wordProofingRange(text(wordTarget.paragraph?.text), range.startOffset, range.endOffset);
    return candidate ? { paragraphId: range.paragraphId, ...candidate } : undefined;
  }
  async function showWordSuggestions(anchor: HTMLElement): Promise<void> {
    const candidate = wordSuggestionTarget();
    if (!candidate) return;
    const language = wordProofingLanguage(wordProofingLocale(wordTarget.paragraph, candidate.start, defaultWordLocale()));
    const choices = await window.mokrew?.wordSuggestions?.(candidate.word, language) ?? [];
    const current = wordSuggestionTarget();
    if (!anchor.isConnected || current?.paragraphId !== candidate.paragraphId || current.start !== candidate.start || current.word !== candidate.word) return;
    app.popups.menu(anchor, choices.length ? choices.map(replacement => ({
      label: replacement,
      run: () => app.act(() => applyCommand({ command: {
        kind: 'word.replaceFoundRanges',
        ranges: [{ paragraphId: candidate.paragraphId, startOffset: candidate.start, endOffset: candidate.end, expected: candidate.word }],
        replacement,
      } })),
    })) : [{ label: local(['没有拼写建议', 'No spelling suggestions']), disabled: true, run: () => undefined }], { caption: candidate.word });
  }
  const wordLanguage = button(local(['校对语言', 'Proofing language']), event => {
    const paragraph = wordTarget.paragraph;
    const id = text(paragraph?.id);
    if (!id || !wordEditable()) return;
    const length = text(paragraph?.text).length;
    const start = wordTarget.start ?? 0;
    const end = wordTarget.end ?? length;
    app.form(event.currentTarget as HTMLElement, [{ id: 'locale', label: local(['语言标签', 'Language tag']),
      value: selectedWordLocale() }], ({ locale }) => applyCommand({ command: {
        kind: 'word.setRunFormat', paragraphId: id, startOffset: start === end ? 0 : start,
        endOffset: start === end ? length : end, format: { language: locale?.trim() },
      } }));
  }, undefined, 'word-proofing-status');
  status.insertBefore(wordLanguage, wordDirtyStatus);
  function syncWordLanguage(): void {
    const current = selectedWordLocale();
    wordLanguage.hidden = document?.format !== 'docx';
    wordLanguage.disabled = !wordEditable() || !text(wordTarget.paragraph?.text);
    wordLanguage.textContent = current || local(['校对语言', 'Proofing language']);
  }
  const officeFontWarnings = (): string[] => document?.format === 'docx' ? missingWordFonts(wordTypography)
    : document?.format === 'pptx' ? [...(slideTypography?.substitutions ?? [])]
      .map(([name, replacement]) => name + ' · ' + local(['已替换为 ', 'Substituted with ']) + replacement) : [];
  const wordFontWarning = button(local(['缺失字体','Missing fonts']), event => {
    app.popups.menu(event.currentTarget as HTMLElement, officeFontWarnings().map(label => ({
      label, disabled: true, run: () => undefined,
    })), { caption: local(['缺失字体可能改变版式','Missing fonts can change the layout']) });
  }, undefined, 'word-font-warning');
  wordFontWarning.hidden = true;
  status.insertBefore(wordFontWarning, wordDirtyStatus);
  function syncWordFontWarning(): void {
    const missing = officeFontWarnings();
    wordFontWarning.hidden = missing.length === 0;
    wordFontWarning.textContent = local(['缺失字体','Missing fonts']) + ' ' + missing.length;
  }
  const wordSignatureStatus = (signature: Fields): string => signature.status === 'integrity-valid'
    ? local(['签名完整性通过，证书未验证', 'Signature integrity verified, certificate unverified'])
    : signature.status === 'invalid'
      ? local(['签名失效', 'Invalid signature'])
      : local(['签名状态无法验证', 'Signature status unavailable']);
  function saveCurrentAs(): void {
    app.act(async () => {
      await commitInput(true);
      if (document?.format === 'pdf') await pdfReader?.commitTextEdit();
      await pendingMutation;
      if (document) app.saveDocumentAs(scope, document, load);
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
  const fileMenu = button(local(['文件', 'File']), event => {
    if (!document) return;
    const item = document;
    const wordSeal = item.format === 'docx' ? list(obj(snapshot.wordPackage).signatures) : [];
    app.popups.menu(event.currentTarget as HTMLElement, [
      ...(wordSeal.length ? [{
        label: local(['原始签名', 'Original signature']) + ' · ' + wordSeal.map(wordSignatureStatus).join(' · '),
        icon: 'shield-check', disabled: true, run: () => undefined,
      }] : []),
      { label: app.tr('save'), icon: 'save', run: () => quickSave.click() },
      { label: app.tr('saveAs'), icon: 'save-all', run: saveCurrentAs },
      ...(item.format === 'docx' ? [{
        label: local(['保护 Word 副本', 'Protect a Word copy']), icon: 'lock', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficePackageProtection(app, scope, document, request.signal,
            path => app.openPath(path, tab.workspaceId, undefined, tab));
        }),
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
            openWordConformanceDialog(app, scope, document, family, request.signal, openWordVersionCopy);
        }),
      }, {
        label: local(['文件版本', 'File versions']), icon: 'history', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeFileVersions(app, scope, document, request.signal, openWordVersionCopy, 'docx', showWordDiskComparison);
        }),
      }, {
        label: local(['保存审阅副本', 'Save reviewed copy']), icon: 'files', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) saveOfficeVersionCopy(app, scope, document, 'word-reviewed', request.signal, openWordVersionCopy);
        }),
      }, {
        label: local(['检查文档', 'Inspect document']), icon: 'clipboard-check', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openWordDocumentInspection(app, scope, document.name, request.signal, wordReview.caption,
            wordEditable() ? native => applyCommand({ command: native }) : undefined);
        }),
      }, {
        label: local(['自定义属性', 'Custom properties']), icon: 'list-plus', disabled: !wordEditable(), run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeCustomProperties(app, document.name, list(obj(obj(snapshot.wordPackage).properties).custom),
            request.signal, native => applyCommand({ command: native }), 'word.setCustomProperty');
        }),
      }] : []),
      ...(item.format === 'xlsx' ? [{
        label: local(['保护工作簿副本', 'Protect a workbook copy']), icon: 'lock', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficePackageProtection(app, scope, document, request.signal,
            path => app.openPath(path, tab.workspaceId, undefined, tab), 'xlsx');
        }),
      }, {
        label: local(['文件版本', 'File versions']), icon: 'history', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeFileVersions(app, scope, document, request.signal, openWordVersionCopy, 'xlsx');
        }),
      }, {
        label: local(['检查工作簿封装', 'Inspect workbook package']), icon: 'clipboard-check', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openWorkbookPackageInspection(app,scope,document.name,viewEvents.signal,document.mode !== 'edit' ? undefined : {
            file: chooseFile,
            dispatch: (command, sheet) => {
              if (sheet) command.sheetId = sheets().find(item=>item.name===sheet)?.id;
              return tools.dispatch(command);
            },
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
          if (document && request) openWorkbookSourceCompatibility(app, scope, document.name, request.signal);
        }),
      }] : []),
      ...(item.format === 'pptx' ? [{
        label: local(['文件版本', 'File versions']), icon: 'history', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeFileVersions(app, scope, document, request.signal, openWordVersionCopy, 'pptx');
        }),
      }, {
        label: local(['保护演示文稿副本', 'Protect a presentation copy']), icon: 'lock', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficePackageProtection(app, scope, document, request.signal,
            path => app.openPath(path, tab.workspaceId, undefined, tab), 'pptx');
        }),
      }, {
        label: local(['打包演示文稿依赖', 'Package presentation dependencies']), icon: 'package', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) await openPptxDependencyBundle(app,scope,request.signal,downloadOfficeAsset);
        }),
      }, {
        label: local(['检查演示文稿封装', 'Inspect presentation package']), icon: 'clipboard-check', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openPresentationPackageInspection(app, scope, document.name, viewEvents.signal,
            document.mode === 'edit' ? () => applyCommand({ command: { kind: 'document.removeDigitalSignatures' } }) : undefined);
        }),
      }, {
        label: local(['自定义属性', 'Custom properties']), icon: 'list-plus', disabled: item.mode !== 'edit', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          const properties = obj(obj(obj(snapshot.presentation).package).properties);
          if (document && request) openOfficeCustomProperties(app, document.name, list(properties.custom), request.signal,
            native => applyCommand({ command: native }), 'presentation.setCustomProperty');
        }),
      }, {
        label: local(['验证 XML 模式', 'Validate XML schema']), icon: 'file-check', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeSchemaValidation(app, scope, document.name, request.signal, 'pptx');
        }),
      }] : []),
      { label: app.tr('printPreview'), icon: 'printer', separated: true, run: () => {
        if (item.format === 'xlsx') { sheetView?.print(); officeRibbon.activate('view') }
        else app.act(() => printDocument());
      } },
      { label: local(['打印', 'Print']), icon: 'printer', run: () => app.act(printDocument) },
      { label: local(['下载原格式', 'Download in original format']), icon: 'download', run: () => download.click() },
      ...(item.format === 'pdf' ? [{ label: local(['导出全文纯文本', 'Export full text']), icon: 'file-text', run: () => app.act(() => exportPdf('text')) }] : []),
      { label: local(['文档属性', 'Document properties']), icon: 'info', separated: true, run: () => { display.properties = true; syncDisplay(); renderInspector(); syncRibbon() } },
    ]);
  }, undefined, 'office-file-menu');
  fileMenu.append(icon('chevron-down'));
  fileMenu.setAttribute('aria-haspopup', 'menu');
  function pdfToolForTab(tab: string|undefined): PdfCanvasTool {
    if (tab==='forms') return pdfFilling || snapshot.pdfCertifiedFill ? 'fill' : 'form';
    if (tab==='comment') return 'annotation';
    if (tab==='protect') return 'redaction';
    if (tab==='edit' && pdfLinkEditing) return 'link';
    return tab==='edit' || tab==='picture' ? 'content' : 'general';
  }
  const officeRibbon = createOfficeRibbon(app, ribbon, app.storage(':office-ribbon:' + id), fileMenu, [quickSave, undo, redo],
    () => document?.format === 'docx' ? 'word' : document?.format === 'xlsx' ? 'sheet' : document?.format === 'pptx' ? 'slide'
      : document?.format === 'pdf' ? 'pdf' : undefined, {
      commit: tab => document?.format==='pdf' && document.mode==='edit' ? pdfReader?.commitBeforeToolChange(pdfToolForTab(tab)) : undefined,
      refresh: () => {
        if (document?.format!=='pdf') return;
        pdfReader?.refreshTool();
        if (repeatPdfComments && documentRoot.dataset.pdfTool!=='annotation')setPdfRepeat(false);
        if (pdfTextBrush?.label && documentRoot.dataset.pdfTool!=='content')stopPdfBrush();
      },
    });
  const tools = new OfficeTools(app, native => {
    if (document?.format === 'pdf') return applyCommand({ edit: native });
    if (native.kind === 'presentation.formatTextRange' || native.kind === 'presentation.clearTextFormatting') commitInput();
    return applyCommand({ command: native });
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
    display[area] = !show(area);
    localStorage.setItem(displayKey, JSON.stringify(display));
    syncDisplay();
    if (area === 'notes') renderSlideNotes();
    renderInspector();
    syncRibbon();
    if (closingPdfPane) {
      documentRoot.focus({preventScroll:true});
      pdfReader?.restoreNativeTextSelection();
    }
  }
  function sideTitle(caption: Caption, area: 'navigation' | 'properties'): HTMLElement {
    const title = element('div', 'office-side-title');
    title.append(element('span', '', local(caption)), button(local(['关闭窗格', 'Close pane']), () => toggle(area), 'x'));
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
      stopPageReorder ??= enablePdfPageReorder(navContent, navigation, viewEvents.signal, {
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
  function exportPdfPageRanges(anchor: HTMLElement, split: boolean) {
    const state = document;
    const signal = request?.signal;
    const total = number(snapshot.pageCount);
    if (state?.format !== 'pdf' || !signal || total < 1) return;
    const selected=selectedPdfPages();
    const initial = split ? selected.length>1 ? selected.join('；') : total>1 ? '1；2–'+total : '1'
      : selected.join('，') || String(pdf);
    const caption: Caption = split ? ['拆分范围（用分号分组）', 'Split ranges (separate groups with semicolons)'] : ['抽取页码范围', 'Pages to extract'];
    app.form(anchor, [{ id:'ranges', label:local(caption), value:initial }], async values => {
      const raw = values.ranges ?? '';
      const ranges = (split ? raw.split(/[;；]/u) : [raw]).map(range => pdfPageRange(range,total,total));
      if (ranges.some(pages => !pages.length) || split && ranges.length < 2) {
        throw new Error(local(['请输入有效的页码范围', 'Enter a valid page range']));
      }
      const prefix = safeFilename(state.name.replace(/\.pdf$/iu,''),'document');
      const files: Record<string, Uint8Array<ArrayBuffer>> = {};
      for (const [index, pageNumbers] of ranges.entries()) {
        signal.throwIfAborted();
        const result = await get({ view:'page-copy', pageNumbers },signal);
        if (result.document.revision !== state.revision || document?.revision !== state.revision) {
          throw new Error(local(['PDF 已修改，请重新选择页码', 'The PDF changed. Select the page range again.']));
        }
        const name = split ? prefix + '-part-' + String(index + 1).padStart(2,'0') + '.pdf' : prefix + '-pages.pdf';
        const bytes = Uint8Array.from(atob(text(result.content.base64)), code => code.charCodeAt(0));
        files[name] = bytes;
        if (!split) downloadOfficeAsset(new Blob([bytes],{type:'application/pdf'}),name);
      }
      if (split && !signal.aborted) downloadOfficeAsset(new Blob([new Uint8Array(officeArchive(files))],{type:'application/zip'}),prefix+'-parts.zip');
    },undefined,undefined,form=>{
      const description=element('div','pdf-range-summary');
      description.setAttribute('aria-live','polite');
      const range=form.querySelector('input')!;
      const display=()=>{
        const groups=(split?range.value.split(/[;；]/u):[range.value]).map(part=>pdfPageRange(part,total,total));
        const valid=groups.every(group=>group.length>0) && (!split || groups.length>1);
        description.textContent=valid
          ? groups.map((group,i)=>(split ? local(['文件 ','File '])+(i+1)+' · ' : '')+group.map(pdfPageCaption).join('、')).join('\n')
          : local(['请核对页码和分组。','Check page numbers and groups.']);
        form.querySelector('button')!.disabled=!valid;
      };
      range.after(description);
      range.addEventListener('input',display);range.addEventListener('change',display);display();
    });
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
  navigation.append(navigationTitle, pdfOrganizeTools, navContent, pdfBookmarkPane, pdfAttachments, pdfLayers);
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
  const slidePropertyContext = element('span', 'slide-property-context');
  slidePropertyContext.hidden = true;
  propertiesTitle.insertBefore(slidePropertyContext, propertiesTitle.lastElementChild);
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
    showPdfProcessScreenProof(app, page, signal,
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
  const pdfCleanupImpact = button(local(['检查清理影响', 'Inspect cleanup impact']), () => app.act(openPdfCleanCopy), 'shield-alert');
  const pdfCompareButton = button(local(['比对 PDF', 'Compare PDFs']), choosePdfComparison, 'files');
  const pdfMediaButton = button(local(['媒体与印刷批注', 'Media and print annotations']), () => openPdfSpecialAnnotations(), 'list-checks');
  function openPdfSpecialAnnotations(activatedAnnotation?: string) {
    const lifetime = request?.signal;
    const canRead = obj(snapshot.pdfAccess).copy !== false;
    const annotations=list(snapshot.annotationIndex).filter(annotation=>!activatedAnnotation || annotation.id===activatedAnnotation);
    showPdfSpecialAnnotations(app, annotations, canRead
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
  function previewPdfOffice(format:'pptx'|'xlsx'|'docx',anchor:HTMLElement) {
    const total=number(snapshot.pageCount);
    const state=document;
    const signal=request?.signal;
    if(!total || !state || !signal) return;
    const initial=selectedPdfPages().join(',') || (total<=80 ? '1–'+total : String(pdf));
    const numberOptions=format==='xlsx'?[{id:'pdfCellMode',label:local(['单元格数值','Cell values']),value:'display',options:[
      {value:'display',label:local(['保留显示格式','Preserve display'])},
      {value:'source',label:local(['全部按原文','All as text'])},
      {value:'calculate',label:local(['可计算数值并附原文表','Numeric values with source sheets'])},
    ]}]:[];
    const layoutOptions=format==='docx'?[{id:'pdfLayout',label:local(['版面模式','Layout']),value:'flow',options:[
      {value:'flow',label:local(['流式排版，可编辑文字和表格','Reflow with editable text and tables'])},
      {value:'fixed',label:local(['固定版面，每页转成一张图片','Fixed layout with one image per page'])},
    ]}]:format==='pptx'?[{id:'pdfLayout',label:local(['版面模式','Layout']),value:'image',options:[
      {value:'image',label:local(['整页图片，保留外观','Page images with fixed appearance'])},
      {value:'editable',label:local(['可编辑对象，复杂区域转图片','Editable objects with images for complex regions'])},
    ]}]:[];
    app.form(anchor,[{id:'pages',label:local(['转换页码范围','Pages to convert']),value:initial},...numberOptions,...layoutOptions],async ({pages='',pdfCellMode,pdfLayout})=>{
      const selected=pdfPageRange(pages,total,80);
      if(!selected.length) throw new RangeError(local(['请选择 1 至 80 个有效 PDF 页码。','Choose 1 to 80 valid PDF pages.']));
      const converted=await get({view:'pdf-'+format+'-conversion',pages:selected,...(format==='xlsx'?{pdfCellMode}:{pdfLayout})},signal);
      signal.throwIfAborted();
      if(converted.document.revision!==state.revision || document?.revision!==state.revision) {
        throw new Error(local(['PDF 已修改，请重新预览转换。','The PDF changed. Preview the conversion again.']));
      }
      if(format==='docx') {
        showPdfDocxConversion(app,converted.content,signal,downloadOfficeAsset,
          (word,viewport)=>renderWordPapers(word,viewport,false,true,true));
      } else if(format==='pptx'){
        showPdfPptxConversion(app,converted.content,signal,downloadOfficeAsset,async (row,container,live)=>{
          const model=obj(row.model);
          const base={slideSize:converted.content.dimensions,slides:list(converted.content.slides).map(s=>obj(s.model))};
          const media=new Map(list(row.media).map(item=>[text(item.key),text(item.resource)]));
          const requests:Promise<unknown>[]=[];
          const track=(work:Promise<unknown>)=>{requests.push(work)};
          const load=async(source:string)=>{
            const id=media.get(source.replace(/^echo-resource:/u,''));
            if(!id)throw new Error(local(['缺少幻灯片资源','Missing slide resource']));
            const blob=await app.resourceBlob(id);
            live.throwIfAborted();
            const url=URL.createObjectURL(blob);
            live.addEventListener('abort',()=>URL.revokeObjectURL(url),{once:true});
            return url;
          };
          const work={signal:live,load,track,url:(id:string)=>{const value=load(id);track(value);return value},
            ready:async()=>{await Promise.all(requests);live.throwIfAborted()}};
          const surface=slideCanvas(base,model,true);
          container.replaceChildren(surface);
          slideSurface(base,model,true,undefined,surface,undefined,work);
          await work.ready();
        });
      }else showPdfXlsxConversion(app,converted.content,signal,downloadOfficeAsset);
    },undefined,undefined,form=>{
      const summary=element('div','pdf-range-summary');
      summary.setAttribute('role','status');
      const range=form.querySelector('input')!;
      const update=()=>{
        const pages=pdfPageRange(range.value,total,80);
        range.setAttribute('aria-invalid',String(!pages.length));
        summary.textContent=pages.length?pdfRangeCaption(snapshot,pages):
          local(['请输入有效的物理页码，每次最多 80 页。','Enter valid physical page numbers, at most 80 at a time.']);
        form.querySelector('button')!.disabled=!pages.length;
      };
      range.addEventListener('input',update);form.prepend(summary);update();
    });
  }
  const wordPrintButton = button(app.tr('printPreview'), () => app.act(() => printDocument()), 'printer');
  const slidePrintButton = button(app.tr('printPreview'), () => app.act(() => printDocument()), 'printer');
  const wordNavigation = button(local(['文档导航', 'Document navigation']), () => toggle('navigation'), 'panel-left');
  const setWordLayout = (layout: WordLayout) => {
    wordViewportToRestore = wordViewportAnchor();
    wordLayout = wordLayout === layout ? 'pages' : layout;
    localStorage.setItem(wordLayoutKey, wordLayout);
    controls(); content();
  };
  const wordWebLayout = button(local(['网页布局', 'Web layout']), () => setWordLayout('web'), 'globe');
  const wordOutlineLayout = button(local(['大纲视图', 'Outline view']), () => setWordLayout('outline'), 'list-tree');
  const wordTone = button(local(['护眼色', 'Paper tint']), () => {
    wordPaperTone = !wordPaperTone;
    localStorage.setItem(wordToneKey, wordPaperTone ? 'warm' : 'original');
    syncDisplay();
  }, 'sun');
  const wordCommentsButton = button(local(['批注窗格', 'Comments pane']), wordComments.toggle, 'message-square');
  const wordCompareButton = button(local(['比对 DOCX', 'Compare DOCX']), chooseWordComparison, 'files');
  const slideNavigation = button(local(['幻灯片导航', 'Slide navigation']), () => toggle('navigation'), 'panel-left');
  const slideNotesButton = button(local(['显示讲者备注', 'Show speaker notes']), () => toggle('notes'), 'notebook-pen');
  slideNotesButton.setAttribute('aria-controls', notes.id);
  const slideCopyReads = button(local(['按阅读顺序复制', 'Copy in reading order']), copySlideReadingOrder, 'copy');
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
    const edit = document?.mode === 'edit';
    const masterView = edit && document?.format === 'pptx' && slideMasterSelection;
    const closeNavigation = navigationTitle.querySelector('button');
    if (closeNavigation) closeNavigation.hidden = Boolean(masterView);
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
    navContent.hidden = attachments || layers || bookmarks;
    pdfBookmarkPane.hidden=!bookmarks;
    pdfAttachments.hidden = !attachments;
    pdfLayers.hidden = !layers;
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
    wordPairButton.setAttribute('aria-pressed',String(wordPair.paired()));
    wordWebLayout.setAttribute('aria-pressed', String(wordLayout === 'web'));
    wordOutlineLayout.setAttribute('aria-pressed', String(wordLayout === 'outline'));
    wordTone.setAttribute('aria-pressed', String(wordPaperTone));
    if (document?.format === 'docx') workspace.dataset.wordPaperTone = !edit && wordPaperTone ? 'warm' : 'original';
    else delete workspace.dataset.wordPaperTone;
    wordCommentsButton.setAttribute('aria-pressed', String(wordComments.open));
    const slideReview = document?.format === 'pptx' && !masterView && slideInspector === 'comments';
    properties.toggleAttribute('data-slide-format-pane', document?.format === 'pptx' && !masterView && slideInspector === 'properties');
    properties.hidden = snapshot.pdfLegacyPageReorderOnly === true || (!edit && !slideReview) || !show('properties') || document?.format === 'docx' && wordComments.open;
    if (properties.hidden && pdfOcrVisible) pdfReader?.clearOcrRegion();
    propertiesGrip.hidden = properties.hidden;
    const width = Number(localStorage.getItem(paneWidthKey()));
    if (!propertiesGrip.hidden && width > 0) properties.style.setProperty('--word-properties-width', width + 'px');
    ruler.hidden = snapshot.pdfLegacyPageReorderOnly === true || !edit || !show('ruler');
    rulerTrack.hidden = document?.format === 'docx' || document?.format === 'pptx' && !masterView;
    updateSlideRulers?.();
    refreshWordRulers?.();
    workspace.dataset.guides = String(edit && show('guides'));
    workspace.dataset.grid = String(edit && document?.format === 'pptx' && show('grid'));
    workspace.dataset.marks = String(edit && show('marks'));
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
      && (pdfTarget.image===image || samePdfEditorNode(selected,pdfTarget.image?.editTarget??pdfTarget.image?.replacementTarget))
      && (!image.occurrenceId || pdfTarget.image?.occurrenceId===image.occurrenceId)
      && obj(snapshot.pdfAccess).modify!==false && snapshot.pdfCertifiedAnnotationsOnly!==true;
    const stale=()=>new Error(local(['页面或选区已变化，请重新选择图片。','The page or selection changed. Select the image again.']));
    if(!current()){ app.alert(stale());return }
    chooseFile(['替换选中的图片实例','Replace the selected image instance'],anchor,['png','jpeg','jpg'],async file=>{
      if (!current()) throw stale();
      const edit=(fit:PdfImageFit)=>({operation:'replaceImageOccurrence',pageNumber:page,imageName:image.name,
        target:image.editTarget ?? image.replacementTarget,mimeType:file.mime,dataBase64:file.base64,fit});
      showPdfImageReplacement(app,anchor,file,owner.name,page,viewEvents.signal,async (fit,cancel)=>{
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

  async function readOfficeFile(path: string, extensions: readonly string[]): Promise<OfficeFile> {
    const mimeByExtension: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
      mp4: 'video/mp4', webm: 'video/webm', mp3: 'audio/mpeg', wav: 'audio/wav', m4a: 'audio/mp4', svg: 'image/svg+xml', ttf: 'font/ttf' };
    const name = path.split(/[\\/]/u).at(-1) ?? path;
    const extension = name.split('.').at(-1)?.toLowerCase() ?? '';
    if (extensions.length && !extensions.includes(extension)) throw new Error(local(['请选择支持的文件格式', 'Choose a supported file format']) + ' · ' + extensions.join(', '));
    const inspected = await invoke(app, 'file_inspect', { path }, scope.workspace);
    const file = obj(inspected.value);
    if (number(file.size) > 20 * 1024 * 1024) throw new Error(local(['插入的文件不能超过 20 MiB', 'Inserted files must be at most 20 MiB']));
    const asset = await app.api<{ id: string }>('resource.import', { path, workspace: scope.workspace });
    const blob = await app.resourceBlob(asset.id);
    const bytes = new Uint8Array(await blob.arrayBuffer());
    let binary = '';
    for (let index = 0; index < bytes.length; index += 8192) binary += String.fromCharCode(...bytes.subarray(index, index + 8192));
    return { path,name,mime:mimeByExtension[extension] ?? blob.type ?? 'application/octet-stream',base64:btoa(binary) };
  }

  function chooseFile(caption: Caption, _anchor: HTMLElement, extensions: readonly string[], run: (data: OfficeFile) => Promise<void>): void {
    openPathPicker(app,{ kind:'file',title:local(caption),accept:app.tr('confirm'),workspace:scope.workspace,
      confirm:async ([path]) => run(await readOfficeFile(path,extensions)),
    });
  }
  function chooseFiles(caption: Caption, extensions: readonly string[], run: (data: OfficeFile[]) => Promise<void>): void {
    openPathPicker(app,{ kind:'file',multiple:true,title:local(caption),accept:app.tr('confirm'),workspace:scope.workspace,
      confirm:async paths => {
        if (paths.length > 16) throw new Error(local(['每次最多导入 16 张图片','Import up to 16 pictures at a time']));
        const data: OfficeFile[] = [];
        let size = 0;
        for (const path of paths) {
          const next = await readOfficeFile(path,extensions);
          size += next.base64.length;
          if (size > 80 * 1024 * 1024) throw new Error(local(['所选图片超过导入大小上限','The selected pictures exceed the import limit']));
          data.push(next);
        }
        await run(data);
      },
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
    if (find.value.trim()) app.act(() => showSlideMatches(anchor, find.value.trim()));
    else searchForm(anchor);
  }, 'list-filter');
  const wordFindRuns = (paragraph?: Fields) => list(paragraph?.runs).map(run => ({ text: text(run.text), format: { ...run, ...obj(run.style) } }));
  function captureWordFindStory(target: EventTarget | null): void {
    if (document?.format !== 'docx' || !(target instanceof Element) || !documentRoot.contains(target)) return;
    const story = target.closest<HTMLElement>('.word-page-story, .word-note-entry');
    const page = story?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage;
    const note = story?.querySelector<HTMLElement>('[data-word-note-back]')?.dataset.wordNoteBack;
    wordFindStory = story && page ? {
      name: note?.split(':', 1)[0] || story.dataset.wordStory || (story.tagName === 'HEADER' ? 'header' : 'footer'), page, note,
    } : undefined;
  }
  documentRoot.addEventListener('pointerdown', event => captureWordFindStory(event.target));
  documentRoot.addEventListener('focusin', event => captureWordFindStory(event.target));
  function advancedWordSearch(replace: boolean): void {
    if (document?.format !== 'docx') return;
    wordSearchDialog?.close();
    const selectedStory = wordFindStory;
    const storyCaption = selectedStory?.name === 'header' ? local(['页眉','Header']) : selectedStory?.name === 'footer'
      ? local(['页脚','Footer']) : selectedStory?.name === 'footnote' ? local(['脚注','Footnote'])
      : selectedStory?.name === 'endnote' ? local(['尾注','Endnote']) : local(['正文','Main text']);
    const selectedFormat = wordFindFormatting(wordFindRuns(wordTarget.paragraph), wordTarget.start ?? 0, wordTarget.end ?? 0);
    const dialog = openWordAdvancedFind(app, host, replace, {
      story: storyCaption,
      format: selectedFormat,
      search(query, currentStory, options) {
        const groups: WordFindGroup[] = [];
        if (currentStory && selectedStory) {
          const page = '.office-page[data-document-page="' + CSS.escape(selectedStory.page) + '"]';
          const story = selectedStory.note
            ? '.word-note-entry:has([data-word-note-back="' + CSS.escape(selectedStory.note) + '"])'
            : page + ' .word-page-story[data-word-story="' + CSS.escape(selectedStory.name) + '"]';
          const paragraphs = [...documentRoot.querySelectorAll<HTMLElement>(story + ' p')].map(node => ({
            nodes: [node], text: node.textContent || '',
          }));
          groups.push({ story: storyCaption, paragraphs });
        } else {
          let lastContainer = '';
          const rendered = new Map<string, WordFindGroup['paragraphs'][number]>();
          for (const node of documentRoot.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
            if (node.closest('[data-word-repeated-header], .word-page-story, .word-page-notes')) continue;
            const id = node.dataset.paragraph!;
            const retained = rendered.get(id);
            if (retained) { retained.nodes.push(node); continue }
            const model = wordNodes.get(id);
            if (!model) continue;
            const container = node.closest<HTMLElement>('[data-word-cell]')?.dataset.wordCell || 'body';
            if (container !== lastContainer) {
              lastContainer = container;
              groups.push({ story: local(['正文','Main text']), paragraphs: [] });
            }
            const runs = wordFindRuns(model);
            const paragraph = { id, text: text(model.text), nodes: [node], runs,
              editable: wordEditable() && obj(snapshot.word).trackChanges !== true && isWordTextEditable(list(model.runs)) };
            rendered.set(id, paragraph);
            groups.at(-1)!.paragraphs.push(paragraph);
          }
        }
        return { revision: document?.revision ?? -1, matches: wordFindMatches(groups, query, options) };
      },
      select(hit: WordFindHit) {
        const locate = ({ source, offset }: WordFindHit['first'], end: boolean): HTMLElement | undefined =>
          source.nodes.find(node => offset < wordFragmentEnd(node) || end && offset === wordFragmentEnd(node)) ?? source.nodes.at(-1);
        const start = locate(hit.first, false);
        const end = locate(hit.last, true);
        if (!start || !end || !start.isConnected || !end.isConnected) return;
        const page = Number(start.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
        if (page) openPage?.(page);
        const a = wordTextPoint(start, hit.first.offset);
        const b = wordTextPoint(end, hit.last.offset);
        const range = window.document.createRange();
        range.setStart(a.node, a.offset);
        range.setEnd(b.node, b.offset);
        clearWordSearch();
        CSS.highlights.set('echo-word-find', wordSearchHighlight = new Highlight(range));
        selectMatch(range);
      },
      async replace(revision, ranges, replacement) {
        if (document?.revision !== revision || !wordEditable()) {
          throw new Error(local(['文档已更改，请重新预览。', 'The document changed. Preview the replacements again.']));
        }
        await applyCommand({ command: { kind: 'word.replaceFoundRanges', ranges, replacement } });
      },
    });
    wordSearchDialog = dialog;
    const place = () => {
      if (!dialog.open) return;
      const bodyTop = documentRoot.getBoundingClientRect().top;
      const origin = dialog.offsetParent?.getBoundingClientRect().top ?? 0;
      dialog.style.top = Math.max(8, Math.round(bodyTop - origin) + 6) + 'px';
    };
    const observer = new ResizeObserver(place);
    observer.observe(documentRoot);
    dialog.addEventListener('close', () => observer.disconnect(), { once: true });
    place();
  }
  function openSheetSearch(replace: boolean): void {
    if (document?.format !== 'xlsx' || document.mode !== 'edit') return;
    sheetSearchDialog?.close();
    const dialog = openSheetFindReplace(app,host,replace,{
      initial: find.value,
      selection: sheetTarget,
      async search(criteria) {
        commitInput();
        await pendingMutation;
        if (document?.format !== 'xlsx' || document.mode !== 'edit') throw new Error(local(['工作表已关闭','The worksheet closed']));
        const revision = document.revision;
        const { content } = await get({view:'search',...criteria},request?.signal);
        if (document?.revision !== revision) throw new Error(local(['工作簿已更改，请重新查找','The workbook changed. Search again.']));
        return { revision, matches: list(content.matches) as SheetFindHit[], truncated: content.truncated === true };
      },
      locate: (sheet,cell) => { sheetView?.locate(sheet,cell) },
      async write(revision, commands) {
        if (document?.revision !== revision || document.mode !== 'edit') throw new Error(local(
          ['工作簿已更改，请重新预览替换。','The workbook changed. Preview the replacements again.']));
        await applyCommand({ command: commands.length === 1 ? commands[0] : { kind:'document.batch',commands } });
      },
    });
    sheetSearchDialog = dialog;
    const place = () => {
      if (!dialog.open) return;
      const top = documentRoot.getBoundingClientRect().top - (dialog.offsetParent?.getBoundingClientRect().top ?? 0);
      dialog.style.top = Math.max(8,Math.round(top)+6)+'px';
    };
    const observer = new ResizeObserver(place);
    observer.observe(documentRoot);
    dialog.addEventListener('close',()=>observer.disconnect(),{once:true});
    place();
  }
  function searchForm(anchor: HTMLElement, replace?: boolean): void {
    if(document?.format==='pdf') {openPdfResults(anchor);return}
    const inSheet = document?.format === 'xlsx';
    if (inSheet && document?.mode === 'edit') { openSheetSearch(replace === true); return }
    const inSlides = document?.format === 'pptx' && !replace;
    app.form(anchor, [{ id: 'query', label: app.tr('find'), value: find.value }, ...(replace ? [{ id: 'replacement', label: app.tr('replaceWith') }]
      : inSheet ? [{ id: 'queryMode', label: local(['查找范围', 'Look in']), options: [
        { value: 'value', label: local(['值', 'Values']) }, { value: 'formula', label: local(['公式', 'Formulas']) },
        { value: 'annotation', label: local(['备注和批注', 'Notes and comments']) },
      ] }] : inSlides && document?.mode === 'edit' ? [{ id: 'queryMode', label: local(['查找范围', 'Look in']), options: [
        { value: 'slide', label: local(['当前幻灯片', 'Current slide']) },
        { value: 'all', label: local(['全部幻灯片', 'All slides']) },
      ] }] : [])], async ({ query, queryMode }) => {
        if (!query?.trim()) return;
        find.value = query;
        if (inSheet) {
          const signal = request?.signal;
          const { content } = await get({ view: 'search', query: query.trim(), queryMode }, signal);
          if (signal?.aborted) return;
          const matches = list(content.matches);
          if (!matches.length) { app.alert(app.tr('noMatch')); return }
          app.popups.menu(anchor, matches.map(match => ({ label: text(match.name) + '!' + text(match.ref),
            shortcut: String(match.text ?? '').replace(/\s+/gu, ' ').slice(0, 80), run: () => { sheetView?.locate(text(match.sheet), text(match.ref)) } })),
          { caption: local(['查找结果', 'Find results']) });
          return;
        }
        if (inSlides) {
          await showSlideMatches(anchor, query.trim(), queryMode === 'slide' ? slide + 1 : undefined);
          return;
        }
        await findText(query);
      });
  }
  const rtdConnection = crypto.randomUUID();
  const rtdFeed = createSheetRtdFeed({ signal: viewEvents.signal,
    async update(payload) { await get({ view: 'rtd-feed', payload, connection: rtdConnection }, viewEvents.signal) },
    async read(path) {
      const inspected = await invoke(app, 'file_inspect', { path }, scope.workspace, viewEvents.signal);
      if (number(obj(inspected.value).size) > 262_144) throw new Error('Real-time data source is unavailable');
      const source = await app.fileText({ path, encoding: 'utf-8' }, { workspace: scope.workspace }, viewEvents.signal);
      return source.text;
    },
    changed() { sheetView?.refreshLiveValues() },
  });
  function sheetRtd(anchor: HTMLElement): void {
    const source = rtdFeed.current();
    app.popups.menu(anchor, [
      { label: local(['选择实时数据 JSON 文件','Choose a real-time data JSON file']), icon: 'file-json', run: () =>
        chooseFile(['实时数据源','Real-time data source'], anchor, ['json'], async ({ path, name, base64 }) => {
          const payload = new TextDecoder('utf-8', { fatal: true }).decode(Uint8Array.from(atob(base64), char => char.charCodeAt(0)));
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
  const view: OfficeView = { tools, pageTools, show, toggle, file: chooseFile, files: chooseFiles, navigate: page => openPage?.(page),
    search: replace => searchForm(ribbon, replace),
    sheetRtd,
    sheetAttachment:downloadSheetAttachment,
    sheetCamera:addSheetCamera,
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
  wordMailMerge = createWordMailMerge(view, {
    snapshot: () => obj(snapshot.word),
    reload: load,
    export: async request => {
      commitInput();
      await pendingMutation;
      return (await get({ view: 'word-mail-merge-export', ...request })).content;
    },
    print: projected => printWordDocument(projected),
  });

  function currentSlide(): Fields { return list(obj(snapshot.presentation).slides)[slide] ?? {} }
  function slideViewSource() {
    const base = obj(snapshot.presentation);
    const size = obj(base.slideSize);
    return { name: document?.name ?? tab.name, width: number(size.width) || 12_192_000, height: number(size.height) || 6_858_000,
      pages: list(base.slides).map(item => ({ id: text(item.id), label: slideTitle(item), hidden: item.hidden === true })),
      sections: list(base.sections) };
  }
  function showSlideCompanion(): void {
    if (slideCompanion?.dialog.open) {
      slideCompanion.dialog.focus();
      return;
    }
    if (document?.format !== 'pptx') return;
    slideCompanion = openSlideCompanion(app, {
      source: slideViewSource, active: slide + 1, key: savedSlide, parent: viewEvents.signal,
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
    slideSorter = openSlideSorter(app, {
      source: slideViewSource, active: slide + 1, parent: viewEvents.signal,
      render: index => {
        const base = obj(snapshot.presentation);
        return slideSurface(base, list(base.slides)[index]!, true);
      },
      navigate: page => openPage?.(page),
      apply: commands => applyCommand({ command: { kind: 'document.batch', commands } }),
    });
  }
  function slideNativeSelection(): SlideNativeSelection | undefined {
    const page = currentSlide();
    const slideId = text(page.id);
    if (!slideId) return;
    const available = new Set(slideTargets(list(page.elements)).map(({ shape }) => text(shape.id)));
    const ids = shapeIds.filter(id => available.has(id));
    const range = slideTextRange?.slideId === slideId && ids.includes(slideTextRange.shapeId) ? { ...slideTextRange } : undefined;
    return { slideId, ids, cell: ids.length === 1 ? slideCell : undefined, range };
  }
  function slideCanvasTextSelection(shape: HTMLElement, slideId: string): SlideTextRange | undefined {
    const selection = window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed || !shape.dataset.slideShape) return;
    const selected = selection.getRangeAt(0);
    const position = (node: Node, offset: number) => {
      const run = (node instanceof Element ? node : node.parentElement)?.closest<HTMLElement>('[data-slide-text-offset]');
      if (!run || run.closest('[data-slide-shape]') !== shape) return;
      const length = Number(run.dataset.slideTextLength);
      if (!Number.isSafeInteger(length) || length !== run.textContent?.length) return;
      const prefix = window.document.createRange();
      prefix.setStart(run, 0);
      prefix.setEnd(node, offset);
      return Number(run.dataset.slideTextOffset) + prefix.toString().length;
    };
    const start = position(selected.startContainer, selected.startOffset);
    const end = position(selected.endContainer, selected.endOffset);
    if (start === undefined || end === undefined || end <= start) return;
    return { slideId, shapeId: shape.dataset.slideShape, start, end };
  }
  function jumpToNativeSlide(slideId: string): HTMLElement | undefined {
    const index = list(obj(snapshot.presentation).slides).findIndex(item => item.id === slideId);
    if (index < 0) return;
    if (slide !== index) openPage?.(index + 1);
    return documentRoot.querySelector<HTMLElement>(`.slide-surface[data-document-page="${index + 1}"]`) ?? undefined;
  }
  function restoreSlideNativeSelection(selection: SlideNativeSelection): void {
    const surface = jumpToNativeSlide(selection.slideId);
    if (!surface) return;
    const shapes = new Map(slideTargets(list(currentSlide().elements)).map(({ shape }) => [text(shape.id), shape]));
    const ids = selection.ids.filter(id => shapes.has(id));
    const cell = selection.cell && surface.querySelector(`[data-slide-cell="${CSS.escape(selection.cell)}"]`) ? selection.cell : undefined;
    setSlideSelection(ids, surface, cell);
    const range = selection.range;
    if (range && ids.includes(range.shapeId)) {
      const maximum = text(shapes.get(range.shapeId)?.text).length;
      slideTextRange = { ...range, start: Math.min(maximum, range.start), end: Math.min(maximum, range.end) };
      paintSlideTextRange();
    }
  }
  function paintSlideTextRange(): void {
    if (!CSS.highlights || document?.format !== 'pptx') return;
    const selected = slideTextRange;
    const shape = selected && documentRoot.querySelector(`.slide-surface[data-document-page="${slide + 1}"] [data-slide-shape="${CSS.escape(selected.shapeId)}"]`);
    if (!selected || selected.end <= selected.start || !shape || selected.slideId !== currentSlide().id) {
      CSS.highlights.delete('office-slide-selection');
      return;
    }
    const ranges: Range[] = [];
    for (const span of shape.querySelectorAll<HTMLElement>(':scope > .slide-text-box [data-slide-text-offset]')) {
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
    drawingTool = drawing;
    slideBrush = brush;
    if (drawing) documentRoot.dataset.slideDrawTool = drawing.kind;
    else delete documentRoot.dataset.slideDrawTool;
    if (brush) documentRoot.dataset.slideBrush = brush.kind;
    else delete documentRoot.dataset.slideBrush;
    syncRibbon();
  }

  function startSlideDrawing(tool: SlideDrawingTool): void {
    configureSlideTool(drawingTool?.kind === tool.kind && (tool.kind !== 'preset' || drawingTool.kind === 'preset'
      && drawingTool.preset === tool.preset) ? undefined : tool);
  }

  async function startSlideBrush(kind: 'format' | 'animation'): Promise<void> {
    if (slideBrush?.kind === kind) { configureSlideTool(); return }
    const slideId = currentSlide().id;
    const shapeId = shapeIds[0];
    if (!slideId || shapeIds.length !== 1 || !shapeId) return;
    const ready = pendingMutation.then(async () => {
      const clip = (await get({ view: 'shape-clipboard', slideId, shapeIds: [shapeId], includeTiming: kind === 'animation' })).content;
      const dataBase64 = text(clip.dataBase64);
      if (!dataBase64 || kind === 'animation' && clip.hasTiming !== true) {
        throw new Error(local(['该对象没有可应用的动画', 'This object has no transferable animation']));
      }
      return dataBase64;
    });
    const capturing = { kind, slideId, shapeId, ready };
    configureSlideTool(undefined, capturing);
    try { await ready }
    catch (error) {
      if (slideBrush === capturing) configureSlideTool();
      throw error;
    }
  }

  async function useSlideBrush(item: Fields, shape: Fields): Promise<void> {
    const brush = slideBrush;
    if (!brush || brush.slideId === item.id && brush.shapeId === shape.id) return;
    const dataBase64 = await brush.ready;
    if (slideBrush !== brush || document?.mode !== 'edit') return;
    const kind = brush.kind === 'format' ? 'presentation.paintShapeFormat' : 'presentation.paintShapeAnimation';
    await applyCommand({ command: { kind, slideId: item.id, shapeId: shape.id, dataBase64, sameDocument: true } });
    if (slideBrush === brush) configureSlideTool();
  }

  async function copySlideObjects(): Promise<void> {
    const slideId = currentSlide().id;
    const copiedIds = [...shapeIds];
    if (!slideId || !copiedIds.length) return;
    const previous = slideClipboard.get(app);
    const ready = pendingMutation.then(async () => {
      const result = await get({ view: 'shape-clipboard', slideId, shapeIds: copiedIds });
      const dataBase64 = text(result.content.dataBase64);
      if (!dataBase64) throw new Error(local(['未能复制所选对象', 'Unable to copy the selected objects']));
      return dataBase64;
    });
    const clip = { origin: id, ready };
    slideClipboard.set(app, clip);
    try { await ready }
    catch (error) {
      if (slideClipboard.get(app) === clip) {
        if (previous) slideClipboard.set(app, previous);
        else slideClipboard.delete(app);
      }
      throw error;
    } finally { if (!disposed) syncRibbon() }
  }

  async function cutSlideObjects(): Promise<void> {
    const item = currentSlide();
    const ids = slideSelectionRoots(list(item.elements), shapeIds);
    const revision = document?.revision;
    if (!ids.length) return;
    await copySlideObjects();
    if (document?.revision !== revision || currentSlide().id !== item.id) return;
    const commands = ids.map(shapeId => ({ kind: 'presentation.deleteShape', slideId: item.id, shapeId }));
    await applyCommand({ command: commands.length === 1 ? commands[0] : { kind: 'document.batch', commands } });
  }

  async function pasteSlideObjects(): Promise<void> {
    const clip = slideClipboard.get(app);
    const slideId = currentSlide().id;
    if (!clip || !slideId) return;
    await pendingMutation;
    const dataBase64 = await clip.ready;
    if (disposed) return;
    await applyCommand({ command: { kind: 'presentation.pasteShapes', slideId, sameDocument: clip.origin === id, dataBase64 } });
  }

  function selectSlideAnimation(animationId: string, targetId: string): void {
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
    row?.querySelector<HTMLButtonElement>('.office-slide-animation-name')?.focus({ preventScroll: true });
  }

  function toggleSlideInspector(kind: SlideInspector): void {
    display.properties = slideInspector !== kind || !show('properties');
    slideInspector = kind;
    localStorage.setItem(displayKey, JSON.stringify(display));
    syncDisplay();
    syncRibbon();
    if (document?.mode === 'read') renderInspector();
  }

  function locateSlideComment(key: string, page: number, { shapeId, range }: SlideCommentTarget): void {
    slideCommentSelection.active = key;
    openPage?.(page);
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
      target.tabIndex = -1;
      target.focus({ preventScroll: true });
      target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    } else if (document?.mode === 'edit' && surface) {
      setSlideSelection([], surface);
    }
    renderInspector();
  }

  function switchSlideMaster(partPath?: string): void {
    slideMasterSelection = partPath === undefined ? undefined : { partPath };
    content();
  }

  function hasSheetAnnotations(): boolean {
    return sheets().some(sheet => sheet.state !== 'hidden' && sheet.state !== 'veryHidden'
      && (list(obj(sheet.review).classicComments).length > 0 || list(obj(sheet.review).conversations).length > 0));
  }

  function showSheetAnnotations(anchor: HTMLElement, mode: SheetReviewRequest, target: Pick<SheetSelection, 'sheet' | 'cell'> | undefined = sheetTarget): void {
    if (document?.format !== 'xlsx' || !target) return;
    openSheetReview(app, anchor.getBoundingClientRect(), target, mode, {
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
    openSheetRevisionHistory(app, anchor, sheetTarget, async (fields, signal) => {
      await pendingMutation;
      return (await get(fields, signal)).content;
    }, (sheet, start, end) => { sheetView?.locate(sheet, start, end) });
  }

  function syncRibbon(): void {
    if (!wordAssistance.pane.hidden) wordAssistance.update();
    if (!document || document.mode !== 'edit') return;
    undo.disabled = !document.canUndo;
    redo.disabled = !document.canRedo;
    const current = currentSlide();
    const shapes = slideTargets(list(current.elements)).map(({ shape }) => shape).filter(shape => shapeIds.includes(text(shape.id)));
    const tabs = document.format === 'docx' ? wordRibbon(view, obj(snapshot.word), wordTarget, wordSection, wordReview, wordComments,
      (story, focusPageNumber) => editPageStory(story, undefined, focusPageNumber), (id, members) => {
        const hit = jumpToWordRevision?.(members);
        if (!hit) return;
        wordReview.select(id);
        scheduleRibbon();
      }, chooseWordComparison, selectedEquation ? {
        linear: equationModes.linear(selectedEquation),
        switch: linear => app.act(() => switchWordEquationView(linear)),
      } : undefined, {
        codes: wordFieldCodes,
        toggle: () => { wordFieldCodes = !wordFieldCodes; content() },
        settle: settleDocumentWordFields,
        paginateReference: async source => {
          const response = await get({ view: 'word-referenced-document', ...source });
          const referenced = obj(response.content.word);
          const measuring = element('div', 'document-body office-print-measure');
          measuring.style.width = '1640px';
          measuring.setAttribute('aria-hidden', 'true');
          host.append(measuring);
          try {
            const pages = renderWordPapers(referenced, measuring, false, true, true);
            return wordFieldPagination(pages, list(referenced.sections));
          } finally { measuring.remove() }
        },
        refresh: ids => ({
          kind: 'word.refreshFields',
          timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
          userProfile: readWordFieldProfile(),
          ...(ids ? { fieldIds: ids } : {}),
          ...(wordPapers.length ? { pagination: wordFieldPagination(wordPapers, list(obj(snapshot.word).sections)) } : {}),
        }),
      }, {
        available: Boolean(wordClipboardSelection()), cut: () => app.act(cutWord), paste: mode => app.act(() => pasteWord(mode)),
      }, advancedWordSearch, {
        available: Boolean(brushFormat()), armed: Boolean(wordFormatBrush),
        toggle: () => setWordFormatBrush(wordFormatBrush ? undefined : brushFormat()),
      }, wordEditable() ? {
        canSuggest: Boolean(wordSuggestionTarget()), suggest: anchor => app.act(() => showWordSuggestions(anchor)),
        configure: anchor => openWordAutoCorrect(app, anchor, selectedWordLocale()),
      } : undefined, { open: wordPair.open, enabled: wordPair.paired() }, wordMailMerge, {
        active: wordDesignMode,
        toggle: () => { wordDesignMode = !wordDesignMode; content() },
      }, {
        count: anchor => {
          const input = window.document.activeElement;
          const selection = input instanceof HTMLTextAreaElement && documentRoot.contains(input) && input.matches('.document-inline-input')
            ? input.value.slice(input.selectionStart, input.selectionEnd)
            : plainWordSelection(documentRoot, window.getSelection());
          showWordCount(view.tools, anchor, selection, () => Array.from(wordBodyText(list(obj(snapshot.word).blocks))).join('\n'));
        },
        copy: wordCopySelection.open,
        review: showWordAssistance,
        presentation: anchor => {
          const selection = currentWordRange();
          showWordSelectionSlides(tools, anchor, selection ? wordSelectionSlides(list(obj(snapshot.word).blocks), selection) : []);
        },
      }, { active: pictureCrop?.drawingId, start: startWordPictureCrop, apply: applyWordPictureCrop, cancel: () => closeWordPictureCrop() })
      : document.format === 'xlsx' ? sheetRibbon(view, sheets(), () => sheetTarget, selectedDrawing, obj(obj(snapshot.workbook).calculation),
        list(obj(snapshot.workbook).namedStyles), obj(obj(snapshot.workbook).theme), obj(obj(snapshot.workbook).protection),
        () => list(obj(snapshot.workbook).definedNameEntries),
        auditFormula, sheetTraces.length > 0, editSheetNumberFormat, (anchor, selection) => {
          const sheet = sheets().find(entry => entry.id === selection.sheet);
          const rule = list(sheet?.dataValidations).find(item => Array.isArray(item.ranges) && item.ranges.some(range => {
            const area = sheetRange(String(range));
            return area && selection.row >= area.start.row && selection.row <= area.end.row
              && selection.column >= area.start.column && selection.column <= area.end.column;
          }));
          openSheetDataValidation(app, anchor, selection.sheet, selection.range, rule as SheetValidationRule | undefined, command => tools.dispatch(command));
        }, (anchor, selection) => {
          const sheet = sheets().find(entry => entry.id === selection.sheet);
          const rules = list(sheet?.conditionalFormattingRules) as unknown as SheetConditionalRule[];
          openSheetConditionalFormatting(app, anchor, selection.sheet, selection.range, rules, command => tools.dispatch(command),
            rule => sheetView?.previewConditional(selection.sheet, rule));
        }, (tool, anchor, selection) => {
          const read = async (fields: Fields, signal: AbortSignal) => {
            await pendingMutation;
            return (await get(fields, signal)).content;
          };
          const apply = (command: Fields) => tools.dispatch(command);
          const locate = (cell: string) => { sheetView?.locate(selection.sheet, cell); };
          if (tool === 'splitWorksheet') openSheetWorkbookSplit(app,anchor,selection.range,async (criteria,signal)=>{
            commitInput();
            await pendingMutation;
            signal.throwIfAborted();
            const revision=document?.revision ?? -1;
            const {content}=await get({view:'selection-split',sheet:selection.sheet,...criteria},signal);
            if (document?.revision!==revision) throw new Error(local(['工作簿已更改，请重新预览。','The workbook changed. Preview it again.']));
            return {revision,groups:list(content.groups).map(row=>({name:text(row.name),rows:number(row.rows)})),commands:list(content.commands)};
          },async plan=>{
            if (document?.revision!==plan.revision || document.mode!=='edit') throw new Error(local(
              ['工作簿已更改，请重新预览。','The workbook changed. Preview it again.']));
            await applyCommand({command:{kind:'document.batch',commands:plan.commands}});
            return document?.revision!==plan.revision;
          });
          else if (tool === 'whatIfScenario' || tool === 'whatIfTable' || tool === 'whatIfSeek') {
            openSheetWhatIf(app,anchor,tool,selection,read,apply);
          }
          else if (tool === 'solver') openSheetSolver(app,anchor,selection,async (criteria,signal)=>{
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
          else if (tool === 'spelling') {
            const ranges=selection.ranges ?? [selection.range];
            const stale=()=>new Error(local(['工作簿已更改，请重新检查选区。','The workbook changed. Check the selection again.']));
            openSheetSpelling(app,anchor,ranges,async (after,signal)=>{
              commitInput();
              await pendingMutation;
              signal.throwIfAborted();
              const current=document;
              const projection=await get({view:'selection-spelling',sheet:selection.sheet,ranges,after},signal);
              if (!current || document?.id!==current.id || document.revision!==current.revision || projection.document.revision!==current.revision) throw stale();
              return {...projection.content,id:current.id,revision:current.revision} as SpellingPage;
            },async correction=>{
              commitInput();
              await pendingMutation;
              if (document?.id!==correction.id || document.revision!==correction.revision || document.mode!=='edit') throw stale();
              await applyCommand({command:{kind:'sheet.setTypedCell',sheetId:selection.sheet,cell:correction.cell,
                content:{kind:'inlineString',value:{kind:'plain',text:correction.text}}}});
              return document.revision!==correction.revision;
            },locate);
          }
          else if (tool === 'formulaSteps') openSheetFormulaSteps(app,anchor,selection,read);
          else if (tool === 'freezeFormula') openSheetFormulaFreeze(app,anchor,selection.ranges ?? [selection.range],async signal=>{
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
          else if (tool === 'formulaGroup') openSheetFormulaGroup(app,anchor,selection,read,apply);
          else if (tool === 'smartFill') showSheetSmartFill(selection);
          else if (tool === 'records') openSheetRecordForm(app, anchor, selection.sheet, selection.range, read, apply, locate);
          else if (tool === 'pivotFields') openSheetPivotFields(app,anchor,selection,read,apply);
          else if (tool === 'pivotSlicer') openPivotSlicerInsertion(app,anchor,selection,read,apply);
          else if (tool === 'pivotDetails') openSheetPivotDetails(app, anchor, selection, read, (sheet, cell) => {
            sheetView?.locate(sheet, cell);
          });
          else if (tool === 'pivot') {
            const sources = sheets().map(item => ({ id: text(item.id), name: text(item.name) }));
            openSheetPivot(app, anchor, selection.sheet, selection.range, sources, read, apply,
              (sheet,cell) => { sheetView?.locate(sheet,cell); });
          } else if (tool === 'subtotal' || tool === 'consolidate' || tool === 'cleanup') {
            const sources = sheets().map(item => ({ id: text(item.id), name: text(item.name) }));
            openSheetAnalysisTool(app, anchor, tool, selection.sheet, selection.range, sources, read, apply, locate);
          } else openSheetDataTool(app, anchor, tool, selection.sheet, selection.range, read, apply, locate);
        }, obj(snapshot.workbook).revisionHistory ? anchor => showSheetRevisionHistory(anchor.getBoundingClientRect()) : undefined,
          { open: showSheetAnnotations, available: hasSheetAnnotations() }, transformSheetSelection, sheetClipboard, fillSheetSelection,
          { active: Boolean(sheetPainter), toggle: selection => setSheetPainter(sheetPainter ? undefined : { sheetId:selection.sheet,cell:selection.cell }) },
          selectedDrawing?.kind === 'image' ? () => sheetView?.cropSelectedPicture() : undefined)
      : document.format === 'pptx' ? slideMasterSelection ? slideMasterRibbon(view, obj(snapshot.presentation),
        slideMasterSelection, switchSlideMaster)
        : slidesRibbon(view, obj(snapshot.presentation), { slide: current, shapes, shapeOrder: shapeIds, cellId: slideCell, sectionId: slideSection,
          textRange: slideTextRange && slideTextRange.slideId === current.id && slideTextRange.shapeId === shapes[0]?.id ? slideTextRange : undefined },
          presentSlides, kind => {
            const presentation = obj(snapshot.presentation);
            const part = kind === 'notes' ? list(presentation.notesMasters)[0]
              : kind === 'handout' ? list(presentation.handoutMasters)[0] : obj(current.master);
            switchSlideMaster(text(part?.partPath));
          }, toggleSlideInspector,
          { copy: copySlideObjects, cut: cutSlideObjects, paste: pasteSlideObjects, canPaste: slideClipboard.has(app) },
          { draw: startSlideDrawing, drawing: drawingTool, currentSlide,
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
            brush: kind => app.act(() => startSlideBrush(kind)), activeBrush: slideBrush?.kind,
            editPath: () => {
              const id = text(shapes[0]?.id);
              setSlidePathTarget(slidePathTarget?.slideId === current.id && slidePathTarget?.shapeId === id ? undefined : id);
              syncRibbon();
            },
            editingPath: slidePathTarget?.slideId === current.id && slidePathTarget?.shapeId === shapes[0]?.id,
            previewTransition: previewSlideTransition,
            openCompanion: showSlideCompanion, openSorter: showSlideSorter,
            inspectTiming: () => openSlideTimingInspection(app, scope, text(current.id), viewEvents.signal),
            presentOnDisplay: anchor => app.act(() => selectSlideAudience(app, anchor, audience => presentSlides('beginning', { audience }))),
            rehearse: () => presentSlides('beginning', { rehearsal: true }),
            keepInk: keepSlideInk, toggleKeepInk: () => { keepSlideInk = !keepSlideInk; syncRibbon() },
            exportObject: exportSlideObject, exportSource: exportSlidePictureSource, exportBackground: exportSlideBackground, prepareSvgPaint: prepareSlideSvgPaint,
            exportModel: model => downloadDocumentResource(text(model.resourceId),
              safeFilename(text(model.partPath).split('/').at(-1) ?? '', 'model.glb')),
            capture: openSlideScreenshot, recognizePicture: recognizeSlidePicture,
            insertQr: planSlideQr,
            copyReadingOrder: copySlideReadingOrder, spellPage: checkCurrentSlideSpelling, translateSelection: translateSlideSelection,
            editNotesPage: editSlideNotesPage, exportSlide: exportCurrentSlideRaster, exportNotes: exportSlideNotesDocument,
            exportVideo: planSlideVideo,
            removePictureBackground: removeSlidePictureBackground, exportPictureSelection: exportSlidePictureSelection })
      : pdfRibbon(view, snapshot, pdfTarget, exportPdf, pdfReader?.annotations(pdf), pdfReader?.openView, {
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
          showPdfPageImportPreview(app,owner.name,signal,async(offset,cancel)=>{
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
          showPdfFormImport(app,file.name,previous.content as PdfFormImportPreview,signal,async fieldNames=>{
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
          const data=Uint8Array.from(atob(text(result.content.base64)),char=>char.charCodeAt(0));
          const filename=safeFilename(before.name.replace(/\.pdf$/iu,''),'document')+'-flattened.pdf';
          downloadOfficeAsset(new Blob([data],{type:'application/pdf'}),filename);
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
          if (signal) showPdfSignatureAppearance(app,appearance,signal,file=>placePdfImage(file,true));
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
        findReplace:startPdfFindReplace,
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
        reflowTextBlock:(target,initial)=>showPdfTextBlockLayout(tools,target,initial,viewEvents.signal,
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
          showPdfBatchOutput(app,scope,document,selectedPdfPages().join(',') || (total<=(purpose==='ocr'?200:80) ? '1–'+total : String(pdf)),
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
          showPdfProfileInspection(app, list(snapshot.profileDeclarations), signal, async (profile, cancel) =>
            (await get({ view:'profile-inspection', profile },cancel)).content);
        },
        outputProof: list(snapshot.outputIntents).some(pdfProofableOutputIntent) ? () => app.act(async () => {
          const signal = request?.signal;
          if (!signal || signal.aborted) return;
          const {content}=await get({view:'output-proof-options'},signal);
          signal.throwIfAborted();
          showPdfOutputProof(app,list(snapshot.outputIntents),pdf,number(snapshot.pageCount),signal,content.available===true,
            async (outputIntent,page,overprint,cancel,colorant)=>(await get({view:'output-proof',outputIntent,page,overprint,colorant},cancel)).content);
        }) : undefined,
        processScreenProof: hasPdfProcessScreen() ? openPdfProcessScreen : undefined,
        cleanCopy: openPdfCleanCopy,
        resourceCleanup: async () => {
          const signal=request?.signal;
          if (!signal) return;
          const {document:source,content:plan}=await get({view:'resource-cleanup-options'},signal);
          signal.throwIfAborted();
          const filename=safeFilename(source.name.replace(/\.pdf$/iu,''),'document')+'-resource-clean.pdf';
          showPdfResourceCleanup(app,plan as {removals:{category:string;name:string;pages:number[]}[];skipped:number},signal,async cancel=>{
            const {document:current,content}=await get({view:'resource-cleanup-copy'},cancel);
            cancel.throwIfAborted();
            if (source.revision!==current.revision) throw new Error(local(['请重新检查 PDF 的资源清理范围', 'Review the PDF resource cleanup again']));
            const data=Uint8Array.from(atob(text(content.base64)),char=>char.charCodeAt(0));
            downloadOfficeAsset(new Blob([data],{type:'application/pdf'}),filename);
          },filename);
        },
        conformanceCopy: async () => {
          const signal=request?.signal;
          if(!signal) return;
          const {document:source,content:options}=await get({view:'conformance-copy-options'},signal);
          signal.throwIfAborted();
          showPdfConformanceCopy(app,options,source,signal,async (profile,cancel)=>{
            const {document:current,content}=await get({view:'conformance-copy',profile},cancel);
            if(current.revision!==source.revision) throw new Error(local(['PDF 已修改，请重新验证。','The PDF changed. Validate again.']));
            return content;
          },(profile,base64)=>{
            const data=Uint8Array.from(atob(base64),char=>char.charCodeAt(0));
            const filename=safeFilename(source.name.replace(/\.pdf$/iu,''),'document')+'-PDF-A-'+profile+'.pdf';
            downloadOfficeAsset(new Blob([data],{type:'application/pdf'}),filename);
          });
        },
        fastWebCopy: async () => {
          const signal=request?.signal;
          if (!signal) return;
          const {document:source,content:options}=await get({view:'fast-web-options'},signal);
          signal.throwIfAborted();
          const filename=safeFilename(source.name.replace(/\.pdf$/iu,''),'document')+'-web.pdf';
          showPdfFastWebCopy(app,options as {available:boolean;version?:string},signal,async cancel=>{
            const {content}=await get({view:'fast-web-copy'},cancel);
            cancel.throwIfAborted();
            const data=Uint8Array.from(atob(text(content.base64)),char=>char.charCodeAt(0));
            downloadOfficeAsset(new Blob([data],{type:'application/pdf'}),filename);
          });
        },
        previewRedaction: async (page, annotationId) => {
          const signal = request?.signal;
          if (!signal) return;
          const result = await get({ view: 'redaction-preview', page, annotationId }, signal);
          signal.throwIfAborted();
          showPdfRedactionPreview(app, result.content as { before: string; preview: string; page: number }, signal);
        },
        applyRedaction: async (page, annotationId) => {
          const signal = request?.signal;
          if (!signal) return;
          const original = await get({ view: 'text-redaction-options' }, signal);
          signal.throwIfAborted();
          const { marks, hasLayers } = original.content as { marks: PdfRedactionMark[]; hasLayers?:boolean };
          const filename = safeFilename(original.document.name.replace(/\.pdf$/iu, ''), 'document') + '-redacted.pdf';
          showPdfRedactedCopy(app, marks, { page, annotationId },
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
            const bytes = Uint8Array.from(atob(text(result.content.base64)), char => char.charCodeAt(0));
            rememberPdfRedactedCopy(app,filename,{digest:text(result.content.digest),pendingMarks:marks.length-markIds.length,
              pageCount:list(snapshot.pageSizes).length,checks:result.content.checks});
            downloadOfficeAsset(new Blob([bytes], { type: 'application/pdf' }), filename);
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
        beforeFormData:flushPdfFieldValue,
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
          pdfSelectionOutput(description,node,data.name,()=>downloadOfficeAsset(new Blob(
            [Uint8Array.from(atob(data.base64),c=>c.charCodeAt(0))],{type:data.mimeType}),data.name),signal);
        }),
        placeFill:date=>app.act(async()=>{
          await flushPdfFieldValue();
          pdfFilling=true;pdfReturnToFill=false;pdfTarget={page:pdf};syncRibbon();
          pdfReader?.refreshTool();
          const owner=document;
          pdfReader?.beginPagePlacement('fill-point',date?['填写日期','Fill date']:['按位置填写','Fill by position'],placement=>{
            showPdfFillPlacement(app,placement,snapshot,date,async edit=>{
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
            showPdfRegionText(app,page,signal,()=>reader.clearOcrRegion(),async live=>{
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
        composeScan: () => openPdfScanComposer(app, scope.workspace, tab),
        exportPageText: () => {
          const pages = selectedPdfPages();
          return exportPdf('text', { pageNumbers: pages.length ? pages : [pdf] });
        },
        next: () => {
          const items=pdfReviewAnnotations(list(snapshot.annotationIndex),pdfReviewAuthor,pdfReviewDisplay);
          if (!items.length) return;
          const index = items.findIndex(item => item.id === pdfTarget.annotation?.id);
          showReviewAnnotation(items[(index + 1) % items.length]!);
        },
        hasNext: pdfReviewAnnotations(list(snapshot.annotationIndex),pdfReviewAuthor,pdfReviewDisplay).length>0,
        importAnnotations:obj(snapshot.pdfAccess).annotate!==false ? async file=>{
          const owner=document;
          if (!owner || owner.format!=='pdf' || owner.mode!=='edit') return;
          const stale=()=>new Error(local(['PDF 已修改，请重新检查批注导入。','The PDF changed. Review the annotation import again.']));
          showPdfAnnotationImport(app,file.name,viewEvents.signal,async (pageNumbers,cancel)=>{
            const response=await get({view:'annotation-import-preview',dataBase64:file.base64,pageNumbers},cancel);
            if (response.document.revision!==owner.revision || document?.revision!==owner.revision) throw stale();
            return response.content as PdfAnnotationImportPreview;
          },async pageNumbers=>{
            if (document?.id!==owner.id || document.mode!=='edit' || document.revision!==owner.revision) throw stale();
            await applyCommand({edit:{operation:'importAnnotations',dataBase64:file.base64,pageNumbers}});
          });
        } : undefined,
        export: onlySelected => {
          if (onlySelected==='all') return exportPdf('annotation-data', { scope:'all',
            pageNumbers:Array.from({length:number(snapshot.pageCount)},(_,index)=>index+1),
          });
          if (onlySelected && selectedPdfAnnotations.size>1) {
            const annotations=list(snapshot.annotationIndex).filter(item=>selectedPdfAnnotations.has(text(item.id)));
            if (annotations.length) return exportPdf('annotation-data',{
              pageNumbers:[...new Set(annotations.map(item=>number(item.pageNumber)))],annotationIds:annotations.map(item=>item.id),
            });
          }
          const chosen = pdfTarget.annotation;
          if (onlySelected && chosen?.id) return exportPdf('annotation-data', { pageNumbers: [number(chosen.pageNumber) || pdf], annotationIds: [chosen.id] });
          const pages = selectedPdfPages();
          return exportPdf('annotation-data', { pageNumbers: pages.length ? pages : [pdf] });
        },
      });
    if (document.format === 'docx' && wordEditable()) {
      const groups = grouping.ribbon(view);
      if (groups) tabs.push(groups);
    }
    if(document.format==='pdf' && pdfReselect?.image && officeRibbon.selectedTab==='picture') restoredPdfRibbon='picture';
    officeRibbon.update(tabs,restoredPdfRibbon);
    if(!pdfReselect || tabs.some(tab=>tab.id===restoredPdfRibbon)) restoredPdfRibbon=undefined;
    if (document.format === 'pdf') pdfReader?.refreshTool();
    syncPdfSelectionStatus();
    renderInspector();
    paintSlideTextRange();
  }
  function scheduleRibbon(): void {
    if (document?.mode !== 'edit' || ribbonFrame) return;
    ribbonFrame = requestAnimationFrame(() => {
      ribbonFrame = 0;
      if (disposed) return;
      if (document?.format==='pdf' && pdfRibbonMenu && pdfRibbonMenu.reader===pdfReader) {
        pdfRibbonMenu.refresh=true;
        return;
      }
      syncRibbon();
    });
  }
  function syncPdfSelectionStatus(): void {
    const caption = document?.format === 'pdf' && document.mode === 'edit' ? pdfSelectionCaption(pdfTarget) : undefined;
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
    documentRoot.toggleAttribute('data-slide-animation-open',
      document?.format === 'pptx' && document.mode === 'edit' && !slideMasterSelection
      && !properties.hidden && slideInspector === 'animation');
    const active = window.document.activeElement;
    const focusInInspector = active instanceof HTMLElement && inspector.contains(active);
    const propertyFocus=pdfPropertyFocus;
    if (propertyFocus && (document?.id!==propertyFocus.owner || active!==propertyFocus.field && active!==window.document.body)) {
      pdfPropertyFocus=undefined;
    }
    const restoreProperty=pdfPropertyFocus && document?.revision!==pdfPropertyFocus.revision && !pdfReselect;
    if (!document || properties.hidden || focusInInspector && !restoreProperty
      && (document.format !== 'pptx' || active.matches('input,select,textarea'))) return;
    if (document.format==='pdf' && pdfReviewVisible) {
      if (inspector.querySelector('[data-pdf-review-menu-open]')) return;
      // A modal reply owns focus outside the inspector. A late page refresh
      // must leave its anchor mounted until the document or revision changes.
      const reply=inspector.querySelector<HTMLElement>('[data-pdf-review-reply]');
      if (reply && document.mode==='edit' && reply.dataset.pdfReviewReply===document.id+':'+document.revision) return;
    }
    const focusedRow = focusInInspector ? active.closest<HTMLElement>('[data-slide-object]')?.dataset.slideObject : undefined;
    const focusedIndex = focusInInspector ? [...active.parentElement?.children ?? []].indexOf(active) : -1;
    const heading = propertiesTitle.querySelector('span');
    slidePropertyContext.hidden = true;
    if (heading) heading.textContent = local(document.format === 'pptx' && !slideMasterSelection && slideInspector === 'comments'
      ? ['批注', 'Comments'] : document.format === 'pptx' && !slideMasterSelection && slideInspector === 'reading-order'
      ? ['阅读顺序', 'Reading order'] : document.format === 'pptx' && !slideMasterSelection && slideInspector === 'animation'
      ? ['动画', 'Animations'] : document.format === 'pptx' && !slideMasterSelection && slideInspector === 'objects'
        ? ['选择窗格', 'Selection pane'] : document.format === 'pdf' && pdfOcrVisible ? ['扫描识别', 'Scan recognition']
        : document.format === 'pdf' && pdfScanVisible ? ['扫描校正', 'Correct scan'] : ['属性', 'Properties']);
    inspector.replaceChildren();
    const property = (caption: Caption, value: string, parent: HTMLElement = inspector) => {
      if (!value) return;
      const entry = element('div', 'office-property');
      entry.append(element('span', 'muted', local(caption)), element('span', '', value));
      parent.append(entry);
    };
    if (document.format !== 'pptx' || slideMasterSelection || slideInspector === 'objects') property(['文件', 'File'], document.name);
    if (document.format === 'docx') {
      property(['当前页', 'Current page'], String(wordPage));
      property(['段落样式', 'Paragraph style'], text(wordTarget.paragraph?.styleId));
      const wordPackage = obj(snapshot.wordPackage);
      const identities: Record<string, Caption> = {
        document: ['Word 文档', 'Word document'], template: ['Word 模板', 'Word template'],
        macroDocument: ['启用宏的 Word 文档', 'Macro-enabled Word document'],
        macroTemplate: ['启用宏的 Word 模板', 'Macro-enabled Word template'],
      };
      const identity = identities[text(wordPackage.identity)];
      if (identity) property(['源文件类型', 'Source file type'], local(identity));
      if (wordPackage.extensionMismatch) property(['实际类型应使用的扩展名', 'Expected file extension'], text(wordPackage.expectedExtension));
      const info = obj(wordPackage.properties);
      const core = obj(info.core);
      const extended = obj(info.extended);
      property(['标题', 'Title'], text(core.title));
      property(['作者', 'Author'], text(core.creator));
      property(['主题', 'Subject'], text(core.subject));
      property(['创建时间', 'Created'], text(core.created));
      property(['最近修改', 'Modified'], text(core.modified));
      property(['应用程序', 'Application'], text(extended.Application));
      property(['主文档部件', 'Main document part'], text(wordPackage.documentPart));
      const family = text(wordPackage.schemaFamily);
      if (family === 'strict' || family === 'transitional') property(['一致性类别', 'Conformance'], family === 'strict' ? 'Strict' : 'Transitional');
      for (const item of list(info.custom)) {
        const name = text(item.name);
        if (name && ['string', 'number', 'boolean'].includes(typeof item.value)) property([name, name], String(item.value));
      }
      for (const item of list(wordPackage.missingTargets).slice(0, 5)) {
        property(['缺失的内部关系', 'Missing internal relationship'], [item.part, item.id, item.target].map(text).filter(Boolean).join(' · '));
      }
      for (const item of list(wordPackage.invalidExternalUris).slice(0, 5)) {
        property(['外部关系的 URI 无效', 'Invalid external relationship URI'], [item.part, item.id, item.target].map(text).filter(Boolean).join(' · '));
      }
      wordAuxiliaryProperties(wordPackage, property, local);
      const editableRanges = list(obj(snapshot.word).editableRanges);
      for (const range of editableRanges) {
        const start = obj(range.start), end = obj(range.end);
        const label = range.group === 'everyone' ? local(['所有人', 'Everyone']) : text(range.editor || range.group);
        property(['允许编辑的区间', 'Editable range'], [label, text(start.paragraphId) + ':' + text(start.offset),
          text(end.paragraphId) + ':' + text(end.offset)].filter(Boolean).join(' · '));
      }
      for (const item of list(wordPackage.signatures).slice(0, 10)) {
        property(['包签名', 'Package signature'], [wordSignatureStatus(item), item.signingTime].map(text).filter(Boolean).join(' · '));
        for (const certificate of list(item.certificates))
          property(['证书', 'Certificate'], [certificate.part, certificate.subject, certificate.fingerprint].map(text).filter(Boolean).join(' · '));
      }
      if (Array.isArray(wordPackage.macros)) {
        for (const part of wordPackage.macros) property(['VBA 包部件', 'VBA package part'], text(part));
      }
      for (const item of list(wordPackage.contentTypeDiagnostics).slice(0, 5)) {
        property(['重复的内容类型声明', 'Duplicate content type declaration'], [item.extension, item.contentType].map(text).filter(Boolean).join(' · '));
      }
      const settings = obj(obj(snapshot.word).settings);
      property(['关联模板', 'Attached template'], text(obj(settings.template).target));
      for (const protection of [obj(settings.writeProtection), obj(settings.documentProtection)]) {
        const provider = [protection.cryptProvider, protection.cryptProviderTypeExtSource, protection.algIdExtSource]
          .map(text).filter(Boolean).join(' · ');
        property(['旧式加密提示', 'Legacy encryption hints'], provider);
      }
      for (const font of list(obj(snapshot.word).fonts).filter(font => font.charset && font.characterSet).slice(0, 5)) {
        property(['旧式字体字符集', 'Legacy font charset'], [font.name, font.charset, font.characterSet].map(text).filter(Boolean).join(' · '));
      }
      for (const revision of list(obj(snapshot.word).legacyNumberingRevisions).slice(0, 10)) {
        property(['旧式编号修订', 'Legacy numbering revision'], [revision.original, revision.author].map(text).filter(Boolean).join(' · '));
      }
      property(['邮件合并数据源', 'Mail merge data source'], text(obj(settings.mailMerge).dataSourcePartPath));
      property(['邮件合并表头源', 'Mail merge header source'], text(obj(settings.mailMerge).headerSourcePartPath));
      property(['Web 设置部件', 'Web settings part'], text(obj(obj(snapshot.word).webSettings).partPath));
      for (const item of list(settings.documentVariables).slice(0, 10)) {
        const name = text(item.name);
        if (name) property([name, name], text(item.value));
      }
    } else if (document.format === 'xlsx') {
      property(['选区', 'Selection'], sheetTarget?.range ?? '');
      property(['活动格', 'Active cell'], sheetTarget?.value ?? '');
      const book = obj(snapshot.workbook);
      const metadata = obj(book.documentProperties);
      const core = obj(metadata.core), extended = obj(metadata.extended);
      property(['源文件类型', 'Source file type'], (text(book.identity) || 'xlsx').toUpperCase());
      property(['标题', 'Title'], text(core.title));
      property(['作者', 'Author'], text(core.creator));
      property(['主题', 'Subject'], text(core.subject));
      property(['创建时间', 'Created'], text(core.created));
      property(['最近修改', 'Modified'], text(core.modified));
      property(['应用程序', 'Application'], text(extended.Application));
      property(['公司', 'Company'], text(extended.Company));
      for (const item of list(metadata.custom)) {
        const name = text(item.name);
        if (name && ['string', 'number', 'boolean'].includes(typeof item.value)) property([name, name], String(item.value));
      }
      const current = sheets()[sheet];
      const sheetKinds: Record<string, Caption> = { worksheet:['工作表', 'Worksheet'], chartSheet:['图表工作表', 'Chart sheet'],
        dialogSheet:['旧式对话表', 'Legacy dialog sheet'], macroSheet:['旧式宏表', 'Legacy macro sheet'] };
      const kind = sheetKinds[text(current?.kind)];
      if (kind) property(['工作表类型', 'Sheet type'], local(kind));
      if (current?.macroLocale) property(['宏表区域设置', 'Macro sheet locale'], current.macroLocale === 'international'
        ? local(['国际通用', 'International']) : local(['本地', 'Local']));
      for (const item of list(current?.customProperties)) {
        property(['工作表自定义属性', 'Sheet custom property'], [item.name, item.partPath].map(text).filter(Boolean).join(' · '));
      }
      const positions = list(current?.paneOrigins).flatMap(item => {
        const row = number(item.row), column = number(item.column);
        return row > 0 && column > 0 ? [sheetColumn(column) + row] : [];
      });
      property(['拆分窗格起点', 'Split pane origins'], positions.join(' · '));
    } else if (document.format === 'pptx') {
      if (slideMasterSelection) {
        const base = obj(snapshot.presentation);
        const part = [...list(base.masters), ...list(base.layouts), ...list(base.notesMasters), ...list(base.handoutMasters)]
          .find(item => item.partPath === slideMasterSelection?.partPath)
          ?? list(base.masters)[0];
        property(['母版或版式', 'Master or layout'], text(part?.name));
        return;
      }
      const item = currentSlide();
      if (slideInspector === 'animation') {
        mountSlideAnimationPane(app, inspector, item, effect => {
          const surface = documentRoot.querySelector<HTMLElement>(`.slide-surface[data-document-page="${slide + 1}"]:not([hidden])`);
          const target = surface?.querySelector<HTMLElement>(`[data-slide-shape="${CSS.escape(text(effect.targetShapeId))}"]`);
          if (surface && target) playSlideEffect(target, surface, effect, 0, matchMedia('(prefers-reduced-motion: reduce)').matches, true);
        }, mutation => applyCommand({ command: mutation }), {
          signal: request?.signal ?? viewEvents.signal, active: activeSlideAnimation,
          select: effect => selectSlideAnimation(text(effect.id), text(effect.targetShapeId)),
        });
        return;
      }
      if (slideInspector === 'comments') {
        const editing = document.mode === 'edit';
        const dispatch = (mutation: Fields) => applyCommand({ command: mutation });
        if (editing) {
          const actions = element('div', 'slide-comment-controls slide-comment-actions');
          const selected = shapeIds.length === 1 ? slideTargets(list(item.elements)).find(({ shape }) => shape.id === shapeIds[0])?.shape : undefined;
          const add = (caption: Caption, useSelection = false) => button(local(caption), event => {
            const current = currentSlide();
            const slideId = text(current.id);
            const shapeId = useSelection && shapeIds.length === 1 ? shapeIds[0] : undefined;
            if (!slideId || useSelection && (!shapeId || !slideTargets(list(current.elements)).some(({ shape }) => shape.id === shapeId))) return;
            composeSlideComment(app, event.currentTarget as HTMLElement, slideId, { shapeId }, dispatch);
          }, 'message-square-plus');
          const page = add(['新建页批注', 'New slide comment']);
          const object = add(['为所选对象添加批注', 'Comment on selected object'], true);
          page.disabled = !item.id;
          object.disabled = !item.id || !selected;
          actions.append(page, object);
          inspector.append(actions);
        }
        mountSlideComments(app, inspector, list(obj(snapshot.presentation).slides), slideCommentSelection, editing, {
          filter: author => { slideCommentSelection.author = author; renderInspector() },
          locate: locateSlideComment, write: dispatch,
        });
        return;
      }
      if (slideInspector !== 'properties') {
        const mount = slideInspector === 'reading-order' ? mountSlideReadingOrder : mountSlideObjectList;
        mount(app, inspector, item, shapeIds, (id, additive = false) => {
          const surface = documentRoot.querySelector('.slide-surface[data-document-page="' + (slide + 1) + '"]');
          setSlideSelection(nextSlideSelection(id, additive), surface);
        }, mutation => applyCommand({ command: mutation }));
        if (focusedRow) {
          const row = [...inspector.querySelectorAll<HTMLElement>('[data-slide-object]')].find(item => item.dataset.slideObject === focusedRow);
          const previous = row?.children[focusedIndex] as HTMLButtonElement | undefined;
          (previous?.disabled ? row?.querySelector<HTMLElement>('.office-nav-item') : previous)?.focus({ preventScroll: true });
        }
        return;
      }
      const shapes = list(item.elements);
      const selected = slideTargets(shapes).map(({ shape }) => shape).filter(value => shapeIds.includes(text(value.id)));
      if (selected.length) {
        if (heading) heading.textContent = local(['对象格式', 'Object format']);
        const caption = selected.length === 1
          ? text(selected[0]?.name || selected[0]?.id)
          : local([`已选 ${selected.length} 个对象`, `${selected.length} objects selected`]);
        slidePropertyContext.textContent = slidePropertyContext.title = caption;
        slidePropertyContext.hidden = false;
      }
      for (const shape of selected) {
        if (selected.length === 1) mountSlideGeometry(app, inspector, item, shape, mutation => command({ command: mutation }));
        else property(['对象', 'Object'], text(shape.name ?? shape.id));
        const embedded = obj(shape.embeddedObject);
        if (!embedded.kind) continue;
        const fallback = obj(embedded.fallback);
        property(['兼容对象', 'Compatibility object'], embedded.kind === 'linked' ? local(['链接对象', 'Linked object'])
          : local(['嵌入对象', 'Embedded object']));
        property(['对象名称', 'Object name'], text(embedded.name));
        property(['源程序标识', 'Program ID'], text(embedded.programId));
        property(['对象来源', 'Object source'], text(embedded.sourcePartPath ?? embedded.externalTarget)
          || local(['找不到源部件', 'Source part unavailable']));
        property(['源数据类型', 'Source content type'], text(embedded.mimeType));
        if (typeof embedded.byteLength === 'number') property(['源文件大小', 'Source size'], embedded.byteLength.toLocaleString() + ' B');
        if (typeof embedded.showAsIcon === 'boolean') property(['显示方式', 'Display as'],
          embedded.showAsIcon ? local(['图标', 'Icon']) : local(['内容', 'Content']));
        if (typeof embedded.automaticUpdate === 'boolean') property(['自动更新', 'Automatic update'],
          embedded.automaticUpdate ? local(['开启', 'On']) : local(['关闭', 'Off']));
        property(['关系 ID', 'Relationship ID'], text(embedded.relationshipId));
        property(['旧式形状 ID', 'Legacy shape ID'], text(embedded.shapeIdentifier));
        if (embedded.thumbnailWidth && embedded.thumbnailHeight) property(['后备图尺寸（EMU）', 'Fallback size (EMU)'],
          embedded.thumbnailWidth + ' × ' + embedded.thumbnailHeight);
        property(['预览图', 'Preview image'], text(fallback.mimeType) || local(['没有可用后备图', 'No fallback image']));
      }
      const details = element('details', 'slide-property-details');
      details.open = !selected.length;
      const info = element('div', 'slide-property-summary');
      details.append(element('summary', '', local(['幻灯片信息', 'Slide information'])), info);
      property(['文件', 'File'], document.name, info);
      property(['幻灯片', 'Slide'], text(item.name) || String(slide + 1), info);
      property(['版式', 'Layout'], text(obj(item.layout).name), info);
      property(['对象数量', 'Objects'], String(shapes.length), info);
      for (const comment of list(item.comments)) property(['批注', 'Comment'], text(comment.text), info);
      inspector.append(details);
    } else {
      if (pdfObjectsVisible && document.mode==='edit' && pdfReader) {
        const focused=window.document.activeElement instanceof HTMLElement
          ? window.document.activeElement.dataset.pdfObjectKey : undefined;
        mountPdfObjectPanel(app,inspector,{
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
      const selection = pdfSelectionCaption(pdfTarget);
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
        const editProperties = pdfObjectProperties(app,selection,edit=>applyPdfObjectProperty(edit,revision,selection),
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
        mountPdfReview(app, inspector, list(snapshot.annotationIndex), text(pdfTarget.annotation?.id), pdfReviewAuthor, author => {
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
        mountPdfFormFields(app, inspector, orderPdfFormFields(fields, list(snapshot.annotationTabOrders)), (fieldName, value) =>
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
    if (pdfScanVisible) pdfScan ??= createPdfScanPanel(app, {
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
      pageOutput:openPdfImageOutput,
      export: async (pageNumbers, mode, template, signal) =>
        (await get({ view: 'scan-export', pageNumbers, mode, template }, signal)).content as ScanExport,
    });
    if (pdfOcrVisible) pdfOcr ??= createPdfOcrPanel(app, {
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
        wordComparison = openWordComparison(app, {
          editable: wordEditable,
          read: (granularity, signal) => app.api<WordComparison>('document.preview', { ...scope, view: 'compare-docx', referenceId, granularity }, signal),
          merge: (value, ids, granularity) => applyCommand({ command: { kind: 'word.mergeComparison', referenceId,
            originalRevision: value.document.revision, referenceRevision: value.reference.revision, ids, granularity } }),
        });
      },
    });
  }

  const openWordVersionCopy = (path: string) => app.openPath(path, tab.workspaceId, undefined, tab);
  function copySheetToWorkbook(sheetId: string): void {
    let destinationPath: string | undefined;
    openPathPicker(app, {
      kind: 'file', title: local(['复制到工作簿', 'Copy to workbook']), workspace: scope.workspace, accept: app.tr('confirm'),
      confirm: async ([path]) => {
        if (!/\.(?:xlsx|xlsm|xltx|xltm)$/iu.test(path)) throw new Error(local(['请选择 Excel 工作簿','Choose an Excel workbook']));
        if (!document || disposed) return;
        commitInput();
        await pendingMutation;
        const source = document;
        const target = await app.api<View>('document.open',{ ...scope,path, editor: Boolean(tab.localFile) });
        if (target.id===source.id) throw new Error(local(['请选择另一个工作簿','Choose another workbook']));
        const address = { ...scope,id:target.id };
        const editable = target.mode==='edit' ? target : await app.api<View>('document.mode',{ ...address,edit:true });
        await app.api('document.command',{ ...address,revision:editable.revision,command:{ kind:'workbook.copyWorksheetFrom',
          sourceId:source.id,sourceRevision:source.revision,sheetId } });
        destinationPath=path;
      },
      accepted: async () => { if (destinationPath && !disposed) await app.openPath(destinationPath,tab.workspaceId,undefined,tab); },
    });
  }
  function showWordDiskComparison(version?: string): void {
    if (!document || !request || disposed) return;
    const source = document;
    const active = request.signal;
    let expectedVersion = version;
    wordComparison?.dispose();
    wordComparison = openWordComparison(app, {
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
        pdfComparison = openPdfComparison(app, pdf, async (leftPage, rightPage, signal, align, pairIndex) => {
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
      const dialog = openSlideNotesPage(app, item, master, { width: number(size.width), height: number(size.height) },
        value => slideSurface(base, value, 'print'), (paragraphTexts, expectedParagraphTexts) =>
          applyCommand({ command: { kind: 'presentation.setNotesText', slideId, paragraphTexts, expectedParagraphTexts } }));
      const close = () => dialog.close();
      viewEvents.signal.addEventListener('abort', close, { once: true });
      dialog.addEventListener('close', () => viewEvents.signal.removeEventListener('abort', close), { once: true });
    });
  }

  async function rasterSlide(deck: Fields, page: Fields): Promise<Blob> {
    const { width, height } = slideDimensions(deck, page);
    const capture = slideSurface(deck, { ...page, hidden: false }, 'print');
    capture.style.cssText += `;position:relative;inline-size:${width / 9525}px;block-size:${height / 9525}px;box-shadow:none;margin:0;`;
    const stage = element('div');
    stage.style.cssText = 'position:fixed;top:0;left:-100000px;pointer-events:none;';
    stage.setAttribute('aria-hidden', 'true');
    stage.append(capture);
    window.document.body.append(stage);
    try {
      await Promise.all([waitForSlideBackgrounds(capture), waitForSlideTextPaint(capture)]);
      await window.document.fonts.ready;
      return await exportSlideObjectImage(capture, capture);
    } finally { stage.remove() }
  }

  async function exportCurrentSlideRaster(): Promise<void> {
    const page = currentSlide();
    downloadOfficeAsset(await rasterSlide(obj(snapshot.presentation), page), safeFilename(slideTitle(page), 'slide') + '.png');
  }

  function planSlideVideo(anchor: HTMLElement): void {
    const current = document;
    if (!current) return;
    app.form(anchor, [{ id: 'fallback', label: local(['无计时页的停留毫秒数', 'Untimed slide duration (ms)']), type: 'number', value: '5000' }],
      async ({ fallback }) => {
        const fallbackMs = Number(fallback);
        if (!Number.isSafeInteger(fallbackMs) || fallbackMs <= 0 || fallbackMs > 2_147_483_647) throw new RangeError(local(['请输入有效的停留时间', 'Enter a valid slide duration']));
        await pendingMutation;
        if (document?.id !== current.id) return;
        const deck = obj(snapshot.presentation);
        const pages = slidesInShowOrder(deck, 'beginning');
        const size = slideDimensions(deck, pages[0] ?? {});
        const video = await exportSlideVideo(pages.map(page => {
          const saved = number(obj(page.transition).advanceAfterMs);
          return { duration: saved > 0 ? saved : fallbackMs, draw: () => rasterSlide(deck, page) };
        }), size.width / size.height, viewEvents.signal);
        downloadOfficeAsset(video, safeFilename(current.name.replace(/\.\w+$/u, ''), 'presentation') + '.webm');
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
      const { encodeSlideQr } = await import('./slide-qr-engine.js');
      const png = await encodeSlideQr(value);
      if (document?.id !== original.id || document.mode !== 'edit' || currentSlide().id !== page.id) return;
      const { width, height } = slideDimensions(obj(snapshot.presentation), page);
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

  async function openSlideScreenshot(): Promise<void> {
    await pendingMutation;
    const current = document;
    const deck = obj(snapshot.presentation);
    const page = currentSlide();
    if (!current || !page.id || current.mode !== 'edit') return;
    const signal = viewEvents.signal;
    const source = await rasterSlide(deck, page);
    const name = safeFilename(slideTitle(page), 'slide') + '-capture.png';
    await openSlideCapture(app, { signal, source, recognize: recognizeSlideImage, save: image => downloadOfficeAsset(image, name),
      insert: async (image, region) => {
        const dataBase64 = await slideCaptureBase64(image);
        if (current.id !== document?.id || current.revision !== document.revision || page.id !== currentSlide().id || document.mode !== 'edit') {
          throw new Error(local(['幻灯片已变化，请重新截图。', 'The slide has changed. Capture it again.']));
        }
        const { width, height } = slideDimensions(deck, page);
        await applyCommand({ command: { kind: 'presentation.addImage', slideId: page.id, name, mimeType: 'image/png', dataBase64,
          bounds: { x: Math.round(region.x * width), y: Math.round(region.y * height),
            width: Math.max(1, Math.round(region.width * width)), height: Math.max(1, Math.round(region.height * height)) } } });
      },
    });
  }

  async function recognizeSlidePicture(shape: Fields): Promise<void> {
    const signal = viewEvents.signal;
    const surface = documentRoot.querySelector<HTMLElement>(`.slide-surface[data-document-page="${slide + 1}"]:not([hidden])`);
    const node = surface?.querySelector<HTMLElement>(`[data-slide-shape="${CSS.escape(text(shape.id))}"]`);
    if (!surface || !node) return;
    showSlideOcr(app, await recognizeSlideImage(await exportSlideObjectImage(node, surface), signal), signal);
  }

  function copySlideReadingOrder(): void {
    const value = slideReadingText(currentSlide());
    if (value) app.act(() => navigator.clipboard.writeText(value));
  }

  function checkCurrentSlideSpelling(): void {
    const page = currentSlide();
    const value = slideReadingText(page);
    const language = slideTargets(list(page.elements)).flatMap(({ shape }) => list(obj(shape.textBody).paragraphs))
      .flatMap(paragraph => list(paragraph.runs)).map(run => text(run.language)).find(Boolean)
      || (/\p{Script=Han}/u.test(value) ? app.language : 'en-US');
    app.act(() => slideSpelling(app, value, language, viewEvents.signal));
  }

  function translateSlideSelection(): void {
    const page = currentSlide();
    const range = slideTextRange;
    if (!document || !range || range.slideId !== page.id || range.end <= range.start) return;
    const shape = slideTargets(list(page.elements)).find(item => item.shape.id === range.shapeId)?.shape;
    const selected = text(shape?.text).slice(range.start, range.end);
    openSelectedTranslation(selected, document.revision);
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
    openSelectedTranslation(selected,document.revision,replace);
  }

  function openSelectedTranslation(selected: string, revision: number, replace?: (text:string)=>Promise<void>): void {
    if (!selected.trim()) return;
    const dialog = element('dialog', 'office-slide-language-assistance');
    dialog.setAttribute('aria-label', local(['所选文字的翻译建议', 'Translate selected text']));
    const review = createWordReviewAssistance(app, scope.session, {
      changed: () => { if (dialog.open && review.pane.hidden) dialog.close() },
      canWrite: expected => Boolean(replace && document?.mode==='edit' && document.revision===expected),
      replaceTranslation:replace,
      async write() {},
    });
    dialog.append(review.pane);
    window.document.body.append(dialog);
    const controller = new AbortController();
    dialog.addEventListener('close', () => { controller.abort(); review.dispose(); dialog.remove() }, { once: true });
    viewEvents.signal.addEventListener('abort', () => dialog.close(), { signal: controller.signal });
    review.open({ text: selected, revision }, 'translate');
    dialog.showModal();
  }

  function exportSlideNotesDocument(): void {
    const deck = obj(snapshot.presentation);
    const slides = list(deck.slides).map((item, index) => ({
      title: slideTitle(item), number: index + (number(obj(deck.properties).firstSlideNumber) || 1),
      outline: list(item.elements), notes: slideNotes(item),
    }));
    const title = (document?.name ?? 'slides').replace(/\.(?:pptx|pptm|potx)$/iu, '');
    const asset = slideNotesDocument(title, slides, local(['页面摘要', 'Page summary']), local(['讲者备注', 'Speaker notes']));
    downloadOfficeAsset(asset, safeFilename(title, 'presentation') + '-notes.docx');
  }

  async function exportSlideBackground(): Promise<void> {
    const presentation = obj(snapshot.presentation);
    const slide = currentSlide();
    const fill = obj(obj(slide.background).fill);
    const asset = await exportSlideBackgroundImage(fill, slideDimensions(presentation, slide), pictureUrl);
    downloadOfficeAsset(asset, safeFilename(text(slide.name), 'slide') + '-background.png');
  }

  async function exportSlideObject(shape: Fields): Promise<void> {
    const page = (list(obj(snapshot.presentation).slides).findIndex(item => item.id === currentSlide().id) + 1);
    const selector = `.slide-surface[data-document-page="${page}"] [data-slide-shape="${CSS.escape(text(shape.id))}"]`;
    const node = documentRoot.querySelector<HTMLElement>(selector);
    const surface = node?.closest<HTMLElement>('.slide-surface');
    if (!node || !surface) return;
    const asset = await exportSlideObjectImage(node, surface);
    downloadOfficeAsset(asset, safeFilename(text(shape.name), 'slide-object') + '.png');
  }
  async function prepareSlideSvgPaint(slideId: string, shape: Fields, paint: SlideSvgPaint): Promise<Fields> {
    await pendingMutation;
    const revision = document?.revision;
    const signal = request?.signal;
    const resourceId = text(obj(obj(shape.pictureSources).vector).resourceId);
    if (!resourceId) throw new Error(local(['图标没有内嵌的 SVG', 'The graphic has no embedded SVG']));
    const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource: resourceId }, signal);
    const source = Uint8Array.from(atob(asset.base64), character => character.charCodeAt(0));
    const targets = await slideSvgPaintTargets(source, paint, signal);
    const command = { kind: 'presentation.setSvgPaint', slideId, shapeId: text(shape.id), resourceId, sourceHash: sha256Hex(source), paint, targets };
    const result = await get({ ...command, view: 'svg-paint' }, signal);
    const { mimeType, dataBase64 } = await slideSvgFile(text(result.content.svgBase64));
    const state = await app.api<View>('document.status', scope, signal);
    if (revision !== state.revision || revision !== result.document.revision || revision !== document?.revision || state.mode !== 'edit') {
      throw new Error(local(['图标已变化，请重新打开样式工具', 'The graphic changed. Open the style tool again.']));
    }
    return { ...command, mimeType, dataBase64, paintedHash: text(result.content.hash) };
  }

  async function exportSlidePictureSource(shape: Fields): Promise<void> {
    const source = slidePictureResources(shape).resource;
    if (!source) return;
    const part = source.split('/').at(-1) ?? '';
    const suffix = part.match(/\.[A-Za-z0-9]+$/u)?.[0] ?? '';
    await downloadDocumentResource(source, safeFilename(text(shape.name), 'slide-picture') + suffix);
  }
  async function removeSlidePictureBackground(slideId: string, shape: Fields): Promise<void> {
    await pendingMutation;
    const revision = document?.revision, signal = request?.signal;
    if (!signal || document?.mode !== 'edit') return;
    const sourceResource = slidePictureResources(shape).resource;
    const asset = await app.api<{ mime: string; base64: string }>('document.resource',{ ...scope,resource:sourceResource },signal);
    const sourceHash = sha256Hex(decodePictureData(asset.base64));
    await openPptxPictureBackgroundPreview(app,asset,signal,async picture => {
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
    const result = await get({ view: 'presentation-export-pictures', slideId,
      shapeIds: shapes.map(shape => text(shape.id)), ...settings }, signal);
    signal?.throwIfAborted();
    if (revision !== document?.revision || result.document.revision !== revision) {
      throw new Error(local(['图片已变化，请重新选择要导出的图片', 'The pictures changed. Select the pictures again.']));
    }
    const { base64, mime, filename } = result.content;
    downloadOfficeAsset(new Blob([decodePictureData(text(base64))], { type: text(mime) }), text(filename));
  }
  function safeFilename(value: string, fallback: string): string {
    return value.replace(/[\x00-\x1f\x7f\/:*?"<>|]/gu, '_').trim().replace(/^[.]+|[.]+$/gu, '').slice(0, 120) || fallback;
  }
  function downloadOfficeAsset(asset: Blob, filename: string): void {
    const url = URL.createObjectURL(asset);
    const download = element('a');
    download.href = url;
    download.download = filename;
    download.click();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }
  async function downloadSheetAttachment(sheetId:string,drawingId:string):Promise<void> {
    if(document?.format!=='xlsx') return;
    const signal=request?.signal;
    const {content}=await get({view:'worksheet-attachment',sheet:sheetId,drawingId},signal);
    signal?.throwIfAborted();
    const bytes=Uint8Array.from(atob(text(content.base64)),character=>character.charCodeAt(0));
    downloadOfficeAsset(new Blob([bytes],{type:'application/octet-stream'}),safeFilename(text(content.name),'attachment.bin'));
  }
  async function downloadDocumentResource(resource: string, filename: string): Promise<void> {
    const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource }, request?.signal);
    const bytes = Uint8Array.from(atob(asset.base64), character => character.charCodeAt(0));
    downloadOfficeAsset(new Blob([bytes], { type: asset.mime }), filename);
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
    playSlideTransition(surface, transition, fallback, previewPullUsesPreviousSlide(transition, fallback)
      ? { preview: true, surface: previous ? slideSurface(base, previous, true) : undefined } : undefined);
  }

  function slidesInShowOrder(base: Fields, show: 'beginning' | 'current' | string[]): Fields[] {
    const all = list(base.slides);
    const settings = obj(base.showProperties);
    const selection = obj(settings.selection);
    const custom = show === 'beginning' && selection.kind === 'customShow'
      ? list(base.customShows).find(item => item.id === selection.id)?.slideIds : undefined;
    const ids = Array.isArray(show) ? show : Array.isArray(custom) ? custom : undefined;
    return ids ? ids.flatMap<Fields>(id => {
      const item = all.find(item => text(item.id) === id);
      return item ? [item] : [];
    }) : all.filter((item, position) => {
      if (show === 'current' && position === slide) return true;
      if (item.hidden === true) return false;
      return show !== 'beginning' || selection.kind !== 'range'
        || (position + 1 >= number(selection.start) && position + 1 <= number(selection.end));
    });
  }

  function presentSlides(show: 'beginning' | 'current' | string[], options: { audience?: SlideAudience; rehearsal?: boolean } = {}): void {
    const base = obj(snapshot.presentation);
    const all = list(base.slides);
    const settings = obj(base.showProperties);
    const slides = slidesInShowOrder(base, show);
    if (!slides.length) return;
    const loop = settings.loop === true;
    const useTimings = settings.useTimings !== false && !options.rehearsal;
    let current = show === 'current' ? Math.max(0, slides.indexOf(all[slide]!)) : 0;
    let timer = 0;
    let blank: '' | 'black' | 'white' = '';
    let hoveredShape: HTMLElement | undefined;
    const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    slideshow?.close();
    const returnFocus = window.document.activeElement;
    const dialog = element('dialog', 'office-slideshow');
    slideshow = dialog;
    const stage = element('div', 'office-slideshow-stage');
    const viewport = element('div', 'office-slideshow-viewport');
    stage.append(viewport);
    const audience = options.audience;
    const presenter = audience ? mountSlidePresenter(app) : undefined;
    const keepInk = keepSlideInk && document?.mode === 'edit';
    const annotations = new Map<string, SlideStroke[]>();
    let pointerTool: SlidePointerTool | undefined;
    let hideInk = false;
    let inkCanvas: ReturnType<typeof mountSlideInk> | undefined;
    let slideInkEvents: AbortController | undefined;
    let slidePlayback: AbortController | undefined;
    let presentedSurface: HTMLElement | undefined;
    let cancelTransition: (() => void) | undefined;
    if (presenter) dialog.classList.add('office-slide-presenter-dialog');
    const rehearsed = new Map<string, number>();
    let rehearsalSlide: string | undefined;
    let rehearsalEntered = 0;
    const recordRehearsed = () => {
      if (!options.rehearsal || !rehearsalSlide) return;
      rehearsed.set(rehearsalSlide, Math.max(1, Math.round(performance.now() - rehearsalEntered)));
    };
    const saveRehearsal = options.rehearsal ? button(local(['应用排练计时', 'Apply rehearsed timings']), () => {
      recordRehearsed();
      const commands = [...rehearsed].map(([slideId, advanceAfterMs]) => ({
        kind: 'presentation.setSlideTransition', slideId, patch: true, transition: { advanceAfterMs },
      }));
      app.act(async () => {
        await applyCommand({ command: { kind: 'document.batch', commands } });
        if (dialog.open) dialog.close();
      });
    }, 'timer') : undefined;
    const cueAudio = element('audio', 'office-slideshow-transition-audio');
    cueAudio.hidden = true;
    let cueRequest = 0;
    const controls = element('div', 'office-slideshow-controls');
    const currentLabel = element('span');
    const pagePicker = element('select', 'office-select');
    pagePicker.setAttribute('aria-label', local(['跳转幻灯片', 'Go to slide']));
    pagePicker.append(...slides.map((page, position) => new Option(
      String(all.indexOf(page) + 1) + ' · ' + text(page.name), String(position),
    )));
    pagePicker.addEventListener('change', () => jump(Number(pagePicker.value)));
    const previous = button(app.tr('previousPage'), () => jump(current > 0 ? current - 1 : slides.length - 1), 'chevron-left');
    const forward = button(app.tr('nextPage'), () => advance(), 'chevron-right');
    const black = button(local(['黑屏', 'Black screen']), () => setBlank(blank === 'black' ? '' : 'black'), 'square');
    const white = button(local(['白屏', 'White screen']), () => setBlank(blank === 'white' ? '' : 'white'), 'square');
    const pen = button(local(['放映墨迹笔', 'Slideshow pen']), () => setPointerTool('pen'), 'pen-line');
    const focus = button(local(['放映焦点工具', 'Slideshow pointer']), () => setPointerTool('focus'), 'scan-eye');
    const hide = button(local(['隐藏放映墨迹', 'Hide slideshow ink']), () => {
      hideInk = !hideInk;
      updateIconButton(hide, local(hideInk ? ['恢复放映墨迹', 'Restore slideshow ink'] : ['隐藏放映墨迹', 'Hide slideshow ink']), hideInk ? 'eye-off' : 'eye');
      hide.setAttribute('aria-pressed', String(hideInk));
      if (inkCanvas) inkCanvas.layer.style.visibility = hideInk ? 'hidden' : 'visible';
    }, 'eye');
    const setPointerTool = (tool: SlidePointerTool) => {
      pointerTool = pointerTool === tool ? undefined : tool;
      pen.setAttribute('aria-pressed', String(pointerTool === 'pen'));
      focus.setAttribute('aria-pressed', String(pointerTool === 'focus'));
      if (inkCanvas) inkCanvas.marker.hidden = true;
    };
    pen.setAttribute('aria-pressed', 'false');
    focus.setAttribute('aria-pressed', 'false');
    hide.setAttribute('aria-pressed', 'false');
    let cues: (() => void)[][] = [];
    const canAdvance = () => current < slides.length - 1 || loop;
    const nextSlide = () => current + 1 < slides.length ? current + 1 : 0;
    function scheduleAdvance(): void {
      window.clearTimeout(timer);
      const milliseconds = number(obj(slides[current]?.transition).advanceAfterMs);
      if (!blank && useTimings && milliseconds > 0 && canAdvance()) {
        timer = window.setTimeout(() => jump(nextSlide()), Math.min(2_147_483_647, milliseconds));
      }
    }
    function setBlank(mode: typeof blank): void {
      blank = mode;
      stage.dataset.blank = mode;
      black.setAttribute('aria-pressed', String(mode === 'black'));
      white.setAttribute('aria-pressed', String(mode === 'white'));
      scheduleAdvance();
    }
    function advance(): void {
      if (blank) { setBlank(''); return }
      const reveal = cues.shift();
      if (reveal) reveal.forEach(play => play());
      else if (canAdvance()) jump(nextSlide());
      forward.disabled = !canAdvance() && !cues.length;
    }
    function releaseCue(): void {
      cueRequest += 1;
      cueAudio.pause();
      cueAudio.removeAttribute('src');
      cueAudio.load();
    }
    function playCue(transition: Fields): void {
      const sound = obj(transition.sound);
      const resource = text(sound.resourceId);
      if (!resource && transition.stopSound !== true) return;
      releaseCue();
      if (!resource) return;
      const index = cueRequest;
      app.act(async () => {
        const url = await slideMediaUrl(resource);
        if (cueRequest !== index || !dialog.open) return;
        cueAudio.loop = sound.loop === true;
        cueAudio.src = url;
        await cueAudio.play();
      });
    }
    const jump = (next: number) => {
      window.clearTimeout(timer);
      cancelTransition?.();
      slidePlayback?.abort();
      slidePlayback = new AbortController();
      recordRehearsed();
      current = Math.max(0, Math.min(slides.length - 1, next));
      const page = slides[current]!;
      rehearsalSlide = text(page.id);
      rehearsalEntered = performance.now();
      const surface = slideSurface(base, page, true, (action, node, hover) => {
        if (blank) return;
        if (hover) {
          if (hoveredShape === node) return;
          hoveredShape = node;
        }
        if (action.kind === 'slide') {
          const destination = slides.findIndex(item => item.partPath === action.target);
          if (destination >= 0 && destination !== current) jump(destination);
        } else if (action.kind === 'relative') {
          if (action.jump === 'endShow') { dialog.close(); return }
          const destination = action.jump === 'nextSlide' ? current + 1 : action.jump === 'previousSlide' ? current - 1
            : action.jump === 'firstSlide' ? 0 : slides.length - 1;
          if (destination >= 0 && destination < slides.length && destination !== current) jump(destination);
        }
      }, undefined, undefined, undefined, slidePlayback.signal);
      const previousSurface = presentedSurface;
      presentedSurface = surface;
      viewport.replaceChildren(surface);
      stage.dataset.slideId = text(page.id);
      slideInkEvents?.abort();
      slideInkEvents = new AbortController();
      const id = text(page.id);
      const shade = text(settings.penColor);
      inkCanvas = mountSlideInk(surface, slideInkEvents.signal, {
        tool: () => blank ? undefined : pointerTool,
        brush: () => ({ color: /^#[0-9a-f]{6}$/iu.test(shade) ? shade : '#D42D42', width: 2.5 }),
        commit: stroke => {
          const pageInk = annotations.get(id) ?? [];
          pageInk.push(stroke);
          annotations.set(id, pageInk);
          inkCanvas?.draw(pageInk);
        },
      });
      inkCanvas.draw(annotations.get(id) ?? []);
      inkCanvas.layer.style.visibility = hideInk ? 'hidden' : 'visible';
      if (presenter) {
        const { width, height } = slideDimensions(base, page);
        stage.style.setProperty('--office-audience-ratio', String(width / height));
        const nextPage = canAdvance() ? slides[nextSlide()] : undefined;
        presenter.set(slideSurface(base, page, true), nextPage ? slideSurface(base, nextPage, true) : undefined, slideNotes(page));
      }
      currentLabel.textContent = `${current + 1} / ${slides.length}`;
      pagePicker.value = String(current);
      previous.disabled = current === 0 && !loop;
      cues = [];
      const shapes = new Map([...surface.querySelectorAll<HTMLElement>('[data-presentation-shape]')].map(shape => [shape.dataset.presentationShape, shape]));
      const initialEffects = new Set<HTMLElement>();
      const shapeCues = new Map<HTMLElement, Array<() => void>>();
      const shapeTiming = new Map<HTMLElement, { start: number; end: number }>();
      const immediate: (() => void)[] = [];
      let group = immediate;
      let previousStart = 0;
      let previousEnd = 0;
      for (const effect of settings.showAnimation === false ? [] : list(page.animations)) {
        const key = text(effect.targetShapeId);
        const node = shapes.get(key);
        if (!node || !supportedSlideEffect(effect) || effect.trigger === 'mediaBookmark') continue;
        const trigger = effect.trigger === 'shapeClick' ? shapes.get(text(effect.triggerShapeId)) : undefined;
        if (effect.trigger === 'shapeClick' && !trigger) continue;
        const paragraphs = [...node.querySelectorAll<HTMLElement>(':scope > .slide-text-box .slide-text-paragraph')];
        const byParagraph = effect.paragraphBuild === 'p' && effect.presetClass === 'entr';
        const explicitRange = typeof effect.paragraphStart === 'number';
        const targets = explicitRange ? paragraphs.slice(number(effect.paragraphStart), number(effect.paragraphEnd ?? effect.paragraphStart) + 1)
          : byParagraph && paragraphs.length ? paragraphs : [node];
        if (effect.presetClass === 'entr' || effect.presetClass === 'exit') {
          for (const target of targets) {
            if (!initialEffects.has(target) && effect.presetClass === 'entr') target.style.opacity = '0';
            initialEffects.add(target);
          }
        }
        const authoredDelay = Math.max(0, number(effect.delayMs));
        const duration = slideEffectDuration(effect);
        const play = (target: HTMLElement, delay: number) => playSlideEffect(target, surface, effect, delay, reducedMotion);
        if (trigger) {
          const effects = shapeCues.get(trigger) ?? [];
          const last = shapeTiming.get(trigger) ?? { start: 0, end: 0 };
          const offset = effect.sequenceTrigger === 'afterPrevious' ? last.end : effect.sequenceTrigger === 'withPrevious' ? last.start : 0;
          const start = offset + authoredDelay;
          targets.forEach((target, index) => effects.push(() => play(target, start + (byParagraph && index ? index * duration : 0))));
          shapeTiming.set(trigger, { start, end: start + duration * (byParagraph ? targets.length : 1) });
          shapeCues.set(trigger, effects);
          continue;
        }
        if (effect.trigger === 'onClick' || effect.trigger === 'clickEffect') {
          group = [];
          cues.push(group);
          previousStart = 0;
          previousEnd = 0;
        }
        const delay = authoredDelay
          + (effect.trigger === 'afterPrevious' || effect.trigger === 'afterEffect' ? previousEnd : previousStart);
        previousStart = delay;
        previousEnd = delay + duration * (byParagraph ? targets.length : 1);
        if (byParagraph && effect.trigger === 'onClick' && targets.length) {
          group.push(() => play(targets[0]!, delay));
          for (const paragraph of targets.slice(1)) {
            group = [() => play(paragraph, authoredDelay)];
            cues.push(group);
          }
          previousStart = authoredDelay;
          previousEnd = authoredDelay + duration;
        } else targets.forEach((target, index) => group.push(() => play(target, delay + (byParagraph && index ? index * duration : 0))));
      }
      for (const [trigger, effects] of shapeCues) {
        trigger.classList.add('office-slide-link');
        trigger.tabIndex = 0;
        trigger.setAttribute('role', 'button');
        trigger.setAttribute('aria-label', trigger.getAttribute('aria-label') || trigger.textContent?.trim()
          || local(['触发对象动画', 'Trigger object animation']));
        const activate = (event: Event) => {
          if (blank) return;
          event.preventDefault();
          event.stopImmediatePropagation();
          effects.forEach(play => play());
        };
        trigger.addEventListener('click', activate, { capture: true });
        trigger.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') activate(event) }, { capture: true });
      }
      immediate.forEach(play => play());
      forward.disabled = !canAdvance() && !cues.length;
      const transition = obj(page.transition);
      cancelTransition = playSlideTransition(surface, transition, obj(page.transitionFallback), { surface: previousSurface });
      playCue(transition);
      scheduleAdvance();
    };
    controls.append(previous, currentLabel, forward, pagePicker, black, white, pen, focus, hide, button(app.tr('close'), () => dialog.close(), 'x'));
    if (saveRehearsal) controls.insertBefore(saveRehearsal, controls.lastChild);
    stage.addEventListener('click', event => {
      if (blank) { setBlank(''); return }
      if (event.target instanceof Element && event.target.closest('a, button, audio, video')) return;
      if (cues.length || obj(slides[current]?.transition).advanceOnClick !== false) advance();
    });
    dialog.addEventListener('close', () => {
      window.clearTimeout(timer);
      cancelTransition?.();
      slidePlayback?.abort();
      releaseCue();
      slideInkEvents?.abort();
      presenter?.dispose();
      if (keepInk && annotations.size && !disposed) {
        const commands = all.flatMap(page => (annotations.get(text(page.id)) ?? [])
          .map(stroke => slideInkCommand(text(page.id), slideDimensions(base, page), stroke)));
        if (commands.length) app.act(() => applyCommand({ command: { kind: 'document.batch', commands } }));
      }
      if (audience && !audience.window.closed) audience.window.close();
      dialog.remove();
      if (slideshow === dialog) {
        slideshow = undefined;
        if (returnFocus instanceof HTMLElement && returnFocus.isConnected) returnFocus.focus({ preventScroll: true });
      }
    }, { once: true });
    const showKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') { event.preventDefault(); dialog.close(); return }
      if (event.target instanceof HTMLSelectElement || event.altKey || event.ctrlKey || event.metaKey) return;
      if (event.key.toLowerCase() === 'b' || event.key === '.') { event.preventDefault(); setBlank(blank === 'black' ? '' : 'black'); return }
      if (event.key.toLowerCase() === 'w' || event.key === ',') { event.preventDefault(); setBlank(blank === 'white' ? '' : 'white'); return }
      if (event.key === 'ArrowLeft' || event.key === 'PageUp') {
        event.preventDefault();
        if (blank) setBlank('');
        else if (current > 0 || loop) jump(current > 0 ? current - 1 : slides.length - 1);
      }
      if (event.key === 'ArrowRight' || event.key === 'PageDown' || event.key === ' ' && !(event.target instanceof Element && event.target.closest('a, button, [role="link"]'))) { event.preventDefault(); advance() }
    };
    dialog.addEventListener('keydown', showKey);
    if (audience && presenter) {
      audience.root.append(stage);
      audience.window.addEventListener('keydown', showKey);
      audience.window.addEventListener('pagehide', () => { if (dialog.open) dialog.close() }, { once: true });
      dialog.append(presenter.root);
    } else dialog.append(stage);
    dialog.append(controls, cueAudio);
    window.document.body.append(dialog);
    dialog.showModal();
    setBlank('');
    jump(current);
  }

  function selectMatch(range: Range): void {
    const owner = range.startContainer.parentElement?.closest<HTMLElement>('[data-document-page]');
    if (owner?.hidden) openPage?.(Number(owner.dataset.documentPage));
    const selection = window.getSelection();
    selection?.removeAllRanges();
    selection?.addRange(range);
    range.startContainer.parentElement?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
  function exposeSlideMatch(shape: HTMLElement, target: HTMLElement, segment: HTMLElement): void {
    const restore: (() => void)[] = [];
    const set = (node: HTMLElement, name: string, value: string | null) => {
      const original = node.getAttribute(name);
      if (original === value) return;
      const update = (next: string | null) => next === null ? node.removeAttribute(name) : node.setAttribute(name, next);
      restore.push(() => update(original));
      update(value);
    };
    // The reader usually announces a group as one object. Expose its matched child only while it has focus.
    for (let owner: HTMLElement | null = shape; owner; owner = owner.parentElement?.closest<HTMLElement>('.office-slide-group') ?? null) {
      if (owner.getAttribute('aria-hidden') === 'true') set(owner, 'aria-hidden', null);
      if (owner.classList.contains('office-slide-group') && owner.getAttribute('role') === 'img') set(owner, 'role', 'group');
    }
    if (target === shape && !target.hasAttribute('role')) {
      set(target, 'role', 'group');
      if (!target.hasAttribute('aria-label')) set(target, 'aria-label', segment.textContent?.trim() || null);
    }
    if (restore.length) target.addEventListener('blur', () => restore.reverse().forEach(reset => reset()), { once: true });
  }
  function locateSlideMatch(hit: Fields, query: string): void {
    const page = number(hit.page);
    openPage?.(page);
    const source = hit.inherited ? 'inherited' : 'slide';
    const selector = `[data-document-page="${page}"] [data-slide-text-object="${source}:${CSS.escape(text(hit.shape))}"]`;
    const shape = documentRoot.querySelector<HTMLElement>(selector);
    if (!shape) return;
    const cellId = text(hit.cell);
    const cell = cellId ? shape.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(cellId) + '"]') : undefined;
    const segment = cell ?? (typeof hit.paragraph === 'number'
      ? shape.querySelector<HTMLElement>(`:scope > .slide-text-box [data-slide-paragraph="${hit.paragraph}"]`)
      : shape.querySelector<HTMLElement>(':scope > .slide-text-box'));
    if (!segment) return;
    const target = cell ?? shape;
    documentRoot.querySelector('.slide-search-target')?.classList.remove('slide-search-target');
    target.classList.add('slide-search-target');
    if (document?.mode === 'edit' && shape.dataset.slideShape) selectSlideShape(shape, cellId || undefined);
    if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
    if (target !== window.document.activeElement) exposeSlideMatch(shape, target, segment);
    target.focus({ preventScroll: true });
    const range = documentMatch(segment, query, undefined, { offset: number(hit.offset), length: number(hit.length) });
    if (range) selectMatch(range);
    else target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
  async function showSlideMatches(anchor: HTMLElement, query: string, page?: number): Promise<void> {
    const serial = ++searchTick;
    const signal = request?.signal;
    const found = await get({ view: 'search', query, ...(page ? { page } : {}) }, signal);
    if (serial !== searchTick || signal?.aborted) return;
    if (!hasSlideSearchVersion(found)) {
      if (found.document.revision > (document?.revision ?? -1)) await load();
      if (serial === searchTick && anchor.isConnected && hasSlideSearchVersion(found)) {
        return showSlideMatches(anchor, query, page);
      }
      return;
    }
    const { content } = found;
    const matches = list(content.matches);
    if (!matches.length) { app.alert(app.tr('noMatch')); return }
    app.popups.menu(anchor, matches.map(hit => ({
      label: text(hit.name) || text(hit.slide) || app.tr('page') + ' ' + number(hit.page),
      shortcut: number(hit.page) + ' · ' + text(hit.excerpt),
      run: () => {
        if (serial !== searchTick || signal?.aborted || !hasSlideSearchVersion(found)) return;
        lastFoundText = query;
        locateSlideMatch(hit, query);
      },
    })), { caption: local(['查找结果', 'Find results']) });
  }
  function hasSlideSearchVersion(result: Awaited<ReturnType<typeof get>>): boolean {
    return document?.format === 'pptx' && document.revision === result.document.revision
      && snapshot.revision === result.content.revision
      && text(documentRoot.dataset.currentDocumentRevision) === String(document.revision);
  }
  function openPdfResults(anchor:HTMLElement):void {
    pdfFindAnchor=anchor;
    pdfResults.open(find.value,pdfSearch,true);
  }
  let pendingPdfMatch:{query:string;index:number}|undefined;
  let pdfSearchController:AbortController|undefined;
  function clearPdfSearch(resetInput = false, invalidate = true): void {
    if (invalidate) {searchTick++;pdfSearchController?.abort();pendingPdfMatch=undefined}
    if (resetInput) { find.value='';pdfResults.setQuery('') }
    pdfResults.render();
    if (pdfMatchSelection && window.getSelection()?.rangeCount && window.getSelection()?.getRangeAt(0)===pdfMatchSelection) {
      window.getSelection()?.removeAllRanges();
    }
    pdfMatchSelection=undefined;
    pdfSearch=undefined;
    pdfReader?.searchMatches([],-1);
    pdfFindNavigation.hidden=pdfSearchSource.hidden=true;
  }
  async function readPdfMatches(query:string,serial:number,signal?:AbortSignal): Promise<typeof pdfSearch> {
    if (pdfSearch?.query===query) return pdfSearch;
    clearPdfSearch(false,false);
    pdfFindNavigation.hidden=false;
    pdfFindCount.textContent='…';
    pdfNextMatch.disabled=pdfPreviousMatch.disabled=true;
    const revision=document?.revision;
    pdfSearchController?.abort();
    const current=new AbortController();
    pdfSearchController=current;
    const cancel=signal?AbortSignal.any([current.signal,signal]):current.signal;
    const result=await get({view:'search-matches',query,...pdfResults.options()},cancel).catch(error=>{
      if(!cancel.aborted)throw error;
      return undefined;
    });
    if(!result||cancel.aborted)return;
    if (serial!==searchTick || signal?.aborted || result.document.revision!==revision) return;
    const matches=list(result.content.matches);
    const partial=Array.isArray(result.content.unreadable) && result.content.unreadable.length>0;
    pdfSearch={query,matches,index:-1,partial,truncated:result.content.truncated===true};
    pdfResults.open(query,pdfSearch);
    pdfNextMatch.disabled=pdfPreviousMatch.disabled=matches.length<2;
    pdfFindCount.textContent=String(matches.length)+(pdfSearch.truncated?'+':'');
    if (!matches.length) app.alert(partial ? local(['可读页面中未匹配，部分页面无法搜索','No matches on readable pages. Some pages could not be searched.']) : app.tr('noMatch'));
    else pdfReader?.searchMatches(matches,-1);
    return pdfSearch;
  }
  async function stepPdfSearch(value: string, direction:number): Promise<void> {
    const query=value.trim();
    if (!query || document?.format!=='pdf') return;
    const serial=++searchTick;
    const signal=request?.signal;
    const result=await readPdfMatches(query,serial,signal);
    if (!result?.matches.length || serial!==searchTick || signal?.aborted) return;
    const total=result.matches.length;
    const index=result.index<0 ? direction<0 ? total-1 : 0 : (result.index+direction+total)%total;
    await locatePdfMatch(result,index,serial,signal);
  }
  function startPdfFindReplace():void {
    if (document?.format!=='pdf' || document.mode!=='edit' || snapshot.pdfLegacyPageReorderOnly===true || window.document.querySelector('.pdf-find-replace[open]')) return;
    const active=pdfSearch && pdfSearch.query===find.value.trim() && pdfSearch.index>=0 ? pdfSearch.index : undefined;
    const flags=pdfResults.options();
    openPdfFindReplace(app,find.value,viewEvents.signal,{
      active,
      async find(query,signal) {
        const revision=document?.revision;
        if (revision===undefined) throw new Error(local(['PDF 已关闭','The PDF is closed']));
        const {content}=await get({view:'search-matches',query,...flags},signal);
        const matches:PdfReplacementMatch[]=[];
        find.value=query;
        if(pdfSearch?.query!==query) { clearPdfSearch();pdfResults.setQuery(query) }
        let loaded=0,runs:Fields[]=[];
        for(const entry of list(content.matches)) {
          signal.throwIfAborted();
          if (matches.length===200) return {revision,matches,truncated:true};
          const page=number(entry.page);
          if(page!==loaded) {
            const result=await get({page},signal);
            if (result.document.revision!==revision) throw new Error(local(['PDF 已变动，请重新预览','The PDF changed. Preview the replacements again.']));
            loaded=page;
            runs=list(list(result.content.pages)[0]?.textItems);
          }
          if(!Array.isArray(entry.range))continue;
          const [from,start,to,end]=entry.range;
          const run=runs[from] ?? {};
          const source=text(run.text), target=obj(run.editTarget);
          const limitation=pdfNativeEditNotice(run);
          const notice=entry.source==='ocr' || run.source==='ocr' || run.ocrBlock ? local(['识别文字 · 可在扫描与 OCR 中更正。',
            'Recognized text · Edit it in Scan and OCR.']) : limitation ? local(limitation)
            : from!==to ? local(['跨文字段 · 请在页内编辑。','Across text runs · Edit on page.'])
            : Object.keys(target).length && source.slice(start,end).toLowerCase().replace(/\s+/gu,' ')===query.toLowerCase().replace(/\s+/gu,' ')
              ? '' : local(['只读文字 · 可在阅读查找中定位。','Read-only text · Locate it using Find.']);
          matches.push({page,...(notice ? {notice} : {target}),text:from===to ? source : query,
            start:from===to ? start : 0,end:from===to ? end : query.length});
        }
        return {revision,matches,truncated:content.truncated===true};
      },
      async preview(revision,commands,signal) {
        const edit=commands.length===1?commands[0]:{operation:'batch',edits:commands};
        const {content}=await get({view:'pdf-edit-plan',edit,revision},signal);
        if (document?.revision!==revision || !content.canCompile || !content.textImpact)
          throw new Error(local(['无法核对字形变化，请重新预览。','Cannot verify glyph positions. Preview the changes again.']));
        return obj(content.textImpact);
      },
      async apply(revision,commands) {
        if (document?.revision!==revision || document.mode!=='edit') throw new Error(local(['PDF 已变动，请重新预览','The PDF changed. Preview the replacements again.']));
        await applyCommand({edit:commands.length===1 ? commands[0] : {operation:'batch',edits:commands}});
      },
    });
  }

  function locateDocumentMatch(selector: string, query: string, serial: number, signal?: AbortSignal): Promise<Range | undefined> {
    return new Promise(resolve => {
      const end = performance.now() + 2000;
      function check(): void {
        const node = documentRoot.querySelector<HTMLElement>(selector);
        const range = node && documentMatch(node, query);
        if (range || signal?.aborted || serial !== searchTick || performance.now() >= end) resolve(range || undefined);
        else requestAnimationFrame(check);
      }
      check();
    });
  }

  function labelPdfMatch(result: NonNullable<typeof pdfSearch>, index:number): void {
    const hit=result.matches[index]!;
    pdfResults.mark(result);
    pdfFindCount.textContent=(index+1)+' / '+result.matches.length+(result.truncated?'+':'');
    pdfSearchSource.hidden = false;
    pdfSearchSource.dataset.textSource = text(hit.source) || 'native';
    pdfSearchSource.textContent = local(hit.source === 'ocr' ? ['识别文字', 'Recognized text']
      : hit.source === 'mixed' ? ['识别及原生文字', 'Recognized and native text'] : ['原生文字', 'Native text']);
    if (result.partial) pdfSearchSource.textContent += ' · ' + local(['已跳过无法读取的页面', 'Unreadable pages skipped']);
  }
  async function locatePdfMatch(result: NonNullable<typeof pdfSearch>, index:number, serial:number, signal?:AbortSignal): Promise<void> {
    const page = number(result.matches[index]?.page);
    result.index=index;
    lastFoundText=result.query;
    labelPdfMatch(result,index);
    pdfReader?.searchMatches(result.matches,index);
    pdfReader?.jumpToSearch(page);
    const range=await new Promise<Range|undefined>(resolve=>{
      const end=performance.now()+2200;
      function check():void {
        if (signal?.aborted || serial!==searchTick || performance.now()>=end) { resolve(undefined); return }
        const match=pdfReader?.searchRange(page);
        if (match) resolve(match);
        else requestAnimationFrame(check);
      }
      check();
    });
    if (range && searchTick===serial && !signal?.aborted) selectMatch(pdfMatchSelection=range);
  }
  function findWordPage(query: string, previous?: SearchCursor): Range | undefined {
    const stream = wordWindow;
    return findWordText(stream?.roots() ?? [documentRoot], query, previous, paragraph => {
      const page = stream?.pageOf(paragraph) ?? number(Number(paragraph.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage));
      if (page) openPage?.(page);
      revealWordOutline(paragraph, documentRoot);
    });
  }
  async function findText(value: string): Promise<void> {
    const query = value.trim();
    if (!query || !document) return;
    if (document.format==='pdf') { await stepPdfSearch(query,1); return }
    const serial = ++searchTick;
    const signal = request?.signal;
    if (document.format === 'xlsx' || document.format === 'pptx') {
      const { content } = await get({ view: 'search', query }, signal);
      if (searchTick !== serial || signal?.aborted) return;
      const entries = list(content.matches);
      if (!entries.length) {
        app.alert(app.tr('noMatch'));
        return;
      }
      if (searchKey !== query) { searchIndex = -1; searchKey = query }
      searchIndex = (searchIndex + 1) % entries.length;
      const hit = entries[searchIndex]!;
      lastFoundText = query;
      if (document.format === 'pptx') { locateSlideMatch(hit, query); return }
      const ref = text(hit.ref);
      sheetView?.locate(text(hit.sheet), ref);
      const range = await locateDocumentMatch('td[data-cell="' + CSS.escape(ref) + '"]', query, serial, signal);
      if (range && searchTick === serial) selectMatch(range);
      return;
    }
    const range = findWordPage(query, lastQuery === query ? lastMatch : undefined);
    lastQuery = query;
    lastMatch = range && { endContainer: range.endContainer, endOffset: range.endOffset };
    lastFoundText = range?.toString() ?? '';
    clearWordSearch();
    if (range) {
      if (document.format === 'docx') CSS.highlights.set('echo-word-find', wordSearchHighlight = new Highlight(range));
      selectMatch(range);
    } else app.alert(app.tr('noMatch'));
  }
  function clearWordSearch(): void {
    if (wordSearchHighlight && CSS.highlights.get('echo-word-find') === wordSearchHighlight) CSS.highlights.delete('echo-word-find');
    wordSearchHighlight = undefined;
  }
  function openPdfImageOutput(pages:number[],template='{name}-{page}') {
    if (!request || !document) return;
    const {revision,id}=document;
    showPdfImageOutput(app,pages,number(snapshot.pageCount),request.signal,async (options,signal)=>{
      const result=await get({view:'scan-export',mode:'page',template,...options},signal);
      if (id!==document?.id || revision!==result.document.revision || revision!==document.revision) {
        throw new Error(local(['PDF 已修改，请重新打开导出窗口。','The PDF changed. Reopen the export dialog.']));
      }
      return result.content as ScanExport;
    },downloadOfficeAsset);
  }
  async function flushPdfFieldValue():Promise<void>{
    const owner=document?.id;
    await pdfReader?.commitTextEdit();
    await pendingMutation;
    if (disposed || !owner || document?.id!==owner)throw new Error(local(['请重新选择当前文档。','Select the current document again.']));
  }
  async function exportPdf(kind: 'text' | 'structured' | 'page-image' | 'form-data' | 'annotation-data', options: Fields = {}): Promise<void> {
    if (!document) return;
    if (obj(snapshot.pdfAccess).copy === false) throw new Error(local(['当前 PDF 权限不允许导出内容。', 'The current PDF permissions restrict content export.']));
    if (kind==='page-image') {
      await pdfReader?.commitTextEdit();
      return openPdfImageOutput([pdf]);
    }
    if(kind==='form-data')await flushPdfFieldValue();
    const filename = document.name.replace(/\.pdf$/iu, '');
    let body:Blob, suffix:string;
    if (kind==='text'||kind==='structured') {
      await pdfReader?.commitTextEdit();
      const {id,revision}=document;
      const {content,document:source}=await get({view:'text',textFormat:kind==='text'?'plain':'structured',...options});
      if (document?.id!==id||document.revision!==revision||source.revision!==revision) throw new Error(local(['文档已更改，请重新导出','The document changed. Export again.']));
      const skipped=list(content.skipped).map(row=>number(row.page));
      const issues=list(content.unresolved).map(row=>number(row.page));
      const partial=content.complete!==true;
      if (partial) {
        const detail=[...new Set([...skipped,...issues])].slice(0,20).join(', ');
        app.alert(local([`部分文字或定位未解析。请查看结构化结果，涉及页码 ${detail}`,
          `Some text or positions were unresolved. Check the structured export for pages ${detail}.`]));
      }
      const tail=(options.pageNumbers?'-pages':'')+(partial?'-partial':'');
      suffix=tail+(kind==='structured'?'.json':'.txt');
      if(kind==='structured') body=new Blob([JSON.stringify(content)],{type:'application/json'});
      else {
        const byPage=new Map(list(content.pages).map(page=>[number(page.page),text(page.text)]));
        const values=(content.selected as number[]).map(page=>byPage.get(page)??local([`[第 ${page} 页无法读取]`,`[Page ${page} unreadable]`]));
        body=new Blob([values.join('\n\n')],{type:'text/plain'});
      }
    } else {
      const {scope:range,...parameters}=options;
      const content=(await get({view:kind,...parameters,...(kind==='annotation-data'?{preview:true}:{})})).content;
      suffix=kind==='annotation-data'?'-annotations.xfdf':'.xfdf';
      if(kind==='annotation-data' && !await showPdfAnnotationExport(app,range==='all'?'all':options.annotationIds?'selected':'pages',
        filename+suffix,content.rows as PdfAnnotationImportPreview['rows'],viewEvents.signal))return;
      body=new Blob([text(content.xfdf)],{type:'application/xfdf'});
    }
    const url = URL.createObjectURL(body);
    const link = element('a');
    link.href = url;
    link.download = filename + suffix;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }

  async function openPdfCleanCopy(): Promise<void> {
    const signal = request?.signal;
    if (!signal) return;
    const original = await get({ view: 'clean-copy-options' }, signal);
    signal.throwIfAborted();
    const filename = safeFilename(original.document.name.replace(/\.pdf$/iu, ''), 'document') + '-clean.pdf';
    showPdfCleanCopy(app, original.content as unknown as PdfCleanCopyOptions, signal, async (selection,cancel) => {
      const result = await get({ view: 'clean-copy', ...selection }, cancel);
      cancel.throwIfAborted();
      if (original.document.revision !== result.document.revision) throw new Error(local(['请重新选择 PDF 清理项目', 'Choose the PDF cleanup items again']));
      const bytes = Uint8Array.from(atob(text(result.content.base64)), char => char.charCodeAt(0));
      const coverage=obj(result.content.coverage);
      if (coverage.verified!==true) throw new Error(local(['未能核实清理副本','Could not verify the cleaned copy']));
      downloadOfficeAsset(new Blob([bytes], { type: 'application/pdf' }), filename);
      const counts=[coverage.checked,coverage.handled,coverage.retained,coverage.uncovered].map(list=>Array.isArray(list)?list.length:0);
      app.alert(local([
        `副本已重开核实。已检查 ${counts[0]} 类，处理 ${counts[1]} 类，保留 ${counts[2]} 类，范围外 ${counts[3]} 类。`,
        `Reopened the copy. Checked ${counts[0]} categories, processed ${counts[1]}, retained ${counts[2]}, outside scope ${counts[3]}.`,
      ]));
    },filename);
  }

  async function printWordDocument(merged?: Fields): Promise<void> {
    if (printPreview?.open) return;
    commitInput();
    await pendingMutation;
    if (disposed || document?.format !== 'docx') return;
    const item = document;
    const word = obj(merged?.word ?? snapshot.word);
    const settings = obj(word.settings);
    const flags = obj(settings.flags);
    const reverseFold = flags.bookFoldRevPrinting === true;
    const stream = merged ? undefined : wordWindow;
    const currentMode = wordReview.mode;
    const pages = !merged && wordPapers.length ? wordPapers : renderWordPapers(word, documentRoot, currentMode === 'markup', true);
    const hasRevisions = list(word.revisions).length > 0;
    const dialog = openWordPrintPreview(app, {
      name: item.name, current: merged ? 1 : wordPage, hasRevisions, hasComments: list(word.comments).length > 0,
      markup: currentMode === 'markup', fonts: wordTypography?.faces ?? [],
      layout: reverseFold || flags.bookFoldPrinting === true ? 'booklet' : flags.printTwoOnOne === true ? 'two' : 'single',
      binding: reverseFold ? 'right' : 'left',
      pagesPerBooklet: number(obj(settings.values).bookFoldPrintingSheets),
      finalize: async (base64, plan, signal) => {
        const result = await app.api<{ content: { base64: string } }>('document.preview', {
          ...scope, view: 'word-print-pdf', revision: item.revision, base64, plan,
        }, signal);
        return result.content.base64;
      },
      images: async (base64, plan, signal) => {
        const result = await app.api<{ content: { images: import('./office-print.js').PrintedWordImage[] } }>('document.preview', {
          ...scope, view: 'word-print-images', revision: item.revision, base64, plan,
        }, signal);
        return result.content.images;
      },
      read: async (markup, signal) => {
        const mode = markup ? 'markup' : 'final';
        if (merged || mode === currentMode || !hasRevisions) {
          if (stream) return { ...stream.printSource(signal), comments: list(word.comments) };
          await Promise.allSettled(pictures.values());
          signal.throwIfAborted();
          return { pages, comments: list(word.comments) };
        }
        stream?.preserveFonts(signal);
        const projection = await get({ view: 'workbench', reviewMode: mode }, signal);
        if (projection.document.revision !== item.revision) {
          throw new Error(local(['文档已变更，请重新打开打印预览', 'The document changed. Reopen print preview.']));
        }
        signal.throwIfAborted();
        const projectedWord = obj(projection.content.word);
        const measuring = element('div', 'document-body office-print-measure');
        measuring.style.width = '1640px';
        measuring.setAttribute('aria-hidden', 'true');
        host.append(measuring);
        try {
          const projectedPages = renderWordPapers(projectedWord, measuring, markup, true);
          measuring.append(...projectedPages);
          await Promise.allSettled(pictures.values());
          signal.throwIfAborted();
          wordReadingOrder(projectedPages, id + '-print', local);
          return { pages: projectedPages, comments: list(projectedWord.comments) };
        } finally { measuring.remove() }
      },
    });
    printPreview = dialog;
    dialog.addEventListener('close', () => { if (printPreview === dialog) printPreview = undefined }, { once: true });
  }

  function pdfPrintPaperSizes(content:Fields):PdfPrintSource['sizes'] {
    const labels=new Map(list(content.pageLabels).map(label=>[number(label.pageNumber),text(label.label)]));
    return list(content.pageSizes).map((size,index)=>{
      const unit=number(size.userUnit)||1;
      const rotated=number(size.rotation)%180!==0;
      const boxes:Record<string,{width:number;height:number}>={};
      for(const key of ['mediaBox','bleedBox','trimBox','artBox']){
        const rect=size[key];
        if(!Array.isArray(rect)||rect.length!==4||!rect.every(Number.isFinite)) continue;
        const w=(rect[2]-rect[0])*unit,h=(rect[3]-rect[1])*unit;
        if(w>0 && h>0)boxes[key]=rotated?{width:h,height:w}:{width:w,height:h};
      }
      return {width:number(size.width),height:number(size.height),label:labels.get(index+1),boxes};
    });
  }
  function choosePdfPrintFiles(receive: (files: PdfPrintSource[]) => void, signal: AbortSignal): void {
    const files: PdfPrintSource[] = [];
    openPathPicker(app, {
      kind: 'file', multiple: true, title: local(['选择要打印的 PDF', 'Choose PDFs to print']), workspace: scope.workspace, accept: app.tr('confirm'),
      async confirm(paths) {
        const selected: PdfPrintSource[] = [];
        for (const path of paths) {
          try {
            if (!/\.pdf$/iu.test(path)) throw new Error(local(['请选择 PDF 文档', 'Choose PDF documents']));
            const entry = await app.api<View>('document.open', { ...scope, path, editor: Boolean(tab.localFile) }, signal);
            if (entry.format !== 'pdf') throw new Error(local(['请选择 PDF 文档', 'Choose PDF documents']));
            const source = { ...scope, id: entry.id };
            const getPage = (page: number, requestSignal: AbortSignal, printComments?: boolean, printForms?:boolean, printBox?:string) =>
              app.api<{ document: View; content: Fields }>('document.preview', { ...source, page,
                ...(printComments === undefined ? {} : { print: true, printComments, printForms, printBox }) }, requestSignal);
            const initial = await getPage(1, signal);
            const access = obj(initial.content.pdfAccess);
            if (access.print === false)
              throw new Error(entry.name + ' · ' + local(['当前 PDF 权限不允许打印。', 'The current PDF permissions restrict printing.']));
            const sizes = pdfPrintPaperSizes(initial.content);
            if (!sizes.length || sizes.some(size => size.width <= 0 || size.height <= 0)) throw new Error(app.tr('pdfPageUnavailable'));
            const revision = initial.document.revision;
            selected.push({ key: entry.id, name: entry.name, sizes,
              async render(page, comments, cancellation, forms, area) {
                const projection = await getPage(page, cancellation, comments, forms, area.box);
                if (projection.document.revision !== revision)
                  throw new Error(entry.name + ' · ' + local(['文件已更改，请重新添加。', 'The file changed. Add it again.']));
                return renderPdfPrintPage(app, projection.content, area, access.printHigh === true, async resource => {
                  const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...source, resource, revision }, cancellation);
                  return 'data:' + asset.mime + ';base64,' + asset.base64;
                }, cancellation);
              },
            });
          } catch (error) {
            signal.throwIfAborted();
            selected.push({
              key: 'blocked:' + path, name: path.split(/[\\/]/u).pop() || 'PDF', sizes: [],
              failure: error instanceof Error ? error.message : String(error),
              async render() { throw error },
            });
          }
        }
        files.splice(0, files.length, ...selected);
      },
      accepted: () => receive(files),
    });
  }

  async function printDocument(): Promise<void> {
    if (!document) return;
    if (document.format === 'docx') return printWordDocument();
    if (document.format === 'xlsx') return printSpreadsheet();
    if (document.format === 'pptx') {
      if (printPreview?.open) return;
      commitInput();
      await pendingMutation;
      if (disposed || document?.format !== 'pptx') return;
      const presentation = obj(snapshot.presentation);
      const dialog = openSlidePrintPreview(app, {
        name: document.name, presentation, renderSlide: slide => slideSurface(presentation, slide, 'print'),
        ...(document.mode === 'edit' ? { writeSettings: async (printSettings) => {
          await applyCommand({ command: { kind: 'presentation.setPrintProperties', ...printSettings } });
        } } : {}),
      });
      printPreview = dialog;
      dialog.addEventListener('close', () => { if (printPreview === dialog) printPreview = undefined }, { once: true });
      return;
    }
    if (document.format !== 'pdf' || !pdfReader || printPreview?.open) return;
    if (obj(snapshot.pdfAccess).print === false) {
      app.alert(local(['当前 PDF 权限不允许打印。', 'The current PDF permissions restrict printing.']));
      return;
    }
    const documentId=document.id;
    if(document.mode==='edit'){
      await pdfReader.commitTextEdit();
      await pendingMutation;
      if(disposed || document?.id!==documentId || !pdfReader || printPreview?.open)return;
    }
    const reader = pdfReader;
    const name = document.name;
    const sizes = pdfPrintPaperSizes(snapshot);
    if (!sizes.length) return;
    const selected=selectedPdfPages();
    const pages: PrintablePage[] = [];
    let layout: ReturnType<typeof mountPdfPrintLayout>;
    const preview = openPdfPrintPreview(name, pages, () => layout.print());
    try {
      layout = mountPdfPrintLayout(app, preview, pages, name, sizes,
        (page, comments, signal, forms, area) => reader.image(page, true, signal, comments, forms, area),
        { key: document.id, selectedPages:selected.length ? selected : [reader.location().page], choose: choosePdfPrintFiles });
    } catch(error) {
      preview.dialog.close();
      throw error;
    }
    await preview.closed;
  }

  async function addSheetCamera(selection:SheetSelection,source:string,name:string):Promise<void> {
    if (document?.format!=='xlsx' || !request?.signal) return;
    commitInput();
    await pendingMutation;
    const revision=document.revision, signal=request.signal;
    const page=(await get({view:'camera',sheet:selection.sheet,source},signal)).content as unknown as SheetCameraPage;
    const bytes=await captureSheetCamera(page,pictureUrl,signal);
    signal.throwIfAborted();
    if(disposed || document.revision!==revision) return;
    let binary='';
    for(let index=0;index<bytes.length;index+=8192) binary+=String.fromCharCode(...bytes.subarray(index,index+8192));
    await applyCommand({command:{kind:'sheet.addCamera',sheetId:selection.sheet,name,source:page.source,
      dataBase64:btoa(binary),anchor:{kind:'oneCell',from:{row:selection.row,column:selection.column},
        width:page.width,height:page.height}}});
  }

  async function printSpreadsheet(): Promise<void> {
    if (printPreview?.open || !document) return;
    commitInput();
    await pendingMutation;
    if (disposed || document?.format !== 'xlsx') return;
    const current = sheets()[sheet];
    const itemName = document.name;
    if (!current) return;
    const revision = document.revision;
    const selection = sheetTarget?.sheet === current.id ? sheetTarget?.range : undefined;
    const selectedAddress = sheetTarget?.sheet === current.id ? sheetTarget?.cell : undefined;
    const visible = sheets().filter(value => value.state !== 'hidden' && value.state !== 'veryHidden'
      && (value.kind === 'worksheet' || value.kind === undefined));
    const pages: PrintablePage[] = [];
    const output = openPdfPrintPreview(itemName, pages);
    output.dialog.classList.add('spreadsheet-print-preview');
    let fitMode: 'width' | 'page' = 'width';
    const resizePage = (holder: HTMLElement, surface: HTMLElement, page: PrintablePage) => {
      const width = Math.max(1, output.sheets.clientWidth - 28);
      const height = Math.max(1, output.sheets.clientHeight - 28);
      const scale = Math.min(1, width / page.width, fitMode === 'page' ? height / page.height : 1);
      holder.style.width = page.width * scale + 'px';
      holder.style.height = page.height * scale + 'px';
      surface.style.setProperty('--sheet-paper-scale', String(scale));
    };
    const resizePages = () => {
      [...output.sheets.children].forEach((holder, index) => {
        const page = pages[index];
        const surface = holder.firstElementChild;
        if (page && holder instanceof HTMLElement && surface instanceof HTMLElement) resizePage(holder, surface, page);
      });
    };
    const sizes = new ResizeObserver(resizePages);
    sizes.observe(output.sheets);
    output.signal.addEventListener('abort', () => sizes.disconnect(), { once: true });
    const scopeSelect = element('select', 'office-select');
    scopeSelect.setAttribute('aria-label', local(['打印范围', 'Print range']));
    scopeSelect.append(new Option(local(['当前工作表', 'Active worksheet']), 'sheet'),
      new Option(local(['整个工作簿', 'Entire workbook']), 'workbook'));
    if (selection) scopeSelect.append(new Option(local(['所选区域', 'Selection']), 'selection'));
    const exportPdf = button(local(['导出 PDF', 'Export PDF']), () => app.act(() => exportSheetPrintPdf(itemName, pages, output.signal)), 'file-down');
    const exportImage = button(local(['导出选区图像', 'Export selection as image']), () => app.act(async () => {
      if (!selection || scopeSelect.value !== 'selection') return;
      const result = await get({ view: 'print', sheet: current.id, page: 1, range: selection, image: true }, output.signal);
      const page = result.content as unknown as Parameters<typeof renderSheetPaper>[0];
      const node = await resolveSheetPaper(page, pictureUrl);
      await exportSheetSelectionImage(itemName, selection, { node, width: page.width, height: page.height }, output.signal,
        async (base64, plan, signal) => {
          const result = await get({ view: 'sheet-print-images', revision, base64, plan }, signal);
          return (result.content as { images: import('./office-print.js').PrintedWordImage[] }).images;
        });
    }), 'image');
    const widthFit = button(local(['适合宽度', 'Fit width']), () => fit('width'), 'move-horizontal');
    const pageFit = button(local(['适合整页', 'Fit page']), () => fit('page'), 'maximize');
    function fit(value: 'width' | 'page') {
      const visible = activePaper();
      fitMode = value;
      output.dialog.dataset.printFit = value;
      widthFit.setAttribute('aria-pressed', String(value === 'width'));
      pageFit.setAttribute('aria-pressed', String(value === 'page'));
      resizePages();
      visible?.scrollIntoView({ block: 'start' });
    }
    widthFit.setAttribute('aria-pressed', 'true');
    pageFit.setAttribute('aria-pressed', 'false');
    function activePaper() {
      const box = output.sheets.getBoundingClientRect();
      const visible = [...output.sheets.children].map(node => ({ element: node as HTMLElement, box: node.getBoundingClientRect() }));
      return visible.find(item => item.box.bottom > box.top + 16)?.element;
    }
    const locateGrid = button(local(['定位到该页网格', 'Go to this page in the grid']), () => {
      const visible = activePaper();
      const destination = visible?.dataset.cell;
      const sheetId = visible?.dataset.sheetId;
      if (destination && sheetId) {
        output.dialog.close();
        sheetView?.locate(sheetId, destination);
      }
    }, 'locate-fixed');
    output.toolbar.insertBefore(scopeSelect, output.progress);
    output.toolbar.insertBefore(widthFit, output.progress);
    output.toolbar.insertBefore(pageFit, output.progress);
    output.toolbar.insertBefore(locateGrid, output.progress);
    output.toolbar.insertBefore(exportImage, output.print);
    output.toolbar.insertBefore(exportPdf, output.print);
    const gridAddress = selectedAddress && sheetAddress(selectedAddress);
    let controller: AbortController | undefined;
    const load = async () => {
      controller?.abort();
      controller = new AbortController();
      const signal = AbortSignal.any([controller.signal, output.signal]);
      const selected = scopeSelect.value;
      output.dialog.dataset.printFit = fitMode;
      exportImage.hidden = selected !== 'selection';
      let closestPaper: HTMLElement | undefined;
      pages.length = 0;
      output.sheets.replaceChildren();
      output.progress.textContent = local(['正在生成页面…', 'Rendering pages…']);
      output.print.disabled = exportPdf.disabled = exportImage.disabled = locateGrid.disabled = true;
      try {
        for (const source of selected === 'workbook' ? visible : [current]) {
          const fetchPage = async (page: number) => (await get({ view: 'print', sheet: source.id, page,
            ...(selected === 'selection' ? { range: selection } : {}) }, signal)).content as unknown as Parameters<typeof renderSheetPaper>[0];
          const first = await fetchPage(1);
          for (let index = 1; index <= first.count; index++) {
            const page = index === 1 ? first : await fetchPage(index);
            signal.throwIfAborted();
            const node = await resolveSheetPaper(page, pictureUrl);
            signal.throwIfAborted();
            node.dataset.sheet = text(source.name);
            node.dataset.pageNumber = String(page.number);
            const printable = { node, width: page.width, height: page.height };
            pages.push(printable);
            const holder = element('div', 'spreadsheet-print-page');
            const start = page.gridStart ?? { row: page.rows[0]?.index ?? 1, column: page.columns[0]?.index ?? 1 };
            holder.dataset.sheetId = text(source.id);
            holder.dataset.cell = sheetColumn(start.column) + start.row;
            const copy = node.cloneNode(true) as HTMLElement;
            resizePage(holder, copy, printable);
            holder.append(copy);
            output.sheets.append(holder);
            const end = page.gridEnd;
            if (!closestPaper && gridAddress && end
              && gridAddress.row >= start.row && gridAddress.row <= end.row
              && gridAddress.column >= start.column && gridAddress.column <= end.column) closestPaper = holder;
            output.progress.textContent = String(pages.length);
          }
        }
        output.print.disabled = exportPdf.disabled = exportImage.disabled = locateGrid.disabled = !pages.length;
        if (selected === 'sheet') closestPaper?.scrollIntoView({ block: 'start' });
      } catch (error) {
        if (signal.aborted) return;
        output.progress.textContent = error instanceof Error ? error.message : String(error);
      }
    };
    scopeSelect.addEventListener('change', () => void load(), { signal: output.signal });
    void load();
    await output.closed;
  }

  function openPdfPrintPreview(name: string, pages: PrintablePage[], printAction = () => printOfficePages(name, pages)) {
    const dialog = element('dialog', 'office-print-preview');
    const toolbar = element('div', 'panel-toolbar');
    const sheets = element('div', 'office-print-sheets');
    const title = app.tr('printPreview');
    const progress = element('span', '', local(['正在生成页面…', 'Rendering pages…']));
    progress.setAttribute('role', 'status');
    const print = button(local(['打印', 'Print']), () => app.act(printAction), 'printer');
    print.disabled = true;
    dialog.setAttribute('aria-label', title);
    const controller = new AbortController();
    const cancelOutput = () => {
      if (dialog.classList.contains('pdf-print-preview')) controller.abort();
    };
    dialog.addEventListener('cancel', cancelOutput, {once:true});
    toolbar.append(element('span', '', title), element('span', 'spacer'), progress, print,
      button(app.tr('close'), () => { cancelOutput(); dialog.close() }, 'x'));
    dialog.append(toolbar, sheets);
    printPreview = dialog;
    const closed = new Promise<void>(resolve => dialog.addEventListener('close', () => {
      controller.abort();
      dialog.remove();
      if (printPreview === dialog) printPreview = undefined;
      resolve();
    }, { once: true }));
    window.document.body.append(dialog);
    dialog.showModal();
    return { dialog, toolbar, sheets, progress, print, closed, signal: controller.signal };
  }

  const cellFormatPreview = (selection: SheetSelection) => async (code: string, signal: AbortSignal) =>
    (await get({ view: 'number-format', sheet: selection.sheet, cell: selection.cell, code }, signal)).content as {
      text: string; color?: string; sample?: boolean;
    };
  function editSheetNumberFormat(anchor: HTMLElement, selection: SheetSelection): void {
    openSheetNumberFormat(app, anchor, text(selection.style?.numberFormat) || 'General', cellFormatPreview(selection),
      code => tools.dispatch({ kind: 'sheet.setRangeStyle', sheetId: selection.sheet, range: selection.range, style: { numberFormat: code } }));
  }
  function editSheetCellFormat(_anchor: HTMLElement, selection: SheetSelection): void {
    openSheetCellFormat(app, selection, cellFormatPreview(selection), style => {
      const commands = (selection.ranges ?? [selection.range]).map(range => ({ kind: 'sheet.setRangeStyle', sheetId: selection.sheet, range, style }));
      return tools.dispatch(commands.length === 1 ? commands[0]! : { kind:'document.batch', commands });
    }, request?.signal);
  }

  function paintSheetPeerStatus(state: View): void {
    const peer=state.peerChanges;
    const label=peer?.saved ? local(['另一会话已保存更新','Another session saved updates'])
      : peer?.drafts ? local(['其他会话有未保存的修改','Other sessions have unsaved edits']) + ' (' + peer.drafts + ')' : '';
    const details=local(['查看文件版本','View file versions']);
    sheetPeerStatus.hidden=!label;
    if (!label) return;
    sheetPeerStatus.textContent=label;
    sheetPeerStatus.setAttribute('aria-label',label+' · '+details);
    sheetPeerStatus.title=label+' · '+details;
    sheetPeerStatus.dataset.peerState=peer?.saved ? 'saved' : 'draft';
  }
  function paintPdfCopyVerification():void {
    const known=document?.format==='pdf' && !document.dirty && pdfRedactedCopyProof(app,document.name);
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
    const known=state && pdfRedactedCopyProof(app,state.name);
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
    app.markTabDirty(tab, document.dirty);
    const word = document.format === 'docx';
    wordPageStatus.hidden = wordCountStatus.hidden = !word;
    wordDirtyStatus.hidden = !word || !document.dirty;
    wordDirtyStatus.textContent = local(['未保存', 'Unsaved']);
    sheetDirtyStatus.hidden = document.format !== 'xlsx' || !document.dirty;
    sheetDirtyStatus.textContent = wordDirtyStatus.textContent;
    slideDirtyStatus.hidden = document.format !== 'pptx' || !document.dirty;
    slideDirtyStatus.textContent = wordDirtyStatus.textContent;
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
    pdfResults.editable(editable && snapshot.pdfLegacyPageReorderOnly!==true && access.modify!==false && access.copy!==false);
    pdfCompareButton.disabled = access.copy === false;
    paintPdfCopyVerification();
    reading.hidden = editable;
    ribbon.hidden = !editable;
    workspace.dataset.editable = String(editable);
    host.dataset.officeFormat = document.format;
    closeSlideViewOptions?.();
    if (!editable && document.format === 'pptx') {
      const slides = list(obj(snapshot.presentation).slides);
      slideReadActions.replaceChildren(slideNotesButton, slideCopyReads, slidePrintButton, slideFullScreen, slideExtraView,
        ...(slides.some(item => list(item.comments).length || list(item.modernComments).length) ? [slideReviewButton] : []));
      reading.replaceChildren(findField, presentationFind, slideNavigation, pageTools, slideReadOptions, slideReadMore);
    } else if (!editable) {
      const extra = document.format === 'docx' ? [wordNavigation, wordWebLayout, wordOutlineLayout, wordTone, wordPairButton, wordPrintButton, wordCompareButton, ...(list(obj(snapshot.word).comments).length ? [wordCommentsButton] : []),
        ...(list(obj(snapshot.word).revisions).length ? [wordReview.modeButton()] : [])] : document.format === 'xlsx'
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

  function pictureUrl(resource: string): Promise<string> {
    let pending = pictures.get(resource);
    if (!pending) {
      const revision = document?.format === 'pptx' ? document.revision : undefined;
      pending = app.api<{ mime: string; base64: string }>('document.resource', { ...scope,
        resource: resource.replace(/^echo-resource:/, ''), ...(revision === undefined ? {} : { revision }),
      }).then(value => {
        if (revision !== undefined && document?.revision !== revision) {
          throw new DOMException('The slide resource is from an older revision.', 'AbortError');
        }
        return 'data:' + value.mime + ';base64,' + value.base64;
      });
      pictures.set(resource, pending);
    }
    return pending;
  }
  function slideAssetScope(signal: AbortSignal, revision: number, astRevision?: number) {
    const requests: Promise<unknown>[] = [];
    const verify = () => {
      signal.throwIfAborted();
      if (document?.revision !== revision || astRevision !== undefined && document.astRevision !== astRevision) {
        throw new DOMException('The slide revision changed while rendering.', 'AbortError');
      }
    };
    const load = async (source: string): Promise<string> => {
      verify();
      const resource = source.replace(/^echo-resource:/u, '');
      const cached = slidePictureSources.get(resource);
      if (cached) return cached;
      const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource, revision }, signal);
      verify();
      const url = 'data:' + asset.mime + ';base64,' + asset.base64;
      slidePictureSources.set(resource, url);
      if (slidePictureSources.size > 48) slidePictureSources.delete(slidePictureSources.keys().next().value!);
      return url;
    };
    const track = (request: Promise<unknown>) => { requests.push(request) };
    return {
      signal, load, track,
      url(source: string) { const request = load(source); track(request); return request },
      async ready() { await Promise.all(requests); verify() },
    };
  }
  function slideMediaUrl(resource: string): Promise<string> {
    const key = resource.replace(/^echo-resource:/u, '');
    const existing = slideMediaSources.get(key);
    if (existing) return existing.ready;
    const { signal } = slideMediaRequests;
    const ready = app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource: key, revision: document?.revision }, signal)
      .then(({ mime, base64 }) => {
        signal.throwIfAborted();
        if (!/^(?:audio|video)\//iu.test(mime) && mime !== 'text/vtt') {
          throw new Error(local(['此部件没有可播放的媒体类型', 'This part has no playable media type']));
        }
        const bytes = Uint8Array.from(atob(base64), character => character.charCodeAt(0));
        const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
        source.url = url;
        return url;
      }).catch(error => {
        if (slideMediaSources.get(key) === source) slideMediaSources.delete(key);
        throw error;
      });
    const source: { url?: string; ready: Promise<string> } = { ready };
    slideMediaSources.set(key, source);
    return ready;
  }
  function resetSlideMedia(): void {
    slideMediaRequests.abort();
    slideMediaRequests = new AbortController();
    for (const { url } of slideMediaSources.values()) if (url) URL.revokeObjectURL(url);
    slideMediaSources.clear();
    slidePictureSources.clear();
  }
  function pic(resource: string, width?: number, height?: number, effects?: Fields[], fallback?: string,
    work?: ReturnType<typeof slideAssetScope>): HTMLImageElement {
    const image = element('img', 'preview-image');
    if (width) image.width = width;
    if (height) image.height = height;
    if (work) {
      const stop = () => image.removeAttribute('src');
      work.signal.addEventListener('abort', stop, { once: true });
      const attempts = [{ resource, effects }, ...(effects?.length ? [{ resource }] : []), ...(fallback ? [{ resource: fallback }] : [])];
      work.track((async () => {
        let failure: unknown;
        for (const candidate of attempts) {
          try {
            const key = candidate.resource.replace(/^echo-resource:/u, '');
            const original = await work.load(candidate.resource);
            const source = 'effects' in candidate && candidate.effects?.length
              ? await renderSlidePictureEffects(original, candidate.effects) : original;
            work.signal.throwIfAborted();
            image.src = source;
            try { await image.decode() } catch (error) { if (!work.signal.aborted) slidePictureSources.delete(key); throw error }
            work.signal.throwIfAborted();
            return;
          } catch (error) {
            work.signal.throwIfAborted();
            failure = error;
          }
        }
        throw failure;
      })().finally(() => work.signal.removeEventListener('abort', stop)));
      return image;
    }
    const resolve = (source: string) => {
      const pending = pictureUrl(source);
      if (!effects?.length) return pending;
      const key = JSON.stringify([source, effects]);
      const cached = pictureVariants.get(key);
      if (cached) return cached;
      const adjusted = pending.then(url => renderSlidePictureEffects(url, effects));
      pictureVariants.set(key, adjusted);
      if (pictureVariants.size > 12) pictureVariants.delete(pictureVariants.keys().next().value!);
      return adjusted;
    };
    const set = (url: string) => { if (!disposed) image.src = url };
    const retry = () => {
      if (fallback) void resolve(fallback).catch(() => pictureUrl(fallback)).then(set).catch(() => {});
      else if (effects?.length) void pictureUrl(resource).then(set).catch(() => {});
    };
    if (fallback) image.addEventListener('error', retry, { once: true });
    void resolve(resource).then(set).catch(retry);
    return image;
  }

  function slideMedia(shape: Fields, thumbnail: boolean, accessible: boolean, presenting: boolean, showNarration: boolean,
    work?: ReturnType<typeof slideAssetScope>, viewLifetime?: AbortSignal): HTMLElement {
    const resource = text(shape.resourceId);
    const poster = text(shape.posterResourceId);
    const video = shape.type === 'video';
    const region = element('div', 'office-slide-media-frame');
    const name = text(shape.name) || local(['幻灯片媒体', 'Slide media']);
    const cover = poster ? pic(poster, undefined, undefined, undefined, undefined, work) : element('div', 'office-slide-thumbnail-media');
    if (cover instanceof HTMLImageElement) cover.alt = accessible ? name + ' · ' + local(['封面', 'Poster']) : '';
    else cover.append(icon(video ? 'video' : 'audio-lines'));
    region.append(cover);
    const playback = obj(shape.playback);
    if (presenting && !showNarration && playback.narration === true) return region;
    const unavailable = (reason: 'missing-source' | 'unsupported-format' | 'decode-error', focus = false) => {
      if (region.dataset.slideMediaStatus === reason) return;
      region.dataset.slideMediaStatus = reason;
      const message = reason === 'unsupported-format' ? local(['此媒体格式无法播放', 'Unsupported media format'])
        : reason === 'decode-error' ? local(['媒体无法解码', 'Media could not be decoded'])
          : local(['缺少媒体源', 'Media source unavailable']);
      const status = element('div', 'office-slide-media-status');
      status.append(icon('file-warning'), element('span', '', message));
      if (accessible) {
        status.setAttribute('role', 'status');
        status.setAttribute('aria-label', name + ' · ' + message);
        status.tabIndex = -1;
      }
      region.replaceChildren(cover, status);
      if (focus && accessible) status.focus({ preventScroll: true });
    };
    if (!thumbnail && !resource) unavailable('missing-source');
    else if (!thumbnail && resource) {
      const revision = slideMediaRequests.signal;
      const localScope = work?.signal ?? viewLifetime;
      const lifetime = localScope ? AbortSignal.any([revision, localScope]) : revision;
      const mimeType = text(shape.mimeType);
      const playbackElement = video ? 'video' : 'audio';
      if (/^(?:audio|video)\//u.test(mimeType) && !element(playbackElement).canPlayType(mimeType)) {
        unavailable('unsupported-format');
        return region;
      }
      let automaticStart = false;
      const play = button(local(['播放媒体', 'Play media']), event => {
        event.stopPropagation();
        if (lifetime.aborted) return;
        const moveFocus = accessible && !automaticStart;
        play.disabled = true;
        app.act(async () => {
          let sourceReady = false;
          try {
            const src = await slideMediaUrl(resource);
            if (lifetime.aborted || !region.isConnected) return;
            sourceReady = true;
            const media = element(playbackElement, 'office-slide-media');
            media.controls = true;
            media.setAttribute('aria-label', name);
            const decodeFailed = () => { if (!lifetime.aborted && region.isConnected) unavailable('decode-error', moveFocus) };
            media.addEventListener('error', decodeFailed, { once: true, signal: lifetime });
            if (video) {
              const tracks = list(shape.mediaCaptions).filter(caption => text(caption.resourceId));
              const sources = await Promise.allSettled(tracks.map(track => slideMediaUrl(text(track.resourceId))));
              if (lifetime.aborted || !region.isConnected) return;
              let hasDefault = false;
              for (const [index, source] of sources.entries()) {
                if (source.status !== 'fulfilled') continue;
                const track = element('track');
                track.kind = 'captions';
                track.label = text(tracks[index]?.label);
                track.srclang = text(tracks[index]?.language) || app.language;
                track.default = !hasDefault;
                hasDefault = true;
                track.src = source.value;
                media.append(track);
              }
            }
            const trim = obj(shape.mediaTrim);
            media.volume = typeof playback.volume === 'number' ? Math.min(1, Math.max(0, playback.volume / 100)) : .5;
            media.muted = Boolean(playback.muted);
            mountSlideMediaPlayback(media, {
              startMs: number(trim.startMs), endMs: number(trim.endMs), loop: Boolean(playback.loop),
              repeatTimes: typeof playback.repeatTimes === 'number' ? playback.repeatTimes : undefined,
              repeatDurationMs: typeof playback.repeatDurationMs === 'number' ? playback.repeatDurationMs : undefined,
            }, lifetime, decodeFailed);
            media.src = src;
            region.replaceChildren(media);
            if (moveFocus) media.focus();
            if (!accessible) media.tabIndex = -1;
            media.addEventListener('keydown', event => {
              if (!(event instanceof KeyboardEvent) || event.target !== media || event.key !== ' ') return;
              event.preventDefault();
              event.stopImmediatePropagation();
              if (event.repeat) return;
              if (media.paused) app.act(async () => {
                try { await media.play() }
                catch { decodeFailed() }
              });
              else media.pause();
            }, { capture: true, signal: lifetime });
            await media.play();
          } catch {
            if (!lifetime.aborted && region.isConnected) unavailable(sourceReady ? 'decode-error' : 'missing-source', moveFocus);
          } finally { play.disabled = false }
        });
      }, 'play', 'office-slide-play');
      if (!accessible) {
        play.tabIndex = -1;
        play.addEventListener('pointerdown', event => event.preventDefault());
      }
      region.append(play);
      if (presenting && playback.autoplay === true) {
        const delay = Math.min(2_147_483_647, Math.max(0, number(playback.startDelayMs)));
        const start = window.setTimeout(() => {
          if (!lifetime.aborted && play.isConnected) {
            automaticStart = true;
            play.click();
          }
        }, delay);
        lifetime.addEventListener('abort', () => window.clearTimeout(start), { once: true });
      }
    }
    return region;
  }

  function wordPageImage(resource: string, width?: number, height?: number, fallback?: string): HTMLImageElement {
    const image = element('img', 'preview-image');
    if (width) image.width = width;
    if (height) image.height = height;
    image.dataset.wordPageImage = resource.replace(/^echo-resource:/u, '');
    if (fallback) image.dataset.wordPageImageFallback = fallback.replace(/^echo-resource:/u, '');
    return image;
  }

  async function settleDocumentWordFields(command: Fields): Promise<Fields> {
    commitInput();
    await pendingMutation;
    if (!document || !wordEditable()) throw new Error(local(['请在编辑模式更新 Word 域', 'Update Word fields in editing mode']));
    const word = obj(snapshot.word);
    const fieldIds = Array.isArray(command.fieldIds) ? new Set(command.fieldIds) : undefined;
    const pageField = (field: Fields) => /^(?:PAGE|PAGEREF|NUMPAGES|SECTION|SECTIONPAGES)(?:\s|$)/iu.test(text(field.instruction));
    const affectedFields = list(word.fields).filter(field => pageField(field) && (!fieldIds || fieldIds.has(field.id)));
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
        return wordFieldPagination(pages, list(value.sections));
      } finally { surface.remove() }
    };
    const initial = measure(word);
    const result = await settleWordPagination(command, initial, rebuild ? contentsRows : new Set(),
      rebuild ? [] : affectedFields.map(field => text(field.id)), async candidate => {
        const reply = await get({ view: 'word-field-layout', command: candidate });
        if (disposed || reply.document.revision !== revision || document?.revision !== revision || !wordEditable()) {
          throw new Error(local(['文档已更改，请重新更新域', 'The Word document changed. Update its fields again']));
        }
        return measure(obj(reply.content.word));
      });
    if (!result) throw new Error(local(['分页尚未稳定，域未保存', 'Pagination did not stabilize. Field changes were not saved.']));
    return result;
  }

  function renderWordPapers(word: Fields, viewport: HTMLElement, markup: boolean, printing = false, deferredImages = false): HTMLElement[] {
    for (const face of wordTypography?.faces ?? []) window.document.fonts.add(face);
    const floats = new Map<string, WordFloatingFrame>();
    const render: WordRender = { word, markup, printing, deferredImages, floats, textBoxFlows: wordTextBoxFlows(list(word.blocks)) };
    const pages = wordPages(word, viewport, (block, story) => {
      const node = wordBlocks([block], render, story)[0]!;
      if (!story && block.type === 'table') prepareWordFloatingTable(node, block, floats);
      return node;
    }, !printing && wordEditable(), floats, mark =>
      renderWordWatermark(mark, resource => deferredImages ? wordPageImage(resource) : pic(resource)), pictureUrl);
    for (const page of pages) addWordPageBackground(page, word);
    return pages;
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
      floats: new Map(), textBoxFlows: wordTextBoxFlows(list(word.blocks)) };
    const blocks = list(word.blocks).flatMap(block => block.type === 'alt-chunk' && list(block.blocks).length
      ? list(block.blocks).map(child => ({ ...child, wordAltChunkPath: block.partPath })) : [block]);
    if (mode === 'outline') for (const block of blocks) {
      const id = text(block.id);
      if (!id || seededCollapse.has(id) || typeof block.outlineLevel !== 'number') continue;
      seededCollapse.add(id);
      if (obj(block.paragraphFormat).collapsed === true) collapsedHeadings.add(id);
    }
    const painted = wordBlocks(blocks, render);
    const initials = paintWordDropCaps(painted);
    const lines = painted.filter(line => !initials.has(line));
    page.append(mode === 'outline' ? wordOutlineFlow(lines, collapsedHeadings) : fragmentOf(lines));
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

  function wordBlocks(blocks: Fields[], render: WordRender, story = false): HTMLElement[] {
    const { word, markup, printing, deferredImages, floats } = render;
    const picture = (resource: string, width?: number, height?: number, fallback?: string) => deferredImages
      ? wordPageImage(resource, width, height, fallback) : pic(resource, width, height, undefined, fallback);
    const appendReview = (node: HTMLElement | null, revisions: unknown, atEnd = false) => {
      if (!node || !markup) return;
      const badges = list(revisions).map(revision => wordReview.badge(revision, printing));
      if (atEnd) node.append(...badges);
      else node.prepend(...badges);
    };
    return blocks.filter(block => block.inParagraph !== true).map(block => {
      if (block.drawingKind === 'embedded-object') return renderWordEmbeddedObject(block, picture, local);
      if (block.type === 'alt-chunk' && obj(block.recovery).state === 'source-retained') {
        const retained = element('p', 'word-alt-chunk-retained');
        retained.dataset.wordAltChunk = text(block.partPath);
        retained.dataset.wordAltChunkState = 'source-retained';
        retained.append(element('strong', '', local(['导入内容损坏，已保留原始部件', 'Damaged import retained in its original part'])),
          element('span', '', text(block.partPath)));
        return retained;
      }
      if (block.type === 'table') {
        const table = element('table', 'grid-table');
        if (typeof block.wordAltChunkPath === 'string') table.dataset.wordAltChunk = block.wordAltChunkPath;
        if (!story && typeof block.id === 'string') { table.dataset.wordTable = block.id; if (!printing) wordNodes.set(block.id, block) }
        if (text(block.caption).trim()) table.setAttribute('aria-label', text(block.caption));
        if (text(block.description).trim()) table.setAttribute('aria-description', text(block.description));
        wordTableAppearance(table, block);
        const borders = obj(block.borders);
        const rows = list(block.rows);
        const widths = Array.isArray(block.columnWidths) ? block.columnWidths : [];
        wordTableSize(table, block, widths);
        if (widths.length) {
          const columns = element('colgroup');
          for (const width of widths) {
            const col = element('col');
            if (number(width) > 0) col.style.width = points(width);
            columns.append(col);
          }
          table.append(columns);
        }
        const cellBorders = new Map<HTMLTableCellElement, WordTableCellBorderSource>();
        let previousMerges = new Map<string, HTMLTableCellElement>();
        const firstDataRow = rows.findIndex(row => row.repeatHeader !== true);
        for (const [index, row] of rows.entries()) {
          const tr = element('tr');
          if (!story && typeof row.id === 'string') { tr.dataset.wordRow = row.id; if (!printing) wordNodes.set(row.id, row) }
          const header = firstDataRow < 0 || index < firstDataRow;
          if (header) tr.dataset.wordRepeatHeader = '';
          if (typeof row.cantSplit === 'boolean') tr.dataset.wordCanSplit = String(!row.cantSplit);
          if (row.heightRule !== 'auto' && typeof row.height === 'number') tr.style.height = points(row.height);
          const nextMerges = new Map<string, HTMLTableCellElement>();
          let column = number(row.gridBefore);
          const before = wordTableGap(row.gridBefore, row.widthBefore);
          if (before) tr.append(before);
          for (const cell of list(row.cells)) {
            const span = Math.max(1, number(cell.colSpan ?? cell.gridSpan));
            const key = column + ':' + span;
            column += span;
            const started = cell.verticalMerge === 'continue' ? previousMerges.get(key) : undefined;
            if (started) {
              started.rowSpan++;
              nextMerges.set(key, started);
              cellBorders.get(started)!.last = { cell, row };
              continue;
            }
            const td = element(header ? 'th' : 'td');
            if (!story && typeof cell.id === 'string') { td.dataset.wordCell = cell.id; if (!printing) wordNodes.set(cell.id, cell) }
            td.dataset.wordColumn = String(column - span);
            td.colSpan = span;
            cellBorders.set(td, { cell, row });
            wordTableAppearance(td, cell, {
              top: index > 0 ? borders.insideHorizontal : undefined, bottom: index < rows.length - 1 ? borders.insideHorizontal : undefined,
              left: column > span ? borders.insideVertical : undefined, right: column < widths.length ? borders.insideVertical : undefined,
            });
            const children = wordBlocks(list(cell.blocks), render, story);
            wordTableCellContent(td, cell, children);
            if (!children.length) td.textContent = text(cell.text);
            appendReview(td.querySelector('p') ?? td, cell.reviewMarkers);
            tr.append(td);
            if (cell.verticalMerge === 'restart') nextMerges.set(key, td);
          }
          const after = wordTableGap(row.gridAfter, row.widthAfter);
          if (after) tr.append(after);
          appendReview(tr.querySelector('p') ?? tr.cells[0] ?? null, row.reviewMarkers);
          table.append(tr);
          previousMerges = nextMerges;
        }
        appendReview(table.querySelector('p') ?? table.rows[0]?.cells[0] ?? null, block.reviewMarkers);
        resolveWordTableBorders(table, block, cellBorders);
        return table;
      }
      const paragraph = element('p');
      if (typeof block.wordAltChunkPath === 'string') paragraph.dataset.wordAltChunk = block.wordAltChunkPath;
      if (!story && typeof block.outlineLevel === 'number' && block.outlineLevel >= 0 && block.outlineLevel <= 8) {
        paragraph.dataset.wordOutlineLevel = String(block.outlineLevel + 1);
      }
      const style = obj(block.paragraphFormat ?? block.style ?? block.properties);
      const dropCap = obj(style.dropCap);
      if (dropCap.variant === 'drop' || dropCap.variant === 'margin') {
        paragraph.dataset.wordDropCap = dropCap.variant;
        paragraph.dataset.wordDropCapLines = String(number(dropCap.lines) || 3);
        paragraph.dataset.wordDropCapSpacing = String(number(dropCap.spacing));
      }
      if (style.keepLines === true) paragraph.dataset.wordKeepLines = '';
      if (style.widowControl === false) paragraph.dataset.wordWidowControl = 'false';
      const align = text(style.align ?? style.alignment ?? block.alignment);
      if (['left', 'right', 'center', 'justify', 'start', 'end'].includes(align)) paragraph.style.textAlign = align;
      paragraph.style.marginTop = points(style.spaceBefore) || '0px';
      paragraph.style.marginBottom = points(style.spaceAfter) || '0px';
      paragraph.style.marginLeft = points(style.leftIndent);
      paragraph.style.marginRight = points(style.rightIndent);
      if (typeof style.startIndent === 'number') paragraph.style.marginInlineStart = points(style.startIndent);
      if (typeof style.endIndent === 'number') paragraph.style.marginInlineEnd = points(style.endIndent);
      paragraph.style.textIndent = points(style.firstLineIndent ?? (style.hangingIndent ? -number(style.hangingIndent) : undefined));
      if (typeof style.lineSpacing === 'number') {
        paragraph.style.lineHeight = style.lineRule === 'exact' || style.lineRule === 'atLeast'
          ? points(style.lineSpacing) : String(style.lineSpacing);
        paragraph.dataset.wordLineRule = text(style.lineRule || 'auto');
      }
      if (typeof style.bidi === 'boolean') paragraph.dir = style.bidi ? 'rtl' : 'ltr';
      const paper = obj(block.wordPageLayout ?? word.pageLayout);
      const direction = text(style.textDirection ?? paper.textDirection);
      const vertical = wordVerticalParagraph(direction);
      const grid = obj(paper.grid);
      const gridPitch = style.snapToGrid !== false && ['lines','linesAndChars','snapToChars'].includes(text(grid.type))
        && style.lineRule !== 'exact' ? number(grid.linePitch) : 0;
      if (gridPitch > 0) {
        const minimum = style.lineRule === 'atLeast' ? number(style.lineSpacing) : gridPitch;
        const pitch = Math.ceil(Math.max(minimum, gridPitch) / gridPitch) * gridPitch;
        paragraph.dataset.wordGridPitch = String(pitch);
        paragraph.style.lineHeight = pitch + 'pt';
      }
      if (vertical) {
        paragraph.dataset.wordVerticalFlow = direction;
        paragraph.style.writingMode = vertical.mode;
        paragraph.style.textOrientation = vertical.orientation;
        if (vertical.reverse) paragraph.dir = 'rtl';
        const margins = obj(paper.margins);
        const bodyHeight = number(paper.height) - number(margins.top) - number(margins.bottom);
        paragraph.style.inlineSize = 'max-content';
        paragraph.style.maxInlineSize = Math.max(10, bodyHeight || 380) + 'pt';
      }
      if (style.suppressAutoHyphens === true || obj(obj(word.settings).flags).autoHyphenation === false) paragraph.style.hyphens = 'manual';
      else if (obj(obj(word.settings).flags).autoHyphenation === true) paragraph.style.hyphens = 'auto';
      paragraph.lang = text(obj(word.defaultLanguage).language);
      if (style.kinsoku !== false && /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u.test(text(block.text))) {
        const language = list(block.runs).find(run => typeof run.eastAsiaLanguage === 'string')?.eastAsiaLanguage;
        paragraph.lang = text(language || obj(word.defaultLanguage).eastAsia) || paragraph.lang || 'zh';
        paragraph.style.lineBreak = 'strict';
        paragraph.style.overflowWrap = 'normal';
      }
      if (style.suppressLineNumbers === true) paragraph.dataset.wordSuppressLines = '';
      prepareWordParagraphSurface(paragraph, style);
      const runs = list(block.runs);
      let nextHorizontalAdvance = 0;
      let nextAbsoluteAdvance: number | undefined;
      let verticalAdvance = 0;
      for (const run of runs) {
        const noteRule = text(obj(run.noteSeparatorMark).kind);
        if (noteRule) {
          const rule = element('span', 'word-note-rule');
          rule.dataset.noteSeparatorMark = noteRule;
          rule.setAttribute('aria-hidden', 'true');
          paragraph.append(rule);
          continue;
        }
        const note = obj(run.noteReference);
        if (typeof note.noteId === 'string' && (note.noteType === 'footnote' || note.noteType === 'endnote')) {
          const marker = element('a', 'word-note-marker');
          marker.dataset.wordInlineLength = String(text(run.text).length);
          marker.dataset.wordNoteRef = note.noteType + ':' + note.noteId;
          marker.setAttribute('aria-label', note.noteType === 'footnote' ? local(['脚注', 'Footnote']) : local(['尾注', 'Endnote']));
          paragraph.append(marker);
          continue;
        }
        const instruction = text(run.field);
        const fieldCodeVisible = !!instruction && wordFieldCodes && document?.mode === 'edit' && !printing;
        if (fieldCodeVisible && run.fieldContinuation) continue;
        const span = element('span', '', fieldCodeVisible ? '{ ' + (text(run.fieldCode) || instruction) + ' }' : text(run.text));
        if (obj(run.break).kind === 'line') span.dataset.wordSoftBreak = '';
        if (typeof run.fieldId === 'string') {
          span.dataset.wordFieldId = run.fieldId;
          if (fieldCodeVisible) span.dataset.wordFieldCode = '';
          span.dataset.wordInlineLength = String(text(run.text).length);
        }
        const field = instruction.split(/\s/u, 1)[0]?.toUpperCase();
        const directive = obj(run.fieldDirective);
        if (!fieldCodeVisible && ['ADVANCE', 'PRINT', 'PRIVATE'].includes(field ?? '')) {
          span.hidden = true;
          if (directive.kind === 'advance' && run.fieldContinuation !== true) {
            if (typeof directive.absoluteX === 'number' && Number.isFinite(directive.absoluteX)) {
              nextAbsoluteAdvance = directive.absoluteX;
              nextHorizontalAdvance = 0;
            }
            nextHorizontalAdvance += number(directive.horizontal);
            verticalAdvance += number(directive.vertical);
          }
        }
        if (!fieldCodeVisible && field === 'ASK') span.hidden = true;
        if (!fieldCodeVisible && field === 'AUTOTEXTLIST' && typeof run.fieldId === 'string') {
          if (run.fieldTip) span.title = text(run.fieldTip);
          if (wordEditable() && run.fieldLocked !== true) span.dataset.wordAutoTextField = run.fieldId;
        }
        if (!fieldCodeVisible && run.fieldLocked !== true && field && ['PAGE', 'NUMPAGES', 'PAGEREF', 'SECTION', 'SECTIONPAGES'].includes(field)) {
          if (run.fieldContinuation) continue;
          span.dataset.wordPageField = field;
          span.dataset.wordFieldInstruction = instruction;
        }
        const appearance = { ...run, ...obj(run.style) };
        if (!printing && typeof appearance.styleId === 'string') setWordClipboardStyle(span, wordClipboardStyles(word), appearance.styleId);
        if (appearance.bold === true) span.style.fontWeight = 'bold';
        if (appearance.italic === true) span.style.fontStyle = 'italic';
        decorateWordRun(span, appearance.underline ? { style: text(appearance.underlineStyle), color: color(appearance.underlineColor) } : undefined,
          appearance.strike === true, appearance.doubleStrike === true);
        if (appearance.capitalization === 'small-caps') span.style.fontVariantCaps = 'small-caps';
        if (appearance.capitalization === 'uppercase') span.style.textTransform = 'uppercase';
        if (typeof appearance.rightToLeft === 'boolean') {
          span.dir = appearance.rightToLeft ? 'rtl' : 'ltr';
          // Word's run flag does not start a new embedding level.
          const marksOnly = /^[\p{P}\p{Zs}]+$/u.test(text(run.text));
          span.style.unicodeBidi = appearance.rightToLeft && marksOnly ? 'bidi-override' : 'normal';
        }
        if (color(appearance.color)) span.style.color = color(appearance.color);
        paintWordShading(span, obj(appearance.shading));
        if (color(appearance.highlight)) {
          span.style.backgroundColor = color(appearance.highlight);
          span.style.backgroundImage = 'none';
        }
        const border = obj(appearance.border);
        const borderKind = text(border.style);
        if (borderKind && borderKind !== 'nil' && borderKind !== 'none') {
          const stroke = /double|triple/i.test(borderKind) ? 'double' : /dash/i.test(borderKind) ? 'dashed' : borderKind === 'dotted' ? 'dotted' : 'solid';
          span.style.border = points(number(border.width) || .5) + ' ' + stroke + ' ' + (color(border.color) || 'currentColor');
          span.style.paddingInline = points(number(border.space));
          span.dataset.wordRunBorder = JSON.stringify(border);
        }
        if (typeof appearance.characterSpacing === 'number') span.style.letterSpacing = points(appearance.characterSpacing);
        if (gridPitch > 0 && appearance.snapToGrid !== false && (grid.type === 'linesAndChars'
          || grid.type === 'snapToChars' && /^[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\s]+$/u.test(text(run.text)))) {
          const adjustment = number(grid.characterSpace) / 4096;
          if (adjustment) span.style.letterSpacing = points(number(appearance.characterSpacing) + adjustment);
        }
        const lineBreak = Boolean(obj(run.break).kind);
        const advancesText = !span.hidden && !lineBreak && Boolean(text(run.text));
        if (typeof appearance.position === 'number' || advancesText && verticalAdvance) {
          span.style.position = 'relative';
          span.style.top = points((advancesText ? verticalAdvance : 0) - number(appearance.position));
        }
        if (advancesText && nextAbsoluteAdvance !== undefined) {
          span.dataset.wordAdvanceX = String(nextAbsoluteAdvance + nextHorizontalAdvance);
          nextAbsoluteAdvance = undefined;
          nextHorizontalAdvance = 0;
        } else if (advancesText && nextHorizontalAdvance) {
          span.style.marginInlineStart = points(paragraph.dir === 'rtl' ? -nextHorizontalAdvance : nextHorizontalAdvance);
          nextHorizontalAdvance = 0;
        }
        if (lineBreak) {
          verticalAdvance = 0;
          nextHorizontalAdvance = 0;
          nextAbsoluteAdvance = undefined;
        }
        if (appearance.emboss === true) span.style.textShadow = '-.7px -.7px white, .7px .7px #555';
        else if (appearance.imprint === true) span.style.textShadow = '.7px .7px white, -.7px -.7px #555';
        else if (appearance.shadow === true) span.style.textShadow = '1px 1px #777';
        if (appearance.glyphFill === 'none' || color(appearance.glyphFill)) {
          span.style.webkitTextFillColor = appearance.glyphFill === 'none' ? 'transparent' : color(appearance.glyphFill);
        }
        const outline = obj(appearance.glyphOutline);
        if (number(outline.width) > 0 && color(outline.color)) {
          span.style.webkitTextStroke = points(outline.width) + ' ' + color(outline.color);
        } else if (appearance.outline === true && appearance.glyphOutline !== 'none') {
          span.style.webkitTextStroke = '.5px currentColor';
          if (!appearance.glyphFill) span.style.webkitTextFillColor = 'transparent';
        }
        const size = number(appearance.fontSize ?? appearance.fontSizePt);
        if (appearance.verticalAlign === 'superscript' || appearance.verticalAlign === 'subscript') {
          span.style.verticalAlign = appearance.verticalAlign === 'superscript' ? 'super' : 'sub';
          span.style.fontSize = size >= 1 ? points(size * .75) : '.75em';
        }
        if (size >= 1 && size <= 400) {
          span.classList.add('word-run');
          span.style.setProperty('--run-size', size + 'pt');
        }
        if ((appearance.hidden === true && (printing || !wordEditable())) || (appearance.webHidden === true && render.webLayout)) span.hidden = true;
        paintWordRunFonts(span, appearance, wordTypography);
        const ruby = obj(run.ruby);
        if (!list(ruby.annotationRuns).length) {
          paintWordEastAsianLayout(span, obj(appearance.eastAsianLayout), Boolean(vertical), ['lrTbV', 'tbV'].includes(direction));
        }
        if (list(ruby.annotationRuns).length) {
          const annotation = element('rt', '', list(ruby.annotationRuns).map(item => text(item.text)).join(''));
          annotation.lang = text(ruby.language);
          if (number(ruby.fontSize)) annotation.style.fontSize = points(ruby.fontSize);
          const base = element('ruby');
          base.style.setProperty('ruby-align', ruby.alignment === 'left' ? 'start' : ruby.alignment === 'right' ? 'end'
            : ruby.alignment === 'distributeSpace' ? 'space-around' : ruby.alignment === 'distributeLetter' ? 'space-between' : 'center');
          if (number(ruby.baseFontSize)) base.style.fontSize = points(ruby.baseFontSize);
          const baseRuns = list(ruby.baseRuns);
          if (!baseRuns.length) base.append(...span.childNodes);
          for (const item of baseRuns) {
            const part = element('span', 'word-phonetic-base', text(item.text));
            const native = { ...item, ...obj(item.style) };
            if (native.bold === true) part.style.fontWeight = 'bold';
            if (native.italic === true) part.style.fontStyle = 'italic';
            if (color(native.color)) part.style.color = color(native.color);
            decorateWordRun(part, native.underline ? { style: text(native.underlineStyle), color: color(native.underlineColor) } : undefined,
              native.strike === true, native.doubleStrike === true);
            paintWordRunFonts(part, native, wordTypography);
            base.append(part);
          }
          base.append(annotation);
          span.replaceChildren(base);
          span.dataset.wordInlineLength = String(text(run.text).length);
        }
        const resource = text(run.resourceId ?? obj(run.image).resourceId ?? obj(run.image).src);
        const image = obj(run.image);
        const editMath = !story && !printing && wordEditable() && word.trackChanges !== true && !run.revision;
        const math = renderWordMath(obj(run.math), editMath ? local(['编辑公式项', 'Edit equation term']) : undefined,
          editMath ? local(['填写公式占位符', 'Fill equation placeholder']) : undefined);
        if (math) {
          const family = wordMathFont(obj(word.mathSettings));
          if (family) math.style.fontFamily = wordFontFamily(family, wordTypography) + ', var(--word-math-fallback)';
          const ordinal = obj(run.math).ordinal;
          const paragraphId = text(block.id);
          let linear: HTMLInputElement | undefined;
          if (editMath && typeof ordinal === 'number' && paragraphId) {
            span.dataset.wordEquationOrdinal = String(ordinal);
            span.tabIndex = 0;
            span.setAttribute('aria-label', local(['选择数学公式', 'Select equation']));
            linear = equationModes.edit({ paragraphId, ordinal });
          }
          span.replaceChildren(linear ?? math);
        }
        const chartDrawing = image.drawingKind === 'chart';
        const diagramDrawing = image.drawingKind === 'diagram';
        const textBoxDrawing = image.drawingKind === 'text-box' && Boolean(image.box);
        const inkDrawing = image.drawingKind === 'ink';
        const groupDrawing = image.drawingKind === 'locked-canvas' || image.drawingKind === 'shape-group';
        const nativeShape = image.drawingKind === 'shape' && Boolean(obj(image.geometryDetail).kind);
        const legacyDrawing = image.compatibilityMode === 'vml';
        const legacyShape = legacyDrawing && image.drawingKind === 'shape';
        const legacyPicture = legacyDrawing && !legacyShape;
        const graphic = chartDrawing || diagramDrawing || textBoxDrawing;
        const graphicId = graphic ? text(image.drawingId) : '';
        const pictureId = image.inParagraph === true && !graphic && !inkDrawing && !groupDrawing && !legacyShape && !nativeShape ? text(image.drawingId) : '';
        const canEditPicture = pictureId && !legacyPicture && !story && !printing && wordEditable();
        const canEditGraphic = graphicId && !story && !printing && wordEditable();
        const floatingId = pictureId || graphicId || (inkDrawing || groupDrawing || legacyShape || nativeShape ? text(image.drawingId) : '');
        const float = !story && (printing || document?.mode === 'edit' || wordLayout === 'pages')
          && floatingId && image.placement === 'floating' && image.anchor ? floats : undefined;
        let rendered = chartDrawing ? renderWordChart(image, local(['无法渲染图表', 'Chart preview unavailable']))
          : diagramDrawing ? renderWordDiagram(image, local(['无法渲染 SmartArt', 'SmartArt preview unavailable']))
          : textBoxDrawing ? renderWordTextBox(image, render.textBoxFlows)
          : inkDrawing ? renderWordInk(image, local(['墨迹', 'Ink']))
          : groupDrawing ? renderWordShapeGroup(image, local(image.drawingKind === 'locked-canvas'
            ? ['锁定画布', 'Locked canvas'] : ['图形组', 'Drawing group']), picture)
          : nativeShape ? renderWordShape(image, local(['形状', 'Shape']), !story && !printing && wordEditable())
          : legacyShape ? renderWordVmlShape(image, local(['旧图形', 'Legacy shape']))
          : resource && image.inParagraph === true
          ? renderWordPicture(image, picture(resource, undefined, undefined, text(image.fallbackResourceId)), canEditPicture && word.trackChanges !== true ? {
            label: local(['调整图片大小', 'Resize picture']),
            resize: (width, height) => applyCommand({ command: { kind: 'word.setImageProperties', drawingId: pictureId, width, height } }),
            failed: error => app.act(() => { throw error }),
            ...(float && obj(image.anchor).locked !== true ? { anchor: {
              label: local(['拖动图片锚点', 'Drag picture anchor']),
              at: wordAnchorParagraphAt,
              move: paragraph => applyCommand({ command: { kind: 'word.moveImageAnchor', drawingId: pictureId, paragraphId: paragraph.dataset.paragraph, offset: 0 } }),
            } } : {}),
          } : undefined)
          : resource ? picture(resource, number(image.width) || undefined, number(image.height) || undefined, text(image.fallbackResourceId)) : span;
        if (legacyPicture) rendered.dataset.wordVmlImage = pictureId;
        if (!story && !printing && wordEditable() && word.trackChanges !== true
          && obj(obj(word.settings).documentProtection).enforcement !== true && wordCanGroup(image)) {
          rendered.dataset.wordGroupMember = text(image.drawingId);
          rendered.dataset.wordGroupKind = text(image.drawingKind) || 'image';
          const anchor = obj(image.anchor);
          rendered.dataset.wordGroupLayer = [obj(anchor.horizontal).relativeFrom,obj(anchor.vertical).relativeFrom,
            anchor.wrap,anchor.behindText].join(':');
          rendered.tabIndex = 0;
        }
        if (pictureId && !legacyPicture) {
          rendered.dataset.wordPicture = pictureId;
          if (canEditPicture) wordPictures.set(pictureId, image);
        }
        if (canEditGraphic) {
          rendered.dataset.wordGraphic = graphicId;
          if (chartDrawing) rendered.dataset.wordChart = graphicId;
          else if (diagramDrawing) rendered.dataset.wordDiagram = graphicId;
          else rendered.dataset.wordTextBox = graphicId;
          rendered.tabIndex = 0;
          wordGraphics.set(graphicId, image);
        }
        const contentControl = obj(run.contentControl);
        if (!printing && contentControl.id) {
          rendered.dataset.wordContentControl = text(contentControl.type);
          if (wordEditable() && contentControl.title) rendered.title = text(contentControl.title);
          if (wordDesignMode && wordEditable()) {
            rendered.dataset.wordControlDesign = text(contentControl.title) || text(contentControl.type);
          }
          if (document?.mode === 'edit' && wordReview.mode === 'markup' && wordFormsProtected()) {
            const model = list(obj(snapshot.word).contentControls).find(control => control.contentControlId === contentControl.id);
            if (model && isWordFillControl(model)) {
              const fill = () => openWordProtectedControl(view, rendered, model);
              rendered.dataset.wordFillControl = text(model.contentControlId);
              rendered.tabIndex = 0;
              rendered.setAttribute('role', 'button');
              rendered.setAttribute('aria-label', text(model.title) || text(model.type));
              rendered.addEventListener('click', event => { event.preventDefault(); event.stopPropagation(); fill() });
              rendered.addEventListener('keydown', event => {
                if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); event.stopPropagation(); fill() }
              });
            }
          }
        }
        if (float) {
          float.set(floatingId, { picture: image, frame: rendered });
          rendered = element('span', 'word-floating-origin');
          rendered.dataset.wordFloatingOrigin = floatingId;
          rendered.style.cssText = 'display:inline-block;width:0;height:0';
          rendered.setAttribute('aria-hidden', 'true');
        }
        const revision = obj(run.revision);
        const runChanges = list(run.reviewMarkers);
        if (markup) wordReview.mark(rendered, text(revision.id) ? revision : runChanges[0] ?? {}, printing);
        if (runChanges.length > (text(revision.id) ? 0 : 1)) {
          appendReview(paragraph, runChanges.slice(text(revision.id) ? 0 : 1), true);
        }
        if (graphic || inkDrawing || groupDrawing || legacyShape || nativeShape || resource || math || span.dataset.wordPageField) rendered.dataset.wordInlineLength = String(text(run.text).length);
        const href = fieldCodeVisible ? '' : text(run.href);
        const external = officeLinkTarget(href);
        if (href.startsWith('#') || external) {
          const link = element('a', 'office-word-link');
          link.href = external ?? href;
          if (external) { link.target = '_blank'; link.rel = 'noopener noreferrer' }
          else link.dataset.wordBookmarkRef = href.slice(1);
          const drawing = float?.get(floatingId)?.frame;
          const surface = drawing?.querySelector('.word-picture-surface');
          if (drawing && surface) {
            link.append(surface);
            drawing.prepend(link);
            paragraph.append(rendered);
          } else {
            link.append(rendered);
            paragraph.append(link);
          }
        } else {
          const previous = paragraph.lastElementChild;
          if (rendered === span && span.dataset.wordRunBorder && previous instanceof HTMLElement
            && previous.dataset.wordRunBorder === span.dataset.wordRunBorder) {
            previous.style.borderInlineEndWidth = previous.style.paddingInlineEnd = '0';
            span.style.borderInlineStartWidth = span.style.paddingInlineStart = '0';
          }
          paragraph.append(rendered);
        }
      }
      if (!runs.length) paragraph.textContent = text(block.text);
      if (!paragraph.childNodes.length) paragraph.append(element('br'));
      const paragraphChanges = list(block.reviewMarkers);
      appendReview(paragraph, paragraphChanges.filter(change => !text(change.type).startsWith('paragraph-')));
      appendReview(paragraph, paragraphChanges.filter(change => text(change.type).startsWith('paragraph-')), true);
      const start = number(block.wordSourceOffset);
      const listMarker = !start && renderWordListMarker(block, style, wordTypography, picture);
      if (listMarker) paragraph.prepend(listMarker);
      const sourceParagraph = block.wordSourceParagraph ? obj(block.wordSourceParagraph) : block;
      if (!story && typeof block.id === 'string') { paragraph.dataset.paragraph = block.id; if (!printing) wordNodes.set(block.id, sourceParagraph) }
      if (start) paragraph.dataset.wordFragmentStart = String(start);
      prepareWordTabs(paragraph, style, word);
      if (!printing && !story && wordEditable() && typeof block.id === 'string' && !block.wordSourceParagraph && isWordTextEditable(runs)) {
        paragraph.tabIndex = 0;
        paragraph.dataset.inlineEditable = '';
      }
      return paragraph;
    });
  }

  function wordAnchorParagraphAt(x: number, y: number): HTMLElement | undefined {
    return window.document.elementsFromPoint(x, y).map(node => node.closest<HTMLElement>('[data-paragraph]'))
      .find((node): node is HTMLElement => !!node && documentRoot.contains(node) && !!wordNodes.get(node.dataset.paragraph ?? ''));
  }

  function wordEquationAddress(node?: Element): WordEquationAddress | undefined {
    const equation = node?.closest<HTMLElement>('[data-word-equation-ordinal]');
    const paragraphId = equation?.closest<HTMLElement>('[data-paragraph]')?.dataset.paragraph;
    if (!paragraphId) return undefined;
    return { paragraphId, ordinal: Number(equation?.dataset.wordEquationOrdinal) };
  }
  function locateWordEquation(address: WordEquationAddress): HTMLElement | null {
    return documentRoot.querySelector(`[data-paragraph="${CSS.escape(address.paragraphId)}"] [data-word-equation-ordinal="${address.ordinal}"]`);
  }
  function revealWordEquation(address: WordEquationAddress, focus?: boolean): void {
    const node = locateWordEquation(address);
    if (!node) return;
    const page = Number(node.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
    if (page > 0 && page !== wordPage) openPage?.(page);
    (node.querySelector('input') ?? node).scrollIntoView({ block: 'nearest', inline: 'nearest' });
    selectWord(node);
    if (focus) (node.querySelector('input') ?? node).focus({ preventScroll: true });
    syncRibbon();
    officeRibbon.activate('equation');
  }
  async function switchWordEquationView(linear: boolean, address = selectedEquation): Promise<void> {
    if (!address || !wordEditable()) return;
    if (linear) {
      const run = list(wordNodes.get(address.paragraphId)?.runs).find(run => obj(run.math).ordinal === address.ordinal);
      const source = obj(run?.math).linear;
      if (typeof source !== 'string') {
        app.alert(local(['此公式包含无法在线性显示中保留的原生结构。公式仍以专业格式显示。', 'This equation contains native structures that linear input cannot preserve. It stays in professional view.']));
        return;
      }
      equationModes.showLinear(address, source);
      content();
    } else {
      try {
        const changed = await equationModes.showProfessional(address, command => applyCommand({ command }));
        if (!changed) content();
      } catch (error) {
        locateWordEquation(address)?.querySelector('input')?.setAttribute('aria-invalid', 'true');
        throw error;
      }
    }
    revealWordEquation(address, linear);
  }

  function closeWordPictureCrop(refresh = true): void {
    if (!pictureCrop) return;
    pictureCrop.editor.close();
    pictureCrop = undefined;
    if (refresh) scheduleRibbon();
  }

  function startWordPictureCrop(drawingId: string): void {
    if (document?.format !== 'docx' || !wordEditable() || obj(snapshot.word).trackChanges === true
      || obj(obj(obj(snapshot.word).settings).documentProtection).enforcement === true) return;
    const picture = wordPictures.get(drawingId);
    const selector = '[data-word-picture="' + CSS.escape(drawingId) + '"]';
    const frame = documentRoot.querySelector<HTMLElement>(selector + '[data-selected]') ?? documentRoot.querySelector<HTMLElement>(selector);
    if (!picture || !frame) return;
    closeWordPictureCrop(false);
    const editor = wordPictureCrop(frame, picture, local);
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
    const revision = node.closest<HTMLElement>('[data-word-revision-visible="true"]')?.dataset.wordRevision;
    if (revision && revision !== wordReview.activeId) {
      wordReview.select(revision);
      scheduleRibbon();
    }
    const pictureElement = node.closest<HTMLElement>('[data-word-picture]');
    const graphicElement = node.closest<HTMLElement>('[data-word-graphic]');
    const anchor = (pictureElement ?? graphicElement)?.dataset.wordFloatingAnchor;
    const selected = anchor ? documentRoot.querySelector<HTMLElement>('[data-paragraph="' + CSS.escape(anchor) + '"]') : node.closest<HTMLElement>('[data-paragraph]');
    const paragraph = selected?.dataset.paragraph ?? '';
    const block = wordNodes.get(paragraph);
    const find = (key: string) => wordNodes.get(node.closest<HTMLElement>('[data-word-' + key + ']')?.getAttribute('data-word-' + key) ?? '');
    const table = find('table'); const row = find('row'); const cell = find('cell');
    const picture = wordPictures.get(pictureElement?.dataset.wordPicture ?? '');
    const graphic = wordGraphics.get(graphicElement?.dataset.wordGraphic ?? '');
    const chart = graphic?.drawingKind === 'chart' ? graphic : undefined;
    const diagram = graphic?.drawingKind === 'diagram' ? graphic : undefined;
    const textBox = graphic?.drawingKind === 'text-box' ? graphic : undefined;
    const floatPlane = pictureElement?.closest('[data-word-float-plane]');
    const floatingPeers = floatPlane
      ? [...floatPlane.querySelectorAll<HTMLElement>('[data-word-picture]')].map(frame => frame.dataset.wordPicture!)
      : undefined;
    if (!block && !table) return;
    const equation = wordEquationAddress(node);
    if (equation?.paragraphId !== selectedEquation?.paragraphId || equation?.ordinal !== selectedEquation?.ordinal) {
      selectedEquation = equation;
      scheduleRibbon();
    }
    let start = retained?.start ?? 0;
    let end = retained?.end ?? text(block?.text).length;
    let listRange: WordSelection['listRange'];
    let revisionRange: WordRevisionRange | undefined;
    if (selected && selection?.rangeCount) {
      const range = selection.getRangeAt(0);
      const containingParagraph = (node: Node) => (node instanceof Element ? node : node.parentElement)?.closest<HTMLElement>('[data-paragraph]');
      const first = containingParagraph(range.startContainer);
      const last = containingParagraph(range.endContainer);
      if (!range.collapsed && first?.dataset.paragraph && last?.dataset.paragraph
        && documentRoot.contains(first) && documentRoot.contains(last)
        && !first.closest('.word-page-story, .word-page-notes') && !last.closest('.word-page-story, .word-page-notes')) {
        revisionRange = {
          start: { paragraphId: first.dataset.paragraph, offset: wordSourceOffset(first, { node: range.startContainer, offset: range.startOffset }) },
          end: { paragraphId: last.dataset.paragraph, offset: wordSourceOffset(last, { node: range.endContainer, offset: range.endOffset }) },
        };
      }
      if (first?.dataset.paragraph === paragraph && last?.dataset.paragraph === paragraph) {
        start = Math.min(end, wordSourceOffset(first, { node: range.startContainer, offset: range.startOffset }));
        end = range.collapsed ? start : Math.min(end, wordSourceOffset(last, { node: range.endContainer, offset: range.endOffset }));
      } else if (!range.collapsed && first && last && first !== last && documentRoot.contains(first) && documentRoot.contains(last)) {
        cellRange ??= wordCellRange(wordCell(first), wordCell(last));
        if (!cellRange) listRange = selectedWordListRange(documentRoot, range, first, last);
        start = end = 0;
      }
    }
    if (cellRange) start = end = 0;
    const section = node.closest<HTMLElement>('[data-word-section]')?.dataset.wordSection
      || node.closest<HTMLElement>('.office-page[data-section]')?.dataset.section || wordSection;
    if (wordTarget.paragraph === block && wordTarget.picture === picture && wordTarget.chart === chart && wordTarget.diagram === diagram && wordTarget.textBox === textBox
      && wordTarget.table === table && wordTarget.cell === cell && wordTarget.start === start && wordTarget.end === end
      && wordTarget.revisionRange?.start.paragraphId === revisionRange?.start.paragraphId
      && wordTarget.revisionRange?.start.offset === revisionRange?.start.offset
      && wordTarget.revisionRange?.end.paragraphId === revisionRange?.end.paragraphId
      && wordTarget.revisionRange?.end.offset === revisionRange?.end.offset
      && wordTarget.listRange?.startParagraphId === listRange?.startParagraphId && wordTarget.listRange?.endParagraphId === listRange?.endParagraphId
      && wordTarget.cellRange?.startCellId === cellRange?.startCellId && wordTarget.cellRange?.endCellId === cellRange?.endCellId
      && wordSection === section && (!selected || selected.classList.contains('office-active-object'))) return;
    wordSection = section;
    Object.assign(wordTarget, { paragraph: block, picture, chart, diagram, textBox,
      textBoxes: textBox ? [...wordGraphics.values()].filter(item => item.drawingKind === 'text-box') : undefined,
      floatingPeers, table, row, cell, start, end, listRange, cellRange, revisionRange,
      tableMetrics: table ? wordTableMetrics(node.closest<HTMLTableElement>('[data-word-table]')) : undefined });
    documentRoot.querySelector('.office-active-object')?.classList.remove('office-active-object');
    paintWordCellRange(documentRoot, cellRange);
    documentRoot.querySelector('[data-word-picture][data-selected], [data-word-graphic][data-selected]')?.removeAttribute('data-selected');
    if (picture && pictureElement) pictureElement.dataset.selected = '';
    if (graphic && graphicElement) graphicElement.dataset.selected = '';
    selected?.classList.add('office-active-object');
    syncWordLanguage();
    refreshWordRulers?.();
    scheduleRibbon();
  }
  function wordInputTarget(target: EventTarget | null): HTMLElement | undefined {
    return target instanceof Element ? target.closest<HTMLElement>('p[data-inline-editable]') ?? undefined : undefined;
  }
  function editPageStory(story: WordPageStory['story'], page?: WordPageStory, focusPageNumber?: boolean): void {
    if (!wordEditable()) return;
    const region = documentRoot.querySelector<HTMLElement>('.office-page[data-document-page="' + wordPage + '"] [data-word-story="' + story + '"]');
    const onPage = region && wordPageStoryTarget(region);
    const target = page ?? (onPage && onPage.sectionId === wordSection
      ? onPage : { sectionId: wordSection ?? 'word:section:0', story, type: 'default' });
    openWordPageStory(host, target, () => obj(snapshot.word), local, command => applyCommand({ command }),
      error => app.act(() => { throw error }), focusPageNumber);
  }

  function wordBodyParagraphBefore(id: string, blocks = list(obj(snapshot.word).blocks)): Fields | undefined {
    const index = blocks.findIndex(block => block.id === id);
    if (index >= 0) return blocks[index - 1]?.type === 'paragraph' ? blocks[index - 1] : undefined;
    for (const block of blocks) if (block.type === 'table') {
      for (const row of list(block.rows)) for (const cell of list(row.cells)) {
        const candidate = wordBodyParagraphBefore(id, list(cell.blocks));
        if (candidate) return candidate;
      }
    }
  }
  function staticWordInputRange(paragraph: HTMLElement, fallback: number): { start: number; end: number } {
    const selection = window.getSelection();
    if (selection?.rangeCount) {
      const range = selection.getRangeAt(0);
      if (paragraph.contains(range.startContainer) && paragraph.contains(range.endContainer)) {
        return {
          start: wordSourceOffset(paragraph, { node: range.startContainer, offset: range.startOffset }),
          end: wordSourceOffset(paragraph, { node: range.endContainer, offset: range.endOffset }),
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
        { before, after: wordParagraphSelection(paragraphId,offset,offset) });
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
    const fallback = Math.min(original.length, wordCarets.get(paragraph) ?? (paragraph.dataset.wordFragmentStart ? wordFragmentStart(paragraph) : original.length));
    const range = retained ?? staticWordInputRange(paragraph, fallback);
    let before = wordParagraphSelection(id,range.start,range.end);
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
      before = wordParagraphSelection(id,start,end);
    }, input(event, editor) {
      if (!tracked) correctWordOnInput(app, editor, event, offset => wordProofingLocale(block, offset, defaultWordLocale()));
    }, select(start, end) {
      after = wordParagraphSelection(id,start,end);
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
        const nextId = 'word:para:' + crypto.getRandomValues(new Uint32Array(1))[0]!.toString(16).padStart(8, '0').toUpperCase();
        commands.push({ kind: 'word.splitAtSelection', paragraphId: id, startOffset: start, endOffset: end, newParagraphId: nextId });
        cancel();
        continueWordInput(commands, nextId, 0, typed ? before : wordParagraphSelection(id,start,end));
        return true;
      }
      if (event.key === 'Backspace' && start === 0 && end === 0) {
        const previous = wordBodyParagraphBefore(id);
        const previousId = text(previous?.id);
        if (!previousId || !isWordTextEditable(list(previous?.runs))) return false;
        commands.push({ kind: 'word.joinParagraphs', paragraphId: previousId, nextParagraphId: id });
        cancel();
        continueWordInput(commands, previousId, text(previous?.text).length, typed ? before : wordParagraphSelection(id,start,end));
        return true;
      }
      return false;
    } });
  }
  host.addEventListener('focusin', event => {
    if (!(event.target instanceof Element)) return;
    selectWord(event.target);
    if (wordEditable() && event.target.matches('[data-word-picture][data-selected]')) {
      syncRibbon();
      officeRibbon.activate('picture');
    }
  });
  let wordPointerCell: HTMLTableCellElement | undefined;
  function documentReferenceAt(target: Element): Extract<ConversationReference, { kind: 'document' }> | undefined {
    if (!document || document.mode !== 'edit') return;
    let anchor: OfficeAnchor;
    if (document.format === 'docx') {
      const selection = window.getSelection();
      const point = (node: Node | null, offset: number) => {
        const paragraph = (node instanceof Element ? node : node?.parentElement)?.closest<HTMLElement>('[data-paragraph]');
        return paragraph?.dataset.paragraph && documentRoot.contains(paragraph) && node
          ? { paragraphId: paragraph.dataset.paragraph, offset: wordSourceOffset(paragraph, { node, offset }) } : undefined;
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
      if (wordReview.mode !== 'markup') anchor.reviewMode = wordReview.mode;
    } else if (document.format === 'xlsx') {
      if (!sheetTarget) return;
      const formula = target instanceof HTMLInputElement && target.matches('.worksheet-formula > input:last-child');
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
        return nodes.find(node => point.offset >= wordFragmentStart(node) && (point.offset < wordFragmentEnd(node) || end && point.offset === wordFragmentEnd(node)))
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
        const a = wordTextPoint(start, anchor.start.offset), b = wordTextPoint(end, anchor.end.offset);
        window.getSelection()?.setBaseAndExtent(a.node, a.offset, b.node, b.offset);
      }
      if (wordEditable()) selectWord(node, window.getSelection());
    }
  }
  function wordBodyParagraph(node: Node | null): HTMLElement | undefined {
    const paragraph = (node instanceof Element ? node : node?.parentElement)?.closest<HTMLElement>('p[data-paragraph]');
    return paragraph && documentRoot.contains(paragraph) && !paragraph.closest('.word-page-story,.word-page-notes,[data-word-repeated-header]')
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

  function wordQuickSelection(event?: MouseEvent, context = false): WordQuickSelection | undefined {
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
      return { range: { ...wordParagraphSelection(id, start, end), backward: inline.selectionDirection === 'backward' },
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
    if (!source || !context && source.collapsed) return;
    const first = wordBodyParagraph(source.startContainer), last = wordBodyParagraph(source.endContainer);
    if (!first?.dataset.paragraph || !last?.dataset.paragraph) return;
    const firstId = first.dataset.paragraph, lastId = last.dataset.paragraph;
    const start = wordSourceOffset(first, { node: source.startContainer, offset: source.startOffset });
    const end = wordSourceOffset(last, { node: source.endContainer, offset: source.endOffset });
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
    return { range: { start: { paragraphId: firstId, offset: start }, end: { paragraphId: lastId, offset: end }, backward },
      parts, plain: plainWordSelection(documentRoot, live), html: wordClipboardMarkup(live),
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

  function showWordFormatBar(event?: MouseEvent): void {
    closeWordFormatBar?.();
    if (document?.format !== 'docx' || wordTarget.cellRange || pictureCrop || wordFormatBrush) return;
    const word = obj(snapshot.word);
    if (obj(obj(word.settings).documentProtection).enforcement === true) return;
    const selected = wordQuickSelection(event);
    if (!selected?.plain.trim() || !selected.anchor()) return;
    const toolbar = wordSelectionFormatBar(wordQuickTools(selected, true), selected.parts, word);
    if (toolbar) closeWordFormatBar = app.popups.toolbar(selected.anchor, toolbar, () => { closeWordFormatBar = undefined });
  }

  function wordContextActions(event: MouseEvent, target: Element): MenuAction[] {
    if (!wordEditable()) return [];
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
    const clipboard = paragraph && retained && canChange && word.trackChanges !== true && isWordTextEditable(list(paragraph.runs))
      ? { paragraphId: text(paragraph.id), startOffset: retained.start, endOffset: retained.end } : undefined;
    const actions: MenuAction[] = [];
    if (selection && clipboard && selection.plain) actions.push({ label: local(['剪切', 'Cut']), icon: 'scissors',
      run: () => app.act(async () => { if (await prepareWordQuickAction(selection)) await cutWord(clipboard, selection, range) }) });
    if (selection?.plain) actions.push({ label: app.tr('copy'), icon: 'copy',
      run: () => app.act(() => copyWordText(selection.plain, selection.html)) });
    if (selection && clipboard) actions.push({ label: local(['粘贴', 'Paste']), icon: 'clipboard-paste',
      run: () => app.act(async () => { if (await prepareWordQuickAction(selection)) await pasteWord('source', undefined, clipboard, range) }) });
    if (selection && range) {
      const selectedTools = wordQuickTools(selection);
      const formats = canChange ? wordTextFormatMenu(selectedTools, activeParts) : [];
      if (formats.length) actions.push({ label: local(['文字格式', 'Text formatting']), icon: 'type', separated: actions.length > 0,
        children: formats, run: () => {} });
      if (canChange || protection.edit === 'comments') actions.push({ label: local(['新建批注', 'New comment']), icon: 'message-square-plus',
        run: () => app.form(cursor(event), [{ id: 'text', label: local(['批注', 'Comment']), type: 'textarea' }], values =>
          selectedTools.dispatch({ kind: 'word.addComment', startParagraphId: range.start.paragraphId, startOffset: range.start.offset,
            endParagraphId: range.end.paragraphId, endOffset: range.end.offset, author: 'mokrew', text: values.text })) });
    }
    if (canChange && picture?.dataset.wordPicture && word.trackChanges !== true) {
      const drawingId = picture.dataset.wordPicture;
      actions.push({ label: local(['裁剪图片', 'Crop picture']), icon: 'crop', run: () => startWordPictureCrop(drawingId) });
    }
    if (canChange && wordTarget.table && target.closest('[data-word-cell]')) {
      const tableActions = wordTableContextActions(tools, wordTarget);
      if (tableActions.length) actions.push({ label: local(['表格工具', 'Table tools']), icon: 'table-2', separated: actions.length > 0,
        children: tableActions, run: () => {} });
    }
    return actions;
  }

  function currentSlideSurface(): HTMLElement | null {
    return documentRoot.querySelector<HTMLElement>('.slide-surface[data-document-page="' + (slide + 1) + '"]:not([hidden])');
  }

  function showSlideQuickTools(surface: Element, editor?: HTMLTextAreaElement): void {
    closeSlideTools?.();
    if (surface !== currentSlideSurface() || !request || drawingTool || slideBrush || slideMasterSelection
      || surface.querySelector('[data-slide-cropping]')) return;
    const toolbar = slideContext?.toolbar();
    const nodes = [...surface.querySelectorAll<HTMLElement>('.office-active-object[data-slide-shape]')];
    if (!toolbar || !nodes.length) return;
    const lifetime = new AbortController();
    const picked = nodes.map(node => node.dataset.slideShape);
    const anchor = () => {
      if (surface !== currentSlideSurface() || picked.length !== shapeIds.length
        || shapeIds.some(id => !picked.includes(id)) || editor && !editor.isConnected || nodes.some(node => !node.isConnected)) return;
      const boxes = (editor ? [editor] : nodes).map(node => node.getBoundingClientRect());
      const viewport = documentRoot.getBoundingClientRect();
      const left = Math.max(viewport.left, Math.min(...boxes.map(box => box.left)));
      const right = Math.min(viewport.right, Math.max(...boxes.map(box => box.right)));
      const top = Math.max(viewport.top, Math.min(...boxes.map(box => box.top)));
      const bottom = Math.min(viewport.bottom, Math.max(...boxes.map(box => box.bottom)));
      if (left >= right || top >= bottom) return;
      const gap = editor ? 0 : Math.min(29, Math.max(0, top - viewport.top));
      return { x: left, y: top - gap, width: right - left, height: bottom - top + gap };
    };
    const dismiss = app.popups.toolbar(anchor, toolbar, () => { lifetime.abort(); closeSlideTools = undefined }, editor);
    closeSlideTools = dismiss;
    request.signal.addEventListener('abort', dismiss, { once: true, signal: lifetime.signal });
  }

  function slideTextContext(node: HTMLElement, range: SlideTextRange, editor?: HTMLTextAreaElement): MenuAction[] {
    const selected = () => slideTargets(list(currentSlide().elements)).find(({ shape }) => shape.id === range.shapeId)?.shape;
    const value = editor?.value ?? text(selected()?.text);
    const replace = async (insert: string) => {
      await pendingMutation;
      if (document?.mode !== 'edit' || currentSlide().id !== range.slideId) return;
      const shape = selected();
      if (!shape || text(shape.text) !== value) return;
      const paragraphs = list(obj(shape.textBody).paragraphs ?? shape.paragraphs);
      const input = value.slice(0, range.start) + insert + value.slice(range.end);
      await applyCommand({ command: {
        kind: 'presentation.setShapeText', slideId: range.slideId, shapeId: range.shapeId,
        paragraphs: input.split('\n').map((line, index) => ({
          ...paragraphs[index], runs: replaceRunText(list(paragraphs[index]?.runs), line),
        })),
      } });
    };
    const hasText = range.end > range.start;
    const clipboard: MenuAction[] = [
      { label: local(['复制', 'Copy']), icon: 'copy', disabled: !hasText,
        run: () => app.act(() => navigator.clipboard.writeText(value.slice(range.start, range.end))) },
    ];
    if (editor && !editor.readOnly && node.contains(editor)) {
      clipboard.unshift({ label: local(['剪切', 'Cut']), icon: 'scissors', disabled: !hasText, run: () => app.act(async () => {
        await navigator.clipboard.writeText(value.slice(range.start, range.end));
        await replace('');
      }) });
      clipboard.push({ label: local(['粘贴', 'Paste']), icon: 'clipboard-paste', run: () => app.act(async () => {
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
    const node = target.closest<HTMLElement>('[data-slide-shape]');
    if (target.closest('.office-slide-crop-stage')) return false;
    const shapeId = node?.dataset.slideShape;
    const editor = target instanceof HTMLTextAreaElement && target.matches('.document-inline-input') ? target : undefined;
    const item = currentSlide();
    const slideId = text(item.id);
    const range = node && shapeId ? editor && !target.closest('[data-slide-cell]')
      ? { slideId, shapeId, start: editor.selectionStart, end: editor.selectionEnd } : slideCanvasTextSelection(node, slideId) : undefined;
    const cell = target.closest<HTMLElement>('[data-slide-cell]')?.dataset.slideCell;
    if (!shapeId) setSlideSelection([], surface);
    else if (!shapeIds.includes(shapeId) || cell && cell !== slideCell || range && shapeIds.length !== 1) {
      setSlideSelection([shapeId], surface, cell);
    }
    if (range) { slideTextRange = range; syncRibbon() }
    else if (slideTextRange && !editor) { slideTextRange = undefined; syncRibbon() }
    const anchor = event.clientX || event.clientY ? cursor(event) : target.getBoundingClientRect();
    const menu = slideContext?.menu(anchor, Boolean(range)) ?? [];
    if (range && node) menu.unshift(...slideTextContext(node, range, editor));
    const reference = documentReferenceAt(target);
    if (reference) menu.push({ label: app.tr('addToConversation'), icon: 'link', separated: !!menu.length,
      run: () => app.act(() => addDocumentReference(reference)) });
    if (!menu.length) return false;
    event.preventDefault();
    app.popups.menu(anchor, menu, { toolbar: range ? slideContext?.toolbar() : undefined });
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
          ()=>downloadOfficeAsset(new Blob([selected.selected],{type:'text/plain;charset=utf-8'}),filename),signal);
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
    showPdfFieldEditor(app,selection,list(snapshot.formFields),obj(snapshot.pdfAccess).form!==false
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
        const editable=pdfEditableAnnotation(widget) && obj(snapshot.pdfAccess).form!==false && field.terminal===true;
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
    if (!actions.length && !reference && !choices.length) return;
    event.preventDefault();
    app.popups.menu(cursor(event), [
      ...actions,
      ...(reference ? [{ label: app.tr('addToConversation'), icon: 'link', separated: actions.length > 0,
        run: () => app.act(() => addDocumentReference(reference)) }] : []),
      ...choices.map(choice => ({ label: text(choice.name),
        run: () => app.act(() => tools.dispatch({ kind: 'word.selectAutoTextFieldEntry', fieldId, entryId: choice.id })), })),
    ]);
  });
  documentRoot.addEventListener('pointerdown', event => {
    if (document?.format !== 'docx' || document.mode !== 'edit' || event.button !== 0 || !(event.target instanceof Element)) return;
    const target = wordCell(event.target);
    if (pictureCrop && !pictureCrop.frame.contains(event.target)) closeWordPictureCrop();
    const table = target?.closest('[data-word-table]');
    const previous = wordTarget.cell?.id;
    const shiftAnchor = event.shiftKey && previous
      ? [...(table?.querySelectorAll<HTMLTableCellElement>('[data-word-cell]') ?? [])].find(cell => cell.dataset.wordCell === previous)
      : undefined;
    wordPointerCell = shiftAnchor || target;
  });
  documentRoot.addEventListener('pointerup', event => {
    const paragraph = wordInputTarget(event.target);
    if (paragraph) {
      const range = window.document.caretRangeFromPoint(event.clientX, event.clientY);
      if (range && paragraph.contains(range.startContainer)) wordCarets.set(paragraph,
        wordSourceOffset(paragraph, { node: range.startContainer, offset: range.startOffset }));
    }
    if (event.target instanceof Element) {
      documentRoot.querySelector('[data-word-revision-located]')?.removeAttribute('data-word-revision-located');
      const cells = wordCellRange(wordPointerCell, wordCell(event.target));
      wordPointerCell = undefined;
      selectWord(event.target, window.getSelection(), undefined, cells);
      if (wordFormatBrush && paragraph && wordEditable() && wordTarget.paragraph?.id === paragraph.dataset.paragraph
        && (wordTarget.end ?? 0) > (wordTarget.start ?? 0)) {
        const format = wordFormatBrush;
        setWordFormatBrush();
        command({ command: { kind: 'word.setRunFormat', paragraphId: paragraph.dataset.paragraph,
          startOffset: wordTarget.start, endOffset: wordTarget.end, format } });
        return;
      }
      if (wordEquationAddress(event.target)) {
        syncRibbon();
        officeRibbon.activate('equation');
      }
      const target = event.target.closest<HTMLElement>('[data-word-picture]');
      if (target?.dataset.selected !== undefined && wordTarget.picture) {
        syncRibbon();
        officeRibbon.activate('picture');
      }
      if (event.button === 0) showWordFormatBar(event);
    }
  });
  documentRoot.addEventListener('keyup', event => {
    if ((['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home', 'End', 'PageUp', 'PageDown'].includes(event.key)
        || (event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 'a') && event.target instanceof Element) {
      selectWord(event.target, window.getSelection());
      if (event.shiftKey || (event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a') showWordFormatBar();
      else closeWordFormatBar?.();
    }
  });
  documentRoot.addEventListener('input', () => closeWordFormatBar?.());
  function editWordEquationSlot(target: EventTarget | null, placeholderOnly = false): boolean {
    if (!(target instanceof Element) || !wordEditable() || obj(snapshot.word).trackChanges === true) return false;
    const slot = target.closest('[data-word-math-slot]');
    if (!slot || placeholderOnly && !slot.hasAttribute('data-word-math-placeholder')) return false;
    const address = slot.getAttribute('data-word-math-slot') ?? '';
    if (!/^\d+(?:\.\d+)*$/u.test(address)) return false;
    const math = slot.closest('[data-word-math-ordinal]');
    const paragraphId = math?.closest<HTMLElement>('[data-paragraph]')?.dataset.paragraph;
    if (!paragraphId) return false;
    const ordinal = Number(math?.getAttribute('data-word-math-ordinal'));
    const run = list(wordNodes.get(paragraphId)?.runs).find(run => obj(run.math).ordinal === ordinal);
    const source = run && wordMathNode(obj(run.math), address);
    const expected = source && wordMathSlot(source);
    if (expected === undefined) return false;
    app.form(slot.getBoundingClientRect(), [{ id: 'text', label: local(['公式项内容', 'Equation term']), value: expected }], ({ text: value }) =>
      applyCommand({ command: { kind: 'word.editMathSlot', paragraphId, ordinal, path: address.split('.').map(Number), expected, text: value ?? '' } }));
    return true;
  }
  documentRoot.addEventListener('click', event => {
    if (editWordEquationSlot(event.target, true)) event.preventDefault();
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
    if (editWordEquationSlot(event.target)) { event.preventDefault(); return }
    if (editWordTextBox(event.target)) { event.preventDefault(); return }
    const region = event.target instanceof Element ? event.target.closest<HTMLElement>('[data-word-story]') : null;
    const target = region && wordPageStoryTarget(region);
    if (target) {
      event.preventDefault();
      editPageStory(target.story, target);
      return;
    }
    const paragraph = wordInputTarget(event.target);
    if (paragraph && !(event.target instanceof HTMLTextAreaElement)) editWordParagraph(paragraph);
  });
  documentRoot.addEventListener('keydown', event => {
    if (pictureCrop && (event.key === 'Escape' || event.key === 'Enter' && event.target instanceof Node && pictureCrop.frame.contains(event.target))) {
      event.preventDefault();
      event.stopPropagation();
      if (event.key === 'Escape') closeWordPictureCrop();
      else applyWordPictureCrop();
      return;
    }
    if (event.key === 'F2' && editWordTextBox(event.target)) {
      event.preventDefault();
      return;
    }
    if (event.key === 'Escape' && wordFormatBrush) {
      setWordFormatBrush();
      event.preventDefault();
      return;
    }
    if (event.key === 'Tab' && wordEditable() && event.target instanceof Element
      && !event.target.closest('input,textarea,select,[contenteditable]')) {
      const current = wordCell(event.target);
      const tableId = current?.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable;
      if (current && tableId) {
        const cells = new Map<string, HTMLTableCellElement>();
        for (const cell of documentRoot.querySelectorAll<HTMLTableCellElement>('[data-word-cell]')) {
          if (cell.closest('[data-word-repeated-header]') || cell.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable !== tableId) continue;
          const id = cell.dataset.wordCell!;
          if (!cells.has(id)) cells.set(id, cell);
        }
        const positions = [...cells.values()];
        const index = positions.findIndex(cell => cell.dataset.wordCell === current.dataset.wordCell);
        const next = index >= 0 ? positions[index + (event.shiftKey ? -1 : 1)] : undefined;
        if (next) {
          event.preventDefault();
          const page = Number(next.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
          if (page && page !== wordPage) openPage?.(page);
          const target = next.querySelector<HTMLElement>('[data-inline-editable]') ?? next;
          if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
          target.focus({ preventScroll: true });
          target.scrollIntoView({ block: 'nearest' });
        }
        if (event.defaultPrevented) return;
      }
    }
    if (event.key === 'Enter' && !event.isComposing && event.target instanceof HTMLElement && event.target.matches('.word-equation-linear')) {
      event.preventDefault();
      const address = wordEquationAddress(event.target);
      app.act(() => switchWordEquationView(false, address));
      return;
    }
    if (event.key === 'Enter' && !event.isComposing && event.target instanceof HTMLElement && event.target.hasAttribute('data-word-equation-ordinal')) {
      event.preventDefault();
      selectWord(event.target);
      syncRibbon();
      officeRibbon.activate('equation');
      return;
    }
    if (event.key === 'Enter' && !event.isComposing && editWordEquationSlot(event.target)) { event.preventDefault(); return }
    const target = event.key === 'Enter' && event.target instanceof HTMLElement && wordPageStoryTarget(event.target);
    if (target) {
      event.preventDefault();
      editPageStory(target.story, target);
      return;
    }
    const paragraph = wordInputTarget(event.target);
    if (!paragraph || event.target !== paragraph || event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return;
    const starting = Array.from(event.key).length === 1;
    if (event.key !== 'F2' && !starting) return;
    event.preventDefault();
    editWordParagraph(paragraph, starting ? event.key : undefined);
  });
  function editWordTextBox(target: EventTarget | null): boolean {
    if (!(target instanceof Element) || target.closest('textarea') || !wordEditable() || obj(snapshot.word).trackChanges === true) return false;
    const frame = target.closest<HTMLElement>('[data-word-text-box]');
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
  function auditFormula(direction: SheetAuditAction, anchor: HTMLElement): void {
    if (direction === 'clear') {
      sheetTraces = [];
      sheetView?.trace(sheetTraces);
      scheduleRibbon();
      return;
    }
    const selected = sheetTarget;
    if (!selected) return;
    app.act(async () => {
      await pendingMutation;
      const { content } = await get({ view: 'formulaAudit', sheet: selected.sheet, cell: selected.cell, direction }, request?.signal);
      if (!anchor.isConnected || document?.mode !== 'edit') return;
      const targets = list(content.targets);
      if (direction !== 'errors') {
        sheetTraces = sheetTraces.filter(area => area.kind !== direction);
        for (const target of targets) sheetTraces.push({ kind: direction, sheetId: text(target.sheetId), top: number(target.top),
          bottom: number(target.bottom), left: number(target.left), right: number(target.right) });
        sheetView?.trace(sheetTraces);
      }
      const caption = direction === 'precedents' ? local(['引用位置', 'Precedents']) : direction === 'dependents'
        ? local(['从属公式', 'Dependents']) : local(['公式错误', 'Formula errors']);
      const openResults = (offset = 0) => {
        const pageSize = 30;
        const items = targets.slice(offset, offset + pageSize).map(target => {
          const start = text(target.start);
          const end = text(target.end);
          const address = start === end ? start : start + ':' + end;
          return { label: text(target.name) + '!' + address + (target.error ? ' · ' + text(target.error) : ''),
            icon: target.sheetId === selected.sheet ? 'corner-down-right' : 'external-link', disabled: target.visible === false,
            run: () => { sheetView?.locate(text(target.sheetId), start, end) } };
        });
        if (offset > 0) items.unshift({ label: app.tr('previousPage'), icon: 'chevron-left', disabled: false, run: () => openResults(offset - pageSize) });
        if (offset + pageSize < targets.length) items.push({ label: app.tr('nextPage'), icon: 'chevron-right', disabled: false, run: () => openResults(offset + pageSize) });
        const offline = obj(content.offlineFormula);
        if (offline.state === 'cached' || offline.state === 'pending') {
          const sources = Array.isArray(offline.sources) ? offline.sources.map(String).join(', ') : '';
          const message = offline.state === 'cached'
            ? local(['外部依赖未载入 · 使用已保存值','External dependency unavailable · Saved value'])
            : local(['外部依赖未载入 · 暂无缓存','External dependency unavailable · No cached value']);
          items.unshift({label:message+' · '+sources,icon:'circle-alert',disabled:true,run:()=>{}});
        }
        if (!items.length) items.push({ label: app.tr('noMatch'), icon: 'minus', disabled: true, run: () => {} });
        app.popups.menu(anchor, items, { caption });
      };
      openResults();
      if (direction !== 'errors') {
        const clear = ribbon.querySelector<HTMLButtonElement>('[data-office-command="' + CSS.escape(local(['清除公式追踪', 'Clear tracing'])) + '"]');
        if (clear) clear.disabled = sheetTraces.length === 0;
      }
    });
  }
  function requiresDataValidation(command: Fields): boolean {
    if (command.kind === 'document.batch') return list(command.commands).some(requiresDataValidation);
    if (!['sheet.setCell', 'sheet.setRange', 'sheet.setTypedCell', 'sheet.appendRecord', 'sheet.categorizedSubtotal', 'sheet.consolidateRanges', 'sheet.createPivotTable'].includes(text(command.kind))) return false;
    return list(sheets().find(sheet => sheet.id === (command.sheet ?? command.sheetId))?.dataValidations).some(rule => rule.showErrorMessage === true);
  }
  async function applySheetSelectionPlan(fields: Fields): Promise<void> {
    const revision = document?.revision;
    if (revision === undefined || document?.format !== 'xlsx') return;
    const plan = await get(fields,request?.signal);
    if (plan.document.revision !== revision || document?.revision !== revision) throw new Error(local([
      '工作簿已修改，请重新选择后重试','The workbook changed. Select the cells and try again.',
    ]));
    const commands = list(plan.content.commands);
    if (commands.length) await applyCommand({command:{kind:'document.batch',commands}});
  }
  function sheetProtection(sheetId: string): Fields {
    return obj(sheets().find(worksheet => worksheet.id === sheetId)?.protection);
  }
  function setSheetPainter(source?: { sheetId: string; cell: string }): void {
    sheetPainter = source;
    sheetView?.setPainter(Boolean(source));
    scheduleRibbon();
  }
  async function applySheetPainter(selection: SheetSelection): Promise<void> {
    const source = sheetPainter;
    if (!source || !sheetSelectionStyle(selection,sheetProtection(selection.sheet),{})) return;
    setSheetPainter();
    const commands = (selection.ranges ?? [selection.range]).map(range => ({
      kind:'sheet.setRangeStyle', sheetId:selection.sheet, range, source,
    }));
    await tools.dispatch(commands.length === 1 ? commands[0]! : { kind:'document.batch',commands });
  }
  function transferSheetRange(edit: SheetRangeTransfer): Promise<void> {
    const { sheet, source, destination, end, copy } = edit;
    return applyCommand({ command:{
      kind:copy ? 'sheet.copyRange' : 'sheet.moveRange', sourceSheetId:sheet,destinationSheetId:sheet,
      range:source,destinationCell:sheetColumn(destination.column)+destination.row,
    } },undefined,undefined,{ sheet,active:destination,origin:destination,extent:end,additional:[],pane:sheetView?.selectionAnchor()?.pane });
  }
  function transformSheetSelection(edit: SheetSelectionEdit): Promise<void> {
    const selection = sheetTarget;
    if (!selection) return Promise.resolve();
    return applySheetSelectionPlan({view:'selection-edit',sheet:selection.sheet,ranges:selection.ranges ?? [selection.range],...edit});
  }
  function showSheetSmartFill(selection = sheetTarget): void {
    if (!selection || document?.format !== 'xlsx' || document.mode !== 'edit') return;
    if ((selection.ranges?.length ?? 1) > 1) {
      app.alert(local(['请选择连续的单列区域','Select a contiguous range in one column']));
      return;
    }
    smartFillDialog?.close();
    smartFillDialog = openSheetSmartFill(app,host,{
      range:selection.range,
      async load(signal) {
        commitInput();
        await pendingMutation;
        if (document?.format !== 'xlsx' || document.mode !== 'edit') throw new Error(local(['工作表已关闭','The worksheet closed']));
        const revision = document.revision;
        const {content} = await get({view:'selection-smart-fill',sheet:selection.sheet,range:selection.range},signal);
        if (document?.revision !== revision) throw new Error(local(['工作簿已更改，请重新预览','The workbook changed. Open the preview again.']));
        const proposals = list(content.proposals).map(item=>({cell:text(item.cell),value:text(item.value)}));
        return {revision,status:text(content.status),examples:number(content.examples),proposals};
      },
      async apply(revision,proposals) {
        if (document?.revision !== revision || document.mode !== 'edit') throw new Error(local(['工作簿已更改，请重新预览','The workbook changed. Open the preview again.']));
        const commands = proposals.map(item=>({kind:'sheet.setCell',sheet:selection.sheet,cell:item.cell,value:item.value}));
        await applyCommand({command:commands.length===1 ? commands[0] : {kind:'document.batch',commands}});
        return document?.revision !== revision;
      },
      locate: cell=>{ sheetView?.locate(selection.sheet,cell) },
    });
  }
  async function gestureSheetFill(edit: SheetGestureFill): Promise<void> {
    const revision = document?.revision;
    if (revision === undefined || document?.format !== 'xlsx') return;
    const plan = await get({ view:'selection-fill',...edit,visibleOnly:true },request?.signal);
    if (plan.document.revision !== revision || document?.revision !== revision) throw new Error(local([
      '工作簿已修改，请重新选择后重试','The workbook changed. Select the cells and try again.',
    ]));
    const commands = list(plan.content.commands);
    const range = sheetRange(text(plan.content.range));
    if (!commands.length || !range) return;
    await applyCommand({command:{kind:'document.batch',commands}},undefined,undefined,{
      sheet:edit.sheet,active:sheetAddress(edit.source.split(':')[0]!) ?? range.start,origin:range.start,extent:range.end,additional:[],
      pane:sheetView?.selectionAnchor()?.pane,
    });
    if (document?.revision !== revision) sheetView?.offerFillChoice({
      sheet:edit.sheet,source:edit.source,range:text(plan.content.range),mode:edit.mode,
    });
  }
  function fillSheetSelection(edit: SheetFillEdit): Promise<void> {
    const selection = sheetTarget;
    if (!selection || (selection.ranges?.length ?? 1)>1) return Promise.resolve();
    const first = sheetRange(selection.range)?.start;
    return applySheetSelectionPlan({view:'selection-fill',sheet:selection.sheet,range:selection.range,
      ...(edit.mode === 'repeat' && first ? {source:sheetColumn(first.column)+first.row} : {}),...edit});
  }
  async function setCell(sheetId: string, cell: string, value: string, dateOrder?: SheetDateOrder): Promise<void> {
    const dateSystem = obj(snapshot.workbook).dateSystem === '1904' ? '1904' : '1900';
    const date = dateOrder && parseSheetDateEntry(value,dateOrder,dateSystem);
    if (date) return applyCommand({command: {kind:'document.batch',commands:[
      {kind:'sheet.setCell',sheet:sheetId,cell,value:date.value},
      {kind:'sheet.setRangeStyle',sheetId,range:cell,style:{numberFormat:date.format}},
    ]}});
    const formula = value.startsWith('=') && value.length > 1 ? value.slice(1) : undefined;
    const explicitText = value.startsWith("'");
    if (!formula&&!explicitText&&value.length<=128&&/\p{Nd}/u.test(value)
        &&/\p{Sc}|(?<!\p{L})[A-Za-z]{3}(?!\p{L})/u.test(value)) {
      const id=document?.id;
      const currency=await get({view:'number-format',action:'currency-entry',sheet:sheetId,cell,input:value,locale:app.language},request?.signal);
      if (id!==document?.id) return;
      if (typeof currency.content.value==='number') return applyCommand({command:{kind:'sheet.setCell',sheet:sheetId,cell,value:currency.content.value}});
    }
    const input = explicitText ? value.slice(1) : formula || value === '' ? null
      : /^(?:true|false)$/i.test(value) ? /^true$/i.test(value)
        : /^-?(?:\d+\.?\d*|\.\d+)$/.test(value) && Number.isFinite(Number(value)) ? Number(value) : value;
    return applyCommand({ command: { kind: 'sheet.setCell', sheet: sheetId, cell, value: input,
      ...(formula ? { formula: { kind: 'normal', text: formula } } : {}) } });
  }

  function slideDimensions(base: Fields, item: Fields) {
    const size = obj(base.slideSize);
    return { width: number(item.width ?? base.width ?? size.width) || 960,
      height: number(item.height ?? base.height ?? size.height) || 540 };
  }
  function slideCanvas(base: Fields, item: Fields, deferBackground = false): HTMLDivElement {
    const surface = element('div', 'slide-surface');
    if (typeof item.id === 'string') surface.dataset.slideId = item.id;
    if (item.hidden) { surface.dataset.hiddenSlide = ''; surface.setAttribute('aria-label', app.tr('slideHidden')) }
    const { width, height } = slideDimensions(base, item);
    surface.style.aspectRatio = String(width / height);
    if (!deferBackground) slideBackground(surface, item, { width, height }, pictureUrl);
    return surface;
  }
  function slideBackground(surface: HTMLElement, item: Fields, size: { width: number; height: number }, resource: (key: string) => Promise<string>, signal?: AbortSignal): void {
    const fill = obj(obj(item.background).fill);
    if (fill.kind) paintSlideBackground(surface, fill, size, resource, signal);
    else surface.style.background = color(item.background);
  }
  async function renderSlidePage(base: Fields, item: Fields, thumbnail: boolean | 'companion', paper: HTMLElement,
    signal: AbortSignal, revision: number, astRevision?: number, navigate?: (index: number) => void): Promise<void> {
    delete paper.dataset.documentRevision;
    delete paper.dataset.astRevision;
    if (astRevision !== undefined) paper.dataset.projectedAstRevision = String(astRevision);
    const work = slideAssetScope(signal, revision, astRevision);
    slideSurface(base, item, thumbnail, undefined, paper, navigate, work);
    await work.ready();
    paper.dataset.documentRevision = String(revision);
    if (astRevision !== undefined) paper.dataset.astRevision = String(astRevision);
  }
  function nextSlideSelection(key: string, additive: boolean): string[] {
    if (!additive) return [key];
    return shapeIds.includes(key) ? shapeIds.filter(id => id !== key) : [...shapeIds, key];
  }
  function setSlidePathTarget(shapeId?: string): void {
    for (const shape of documentRoot.querySelectorAll('[data-slide-point-edit]')) shape.removeAttribute('data-slide-point-edit');
    if (!shapeId) { slidePathTarget = undefined; return }
    const active = currentSlide();
    if (!shapeIds.includes(shapeId)) return;
    const visible = documentRoot.querySelector<HTMLElement>(
      '[data-document-page="' + (slide + 1) + '"] [data-slide-shape="' + CSS.escape(shapeId) + '"]');
    slidePathTarget = { slideId: active.id, shapeId };
    if (visible) slidePathEditors.get(visible)?.();
  }
  function startSelectedSlideCrop(): void {
    if (document?.format !== 'pptx' || document.mode !== 'edit' || slideMasterSelection || shapeIds.length !== 1 || !request) return;
    const item = currentSlide();
    const shape = slideTargets(list(item.elements)).find(({ shape }) => shape.id === shapeIds[0])?.shape;
    const surface = documentRoot.querySelector<HTMLElement>('.slide-surface[data-document-page="' + (slide + 1) + '"]:not([hidden])');
    const node = shape && surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(text(shape.id)) + '"]');
    if (shape?.type !== 'image' || !node || !surface) return;
    closeSlideCrop?.();
    closeSlideCrop = startSlidePictureCrop(app, node, surface, item, shape, request.signal,
      mutation => command({ command: mutation }));
  }
  function setSlideSelection(ids: string[], surface: Element | null, cell?: string): void {
    closeSlideTools?.();
    if (shapeIds.length !== ids.length || ids.some((id, index) => shapeIds[index] !== id)) closeSlideCrop?.();
    if (slidePathTarget && !ids.includes(slidePathTarget.shapeId)) setSlidePathTarget();
    slideCell = cell;
    shapeIds = ids;
    if (ids.length) localStorage.setItem(slideSelectionKey, JSON.stringify({ slideId: currentSlide().id, ids, cell }));
    else localStorage.removeItem(slideSelectionKey);
    slideTextRange = undefined;
    updateSlideRulers?.();
    for (const candidate of surface?.querySelectorAll<HTMLElement>('[data-slide-shape]') ?? []) {
      candidate.classList.toggle('office-active-object', shapeIds.includes(candidate.dataset.slideShape ?? ''));
    }
    for (const candidate of surface?.querySelectorAll<HTMLElement>('[data-slide-cell]') ?? []) {
      if (candidate.dataset.slideCell === slideCell) candidate.setAttribute('aria-selected', 'true');
      else candidate.removeAttribute('aria-selected');
    }
    syncRibbon();
  }
  function selectSlideShape(node: HTMLElement, cell: string | undefined, toggle = false): void {
    setSlideSelection(nextSlideSelection(node.dataset.slideShape!, toggle), node.closest('.slide-surface'), cell);
  }
  function focusSlideTableCell(table: Fields, surface: Element | null, row: number, column: number): void {
    const rows = list(table.rows);
    const atRow = Math.min(row, rows.length - 1);
    const atColumn = Math.min(column, list(table.columns).length - 1);
    const cell = rows.flatMap(item => list(item.cells)).find(item => !item.horizontalMerge && !item.verticalMerge
      && number(item.row) <= atRow && atRow < number(item.row) + Math.max(1, number(item.rowSpan))
      && number(item.column) <= atColumn && atColumn < number(item.column) + Math.max(1, number(item.columnSpan)));
    const id = text(cell?.id);
    setSlideSelection([text(table.id)], surface, id || undefined);
    if (id) surface?.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(id) + '"]')?.focus({ preventScroll: true });
  }
  function slideSurface(base: Fields, item: Fields, thumbnail: boolean | 'print' | 'companion' = false,
    actionInShow?: (action: Fields, node: HTMLElement, hover: boolean) => void, surface: HTMLElement = slideCanvas(base, item),
    companionNavigate?: (index: number) => void, work?: ReturnType<typeof slideAssetScope>, mediaLifetime?: AbortSignal): HTMLElement {
    const presenting = !!actionInShow;
    const staticPreview = Boolean(thumbnail) && thumbnail !== 'companion' && !presenting;
    const documentSurface = !thumbnail && !presenting;
    const { width, height } = slideDimensions(base, item);
    const resourceUrl = work?.url ?? pictureUrl;
    if (work) slideBackground(surface, item, { width, height }, resourceUrl, work.signal);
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
    const alternative = (shape: Fields): string => text(shape.description) || text(shape.title);
    const groupLabel = (shape: Fields): string => alternative(shape) || list(shape.children)
      .filter(child => child.hidden !== true && child.decorative !== true)
      .map(child => child.type === 'group' ? groupLabel(child) : alternative(child) || text(child.text))
      .filter(Boolean).join(' ').trim() || text(shape.name);
    const slideRun = (run: Fields, editable: boolean, accessible: boolean, address?: { shapeId: string; paragraph: number }, mathPointSize?: (points: number) => string): HTMLElement => {
      if (run.math) {
        const data = obj(run.math);
        const canEdit = editable && address && typeof item.id === 'string';
        const math = renderWordMath(data, canEdit ? local(['编辑公式项', 'Edit equation term']) : undefined,
          local(['填写空白公式项', 'Fill blank equation term']), mathPointSize);
        if (math) {
          const span = element('span', 'slide-equation');
          math.style.fontFamily = '"Cambria Math", "STIX Two Math", "Latin Modern Math", "STIX Math", math';
          math.setAttribute('data-slide-math', text(data.id));
          span.append(math);
          if (canEdit) {
            const edit = (event: Event, placeholderOnly = false) => {
              if (!(event.target instanceof Element)) return;
              const slot = event.target.closest('[data-word-math-slot]');
              if (!slot || placeholderOnly && !slot.hasAttribute('data-word-math-placeholder')) return;
              const cursor = slot.getAttribute('data-word-math-slot') ?? '';
              const source = wordMathNode(data, cursor);
              const expected = source && (wordMathSlot(source) ?? (typeof source.linear === 'string' ? source.linear : undefined));
              if (expected === undefined) return;
              event.preventDefault();
              event.stopPropagation();
              app.form(slot.getBoundingClientRect(), [{ id: 'text', label: local(['公式项内容', 'Equation term']), value: expected }],
                ({ text: value }) => command({ command: { kind: 'presentation.setMathSlot', slideId: item.id, shapeId: address.shapeId,
                  paragraph: address.paragraph, equation: data.ordinal, address: cursor, expected, text: value ?? '' } }));
            };
            span.addEventListener('click', event => edit(event, true));
            span.addEventListener('dblclick', event => edit(event));
            span.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === 'F2') edit(event) });
          }
          return span;
        }
      }
      const hyperlink = obj(run.hyperlink);
      const target = text(hyperlink.target);
      const external = hyperlink.kind === 'external' ? officeLinkTarget(target) : undefined;
      const slide = hyperlink.kind === 'internal' && target ? slides.findIndex(page => page.partPath === target) : -1;
      if (staticPreview || !external && slide < 0) return element('span', '', text(run.text));
      const link = element('a', 'slide-text-link', text(run.text));
      link.href = external ?? '#slide-' + (slide + 1);
      if (external) {
        link.target = '_blank';
        link.rel = 'noopener noreferrer';
      }
      if (!accessible) link.tabIndex = -1;
      if (run.tooltip) link.title = text(run.tooltip);
      link.addEventListener('click', event => {
        if (editable && event.detail > 0 && !event.ctrlKey && !event.metaKey) {
          event.preventDefault();
          return;
        }
        event.stopPropagation();
        if (external) return;
        event.preventDefault();
        if (actionInShow) actionInShow({ kind: 'slide', target }, link, false);
        else (companionNavigate ?? openPage)?.(slide + 1);
      });
      return link;
    };
    const addShape = (shape: Fields, parent: HTMLElement, parentWidth: number, parentHeight: number,
      offsetX: number, offsetY: number, editable: boolean, source: 'slide' | 'inherited', announce = true,
      inheritedFill: Fields = {}, axisRatio = 1, ancestorOrientation?: DOMMatrixReadOnly) => {
      const rect = obj(shape.bounds ?? shape.transform ?? shape);
      const node = element('div', 'slide-shape');
      const pointSize = (value: number) => value * 12700 / parentWidth * 100 + 'cqw';
      if (shape.hidden === true) return;
      const accessible = announce && (editable || shape.decorative !== true);
      const group = accessible && shape.type === 'group' && !editable ? groupLabel(shape) : '';
      if (!accessible) node.setAttribute('aria-hidden', 'true');
      else if (group) {
        node.setAttribute('role', 'img');
        node.setAttribute('aria-label', group);
      }
      if (documentSurface && typeof shape.id === 'string') node.dataset.slideTextObject = source + ':' + shape.id;
      if (shape.legacyVml === true) node.dataset.legacyVml = '';
      if (number(rect.width) > 0 || number(rect.height) > 0) {
        node.style.position = 'absolute';
        node.style.left = ((number(rect.x) - offsetX) / parentWidth * 100) + '%';
        node.style.top = ((number(rect.y) - offsetY) / parentHeight * 100) + '%';
        node.style.width = Math.max(.2, number(rect.width) / parentWidth * 100) + '%';
        node.style.height = Math.max(.2, number(rect.height) / parentHeight * 100) + '%';
      }
      const directFill = obj(shape.fill);
      const effectiveFill = directFill.kind === 'group' ? inheritedFill : directFill;
      const geometry = obj(shape.geometry);
      const preset = text(shape.preset ?? geometry.preset);
      if (preset) node.dataset.shapePreset = preset;
      const stroke = color(obj(shape.line).color) || color(obj(obj(shape.line).fill).color);
      const solidThumbnailRect = item.paperThumbnail === true && preset === 'rect'
        && effectiveFill.kind === 'solid' && !stroke;
      const rotation = number(shape.rotation);
      const flipX = shape.flipHorizontal ? -1 : 1;
      const flipY = shape.flipVertical ? -1 : 1;
      function drawingTransform(degrees: number): DOMMatrix {
        const angle = degrees * Math.PI / 180;
        const cos = Math.cos(angle), sin = Math.sin(angle);
        // Child positions already include the group scale.
        return new DOMMatrix([cos * flipX, sin * flipX / axisRatio, -sin * flipY * axisRatio, cos * flipY, 0, 0]);
      }
      function paintRotation(degrees: number): void {
        node.style.transform = Math.abs(axisRatio - 1) < 1e-8
          ? 'rotate(' + degrees + 'deg) scale(' + flipX + ',' + flipY + ')' : drawingTransform(degrees).toString();
      }
      let orientation = ancestorOrientation;
      if (rotation || shape.flipHorizontal || shape.flipVertical) {
        paintRotation(rotation);
        const matrix = drawingTransform(rotation);
        orientation = ancestorOrientation?.multiply(matrix) ?? matrix;
      }
      const gradientOrientation = [effectiveFill, obj(shape.line)].some(paint => paint.kind === 'gradient' && paint.rotateWithShape === false)
        ? axisRatio === 1 ? orientation : (orientation ?? new DOMMatrix()).scale(axisRatio, 1) : undefined;
      const vector = !solidThumbnailRect && (shape.type === 'shape' || shape.type === 'connector')
        ? slideShapeGeometry(shape, effectiveFill, pointSize, resourceUrl, gradientOrientation, work?.track) : undefined;
      if (vector) {
        node.classList.add('office-slide-vector-shape');
        if (shape.type === 'connector' || (preset !== 'rect' && effectiveFill.kind && effectiveFill.kind !== 'none')) {
          node.classList.add('office-slide-geometry-hit');
        }
        node.append(vector);
        mountPptxDrawingShapeEffects(node,vector,list(shape.effects),rect,pointSize);
      } else if (shape.type !== 'group') {
        const fill = solidThumbnailRect ? slidePaintCss(effectiveFill) : color(shape.fill) || color(effectiveFill.color);
        if (fill) node.style.background = fill;
        if (stroke && shape.type !== 'image') node.style.border = '1px solid ' + stroke;
      }
      const shadows = list(shape.effects).flatMap(effect => {
        const shade = color(effect);
        if (vector || shape.type === 'image' || !shade || effect.type !== 'outerShdw') return [];
        const radians = number(effect.direction) * Math.PI / 180;
        const distance = number(effect.distance);
        const unit = (value: number) => value * 12700 / parentWidth * 100 + 'cqw';
        const opacity = Math.max(0, Math.min(100, 100 - number(effect.transparency)));
        return [unit(distance * Math.cos(radians)) + ' ' + unit(distance * Math.sin(radians)) + ' ' + unit(Math.max(0, number(effect.radius)))
          + ' color-mix(in srgb, ' + shade + ' ' + opacity + '%, transparent)'];
      });
      if (shadows.length) node.style.boxShadow = shadows.join(', ');
      let threeDimensionalFront: HTMLElement | SVGSVGElement | undefined = vector;
      const picture = shape.type === 'image' ? slidePictureResources(shape) : undefined;
      const resource = picture?.resource ?? text(shape.resourceId ?? shape.imageResourceId ?? obj(shape.image).resourceId ?? obj(shape.image).src);
      if (shape.type === 'embedded-object') {
        const embedded = obj(shape.embeddedObject);
        const picture = obj(embedded.fallback);
        const sources = slidePictureResources(picture);
        const frame = element('div','slide-picture-frame office-slide-object-preview');
        const status = element('span','office-slide-object-status');
        const label = text(shape.description ?? embedded.name ?? shape.name);
        function unavailable(reason: 'missing' | 'decode-error', message: string): void {
          frame.dataset.objectPreviewStatus = reason;
          status.replaceChildren(icon('image-off'),element('span','',message));
          if (accessible) status.setAttribute('aria-label', [label,message].filter(Boolean).join(' · '));
        }
        const resources = [...new Set([sources.resource,sources.fallback].filter((value): value is string => Boolean(value)))];
        if (resources.length) {
          const image = element('img','preview-image');
          image.alt = accessible ? label : '';
          status.hidden = true;
          frame.dataset.objectPreviewStatus = 'loading';
          const paint = async () => {
            for (const resource of resources) {
              try {
                const url = await (work?.load ?? pictureUrl)(resource);
                work?.signal.throwIfAborted();
                if (disposed) return;
                image.src = url;
                await image.decode();
                work?.signal.throwIfAborted();
                frame.dataset.objectPreviewStatus = 'ready';
                return;
              } catch { work?.signal.throwIfAborted() }
            }
            image.hidden = false;
            status.hidden = false;
            unavailable('decode-error', local(['无法显示后备图', 'Fallback image unavailable']));
            if (work) throw new Error('PPTX object preview could not be decoded');
          };
          const pending = paint();
          if (work) work.track(pending);
          else void pending;
          frame.append(image);
        } else {
          unavailable('missing', local(['没有可用后备图', 'No fallback image']));
        }
        frame.append(status);
        node.append(frame);
      } else if (shape.type === 'ink' && shape.ink) {
        const artwork = renderWordInk({ ...shape, width: number(rect.width) / 12700, height: number(rect.height) / 12700 }, local(['墨迹', 'Ink']));
        artwork.classList.add('office-slide-ink');
        artwork.style.inlineSize = '100%';
        artwork.style.blockSize = '100%';
        node.append(artwork);
      } else if (shape.type === 'audio' || shape.type === 'video') {
        node.append(slideMedia(shape, staticPreview, accessible, presenting, obj(base.showProperties).showNarration === true, work, mediaLifetime));
      } else if (resource) {
        const effects = shape.type === 'image' ? list(shape.pictureEffects) : [];
        const raster = slidePictureNeedsRaster(effects);
        const image = pic(resource, undefined, undefined, raster ? effects : undefined, picture?.fallback, work);
        image.alt = accessible ? alternative(shape) || text(shape.name) : '';
        if (picture?.linked) image.title = picture.linked;
        const crop = obj(shape.crop);
        const ratio = (key: string) => number(crop[key]);
        const horizontal = 100 - ratio('left') - ratio('right');
        const vertical = 100 - ratio('top') - ratio('bottom');
        if (shape.type === 'image') {
          const frame = element('div', 'slide-picture-frame');
          image.style.opacity = String(raster ? 1 : Math.max(0, Math.min(1, 1 - number(shape.transparency) / 100)));
          if (horizontal > 0 && vertical > 0) {
            image.style.width = 10_000 / horizontal + '%';
            image.style.height = 10_000 / vertical + '%';
            image.style.left = -100 * ratio('left') / horizontal + '%';
            image.style.top = -100 * ratio('top') / vertical + '%';
          }
          frame.append(image);
          if (stroke) {
            const outline = element('span', 'slide-picture-outline');
            const line = obj(shape.line);
            const pointWidth = number(line.width) || 1;
            outline.style.borderWidth = `max(1px, ${pointWidth * 12700 / parentWidth * 100}cqw)`;
            const dash = text(line.dash).toLowerCase();
            outline.style.borderStyle = dash.includes('dot') && !dash.includes('dash') ? 'dotted' : dash.includes('dash') ? 'dashed' : 'solid';
            outline.style.borderColor = stroke;
            frame.append(outline);
          }
          mountPptxPictureShapeEffects(node,frame,image,list(shape.effects),rect,pointSize);
          threeDimensionalFront = frame;
        } else {
          node.append(image);
        }
      } else if (picture) {
        const missing = element('div', 'office-slide-thumbnail-media');
        const linked = !!shape.externalSource || ['vectorLink', 'link'].some(source =>
          obj(obj(shape.pictureSources)[source]).targetMode === 'External');
        const label = linked
          ? local(['链接图片', 'Linked picture']) : local(['图片资源不可用', 'Picture resource unavailable']);
        node.dataset.slideResourceState = linked ? 'external' : 'missing';
        missing.append(icon('image-off'), element('span', '', label));
        if (linked && picture.linked) missing.title = picture.linked;
        if (accessible) {
          missing.setAttribute('role', 'img');
          missing.setAttribute('aria-label', [alternative(shape) || text(shape.name), label].filter(Boolean).join(' · '));
        }
        node.append(missing);
      }
      if (shape.appearance3d && threeDimensionalFront) mountPptxDrawing3d(node,threeDimensionalFront,shape,pointSize);
      if (shape.type === 'table') {
        const tableTabs: SlideTabLayout[] = [];
        const table = element('table', 'office-slide-table');
        const appearance = slideTableAppearance(base, item, shape, inheritedFill, pointSize, resourceUrl);
        table.dir = appearance.rtl ? 'rtl' : 'ltr';
        const columns = list(shape.columns);
        const rows = list(shape.rows);
        const widths = columns.reduce((sum, column) => sum + number(column.width), 0);
        const heights = rows.reduce((sum, row) => sum + number(row.height), 0);
        const structure = element('colgroup');
        for (const column of columns) {
          const col = element('col');
          if (widths) col.style.width = number(column.width) / widths * 100 + '%';
          structure.append(col);
        }
        table.append(structure);
        for (const [rowIndex, row] of rows.entries()) {
          const tr = element('tr');
          if (heights) tr.style.height = number(row.height) / heights * 100 + '%';
          for (const [columnIndex, cell] of list(row.cells).entries()) {
            if (cell.horizontalMerge || cell.verticalMerge) continue;
            const td = element('td');
            td.colSpan = Math.max(1, number(cell.columnSpan));
            td.rowSpan = Math.max(1, number(cell.rowSpan));
            for (const [side, fallback] of [['Left', 7.2], ['Right', 7.2], ['Top', 3.6], ['Bottom', 3.6]] as const) {
              const points = cell['margin' + side];
              td.style.setProperty('padding-' + side.toLowerCase(), pointSize(typeof points === 'number' ? points : fallback));
            }
            const tableTextStyle = appearance.paintCell(td, rowIndex, columnIndex);
            const paragraphs = list(obj(cell.textBody).paragraphs);
            const plain = paragraphs.length
              ? paragraphs.map(paragraph => text(paragraph.text) || list(paragraph.runs).map(run => text(run.text)).join('')).join('\n')
              : text(cell.text);
            for (const paragraph of paragraphs) {
              const line = element('div', 'slide-table-paragraph');
              applySlideParagraphStyle(line, paragraph, pointSize);
              const runs = list(paragraph.runs);
              const defaults = { ...tableTextStyle, ...obj(paragraph.defaultRunProperties) };
              for (const run of runs) {
                const segment = slideRun(run, editable, accessible, undefined, pointSize);
                applySlideRunStyle(segment, run, defaults, pointSize, slideTypography, pictureUrl);
                line.append(segment);
              }
              if (!line.textContent) line.append(text(paragraph.text) || element('br'));
              line.style.whiteSpace = 'pre-wrap';
              const arrangeTabs = prepareSlideTabs(line, paragraph, pointSize);
              if (arrangeTabs) tableTabs.push(arrangeTabs);
              td.append(line);
            }
            if (!paragraphs.length) td.textContent = plain;
            const valign = text(cell.verticalAlignment);
            if (valign) td.style.verticalAlign = valign;
            const cellId = text(cell.id) || `${shape.id}:cell:${rowIndex}:${columnIndex}`;
            td.dataset.slideCell = cellId;
            if (editable && shapeIds.includes(text(shape.id)) && slideCell === cellId) td.setAttribute('aria-selected', 'true');
            if (editable) {
              td.tabIndex = -1;
              const editCell = () => inlineText(td, app.tr('text'), plain, value => command({
                command: { kind: 'presentation.setTableCellText', slideId: item.id, shapeId: shape.id, cellId,
                  paragraphs: value.split('\n').map((line, index) => ({
                    ...paragraphs[index], runs: replaceRunText(list(paragraphs[index]?.runs), line),
                  })) },
              }), undefined, { readOnly: slideTextNeedsNativeEdit(paragraphs) });
              td.addEventListener('dblclick', event => { event.stopPropagation(); editCell() });
              td.addEventListener('keydown', event => {
                if (event.target !== td || (event.key !== 'Enter' && event.key !== 'F2')) return;
                event.preventDefault();
                event.stopPropagation();
                editCell();
              });
            }
            tr.append(td);
          }
          table.append(tr);
        }
        const frame = element('div', 'slide-table-frame');
        frame.append(table);
        appearance.paintFrame(frame);
        node.classList.add('office-slide-table-shape');
        node.append(frame, appearance.borders);
        if (editable && request && documentSurface && !slideMasterSelection) mountSlideTableResize(app, node, table, surface, item, shape, request.signal,
          () => Boolean(drawingTool || slideBrush), () => {
            if (item.id === currentSlide().id && !shapeIds.includes(text(shape.id))) setSlideSelection([text(shape.id)], surface);
          }, mutation => command({ command: mutation }));
        if (tableTabs.length) observeSlideTextLayout(table, () => {
          for (const arrangeTabs of tableTabs) arrangeTabs();
        }, request?.signal);
      }
      if (shape.type === 'chart') node.append(renderOfficeChart(shape, obj(obj(item.theme).colors)));
      if (shape.type === 'diagram') {
        const diagram = obj(shape.diagram);
        const cached = list(diagram.drawing);
        const labels = Array.isArray(diagram.labels) ? diagram.labels.filter((label): label is string => typeof label === 'string') : [];
        const frame = element('div', 'office-slide-diagram');
        frame.style.cssText = 'position:absolute;inset:0;container-type:inline-size;overflow:hidden;';
        frame.dataset.slideDiagram = String(shape.id);
        if (accessible) {
          frame.setAttribute('role', 'img');
          frame.setAttribute('aria-label', [text(shape.description ?? shape.name), ...labels].filter(Boolean).join(' · '));
        }
        const view = obj(diagram.viewport);
        if (cached.length && number(view.width) && number(view.height)) {
          frame.dataset.diagramLayout = text(obj(diagram.layout).name);
          for (const child of cached) addShape(child, frame, number(view.width), number(view.height),
            number(view.x), number(view.y), false, 'inherited', false);
        } else frame.append(element('div', 'word-diagram-fallback', labels.join(' · ') || local(['无法渲染 SmartArt', 'SmartArt preview unavailable'])));
        node.append(frame);
      }
      if (shape.type === 'group') {
        const children = obj(shape.childBounds);
        const childWidth = number(children.width) || number(rect.width) || parentWidth;
        const childHeight = number(children.height) || number(rect.height) || parentHeight;
        const nextAxisRatio = axisRatio * ((number(rect.width) || childWidth) / childWidth)
          / ((number(rect.height) || childHeight) / childHeight);
        node.classList.add('office-slide-group');
        if (shape.groupCompensation) node.dataset.groupCompensation = text(shape.groupCompensation);
        for (const member of list(shape.children)) addShape(member, node,
          childWidth, childHeight,
          number(children.x), number(children.y), editable, source, accessible && !group,
          directFill.kind ? effectiveFill : inheritedFill, nextAxisRatio, orientation);
      }
      const body = obj(shape.textBody);
      const paragraphs = list(shape.paragraphs ?? body.paragraphs ?? obj(shape.text).paragraphs);
      const textBox = element('div', 'slide-text-box');
      if (accessible && ['title', 'ctrTitle', 'vertTitle'].includes(text(obj(shape.placeholder).type)) && text(shape.text).trim()) {
        textBox.setAttribute('role', 'heading');
        textBox.setAttribute('aria-level', '2');
      }
      const layout = obj(body.properties);
      const textFlow = configureSlideTextBox(textBox,layout,pointSize);
      const textBounds = obj(geometry.textBounds), view = obj(geometry.view);
      if (vector && preset !== 'rect' && shape.textBox !== true && number(view.width) && number(view.height)
        && number(textBounds.right) > number(textBounds.left) && number(textBounds.bottom) > number(textBounds.top)) {
        textBox.style.position = 'absolute';
        textBox.style.left = number(textBounds.left) / number(view.width) * 100 + '%';
        textBox.style.top = number(textBounds.top) / number(view.height) * 100 + '%';
        textBox.style.width = (number(textBounds.right) - number(textBounds.left)) / number(view.width) * 100 + '%';
        textBox.style.height = (number(textBounds.bottom) - number(textBounds.top)) / number(view.height) * 100 + '%';
      }
      for (const [side, fallback] of [['Top', 3.6], ['Right', 7.2], ['Bottom', 3.6], ['Left', 7.2]] as const) {
        const inset = layout[side.toLowerCase() + 'Inset'];
        textBox.style['padding' + side as 'paddingTop' | 'paddingRight' | 'paddingBottom' | 'paddingLeft'] =
          pointSize(typeof inset === 'number' ? inset : fallback);
      }
      let textOffset = 0;
      const paragraphTabs = new Map<Element, SlideTabLayout>();
      const numbering: { type: string; value: number }[] = [];
      for (const [index, paragraph] of paragraphs.entries()) {
        const line = element('div', 'slide-text-paragraph');
        if (documentSurface) line.dataset.slideParagraph = String(index);
        applySlideParagraphStyle(line, paragraph, textFlow.fontSize, true);
        if (!line.dir && layout.rightToLeftColumns === true) line.dir = 'ltr';
        const bullet = obj(paragraph.bullet);
        const mark = (bullet.kind === 'number' || bullet.kind === 'character');
        const margin = typeof paragraph.marginLeft === 'number' ? paragraph.marginLeft : mark ? 20 : 0;
        const indent = typeof paragraph.indent === 'number' ? paragraph.indent : mark ? -Math.min(margin, 20) : 0;
        line.style.marginInlineStart = pointSize(margin);
        line.style.marginInlineEnd = pointSize(number(paragraph.marginRight));
        if (!mark && indent) line.style.textIndent = pointSize(indent);
        const runs = list(paragraph.runs);
        const defaults = obj(paragraph.defaultRunProperties);
        const level = Math.min(8, Math.max(0, number(paragraph.level)));
        numbering.length = Math.min(numbering.length, level + 1);
        let marker = '';
        if (bullet.kind === 'number') {
          const type = text(bullet.type);
          const previous = numbering[level];
          const value = typeof bullet.explicitStart === 'number' ? bullet.explicitStart
            : previous?.type === type ? previous.value + 1 : number(bullet.startAt) || 1;
          numbering[level] = { type, value };
          marker = slideNumberLabel(type, value);
        } else {
          numbering.length = Math.min(numbering.length, level);
          if (bullet.kind === 'character') marker = text(bullet.character);
        }
        if (marker) {
          const glyph = element('span', 'slide-paragraph-marker', marker);
          glyph.setAttribute('aria-hidden', 'true');
          if (indent < 0) {
            glyph.style.insetInlineStart = pointSize(indent);
            glyph.style.position = 'absolute';
            const gutter = pointSize(-indent);
            glyph.style.translate = line.dir === 'rtl'
              ? `max(0px, calc(100% + .3em - ${gutter}))`
              : `min(0px, calc(${gutter} - 100% - .3em))`;
          } else {
            if (indent) line.style.textIndent = pointSize(indent);
            glyph.style.marginInlineEnd = '.35em';
          }
          line.append(glyph);
        }
        for (const run of runs) {
          const address = typeof shape.id === 'string' && !obj(shape.locks).noTextEdit ? { shapeId: shape.id, paragraph: index } : undefined;
          const segment = slideRun(run, editable, accessible, address, textFlow.fontSize);
          if (editable && !run.math) {
            segment.dataset.slideTextOffset = String(textOffset);
            segment.dataset.slideTextLength = String(text(run.text).length);
          }
          textOffset += text(run.text).length;
          if (run.fieldType) segment.dataset.slideField = text(run.fieldType);
          if (run.fieldType === 'slidenum') {
            const index = list(base.slides).findIndex(slide => slide.id === item.id);
            if (index >= 0) segment.textContent = String(index + (number(obj(base.properties).firstSlideNumber) || 1));
          }
          applySlideRunStyle(segment, run, defaults, textFlow.fontSize, slideTypography, pictureUrl);
          line.append(segment);
        }
        if (!runs.length) {
          const value = text(paragraph.text);
          const segment = element('span', '', value || '\u00a0');
          if (editable && value) {
            segment.dataset.slideTextOffset = String(textOffset);
            segment.dataset.slideTextLength = String(value.length);
          }
          line.append(segment);
          textOffset += value.length;
        }
        const arrangeTabs = prepareSlideTabs(line, paragraph, pointSize);
        if (arrangeTabs) paragraphTabs.set(line, arrangeTabs);
        textBox.append(line);
        textOffset++;
      }
      if (!paragraphs.length && text(shape.text)) textBox.append(element('div', '', text(shape.text)));
      if (textBox.childNodes.length) node.append(textBox);
      const wordArt = slideWordArt(body, layout, paragraphs, rect, format => {
        const sample = element('span');
        const family = text(format.resolvedFontFamily ?? format.fontFamily ?? format.typeface) || 'Arial';
        paintSlideTypeface(sample, family, slideTypography);
        return sample.style.fontFamily;
      }, color(obj(obj(item.theme).colors).dk1) || '#111111', pictureUrl, () => {
        textBox.style.opacity = '0';
        textBox.style.pointerEvents = 'none';
        textBox.setAttribute('aria-hidden', 'true');
      });
      if (wordArt) {
        if (!accessible) wordArt.setAttribute('aria-hidden', 'true');
        node.append(wordArt);
      }
      mountSlideTextScene(node, wordArt ?? textBox, layout, number(rect.height) / 12700, pointSize);
      const selectable = editable && typeof shape.id === 'string';
      if (!editable && !staticPreview) {
        const action = obj(shape.clickAction);
        const href = action.kind === 'external' ? officeLinkTarget(text(action.target)) : undefined;
        if (href || action.kind === 'slide' || presenting && action.kind === 'relative') {
          node.classList.add('office-slide-link');
          if (accessible) {
            node.tabIndex = 0;
            node.setAttribute('role', 'link');
            node.setAttribute('aria-label', group || text(action.tooltip || shape.description || shape.title || shape.text || shape.name || action.target));
          }
          if (typeof action.tooltip === 'string' && action.tooltip) node.title = action.tooltip;
          const activate = (event: Event) => {
            if (event.target instanceof Element && event.target.closest('a, button, audio, video')) return;
            event.preventDefault();
            event.stopPropagation();
            if (href) window.open(href, '_blank', 'noopener,noreferrer');
            else if (actionInShow) actionInShow(action, node, false);
            else {
              const destination = list(base.slides).findIndex(page => page.partPath === action.target);
              if (destination >= 0) (companionNavigate ?? openPage)?.(destination + 1);
            }
          };
          node.addEventListener('click', activate);
          if (accessible) node.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') activate(event) });
        }
        const hover = obj(shape.hoverAction);
        if (actionInShow && (hover.kind === 'relative' || hover.kind === 'slide')) {
          node.addEventListener('pointermove', event => { event.stopPropagation(); actionInShow(hover, node, true) });
        }
      }
      if (presenting && typeof shape.id === 'string') node.dataset.presentationShape = shape.id;
      if (selectable) {
        node.tabIndex = 0;
        if (request && vector && geometry.kind === 'custom' && !obj(shape.locks).noEditPoints) {
          const signal = request.signal;
          const reveal = () => {
            node.dataset.slidePointEdit = '';
            void mountSlidePathPoints(app,node,vector,shape,signal,change =>
              command({ command: { kind: 'presentation.setShapePathPoint', slideId: item.id, shapeId: shape.id, ...change } }));
          };
          slidePathEditors.set(node,reveal);
          if (slidePathTarget?.slideId === item.id && slidePathTarget?.shapeId === shape.id) reveal();
        }
        node.dataset.slideShape = text(shape.id);
        node.classList.toggle('office-active-object', shapeIds.includes(text(shape.id)) && item.id === currentSlide().id);
        node.addEventListener('click', event => {
          if (!(event.target instanceof Element) || event.target.closest('video, audio, textarea, button')) return;
          event.stopPropagation();
          if (item.id !== currentSlide().id) {
            openPage?.(list(base.slides).findIndex(selected => selected.id === item.id) + 1);
          }
          if (slideBrush) {
            selectSlideShape(node, undefined);
            app.act(() => useSlideBrush(item, shape));
            return;
          }
          const additive = event.shiftKey || event.metaKey || event.ctrlKey;
          const group = node.parentElement?.closest<HTMLElement>('.office-slide-group[data-slide-shape]');
          if (group && !event.altKey && !shapeIds.includes(group.dataset.slideShape!) && !shapeIds.includes(text(shape.id))) {
            selectSlideShape(group, undefined, additive);
            showSlideQuickTools(surface);
            return;
          }
          const cell = (event.target as HTMLElement).closest<HTMLElement>('[data-slide-cell]')?.dataset.slideCell;
          selectSlideShape(node, cell, additive);
          showSlideQuickTools(surface);
        });
        const animationMarkers = markersByShape.get(text(shape.id));
        if (animationMarkers) mountSlideAnimationMarkers(app, node, animationMarkers, animationId =>
          selectSlideAnimation(animationId, text(shape.id)));
        if (request && documentSurface && !slideMasterSelection) mountSlideMove(node, surface, item, shape, { width, height }, obj(base.viewProperties), request.signal,
          () => item.id === currentSlide().id ? shapeIds : [],
          ids => { if (item.id === currentSlide().id) setSlideSelection(ids, surface) },
          () => Boolean(slideBrush || drawingTool || node.querySelector('textarea') || node.hasAttribute('data-slide-cropping')),
          mutation => command({ command: mutation }));
        if (request && documentSurface && !slideMasterSelection && !shape.groupCompensation && shape.type !== 'connector') {
          mountSlideRotate(app, node, surface, shape, request.signal, paintRotation, degrees => command({
            command: { kind: 'presentation.setShapeTransform', slideId: item.id, shapeId: shape.id, bounds: rect, rotation: degrees },
          }));
        }
        if (request && vector && shape.type === 'connector') mountSlideConnectorHandles(app,node,surface,vector,shape,item,request.signal,
          (startConnection,endConnection) => command({ command: { kind: 'presentation.setConnectorConnections',
            slideId:item.id, shapeId:shape.id, startConnection,endConnection } }));
        if (request && vector) void mountSlideAdjustmentHandles(app, node, vector, shape, request.signal, (handle,values) =>
          command({ command: { kind: 'presentation.setShapeAdjustment', slideId: item.id, shapeId: shape.id, handle, values } }));
        if (request && !shape.groupCompensation) mountSlideResizeHandles(app, node, shape, request.signal, bounds => command({
          command: { kind: 'presentation.setShapeTransform', slideId: item.id, shapeId: shape.id, bounds },
        }));
      }
      if (selectable && (shape.textBox || paragraphs.length || text(shape.text)) && typeof item.id === 'string' && typeof shape.id === 'string'
        && !obj(shape.locks).noTextEdit) {
        const slideId = item.id, shapeId = shape.id;
        const shapeText = paragraphs.length ? paragraphs.map(paragraph => text(paragraph.text) || list(paragraph.runs).map(run => text(run.text)).join('')).join('\n') : text(shape.text);
        const protectedText = slideTextNeedsNativeEdit(paragraphs);
        node.tabIndex = 0;
        node.dataset.inlineEditable = '';
        node.dataset.slideShape = shape.id;
        const edit = () => inlineText(node, app.tr('text'), shapeText, value => command({
          command: { kind: 'presentation.setShapeText', slideId, shapeId,
            paragraphs: value.split('\n').map((line, index) => ({
              ...paragraphs[index], runs: replaceRunText(list(paragraphs[index]?.runs), line),
            })),
          },
        }), slideTextRange?.slideId === slideId && slideTextRange.shapeId === shapeId ? slideTextRange : undefined, {
          readOnly: protectedText,
          select: (start, end) => {
            slideTextRange = { slideId, shapeId, start, end };
            scheduleRibbon();
            if (end <= start) closeSlideTools?.();
            else requestAnimationFrame(() => {
              const editor = node.querySelector<HTMLTextAreaElement>('.document-inline-input');
              if (editor && editor.selectionEnd > editor.selectionStart) showSlideQuickTools(surface, editor);
            });
          },
          close: cancelled => {
            closeSlideTools?.();
            if (cancelled) slideTextRange = undefined;
            paintSlideTextRange();
          },
        });
        slideTextEditors.set(node, edit);
        node.addEventListener('dblclick', event => {
          if (event.target instanceof Element && event.target.closest('button, textarea')) return;
          event.stopPropagation();
          edit();
        });
        node.addEventListener('keydown', event => {
          if (event.key === 'F2' && event.target === node) { event.preventDefault(); event.stopPropagation(); edit() }
        });
      }
      parent.append(node);
      if (textBox.parentElement === node) {
        const label = local(['文本被裁切', 'Text clipped']);
        const explicitOverflow = Boolean(layout.overflow || layout.verticalOverflow || layout.horizontalOverflow);
        const indicator = documentSurface && explicitOverflow ? element('span', 'slide-text-overflow') : undefined;
        if (indicator) {
          indicator.hidden = true;
          indicator.title = label;
          indicator.setAttribute('role','img');
          indicator.setAttribute('aria-label',label);
          indicator.append(icon('scissors'));
          node.append(indicator);
        }
        fitSlideTextBox(textBox, node, layout, textFlow, indicator, request?.signal, paragraphTabs);
      }
    };
    for (const shape of list(item.inheritedElements)) addShape(shape, surface, width, height, 0, 0, false, 'inherited');
    for (const shape of list(item.elements ?? item.shapes)) addShape(shape, surface, width, height, 0, 0, !thumbnail && document?.mode === 'edit', 'slide');
    for (const shape of list(obj(item.legacy).preview)) {
      const area = slideVmlClipRegion(shape, { host: surface, width, height, x: 0, y: 0 });
      addShape(shape, area.host, area.width, area.height, area.x, area.y, false, 'inherited');
    }
    if (documentSurface) syncWordFontWarning();
    if (!thumbnail && !presenting && document?.mode === 'edit') {
      if (request) {
        mountSlideInk(surface, request.signal, {
          tool: () => item.id === currentSlide().id && drawingTool?.kind === 'ink' ? 'pen'
            : item.id === currentSlide().id && drawingTool?.kind === 'inkEraser' ? 'eraser' : undefined,
          brush: () => ({ color: '#D42D42', width: 2.5 }),
          commit: stroke => command({ command: slideInkCommand(text(item.id), { width, height }, stroke) }),
          erase: source => {
            const shape = source instanceof Element ? source.closest<HTMLElement>('[data-slide-shape]') : undefined;
            if (shape?.querySelector('.office-slide-ink') && shape.dataset.slideShape) {
              command({ command: { kind: 'presentation.eraseInk', slideId: item.id, shapeId: shape.dataset.slideShape } });
            }
          },
        });
        mountSlideDrawingTool(surface, { width, height }, request.signal, () => item.id === currentSlide().id ? drawingTool : undefined,
          (tool, bounds, flips) => {
            configureSlideTool();
            const geometry = tool.kind === 'preset' ? { kind: 'presentation.addShape', preset: tool.preset }
              : tool.kind === 'connector' ? { kind: 'presentation.addConnector', preset: 'straightConnector1', ...flips } : { kind: 'presentation.addTextShape' };
            command({ command: { ...geometry, slideId: item.id, bounds }, editInsertedShape: tool.kind === 'textBox' });
          });
        mountSlideCanvasSelection(surface, item, request.signal, () => item.id === currentSlide().id,
          () => shapeIds, ids => { setSlideSelection(ids, surface); showSlideQuickTools(surface) },
          mutation => command({ command: mutation }));
      }
      const view = obj(base.viewProperties);
      const spacing = obj(view.gridSpacing);
      const grid = element('div', 'office-slide-grid');
      grid.style.backgroundSize = Math.max(.25, (number(spacing.width) || 76200) / width * 100) + '% '
        + Math.max(.25, (number(spacing.height) || 76200) / height * 100) + '%';
      surface.append(grid);
      mountSlideGuides(app, surface, view, { width, height }, request?.signal,
        request && !slideMasterSelection ? mutation => command({ command: mutation }) : undefined);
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
    openPdfProtection(app, scope, result.document, state, active, path => app.openPath(path, tab.workspaceId, undefined, tab));
  }

  async function inspectPdfSignatures(): Promise<void> {
    const signal = request?.signal;
    if (!signal || inspectingPdfSignatures || window.document.querySelector('.pdf-signatures-dialog[open]')) return;
    inspectingPdfSignatures = true;
    try {
      const result = await get({ view: 'signatures' }, signal);
      signal.throwIfAborted();
      showPdfSignatures(app, result.document.name, result.content, signal, () =>
        openPdfSigning(app, scope, result.document, signal, path => app.openPath(path, tab.workspaceId, undefined, tab)),
        (reference,signedRevision,page,revisionSignal) =>
          get({view:'signed-revision',reference,signedRevision,page,revision:result.document.revision},revisionSignal).then(result=>result.content));
    } finally { inspectingPdfSignatures = false }
  }

  function renderPdfLayers(editable: boolean): void {
    const info = obj(snapshot.optionalContent);
    const groups = new Map(list(info.groups).map(group => [text(group.id), group]));
    const config = obj(info.defaultConfig);
    const values = obj(snapshot.layerVisibility);
    const ids = (items: unknown) => Array.isArray(items) ? items.filter((item): item is string => typeof item === 'string') : [];
    const locked = new Set(ids(config.locked));
    const on = new Set(ids(config.on));
    const off = new Set(ids(config.off));
    const radio = Array.isArray(config.radioButtonGroups) ? config.radioButtonGroups.map(ids) : [];
    const visible = (id: string) => editable ? on.has(id) || !off.has(id) && config.baseState !== 'OFF' : values[id] === true;
    const notice=element('p','pdf-layer-purpose muted',local(editable
      ? ['编辑文件中的默认图层状态。打印可见性由 PDF 设置。','Editing the saved default layer state. PDF settings determine print visibility.']
      : ['仅影响当前视图。打印可见性由 PDF 设置。','Affects the current view. PDF settings determine print visibility.']));
    if (groups.size) pdfLayers.append(notice);
    function addLayer(id: string, parent: HTMLElement): void {
      const group = groups.get(id);
      if (!group) return;
      groups.delete(id);
      const name = text(group.name) || id;
      const control = input(name, '', 'checkbox');
      control.dataset.pdfLayerId=id;
      control.checked = visible(id);
      const blockedByPeer=!control.checked && radio.some(members =>
        members.includes(id) && members.some(other => other !== id && locked.has(other) && visible(other)));
      control.disabled=locked.has(id) || blockedByPeer;
      if (control.disabled) control.setAttribute('aria-description',local(locked.has(id)
        ? ['此图层已在 PDF 中锁定。','This layer is locked in the PDF.']
        : ['互斥组中的另一个图层已锁定为可见。','Another layer in this exclusive group is locked on.']));
      control.addEventListener('change', () => app.act(async () => {
        const focus=window.document.activeElement===control;
        const owner=document?.id;
        const next = control.checked;
        if (editable) {
          control.disabled = true;
          try { await applyCommand({ edit: { operation: 'setOptionalContentGroupVisibility', groupId: id, visible: next } }); }
          finally { if (control.isConnected) { control.disabled = false; control.checked = visible(id) } }
        } else {
          pdfLayerVisibility[id] = next;
          if (next) for (const members of radio) if (members.includes(id)) {
            for (const other of members) if (other !== id && !locked.has(other)) pdfLayerVisibility[other] = false;
          }
          await load();
        }
        if (focus && document?.id===owner && window.document.activeElement===window.document.body) {
          pdfLayers.querySelector<HTMLInputElement>(`[data-pdf-layer-id="${CSS.escape(id)}"]:enabled`)?.focus({preventScroll:true});
        }
      }));
      const row = element('label', 'pdf-layer');
      const eye=icon(control.checked?'eye':'eye-off');
      eye.classList.add('pdf-layer-eye');
      row.append(control,eye,element('span','',name));
      if (locked.has(id)) row.append(icon('lock'));
      parent.append(row);
    }
    function addOrder(items: Fields[], parent: HTMLElement, path=''): void {
      for (const [index,item] of items.entries()) {
        if (item.kind === 'group') addLayer(text(item.groupId), parent);
        else if (item.kind === 'section') {
          const section=element('details','pdf-layer-section');
          const group=path+'/'+index;
          section.open=!collapsedPdfLayers.has(group);
          const heading=element('summary','pdf-layer-caption',text(item.label) || local(['图层组','Layer group']));
          heading.addEventListener('keydown',event=>{
            if (event.isComposing || !['Enter',' '].includes(event.key)) return;
            event.preventDefault();
            if (!event.repeat) section.open=!section.open;
          });
          section.append(heading);
          section.addEventListener('toggle',()=>{
            if (section.open) collapsedPdfLayers.delete(group);
            else collapsedPdfLayers.add(group);
          });
          addOrder(list(item.children),section,group);
          if (section.querySelector('input')) parent.append(section);
        }
      }
    }
    addOrder(list(config.order), pdfLayers);
    for (const id of groups.keys()) addLayer(id, pdfLayers);
  }

  function content(): void {
    if (slideViewport && slideViewport.mode === document?.mode) slideViewport.remember();
    slideViewport = undefined;
    const restoreSheetFocus = document?.format === 'xlsx' && document.mode === 'edit'
      && window.document.activeElement?.matches('.worksheet-scroll') && documentRoot.contains(window.document.activeElement);
    if (document?.format !== 'xlsx' || document.mode !== 'edit') sheetPainter = undefined;
    const wordViewport = document?.format === 'docx' ? wordViewportToRestore ?? wordViewportAnchor() : undefined;
    wordViewportToRestore = undefined;
    clearWordSearch();
    const retainSearch=!pdfResults.root.hidden && document?.format==='pdf'
      ? pdfSearch ? {query:pdfSearch.query,index:pdfSearch.index} : pendingPdfMatch : undefined;
    if (pdfSearch || !pdfFindNavigation.hidden) clearPdfSearch();
    pendingPdfMatch=retainSearch;
    request?.abort();
    refreshWordRulers = undefined;
    updateSlideRulers = undefined;
    const controller = new AbortController();
    request = controller;
    if(retainSearch) queueMicrotask(()=>{
      if(controller.signal.aborted || pdfResults.root.hidden || find.value.trim()!==retainSearch.query) return;
      const serial=++searchTick;
      app.act(async()=>{
        const updated=await readPdfMatches(retainSearch.query,serial,controller.signal);
        if(updated?.matches.length && serial===searchTick && !controller.signal.aborted) {
          pendingPdfMatch=undefined;
          updated.index=Math.min(retainSearch.index,updated.matches.length-1);
          if(updated.index>=0)labelPdfMatch(updated,updated.index);
          pdfReader?.searchMatches(updated.matches,updated.index);
        }
      });
    });
    closeSlideViewOptions?.();
    slideReadPageView.replaceChildren();
    slideEditPageView.replaceChildren();
    wordCopySelection.clear();
    closeWordFormatBar?.();
    closeWordPictureCrop(false);
    grouping.clear();
    documentRoot.replaceChildren();
    pageTools.replaceChildren();
    slideStatusTools.replaceChildren();
    navContent.replaceChildren();
    pdfAttachments.replaceChildren();
    pdfBookmarkPane.replaceChildren();
    pdfLayers.replaceChildren();
    wordNodes.clear();
    wordPictures.clear();
    wordGraphics.clear();
    wordPapers = [];
    wordWindow = undefined;
    documentRoot.classList.toggle('pdf-document', document?.format === 'pdf');
    documentRoot.classList.toggle('sheet-document', document?.format === 'xlsx');
    lastMatch = undefined;
    lastFoundText = '';
    openPage = undefined;
    pdfReader = undefined;
    sheetView = undefined;
    const editable = document?.mode === 'edit';
    switch (document?.format) {
      case 'docx': {
        const word = obj(snapshot.word);
        if (wordEditable() && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true) {
          wordColumnResize(documentRoot, native => app.act(async () => {
            await commitInlineWordInput();
            if (!disposed && wordEditable()) await applyCommand({ command: native });
          }), controller.signal);
        }
        const flowMode = !editable && wordLayout !== 'pages' ? wordLayout : undefined;
        documentRoot.setAttribute('role', 'document');
        documentRoot.setAttribute('aria-label', document.name);
        documentRoot.dataset.wordReviewMode = wordReview.mode;
        const paragraphId = text(wordTarget.paragraph?.id);
        const pictureId = text(wordTarget.picture?.drawingId);
        const graphicId = text(wordTarget.chart?.drawingId ?? wordTarget.diagram?.drawingId ?? wordTarget.textBox?.drawingId);
        const previousText = text(wordTarget.paragraph?.text);
        const previousRange = { start: wordTarget.start ?? 0, end: wordTarget.end ?? previousText.length };
        const pages = flowMode ? [renderWordFlow(word, flowMode)]
          : renderWordPapers(word, documentRoot, wordReview.mode === 'markup', false, !editable);
        wordPapers = flowMode ? [] : pages;
        const noteTarget = wordReadingOrder(pages, id, local);
        for (const region of pages.flatMap(page => [...page.querySelectorAll<HTMLElement>('[data-word-story]')])) {
          const header = region.dataset.wordStory === 'header';
          if (!wordEditable()) region.setAttribute('role', header ? 'doc-pageheader' : 'doc-pagefooter');
          region.setAttribute('aria-label', local(wordEditable() ? (header ? ['编辑页眉', 'Edit header'] : ['编辑页脚', 'Edit footer'])
            : (header ? ['页眉', 'Header'] : ['页脚', 'Footer'])));
        }
        let thumbs: ReturnType<typeof wordReaderThumbnails> | undefined;
        const pagesView = !flowMode ? mountDocumentPages(app, documentRoot, pageTools, pages, {
          initial: wordPage, signal: controller.signal, modeKey: savedWord + ':mode',
          papers: pages.map(page => ({
            width: parseFloat(page.style.inlineSize), height: parseFloat(page.style.minBlockSize), label: page.dataset.pageLabel,
          })),
          select: index => {
            const changed = wordPage !== index;
            wordPage = index;
            wordSection = pages[index - 1]?.dataset.section || undefined;
            localStorage.setItem(savedWord, String(index));
            wordWindow?.select(index);
            thumbs?.select(index);
            wordPageStatus.textContent = local(['第 ', 'Page ']) + index + ' / ' + pages.length;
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
            layoutWordTabs(pages[0]!);
          });
          observer.observe(pages[0]!);
          controller.signal.addEventListener('abort', () => observer.disconnect(), { once: true });
        }
        let count = 0;
        for (const paragraph of wordBodyText(list(word.blocks))) count += countWordText(paragraph);
        wordCountStatus.textContent = local(['正文词数 ', 'Body words ']) + count;
        openPage = pagesView?.jump;
        if (editable) refreshWordRulers = wordRulers(ruler, center, documentRoot, () => pages[wordPage - 1], () => {
          const id = text(wordTarget.paragraph?.id);
          if (!wordEditable() || wordTarget.table || !id) return undefined;
          const format = obj(wordTarget.paragraph?.paragraphFormat);
          const rtl = format.bidi === true;
          return {
            direction: rtl ? 'rtl' : 'ltr', base: number(rtl ? format.startIndent ?? format.rightIndent : format.startIndent ?? format.leftIndent),
            value: number(format.firstLineIndent) - number(format.hangingIndent),
            commit: value => command({ command: { kind: 'word.setParagraphFormat', paragraphId: id,
              paragraphFormat: value < 0 ? { hangingIndent: -value } : { firstLineIndent: value } } }),
          };
        }, { horizontal: local(['水平标尺', 'Horizontal ruler']), vertical: local(['垂直标尺', 'Vertical ruler']),
          indent: local(['首行缩进', 'First line indent']) }, controller.signal);
        const bodyParagraphs = new Map<string, HTMLElement[]>();
        for (const node of documentRoot.querySelectorAll<HTMLElement>('[data-paragraph]')) {
          const id = node.dataset.paragraph!;
          if (node.closest('.word-page-story, .word-page-notes')) continue;
          const fragments = bodyParagraphs.get(id) ?? [];
          fragments.push(node);
          bodyParagraphs.set(id, fragments);
        }
        const stream = !editable && !flowMode ? wordPageWindow(pages, documentRoot, wordTypography,
          (resource, signal) => app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource }, signal),
          app.tr('retryDocumentPage'), controller.signal) : undefined;
        wordWindow = stream;
        stream?.select(wordPage);
        const fragmentAt = (id: string, offset = 0, end = false) => {
          const fragments = bodyParagraphs.get(id);
          return fragments?.find(node => offset < wordFragmentEnd(node) || end && offset === wordFragmentEnd(node)) ?? fragments?.at(-1);
        };
        const pageOf = (node?: HTMLElement) => stream?.pageOf(node) ?? (Number(node?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) || 1);
        const jumpToParagraph = (node: HTMLElement) => {
          pagesView?.jump(pageOf(node));
          revealWordOutline(node, documentRoot);
          node.scrollIntoView({ block: 'nearest' });
          selectWord(node);
        };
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
        jumpToWordRevision = ids => {
          const members = new Set(ids);
          const previous = documentRoot.querySelector('[data-word-revision-located]');
          previous?.removeAttribute('data-word-revision-located');
          const roots = stream?.roots() ?? [documentRoot];
          const marks = roots.flatMap(root => [...root.querySelectorAll<HTMLElement>('[data-word-revision]')])
            .filter(node => members.has(node.dataset.wordRevision ?? ''));
          const mark = marks.find(node => node.dataset.wordRevisionBadge === undefined) ?? marks[0];
          const paragraph = mark?.closest<HTMLElement>('[data-paragraph]');
          if (!mark || !paragraph) return undefined;
          jumpToParagraph(paragraph);
          mark.dataset.wordRevisionLocated = '';
          return mark;
        };
        const bookmarks = list(word.bookmarks).filter(item => bodyParagraphs.has(text(item.startParagraphId)));
        const jumpToBookmark = (bookmark: Fields) => {
          const source = fragmentAt(text(bookmark.startParagraphId), number(bookmark.startOffset));
          if (!source) return;
          const endBlock = fragmentAt(text(bookmark.endParagraphId), number(bookmark.endOffset), true);
          stream?.holdRange(pageOf(source), pageOf(endBlock ?? source));
          jumpToParagraph(source);
          const start = wordTextPoint(source, number(bookmark.startOffset));
          const end = endBlock ? wordTextPoint(endBlock, number(bookmark.endOffset)) : start;
          const range = window.document.createRange();
          range.setStart(start.node, start.offset);
          range.setEnd(end.node, end.offset);
          const selection = window.getSelection();
          selection?.removeAllRanges();
          selection?.addRange(range);
        };
        const outline = list(word.outline).flatMap(entry => {
          const node = bodyParagraphs.get(text(entry.paragraphId))?.[0];
          return node ? [{ entry, node }] : [];
        });
        const headings = element('div', 'word-navigation-headings');
        for (const { entry, node } of outline) {
          const row = navigationItem(text(entry.text), String(pageOf(node)), () => jumpToParagraph(node));
          row.dataset.wordHeading = text(entry.paragraphId);
          row.style.paddingInlineStart = Math.min(8, Math.max(0, number(entry.level))) * 8 + 4 + 'px';
          headings.append(row);
        }
        const namedBookmarks = bookmarks.filter(item => !text(item.name).startsWith('_'));
        if (namedBookmarks.length) headings.append(element('div', 'office-word-nav-caption', local(['书签', 'Bookmarks'])));
        for (const bookmark of namedBookmarks) {
          const row = navigationItem(text(bookmark.name), String(pageOf(fragmentAt(text(bookmark.startParagraphId), number(bookmark.startOffset)))), () => jumpToBookmark(bookmark));
          row.dataset.wordBookmark = text(bookmark.name);
          headings.append(row);
        }
        if (pagesView) {
          thumbs = wordReaderThumbnails(pages, () => stream?.roots() ?? pages, pagesView.jump,
            (page, label) => local(['缩略图  ', 'Thumbnail ']) + label + (label === String(page) ? '' : ' · ' + page),
            controller.signal, pictureUrl);
          thumbs.select(wordPage);
          const types = element('div', 'word-navigation-tabs');
          const show = (mode: typeof wordNavMode) => {
            wordNavMode = mode;
            headings.hidden = mode !== 'outline';
            thumbs!.rail.hidden = mode !== 'pages';
            outlineButton.setAttribute('aria-pressed', String(mode === 'outline'));
            pagesButton.setAttribute('aria-pressed', String(mode === 'pages'));
            localStorage.setItem(savedWord + ':nav-pane', mode);
          };
          const outlineButton = button(local(['标题', 'Headings']), () => show('outline'));
          const pagesButton = button(local(['缩略图', 'Thumbnails']), () => show('pages'));
          types.append(outlineButton, pagesButton);
          navContent.append(types, headings, thumbs.rail);
          show(!headings.childElementCount ? 'pages' : wordNavMode);
        } else navContent.append(headings);
        documentRoot.addEventListener('click', event => {
          if (event.target instanceof Element) {
            const hyperlink = event.target.closest<HTMLAnchorElement>('[data-word-bookmark-ref]');
            if (hyperlink) {
              event.preventDefault();
              const bookmark = bookmarks.find(bookmark => bookmark.name === hyperlink.dataset.wordBookmarkRef);
              if (bookmark) jumpToBookmark(bookmark);
              return;
            }
          }
          const link = event.target instanceof Element ? event.target.closest<HTMLAnchorElement>('a[data-word-note-ref], a[data-word-note-back]') : undefined;
          const target = link && noteTarget(link);
          if (!target) return;
          event.preventDefault();
          const page = pageOf(target);
          pagesView?.jump(page);
          revealWordOutline(target, documentRoot);
          target.scrollIntoView({ block: 'nearest' });
          target.focus({ preventScroll: true });
        }, { signal: controller.signal });
        if (wordViewport) {
          const anchored = fragmentAt(wordViewport.id, wordViewport.offset);
          if (anchored) {
            pagesView?.jump(pageOf(anchored));
            revealWordOutline(anchored, documentRoot);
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
          selectWord(picture || graphic || selected || undefined, undefined, retained);
          if (restoreWordSelection && retained && !picture && !graphic && selected) {
            const start = fragmentAt(paragraphId, retained.start);
            const end = fragmentAt(paragraphId, retained.end, true);
            if (start && end) {
              const first = wordTextPoint(start, retained.start);
              const last = wordTextPoint(end, retained.end);
              pagesView?.jump(pageOf(start));
              start.scrollIntoView({ block: 'nearest' });
              window.getSelection()?.setBaseAndExtent(first.node, first.offset, last.node, last.offset);
            }
          }
        }
        if (wordEditable() && wordHistorySelection) {
          const history = wordHistorySelection;
          const start = fragmentAt(history.start.paragraphId, history.start.offset);
          const end = fragmentAt(history.end.paragraphId, history.end.offset, true);
          if (start && end) {
            const first = wordTextPoint(start, history.start.offset);
            const last = wordTextPoint(end, history.end.offset);
            const [anchor, focus] = history.backward ? [last,first] : [first,last];
            pagesView?.jump(pageOf(history.backward ? end : start));
            const owner = history.backward ? end : start;
            owner.focus({ preventScroll: true });
            owner.scrollIntoView({ block: 'nearest' });
            window.getSelection()?.setBaseAndExtent(anchor.node,anchor.offset,focus.node,focus.offset);
            selectWord(owner,window.getSelection());
          }
        }
        wordHistorySelection = undefined;
        restoreWordSelection = false;
        break;
      }
      case 'xlsx': {
        const revision = document.revision;
        const sheetModeStorage = savedSheet + (editable ? ':edit' : ':read');
        const savedIndex = localStorage.getItem(sheetModeStorage) ?? localStorage.getItem(savedSheet);
        const source: Parameters<typeof createSheetCompanion>[3] = {
          sheets: sheets() as unknown as Parameters<typeof mountSheetView>[3]['sheets'],
          referenceMode: obj(obj(snapshot.workbook).calculation).referenceMode === 'R1C1' ? 'R1C1' as const : 'A1' as const,
          definedNames: list(obj(snapshot.workbook).definedNames) as unknown as Parameters<typeof mountSheetView>[3]['definedNames'],
          customViews: list(obj(snapshot.workbook).customWorkbookViews) as unknown as Parameters<typeof mountSheetView>[3]['customViews'],
          signal: controller.signal, revision, current: () => sheet, picture: pic, pictureUrl,
          comparisonChanged: () => sheetView?.refreshComparison(),
          read: async (fields, signal) => {
            const reply = await get(fields, signal);
            if (controller.signal.aborted || reply.document.revision !== revision) {
              throw new DOMException('The worksheet projection is no longer current.', 'AbortError');
            }
            return reply.content;
          },
        };
        const tabCommands = editable && obj(obj(snapshot.workbook).protection).lockStructure !== true ? {
          move:(sheetId: string,position: number) => tools.dispatch({ kind:'workbook.moveSheet',sheetId,position }),
          rename:(sheetId: string,name: string) => tools.dispatch({ kind:'workbook.renameSheet',sheetId,name }),
        } : undefined;
        let companion: ReturnType<typeof createSheetCompanion> | undefined;
        sheetView = mountSheetView(app, documentRoot, pageTools, {
          ...source, retainDrawing:sheetDrawingRestore, companion: mode => companion?.open(mode), compareTo: own => companion?.compareTo(own),
          initial: savedIndex === null ? number(list(obj(snapshot.workbook).views)[0]?.activeTab) || 0 : Number(savedIndex),
          statusTools: sheetStatusTools, ...(editable ? { numberFormat: editSheetCellFormat } : {}),
          editable: document.mode === 'edit', signal: controller.signal,
          storage: savedSheet, select: index => {
            sheet = index;
            localStorage.setItem(savedSheet, String(index));
            localStorage.setItem(sheetModeStorage, String(index));
            companion?.primaryChanged();
            renderInspector();
          },
          commit: setCell,
          downloadAttachment: downloadSheetAttachment,
          ...(editable ? {
            copyNative:sheetClipboard.copy, cutNative:sheetClipboard.cut, pasteNative:() => sheetClipboard.paste('all'),
            clearCells:selection => clearSheetSelection(tools,selection),
            quickFormat:selection => sheetQuickFormat(tools,selection,sheetProtection(selection.sheet)),
            cellMenu:(anchor,cell,selection) => {
              const reference = documentReferenceAt(cell);
              sheetCellMenu(tools,anchor,selection,sheetProtection(selection.sheet),sheetClipboard,
                () => editSheetCellFormat(cell,selection),reference ? {
                  label:app.tr('addToConversation'),icon:'link',run:() => app.act(() => addDocumentReference(reference)),
                } : undefined);
            },
            painter:{ active:() => Boolean(sheetPainter), cancel:() => setSheetPainter(), apply:applySheetPainter },
            transfer:transferSheetRange,
            fill:gestureSheetFill,
          } : {}),
          commitValue: (sheetId, cell, value) => applyCommand({ command: { kind: 'sheet.setCell', sheet: sheetId, cell, value } }),
          selected: value => { sheetTarget = value; scheduleRibbon() },
          traces: editable ? sheetTraces : [],
          openLocalLink: path => app.openPath(path, tab.workspaceId, undefined, tab),
          openAnnotation: (anchor, sheetId, cell) => showSheetAnnotations(anchor, 'view', { sheet: sheetId, cell }),
          drawing: value => {
            if (selectedDrawing === value) return;
            selectedDrawing = value;
            if (value) {
              syncRibbon();
              officeRibbon.activate('drawing');
            } else scheduleRibbon();
          },
          ...(editable ? { axisCommand: command => tools.dispatch(command) } : {}),
          tabCommands,
          ...(tabCommands ? { sheetTools: (anchor, item) => {
            if (!item) {
              app.form(anchor, [{ id: 'name', label: local(['工作表名', 'Sheet name']), value: 'Sheet' + (sheets().length + 1) }],
                values => tools.dispatch({ kind: 'workbook.addSheet', name: values.name }));
              return;
            }
            const order = sheets();
            const position = order.findIndex(entry=>entry.id===item.id);
            const move = (next: number) => app.act(() => tabCommands.move(item.id,next));
            app.popups.menu(anchor, [
              { label: local(['向左移动工作表','Move sheet left']), icon:'arrow-left', disabled:position<=0,
                run:()=>move(position-1) },
              { label: local(['向右移动工作表','Move sheet right']), icon:'arrow-right', disabled:position<0 || position>=order.length-1,
                run:()=>move(position+1) },
              { label: local(['工作表标签颜色','Sheet tab color']), icon:'palette', run:()=>app.form(anchor,[
                {id:'color',label:local(['标签颜色','Tab color']),type:'color',value:'#'+(item.tabColorRgb?.slice(2) ?? '53869f')},
              ],values => tools.dispatch({kind:'sheet.setTabColor',sheetId:item.id,rgb:'FF'+values.color?.slice(1)})) },
              { label: local(['清除标签颜色','Clear tab color']), icon:'eraser', disabled:!item.tabColorRgb,
                run:()=>command({command:{kind:'sheet.setTabColor',sheetId:item.id,rgb:null}}) },
              { label: app.tr('rename'), icon: 'pencil', run: () => app.form(anchor, [{ id: 'name', label: app.tr('name'), value: item.name }],
                values => tabCommands.rename(item.id,values.name ?? '')) },
              { label: local(['复制工作表', 'Duplicate sheet']), icon: 'copy', run: () => app.form(anchor, [{ id: 'name', label: app.tr('name'), value: item.name.slice(0, 26) + ' (2)' }],
                values => tools.dispatch({ kind: 'workbook.copySheet', sheetId: item.id, name: values.name })) },
              { label: local(['复制到其他工作簿', 'Copy to another workbook']), icon: 'files', run: () => copySheetToWorkbook(item.id) },
              { label: local(['隐藏工作表', 'Hide sheet']), icon: 'eye-off',
                disabled: sheets().filter(entry => entry.state !== 'hidden' && entry.state !== 'veryHidden').length <= 1,
                run: () => command({ command: { kind: 'workbook.setSheetState', sheetId: item.id, state: 'hidden' } }) },
              { label: local(['删除工作表', 'Delete sheet']), icon: 'trash-2', danger: true, disabled: sheets().length <= 1, run: () => command({ command: { kind: 'workbook.deleteSheet', sheetId: item.id } }) },
            ]);
          } } : {}),
        });
        if (sheetHistoryAnchor) {
          sheetView.restoreSelection(sheetHistoryAnchor);
          sheetHistoryAnchor = undefined;
        }
        sheetDrawingRestore = undefined;
        sheetView.setPainter(Boolean(sheetPainter));
        if (restoreSheetFocus) sheetView.focus();
        companion = createSheetCompanion(app,center,savedSheet + ':companion',source);
        break;
      }
      case 'pptx': {
        if (editable) documentRoot.removeAttribute('role');
        else documentRoot.setAttribute('role', 'document');
        documentRoot.setAttribute('aria-label', document.name);
        const { revision, astRevision } = document;
        const base = obj(snapshot.presentation);
        if (editable && slideMasterSelection) {
          mountSlideMasterView(app, base, navContent, documentRoot, slideMasterSelection,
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
        select.append(...slides.map((item, index) => new Option(String(index + 1) + ' ' + slideTitle(item), String(index + 1))));
        const pages = slides.map(item => slideCanvas(base, item, true));
        if (editable) updateSlideRulers = mountSlideRulers(app, ruler, center, documentRoot, () => pages[slide], size,
          () => shapeIds, controller.signal);
        let syncThumbnailSelection: ((index: number) => void) | undefined;
        const pagesView = mountDocumentPages(app, documentRoot, pageTools, pages, {
          initial: slide + 1, signal: controller.signal, modeKey: savedSlide + (editable ? ':edit-mode' : ':mode'), defaultMode: editable ? 'single' : 'continuous',
          populate: (index, signal) => renderSlidePage(base, slides[index - 1]!, false, pages[index - 1]!, signal, revision, astRevision),
          cancelObsoletePages: !editable,
          rememberSlideViewport: true,
          slideSize: { width: (number(size.width) || 12_192_000) / 9525, height: (number(size.height) || 6_858_000) / 9525 },
          select: index => {
            const changed = slide !== index - 1;
            slide = index - 1;
            updateSlideRulers?.();
            select.value = String(index);
            localStorage.setItem(savedSlide, String(slide));
            for (const item of navContent.querySelectorAll<HTMLElement>('[data-slide-number]')) {
              if (Number(item.dataset.slideNumber) === index) item.setAttribute('aria-current', 'page');
              else item.removeAttribute('aria-current');
            }
            if (changed) {
              syncThumbnailSelection?.(index);
              closeSlideTools?.();
              closeSlideCrop?.();
              selectSlideSection(undefined);
              if (slidePathTarget) setSlidePathTarget();
              shapeIds = [];
              activeSlideAnimation = undefined;
              if (editable) localStorage.removeItem(slideSelectionKey);
              slideTextRange = undefined;
              paintSlideTextRange();
              slideCell = undefined;
              for (const node of documentRoot.querySelectorAll('.office-active-object')) node.classList.remove('office-active-object');
              renderSlideNotes();
              scheduleRibbon();
            }
          },
        });
        select.addEventListener('change', () => pagesView.jump(Number(select.value)));
        pageTools.append(select);
        const slidePageView = pageTools.querySelectorAll('.page-mode-controls, .slide-zoom-controls');
        if (editable) {
          slideEditPageView.append(...slidePageView);
          slideStatusTools.append(...pageTools.querySelectorAll(':scope > .page-controls'), slideEditPageView, slideEditMore);
        } else slideReadPageView.append(...slidePageView, select);
        openPage = pagesView.jump;
        slideViewport = { mode: document.mode, remember: pagesView.rememberViewport };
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
        syncThumbnailSelection = mountSlideNavigation(app, navigation, navContent, base, {
          key: savedSlide, current: () => slide, signal: controller.signal,
          jump: index => { selectSlideSection(undefined); pagesView.jump(index) },
          ...(editable ? { activeSection: () => slideSection, selectSection: selectSlideSection,
            edit: {
              selection: slidePageSelection, present: () => presentSlides('current'),
              apply: (commands: Fields[]) => applyCommand({
                command: commands.length === 1 ? commands[0] : { kind: 'document.batch', commands },
              }),
            },
          } : {}),
          ...(editable ? { move: (slideId: string, position: number) => command({ command: { kind: 'presentation.moveSlide', slideId, position } }) } : {}),
          thumbnail: item => {
            const paper = slideCanvas(base, item, true);
            return { paper, render: signal => renderSlidePage(base, item, true, paper, signal, revision, astRevision) };
          },
        });
        renderSlideNotes();
        break;
      }
      case 'pdf': {
        pdfViewLanguage = app.language;
        const viewerRevision = document.revision;
        const viewerAstRevision = obj(snapshot.astRevision);
        renderPdfLayers(editable);
        mountPdfAttachments(pdfAttachments,list(snapshot.attachments),obj(obj(snapshot.catalogResources).collection),
          (filename,resource)=>app.act(async () => {
            const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource, revision:viewerRevision }, controller.signal);
            controller.signal.throwIfAborted();
            const bytes = Uint8Array.from(atob(asset.base64), character => character.charCodeAt(0));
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
        pdfReader = mountPdfReader(app, documentRoot, pageTools, {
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
              if (page === pdf) { refreshPdfSelection(page,projection); scheduleRibbon() }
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
                showPdfEmbeddedFont(tools,file,draft,target,source,measurePdfReplacement,{signal,restore});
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
  }
  function wordViewportAnchor(): WordViewportAnchor | undefined {
    const viewport = documentRoot.getBoundingClientRect();
    for (const paragraph of documentRoot.querySelectorAll<HTMLElement>('[data-paragraph]')) {
      if (paragraph.closest('[hidden], [data-word-repeated-header], .word-page-story, .word-page-notes')) continue;
      const box = paragraph.getBoundingClientRect();
      if (!box.height || box.bottom <= viewport.top + 8 || box.top >= viewport.bottom) continue;
      const id = paragraph.dataset.paragraph;
      if (id) return { id, offset: wordFragmentStart(paragraph), top: box.top - viewport.top };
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
    const previousSearch = pdfSearch;
    pdfRestoreLocation = pdfReader.location();
    pdfReselect = pdfTarget;
    delete mode.dataset.selected;
    find.placeholder = app.tr('search');
    find.setAttribute('aria-label',find.placeholder);
    updateIconButton(quickSave,app.tr('save'),'save');
    updateIconButton(undo,app.tr('undo'),'undo-2');
    updateIconButton(redo,app.tr('redo'),'redo-2');
    updateIconButton(pdfPreviousMatch,local(['上一处匹配','Previous match']),'chevron-left');
    updateIconButton(pdfNextMatch,local(['下一处匹配','Next match']),'chevron-right');
    updateIconButton(clearPdfFindButton,local(['清除 PDF 查找','Clear PDF search']),'x');
    updateIconButton(pdfBookmarksButton,local(['书签导航','Bookmark navigation']),'book-open');
    for (const {control,caption,glyph} of pdfNavigationButtons) updateIconButton(control,local(caption),glyph);
    pdfNavigationGrip.setAttribute('aria-label',local(['调整 PDF 导航窗格宽度','Resize PDF navigation pane']));
    controls();
    content();
    if (previousSearch) {
      pdfSearch = previousSearch;
      pdfFindNavigation.hidden = false;
      pdfReader?.searchMatches(previousSearch.matches,previousSearch.index);
      if (previousSearch.index >= 0) labelPdfMatch(previousSearch,previousSearch.index);
    }
  }
  const pdfLanguageObserver = new MutationObserver(relabelPdfView);
  pdfLanguageObserver.observe(window.document.documentElement,{attributes:true,attributeFilter:['lang']});
  viewEvents.signal.addEventListener('abort',()=>pdfLanguageObserver.disconnect(),{once:true});

  async function load(preservePdfTextDraft = false): Promise<void> {
    if (disposed) return;
    const generation = ++sequence;
    loadController?.abort();
    const controller = new AbortController();
    loadController = controller;
    busy = true;
    try {
      if (!document) await officePendingPanels.get(app)?.get(id);
      if (disposed || controller.signal.aborted) return;
      const merge = document?.format === 'docx' ? wordMailMerge?.request() : undefined;
      const fetched = await get(merge ? { view: 'word-mail-merge-preview', ...merge } : undefined, controller.signal);
      const value = document ? fetched : await validateOfficeDraft(fetched, controller.signal);
      if (!value || disposed || controller.signal.aborted || generation !== sequence) return;
      if (preservePdfTextDraft && value.document.format === 'pdf' && pdfReader?.hasTextEdit()) return;
      if (document?.format === 'xlsx' && value.document.revision < document.revision) return;
      if (value.document.format === 'pptx' && value.document.revision < Number(documentRoot.dataset.currentDocumentRevision ?? -1)) {
        retrySlidePreview();
        return;
      }
      const changed = document?.revision !== value.document.revision
        || value.document.format === 'pptx' && value.content.revision !== snapshot.revision;
      if (value.document.format === 'docx' && (changed || !wordTypography)) {
        const typography = await readWordTypography(list(obj(value.content.word).fonts), resource =>
          app.api<{ base64: string }>('document.resource', { ...scope, resource },controller.signal));
        if (disposed || controller.signal.aborted || generation !== sequence) return;
        for (const face of wordTypography?.faces ?? []) window.document.fonts.delete(face);
        for (const face of typography.faces) window.document.fonts.add(face);
        wordTypography = typography;
      }
      if (value.document.format === 'pptx') {
        const typography = changed || !slideTypography
          ? await readSlideTypography(list(obj(value.content.presentation).embeddedFonts), resource =>
            app.api<{ base64: string }>('document.resource', { ...scope, resource, revision: value.document.revision }, controller.signal))
          : undefined;
        const latest = await app.api<View>('document.status', scope, controller.signal);
        if (disposed || controller.signal.aborted || generation !== sequence) return;
        observeSlideRevision(latest);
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
      if (changed) { pictures.clear(); pictureVariants.clear(); resetSlideMedia() }
      const canvasFocus = value.document.format === 'pptx' && window.document.activeElement instanceof HTMLElement
        && documentRoot.contains(window.document.activeElement) ? window.document.activeElement.dataset : undefined;
      if (value.document.format === 'pptx') {
        const current = text(currentSlide().id);
        const index = list(obj(value.content.presentation).slides).findIndex(item => item.id === current);
        if (index >= 0) slide = index;
        if (!document && value.document.mode === 'edit') {
          try {
            const selected = obj(JSON.parse(localStorage.getItem(slideSelectionKey) ?? '{}'));
            const target = list(obj(value.content.presentation).slides)[slide];
            if (target && selected.slideId === target.id && Array.isArray(selected.ids)) {
              const available = new Set(slideTargets(list(target.elements)).map(({ shape }) => text(shape.id)));
              shapeIds = selected.ids.filter((id: unknown): id is string => typeof id === 'string' && available.has(id));
              if (shapeIds.length === 1) slideCell = text(selected.cell) || undefined;
            }
          } catch { /* Ignore a damaged selection record. */ }
        }
      }
      if (!document && value.document.format === 'docx') {
        wordHistorySelection = recoverWordRange(value.document.revision);
        if (!wordLayoutPreference) {
          const sourceView = obj(obj(obj(value.content.word).settings).view).mode;
          if (sourceView === 'web' || sourceView === 'outline') wordLayout = sourceView;
        }
      }
      document = value.document;
      snapshot = value.content;
      if (document.format === 'pptx') {
        observeSlideRevision(document);
        documentRoot.dataset.previewDocumentRevision = String(document.revision);
        if (document.astRevision !== undefined) documentRoot.dataset.previewAstRevision = String(document.astRevision);
        cancelSlidePreviewRetry();
      }
      if (document.format === 'docx' && wordReview.mode !== 'markup' && !list(obj(snapshot.word).revisions).length) {
        wordReview.setMode('markup');
      }
      if (document.format === 'pdf' && pdfTarget.annotation) {
        const annotation = list(snapshot.annotationIndex).find(item => item.id === pdfTarget.annotation?.id);
        if (annotation) pdfTarget = { ...pdfTarget, annotation };
        else pdfTarget = { page: pdf };
      }
      const restored=document.format==='pdf'?pdfTabViews.get(tab):undefined;
      if(restored)pdfTabViews.delete(tab);
      const sameTab=restored && restored.id===id && restored.mode===document.mode;
      const sameRevision=sameTab && restored.revision===document.revision;
      if(sameTab){
        restoredPdfRibbon=restored.ribbon;
        if(sameRevision)pdfRestoreLocation=restored.location;
        if(sameRevision)pdf=pdfRestoreLocation?.page??restored.target.page;
        pdfFilling=restored.filling;
        pdfReadNavigation=restored.section;
        pdfTarget=sameRevision && restored.target.page===pdf?restored.target:{page:pdf};
      }
      controls(); content();
      if(sameTab){
        find.value=restored.pane.query;
        pdfSearch=sameRevision?restored.search:undefined;
        pdfResults.restore(restored.pane,pdfSearch);
        const rerun=!sameRevision && restored.search ? restored.search : restored.pendingMatch;
        if(!pdfSearch && rerun && rerun.query===restored.pane.query.trim() && !restored.pane.hidden){
          pendingPdfMatch={query:rerun.query,index:rerun.index};
          const serial=++searchTick;
          const result=await readPdfMatches(rerun.query,serial,controller.signal);
          if(disposed || controller.signal.aborted || serial!==searchTick)return;
          pendingPdfMatch=undefined;
          if(result)result.index=Math.min(result.matches.length-1,rerun.index);
        }
        if(pdfSearch){
          pdfFindNavigation.hidden=false;
          pdfNextMatch.disabled=pdfPreviousMatch.disabled=pdfSearch.matches.length<2;
          pdfReader?.searchMatches(pdfSearch.matches,pdfSearch.index);
          if(pdfSearch.index>=0)labelPdfMatch(pdfSearch,pdfSearch.index);
          else pdfFindCount.textContent=String(pdfSearch.matches.length);
        }
      }
      revealDocumentReference();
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
        busy = false;
        relabelPdfView();
        if ((watchSlideAfterLoad || sourcePending) && !disposed) {
          watchSlideAfterLoad = false;
          app.act(watch);
        }
      }
    }
  }
  const watch = async () => {
    if (disposed || !document || checking) return;
    const editingInput = () => {
      const active = window.document.activeElement;
      // Restoring focus after undo or Tab must not pin an unedited widget to
      // an old AST revision when another editor publishes a new value.
      if (document?.format === 'pdf' && active && !pdfReader?.hasTextEdit() && pdfReader?.canRefreshWidget(active)) return false;
      return Boolean(pdfReader?.hasTextEdit() || active instanceof HTMLElement && host.contains(active)
        && (active.matches('.document-inline-input, .office-properties :is(input, textarea, select)')
          || documentRoot.contains(active) && (active.isContentEditable || active.matches('input,textarea,select'))));
    };
    if (editingInput() && !sourcePending) return;
    if (busy) {
      if (document.format === 'pptx') watchSlideAfterLoad = true;
      return;
    }
    const checkSource = sourcePending;
    sourcePending = false;
    checking = true;
    try {
      await pendingMutation;
      if (disposed) return;
      const keepDraft = editingInput();
      const state = await app.api<View>('document.status', { ...scope, checkSource, keepDraft });
      if (disposed) return;
      if (checkSource) {
        sourceDeferred = keepDraft && state.sourceState === 'changed';
        const message = state.sourceState === 'missing' ? app.tr('fileMissingOnDisk')
          : state.sourceState === 'changed' ? app.tr('fileChangedOnDisk') : '';
        sourceStatus.hidden = !message;
        sourceStatus.title = sourceStatus.textContent = message;
      }
      if (keepDraft || editingInput()) return;
      if (busy) {
        if (document.format === 'pptx') watchSlideAfterLoad = true;
        return;
      }
      if (state.revision < document.revision) return;
      observeSlideRevision(state);
      if (state.format==='xlsx') paintSheetPeerStatus(state);
      if (state.revision !== document.revision || state.astRevision !== document.astRevision && state.astRevision !== undefined) {
        if (state.cursor !== document.cursor) {
          if (document.format === 'docx') wordSelectionHistory.clear();
          if (document.format === 'xlsx') sheetHistory.clear();
          if (document.format === 'pptx') slideSelectionHistory.clear();
          if (document.format === 'pdf') pdfSelectionHistory.clear();
        }
        await load(true);
      } else revealDocumentReference();
    } catch (error) {
      if (disposed) return;
      if (document.format !== 'pptx') throw error;
      retrySlidePreview();
    } finally {
      checking = false;
      if (sourcePending && !busy && !disposed) app.act(watch);
    }
  };
  host.addEventListener('focusout', () => {
    if (document?.format==='pdf' && pdfViewLanguage!==app.language) queueMicrotask(relabelPdfView);
    if (sourceDeferred) {
      sourcePending = true;
      sourceDeferred = false;
      queueMicrotask(() => app.act(watch));
    }
  });
  app.act(load);
  const flushPdfEdits = async () => {
    await pdfReader?.commitTextEdit();
    await pendingMutation;
  };
  return {
    key: '', update: () => app.act(watch),
    refreshFiles: async paths => {
      if (!observedPath || !paths.has(observedPath)) return;
      sourcePending = true;
      await watch();
    },
    get flushEdits() { return document?.format === 'pdf' ? flushPdfEdits : undefined },
    dispose: () => {
      slideViewport?.remember();
      if(document?.format==='pdf' && pdfReader){
        pdfTabViews.set(tab,{id,revision:document.revision,mode:document.mode,ribbon:officeRibbon.selectedTab,target:pdfTarget,location:pdfReader.location(),
          section:pdfReadNavigation,filling:pdfFilling,pane:pdfResults.state(),search:pdfSearch,pendingMatch:pendingPdfMatch});
      }
      closeSlideViewOptions?.();
      const editingWord = document?.format === 'docx' && wordEditable();
      const editingSheet = document?.format === 'xlsx' && document.mode === 'edit';
      const editingPresentation = document?.format === 'pptx' && document.mode === 'edit';
      if (editingWord || editingSheet || editingPresentation) {
        if (editingWord && document) rememberWordRange(document.revision,currentWordRange());
        if (editingSheet) sheetView?.remember();
        commitInput();
        const pending = Promise.resolve().then(() => pendingMutation);
        const documents = officePendingPanels.get(app) ?? new Map<string,Promise<void>>();
        officePendingPanels.set(app,documents);
        documents.set(id,pending);
        void pending.then(() => { if (documents.get(id) === pending) documents.delete(id) });
      }
      disposed = true;
      app.observeFiles(host, []);
      cancelSlidePreviewRetry();
      loadController?.abort();
      wordPair.stop();
      closeWordFormatBar?.();
      closeWordPictureCrop(false);
      wordCopySelection.clear();
      wordAssistance.dispose();
      viewEvents.abort();
      if (rtdFeed.current()) void get({ view: 'rtd-feed', payload: null, connection: rtdConnection }).catch(() => undefined);
      wordSearchDialog?.close();
      sheetSearchDialog?.close();
      smartFillDialog?.close();
      request?.abort();
      pdfOcr?.dispose();
      pdfScan?.dispose();
      pdfComparison?.dispose();
      wordComparison?.dispose();
      cancelAnimationFrame(ribbonFrame);
      officeRibbon.dispose();
      slideshow?.close();
      if (printPreview && !detachPdfOutput(printPreview)) printPreview.close();
      for (const face of wordTypography?.faces ?? []) window.document.fonts.delete(face);
      for (const face of slideTypography?.faces ?? []) window.document.fonts.delete(face);
      pictures.clear();
      pictureVariants.clear();
      resetSlideMedia();
    },
  };
}
