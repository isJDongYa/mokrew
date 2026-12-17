import { pictureExportNames } from '@mokrew/document/drawing/pptx-picture-export';
import { pptxAdvanceClock, pptxCueStart } from '@mokrew/document/drawing/pptx-timeline';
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
import { diagnosticMessage } from '@mokrew/contracts/diagnostics';
import type { DocumentEntry } from '@mokrew/growth.documents/documents';
import { toolOwnerArgs } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, cursor, element, icon, input, updateIconButton, type MenuAction } from './dom.js';
import { invoke } from './panels.js';
import { confirmPresentationReplace, pptxFileActions, recentPresentations, rememberPresentation } from './pptx-file-actions.js';
import { openPathPicker } from './path-picker.js';
import { openSlidePictureCompression } from './slide-picture-compression.js';
import { openSlideMediaTrim } from './slide-media-trim.js';
import { createOfficeRibbon, OfficeTools, officeLabel, officeGroupTrigger } from './office-ribbon.js';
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
import { composeSlideComment, mountSlideCommentMarkers, mountSlideComments, slideComments } from './slide-comments.js';
import type { SlideCommentTarget } from './slide-comments.js';
import { openWorkbookSourceCompatibility } from './workbook-source-compatibility.js';
import type { SheetAuditAction } from './office-sheet.js';
import { slideNotes, slidesRibbon } from './office-slides.js';
import type { SlideContextControls } from './office-slides.js';
import { openSlideImportPicker } from './slide-insert-pickers.js';
import { pickSlidePixel, slidePaletteCss } from './slide-color-picker.js';
import type { SlideColor } from './slide-color-picker.js';
import { openSlideCompanion, openSlideSorter } from './slide-workbench-views.js';
import { playSlideTransition, previewUsesPreviousSlide } from './slide-transition-player.js';
import { slideShowNavigation, slideShowPause } from './slide-show-navigation.js';
import { slideShowSource, type SlideShowSource } from './slide-show-source.js';
import { slideShowHistory, resumeSlideMedia } from './slide-show-history.js';
import type { SlideMediaPosition } from './slide-show-history.js';
import { playSlideEffect, previewSlideAnimations, slideAnimationMediaBookmark, slideAnimationTargets, slideEffectDuration, supportedSlideEffect } from './slide-animation-playback.js';
import { mountSlideAnimationMarkers, mountSlideAnimationPane } from './slide-animation-pane.js';
import { drawSlideMotion, mountSlideMotionPath } from './slide-motion-path.js';
import { createSlideEditorMediaControls, mountSlideMediaPlayback, observeSlideMediaBookmark, slideMediaReady, slideShowAudio, mountSlideFade } from './office-slide-media.js';
import { mountSlidePathPoints } from './slide-path-point-controls.js';
import type { SlidePathFocus } from './slide-path-point-controls.js';
import { openSlideShapeMerge } from './slide-shape-merge.js';
import type { SlideMergeOperation, SlideMergePreview } from './slide-shape-merge.js';
import { isSlideLineShape, mountSlideConnectorHandles } from './slide-connector-controls.js';
import { openSlideQualityReview } from './slide-quality-review.js';
import { clearsFinal, compareSlideText, finalCommand, finalPresentation } from './slide-local-review.js';
import { openSlideRecording } from './slide-recording.js';
import { openSlideCountdown, showTimer } from './slide-show-timer.js';
import { slideDisplayPicker, mountSlideshowChrome } from './slide-show-controls.js';
import { mountSlidePresenter, selectSlideAudience } from './slide-presenter.js';
import type { SlideAudience } from './slide-presenter.js';
import { mountSlideInk, openSlideInkBrush, renderSlideInk, slideInkCommand, slideInkHit } from './slide-ink.js';
import type { SlideInkBrush } from './slide-ink.js';
import { playSlideLaserRecording, showPens } from './slide-show-ink.js';
import { openSlideCapture, showSlideOcr } from './slide-capture.js';
import { slideReadingText, slideSpelling } from './slide-review.js';
import { planVideo } from './slide-video-scene.js';
import { exportSlideVideo } from './slide-video.js';
import { openSlideTimingInspection } from './slide-timing-inspection.js';
import { mountSlideAdjustmentHandles, mountSlideCanvasHover, mountSlideCanvasSelection, mountSlideCanvasTouch, mountSlideDrawingTool, mountSlideGeometry, mountSlideReadingOrder, mountSlideResizeHandles, slideGroupTarget, slideParentGroup, slideSelectionRoots, slideSurfaceDeactivated, slideTargets } from './slide-canvas-controls.js';
import { mountSlideSelectionFrame } from './slide-selection-transform.js';
import { mountSlideObjectList } from './slide-object-list.js';
import { mountSlideDiagramPane, slideDiagramNodes } from './slide-diagram-pane.js';
import { mountSlideFreeform } from './slide-freeform.js';
import type { SlideDrawingTool, SlideInspector } from './slide-canvas-controls.js';
import { mountSlideGrid, mountSlideGuides, mountSlideKeyboardNudge, mountSlideMove, mountSlideRotate } from './slide-canvas-geometry.js';
import { pptxShowOrder } from '@mokrew/document/drawing/pptx-show';
import { pptxPlaceholderContent } from '@mokrew/document/drawing/pptx-placeholders';
import { openSlideContentPicker, slideContentInsertions } from './slide-insert-pickers.js';
import { rememberSlideDrawingPreset } from './slide-shape-picker.js';
import { openSlideChartData } from './slide-chart-data.js';
import { slideDrawingTransform, slidePreviewFrame } from './slide-canvas-coordinates.js';
import { mountSlideTableResize, slideTableResizeCommand, slideTableResizeMinimum } from './slide-table-resize.js';
import { mountSlideTableRange, paintSlideTableRange, slideTableRange, slideTableRangeCopy } from './slide-table-selection.js';
import { mountSlideTableTool, type SlideTableTool, type TablePen } from './slide-table-tools.js';
import { mountSlideChartControls } from './slide-chart-controls.js';
import { chartElementKey, type ChartElement } from './slide-chart-scene.js';
import { openSlideChartTool, type SlideChartTool } from './slide-chart-tools.js';
import { startSlidePictureCrop } from './slide-picture-crop.js';
import { mountSlideRulers } from './slide-ruler.js';
import { confirmSlideTextFit } from './slide-text-fit-confirm.js';
import { configureSlideTextBox, fitSlideTextBox, observeSlideTextLayout, slideNumberLabel } from './slide-text-layout.js';
import { copySlideTextRange, editSlideInline, formatSlideTextSelection, replaceSlideText, sameSlideTextFormatting, slideAuthoredParagraphs, slideCharacterEdits, slideEditableParagraphs, slideInlineSelection, slideRunIsProtected,
  slideTextNeedsNativeEdit, type SlideInlineDraft, type SlideInlineEditor, type SlideTextEntry } from './slide-inline-text.js';
import { readSlideClipboardText, slideClipboardInsertion, slidePasteModes, writeSlideClipboardText } from './slide-clipboard-text.js';
import type { SlidePasteMode } from './slide-clipboard-text.js';
import { openSlidePasteOptions, readSlideClipboard, writeSlideNativeClipboard, type SlideClipboardData } from './slide-clipboard.js';
import { failedSlideTexts, slideTextDraftsFor, type FailedSlideText, type SlideTextAddress, type SlideTextBoxBounds } from './slide-text-drafts.js';
import { prepareSlideTabs, type SlideTabLayout } from './slide-tabs.js';
import { mountSlideStrokeHitArea, slideBackgroundPattern, slideShapeGeometry } from './slide-shape-geometry.js';
import { slideWordArt } from './slide-word-art.js';
import { slideVmlClipRegion } from './slide-vml-clip.js';
import { paintSlideText, waitForSlideTextPaint } from './slide-text-paint.js';
import { mountSlideTextScene, paintSlideTextEffects } from './slide-text-effects.js';
import { renderSlidePictureEffects, slidePictureNeedsRaster } from './slide-picture-effects.js';
import { mountPptxDrawing3d } from './pptx-drawing-3d.js';
import { mountPptxDrawingShapeEffects, mountPptxPictureShapeEffects } from './pptx-picture-shape-effects.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { exportSlideObjectImage, slidePictureResources, slideSvgFile } from './slide-picture-resources.js';
import { openPresentationOutput, presentationOutputBase64 } from './pptx-publish.js';
import { openPresentationAssembly } from './pptx-assembly.js';
import { openPresentationCompression } from './pptx-compress-presentation.js';
import { openSlideDeliveryCopy } from './pptx-delivery-copy.js';
import { openPptxDependencyBundle, packagePresentation } from './pptx-dependency-bundle.js';
import { openPageImages } from './pptx-page-images.js';
import { openPictureAdjustment, type AdjustmentMode } from './pptx-picture-adjustment.js';
import { openPptxPictureBackgroundPreview } from './pptx-picture-background.js';
import { decodePictureData, pictureBitmap } from './pptx-picture-batch.js';
import { openPictureCarousel } from './pptx-picture-carousel.js';
import { openPictureLayout } from './pptx-picture-layout.js';
import { picturePositions } from './pptx-picture-scope.js';
import type { PictureExportSettings } from './pptx-picture-batch.js';
import { slideSvgPaintTargets } from './slide-svg-paint.js';
import type { SlideSvgPaint } from './slide-svg-paint.js';
import { mountSlideNavigation, mountSlideNavigationWidth, slideRosterSignature, slideTitle } from './slide-navigation.js';
import type { SlideNavigation, SlideNavigationEdit, SlidePageSelection } from './slide-navigation.js';
import { mountSlideMasterView, slideMasterRibbon } from './slide-master-view.js';
import type { SlideMasterSelection } from './slide-master-view.js';
import { openSlideNotesPage, openSlidePrintPreview } from './slide-print-view.js';
import { showPdfProfileInspection } from './pdf-profile-inspection.js';
import { pdfProofableOutputIntent, showPdfOutputProof } from './pdf-output-proof.js';
import { showPdfProcessScreenProof } from './pdf-process-screen-proof.js';
import { showPdfCleanCopy } from './pdf-clean-copy.js';
import { openPdfFindReplace } from './pdf-find-replace.js';
import type { PdfReplacementMatch } from './pdf-find-replace.js';
import { showPdfFastWebCopy } from './pdf-fast-web-copy.js';
import { showPdfConformanceCopy } from './pdf-conformance-copy.js';
import { showPdfTextBlockLayout } from './pdf-text-block-layout.js';
import { showPdfResourceCleanup } from './pdf-resource-cleanup.js';
import type { PdfCleanCopyOptions } from './pdf-clean-copy.js';
import { showPdfRedactionPreview, showPdfRedactedCopy } from './office-pdf-redaction.js';
import type { PdfRedactionMark } from './office-pdf-redaction.js';
import { pdfRibbon } from './office-pdf.js';
import { showPdfSpecialAnnotations } from './office-pdf-catalog.js';
import { mountPdfAttachments } from './pdf-attachments.js';
import { showPdfPptxConversion } from './pdf-pptx-conversion.js';
import { showPdfDocxConversion } from './pdf-docx-conversion.js';
import { showPdfXlsxConversion } from './pdf-xlsx-conversion.js';
import { mountPdfPrintLayout, type PdfPrintSource } from './pdf-print-layout.js';
import { pdfObjectProperties } from './pdf-object-properties.js';
import { showPdfSignatures } from './pdf-signatures.js';
import { openPdfSigning } from './pdf-signing.js';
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
import { mountDocumentPages, type SlideViewport } from './document-pages.js';
import type { Panel } from './panels.js';
import { mountPdfReader, renderPdfPrintPage } from './pdf-reader.js';
import type { PdfViewLocation } from './pdf-reader.js';
import { mountPdfReview, pdfReviewAnnotations } from './pdf-review-panel.js';
import { createPdfOcrPanel, pdfPageRange } from './pdf-ocr-panel.js';
import type { PdfOcrBox, PdfOcrResult } from './pdf-ocr-panel.js';
import { createPdfScanPanel } from './pdf-scan-panel.js';
import type { ScanExport, ScanPrepared, ScanPreview } from './pdf-scan-panel.js';
import { openPdfComparison } from './pdf-compare-dialog.js';
import type { PdfComparison } from './pdf-compare-dialog.js';
import { openPdfScanComposer } from './pdf-scan-composer.js';
import { mountSheetView, type SheetGestureFill, type SheetRangeTransfer, type SheetViewAnchor } from './sheet-view.js';
import { createSheetCompanion } from './sheet-companion.js';
import type { SheetTrace } from './sheet-view.js';
import type { Workbench } from './web.js';
import { presentationSystemMenu } from './slide-mac-menu.js';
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
import { exportSlideBackgroundImage, placedPictureUrl, paintSlideBackground, slidePaintCss, waitForSlideBackgrounds } from './slide-background.js';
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
  const alignment = paragraph.fontAlignment;
  if (alignment==='t'||alignment==='ctr'||alignment==='b') {
    line.style.setProperty('--slide-font-alignment',alignment==='t'?'top':alignment==='b'?'bottom':'middle');
  }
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
    0) || number(defaults.fontSize);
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
  segment.style.verticalAlign = baseline ? baseline + '%' : 'var(--slide-font-alignment, baseline)';
  if (number(style.spacing)) segment.style.letterSpacing = pointSize(number(style.spacing));
  const ink = color(style.color ?? style.fill);
  if (ink) segment.style.color = ink;
  const highlight = color(style.highlight);
  if (highlight) segment.style.backgroundColor = highlight;
  if (resource) paintSlideText(segment, style, pointSize, resource);
  paintSlideTextEffects(segment, style, pointSize);
}

function markEditableSlideRun(segment: HTMLElement, value: string, offset: number): number {
  segment.dataset.slideTextOffset = String(offset);
  segment.dataset.slideTextLength = String(value.length);
  return offset + value.length;
}

// The draft is authoritative. Reuse a plain run only while the DOM still
// represents its previous value (native composition can replace the children).
function updateSlideRunText(box: HTMLElement, previous: Fields[], next: Fields[]): boolean {
  if (previous.length !== 1 || next.length !== 1 || box.childNodes.length !== 1 ||
      !box.isConnected || !box.hasAttribute('data-slide-inline-editor') || box.hasAttribute('data-slide-text-composing')) return false;
  const paragraph = previous[0]!;
  const runs = list(paragraph.runs);
  if (runs.length !== 1 || list(next[0]!.runs).length !== 1 || slideRunIsProtected(runs[0]!) ||
      list(paragraph.tabStops).length || (paragraph.bullet && obj(paragraph.bullet).kind !== 'none')) return false;
  const before = text(runs[0]!.text), after = text(list(next[0]!.runs)[0]!.text);
  if (!before || !after || before === after || /[\t\r\n\v]/u.test(before) || /[\t\r\n\v]/u.test(after)) return false;
  const line = box.firstElementChild;
  const span = line?.firstElementChild;
  const node = span?.firstChild;
  if (!line?.classList.contains('slide-text-paragraph') || line.childNodes.length !== 1 ||
      !(span instanceof HTMLSpanElement) || span.dataset.slideTextOffset !== '0' || span.childNodes.length !== 1 ||
      !(node instanceof Text) || node.data !== before || !sameSlideTextFormatting(previous, next)) return false;
  node.data = after;
  span.dataset.slideTextLength = String(after.length);
  return true;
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
const officePendingPanels = new WeakMap<Workbench, Map<string, Promise<void>>>();
type WordSelectionChange = { before?: WordHistorySelection; after?: WordHistorySelection };
type WordQuickSelection = {
  range: WordHistorySelection;
  parts: WordFormatRange[];
  plain: string;
  html: string;
  anchor: () => DOMRect | undefined;
};
type SlideTextRange = SlideTextAddress & { start: number; end: number };
type SlideFindAddress = SlideTextAddress & { query: string; revision: number; paragraph?: number; offset: number; length: number };
type SlideTextSource = { address: SlideTextAddress; key: string };
type SlideThumbnailSelection = { ids: readonly string[]; pivot?: string; focused?: string };
type SlideNativeSelection = { slideId: string; ids: string[]; cell?: string; cellEnd?: string; chart?: ChartElement;
  range?: SlideTextRange; thumbnails?: SlideThumbnailSelection };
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


function pdfSelectionCaption(selection: PdfSelection): Caption | undefined {
  const count=selection.objects?.length ?? 0;
  if (count>1) return ['已选 ' + count + ' 个对象', count + ' objects selected'];
  if (selection.field) return ['表单字段', 'Form field'];
  if (selection.annotation) return ['批注', 'Annotation'];
  if (selection.text) return selection.text.source === 'ocr' ? ['识别文字', 'Recognized text'] : ['原生文字', 'Native text'];
  if (selection.image) return ['图片', 'Image'];
  if (selection.form) return ['复用图形', 'Form XObject'];
  if (selection.path) return ['自由路径','Drawing path'];
  if (selection.selectedArea) return ['区域', 'Area'];
}

export function createDocumentView(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const id = tab.resource!;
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
  const slideSummaryStatus = element('span', 'slide-summary-status');
  const slideActivityStatus = element('span', 'slide-activity-status');
  slideSummaryStatus.hidden = slideActivityStatus.hidden = true;
  slideActivityStatus.setAttribute('role', 'status');
  const slideDirtyStatus = element('span', 'slide-dirty-status');
  const slideDraftStatus = button(officeLabel(app, ['恢复文字草稿', 'Recover text drafts']), event => showSlideTextDrafts(event.currentTarget as HTMLElement),
    'rotate-ccw', 'slide-draft-status');
  slideDraftStatus.hidden = true;
  const pdfPageStatus = element('span', 'pdf-page-status');
  const pdfZoomStatus = element('span', 'pdf-zoom-status');
  const pdfDirtyStatus = element('span', 'pdf-dirty-status');
  const pdfSelectionStatus = element('span', 'pdf-selection-status');
  const pdfReadingQuality = element('span','pdf-inferred-reading-status');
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
  sheetDirtyStatus.hidden = sheetStatusTools.hidden = slideDirtyStatus.hidden = slideStatusTools.hidden = true;
  slideDirtyStatus.setAttribute('role', 'status');
  sheetDirtyStatus.setAttribute('role', 'status');
  wordDirtyStatus.setAttribute('role', 'status');
  const pdfSearchSource = element('span', 'document-search-source muted');
  pdfSearchSource.setAttribute('role', 'status');
  pdfSearchSource.hidden = true;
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
  const wordCopySelection = createWordCopySelection(app, documentRoot);
  const grouping = wordGroupSelection(documentRoot, active => {
    syncRibbon();
    if (active) officeRibbon.activate('word-shapes');
  });
  const navigation = element('aside', 'office-side office-nav');
  const properties = element('aside', 'office-side office-properties');
  const navContent = element('div', 'office-side-content');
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
  // A new native session gets a new resource ID. Carry only the current
  // slide across a close/reopen, keeping draft and selection state local.
  const slideBookmark = (path: string) => app.storage(':pptx-bookmark:' + path);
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
  let slideWatchPending = false;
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
  let endBackgroundPreview: (() => void) | undefined;
  let slideInfoExpanded: boolean | undefined;
  let slideObjectList: ReturnType<typeof mountSlideObjectList> | undefined;
  let slideDiagramPane: ReturnType<typeof mountSlideDiagramPane> | undefined;
  let slideDiagramSelection: { slideId: unknown; shapeId: unknown; nodeId: string } | undefined;
  let slideObjectReveal = false;
  let slideObjectSelection = '';
  const collapsedSlideObjectGroups = new Map<string, Set<string>>();
  let activeSlideAnimation: string | undefined;
  let slideMotionPath: { surface: HTMLElement; target: HTMLElement; animationId: string; source: string;
    overlay: HTMLElement; controller: AbortController } | undefined;
  let slideAnimationPaneEvents: AbortController | undefined;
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
  const slideMediaSelection = new WeakMap<HTMLElement, (selected: boolean) => void>();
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
  let reviewSlideFit: { slideId:string; shapeId:string; revision:number } | undefined;
  const reviewingFit=(slideId:unknown,shapeId:unknown)=>!!reviewSlideFit && reviewSlideFit.revision===document?.revision
    && reviewSlideFit.slideId===slideId && reviewSlideFit.shapeId===shapeId;
  let foundSlideText: SlideFindAddress | undefined;
  let slideFormattingInput: { field: HTMLInputElement; valid: () => boolean } | undefined;
  let slideFormattingPopup: { dismiss: () => void; valid: () => boolean } | undefined;
  let slideChartDataPopup: { dismiss: () => void; valid: () => boolean } | undefined;
  let slideChartToolPopup: { dismiss: () => void; valid: () => boolean } | undefined;
  let closeSlideCrop: (() => void) | undefined;
  let slideContext: SlideContextControls | undefined;
  let closeSlideTools: (() => void) | undefined;
  let slideshow: { dialog: HTMLDialogElement; close: () => void; syncSource: () => void } | undefined;
  let printPreview: HTMLDialogElement | undefined;
  let preparingPrint = false;
  let pdfTarget: PdfSelection = { page: pdf };
  let pdfReadLocation: PdfViewLocation | undefined;
  let pdfEditLocation: PdfViewLocation | undefined;
  let pdfRestoreLocation: PdfViewLocation | undefined;
  let pdfEditSelection: { revision: View['revision']; target: PdfSelection } | undefined;
  let pdfReselect: PdfSelection | undefined;
  let pdfTextBrush: { revision: View['revision']; style: Fields } | undefined;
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
      const exact = items.filter(item => item.text === prior.text?.text && item.x === prior.text?.x && item.y === prior.text?.y);
      const run = items.find(item => samePdfEditorNode(prior.text?.editTarget, item.editTarget))
        ?? items.find(item => typeof prior.text?.textBlockId === 'string' && item.textBlockId === prior.text.textBlockId)
        ?? (exact.length === 1 ? exact[0] : undefined);
      if (run) {
        const textRange = run.text === prior.text.text ? prior.textRange : undefined;
        pdfTarget = {page,text:run,...(textRange ? {textRange,selectedText:true,nativeTextRange:prior.nativeTextRange} : {})};
      }
    } else if (prior.field) {
      const field = list(snapshot.formFields).find(item=>item.id===prior.field?.id);
      const widgetId = obj(prior.field.widget).id;
      const widget = list(projection.annotations).find(item=>item.id===widgetId);
      if (field) pdfTarget = {page,field:{...field,...(widget ? {widget} : {})}};
    } else if (prior.annotation) {
      const annotation = list(projection.annotations).find(item=>item.id===prior.annotation?.id);
      if (annotation) pdfTarget = {page,annotation};
    }
  }
  async function applyPdfObjectProperty(edit: Fields, revision: number, selection: PdfSelection): Promise<void> {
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
    await applyCommand({edit});
  }
  let pdfReviewVisible = false;
  let pdfOcrVisible = false;
  let pdfOcr: ReturnType<typeof createPdfOcrPanel> | undefined;
  let pdfScanVisible = false;
  let pdfScan: ReturnType<typeof createPdfScanPanel> | undefined;
  let pdfComparison: ReturnType<typeof openPdfComparison> | undefined;
  let wordComparison: ReturnType<typeof openWordComparison> | undefined;
  const pdfExpandedThreads = new Set<string>();
  let pdfReviewAuthor = '';
  let pdfReader: ReturnType<typeof mountPdfReader>;
  let sheetView: ReturnType<typeof mountSheetView> | undefined;
  let sheetPainter: { sheetId: string; cell: string } | undefined;
  let sheetDrawingRestore: Parameters<typeof mountSheetView>[3]['retainDrawing'];
  let ribbonFrame = 0;
  let searchTick = 0;
  let clearSlideFind: (() => void) | undefined;
  let searchKey = '';
  let searchIndex = -1;
  let slideFindCycle: { query:string; page?:number; index:number; revision:number; id:string } | undefined;
  let pdfReadNavigation: 'thumbnails' | 'attachments' | 'layers' | undefined;
  let pdfOrganizing = false;
  let pdfPagePivot: number | undefined;
  const pdfPageSelection = new Set<number>();
  const pdfLayerVisibility: Record<string, boolean> = {};
  let pendingMutation: Promise<void> = Promise.resolve();
  let lastAcceptedSlideRevision = -1;
  let verifySlideSaveRetry = false;
  // Page painters remain attached while a save only advances the file version.
  // Do not rebind a painter with an outstanding resource request.
  let mountedSlidePages: { revision:number; astRevision?:number; pending:number; pages:HTMLElement[] } | undefined;
  const slideTextWrites = new Set<Promise<void>>();
  let requestedSlideDraft: FailedSlideText | undefined;
  const pictures = new Map<string, Promise<string>>();
  const selectedVideoFiles = new Map<string,string>();
  const slideMediaSources = new Map<string, { url?: string; blob?: Blob; ready: Promise<string> }>();
  let slideMediaRequests = new AbortController();
  const pictureVariants = new Map<string, Promise<string>>();
  const slidePictureSources = new Map<string, string>();
  let request: AbortController | undefined;
  let sequence = 0;
  let lastMatch: SearchCursor | undefined;
  let lastQuery = '';
  let lastFoundText = '';
  bar.hidden = true;
  status.append(format, slideActivityStatus, wordPageStatus, wordCountStatus, wordDirtyStatus, sheetDirtyStatus,
    slideSummaryStatus, slideDirtyStatus, slideDraftStatus,
    pdfPageStatus, pdfZoomStatus, pdfSelectionStatus, pdfDirtyStatus, sheetPeerStatus, pdfSearchSource, pdfReadingQuality, sourceStatus);
  bar.append(status, sheetStatusTools, slideStatusTools, actions);
  const finalBanner = element('div', 'office-slide-final');
  finalBanner.hidden = true;
  const resumeEditing = button(officeLabel(app, ['恢复编辑', 'Resume editing']), () => app.act(async () => {
    if (document?.mode === 'edit') await applyCommand({ command: finalCommand(false) });
    else mode.click();
  }));
  finalBanner.append(element('span', '', officeLabel(app, ['此演示文稿已标记为定稿', 'This presentation is marked as final'])), resumeEditing);
  host.append(reading, ribbon, finalBanner, ruler, workspace, bar);
  find.addEventListener('keydown', event => {
    if (event.key !== 'Enter' || event.isComposing) return;
    event.preventDefault();
    app.act(() => findText(find.value));
  });
  find.addEventListener('input', clearWordSearch);
  const get = (fields: Fields = { page: pdf, view: 'workbench' }, signal?: AbortSignal) =>
    app.api<{ document: View; content: Fields }>('document.preview', {
      ...scope,
      ...(wordReview.mode === 'markup' ? {} : { reviewMode: wordReview.mode }),
      ...(document?.format !== 'pdf' ? {} : document.mode === 'read'
        ? { layerVisibility: { ...pdfLayerVisibility } } : { baseLayerConfig: true, textHitGeometry: true }),
      ...fields,
    }, signal);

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
  function applyCommand(data: Fields & { slideNavigation?: SlideNavigationEdit; slideTextSource?: SlideTextSource;
    slidePlacementBefore?: SlideNativeSelection }, selectedPdfPage?: number,
    wordSelection?: WordSelectionChange, sheetSelection?: SheetViewAnchor): Promise<void> {
    if (document?.format === 'pptx') stopSlidePreview();
    const { slideNavigation, slideTextSource, slidePlacementBefore, ...requestData } = data;
    const expected = document?.revision;
    const pageChoice = slidePageChoice;
    const selectionChoice = slideSelectionChoice;
    const beforeSelection = document?.format === 'docx' && !data.direction ? wordSelection?.before ?? currentWordRange() : undefined;
    const beforeSheet = document?.format === 'xlsx' && !data.direction ? sheetView?.selectionAnchor() : undefined;
    const beforeSlide = document?.format === 'pptx' && !data.direction
      ? slidePlacementBefore ?? slideNativeSelection(Boolean(slideNavigation)) : undefined;
    const beforePdf = document?.format === 'pdf' && !data.direction ? pdfHistoryAnchor() : undefined;
    const design = slideMasterSelection && obj(snapshot.presentation);
    const task = pendingMutation.then(async () => {
      if (!document || document.mode !== 'edit') {
        if (slidePlacementBefore || slideTextSource) throw new Error(local(['幻灯片当前不可编辑，可继续编辑或复制草稿', 'The slide is unavailable for editing. Resume or copy the draft.']));
        return;
      }
      const mutation = obj(data.command);
      if (document.format === 'pptx' && !data.direction && finalPresentation(obj(snapshot.presentation)) && !clearsFinal(mutation)) {
        throw new Error(local(['文稿已定稿，请先恢复编辑。', 'Resume editing before changing a final presentation.']));
      }
      const pdfEdit = document.format === 'pdf' ? obj(data.edit) : undefined;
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
      let revision = data.direction || usesCommittedRange || usesCurrentGeometry || pdfEdit?.operation === 'setFormFieldValue'
        ? document.revision : expected;
      // A completed save advances the revision while the focused notes pane
      // retains its projection. The runtime still checks every source paragraph.
      if (guardedNote) revision = Math.max(document.revision, lastAcceptedSlideRevision);
      if (slideTextSource && document.format === 'pptx' && (expected !== document.revision
        || Number(documentRoot.dataset.currentDocumentRevision) > document.revision)) {
        const current = await get();
        const source = slideTextSourceAt(obj(current.content.presentation), slideTextSource.address);
        if (current.document.mode !== 'edit' || !source || slideDraftKey(slideTextSource.address, source) !== slideTextSource.key) {
          throw new Error(local(['原文字已更新，可恢复或复制草稿', 'The original text changed. Recover or copy the draft.']));
        }
        revision = current.document.revision;
      }
      const beforeGroup = document.format === 'pptx' && mutation.kind === 'presentation.ungroupShape'
        ? slideTargets(list(currentSlide().elements)).find(({ shape }) => shape.id === mutation.shapeId)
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
        beforePaste = new Set(copyingDrawings ? slideTargets(drawings).map(({ shape }) => shape.id) : drawings.map(shape => shape.id));
      }
      const beforeSlideInsert = document.format === 'pptx'
        && (mutation.kind === 'presentation.addSlide' || slideNavigation?.kind === 'copy' || slideNavigation?.kind === 'insert')
        ? new Set(list(obj(snapshot.presentation).slides).map(page => page.id)) : undefined;
      const previousTableCell = slideCell;
      const beforeComments = document.format === 'docx' && mutation.kind === 'word.addComment'
        ? new Set(list(obj(snapshot.word).comments).map(comment => comment.id)) : undefined;
      const viewport = document.format === 'xlsx' && !data.direction ? sheetView?.formulaViewport() : undefined;
      const proposedMutation = viewport ? { ...mutation, formulaViewport: viewport } : mutation;
      let commandData = viewport ? { ...requestData, command: proposedMutation } : requestData;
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
          commandData = { ...requestData, command: { ...proposedMutation, validationApproval: content.approval } };
        }
      }
      const previousCursor = document.cursor;
      const update = await app.api<View>(pdfEdit ? 'document.pdfEdit' : 'document.command', { ...scope, ...commandData, revision });
      if (document.format === 'pptx') lastAcceptedSlideRevision = update.revision;
      if (pdfEdit && !data.direction && update.revision === document.revision) return;
      const movedWordCursor = document.format === 'docx' && update.cursor !== previousCursor;
      const movedSheetCursor = document.format === 'xlsx' && update.cursor !== previousCursor;
      const movedSlideCursor = document.format === 'pptx' && update.cursor !== previousCursor;
      if (movedSlideCursor && ['presentation.addShape', 'presentation.addConnector'].includes(text(mutation.kind))) {
        rememberSlideDrawingPreset(text(mutation.preset));
      }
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
          pdf = selectedPdfPage;
          localStorage.setItem(savedPage, String(pdf));
          pdfPageSelection.clear();
          pdfPageSelection.add(pdf);
          pdfPagePivot = pdf;
          pdfTarget = { page: pdf };
        } else if (!data.direction || movedPdfCursor) {
          const editOperation = text(pdfEdit?.operation);
          const keepsObject = ['replaceText','setTextStyle','clearTextStyle','setTextBlockGeometry','setImagePlacement',
            'setImageCrop','setImageOpacity','replaceImageOccurrence'].includes(editOperation)
            || pdfEdit?.fieldId && pdfEdit.fieldId === beforePdf?.target.field?.id
            || editOperation.startsWith('update') && pdfEdit?.annotationId && pdfEdit.annotationId === beforePdf?.target.annotation?.id;
          if (movedPdfCursor && keepsObject) {
            pdfReselect = beforePdf?.target;
          }
          pdfTarget = { page: pdf, annotation: pdfTarget.annotation };
        }
      }
      if (document.format === 'pptx' && currentSlideInlineEditor()) {
        observeSlideRevision(update);
        app.markTabDirty(tab, update.dirty || slideTextDrafts().length > 0);
      } else await load();
      if (movedPdfCursor && beforePdf) {
        for (const cursor of pdfSelectionHistory.keys()) if (cursor >= update.cursor) pdfSelectionHistory.delete(cursor);
        pdfSelectionHistory.set(update.cursor, { before:beforePdf, after:pdfHistoryAnchor() });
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
        const shapes = slideTargets(list(currentSlide().elements));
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
    pendingMutation = task.catch(() => {});
    return task;
  }
  const command = (data: Fields) => app.act(async () => {
    if (document?.format === 'pptx' && data.direction) await commitInput(true);
    await applyCommand(data);
  });
  function pdfNativeTextSelection() {
    const range=pdfTarget.textRange;
    const source=text(pdfTarget.text?.text);
    const target=obj(pdfTarget.text?.editTarget);
    return range && range.end>range.start && range.end<=source.length && Object.keys(target).length
      ? {range,source,target,pageNumber:pdfTarget.page,selected:source.slice(range.start,range.end)} : undefined;
  }
  function pdfClipboardSelection(event:ClipboardEvent): boolean {
    return document?.format==='pdf' && document.mode==='edit' && snapshot.pdfLegacyPageReorderOnly!==true && !(event.target instanceof Element
      && event.target.closest('input,textarea,select,[contenteditable=true]'));
  }
  function replacePdfClipboard(selection:NonNullable<ReturnType<typeof pdfNativeTextSelection>>,value:string): Fields {
    const {range,target,pageNumber}=selection;
    return {operation:'replaceText',pageNumber,target,replacements:[{...range,text:value}]};
  }
  const pastePdfClipboard = async (value:string) => {
    if (document?.format!=='pdf' || document.mode!=='edit' || snapshot.pdfLegacyPageReorderOnly===true) return;
    const plain=value.replace(/\r\n?/gu,'\n').replace(/[\x00-\x08\x0b-\x1f\x7f]/gu,'').replace(/\t/gu,'    ');
    if (!plain.trim()) return;
    if (plain.length>100_000) throw new RangeError(local(['PDF 粘贴文本最多 100000 个字符','Paste up to 100,000 PDF characters']));
    const selection=pdfNativeTextSelection();
    const bounds=list(snapshot.pageSizes)[pdf-1];
    const box=Array.isArray(bounds?.cropBox) ? bounds.cropBox as number[] : [0,0,612,792];
    const location=pdfTarget.point ?? {x:box[0]!+28,y:box[3]!-44};
    const lines=plain.split('\n');
    const commands=lines.flatMap((line,index)=>index===0 && selection ? [replacePdfClipboard(selection,line)] : line
      ? [{operation:'appendText',pageNumber:pdf,text:line,x:location.x,y:location.y-index*17,fontSize:12}] : []);
    await applyCommand({edit:commands.length===1 ? commands[0] : {operation:'batch',edits:commands}});
  };
  host.addEventListener('cut',event=>{
    if (!pdfClipboardSelection(event) || !event.clipboardData) return;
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
    const action = key === 'c' && shapeIds.length ? copySlideSelection : key === 'x' && shapeIds.length ? cutSlideSelection
      : key === 'v' ? pasteSlideSelection : undefined;
    if (!action) return;
    event.preventDefault();
    event.stopPropagation();
    if (!event.repeat) app.act(action);
  });
  function commitInput(waitForNotes = false, keepRejectedText = false): Promise<void> | undefined {
    if (sheetView) { sheetView.commitInput(); return }
    const pending = document?.format === 'pptx' ? notesPane.flush() : undefined;
    if (pending && !waitForNotes) app.act(() => pending);
    if (document?.format === 'pptx') currentSlideInlineEditor()?.finish();
    const active = window.document.activeElement;
    if (active instanceof HTMLElement && host.contains(active)
      && active.matches('.document-inline-input, [data-slide-inline-editor], .office-properties :is(input, textarea, select)')) active.blur();
    if (waitForNotes && document?.format === 'pptx') {
      const textWrites = keepRejectedText ? Promise.allSettled(slideTextWrites) : Promise.all(slideTextWrites);
      return Promise.all([pending, textWrites]).then(() => {});
    }
    return pending;
  }
  async function flushSlideEdits(allowRetainedDraft = false): Promise<void> {
    slideKeyboardNudge.finish();
    await commitInput(true, allowRetainedDraft);
    await slideTasks.get('save');
    await pendingMutation;
    if (!allowRetainedDraft && slideTextDrafts().length) {
      throw new Error(local(['请先处理待恢复的幻灯片文字草稿', 'Resolve the presentation text drafts first']));
    }
  }
  async function commitInlineWordInput(): Promise<void> {
    commitInput();
    await Promise.resolve().then(() => pendingMutation);
  }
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
    if (document?.format !== 'pptx') return saveCurrentDocument();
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
        if (slideTextDrafts().length) {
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
  async function saveCurrentDocument(): Promise<void> {
    if (document?.format === 'pptx') await flushSlideEdits();
    else await commitInput(true);
    if (document?.format === 'pdf') await pdfReader?.commitTextEdit();
    if (document?.format === 'docx') {
      await equationModes.commitAll(commands => applyCommand({ command: { kind: 'document.batch', commands } }));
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
    const source = document?.format === 'pptx' ? document : undefined;
    let slideSaved: View | undefined;
    try {
      let revision: number | undefined;
      if (source) revision = Math.max(source.revision, lastAcceptedSlideRevision);
      // document.save checks this exact revision before compiling and again
      // before publishing. Only a failed attempt may need to reconcile its
      // advanced transaction revision with an unchanged editable snapshot.
      if (source && revision !== undefined && verifySlideSaveRetry) {
        const expected = revision;
        const state = await app.api<View>('document.status', scope);
        // A failed atomic write settles its transaction and advances the
        // document revision even when the editable AST and file are unchanged.
        if (state.revision !== expected && (state.revision < expected || source.astRevision === undefined
            || state.astRevision !== source.astRevision || state.cursor !== source.cursor || state.cleanCursor !== source.cleanCursor
            || state.path !== source.path || state.version !== source.version || state.mode !== source.mode || state.dirty !== source.dirty)) {
          throw new Error(local(['当前文档版本已变化，请重新读取', 'The presentation changed. Reload it before saving.']));
        }
        revision = state.revision;
      }
      const saved = await app.api<View>('document.save', revision === undefined ? scope : { ...scope, revision });
      if (source) {
        verifySlideSaveRetry = false;
        lastAcceptedSlideRevision = saved.revision;
        observeSlideRevision(saved);
        slideSaved = saved;
      }
    }
    catch (error) {
      if (source) verifySlideSaveRetry = true;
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
    if (source && slideSaved && await acknowledgeSlideSave(source,slideSaved)) return;
    await load(Boolean(source));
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
      app.saveDocumentAs(scope, { name, path: source.path, format, revision: source.revision }, load);
    }, undefined, 'primary-button');
    saveDraft.autofocus = true;
    choices.append(cancel, saveDraft);
    dialog.append(choices);
    dialog.addEventListener('close', () => dialog.remove(), { once: true });
    host.append(dialog);
    dialog.showModal();
  }
  host.addEventListener('keydown', event => {
    if ((!event.ctrlKey && !event.metaKey) || document?.mode !== 'edit' || event.isComposing) return;
    if (document.format === 'pptx' && (event.defaultPrevented || event.altKey)) return;
    const key = event.key.toLowerCase();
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
      if (document.format === 'pptx' && event.repeat) return;
      if (document.path && !event.shiftKey) app.act(save);
      else saveCurrentAs();
    } else if (!(event.target instanceof Element && event.target.closest('input,textarea,select,[contenteditable]')) && (key === 'z' || key === 'y')) {
      event.preventDefault();
      if (document.format === 'pptx' && event.repeat) return;
      command({ direction: key === 'y' || event.shiftKey ? 'redo' : 'undo' });
    }
  });

  const mode = button(app.tr('edit'), () => app.act(async () => {
    if (!document || switchingMode || tab.readOnly) return;
    switchingMode = true;
    const selectionChoice = slideSelectionChoice;
    mode.setAttribute('aria-busy', 'true');
    try {
      if (document.format === 'pptx') {
        deactivateSlideInteractions(currentSlideSurface());
        if (drawingTool || slideBrush) configureSlideTool();
      }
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
          pdfReadLocation = pdfReader?.location();
          pdfRestoreLocation = pdfEditLocation;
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
  }), 'eye', 'document-mode');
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
  const notesPane = mountSlideNotesPane(app, notes, (slideId, paragraphTexts, expectedParagraphTexts) => applyCommand({
    command: { kind: 'presentation.setNotesText', slideId, paragraphTexts, expectedParagraphTexts },
  }), viewEvents.signal);
  notes.addEventListener('input', syncSlideDraftStatus, { signal: viewEvents.signal });
  const slideKeyboardNudge = mountSlideKeyboardNudge(viewEvents.signal, mutation => {
    app.act(() => applyCommand({ command: mutation }));
  });
  documentRoot.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.defaultPrevented || event.isComposing || !clearSlideFind) return;
    foundSlideText = undefined;
    clearSlideFind();
    event.preventDefault();
    event.stopPropagation();
  }, { capture: true, signal: viewEvents.signal });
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

  const local = (caption: Caption) => officeLabel(app, caption);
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
      if (document?.format === 'pptx') await flushSlideEdits();
      else await commitInput(true);
      if (document?.format === 'pdf') await pdfReader?.commitTextEdit();
      await pendingMutation;
      if (!document) return;
      const protection = document.format === 'pptx' ? snapshot.modificationProtection : undefined;
      const notice = protection === 'unsupported'
        ? local(['副本将保留原修改限制。当前无法验证修改密码，副本仍只能预览。',
          'The copy will keep its editing restrictions. This password method cannot be verified here. The copy will remain view-only.'])
        : protection === 'hash' ? local(['副本将保留修改密码。重新打开后，编辑前需再次验证。',
          'The copy will keep its modify password. Verify it again to edit after reopening.']) : undefined;
      app.saveDocumentAs(scope, document, load, notice);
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
  function fileCommands():MenuAction[] {
    if (!document) return [];
    const item = document;
    const wordSeal = item.format === 'docx' ? list(obj(snapshot.wordPackage).signatures) : [];
    return [
      ...(item.format==='pptx' ? pptxFileActions(app,tab,item,async()=>{
        await flushSlideEdits();
        await pendingMutation;
        return document?.id===item.id?document:undefined;
      },show,toggle):[]),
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
        label: local(['输出为 PDF','Export to PDF']), icon:'file-down',run:()=>app.act(()=>publishPresentation('pdf')),
      }, {
        label: local(['输出为视频','Export video']),icon:'video',run:()=>planSlideVideo(fileMenu),
      }, {
        label: local(['其他输出格式','Other output formats']),icon:'file-down',run:()=>app.act(()=>publishPresentation('pdf')),
      }, {
        label: local(['批量输出图片','Export images in batches']), icon:'images',run:()=>app.act(()=>publishPresentation('png')),
      }, {
        label: local(['转图片演示文稿','Picture presentation']),icon:'presentation',run:()=>app.act(()=>publishPresentation('pictures')),
      }, {
        label: local(['导出幻灯片图片', 'Export slide images']), icon: 'image-down', run: () => app.act(planPageImages),
      }, {
        label: local(['导出当前幻灯片图像','Export current slide image']),icon:'image-down',run:()=>app.act(exportCurrentSlideRaster),
      }, {
        label: local(['导出备注和页面摘要','Export notes and outline']),icon:'file-text',run:exportSlideNotesDocument,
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
          if (document && request) openPresentationAssembly(app,tab,id,document.path,'split',request.signal);
        }),
      }, {
        label: local(['合并演示文稿','Merge presentations']), icon:'combine', run: () => app.act(async () => {
          await flushSlideEdits();
          await pendingMutation;
          if (document && request) openPresentationAssembly(app,tab,id,document.path,'merge',request.signal);
        }),
      }, {
        label: local(['压缩演示文稿', 'Compress presentation']), icon: 'shrink', run: () => app.act(async () => {
          await flushSlideEdits();
          await pendingMutation;
          if (!document || !request) return;
          const signal = request.signal;
          openPresentationCompression(app,scope,signal,downloadOfficeAsset,document.mode !== 'edit' ? undefined :
            async (commands, revision) => {
              const state = await app.api<View>('document.status',scope,signal);
              signal.throwIfAborted();
              if (state.mode !== 'edit' || document?.revision !== revision || state.revision !== revision) {
                throw new Error(local(['文稿已变化，请重新试算。','Document changed. Recalculate before saving.']));
              }
              await applyCommand({ command:{ kind:'document.batch',commands } });
              await saveCurrentDocument();
            });
        }),
      }, {
        label: local(['清理交付副本', 'Prepare a clean copy']), icon: 'file-check', run: () => app.act(async () => {
          await commitInput(true);
          await pendingMutation;
          if (document && request) openSlideDeliveryCopy(app,scope,request.signal,downloadOfficeAsset);
        }),
      }, {
        label:local(['文件打包','Package presentation']),icon:'package',run:()=>{},
        children:[false,true].map(archive=>({
          label:local(archive?['将演示文档打包成压缩文件','Package as ZIP']:['打包成文件夹','Package as folder']),
          run:()=>app.act(async()=>{
            await commitInput(true);
            await pendingMutation;
            if(document && request)await packagePresentation(app,scope,document,archive,request.signal);
          }),
        })),
      }, {
        label: local(['打包演示文稿依赖', 'Package presentation dependencies']), icon: 'package', run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) await openPptxDependencyBundle(app,scope,request.signal,downloadOfficeAsset);
        }),
      }, {
        label: local(['检查演示文稿内容', 'Check presentation contents']), icon: 'clipboard-check', run: () => app.act(async () => {
          await commitInput(true);
          await pendingMutation;
          if (!document || !request) return;
          const revision = document.revision;
          await openSlideQualityReview(app, viewEvents.signal, document.name,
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
            }, downloadOfficeAsset);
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
    ];
  }
  const fileMenu = button(local(['文件', 'File']), event => {
    if (!document) return;
    const toolbar=document.format==='pptx'?recentPresentations(app,tab,async()=>{
      await flushSlideEdits();
      await pendingMutation;
    }):undefined;
    app.popups.menu(event.currentTarget as HTMLElement,fileCommands(),{toolbar});
  }, undefined, 'office-file-menu');
  fileMenu.append(icon('chevron-down'));
  fileMenu.setAttribute('aria-haspopup', 'menu');
  const quickPrint = button(local(['打印', 'Print']), () => app.act(printDocument), 'printer');
  const quickPreview = button(app.tr('printPreview'), () => app.act(() => printDocument()), 'file-search');
  const quickPdf = button(local(['输出为 PDF','Export to PDF']), () => app.act(()=>publishPresentation('pdf')), 'file-down');
  const officeRibbon = createOfficeRibbon(app, ribbon, app.storage(':office-ribbon:' + id), fileMenu, [quickSave, quickPdf, quickPrint, quickPreview, undo, redo],
    () => document?.format === 'docx' ? 'word' : document?.format === 'xlsx' ? 'sheet' : document?.format === 'pptx' ? 'slide'
      : document?.format === 'pdf' ? 'pdf' : undefined);
  const inkTargets=(all:boolean)=>(all?list(obj(snapshot.presentation).slides):[currentSlide()]).flatMap(page=>
    list(page.elements).filter(item=>item.type==='ink').map(item=>({
      kind:'presentation.deleteShape',slideId:page.id,shapeId:item.id,
    })));
  const slideSystem=presentationSystemMenu(app,host,{
    active:()=>document?.format==='pptx'&&app.activeEditorFile()?.resource===id,
    state:()=>({
      editable:document?.mode==='edit',writing:!finalPresentation(obj(snapshot.presentation))&&!slideMasterSelection,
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
  const tools = new OfficeTools(app, async native => {
    if (document?.format === 'pdf') return applyCommand({ edit: native });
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
      const roster = slideRosterSignature(list(base.slides).map(page => text(page.id)), list(base.sections));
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
    if (area === 'layers' || area === 'navigation' && document?.format === 'pdf' && document.mode === 'edit' && pdfReadNavigation === 'layers') {
      pdfReadNavigation = pdfReadNavigation === 'layers' ? undefined : 'layers';
      syncDisplay();
      syncRibbon();
      return;
    }
    if (area === 'navigation' && document?.format === 'pdf' && document.mode === 'read') {
      pdfReadNavigation = pdfReadNavigation ? undefined : 'thumbnails';
      syncDisplay();
      return;
    }
    display[area] = !show(area);
    localStorage.setItem(displayKey, JSON.stringify(display));
    syncDisplay();
    if (area === 'notes') renderSlideNotes();
    renderInspector();
    syncRibbon();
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
  pdfSelectedCount.setAttribute('aria-live', 'polite');
  const pdfOrganizeButton = button(local(['组织页面', 'Organize pages']), () => {
    pdfOrganizing = !pdfOrganizing;
    pdfPageSelection.clear();
    pdfPagePivot = pdfOrganizing ? pdf : undefined;
    if (pdfOrganizing) pdfPageSelection.add(pdf);
    syncPdfOrganization();
  }, 'layout-grid');

  function selectedPdfPages() {
    const total = number(snapshot.pageCount);
    return [...pdfPageSelection].filter(page => page >= 1 && page <= total).sort((a, b) => a - b);
  }
  function pdfPagesExceptSelection() {
    return Array.from({ length: number(snapshot.pageCount) }, (_, index) => index + 1).filter(page => !pdfPageSelection.has(page));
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
      const pageNumbers = [...others.slice(0, position - 1), ...selected, ...others.slice(position - 1)];
      if (pageNumbers.every((page, index) => page === index + 1)) return;
      await applyCommand({ edit: { operation: 'keepPages', pageNumbers } }, position);
    });
  }, 'move');
  const pdfCopyPages = button(local(['复制选中页', 'Duplicate selected pages']), () => app.act(async () => {
    const selected = selectedPdfPages();
    if (!selected.length) return;
    const firstPosition = selected.at(-1)! + 1;
    const commands = selected.map((pageNumber, index) => ({ operation: 'duplicatePage', pageNumber, position: firstPosition + index }));
    await applyCommand({ edit: { operation: 'batch', edits: commands } }, firstPosition);
  }), 'copy-plus');
  const pdfDeletePages = button(local(['删除选中页', 'Delete selected pages']), () => app.act(async () => {
    const firstSelected = selectedPdfPages()[0];
    const pageNumbers = pdfPagesExceptSelection();
    if (!firstSelected || !pageNumbers.length) return;
    await applyCommand({ edit: { operation: 'keepPages', pageNumbers } }, Math.min(firstSelected, pageNumbers.length));
  }), 'trash-2');
  function exportPdfPageRanges(anchor: HTMLElement, split: boolean) {
    const state = document;
    const signal = request?.signal;
    const total = number(snapshot.pageCount);
    if (state?.format !== 'pdf' || !signal || total < 1) return;
    const initial = split ? total > 1 ? '1；2–' + total : '1' : (selectedPdfPages().join('，') || String(pdf));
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
    });
  }
  const pdfExtractPages = button(local(['抽取选中页', 'Extract selected pages']), event => exportPdfPageRanges(event.currentTarget as HTMLElement,false), 'file-output');
  const pdfSplitPages = button(local(['按范围拆分', 'Split by range']), event => exportPdfPageRanges(event.currentTarget as HTMLElement,true), 'split');
  pdfOrganizeActions.append(pdfMovePages, pdfCopyPages, pdfDeletePages, pdfExtractPages, pdfSplitPages);
  pdfOrganizeTools.append(pdfOrganizeButton, pdfSelectedCount, pdfOrganizeActions);
  const navigationTitle = sideTitle(['导航', 'Navigation'], 'navigation');
  navigation.append(navigationTitle, pdfOrganizeTools, navContent, pdfAttachments, pdfLayers);
  let showSlideNavigationWidth: ReturnType<typeof mountSlideNavigationWidth> | undefined;
  const propertiesTitle = sideTitle(['属性', 'Properties'], 'properties');
  const slidePropertyContext = element('span', 'slide-property-context');
  slidePropertyContext.dir = 'auto';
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
  const pdfNavigation = (target: 'thumbnails' | 'attachments' | 'layers', caption: Caption, glyph: string) =>
    button(local(caption), () => {
      pdfReadNavigation = pdfReadNavigation === target ? undefined : target;
      syncDisplay();
    }, glyph);
  const pdfThumbnails = pdfNavigation('thumbnails', ['缩略图', 'Thumbnails'], 'panel-left');
  const pdfAttachmentButton = pdfNavigation('attachments', ['附件', 'Attachments'], 'paperclip');
  const pdfLayerButton = pdfNavigation('layers', ['图层', 'Layers'], 'layers');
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
    app.form(anchor,[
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
    app.form(anchor,[{id:'pages',label:local(['转换页码范围','Pages to convert']),value:initial}],async ({pages=''})=>{
      const selected=pdfPageRange(pages,total,80);
      if(!selected.length) throw new RangeError(local(['请选择 1 至 80 个有效 PDF 页码。','Choose 1 to 80 valid PDF pages.']));
      const converted=await get({view:'pdf-'+format+'-conversion',pages:selected},signal);
      signal.throwIfAborted();
      if(converted.document.revision!==state.revision || document?.revision!==state.revision) {
        throw new Error(local(['PDF 已修改，请重新预览转换。','The PDF changed. Preview the conversion again.']));
      }
      if(format==='docx') {
        showPdfDocxConversion(app,converted.content,signal,downloadOfficeAsset,
          (word,viewport)=>renderWordPapers(word,viewport,false,true,true));
      } else {
        const show=format==='pptx'?showPdfPptxConversion:showPdfXlsxConversion;
        show(app,converted.content,signal,downloadOfficeAsset);
      }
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
    pdfOrganizeButton.setAttribute('aria-pressed', String(pdfOrganizing));
    pdfOrganizeActions.hidden = pdfSelectedCount.hidden = !pdfOrganizing;
    pdfSelectedCount.textContent = `${selected.length} ${local(['页已选', 'selected'])}`;
    pdfMovePages.disabled = pdfDeletePages.disabled = !selected.length || selected.length >= number(snapshot.pageCount);
    pdfCopyPages.disabled = !selected.length;
    pdfCopyPages.hidden = pdfDeletePages.hidden = pdfExtractPages.hidden = pdfSplitPages.hidden = snapshot.pdfLegacyPageReorderOnly === true;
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
    finalBanner.hidden = document?.format !== 'pptx' || !finalPresentation(obj(snapshot.presentation));
    resumeEditing.hidden = document?.mode !== 'edit';
    const edit = document?.mode === 'edit';
    const masterView = edit && document?.format === 'pptx' && slideMasterSelection;
    const closeNavigation = navigationTitle.querySelector('button');
    if (closeNavigation) closeNavigation.hidden = Boolean(masterView);
    const navigationWasHidden = navigation.hidden;
    const layers = document?.format === 'pdf' && pdfReadNavigation === 'layers' && list(obj(snapshot.optionalContent).groups).length > 0;
    navigation.hidden = edit ? (!show('navigation') && !layers && !masterView) || document?.format === 'xlsx'
      : document?.format === 'docx' || document?.format === 'pptx' ? !show('navigation') : document?.format !== 'pdf' || !pdfReadNavigation;
    if (document?.format === 'pptx') {
      showSlideNavigationWidth ??= mountSlideNavigationWidth(app, workspace, navigation, viewEvents.signal);
      showSlideNavigationWidth(!masterView && !navigation.hidden);
      if (navigationWasHidden && !navigation.hidden && !masterView) slideNavigationView?.sync(text(currentSlide().id), false);
    }
    const attachments = !edit && document?.format === 'pdf' && pdfReadNavigation === 'attachments';
    navContent.hidden = attachments || layers;
    pdfAttachments.hidden = !attachments;
    pdfLayers.hidden = !layers;
    if (document?.format === 'pdf' && !navigation.hidden && !attachments && !layers) pdfReader?.thumbnails();
    pdfOrganizeTools.hidden = !edit || document?.format !== 'pdf' || layers;
    if (!pdfOrganizeTools.hidden) syncPdfOrganization();
    if (!edit && pdfOrganizing) {
      pdfOrganizing = false;
      pdfPagePivot = undefined;
      pdfPageSelection.clear();
    }
    pdfThumbnails.setAttribute('aria-pressed', String(pdfReadNavigation === 'thumbnails'));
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
    dismiss = openSlideChartData(tools, anchor, chart, {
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
    dismiss = openSlideChartTool(app, anchor, tool, chart, slideChartElement, {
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

  function chooseFile(caption: Caption, anchor: HTMLElement, extensions: readonly string[], run: (data: OfficeFile) => Promise<void>): void {
    const target = captureSlideOverlay(anchor);
    openPathPicker(app,{ kind:'file',title:local(caption),accept:app.tr('confirm'),workspace:scope.workspace,
      confirm:async ([path]) => {
        target?.check();
        const data = await readOfficeFile(path, extensions);
        target?.check();
        await run(data);
      },
      cancelled: target?.restoreFocus,
      accepted: target && (() => { requestAnimationFrame(() => target.restoreFocus(true)); }),
    });
  }
  function chooseFiles(caption: Caption, extensions: readonly string[], run: (data: OfficeFile[]) => Promise<void>, anchor?: HTMLElement): void {
    const target = captureSlideOverlay(anchor);
    openPathPicker(app,{ kind:'file',multiple:true,title:local(caption),accept:app.tr('confirm'),workspace:scope.workspace,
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
        if (document?.format === 'pdf' && document.mode === 'edit') {
          await showPdfMatches(anchor, query.trim());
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
  async function editSlideRoster(commands: Fields[], expected: string, intent?: SlideNavigationEdit, baseRevision?: number): Promise<boolean> {
    await commitInput(true);
    await pendingMutation;
    if (disposed || document?.format !== 'pptx' || document.mode !== 'edit') return false;
    const base = obj(snapshot.presentation);
    if (baseRevision !== undefined && baseRevision !== document.revision || expected !== slideRosterSignature(list(base.slides).map(page => text(page.id)), list(base.sections))) {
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
    return { pages, signature: slideRosterSignature(pages.map(page => text(page.id)), list(base.sections)) };
  }
  function comparePresentation(anchor: HTMLElement) {
    const target = captureSlideOverlay(anchor);
    if (!target || !document) return;
    chooseFile(['选择对照演示文稿', 'Choose comparison presentation'], anchor, ['pptx'], async file => {
      const view = 'presentation-import-source';
      const { content } = await get({ view, dataBase64: file.base64, reviewComparison: true }, viewEvents.signal);
      const { sourceToken } = content;
      const comparison = obj(content.comparison);
      const release = () => { if (sourceToken) void get({ view, sourceToken, release: true }).catch(() => {}) };
      let deferred = false;
      try {
        target.check();
        if (content.revision !== snapshot.revision) throw new Error(local(['文稿已更新，请重新比对', 'The presentation changed. Compare it again.']));
        const dialog = compareSlideText(app, obj(snapshot.presentation), obj(content.presentation), file.name, viewEvents.signal, (page, id) => {
          if (content.revision !== snapshot.revision || !target.valid()) {
            app.alert(local(['文稿已更新，请重新比对', 'The presentation changed. Compare it again.']));
            return;
          }
          openPage?.(page);
          if (id === 'page' || id === 'notes') return;
          requestAnimationFrame(() => {
            if (slide + 1 === page && slideTargets(list(currentSlide().elements)).some(({ shape }) => shape.id === id)) {
              setSlideSelection([id], currentSlideSurface());
              syncRibbon();
            }
          });
        }, comparison, async offset => {
          target.check();
          const next = await get({ view, sourceToken, reviewComparison: true, offset,
            snapshot: obj(comparison.current).snapshot, baselineSnapshot: obj(comparison.baseline).snapshot }, viewEvents.signal);
          target.check();
          return obj(next.content.comparison);
        });
        if (obj(comparison.differences).nextOffset !== undefined) {
          dialog.addEventListener('close', release, { once: true });
          deferred = true;
        }
      } finally {
        if (!deferred) release();
      }
    });
  }

  function choosePresentationDesign(anchor:HTMLElement) {
    const target=captureSlideOverlay(anchor);
    if(!target||!document)return;
    const revision=document.revision, designFor=currentSlide().id;
    const deck=obj(snapshot.presentation);
    const title=local(['从文件套用主题','Apply theme from file']);
    chooseFile(['选择本机演示文稿或模板','Choose presentation or template'],anchor,['pptx','potx'],async file=>{
      const view='presentation-import-source';
      const dialog=element('dialog','office-dependency-bundle pptx-theme-source');
      dialog.setAttribute('aria-label',title);
      const header=element('header');
      header.append(element('strong','',title),button(app.tr('close'),()=>dialog.close(),'x'));
      const body=element('div','office-dependency-bundle-assets');
      const controls=element('div','pptx-assembly-controls');
      const masters=element('select');
      masters.setAttribute('aria-label',local(['来源母版','Source master']));
      const range=element('select');
      range.setAttribute('aria-label',local(['应用范围','Apply to']));
      range.add(new Option(local(['当前幻灯片','Current slide']),'page'));
      range.add(new Option(local(['使用当前母版的页面','Slides using this master']),'master'));
      range.add(new Option(local(['整份文稿','All slides']),'all'));
      controls.append(masters,range);
      const explanation=element('p','muted',local([
        '沿用来源母版的背景、配色和字体，依次匹配同名和同类型版式。所选页将恢复继承背景和母版配色。',
        'Use the source background, colours and fonts. Layouts match by name and type. Selected slides inherit the new background and colour mapping.',
      ]));
      const samples=element('div','pptx-theme-source-preview');
      const status=element('output');
      status.setAttribute('aria-live','polite');
      let work:AbortController|undefined;
      let token='';
      let pending:Fields[]=[];
      const release=(sourceToken:string)=>{if(sourceToken)void get({view,sourceToken,release:true}).catch(()=>{})};
      const close=()=>dialog.close();
      const check=()=>{
        target.check();
        if(document?.revision!==revision)throw new Error(local(['文稿已修改，请重新选择','Choose a file again after editing']));
      };
      const apply=button(local(['应用主题','Apply theme']),()=>app.act(async()=>{
        if(!pending.length||apply.disabled)return;
        check();apply.disabled=true;
        try {
          await applyCommand({command:{kind:'document.batch',commands:[
            {kind:'presentation.importSlides',theme:'source',mastersOnly:true,dataBase64:file.base64},...pending,
          ]}});
          close();
        }catch(error){status.textContent=error instanceof Error?error.message:String(error);apply.disabled=false}
      }),undefined,'primary-button');
      const footer=element('footer');
      footer.append(status,button(app.tr('cancel'),close),apply);
      body.append(controls,explanation,samples);
      dialog.append(header,body,footer);
      const refresh=async()=>{
        work?.abort();
        release(token);token='';pending=[];
        const controller=work=new AbortController();
        const signal=AbortSignal.any([controller.signal,viewEvents.signal]);
        apply.disabled=true;
        samples.replaceChildren();
        status.textContent=local(['正在预览…','Preparing preview…']);
        try{
          check();
          const {content}=await get({view,dataBase64:file.base64,designFor,scope:range.value,masterIndex:Number(masters.value)||0},signal);
          if(signal.aborted){release(text(content.sourceToken));return}
          token=text(content.sourceToken);
          if(!masters.options.length)list(content.masters).forEach((source,index)=>{
            masters.add(new Option(text(source.name)||text(source.theme)||String(index+1),String(index)));
          });
          for(const [next,label] of [[false,local(['套用前','Before'])],[true,local(['套用后','After'])]] as const){
            const page=next?obj(content.page):currentSlide();
            const side=element('section');
            const stage=slideCanvas(deck,page,true);
            const assets=slideAssetScope(signal,revision,undefined,next?async resource=>{
              const response=await get({view,sourceToken:token,resource},signal);
              return {mime:text(response.content.mime),base64:text(response.content.base64)};
            }:undefined);
            side.append(element('strong','',label),slideSurface(deck,page,true,undefined,stage,undefined,assets));
            samples.append(side);
            await assets.ready();
            signal.throwIfAborted();
          }
          check();
          pending=list(content.changes);
          status.textContent=number(content.count)+local([' 页',' slides']);
          apply.disabled=!pending.length;
        }catch(error){
          if(!signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
        }
      };
      range.onchange=masters.onchange=()=>void refresh();
      viewEvents.signal.addEventListener('abort',close,{once:true});
      dialog.onclose=()=>{
        work?.abort();release(token);viewEvents.signal.removeEventListener('abort',close);
        dialog.remove();target.restoreFocus(true);
      };
      window.document.body.append(dialog);
      dialog.showModal();
      await refresh();
    });
  }

  function importSlidesFromFile(anchor: HTMLElement, template = false): void {
    const target = captureSlideOverlay(anchor);
    if (!target || !document) return;
    const position = slide + 1;
    const destination = slideTitle(currentSlide());
    const revision = document.revision;
    const expected = slideClipboardRoster().signature;
    const previewView = 'presentation-import-source';
    chooseFile(template ? ['选择本机演示模板', 'Choose local presentation template'] : ['选择源演示文稿', 'Choose source presentation'],
      anchor, template ? ['potx'] : ['pptx'], async file => {
      const { content } = await get({ view: previewView, dataBase64: file.base64, position }, viewEvents.signal);
      const sourceToken = text(content.sourceToken);
      const release = () => { void get({ view: previewView, sourceToken, release: true }).catch(() => {}) };
      const base = obj(content.presentation);
      const pages = list(base.slides);
      try {
        target.check();
        if (!sourceToken || !pages.length) throw new Error(local(['所选演示文稿没有可插入的幻灯片', 'The selected presentation has no slides to insert']));
        openSlideImportPicker(app, {
          source: file.name,
          destination: local([`插入到第 ${position} 页之后`, `Insert after slide ${position}`]) + (destination ? ' · ' + destination : ''),
          pages: pages.map((page,index) => {
            const match = obj(Array.isArray(content.layoutMatches) && content.layoutMatches[index]);
            const label = (entry: Fields) => text(entry.name) || text(entry.type) || '—';
            const from = label(obj(match.source)), to = label(obj(match.target));
            const unmatched = number(match.unmatched);
            const warning = !match.target ? local(['没有目标版式', 'No destination layout']) :
              unmatched ? local([unmatched + ' 个占位符未匹配', unmatched + ' unmatched placeholders']) :
              match.reason === 'fallback' ? local(['使用备用版式', 'Fallback layout']) : '';
            return { title: slideTitle(page), hidden: page.hidden === true, sourceLayout:from,
              destinationLayout:[from + ' → ' + to, warning].filter(Boolean).join(' · ') };
          }),
          signal: viewEvents.signal,
          render: (index, frame, signal) => {
            const item = pages[index]!;
            const work = slideAssetScope(signal, revision, undefined, async resource => {
              const { content } = await get({ view: previewView, sourceToken, resource }, signal);
              return { mime: text(content.mime), base64: text(content.base64) };
            });
            const paper = slideCanvas(base, item, true);
            paper.setAttribute('aria-hidden', 'true');
            frame.append(slideSurface(base, item, true, undefined, paper, undefined, work));
            void work.ready().catch(() => {});
          },
          apply: async (slideNumbers, theme) => {
            target.check();
            const changed = await editSlideRoster([{ kind: 'presentation.importSlides', position, slideNumbers,
              theme, dataBase64: file.base64 }], expected, { kind: 'insert' });
            if (!changed) throw new Error(local(['未能插入所选幻灯片', 'The selected slides could not be inserted']));
          },
          closed: () => { release(); target.restoreFocus() },
        });
      } catch (error) { release(); throw error }
    });
  }
  async function copySlidePages(ids: readonly string[], active: string): Promise<boolean> {
    const slideIds = [...ids];
    const selection = new Set(slideIds);
    const value = slideClipboardRoster().pages.flatMap((page, index) => selection.has(text(page.id))
      ? [slideTitle(page) || local(['幻灯片 ' + (index + 1), 'Slide ' + (index + 1)])] : []).join('\n');
    const sourceDeck = obj(snapshot.presentation);
    const singlePage = slideIds.length === 1 && list(sourceDeck.slides).find(page => page.id === slideIds[0]);
    const native = await writeSlideNativeClipboard(app, value, async () => {
      await commitInput(true);
      await pendingMutation;
      const { content } = await get({ view: 'slide-clipboard', slideIds });
      const token = text(content.token);
      if (token && content.count === slideIds.length) {
        return { kind: 'slides', origin: id, token, slideIds, active: slideIds.includes(active) ? active : slideIds[0]! };
      }
    }, singlePage ? () => rasterSlide(sourceDeck, singlePage, 1) : undefined);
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
    const source = snapshot ?? await readSlideClipboard(app);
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
    slideCompanion = openSlideCompanion(app, {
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
    slideSorter = openSlideSorter(app, {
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
  function clipboardSlideIds(thumbnail: string, pages: Fields[]): string[] {
    const selected = slidePageSelection.ids;
    return selected.has(thumbnail) ? pages.map(page => text(page.id)).filter(id => selected.has(id)) : [thumbnail];
  }
  function slideNativeSelection(focusThumbnails = false): SlideNativeSelection | undefined {
    const page = currentSlide();
    const slideId = text(page.id);
    if (!slideId) return;
    const available = new Set(slideTargets(list(page.elements)).map(({ shape }) => text(shape.id)));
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
    for (const { shape, parent } of slideTargets(list(page.elements))) {
      if (!includeHidden && shape.hidden === true || obj(shape.locks).noSelect === true || parent && !visible.has(parent)) continue;
      visible.add(shape);
      if (typeof shape.id === 'string') targets.set(shape.id, shape);
    }
    const ids = selection.ids.filter(id => targets.has(id));
    const owner = ids.length === 1 ? targets.get(ids[0]!) : undefined;
    const cell = selection.cell && owner?.type === 'table' && list(owner.rows).some(row => list(row.cells).some(cell =>
      cell.id === selection.cell && !cell.horizontalMerge && !cell.verticalMerge)) ? selection.cell : undefined;
    const cellEnd = slideTableRange(owner, cell, selection.cellEnd) ? selection.cellEnd : undefined;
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
    const shapes = new Map(slideTargets(list(currentSlide().elements)).map(({ shape }) => [text(shape.id), shape]));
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
    const value = slideTargets(list(page.elements)).filter(({ shape }) => copiedIds.includes(text(shape.id)))
      .map(({ shape }) => text(shape.text) || text(shape.name)).filter(Boolean).join('\n');
    const surface = currentSlideSurface();
    const selected = copiedIds.length === 1 && surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(copiedIds[0]!) + '"]');
    return writeSlideNativeClipboard(app, value, async () => {
      await pendingMutation;
      const result = await get({ view: 'shape-clipboard', slideId, shapeIds: copiedIds, native: true });
      const token = text(result.content.token);
      if (!token) throw new Error(local(['未能复制所选对象', 'Unable to copy the selected objects']));
      const loss = obj(result.content.loss);
      const detachedEndpoints = number(loss.detachedEndpoints);
      const omittedTriggers = number(loss.omittedTriggers);
      return { kind: 'objects', token,
        ...(detachedEndpoints || omittedTriggers ? { loss: { detachedEndpoints, omittedTriggers } } : {}) };
    }, selected && surface ? () => exportSlideObjectImage(selected, surface, 1) : undefined);
  }

  async function cutSlideObjects(): Promise<void> {
    const item = currentSlide();
    const ids = slideSelectionRoots(list(item.elements), shapeIds);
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
    if (editor || slideTextWrites.size) await flushSlideEdits();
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
    const source = snapshotData ?? await readSlideClipboard(app);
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
    const { width, height } = slideDimensions(obj(snapshot.presentation), page);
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
    const { value, paragraphs } = slideClipboardInsertion(source, mode);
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
      propertiesTitle.querySelector<HTMLButtonElement>('button')?.focus({ preventScroll: true });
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
    const overlay = mountSlideMotionPath(app, surface, target, source, { motionOrigin: effect?.motionOrigin, motionAngle: effect?.motionAngle }, signal, (motionPath, handle) => app.act(async () => {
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
    if (kind === 'objects' && display.properties) slideObjectReveal = true;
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
    clearSlideFind?.();
    stopSlideTableTool();
    if (slidePathTarget) setSlidePathTarget();
    surface?.dispatchEvent(new Event(slideSurfaceDeactivated));
    slideAnimationPaneEvents?.abort();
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
    const shapes = new Map(slideTargets(list(page.elements)).map(({ shape }) => [text(shape.id), shape]));
    const playback = previewSlideAnimations(surface, effects, shapes, signal, !effect, prepareSlidePreviewMedia);
    app.act(async () => {
      try { await playback }
      catch (error) { if (!signal.aborted) throw error }
      finally { if (!signal.aborted) stopSlidePreview('animation') }
    });
  }

  function previewSlideBackground(fill: string | Fields): (() => void) | undefined {
    const surface = currentSlideSurface();
    if (!surface) return;
    const { width, height } = slideDimensions(obj(snapshot.presentation), currentSlide());
    const background = typeof fill === 'string' ? fill : fill.kind === 'pattern'
      ? slideBackgroundPattern(fill, width, height) : slidePaintCss(fill);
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
    const paintColor = slidePaletteCss(paint);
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
    const parent = slideTargets(list(item.elements)).find(({ shape }) => shape.id === first)?.parent;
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
    openSlideShapeMerge(app, anchor, label, node.parentElement, frame, signal, async () => {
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
    mountSlideCommentMarkers(app, surface, item, page, slideCommentSelection, (key, page, target) => {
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
  function syncRibbon(): void {
    slideSystem.sync();
    finalBanner.hidden = document?.format !== 'pptx' || !finalPresentation(obj(snapshot.presentation));
    resumeEditing.hidden = document?.mode !== 'edit';
    syncSlideSummary();
    if (!wordAssistance.pane.hidden) wordAssistance.update();
    if (slideFormattingPopup && !slideFormattingPopup.valid()) {
      slideFormattingPopup.dismiss();
      slideFormattingPopup = undefined;
    }
    if (slideChartDataPopup && !slideChartDataPopup.valid()) slideChartDataPopup.dismiss();
    if (slideChartToolPopup && !slideChartToolPopup.valid()) slideChartToolPopup.dismiss();
    if (!document || document.mode !== 'edit') return;
    quickPdf.hidden = quickPrint.hidden = quickPreview.hidden = document.format !== 'pptx';
    undo.disabled = !document.canUndo;
    redo.disabled = !document.canRedo;
    const formattingKey = slideFormattingTargetKey();
    if (slideFormattingInputActive()) return;
    const current = currentSlide();
    const shapes = slideTargets(list(current.elements)).map(({ shape }) => shape).filter(shape => shapeIds.includes(text(shape.id)));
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
        slideMasterSelection, switchSlideMaster, part => exportSlideBackground(undefined, part), previewSlideTheme)
        : slidesRibbon(view, obj(snapshot.presentation), { slide: current, shapes, shapeOrder: shapeIds, cellId: slideCell, cellEnd: slideCellEnd, sectionId: slideSection,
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
                app.act(()=>selectSlideAudience(app,displayPicker!,audience=>presentSlides(route,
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
          { copy: copySlideSelection, cut: cutSlideSelection, paste: pasteSlideSelection, pasteOptions: slidePasteOptions,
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
                const before = new Set(slideComments(current, slide + 1).map(item => item.key));
                composeSlideComment(app, anchor, slideId, { shapeId: shapes.length === 1 ? text(shapes[0]?.id) : undefined },
                  async command => {
                    await applyCommand({ command });
                    if (currentSlide().id !== slideId) return;
                    const added = slideComments(currentSlide(), slide + 1).find(item => !before.has(item.key));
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
              const frame = selectedMediaFrame();
              openSlideMediaTrim(view.tools, anchor, shape, signal => prepareSlidePreviewMedia(shape, signal),
                frame?.querySelector<HTMLMediaElement>('video,audio') ?? undefined, save);
            },
            linkVideo: file => rememberLinkedVideo(file),
            playMedia: () => selectedMediaFrame()?.querySelector<HTMLButtonElement>('.office-slide-media-controls button, .office-slide-play')?.click(),
            stopAnimation: () => stopSlidePreview('animation'), focusCanvas: () => currentSlideSurface()?.focus({ preventScroll: true }),
            drawMotion:(type,shapeId)=>{
              const surface=currentSlideSurface();
              const node=surface?.querySelector<HTMLElement>('[data-slide-shape="'+CSS.escape(shapeId)+'"]');
              const slideId=currentSlide().id;
              const known=new Set(list(currentSlide().animations).map(effect=>effect.id));
              if(!node||!surface||!slideId)return;
              stopSlidePreview('animation');
              drawSlideMotion(app,surface,node,type,request?.signal??viewEvents.signal,motionPath=>app.act(async()=>{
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
                  for (const preview of previews) preview.render(formatSlideTextSelection(preview.paragraphs, style, range));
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
              openSlideInkBrush(app, anchor, highlighter ? slideInkHighlighter : slideInkPen, brush => {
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
                slideTargets(list(owner.children)).some(({shape})=>shape.id===id));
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
              const paint = await pickSlidePixel(app, surface, () => rasterSlide(obj(snapshot.presentation),page), request.signal);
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
            inspectTiming: () => openSlideTimingInspection(app, scope, text(current.id), viewEvents.signal),
            preferPresenter,displayPicker: displayPicker ??= slideDisplayPicker(app, viewEvents.signal),
            countdown: () => openSlideCountdown(app, viewEvents.signal, () => {
              if (document?.format === 'pptx' && !ribbon.hidden) presentSlides('current');
            }),
            previewTheme: previewSlideTheme, chooseDesign: choosePresentationDesign,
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
              if (target) app.act(() => selectSlideAudience(app, anchor, audience => presentSlides('beginning',
                { audience, restoreFocus: target.restoreFocus }), target, displayPicker?.value));
            },
            chartData: editSlideChartData,
            chartTool: showSlideChartTool,
            overlayFocus: anchor => {
              const target = captureSlideOverlay(anchor);
              return target && (() => requestAnimationFrame(() => target.restoreFocus(true, true)));
            },
            propertiesOpen: show('properties') && slideInspector === 'properties',
            record: mode => openSlideRecording(app, mode, viewEvents.signal, () => {
              presentSlides('current', { recording: true });
              return slideshow;
            }, downloadOfficeAsset),
            protectPresentationCopy, comparePresentation,
            rehearse: onlyThisPage => presentSlides(onlyThisPage ? [text(currentSlide().id)] : 'beginning', { rehearsal: true }),
            keepInk: keepSlideInk, toggleKeepInk: () => { keepSlideInk = !keepSlideInk; syncRibbon() },
            exportObject: exportSlideObject, exportSource: exportSlidePictureSource, exportBackground: exportSlideBackground, prepareSvgPaint: prepareSlideSvgPaint,
            exportModel: model => downloadDocumentResource(text(model.resourceId),
              safeFilename(text(model.partPath).split('/').at(-1) ?? '', 'model.glb')),
            capture: openSlideScreenshot, recognizePicture: recognizeSlidePicture,
            insertQr: planSlideQr,
            copyReadingOrder: copySlideReadingOrder, spellPage: checkCurrentSlideSpelling, translateSelection: translateSlideSelection,
            editNotesPage: editSlideNotesPage, exportSlide: exportCurrentSlideRaster, exportPageImages: planPageImages, publishPresentation, exportNotes: exportSlideNotesDocument,
            replaceText: showSlideReplacement,
            findNext: anchor => app.act(()=>nextSlideMatch(anchor)),
            exportVideo: planSlideVideo,
            compressPictures: (slideId, ids, bySize) => {
              const revision = document?.revision;
              const signal = request?.signal;
              if (!signal || document?.mode !== 'edit') return;
              openSlidePictureCompression(app, list(obj(snapshot.presentation).slides), slideId, ids, signal,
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
                    downloadOfficeAsset(new Blob([new Uint8Array(files[name]!)], {
                      type: /\.png$/iu.test(name) ? 'image/png' : 'image/jpeg',
                    }), name);
                  } else downloadOfficeAsset(new Blob([new Uint8Array(officeArchive(files))], {
                    type: 'application/zip',
                  }), 'compressed-pictures.zip');
                }, bySize);
            },
            layoutPictures: layoutSlidePictures, adjustPictures: adjustSlidePictures, removePictureBackground: removeSlidePictureBackground, exportPictureSelection: exportSlidePictureSelection })
      : pdfRibbon(view, snapshot, pdfTarget, exportPdf, pdfReader?.annotations(pdf), pdfReader?.openView, {
        draw: pdfReader?.drawAnnotation,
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
          if (document?.revision===revision) await pastePdfClipboard(plain);
        }),
        findReplace:startPdfFindReplace,
        textBrush:pdfTextBrush?.revision===document.revision ? pdfTextBrush?.style : undefined,
        copyTextStyle:async target=>{
          const revision=document?.revision;
          const {content,document:source}=await get({view:'text-style-source',command:target},request?.signal);
          if (document?.mode!=='edit' || source.revision!==revision || document.revision!==revision) return;
          pdfTextBrush={revision:source.revision,style:content};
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
            async (outputIntent,page,overprint,cancel)=>(await get({view:'output-proof',outputIntent,page,overprint},cancel)).content);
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
          });
        },
        conformanceCopy: async () => {
          const signal=request?.signal;
          if(!signal) return;
          const {document:source,content:options}=await get({view:'conformance-copy-options'},signal);
          signal.throwIfAborted();
          showPdfConformanceCopy(app,options,signal,async (profile,cancel)=>{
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
          const { marks } = original.content as { marks: PdfRedactionMark[] };
          const filename = safeFilename(original.document.name.replace(/\.pdf$/iu, ''), 'document') + '-redacted.pdf';
          showPdfRedactedCopy(app, marks, { page, annotationId }, signal, async markIds => {
            const result = await get({ view: 'content-redacted-copy', markIds }, signal);
            signal.throwIfAborted();
            if (original.document.revision !== result.document.revision) {
              throw new Error(local(['请重新选择 PDF 遮盖标记', 'Choose the PDF redaction marks again']));
            }
            const bytes = Uint8Array.from(atob(text(result.content.base64)), char => char.charCodeAt(0));
            downloadOfficeAsset(new Blob([bytes], { type: 'application/pdf' }), filename);
          });
        },
        open: () => showPdfInspector(true),
        openForm: () => showPdfInspector(false),
        signatures: inspectPdfSignatures,
        protection: protectPdf,
        openOcr: () => showPdfInspector('ocr'),
        editOcr: (page, blockRef, value) => preparePdfOcrCommand({ page, blockRef, text: value }, document?.revision ?? -1),
        openScan: () => showPdfInspector('scan'),
        compare: choosePdfComparison,
        composeScan: () => openPdfScanComposer(app, scope.workspace, tab),
        exportPageText: () => {
          const pages = selectedPdfPages();
          return exportPdf('text', { pageNumbers: pages.length ? pages : [pdf] });
        },
        next: () => {
          const items = pdfReviewAnnotations(list(snapshot.annotationIndex), pdfReviewAuthor);
          if (!items.length) return;
          const index = items.findIndex(item => item.id === pdfTarget.annotation?.id);
          showReviewAnnotation(items[(index + 1) % items.length]!);
        },
        hasNext: pdfReviewAnnotations(list(snapshot.annotationIndex), pdfReviewAuthor).length > 0,
        export: onlySelected => {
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
    officeRibbon.update(tabs, preferred);
    if (document.format === 'pptx') syncSlideMediaButton();
    syncPdfSelectionStatus();
    renderInspector();
    syncSlidePreviewControls();
    paintSlideTextRange();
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
      syncRibbon();
    };
    ribbonFrame = requestAnimationFrame(refresh);
  }
  function syncPdfSelectionStatus(): void {
    const caption = document?.format === 'pdf' && document.mode === 'edit' ? pdfSelectionCaption(pdfTarget) : undefined;
    pdfSelectionStatus.hidden = !caption;
    pdfSelectionStatus.textContent = caption ? local(caption) : '';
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
    const animationOpen = document?.format === 'pptx' && document.mode === 'edit' && !slideMasterSelection
      && !properties.hidden && slideInspector === 'animation';
    documentRoot.toggleAttribute('data-slide-animation-open', animationOpen);
    syncSlideMotionPath();
    syncSlideCommentMarkers();
    if (animationOpen) for (const marker of documentRoot.querySelectorAll<HTMLElement>('[data-slide-animation-marker]')) {
      marker.setAttribute('aria-pressed', String(marker.dataset.slideAnimationMarker === activeSlideAnimation));
    }
    if (!animationOpen) {
      stopSlidePreview('animation');
      slideAnimationPaneEvents?.abort();
      slideAnimationPaneEvents = undefined;
    }
    const active = window.document.activeElement;
    const focusInInspector = active instanceof HTMLElement && inspector.contains(active);
    if (!document || properties.hidden || focusInInspector
      && (document.format !== 'pptx' || slideInspector !== 'diagram' && active.matches('input,select,textarea'))) return;
    const diagramPage = document.format === 'pptx' && document.mode === 'edit' && !slideMasterSelection
      && slideInspector === 'diagram' ? currentSlide() : undefined;
    const diagramShape = diagramPage && shapeIds.length === 1
      ? slideTargets(list(diagramPage.elements)).find(({ shape }) => shape.id === shapeIds[0] && shape.type === 'diagram')?.shape : undefined;
    const focusedDiagramControl = focusInInspector && active instanceof HTMLElement ? active.dataset.slideDiagramFocus : undefined;
    if (diagramShape && slideDiagramPane?.shape === diagramShape && inspector.contains(slideDiagramPane.pane)) {
      slideDiagramPane.sync(slideDiagramSelection?.nodeId ?? '');
      return;
    }
    const objectSlide = document.format === 'pptx' && document.mode === 'edit' && !slideMasterSelection
      && slideInspector === 'objects' ? currentSlide() : undefined;
    const objectSelection = objectSlide ? JSON.stringify([objectSlide.id, shapeIds.at(-1)]) : '';
    const revealObject = slideObjectReveal || objectSelection !== slideObjectSelection;
    if (objectSlide && slideObjectList?.slide === objectSlide && inspector.contains(slideObjectList.root)) {
      slideObjectList.update(shapeIds, revealObject);
      slideObjectSelection = objectSelection;
      slideObjectReveal = false;
      return;
    }
    const objectScroll = objectSlide && slideObjectList?.slide.id === objectSlide.id ? properties.scrollTop : undefined;
    const focusedObjectRow = focusInInspector ? active.closest<HTMLElement>('[data-slide-object]') : undefined;
    const focusedRow = focusedObjectRow?.dataset.slideObject;
    const focusedIndex = focusedObjectRow ? [...focusedObjectRow.querySelectorAll('button')].findIndex(button => button === active) : -1;
    const focusedEffect = focusInInspector ? active.closest<HTMLElement>('[data-slide-animation]')?.dataset.slideAnimation : undefined;
    const focusedEffectControl = focusedEffect && active instanceof HTMLElement ? active.dataset.animationControl : undefined;
    const focusedPreview = focusInInspector && active instanceof HTMLElement
      ? active.closest('.office-slide-animation-preview-controls') && (active.dataset.slidePreviewStop ? 'stop' : 'play')
      : undefined;
    const heading = propertiesTitle.querySelector('span');
    slidePropertyContext.hidden = true;
    if (heading) heading.textContent = local(document.format === 'pptx' && !slideMasterSelection && slideInspector === 'comments'
      ? ['批注', 'Comments'] : document.format === 'pptx' && !slideMasterSelection && slideInspector === 'reading-order'
      ? ['阅读顺序', 'Reading order'] : document.format === 'pptx' && !slideMasterSelection && slideInspector === 'animation'
      ? ['动画', 'Animations'] : document.format === 'pptx' && !slideMasterSelection && slideInspector === 'objects'
        ? ['选择窗格', 'Selection pane'] : diagramPage ? ['图示文本', 'SmartArt text'] : document.format === 'pdf' && pdfOcrVisible ? ['扫描识别', 'Scan recognition']
        : document.format === 'pdf' && pdfScanVisible ? ['扫描校正', 'Correct scan'] : ['属性', 'Properties']);
    endBackgroundPreview?.();
    endBackgroundPreview = undefined;
    inspector.replaceChildren();
    slideObjectList = undefined;
    slideDiagramPane = undefined;
    slideObjectSelection = '';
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
      if (slideInspector === 'background' && document.mode === 'edit' && slideContext) {
        if (heading) heading.textContent = local(['设置背景格式', 'Format background']);
        endBackgroundPreview = slideContext.background(inspector);
        return;
      }
      if (slideInspector === 'diagram') {
        if (!diagramShape) {
          inspector.append(element('p', 'muted', local(['请选择要编辑的图示。', 'Select a SmartArt graphic to edit.'])));
          return;
        }
        const nodes = slideDiagramNodes(diagramShape);
        const prior = slideDiagramSelection && slideDiagramSelection.slideId === item.id && slideDiagramSelection.shapeId === diagramShape.id
          ? slideDiagramSelection.nodeId : undefined;
        const selected = nodes.find(node => node.id === prior) ?? nodes[0];
        const command = async (kind: string, values: Fields) => {
          await pendingMutation;
          if (currentSlide().id !== item.id || shapeIds.length !== 1 || shapeIds[0] !== diagramShape.id)
            throw new Error(local(['所选图示已更改，请重新选择节点。', 'The selected SmartArt changed. Select its node again.']));
          await applyCommand({ command: { kind: 'presentation.' + kind, slideId: item.id, shapeId: diagramShape.id, ...values } });
          if (kind === 'insertDiagramNode' && slideDiagramPane && currentSlide().id === item.id &&
            slideDiagramPane.shape.id === diagramShape.id && slideInspector === 'diagram') {
            const inserted = slideDiagramNodes(slideDiagramPane.shape).find(node => !nodes.some(old => old.id === node.id));
            if (inserted) {
              selectSlideDiagramNode(currentSlide(), slideDiagramPane.shape, text(inserted.id));
              const field = slideDiagramPane.pane.querySelector<HTMLInputElement>('[data-slide-diagram-focus="text"]');
              field?.focus();
              field?.select();
            }
          }
        };
        slideDiagramPane = mountSlideDiagramPane(app, inspector, diagramShape, nodeId =>
          selectSlideDiagramNode(item, diagramShape, nodeId), command);
        if (selected) selectSlideDiagramNode(item, diagramShape, text(selected.id));
        const focus = focusedDiagramControl && slideDiagramPane.pane.querySelector<HTMLElement>(
          '[data-slide-diagram-focus="' + CSS.escape(focusedDiagramControl) + '"]:not(:disabled)');
        if (focus) focus.focus({ preventScroll: true });
        else if (focusedDiagramControl && selected) slideDiagramPane.pane.querySelector<HTMLElement>(
          '[data-slide-diagram-focus="' + CSS.escape(text(selected.id)) + '"]')?.focus({ preventScroll: true });
        return;
      }
      if (slideInspector === 'animation') {
        slideAnimationPaneEvents?.abort();
        slideAnimationPaneEvents = new AbortController();
        mountSlideAnimationPane(app, inspector, item, previewSlideAnimation, editSlideAnimation, {
          signal: AbortSignal.any([request?.signal ?? viewEvents.signal, slideAnimationPaneEvents.signal]), active: activeSlideAnimation,
          select: effect => selectSlideAnimation(text(effect.id), text(effect.targetShapeId)),
          stopPreview: () => stopSlidePreview('animation'),
          objects:()=>toggleSlideInspector('objects'),
        });
        syncSlidePreviewControls();
        const previewSelector = focusedPreview && '.office-slide-animation-preview-controls button'
          + (focusedPreview === 'stop' ? '[data-slide-preview-stop]:not(:disabled)' : '[data-slide-animation-preview]:not(:disabled)');
        const focusedControl = focusedEffect ? inspector.querySelector<HTMLButtonElement>(
          '[data-slide-animation="' + CSS.escape(focusedEffect) + '"] button[data-animation-control="'
            + CSS.escape(focusedEffectControl ?? 'select') + '"]:not(:disabled)') : undefined;
        (focusedControl ?? (previewSelector ? inspector.querySelector<HTMLButtonElement>(previewSelector) : undefined)
          ?? (focusedPreview ? inspector.querySelector<HTMLButtonElement>('.office-slide-animation-preview-controls button:not(:disabled)') : undefined))
          ?.focus({ preventScroll: true });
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
          filter: author => { slideCommentSelection.author = author; if (editing) syncRibbon(); else renderInspector() },
          showResolved: visible => { slideCommentSelection.showResolved = visible; if (editing) syncRibbon(); else renderInspector() },
          locate: locateSlideComment, write: dispatch,
        });
        return;
      }
      if (slideInspector !== 'properties') {
        const select = (id: string, additive = false) => {
          const surface = documentRoot.querySelector('.slide-surface[data-document-page="' + (slide + 1) + '"]');
          setSlideSelection(nextSlideSelection(id, additive), surface);
        };
        const write = (mutation: Fields) => applyCommand({ command: mutation });
        if (slideInspector === 'reading-order') mountSlideReadingOrder(app, inspector, item, shapeIds, select, write);
        else {
          const slideId = text(item.id);
          const collapsed = collapsedSlideObjectGroups.get(slideId) ?? new Set<string>();
          collapsedSlideObjectGroups.set(slideId, collapsed);
          slideObjectList = mountSlideObjectList(app, inspector, item, { collapsed, select, command: write, refresh: renderInspector });
          if (objectScroll !== undefined) properties.scrollTop = objectScroll;
          slideObjectList.update(shapeIds, revealObject);
          slideObjectSelection = objectSelection;
          slideObjectReveal = false;
        }
        if (focusedRow) {
          const row = [...inspector.querySelectorAll<HTMLElement>('[data-slide-object]')].find(item => item.dataset.slideObject === focusedRow);
          const previous = row?.querySelectorAll<HTMLButtonElement>('button')[focusedIndex];
          (previous && !previous.disabled ? previous : row?.querySelector<HTMLElement>('button:not(:disabled)'))?.focus({ preventScroll: true });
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
        if (request) mountSlideGeometry(app, inspector, item, selected, mutation => command({ command: mutation }), request.signal);
      }
      for (const shape of selected) {
        if (selected.length > 1) property(['对象', 'Object'], text(shape.name ?? shape.id));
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
      details.open = slideInfoExpanded ?? !selected.length;
      const info = element('div', 'slide-property-summary');
      const summary = element('summary', '', local(['幻灯片信息', 'Slide information']));
      summary.addEventListener('click', () => { slideInfoExpanded = !details.open });
      details.append(summary, info);
      property(['文件', 'File'], document.name, info);
      property(['幻灯片', 'Slide'], text(item.name) || String(slide + 1), info);
      property(['版式', 'Layout'], text(obj(item.layout).name), info);
      property(['对象数量', 'Objects'], String(shapes.length), info);
      for (const comment of list(item.comments)) property(['批注', 'Comment'], text(comment.text), info);
      inspector.append(details);
    } else {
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
        const editProperties = pdfObjectProperties(app,selection,edit=>applyPdfObjectProperty(edit,revision,selection));
        if (editProperties) inspector.append(editProperties);
      }
      if (pdfReviewVisible) {
        mountPdfReview(app, inspector, list(snapshot.annotationIndex), text(pdfTarget.annotation?.id), pdfReviewAuthor, author => {
          pdfReviewAuthor = author;
          renderInspector();
          scheduleRibbon();
        }, showReviewAnnotation, downloadDocumentResource, pdfExpandedThreads, renderInspector);
      } else {
        for (const annotation of pdfReader?.annotations(pdf) ?? list(list(snapshot.pages).find(page => page.pageNumber === pdf)?.annotations)) {
          property(['批注', 'Annotation'], text(annotation.contents ?? annotation.text));
        }
        mountPdfFormFields(app, inspector, orderPdfFormFields(list(snapshot.formFields), list(snapshot.annotationTabOrders)), (fieldName, value) =>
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
      export: async (pageNumbers, mode, template, signal) =>
        (await get({ view: 'scan-export', pageNumbers, mode, template }, signal)).content as ScanExport,
    });
    if (pdfOcrVisible) pdfOcr ??= createPdfOcrPanel(app, {
      selection: () => {
        const bounds = pdfTarget.selectedArea ? pdfTarget.box : undefined;
        const region: PdfOcrBox | undefined = bounds ? [bounds.x, bounds.y, bounds.x+bounds.width, bounds.y+bounds.height] : undefined;
        return { page: region ? pdfTarget.page : pdf, total: number(snapshot.pageCount), region };
      },
      revision: () => document?.revision ?? -1,
      languages: async signal => (await get({ view: 'ocr-languages' }, signal)).content as { available: boolean; languages: string[] },
      recognize: async (page, languages, signal, region) =>
        (await get({ view: 'ocr', page, languages, ...(region ? { region } : {}) }, signal)).content as PdfOcrResult,
      locate: (page, bounds) => pdfReader?.showOcrRegion(page, bounds),
      write: async (pages, revision, editable, signal) => {
        if (editable) {
          await applyCommand({ edit: await preparePdfOcrCommand({ pages }, revision, signal) });
          return;
        }
        const state = await app.api<View>('document.status', scope);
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
        pdfComparison = openPdfComparison(app, pdf, async (leftPage, rightPage, signal) => {
          const result = await get({ view: 'compare-pdf', referenceId, leftPage, rightPage }, signal);
          return result.content as PdfComparison;
        });
      },
    });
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
    pdfReader?.showAnnotation(annotation);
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
      const dialog = openSlideNotesPage(app, item, master, { width: number(size.width), height: number(size.height) },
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

  async function mountSlideForExport(deck: Fields, page: Fields): Promise<HTMLElement> {
    const { width, height } = slideDimensions(deck, page);
    if (!document || !request) throw new DOMException('The presentation has closed.', 'AbortError');
    const rendering = slideAssetScope(AbortSignal.any([viewEvents.signal,request.signal]), document.revision,document.astRevision);
    const item = { ...page, hidden:false };
    const capture = slideSurface(deck,item,'print',undefined,slideCanvas(deck,item,true),undefined,rendering);
    capture.style.cssText += `;position:relative;inline-size:${width / 9525}px;block-size:${height / 9525}px;box-shadow:none;margin:0;`;
    const stage = element('div');
    stage.style.cssText = 'position:fixed;top:0;left:-100000px;pointer-events:none;';
    stage.setAttribute('aria-hidden', 'true');
    stage.append(capture);
    window.document.body.append(stage);
    try {
      // Picture loading may still be assigning src, in particular after the first
      // unsaved edit. Wait for the resource and any effect/fallback decode before cloning.
      await Promise.all([rendering.ready(),waitForSlideBackgrounds(capture),waitForSlideTextPaint(capture)]);
      await window.document.fonts.ready;
      return capture;
    } catch (error) { stage.remove(); throw error }
  }

  async function rasterSlide(deck: Fields, page: Fields, density?: number, transparent = false): Promise<Blob> {
    const capture = await mountSlideForExport(deck, page);
    if (transparent) capture.style.background = 'none';
    try { return await exportSlideObjectImage(capture, capture, density) }
    finally { capture.parentElement?.remove() }
  }

  async function publishPresentation(initial:'pdf'|'png'|'pictures') {
    await flushSlideEdits();
    await pendingMutation;
    if(!document || !request || document.format!=='pptx')return;
    const {revision}=document;
    openPresentationOutput(app,tab,id,initial,request.signal,(source,signal)=>{
      const work=slideAssetScope(signal,revision,undefined,resource=>app.api<{mime:string;base64:string}>(
        'document.resource',{...scope,id:source.id,revision:source.revision,resource},signal));
      return {
        draw:page=>slideSurface(source.deck,page,'print',undefined,slideCanvas(source.deck,page,true),undefined,work),
        ready:async () => { await work.ready() },
      };
    });
  }

  async function planPageImages(): Promise<void> {
    await commitInput(true);
    await pendingMutation;
    if (!document || !request) return;
    const { signal } = request, { name, revision } = document;
    const deck = obj(snapshot.presentation);
    const pages = list(deck.slides);
    if (!pages.length || signal.aborted) return;
    const check = () => {
      signal.throwIfAborted();
      if (document?.revision !== revision) throw new Error(local(['文稿已修改，请重新预览', 'Presentation changed. Reopen the preview.']));
    };
    openPageImages(app, {
      name: safeFilename(name.replace(/\.[^.]+$/u, ''), 'slides'), count: pages.length, current: slide + 1, signal,
      render: async (page, density, transparent) => {
        check();
        const blob = await rasterSlide(deck, pages[page-1]!, density, transparent);
        check();
        return blob;
      },
      download: async (file, filename) => {
        const state = await app.api<View>('document.status', scope, signal);
        check();
        if (state.revision !== revision) throw new Error(local(['文稿已修改，请重新预览', 'Presentation changed. Reopen the preview.']));
        downloadOfficeAsset(file, filename);
      },
    });
  }

  function exportCurrentSlideRaster(): Promise<void> {
    const deck = obj(snapshot.presentation);
    const page = currentSlide();
    return runSlideTask('image', async () => {
      downloadOfficeAsset(await rasterSlide(deck, page), safeFilename(slideTitle(page), 'slide') + '.png');
    });
  }

  function planSlideVideo(anchor: HTMLElement): void {
    const current = document;
    if (!current) return;
    const looping = obj(obj(snapshot.presentation).showProperties).loop === true;
    app.form(anchor, [
      { id: 'fallback', label: local(['无计时页的停留毫秒数', 'Untimed slide duration (ms)']), type: 'number', value: '5000' },
      { id: 'fps', label: local(['每秒帧数', 'Frames per second']), value: '30',
        options: ['30','24','15'].map(value => ({ value, label: value })) },
      { id: 'style', label: local(['导出内容', 'Export content']), value: 'show', options: [
        { value: 'show', label: local(['放映效果和本地音轨', 'Animations and local audio']) },
        { value: 'posters', label: local(['静态页面，无声硬切', 'Static slides, silent cuts']) },
      ] },
      ...(looping ? [{ id: 'rounds', label: local(['循环放映次数', 'Show repetitions']), type: 'number' as const, value: '' }] : []),
      { id: 'events', type: 'textarea', value: '', label: local([
        '每行一项，按放映次序计毫秒。示例「顺序 1 3 1」「1 500 1200」「1.90 500」「暂停 1 800 300」「结束 1 2000」。暂停时长另计，未指定的手动媒体显示封面',
        'One per line, in ms by occurrence. Try “route 1 3 1”, “1 500 1200”, “1.90 500”, “pause 1 800 300”, “end 1 2000”. Pauses add time. Unscheduled manual media show posters.',
      ]) },
      { id:'output', label:local(['视频保存路径（可选 .webm）','Video path (optional .webm)']),value:'' },
    ], async ({ fallback, fps, rounds, events = '', style, output = '' }) => {
      if(output.trim()&&!/\.webm$/iu.test(output.trim()))throw new Error(local(['请使用 .webm 文件名','Use a .webm filename']));
      const fallbackMs = Number(fallback);
      if (!Number.isSafeInteger(fallbackMs) || fallbackMs <= 0) throw new RangeError(local(['请输入有效的停留时间', 'Enter a valid slide duration']));
      await pendingMutation;
      if (document?.id !== current.id) return;
      const revision = document.revision;
      const signal = AbortSignal.any([viewEvents.signal, request?.signal ?? viewEvents.signal]);
      const check = () => {
        signal.throwIfAborted();
        if (disposed || document?.id !== current.id || document.revision !== revision)
          throw new Error(local(['演示文稿已更新，请重新导出', 'The presentation changed. Export again.']));
      };
      const deck = obj(snapshot.presentation);
      const pages = slidesInShowOrder(deck, 'beginning');
      const size = slideDimensions(deck, pages[0] ?? {});
      const plan = planVideo(pages, { settings: obj(deck.showProperties), fallback: fallbackMs, rounds: looping ? Number(rounds) : 1,
        posters: style === 'posters', events, media: async id => {
          check();
          const url = await slideMediaUrl(id);
          check();
          const asset = slideMediaSources.get(id.replace(/^echo-resource:/u, ''));
          if (!asset?.blob || asset.url !== url) throw new Error(local(['媒体版本已失效', 'The media version expired']));
          return { url, blob: asset.blob };
        },
        surface: page => mountSlideForExport(deck, page), signal, check });
      const video = await exportSlideVideo(plan.pages, size.width / size.height, signal, Number(fps), plan.audio);
      check();
      if(output.trim()){
        const base64=await presentationOutputBase64(video);
        check();
        const result=await app.api<{path:string}>('document.save',{...scope,revision,path:output.trim(),copy:'pptx-output',base64},signal);
        app.alert(local(['已输出视频 ','Exported video '])+result.path);
      }else downloadOfficeAsset(video, safeFilename(current.name.replace(/\.\w+$/u, ''), 'presentation') + '.webm');
    },local(['输出','Export']),undefined,{label:local(['输出为视频','Export video'])});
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
    } else source = await rasterSlide(deck, page);
    await guard();
    const { width, height } = slideDimensions(deck, page);
    const name = safeFilename(slideTitle(page), 'slide') + '-capture.png';
    await openSlideCapture(app, { signal, source, recognize: recognizeSlideImage, save: image => downloadOfficeAsset(image, name),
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
    const { resource } = slidePictureResources(shape);
    if (!id || !slideId || !resource) return;
    const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource, revision }, signal);
    const original = decodePictureData(asset.base64);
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
      : await exportSlideObjectImage(node, surface), signal);
    await checkSource();
    showSlideOcr(app, result, signal, document?.mode !== 'edit' ? undefined : async value => {
      await checkSource();
      if (document?.mode !== 'edit') throw new Error(local(['文稿已变为只读。', 'The presentation is now read-only.']));
      const { width, height } = slideDimensions(obj(snapshot.presentation), currentSlide());
      await applyCommand({ command: { kind: 'presentation.addTextShape', slideId, fromPicture,
        bounds: { x: Math.round(width * .1), y: Math.round(height * .1), width: Math.round(width * .8), height: Math.round(height * .8) },
        paragraphs: value.split('\n').map(line => ({ runs: [{ text: line }] })) } });
    });
  }

  function copySlideReadingOrder(): void {
    const value = slideReadingText(currentSlide());
    if (value) app.act(() => navigator.clipboard.writeText(value));
  }

  let proofingLanguage='';
  function checkCurrentSlideSpelling(settings=false): void {
    const page = currentSlide();
    const value = slideReadingText(page);
    const language = slideTargets(list(page.elements)).flatMap(({ shape }) => list(obj(shape.textBody).paragraphs))
      .flatMap(paragraph => list(paragraph.runs)).map(run => text(run.language)).find(Boolean)
      || (/\p{Script=Han}/u.test(value) ? app.language : 'en-US');
    const revision=document?.revision;
    app.act(() => slideSpelling(app,{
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

  async function exportSlideBackground(id?: string, design?: Fields): Promise<void> {
    const presentation = obj(snapshot.presentation);
    const slide = design ?? (id ? list(presentation.slides).find(item => item.id === id) : currentSlide());
    if (!slide) return;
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
  async function layoutSlidePictures(slideId: string, shapes: Fields[], stitchBounds?: Fields, carousel = false): Promise<void> {
    app.popups.closeAll();
    await pendingMutation;
    const signal = request?.signal, revision = document?.revision;
    if (!signal || document?.mode !== 'edit' || currentSlide().id !== slideId) return;
    const images: ImageBitmap[] = [];
    const dimensions: { width: number; height: number }[] = [];
    try {
      const size = slideDimensions(obj(snapshot.presentation), currentSlide());
      if (carousel) {
        const surface=currentSlideSurface();
        if (!surface) return;
        openPictureCarousel(app,size,surface,shapes,signal,async options=>{
          const state = await app.api<View>('document.status', scope, signal);
          if (state.revision !== revision || state.mode !== 'edit' || currentSlide().id !== slideId || document?.revision !== revision) {
            throw new Error(local(['图片已变化，请重新打开轮播', 'Pictures changed. Reopen the carousel.']));
          }
          await applyCommand({command:{kind:'presentation.processPictures',slideId,shapeIds:shapes.map(s=>text(s.id)),...options}});
        });
        return;
      }
      for (const shape of shapes) {
        const resource = slidePictureResources(shape).resource;
        const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource }, signal);
        const image = await pictureBitmap(decodePictureData(asset.base64), asset.mime);
        try {
          dimensions.push({ width: image.width, height: image.height });
          const scale = Math.min(1, 720 / Math.max(image.width, image.height));
          images.push(await createImageBitmap(image, { resizeWidth: Math.max(1, Math.round(image.width * scale)),
            resizeHeight: Math.max(1, Math.round(image.height * scale)) }));
        } finally { image.close() }
        signal.throwIfAborted();
      }
      openPictureLayout(app, size, shapes, images, signal, async (shapeIds, options) => {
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
      const result = await get({ view: 'presentation-export-pictures', picturePositions:picturePositions(items), format: 'image/png', adjustment }, signal);
      check(result.document);
      return result.content;
    };
    openPictureAdjustment(app, mode, list(obj(snapshot.presentation).slides), slideId, shapes, signal, {
      preview: async (picture, adjustment) => {
        const result = await render([picture], adjustment);
        const correction = obj((result.members as Fields[])[0]).correction;
        return { base64: text(result.base64), ...(typeof correction === 'number' ? { correction } : {}) };
      },
      apply: async (items,adjustment) => {
        check(await app.api<View>('document.status', scope, signal));
        const pages = new Map<string,string[]>();
        for (const {slideId:page,shapeId} of picturePositions(items)) {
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
        downloadOfficeAsset(new Blob([decodePictureData(text(base64))], { type: text(mime) }), text(filename));
      },
    });
  }

  async function removeSlidePictureBackground(slideId: string, shape: Fields): Promise<void> {
    app.popups.closeAll();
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
    const positions=picturePositions(shapes);
    if (!document || currentSlide().id!==slideId) return;
    if (settings.local) {
      const name = shapes.length===1 ? pictureExportNames(shapes.map(shape=>({
        part:slidePictureResources(shape).resource,name:text(shape.name),
      })),settings)[0]! : 'slide-pictures.zip';
      openPathPicker(app,{kind:'save',title:local(['另存图片','Save pictures']),accept:app.tr('save'),
        workspace:scope.workspace,path:document.path,name,
        async confirm([path]) {
          const save=(overwriteVersion?:string)=>app.api<{path:string;existingVersion?:string}>('document.save',
            {...scope,copy:'pptx-pictures',path,revision,picturePositions:positions,...settings,overwriteVersion},signal);
          const check=await save();
          if (check.existingVersion) {
            if (!await confirmPresentationReplace(app,check.path)) throw new Error(local(['未替换文件，请更改名称或取消。','No file replaced. Choose another name or cancel.']));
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

  function openSlideEmbeddedObject(anchor: HTMLElement, surface: HTMLElement, page: Fields, shape: Fields, signal: AbortSignal): void {
    if (signal.aborted || !anchor.isConnected || currentSlide().id !== page.id) return;
    const embedded = obj(shape.embeddedObject);
    const linked = embedded.kind === 'linked';
    const target = text(embedded.externalTarget);
    const hasSource = !linked && typeof embedded.byteLength === 'number';
    const caption = text(embedded.name || shape.name) || local(['嵌入对象', 'Embedded object']);
    const panel = element('div', 'menu office-slide-embedded-panel');
    panel.setAttribute('aria-label', caption);
    panel.append(element('strong', '', caption));
    const reason = linked ? target
      ? local(['此对象引用外部文件。复制地址后可在对应应用中打开。', 'This object refers to an external file. Copy its address to open it in the corresponding app.'])
      : local(['找不到此链接对象的文件地址。', 'The file address for this linked object is unavailable.'])
      : hasSource
        ? local(['画布只能显示此 OLE 对象的预览。下载附件后可在对应应用中打开。', 'The canvas can display a preview of this OLE object. Download its attachment to open it in the corresponding app.'])
        : local(['文稿中找不到嵌入源文件。', 'The embedded source file is missing from this presentation.']);
    panel.append(element('p', '', reason));
    const actions = element('div', 'office-slide-embedded-actions');
    const lifetime = new AbortController();
    if (hasSource) actions.append(button(local(['下载附件', 'Download attachment']), () => app.act(async () => {
      const { content } = await get({ view: 'presentation-attachment', slideId: page.id, shapeId: shape.id }, lifetime.signal);
      lifetime.signal.throwIfAborted();
      const bytes = Uint8Array.from(atob(text(content.base64)), character => character.charCodeAt(0));
      downloadOfficeAsset(new Blob([bytes], { type: 'application/octet-stream' }), safeFilename(text(content.name), 'attachment.bin'));
    })));
    if (document?.mode === 'edit' && embedded.editableWorkbook && !obj(shape.locks).noSelect) {
      const current = document;
      const picker = element('select', 'office-select');
      picker.setAttribute('aria-label', local(['嵌入单元格', 'Embedded cell']));
      const input = window.document.createElement('input');
      input.setAttribute('aria-label', local(['单元格新值', 'New cell value']));
      const note = element('p');
      const controls = element('div', 'office-slide-embedded-actions');
      let snapshotId: unknown;
      let cells: Fields[] = [];
      let offset = 0;
      function select() {
        const item = cells[picker.selectedIndex];
        input.type = typeof item?.value === 'number' ? 'number' : 'text';
        input.step = 'any';
        input.value = String(item?.value ?? '');
        input.disabled = submit.disabled = !item;
      }
      picker.addEventListener('change', select);
      const submit = button(local(['应用数据', 'Apply value']), () => app.act(async () => {
        const item = cells[picker.selectedIndex];
        if (!item || current !== document || lifetime.signal.aborted) return;
        const numeric = typeof item.value === 'number';
        if (numeric && !Number.isFinite(input.valueAsNumber)) throw new Error(local(['请输入有效数字', 'Enter a valid number']));
        const change = { sheet:item.sheet, cell:item.cell, expected:item.value, value:numeric ? input.valueAsNumber : input.value };
        await applyCommand({ command: { kind: 'presentation.setEmbeddedWorkbookCells',
          slideId:page.id, shapeId:shape.id, changes:[change] } });
        close();
      }));
      const back = button(local(['上一组', 'Previous cells']), () => app.act(() => load(offset - 64)));
      const next = button(local(['下一组', 'Next cells']), () => app.act(() => load(offset + 64)));
      controls.append(back, next, submit);
      async function load(start: number) {
        const selector = { scope:'shape', slideId:page.id, shapeId:shape.id, detail:true, offset:start, limit:64, snapshot:snapshotId };
        const {content} = await get({view:'pptx-agent-ast', selector}, lifetime.signal);
        lifetime.signal.throwIfAborted();
        snapshotId = content.snapshot;
        const object = obj(obj(obj(content.pptx).shape).embeddedObject);
        const data = obj(obj(object.workbook).cells);
        cells = list(data.items).filter(item => item.writable);
        offset = start;
        back.disabled = start === 0;
        next.disabled = data.nextOffset === undefined;
        note.textContent = local(['预览显示修改处附近的值，公式由表格软件重新计算。', 'The preview shows nearby values. Recalculate formulas in the spreadsheet application.'])
          + ' ' + (start + 1) + '–' + Math.min(start + 64, Number(data.total)) + ' / ' + data.total;
        picker.replaceChildren(...cells.map(item => new Option(String(item.sheet) + '!' + item.cell + '  ' + String(item.value).slice(0,48))));
        if (!cells.length) picker.append(new Option(local(['本组无可编辑值', 'No editable values in this group'])));
        select();
        picker.focus();
      }
      const edit = button(local(['编辑嵌入数据', 'Edit workbook values']), () => app.act(async () => {
        edit.disabled = true;
        try {
          await load(0);
          actions.before(note);
          actions.before(picker, input, controls);
          edit.remove();
          picker.focus();
        } finally { edit.disabled = false; }
      }));
      actions.append(edit);
    }
    if (linked && target) actions.append(button(local(['复制源地址', 'Copy source address']), () => app.act(async () => {
      await navigator.clipboard.writeText(target);
      close();
    })));
    actions.append(button(local(['关闭', 'Close']), () => close()));
    panel.append(actions);
    // Let the popup observe its content after the asynchronous workbook
    // controls are mounted, including when the initial panel was shorter.
    const content=element('div','office-slide-embedded-content');
    content.append(...Array.from(panel.childNodes));
    panel.append(content);
    if (!shapeIds.includes(text(shape.id)) || shapeIds.length !== 1) selectSlideShape(anchor, undefined);
    closeSlideTools?.();
    anchor.focus({ preventScroll: true });
    anchor.dataset.slideEmbeddedOpen = '';
    const close = app.popups.dialog(anchor, panel, () => {
      delete anchor.dataset.slideEmbeddedOpen;
      lifetime.abort();
      if (!signal.aborted && anchor.isConnected && currentSlide().id === page.id && panel.contains(window.document.activeElement))
        anchor.focus({ preventScroll: true });
    });
    surface.addEventListener(slideSurfaceDeactivated, close, { once: true, signal: lifetime.signal });
    signal.addEventListener('abort', close, { once: true, signal: lifetime.signal });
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
    const cancel = playSlideTransition(surface, transition, fallback, {
      preview: true, source: list(previous?.elements), destination: list(current.elements),
      surface: previous && previewUsesPreviousSlide(transition, fallback)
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
          const url = await slideMediaUrl(sound);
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

  function slidesInShowOrder(base: Fields, show: 'beginning' | 'current' | string[]): Fields[] {
    return pptxShowOrder(list(base.slides), list(base.customShows), obj(obj(base.showProperties).selection), show, slide);
  }

  function presentSlides(show: 'beginning' | 'current' | string[],
    options: { audience?: SlideAudience; rehearsal?: boolean; recording?: boolean; restoreFocus?: () => void } = {}): void {
    stopSlidePreview();
    if (slideTableTool) {
      stopSlideTableTool();
      scheduleRibbon();
    }
    const base = obj(snapshot.presentation);
    const all = list(base.slides);
    const settings = obj(base.showProperties);
    const slides = slidesInShowOrder(base, show);
    if (!slides.length) return;
    const kiosk = settings.mode === 'kiosk' && !options.rehearsal && !options.recording && !options.audience;
    let loop = !options.rehearsal && (kiosk || settings.loop === true);
    const useTimings = settings.useTimings !== false && !options.rehearsal;
    let current = show === 'current' ? Math.max(0, slides.indexOf(all[slide]!)) : 0;
    const advanceClock = pptxAdvanceClock({now:()=>performance.now(),
      set:(callback,ms)=>window.setTimeout(callback,ms), clear:id=>window.clearTimeout(id)});
    let blank: '' | 'black' | 'white' = '';
    let hoveredShape: HTMLElement | undefined;
    const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    slideshow?.close();
    const returnFocus = window.document.activeElement;
    // Navigating in a show can rebuild the ribbon before the dialog closes.
    // Retain a command identity only for this document's own ribbon.
    const sourceId = document?.id;
    const trigger = returnFocus instanceof HTMLElement && ribbon.contains(returnFocus) ? returnFocus : undefined;
    const triggerId = trigger?.dataset.popupCommandId ?? trigger?.dataset.officeCommandId;
    const dialog = element('dialog', 'office-slideshow');
    dialog.dataset.showMode = options.rehearsal ? 'rehearsal' : options.recording ? 'recording'
      : options.audience ? 'presenter' : text(settings.mode) || 'present';
    const version = text(snapshot.snapshot);
    const showSource = slideShowSource(app, scope, version);
    const stage = element('div', 'office-slideshow-stage');
    const showRevision = document!.revision;
    stage.dataset.snapshot = version;
    stage.dataset.documentRevision = String(showRevision);
    stage.dataset.astRevision = String(snapshot.revision);
    let preparing: AbortController | undefined;
    const thumbnail = (page: Fields) => {
      const work = slideAssetScope(showSource.signal, showRevision, undefined, showSource.read, true, { source: showSource });
      const node = slideSurface(base, page, true, undefined, slideCanvas(base, page, true), undefined, work);
      void work.ready().catch(() => {});
      return node;
    };
    stage.tabIndex = -1;
    stage.setAttribute('role', 'region');
    stage.setAttribute('aria-label', local(['放映画面', 'Slideshow stage']));
    const viewport = element('div', 'office-slideshow-viewport');
    stage.append(viewport);
    const audience = options.audience;
    let presenter = audience ? mountSlidePresenter(app) : undefined;
    const allowsPresenter = !kiosk && !options.rehearsal && !options.recording;
    const focusTarget = () => presenter?.root ?? stage;
    const syncPresenter = () => {
      if (!presenter) return;
      const page=slides[current]!;
      const next=canAdvance()?slides[nextSlide()]:undefined;
      presenter.root.tabIndex=-1;
      presenter.root.dataset.slideId=text(page.id);
      presenter.set(thumbnail(page),next ? thumbnail(next) : undefined,slideNotes(page));
    };
    const switchPresenter = (revealNotes:boolean) => {
      if (!allowsPresenter) return;
      if (!presenter) {
        presenter=mountSlidePresenter(app);
        dialog.classList.add('office-slide-presenter-dialog');
        stage.hidden=true;
        dialog.insertBefore(presenter.root,controls);
        syncPresenter();
      } else if (revealNotes) {
        const notes=presenter.root.querySelector<HTMLElement>('.office-presenter-notes')!;
        notes.hidden=!notes.hidden;
      } else if (!audience) {
        presenter.dispose();
        presenter.root.remove();
        presenter=undefined;
        stage.hidden=false;
        dialog.classList.remove('office-slide-presenter-dialog');
      }
      focusTarget().focus({preventScroll:true});
    };
    const canKeepInk = !options.recording && !options.rehearsal && document?.mode === 'edit';
    let keepInk = canKeepInk && keepSlideInk;
    const pens=showPens(stage,local,()=>text(slides[current]?.id),text(settings.penColor),refreshInk,text(settings.laserColor));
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
        if (dialog.open) closeShow();
      });
    }, 'timer') : undefined;
    const cueAudio = element('audio', 'office-slideshow-transition-audio');
    cueAudio.hidden = true;
    const actionAudio = element('audio','office-slideshow-action-audio');
    actionAudio.hidden = true;
    let actionRequest=0;
    const stopActionSound=()=>{
      ++actionRequest;
      actionAudio.pause();
      actionAudio.removeAttribute('src');
      actionAudio.load();
    };
    const playActionSound=(action:Fields)=>{
      const resource=text(obj(action.sound).resourceId);
      if(!resource&&!action.endSound)return;
      stopActionSound();
      if(!resource)return;
      const version=actionRequest;
      app.act(async()=>{
        try {
          const source=await slideMediaUrl(resource,showSource);
          if(version!==actionRequest||!dialog.open)return;
          actionAudio.src=source;
          await actionAudio.play();
        }catch(error){
          if(version===actionRequest&&dialog.open)throw error;
        }
      });
    };
    let cueRequest = 0;
    let loopingCue = false;
    const controls = element('div', 'office-slideshow-controls');
    const currentLabel = element('span');
    currentLabel.hidden = dialog.dataset.showMode === 'browse' && settings.showBrowseStatus === false;
    const hiddenLabel = element('span', 'muted', local(['隐藏幻灯片', 'Hidden slide']));
    hiddenLabel.setAttribute('role', 'status');
    hiddenLabel.hidden = true;
    const pagePicker = element('select', 'office-select');
    pagePicker.setAttribute('aria-label', local(['跳转幻灯片', 'Go to slide']));
    const fillPicker = () => pagePicker.replaceChildren(...slides.map((page, position) => new Option(
      String(all.indexOf(page) + 1) + ' · ' + text(page.name), String(position),
    )));
    fillPicker();
    pagePicker.addEventListener('change', () => jump(Number(pagePicker.value)));
    const previous = button(app.tr('previousPage'), back, 'chevron-left');
    const forward = button(app.tr('nextPage'), () => advance(), 'chevron-right');
    const black = button(local(['黑屏', 'Black screen']), () => setBlank(blank === 'black' ? '' : 'black'), 'square');
    const white = button(local(['白屏', 'White screen']), () => setBlank(blank === 'white' ? '' : 'white'), 'square');
    const pen = button(local(['放映墨迹笔', 'Slideshow pen']), () => pens.toggle('pen'), 'pen-line');
    const focus = button(local(['放映焦点工具', 'Slideshow pointer']), () => pens.toggle('focus'), 'scan-eye');
    const undoInk = button(local(['撤销墨迹', 'Undo ink']), () => changeInkHistory(false), 'undo-2');
    const redoInk = button(local(['重做墨迹', 'Redo ink']), () => changeInkHistory(true), 'redo-2');
    function syncInkHistory(): void {
      if (slideshow?.dialog === dialog) slideshow.syncSource();
      const id = text(slides[current]?.id);
      const active = dialog.ownerDocument.activeElement;
      undoInk.disabled = !pens.page(id).undo.length;
      redoInk.disabled = !pens.page(id).redo.length;
      if (active === undoInk && undoInk.disabled && !redoInk.disabled) redoInk.focus({ preventScroll: true });
      if (active === redoInk && redoInk.disabled && !undoInk.disabled) undoInk.focus({ preventScroll: true });
    }
    const changeInkHistory=pens.change;
    const hide = button(local(['隐藏放映墨迹', 'Hide slideshow ink']), () => {
      hideInk = !hideInk;
      updateIconButton(hide, local(hideInk ? ['恢复放映墨迹', 'Restore slideshow ink'] : ['隐藏放映墨迹', 'Hide slideshow ink']), hideInk ? 'eye-off' : 'eye');
      hide.setAttribute('aria-pressed', String(hideInk));
      if (inkCanvas) inkCanvas.layer.style.visibility = hideInk ? 'hidden' : 'visible';
    }, 'eye');
    function refreshInk() {
      inkCanvas?.cancel();
      pen.setAttribute('aria-pressed', String(pens.tool()==='pen'));
      focus.setAttribute('aria-pressed', String(pens.tool()==='focus'));
      if (inkCanvas) {
        pens.focusMarker(inkCanvas.marker);
        inkCanvas.draw(pens.page().strokes);
      }
      syncInkHistory();
    }
    pen.setAttribute('aria-pressed', 'false');
    focus.setAttribute('aria-pressed', 'false');
    hide.setAttribute('aria-pressed', 'false');
    let history = slideShowHistory();
    let parentShow: {
      pages: Fields[]; index: number; history: ReturnType<typeof slideShowHistory>;
      navigation: ReturnType<ReturnType<typeof slideShowNavigation>['save']>; remaining?: number;
    } | undefined;
    const showAudio = slideShowAudio(stage);
    const suspension = slideShowPause(stage,cueAudio,advanceClock);
    let paused = false;
    const pause = (value: boolean) => {
      paused = value;
      suspension.suspend(paused || !!blank);
    };
    let cues: (() => void)[][] = [];
    let step = 0;
    type ZoomVisit={parent:number;path:number[]};
    const visits:ZoomVisit[]=[];
    const zoomDestination=(direction:1|-1)=>{
      const visit=visits.at(-1);
      if(!visit)return;
      const index=visit.path.indexOf(current);
      if(index>=0)return visit.path[index+direction]??visit.parent;
    };
    function back(): void {
      if (preparing) return;
      if (blank) { setBlank(''); return }
      if (paused) { pause(false); return }
      const key = history.last();
      if (key) {
        history.remove(key);
        if (key.startsWith('step:')) step--;
        syncForward();
      } else if (zoomDestination(-1)!==undefined || current > 0 || loop) jump(zoomDestination(-1)??(current > 0 ? current - 1 : slides.length - 1), true);
    }
    const canAdvance = () => zoomDestination(1)!==undefined || current < slides.length - 1 || loop;
    const nextSlide = () => zoomDestination(1)??(current + 1 < slides.length ? current + 1 : 0);
    function setBlank(mode: typeof blank): void {
      blank = mode;
      stage.dataset.blank = mode;
      saveFrame.disabled = !!mode;
      if (mode && inkCanvas) inkCanvas.marker.hidden = true;
      black.setAttribute('aria-pressed', String(mode === 'black'));
      white.setAttribute('aria-pressed', String(mode === 'white'));
      suspension.suspend(paused || !!blank);
    }
    function advance(): void {
      if (preparing) return;
      if (blank) { setBlank(''); return }
      if (paused) { pause(false); return }
      const reveal = cues[step];
      if (reveal) {
        history.finish(step ? 'step:' + (step - 1) : 'entry');
        history.run('step:' + step++, reveal);
      } else if (canAdvance()) jump(nextSlide());
      else if (parentShow) { switchShow(); return }
      else if (!options.rehearsal) { closeShow(); return }
      syncForward();
    }
    function syncForward(): void {
      previous.disabled = current === 0 && zoomDestination(-1)===undefined && !loop && !history.last();
      const end = !canAdvance() && step === cues.length;
      forward.disabled = end && options.rehearsal === true;
      updateIconButton(forward, end && parentShow ? local(['返回原放映','Return to show'])
        : end && !options.rehearsal ? local(['结束放映', 'End show']) : app.tr('nextPage'),
        end && !options.rehearsal ? 'square' : 'chevron-right');
    }
    function releaseCue(): void {
      cueRequest += 1;
      loopingCue = false;
      cueAudio.pause();
      cueAudio.removeAttribute('src');
      cueAudio.load();
    }
    function playCue(transition: Fields): void {
      const sound = obj(transition.sound);
      const resource = text(sound.resourceId);
      if (!resource && !sound.unavailable && transition.stopSound !== true && loopingCue) return;
      releaseCue();
      if (!resource) return;
      const index = cueRequest;
      loopingCue = sound.loop === true;
      app.act(async () => {
        try {
          const url = await slideMediaUrl(resource,showSource);
          if (cueRequest !== index || !dialog.open) return;
          cueAudio.loop = loopingCue;
          cueAudio.src = url;
          await cueAudio.play();
        } catch (error) {
          if (cueRequest === index && dialog.open) throw error;
        }
      });
    }
    const jump = (next: number, returning = false, remaining?: number) => {
      preparing?.abort();
      const pending = preparing = new AbortController();
      const index = Math.max(0, Math.min(slides.length - 1, next));
      const page = slides[index]!;
      const signal = AbortSignal.any([pending.signal, showSource.signal]);
      let reveal!: () => void;
      const visible = new Promise<void>(resolve => { reveal = resolve });
      const work = slideAssetScope(signal, showRevision, undefined, showSource.read, true, { source: showSource, visible });
      const surface = slideSurface(base, page, true, act, slideCanvas(base, page, true), undefined, work, signal, showAudio);
      advanceClock.cancel();
      stage.setAttribute('aria-busy', 'true');
      app.act(async () => {
        try {
          const [missing] = await Promise.all([work.ready(), waitForSlideBackgrounds(surface), waitForSlideTextPaint(surface)]);
          if (missing) surface.dataset.unavailableAssets = String(missing);
          if (signal.aborted || !dialog.open) return;
          preparing = undefined;
          stage.removeAttribute('aria-busy');
          enter(index, page, surface, pending, returning, remaining);
          reveal();
        } catch (error) {
          if (signal.aborted) return;
          pending.abort();
          preparing = undefined;
          stage.removeAttribute('aria-busy');
          throw error;
        }
      });
      function act(action: Fields, node: HTMLElement, hover: boolean) {
        if (blank) return;
        if (hover) {
          if (hoveredShape === node) return;
          hoveredShape = node;
        }
        playActionSound(action);
        if (action.kind === 'slide') {
          if (Array.isArray(action.zoomSlideIds)) {
            // Honor the active custom show's membership and hidden slides.
            const path=action.zoomSlideIds.map(id=>slides.findIndex(item=>item.id===id))
              .filter(index=>index>=0&&index!==current);
            if(path.length) {
              if(action.returnToParent===true && visits.length<64)visits.push({parent:current,path});
              jump(path[0]!);
            }
          } else {
            const destination = slides.findIndex(item => item.partPath === action.target);
            if (destination >= 0 && destination !== current) jump(destination);
          }
        } else if (action.kind === 'relative') {
          if (action.jump === 'endShow') { closeShow(); return }
          const destination = action.jump === 'nextSlide' ? current + 1 : action.jump === 'previousSlide' ? current - 1
            : action.jump === 'firstSlide' ? 0 : slides.length - 1;
          if (destination >= 0 && destination < slides.length && destination !== current) jump(destination);
        }
      }
    };
    // Mount the next frame only after its own pictures have decoded. Until then
    // the old page, counter, media and animation history still agree.
    function enter(index: number, page: Fields, surface: HTMLElement, pending: AbortController,
      returning: boolean, remaining?: number) {
      const focusInSlide = viewport.contains(viewport.ownerDocument.activeElement);
      while(visits.length&&!visits.at(-1)!.path.includes(index))visits.pop();
      navigation.changed(presentedSurface ? current : undefined,index);
      paused = false;
      suspension.reset();
      advanceClock.cancel();
      cancelTransition?.();
      if (presentedSurface) history.leave(current, presentedSurface);
      showAudio.jump(index);
      slidePlayback?.abort();
      slidePlayback = pending;
      recordRehearsed();
      const source = presentedSurface ? slides[current] : undefined;
      current = index;
      rehearsalSlide = text(page.id);
      rehearsalEntered = performance.now();
      const { width, height } = slideDimensions(base, page);
      stage.style.setProperty('--office-show-ratio', String(width / height));
      const previousSurface = presentedSurface;
      presentedSurface = surface;
      viewport.replaceChildren(surface);
      const recording = obj(page.showRecording);
      if (useTimings && settings.showNarration === true && !recording.ambiguous && !options.recording && !reducedMotion) {
        playSlideLaserRecording(surface, list(recording.points), width, height, text(settings.laserColor), slidePlayback.signal);
      }
      stage.dataset.slideId = text(page.id);
      slideInkEvents?.abort();
      slideInkEvents = new AbortController();
      const id = text(page.id);
      inkCanvas = mountSlideInk(surface, { width, height }, slideInkEvents.signal, {
        tool: () => blank ? undefined : pens.tool(),
        brush:pens.brush, commit:pens.add, moveFocus:pens.moveFocus,
        erase:event=>{ if (inkCanvas) pens.erase(inkCanvas.layer,event) },
      });
      pens.focusMarker(inkCanvas.marker);
      inkCanvas.draw(pens.page(id).strokes);
      inkCanvas.layer.style.visibility = hideInk ? 'hidden' : 'visible';
      syncInkHistory();
      syncPresenter();
      currentLabel.textContent = `${current + 1} / ${slides.length}`;
      hiddenLabel.hidden = page.hidden !== true;
      pagePicker.value = String(current);
      const saved = returning ? history.get(current) : undefined;
      step = 0;
      cues = [];
      const events = new Map<string, (() => void)[]>();
      const animations = settings.showAnimation === false ? [] : list(page.animations);
      // Still index media on return visits even when animations are disabled.
      const shapes = new Map<string, HTMLElement>();
      if (animations.length || saved?.media.size) {
        for (const shape of surface.querySelectorAll<HTMLElement>('[data-presentation-shape]')) {
          const key = shape.dataset.presentationShape;
          if (key !== undefined) shapes.set(key, shape);
        }
      }
      let bookmarkShapes: Map<string, Fields> | undefined;
      const initialEffects = new Set<HTMLElement>();
      const shapeCues = new Map<HTMLElement, Array<() => void>>();
      const shapeTiming = new Map<HTMLElement, { start: number; end: number }>();
      const playback = slidePlayback.signal;
      const immediate: (() => void)[] = [];
      let group = immediate;
      let previousStart = 0;
      let previousEnd = 0;
      for (const effect of animations) {
        const key = text(effect.targetShapeId);
        const node = shapes.get(key);
        if (!node || (!supportedSlideEffect(effect) && effect.timingOnly !== true)) continue;
        const trigger = effect.trigger === 'shapeClick' ? shapes.get(text(effect.triggerShapeId)) : undefined;
        if (effect.trigger === 'shapeClick' && !trigger) continue;
        const bookmark = effect.trigger === 'mediaBookmark' ? slideAnimationMediaBookmark(effect,
          bookmarkShapes ??= new Map(slideTargets(list(page.elements)).map(({ shape }) => [text(shape.id), shape]))) : undefined;
        const frame = bookmark && shapes.get(text(bookmark.shape.id))?.querySelector<HTMLElement>(':scope > .office-slide-media-frame');
        if (effect.trigger === 'mediaBookmark' && (!bookmark || !frame || frame.dataset.slideMediaStatus)) continue;
        const { targets, byParagraph, interval } = slideAnimationTargets(node, effect,playback);
        if (!targets.length) continue;
        if (effect.presetClass === 'entr' || effect.presetClass === 'exit') {
          for (const target of targets) {
            if (!initialEffects.has(target) && effect.presetClass === 'entr') target.style.opacity = '0';
            initialEffects.add(target);
          }
        }
        const authoredDelay = Math.max(0, number(effect.delayMs));
        const duration = slideEffectDuration(effect);
        const play = (target: HTMLElement, delay: number) => {
          if (playback.aborted) return;
          history.track(playSlideEffect(target, surface, effect, delay, reducedMotion));
        };
        if (bookmark && frame) {
          const key = 'bookmark:' + events.size;
          const actions = targets.map((target, index) => () => play(target, authoredDelay + (index ? index * (byParagraph ? duration : interval) : 0)));
          events.set(key, actions);
          frame.addEventListener(slideMediaReady, event => {
            const { media, signal } = (event as CustomEvent<{ media: HTMLMediaElement; signal: AbortSignal }>).detail;
            const trim = obj(bookmark.shape.mediaTrim);
            observeSlideMediaBookmark(media, bookmark.timeMs, AbortSignal.any([signal, playback]), () => {
              history.run(key, actions);
            }, { startMs: number(trim.startMs), endMs: number(trim.endMs) });
          }, { signal: playback });
          continue;
        }
        if (trigger) {
          const effects = shapeCues.get(trigger) ?? [];
          const last = shapeTiming.get(trigger) ?? { start: 0, end: 0 };
          const offset = pptxCueStart(effect.sequenceTrigger,last);
          const start = offset + authoredDelay;
          if (!Number.isFinite(start)) continue;
          targets.forEach((target, index) => effects.push(() => play(target, start + (index ? index * (byParagraph ? duration : interval) : 0))));
          shapeTiming.set(trigger, { start, end: start + duration * (byParagraph ? targets.length : 1) + interval*(targets.length-1) });
          shapeCues.set(trigger, effects);
          continue;
        }
        if (effect.trigger === 'onClick' || effect.trigger === 'clickEffect') {
          group = [];
          cues.push(group);
          previousStart = 0;
          previousEnd = 0;
        }
        const delay = authoredDelay + pptxCueStart(effect.trigger,{ start:previousStart, end:previousEnd });
        if (!Number.isFinite(delay)) continue;
        previousStart = delay;
        previousEnd = delay + duration * (byParagraph ? targets.length : 1) + interval*(targets.length-1);
        if (byParagraph && (effect.trigger === 'onClick' || effect.trigger === 'clickEffect') && targets.length) {
          group.push(() => play(targets[0]!, delay));
          for (const paragraph of targets.slice(1)) {
            group = [() => play(paragraph, authoredDelay)];
            cues.push(group);
          }
          previousStart = authoredDelay;
          previousEnd = authoredDelay + duration;
        } else targets.forEach((target, index) => group.push(() => play(target, delay + (index ? index * (byParagraph ? duration : interval) : 0))));
      }
      for (const [trigger, effects] of shapeCues) {
        trigger.classList.add('office-slide-link');
        trigger.tabIndex = 0;
        trigger.setAttribute('role', 'button');
        trigger.setAttribute('aria-label', trigger.getAttribute('aria-label') || trigger.textContent?.trim()
          || local(['触发对象动画', 'Trigger object animation']));
        const key = 'shape:' + trigger.dataset.presentationShape;
        events.set(key, effects);
        const activate = (event: Event) => {
          if (blank || playback.aborted) return;
          event.preventDefault();
          event.stopImmediatePropagation();
          history.run(key, effects);
          syncForward();
        };
        trigger.addEventListener('click', activate, { capture: true });
        trigger.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') activate(event) }, { capture: true });
      }
      events.set('entry', immediate);
      if (saved) {
        for (const { key, elapsed } of saved.steps) {
          const actions = key.startsWith('step:') ? cues[step++] : events.get(key);
          if (actions) history.run(key, actions, elapsed);
        }
        for (const [id, position] of saved.media) {
          shapes.get(id)?.querySelector('.office-slide-media-frame')?.dispatchEvent(
            new CustomEvent(resumeSlideMedia, { detail: position }));
        }
      } else history.run('entry', immediate);
      syncForward();
      const transition = obj(page.transition);
      cancelTransition = playSlideTransition(surface, transition, obj(page.transitionFallback), { surface: previousSurface,
        source: list(source?.elements), destination: list(page.elements) });
      playCue(transition);
      advanceClock.enter(remaining===undefined?transition:{...transition,advanceAfterMs:Math.ceil(remaining)},
        useTimings && canAdvance(),()=>jump(nextSlide()),!!blank);
      if (blank) suspension.suspend(true);
      if (focusInSlide) stage.focus({ preventScroll: true });
    }
    function switchShow(route?: Fields[]) {
      // Index zero in a custom route can be a repeated page from the parent.
      // Each route therefore needs its own occurrence history and media clocks.
      if (route?.length && !parentShow) {
        if (presentedSurface) history.leave(current,presentedSurface);
        parentShow={ pages:[...slides],index:current,history,navigation:navigation.save(),remaining:advanceClock.remaining() };
        history=slideShowHistory();
        navigation.restore();
        loop=false;
        slides.splice(0,slides.length,...route);
        presentedSurface=undefined;
        showAudio.jump(-1);
        fillPicker();
        jump(0);
      } else if (!route && parentShow) {
        const previous=parentShow;
        parentShow=undefined;
        history.dispose();
        history=previous.history;
        navigation.restore(previous.navigation);
        loop=settings.loop===true;
        slides.splice(0,slides.length,...previous.pages);
        presentedSurface=undefined;
        showAudio.jump(-1);
        fillPicker();
        jump(previous.index,true,previous.remaining);
      }
      stage.focus({preventScroll:true});
    }
    const timer = showTimer(app,viewEvents.signal,dialog);
    const navigation = slideShowNavigation({
      timer:timer.entries,focusTarget,
      viewTools:()=>[
        {label:local(['演讲备注','Speaker notes']),split:true,disabled:!allowsPresenter,run:()=>switchPresenter(true),
          selected:!!presenter&&!presenter.root.querySelector<HTMLElement>('.office-presenter-notes')?.hidden},
        {label:presenter?local(['使用幻灯片放映','Use slide show']):local(['使用演讲者视图','Use presenter view']),
          disabled:!allowsPresenter||!!audience,run:()=>switchPresenter(false)},
      ],
      dialog, stage, viewport, slides, all, local, position:()=>current, jump, forward, previous, hideInk:hide, pens:pens.menu, focus:pens.focusMenu, black, white,
      canPause:()=>!blank && (suspension.active() || useTimings && canAdvance()
        && typeof obj(slides[current]?.transition).advanceAfterMs==='number'),
      paused:()=>paused, pause, end:closeShow, thumbnail,
      nested:()=>!!parentShow, route:switchShow,
      routes:options.rehearsal||options.recording ? [] : list(base.customShows).map(route=>({
        name:text(route.name),pages:Array.isArray(route.slideIds) ? slidesInShowOrder(base,route.slideIds) : [],
      })),
    });
    const saveFrame = button(local(['导出放映帧', 'Export slideshow frame']), () => app.act(async () => {
      const surface = presentedSurface;
      if (blank || !surface?.isConnected || preparing || !viewport.contains(surface)) return;
      const name = 'slide-' + (current + 1) + '-frame.png';
      const captured = await exportSlideObjectImage(surface, surface, 1, true);
      downloadOfficeAsset(captured, name);
    }), 'image-down');
    controls.append(previous, currentLabel, hiddenLabel, forward, pagePicker, black, white, pen, focus, hide, undoInk, redoInk, saveFrame,
      button(app.tr('close'), closeShow, 'x'));
    const disposeChrome = mountSlideshowChrome(dialog,controls);
    let rehearsalClock: number | undefined;
    if (saveRehearsal) {
      const elapsed = element('output','office-slide-rehearsal-time');
      const refresh = () => {
        const ms = Math.max(0,performance.now()-rehearsalEntered);
        let total = ms;
        for (const [id,duration] of rehearsed) if (id!==rehearsalSlide) total += duration;
        const duration = (n:number)=>(n/1000).toFixed(1)+'s';
        elapsed.textContent = local(['当前页','Current'])+' '+duration(ms)+' · '+local(['总计','Total'])+' '+duration(total);
      };
      const retry = button(local(['重新排练此页','Retry slide']),()=>{
        jump(current);
        if (rehearsalSlide) rehearsed.delete(rehearsalSlide);
        refresh();
        stage.focus();
      },'rotate-ccw');
      controls.insertBefore(elapsed,controls.lastChild);
      controls.insertBefore(retry,controls.lastChild);
      controls.insertBefore(saveRehearsal, controls.lastChild);
      rehearsalClock=window.setInterval(refresh,100);
    }
    stage.addEventListener('click', event => {
      if (blank) { setBlank(''); return }
      if (event.target instanceof Element && event.target.closest('a, button, audio, video')) return;
      if (!kiosk && (step < cues.length || obj(slides[current]?.transition).advanceOnClick !== false)) advance();
    });
    let finished = false;
    function finishShow(): void {
      if (finished) return;
      finished = true;
      preparing?.abort();
      showSource.close();
      advanceClock.cancel();
      cancelTransition?.();
      history.dispose();
      parentShow?.history.dispose();
      navigation.dispose();
      disposeChrome();
      window.clearInterval(rehearsalClock);
      timer.dispose();
      suspension.reset();
      showAudio.jump(-1);
      slidePlayback?.abort();
      releaseCue();
      slideInkEvents?.abort();
      pens.dispose();
      presenter?.dispose();
      if (keepInk && pens.hasMarks() && !disposed) {
        const commands = all.flatMap(page => pens.page(text(page.id)).strokes
          .map(stroke => slideInkCommand(text(page.id), slideDimensions(base, page), stroke)));
        if (commands.length) app.act(() => applyCommand({ command: { kind: 'document.batch', commands } }));
      }
      if (audience && !audience.window.closed) audience.window.close();
      if (!disposed && !options.rehearsal && !options.recording && navigation.selected() !== undefined) {
        const page = all.indexOf(slides[current]!);
        if (page !== -1 && page !== slide) openPage?.(page+1);
      }
      dialog.remove();
      if (slideshow?.dialog === dialog) {
        slideshow = undefined;
        if (options.restoreFocus) options.restoreFocus();
        else if (!disposed && document?.id === sourceId && host.isConnected && !host.closest('[hidden]')) {
          const target = trigger ? slideRibbonControl(trigger, triggerId) : returnFocus;
          if (target instanceof HTMLElement && target.isConnected) target.focus({ preventScroll: true });
        }
      }
    }
    function closeShow(): void {
      if (canKeepInk && !keepInk && pens.hasMarks() && !disposed && dialog.open) {
        navigation.confirmInk(value=>{keepInk=value;exitShow()});
      } else exitShow();
    }
    function exitShow(): void {
      dialog.close();
      // A fullscreen audience can hide the presenter and delay its dialog close event.
      finishShow();
    }
    dialog.addEventListener('close', finishShow, { once: true });
    dialog.addEventListener('cancel', event => { event.preventDefault(); closeShow() });
    const showKey = (event: KeyboardEvent) => {
      if (kiosk && event.key !== 'Escape') { event.preventDefault(); return }
      if (event.defaultPrevented || event.isComposing || navigation.onKey(event)) return;
      if (event.key === 'Escape') { event.preventDefault(); if (pens.escape()) return; if (parentShow) switchShow(); else closeShow(); return }
      const target = event.target as Element | null;
      if (target?.closest?.('select, input, textarea, [contenteditable=true]') || event.altKey) return;
      const key = event.key.toLowerCase();
      if (event.ctrlKey || event.metaKey) {
        if (key === 'z' || key === 'y') {
          event.preventDefault();
          if (!event.repeat) changeInkHistory(key === 'y' || event.shiftKey);
        }
        return;
      }
      if (key === 'b' || key === '.') { event.preventDefault(); if (!event.repeat) setBlank(blank === 'black' ? '' : 'black'); return }
      if (key === 'w' || key === ',') { event.preventDefault(); if (!event.repeat) setBlank(blank === 'white' ? '' : 'white'); return }
      if (target?.closest?.('audio, video') && (key.startsWith('arrow') || key === ' ')) return;
      if (key === 'arrowleft' || key === 'arrowup' || key === 'pageup' || key === 'backspace' || key === 'p') {
        event.preventDefault();
        if (event.repeat) return;
        back();
      }
      if (key === 'arrowright' || key === 'arrowdown' || key === 'pagedown' || key === 'n'
        || (key === ' ' || key === 'enter') && !target?.closest?.('a, button, [role="button"], [role="link"], video, audio')) {
        event.preventDefault();
        if (!event.repeat) advance();
      }
    };
    dialog.addEventListener('keydown', showKey);
    if (audience && presenter) {
      audience.root.append(stage);
      audience.window.addEventListener('keydown', showKey);
      audience.window.addEventListener('pagehide', () => { if (dialog.open) closeShow() }, { once: true });
      dialog.append(presenter.root);
    } else dialog.append(stage);
    dialog.append(controls, cueAudio, actionAudio);
    dialog.addEventListener('close',stopActionSound,{once:true});
    const restart = button(local(['从最新版本重新放映', 'Restart with latest revision']), () => {
      if (disposed || document?.id !== sourceId || pens.hasMarks() || !dialog.open) return;
      exitShow();
      presentSlides(show, options);
    }, 'refresh-cw');
    const syncSource = () => {
      restart.hidden = !allowsPresenter || !!audience || text(snapshot.snapshot) === version;
      restart.disabled = restart.hidden || pens.hasMarks();
    };
    syncSource();
    controls.insertBefore(restart, controls.lastChild);
    slideshow = { dialog, close: exitShow, syncSource };
    window.document.body.append(dialog);
    dialog.showModal();
    setBlank('');
    app.act(async () => {
      try { await showSource.ready }
      catch (error) {
        if (showSource.signal.aborted) return;
        exitShow();
        throw error;
      }
      if (dialog.open && !showSource.signal.aborted) jump(current);
    });
    if (!audience) stage.focus({ preventScroll: true });
  }

  function selectMatch(range: Range): void {
    const owner = range.startContainer.parentElement?.closest<HTMLElement>('[data-document-page]');
    if (owner?.hidden) openPage?.(Number(owner.dataset.documentPage));
    const selection = window.getSelection();
    selection?.removeAllRanges();
    selection?.addRange(range);
    range.startContainer.parentElement?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
  function exposeSlideMatch(shape: HTMLElement, target: HTMLElement, segment: HTMLElement): () => void {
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
    return () => restore.reverse().forEach(reset => reset());
  }
  async function locateSlideMatch(hit: Fields, query: string): Promise<void> {
    clearSlideFind?.();
    foundSlideText = undefined;
    const serial = searchTick;
    const revision = document?.revision;
    const signal = request?.signal;
    const page = number(hit.page);
    openPage?.(page);
    const pageChoice = slidePageChoice;
    const source = hit.inherited ? 'inherited' : 'slide';
    const selector = `[data-document-page="${page}"] [data-slide-text-object="${source}:${CSS.escape(text(hit.shape))}"]`;
    const cellId = text(hit.cell);
    const textSelector = cellId ? selector + ' [data-slide-cell="' + CSS.escape(cellId) + '"]'
      : selector + ' > .slide-text-box' + (typeof hit.paragraph === 'number' ? ` [data-slide-paragraph="${hit.paragraph}"]` : '');
    if (!documentRoot.querySelector(textSelector)) await locateDocumentMatch(textSelector, query, serial, signal);
    if (serial !== searchTick || signal?.aborted || document?.revision !== revision || slidePageChoice !== pageChoice || slide + 1 !== page) return;
    const shape = documentRoot.querySelector<HTMLElement>(selector);
    const segment = documentRoot.querySelector<HTMLElement>(textSelector);
    if (!shape || !segment) return;
    const target = cellId ? segment : shape;
    target.classList.add('slide-search-target');
    if (document?.mode === 'edit' && shape.dataset.slideShape) selectSlideShape(shape, cellId || undefined);
    if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
    const restoreAccessibility = exposeSlideMatch(shape, target, segment);
    target.focus({ preventScroll: true });
    const range = documentMatch(segment, query, undefined, { offset: number(hit.offset), length: number(hit.length) });
    if (range) selectMatch(range);
    else target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    if (range && source === 'slide' && document?.mode === 'edit' && shape.dataset.slideShape
      && (cellId || typeof hit.paragraph === 'number')) {
      foundSlideText = { query, revision: document.revision, slideId: text(currentSlide().id), shapeId: shape.dataset.slideShape,
        ...(cellId ? { cellId } : { paragraph: number(hit.paragraph) }), offset: number(hit.offset), length: number(hit.length) };
    }
    const match = range?.cloneRange();
    const clear = () => {
      if (clearSlideFind !== clear) return;
      clearSlideFind = undefined;
      target.removeEventListener('blur', clear);
      target.classList.remove('slide-search-target');
      restoreAccessibility();
      const selection = window.getSelection();
      const current = selection?.rangeCount === 1 ? selection.getRangeAt(0) : undefined;
      if (current && match && current.startContainer === match.startContainer && current.startOffset === match.startOffset
        && current.endContainer === match.endContainer && current.endOffset === match.endOffset) selection?.removeAllRanges();
    };
    clearSlideFind = clear;
    target.addEventListener('blur', clear, { once: true });
  }
  function showSlideReplacement(anchor: HTMLElement): void {
    if (document?.format !== 'pptx' || document.mode !== 'edit') return;
    const current = foundSlideText;
    const valid = (match: SlideFindAddress | undefined): match is SlideFindAddress => Boolean(match && match === foundSlideText
      && document?.format === 'pptx' && document.mode === 'edit' && document.revision === match.revision
      && currentSlide().id === match.slideId && shapeIds.length === 1 && shapeIds[0] === match.shapeId && slideCell === match.cellId);
    const match = valid(current) ? current : undefined;
    app.form(anchor, [
      { id: 'search', label: app.tr('find'), value: match?.query ?? '' },
      { id: 'replacement', label: app.tr('replaceWith') },
      ...(match ? [{ id: 'scope', label: local(['替换范围', 'Replacement scope']), value: 'current', options: [
        { value: 'current', label: local(['当前匹配', 'Current match']) },
        { value: 'all', label: local(['全部匹配', 'All matches']) },
      ] }] : []),
    ], async ({ search = '', replacement = '', scope: replaceScope }) => {
      if (!search) return;
      await flushSlideEdits();
      if (document?.format !== 'pptx' || document.mode !== 'edit') return;
      if (replaceScope !== 'current') {
        await applyCommand({ command: { kind: 'presentation.replaceText', search, replacement } });
        return;
      }
      if (!valid(match) || match.query !== search) {
        throw new Error(local(['查找结果已更改，请重新选择。', 'The search result changed. Choose it again.']));
      }
      const { slideId, shapeId, cellId, paragraph, offset, length } = match;
      await applyCommand({ command: { kind: 'presentation.replaceTextMatch', search, replacement, slideId, shapeId, cellId, paragraph, offset, length } });
    });
  }
  async function nextSlideMatch(anchor:HTMLElement) {
    const query=find.value.trim();
    if (!query) { searchForm(anchor); return }
    const serial=++searchTick,signal=request?.signal;
    const cycle=slideFindCycle?.query===query && slideFindCycle.id===document?.id ? slideFindCycle : undefined;
    const page=cycle?.page===slide+1 ? cycle.page : undefined;
    const found=await get({view:'search',query,...(page?{page}:{})},signal);
    if(serial!==searchTick || signal?.aborted || !hasSlideSearchVersion(found)) return;
    const matches=list(found.content.matches);
    if(!matches.length){ app.alert(app.tr('noMatch')); return }
    const index=cycle && cycle.revision===found.document.revision && cycle.page===page
      ? (cycle.index+1)%matches.length : 0;
    slideFindCycle={query,page,index,revision:found.document.revision,id:found.document.id};
    lastFoundText=query;
    await locateSlideMatch(matches[index]!,query);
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
    app.popups.menu(anchor, matches.map((hit,index) => ({
      label: text(hit.name) || text(hit.slide) || app.tr('page') + ' ' + number(hit.page),
      shortcut: number(hit.page) + ' · ' + text(hit.excerpt),
      run: () => {
        if (serial !== searchTick || signal?.aborted || !hasSlideSearchVersion(found)) return;
        slideFindCycle={query,page,index,revision:found.document.revision,id:found.document.id};
        lastFoundText = query;
        app.act(() => locateSlideMatch(hit, query));
      },
    })), { caption: local(['查找结果', 'Find results']) });
  }
  function hasSlideSearchVersion(result: Awaited<ReturnType<typeof get>>): boolean {
    return document?.format === 'pptx' && document.revision === result.document.revision
      && snapshot.revision === result.content.revision
      && text(documentRoot.dataset.currentDocumentRevision) === String(document.revision);
  }
  async function showPdfMatches(anchor: HTMLElement, query: string): Promise<void> {
    const serial = ++searchTick;
    const signal = request?.signal;
    const { content } = await get({ view: 'search', query }, signal);
    if (serial !== searchTick || signal?.aborted) return;
    const matches = list(content.matches);
    const partial = Array.isArray(content.unreadable) && content.unreadable.length > 0;
    if (!matches.length) {
      pdfSearchSource.hidden = true;
      app.alert(partial ? local(['可读页面中未匹配，部分页面无法搜索', 'No matches on readable pages. Some pages could not be searched.']) : app.tr('noMatch'));
      return;
    }
    const lower = query.toLocaleLowerCase();
    app.popups.menu(anchor, matches.map((hit, index) => {
      const pageText = text(hit.text);
      const offset = pageText.toLocaleLowerCase().indexOf(lower);
      const excerpt = offset < 0 ? '' : pageText.slice(Math.max(0, offset - 24), offset + query.length + 40).replace(/\s+/gu, ' ');
      return {
        label: app.tr('page') + ' ' + number(hit.page), shortcut: excerpt, run: () => app.act(async () => {
          if (signal?.aborted || serial !== searchTick) return;
          searchKey = query;
          searchIndex = index;
          lastFoundText = query;
          await locatePdfMatch(hit, query, partial, ++searchTick, signal);
        }),
      };
    }), { caption: partial ? local(['查找结果 · 已跳过无法读取的页面', 'Find results · Unreadable pages skipped']) : local(['查找结果', 'Find results']) });
  }
  function startPdfFindReplace():void {
    if (document?.format!=='pdf' || document.mode!=='edit' || snapshot.pdfLegacyPageReorderOnly===true || window.document.querySelector('.pdf-find-replace[open]')) return;
    openPdfFindReplace(app,find.value,viewEvents.signal,{
      async find(query,signal) {
        const revision=document?.revision;
        if (revision===undefined) throw new Error(local(['PDF 已关闭','The PDF is closed']));
        const {content}=await get({view:'search',query},signal);
        const pattern=new RegExp(query.replace(/[.*+?^${}()|[\]\\]/gu,'\\$&'),'giu');
        const matches:PdfReplacementMatch[]=[];
        find.value=query;
        for(const entry of list(content.matches)) {
          signal.throwIfAborted();
          const page=number(entry.page);
          const result=await get({page},signal);
          if (result.document.revision!==revision) throw new Error(local(['PDF 已变动，请重新预览','The PDF changed. Preview the replacements again.']));
          for(const run of list(list(result.content.pages)[0]?.textItems)) {
            const source=text(run.text), target=obj(run.editTarget);
            if(!source || !Object.keys(target).length) continue;
            for(const match of source.matchAll(pattern)) {
              if (matches.length===200) return {revision,matches,truncated:true};
              matches.push({page,target,text:source,start:match.index,end:match.index+match[0].length});
            }
          }
        }
        return {revision,matches,truncated:false};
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

  async function locatePdfMatch(hit: Fields, query: string, partial: boolean, serial: number, signal?: AbortSignal): Promise<void> {
    const page = number(hit.page);
    openPage?.(page);
    pdfSearchSource.hidden = false;
    pdfSearchSource.dataset.textSource = text(hit.source) || 'native';
    pdfSearchSource.textContent = local(hit.source === 'ocr' ? ['识别文字', 'Recognized text']
      : hit.source === 'mixed' ? ['识别及原生文字', 'Recognized and native text'] : ['原生文字', 'Native text']);
    if (partial) pdfSearchSource.textContent += ' · ' + local(['已跳过无法读取的页面', 'Unreadable pages skipped']);
    const range = await locateDocumentMatch(`.pdf-stage[data-page="${page}"] .pdf-text`, query, serial, signal);
    if (range && searchTick === serial && !signal?.aborted) selectMatch(range);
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
    const serial = ++searchTick;
    const signal = request?.signal;
    if (document.format === 'xlsx' || document.format === 'pdf' || document.format === 'pptx') {
      const { content } = await get({ view: 'search', query }, signal);
      if (searchTick !== serial || signal?.aborted) return;
      const entries = list(content.matches);
      const partialPdf = document.format === 'pdf' && Array.isArray(content.unreadable) && content.unreadable.length > 0;
      if (!entries.length) {
        pdfSearchSource.hidden = true;
        app.alert(partialPdf ? local(['可读页面中未匹配，部分页面无法搜索', 'No matches on readable pages. Some pages could not be searched.']) : app.tr('noMatch'));
        return;
      }
      if (searchKey !== query) { searchIndex = -1; searchKey = query }
      searchIndex = (searchIndex + 1) % entries.length;
      const hit = entries[searchIndex]!;
      lastFoundText = query;
      if (document.format === 'pptx') { await locateSlideMatch(hit, query); return }
      if (document.format === 'pdf') { await locatePdfMatch(hit, query, partialPdf, serial, signal); return }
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
  async function exportPdf(kind: 'text' | 'page-image' | 'form-data' | 'annotation-data', options: Fields = {}): Promise<void> {
    if (!document) return;
    if (obj(snapshot.pdfAccess).copy === false) throw new Error(local(['当前 PDF 权限不允许导出内容。', 'The current PDF permissions restrict content export.']));
    const filename = document.name.replace(/\.pdf$/iu, '');
    const xfdf = kind === 'form-data' || kind === 'annotation-data';
    const body = kind === 'text' ? new Blob([list((await get({ view: 'text', ...options })).content.pages).map(page => text(page.text)).join('\n\n')], { type: 'text/plain' })
      : xfdf ? new Blob([text((await get({ view: kind, ...options })).content.xfdf)], { type: 'application/xfdf' }) : await pdfReader?.image(pdf);
    if (!body) return;
    const url = URL.createObjectURL(body);
    const link = element('a');
    link.href = url;
    link.download = filename + (kind === 'text' ? options.pageNumbers ? '-pages.txt' : '.txt'
      : kind === 'annotation-data' ? '-annotations.xfdf' : xfdf ? '.xfdf' : '-' + pdf + '.png');
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }

  async function openPdfCleanCopy(): Promise<void> {
    const signal = request?.signal;
    if (!signal) return;
    const original = await get({ view: 'clean-copy-options' }, signal);
    signal.throwIfAborted();
    const filename = safeFilename(original.document.name.replace(/\.pdf$/iu, ''), 'document') + '-clean.pdf';
    showPdfCleanCopy(app, original.content as unknown as PdfCleanCopyOptions, signal, async selection => {
      const result = await get({ view: 'clean-copy', ...selection }, signal);
      signal.throwIfAborted();
      if (original.document.revision !== result.document.revision) throw new Error(local(['请重新选择 PDF 清理项目', 'Choose the PDF cleanup items again']));
      const bytes = Uint8Array.from(atob(text(result.content.base64)), char => char.charCodeAt(0));
      downloadOfficeAsset(new Blob([bytes], { type: 'application/pdf' }), filename);
    });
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

  function choosePdfPrintFiles(receive: (files: PdfPrintSource[]) => void, signal: AbortSignal): void {
    const files: PdfPrintSource[] = [];
    openPathPicker(app, {
      kind: 'file', multiple: true, title: local(['选择要打印的 PDF', 'Choose PDFs to print']), workspace: scope.workspace, accept: app.tr('confirm'),
      async confirm(paths) {
        const selected: PdfPrintSource[] = [];
        for (const path of paths) {
          if (!/\.pdf$/iu.test(path)) throw new Error(local(['请选择 PDF 文档', 'Choose PDF documents']));
          const entry = await app.api<View>('document.open', { ...scope, path, editor: Boolean(tab.localFile) }, signal);
          if (entry.format !== 'pdf') throw new Error(local(['请选择 PDF 文档', 'Choose PDF documents']));
          const source = { ...scope, id: entry.id };
          const getPage = (page: number, requestSignal: AbortSignal, printComments?: boolean) =>
            app.api<{ document: View; content: Fields }>('document.preview', { ...source, page,
              ...(printComments === undefined ? {} : { print: true, printComments }) }, requestSignal);
          const initial = await getPage(1, signal);
          const access = obj(initial.content.pdfAccess);
          if (access.print === false)
            throw new Error(entry.name + ' · ' + local(['当前 PDF 权限不允许打印。', 'The current PDF permissions restrict printing.']));
          const sizes = list(initial.content.pageSizes).map(size => ({ width: number(size.width), height: number(size.height) }));
          if (!sizes.length || sizes.some(size => size.width <= 0 || size.height <= 0)) throw new Error(app.tr('pdfPageUnavailable'));
          const revision = initial.document.revision;
          selected.push({ key: entry.id, name: entry.name, sizes,
            async render(page, comments, cancellation) {
              const projection = await getPage(page, cancellation, comments);
              if (projection.document.revision !== revision)
                throw new Error(entry.name + ' · ' + local(['文件已更改，请重新添加。', 'The file changed. Add it again.']));
              return renderPdfPrintPage(app, projection.content, sizes[page - 1]!, access.printHigh === true, async resource => {
                const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...source, resource }, cancellation);
                return 'data:' + asset.mime + ';base64,' + asset.base64;
              }, cancellation);
            },
          });
        }
        files.splice(0, files.length, ...selected);
      },
      accepted: () => receive(files),
    });
  }

  async function printDocument(): Promise<void> {
    if (!document || preparingPrint) return;
    if (document.format === 'docx') return printWordDocument();
    if (document.format === 'xlsx') return printSpreadsheet();
    if (document.format === 'pptx') {
      if (printPreview?.open) return;
      commitInput();
      await pendingMutation;
      if (disposed || document?.format !== 'pptx') return;
      if (documentRoot.dataset.slideFontsPending !== undefined ||
          Number(documentRoot.dataset.currentDocumentRevision ?? -1) > document.revision ||
          document.astRevision !== undefined && document.astRevision !== snapshot.revision) {
        retrySlidePreview();
        throw new Error(local(['正在更新字体和页面，请稍后再打印', 'Slide layout is updating. Try printing again shortly.']));
      }
      const presentation = obj(snapshot.presentation);
      const version = text(snapshot.snapshot);
      const dialog = openSlidePrintPreview(app, {
        renderPrintImage: async (slideId, signal) => {
          const { content } = await get({ view: 'presentation-print-page', snapshot: version, slideId }, signal);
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
      printPreview = dialog;
      dialog.addEventListener('close', () => { if (printPreview === dialog) printPreview = undefined }, { once: true });
      return;
    }
    if (document.format !== 'pdf' || !pdfReader || printPreview?.open) return;
    if (obj(snapshot.pdfAccess).print === false) {
      app.alert(local(['当前 PDF 权限不允许打印。', 'The current PDF permissions restrict printing.']));
      return;
    }
    const reader = pdfReader;
    const name = document.name;
    const sizes = list(snapshot.pageSizes).map(size => ({ width: number(size.width), height: number(size.height) }));
    if (!sizes.length) return;
    preparingPrint = true;
    pdfPrintButton.disabled = true;
    const pages: PrintablePage[] = [];
    try {
      const preview = openPdfPrintPreview(name, pages, () => layout.print());
      const layout: ReturnType<typeof mountPdfPrintLayout> = mountPdfPrintLayout(app, preview, pages, name, sizes,
        (page, comments, signal) => reader.image(page, true, signal, comments),
        { key: document.id, choose: choosePdfPrintFiles });
      await preview.closed;
    } finally {
      preparingPrint = false;
      pdfPrintButton.disabled = obj(snapshot.pdfAccess).print === false;
    }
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
    toolbar.append(element('span', '', title), element('span', 'spacer'), progress, print,
      button(app.tr('close'), () => dialog.close(), 'x'));
    dialog.append(toolbar, sheets);
    printPreview = dialog;
    const controller = new AbortController();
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
    if (document.format !== 'pptx') app.markTabDirty(tab, document.dirty);
    const word = document.format === 'docx';
    wordPageStatus.hidden = wordCountStatus.hidden = !word;
    wordDirtyStatus.hidden = !word || !document.dirty;
    wordDirtyStatus.textContent = local(['未保存', 'Unsaved']);
    sheetDirtyStatus.hidden = document.format !== 'xlsx' || !document.dirty;
    sheetDirtyStatus.textContent = wordDirtyStatus.textContent;
    syncSlideActivity();
    syncSlideSummary();
    syncSlideDraftStatus();
    pdfPageStatus.hidden = pdfZoomStatus.hidden = document.format !== 'pdf';
    if (document.format!=='pdf') pdfReadingQuality.hidden=true;
    pdfDirtyStatus.hidden = document.format !== 'pdf' || !document.dirty;
    pdfDirtyStatus.textContent = wordDirtyStatus.textContent;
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
    else if (snapshot.pdfCertifiedAnnotationsOnly === true) mode.title = local(['认证签名仅允许编辑批注', 'The certification permits annotation editing']);
    else mode.removeAttribute('title');
    pdfPrintButton.disabled = preparingPrint || access.print === false;
    pdfCompareButton.disabled = access.copy === false;
    reading.hidden = editable;
    ribbon.hidden = !editable;
    slideSystem.sync();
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
        ...(list(obj(snapshot.word).revisions).length ? [wordReview.modeButton()] : [])] : document.format === 'xlsx'
        ? [sheetFind, ...(hasSheetAnnotations() ? [sheetAnnotations] : []),
          ...(obj(snapshot.workbook).revisionHistory ? [sheetRevisionHistory] : [])] : document.format === 'pdf'
        ? [pdfThumbnails, pdfPrintButton, ...(hasPdfProcessScreen() ? [pdfProcessScreen] : []), pdfCompareButton, pdfProtectionButton, ...(signedPdf ? [pdfCleanupImpact] : []),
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
  function slideAssetScope(signal: AbortSignal, revision: number, astRevision?: number,
    readSource?: (resource: string) => Promise<{ mime: string; base64: string }>, allowOleDecodeFailure = false,
    playback?: { source: SlideShowSource; visible?: Promise<void> }) {
    const requests: Promise<unknown>[] = [];
    const cache = readSource ? new Map<string, string>() : slidePictureSources;
    const verify = () => {
      signal.throwIfAborted();
      if (playback) {
        playback.source.signal.throwIfAborted();
        return;
      }
      if (document?.revision !== revision || astRevision !== undefined && document.astRevision !== astRevision) {
        throw new DOMException('The slide revision changed while rendering.', 'AbortError');
      }
    };
    const load = async (source: string): Promise<string> => {
      verify();
      const resource = source.replace(/^echo-resource:/u, '');
      const cached = cache.get(resource);
      if (cached) return cached;
      const asset = await (readSource ? readSource(resource)
        : app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource, revision }, signal));
      verify();
      const url = 'data:' + asset.mime + ';base64,' + asset.base64;
      cache.set(resource, url);
      if (cache.size > 48) cache.delete(cache.keys().next().value!);
      return url;
    };
    const track = (request: Promise<unknown>) => { requests.push(request) };
    return {
      signal, load, track, allowOleDecodeFailure, playback,
      url(source: string) { const request = load(source); track(request); return request },
      async ready() {
        const results = playback ? await Promise.allSettled(requests) : undefined;
        if (!playback) await Promise.all(requests);
        verify();
        return results?.filter(item => item.status === 'rejected').length ?? 0;
      },
    };
  }
  // Only a file returned by this document's own picker is authorized. Reading
  // a linked shape, reopening a deck or starting playback never follows a URI.
  function rememberLinkedVideo(file:OfficeFile,expected?:string):string {
    const url=new URL('file:///');
    url.pathname=file.path;
    if (expected && url.href!==expected) throw new Error(local(['请选择链接指向的原视频','Choose the original linked video']));
    const previous=selectedVideoFiles.get(url.href);
    if (previous)URL.revokeObjectURL(previous);
    const data=Uint8Array.from(atob(file.base64),c=>c.charCodeAt(0));
    selectedVideoFiles.set(url.href,URL.createObjectURL(new Blob([data],{type:file.mime})));
    return url.href;
  }
  function decodeSlideMedia(base64: string): Uint8Array<ArrayBuffer> {
    const bytes = Uint8Array as typeof Uint8Array & { fromBase64?(source: string): Uint8Array<ArrayBuffer> };
    if (bytes.fromBase64) return bytes.fromBase64(base64);
    const binary = atob(base64);
    const decoded = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) decoded[i] = binary.charCodeAt(i);
    return decoded;
  }
  function slideMediaUrl(resource: string, show?: SlideShowSource): Promise<string> {
    const key = resource.replace(/^echo-resource:/u, '');
    const cache = show?.media ?? slideMediaSources;
    const existing = cache.get(key);
    if (existing) return existing.ready;
    const signal = show?.signal ?? slideMediaRequests.signal;
    const asset = show ? show.read(key)
      : app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource: key, revision: document?.revision }, signal);
    const ready = asset.then(({ mime, base64 }) => {
        signal.throwIfAborted();
        if (!/^(?:audio|video)\//iu.test(mime) && mime !== 'text/vtt') {
          throw new Error(local(['此部件没有可播放的媒体类型', 'This part has no playable media type']));
        }
        const bytes = decodeSlideMedia(base64);
        source.blob = new Blob([bytes], { type: mime });
        const url = URL.createObjectURL(source.blob);
        source.url = url;
        return url;
      }).catch(error => {
        if (cache.get(key) === source) cache.delete(key);
        throw error;
      });
    const source: { url?: string; blob?: Blob; ready: Promise<string> } = { ready };
    cache.set(key, source);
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
    work?: ReturnType<typeof slideAssetScope>, place?: (url:string)=>string): HTMLImageElement {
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
            image.src = place?.(source) || source;
            try { await image.decode() } catch (error) { if (!work.signal.aborted && !work.playback) slidePictureSources.delete(key); throw error }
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
    const set = (url: string) => { if (!disposed) image.src = place?.(url) || url };
    const retry = () => {
      if (fallback) void resolve(fallback).catch(() => pictureUrl(fallback)).then(set).catch(() => {});
      else if (effects?.length) void pictureUrl(resource).then(set).catch(() => {});
    };
    if (fallback) image.addEventListener('error', retry, { once: true });
    void resolve(resource).then(set).catch(retry);
    return image;
  }

  async function mountSlideMediaCaptions(media: HTMLVideoElement, shape: Fields, signal: AbortSignal, show?: SlideShowSource): Promise<void> {
    const tracks = list(shape.mediaCaptions).filter(caption => text(caption.resourceId));
    const sources = await Promise.allSettled(tracks.map(track => slideMediaUrl(text(track.resourceId), show)));
    if (signal.aborted) return;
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

  function selectedMediaFrame() {
    return shapeIds.length === 1 ? currentSlideSurface()?.querySelector<HTMLElement>(
      '[data-slide-shape="' + CSS.escape(shapeIds[0]!) + '"] > .office-slide-media-frame') : undefined;
  }

  function syncSlideMediaButton() {
    const button = ribbon.querySelector<HTMLButtonElement>('[data-slide-play-current]');
    if (!button) return;
    const frame = selectedMediaFrame();
    const player = frame?.querySelector<HTMLMediaElement>('video,audio');
    const playing = player && !player.paused && !player.ended;
    button.disabled = !frame || Boolean(frame.dataset.slideMediaStatus);
    button.setAttribute('aria-pressed', String(Boolean(playing)));
    const name = local(playing ? ['暂停', 'Pause'] : ['播放', 'Play']);
    button.setAttribute('aria-label', name);
    button.dataset.hint = name;
    const label = button.querySelector('.office-action-label');
    if (label) label.textContent = name;
  }

  function configureSlideMediaPlayer(media: HTMLMediaElement, playback: Fields): void {
    media.volume = typeof playback.volume === 'number' ? Math.min(1, Math.max(0, playback.volume / 100)) : .5;
    media.muted = Boolean(playback.muted);
  }

  async function prepareSlidePreviewMedia(shape: Fields, signal: AbortSignal): Promise<{ media: HTMLMediaElement; src: string }> {
    const media = element(shape.type === 'video' ? 'video' : 'audio', 'office-slide-media');
    const mimeType = text(shape.mimeType);
    if (/^(?:audio|video)\//u.test(mimeType) && !media.canPlayType(mimeType)) {
      throw new Error(local(['此媒体格式无法播放', 'Unsupported media format']));
    }
    const src = await slideMediaUrl(text(shape.resourceId));
    signal.throwIfAborted();
    if (media instanceof HTMLVideoElement) await mountSlideMediaCaptions(media, shape, signal);
    signal.throwIfAborted();
    configureSlideMediaPlayer(media, obj(shape.playback));
    return { media, src };
  }

  function slideMedia(shape: Fields, thumbnail: boolean, accessible: boolean, presenting: boolean, settings: Fields,
    work?: ReturnType<typeof slideAssetScope>, viewLifetime?: AbortSignal, editorNode?: HTMLElement,
    showAudio?: ReturnType<typeof slideShowAudio>): HTMLElement {
    const resource = text(shape.resourceId);
    const linked = shape.type==='video' && !resource && /^file:\/\/\//iu.test(text(shape.externalSource)) ? text(shape.externalSource) : '';
    const localVideo = linked ? selectedVideoFiles.get(linked) : undefined;
    const poster = text(shape.posterResourceId);
    const video = shape.type === 'video';
    const region = element('div', 'office-slide-media-frame');
    const name = text(shape.name) || local(['幻灯片媒体', 'Slide media']);
    if (video && !poster && !shape.posterExternalSource) {
      region.dataset.posterStatus = 'missing';
      region.title = local(['缺少视频封面', 'Video poster unavailable']);
    }
    if (!resource && !localVideo && !shape.externalSource) {
      region.dataset.slideMediaSource = 'missing';
      region.title = [region.title, local(['缺少媒体源', 'Media source unavailable'])].filter(Boolean).join(' · ');
    }
    if (editorNode && !poster && !video) region.dataset.slideAudioEmpty='';
    const cover = poster ? pic(poster, undefined, undefined, undefined, undefined, work) : element('div', 'office-slide-thumbnail-media');
    if (cover instanceof HTMLImageElement) cover.alt = accessible ? name + ' · ' + local(['封面', 'Poster']) : '';
    else cover.append(icon(video ? 'video' : 'audio-lines'));
    region.append(cover);
    const playback = obj(shape.playback);
    if (presenting && settings.showNarration !== true && (shape.shapeNarration ?? playback.narration) === true) return region;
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
      if (editorNode) syncSlideMediaButton();
      if (focus && accessible) status.focus({ preventScroll: true });
    };
    if (!thumbnail && !resource && !localVideo) {
      unavailable('missing-source');
      if(linked && !presenting) {
        const caption:Caption=['选择链接视频','Locate linked video'];
        const locate=button(local(caption),()=>chooseFile(caption,locate,['mp4','webm'],async file=>{
          if(!region.isConnected)return;
          rememberLinkedVideo(file,linked);
          const replacement=slideMedia(shape,thumbnail,accessible,presenting,settings,work,viewLifetime,editorNode,showAudio);
          region.replaceWith(replacement);
          if(editorNode)slideMediaSelection.get(editorNode)?.(editorNode.classList.contains('office-active-object'));
          syncSlideMediaButton();
        }),undefined,'flat-button');
        locate.addEventListener('pointerdown',event=>event.stopPropagation());
        locate.addEventListener('click',event=>event.stopPropagation());
        region.querySelector('.office-slide-media-status')?.append(locate);
      }
    }
    else if (!thumbnail && (resource||localVideo)) {
      const revision = work?.playback?.source.signal ?? slideMediaRequests.signal;
      const span = number(playback.playAcrossSlides);
      const visible = work?.playback?.visible;
      const localScope = presenting && !video && showAudio && span > 1
        ? showAudio.mount(region,span,visible) : work?.signal ?? viewLifetime;
      const mounted = localScope ? AbortSignal.any([revision, localScope]) : revision;
      const mimeType = text(shape.mimeType);
      const playbackElement = video ? 'video' : 'audio';
      if (/^(?:audio|video)\//u.test(mimeType) && !element(playbackElement).canPlayType(mimeType)) {
        unavailable('unsupported-format');
        return region;
      }
      let editorMedia: HTMLMediaElement | undefined;
      let editorActivation: AbortController | undefined;
      let editorSelected = false;
      let playRequested = false;
      let restored: SlideMediaPosition | undefined;
      const volume = playback.muted ? 0 : typeof playback.volume === 'number' ? Math.min(1, Math.max(0, playback.volume / 100)) : .5;
      const editorControls = editorNode ? createSlideEditorMediaControls(app, name, volume, () => requestPlayback(true)) : undefined;
      if (editorControls) region.dataset.slideMediaEditor = '';

      function restorePoster(): void {
        editorActivation?.abort();
        editorActivation = undefined;
        editorMedia = undefined;
        playRequested = false;
        play.disabled = false;
        delete region.dataset.slideMediaStatus;
        editorControls?.reset();
        region.replaceChildren(cover, play);
        if (editorControls) region.append(editorControls.group);
      }
      function requestPlayback(startPlaying: boolean, automaticStart = false): void {
        if (mounted.aborted) return;
        if (editorMedia) {
          const media = editorMedia;
          if (startPlaying && media.paused) app.act(async () => {
            try { await media.play() }
            catch { if (editorMedia === media) unavailable('decode-error') }
          });
          else if (startPlaying) media.pause();
          return;
        }
        playRequested ||= startPlaying;
        if (play.disabled) return;
        const surface = region.closest<HTMLElement>('.slide-surface[data-document-page]');
        const owner = surface && documentRoot.contains(surface) ? surface : undefined;
        if (owner && owner !== currentSlideSurface()) openPage?.(Number(owner.dataset.documentPage));
        if (mounted.aborted || owner && owner !== currentSlideSurface()) return;
        const activation = owner ? new AbortController() : undefined;
        const lifetime = activation ? AbortSignal.any([mounted, activation.signal]) : mounted;
        if (editorControls) editorActivation = activation;
        owner?.addEventListener(slideSurfaceDeactivated, () => {
          activation?.abort();
          restorePoster();
        }, { once: true, signal: lifetime });
        const moveFocus = accessible && !automaticStart;
        play.disabled = true;
        app.act(async () => {
          let sourceReady = false;
          try {
            const src = localVideo ?? await slideMediaUrl(resource, work?.playback?.source);
            if (lifetime.aborted || !region.isConnected) return;
            sourceReady = true;
            const media = element(playbackElement, 'office-slide-media');
            media.controls = !editorSelected && (!presenting || settings.showMediaControls !== false);
            media.setAttribute('aria-label', name);
            const decodeFailed = () => { if (!lifetime.aborted && region.isConnected) unavailable('decode-error', moveFocus) };
            media.addEventListener('error', decodeFailed, { once: true, signal: lifetime });
            if (media instanceof HTMLVideoElement) await mountSlideMediaCaptions(media, shape, lifetime, work?.playback?.source);
            if (lifetime.aborted || !region.isConnected) return;
            const trim = obj(shape.mediaTrim);
            configureSlideMediaPlayer(media, playback);
            if (presenting) {
              const events = { signal: lifetime };
              const node = region.closest<HTMLElement>('[data-presentation-shape]');
              const reset = () => {
                if (video && playback.fullScreen) node?.classList.remove('slide-media-maximized');
                if (playback.showWhenStopped === false) {
                  if (playback.autoplay) region.style.visibility='hidden';
                  else region.dataset.slideMediaIdle='';
                }
                if (playback.rewind && !lifetime.aborted) media.currentTime = number(trim.startMs) / 1000;
              };
              media.addEventListener('playing', () => {
                if (video || playback.showWhenStopped !== false) {
                  region.style.visibility = '';
                  delete region.dataset.slideMediaIdle;
                }
                if (video && playback.fullScreen) node?.classList.add('slide-media-maximized');
              }, events);
              media.addEventListener('ended', reset, events);
              media.addEventListener('slide-clip-finished', reset, events);
              if (video && playback.fullScreen) window.addEventListener('keydown', event => {
                if (event.key !== 'Escape' || !node?.classList.contains('slide-media-maximized')) return;
                event.preventDefault();
                event.stopImmediatePropagation();
                media.pause();
                node.classList.remove('slide-media-maximized');
              }, { ...events, capture: true });
            }
            if (presenting) region.dispatchEvent(new CustomEvent(slideMediaReady, { detail: { media, signal: lifetime } }));
            const range = {
              startMs: number(trim.startMs), endMs: number(trim.endMs), loop: Boolean(playback.loop),
              repeatTimes: typeof playback.repeatTimes === 'number' ? playback.repeatTimes : undefined,
              repeatDurationMs: typeof playback.repeatDurationMs === 'number' ? playback.repeatDurationMs : undefined,
            };
            mountSlideMediaPlayback(media, range, lifetime, decodeFailed);
            const fade = obj(shape.mediaFade);
            mountSlideFade(media,range,number(fade.inMs),number(fade.outMs),lifetime);
            if (editorControls) {
              media.preload = 'metadata';
              if (media instanceof HTMLVideoElement) media.addEventListener('loadeddata', () => {
                media.dataset.slideEditorMediaReady = '';
              }, { once: true, signal: lifetime });
            }
            media.src = src;
            if (editorControls) {
              editorMedia = media;
              editorControls.bind(media, range, lifetime);
              for (const event of ['play', 'pause', 'ended']) media.addEventListener(event, syncSlideMediaButton, { signal: lifetime });
              play.remove();
              region.insertBefore(media, editorControls.group);
            } else region.replaceChildren(media);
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
            if (restored) {
              const saved = restored;
              media.addEventListener('loadedmetadata', () => {
                media.playbackRate = saved.rate;
                media.volume = saved.volume;
                media.muted = saved.muted;
                media.currentTime = saved.time;
                if (!saved.paused) void media.play().catch(decodeFailed);
              }, { once: true, signal: lifetime });
            } else if (playRequested) await media.play();
          } catch {
            if (!lifetime.aborted && region.isConnected) unavailable(sourceReady ? 'decode-error' : 'missing-source', moveFocus);
          } finally { if (!lifetime.aborted) play.disabled = false }
        });
      }
      const play = button(local(['播放媒体', 'Play media']), event => {
        event.stopPropagation();
        requestPlayback(true);
      }, 'play', 'office-slide-play');
      if (!accessible) {
        play.tabIndex = -1;
        play.addEventListener('pointerdown', event => event.preventDefault());
      }
      region.append(play);
      // A native media action covers the entire poster in the slide show.
      // Once the player replaces it, leave its controls and seeking alone.
      if (presenting && obj(obj(shape.clickAction).actionSetting).kind === 'media') {
        region.addEventListener('click', event => {
          if (!region.contains(play) || event.target instanceof Element && event.target.closest('button, audio, video, a')) return;
          event.preventDefault();
          event.stopPropagation();
          requestPlayback(true);
        }, { signal: mounted });
      }
      if (editorNode && editorControls) {
        region.append(editorControls.group);
        slideMediaSelection.set(editorNode, active => {
          if (editorSelected === active || mounted.aborted) return;
          editorSelected = active;
          editorControls.group.hidden = !active;
          if (!active) { restorePoster(); return }
          if (editorMedia) editorMedia.controls = false;
          requestPlayback(false);
        });
      }
      if (presenting) region.addEventListener(resumeSlideMedia, event => {
        restored = (event as CustomEvent<SlideMediaPosition>).detail;
        requestPlayback(false, true);
      }, { signal: mounted, once: true });
      if (presenting && playback.showWhenStopped === false) {
        if (playback.autoplay) region.style.visibility='hidden';
        else region.dataset.slideMediaIdle='';
      }
      if (presenting && playback.autoplay === true) {
        const delay = Math.min(2_147_483_647, Math.max(0, number(playback.startDelayMs)));
        const schedule = () => {
          if (mounted.aborted) return;
          const start = window.setTimeout(() => {
            if (!mounted.aborted && !restored && play.isConnected) requestPlayback(true, true);
          }, delay);
          mounted.addEventListener('abort', () => window.clearTimeout(start), { once: true });
        };
        if (visible) void visible.then(schedule);
        else schedule();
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
        const work = slideAssetScope(signal, version);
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

  function selectedSlideTable(): Fields | undefined {
    if (shapeIds.length !== 1) return;
    const shape = slideTargets(list(currentSlide().elements)).find(({ shape }) => shape.id === shapeIds[0])?.shape;
    return shape?.type === 'table' ? shape : undefined;
  }

  function selectedSlideClipboardCell(): Fields | undefined {
    if (!slideCell) return;
    return list(selectedSlideTable()?.rows).flatMap(row => list(row.cells)).find(cell => cell.id === slideCell);
  }

  async function clearSlideTableCells(): Promise<void> {
    const table = selectedSlideTable();
    if (!table || !slideCell || obj(table.locks).noTextEdit) return;
    const active = selectedSlideClipboardCell();
    const range = slideTableRange(table, slideCell, slideCellEnd);
    const cells = range?.cells ?? (active ? [active] : []);
    const commands = cells.flatMap(cell => {
      const value = text(cell.text);
      const paragraphs = slideEditableParagraphs(list(obj(cell.textBody).paragraphs), value);
      if (!value || slideTextNeedsNativeEdit(paragraphs)) return [];
      const empty = replaceSlideText(paragraphs, { start: 0, end: value.length }, '', false);
      return [{ kind: 'presentation.setTableCellText', slideId: currentSlide().id,
        shapeId: table.id, cellId: cell.id, paragraphs: slideAuthoredParagraphs(empty) }];
    });
    if (commands.length) await applyCommand({ command: commands.length === 1 ? commands[0]
      : { kind: 'document.batch', commands } });
  }

  function openClipboardCell(): SlideInlineEditor | undefined {
    const cell = selectedSlideClipboardCell();
    const node = activeSlideCell();
    if (!cell || !node) return;
    slideCellEditors.get(node)?.({ start: 0, end: text(cell.text).length });
    return slideInlineEditors.get(node);
  }

  function slideClipboardEditorCurrent(editor: SlideInlineEditor, draft: Fields[], range: { start: number; end: number }): boolean {
    if (disposed || document?.mode !== 'edit' || currentSlideInlineEditor() !== editor || editor.paragraphs() !== draft) return false;
    const selected = editor.selection();
    return selected.start === range.start && selected.end === range.end;
  }

  async function copySlideSelection(): Promise<void> {
    const thumbnail = clipboardSlideThumbnail();
    if (thumbnail) {
      await copySlidePages(clipboardSlideIds(thumbnail, slideClipboardRoster().pages), thumbnail);
      return;
    }
    const editor = currentSlideInlineEditor();
    const cell = selectedSlideClipboardCell();
    const range = slideTableRange(selectedSlideTable(), slideCell, slideCellEnd);
    if (editor) {
      const source = editor.copy();
      if (source.plain) await writeSlideClipboardText(source);
    } else if (range) await writeSlideClipboardText({ plain: slideTableRangeCopy(range) });
    else if (cell) {
      const value = text(cell.text);
      const paragraphs = slideEditableParagraphs(list(obj(cell.textBody).paragraphs ?? cell.paragraphs), value);
      const node = activeSlideCell();
      const inherited = node ? slideTextPreviews.get(node)?.inheritedFormat : undefined;
      await writeSlideClipboardText(copySlideTextRange(paragraphs, { start: 0, end: value.length }, window.document, inherited));
    } else await copySlideObjects();
  }

  async function cutSlideSelection(): Promise<void> {
    const thumbnail = clipboardSlideThumbnail();
    if (thumbnail) {
      const { pages, signature } = slideClipboardRoster();
      await cutSlidePages(clipboardSlideIds(thumbnail, pages), thumbnail, signature);
      return;
    }
    const inline = currentSlideInlineEditor();
    const cells = inline ? undefined : slideTableRange(selectedSlideTable(), slideCell, slideCellEnd);
    if (cells) {
      const choice = slideSelectionChoice, page = slidePageChoice;
      await writeSlideClipboardText({ plain: slideTableRangeCopy(cells) });
      if (choice === slideSelectionChoice && page === slidePageChoice && document?.mode === 'edit') await clearSlideTableCells();
      return;
    }
    const editor = inline ?? openClipboardCell();
    if (!editor) {
      if (!slideCell) await cutSlideObjects();
      return;
    }
    const range = editor.selection();
    const draft = editor.paragraphs();
    const source = editor.copy(range);
    if (!source.plain) return;
    await writeSlideClipboardText(source);
    if (slideClipboardEditorCurrent(editor, draft, range)) editor.replace('', range);
  }

  async function pasteSlideText(editor: SlideInlineEditor, range = editor.selection(), mode: SlidePasteMode = 'source'): Promise<void> {
    const draft = editor.paragraphs();
    const source = await readSlideClipboardText();
    if (slideClipboardEditorCurrent(editor, draft, range) && (source.plain || source.html)) editor.paste(source, mode, range);
  }

  async function slidePasteOptions(anchor: HTMLElement): Promise<void> {
    const target = captureSlideOverlay(anchor);
    if (!target) return;
    const page = clipboardSlideThumbnail();
    const editor = currentSlideInlineEditor();
    const range = editor?.selection(), draft = editor?.paragraphs();
    const { pages, signature } = slideClipboardRoster();
    const position = page ? pages.findIndex(item => item.id === page) + 1 : slide + 1;
    const source = await readSlideClipboard(app, true);
    if (!anchor.isConnected || !target.valid()) return;
    openSlidePasteOptions(app, anchor, source, page ? 'slides' : editor || slideCell ? 'text' : 'canvas', async choice => {
      target.check();
      if (choice === 'image') {
        if (source.image) await pasteSlideObjects({ plain: '', image: source.image });
        return;
      }
      if (choice === 'objects') { await pasteSlideObjects(source); return }
      if (editor && draft && range) {
        if (slideClipboardEditorCurrent(editor, draft, range)) {
          editor.root.focus({ preventScroll: true });
          editor.paste(source, choice, range);
        }
      } else if (slideCell) {
        const cell = openClipboardCell();
        if (cell) cell.paste(source, choice, cell.selection());
      } else if (source.native?.kind === 'slides' && choice !== 'plain') {
        if (position > 0) await pasteSlidePages(position, signature, source, choice);
      } else await pasteSlideObjects(source, choice);
    });
  }

  async function pasteSlideSelection(mode: SlidePasteMode = 'source'): Promise<void> {
    const thumbnail = clipboardSlideThumbnail();
    if (thumbnail) {
      const { pages, signature } = slideClipboardRoster();
      const position = pages.findIndex(page => page.id === thumbnail);
      if (position >= 0) await pasteSlidePages(position + 1, signature);
      return;
    }
    const editor = currentSlideInlineEditor() ?? openClipboardCell();
    if (editor) await pasteSlideText(editor, undefined, mode);
    else if (!slideCell) await pasteSlideObjects();
  }

  function showSlidePasteChoices(root: HTMLElement, mode: SlidePasteMode, change: (mode: SlidePasteMode) => void): () => void {
    const panel = element('div', 'office-slide-quick-tools');
    const select = element('select', 'office-select');
    select.setAttribute('aria-label', local(['粘贴选项', 'Paste options']));
    for (const [value, label] of slidePasteModes) select.add(new Option(local(label), value));
    select.value = mode;
    select.addEventListener('change', () => { change(select.value as SlidePasteMode) });
    panel.append(select);
    let last: DOMRect | undefined;
    return app.popups.toolbar(() => {
      if (!root.isConnected || !currentSlideSurface()?.contains(root)) return;
      const selected = root.ownerDocument.getSelection();
      if (selected?.rangeCount && root.contains(selected.focusNode)) {
        const range = selected.getRangeAt(0).cloneRange();
        range.collapse(false);
        const box = range.getBoundingClientRect();
        if (box.height || box.width) last = box;
      }
      return last ?? root.getBoundingClientRect();
    }, panel, undefined, root, { consumeOwnerEscape: true });
  }

  function retainSlideInlineFocus(target: EventTarget | null, root: HTMLElement): boolean {
    if (!(target instanceof Element)) return false;
    const trigger = officeGroupTrigger(target);
    if (trigger && ribbon.contains(trigger) && target.closest('[data-slide-character-control]')) return true;
    return app.popups.returnsFocusTo(target, root)
      || app.popups.returnsFocusTo(target, ribbon) && (!ribbon.contains(target) || Boolean(target.closest(
        '[data-slide-character-control], [data-slide-clipboard-control], [data-slide-format-form], [role=tab], .office-group-trigger, .office-group-overflow')));
  }

  function slideTextDrafts(): FailedSlideText[] {
    return slideTextDraftsFor(app, id);
  }

  function syncSlideDraftStatus(): void {
    const recoverable = document?.format === 'pptx' && slideTextDrafts().length > 0;
    slideDraftStatus.hidden = !recoverable;
    if (document?.format === 'pptx') app.markTabDirty(tab, document.dirty || recoverable || notesPane.hasDraft
      || pendingSlideSaves > 1 || slideTasks.has('save') && slideTextWrites.size > 0);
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

  function slideDraftKey(address: SlideTextAddress, paragraphs: Fields[]): string {
    const source = sha256Hex(JSON.stringify(slideAuthoredParagraphs(paragraphs)));
    return JSON.stringify([id, address.slideId, address.shapeId, address.cellId, source]);
  }

  function slideTextSourceAt(presentation: Fields, { slideId, shapeId, cellId }: SlideTextAddress): Fields[] | undefined {
    const page = list(presentation.slides).find(page => page.id === slideId);
    const shape = slideTargets(list(page?.elements)).find(({ shape }) => shape.id === shapeId)?.shape;
    const locks = obj(shape?.locks);
    if (locks.noSelect === true || locks.noTextEdit === true) return;
    const target = cellId ? list(shape?.rows).flatMap(row => list(row.cells)).find(cell => cell.id === cellId) : shape;
    if (target) return slideEditableParagraphs(list(obj(target.textBody).paragraphs), text(target.text));
  }

  function resumeSlideProjection(): void {
    if (document?.format !== 'pptx' || Number(documentRoot.dataset.currentDocumentRevision) <= document.revision) return;
    if (checking || busy) retrySlidePreview();
    else app.act(watch);
  }

  function forgetSlideTextDraft(entry: FailedSlideText): void {
    const drafts = failedSlideTexts.get(app);
    if (drafts?.get(entry.key) === entry) drafts.delete(entry.key);
    if (!disposed) syncSlideDraftStatus();
  }

  function slideTextDraftOptions(address: SlideTextAddress, source: Fields[],
    write: (paragraphs: Fields[], target: SlideTextSource) => Promise<void>, placementBounds?: SlideTextBoxBounds) {
    const key = slideDraftKey(address, source);
    const initial = failedSlideTexts.get(app)?.get(key);
    const retainDraft = (draft: SlideInlineDraft) => {
      const drafts = failedSlideTexts.get(app) ?? new Map<string, FailedSlideText>();
      drafts.set(key, { documentId: id, key, address, draft, placementBounds });
      failedSlideTexts.set(app, drafts);
      if (!disposed) syncSlideDraftStatus();
    };
    return {
      recovery: initial?.draft,
      retainDraft,
      onDiscard: () => { if (initial) forgetSlideTextDraft(initial) },
      commit: (draft: SlideInlineDraft) => {
        const result = write(draft.paragraphs, { address, key }).then(() => {
          if (initial) forgetSlideTextDraft(initial);
        }, error => {
          retainDraft(draft);
          throw error;
        });
        slideTextWrites.add(result);
        const done = () => { slideTextWrites.delete(result) };
        void result.then(done, done);
        return result;
      },
      onError: (error: unknown) => app.alert(error),
    };
  }

  function showSlideTextDrafts(anchor: HTMLElement): void {
    const pages = list(obj(snapshot.presentation).slides);
    app.popups.menu(anchor, slideTextDrafts().map(entry => {
      const { slideId, shapeId, cellId } = entry.address;
      const index = pages.findIndex(page => page.id === slideId);
      const shape = slideTargets(list(pages[index]?.elements)).find(({ shape }) => shape.id === shapeId)?.shape;
      const source = slideTextSourceAt(obj(snapshot.presentation), entry.address);
      const restore = document?.mode === 'edit' && (entry.placementBounds ? index >= 0 : source && entry.key === slideDraftKey(entry.address, source));
      const name = entry.placementBounds ? local(['新文本框', 'New text box']) : text(shape?.name) || shapeId;
      const target = [index >= 0 ? String(index + 1) : undefined, name, cellId?.split(':').slice(-2)
        .map(position => Number(position) + 1).join(' × ')].filter(Boolean).join(' · ');
      return { label: target, icon: 'text-cursor-input', run: () => {}, children: [
        { label: local(['继续编辑', 'Continue editing']), icon: 'pencil', disabled: !restore, run: () => {
          requestedSlideDraft = entry;
          restoreSlideTextDraft(jumpToNativeSlide(slideId));
        } },
        { label: local(['复制草稿文字', 'Copy draft text']), icon: 'copy', run: () => app.act(() => navigator.clipboard.writeText(
          entry.draft.paragraphs.map(paragraph => list(paragraph.runs).map(run => text(run.text)).join('')).join('\n'))) },
        { label: local(['放弃此草稿', 'Discard this draft']), icon: 'trash-2', danger: true, run: () => forgetSlideTextDraft(entry) },
      ] };
    }));
  }

  function restoreSlideTextDraft(surface: HTMLElement | undefined): void {
    const entry = requestedSlideDraft;
    if (!entry || !surface || surface !== currentSlideSurface() || surface.dataset.slideId !== entry.address.slideId) return;
    if (entry.placementBounds) {
      const place = slideTextBoxPlacers.get(surface);
      if (!place || document?.mode !== 'edit') return;
      requestedSlideDraft = undefined;
      place(entry.placementBounds, entry);
      return;
    }
    const { shapeId, cellId } = entry.address;
    const shape = surface.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(shapeId) + '"]');
    if (!shape) return;
    const cell = cellId ? shape.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(cellId) + '"]') : undefined;
    const edit = cellId ? cell && slideCellEditors.get(cell) : slideTextEditors.get(shape);
    requestedSlideDraft = undefined;
    if (!edit || document?.mode !== 'edit') return;
    selectSlideShape(shape, cellId);
    edit(entry.draft.selection);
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
        : editor ? slideInlineSelection(editor) : undefined;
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
      const shape = slideTargets(list(currentSlide().elements)).find(({ shape }) => shape.id === range.shapeId)?.shape;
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
      const source = slideEditableParagraphs(paragraphs, value);
      const protectedRuns = slideTextNeedsNativeEdit(paragraphs);
      if (range.cellId && protectedRuns) return;
      const updated = replaceSlideText(source, range, insert, protectedRuns);
      if (updated === source) return;
      const change = protectedRuns ? { kind: 'presentation.setShapeTextCharacters', replacements: slideCharacterEdits(source, updated) }
        : { kind: range.cellId ? 'presentation.setTableCellText' : 'presentation.setShapeText',
          ...(range.cellId ? { cellId: range.cellId } : {}), paragraphs: slideAuthoredParagraphs(updated) };
      await applyCommand({ command: { ...change, slideId: range.slideId, shapeId: range.shapeId } });
    };
    const hasText = range.end > range.start;
    const copied = () => inline?.copy(range) ?? { plain: value.slice(range.start, range.end) };
    const disabledReason = local(['选中文字后可用', 'Available after selecting text']);
    const clipboard: MenuAction[] = [
      { label: local(['复制', 'Copy']), icon: 'copy', disabled: !hasText, disabledReason, shortcut: shortcutPrefix + 'C',
        run: () => app.act(() => writeSlideClipboardText(copied())) },
    ];
    if (inline || textarea && !textarea.readOnly && node.contains(textarea)) {
      clipboard.unshift({ label: local(['剪切', 'Cut']), icon: 'scissors', disabled: !hasText, disabledReason,
        shortcut: shortcutPrefix + 'X', run: () => app.act(async () => {
        await writeSlideClipboardText(copied());
        await replace('');
      }) });
      clipboard.push({ label: local(['粘贴', 'Paste']), icon: 'clipboard-paste', shortcut: shortcutPrefix + 'V', run: () => app.act(async () => {
        if (inline) { await pasteSlideText(inline, range); return }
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
    const node = hit && (direct ? hit : hit.closest<HTMLElement>('[data-slide-shape].office-active-object') ?? slideGroupTarget(hit));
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
      const media=slideTargets(list(item.elements)).find(target=>target.shape.id===shapeId)?.shape;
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
            await slideMediaUrl(resource);
            if(document?.revision!==revision)return;
            const blob=slideMediaSources.get(resource.replace(/^echo-resource:/u,''))?.blob;
            if(!blob)return;
            const name=safeFilename(text(media.name),video?'video':'audio');
            downloadOfficeAsset(blob,name.toLowerCase().endsWith('.'+suffix)?name:name+'.'+suffix);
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

  documentRoot.addEventListener('contextmenu', event => {
    if (!(event.target instanceof Element) || event.defaultPrevented || document?.mode !== 'edit') return;
    if (document.format === 'pptx' && openSlideContext(event, event.target)) return;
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
    const work = slideAssetScope(signal, revision, astRevision, undefined, thumbnail !== 'companion');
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
      restoreSlideTextDraft(paper);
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
    const shape = slideTargets(list(item.elements)).find(({ shape }) => shape.id === shapeIds[0])?.shape;
    const surface = documentRoot.querySelector<HTMLElement>('.slide-surface[data-document-page="' + (slide + 1) + '"]:not([hidden])');
    const node = shape && surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(text(shape.id)) + '"]');
    if (shape?.type !== 'image' || !node || !surface) return;
    closeSlideCrop?.();
    closeSlideCrop = startSlidePictureCrop(app, node, surface, item, shape, request.signal,
      mutation => command({ command: mutation }));
  }
  function paintSlideSelection(surface: Element | null, ids: readonly string[], cell?: string, cellEnd?: string): void {
    const selected: HTMLElement[] = [];
    for (const shape of surface?.querySelectorAll<HTMLElement>('[data-slide-shape]') ?? []) {
      const active = ids.includes(shape.dataset.slideShape ?? '');
      shape.classList.toggle('office-active-object', active);
      slideChartControls.get(shape)?.sync();
      slideMediaSelection.get(shape)?.(active && ids.length === 1);
      if (active) selected.push(shape);
    }
    for (const candidate of surface?.querySelectorAll<HTMLElement>('[data-slide-cell][aria-selected]') ?? []) {
      if (candidate.dataset.slideCell !== cell) candidate.removeAttribute('aria-selected');
      candidate.removeAttribute('data-slide-cell-range');
    }
    const activeCell = cell ? surface?.querySelector('[data-slide-cell="' + CSS.escape(cell) + '"]') : undefined;
    const range = cellEnd ? slideTableRange(selectedSlideTable(), cell, cellEnd) : undefined;
    const table = range && activeCell?.closest('table');
    if (table) paintSlideTableRange(table, range);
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
    if (slideInspector === 'diagram' && !properties.hidden && slideDiagramPane && slideDiagramPane.shape.id === shape.id)
      slideDiagramPane.sync(nodeId);
  }

  function setSlideSelection(ids: string[], surface: Element | null, cell?: string, cellEnd?: string, chart?: ChartElement, pivot = cell): void {
    foundSlideText = undefined;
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
    slideObjectReveal = true;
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
    const parent = nodes[0] && slideParentGroup(nodes[0]);
    const target = slideCell && nodes.length === 1 ? nodes[0]
      : parent && nodes.every(node => slideParentGroup(node) === parent) ? parent : undefined;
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
    companionNavigate?: (index: number) => void, work?: ReturnType<typeof slideAssetScope>, mediaLifetime?: AbortSignal,
    showAudio?: ReturnType<typeof slideShowAudio>): HTMLElement {
    const presenting = !!actionInShow;
    const staticPreview = Boolean(thumbnail) && thumbnail !== 'companion' && !presenting;
    const documentSurface = !thumbnail && !presenting;
    const editingSignal = documentSurface ? work?.signal ?? request?.signal : undefined;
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
    const unavailableSlideLink = (action: Fields) => action.kind === 'unresolved' && obj(action.actionSetting).kind === 'slide';
    const markUnavailableSlideLink = (node: HTMLElement) => {
      const reason = local(['目标幻灯片不可用', 'Destination slide unavailable']);
      node.classList.add('office-slide-link-unavailable');
      node.setAttribute('aria-disabled', 'true');
      node.setAttribute('aria-description', reason);
      node.title = node.title ? node.title + ' · ' + reason : reason;
    };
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
      if (!staticPreview && !editable && unavailableSlideLink(obj(run.clickAction))) {
        const link = element('span', 'office-slide-link', text(run.text));
        if (accessible) {
          link.setAttribute('role', 'link');
          link.tabIndex = 0;
        }
        link.title = text(run.tooltip);
        markUnavailableSlideLink(link);
        link.addEventListener('click', event => event.stopPropagation());
        return link;
      }
      if (thumbnail === 'print' && external) {
        // Chromium emits a PDF annotation from the link. Keep paper preview
        // passive and never resolve internal links against a filtered range.
        const link = element('a','slide-text-link',text(run.text));
        link.href = external;
        link.tabIndex = -1;
        link.rel = 'noopener noreferrer';
        link.addEventListener('click', event => event.preventDefault());
        link.addEventListener('auxclick', event => event.preventDefault());
        return link;
      }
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
      const placement = shape === slideTextPlacement?.shape ? slideTextPlacement : undefined;
      const pointSize = (value: number) => value * 12700 / parentWidth * 100 + 'cqw';
      if (shape.hidden === true) return;
      editable = editable && obj(shape.locks).noSelect !== true;
      const accessible = announce && (editable || shape.decorative !== true);
      const group = accessible && shape.type === 'group' && !editable ? groupLabel(shape) : '';
      if (!accessible) node.setAttribute('aria-hidden', 'true');
      else if (group) {
        node.setAttribute('role', 'img');
        node.setAttribute('aria-label', group);
      }
      if ((documentSurface || thumbnail === 'transition') && !placement && typeof shape.id === 'string') node.dataset.slideTextObject = source + ':' + shape.id;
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
      if (geometry.unavailable && documentSurface) {
        node.dataset.slideGeometryUnavailable = text(obj(geometry.unavailable).reason);
        node.title = local(['自定义几何公式循环，当前显示矩形外观。','Circular geometry reference. Showing a rectangle.']);
      }
      const preset = text(shape.preset ?? geometry.preset);
      if (preset) node.dataset.shapePreset = preset;
      const stroke = color(obj(shape.line).color) || color(obj(obj(shape.line).fill).color);
      const solidThumbnailRect = item.paperThumbnail === true && preset === 'rect'
        && effectiveFill.kind === 'solid' && !stroke;
      const rotation = number(shape.rotation);
      let syncResizeHandles: (() => void) | undefined;
      const drawingTransform = (degrees: number) =>
        slideDrawingTransform(degrees, axisRatio, Boolean(shape.flipHorizontal), Boolean(shape.flipVertical));
      function paintRotation(degrees: number): void {
        node.style.transform = drawingTransform(degrees);
        syncResizeHandles?.();
      }
      let orientation = ancestorOrientation;
      if (rotation || shape.flipHorizontal || shape.flipVertical) {
        paintRotation(rotation);
        const matrix = new DOMMatrix(drawingTransform(rotation));
        orientation = ancestorOrientation?.multiply(matrix) ?? matrix;
      }
      const gradientOrientation = [effectiveFill, obj(shape.line)].some(paint => paint.kind === 'gradient' && paint.rotateWithShape === false)
        ? axisRatio === 1 ? orientation : (orientation ?? new DOMMatrix()).scale(axisRatio, 1) : undefined;
      const vector = !solidThumbnailRect && (shape.type === 'shape' || shape.type === 'connector')
        ? slideShapeGeometry(shape, effectiveFill, pointSize, resourceUrl, gradientOrientation, work?.track,
          axisRatio === 1 ? orientation : (orientation ?? new DOMMatrix()).scale(1, 1 / axisRatio)) : undefined;
      const lineShape = isSlideLineShape(shape);
      if (vector) {
        if (lineShape) {
          const view = vector.viewBox.baseVal;
          // Match the minimum display box without stretching a zero-width or zero-height native line.
          const visibleWidth = Math.max(view.width, parentWidth * .002), visibleHeight = Math.max(view.height, parentHeight * .002);
          if (visibleWidth !== view.width || visibleHeight !== view.height) {
            vector.setAttribute('viewBox', `0 0 ${visibleWidth} ${visibleHeight}`);
            node.style.transformOrigin = `${number(rect.width) / visibleWidth * 50}% ${number(rect.height) / visibleHeight * 50}%`;
          }
        }
        node.classList.add('office-slide-vector-shape');
        const unfilled = editable && effectiveFill.kind === 'none' && shape.textBox !== true && !shape.placeholder;
        if (unfilled) node.classList.add('office-slide-unfilled-shape');
        if (unfilled || lineShape || (preset !== 'rect' && effectiveFill.kind && effectiveFill.kind !== 'none')) {
          node.classList.add('office-slide-geometry-hit');
        }
        node.append(vector);
        mountPptxDrawingShapeEffects(node,vector,list(shape.effects),rect,pointSize);
        if (editable && editingSignal && (unfilled || lineShape)) mountSlideStrokeHitArea(vector, editingSignal);
      } else if (shape.type !== 'group') {
        const fill = solidThumbnailRect ? slidePaintCss(effectiveFill) : color(shape.fill) || color(effectiveFill.color);
        if (fill) node.style.background = fill;
        if (stroke && shape.type !== 'image') node.style.border = '1px solid ' + stroke;
      }
      const shadows = list(shape.type === 'table' ? shape.tableEffects : shape.effects).flatMap(effect => {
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
      const model = obj(shape.modelPreview);
      const resource = picture ? picture.resource || text(model.previewResourceId)
        : text(shape.resourceId ?? shape.imageResourceId ?? obj(shape.image).resourceId ?? obj(shape.image).src);
      if (picture && model.preview) {
        node.dataset.modelPreview = text(model.preview);
        const issues = Array.isArray(model.issues) ? model.issues : [];
        if (issues.length) {
          node.dataset.modelIssues = issues.join(' ');
          node.title = issues.map(issue => issue === 'missing-model'
            ? local(['缺少三维模型', '3D model unavailable'])
            : issue === 'missing-model-picture'
              ? local(['缺少替代图片，显示模型内的预览图', 'Fallback picture unavailable, showing the model raster'])
              : local(['缺少三维模型预览图', '3D model preview unavailable'])).join(' · ');
        }
      }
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
            let decodeFailures = 0;
            for (const resource of resources) {
              try {
                const url = await (work?.load ?? pictureUrl)(resource);
                work?.signal.throwIfAborted();
                if (disposed) return;
                image.src = url;
                try { await image.decode() }
                catch (error) {
                  if (error instanceof DOMException && error.name === 'EncodingError') decodeFailures++;
                  throw error;
                }
                work?.signal.throwIfAborted();
                frame.dataset.objectPreviewStatus = 'ready';
                return;
              } catch { work?.signal.throwIfAborted() }
            }
            image.hidden = true;
            status.hidden = false;
            unavailable('decode-error', local(['无法显示后备图', 'Fallback image unavailable']));
            // Only an OLE preview read successfully but rejected by the image
            // decoder can settle the workbench on its visible error tile.
            // Missing bytes, cancelled jobs and export still fail the request.
            if (work && (!work.allowOleDecodeFailure || decodeFailures !== resources.length))
              throw new Error('PPTX object preview could not be decoded');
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
        const artwork = renderSlideInk({ ...shape, width: number(rect.width) / 12700, height: number(rect.height) / 12700 }, local(['墨迹', 'Ink']));
        artwork.classList.add('office-slide-ink');
        artwork.style.inlineSize = '100%';
        artwork.style.blockSize = '100%';
        node.append(artwork);
      } else if (shape.type === 'audio' || shape.type === 'video') {
        const editor = editable && documentSurface && source === 'slide' && !slideMasterSelection ? node : undefined;
        node.append(slideMedia(shape, staticPreview, accessible, presenting, obj(base.showProperties),
          work, mediaLifetime, editor, showAudio));
      } else if (resource) {
        const effects = shape.type === 'image' ? list(shape.pictureEffects) : [];
        const raster = slidePictureNeedsRaster(effects);
        const tile=shape.type==='image' && shape.fillMode==='tile' ? (url:string)=> {
          const crop=obj(shape.crop);
          return placedPictureUrl({mode:'tile',tile:shape.tile,...obj(shape.naturalSize),
            sourceBounds:{l:crop.left,t:crop.top,r:crop.right,b:crop.bottom}},
          {width:number(rect.width),height:number(rect.height)},url);
        } : undefined;
        const image = pic(resource, undefined, undefined, raster ? effects : undefined, picture?.fallback, work,tile);
        image.alt = accessible ? alternative(shape) || text(shape.name) : '';
        if (picture?.linked) image.title = picture.linked;
        const crop = obj(shape.crop);
        const ratio = (key: string) => number(crop[key]);
        const horizontal = 100 - ratio('left') - ratio('right');
        const vertical = 100 - ratio('top') - ratio('bottom');
        if (shape.type === 'image') {
          const frame = element('div', 'slide-picture-frame');
          frame.dataset.slidePictureSource = '';
          image.style.opacity = String(raster ? 1 : Math.max(0, Math.min(1, 1 - number(shape.transparency) / 100)));
          if (!tile && horizontal > 0 && vertical > 0) {
            image.style.width = 10_000 / horizontal + '%';
            image.style.height = 10_000 / vertical + '%';
            image.style.left = -100 * ratio('left') / horizontal + '%';
            image.style.top = -100 * ratio('top') / vertical + '%';
          }
          frame.append(image);
          const mask = preset && preset !== 'rect'
            ? slideShapeGeometry(shape, {kind:'none'}, pointSize, resourceUrl, gradientOrientation, work?.track) : undefined;
          if (mask) {
            const view=mask.viewBox.baseVal;
            const clip=window.document.createElementNS('http://www.w3.org/2000/svg','clipPath');
            clip.id='pptx-picture-mask-'+crypto.randomUUID();
            clip.setAttribute('clipPathUnits','objectBoundingBox');
            for (const path of mask.querySelectorAll<SVGPathElement>(':scope > path')) {
              const outline=window.document.createElementNS('http://www.w3.org/2000/svg','path');
              outline.setAttribute('d',path.getAttribute('d')??'');
              outline.setAttribute('transform','scale('+1/view.width+' '+1/view.height+')');
              clip.append(outline);
            }
            mask.querySelector('defs')!.append(clip);
            frame.style.clipPath='url(#'+clip.id+')';
            frame.append(mask);
          } else if (stroke) {
            const outline = element('span', 'slide-picture-outline');
            const line = obj(shape.line);
            const pointWidth = number(line.width) || 1;
            outline.style.borderWidth = `max(1px, ${pointWidth * 12700 / parentWidth * 100}cqw)`;
            const dash = text(line.dash).toLowerCase();
            outline.style.borderStyle = dash.includes('dot') && !dash.includes('dash') ? 'dotted' : dash.includes('dash') ? 'dashed' : 'solid';
            outline.style.borderColor = stroke;
            outline.style.opacity=String(1-number(line.transparency)/100);
            const inset=outline.style.borderWidth;
            if(line.join==='round')outline.style.borderRadius=inset;
            if(line.join==='bevel'){
              const far='calc(100% - '+inset+')';
              outline.style.clipPath='polygon('+inset+' 0,'+far+' 0,100% '+inset+',100% '+far+','+
                far+' 100%,'+inset+' 100%,0 '+far+',0 '+inset+')';
            }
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
          ? local(['链接图片', 'Linked picture']) : node.dataset.modelIssues ? node.title
            : local(['图片资源不可用', 'Picture resource unavailable']);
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
        const tableTabs = new Map<HTMLElement, SlideTabLayout[]>();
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
            const content = element('div', 'slide-table-cell-content');
            td.colSpan = Math.max(1, number(cell.columnSpan));
            td.rowSpan = Math.max(1, number(cell.rowSpan));
            for (const [side, fallback] of [['Left', 7.2], ['Right', 7.2], ['Top', 3.6], ['Bottom', 3.6]] as const) {
              const points = cell['margin' + side];
              td.style.setProperty('padding-' + side.toLowerCase(), pointSize(typeof points === 'number' ? points : fallback));
            }
            const tableTextStyle = appearance.paintCell(td, rowIndex, columnIndex);
            slideCellTextFormats.set(td, tableTextStyle);
            const paragraphs = list(obj(cell.textBody).paragraphs);
            const plain = paragraphs.length
              ? paragraphs.map(paragraph => text(paragraph.text) || list(paragraph.runs).map(run => text(run.text)).join('')).join('\n')
              : text(cell.text);
            const canEditCell = editable && obj(shape.locks).noTextEdit !== true;
            const protectedCell = slideTextNeedsNativeEdit(paragraphs);
            const cellParagraphs = canEditCell ? slideEditableParagraphs(paragraphs, plain) : paragraphs;
            const renderCell = (source: Fields[]) => {
              const tabs: SlideTabLayout[] = [];
              const lines = [];
              let offset = 0;
              for (const paragraph of source) {
                const line = element('div', 'slide-table-paragraph');
                applySlideParagraphStyle(line, paragraph, pointSize);
                const defaults = { ...tableTextStyle, ...obj(paragraph.defaultRunProperties) };
                for (const run of list(paragraph.runs)) {
                  const segment = slideRun(run, editable, accessible, undefined, pointSize);
                  if (run.fieldType) segment.dataset.slideField = text(run.fieldType);
                  if (canEditCell) {
                    offset = markEditableSlideRun(segment, text(run.text), offset);
                    if (slideRunIsProtected(run) && (protectedCell || !run.break)) {
                      segment.dataset.slideTextProtected = '';
                      segment.contentEditable = 'false';
                    }
                  }
                  applySlideRunStyle(segment, run, defaults, pointSize, slideTypography, pictureUrl);
                  line.append(segment);
                }
                if (!line.textContent) (line.firstElementChild ?? line).append(line.firstElementChild ? element('br') : text(paragraph.text) || element('br'));
                line.style.whiteSpace = 'pre-wrap';
                const arrangeTabs = prepareSlideTabs(line, paragraph, pointSize);
                if (arrangeTabs) tabs.push(arrangeTabs);
                lines.push(line);
                offset++;
              }
              content.replaceChildren(...(source.length ? lines : [plain]));
              tableTabs.set(td, tabs);
              if (td.isConnected) for (const arrangeTabs of tabs) arrangeTabs();
            };
            renderCell(cellParagraphs);
            const direction = text(cell.textDirection);
            if (direction && direction !== 'horizontal') {
              content.style.writingMode = direction === 'vertical270' || direction === 'mongolianVertical' ? 'vertical-lr' : 'vertical-rl';
              if (direction === 'vertical270') content.style.transform = 'rotate(180deg)';
              if (direction.startsWith('wordArt') || direction === 'eastAsianVertical') content.style.textOrientation = 'upright';
            }
            const valign = text(cell.verticalAlignment);
            if (valign) td.style.verticalAlign = valign;
            if (valign === 'top' || valign === 'bottom') content.style.alignContent = valign === 'top' ? 'start' : 'end';
            const cellId = text(cell.id) || `${shape.id}:cell:${rowIndex}:${columnIndex}`;
            td.dataset.slideCell = cellId;
            td.dataset.slideCellRow = String(rowIndex);
            td.dataset.slideCellColumn = String(columnIndex);
            td.append(content);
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
                const editor = editSlideInline({
                  root: td, owner: td, label: app.tr('text'), paragraphs: cellParagraphs, inheritedFormat: tableTextStyle, render: renderCell,
                  initial: initial ?? (ownsRange() ? slideTextRange : undefined), signal: request?.signal, protectedRuns: protectedCell,
                  ...slideTextDraftOptions(address, cellParagraphs, async (paragraphs, slideTextSource) => {
                    if (!protectedCell && !sameSlideTextFormatting(list(obj(cell.textBody).paragraphs), paragraphs)) {
                      await applyCommand({ slideTextSource, command: {
                        kind: 'presentation.setTableCellText', ...address, paragraphs: slideAuthoredParagraphs(paragraphs),
                      } });
                      return;
                    }
                    const replacements = slideCharacterEdits(cellParagraphs, paragraphs);
                    if (replacements.length) await applyCommand({ slideTextSource, command: {
                      kind: 'presentation.setTableCellCharacters', ...address, replacements,
                    } });
                  }),
                  select: (range, showToolbar) => selectSlideTextRange(surface, { ...address, ...range },
                    () => td.matches('[data-slide-inline-editor]') ? td : null, showToolbar),
                  retainFocus: target => retainSlideInlineFocus(target, td),
                  pasteChoices: (mode, change) => showSlidePasteChoices(td, mode, change),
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
                  if (!event.repeat) app.act(clearSlideTableCells);
                } else if (event.key === 'Enter' || event.key === 'F2') editCell();
                else return;
                event.preventDefault();
                event.stopPropagation();
              });
            }
            tr.append(td);
          }
          table.append(tr);
        }
        const frame = element('div', 'slide-table-frame');
        frame.append(table);
        appearance.paintFrame(frame);
        const reflection = list(shape.tableEffects).find(effect => effect.type === 'reflection');
        if (reflection) {
          const opacity = Math.max(0, Math.min(100, number(reflection.startOpacity))) / 100;
          const extent = Math.max(0, Math.min(100, number(reflection.endPosition)));
          frame.style.setProperty('-webkit-box-reflect', 'below ' + pointSize(number(reflection.distance)) +
            ' linear-gradient(to top,rgba(0,0,0,' + opacity + ') 0%,transparent ' + extent + '%)');
        }
        node.classList.add('office-slide-table-shape');
        node.append(frame, appearance.borders);
        if (editable && item.id === currentSlide().id && shapeIds.length === 1 && shapeIds[0] === shape.id && slideCellEnd)
          paintSlideTableRange(table, slideTableRange(shape, slideCell, slideCellEnd));
        if (editable && editingSignal && documentSurface && !slideMasterSelection) mountSlideTableRange(table, shape, editingSignal,
          event => item.id === currentSlide().id && !drawingTool && !slideBrush && !currentSlideInlineEditor()
            && slideGroupTarget(node, event.altKey) === node, (anchor, end) => {
            if (item.id !== currentSlide().id) return;
            setSlideSelection([text(shape.id)], surface, anchor, end);
            activeSlideCell()?.focus({ preventScroll: true });
          });
        if (editable && editingSignal && documentSurface && !slideMasterSelection) {
          const mount = (tool: SlideTableTool) => mountSlideTableTool(app, node, surface, item, shape, tool, editingSignal, () => {
            stopSlideTableTool();
            syncRibbon();
          }, mutation => applyCommand({ command: mutation }));
          slideTableToolMounts.set(node, mount);
          const activeTool = slideTableTool;
          if (activeTool && activeTool.slideId === item.id && activeTool.shapeId === shape.id)
            stopTableToolOverlay = mount(activeTool.tool);
        }
        if (editable && editingSignal && documentSurface && !slideMasterSelection) mountSlideTableResize(app, node, table, surface, item, shape, editingSignal,
          () => item.id !== currentSlide().id || Boolean(drawingTool || slideBrush || currentSlideInlineEditor()), () => {
            if (item.id === currentSlide().id && !shapeIds.includes(text(shape.id))) setSlideSelection([text(shape.id)], surface);
          }, ({ widths: columnWidths, heights: rowHeights }) => {
            const totalWidth = columnWidths.reduce((sum, value) => sum + value, 0);
            const totalHeight = rowHeights.reduce((sum, value) => sum + value, 0);
            for (const [index, col] of [...structure.children].entries())
              (col as HTMLElement).style.width = columnWidths[index]! / totalWidth * 100 + '%';
            for (const [index, row] of [...table.rows].entries()) row.style.height = rowHeights[index]! / totalHeight * 100 + '%';
            appearance.setTracks(columnWidths, rowHeights);
          }, mutation => applyCommand({ command: mutation }));
        if ([...tableTabs.values()].some(tabs => tabs.length)) observeSlideTextLayout(table, () => {
          for (const tabs of tableTabs.values()) for (const arrangeTabs of tabs) arrangeTabs();
        }, request?.signal);
      }
      if (shape.type === 'chart') {
        const theme = obj(obj(item.theme).colors);
        node.classList.add('office-slide-chart-shape');
        if (editable && editingSignal && documentSurface && !slideMasterSelection) {
          const active = () => currentSlide().id === item.id && shapeIds.length === 1 && shapeIds[0] === shape.id;
          slideChartControls.set(node, mountSlideChartControls(app, node, surface, shape, theme, editingSignal, {
            active,
            allowed: event => currentSlide().id === item.id && !drawingTool && !slideBrush && !slideTableTool
              && slideGroupTarget(node, event.altKey) === node,
            current: () => active() ? slideChartElement : undefined,
            select: element => setSlideSelection([text(shape.id)], surface, undefined, undefined, element),
            commit: (element, position) => applyCommand({ command: { kind: 'presentation.setChartElementPosition',
              slideId: item.id, shapeId: shape.id, element, position } }),
          }));
        } else node.append(renderOfficeChart(shape, theme));
      }
      if (shape.type === 'diagram') {
        const diagram = obj(shape.diagram);
        const cached = list(diagram.drawing);
        const labels = Array.isArray(diagram.labels) ? diagram.labels.filter((label): label is string => typeof label === 'string') : [];
        const frame = element('div', 'office-slide-diagram');
        frame.style.cssText = 'position:absolute;inset:0;container-type:inline-size;overflow:hidden;';
        frame.dataset.slideDiagram = String(shape.id);
        const interactive = editable && documentSurface && source === 'slide' && !slideMasterSelection;
        if (accessible) {
          frame.setAttribute('role', interactive ? 'group' : 'img');
          frame.setAttribute('aria-label', [text(shape.description ?? shape.name), ...labels].filter(Boolean).join(' · '));
        }
        const view = obj(diagram.viewport);
        if (cached.length && number(view.width) && number(view.height)) {
          frame.dataset.diagramLayout = text(obj(diagram.layout).name);
          const byDrawing = new Map<string, Fields>();
          if (interactive) for (const item of slideDiagramNodes(shape)) for (const id of Array.isArray(item.drawingIds) ? item.drawingIds : []) {
            byDrawing.set(text(id), item);
          }
          const controls: HTMLButtonElement[] = [];
          const positionControls = local(['节点位置由图示版式决定', 'The SmartArt layout determines node position']);
          for (const child of cached) {
            const rendered = addShape(child, frame, number(view.width), number(view.height), number(view.x), number(view.y), false, 'inherited', false);
            const semantic = rendered && byDrawing.get(text(child.diagramModelId));
            if (!rendered || !semantic) continue;
            const nodeId = text(semantic.id);
            const control = element('button', 'office-slide-diagram-node-hit');
            control.type = 'button';
            control.dataset.slideDiagramNode = nodeId;
            control.setAttribute('aria-label', text(semantic.text) || local(['图示节点', 'SmartArt node']));
            control.setAttribute('aria-description', positionControls);
            control.title = positionControls;
            control.setAttribute('aria-pressed', String(slideDiagramSelection?.slideId === item.id && slideDiagramSelection?.shapeId === shape.id
              && slideDiagramSelection?.nodeId === nodeId));
            const { left, top, width, height, transform } = rendered.style;
            Object.assign(control.style, { left, top, width, height, transform });
            control.addEventListener('pointerdown', event => event.stopPropagation());
            control.addEventListener('click', event => {
              event.stopPropagation();
              if (currentSlide().id !== item.id) openPage?.(list(base.slides).findIndex(page => page.id === item.id) + 1);
              if (currentSlide().id !== item.id) return;
              const target = slideGroupTarget(node, event.altKey);
              if (shapeIds.length !== 1 || shapeIds[0] !== shape.id) selectSlideShape(target, undefined);
              if (target !== node) focusSlideShape(surface, target);
              selectSlideDiagramNode(item, shape, nodeId);
            });
            control.addEventListener('contextmenu', event => {
              if (currentSlide().id !== item.id || slideGroupTarget(node,event.altKey) !== node) return;
              event.preventDefault();
              event.stopPropagation();
              if (shapeIds.length !== 1 || shapeIds[0] !== shape.id) selectSlideShape(node,undefined);
              selectSlideDiagramNode(item,shape,nodeId);
              if (slideInspector !== 'diagram' || !show('properties')) toggleSlideInspector('diagram');
              slideDiagramPane?.menu(event);
            });
            control.addEventListener('keydown', event => {
              event.stopPropagation();
              if (event.key === 'Escape') {
                event.preventDefault();
                node.focus({ preventScroll: true });
              }
            });
            controls.push(control);
          }
          frame.append(...controls);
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
      const selectable = editable && typeof shape.id === 'string';
      const shapeText = paragraphs.length ? paragraphs.map(paragraph =>
        text(paragraph.text) || list(paragraph.runs).map(run => text(run.text)).join('')).join('\n') : text(shape.text);
      const placeholderType = text(obj(shape.placeholder).type);
      const textPlaceholder = shape.type === 'shape' && ['title', 'ctrTitle', 'vertTitle', 'subTitle', 'body', 'vertBody', 'obj'].includes(placeholderType);
      const canEditText = selectable && !obj(shape.locks).noTextEdit
        && Boolean(shape.textBox || paragraphs.length || shapeText || textPlaceholder);
      const protectedText = canEditText && slideTextNeedsNativeEdit(paragraphs);
      const inlineParagraphs = canEditText ? slideEditableParagraphs(paragraphs, shapeText) : paragraphs;
      const textBox = element('div', 'slide-text-box');
      if (accessible && ['title', 'ctrTitle', 'vertTitle'].includes(text(obj(shape.placeholder).type)) && text(shape.text).trim()) {
        textBox.setAttribute('role', 'heading');
        textBox.setAttribute('aria-level', '2');
      }
      const layout = obj(body.properties);
      const textFlow = configureSlideTextBox(textBox,layout,pointSize);
      const textBounds = obj(geometry.textBounds), geometryView = obj(geometry.view);
      if (vector && preset !== 'rect' && shape.textBox !== true && number(geometryView.width) && number(geometryView.height)
        && number(textBounds.right) > number(textBounds.left) && number(textBounds.bottom) > number(textBounds.top)) {
        textBox.style.position = 'absolute';
        textBox.style.left = number(textBounds.left) / number(geometryView.width) * 100 + '%';
        textBox.style.top = number(textBounds.top) / number(geometryView.height) * 100 + '%';
        textBox.style.width = (number(textBounds.right) - number(textBounds.left)) / number(geometryView.width) * 100 + '%';
        textBox.style.height = (number(textBounds.bottom) - number(textBounds.top)) / number(geometryView.height) * 100 + '%';
      }
      for (const [side, fallback] of [['Top', 3.6], ['Right', 7.2], ['Bottom', 3.6], ['Left', 7.2]] as const) {
        const inset = layout[side.toLowerCase() + 'Inset'];
        textBox.style['padding' + side as 'paddingTop' | 'paddingRight' | 'paddingBottom' | 'paddingLeft'] =
          pointSize(typeof inset === 'number' ? inset : fallback);
      }
      const paragraphTabs = new Map<Element, SlideTabLayout>();
      const measuredFrame=source==='slide' && typeof shape.id==='string' ? obj(item.textFrames)[shape.id] : undefined;
      const textCommand=(edited:Fields[],slideId:string,shapeId:string):Fields|undefined=>{
        const formatted=!protectedText && !sameSlideTextFormatting(paragraphs,edited);
        const replacements=formatted?[]:slideCharacterEdits(inlineParagraphs,edited);
        if(!formatted && !replacements.length)return;
        return formatted
          ? {kind:'presentation.setShapeText',slideId,shapeId,paragraphs:slideAuthoredParagraphs(edited)}
          : {kind:'presentation.setShapeTextCharacters',slideId,shapeId,replacements};
      };
      let renderedText: Fields[] | undefined;
      let draftFrame:ReturnType<typeof fitSlideTextBox>|undefined;
      let measureDraft:AbortController|undefined;
      const renderShapeText = (source: Fields[]) => {
        if (measuredFrame && draftFrame && canEditText && request && !protectedText) {
          measureDraft?.abort();
          const command=textCommand(source,text(item.id),text(shape.id));
          if (!command) draftFrame(shapeText,undefined,true);
          else {
            const value=source.map(p=>list(p.runs).map(r=>text(r.text)).join('')).join('\n');
            const revision=document?.revision;
            measureDraft=new AbortController();
            const signal=AbortSignal.any([request.signal,measureDraft.signal]);
            const probe=get({view:'presentation-frame-text',revision,command},signal).then(plan=>{
              if (!signal.aborted && document?.revision===revision && plan.document.revision===revision)
                return plan.content.frame;
            });
            draftFrame(value,probe);
          }
        }
        const previous = renderedText;
        if (canEditText && !protectedText && number(layout.columns) <= 1) renderedText = source;
        if (previous && !paragraphTabs.size && updateSlideRunText(textBox, previous, source)) {
          textBox.dispatchEvent(new Event('slide-text-layout'));
          return;
        }
        paragraphTabs.clear();
        const lines = [];
        let textOffset = 0;
        const showPlaceholderMarkers = !textPlaceholder || textBox.hasAttribute('data-slide-inline-editor')
          || source.some(paragraph => {
            const runs = list(paragraph.runs);
            return runs.length ? runs.some(run => text(run.text).trim() || run.math || run.fieldType) : text(paragraph.text).trim();
          });
        const numbering: { type: string; value: number }[] = [];
        for (const [index, paragraph] of source.entries()) {
          const line = element('div', 'slide-text-paragraph');
          if (documentSurface) line.dataset.slideParagraph = String(index);
          applySlideParagraphStyle(line, paragraph, textFlow.fontSize, true);
          if (!line.dir && layout.rightToLeftColumns === true) line.dir = 'ltr';
          const bullet = obj(paragraph.bullet);
          const pictureBullet = showPlaceholderMarkers && bullet.kind === 'picture' && text(bullet.resourceId);
          const mark = showPlaceholderMarkers && (bullet.kind === 'number' || bullet.kind === 'character' || pictureBullet);
          const margin = typeof paragraph.marginLeft === 'number' ? paragraph.marginLeft : mark ? 20 + 18 * number(paragraph.level) : 0;
          const indent = typeof paragraph.indent === 'number' ? paragraph.indent : mark ? -Math.min(margin, 20) : 0;
          line.style.marginInlineStart = pointSize(margin);
          line.style.marginInlineEnd = pointSize(number(paragraph.marginRight));
          if (!mark && indent) line.style.textIndent = pointSize(indent);
          const runs = list(paragraph.runs);
          const defaults = obj(paragraph.defaultRunProperties);
          const level = Math.min(8, Math.max(0, number(paragraph.level)));
          numbering.length = Math.min(numbering.length, level + 1);
          let marker = '';
          if (mark && bullet.kind === 'number') {
            const type = text(bullet.type);
            const previous = numbering[level];
            const value = typeof bullet.explicitStart === 'number' ? bullet.explicitStart
              : previous?.type === type ? previous.value + 1 : number(bullet.startAt) || 1;
            numbering[level] = { type, value };
            marker = slideNumberLabel(type, value);
          } else {
            numbering.length = Math.min(numbering.length, level);
            if (mark && bullet.kind === 'character') marker = text(bullet.character);
          }
          if (marker || pictureBullet) {
            const glyph = element('span', 'slide-paragraph-marker', marker);
            if (pictureBullet) {
              const image = element('img');
              image.alt = '';
              image.draggable = false;
              image.style.width = image.style.height = '.8em';
              image.style.objectFit = 'contain';
              glyph.append(image);
              void pictureUrl(pictureBullet).then(url=>{image.src=url}).catch(()=>image.remove());
            }
            if (paragraph.bulletFont) glyph.style.fontFamily = JSON.stringify(text(paragraph.bulletFont));
            glyph.setAttribute('aria-hidden', 'true');
            if (canEditText) glyph.contentEditable = 'false';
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
            if (canEditText) {
              markEditableSlideRun(segment, text(run.text), textOffset);
              if (slideRunIsProtected(run) && (protectedText || !run.break)) {
                segment.dataset.slideTextProtected = '';
                segment.contentEditable = 'false';
              }
            } else if (editable && !run.math) {
              segment.dataset.slideTextOffset = String(textOffset);
              segment.dataset.slideTextLength = String(text(run.text).length);
            }
            textOffset += text(run.text).length;
            if (run.fieldType) segment.dataset.slideField = text(run.fieldType);
            if (run.fieldType === 'slidenum') {
              if (typeof item.paperNumber === 'number') segment.textContent = String(item.paperNumber);
              else {
                const index = slides.findIndex(slide => slide.id === (item.notesForSlideId ?? item.id));
                if (index >= 0) segment.textContent = String(index + (number(obj(base.properties).firstSlideNumber) || 1));
              }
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
          if (canEditText && runs.every(run => !run.text && !run.math)) {
            line.querySelector('[data-slide-text-offset]')?.append(element('br'));
          }
          const arrangeTabs = prepareSlideTabs(line, paragraph, pointSize);
          if (arrangeTabs) paragraphTabs.set(line, arrangeTabs);
          lines.push(line);
          textOffset++;
        }
        if (!source.length && shapeText) lines.push(element('div', '', shapeText));
        textBox.replaceChildren(...lines);
        textBox.dispatchEvent(new Event('slide-text-layout'));
      };
      renderShapeText(inlineParagraphs);
      if (canEditText && !protectedText) slideTextPreviews.set(node, { paragraphs: inlineParagraphs, render: renderShapeText });
      if (canEditText && !shapeText && !protectedText) {
        textBox.dataset.slideEmptyText = textPlaceholder
          ? local(['单击填写占位文字', 'Click to fill the placeholder']) : local(['单击输入文字', 'Click to add text']);
        if (textPlaceholder) node.setAttribute('aria-label', text(shape.name) || local(['文字占位符', 'Text placeholder']));
      }
      if (textBox.childNodes.length || canEditText) node.append(textBox);
      if (documentSurface && selectable && source === 'slide' && parent === surface && !slideMasterSelection) {
        const kinds = pptxPlaceholderContent(shape);
        if (kinds.length) {
          const actions = element('div', 'office-slide-content-actions');
          actions.setAttribute('role', 'group');
          actions.setAttribute('aria-label', local(['在内容占位符中插入', 'Insert into content placeholder']));
          node.dataset.slideContentPlaceholder = placeholderType;
          if (obj(shape.placeholder).orientation === 'vert') actions.dataset.vertical = 'true';
          node.setAttribute('aria-label', text(shape.name) || local(['内容占位符', 'Content placeholder']));
          for (const kind of kinds) {
            const { caption, icon: glyph } = slideContentInsertions[kind];
            const insert = button(local(['在占位符中插入' + caption[0], 'Insert ' + caption[1].toLowerCase() + ' into placeholder']), event => {
              const anchor = event.currentTarget as HTMLButtonElement;
              selectSlideShape(node, undefined);
              anchor.focus({ preventScroll: true });
              openSlideContentPicker(view, anchor, kind, command => tools.dispatch({ ...command, slideId: item.id, placeholderId: shape.id }),obj(obj(item.theme).colors));
            }, glyph);
            insert.dataset.slidePlaceholderInsert = kind;
            actions.append(insert);
          }
          node.append(actions);
        }
      }
      const wordArt = slideWordArt(body, layout, paragraphs, rect, format => {
        const sample = element('span');
        const family = text(format.resolvedFontFamily ?? format.fontFamily ?? format.typeface) || 'Arial';
        paintSlideTypeface(sample, family, slideTypography);
        return sample.style.fontFamily;
      }, color(obj(obj(item.theme).colors).dk1) || '#111111', resourceUrl, () => {
        textBox.style.opacity = '0';
        textBox.style.pointerEvents = 'none';
        textBox.setAttribute('aria-hidden', 'true');
      }, selectable && !placement ? editingSignal : undefined);
      if (wordArt) {
        if (!accessible) wordArt.setAttribute('aria-hidden', 'true');
        node.append(wordArt);
      }
      mountSlideTextScene(node, wordArt ?? textBox, layout, number(rect.height) / 12700, pointSize);
      if (!editable && !staticPreview) {
        const action = obj(shape.clickAction);
        const href = action.kind === 'external' ? officeLinkTarget(text(action.target)) : undefined;
        const unavailable = unavailableSlideLink(action);
        if (href || action.kind === 'slide' || unavailable || presenting && action.kind === 'relative') {
          node.classList.add('office-slide-link');
          if (accessible) {
            node.tabIndex = 0;
            node.setAttribute('role', 'link');
            node.setAttribute('aria-label', group || text(action.tooltip || shape.description || shape.title || shape.text || shape.name || action.target));
          }
          if (typeof action.tooltip === 'string' && action.tooltip) node.title = action.tooltip;
          if (unavailable) markUnavailableSlideLink(node);
          const activate = (event: Event) => {
            if (event.target instanceof Element && event.target.closest('a, button, audio, video')) return;
            event.preventDefault();
            event.stopPropagation();
            if (unavailable) return;
            if (href) {
              actionInShow?.(action,node,false);
              window.open(href, '_blank', 'noopener,noreferrer');
            } else if (actionInShow) actionInShow(action, node, false);
            else {
              const destination = list(base.slides).findIndex(page => page.partPath === action.target);
              if (destination >= 0) (companionNavigate ?? openPage)?.(destination + 1);
            }
          };
          node.addEventListener('click', activate);
          if (accessible) node.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') activate(event) });
        }
        const hover = obj(shape.hoverAction);
        if (unavailableSlideLink(hover)) {
          const hint = local(['悬停动作的目标幻灯片不可用', 'Hover destination slide unavailable']);
          node.dataset.hoverUnavailable = 'true';
          node.title = node.title ? node.title + ' · ' + hint : hint;
          if (!unavailable) node.setAttribute('aria-description',hint);
        }
        if (actionInShow && (hover.kind === 'relative' || hover.kind === 'slide')) {
          node.addEventListener('pointermove', event => { event.stopPropagation(); actionInShow(hover, node, true) });
        }
      }
      if (presenting && typeof shape.id === 'string') node.dataset.presentationShape = shape.id;
      if (thumbnail === 'print' && typeof shape.id === 'string') node.dataset.videoShape = shape.id;
      if (selectable && !placement) {
        node.tabIndex = 0;
        if (editingSignal && shape.type==='image' && !slideMasterSelection && !obj(shape.locks).noCrop) {
          node.addEventListener('dblclick',event=>{
            if (event.target instanceof Element && event.target.closest('button,a,input,textarea,[data-slide-cropping]')) return;
            if (slideGroupTarget(node,event.altKey)!==node || event.shiftKey || event.metaKey || event.ctrlKey) return;
            event.preventDefault();
            event.stopPropagation();
            closeSlideTools?.();
            selectSlideShape(node,undefined);
            startSelectedSlideCrop();
          });
        }
        if (editingSignal && shape.type === 'embedded-object' && !slideMasterSelection) {
          node.setAttribute('aria-haspopup', 'dialog');
          node.addEventListener('dblclick', event => {
            if (slideGroupTarget(node, event.altKey) !== node) return;
            event.preventDefault();
            event.stopPropagation();
            openSlideEmbeddedObject(node, surface, item, shape, editingSignal);
          });
          node.addEventListener('keydown', event => {
            if (event.target !== node || event.key !== 'Enter' || event.isComposing || event.repeat) return;
            event.preventDefault();
            event.stopImmediatePropagation();
            openSlideEmbeddedObject(node, surface, item, shape, editingSignal);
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
            mountSlidePathPoints(app, node, vector, shape, signal, {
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
        const activateMedia = slideMediaSelection.get(node);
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
          const target = slideGroupTarget(node, event.altKey);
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
        if (animationMarkers) mountSlideAnimationMarkers(app, node, animationMarkers, animationId =>
          selectSlideAnimation(animationId, text(shape.id)));
        if (editingSignal && !slideMasterSelection) mountSlideMove(node, surface, item, shape, { width, height }, obj(base.viewProperties), editingSignal,
          () => item.id === currentSlide().id ? shapeIds : [],
          ids => { if (item.id === currentSlide().id) setSlideSelection(ids, surface) },
          () => Boolean(slideBrush || drawingTool || slideSorter?.dialog.open || slideshow?.dialog.open
            || node.querySelector('textarea, [data-slide-inline-editor]')
            || node.matches('[data-slide-cropping], [data-slide-point-edit]')),
          () => slidePageChoice, () => { if (!ruler.hidden) updateSlideRulers?.() },
          mutation => command({ command: mutation }));
        if (editingSignal && !slideMasterSelection && !shape.groupCompensation && !lineShape) {
          mountSlideRotate(app, node, surface, shape, editingSignal, axisRatio, paintRotation, degrees => applyCommand({
            command: { kind: 'presentation.setShapeTransform', slideId: item.id, shapeId: shape.id, bounds: rect, rotation: degrees },
          }));
        }
        if (editingSignal && vector && lineShape) void mountSlideConnectorHandles(app, node, surface, vector, shape, item,
          { width, height }, editingSignal, edit => command({ command: { ...edit, slideId: item.id, shapeId: shape.id } }));
        if (editingSignal && vector) void mountSlideAdjustmentHandles(app, node, vector, shape, editingSignal, (handle,values) =>
          command({ command: { kind: 'presentation.setShapeAdjustment', slideId: item.id, shapeId: shape.id, handle, values } }));
        if (editingSignal && !shape.groupCompensation && !lineShape) syncResizeHandles = mountSlideResizeHandles(app, node, surface, shape, editingSignal,
          resize => tools.dispatch(shape.type === 'table' ? slideTableResizeCommand(item, shape, resize.bounds) : {
            kind: 'presentation.setShapeTransform', slideId: item.id, shapeId: shape.id, ...resize,
          }), shape.type === 'table' ? { minimum: () => slideTableResizeMinimum(node, shape),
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
                kind: 'presentation.addTextShape', slideId, bounds: placement.bounds, paragraphs: slideAuthoredParagraphs(edited),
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
          if(reviewingFit(slideId,shapeId) && document && request) {
            const revision=document.revision,signal=request.signal;
            const plan=await get({view:'presentation-text-fit',command,revision},signal);
            const choice=await confirmSlideTextFit(app,plan.content,signal);
            if(choice==='cancel')throw new Error(local(['保留了本次文字草稿。','The text draft was retained.']));
            if(plan.document.revision!==revision || document?.revision!==revision)throw new Error(local(['文本框已变化，请重新核对。','Review the updated text frame.']));
            if(choice==='adjust')command=obj(plan.content.combined);
            reviewSlideFit=undefined;
          }
          await applyCommand({slideTextSource,command});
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
            if (!committed && !cancelled && placement.recovery) forgetSlideTextDraft(placement.recovery);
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
          const editor = editSlideInline({
            root: textBox, owner: node, label: app.tr('text'), paragraphs: inlineParagraphs,
            initial, render: renderShapeText, ...slideTextDraftOptions({ slideId, shapeId }, inlineParagraphs, commit, placement?.bounds),
            ...(placement ? { shouldCommit: ({ paragraphs }: SlideInlineDraft) => paragraphs.some(paragraph =>
              list(paragraph.runs).some(run => text(run.text).trim())) } : {}),
            select, close, signal: placement ? editingSignal : request?.signal, protectedRuns: protectedText,
            retainFocus: target => retainSlideInlineFocus(target, textBox),
            pasteChoices: (mode, change) => showSlidePasteChoices(textBox, mode, change),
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
            if (slideParentGroup(node) && (shapeIds.length !== 1 || shapeIds[0] !== shapeId)) return;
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
      parent.append(node);
      if (textBox.parentElement === node) {
        let indicator: HTMLElement | undefined;
        const showClipping = documentSurface ? (clipped: boolean) => {
          if (clipped && !indicator) {
            const label = local(['文本被裁切', 'Text clipped']);
            indicator = element('span', 'slide-text-overflow');
            indicator.title = label;
            indicator.setAttribute('role', 'img');
            indicator.setAttribute('aria-label', label);
            indicator.append(icon('scissors'));
            node.append(indicator);
          }
          if (indicator) indicator.hidden = !clipped;
        } : undefined;
        draftFrame=fitSlideTextBox(textBox, node, layout, textFlow, showClipping, request?.signal, paragraphTabs,
          measuredFrame,shapeText);
      }
      return node;
    };
    const paperLayer = () => {
      if (!surface.parentElement?.classList.contains('office-slide-workspace')) return surface;
      const layer = element('div', 'office-slide-paper-layer');
      surface.append(layer);
      return layer;
    };
    const inherited = list(item.inheritedElements);
    if (inherited.length) {
      const layer = paperLayer();
      if (layer !== surface) layer.classList.add('office-slide-inherited-layer');
      for (const shape of inherited) addShape(shape, layer, width, height, 0, 0, false, 'inherited');
    }
    for (const shape of list(item.elements ?? item.shapes)) addShape(shape, surface, width, height, 0, 0, !thumbnail && document?.mode === 'edit', 'slide');
    const legacy = list(obj(item.legacy).preview);
    if (legacy.length) {
      const layer = paperLayer();
      for (const shape of legacy) {
        const area = slideVmlClipRegion(shape, { host: layer, width, height, x: 0, y: 0 });
        addShape(shape, area.host, area.width, area.height, area.x, area.y, false, 'inherited');
      }
    }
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
          const node = addShape(shape, surface, width, height, 0, 0, true, 'slide');
          if (node) slideTextEditors.get(node)?.();
        };
        slideTextBoxPlacers.set(surface, placeTextBox);
        slideInkLayers.set(surface, mountSlideInk(surface, { width, height }, editingSignal, {
          tool: () => {
            if (item.id !== currentSlide().id) return;
            if (drawingTool?.kind === 'ink' || drawingTool?.kind === 'inkHighlighter') return 'pen';
            if (drawingTool?.kind === 'inkEraser') return 'eraser';
          },
          brush: () => drawingTool?.kind === 'inkHighlighter' ? slideInkHighlighter : slideInkPen,
          commit: stroke => command({ command: slideInkCommand(text(item.id), { width, height }, stroke) }),
          erase: event => {
            const shapeId = slideInkHit(surface, event);
            if (shapeId) command({ command: { kind: 'presentation.eraseInk', slideId: item.id, shapeId } });
          },
        }));
        slideFreeform.set(surface, mountSlideFreeform(surface, { width, height }, editingSignal, () => {
          const kind = drawingTool?.kind;
          return item.id === currentSlide().id && (kind === 'freeform' || kind === 'curve') ? kind : undefined;
        }, (tool, drawing) => {
          configureSlideTool();
          command({ command: { kind: 'presentation.addShape', slideId: item.id, ...drawing,
            name: tool === 'curve' ? local(['曲线', 'Curve']) : local(['自由路径', 'Freeform']) } });
        }));
        mountSlideDrawingTool(surface, { width, height }, editingSignal, () => item.id === currentSlide().id ? drawingTool : undefined,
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
        mountSlideCanvasTouch(surface, editingSignal, active);
        slideHoverReset.set(surface, mountSlideCanvasHover(surface, editingSignal, active));
        slideSelectionFrames.set(surface, mountSlideSelectionFrame(app, surface, item, { width, height }, editingSignal, {
          active: () => active() && document?.mode === 'edit' && !slideMasterSelection
            && surface === currentSlideSurface() && surface.dataset.documentRevision === String(document.revision)
            && !slideSorter?.dialog.open && !slideshow?.dialog.open,
          begin: () => { closeSlideTools?.(); slideHoverReset.get(surface)?.() },
          commit: mutation => applyCommand({ command: mutation }),
        }));
        if (item.id === currentSlide().id && shapeIds.length > 1) paintSlideSelection(surface, shapeIds);
        mountSlideCanvasSelection(surface, item, editingSignal, active,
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
      if (editingSignal) mountSlideGrid(surface, view, { width, height }, editingSignal);
      mountSlideGuides(app, surface, view, { width, height }, editingSignal,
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
    const result = await get({ view: 'security' }, active);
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
          get({view:'signed-revision',reference,signedRevision,page},revisionSignal).then(result=>result.content));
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
    function addLayer(id: string, parent: HTMLElement): void {
      const group = groups.get(id);
      if (!group) return;
      groups.delete(id);
      const name = text(group.name) || id;
      const control = input(name, '', 'checkbox');
      control.checked = visible(id);
      control.disabled = locked.has(id) || !control.checked && radio.some(members =>
        members.includes(id) && members.some(other => other !== id && locked.has(other) && visible(other)));
      control.addEventListener('change', () => app.act(async () => {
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
      }));
      const row = element('label', 'pdf-layer');
      row.append(control, element('span', '', name));
      if (locked.has(id)) row.append(icon('lock'));
      parent.append(row);
    }
    function addOrder(items: Fields[], parent: HTMLElement): void {
      for (const item of items) {
        if (item.kind === 'group') addLayer(text(item.groupId), parent);
        else if (item.kind === 'section') {
          const section = element('div', 'pdf-layer-section');
          if (item.label) section.append(element('div', 'pdf-layer-caption', text(item.label)));
          addOrder(list(item.children), section);
          if (section.querySelector('input')) parent.append(section);
        }
      }
    }
    addOrder(list(config.order), pdfLayers);
    for (const id of groups.keys()) addLayer(id, pdfLayers);
  }

  function content(): void {
    clearSlideFind?.();
    mountedSlidePages = undefined;
    if (slideViewport && slideViewport.mode === document?.mode) slideViewport.remember();
    slideViewport = undefined;
    slideNavigationView = undefined;
    const restoreSheetFocus = document?.format === 'xlsx' && document.mode === 'edit'
      && window.document.activeElement?.matches('.worksheet-scroll') && documentRoot.contains(window.document.activeElement);
    if (document?.format !== 'xlsx' || document.mode !== 'edit') sheetPainter = undefined;
    const wordViewport = document?.format === 'docx' ? wordViewportToRestore ?? wordViewportAnchor() : undefined;
    wordViewportToRestore = undefined;
    clearWordSearch();
    request?.abort();
    refreshWordRulers = undefined;
    updateSlideRulers = undefined;
    const controller = new AbortController();
    request = controller;
    const editable = document?.mode === 'edit';
    closeSlideViewOptions?.();
    slideReadPageView.replaceChildren();
    // Keep the footer sized while the slide viewport restores its scroll position.
    if (document?.format !== 'pptx' || !editable || slideMasterSelection) {
      slideEditPageView.replaceChildren();
      slideStatusTools.replaceChildren();
    }
    wordCopySelection.clear();
    closeWordFormatBar?.();
    closeWordPictureCrop(false);
    grouping.clear();
    documentRoot.replaceChildren();
    pageTools.replaceChildren();
    navContent.replaceChildren();
    pdfAttachments.replaceChildren();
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
          mountSlideMasterView(app, base, navContent, documentRoot, slideMasterSelection, tools, controller.signal,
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
        const mounted = { revision, astRevision, pending:0, pages };
        mountedSlidePages = mounted;
        const paintPage = async (item:Fields, thumbnail:boolean, paper:HTMLElement, signal:AbortSignal) => {
          mounted.pending++;
          try { await renderSlidePage(base, item, thumbnail, paper, signal, mounted.revision, astRevision) }
          finally { mounted.pending-- }
        };
        if (editable) updateSlideRulers = mountSlideRulers(app, ruler, center, documentRoot, () => pages[slide], size,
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
              foundSlideText = undefined;
              slideMasterFocusReturn = undefined;
            }
            const previous = changed ? pages[slide] : undefined;
            slide = index - 1;
            if (requestedSlideDraft && requestedSlideDraft.address.slideId !== slides[slide]?.id) requestedSlideDraft = undefined;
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
        const roster = slideRosterSignature(list(base.slides).map(page => text(page.id)), list(base.sections));
        slideNavigationView = mountSlideNavigation(app, navigation, navContent, base, {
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
              saveBackground: exportSlideBackground,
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
        const viewerRevision = document.revision;
        const viewerAstRevision = obj(snapshot.astRevision);
        renderPdfLayers(editable);
        mountPdfAttachments(pdfAttachments,list(snapshot.attachments),obj(obj(snapshot.catalogResources).collection),
          (filename,resource)=>app.act(async () => {
            const asset = await app.api<{ mime: string; base64: string }>('document.resource', { ...scope, resource }, controller.signal);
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
              const asset=await app.api<{ mime:string; base64:string }>('document.resource', {...scope,resource},controller.signal);
              return asset.mime==='image/png' ? 'data:image/png;base64,'+asset.base64 : '';
            },
          });
        pdfReader = mountPdfReader(app, documentRoot, pageTools, {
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
          },
          readingQuality: quality=>{
            pdfReadingQuality.hidden=!quality;
            if (!quality) return;
            pdfReadingQuality.dataset.state=quality.state;
            const caption=local(quality.caption);
            if (pdfReadingQuality.textContent!==caption) pdfReadingQuality.textContent=caption;
          },
          editing: editable && snapshot.pdfLegacyPageReorderOnly !== true,
          navigation: navContent,
          ...(editable ? { selectThumbnail: selectPdfThumbnail } : {}),
          ...(editable && snapshot.pdfLegacyPageReorderOnly !== true ? {
            ready: (page,projection) => {
              if (page === pdf) { refreshPdfSelection(page,projection); scheduleRibbon() }
            },
            picked: value => { pdfReselect = undefined; pdfTarget = value; syncRibbon() },
            resetFieldAction: (fieldName, widgetId) => command({ edit: { operation: 'executeFormAction', fieldName, widgetId } }),
            annotationSelection: () => pdfTarget.annotation ?? (pdfTarget.field ? obj(pdfTarget.field.widget) : undefined),
            objectSelection: () => pdfTarget,
            editText: (pageNumber,run,replacement) => {
              if (document?.revision !== viewerRevision) return Promise.reject(new Error(local(
                ['PDF 已修改，请重新选择文字','The PDF changed. Select the text again.'])));
              return applyCommand({edit:{operation:'replaceText',pageNumber,target:run.editTarget,text:replacement}});
            },
            transformTextBlock: async (pageNumber,block,change) => {
              try { await applyCommand({edit:{operation:'setTextBlockGeometry',pageNumber,target:block.target,...change}}); }
              catch (error) { app.act(() => { throw error }); throw error; }
            },
            editTextBlock: (pageNumber,block,replacement) => applyCommand({
              edit:{operation:'setTextBlockGeometry',pageNumber,target:block.target,text:replacement},
            }),
            transformImage: (pageNumber,image,placement) => {
              command({edit:{operation:'setImagePlacement',pageNumber,imageName:image.name,target:image.editTarget,...placement}});
            },
          } : {}),
          select: page => {
            if (page !== pdfTarget.page) { pdfTarget = { page }; scheduleRibbon() }
            pdf = page;
            localStorage.setItem(savedPage, String(page));
          },
          read: async (page, signal, print, layers, printComments) => {
            const result = await get({
              page, ...(print ? { print: true, ...(printComments === false ? { printComments } : {}) } : {}),
              ...(layers ? { baseLayerConfig: false, layerVisibility: layers } : {}),
            }, signal);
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

  async function load(preserveTextDraft = false): Promise<void> {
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
      if (preserveTextDraft && value.document.format === 'pdf' && pdfReader?.hasTextEdit()) return;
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
        const fontSources = list(obj(value.content.presentation).embeddedFonts);
        if (fontSources.length && (changed || !slideTypography)) {
          documentRoot.dataset.slideFontsPending = String(value.document.revision);
        }
        const typography = changed || !slideTypography
          ? await readSlideTypography(fontSources, resource =>
            app.api<{ base64: string }>('document.resource', { ...scope, resource, revision: value.document.revision }, controller.signal))
          : undefined;
        const latest = await app.api<View>('document.status', scope, controller.signal);
        if (disposed || controller.signal.aborted || generation !== sequence) return;
        observeSlideRevision(latest);
        const inline = currentSlideInlineEditor();
        if (preserveTextDraft && latest.mode === 'edit' && (inline || notes.contains(window.document.activeElement))) {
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
      if (changed) { pictures.clear(); pictureVariants.clear(); resetSlideMedia() }
      const thumbnailFocus = value.document.format === 'pptx' ? focusedSlideThumbnail() : undefined;
      const canvasFocus = value.document.format === 'pptx' && window.document.activeElement instanceof HTMLElement
        && documentRoot.contains(window.document.activeElement) ? window.document.activeElement.dataset : undefined;
      if (value.document.format === 'pptx') {
        if (value.document.path && document?.path!==value.document.path) rememberPresentation(app,tab,value.document.path);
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
              const available = new Set(slideTargets(list(target.elements)).map(({ shape }) => text(shape.id)));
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
        if (!wordLayoutPreference) {
          const sourceView = obj(obj(obj(value.content.word).settings).view).mode;
          if (sourceView === 'web' || sourceView === 'outline') wordLayout = sourceView;
        }
      }
      document = value.document;
      snapshot = value.content;
      if (document.format === 'pptx') {
        slideshow?.syncSource();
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
      controls(); content(); revealDocumentReference();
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
        if ((slideWatchPending || sourcePending) && !disposed && !(checking && document?.format === 'pptx')) {
          slideWatchPending = false;
          app.act(watch);
        }
      }
    }
  }
  const watch = async () => {
    if (disposed || !document) return;
    if (checking) {
      // A later snapshot can arrive while the previous status or its preview
      // is in flight. Coalesce these notifications until that check settles.
      if (document.format === 'pptx') slideWatchPending = true;
      return;
    }
    const editingInput = () => {
      const active = window.document.activeElement;
      return Boolean(pdfReader?.hasTextEdit() || document?.format === 'pptx' && currentSlideInlineEditor() || active instanceof HTMLElement && host.contains(active)
        && (active.matches('.document-inline-input, .office-properties :is(input, textarea, select)')
          || documentRoot.contains(active) && (active.isContentEditable || active.matches('input,textarea,select'))));
    };
    if (editingInput() && !sourcePending && document.format !== 'pptx') return;
    if (busy) {
      if (document.format === 'pptx') slideWatchPending = true;
      return;
    }
    const checkSource = sourcePending;
    sourcePending = false;
    checking = true;
    try {
      await pendingMutation;
      if (disposed) return;
      const keepDraft = editingInput();
      const hadSlideEditor = document.format === 'pptx' && Boolean(currentSlideInlineEditor());
      const state = await app.api<View>('document.status', { ...scope, checkSource, keepDraft });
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
          else if (hadSlideEditor) slideWatchPending = true;
        }
        return;
      }
      if (busy) {
        if (document.format === 'pptx') slideWatchPending = true;
        return;
      }
      observeSlideRevision(state);
      if (state.format==='xlsx') paintSheetPeerStatus(state);
      if (state.revision !== document.revision || state.astRevision !== document.astRevision && state.astRevision !== undefined) {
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
      if ((slideWatchPending || sourcePending) && !busy && !disposed) {
        slideWatchPending = false;
        app.act(watch);
      }
    }
  };
  host.addEventListener('focusout', () => {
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
    preserveViewport: () => slideViewport?.preserve(),
    presentationFiles: () => document?.format==='pptx'?fileCommands():[],
    refreshFiles: async paths => {
      if (!observedPath || !paths.has(observedPath)) return;
      sourcePending = true;
      await watch();
    },
    get flushEdits() {
      if (document?.format === 'pdf') return flushPdfEdits;
      if (document?.format === 'pptx') return async (reason?: 'close' | 'workspace') => {
        if (reason) await flushSlideEdits(reason === 'close');
      };
    },
    dispose: () => {
      slideViewport?.remember();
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
      disposed = true;
      slideFormattingPopup?.dismiss();
      slideChartDataPopup?.dismiss();
      slideChartToolPopup?.dismiss();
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
      slideSystem.dispose();
      officeRibbon.dispose();
      slideshow?.close();
      printPreview?.close();
      for (const face of wordTypography?.faces ?? []) window.document.fonts.delete(face);
      for (const face of slideTypography?.faces ?? []) window.document.fonts.delete(face);
      pictures.clear();
      pictureVariants.clear();
      resetSlideMedia();
      for(const url of selectedVideoFiles.values())URL.revokeObjectURL(url);
      selectedVideoFiles.clear();
    },
  };
}
