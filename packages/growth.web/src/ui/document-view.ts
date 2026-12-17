import {openTabMenu} from './sheet-tab-menu.js';
import {askMerge,mergePreference} from './sheet-merge-actions.js';
import {bindSheetWindow,nativeSheetGroup,notifySheetRevision} from './sheet-window-state.js';
import {worksheetZoomEdits} from './sheet-zoom-state.js';
import {calculationDescription} from './sheet-function-catalog.js';
import { connectSheetPresence } from './sheet-presence.js';
import { openSheetFormulaSteps } from './sheet-formula-steps.js';
import type { ConversationReference, OfficeAnchor } from '@mokrew/contracts/references';
import { openSheetSpelling, type SpellingPage } from './sheet-spelling.js';
import { openSheetSolver, type SheetSolverPlan } from './sheet-solver.js';
import { openSheetWhatIf } from './sheet-what-if.js';
import { openSheetFormulaGroup } from './sheet-formula-group.js';
import type { WorkbookXmlMap, WorkbookXmlValueCommand } from '@mokrew/contracts/spreadsheet-package';
import { initialDocxExtent, docxLineRules, docxLayoutProfiles, type DocxLayoutProfile } from '@mokrew/document/docx/reflow';
import { mapWordPoint, mapWordComposition, type WordPositionChange } from '@mokrew/document/docx/positions';
import { wordLogicalRevisions, wordRevisionMembers, type WordRevisionRange } from '@mokrew/document/docx/revision-selection';
import { sheetAddress, sheetCellWritable, sheetColumn, sheetHiddenDimensions, sheetLimits } from '@mokrew/document/sheet-layout';
import { officeSourceVersionViews, pdfSaveConflictCode, pptxSaveConflictCode, wordSaveConflictCode, xlsxSaveConflictCode } from '@mokrew/contracts/document-version';
import type { DocumentEntry } from '@mokrew/growth.documents/documents';
import { toolOwnerArgs } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, cursor, element, icon, input, updateIconButton, type MenuAction } from './dom.js';
import { invoke } from './panels.js';
import { openWordDocument, rememberWordDocument, wordRecentDocuments } from './word-open-document.js';
import { wordNativeMenu, type WordMenuEntry } from './word-native-menu.js';
import { openWordFileMenu, type WordFileAction } from './word-file-menu.js';
import { openPathPicker } from './path-picker.js';
import { patchWordProjection } from './word/word-paragraph-update.js';
import { createWordParagraphLayout } from './word-paragraph-layout.js';
import { workbookTools } from './sheet-local-data.js';
import { sheetCompatibleCopy } from './sheet-compatible-copy.js';
import { sheetCompressCopy } from './sheet-compress-copy.js';
import { openSheetPreferences } from './sheet-preferences.js';
import { chooseWorkbook, newWorkbook, showSheetFiles, type SheetTabAction } from './sheet-file-menu.js';
import { createOfficeRibbon, OfficeTools, officeLabel } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import { navigationItem } from './office-workbench.js';
import type { OfficeDisplay, OfficeFile, OfficeView, PdfSelection, SheetSelection, SheetSelectionEdit, SheetFillEdit, WordSelection } from './office-workbench.js';
import { wordRibbon } from './office-word.js';
import { wordPageMetrics } from './word/render/word-page-metrics.js';
import { wordFormatSample, wordPaintFormat, type WordFormatSample } from './word-format-painter.js';
import { isWordTextEditable, lastWordFormat, wordFormattingTarget, wordRangeAllowed, wordRangePermission, markWordEditableRanges, wordFontControls, wordRunFormatting, wordSimilarText, wordSelectionFormatBar, wordTextFormatMenu, type WordFormatRange } from './word-format-controls.js';
import { paintWordFontHover } from './word-font-hover.js';
import { copyWordPicture, clipboardPictureData, createWordCopySelection, rememberWordFragment, readWordClipboard, setWordClipboardStyle, wordClipboardEvent, wordClipboardMarkup, wordPasteCommands, wordPasteFormats } from './word-clipboard.js';
import type { WordClipboardData, WordClipboardStyle, WordPasteMode } from './word-clipboard.js';
import { openSheetFindReplace } from './sheet-find-replace.js';
import type { SheetFindSnapshot } from './sheet-find-replace.js';
import { openSheetSmartFill } from './sheet-smart-fill.js';
import type { SheetFindHit } from './sheet-find-replace.js';
import { openWordAdvancedFind, wordFindFormatting, wordFindMatches } from './word-advanced-find.js';
import { wordStylePane } from './word-style-pane.js';
import { wordZoomTools } from './word-zoom.js';
import { adjacentWordNote } from './word-note-tools.js';
import { wordGoTo, wordGoToPanel, type WordLocation } from './word-go-to.js';
import { createWordOutlineTools } from './word-outline-tools.js';
import { wordNavigationFind } from './word-navigation-find.js';
import type { WordFindGroup, WordFindHit, WordFindState } from './word-advanced-find.js';
import { fitWordText,scaleWordText, paintWordDropCaps, paintWordEastAsianLayout, wordVerticalParagraph } from './word/render/word-typography-layout.js';
import { createWordPairedView } from './word-paired-view.js';
import { createWordComments } from './word-comments.js';
import { wordReadingOrder } from './word-reading-order.js';
import { countWordBody, countWordParagraph, countWordText, findWordText, plainWordSelection, revealWordOutline, showWordCount, wordOutlineFlow, wordReaderThumbnails } from './word-reading-tools.js';
import { openWordComparison } from './word-compare-dialog.js';
import { confirmOfficeDraftRestore, openOfficeFileVersions, saveOfficeVersionCopy, type WordVersionPage } from './word-file-versions.js';
import { openWordFileDetails } from './word-file-details.js';
import type { WordSourceVersions } from '@mokrew/contracts/document-version';
import { openWordConformanceDialog } from './word-conformance-dialog.js';
import type { WordComparison } from './word-compare-dialog.js';
import { createWordReview, resolvedWordRange } from './word-review.js';
import { createWordReviewAssistance } from './word-review-assistance.js';
import { openWordSpelling, correctWordOnInput, wordCorrection, wordSpellingIgnores, mountWordSpelling, openWordAutoCorrect, wordProofingLanguage, wordProofingLocale, wordProofingRange } from './word-proofing.js';
import { wordAuxiliaryProperties } from './word-package-info.js';
import { openOfficeSchemaValidation } from './word-schema-dialog.js';
import { renderWordEmbeddedObject } from './word-embedded-object.js';
import {clipWordPaper} from './word-picture.js';
import {paintGlyphEffects,wordFontSettings,wordParagraphSettings} from './word-format-settings.js';
import {openWordLink} from './word-link-dialog.js';
import { preserveWordSettings } from './word-settings.js';
import { bindWordPen } from './word-draw-tools.js';
import { renderWordInk } from './word-ink.js';
import { wordColumnResize, wordTableRulerEdges } from './word-column-resize.js';
import { mountWordTableHandles } from './word-table-handles.js';
import { tableProperties } from './word-table-settings.js';
import { openWordCellBorders } from './word-table-style-paint.js';
import { wordTableContextActions, wordTableContextMenu, wordTableMergeTarget, wordTableSelectionToolbar } from './word-table-tools.js';
import { wordTableBorderPreview, type WordTablePen } from './word-table-border-panel.js';
import { mountWordTableBorderTool, type WordTableBorderMode } from './word-table-border-tool.js';
import { mountWordTextDrag } from './word-text-drag.js';
import { mountWordFloatingMove, wordFloatingPositionCommand } from './word-floating-move.js';
import { wordObjectPane, type WordObjectItem } from './word-object-pane.js';
import { wordFloatingOffset, wordFloatingPlacement } from './word/render/word-floating-layout.js';
import { wordFloatingWrapPreview } from './word-floating-wrap-preview.js';
import { mountWordFormattingMarks, wordMarkOptions, wordBookmarkMarks, wordMissingReferences, type WordBreakTarget } from './word-formatting-marks.js';
import { showWordSelectionSlides, wordSelectionSlides } from './word-presentation-preview.js';
import { renderWordVmlShape } from './word-vml-shape.js';
import { openOfficeCustomProperties, openWordCoreProperties, openWordDocumentInspection } from './word-document-inspection.js';
import { sheetRibbon } from './office-sheet.js';
import { sheetPictureContext } from './sheet-picture-import.js';
import { clearSheetSelection, editSheetHyperlink, sheetCellMenu, sheetFontToggle, sheetQuickFormat, sheetSelectionStyle } from './sheet-edit-controls.js';
import type { SheetPalette } from './sheet-format-pickers.js';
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
import { placeWordDrawingConnections } from './word-shape-connections.js';
import { bindDiagramNodes, clearDiagramNode, renderWordDiagram, renderWordShapeGroup } from './word-diagram.js';
import { renderWordShape } from './word-shape-geometry.js';
import { wordCanGroup, wordGroupSelection } from './word-grouping.js';
import { renderWordTextBox, wordTextBoxFlows, emptyWordBoxFlows } from './word-text-box.js';
import { exportSheetPrintPdf, exportSheetSelectionImage, officeArchive, printOfficePages } from './office-print.js';
import type { PrintablePage } from './office-print.js';
import { openSheetPrintOutput } from './sheet-print-output.js';
import { renderSheetPaper, resolveSheetPaper } from './sheet-print-view.js';
import { worksheetPicture } from './sheet-copy-picture.js';
import { captureSheetCamera, type SheetCameraPage } from './sheet-camera.js';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { openSheetFormulaFreeze } from './sheet-formula-freeze.js';
import { openSheetNumberFormat } from './sheet-number-format.js';
import { styleRanges } from './sheet-style-actions.js';
import { openSheetCellFormat } from './sheet-cell-format.js';
import { parseSheetDateEntry, type SheetDateOrder } from './sheet-date-entry.js';
import { createSheetClipboard } from './sheet-clipboard.js';
import type { SheetLayout, SheetProtectionRanges } from '@mokrew/document/sheet-layout';
import { openSheetDataValidation, promptSheetValidation } from './sheet-validation.js';
import type { SheetValidationRule } from './sheet-validation.js';
import { openSheetDataTool } from './sheet-data-tools.js';
import { openSheetWorkbookSplit } from './sheet-workbook-split.js';
import { openSheetRecordForm } from './sheet-record-form.js';
import { openSheetAnalysisTool } from './sheet-analysis-tools.js';
import {openTableRecommendations} from './sheet-table-recommendations.js';
import { openSheetPivot } from './sheet-pivot-tool.js';
import { openSheetPivotFields } from './sheet-pivot-fields.js';
import { openSheetPivotFieldFilter } from './sheet-pivot-field-filter.js';
import { openPivotSlicerInsertion } from './sheet-pivot-slicer-editor.js';
import { createSheetRtdFeed } from './sheet-rtd-feed.js';
import { openSheetPivotDetails } from './sheet-pivot-details.js';
import { openSheetRevisionHistory } from './sheet-revision-history.js';
import { openSheetReview } from './sheet-review.js';
import type { SheetReviewRequest } from './sheet-review.js';
import type { Anchor } from './dom.js';
import { openRecordTools } from './sheet-record-tools.js';
import { openSheetConditionalFormatting } from './sheet-conditional-format.js';
import type { SheetConditionalRule } from './sheet-conditional-format.js';
import { inlineText, replaceRunText, textReplacement } from './document-inline.js';
import { bindWordPaperInput, wordPaperPoint, wordPaperSelection, type WordPaperInput, type WordPaperRange } from './word-paper-input.js';
import { moveWordPaperBoundary, trackWordCaretOnResize } from './word-paper-navigation.js';
import { mountWordPaperTouch } from './word-paper-touch.js';
import { wordPaperSelectionBand } from './word-paper-selection-band.js';
import { mountDocumentPages } from './document-pages.js';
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
import { mountSheetView, type SheetFormatPainter, type SheetGestureFill, type SheetInputChange, type SheetInputResult, type SheetRangeTransfer, type SheetViewAnchor } from './sheet-view.js';
import { createSheetCompanion } from './sheet-companion.js';
import type { SheetTrace } from './sheet-view.js';
import type { Workbench } from './web.js';
import { paintWordParagraphWidth, wordParagraphInsets } from './word/render/word-paragraph-width.js';
import type { WordPageTransfer } from './word/render/word-continuation.js';
import { wordPages, applyWordContextSpacing } from './word/render/word-pages.js';
import { activateWordPaperControl, isWordFillControl } from './word-control-design.js';
import { createWordMailMerge, type WordMailMerge } from './word-mail-merge.js';
import { readWordFieldProfile } from './word-field-profile.js';
import { settleWordPagination, wordFieldPagination, type WordPaginationReport } from './word/render/word-field-pagination.js';
import { wordPageWindow } from './word-page-window.js';
import { wordRulers } from './word-ruler.js';
import { wordInspectorNumber } from './word-inspector-number.js';
import { wordHeadingTree, type WordHeading } from './word-heading-tree.js';
import { hiddenWordPaperBlocks, mountWordPaperFolds, wordPaperHeadingRanges } from './word-paper-fold.js';
import { finishWordPrint } from './word-print-snapshot.js';
import { openWordPrintPreview, wordPrintPaper, wordPrintSelection } from './word-print-view.js';
import type { WordFloatingFrame } from './word/render/word-floating-layout.js';
import { prepareWordFloatingTable } from './word/render/word-floating-table.js';
import { renderWordWatermark } from './word-watermark.js';
import { pictureStyleTool } from './word-picture-style.js';
import { mountWordDrawingControls, renderWordPicture, replaceWordPicture, wordPictureCrop, wordPictureTurns, wordPictureWrapActions } from './word-picture.js';
import type { WordDrawingControls } from './word-picture.js';
import { openWordPageNumbers, openWordPageStory, pageNumberBoundary, paperPageNumbers, wordPageStoryTarget, wordStoryTab } from './word-page-story.js';
import type { WordPageStory, WordStorySurface } from './word-page-story.js';
import { wordFragmentEnd, wordFragmentStart, wordSourceOffset, wordTextPoint } from './word/render/word-paragraph-flow.js';
import { decorateWordRun } from './word-run-decoration.js';
import { renderWordListMarker, selectedWordListRange } from './word-list-marker.js';
import { wordAutomaticList } from './word-list-tools.js';
import { constrainWordTableRows, wordTableCellContent, wordTableGap, wordTableSize } from './word-table-appearance.js';
import { resolveWordTableBorders } from './word-table-borders.js';
import type { WordTableCellBorderSource } from './word-table-borders.js';
import { paintWordCellRange, wordAdjacentTableCell, wordCell, wordCellParagraph, wordCellRange, wordTableCells, wordTableClipboard, wordTableMetrics } from './word-table-selection.js';
import { paintWordParagraphBorders, paintWordShading, prepareWordParagraphSurface } from './word/render/word-paragraph-surface.js';
import { layoutWordTabs, prepareWordTabs } from './word/render/word-tabs.js';
import { renderWordMath, wordFormulaFont, wordMathFont, wordMathNode, wordMathSlot } from './word-math.js';
import { equationHandles,wordLatexForm } from './word-equation-tools.js';
import { wordEquationModes } from './word-equation-mode.js';
import type { WordEquationAddress } from './word-equation-mode.js';
import { selectedWordFonts } from './word/render/word-selected-fonts.js';
import { wordTableIdeographicLine, wordFontMetricsId, missingWordFonts, wordFontReplacement, paintWordAutospace, paintWordEmphasis, paintWordHangingPunctuation, paintWordRunFonts, readWordTypography, wordFontFamily } from './word-typography.js';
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
  clipboardVersion?: string;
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
  textBoxFlows: ReturnType<typeof wordTextBoxFlows>; webLayout?: boolean; missingReferences?:Map<string,string> };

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

type SearchCursor = Pick<Range, 'endContainer' | 'endOffset'> & {
  word?:{page:number; paragraph:string; offset:number};
};
type WordHistorySelection = WordPaperRange & { collected?: (WordPaperRange & {active:boolean})[] };
const officePendingPanels = new WeakMap<Workbench, Map<string, Promise<void>>>();
const pausedSheetFind = new WeakMap<Workbench,Map<string,SheetFindSnapshot>>();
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
type SlideTextRange = { slideId: string; shapeId: string; start: number; end: number };
type SlideNativeSelection = { slideId: string; ids: string[]; cell?: string; range?: SlideTextRange };
type SlideSelectionChange = { before?: SlideNativeSelection; after?: SlideNativeSelection };
type WordViewportAnchor = { id: string; offset: number; top: number };
type WordLayout = 'pages' | 'web' | 'outline';
const newWordParagraphId = () => 'word:para:' + crypto.getRandomValues(new Uint32Array(1))[0]!.toString(16).padStart(8, '0').toUpperCase();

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

const unsentWordText = new WeakMap<Tab, string>();

const ignoredSpellings = new WeakMap<Tab,ReturnType<typeof wordSpellingIgnores>>();

let lastWordLayoutSerial = 0;
export function newWorksheetSelection(mutation: Fields, sheets: Fields[]): SheetViewAnchor | undefined {
  const [create, write, ...more] = mutation.kind === 'document.batch' ? list(mutation.commands) : [mutation];
  if (!create || !['workbook.createChartDashboard', 'workbook.addSheet', 'workbook.copySheet'].includes(text(create.kind))) return;
  const sheet = text(sheets.find(item => item.name === text(create.name).trim())?.id);
  if (!sheet) return;
  if (mutation.kind === 'document.batch' && (create.kind !== 'workbook.addSheet' ||
    more.some(step=>!['sheet.addChart','sheet.setColumnProperties'].includes(text(step.kind))||step.sheetId!==sheet)
    || write?.kind !== 'sheet.setRange' || write.sheet !== sheet || write.startCell !== 'A1')) return;
  const origin = { row: 1, column: 1 };
  return { sheet, active: origin, origin, extent: origin, additional: [] };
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
  const wordCollectedStatus = element('button','word-font-warning word-collected-status');
  wordCollectedStatus.hidden = true;
  let wordSaveCount = 0;
  const sheetDirtyStatus = element('span', 'sheet-dirty-status');
  const slideDirtyStatus = element('span', 'slide-dirty-status');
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
  const slideStatusTools = element('div', 'slide-status-tools office-page-tools');
  const wordStatusTools = element('div', 'word-status-tools');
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
  const notesPane = mountSlideNotesPane(app, notes, (slideId, paragraphTexts, expectedParagraphTexts) => applyCommand({
    command: { kind: 'presentation.setNotesText', slideId, paragraphTexts, expectedParagraphTexts },
  }));
  const ruler = element('div', 'office-ruler');
  ribbon.hidden = reading.hidden = ruler.hidden = true;
  const documentRoot = element('div', 'document-body');
  const wrapPreview = wordFloatingWrapPreview();
  const wordCopySelection = createWordCopySelection(app, documentRoot, { edit: editCollectedWordRanges,
    locked: ranges=>{
      const word=obj(snapshot.word);
      const protection=obj(obj(word.settings).documentProtection);
      if (!protection.enforcement) return 0;
      const allowed=wordRangePermission(word);
      return ranges.filter(range=>{
        const start=wordPaperPoint(documentRoot,range.startContainer,range.startOffset);
        const end=wordPaperPoint(documentRoot,range.endContainer,range.endOffset);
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
  const grouping = wordGroupSelection(documentRoot, active => {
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
      const range=wordCellRange(first,last,true);
      if (range) selectWordCells(last,range);
    },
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
  const priorSheetStorage = app.storage(':document-sheet:' + id);
  const savedSheet = tab.path ? app.storage(':document-sheet-file:' + JSON.stringify([tab.workspaceId, tab.path])) : priorSheetStorage;
  const savedSlide = app.storage(':document-slide:' + id);
  const savedWord = app.storage(':document-word-page:' + id);
  const wordLayoutKey = savedWord + ':layout';
  const wordLayoutPreference = localStorage.getItem(wordLayoutKey);
  let wordLayout: WordLayout = wordLayoutPreference === 'web' || wordLayoutPreference === 'outline' ? wordLayoutPreference : 'pages';
  const wordToneKey = savedWord + ':paper-tone';
  let wordPaperTone = localStorage.getItem(wordToneKey) === 'warm';
  type WordNavMode = 'outline' | 'pages' | 'sections' | 'bookmarks' | 'find';
  const wordNavigationKey=savedWord+':nav-position';
  let wordNavSide:'left'|'right'=localStorage.getItem(wordNavigationKey)==='right'?'right':'left';
  const savedNavMode=localStorage.getItem(savedWord+':nav-pane');
  let wordNavMode: WordNavMode = savedNavMode==='pages'||savedNavMode==='sections'||savedNavMode==='bookmarks'||savedNavMode==='find'
    ? savedNavMode : 'outline';
  const collapsedHeadings = new Set<string>();
  const foldedPaperHeadings = new Set<string>();
  const collapsedNavigationHeadings = new Set<string>();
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
  let refreshWordThumbnail: ((page: number) => void) | undefined;
  let wordBodyWords = 0;
  const wordSpellingCache = new Map<string, string[] | null>();
  const ignored = ignoredSpellings.get(tab) ?? wordSpellingIgnores(app);
  let dictionaries:Promise<string[]>|undefined;
  let wordSpelling: ReturnType<typeof mountWordSpelling>;
  let wordSearchHighlight: Highlight | undefined;
  const wordPasteKey = app.storage(':docx-default-paste');
  function defaultWordPaste(): WordPasteMode {
    const stored = localStorage.getItem(wordPasteKey);
    return stored === 'plain' || stored === 'destination' ? stored : 'source';
  }
  let wordSearchMatches: Highlight | undefined;
  let wordSearchHits: WordFindHit[] = [];
  let wordSearchFrame = 0;
  let wordSearchDialog: HTMLDialogElement | undefined;
  let wordLastFind: WordFindState | undefined;
  const wordLocations = new Map<string,string>();
  let refreshNavFind: (()=>void) | undefined;
  const navFindState: WordFindState = { query:'', index:-1, direction:'all', scope:'main' };
  const navScroll = new Map<WordNavMode,number>();
  // A result temporarily takes the paper selection. Keep the user's original search
  // bounds and start position when switching between the two search surfaces.
  let navOrigin: { revision: number; range?: WordHistorySelection; story?: typeof wordFindStory; format?: Fields } | undefined;
  let sheetSearchDialog: ReturnType<typeof openSheetFindReplace> | undefined;
  let smartFillDialog: HTMLDialogElement | undefined;
  let wordFormatBrush: WordFormatSample & { persistent: boolean; marker?:boolean } | undefined;
  let closeWordFormatBar: (() => void) | undefined;
  let wordTableBorderMode: WordTableBorderMode | undefined;
  const previewTableBorder = wordTableBorderPreview(documentRoot);
  const wordTablePen:WordTablePen = {start:()=>setWordTableBorderMode('draw')};
  let clearWordTableBorderTool: (() => void) | undefined;
  let closeWordPasteResult: (() => void) | undefined;
  let wordFindStory: { name: string; page: string; note?: string } | undefined;
  const displayKey = app.storage(':office-display:' + id);
  const display: Partial<Record<OfficeDisplay, boolean>> = {};
  const wordPreferenceKey=app.storage(':docx-view:'+(tab.path||id));
  let markFilter:ReturnType<typeof wordMarkOptions>|undefined;
  const wordMarks=()=>markFilter??=wordMarkOptions(wordPreferenceKey+':word-mark-kinds',()=>show('marks'),enabled=>{
    if (show('marks')!==enabled) toggle('marks');
    else { refreshWordFormattingMarks?.(); syncRibbon() }
  });
  const collapsedSheetProperties = new Set<string>();
  try { Object.assign(display, JSON.parse(localStorage.getItem(displayKey) ?? '{}')) } catch { /* Default editor panels. */ }
  const scope = { id, workspace: tab.workspaceId, ...toolOwnerArgs(tab) };
  let document: View | undefined;
  let snapshot: Fields = {};
  let wordMarkupRevision: number | undefined;
  let wordTypography: WordTypography | undefined;
  let slideTypography: SlideTypography | undefined;
  let wordPapers: HTMLElement[] = [];
  let editableWordFragments: ReadonlyMap<string,HTMLElement[]> | undefined;
  const wordReflowCache = {};
  let wordLayoutProfile:DocxLayoutProfile = docxLayoutProfiles.standard;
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
  function clearPaperPositions() {
    ++paperPositionGeneration;
    window.clearTimeout(paperPositionsTimer);
    if (document?.format !== 'docx') return;
    void get({view:'word-paper-positions',revision:document.revision,serial:nextPaperSerial(),
      environment:'pending',pages:[]}).catch(()=>{ /* A closed view needs no refresh. */ });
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
      const pages = wordPapers.map((page, i) => ({
        label: page.dataset.pageLabel || String(i + 1),
        sectionId: page.dataset.wordSection,
        storyType: page.dataset.wordStoryType,
        blank: page.hasAttribute('data-blank-section-page'),
        metrics: wordPageMetrics(page),
        width: parseFloat(page.style.inlineSize),
        height: parseFloat(page.style.minBlockSize),
        spans: Array.from((roots[i] ?? page).querySelectorAll<HTMLElement>('p[data-paragraph]')).filter(p =>
          !p.closest('[data-word-story],.word-page-notes,[data-word-text-box],.word-text-box-story')).map(p => ({
          paragraphId: p.dataset.paragraph, start: wordFragmentStart(p),
          ...(p.hasAttribute('data-word-continues') ? { end: wordFragmentEnd(p) } : {}),
          ...(p.closest('[data-word-repeated-header]') ? { repeated: true } : {}),
        })),
      }));
      const explicit=wordPaperSelection(documentRoot);
      const selection=explicit ?? (!wordEditable() ? visibleWordTextRange() : undefined);
      void get({ view: 'word-paper-positions', revision, serial, complete:!pending,
        environment: [wordReview.mode, wordLayout, show('marks'), window.document.fonts.status, fontEpoch, navigator.language, window.devicePixelRatio, wordLayoutProfile.id, wordLayoutProfile.version, wordFontMetricsId(wordTypography)].join('/'),
        pages, selection, glyphs:selectedWordFonts(documentRoot,explicit,wordTypography) }).catch(error => {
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
  let wordWindow: ReturnType<typeof wordPageWindow> | undefined;
  let disposed = false;
  let loadController: AbortController | undefined;
  let busy = false;
  let watchSlideAfterLoad = false;
  let slidePreviewRetry: number | undefined;
  let slidePreviewRetryDelay = 100;
  let switchingMode = false;
  let pdf = Math.max(1, Math.floor(Number(localStorage.getItem(savedPage))) || 1);
  let sheet = Math.max(0, Number(localStorage.getItem(savedSheet) ?? localStorage.getItem(priorSheetStorage)) || 0);
  let slide = Math.max(0, Number(localStorage.getItem(savedSlide)) || 0);
  let wordPage = Math.max(1, Number(localStorage.getItem(savedWord)) || 1);
  // Keep navigation and virtualization anchored to the viewport. In edit mode
  // the caret can be on the next sheet while the previous footer is visible.
  let wordCaretPage: { index: number; scrollTop: number } | undefined;
  function paintWordPageStatus(): void {
    const label = local(['第 ', 'Page ']) + (wordCaretPage?.index ?? wordPage) + ' / ' +
      (wordPrefix ? local(['排版中，已排 ', 'Paginating, laid out '])+wordPrefix.pages : wordPapers.length);
    if (wordPageStatus.textContent !== label) wordPageStatus.textContent = label;
  }
  let wordSection: string | undefined;
  let openPage: ((index: number) => void) | undefined;
  let openWordBookmark: ((name: string) => void) | undefined;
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
  const equationModes = wordEquationModes(officeLabel(app, ['UnicodeMath 线性公式', 'Linear UnicodeMath equation']));
  let jumpToWordRevision: ((ids: string[]) => HTMLElement | undefined) | undefined;
  const wordReview = createWordReview(app, app.storage(':word-review:' + id), documentRoot, value => app.act(async () => {
    commitInput();
    await pendingMutation;
    if (!document || document.format !== 'docx') return;
    const revision = document.revision;
    const range = wordPaperSelection(documentRoot) ?? visibleWordTextRange();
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
    const range = resolvedWordRange(wordNodes.get(text(revision.paragraphId)), revisionId, resolution);
    await applyCommand({ command: { kind: 'word.resolveRevision', revisionId, resolution } }, undefined, range ? {
      before: wordParagraphSelection(range.paragraphId, range.start, range.end),
      after: wordParagraphSelection(range.paragraphId, range.start, range.after),
    } : undefined);
  }));
  let wordMailMerge: WordMailMerge | undefined;
  let wordDesignMode = false;
  const wordFormsProtected = () => {
    const protection = obj(obj(obj(snapshot.word).settings).documentProtection);
    return protection.enforcement === true && protection.edit === 'forms';
  };
  const finalProperty = () => document?.format==='docx' ?
    list(obj(obj(snapshot.wordPackage).properties).custom).find(entry=>text(entry.name).toLowerCase()==='_markasfinal') : undefined;
  const wordFinal = () => ['true','1'].includes(String(finalProperty()?.value).toLowerCase());
  const wordEditable = () => document?.mode === 'edit' && !wordFinal() && wordReview.mode === 'markup'
    && !wordMailMerge?.previewing && !wordFormsProtected();

  const wordComments = createWordComments(app, documentRoot, {
    visible: wordReview.commentVisible,
    editable: () => {
      const protection = obj(obj(obj(snapshot.word).settings).documentProtection);
      return wordEditable() && (protection.enforcement !== true || protection.edit === 'comments' || protection.edit === 'trackedChanges');
    },
    changeVisibility: () => { syncDisplay(); scheduleRibbon(); },
    write: native => applyCommand({ command: native }),
  });
  workspace.append(wordComments.pane);
  const wordPair = createWordPairedView(app,center,documentRoot,savedWord+':second-view',tab,{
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
      if (wordEditable()) placeWordRange?.(wordParagraphSelection(paragraph,offset,offset),true);
    },
    history:direction=>command({direction}),
    editableText:id=>{
      const block=wordNodes.get(id);
      if (!wordEditable() || wordStoryEdit || !block || block.type!=='paragraph' || block.parentContentControlId ||
          wordNoteParagraphs.has(id) || wordPageStoryParagraphs.has(id) || wordTextBoxParagraphs.has(id) ||
          obj(obj(obj(snapshot.word).settings).documentProtection).enforcement ||
          !isWordTextEditable(list(block.runs))) return;
      return text(block.text);
    },
    replaceText:async(id,before,after)=>{
      await commitInlineWordInput();
      await pendingMutation;
      const block=wordNodes.get(id);
      if (!wordEditable() || !block || text(block.text)!==before || !isWordTextEditable(list(block.runs)) ||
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
  const wordPairButton = wordPair.button();
  const wordNodes = new Map<string, Fields>();
  const wordTextBoxParagraphs = new Map<string, { drawingId: string; index: number }>();
  const wordControlParagraphs = new Map<string, Fields>();
  const wordPageStoryParagraphs = new Map<string, { target: WordPageStory; index: number }>();
  const wordNoteParagraphs = new Map<string, { noteType: 'footnote' | 'endnote'; noteId: string; paragraph: number }>();
  let wordStoryEdit: { target: WordPageStory; page: number; field?: number; bodyRange?: WordHistorySelection; bodyScroll: { left: number; top: number } } | undefined;
  let wordBodyRange: WordHistorySelection | undefined;
  const wordPictures = new Map<string, Fields>();
  const originalPictures = new Map<string, { width:number; height:number; rotation:number }>();
  let pictureCrop: { drawingId: string; frame: HTMLElement; editor: NonNullable<ReturnType<typeof wordPictureCrop>> } | undefined;
  const wordGraphics = new Map<string, Fields>();
  const wordCarets = new WeakMap<HTMLElement, number>();
  let sheetTarget: SheetSelection | undefined;
  let activeQueryReport: {key:string;wrapper:HTMLElement}|undefined;
  function queryReportSelection(point:SheetSelection|undefined){
    const sheet=point&&sheets().find(s=>s.id===point.sheet);
    const report=point&&list(sheet?.pivotReports).find(item=>{
      const table=text(obj(item.source).definedName);
      const structured=table&&sheets().some(s=>list(s.tables).some(t=>text(t.name)===table));
      const area=(item.localQuery===true||structured)&&sheetRange(text(item.reference));
      if(area&&item.pageField!=null&&point.row===area.start.row-2&&
        point.column>=area.start.column&&point.column<=area.start.column+1)return true;
      return area&&point.row>=area.start.row&&point.row<=area.end.row&&
        point.column>=area.start.column&&point.column<=area.end.column;
    });
    if(!point||!report){activeQueryReport=undefined;return}
    const revision=document?.revision;
    requestAnimationFrame(()=>{
      if(disposed||document?.mode!=='edit'||document.revision!==revision||sheetTarget!==point)return;
      const wrapper=documentRoot.querySelector<HTMLElement>('.worksheet');
      if(!wrapper)return;
      const key=text(report.id)+'/'+revision;
      if(activeQueryReport?.wrapper===wrapper&&activeQueryReport.key===key)return;
      activeQueryReport={key,wrapper};
      const mount=()=>{
        if(!wrapper.isConnected||document?.revision!==revision||activeQueryReport?.key!==key)return;
        openSheetPivotFields(app,wrapper,point,async(fields,signal)=>{
          await pendingMutation;return (await get(fields,signal)).content;
        },command=>{
          if(document?.revision!==revision||sheetTarget?.sheet!==point.sheet)
            throw Error(local(['工作簿已更改，请重新选择透视表。','Workbook changed. Select the PivotTable again.']));
          return tools.dispatch(command);
        },{wrapper,design:false,current:()=>sheetTarget,again:mount});
      };
      mount();
    });
  }
  const sheetHistory = new Map<number, { before?: SheetViewAnchor; after?: SheetViewAnchor }>();
  let sheetNavigationVersion = 0;
  let sheetHistoryAnchor: { selection: SheetViewAnchor; navigation: number } | undefined;
  let groupedSheetIds: string[] = [];
  let sheetTraces: SheetTrace[] = [];
  let sheetBeforeDrawing:string|undefined;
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
  let toggleSheetFilter: (()=>void) | undefined;
  let sheetView: ReturnType<typeof mountSheetView> | undefined;
  const circledValidationSheets=new Set<string>();
  let companion: ReturnType<typeof createSheetCompanion> | undefined;
  let sheetPainter: SheetFormatPainter | undefined;
  let sheetDrawingRestore: Parameters<typeof mountSheetView>[3]['retainDrawing'];
  let ribbonFrame = 0;
  let wordControlPress: { pointer: number; revision: number; repaint: boolean } | undefined;
  let searchTick = 0;
  let searchKey = '';
  let searchIndex = -1;
  let pdfReadNavigation: 'thumbnails' | 'attachments' | 'layers' | undefined;
  let pdfOrganizing = false;
  let pdfPagePivot: number | undefined;
  const pdfPageSelection = new Set<number>();
  const pdfLayerVisibility: Record<string, boolean> = {};
  let pendingMutation: Promise<void> = Promise.resolve();
  let pendingWordSize: { paragraph: string; base: number; committed?: number } | undefined;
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
  status.append(format, wordPageStatus, wordCountStatus, wordCollectedStatus, wordDirtyStatus, sheetDirtyStatus, slideDirtyStatus,
    pdfPageStatus, pdfZoomStatus, pdfSelectionStatus, pdfDirtyStatus, sheetPeerStatus, pdfSearchSource, pdfReadingQuality, sourceStatus);
  bar.append(status, sheetStatusTools, slideStatusTools, wordStatusTools, actions);
  const finalBanner=element('div','word-final-banner');
  finalBanner.hidden=true;
  finalBanner.setAttribute('role','status');
  const continueEditing=button(officeLabel(app,['继续编辑','Edit anyway']),()=>finalPrompt(false),undefined,'flat-button');
  finalBanner.append(element('span','',officeLabel(app,['此文档已标记为定稿，继续编辑将移除定稿标记。','Marked as final. Editing will remove this mark.'])),continueEditing);
  host.append(reading, ribbon, ruler,finalBanner,workspace,bar);
  find.addEventListener('keydown', event => {
    if (event.isComposing) return;
    if (event.key === 'Escape' && document?.format === 'docx' && wordSearchHighlight) {
      event.preventDefault();
      event.stopPropagation();
      dismissWordSearch();
      return;
    }
    if (event.key !== 'Enter') return;
    event.preventDefault();
    app.act(() => findText(find.value));
  });
  find.addEventListener('input', clearWordSearch);
  const get = (fields: Fields = { page: pdf, view: 'workbench' }, signal?: AbortSignal) =>
    app.api<{ document: View; content: Fields }>('document.preview', {
      ...scope,
      ...(wordReview.mode === 'markup' ? {} : { reviewMode: wordReview.projection }),
      ...(document?.format !== 'pdf' ? {} : document.mode === 'read'
        ? { layerVisibility: { ...pdfLayerVisibility } } : { baseLayerConfig: true, textHitGeometry: true }),
      ...fields,
    }, signal);

  const sheetClipboard = createSheetClipboard(app,{
    current: () => document?.format === 'xlsx' ? {
      id,revision:document.revision,cursor:document.cursor,clipboardVersion:document.clipboardVersion,
    } : undefined,
    selection: () => sheetTarget,
    layout: sheetId => sheets().find(item=>item.id === sheetId)?.layout as SheetLayout | undefined,
    sheetName: sheetId => text(sheets().find(item=>item.id===sheetId)?.name) || undefined,
    signal: () => request?.signal,
    read: async (sheet,range,trimAxisExtent) => text((await get({view:'selection-copy',sheet,ranges:[range],includeHidden:true,trimAxisExtent},request?.signal)).content.text),
    picture:async(sheet,source,choice)=>{
      const signal=request?.signal??viewEvents.signal;
      const page=(await get({view:'camera',sheet,source},signal)).content as unknown as SheetCameraPage;
      const native=sheets().find(item=>item.id===sheet);
      const settings=obj(native?.printSettings);
      const view=choice.print ? {...page,gridLines:obj(settings.options).gridLines===true,
        monochrome:obj(settings.pageSetup).blackAndWhite===true,
        cameraDrawings:page.cameraDrawings.filter(item=>item.drawing.printObject!==false)} : page;
      return worksheetPicture(view,pictureUrl,signal,choice.bitmap);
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
          ? { paragraphId: owner.dataset.paragraph!, offset: wordSourceOffset(owner,{ node, offset }) } : undefined;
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
    const range = wordPaperSelection(documentRoot) ?? visibleWordTextRange();
    if (wordTarget.textBox && !wordTextBoxParagraphs.has(text(wordTarget.paragraph?.id))) return;
    if (range) return range;
    if (wordTarget.revisionRange) return { ...wordTarget.revisionRange, backward:wordTarget.backward };
    const id = text(wordTarget.paragraph?.id);
    if (id) return wordParagraphSelection(id,wordTarget.start ?? 0,wordTarget.end ?? 0);
  }
  function wordParagraphSelection(paragraphId: string, start: number, end: number, repeatedOnPage?: number): WordHistorySelection {
    return { start: { paragraphId, offset: start, repeatedOnPage }, end: { paragraphId, offset: end, repeatedOnPage } };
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
      const start = wordPaperPoint(documentRoot, range.startContainer, range.startOffset);
      const end = wordPaperPoint(documentRoot, range.endContainer, range.endOffset);
      if (!start || start.paragraphId !== end?.paragraphId || start.offset >= end.offset
        || wordLocalPaste({ start, end })) return;
      const paragraph = wordNodes.get(start.paragraphId);
      if (!paragraph || !isWordTextEditable(list(paragraph.runs))) return;
      parts.push({ paragraph, start: start.offset, end: end.offset });
    }
    if (!wordRangeAllowed(word,parts)) return;
    const first = parts[0]!;
    const id = text(first.paragraph?.id);
    const collected=parts.map((part,index)=>({
      ...wordParagraphSelection(text(part.paragraph?.id),part.start,part.end),
      backward:wordCopySelection.backward(ranges[index]!),active:wordCopySelection.active(ranges[index]!),
    }));
    const captured={...(collected.find(item=>item.active)??collected[0]!),collected};
    const replacement=action==='replace'?value??'':'';
    const command: Fields | undefined = action==='font' ? wordRunFormatting(parts).patch({fontFamily:value})
      : action !== 'delete' && action!=='replace' ? wordRunFormatting(parts).toggle(action)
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
      const after = action === 'delete'||action==='replace' ? wordParagraphSelection(id,at,at) : captured;
      await applyCommand({ command }, undefined, { before: captured, after });
    };
  }
  function applyCommand(data: Fields, selectedPdfPage?: number, wordSelection?: WordSelectionChange, sheetSelection?: SheetViewAnchor,
    sheetInput?: SheetInputChange & { result?: SheetInputResult }, sortOrigin?:SheetViewAnchor,
    makePaperChange?: () => WordPaperChange | undefined | Promise<WordPaperChange | undefined>): Promise<void> {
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
        wordColorTarget?.revision === document.revision ? wordColorTarget.selection : currentWordRange()) : undefined;
    const beforeSheet = document?.format === 'xlsx' && !data.direction ? sortOrigin ?? sheetInput?.before ?? sheetView?.selectionAnchor() : undefined;
    const sheetNavigation = sheetNavigationVersion;
    const beforeSlide = document?.format === 'pptx' && !data.direction ? slideNativeSelection() : undefined;
    const beforePdf = document?.format === 'pdf' && !data.direction ? pdfHistoryAnchor() : undefined;
    const task = pendingMutation.then(async () => {
      if (!document || document.mode !== 'edit') return;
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
      const usesCommittedRange = ['presentation.formatTextRange', 'presentation.insertTextToken',
        'presentation.clearTextFormatting', 'presentation.setParagraphProperties', 'presentation.setTextBoxProperties'].includes(text(mutation.kind))
        || mutation.kind === 'presentation.setNotesText' && Array.isArray(mutation.expectedParagraphTexts);
      const usesCurrentGeometry = mutation.kind === 'presentation.nudgeShapes';
      const revision = paperChange || data.direction || usesCommittedRange || usesCurrentGeometry || pdfEdit?.operation === 'setFormFieldValue'
        || predecessor?.committed === document.revision ? document.revision : expected;
      const beforeGroup = document.format === 'pptx' && mutation.kind === 'presentation.ungroupShape'
        ? slideTargets(list(currentSlide().elements)).find(({ shape }) => shape.id === mutation.shapeId)
        : undefined;
      const addsDrawing = ['presentation.pasteShapes', 'presentation.addTextShape', 'presentation.addShape', 'presentation.addConnector',
        'presentation.addImage', 'presentation.addTable', 'presentation.addAttachment'].includes(text(mutation.kind))
        || mutation.kind === 'presentation.processPictures' && mutation.mode === 'stitch';
      const beforePaste = document.format === 'pptx' && addsDrawing && mutation.slideId === currentSlide().id
        ? new Set(list(currentSlide().elements).map(shape => shape.id)) : undefined;
      const previousTableCell = slideCell;
      const reviewBefore = document.format === 'docx' && mutation.kind === 'word.resolveRevision' ? {
        active: wordReview.activeId,
        resolved: text(mutation.revisionId),
        order: wordLogicalRevisions(list(obj(snapshot.word).revisions)),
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
        ? mutation.kind === 'word.mergeTableCells' ? wordTableMergeTarget(wordTarget)?.primary
          : mutation.kind === 'word.splitTableCell' ? text(mutation.cellId) : undefined : undefined;
      const viewport = document.format === 'xlsx' && !data.direction ? sheetView?.formulaViewport() : undefined;
      const proposedMutation = viewport ? { ...mutation, formulaViewport: viewport } : mutation;
      let commandData = viewport || mutation !== originalMutation ? { ...data, command: proposedMutation } : data;
      let information:{sheet:string;cell:string;title:string;message:string}|undefined;
      if (document.format === 'xlsx' && !data.direction && requiresDataValidation(mutation)) {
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
          const decision = information?'accepted':await promptSheetValidation(app, { cell, anchor, title: text(issue.title),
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
          commandData = { ...data, command: { ...proposedMutation, validationApproval: content.approval } };
        }
      }
      if (document.format==='docx' && !data.direction) {
        if (!wordSelection && mutation.kind === 'word.insertHardBreak') {
          // The first break moves to the next page/column. With a blank page the
          // caret belongs between the two breaks, not after the second one.
          const id = text(mutation.paragraphId);
          const offset = number(mutation.offset) + 1;
          wordSelection = { before: beforeSelection, after: wordParagraphSelection(id, offset, offset) };
        }
        commandData={...commandData,beforeSelection,afterSelection:wordSelection?.after};
      }
      const previousCursor = document.cursor;
      const update = await app.api<View & {change?:{historyMerged?:boolean;selection?:WordHistorySelection;documentId?:string;baseRevision?:number;revision?:number;paragraphUpdate?:unknown}}>(pdfEdit ? 'document.pdfEdit' : 'document.command', { ...scope, ...commandData, revision });
      if (sizeEdit && update.id === id && update.revision === sizeEdit.base + 1) sizeEdit.committed = update.revision;
      if (document.format==='xlsx'&&!disposed&&update.revision!==document.revision) notifySheetRevision(update.revision);
      if (sheetInput) sheetInput.result = 'applied';
      if (pdfEdit && !data.direction && update.revision === document.revision) return;
      if (document.format === 'docx' && update.revision === document.revision) return;
      const revisedWordPaste = document.format === 'docx' && data.replaceWordPaste === true && update.revision !== document.revision;
      const mergedTyping = document.format==='docx' && !!paperChange && update.change?.historyMerged===true;
      const movedWordCursor = document.format === 'docx' && (update.cursor !== previousCursor || mergedTyping);
      const movedSheetCursor = document.format === 'xlsx' && update.cursor !== previousCursor;
      const outlineChange = movedSheetCursor && !data.direction &&
        (mutation.kind==='sheet.setOutline'||mutation.kind==='document.batch') ? sheetView?.outlineChange(mutation) : undefined;
      if (document.format==='xlsx' && (movedSheetCursor || update.revision!==document.revision) && sheetTraces.length) {
        clearSheetTracing();
      }
      const changedSheetInteraction = document.format==='xlsx' && obj(mutation.xlsxInteraction).replace===true
        && update.revision!==document.revision;
      const movedSlideCursor = document.format === 'pptx' && update.cursor !== previousCursor;
      const movedPdfCursor = document.format === 'pdf' && update.cursor !== previousCursor;
      const relocatedChart = movedSheetCursor && mutation.kind==='sheet.moveChartToSheet';
      if (relocatedChart) selectedDrawing=undefined;
      let restoredSheet: SheetViewAnchor | undefined;
      if (movedSheetCursor && data.direction === 'undo') restoredSheet = sheetHistory.get(previousCursor)?.before;
      if (movedSheetCursor && data.direction === 'redo') restoredSheet = sheetHistory.get(update.cursor)?.after;
      if(movedSheetCursor&&['sheet.addShape','sheet.addTextBox','sheet.addWordArt','sheet.addCamera'].includes(text(mutation.kind))){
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
          const retained = wordPaperSelection(documentRoot);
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
        if (operations.length && operations.every(item => ['word.setRunFormat', 'word.setParagraphFormat', 'word.setSectionLayout', 'word.editList',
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
      await load(false, textUpdate);
      paperChange?.committed(update.revision);
      if (movedWordCursor && !data.direction && document.format==='docx' && !wordSelection) {
        if (sectionAnchor>=0) {
          const firstBlank=mutation.blankOrientation && sectionAnchor===0 && mutation.offset===0;
          const target=list(obj(snapshot.word).blocks)[sectionAnchor+(firstBlank?0:1)];
          const id=text(target?.id);
          if (target?.type==='paragraph' && wordNodes.has(id)) {
            const after=wordParagraphSelection(id,0,0);
            wordSelection={before:beforeSelection,after};
            placeWordRange?.(after,true);
          }
        }
        if (newNote) {
          const entry = list(obj(snapshot.word)[newNote.type+'s']).find(note=>!newNote.previous.has(note.id));
          const id = entry && wordNoteParagraphId(newNote.type,text(entry.id),0);
          if (id && wordNodes.has(id)) {
            const offset=text(wordNodes.get(id)?.text).length;
            const after=wordParagraphSelection(id,offset,offset);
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
          const after=wordParagraphSelection(id,offset,offset);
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
          const visible = new Set(wordLogicalRevisions(list(obj(snapshot.word).revisions)).filter(wordReview.visible).map(item => item.id));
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
          const after = wordParagraphSelection(text(paragraph.id),0,0);
          placeWordRange?.(after,true);
          wordSelection = {before:beforeSelection,after};
        }
      }
      if (reshaped && movedWordCursor) {
        const moved = mutation.action==='transpose';
        const table = wordBodySiblings(text(mutation.tableId))?.find(block=>block.id===mutation.tableId);
        const rows=list(table?.rows);
        const row = rows[Math.min(rows.length-1,moved?reshaped.column:reshaped.row)];
        const cells=list(row?.cells).filter(cell=>cell.verticalMerge!=='continue');
        const column = moved ? reshaped.row : reshaped.column;
        const cell = cells.find(c=>number(c.gridColumnIndex)+Math.max(1,number(c.colSpan))>column) ?? cells.at(-1);
        const id = text(list(cell?.blocks).find(p=>p.type==='paragraph')?.id);
        if (id && mutation.action!=='splitColumn') {
          const after = wordParagraphSelection(id,0,0);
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
            const after = wordParagraphSelection(id, 0, 0);
            placeWordRange?.(after, true);
            wordSelection = { before: beforeSelection, after };
          } else selectWord(paragraph, undefined, undefined, wordCellRange(cell, cell, true));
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
          const id = wordBoxParagraphId(addition[0], 0);
          const after = wordParagraphSelection(id, 0, 0);
          placeWordRange?.(after, true);
          wordSelection = { before: beforeSelection, after };
        }
      }
      if (appendTableRow && movedWordCursor) {
        const table = wordBodySiblings(appendTableRow.tableId)?.find(block => block.id === appendTableRow.tableId);
        const rows = list(table?.rows);
        const prior = rows.findIndex(row => row.id === appendTableRow.after);
        const firstCell = prior >= 0 ? list(rows[prior + 1]?.cells)[0] : undefined;
        const id = text(list(firstCell?.blocks).find(block => block.type === 'paragraph')?.id);
        if (id) {
          const after = wordParagraphSelection(id, 0, 0);
          placeWordRange?.(after, true);
          wordSelection = { before: beforeSelection, after };
        }
      }
      if(information&&movedSheetCursor)sheetView?.showValidationInfo(information);
      if(outlineChange&&document?.revision===update.revision)sheetView?.showOutlineResult(outlineChange);
      if (movedPdfCursor && beforePdf) {
        for (const cursor of pdfSelectionHistory.keys()) if (cursor >= update.cursor) pdfSelectionHistory.delete(cursor);
        pdfSelectionHistory.set(update.cursor, { before:beforePdf, after:pdfHistoryAnchor() });
      }
      if (relocatedChart) {
        const destination=sheets().find(item=>mutation.targetSheetId?item.id===mutation.targetSheetId:item.kind==='chartSheet' && item.name===mutation.name);
        if (destination) sheetView?.activate(text(destination.id));
      }
      if (movedSheetCursor && !restoredSheet) {
        const created = newWorksheetSelection(mutation, sheets());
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
    pendingMutation = task.catch(() => { if (sizeEdit) sizeEdit.committed = undefined });
    if (sizeEdit) void pendingMutation.then(() => {
      if (pendingWordSize === sizeEdit) pendingWordSize = undefined;
    });
    return task;
  }
  const command = (data: Fields) => app.act(() => applyCommand(data));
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
    if (event.key==='Escape' && sheetPainter && !event.defaultPrevented && !event.isComposing) {
      setSheetPainter();
      event.preventDefault();
      event.stopPropagation();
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
    if (sheetView) {
      const pending = sheetView.commitInput();
      if (pending && !waitForNotes) app.act(() => pending);
      return pending;
    }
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
  const zoomEdits=worksheetZoomEdits();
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
  const persistDocument = async () => {
    closeWordPasteResult?.();
    await commitInput(true);
    if (document?.format === 'pdf') await pdfReader?.commitTextEdit();
    if (document?.format === 'docx') {
      await equationModes.commitAll(commands => applyCommand({ command: { kind: 'document.batch', commands } }));
    }
    await pendingMutation;
    if (sheetView?.hasDraft()) return;
    if(document?.format==='xlsx')await flushWorkbookZoom();
    const paperRange = document?.format === 'docx' ? wordPaperSelection(documentRoot) : undefined;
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
    try { saved = await app.api<View>('document.save', scope) }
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
    await load();
  };
  const save = async () => {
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
      app.saveDocumentAs(scope, { name, path: source.path }, load);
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
    if ((!event.ctrlKey && !event.metaKey) || document?.mode !== 'edit' || event.isComposing) return;
    const key = event.key.toLowerCase();
    const target = event.target instanceof Element ? event.target : undefined;
    const worksheetReady = document.format === 'xlsx' && target?.matches('.worksheet-grid[data-entry-mode="ready"] .worksheet-cell-input');
    const textInput = !worksheetReady && target?.closest('input,textarea,select,[contenteditable]');
    if (document.format === 'docx' && !event.defaultPrevented && !event.altKey && !event.shiftKey &&
      (key === 'f' || key === 'g' || key === 'h' && event.ctrlKey) && !host.querySelector('dialog[open]') &&
      (event.target instanceof Element && (documentRoot.contains(event.target) || ribbon.contains(event.target)) &&
        (!event.target.closest('input,textarea,select') || event.target.hasAttribute('data-word-paper-text')))) {
      event.preventDefault();
      event.stopPropagation();
      advancedWordSearch(key === 'h', true, key === 'g');
    } else if (document.format === 'pdf' && !event.altKey && !event.shiftKey && (key === 'f' || key==='h')) {
      event.preventDefault();
      if (key==='h') startPdfFindReplace(); else searchForm(ribbon);
    } else if (document.format === 'xlsx' && !event.altKey && !event.shiftKey && (key === 'f' || key === 'h' || (key === 'g' && !textInput))) {
      event.preventDefault();
      openSheetSearch(key === 'h',undefined,key==='g');
    } else if (document.format==='xlsx' && sheetTarget && !event.altKey && !event.shiftKey && !textInput &&
        (key==='d'||key==='r') && target?.closest('.worksheet-grid')) {
      event.preventDefault();
      if(sheetTarget.writable!==false)app.act(()=>fillSheetSelection({mode:'direction',direction:key==='d'?'down':'right'}));
    } else if (document.format === 'xlsx' && key === 'e' && !event.altKey && !event.shiftKey && !textInput) {
      event.preventDefault();
      if(!sheetView?.groupedSheets().length)showSheetSmartFill();
    } else if (document.format==='xlsx' && sheetTarget && !event.altKey && !event.shiftKey
        && target?.matches('.worksheet-grid[data-entry-mode="ready"] :is(.worksheet-cell-input,.worksheet-scroll)')
        && (key==='b' || key==='i' || key==='u')) {
      const property = key==='b' ? 'bold' : key==='i' ? 'italic' : 'underline';
      const style = sheetFontToggle(sheetTarget.style,sheetTarget.mixedStyles,property);
      const protection = obj(sheets().find(sheet=>sheet.id===sheetTarget?.sheet)?.protection);
      const edit = sheetSelectionStyle(sheetTarget,protection,style.format);
      event.preventDefault();
      if (edit) command({command:edit});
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
  let wordModeHandoff:typeof wordModeSelection;
  mode.addEventListener('blur',()=>{wordModeHandoff=undefined});
  mode.addEventListener('pointercancel',()=>{wordModeHandoff=undefined});
  async function switchDocumentMode() {
    const handoff=wordModeHandoff;
    wordModeHandoff=undefined;
    if (!document || switchingMode || tab.readOnly) return;
    switchingMode = true;
    mode.setAttribute('aria-busy', 'true');
    try {
      const unfinished = document.format === 'docx' && document.mode === 'edit' ? paperInput.discard() : undefined;
      await commitInput(true);
      if (document.format === 'pdf') await pdfReader?.commitTextEdit();
      await pendingMutation;
      if (sheetView?.hasDraft()) return;
      const edit = document.mode === 'read';
      if (!edit) { sheetSearchDialog?.close(); smartFillDialog?.close() }
      if (document.format === 'docx') {
        if (edit) wordEditAnchor = wordViewportAnchor();
        else {
          const range = wordStoryEdit?.bodyRange ?? unfinished
            ?? (handoff?.revision===document.revision ? handoff.range : undefined)
            ?? wordPaperSelection(documentRoot) ?? currentWordRange();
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
      if (document.format === 'pptx' && edit && slideEditorSelection) restoreSlideNativeSelection(slideEditorSelection);
    } finally {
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
    const selected = document?.format === 'docx' ? plainWordSelection(documentRoot, selection)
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
    const before=wordFontMetricsId(wordTypography);
    if (before===wordFontMetricsId(wordTypography,true) && !measuredDuringFontLoad) return;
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
  if(app.localRuntime)bindSheetWindow(tab,viewEvents.signal,remoteSheetChange);
  const sheetPresence = connectSheetPresence({
    signal: viewEvents.signal,
    request: (fields, leave) => app.api('document.sheetPresence', { ...scope, ...fields, windowGroup:nativeSheetGroup() }, undefined, leave),
    view: () => document?.format === 'xlsx' && sheetView && !disposed ? {
      revision: document.revision, selection: sheetView.selectionAnchor(),
      name: app.state?.account?.profile?.name ?? readWordFieldProfile().name,
    } : undefined,
    paint: peers => sheetView?.setParticipants(peers),
    changed: remoteSheetChange,
  });
  window.document.addEventListener('copy', event => {
    if (document?.format !== 'docx' || wordIndependentClipboardTarget(event.target)) return;
    if (!event.clipboardData) return;
    if (wordTarget.table && wordTarget.cellRange && event.target instanceof Node && documentRoot.contains(event.target)) {
      const cells = wordTableClipboard(documentRoot, wordTarget.table, wordTarget.cellRange);
      if (cells) {
        event.clipboardData.setData('text/plain', cells.plain);
        event.clipboardData.setData('text/html', cells.html);
        event.preventDefault();
        return;
      }
    }
    const selected = plainWordSelection(documentRoot, window.getSelection());
    if (!selected) return;
    event.clipboardData.setData('text/plain', selected);
    const html = wordClipboardMarkup(window.getSelection(), wordNodes);
    if (html) {
      // Non-editable hyperlink and image runs may be endpoints of a copy.
      const live=window.getSelection(), dom=live?.rangeCount?live.getRangeAt(0):undefined;
      const boundary=(node:Node,offset:number)=>{
        const p=(node instanceof Element?node:node.parentElement)?.closest<HTMLElement>('p[data-paragraph]');
        if(p?.dataset.paragraph&&documentRoot.contains(p))return {paragraphId:p.dataset.paragraph,offset:wordSourceOffset(p,{node,offset})};
      };
      const start=dom&&boundary(dom.startContainer,dom.startOffset),end=dom&&boundary(dom.endContainer,dom.endOffset);
      const range=start&&end?{start,end}:wordPaperSelection(documentRoot);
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
    return wordFormatSample(wordTarget.paragraph,wordTarget.start??0,wordTarget.end??0);
  }
  function wordClipboardStyles(word = obj(snapshot.word)): WordClipboardStyle[] {
    return list(obj(word.styleSheet).styles).filter(item => typeof item.id === 'string' && typeof item.name === 'string') as WordClipboardStyle[];
  }
  type ClipboardTarget = { paragraphId: string; startOffset: number; endOffset: number;
    range?: WordHistorySelection; joins?: Fields[]; plain?: string; expectedLength?:number; hasSuffix?:boolean };
  const clipboardText = (item: Fields | undefined) =>
    isWordTextEditable(list(item?.runs).map(({ href: _href, ...run }) => run));
  function wordClipboardSelection(range: WordHistorySelection | undefined = wordTarget.revisionRange &&
    { ...wordTarget.revisionRange, backward:wordTarget.backward }): ClipboardTarget | undefined {
    if (!wordEditable() || obj(snapshot.word).trackChanges === true) return;
    if (range && range.start.paragraphId !== range.end.paragraphId) {
      if (obj(obj(obj(snapshot.word).settings).documentProtection).enforcement === true) return;
      const { start, end } = range;
      const siblings = wordBodySiblings(start.paragraphId);
      const first = siblings?.findIndex(item => item.id === start.paragraphId) ?? -1;
      const last = siblings?.findIndex(item => item.id === end.paragraphId) ?? -1;
      if (!siblings || first < 0 || last <= first) return;
      const paragraphs = siblings.slice(first, last + 1);
      if (paragraphs.some(item => item.type !== 'paragraph' || !clipboardText(item))) return;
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
    if (!paragraphId || !clipboardText(block) && !wordPageStoryParagraphs.has(paragraphId) && !wordControlParagraphs.has(paragraphId)
      && !wordNoteParagraphs.has(paragraphId) && !wordTextBoxParagraphs.has(paragraphId)) return;
    const startOffset=range?.start.offset ?? wordTarget.start ?? 0;
    const endOffset=range?.end.offset ?? wordTarget.end ?? text(block?.text).length;
    if (wordRangePermission(obj(snapshot.word))?.(paragraphId,startOffset,endOffset)===false) return;
    // A single paragraph still has an anchor and a focus. Keep their
    // direction for undo before asynchronous clipboard reads can move focus.
    return { paragraphId, startOffset, endOffset, range:range ?? (wordTarget.backward
      ? { ...wordParagraphSelection(paragraphId,startOffset,endOffset), backward:true } : undefined) };
  }

  // Replacements are replayed against the original document when a paste option changes.
  async function prepareWordPaste(source: WordClipboardData, mode: WordPasteMode, selected: ClipboardTarget, styles: WordClipboardStyle[]) {
    const { paragraphId, startOffset, endOffset } = selected;
    const local = wordLocalPaste(wordParagraphSelection(paragraphId,startOffset,endOffset));
    let edits = await wordPasteCommands(source, mode, { paragraphId, startOffset, endOffset }, styles, selected.hasSuffix,
      local && !wordNoteParagraphs.has(paragraphId) ? undefined : list(obj(snapshot.word).bookmarks).map(mark=>text(mark.name)));
    // A note has a different relationship owner. The note editor applies
    // these objects on its own paragraph, in the same transaction as text.
    const attached=wordNoteParagraphs.has(paragraphId) && source.html?.includes('data-mokrew-clip=') && !edits.some(edit=>edit.kind==='word.splitAtSelection')
      ? edits.filter(edit=>edit.kind==='word.insertBookmark'||edit.kind==='word.insertImage') : [];
    if (local) edits = edits.filter(edit=>edit.kind==='word.createStyle' || edit.kind==='word.editTextSelection');
    if (!edits.length) return;
    const mutation = edits.find(edit => edit.kind === 'word.editTextSelection');
    const inserted = pasteResultText(mutation);
    const breaks = edits.filter(edit => edit.kind === 'word.splitAtSelection');
    const tailId = text(breaks.at(-1)?.newParagraphId) || paragraphId;
    const end = startOffset + (inserted?.length ?? 0) - breaks.reduce((n, edit) => n + number(edit.endOffset), 0);
    const after = mutation && wordParagraphSelection(tailId, end, end);
    if (local && mutation) {
      const box=wordTextBoxParagraphs.get(paragraphId), story=wordPageStoryParagraphs.get(paragraphId), note=wordNoteParagraphs.get(paragraphId);
      const control=wordControlParagraphs.get(paragraphId);
      if (story || note) mutation.expectedLength=selected.expectedLength;
      if (box) Object.assign(mutation,{kind:'word.editTextBoxParagraph',drawingId:box.drawingId,paragraphIndex:box.index});
      else if (story) Object.assign(mutation,story.target,{kind:'word.editPageStory',action:'editRange',paragraph:story.index});
      else if (note) Object.assign(mutation,note,{kind:'word.editNoteRange'},attached.length ? {attached} : {});
      else if (control?.type==='rich-text') {
        const range={startOffset,endOffset,text:inserted,runs:mutation.runs,styleMode:mutation.styleMode};
        edits=edits.map(edit=>edit===mutation?{kind:'word.updateContentControl',contentControlId:control.contentControlId,range}:edit);
      }
    }
    const commands = [...(selected.joins ?? []), ...edits];
    const native = commands.length === 1 ? commands[0]! : { kind: 'document.batch', commands };
    return { native, after, end, tailId, options: Boolean(source.html && inserted && !source.images?.length) };
  }
  async function pasteWord(mode: WordPasteMode, clipboard?: WordClipboardData, selected: ClipboardTarget | undefined = wordClipboardSelection(),
    before?: WordHistorySelection): Promise<void> {
    if (!selected) return;
    const revision = document?.revision;
    let source = clipboard ?? await readWordClipboard(mode);
    if (revision !== document?.revision) return;
    const localRange = wordParagraphSelection(selected.paragraphId, selected.startOffset, selected.endOffset);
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
    const result = await prepareWordPaste(source, mode, selected, styles);
    if (!result || revision !== document?.revision) return;
    const { native, end, after, tailId } = result;
    const place = before ?? selected.range ?? localRange;
    const pasteId = result.options ? crypto.randomUUID() : undefined;
    const interaction = paperInteraction;
    await applyCommand({ command: pasteId ? { ...native, wordPasteId: pasteId } : native },
      undefined, { before: place, after });
    if (pasteId && after && document && document.revision !== revision && interaction === paperInteraction) {
      showWordPasteResult({ pasteId, mode, revision: document.revision, source, selected, styles, place, end, tailId });
    }
  }
  function pasteResultText(edit?: Fields): string | undefined {
    if (edit) return Array.isArray(edit.runs) ? list(edit.runs).map(run => text(run.text)).join('') : text(edit.text);
  }
  function showWordPasteResult(paste: { pasteId: string; mode: WordPasteMode; revision: number; source: WordClipboardData;
    selected: ClipboardTarget; styles: WordClipboardStyle[]; place: WordHistorySelection; end: number; tailId: string }): void {
    const label = local(['粘贴选项', 'Paste options']);
    const toolbar = element('div', 'word-paste-result');
    toolbar.append(button(label, event => {
      const at = (event.currentTarget as HTMLButtonElement).getBoundingClientRect();
      const items = [
        ['source', ['保留源格式', 'Keep source formatting']],
        ['destination', ['匹配目标格式', 'Match destination formatting']],
        ['plain', ['仅保留文本', 'Keep text only']],
      ] as const;
      app.popups.menu(at, items.map(([mode, title]) => ({ label: local(title), checked: paste.mode === mode, disabled: paste.mode === mode,
        run: () => app.act(async () => {
          if (document?.revision !== paste.revision || !wordEditable()) return;
          const result = await prepareWordPaste(paste.source, mode, paste.selected, paste.styles);
          if (!result?.after || document?.revision !== paste.revision) return;
          const { native, after, end, tailId } = result;
          await applyCommand({ command: { ...native, wordPasteId: paste.pasteId }, replaceWordPaste: true },
            undefined, { before: paste.place, after });
          if (document && document.revision !== paste.revision) showWordPasteResult({ ...paste, mode, end, tailId, revision: document.revision });
        }),
      })));
    }, 'clipboard-paste'));
    toolbar.addEventListener('pointerdown', event => event.preventDefault());
    const anchor = () => {
      if (!wordEditable() || document?.revision !== paste.revision) return undefined;
      const id = CSS.escape(paste.tailId);
      const candidates = [...documentRoot.querySelectorAll<HTMLElement>('[data-paragraph=' + id + ']')]
        .filter(node => paste.end >= wordFragmentStart(node) && paste.end <= wordFragmentEnd(node));
      for (const node of candidates) {
        const at = wordTextPoint(node, paste.end);
        const range = window.document.createRange();
        range.setStart(at.node, at.offset);
        range.collapse(true);
        const bounds = range.getClientRects()[0];
        const visible = bounds && visibleWordAnchor(bounds);
        if (visible) return visible;
      }
    };
    if (anchor()) closeWordPasteResult = app.popups.toolbar(anchor, toolbar, () => { closeWordPasteResult = undefined });
  }
  function wordLocalPaste(range: WordHistorySelection): boolean {
    const id = range.start.paragraphId;
    return id === range.end.paragraphId
      && (wordTextBoxParagraphs.has(id) || wordControlParagraphs.has(id) || wordPageStoryParagraphs.has(id) || wordNoteParagraphs.has(id));
  }
  async function wordPasteSpecial(anchor: HTMLElement, modes = false, captured?: WordQuickSelection, point?: DOMRect): Promise<void> {
    const at = wordClipboardSelection(captured?.range), revision = document?.revision, rect = point ?? anchor.getBoundingClientRect();
    if (!at) return;
    const range = captured?.range ?? at.range ?? currentWordRange() ?? wordParagraphSelection(at.paragraphId, at.startOffset, at.endOffset);
    const id = document?.id;
    const valid = () => !disposed && wordEditable() && document?.id === id && document?.revision === revision;
    let chosen = false;
    const restore = () => queueMicrotask(() => {
      if (valid() && !chosen && host.isConnected && !host.closest('[hidden]')) placeWordRange?.(range, true);
    });
    const data = await readWordClipboard('source').catch(error => { restore(); throw error });
    if (!valid()) return;
    const control = wordControlParagraphs.get(at.paragraphId);
    const rich = !!data.html && (!control || control.type === 'rich-text');
    const formatted = { plain:data.plain, html:data.html };
    const plain = { plain:data.plain };
    const images = wordLocalPaste(range) ? [] : (data.images ?? []).filter(blob => blob.size && blob.size <= 10_000_000);
    const apply = (mode: WordPasteMode, value: WordClipboardData) => {
      if (!valid()) return;
      chosen = true;
      app.act(() => pasteWord(mode, value, at, range));
    };
    const formats: MenuAction[] = [];
    const add = (title: Caption, mode: WordPasteMode, value: WordClipboardData) =>
      formats.push({ label:local(title), run:() => apply(mode, value) });
    if (rich) {
      add(['带格式文本（HTML）','Formatted text (HTML)'], 'source', formatted);
      add(['匹配目标格式','Match destination formatting'], 'destination', formatted);
    }
    if (data.plain) add(['无格式文本','Unformatted text'], 'plain', plain);
    for (const image of images) add(['图片 · ' + image.type,'Picture · ' + image.type], 'source', { plain:'', images:[image] });
    const empty = local(['剪贴板中没有此处可用的内容。','No compatible clipboard data is available.']);
    const special = () => {
      if (formats.length) app.popups.menu(rect, formats, { onClose:restore });
      else { restore(); app.alert(empty) }
    };
    if (!modes) return special();

    // Read and parse just once. A hover never attaches clipboard markup to
    // the live document or dispatches an edit, and a click uses this snapshot.
    const edits = rich ? await wordPasteCommands(formatted, 'source', at, wordClipboardStyles()) : [];
    if (!valid() || !anchor.isConnected || (!captured && window.document.activeElement !== anchor)) return;
    const runs = list(edits.find(edit => edit.kind === 'word.editTextSelection')?.runs);
    const preview = element('div', 'word-paste-preview');
    const title = element('div', 'menu-label');
    const sample = element('div');
    sample.dataset.pasteSample = '';
    sample.hidden = !formats.length;
    preview.setAttribute('role', 'status');
    preview.append(title, sample);
    const reset = () => {
      delete preview.dataset.mode;
      title.textContent = formats.length ? local(['粘贴预览','Paste preview']) : empty;
      sample.replaceChildren();
    };
    reset();
    let blobUrl: string | undefined;
    const items: MenuAction[] = [], hints: string[] = [];
    const option = (caption: Caption, glyph: string, description: Caption, mode: WordPasteMode, value?: WordClipboardData) => {
      const label = local(caption);
      const hint = value ? local(description) : local(['当前内容不支持此格式。','This format is unavailable.']);
      hints.push(hint);
      items.push({ label, icon:value && !value.images && mode === defaultWordPaste() ? 'check' : glyph,
        disabled:!value, disabledReason:hint, run:() => { if (value) apply(mode, value) },
        preview:active => {
          reset();
          if (!active || !value) return;
          preview.dataset.mode = label;
          title.textContent = hint;
          const image = value.images?.[0];
          if (image) {
            const thumbnail = element('img');
            thumbnail.alt = label;
            thumbnail.src = blobUrl ??= URL.createObjectURL(image);
            sample.append(thumbnail);
          } else if (mode === 'plain' || !runs.length) {
            sample.append(element('span', '', data.plain.slice(0, 180)));
          } else {
            let remaining = 180;
            for (const run of runs) {
              const span = element('span', '', text(run.text).slice(0, remaining));
              const format = obj(run.format);
              if (format.bold) span.style.fontWeight = 'bold';
              if (format.italic) span.style.fontStyle = 'italic';
              if (format.underlineStyle) span.style.textDecoration = 'underline';
              if (mode === 'source') {
                if (/^[0-9a-f]{6}$/iu.test(text(format.color))) span.style.color = '#' + text(format.color);
                if (format.fontFamily) span.style.fontFamily = text(format.fontFamily);
                if (format.fontSize) span.style.fontSize = Math.min(22, number(format.fontSize)) + 'pt';
              }
              sample.append(span);
              remaining -= span.textContent?.length ?? 0;
              if (!remaining) break;
            }
          }
        },
      });
    };
    const picture = images.length ? { plain:'', images } : undefined;
    if (picture && !rich && !data.plain) {
      option(['保留源格式','Keep source formatting'], 'image', ['按图片粘贴','Paste as picture'], 'source', picture);
    } else {
      option(['保留源格式','Keep source formatting'], 'clipboard-paste', ['保留原文字格式','Keep original text formatting'], 'source', rich ? formatted : undefined);
      if (picture) option(['图片','Picture'], 'image', ['按图片粘贴','Paste as picture'], 'source', picture);
    }
    option(['匹配目标格式','Match destination formatting'], 'paintbrush', ['采用目标字体，保留强调','Use destination font and keep emphasis'], 'destination', rich ? formatted : data.plain ? plain : undefined);
    option(['仅保留文本','Keep text only'], 'type', ['仅粘贴文字和换行','Paste text and line breaks only'], 'plain', data.plain ? plain : undefined);
    hints.push(formats.length ? local(['列出可用的粘贴格式','List available paste formats']) : empty);
    items.push({ label:local(['选择性粘贴','Paste special']), icon:'clipboard-list', separated:true,
      disabled:!formats.length, disabledReason:empty, run:special });
    if (!captured) {
      const defaults = [
        ['source',['保留源格式','Keep source formatting']],
        ['destination',['匹配目标格式','Match destination formatting']],
        ['plain',['仅保留文本','Keep text only']],
      ] as const;
      hints.push(local(['设置粘贴主按钮的默认方式','Set the default for the Paste button']));
      items.push({label:local(['设置默认粘贴…','Set default paste…']),icon:'settings',run:()=>{
        if (!valid()) return;
        app.popups.menu(rect, defaults.map(([mode,title])=>({
          label:local(title),checked:mode===defaultWordPaste(),run:()=>{
            if (valid()) localStorage.setItem(wordPasteKey,mode);
          },
        })),{onClose:restore});
      }});
    }
    // Opening a menu replaces the selection toolbar, including its trigger.
    app.popups.menu(captured ? rect : anchor, items, { toolbar:preview, onClose:() => {
      if (blobUrl) URL.revokeObjectURL(blobUrl);
      if (captured) restore();
    } });
    anchor.setAttribute('aria-haspopup', 'menu');
    preview.parentElement?.querySelectorAll<HTMLElement>('[role=menuitem]').forEach((item, index) => {
      item.title = hints[index]!;
      item.setAttribute('aria-description', hints[index]!);
    });
  }
  function wordTransferHtml(html:string,range?:WordHistorySelection){
    const revision=document?.revision,source=document?.id;
    return rememberWordFragment(html,range ? async()=>{
      const result=await get({view:'word-clipboard-fragment',range});
      if(result.document.id===source&&result.document.revision===revision)return result.content.fragment;
    }:undefined);
  }
  async function copyWordText(plain: string, html: string, range?:WordHistorySelection): Promise<void> {
    html=wordTransferHtml(html,range);
    if (html) await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([plain], { type: 'text/plain' }),
      'text/html': new Blob([html], { type: 'text/html' }) })]);
    else await navigator.clipboard.writeText(plain);
  }
  async function deleteWordSelection(selected: ClipboardTarget, before?: WordHistorySelection, keepEmptyFormat = false) {
    const { paragraphId, startOffset, endOffset } = selected;
    const control = wordControlParagraphs.get(paragraphId);
    const edit = control ? {kind:'word.updateContentControl',contentControlId:control.contentControlId,range:{startOffset,endOffset,text:''}}
      : { kind: 'word.editTextSelection', paragraphId, startOffset, endOffset, text: '', keepEmptyFormat,
        expectedLength:wordNoteParagraphs.has(paragraphId)||wordPageStoryParagraphs.has(paragraphId) ? text(wordNodes.get(paragraphId)?.text).length : undefined };
    const change = selected.joins ? { kind: 'document.batch', commands: [...selected.joins, edit] } : edit;
    await applyCommand({ command: change }, undefined, {
      before: before ?? selected.range ?? wordParagraphSelection(paragraphId, startOffset, endOffset),
      after: wordParagraphSelection(paragraphId, startOffset, startOffset),
    });
  }
  async function cutWord(selected: ClipboardTarget | undefined = wordClipboardSelection(), copied?: { plain: string; html: string }, before?: WordHistorySelection): Promise<void> {
    if (!selected || !selected.joins && selected.startOffset === selected.endOffset) return;
    const revision = document?.revision;
    const documentId = document?.id;
    await copyWordText(copied?.plain ?? selected.plain ?? text(wordTarget.paragraph?.text).slice(selected.startOffset, selected.endOffset),
      copied?.html ?? wordClipboardMarkup(window.getSelection(), wordNodes),before??selected.range);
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
    const plain = plainWordSelection(documentRoot, live);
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
    const html = wordClipboardMarkup(live, wordNodes);
    app.act(() => cutWord(selected, { plain: selected.plain ?? plain, html }, selected.range));
  }, { signal: viewEvents.signal });
  documentRoot.addEventListener('paste', event => {
    if (document?.format !== 'docx' || document.mode !== 'edit' || !event.clipboardData
      || wordIndependentClipboardTarget(event.target)) return;
    const range = wordPaperSelection(documentRoot);
    const input = wordClipboardEvent(event.clipboardData);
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

  const local = (caption: Caption) => officeLabel(app, caption);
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
    return wordProofingLocale(wordTarget.paragraph, wordTarget.start ?? 0, defaultWordLocale());
  }
  function scanWordSpelling(anchor: HTMLElement): void {
    if (document?.format !== 'docx' || !wordEditable() || paperInput.composing
      || obj(obj(obj(snapshot.word).settings).documentProtection).enforcement || !window.mokrew?.checkSpelling) return;
    const previous = currentWordRange();
    const revision = document.revision;
    const valid = () => !disposed && wordEditable() && document?.revision === revision;
    openWordSpelling(app, anchor, obj(snapshot.word), ignored, () => wordSpelling?.refresh(), valid,
      target => placeWordRange?.(wordParagraphSelection(target.paragraphId,target.start,target.end),true),
      async (matches, replacement) => {
        if (!valid() || !matches.length) return;
        const first=matches[0]!;
        const before=wordParagraphSelection(first.paragraphId,first.start,first.end);
        const after=wordParagraphSelection(first.paragraphId,first.start,first.start+replacement.length);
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
    const candidate = wordProofingRange(text(wordTarget.paragraph?.text), range.startOffset, range.endOffset);
    return candidate ? { paragraphId: range.paragraphId, ...candidate } : undefined;
  }
  // The dictionary result belongs to the displayed revision. Keep an
  // ownership flag only while this exact, non-nested menu is open.
  let wordSuggestionsOpen = false;
  async function showWordSuggestions(anchor: HTMLElement): Promise<void> {
    const candidate = wordSuggestionTarget();
    if (!candidate) return;
    const language = wordProofingLanguage(wordProofingLocale(wordTarget.paragraph, candidate.start, defaultWordLocale()));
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
      { label:local(['自动更正','AutoCorrect'])+' · '+language,run:()=>openWordAutoCorrect(app,anchor,language) },
    ],{ caption:candidate.word+' · '+language, onClose:()=>{wordSuggestionsOpen=false} });
    wordSuggestionsOpen=true;
  }
  function replaceWordSuggestion(candidate: { paragraphId: string; start: number; end: number; word: string }, replacement: string) {
    const before = wordParagraphSelection(candidate.paragraphId, candidate.start, candidate.end);
    const after = wordParagraphSelection(candidate.paragraphId, candidate.start, candidate.start + replacement.length);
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
    const current = selectedWordLocale();
    wordLanguage.hidden = document?.format !== 'docx';
    const range=wordTarget.revisionRange;
    wordLanguage.disabled = !wordEditable() || !text(wordTarget.paragraph?.text)
      || !!range&&range.start.paragraphId!==range.end.paragraphId;
    wordLanguage.textContent = current || local(['校对语言', 'Proofing language']);
  }
  const officeFontWarnings = (): string[] => document?.format === 'docx' ? missingWordFonts(wordTypography)
    : document?.format === 'pptx' ? [...(slideTypography?.substitutions ?? [])]
      .map(([name, replacement]) => name + ' · ' + local(['已替换为 ', 'Substituted with ']) + replacement) : [];
  const wordFontWarning = button(local(['缺失字体','Missing fonts']), event => {
    app.popups.menu(event.currentTarget as HTMLElement, officeFontWarnings().map(name => {
      const target = document?.format === 'docx' ? documentRoot.querySelector<HTMLElement>(
        '[data-word-declared-font="' + CSS.escape(name) + '" i]') : undefined;
      return {
        label: target ? name + ' → ' + wordFontReplacement(name, wordTypography) : name, disabled: !target,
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
  const wordSignatureStatus = (signature: Fields): string => signature.status === 'integrity-valid'
    ? local(['签名完整性通过，证书未验证', 'Signature integrity verified, certificate unverified'])
    : signature.status === 'invalid'
      ? local(['签名失效', 'Invalid signature'])
      : local(['签名状态无法验证', 'Signature status unavailable']);
  function saveCurrentAs(): void {
    app.act(async () => {
      await commitInput(true);
      if (document?.format === 'pdf') await pdfReader?.commitTextEdit();
      if (document?.format === 'docx') {
        await equationModes.commitAll(commands => applyCommand({ command: { kind: 'document.batch', commands } }));
      }
      await pendingMutation;
      if (document) app.saveDocumentAs(scope, document, load,
        document.format === 'docx' ? text(obj(snapshot.wordPackage).expectedExtension) : undefined);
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
      case 'image': app.act(() => printSpreadsheet(action === 'pdf' ? 'pdf' : 'png')); break;
    }
  }
  function wordFileReturn() {
    const range = currentWordRange(), revision = document?.revision;
    return () => {
      if (range && !disposed && wordEditable() && document?.revision === revision) placeWordRange?.(range, true);
    };
  }
  async function openLocalWordDocument(path: string) {
    await commitInput(true);
    await pendingMutation;
    if (disposed) return;
    await app.openPath(path, tab.workspaceId, undefined, tab);
    if (app.activeEditorFile()?.localFile === path) rememberWordDocument(app, tab.workspaceId, path);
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
    openWordDocument(app, tab.workspaceId, openLocalWordDocument, wordFileReturn());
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
  const wordDetails = (page: 'protection' | 'properties') => wordSourceAction((source, signal) =>
    openWordFileDetails(app, source, snapshot, signal, page, encryptCopy, source.mode === 'edit'
      ? () => ribbon.querySelector<HTMLButtonElement>('[data-office-tab="review"]')?.click() : undefined));
  const wordVersions = (page: WordVersionPage) => wordSourceAction((source, signal) =>
    openOfficeFileVersions(app, scope, source, signal, openWordVersionCopy, 'docx', showWordDiskComparison, page));
  function fileCommands():WordFileAction[] {
    if(!document)return [];
    const item = document;
    const wordSeal = item.format === 'docx' ? list(obj(snapshot.wordPackage).signatures) : [];
    return [
      ...(wordSeal.length ? [{
        label: local(['原始签名', 'Original signature']) + ' · ' + wordSeal.map(wordSignatureStatus).join(' · '),
        icon: 'shield-check', disabled: true, disabledReason: local(['原始签名仅供查看', 'The original signature is read-only']), run: () => undefined,
      }] : []),
      ...(item.format==='docx' ? [{
        fileCommand: 'new' as const, label:local(['新建…','New…']),icon:'file-plus',run:newWordDraft,children:[wordTemplateChoice()],
      },{
        fileCommand: 'open' as const, label:local(['打开','Open']), icon:'folder-open', run:chooseLocalWordDocument,
      }]:[]),
      { fileCommand: 'save' as const, label: app.tr('save'), icon: 'save', run: () => quickSave.click() },
      { fileCommand: 'saveAs' as const, label: app.tr('saveAs'), icon: 'save-all', run: saveCurrentAs },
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
            openWordConformanceDialog(app, scope, document, family, request.signal, openWordVersionCopy);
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
          if (document && request) openWordDocumentInspection(app, scope, document.name, request.signal, wordReview.caption,
            wordEditable() ? native => applyCommand({ command: native }) : undefined);
        }),
      }, {
        label: local(['自定义属性', 'Custom properties']), icon: 'list-plus', disabled: !wordEditable(),
        disabledReason: local(['进入编辑模式后可修改属性', 'Enter edit mode to edit properties']), run: () => app.act(async () => {
          commitInput();
          await pendingMutation;
          if (document && request) openOfficeCustomProperties(app, document.name, list(obj(obj(snapshot.wordPackage).properties).custom),
            request.signal, native => applyCommand({ command: native }), 'word.setCustomProperty');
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
      ...(item.format==='docx'?[{fileCommand: 'print' as const, label:local(['打印','Print']),icon:'printer',run:()=>app.act(()=>printWordDocument(undefined, 'print'))}]:[]),
      { fileCommand: 'preview' as const, label: app.tr('printPreview'), icon: 'printer', separated: true, run: () => {
        if (item.format === 'xlsx') { sheetView?.print(); officeRibbon.activate('view') }
        else app.act(() => printDocument());
      } },
      ...(item.format === 'docx' ? [] : [{ label: local(['打印', 'Print']), icon: 'printer', run: () => item.format === 'xlsx' ? printSheet.click() : app.act(printDocument) }]),
      ...(item.format === 'xlsx' ? [{ label: local(['打印设置', 'Print settings']), icon: 'settings-2',
        run: () => app.act(printDocument) }] : []),
      { fileCommand: 'download' as const, label: local(['下载原格式', 'Download in original format']), icon: 'download', run: () => download.click() },
      ...(item.format === 'pdf' ? [{ label: local(['导出全文纯文本', 'Export full text']), icon: 'file-text', run: () => app.act(() => exportPdf('text')) }] : []),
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
      openWordFileMenu(app, anchor, actions, wordRecentDocuments(app, tab.workspaceId),
        path => app.act(() => openLocalWordDocument(path)), wordFileReturn(), () => app.act(() => printWordDocument(undefined, 'manual')),
        /^\.do[ct][xm]$/iu.test(extension)?extension:/\.do[ct][xm]$/iu.exec(item.name)?.[0]??'.docx');
      return;
    }
    if (item.format !== 'xlsx') { app.popups.menu(anchor, actions); return }
    actions.splice(2, 0,
      { label: local(['输出为 PDF', 'Export PDF']), icon: 'file-down', separated: true, run: () => sheetFileAction('pdf') },
      { label: local(['输出为图片', 'Export image']), icon: 'image', run: () => sheetFileAction('image') });
    showSheetFiles(app, tab, anchor, [...actions, {
        label: local(['表格偏好设置', 'Spreadsheet preferences']), icon: 'settings', run: () => app.act(async () => {
          await commitInput(true);
          await pendingMutation;
          if (disposed || document?.format !== 'xlsx' || sheetView?.hasDraft()) return;
          const revision = document.revision;
          openSheetPreferences(tools, {
            target: sheetTarget, calculation: obj(obj(snapshot.workbook).calculation), signal: viewEvents.signal,
            valid: () => !disposed && document?.revision === revision, versions: () => sheetFileAction('versions'),
          });
        }),
      }, {
        label: local(['拆分与合并', 'Split and combine']), icon: 'combine', separated: true, disabled: !sheetTarget,
        run: () => {
          const locked = obj(obj(snapshot.workbook).protection).lockStructure === true;
          const books = workbookTools(tools, view.localData, sheets(), () => sheetTarget, locked);
          app.popups.menu(anchor, books.outputs(anchor));
        },
      }, {
        label: local(['备份与恢复', 'Backup and recovery']), icon: 'history',
        run: () => app.popups.menu(anchor, [
          { label: local(['本机备份', 'Local backups']), icon: 'archive-restore', run: () => sheetFileAction('versions') },
        ]),
      }, {
        ...sheetCompatibleCopy(tools, async fields => (await get(fields, request?.signal)).content),
        icon: 'copy',
      }, {
        ...sheetCompressCopy(tools, async fields => (await get(fields, request?.signal)).content),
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
          if (document && request) openWorkbookPackageInspection(app,scope,document.name,viewEvents.signal,document.mode !== 'edit' ? undefined : {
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
          if (document && request) openWorkbookSourceCompatibility(app, scope, document.name, request.signal);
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
  const paperPen=bindWordPen(documentRoot,ribbon,viewEvents.signal,()=>wordEditable() && !obj(snapshot.word).trackChanges,
    () => officeRibbon.activate('review',true), command=>app.act(()=>tools.dispatch(command)));
  const printSheet = button(local(['打印', 'Print']), () => app.act(()=>outputSheet('print','sheet')), 'printer');
  const quickPdf=button(local(['导出 PDF','Export PDF']),event=>{
    app.form(event.currentTarget as HTMLElement,[
      {id:'scope',value:'sheet',label:local(['导出范围','Export range']),options:[
        {value:'sheet',label:local(['当前工作表','Active sheet'])},
        {value:'workbook',label:local(['整个工作簿','Entire workbook'])},
        ...(sheetTarget?[{value:'selection',label:local(['所选区域','Selection'])}]:[]),
      ]},
      {id:'pages',label:local(['页码（留空导出全部，例 1,3-5）','Pages (blank for all, e.g. 1,3-5)'])},
    ],v=>outputSheet('pdf',v.scope??'sheet',v.pages),local(['导出','Export']));
  },'file-down');
  const previewSheet = button(app.tr('printPreview'), () => {
    sheetView?.print();
    officeRibbon.activate('view');
  }, 'file-search');
  const newSheetFile = button(local(['新建', 'New']), () => newWorkbook(app, tab), 'file-plus');
  const openSheetFile = button(local(['打开', 'Open']), () => chooseWorkbook(app, tab), 'folder-open');
  const directPrint = button(local(['直接打印', 'Quick print']), () => printSheet.click(), 'printer-check');
  const manualDuplex = button(local(['手动双面打印', 'Manual duplex printing']), event => {
    app.form(event.currentTarget as HTMLElement, [{ id: 'parity', label: local(['当前工作表页码', 'Active worksheet pages']),
      value: 'odd', options: [
        { value: 'odd', label: local(['第一遍 · 打印奇数页', 'First pass · Odd pages']) },
        { value: 'even', label: local(['翻面后 · 打印偶数页', 'After turning paper · Even pages']) },
      ] }], values => outputSheet('print', 'sheet', '', values.parity === 'even' ? 'even' : 'odd'), local(['打印', 'Print']));
  }, 'files');
  const officeRibbon = createOfficeRibbon(app, ribbon, app.storage(':office-ribbon:' + id), fileMenu, [quickSave, undo, redo],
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
        ['pdf', quickPdf, true], ['print', printSheet, true], ['preview', previewSheet, true],
        ['direct', directPrint, false], ['duplex', manualDuplex, false], ['undo', undo, true], ['redo', redo, true],
      ], () => sheetView?.focus());
  function showWordShortcuts(){
    const root=documentRoot.ownerDocument;
    const restore=wordPaperSelection(documentRoot)??visibleWordTextRange();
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
  function systemWordCommands():WordMenuEntry[] {
    if(!document||document.format!=='docx')return [];
    const files=local(['文件','File']),edit=local(['编辑','Edit']);
    const undoable=document.mode==='edit'&&document.canUndo;
    const redoable=document.mode==='edit'&&document.canRedo;
    const entries:WordMenuEntry[]=[
      ...fileCommands().filter(action=>action.fileCommand||action.icon==='info').map(action=>({...action,section:files})),
      {...wordTemplateChoice(),section:files},
      ...app.wordFileCommands(tab).map(action=>({...action,section:files})),
      {section:files,label:local(['设置…','Settings…']),run:()=>app.openWordSettings()},
      {section:local(['帮助','Help']),label:local(['查找命令','Find command']),run:()=>{
        host.querySelector<HTMLButtonElement>('.office-command-launcher')?.click();
      }},
      {section:local(['帮助','Help']),label:local(['快捷键操作','Keyboard shortcuts']),run:showWordShortcuts},
      {section:edit,label:undoable?app.tr('undo'):local(['无法撤销','Cannot undo']),disabled:!undoable,run:()=>undo.click()},
      {section:edit,label:redoable?app.tr('redo'):local(['无法重做','Cannot redo']),disabled:!redoable,run:()=>redo.click()},
    ];
    if(document.mode==='edit')entries.push(...officeRibbon.wordMenuCommands());
    const keys=new Set<string>();
    return entries.filter(e=>{
      const key=JSON.stringify([e.section,e.group,e.label]);
      if(!e.label||keys.has(key))return false;
      keys.add(key);return true;
    });
  }
  let scheduleWordMenu:(()=>void)|undefined;
  function publishWordCommands(){
    scheduleWordMenu??=wordNativeMenu(viewEvents.signal,()=>!disposed&&host.isConnected&&document?.format==='docx'&&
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
  const tools = new OfficeTools(app, native => {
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
      const offset=native.kind==='word.insertSymbol'?number(native.offset)+1:number(native.startOffset)
        +(typeof placeCaretAfter==='number'?placeCaretAfter:text(native.text).length);
      return applyCommand({command},undefined,{after:wordParagraphSelection(text(native.paragraphId),offset,offset)});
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
      const firstParagraphId = newWordParagraphId();
      const table = { ...insert, firstParagraphId, ...(source && offset === 0 && length ? { position: 'before' } : {}) };
      const split = source && offset > 0 && offset < length
        ? { kind: 'word.splitAtSelection', paragraphId, startOffset: offset, endOffset: offset, newParagraphId: newWordParagraphId() }
        : undefined;
      return applyCommand({ command: split ? { kind: 'document.batch', commands: [split, table] } : table },
        undefined, { after: wordParagraphSelection(firstParagraphId, 0, 0) }).then(()=>{
          if(!disposed && wordEditable() && wordTarget.paragraph?.id===firstParagraphId && wordTarget.table)
            officeRibbon.activate('table');
        });
    }
    if (native.kind === 'presentation.formatTextRange' || native.kind === 'presentation.clearTextFormatting') commitInput();
    return applyCommand({ command: native });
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
    const closingWordInspector = area === 'properties' && document?.format === 'docx' && show(area);
    const reflowHidden = area==='marks' && document?.format==='docx' && wordEditable()
      && !!documentRoot.querySelector('[data-word-hidden-run]');
    if (reflowHidden && paperInput.composing) return;
    let wordRange = closingWordInspector || reflowHidden ? currentWordRange() : undefined;
    if (closingWordInspector && wordObjectInspector) {
      grouping.clear();
      inspector.replaceChildren();
      if (!wordRange && wordTarget.paragraph?.id) {
        const id=text(wordTarget.paragraph.id);
        wordRange=wordParagraphSelection(id,0,0);
      }
    }
    if (closingWordInspector) wordObjectInspector = false;
    const restoreSheetFocus = area==='properties' && document?.format==='xlsx' && !properties.hidden;
    if (restoreSheetFocus) rememberSheetPropertyGroups();
    display[area] = !show(area);
    if (area === 'navigation' && document?.format === 'docx' && wordNavMode === 'find') {
      if (display[area]) refreshNavFind?.();
      else if (!wordSearchDialog?.open) dismissWordSearch();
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
    if (wordRange) placeWordRange?.(wordRange, true);
    if (restoreSheetFocus) sheetView?.restoreObjectFocus();
  }
  function sideTitle(caption: Caption, area: 'navigation' | 'properties'): HTMLElement {
    const title = element('div', 'office-side-title');
    title.append(element('span', '', local(caption)), button(local(['关闭窗格', 'Close pane']), () => toggle(area), 'x'));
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
  const propertiesTitle = sideTitle(['属性', 'Properties'], 'properties');
  const slidePropertyContext = element('span', 'slide-property-context');
  slidePropertyContext.hidden = true;
  propertiesTitle.insertBefore(slidePropertyContext, propertiesTitle.lastElementChild);
  let wordPropertiesCollapsed = false;
  const foldWordProperties = button(local(['折叠属性窗格', 'Collapse properties pane']), () => {
    const range = currentWordRange();
    wordPropertiesCollapsed = !wordPropertiesCollapsed;
    syncDisplay();
    if (range) placeWordRange?.(range, false);
  }, 'chevron-down', 'word-properties-fold');
  foldWordProperties.hidden = true;
  inspector.id = 'office-properties-' + crypto.randomUUID();
  foldWordProperties.setAttribute('aria-controls', inspector.id);
  propertiesTitle.insertBefore(foldWordProperties, propertiesTitle.lastElementChild);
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
    const range=currentWordRange()??writing?.range;
    if (range) placeWordRange?.(range,false);
    else documentRoot.focus({preventScroll:true});
  }
  function beginWriting() {
    if (writing) {endWriting();return}
    if (document?.format!=='docx'||!wordEditable()) return;
    writing={scrollTop:documentRoot.scrollTop,scrollLeft:documentRoot.scrollLeft,ribbon:officeRibbon.snapshot(),range:currentWordRange()};
    host.dataset.wordWriting='paper';
    writingExit.hidden=tempRibbon.hidden=false;
    requestAnimationFrame(focusWritingCaret);
  }
  function toggleWritingRibbon() {
    if (!writing) return;
    const reveal=host.dataset.wordWriting==='paper';
    host.dataset.wordWriting=reveal?'ribbon':'paper';
    if (reveal) officeRibbon.activate('home');
    tempRibbon.setAttribute('aria-pressed',String(reveal));
    requestAnimationFrame(focusWritingCaret);
  }
  function endWriting() {
    if (!writing) return;
    const prior=writing;
    delete host.dataset.wordWriting;
    writingExit.hidden=tempRibbon.hidden=true;
    tempRibbon.removeAttribute('aria-pressed');
    writing=undefined;
    officeRibbon.restore(prior.ribbon);
    requestAnimationFrame(()=>{
      if (disposed || writing) return;
      if (wordEditable()) {
        const target=currentWordRange()??prior.range;
        if (target) placeWordRange?.(target,false);
        else documentRoot.focus({preventScroll:true});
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
    wordLayoutProfile = wordLayoutProfile===docxLayoutProfiles.standard ? docxLayoutProfiles.desktop : docxLayoutProfiles.standard;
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
    const edit = document?.mode === 'edit';
    const masterView = edit && document?.format === 'pptx' && slideMasterSelection;
    const closeNavigation = navigationTitle.querySelector('button');
    if (closeNavigation) closeNavigation.hidden = Boolean(masterView);
    const layers = document?.format === 'pdf' && pdfReadNavigation === 'layers' && list(obj(snapshot.optionalContent).groups).length > 0;
    workspace.toggleAttribute('data-word-nav-right',document?.format==='docx' && wordNavSide==='right');
    navigation.hidden = edit ? (!show('navigation') && !layers && !masterView) || document?.format === 'xlsx'
      : document?.format === 'docx' || document?.format === 'pptx' ? !show('navigation') : document?.format !== 'pdf' || !pdfReadNavigation;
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
    if (document?.format === 'docx') workspace.dataset.wordPaperTone = wordPaperTone ? 'warm' : 'original';
    else delete workspace.dataset.wordPaperTone;
    wordCommentsButton.setAttribute('aria-pressed', String(wordComments.open));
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
    const wordProperties = document?.format === 'docx';
    const foldedProperties = wordProperties && wordPropertiesCollapsed;
    properties.toggleAttribute('data-word-properties-collapsed', foldedProperties);
    inspector.hidden = foldedProperties;
    foldWordProperties.hidden = !wordProperties;
    if (wordProperties) {
      const caption = local(foldedProperties ? ['展开属性窗格', 'Expand properties pane'] : ['折叠属性窗格', 'Collapse properties pane']);
      foldWordProperties.setAttribute('aria-label', caption);
      foldWordProperties.title = caption;
      foldWordProperties.setAttribute('aria-expanded', String(!foldedProperties));
    }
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
    workspace.dataset.marks = String(edit && document?.format !== 'docx' && show('marks'));
    refreshWordFormattingMarks?.();
    notes.hidden = document?.format !== 'pptx' || Boolean(masterView) || !show('notes');
    slideNavigation.setAttribute('aria-pressed', String(document?.format === 'pptx' && !navigation.hidden));
    slideNotesButton.setAttribute('aria-pressed', String(!notes.hidden));
    slideNotesButton.setAttribute('aria-expanded', String(!notes.hidden));
    slideReviewButton.setAttribute('aria-pressed', String(Boolean(slideReview && !properties.hidden)));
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

  function chooseFile(caption: Caption, _anchor: HTMLElement, extensions: readonly string[], run: (data: OfficeFile) => Promise<void>, purpose?: 'word-field'): void {
    openPathPicker(app,{ kind:'file',extensions,title:local(caption),accept:app.tr('confirm'),workspace:scope.workspace,
      confirm:async ([path]) => run(await readOfficeFile(path,extensions,purpose)),
    });
  }
  function chooseFiles(caption: Caption, extensions: readonly string[], run: (data: OfficeFile[]) => Promise<void>): void {
    openPathPicker(app,{ kind:'file',extensions,multiple:true,title:local(caption),accept:app.tr('confirm'),workspace:scope.workspace,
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
  documentRoot.addEventListener('pointerdown', event => {
    navOrigin = undefined;
    captureWordFindStory(event.target);
  });
  // A keyboard or assistive selection can move from a header into body
  // text without generating a pointerdown or moving focus outside the paper.
  function syncWordSearchSelection() {
    const selected = window.getSelection();
    const parent = selected?.focusNode?.parentElement;
    if (selected && !selected.isCollapsed && parent && documentRoot.contains(parent)) {
      captureWordFindStory(parent);
      navOrigin = undefined;
    }
  }
  function searchOrigin() {
    const revision = document?.revision ?? -1;
    if (navOrigin?.revision !== revision) navOrigin = {
      revision, range: currentWordRange(), story: wordFindStory,
      format: wordFindFormatting(wordFindRuns(wordTarget.paragraph), wordTarget.start ?? 0, wordTarget.end ?? 0),
    };
    return navOrigin;
  }
  documentRoot.addEventListener('focusin', event => {
    if (event.target !== documentRoot) captureWordFindStory(event.target);
  });
  function wordSearchSource(state?: WordFindState,live=false): Parameters<typeof openWordAdvancedFind>[3] {
    const origin = live ? undefined : state === navFindState ? searchOrigin()
      : { range:currentWordRange(), story:wordFindStory,
        format:wordFindFormatting(wordFindRuns(wordTarget.paragraph),wordTarget.start??0,wordTarget.end??0) };
    const capturedSelection = origin ? origin.range : currentWordRange();
    const storyName = (selectedStory: typeof wordFindStory) => selectedStory?.name === 'header' ? local(['页眉','Header']) : selectedStory?.name === 'footer'
      ? local(['页脚','Footer']) : selectedStory?.name === 'footnote' ? local(['脚注','Footnote'])
      : selectedStory?.name === 'endnote' ? local(['尾注','Endnote']) : local(['正文','Main text']);
    const selectedFormat = origin ? origin.format : wordFindFormatting(wordFindRuns(wordTarget.paragraph), wordTarget.start ?? 0, wordTarget.end ?? 0);
    return {
      revision:()=>document?.revision ?? -1,
      state, hasSelection: Boolean(capturedSelection && (capturedSelection.start.paragraphId !== capturedSelection.end.paragraphId || capturedSelection.start.offset !== capturedSelection.end.offset)),
      story: storyName(origin ? origin.story : wordFindStory),
      format: selectedFormat,
      search(query, currentStory, options) {
        const position = live ? searchOrigin() : origin;
        const selectedStory = position ? position.story : wordFindStory;
        const storyCaption = storyName(selectedStory);
        const groups: WordFindGroup[] = [];
        if ((currentStory || options.selection) && selectedStory) {
          const page = '.office-page[data-document-page="' + CSS.escape(selectedStory.page) + '"]';
          const story = selectedStory.note
            ? '.word-note-entry:has([data-word-note-back="' + CSS.escape(selectedStory.note) + '"])'
            : page + ' .word-page-story[data-word-story="' + CSS.escape(selectedStory.name) + '"]';
          const paragraphs = [...documentRoot.querySelectorAll<HTMLElement>(story + ' p')].map(node => ({
            nodes: [node], id: node.dataset.paragraph, text: node.textContent || '', runs:wordFindRuns(wordNodes.get(node.dataset.paragraph ?? '')),
          }));
          groups.push({ story: storyCaption, paragraphs });
        } else {
          let lastContainer = '';
          const rendered = new Map<string, WordFindGroup['paragraphs'][number]>();
          for (const root of wordWindow?.roots(true) ?? [documentRoot]) for (const node of root.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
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
        clearWordSearch();
        let matches = wordFindMatches(groups, query, options);
        const selection = position ? position.range : capturedSelection;
        if (options.selection && !selection) matches = [];
        const order = new Map(groups.flatMap(group=>group.paragraphs).map((p,i)=>[p.id,i]));
        const protection = obj(obj(obj(snapshot.word).settings).documentProtection);
        if (protection.enforcement === true) {
          const permitted = wordRangePermission(obj(snapshot.word));
          for (const hit of matches) {
            const r=hit.replace;
            if (r && !permitted?.(r.paragraphId,r.startOffset,r.endOffset)) delete hit.replace;
          }
        }
        let wrapAt=-1;
        if (selection) {
          const begin = order.get(selection.start.paragraphId), end = order.get(selection.end.paragraphId);
          if (options.selection) matches = matches.filter(hit=>{
            const a = order.get(hit.first.source.id)!, b = order.get(hit.last.source.id)!;
            return begin !== undefined && end !== undefined && (a > begin || a === begin && hit.first.offset >= selection.start.offset)
              && (b < end || b === end && hit.last.offset <= selection.end.offset);
          });
          if (state && state.direction !== 'all') {
            const focus = selection.backward ? selection.start : selection.end;
            const at = order.get(focus.paragraphId);
            if (at !== undefined) {
              const up=state.direction==='up';
              const split = matches.findIndex(hit=>{
                const point=up?hit.last:hit.first;
                const n=order.get(point.source.id);
                return n!==undefined && (n>at || n===at && (up?point.offset>focus.offset:point.offset>=focus.offset));
              });
              const count=split<0?matches.length:split;
              wrapAt=up?count:matches.length-count;
              if (split > 0) matches = [...matches.slice(split),...matches.slice(0,split)];
            }
          }
        }
        if (state?.direction === 'up') matches.reverse();
        wordSearchHits = matches;
        refreshWordSearch();
        return { revision: document?.revision ?? -1, matches, wrapAt };
      },
      clear: clearWordSearch,
      select(hit: WordFindHit) {
        const start = locateWordFindEnd(hit.first, false);
        const end = locateWordFindEnd(hit.last, true);
        const page = start && (wordWindow?.pageOf(start) ?? Number(start.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage));
        const last = end && wordWindow?.pageOf(end);
        if (page) {
          wordWindow?.holdRange(page, last || page);
          openPage?.(page);
        }
        const range = wordFindRange(hit);
        if (!range) return;
        selectWordSearchRange(range);
        selectMatch(range);
      },
      async replace(revision, ranges, replacement) {
        if (document?.revision !== revision || !wordEditable()) {
          throw new Error(local(['文档已更改，请重新预览。', 'The document changed. Preview the replacements again.']));
        }
        const protection = obj(obj(obj(snapshot.word).settings).documentProtection);
        if (protection.enforcement === true && protection.edit === 'readOnly') {
          // Let the normal range guard validate every write. Apply right to left within
          // each paragraph so earlier matches keep their original UTF-16 offsets.
          const commands = [...ranges].sort((a,b)=>b.endOffset-a.endOffset).map(r=>{
            if (text(wordNodes.get(r.paragraphId)?.text).slice(r.startOffset,r.endOffset)!==r.expected)
              throw new Error(local(['原文已变更，请重新预览。','Preview the changed text again.']));
            return {kind:'word.editTextSelection',paragraphId:r.paragraphId,startOffset:r.startOffset,endOffset:r.endOffset,text:replacement};
          });
          await applyCommand({command:{kind:'document.batch',commands}});
          return;
        }
        await applyCommand({ command: { kind: 'word.replaceFoundRanges', ranges, replacement } });
      },
    };
  }
  function locateWordTarget(anchor:HTMLElement) {
    const original=currentWordRange(), revision=document?.revision;
    const point = original?.start;
    const valid=()=>!disposed && wordEditable() && document?.revision===revision;
    wordGoTo(tools,anchor,obj(snapshot.word),wordPapers,
      {id:point?.paragraphId??text(wordTarget.paragraph?.id),offset:point?.offset??0,page:wordPage},target=>{
        if(!valid()) return;
        wordWindow?.holdRange(target.page,target.page);
        placeWordRange?.(wordParagraphSelection(target.id,target.offset,target.offset),true);
        if (target.comment) wordComments.select(target.comment);
      },()=>{ if(original && valid()) placeWordRange?.(original,true) });
  }
  function stepWordNote(type:'footnote'|'endnote',direction:-1|1){
    const position=currentWordRange()?.start ?? {paragraphId:text(wordTarget.paragraph?.id),offset:wordTarget.start??0};
    const note=wordNoteParagraphs.get(position.paragraphId);
    const key=note && note.noteType+':'+note.noteId;
    const pages=wordPapers.length ? wordPapers : [documentRoot];
    const target=adjacentWordNote(pages,type,direction,position,key);
    app.popups.closeAll();
    if(!target){
      app.alert(local(direction<0?['已到第一条注释。','No previous note.']:['已到最后一条注释。','No next note.']));
      return;
    }
    const id=wordNoteParagraphId(type,target.id,0);
    wordWindow?.holdRange(target.page,target.page);
    if(target.reference && wordEditable()){
      const {paragraphId,offset}=target.reference;
      placeWordRange?.(wordParagraphSelection(paragraphId,offset,offset),true);
    }else if(wordEditable() && wordNoteParagraphs.has(id)) {
      placeWordRange?.(wordParagraphSelection(id,0,0),true);
    }else{
      target.back.tabIndex=0;
      target.back.focus({preventScroll:true});
    }
    target.back.scrollIntoView({block:'nearest'});
  }
  function advancedWordSearch(replace: boolean, compact = false, startAtLocation = false): void {
    if (document?.format !== 'docx') return;
    wordSearchDialog?.close();
    // The non-modal finder owns its own surface. A retained overflow group
    // would keep a backdrop over the document and the quick access buttons.
    app.popups.closeAll();
    const originalRange = currentWordRange();
    const originalStory = wordStoryEdit;
    const originalRevision = document.revision;
    const fromNav = wordNavMode === 'find' && !navigation.hidden;
    if (!fromNav) syncWordSearchSelection();
    const state: WordFindState = fromNav ? navFindState : compact && wordLastFind ? {
      ...wordLastFind,index:-1,options:wordLastFind.options && {...wordLastFind.options,format:undefined,selection:false},
      scope:wordFindStory?'current':'main',
    } : {query:'',index:-1,scope:wordFindStory?'current':'main',direction:'all'};
    if (compact && !fromNav) {
      // Opening the ribbon finder on selected text uses the document's spelling,
      // even when the last search matched it case-insensitively.
      if (!startAtLocation && originalRange && !originalRange.collected?.length) {
        const {start,end} = originalRange;
        if (start.paragraphId === end.paragraphId && end.offset > start.offset) {
          const selected = text(wordNodes.get(start.paragraphId)?.text).slice(start.offset,end.offset);
          if (selected.trim() && selected.length <= 1024) state.query = selected;
        }
      }
      wordLastFind=state;
    }
    const source = wordSearchSource(state);
    let replacementRevision: number | undefined;
    let destination: {point:WordLocation; revision:number} | undefined;
    const dialog = openWordAdvancedFind(app, host, replace, {
      ...source,compact,startAtLocation,
      locate:()=>wordGoToPanel(tools,()=>{
        const previous = destination && destination.revision===document?.revision ? destination.point : undefined;
        const point = currentWordRange()?.start;
        return {word:obj(snapshot.word),pages:wordPapers,current:previous??{
          id:point?.paragraphId??text(wordTarget.paragraph?.id),offset:point?.offset??0,page:wordPage,
        }};
      },target=>{
        if (!document || disposed) return;
        destination={point:target,revision:document.revision};
        wordWindow?.holdRange(target.page,target.page);
        placeWordRange?.(wordParagraphSelection(target.id,target.offset,target.offset),true);
        if (target.comment) wordComments.select(target.comment);
      }, wordLocations),
      async replace(revision, ranges, value) {
        await source.replace(revision, ranges, value);
        replacementRevision = document?.revision;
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
    // Native 'close' fires in a later task. Restore the range as soon as
    // close() clears 'open', before a new mouse/keyboard selection can arrive.
    const closed = new MutationObserver(() => {
      if (dialog.open) return;
      closed.disconnect();
      observer.disconnect();
      if (wordSearchDialog !== dialog) return;
      wordSearchDialog = undefined;
      // A command palette opened in the same task owns the next keystroke.
      const focus = window.document.activeElement;
      const moved = focus && !dialog.contains(focus) && !documentRoot.contains(focus) &&
        focus.closest('.overlay-layer,dialog[open],input,textarea,select,[contenteditable=true]');
      // Switching from Replace to Find focuses its input. Rebuild the selected
      // result from the new document offsets, never from the pre-edit DOM.
      const hit = compact && replacementRevision !== undefined && document?.revision === replacementRevision
        ? wordSearchHits[state.index] : undefined;
      dismissWordSearch(Boolean(moved || hit));
      if (moved || disposed) return;
      if (fromNav && wordNavMode === 'find' && !navigation.hidden) refreshNavFind?.();
      else if (wordStoryEdit === originalStory) {
        if (hit?.first.source.id && hit.last.source.id) {
          placeWordRange?.({
            start: {paragraphId:hit.first.source.id,offset:hit.first.offset},
            end: {paragraphId:hit.last.source.id,offset:hit.last.offset},
          }, true);
        } else if (destination && destination.revision === document?.revision) {
          const {id,offset}=destination.point;
          placeWordRange?.(wordParagraphSelection(id,offset,offset),true);
        } else if (document?.revision === originalRevision && originalRange) placeWordRange?.(originalRange, true);
      }
    });
    closed.observe(dialog, { attributes:true, attributeFilter:['open'] });
    place();
  }
  function openSheetSearch(replace: boolean,restored?:SheetFindSnapshot,special=false): void {
    if (document?.format !== 'xlsx' || document.mode !== 'edit') return;
    sheetSearchDialog?.close();
    const controller = openSheetFindReplace(app,host,replace,{
      initial: find.value,
      special:(mode,type)=>sheetView?.selectCellsByCondition(mode,type,true),
      switchMode:openSheetSearch,
      selection: restored?.selection ?? sheetTarget,
      async search(criteria) {
        commitInput();
        await pendingMutation;
        if (document?.format !== 'xlsx' || document.mode !== 'edit') throw new Error(local(['工作表已关闭','The worksheet closed']));
        const revision = document.revision;
        const { content } = await get({view:'search',...criteria},request?.signal);
        const matches = list(content.matches) as SheetFindHit[];
        const commands = matches.flatMap(hit=>hit.command?.kind==='document.batch'?list(hit.command.commands):hit.command?[hit.command]:[]);
        if (replace && commands.some(requiresDataValidation)) {
          const {content:result} = await get({view:'validateInput',command:{kind:'document.batch',commands}},request?.signal);
          const blocked = list(result.issues).filter(issue=>issue.severity==='stop');
          for (const hit of matches) {
            const issue = blocked.find(item=>item.sheetId===hit.sheet && item.cell===hit.ref);
            if (!issue) continue;
            delete hit.command;
            hit.issue = 'validation';
            hit.detail = [text(issue.title),text(issue.message)].filter(Boolean).join(' · ');
          }
        }
        if (document?.revision !== revision) throw new Error(local(['工作簿已更改，请重新查找','The workbook changed. Search again.']));
        return { revision, matches, truncated: content.truncated === true,wrapped:content.wrapped===true };
      },
      locate: (sheet,cell) => { sheetView?.locate(sheet,cell) },
      async write(revision, commands) {
        if (document?.revision !== revision || document.mode !== 'edit') throw new Error(local(
          ['工作簿已更改，请重新预览替换。','The workbook changed. Preview the replacements again.']));
        await applyCommand({ command: commands.length === 1 ? commands[0] : { kind:'document.batch',commands } });
        return document.revision!==revision;
      },
    },restored && restored.revision!==document.revision ? {...restored,revision:-1,matches:[],selected:undefined,truncated:false} : restored);
    sheetSearchDialog = controller;
    if(special)controller.goToSpecial();
    const {dialog}=controller;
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
  const stylesPane=wordStylePane(tools,workspace,wordPreferenceKey+':style-pane');
  const view: OfficeView = { wordStyles:stylesPane, tools, pageTools, show, toggle, file: chooseFile, files: chooseFiles, navigate: page => openPage?.(page),
    wordLinkLocation:()=>({path:document?.path,workspace:scope.workspace}),
    search: replace => searchForm(ribbon, replace), wordGoTo:()=>advancedWordSearch(false,true,true), wordStepNote:stepWordNote,
    wordNavigationPosition:()=>show('navigation')?wordNavSide:'hidden',
    wordDockNavigation:position=>{
      if (position!=='hidden') {
        wordNavSide=position;
        localStorage.setItem(wordNavigationKey,position);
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
      if (show('navigation') && wordNavMode==='sections') {toggle('navigation'); return}
      view.wordNavigationPane?.('sections');
    },
    wordSwitchTab:id=>{
      app.popups.closeAll();
      if(id==='reference')officeRibbon.closeTransient('mailings');
      officeRibbon.activate(id,true);
    },
    wordPen:paperPen,
    wordClip:window.mokrew?.wordClip?target=>clipWordPaper(documentRoot,viewEvents.signal,tools,target):undefined,
    wordTaskPane(name) {
      const range=currentWordRange();
      if (name!=='styles') stylesPane.close();
      if (name==='styles') {
        if (show('properties')) toggle('properties');
        stylesPane.toggle();
      } else if (name==='objects') {
        view.wordObjects?.toggle();
      } else {
        if (view.wordObjects?.active()) view.wordObjects.toggle();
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
      reveal(false);
      const restore = () => {
        if (owner.fullscreenElement === host && !disposed) return;
        controller.abort();
        viewEvents.signal.removeEventListener('abort', restore);
        if (overlay.childElementCount) app.popups.closeAll();
        overlay.remove();
        toggle.remove();
        delete host.dataset.wordFullScreen;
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
      const current = frame && wordFloatingPlacement(frame);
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
        prepareWordParagraphSurface(surface, format);
        shell.append(surface);
        paintWordParagraphBorders(shell);
        Object.assign(shell.style, { left: bounds.left + 'px', top: bounds.top + 'px', width: bounds.width + 'px', height: bounds.height + 'px' });
        if (format.shading) shell.dataset.wordShadePreview = '';
        documentRoot.append(shell);
      }
    },

    wordObjects: {
      arrangement: grouping.homeArrangement,
      active: () => wordObjectInspector && !properties.hidden,
      boxActive: grouping.boxActive,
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
    sheetMerge:openSheetMerge,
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

  function checkSheetSpelling(anchor:HTMLElement,selection:SheetSelection):void {
    const single=(!selection.ranges||selection.ranges.length<=1)&&[selection.cell,selection.cell+':'+selection.cell].includes(selection.range);
    const ranges=single?['A1:XFD1048576']:selection.ranges ?? [selection.range];
    const stale=()=>new Error(local(['工作簿已更改，请重新检查选区。','The workbook changed. Check the selection again.']));
    const book=document?.id;
    openSheetSpelling(app,anchor,ranges,async (after,signal,all)=>{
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
    openSheetReview(app, rect?.width ? rect : anchor.getBoundingClientRect(), target, mode, {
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

  // The ribbon can outlive a change of cell. Give its preview the same live
  // target as its style command. Context menus keep their explicit selection.
  function sheetPalette(selection?:SheetSelection): SheetPalette {
    return {theme:obj(obj(snapshot.workbook).theme),storage:savedSheet,preview:paint=>sheetView?.previewFormat(selection ?? sheetTarget,paint)};
  }

  function locateWordReview(id?: string, members?: string[], resolvedIndex?: number): void {
    const revision = list(obj(snapshot.word).revisions).find(item => item.id === id);
    const hits = members ?? (revision ? wordRevisionMembers(revision).map(member => text(member.id)) : []);
    if (id && !jumpToWordRevision?.(hits)) return;
    if (!id) documentRoot.querySelector('[data-word-revision-located]')?.removeAttribute('data-word-revision-located');
    wordReview.select(id, resolvedIndex);
    // The highlighted change and the Accept/Reject commands must switch
    // together. A later animation frame can replace a button during a click.
    scheduleRibbon();
    flushWordRibbon();
  }

  const paragraphLayout = createWordParagraphLayout(host, documentRoot, tools, viewEvents.signal, activate => {
    syncRibbon();
    if (activate) officeRibbon.activate('paragraph-layout');
  }, id => {
    const at = wordParagraphSelection(id, 0, 0);
    placeWordRange?.(at, true);
    const next = documentRoot.querySelector<HTMLElement>('p[data-paragraph="' + CSS.escape(id) + '"]');
    if (next) {
      next.scrollIntoView({block:'nearest'});
      selectWord(next, window.getSelection());
      flushWordRibbon();
    }
  });
  let beforeContents:WordHistorySelection|undefined;
  const outlineTools = createWordOutlineTools(documentRoot, tools, toggleOutline, anchor=>{
    const tables=list(obj(snapshot.word).contentsTables);
    const visit=(table:Fields)=>{
      const first=Array.isArray(table.paragraphIds) && text(table.paragraphIds[0]);
      if (!first) return;
      beforeContents=currentWordRange();
      toggleOutline();
      if (wordNodes.has(first)) placeWordRange?.(wordParagraphSelection(first,0,0),true);
      syncRibbon();
      officeRibbon.activate('reference');
      documentRoot.querySelector<HTMLElement>('[data-paragraph="'+CSS.escape(first)+'"]')?.scrollIntoView({block:'center'});
    };
    if (!tables.length) { app.alert(local(['请先在引用页插入目录。','Insert a table of contents on the References tab.']));return }
    if (tables.length===1) {visit(tables[0]!);return}
    app.popups.menu(anchor,tables.map((table,i)=>({label:local(['目录 ','Contents '])+(i+1)+' · '+text(table.instruction),run:()=>visit(table)})));
  });
  let wordWebEditing = false;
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
  let hideStoryLayout=false;
  const wordNumbers:WordStorySurface={
    settings:target=>editPageStory(target.story,target),
    current:()=>{
      if(wordStoryEdit)return {...wordStoryEdit.target,page:wordStoryEdit.page};
      const paper=wordFocusElement()?.closest<HTMLElement>('.office-page')??wordPapers[wordPage-1];
      const footer=paper?.querySelector<HTMLElement>('[data-word-story="footer"]');
      const target=footer&&wordPageStoryTarget(footer);
      if(target&&paper)return {...target,page:Number(paper.dataset.documentPage)};
    },
    reveal:(story,sectionId,page,mirror)=>{
      if(!wordEditable())return;
      const region=(p?:HTMLElement)=>{
        if(p?.dataset.wordSection!==sectionId)return;
        const area=p.querySelector<HTMLElement>('[data-word-story="'+story+'"]');
        if(mirror&&area?.dataset.wordStoryType==='first')return;
        if(area?.querySelector('[data-word-page-field="PAGE"]'))return area;
      };
      const next=region(wordPapers[page-1])??wordPapers.map(region).find(Boolean);
      const target=next&&wordPageStoryTarget(next);
      if(next&&target)enterWordPageStory(next,target,undefined,true);
    },
  };
  let ribbonPaints=0;
  function selectWordScope(scope:'paragraph'|'body'|'all'|'similar') {
    closeWordFormatBar?.();
    wordCopySelection.clear();
    if (scope === 'paragraph') {
      const block = wordTarget.paragraph;
      if (block) placeWordRange?.(wordParagraphSelection(text(block.id),0,text(block.text).length),true);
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
      const cells=wordTableCells(documentRoot,text(wordTarget.table.id));
      if (cells.length && (!wordTarget.cellRange || cells.some(cell=>!cell.hasAttribute('data-word-cell-selected')))) {
        const first=cells[0]!, range=wordCellRange(first,cells.at(-1),true);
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
      const matches=wordSimilarText(target,from,wordTarget.end??from,paragraphs);
      const focus=matches.findIndex(hit=>hit.id===owner && hit.start<=from && hit.end>=from);
      const collected=matches.map((hit,i)=>({...wordParagraphSelection(hit.id,hit.start,hit.end),active:i===Math.max(0,focus)}));
      const active=collected.find(item=>item.active);
      if(active)placeWordRange?.({...active,collected},true);
      return;
    }
    const first = paragraphs[0], last = paragraphs.at(-1);
    if (first && last) placeWordRange?.({ start:{paragraphId:text(first.id),offset:0},
      end:{paragraphId:text(last.id),offset:text(last.text).length} },true);
  }

  function syncRibbon(sameWordRun=false): void {
    if(document?.format==='docx')publishWordCommands();
    if (document?.format!=='docx' || !wordEditable()) stylesPane.close();
    if (!document || document.mode !== 'edit') { paragraphLayout.update(); wordReview.hidePane(); return }
    undo.disabled = !document.canUndo;
    redo.disabled = !document.canRedo;
    const current = currentSlide();
    const shapes = slideTargets(list(current.elements)).map(({ shape }) => shape).filter(shape => shapeIds.includes(text(shape.id)));
    const paperRange = document.format === 'docx' && wordEditable() ? currentWordRange() : undefined;
    if (paperRange) wordSection = sectionAt(wordFocusElement()) ?? wordSection;
    const insertionPoint = paperRange && paperRange.start.paragraphId === wordTarget.paragraph?.id
      && paperRange.start.paragraphId === paperRange.end.paragraphId && paperRange.start.offset === paperRange.end.offset;
    const wordRibbonTarget = insertionPoint ? { ...wordTarget, typingFormat: wordTyping?.paragraphId === paperRange.start.paragraphId
      && wordTyping.offset === paperRange.start.offset ? wordTyping.format : {} } : wordTarget;
    const tabs = document.format === 'docx' ? wordRibbon(view, obj(snapshot.word), wordWebEditing ? {...wordRibbonTarget, webLayout:true} : wordRibbonTarget, wordSection, wordReview, wordComments,
      (story, focusPageNumber, onPaper) => {
        const word = obj(snapshot.word);
        if (onPaper && wordEditable() && !word.trackChanges && !obj(obj(word.settings).documentProtection).enforcement) {
          // A short page may be visible next to the caret's page. Use the
          // paragraph that owns the insertion point ahead of the scroll index.
          const paper = wordFocusElement()?.closest<HTMLElement>('.office-page')
            ?? wordPapers[wordPage - 1];
          const region = paper?.querySelector<HTMLElement>('[data-word-story="' + story + '"]');
          const target = region && wordPageStoryTarget(region);
          if (region && target && target.sectionId === wordSection) {
            enterWordPageStory(region, target);
            return;
          }
        }
        editPageStory(story, undefined, focusPageNumber);
      }, locateWordReview, chooseWordComparison, selectedEquation ? {
        linear: equationModes.linear(selectedEquation),
        address: selectedEquation,
        font: wordFormulaFont(obj(list(wordNodes.get(selectedEquation.paragraphId)?.runs)
          .find(r=>obj(r.math).ordinal===selectedEquation?.ordinal)?.math))||wordMathFont(obj(obj(snapshot.word).mathSettings))||'Cambria Math',
        restore:()=>{if(selectedTerm?.isConnected)(selectedTerm as MathMLElement).focus({preventScroll:true});else if(selectedEquation)revealWordEquation(selectedEquation,true)},
        switch: linear => app.act(() => switchWordEquationView(linear)),
        latex: anchor => openWordLatex(anchor),
        term: () => selectedTerm?.isConnected && selectedTerm.closest('[data-word-equation-ordinal][data-selected]')
          ? equationTermCommand(selectedTerm) : undefined,
      } : undefined, {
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
        special:(anchor, modes) => app.act(() => wordPasteSpecial(anchor, modes)),
        clear: () => {
          if (wordTarget.cellRange) return clearWordCells();
          const selected = wordClipboardSelection();
          if (selected && (selected.joins || selected.startOffset !== selected.endOffset)) {
            app.act(() => deleteWordSelection(selected, selected.range, true));
          }
        },
        available: Boolean(wordClipboardSelection()), mode:defaultWordPaste, cut: () => app.act(cutWord),
        copy: () => app.act(async () => {
          if (wordTarget.table && wordTarget.cellRange) {
            const cells = wordTableClipboard(documentRoot, wordTarget.table, wordTarget.cellRange);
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
      }, advancedWordSearch, {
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
        scan: scanWordSpelling,language:chooseWordLanguage,
        canSuggest: Boolean(wordSuggestionTarget()), suggest: anchor => app.act(() => showWordSuggestions(anchor)),
        configure: anchor => openWordAutoCorrect(app, anchor, selectedWordLocale()),
      } : undefined, wordPair, wordMailMerge, {
        active: wordDesignMode,
        selectedControl: () => focusedWordControl?.isConnected ? focusedWordControl.dataset.wordControlId : undefined,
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
        count: anchor => {
          const input = window.document.activeElement;
          const selection = input instanceof HTMLTextAreaElement && documentRoot.contains(input) && input.matches('.document-inline-input')
            ? input.value.slice(input.selectionStart, input.selectionEnd)
            : wordTarget.cellRange && wordTarget.table ? selectedCellText(wordTarget.table)
            : plainWordSelection(documentRoot, window.getSelection());
          const live=window.getSelection();
          const pageOf=(node?:Node|null)=>Number(node?.parentElement?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) || 1;
          const pages=selection ? Math.abs(pageOf(live?.focusNode)-pageOf(live?.anchorNode))+1 : wordPapers.length;
          showWordCount(view.tools, anchor, selection, obj(snapshot.word), pages, selection ? wordQuickSelection()?.parts : undefined);
        },
        select: selectWordScope,
        copy: wordCopySelection.open, collected: wordCopySelection.summary(),
        presentation: anchor => {
          const selection = currentWordRange();
          showWordSelectionSlides(tools, anchor, selection ? wordSelectionSlides(list(obj(snapshot.word).blocks), selection) : []);
        },
      }, { active: pictureCrop?.drawingId, sizes:pictureCrop?.editor.sizes, originals:originalPictures,
        start: startWordPictureCrop, apply: applyWordPictureCrop, cancel: () => {
          const frame = pictureCrop?.frame;
          closeWordPictureCrop();
          if (frame?.isConnected && frame.hasAttribute('data-selected')) frame.focus({preventScroll:true});
        } },
      placeWordTextBox, previewWordColor, { pen:wordTablePen, mode: wordTableBorderMode,
        toggle: mode => setWordTableBorderMode(wordTableBorderMode === mode ? undefined : mode), preview: previewTableBorder },wordMarks(),wordNumbers)
      : document.format === 'xlsx' ? sheetRibbon(view, sheets(), () => sheetTarget, selectedDrawing, obj(obj(snapshot.workbook).calculation),
        list(obj(snapshot.workbook).namedStyles), obj(obj(snapshot.workbook).theme), {...obj(obj(snapshot.workbook).protection),
          final:list(obj(obj(snapshot.workbook).documentProperties).custom).some(c=>c.name==='_MarkAsFinal'&&c.value===true)},
        () => list(obj(snapshot.workbook).definedNameEntries), () => obj(snapshot.workbook).dateSystem === '1904' ? '1904' : '1900',
        auditFormula, sheetTraces.length > 0, editSheetNumberFormat, editSheetCellFormat, (anchor, selection,quick) => {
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
          openSheetDataValidation(app, anchor, selection.sheet, selection.range, rule as SheetValidationRule | undefined, command => tools.dispatch(command),
            change=>sheetView?.pickLocalRange(change),quick,list(sheet?.dataValidations) as unknown as SheetValidationRule[],
            selection.cell,async fields=>(await get({view:'validationOptions',sheet:selection.sheet,cell:selection.cell,...fields},request?.signal)).content,
            obj(snapshot.workbook).dateSystem==='1904'?'1904':'1900');
        }, (anchor, selection) => {
          const sheet = sheets().find(entry => entry.id === selection.sheet);
          const rules = list(sheet?.conditionalFormattingRules) as unknown as SheetConditionalRule[];
          openSheetConditionalFormatting(app, anchor, selection.sheet, selection.range, rules, command => tools.dispatch(command),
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
            openRecordTools(app,tool==='compareRanges',sheets(),selection,change=>sheetView?.pickLocalRange(change),async(criteria,signal)=>{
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
            openSheetWorkbookSplit(app,anchor,selection,scope,async()=>{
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
            openSheetWhatIf(app,anchor,tool,selection,read,apply,{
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
          else if (tool === 'spelling') checkSheetSpelling(anchor,selection);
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
          else if (tool === 'pivotFields' || tool==='pivotDock' || tool==='pivotDesign') {
            const mount=()=>{
              const wrapper=documentRoot.querySelector<HTMLElement>('.worksheet');
              openSheetPivotFields(app,anchor,selection,read,apply,tool==='pivotFields'||!wrapper?undefined:{
                wrapper,design:tool==='pivotDesign',current:()=>sheetTarget,
                again:()=>{if(sheetTarget?.sheet===selection.sheet)mount()},
              });
            };
            mount();
          }
          else if (tool === 'pivotFieldFilter') openSheetPivotFieldFilter(app,anchor,selection,read,apply);
          else if (tool === 'pivotSlicer') openPivotSlicerInsertion(app,anchor,selection,read,apply);
          else if (tool === 'pivotDetails') openSheetPivotDetails(app, anchor, selection, read, (sheet, cell) => {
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
            openTableRecommendations(app,documentRoot,{sourceTableId:text(table.id),sourceSheetId:selection.sheet,range:selection.range},
              sources.map(s=>s.name),read,async(command,name)=>{
                await pendingMutation;
                if(disposed||document?.id!==book||document?.revision!==revision||document?.mode!=='edit')
                  throw Error(local(['工作簿已更改，请重新生成推荐。','Workbook changed. Reopen recommendations.']));
                await apply(command);
                const added=sheets().find(s=>s.name===name);
                if(added)sheetView?.locate(text(added.id),'A1');
              },()=>openSheetPivot(app,anchor,selection.sheet,selection.range,sources,read,apply,
                (sheet,cell)=>sheetView?.locate(sheet,cell)));
          }
          else if (tool === 'pivot' || tool === 'pivotChart') {
            const sources = sheets().map(item => ({ id: text(item.id), name: text(item.name) }));
            openSheetPivot(app, anchor, selection.sheet, selection.range, sources, read, apply,
              (sheet,cell) => { sheetView?.locate(sheet,cell); },tool==='pivotChart');
          } else if (tool === 'subtotal' || tool === 'consolidate' || tool === 'cleanup') {
            const sources = sheets().map(item => ({ id: text(item.id), name: text(item.name) }));
            openSheetAnalysisTool(app, anchor, tool, selection.sheet, selection.range, sources, read, apply, locate, {
              scope,editor:Boolean(tab.localFile),pick:change=>sheetView?.pickLocalRange(change,true),
              revision:()=>!disposed&&document?.id===scope.id&&document.mode==='edit'?document.revision:undefined,
            });
          } else openSheetDataTool(app, anchor, tool, selection.sheet, selection.range, read, apply, locate,change=>sheetView?.pickLocalRange(change));
        }, obj(snapshot.workbook).revisionHistory ? anchor => showSheetRevisionHistory(anchor.getBoundingClientRect()) : undefined,
          { open: showSheetAnnotations, available: hasSheetAnnotations() }, transformSheetSelection, sheetClipboard, fillSheetSelection,
          { mode:sheetPainter ? sheetPainter.persistent ? 'persistent' : 'once' : undefined,
            toggle:(selection,persistent=false)=>setSheetPainter(sheetPainter?.persistent===persistent ? undefined
              : {sheetId:selection.sheet,cell:selection.cell,range:selection.range,persistent}) },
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
            drawingGrid:()=>sheetView?.drawingGrid(),
            goTo:()=>openSheetSearch(false,undefined,true),
            selectObjects:()=>sheetView?.selectObjects(),
            reviewVisibility:toggle=>sheetView?.reviewVisibility(toggle)??false,
            groupedSheets:()=>sheetView?.groupedSheets()??[],openSheetMenu:a=>sheetView?.openSheetMenu(a),
            viewMode:mode=>sheetView?.viewMode(mode),showLines:()=>sheetView?.showLines()??false,
            read:async fields=>(await get(fields,request?.signal)).content,
            pageHeadings:async fields=>(await get({...fields,view:'print-band-preview'},request?.signal)).content,pictureUrl},toggle=>{toggleSheetFilter=toggle})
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
    if (document.format === 'docx') {
      const word = obj(snapshot.word);
      const owner = text(wordTarget.paragraph?.id);
      const block = wordNodes.get(owner);
      wordReview.renderPane(workspace,center,list(word.revisions),locateWordReview);
      const viewTab = tabs.find(tab=>tab.id==='view');
      const reviewTab=tabs.find(tab=>tab.id==='review');
      reviewTab?.groups.push(tools.group(['定稿','Finalize'],tools.action(wordFinal()?['继续编辑','Edit anyway']:['标记为定稿','Mark as final'],
        'file-check',()=>finalPrompt(!wordFinal()),{disabled:!!tab.readOnly||wordReview.mode!=='markup',pressed:wordFinal()})));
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
            {pressed:wordLayoutProfile===docxLayoutProfiles.desktop,disabled:!!wordStoryEdit||wordWebEditing||outlineTools.enabled()}));
      }
      if (wordEditable() && viewTab) {
        const zoom=tools.group(['缩放','Zoom'],...wordZoomTools(tools,wordStatusTools));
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
      const siblings = allowed ? wordBodySiblings(owner) ?? [] : [];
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
      if (wordStoryEdit && wordEditable() && obj(obj(word.settings).documentProtection).enforcement !== true) {
        const edit = wordStoryEdit;
        const sections=list(word.sections);
        const current=sections.findIndex(section=>section.id===edit.target.sectionId);
        const region = (side:WordPageStory['story'],offset:number,bySection=false)=>{
          const selector='[data-word-story="'+side+'"]';
          if (!bySection) {
            // Parity padding has a physical page number but no editable page story.
            let page = edit.page - 1 + offset;
            while (offset && wordPapers[page]?.hasAttribute('data-blank-section-page')) page += offset;
            return wordPapers[page]?.querySelector<HTMLElement>(selector);
          }
          const id=sections[current+offset]?.id;
          if (!id) return;
          const pages=wordPapers.filter(page=>page.dataset.wordSection===id && page.querySelector(selector));
          const preferred=pages.find(page=>page.querySelector(selector)?.getAttribute('data-word-story-type')===edit.target.type);
          return (preferred??pages[0])?.querySelector<HTMLElement>(selector);
        };
        const story = wordStoryTab(view,edit.target,word,(delta,bySection)=>!!region(edit.target.story,delta,bySection),(side,delta,bySection)=>{
          const next = region(side,delta,bySection);
          const target = next && wordPageStoryTarget(next);
          if (next && target) {
            const page=wordPapers.findIndex(p=>p.contains(next));
            if (page>=0) { openPage?.(page+1); enterWordPageStory(next,target) }
          }
        },closeWordPageStory,wordNumbers,wordPageStoryParagraphs.get(currentWordRange()?.start.paragraphId??'')?.index??0,()=>{
          const point=currentWordRange()?.start;
          const entry=point && wordPageStoryParagraphs.get(point.paragraphId);
          return entry && point ? {paragraph:entry.index,fieldOffset:point.offset} : undefined;
        });
        if (story) tabs.push(story);
      }
    }
    officeRibbon.update(tabs, sameWordRun && document.format==='docx');
    ribbonPaints++;
    syncPdfSelectionStatus();
    renderInspector();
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
    ribbonFrame = requestAnimationFrame(() => {
      ribbonFrame = 0;
      if (disposed) return;
      // A late selection paint after IME confirmation must not replace the
      // pressed control before Chromium dispatches its click. A new revision
      // or an explicit target change still refreshes the commands immediately.
      if (wordControlPress && document?.format==='docx' && wordControlPress.revision===document.revision) {
        wordControlPress.repaint=true;
        return;
      }
      syncRibbon();
    });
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
  function renderWordObjects(): void {
    const revision = document?.revision;
    const model = obj(snapshot.word);
    const permitted = wordEditable() && model.trackChanges !== true && obj(obj(model.settings).documentProtection).enforcement !== true;
    const current = text(wordTarget.picture?.drawingId ?? wordTarget.shape?.drawingId ?? wordTarget.chart?.drawingId
      ?? wordTarget.diagram?.drawingId ?? wordTarget.textBox?.drawingId
      ?? documentRoot.querySelector<HTMLElement>('[data-word-graphic][data-selected]')?.dataset.wordGraphic);
    const frame = (id: string) => documentRoot.querySelector<HTMLElement>('[data-word-picture="' + CSS.escape(id) + '"],'
      + '[data-word-graphic="' + CSS.escape(id) + '"]');
    const items: WordObjectItem[] = [...wordPictures, ...wordGraphics].map(([id, drawing]) => {
      const anchor = obj(drawing.anchor);
      return { id, name: text(drawing.name) || text(drawing.alt) || local(['对象', 'Object']) + ' ' + id,
        layer: number(anchor.relativeHeight), plane: drawing.placement === 'floating' ? anchor.behindText === true ? 'behind' : 'front' : undefined,
        hidden: drawing.hidden === true, locked: anchor.locked === true };
    });
    const planeOrder = { front: 0, behind: 2 } as const;
    items.sort((a, b) => (a.plane ? planeOrder[a.plane] : 1) - (b.plane ? planeOrder[b.plane] : 1) || b.layer - a.layer);
    const focused = window.document.activeElement instanceof HTMLElement && window.document.activeElement.closest<HTMLElement>('[data-word-object]');
    const update = (drawingId: string, fields: Fields) => {
      if (!permitted || revision !== document?.revision) return;
      const range = currentWordRange();
      app.act(() => applyCommand({ command: { kind: 'word.setImageProperties', drawingId, ...fields } },
        undefined, range && { before: range, after: range }));
    };
    const list = wordObjectPane(items, current, {
      label: local,
      grouped: grouping.ids(),
      children:item=>{
        const parent=frame(item.id);
        if (!parent?.matches('[data-word-group-kind="shape-group"]')) return [];
        return [...parent.querySelectorAll<HTMLElement>('[data-word-group-child]')].map(child=>({
          id:child.dataset.wordGroupChild!,name:child.dataset.wordGroupLabel!,selected:child.hasAttribute('data-word-child-selected'),
        }));
      },
      selectChild:(id,member,additive)=>{
        const object=frame(id);
        if (!object || object.hidden) return;
        object.scrollIntoView({block:'nearest'});
        selectWord(object);
        grouping.chooseChild(object,member,additive);
      },
      select: (drawingId, additive) => {
        const object = frame(drawingId);
        if (!object || object.hidden) return;
        object.scrollIntoView({ block: 'nearest', inline: 'nearest' });
        selectWord(object);
        grouping.choose(object, additive);
        object.focus({ preventScroll: true });
      },
      visibility: item => update(item.id, { hidden: !item.hidden }),
      reorder: permitted ? (id, target, above) => update(id, { layerTarget: target, layerPosition: above ? 'above' : 'below' }) : undefined,
    });
    inspector.append(list);
    list.querySelector<HTMLElement>('[data-word-object-active="true"]')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    if (focused) list.querySelector<HTMLElement>('[data-word-object="' + CSS.escape(focused.dataset.wordObject!) + '"] .word-object-name')
      ?.focus({ preventScroll: true });
  }

  function renderWordInspector(): void {
    const revision = document?.revision;
    if (!wordEditable() || revision === undefined) return;
    const range = currentWordRange();
    const picture = wordTarget.picture;
    const table = wordTarget.table;
    const paragraphId = text(wordTarget.paragraph?.id);
    const fields = element('fieldset', 'word-inspector-fields');
    fields.append(element('legend', '', local(picture ? ['图片位置和尺寸', 'Picture position and size']
      : table ? ['选中单元格', 'Selected cell'] : ['当前文字和段落', 'Selected text and paragraph'])));
    const numericField = (label: Caption, value: number, bounds: { min: number; max: number; precision: number },
      valid: () => boolean, plan: (value: number) => Fields) => {
      const restore = () => { if (range) placeWordRange?.(range, true) };
      fields.append(wordInspectorNumber(label, value, bounds, local, next => {
        if (!valid() || document?.revision !== revision) return;
        app.act(() => applyCommand({ command: plan(next) }, undefined, range && { before: range, after: range }));
      }, restore));
    };
    if (picture) {
      const id = text(picture.drawingId);
      const valid = () => wordTarget.picture?.drawingId === id;
      const plan = (key: string) => (value: number) => {
        const ratio=number(picture.width)/number(picture.height);
        const pair = picture.lockAspect===true && ratio>0 && Number.isFinite(ratio)
          ? key==='width'?{height:value/ratio}:key==='height'?{width:value*ratio}:{} : {};
        return {kind:'word.setImageProperties',drawingId:id,[key]:value,...pair};
      };
      const disabled=!!obj(snapshot.word).trackChanges||obj(obj(obj(snapshot.word).settings).documentProtection).enforcement===true;
      const shortcuts=element('div','word-picture-property-tools');
      shortcuts.append(pictureStyleTool(tools,picture,disabled),tools.action(['裁剪图片','Crop picture'],'crop',
        ()=>{if(valid())startWordPictureCrop(id)},{disabled:disabled||!picture.inParagraph}));
      fields.append(shortcuts);
      const sizes = { min: 1, max: 10_000, precision: 1000 };
      numericField(['宽度', 'Width'], number(picture.width), sizes, valid, plan('width'));
      numericField(['高度', 'Height'], number(picture.height), sizes, valid, plan('height'));
      if (picture.placement === 'floating') {
        const anchor = obj(picture.anchor);
        const frame = documentRoot.querySelector<HTMLElement>('[data-word-picture="' + CSS.escape(id) + '"]');
        const placement = frame && wordFloatingPlacement(frame);
        const simple = placement?.anchor.simple ? {
          horizontalRelativeFrom: 'page', verticalRelativeFrom: 'page',
          horizontalOffset: placement.x * .75, verticalOffset: placement.y * .75,
        } : {};
        const references = {
          page: local(['页面', 'Page']), margin: local(['页边距', 'Margin']),
          column: local(['栏', 'Column']), character: local(['字符', 'Character']),
          paragraph: local(['段落', 'Paragraph']), line: local(['行', 'Line']),
          leftMargin: local(['左页边距', 'Left margin']), rightMargin: local(['右页边距', 'Right margin']),
          topMargin: local(['上页边距', 'Top margin']), bottomMargin: local(['下页边距', 'Bottom margin']),
          insideMargin: local(['内侧页边距', 'Inside margin']), outsideMargin: local(['外侧页边距', 'Outside margin']),
        };
        for (const [axis, coordinate, caption, valueCaption] of [
          ['horizontal', 'x', ['水平参照', 'Horizontal reference'], ['水平位置', 'Horizontal position']],
          ['vertical', 'y', ['垂直参照', 'Vertical reference'], ['垂直位置', 'Vertical position']],
        ] as const) {
          const reference = simple.horizontalRelativeFrom ?? text(obj(anchor[axis]).relativeFrom);
          const offset = placement
            ? wordFloatingOffset(placement, coordinate, placement[coordinate], reference) : number(obj(anchor[axis]).offset);
          const label = local(caption);
          const options = coordinate === 'x' ? ['page', 'margin', 'column', 'character', 'leftMargin', 'rightMargin']
            : ['page', 'margin', 'paragraph', 'line', 'topMargin', 'bottomMargin'];
          options.push('insideMargin', 'outsideMargin');
          if (reference && !options.includes(reference)) options.push(reference);
          const display = (value: string) => references[value as keyof typeof references] ?? value;
          const commitPosition = (position: number, relativeFrom?: string) => ({
            kind: 'word.setImageProperties', drawingId: id, ...simple, [axis + 'Offset']: position,
            ...(relativeFrom ? { [axis + 'RelativeFrom']: relativeFrom } : {}),
          });
          const choice = button(label, event => {
            if (!placement || !valid() || document?.revision !== revision) return;
            app.popups.menu(event.currentTarget as HTMLElement, options.map(next => ({
              label: display(next), checked: next === reference,
              run: () => {
                if (next === reference || !valid() || document?.revision !== revision) return;
                app.act(() => applyCommand({ command: commitPosition(wordFloatingOffset(placement, coordinate, placement[coordinate], next), next) }));
              },
            })), { caption: label });
          }, undefined, 'office-choice');
          choice.setAttribute('aria-haspopup', 'menu');
          choice.textContent = display(reference);
          choice.dataset.wordPositionReference = reference;
          choice.disabled = !placement;
          const row = element('div', 'word-inspector-reference');
          row.append(element('span', '', label), choice);
          fields.append(row);
          numericField(valueCaption, offset, { min: -100_000, max: 100_000, precision: 1000 }, valid, commitPosition);
        }
        const wrap = button(local(['图片环绕方式', 'Picture wrapping']), event => {
          if (valid()) app.popups.menu(event.currentTarget as HTMLElement, wordPictureWrapActions(view, picture, true));
        }, 'text-wrap');
        wrap.setAttribute('aria-haspopup', 'menu');
        fields.append(wrap);
      }
    } else if (range && paragraphId) {
      const cellId = text(wordTarget.cell?.id);
      if (table && cellId && obj(obj(obj(snapshot.word).settings).documentProtection).enforcement !== true
        && obj(snapshot.word).trackChanges !== true) {
        const node = documentRoot.querySelector<HTMLElement>('[data-word-cell="' + CSS.escape(cellId) + '"]');
        const rendered = node?.closest<HTMLTableElement>('table[data-word-table]');
        const column = number(wordTarget.cell?.gridColumnIndex) + Math.max(1, number(wordTarget.cell?.colSpan)) - 1;
        const edge = rendered && wordTableRulerEdges(rendered).columns.get(column);
        if (edge) {
          const displayed = Math.round(edge.size * 20) / 20;
          const min = Math.min(displayed, Math.ceil((edge.size + edge.minimum) * 20) / 20);
          const max = Math.max(displayed, Math.floor((edge.size + edge.maximum) * 20) / 20);
          numericField(['列宽', 'Column width'], displayed, { min, max, precision: 20 },
            () => wordTarget.table?.id === table.id && wordTarget.cell?.id === cellId,
            value => edge.command(value - displayed, false));
        }
      }
      const word = obj(snapshot.word);
      const start = range.start.offset, end = range.end.offset;
      const { from, to, across, aligned, parts, paragraphCommand } =
        wordFormattingTarget(list(word.blocks),wordTarget.paragraph,range,start,end);
      // Nested stories have their own local offsets. Never apply an unresolved
      // multi-paragraph selection to only its anchor paragraph.
      if (across && (wordTarget.nestedTextRange || from == null || to == null || from < 0 || to <= from)) return;
      const permitted = wordRangeAllowed(word,parts);
      const format = wordRunFormatting(parts,!across && start === end ? wordTyping?.format : undefined,permitted);
      const { family, size, switches, underline, color } = wordFontControls(tools, format, false, obj(snapshot.word),
        previewWordColor, holdWordColorTarget, previewWordFont, wordTypography);
      fields.append(tools.font(family, size, ...switches, underline, color));
      if (permitted && aligned.length && !wordControlParagraphs.has(paragraphId) && !wordTextBoxParagraphs.has(paragraphId)
        && !wordPageStoryParagraphs.has(paragraphId) && !wordNoteParagraphs.has(paragraphId)) {
        const properties = obj(aligned[0]?.paragraphFormat);
        numericField(['段前间距', 'Spacing before'], number(properties.spaceBefore), { min: 0, max: 100_000, precision: 20 },
          () => wordTarget.paragraph?.id === paragraphId && (!across ||
            wordTarget.revisionRange?.start.paragraphId === range.start.paragraphId &&
            wordTarget.revisionRange.end.paragraphId === range.end.paragraphId &&
            wordTarget.revisionRange.start.offset === start && wordTarget.revisionRange.end.offset === end),
          value => paragraphCommand({ spaceBefore: value })!);
      }
    }
    if (fields.children.length > 1) inspector.append(fields);
  }

  function renderInspector(): void {
    documentRoot.toggleAttribute('data-slide-animation-open',
      document?.format === 'pptx' && document.mode === 'edit' && !slideMasterSelection
      && !properties.hidden && slideInspector === 'animation');
    const active = window.document.activeElement;
    const focusInInspector = active instanceof HTMLElement && inspector.contains(active);
    if (!document || properties.hidden || focusInInspector
      && (document.format === 'docx' && !wordObjectInspector || document.format !== 'docx' && document.format !== 'pptx'
        || active.matches('input,select,textarea'))) return;
    const focusedRow = focusInInspector ? active.closest<HTMLElement>('[data-slide-object]')?.dataset.slideObject : undefined;
    const focusedIndex = focusInInspector ? [...active.parentElement?.children ?? []].indexOf(active) : -1;
    const heading = propertiesTitle.querySelector('span');
    slidePropertyContext.hidden = true;
    if (heading) heading.textContent = local(document.format === 'docx' && wordObjectInspector ? ['选择窗格', 'Selection pane']
      : document.format === 'pptx' && !slideMasterSelection && slideInspector === 'comments'
      ? ['批注', 'Comments'] : document.format === 'pptx' && !slideMasterSelection && slideInspector === 'reading-order'
      ? ['阅读顺序', 'Reading order'] : document.format === 'pptx' && !slideMasterSelection && slideInspector === 'animation'
      ? ['动画', 'Animations'] : document.format === 'pptx' && !slideMasterSelection && slideInspector === 'objects'
        ? ['选择窗格', 'Selection pane'] : document.format === 'pdf' && pdfOcrVisible ? ['扫描识别', 'Scan recognition']
        : document.format === 'pdf' && pdfScanVisible ? ['扫描校正', 'Correct scan'] : ['属性', 'Properties']);
    if (document.format==='xlsx') rememberSheetPropertyGroups();
    inspector.replaceChildren();
    if (document.format === 'docx' && wordObjectInspector) { renderWordObjects(); return }
    const property = (caption: Caption, value: string, parent: HTMLElement = inspector) => {
      if (!value) return;
      const entry = element('div', 'office-property');
      entry.append(element('span', 'muted', local(caption)), element('span', '', value));
      parent.append(entry);
    };
    if (document.format !== 'pptx' || slideMasterSelection || slideInspector === 'objects') property(['文件', 'File'], document.name);
    if (document.format === 'docx') {
      renderWordInspector();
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
      if (wordEditable() && !list(wordPackage.signatures).length && !obj(obj(obj(snapshot.word).settings).documentProtection).enforcement) {
        inspector.append(button(local(['编辑标题和作者', 'Edit title and author']), () => app.act(async () => {
          await commitInput(true);
          await pendingMutation;
          if (document?.format==='docx' && request && wordEditable()) {
            openWordCoreProperties(app,document.name,obj(obj(obj(snapshot.wordPackage).properties).core),
              request.signal,native=>applyCommand({command:native}));
          }
        }),undefined,'text-button'));
      }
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
      const group = (key:string,caption:Caption) => {
        const details = element('details','worksheet-property-group');
        details.dataset.sheetPropertyGroup = key;
        details.open = !collapsedSheetProperties.has(key);
        details.append(element('summary','',local(caption)));
        inspector.append(details);
        return details;
      };
      const selectionGroup = group('selection',['所选单元格','Selected cells']);
      property(['选区', 'Selection'], sheetTarget?.range ?? '',selectionGroup);
      property(['活动格', 'Active cell'], sheetTarget?.value ?? '',selectionGroup);
      const workbookGroup = group('workbook',['工作簿','Workbook']);
      const book = obj(snapshot.workbook);
      const metadata = obj(book.documentProperties);
      const core = obj(metadata.core), extended = obj(metadata.extended);
      property(['源文件类型', 'Source file type'], (text(book.identity) || 'xlsx').toUpperCase(),workbookGroup);
      property(['标题', 'Title'], text(core.title),workbookGroup);
      property(['作者', 'Author'], text(core.creator),workbookGroup);
      property(['主题', 'Subject'], text(core.subject),workbookGroup);
      property(['创建时间', 'Created'], text(core.created),workbookGroup);
      property(['最近修改', 'Modified'], text(core.modified),workbookGroup);
      property(['应用程序', 'Application'], text(extended.Application),workbookGroup);
      property(['公司', 'Company'], text(extended.Company),workbookGroup);
      for (const item of list(metadata.custom)) {
        const name = text(item.name);
        if (name && ['string', 'number', 'boolean'].includes(typeof item.value)) property([name, name], String(item.value),workbookGroup);
      }
      const current = sheets()[sheet];
      const worksheetGroup = group('sheet',['当前工作表','Current worksheet']);
      const sheetKinds: Record<string, Caption> = { worksheet:['工作表', 'Worksheet'], chartSheet:['图表工作表', 'Chart sheet'],
        dialogSheet:['旧式对话表', 'Legacy dialog sheet'], macroSheet:['旧式宏表', 'Legacy macro sheet'] };
      const kind = sheetKinds[text(current?.kind)];
      if (kind) property(['工作表类型', 'Sheet type'], local(kind),worksheetGroup);
      if (current?.macroLocale) property(['宏表区域设置', 'Macro sheet locale'], current.macroLocale === 'international'
        ? local(['国际通用', 'International']) : local(['本地', 'Local']),worksheetGroup);
      for (const item of list(current?.customProperties)) {
        property(['工作表自定义属性', 'Sheet custom property'], [item.name, item.partPath].map(text).filter(Boolean).join(' · '),worksheetGroup);
      }
      const positions = list(current?.paneOrigins).flatMap(item => {
        const row = number(item.row), column = number(item.column);
        return row > 0 && column > 0 ? [sheetColumn(column) + row] : [];
      });
      property(['拆分窗格起点', 'Split pane origins'], positions.join(' · '),worksheetGroup);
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

  function rememberSheetPropertyGroups():void {
    for (const group of inspector.querySelectorAll<HTMLDetailsElement>('[data-sheet-property-group]')) {
      const key = group.dataset.sheetPropertyGroup!;
      if (group.open) collapsedSheetProperties.delete(key); else collapsedSheetProperties.add(key);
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
  function availableWorksheetName(base:string,names:ReadonlySet<string>): string {
    let candidate = base;
    for (let index=2; names.has(candidate.toLocaleLowerCase('und')); index++) {
      const suffix = ' ('+index+')';
      candidate = base.slice(0,31-suffix.length)+suffix;
    }
    return candidate;
  }
  function copySheetToWorkbook(sheetId: string,anchor: HTMLElement): void {
    const location = anchor.getBoundingClientRect();
    let destination: {path:string; source:View; target:View; names:Fields[]; sheetName:string} | undefined;
    openPathPicker(app, {
      kind: 'file', title: local(['复制到工作簿', 'Copy to workbook']), workspace: scope.workspace, accept: app.tr('confirm'),
      confirm: async ([path]) => {
        if (!/\.(?:xlsx|xlsm|xltx|xltm)$/iu.test(path)) throw new Error(local(['请选择 Excel 工作簿','Choose an Excel workbook']));
        if (!document || disposed) return;
        await commitInput(true);
        await pendingMutation;
        const source = document;
        const sheet = sheets().find(item=>item.id===sheetId);
        if (!sheet || sheetView?.hasDraft()) throw new Error(local(['请先确认源工作表中的输入','Finish entering data in the source worksheet first']));
        const target = await app.api<View>('document.open',{ ...scope,path, editor: Boolean(tab.localFile) });
        if (target.id===source.id) throw new Error(local(['请选择另一个工作簿','Choose another workbook']));
        const view = await app.api<{ document:View; content:Fields }>('document.preview',{...scope,id:target.id,view:'workbench'});
        const workbook = obj(view.content.workbook);
        if (obj(workbook.protection).lockStructure===true) throw new Error(local([
          '目标工作簿结构受保护','Destination workbook structure is protected',
        ]));
        destination={path,source,target:view.document,names:list(workbook.sheets),sheetName:text(sheet.name)};
      },
      accepted: () => {
        if (!destination || disposed) return;
        const {path,source,target,names,sheetName} = destination;
        const used = new Set(names.map(item=>text(item.name).toLocaleLowerCase('und')));
        app.form(location,[
          {id:'name',label:local(['新工作表名','New worksheet name']),value:availableWorksheetName(sheetName,used)},
          {id:'position',label:local(['插入位置','Insert position']),value:String(names.length),options:[
            ...names.map((item,index)=>({value:String(index),label:local(['在 '+text(item.name)+' 之前','Before '+text(item.name)])})),
            {value:String(names.length),label:local(['所有工作表之后','After all worksheets'])},
          ]},
          {id:'state',label:local(['可见状态','Visibility']),value:'visible',options:[
            {value:'visible',label:local(['可见','Visible'])},{value:'hidden',label:local(['隐藏','Hidden'])},
          ]},
        ],async values=>{
          const name = values.name?.trim() ?? '';
          if (!name || name.length>31 || /[\\/\[\]*:?]/u.test(name) || used.has(name.toLocaleLowerCase('und'))) {
            throw new Error(local(['请输入唯一且有效的工作表名','Enter a unique valid worksheet name']));
          }
          const address = {...scope,id:target.id};
          const latest = await app.api<View>('document.status',address);
          if (disposed || document?.id!==source.id || document.revision!==source.revision || latest.revision!==target.revision) {
            throw new Error(local(['工作簿已修改，请重新预览复制位置','A workbook changed. Open the copy preview again.']));
          }
          await app.api('document.command',{...address,revision:latest.revision,editOnApply:true,command:{kind:'workbook.copyWorksheetFrom',
            sourceId:source.id,sourceRevision:source.revision,sheetId,name,position:Number(values.position),state:values.state}});
          if (!disposed) await app.openPath(path,tab.workspaceId,undefined,tab);
        },local(['复制工作表','Copy worksheet']));
      },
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
    if (!selected.trim() || (document?.format !== 'pptx' && document?.format !== 'pdf')) return;
    const dialog = element('dialog', 'office-slide-language-assistance');
    dialog.setAttribute('aria-label', local(['所选文字的翻译建议', 'Translate selected text']));
    const review = createWordReviewAssistance(app, scope.session, {
      changed: () => { if (dialog.open && review.pane.hidden) dialog.close() },
      canWrite: expected => Boolean(replace && document?.mode==='edit' && document.revision===expected),
      replaceTranslation:replace,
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
  const wordFindOutline = element('div', 'word-find-outline');
  wordFindOutline.setAttribute('aria-hidden', 'true');
  wordFindOutline.contentEditable = 'false';
  function locateWordFindEnd({ source, offset }: WordFindHit['first'], end: boolean): HTMLElement | undefined {
    return source.nodes.find(node => offset < wordFragmentEnd(node) || end && offset === wordFragmentEnd(node)) ?? source.nodes.at(-1);
  }
  function wordFindRange(hit: WordFindHit): Range | undefined {
    const start = locateWordFindEnd(hit.first, false);
    const end = locateWordFindEnd(hit.last, true);
    if (!start || !end || !documentRoot.contains(start) || !documentRoot.contains(end)) return;
    const a = wordTextPoint(start, hit.first.offset);
    const b = wordTextPoint(end, hit.last.offset);
    const range = window.document.createRange();
    range.setStart(a.node, a.offset);
    range.setEnd(b.node, b.offset);
    return range;
  }
  function refreshWordSearch(): void {
    if (wordSearchFrame || (!wordSearchHits.length && !wordSearchHighlight)) return;
    wordSearchFrame = requestAnimationFrame(() => {
      wordSearchFrame = 0;
      if (wordSearchHits.length && (!wordSearchMatches || wordWindow?.windowed)) {
        const matches = new Highlight();
        for (const hit of wordSearchHits) {
          const range = wordFindRange(hit);
          if (range) matches.add(range);
        }
        CSS.highlights.set('echo-word-find-all', wordSearchMatches = matches);
      }
      const range = wordSearchHighlight?.values().next().value;
      if (!(range instanceof Range) || !documentRoot.contains(range.commonAncestorContainer)) { wordFindOutline.remove(); return }
      const parts = [...range.getClientRects()].filter(box => box.width > 1 && box.height > 1)
        .flatMap(box => {
          const clipped = visibleWordAnchor(box);
          if (!clipped?.width) return [];
          const part = element('span');
          Object.assign(part.style, { left: clipped.left + 'px', top: clipped.top + 'px',
            width: clipped.width + 'px', height: clipped.height + 'px' });
          return [part];
        });
      wordFindOutline.replaceChildren(...parts);
      if (parts.length) {
        if (!wordFindOutline.isConnected) documentRoot.append(wordFindOutline);
      } else wordFindOutline.remove();
    });
  }
  function selectWordSearchRange(range: Range): void {
    CSS.highlights.set('echo-word-find', wordSearchHighlight = new Highlight(range));
    refreshWordSearch();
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
  const pictureViewport = new ResizeObserver(refreshPictureTools);
  pictureViewport.observe(documentRoot);
  viewEvents.signal.addEventListener('abort',()=>pictureViewport.disconnect(),{once:true});
  documentRoot.addEventListener('scroll', refreshWordSearch, { signal: viewEvents.signal, passive: true });
  window.addEventListener('resize', refreshWordSearch, { signal: viewEvents.signal });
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
    const roots=stream?.roots(true) ?? [documentRoot];
    if(previous?.word && !previous.endContainer.isConnected){
      const {page,paragraph,offset}=previous.word;
      const source=roots[page-1]?.querySelector<HTMLElement>('p[data-paragraph="'+CSS.escape(paragraph)+'"]');
      if(source){
        const point=wordTextPoint(source,offset);
        previous={endContainer:point.node,endOffset:point.offset};
      }
    }
    return findWordText(roots, query, previous, paragraph => {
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
      if (document.format === 'pptx') { locateSlideMatch(hit, query); return }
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
    if(wordWindow?.windowed && lastMatch){
      const p=lastMatch.endContainer.parentElement?.closest<HTMLElement>('p[data-paragraph]');
      const page=wordWindow.pageOf(p);
      if(page && p?.dataset.paragraph)lastMatch.word={page,paragraph:p.dataset.paragraph,
        offset:wordSourceOffset(p,{node:lastMatch.endContainer,offset:lastMatch.endOffset})};
    }
    lastFoundText = range?.toString() ?? '';
    clearWordSearch();
    if (range) {
      if (document.format === 'docx') selectWordSearchRange(range);
      selectMatch(range);
    } else app.alert(app.tr('noMatch'));
  }
  function clearWordSearch(): void {
    if (wordSearchHighlight && CSS.highlights.get('echo-word-find') === wordSearchHighlight) CSS.highlights.delete('echo-word-find');
    if (wordSearchMatches && CSS.highlights.get('echo-word-find-all') === wordSearchMatches) CSS.highlights.delete('echo-word-find-all');
    wordSearchHighlight = undefined;
    wordSearchMatches = undefined;
    wordSearchHits = [];
    window.cancelAnimationFrame(wordSearchFrame);
    wordSearchFrame = 0;
    wordFindOutline.remove();
  }
  function dismissWordSearch(keepSelection = false): void {
    const hit = wordSearchHighlight?.values().next().value;
    const selection = window.getSelection();
    if (!keepSelection && hit && selection?.rangeCount) {
      const range = selection.getRangeAt(0);
      if (range.startContainer === hit.startContainer && range.startOffset === hit.startOffset
        && range.endContainer === hit.endContainer && range.endOffset === hit.endOffset) selection.collapseToEnd();
    }
    clearWordSearch();
    lastMatch = undefined;
    lastQuery = lastFoundText = '';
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

  async function printWordDocument(merged?: Fields, mode: 'preview' | 'print' | 'pdf' | 'images' | 'manual' | 'quick' = 'preview'): Promise<void> {
    const directPrint = mode === 'print' || mode === 'manual' || mode === 'quick';
    if (printPreview?.open) return;
    commitInput();
    await pendingMutation;
    if (disposed || document?.format !== 'docx') return;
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
    const selectedWord = selection && wordPrintSelection(word,selection);
    const focus = selection && wordFocusElement();
    const caretPage = focus?.checkVisibility() && focus.getBoundingClientRect().bottom > documentRoot.getBoundingClientRect().top
      && focus.getBoundingClientRect().top < documentRoot.getBoundingClientRect().bottom
      ? Number(focus.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) : undefined;
    const output = <T>(view: 'word-print-pdf'|'word-print-images', base64: string, plan: unknown, signal: AbortSignal) =>
      finishWordPrint(item, signal, () => app.api<View>('document.status', scope, signal),
        revision => app.api<{content:T}>('document.preview', {...scope, view, revision, base64, plan}, signal));
    const dialog = openWordPrintPreview(app, {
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
        const result = await output<{images:import('./office-print.js').PrintedWordImage[]}>('word-print-images', base64, plan, signal);
        return result.content.images;
      },
      read: async (markup, signal, output) => {
        const mode = markup ? 'markup' : 'final';
        const same=merged || mode===currentMode || !hasRevisions;
        if (same && !output.paper && !output.includeHidden && !output.selection && !output.updateFields &&
          !(wordEditable()&&documentRoot.querySelector('[data-word-hidden-run]'))) {
          if (stream) return { ...stream.printSource(signal), comments: list(word.comments) };
          await Promise.allSettled(pictures.values());
          signal.throwIfAborted();
          return { pages, comments: list(word.comments) };
        }
        stream?.preserveFonts(signal);
        const projection = output.updateFields ? await get({view:'word-field-layout',command:{kind:'word.refreshFields',
          pagination:wordFieldPagination(pages,list(word.sections))}},signal) : same?undefined:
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
          const projectedPages = renderWordPapers(wordPrintPaper(projectedWord, output.paper), measuring, markup, true);
          measuring.append(...projectedPages);
          await Promise.allSettled(pictures.values());
          signal.throwIfAborted();
          wordReadingOrder(projectedPages, id + '-print', local);
          return { pages: projectedPages, comments: list(projectedWord.comments) };
        } finally { measuring.remove() }
      },
    });
    printPreview = dialog;
    dialog.addEventListener('close', () => {
      if (printPreview === dialog) printPreview = undefined;
      if (!disposed && selection && item.revision===document?.revision && wordEditable()) {
        documentRoot.focus({preventScroll:true});
        placeWordRange?.(selection,false);
      }
    }, { once:true });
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

  async function addSheetCamera(selection:Pick<SheetSelection,'sheet'|'row'|'column'>,source:string,name:string):Promise<void> {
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

  async function outputSheet(kind:'print'|'pdf',scope:string,range='', parity?: 'odd' | 'even') {
    const signal=viewEvents.signal;
    commitInput();
    await pendingMutation;
    if(disposed||document?.format!=='xlsx')return;
    const {name,revision}=document;
    const current=sheets()[sheet];
    if(!current)return;
    const selected=scope==='selection'&&sheetTarget&&sheetTarget.sheet===current.id?sheetTarget.range:undefined;
    if(scope==='selection'&&!selected)throw new Error(local(['请先选择区域','Select a range first']));
    const sources=scope==='workbook'?sheets().filter(s=>s.state!=='hidden'&&s.state!=='veryHidden'&&(!s.kind||s.kind==='worksheet')):[current];
    const records=[];
    let total=0;
    for(const source of sources){
      const read=async(page:number)=>(await get({view:'print',sheet:source.id,page,...(selected?{range:selected}:{})},signal)).content as unknown as Parameters<typeof renderSheetPaper>[0];
      const first=await read(1);
      records.push({read,first,start:total});
      total+=first.count;
    }
    const numbers = (range.trim() ? pdfPageRange(range,total,total) : Array.from({length:total},(_,i)=>i+1))
      .filter(page => !parity || page % 2 === (parity === 'odd' ? 1 : 0));
    if(!numbers.length)throw new RangeError(local(['请选择有效的导出页码','Choose valid page numbers']));
    const pages:PrintablePage[]=[];
    for(const n of numbers){
      const source=records.find(v=>n>v.start&&n<=v.start+v.first.count)!;
      const page=n===source.start+1?source.first:await source.read(n-source.start);
      const node=await resolveSheetPaper(page,pictureUrl);
      signal.throwIfAborted();
      pages.push({node,width:page.width,height:page.height});
    }
    if(disposed||document?.revision!==revision)throw new Error(local(['工作簿已更新，请重试','Workbook changed. Try again.']));
    if (kind === 'print') {
      try { await printOfficePages(name, pages) }
      finally { if (!disposed) sheetView?.focus() }
      return;
    }
    const progress=element('dialog','spreadsheet-print-preview sheet-export-progress');
    const cancel=new AbortController();
    const title=local(['正在导出 PDF','Exporting PDF']);
    progress.setAttribute('aria-label',title);
    progress.append(element('strong','',title+' · '+pages.length),button(app.tr('cancel'),()=>progress.close()));
    progress.addEventListener('close',()=>cancel.abort(),{once:true});
    window.document.body.append(progress);
    progress.showModal();
    try {
      await exportSheetPrintPdf(name,pages,AbortSignal.any([signal,cancel.signal]));
    } finally {
      progress.close();progress.remove();
      sheetView?.focus();
    }
  }

  async function printSpreadsheet(exportFormat?: 'pdf' | 'png'): Promise<void> {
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
    const exportOptions = (signal: AbortSignal, scope: string) => openSheetPrintOutput({
      name: itemName, pages, scope, selection, current, visible, resource: pictureUrl, signal,
      t: (zh, en) => local([zh, en]), read: async (fields, signal) => {
        if (disposed || document?.format !== 'xlsx' || document.revision !== revision)
          throw new Error(local(['工作簿已变化，请重新预览', 'Workbook changed. Reopen print preview.']));
        return (await get(fields, signal)).content;
      },
    }, exportFormat);
    if (exportFormat) { exportOptions(viewEvents.signal, 'sheet'); return }
    const output = openPdfPrintPreview(itemName, pages);
    output.dialog.classList.add('spreadsheet-print-preview');
    const gridView = sheetView;
    output.dialog.addEventListener('close',()=>{ if (sheetView===gridView) gridView?.focus() },{once:true});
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
    const exportSettings = button(local(['输出设置', 'Export settings']), () => exportOptions(output.signal, scopeSelect.value), 'sliders-horizontal');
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
    output.toolbar.style.flexWrap='wrap';
    output.toolbar.insertBefore(exportSettings, output.print);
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
      output.print.disabled = exportPdf.disabled = exportImage.disabled = exportSettings.disabled = locateGrid.disabled = true;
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
        output.print.disabled = exportPdf.disabled = exportImage.disabled = exportSettings.disabled = locateGrid.disabled = !pages.length;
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
    openSheetCellFormat(app, selection, cellFormatPreview(selection), style => {
      const {mergeCells,...patch}=style;
      const command=Object.keys(patch).length?styleRanges(selection,patch):undefined;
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
    paintWordSaveStatus();
    const unsaved = local(['未保存', 'Unsaved']);
    sheetDirtyStatus.hidden = document.format !== 'xlsx' || !document.dirty;
    sheetDirtyStatus.textContent = unsaved;
    slideDirtyStatus.hidden = document.format !== 'pptx' || !document.dirty;
    slideDirtyStatus.textContent = unsaved;
    pdfPageStatus.hidden = pdfZoomStatus.hidden = document.format !== 'pdf';
    if (document.format!=='pdf') pdfReadingQuality.hidden=true;
    pdfDirtyStatus.hidden = document.format !== 'pdf' || !document.dirty;
    pdfDirtyStatus.textContent = unsaved;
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
        ...(list(obj(snapshot.word).revisions).length || list(obj(snapshot.word).comments).length ? [wordReview.modeButton()] : [])] : document.format === 'xlsx'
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
        return wordFieldPagination(pages, list(value.sections));
      } finally { surface.remove() }
    };
    const initial = measure(word);
    let failure: WordPaginationReport | undefined;
    const result = await settleWordPagination(command, initial, rebuild ? contentsRows : new Set(),
      rebuild ? [] : affectedFields.map(field => text(field.id)), async candidate => {
        const reply = await get({ view: 'word-field-layout', command: candidate });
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
    const floats = new Map<string, WordFloatingFrame>();
    const render: WordRender = { word, markup, printing, deferredImages, floats, textBoxFlows: wordTextBoxFlows(list(word.blocks)) };
    const pages = wordPages(word, viewport, (block, story) => {
      const node = wordBlocks([block], render, story)[0]!;
      if (!story && block.type === 'table') prepareWordFloatingTable(node, block, floats);
      return node;
    }, !printing && wordEditable(), floats, mark =>
      renderWordWatermark(mark, resource => deferredImages ? wordPageImage(resource) : pic(resource)), pictureUrl, hiddenBlocks,
      !printing && viewport===documentRoot ? {cache:wordReflowCache,
        view:{viewId:id,editable:wordEditable(),markup,reviewMode:wordReview.projection,wordLayout,wordFieldCodes,wordIndexMarks,deferredImages,showHidden:show('marks'),
          pixelRatio:window.devicePixelRatio,locale:navigator.language,workbenchTheme:window.document.documentElement.dataset.theme,
          fontEpoch:provisionalFontEpoch,fontFiles:wordTypography?.fontKey,fontFamilies:[...(wordTypography?.families??[])]}} : undefined,
      wordLayoutProfile,transfer);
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
    page.append(mode === 'outline' ? wordOutlineFlow(lines,collapsedHeadings,document?.mode==='edit'?{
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

  function wordDrawingControls(drawing: Fields, drawingId: string, floating: Map<string, WordFloatingFrame> | undefined,
    shape = false): WordDrawingControls {
    const resize: NonNullable<WordDrawingControls['resize']> = (width, height, displacement) => {
      const frame = displacement && floating?.get(drawingId)?.frame;
      const placement = frame && wordFloatingPlacement(frame);
      const simple = placement?.anchor.simple === true && displacement && Math.hypot(displacement.x, displacement.y) > .005;
      const horizontal = text(obj(placement?.anchor.horizontal).relativeFrom);
      const vertical = text(obj(placement?.anchor.vertical).relativeFrom);
      const xReference = simple || displacement?.centered && horizontal === 'character' && Math.abs(displacement.x) > .005 ? 'page' : undefined;
      const yReference = simple || displacement?.centered && ['line', 'paragraph'].includes(vertical) && Math.abs(displacement.y) > .005 ? 'page' : undefined;
      const position = placement && displacement ? {
        ...(xReference || Math.abs(displacement.x) > .005 ? { horizontalOffset: wordFloatingOffset(placement, 'x', placement.x + displacement.x * 4 / 3, xReference) } : {}),
        ...(yReference || Math.abs(displacement.y) > .005 ? { verticalOffset: wordFloatingOffset(placement, 'y', placement.y + displacement.y * 4 / 3, yReference) } : {}),
        ...(xReference ? { horizontalRelativeFrom: xReference } : {}),
        ...(yReference ? { verticalRelativeFrom: yReference } : {}),
      } : {};
      return applyCommand({ command: { kind: 'word.setImageProperties', drawingId, width, height, ...position } });
    };
    return {
      label: local(shape ? ['调整形状大小', 'Resize shape'] : ['调整图片大小', 'Resize picture']),
      rotationLabel: local(shape ? ['旋转形状', 'Rotate shape'] : ['旋转图片', 'Rotate picture']),
      signal: request?.signal, floating: Boolean(floating), rotatedFrame: shape,
      resize: shape && drawing.noResize === true ? undefined : resize,
      rotate: shape && drawing.noRotate === true ? undefined
        : rotation => applyCommand({ command: { kind: 'word.setImageProperties', drawingId, rotation } }),
      failed: error => app.act(() => { throw error }),
    };
  }

  function wordBlocks(blocks: Fields[], render: WordRender, story = false, cell = false, autoCellHeight = false): HTMLElement[] {
    const compatibility = obj(obj(render.word.settings).legacyCompatibility);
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
      if (block.drawingKind === 'retained') {
        const placeholder = element('div', 'word-preserved-object');
        placeholder.contentEditable = 'false';
        placeholder.dataset.wordRetained = text(block.drawingId || block.id);
        placeholder.style.inlineSize = Math.max(0, number(block.width)) + 'pt';
        placeholder.style.blockSize = Math.max(0, number(block.height)) + 'pt';
        placeholder.setAttribute('role', 'img');
        placeholder.setAttribute('aria-label', text(block.alt || block.name) || local(['保留的对象', 'Preserved object']));
        if (!printing) placeholder.textContent = placeholder.getAttribute('aria-label');
        if (block.hidden) placeholder.hidden = true;
        return placeholder;
      }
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
        wordTableSize(table, block, widths, cell);
        const cellBorders = new Map<HTMLTableCellElement, WordTableCellBorderSource>();
        let previousMerges = new Map<string, HTMLTableCellElement>();
        const firstDataRow = rows.findIndex(row => row.repeatHeader !== true);
        for (const [index, row] of rows.entries()) {
          const tr = element('tr');
          if (!story && typeof row.id === 'string') { tr.dataset.wordRow = row.id; if (!printing) wordNodes.set(row.id, row) }
          const header = firstDataRow < 0 || index < firstDataRow;
          if (header) tr.dataset.wordRepeatHeader = '';
          if (typeof row.cantSplit === 'boolean') tr.dataset.wordCanSplit = String(!row.cantSplit);
          if (row.heightRule === 'exact') tr.dataset.wordRowHeightRule = 'exact';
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
            const children = wordBlocks(list(cell.blocks), render, story, true, row.heightRule==='auto' || typeof row.height!=='number');
            applyWordContextSpacing(list(cell.blocks).filter(block=>block.inParagraph!==true), children, true);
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
        resolveWordTableBorders(table, block, cellBorders, !printing && !story);
        constrainWordTableRows(table);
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
      const sizePt=number(list(block.runs)[0]?.fontSize)||11;
      paintWordParagraphWidth(paragraph,style,sizePt,block.alignment);
      const leading=style.lineRule==='exact'?number(style.lineSpacing):style.lineRule==='atLeast'?
        Math.max(sizePt*1.2,number(style.lineSpacing)):sizePt*1.2*(number(style.lineSpacing)||1);
      const gap=(key:string)=>style[key+'Auto']===true ? 14 :
        typeof style[key+'Lines']==='number'?number(style[key+'Lines'])*leading:style[key];
      paragraph.style.marginTop = points(gap('spaceBefore')) || '0px';
      paragraph.style.marginBottom = points(gap('spaceAfter')) || '0px';
      if (typeof style.lineSpacing === 'number') {
        paragraph.style.lineHeight = style.lineRule === 'exact' || style.lineRule === 'atLeast'
          ? points(style.lineSpacing) : String(style.lineSpacing);
        paragraph.dataset.wordLineRule = text(style.lineRule || 'auto');
      }
      const paper = obj(block.wordPageLayout ?? word.pageLayout);
      const direction = text(style.textDirection ?? paper.textDirection);
      const vertical = wordVerticalParagraph(direction);
      const grid = obj(paper.grid);
      // Snap only the rendered end of horizontal lines. The authored indent
      // stays available for the dialog and ruler. Resolve percentages in the
      // current column so that a resize or page split can reflow the margin.
      if (!vertical && style.adjustRightIndent!==false && (grid.type==='linesAndChars'||grid.type==='snapToChars')) {
        const cell=sizePt+number(grid.characterSpace)/4096;
        const {end}=wordParagraphInsets(style,sizePt);
        if (cell>0) paragraph.style.marginInlineEnd='calc(100% - round(down, 100% - '+end+'pt, '+cell+'pt))';
      }
      const gridPitch = style.snapToGrid !== false && ['lines','linesAndChars','snapToChars'].includes(text(grid.type))
        && style.lineRule !== 'exact' ? number(grid.linePitch) : 0;
      if (gridPitch > 0) {
        const minimum = style.lineRule === 'atLeast' ? number(style.lineSpacing) : gridPitch;
        const pitch = Math.ceil(Math.max(minimum, gridPitch) / gridPitch) * gridPitch;
        paragraph.dataset.wordGridPitch = String(pitch);
        paragraph.style.setProperty('--word-grid-pitch',pitch+'pt');
        paragraph.style.lineHeight = pitch + 'pt';
      }
      if (vertical) {
        paragraph.dataset.wordVerticalFlow = direction;
        const sideways=!style.textDirection&&!grid.manuscript&&(direction==='tbRl'||direction==='btLr');
        paragraph.style.writingMode = sideways && vertical.reverse ? 'sideways-lr' : vertical.mode;
        paragraph.style.textOrientation = sideways ? 'sideways' : vertical.orientation;
        if (vertical.reverse&&!sideways) paragraph.dir = 'rtl';
        const margins = obj(paper.margins);
        const bodyHeight = number(paper.height) - number(margins.top) - number(margins.bottom);
        paragraph.style.inlineSize = 'max-content';
        paragraph.style.maxInlineSize = Math.max(10, bodyHeight || 380) + 'pt';
      }
      if (style.suppressAutoHyphens === true || obj(obj(word.settings).flags).autoHyphenation === false) paragraph.style.hyphens = 'manual';
      else if (obj(obj(word.settings).flags).autoHyphenation === true) paragraph.style.hyphens = 'auto';
      paragraph.lang = text(obj(word.defaultLanguage).language);
      const lineRules=docxLineRules(style,compatibility,text(block.text),wordLayoutProfile);
      if (lineRules.eastAsian) {
        const language = list(block.runs).find(run => typeof run.eastAsiaLanguage === 'string')?.eastAsiaLanguage;
        paragraph.lang = text(language || obj(word.defaultLanguage).eastAsia) || paragraph.lang || 'zh';
      }
      if (lineRules.lineBreak) paragraph.style.lineBreak = lineRules.lineBreak;
      if (lineRules.overflowWrap) paragraph.style.overflowWrap = lineRules.overflowWrap;
      if (lineRules.wordBreak) paragraph.style.wordBreak = lineRules.wordBreak;
      if (lineRules.source!=='standard') paragraph.dataset.wordBreakProfile = lineRules.source;
      if (typeof style.topLinePunctuation === 'boolean') paragraph.style.setProperty('text-spacing-trim',style.topLinePunctuation ? 'trim-start' : 'space-all');
      else if (word.characterSpacingControl==='doNotCompress') paragraph.style.setProperty('text-spacing-trim','space-all');
      else if (word.characterSpacingControl==='compressPunctuation' || word.characterSpacingControl==='compressPunctuationAndJapaneseKana')
        paragraph.style.setProperty('text-spacing-trim','normal');
      if (style.overflowPunctuation === false) paragraph.style.setProperty('hanging-punctuation','none');
      if (style.textAlignment && style.textAlignment !== 'auto')
        paragraph.style.setProperty('--word-text-align',style.textAlignment === 'center' ? 'middle' : text(style.textAlignment));
      if (style.suppressLineNumbers === true) paragraph.dataset.wordSuppressLines = '';
      // Authored values, exact leading and the page grid take precedence.
      // Legacy line-break profiles use the closest rules supported by Blink.
      if ((compatibility.noLeading || compatibility.spacingInWholePoints || cell && compatibility.adjustLineHeightInTable)
        && !gridPitch && style.lineRule !== 'exact' && style.lineRule !== 'atLeast') {
        const scale=number(style.lineSpacing)||1;
        if (compatibility.noLeading) paragraph.style.lineHeight=String(scale);
        else if (cell && compatibility.adjustLineHeightInTable) paragraph.style.lineHeight=String(scale*1.2);
        if (compatibility.spacingInWholePoints)
          paragraph.style.lineHeight=Math.max(1,Math.round(sizePt*scale*(compatibility.noLeading?1:1.2)))+'pt';
      }
      if (compatibility.doNotWrapTextWithPunct && style.overflowPunctuation===undefined)
        paragraph.style.setProperty('hanging-punctuation','none');
      prepareWordParagraphSurface(paragraph, style);
      const runs = list(block.runs);
      const parentControl = !story && block.parentContentControlId
        ? list(word.contentControls).find(control => control.contentControlId === block.parentContentControlId) : undefined;
      const blockWidget = parentControl && ['dropdown', 'combo-box', 'date', 'checkbox'].includes(text(parentControl.type))
        ? text(parentControl.contentControlId) : '';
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
          if (typeof note.customMark === 'string') marker.dataset.wordCustomMark = note.customMark;
          if (note.brackets) marker.dataset.wordNoteBrackets = '';
          marker.dataset.wordNoteRef = note.noteType + ':' + note.noteId;
          marker.setAttribute('aria-label', note.noteType === 'footnote' ? local(['脚注', 'Footnote']) : local(['尾注', 'Endnote']));
          paragraph.append(marker);
          continue;
        }
        const instruction = text(run.field);
        const fieldCodeVisible = !!instruction && (wordFieldCodes || wordIndexMarks && /^XE(?:\s|$)/iu.test(instruction)) && document?.mode === 'edit' && !printing;
        if (fieldCodeVisible && run.fieldContinuation) continue;
        const span = element('span', '', fieldCodeVisible ? '{ ' + (text(run.fieldCode) || instruction) + ' }' : text(run.text));
        if (obj(run.storyReferenceMark).brackets) span.hidden=true;
        if (style.textAlignment && style.textAlignment !== 'auto') span.style.verticalAlign = 'var(--word-text-align)';
        const enclosure = !fieldCodeVisible && /^\s*EQ\s+\\o\\ac\(([○□△◇]),/iu.exec(instruction);
        if (enclosure) span.dataset.wordEnclosure = enclosure[1];
        if (obj(run.break).kind === 'line') span.dataset.wordSoftBreak = '';
        if (run.positionalTab) {
          const tab = obj(run.positionalTab);
          span.dataset.wordPositionalTab = text(tab.alignment);
          span.dataset.wordTabRelativeTo = text(tab.relativeTo);
          span.dataset.wordTabFill = text(tab.leader);
        }
        if (story && !printing && /^DATE(?:\s|$)/iu.test(instruction)) {
          span.title = local(['自动更新日期','Dynamic date']) + ' · ' + instruction;
        }
        if (typeof run.fieldId === 'string') {
          span.dataset.wordFieldId = run.fieldId;
          if (!printing && /^MERGEFIELD(?:\s|$)/iu.test(instruction.trimStart())) span.dataset.wordMergeField = '';
          if (!printing && !fieldCodeVisible && instruction.trimStart().startsWith('=') && run.text === '#DIV/0!') {
            span.title = local(['公式的除数不能为零', 'Cannot divide by zero']);
            span.setAttribute('aria-description',span.title);
          }
          const reference = !printing && (render.missingReferences ??= wordMissingReferences(word)).get(run.fieldId);
          if (reference) {
            span.dataset.wordMissingReference = reference;
            span.title = local(['找不到引用源', 'Reference source not found']) + ' · ' + reference;
          }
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
        if (!fieldCodeVisible && run.fieldLocked !== true && field && (story && field === 'STYLEREF' || ['PAGE', 'NUMPAGES', 'PAGEREF', 'SECTION', 'SECTIONPAGES'].includes(field))) {
          if (run.fieldContinuation) continue;
          span.dataset.wordPageField = field;
          span.dataset.wordFieldInstruction = instruction;
        }
        const appearance = { ...run, ...obj(run.style) };
        if(!printing){
          if(appearance.themeColor && !appearance.themeTint && !appearance.themeShade)span.dataset.wordThemeInk=text(appearance.themeColor);
          const fonts=obj(appearance.fontReferences);
          const eastern=/[\u3000-\u9fff\uf900-\ufaff]/u.test(text(run.text));
          const face=text(eastern?fonts.eastAsiaTheme:fonts.asciiTheme??fonts.hAnsiTheme);
          if(/^(major|minor)/u.test(face))span.dataset.wordThemeFace=eastern?'east':face.slice(0,5);
        }
        if (!printing && typeof appearance.styleId === 'string') setWordClipboardStyle(span, wordClipboardStyles(word), appearance.styleId, appearance);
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
        if(typeof appearance.glyphFill==='object'||outline.transparency||outline.endColor||appearance.glyphDepth||appearance.glyphGlow||appearance.glyphShadow||appearance.glyphReflection)
          paintGlyphEffects(span,appearance);
        const size = number(appearance.fontSize ?? appearance.fontSizePt);
        if (appearance.verticalAlign === 'superscript' || appearance.verticalAlign === 'subscript') {
          span.style.verticalAlign = appearance.verticalAlign === 'superscript' ? 'super' : 'sub';
          span.style.fontSize = size >= 1 ? points(size * .75) : '.75em';
        }
        if (size >= 1 && size <= 1638) {
          span.classList.add('word-run');
          span.style.setProperty('--run-size', size + 'pt');
        }
        if (appearance.hidden) span.dataset.wordHiddenRun='';
        if ((appearance.hidden === true && (printing ? word.includeHiddenText!==true : !wordEditable() || !show('marks'))) || (appearance.webHidden === true && render.webLayout)) span.hidden = true;
        if (appearance.hidden && !span.hidden && !printing) span.style.borderBottom = '1px dotted currentColor';
        if (appearance.emphasis) paintWordEmphasis(span, appearance.emphasis);
        paintWordRunFonts(span, appearance, wordTypography);
        if (autoCellHeight && !vertical && !gridPitch && style.lineRule==='auto' && compatibility.useFELayout
            && !compatibility.noLeading && !compatibility.adjustLineHeightInTable && !compatibility.spacingInWholePoints) {
          const line=wordTableIdeographicLine(appearance,wordTypography);
          if (line) {
            span.style.lineHeight=points(line*(number(style.lineSpacing)||1));
            paragraph.dataset.wordEastAsianCellLine='';
          }
        }
        const ruby = obj(run.ruby);
        if (!list(ruby.annotationRuns).length) {
          paintWordEastAsianLayout(span, obj(appearance.eastAsianLayout), Boolean(vertical), ['lrTbV', 'tbV'].includes(direction));
          if(!vertical && typeof appearance.fitWidth==='number' && !fieldCodeVisible && !run.image && !run.math) {
            fitWordText(span,appearance.fitWidth,text(appearance.fitGroup));
          } else if(!vertical && typeof appearance.scaling==='number' && !fieldCodeVisible && !run.image && !run.math)
            scaleWordText(span,appearance.scaling);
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
        const editMath = !story && !printing && wordEditable() && word.trackChanges !== true && !run.revision
          && obj(obj(word.settings).documentProtection).enforcement !== true;
        const math = renderWordMath(obj(run.math), editMath ? local(['编辑公式项', 'Edit equation term']) : undefined,
          editMath ? local(['填写公式占位符', 'Fill equation placeholder']) : undefined);
        if (math) {
          paragraph.dataset.wordContainsMath='';
          const family = wordFormulaFont(obj(run.math))||wordMathFont(obj(word.mathSettings));
          if (family) math.style.fontFamily = wordFontFamily(family, wordTypography) + ', var(--word-math-fallback)';
          const ordinal = obj(run.math).ordinal;
          const paragraphId = text(block.id);
          let linear: HTMLInputElement | undefined;
          if (editMath && typeof ordinal === 'number' && paragraphId) {
            span.dataset.wordEquationOrdinal = String(ordinal);
            span.tabIndex = 0;
            span.setAttribute('aria-label', local(['选择数学公式', 'Select equation']));
            linear = equationModes.edit({ paragraphId, ordinal });
            span.contentEditable = 'false';
          }
          span.replaceChildren(linear ?? math);
          if (editMath && !linear && typeof ordinal === 'number' && paragraphId) {
            const address = {paragraphId,ordinal};
            equationHandles(span,local,()=>revealWordEquation(address,true),anchor=>{
              const previous=selectedTerm?.isConnected && span.contains(selectedTerm) ? selectedTerm as MathMLElement : span;
              revealWordEquation(address);
              app.popups.menu(anchor.getBoundingClientRect(),[
                {label:local(['线性输入','Linear input']),run:()=>app.act(()=>switchWordEquationView(true,address))},
                {label:local(['LaTeX 输入','LaTeX input']),run:()=>openWordLatex(anchor,address)},
                {label:local(['编辑第一项','Edit first term']),run:()=>{editWordEquationSlot(span.querySelector('[data-word-math-slot][tabindex]'))}},
              ],{onClose:()=>{if(previous.isConnected)previous.focus({preventScroll:true})}});
            },(x,y)=>{
              const hit=window.document.elementFromPoint(x,y);
              if(!hit||!documentRoot.contains(hit)||hit.closest('[data-word-equation-ordinal],table,header,footer'))return;
              const range=window.document.caretRangeFromPoint(x,y);
              const to=range&&wordPaperPoint(documentRoot,range.startContainer,range.startOffset);
              if(to&&span.isConnected&&wordEditable())app.act(()=>applyCommand({command:{kind:'word.moveMath',...address,destination:to.paragraphId,offset:to.offset}}));
            });
          }
        }
        const chartDrawing = image.drawingKind === 'chart';
        const diagramDrawing = image.drawingKind === 'diagram';
        const textBoxDrawing = image.drawingKind === 'text-box' && Boolean(image.box);
        const inkDrawing = image.drawingKind === 'ink';
        const groupDrawing = image.drawingKind === 'word-canvas' || image.drawingKind === 'locked-canvas' || image.drawingKind === 'shape-group';
        const nativeShape = image.drawingKind === 'shape' && Boolean(obj(image.geometryDetail).kind);
        const legacyDrawing = image.compatibilityMode === 'vml';
        const legacyShape = legacyDrawing && image.drawingKind === 'shape';
        const legacyPicture = legacyDrawing && !legacyShape;
        const graphic = chartDrawing || diagramDrawing || textBoxDrawing || nativeShape || groupDrawing;
        const graphicId = graphic ? text(image.drawingId) : '';
        const pictureId = image.inParagraph === true && !graphic && !inkDrawing && !groupDrawing && !legacyShape && !nativeShape ? text(image.drawingId) : '';
        const canEditPicture = pictureId && !legacyPicture && !story && !printing && wordEditable();
        const canEditGraphic = graphicId && !story && !printing && wordEditable();
        const floatingId = pictureId || graphicId || (inkDrawing || groupDrawing || legacyShape || nativeShape ? text(image.drawingId) : '');
        const float = !story && (printing || document?.mode === 'edit' || wordLayout === 'pages')
          && floatingId && image.placement === 'floating' && image.anchor ? floats : undefined;
        let rendered = chartDrawing ? renderWordChart(image, local(['无法渲染图表', 'Chart preview unavailable']),
          canEditGraphic && request?.signal ? {
            signal: request.signal, label: local,
            ...(!word.trackChanges && obj(obj(word.settings).documentProtection).enforcement !== true ? {
              moveLegend: (position: 'left' | 'right' | 'top' | 'bottom') => command({
                command: { kind: 'word.updateChart', drawingId: graphicId, legend: { position } },
              }),
            } : {}),
          } : undefined)
          : diagramDrawing ? renderWordDiagram(image, local(['无法渲染 SmartArt', 'SmartArt preview unavailable']))
          : textBoxDrawing ? renderWordTextBox(image, render.textBoxFlows, canEditGraphic && word.trackChanges !== true
            ? (node, fragment) => {
              const { source, drawingId, index, offset } = fragment;
              const id = wordBoxParagraphId(drawingId, index);
              node.dataset.paragraph = id;
              node.dataset.wordPaperText = '';
              if (offset) node.dataset.wordFragmentStart = String(offset);
              wordTextBoxParagraphs.set(id, { drawingId, index });
              wordNodes.set(id, { ...source, id, type: 'paragraph' });
            } : undefined)
          : inkDrawing ? renderWordInk(image, local(['墨迹', 'Ink']))
          : groupDrawing ? renderWordShapeGroup(image, local(image.drawingKind === 'locked-canvas'
            ? ['锁定画布', 'Locked canvas'] : image.drawingKind === 'word-canvas'
              ? ['绘图画布', 'Drawing canvas'] : ['图形组', 'Drawing group']), picture)
          : nativeShape ? renderWordShape(image, local(['形状', 'Shape']), !story && !printing && wordEditable(),
            canEditGraphic && request?.signal && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true ? {
              signal: request.signal, label: index => local(['调整形状 ' + index, 'Adjust shape ' + index]),
              commit: (handle, values) => command({ command: { kind: 'word.setImageProperties', drawingId: graphicId, shapeAdjustment: { handle, values } } }),
              pathLabel: local, editPath: shapePathPoint => command({ command: { kind: 'word.setImageProperties', drawingId: graphicId, shapePathPoint } }),
              transform: !image.connector && (image.noResize !== true || image.noRotate !== true)
                ? wordDrawingControls(image, graphicId, float, true) : undefined,
            } : undefined)
          : legacyShape ? renderWordVmlShape(image, local(['旧图形', 'Legacy shape']))
          : resource && image.inParagraph === true
          ? renderWordPicture(image, picture(resource, undefined, undefined, text(image.fallbackResourceId)),
            canEditPicture && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true ? {
            ...wordDrawingControls(image, pictureId, float),
            ratio: () => image.lockAspect===true,
            quick: {local, crop:()=>startWordPictureCrop(pictureId), rotate:()=>command({command:{
              kind:'word.setImageProperties', drawingId:pictureId, rotation:(number(image.rotation)+90)%360,
            }})},
            layout: {
              label: local(['布局选项', 'Layout options']),
              open: anchor => {
                if (wordTarget.picture?.drawingId === pictureId && wordEditable()) app.popups.menu(anchor, wordPictureWrapActions(view, image, true));
              },
            },
            ...(float ? { anchor: {
              label: obj(image.anchor).locked === true ? local(['图片锚点已锁定', 'Picture anchor is locked']) : local(['拖动图片锚点', 'Drag picture anchor']),
              locked: obj(image.anchor).locked === true,
              at: wordAnchorParagraphAt,
              move: paragraph => applyCommand({ command: { kind: 'word.moveImageAnchor', drawingId: pictureId, paragraphId: paragraph.dataset.paragraph, offset: 0 } }),
            } } : {}),
          } : undefined)
          : resource ? picture(resource, number(image.width) || undefined, number(image.height) || undefined, text(image.fallbackResourceId)) : span;
        if (canEditGraphic && image.drawingKind === 'locked-canvas') {
          const frame: HTMLElement = rendered;
          const notice = local(['画布已锁定，无法单独编辑其中的图形。', 'The canvas is locked. Its shapes cannot be edited individually.']);
          frame.title = notice;
          frame.setAttribute('aria-description', notice);
          frame.contentEditable = 'false';
          frame.tabIndex = 0;
          frame.addEventListener('click', event => {
            if (event.button || event.altKey || event.ctrlKey || event.shiftKey || event.metaKey) return;
            event.preventDefault();
            event.stopPropagation();
            window.getSelection()?.removeAllRanges();
            selectWord(frame);
            frame.focus({ preventScroll: true });
            syncRibbon();
          });
        }
        if (textBoxDrawing && canEditGraphic && !printing && !story) {
          // Floating drawings are replaced below with a zero-size origin in
          // the paragraph. Keep the actual frame for layout and overflow.
          const frame = rendered;
          const surface = frame.querySelector<HTMLElement>('.word-text-box-story');
          const resizeSurface = surface ?? (frame.dataset.wordArt ? frame : undefined);
          if (resizeSurface && request?.signal && image.noResize !== true && word.trackChanges !== true
            && obj(obj(word.settings).documentProtection).enforcement !== true && number(image.width)>0 && number(image.height)>0) {
            mountWordDrawingControls(frame, resizeSurface, image, number(image.width), number(image.height), {
              ...wordDrawingControls(image, graphicId, float, true),
              label: local(['调整文本框大小', 'Resize text box']), rotate: undefined,
            });
          }
          requestAnimationFrame(() => {
            if (!frame.isConnected) return;
            const block = surface;
            if (!block) return;
            const overflow = block.scrollWidth > block.clientWidth + 1 || block.scrollHeight > block.clientHeight + 1;
            frame.toggleAttribute('data-word-box-overflow', overflow);
            if (overflow) frame.title = local(['文字溢出，请放大文本框或链接到空文本框','Text overflows. Enlarge the box or link to an empty box.']);
          });
        }
        if (legacyPicture) rendered.dataset.wordVmlImage = pictureId;
        if (!story && !printing && wordEditable() && word.trackChanges !== true
          && obj(obj(word.settings).documentProtection).enforcement !== true && wordCanGroup(image)) {
          rendered.dataset.wordGroupMember = text(image.drawingId);
          rendered.dataset.wordGroupKind = text(image.drawingKind) || 'image';
          rendered.toggleAttribute('data-word-group-fixed-size', image.noResize === true);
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
          else if (diagramDrawing) {
            rendered.dataset.wordDiagram = graphicId;
            bindDiagramNodes(rendered, image, frame => {
              selectWord(frame);
              syncRibbon();
              officeRibbon.activate('word-diagram');
            });
          }
          else if (textBoxDrawing) rendered.dataset.wordTextBox = graphicId;
          rendered.tabIndex = 0;
          wordGraphics.set(graphicId, image);
        }
        const contentControl = obj(run.contentControl);
        const controlRun = text(contentControl.id) || blockWidget;
        if (!printing && controlRun) {
          rendered.dataset.wordControlRun = controlRun;
        }
        if (image.hidden === true && rendered !== span) {
          rendered.hidden = true;
          rendered.dataset.wordDrawingHidden = '';
        }
        if (float && image.hidden !== true) {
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
        const relativeFile=/^\.\.?\//u.test(href);
        if (href.startsWith('#') || external || relativeFile) {
          const link = element('a', 'office-word-link');
          // Local file references are stored in OOXML only. A DOM href would
          // resolve them against the workbench URL instead of the document.
          if (!relativeFile) link.href = external ?? href;
          if (!printing) {
            link.title = text(run.linkTip) || href;
            if (!run.fieldId && !story && !controlRun && !contentControl.id && typeof run.text === 'string' && run.text) {
              link.dataset.wordDirectLink = href;
            }
          }
          if (external) { link.target = '_blank'; link.rel = 'noopener noreferrer' }
          else if (!relativeFile) link.dataset.wordBookmarkRef = href.slice(1);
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
      if (typeof style.autoSpaceEastAsianLatin === 'boolean' || typeof style.autoSpaceEastAsianNumber === 'boolean') {
        paintWordAutospace(paragraph,style.autoSpaceEastAsianLatin===true,style.autoSpaceEastAsianNumber===true);
      }
      if (!printing && blockWidget && !runs.length) {
        const empty=element('span','',local(['请选择','Choose']));
        empty.dataset.wordControlRun=blockWidget;
        empty.dataset.wordInlineLength='0';
        paragraph.append(empty);
      }
      if (!printing) mountWordPaperControls(paragraph, runs);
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
      if (style.overflowPunctuation === true) paintWordHangingPunctuation(paragraph);
      if (!printing && !story && wordEditable() && typeof block.id === 'string') {
        const ordinary = isWordTextEditable(list(sourceParagraph.runs));
        if (ordinary || sourceParagraph.revision === undefined && list(sourceParagraph.runs).some(run => text(run.text) && isWordTextEditable([run]))) {
          paragraph.dataset.wordPaperText = '';
        }
        // Keep Blink's editing host focused from the first key. A nested tab stop
        // hands focus to the paper after the first preedit and resets macOS Pinyin.
        if (ordinary && !block.wordSourceParagraph) paragraph.dataset.inlineEditable = '';
      }
      if (!printing && document?.mode==='edit' && parentControl && ['text','plain-text','rich-text'].includes(text(parentControl.type))
          && text(parentControl.text)===text(block.text) && typeof block.id==='string') {
        const label=text(parentControl.title)||text(parentControl.type);
        const controlId=text(parentControl.contentControlId);
        paragraph.dataset.wordControlId=controlId;
        if(wordDesignMode && wordEditable()) paragraph.dataset.wordControlDesign=label;
        if(isWordFillControl(parentControl) && wordReview.mode==='markup' && !wordMailMerge?.previewing) {
          paragraph.dataset.wordFocusedControlLabel=label;
          paragraph.dataset.wordFillControl=controlId;
          paragraph.dataset.wordTextControl='';
          paragraph.dataset.wordPaperText='';
          paragraph.setAttribute('role','textbox');
          paragraph.setAttribute('aria-label',label);
          paragraph.setAttribute('aria-multiline',String(parentControl.type==='rich-text'||parentControl.multiline===true));
          if(wordFormsProtected())paragraph.contentEditable='true';
          const source=wordNodes.get(block.id)??block;
          wordNodes.set(block.id,{...source,wordPlainTextControl:parentControl.type!=='rich-text'});
          wordControlParagraphs.set(block.id,parentControl);
        } else {
          paragraph.contentEditable='false';
          delete paragraph.dataset.wordPaperText;
          delete paragraph.dataset.inlineEditable;
        }
      }
      return paragraph;
    });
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
        if (document?.mode === 'edit' && wordReview.mode === 'markup' && !wordMailMerge?.previewing && isWordFillControl(control)) {
          current.dataset.wordFillControl = id;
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
              activateWordPaperControl(view, anchor, control);
            };
            anchor.addEventListener('click', activate);
            anchor.addEventListener('keydown', event => {
              if (!event.isComposing && !event.repeat && (event.key === 'Enter' || event.key === ' ')) activate(event);
            });
          }
        } else if (!isWordFillControl(control)) {
          current.contentEditable = 'false';
          current.title = local(['此内容控件已锁定', 'This content control is locked']);
        }
      }
      current.append(part);
    }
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
  function moveWordEquationSlot(event: KeyboardEvent): boolean {
    if (!wordEditable() || event.metaKey || event.ctrlKey || event.altKey || !(event.target instanceof Element)) return false;
    const frame = event.target.closest<HTMLElement>('[data-word-equation-ordinal]');
    const current = event.target.closest<MathMLElement>('[data-word-math-slot]');
    if (!frame || (!current && event.target !== frame)) return false;
    const editableSlot = '[data-word-math-slot][tabindex]';
    const slots = [...frame.querySelectorAll<MathMLElement>(editableSlot)].filter(slot => !slot.querySelector(editableSlot));
    if (!slots.length) return false;
    const index = current ? slots.indexOf(current) : -1;
    if (current && index>=0 && !event.isComposing && event.key==='Backspace') {
      const term=equationTermCommand(current);
      if (term?.expected){
        const value=[...term.expected].slice(0,-1).join('');
        app.act(()=>applyCommand({command:{...term,text:value}}));
      } else slots[index-1]?.focus({preventScroll:true});
      return true;
    }
    const tab = event.key === 'Tab';
    const next = () => {
      if (tab) return slots[index < 0 ? event.shiftKey ? slots.length - 1 : 0 : index + (event.shiftKey ? -1 : 1)];
      if (!current) return undefined;
      if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') return slots[index + (event.key === 'ArrowLeft' ? -1 : 1)];
      if (event.key !== 'ArrowUp' && event.key !== 'ArrowDown') return undefined;
      const source = current.getBoundingClientRect();
      const direction = event.key === 'ArrowDown' ? 1 : -1;
      // A script's base is often closer than its opposite limit. Prefer
      // the other script, or the same matrix column, before comparing
      // distances. Within a nested script retain the nearer vertical slot.
      const pair = current.closest('msubsup, munderover, mmultiscripts');
      const lower = pair?.children[pair.localName === 'mmultiscripts' ? 2 : 1];
      const upper = lower?.nextElementSibling;
      const from = direction === 1 ? upper : lower;
      const to = direction === 1 ? lower : upper;
      const cell = current.closest('mtd');
      const row = cell?.parentElement;
      const column = cell && row ? [...row.children].indexOf(cell) : -1;
      const adjacent = direction === 1 ? row?.nextElementSibling : row?.previousElementSibling;
      const aligned = from?.contains(current) ? to : column >= 0 ? adjacent?.children[column] : undefined;
      const candidates = slots.flatMap(slot => {
        const box = slot.getBoundingClientRect();
        const distance = (box.top + box.height / 2 - source.top - source.height / 2) * direction;
        if (distance <= 1) return [];
        const horizontal = Math.abs(box.left + box.width / 2 - source.left - source.width / 2);
        const paired = aligned?.contains(slot) || (from?.contains(current) && from.contains(slot));
        return [{ slot, priority: paired ? 0 : 1, score: distance + horizontal * .4 }];
      });
      return candidates.sort((a, b) => a.priority - b.priority || a.score - b.score)[0]?.slot;
    };
    const target = next();
    if (target) {
      target.focus({ preventScroll: true });
      target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      return true;
    }
    if (!tab && (event.key !== 'Escape' || !current)) return Boolean(current && /^Arrow/u.test(event.key));
    const boundary = window.document.createRange();
    if (tab && event.shiftKey) boundary.setStartBefore(frame); else boundary.setStartAfter(frame);
    boundary.collapse(true);
    const point = wordPaperPoint(documentRoot, boundary.startContainer, boundary.startOffset);
    return Boolean(point && placeWordRange?.({ start: point, end: point }, true));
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
  function openWordLatex(anchor:HTMLElement,address=selectedEquation) {
    if (!address || !wordEditable()) return;
    const run = list(wordNodes.get(address.paragraphId)?.runs).find(run=>obj(run.math).ordinal===address.ordinal);
    wordLatexForm(tools,anchor,address,obj(run?.math).linear);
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

  function startWordPictureCrop(drawingId: string, ratio?:number): void {
    if (document?.format !== 'docx' || !wordEditable() || obj(snapshot.word).trackChanges === true
      || obj(obj(obj(snapshot.word).settings).documentProtection).enforcement === true) return;
    const picture = wordPictures.get(drawingId);
    const selector = '[data-word-picture="' + CSS.escape(drawingId) + '"]';
    const frame = documentRoot.querySelector<HTMLElement>(selector + '[data-selected]') ?? documentRoot.querySelector<HTMLElement>(selector);
    if (!picture || !frame) return;
    closeWordPictureCrop(false);
    cancelWordObjectBox();
    const editor = wordPictureCrop(frame, picture, local, ratio);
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
      focusedWordControl = control && (!selection || selection.isCollapsed ||
        control.contains(selection.anchorNode) && control.contains(selection.focusNode)) ? control : undefined;
    }
    const field = node.closest<HTMLElement>('[data-word-field-id]:not([hidden])')
      ?? (position && node.contains(position) ? position.closest<HTMLElement>('[data-word-field-id]:not([hidden])') : null) ?? undefined;
    if (field !== focusedWordField) {
      focusedWordField?.removeAttribute('data-word-field-focused');
      focusedWordField = field;
      focusedWordField?.setAttribute('data-word-field-focused', '');
    }
    const revision = node.closest<HTMLElement>('[data-word-revision-visible="true"]')?.dataset.wordRevision;
    if (revision && revision !== wordReview.activeId) {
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
    const equation = wordEquationAddress(node);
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
      && wordSection === section && (!activeObject || activeObject.hasAttribute('data-selected'))
      && (!selected || selected.classList.contains('office-active-object'))) return;
    wordSection = section;
    // A keyboard selection can be followed by a toolbar click in the same
    // frame. Replace the old typing command before that click is dispatched.
    const textSelectionChanged = (start !== end || wordTarget.start !== wordTarget.end || listRange || wordTarget.listRange) &&
      (wordTarget.paragraph !== block || wordTarget.start !== start || wordTarget.end !== end ||
       wordTarget.backward !== backward || wordTarget.listRange !== listRange);
    const rangeChanged = textSelectionChanged || wordTarget.cellRange?.startCellId !== cellRange?.startCellId ||
      wordTarget.cellRange?.endCellId !== cellRange?.endCellId;
    const selectionText = selection && !selection.isCollapsed ? plainWordSelection(documentRoot, selection, 'count') : '';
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
      tableMetrics: table ? wordTableMetrics(node.closest<HTMLTableElement>('[data-word-table]'),true) : undefined });
    if (!sameBodyCaret) {
      documentRoot.querySelector('.office-active-object')?.classList.remove('office-active-object');
      selected?.classList.add('office-active-object');
      paintWordCellRange(documentRoot, cellRange);
      if (cellRange && table) setWordBodyCount(wordBodyWords,selectedCellText(table));
      const previous = documentRoot.querySelector<HTMLElement>(':is([data-word-picture],[data-word-graphic],[data-word-equation-ordinal])[data-selected]');
      if (previous?.dataset.wordDiagramNode && previous !== graphicElement) clearDiagramNode(previous);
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
  function wordBoxParagraphId(drawingId: string, index: number): string {
    return drawingId + '/paragraph/' + index;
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
      if (!paperInput.composing) return;
      const target = control(event);
      if (!target || event.button !== 0) return;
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
    if (event.target.closest('button') && wordPaperSelection(documentRoot)) event.preventDefault();
  }, { signal: viewEvents.signal });
  // Tab changes can come from a key, an overflow menu or a contextual command.
  ribbon.addEventListener('word-tab-change', leaveWordTool, { signal: viewEvents.signal });
  ribbon.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.defaultPrevented || event.isComposing || !grouping.boxActive()) return;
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
    const { signal } = controller;
    const ghost = element('div', 'word-text-box-placement');
    documentRoot.dataset.wordPlaceTextBox = mode;
    ghost.textContent=drawing ? text(drawing.text ?? drawing.name) : vertical?local(['竖排','Vertical']):local(['横排','Horizontal']);
    if (drawing?.geometry) ghost.dataset.geometry=text(drawing.geometry);
    if (drawing?.kind==='word.insertImage') {
      const img=element('img');
      img.src='data:'+text(drawing.mimeType)+';base64,'+text(drawing.base64);
      ghost.append(img);
    }
    if (vertical) ghost.style.writingMode='vertical-rl';
    viewSignal.addEventListener('abort', () => controller.abort(), { once: true, signal });
    signal.addEventListener('abort', () => {
      wordBoxTool = undefined;
      ghost.remove();
      delete documentRoot.dataset.wordPlaceTextBox;
    }, { once: true });
    window.addEventListener('blur', () => controller.abort(), { signal });
    window.addEventListener('pointerdown', event => {
      if (event.target instanceof Element && !documentRoot.contains(event.target)
        && !event.target.closest('[data-word-insert-text-box]')) controller.abort();
    }, { signal, capture: true });
    window.addEventListener('keydown', event => {
      if (event.key !== 'Escape' || event.isComposing) return;
      event.preventDefault();
      event.stopPropagation();
      controller.abort();
    }, { signal, capture: true });
    documentRoot.addEventListener('pointerdown', start => {
      if (start.button !== 0 || !(start.target instanceof Element)) return;
      const page = start.target.closest<HTMLElement>('.office-page');
      const owner = page && (wordAnchorParagraphAt(start.clientX, start.clientY) ?? page.querySelector<HTMLElement>('p[data-paragraph]'));
      const afterParagraphId = owner?.dataset.paragraph;
      if (!page || !afterParagraphId || owner?.closest('table')) return;
      start.preventDefault();
      start.stopImmediatePropagation();
      const bounds = page.getBoundingClientRect();
      const factor = .75 * page.offsetWidth / bounds.width;
      let placed = false;
      let captureLost = 0;
      const box = (x: number, y: number) => {
        const endX = Math.max(bounds.left, Math.min(bounds.right, x));
        const endY = Math.max(bounds.top, Math.min(bounds.bottom, y));
        const left = Math.min(start.clientX, endX);
        const top = Math.min(start.clientY, endY);
        return { left, top, width: Math.max(24 / factor, Math.abs(endX - start.clientX)),
          height: Math.max(24 / factor, Math.abs(endY - start.clientY)) };
      };
      window.addEventListener('pointermove', event => {
        if (event.pointerId !== start.pointerId) return;
        if (!placed) {
          if (Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 4) return;
          placed = true;
          page.setPointerCapture(start.pointerId);
          documentRoot.append(ghost);
        }
        event.preventDefault();
        event.stopPropagation();
        const target = box(event.clientX, event.clientY);
        Object.assign(ghost.style, { left: target.left + 'px', top: target.top + 'px',
          width: target.width + 'px', height: target.height + 'px' });
      }, { signal, capture: true });
      window.addEventListener('pointerup', event => {
        if (event.pointerId !== start.pointerId) return;
        event.preventDefault();
        event.stopPropagation();
        const target = placed ? box(event.clientX, event.clientY) : {
          left: start.clientX, top: start.clientY, width: (number(drawing?.width) || (vertical?64:180)) / factor,
          height: (number(drawing?.height) || (vertical?180:64)) / factor,
        };
        controller.abort();
        app.act(() => applyCommand({ editInsertedTextBox: !drawing, selectPlacedDrawing:!!drawing, command: {
          ...(drawing ?? {kind:'word.insertTextBox',direction:vertical?'eaVert':'horz'}),
          afterParagraphId, placement:'floating',
          horizontalOffset: Math.max(0, (target.left - bounds.left) * factor),
          verticalOffset: Math.max(0, (target.top - bounds.top) * factor),
          width: Math.min(1200, target.width * factor), height: Math.min(1200, target.height * factor),
        } }));
      }, { signal, capture: true });
      documentRoot.addEventListener('pointercancel', event => {
        if (event.pointerId === start.pointerId) controller.abort();
      }, { signal });
      page.addEventListener('lostpointercapture', event => {
        if (event.target !== page || event.pointerId !== start.pointerId) return;
        // Some desktop input paths release capture immediately before delivering pointerup.
        captureLost = requestAnimationFrame(() => controller.abort());
      }, { signal });
      signal.addEventListener('abort', () => {
        cancelAnimationFrame(captureLost);
        if (page.hasPointerCapture(start.pointerId)) page.releasePointerCapture(start.pointerId);
      }, { once: true });
    }, { signal, capture: true });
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

  function pageStoryParagraphId(target: WordPageStory, index: number): string {
    return target.sectionId + '/' + target.story + '/' + target.type + '/' + index;
  }

  function mountWordPageStoryEditor(pages: readonly HTMLElement[]): void {
    const editing = wordStoryEdit;
    documentRoot.toggleAttribute('data-word-story-editing', Boolean(editing && wordEditable()));
    if (!editing || !wordEditable()) return;
    // A first/even-page switch changes which part owns this sheet. Resolve
    // that part before looking for the old variant elsewhere in the section.
    const here = pages[editing.page - 1]?.querySelector<HTMLElement>('[data-word-story="' + editing.target.story + '"]');
    const current = here && wordPageStoryTarget(here);
    if (current && current.sectionId === editing.target.sectionId && current.type !== editing.target.type) {
      editing.target = current;
      editing.field = undefined;
      wordHistorySelection = wordParagraphSelection(pageStoryParagraphId(current, 0), 0, 0);
    }
    const { target, page } = editing;
    const selector = '[data-word-story="' + target.story + '"][data-word-story-type="' + target.type + '"]';
    const matches = (page: HTMLElement | undefined) => {
      const region = page?.querySelector<HTMLElement>(selector);
      return region && wordPageStoryTarget(region)?.sectionId === target.sectionId ? region : undefined;
    };
    const region = matches(pages[page - 1]) ?? pages.map(matches).find(Boolean);
    if (!region) {
      documentRoot.removeAttribute('data-word-story-editing');
      return;
    }
    editing.page = pages.findIndex(sheet => sheet.contains(region)) + 1;
    // Labels are presentation only. Keep them out of story text, caret
    // offsets, accessibility names for the editable runs and print output.
    for (const sheet of pages) for (const block of sheet.querySelectorAll<HTMLElement>(':scope > [data-word-story]')) {
      block.dataset.wordStoryLabel = local(block.dataset.wordStory === 'header' ? ['页眉','Header'] : ['页脚','Footer']);
    }
    region.dataset.wordStoryActive = '';
    const sections = list(obj(snapshot.word).sections);
    const sectionIndex = sections.findIndex(item => item.id === target.sectionId);
    const section = sections[sectionIndex];
    const story = list(section?.[target.story === 'header' ? 'headers' : 'footers']).find(item => item.type === target.type);
    const paragraphs = [...region.querySelectorAll<HTMLElement>('p')];
    if (!paragraphs.length) {
      const blank = element('p');
      blank.append(element('br'));
      region.append(blank);
      paragraphs.push(blank);
    }
    const models: Fields[] = [];
    const collect = (blocks: Fields[]) => {
      for (const block of blocks) {
        if (block.type === 'paragraph') models.push(block);
        for (const row of list(block.rows)) for (const cell of list(row.cells)) collect(list(cell.blocks));
      }
    };
    collect(list(story?.blocks));
    for (const [index, node] of paragraphs.entries()) {
      const id = pageStoryParagraphId(target, index);
      const block = models[index] ?? { type:'paragraph', text: node.textContent, runs: [] };
      node.dataset.paragraph = id;
      node.dataset.wordPaperText = '';
      wordNodes.set(id, { ...block, id });
      wordPageStoryParagraphs.set(id, { target, index });
    }
    const name = local(target.story === 'header' ? ['页眉', 'Header'] : ['页脚', 'Footer']);
    const word = obj(snapshot.word);
    const variant = target.type === 'first' ? local(['首页', 'First page']) : target.type === 'even' ? local(['偶数页', 'Even pages'])
      : word.evenAndOddHeaders === true ? local(['奇数页', 'Odd pages']) : '';
    const sectionName = sectionIndex >= 0 ? local(['第 ' + (sectionIndex + 1) + ' 节', 'Section ' + (sectionIndex + 1)]) : '';
    const linked = sectionIndex > 0 && (!story || story.inherited === true);
    const inherited = linked ? local(['与上一节相同', 'Same as previous']) : '';
    const label = element('span', 'word-story-editor-label', [name, sectionName, variant, inherited].filter(Boolean).join(' · '));
    label.contentEditable = 'false';
    const close = button(local(['关闭页眉页脚编辑', 'Close header and footer editing']), closeWordPageStory, 'x');
    close.contentEditable = 'false';
    const tools = element('div', 'word-story-editor-controls');
    tools.contentEditable = 'false';
    tools.append(label);
    {
      const keep = local(['链接到上一节', 'Link to previous section']);
      const changeLink = button(keep, () => app.act(async () => {
        changeLink.disabled = true;
        try {
          await applyCommand({ command: { ...target, kind: 'word.editPageStory', action: linked ? 'independent' : 'link' } });
        } finally {
          changeLink.disabled = false;
        }
      }), linked ? 'link' : 'unlink');
      changeLink.setAttribute('aria-pressed', String(linked));
      if (!linked && sectionIndex > 0) {
        const excerpt = list(story?.blocks).map(block=>text(block.text)).join(' ').trim().slice(0,80);
        changeLink.title = local(['链接后将用上一节内容替换本节'+(excerpt?'“'+excerpt+'”':''),
          'Linking replaces this section’s content'+(excerpt?' “'+excerpt+'”':'')]);
      }
      if (sectionIndex <= 0) {
        changeLink.disabled = true;
        changeLink.title = local(['首节没有前一节','No previous section']);
      }
      if (obj(obj(word.settings).documentProtection).enforcement === true) {
        changeLink.disabled = true;
        changeLink.title = local(['此文档限制更改页眉页脚链接', 'This document restricts changes to header and footer links']);
      }
      changeLink.addEventListener('pointerdown', event => event.preventDefault());
      tools.append(changeLink);
    }
    tools.append(button(local(['页眉页脚设置','Header and footer settings']),()=>editPageStory(target.story,target),'settings'),close);
    region.append(tools);
    const fields = [...region.querySelectorAll<HTMLElement>('[data-word-page-field="PAGE"]')];
    if (!word.trackChanges && obj(obj(word.settings).documentProtection).enforcement !== true) {
      const margin = element('div','word-story-margin');
      margin.contentEditable = 'false';
      const layout = button(local(['段落布局','Paragraph layout']),()=>{
        syncRibbon();
        paragraphLayout.startStory();
      },'align-left');
      const menu = button(local(['段落布局菜单','Paragraph layout menu']),()=>{
        const entry = wordPageStoryParagraphs.get(currentWordRange()?.start.paragraphId ?? '');
        menu.setAttribute('aria-expanded','true');
        app.popups.menu(menu,[{
          label:local(['清除段落布局','Clear paragraph layout']),
          disabled:!entry || !models[entry.index],
          run:()=>{
            if (!entry || !margin.isConnected || wordStoryEdit !== editing) return;
            const paragraphFormat={leftIndent:null,rightIndent:null,startIndent:null,endIndent:null,firstLineIndent:null,hangingIndent:null,
              spaceBefore:null,spaceAfter:null,spaceBeforeAuto:null,spaceAfterAuto:null,lineRule:null,
              lineSpacing:null,alignment:null,snapToGrid:null};
            app.act(()=>applyCommand({command:{kind:'word.editPageStory',...target,paragraph:entry.index,
              action:'decorate',paragraphFormat}}));
          },
        },{
          label:local(['隐藏段落布局按钮','Hide paragraph layout button']),
          run:()=>{ hideStoryLayout=true; margin.remove() },
        }],{onClose:()=>menu.setAttribute('aria-expanded','false')});
      },'chevron-down');
      menu.setAttribute('aria-haspopup','menu');menu.setAttribute('aria-expanded','false');
      margin.append(layout,menu);
      if (!hideStoryLayout) region.append(margin);
      if (!fields.length) {
        const sheet=pages[editing.page-1]!;
        const firstBlock=sheet.querySelector<HTMLElement>(':scope > :is(p,table,.word-section-flow)');
        const start=firstBlock?.matches('.word-section-flow')?firstBlock.querySelector<HTMLElement>('p[data-paragraph],table'):firstBlock;
        const first=pages[editing.page-2]?.dataset.wordSection!==target.sectionId;
        const split=!first&&start?pageNumberBoundary(word,start,wordFragmentStart(start)):undefined;
        const insert=paperPageNumbers(view.tools,word,wordNumbers,first,split);
        insert.contentEditable='false';
        region.append(insert);
      }
      for (const control of region.querySelectorAll<HTMLElement>('.word-story-margin,.word-paper-number-trigger')) {
        control.onpointerdown=event=>{event.preventDefault();event.stopPropagation()};
        control.ondblclick=event=>event.stopPropagation();
      }
    }
    if (fields.length && obj(obj(word.settings).documentProtection).enforcement !== true) {
      const controls = element('div','word-page-number-actions');
      controls.contentEditable = 'false';
      controls.hidden = true;
      const valid = () => wordStoryEdit === editing && controls.isConnected && !controls.hidden;
      const number = button(local(['重新编号','Restart numbering']),()=>{
        if (!valid()) return;
        app.form(number.getBoundingClientRect(),[{id:'start',label:local(['本节起始页码（留空续前节）','First page in section (blank to continue)']),
          type:'number',value:String(obj(section?.pageLayout).pageNumberStart ?? 1)}],async values=>{
          if (valid()) await applyCommand({command:{kind:'word.setSectionLayout',sectionId:target.sectionId,
            pageNumberStart:values.start?.trim()?Number(values.start):null}});
        });
      });
      const remove = button(local(['删除页码','Remove page numbers']),()=>{
        if (!valid()) return;
        app.popups.menu(remove.getBoundingClientRect(),[{
          label:local(['仅删除本节此类'+name+'中的页码','Remove PAGE fields only in this section and variant'])+' · '+(variant||name),
          run:()=>{ if(valid()) app.act(()=>applyCommand({command:{kind:'word.editPageStory',...target,action:'deletePageNumbers'}})) },
        },{
          label:local(['删除本节全部页码','Remove all page numbers in this section']),
          run:()=>{ if(valid()) app.act(()=>applyCommand({command:{kind:'word.editPageStory',...target,action:'deletePageNumbers',scope:'section'}})) },
        },{
          label:local(['删除全文页码','Remove page numbers from the whole document']),
          run:()=>{ if(valid()) app.act(()=>applyCommand({command:{kind:'word.editPageStory',...target,action:'deletePageNumbers',scope:'document'}})) },
        }]);
      });
      const settings=button(local(['页码设置','Page number settings']),()=>{
        if(valid()) openWordPageNumbers(view.tools,settings,word,target.sectionId,target.story,target.type);
      });
      controls.append(number,settings,remove);
      controls.onpointerdown = event=>{event.preventDefault();event.stopPropagation()};
      region.append(controls);
      const show = (index:number)=>{
        editing.field=index;
        const field=fields[index];
        controls.hidden=!field;
        if (!field) return;
        let left=Math.max(0,Math.min(region.clientWidth-controls.offsetWidth,field.offsetLeft));
        let top=target.story==='header'?field.offsetTop+field.offsetHeight+4:field.offsetTop-controls.offsetHeight-4;
        // The page number commands and the story label share the strip above
        // a footer. Leave the link, settings and close buttons reachable.
        if(top<0 && left+controls.offsetWidth+4>tools.offsetLeft){
          const beside=tools.offsetLeft-controls.offsetWidth-4;
          if(beside>=0)left=beside;
          else top=-tools.offsetHeight-controls.offsetHeight-4;
        }
        controls.style.left=left+'px';
        controls.style.top=top+'px';
      };
      region.addEventListener('pointerdown',event=>{
        if (event.target instanceof Element && !controls.contains(event.target)) show(fields.indexOf(event.target.closest<HTMLElement>('[data-word-page-field="PAGE"]')!));
      });
      if (editing.field !== undefined) show(editing.field);
    }
  }
  function closeWordPageStory(): void {
    closeWordPasteResult?.();
    hideStoryLayout = false;
    const previous = wordStoryEdit;
    wordStoryEdit = undefined;
    wordBodyRange = undefined;
    wordTyping = undefined;
    wordFindStory = undefined;
    navOrigin = undefined;
    wordSearchDialog?.close();
    paperInteraction++;
    content();
    // Restore the old viewport first. Edits made in a story can move the
    // body selection to another page, so reveal its current position last.
    if (previous) documentRoot.scrollTo(previous.bodyScroll);
    if (previous?.bodyRange) placeWordRange?.(previous.bodyRange, true);
  }
  function enterWordPageStory(region: HTMLElement, target: WordPageStory, point?: Pick<MouseEvent, 'clientX' | 'clientY'>, revealNumber=false): void {
    if (obj(snapshot.word).trackChanges === true) return;
    const page = Number(region.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
    const offset = point && window.document.caretRangeFromPoint(point.clientX, point.clientY);
    const storyParagraphs = [...region.querySelectorAll('p')];
    const number = revealNumber ? region.querySelector<HTMLElement>('[data-word-page-field="PAGE"]') : undefined;
    const selected = number ? storyParagraphs.find(node=>node.contains(number)) : offset && storyParagraphs.find(node => node.contains(offset.startContainer));
    const index = selected ? storyParagraphs.indexOf(selected) : 0;
    const position = selected && offset ? wordSourceOffset(selected, { node: offset.startContainer, offset: offset.startOffset }) : 0;
    const field = number ?? (point && window.document.elementFromPoint(point.clientX,point.clientY)?.closest<HTMLElement>('[data-word-page-field="PAGE"]'));
    const at = field ? [...region.querySelectorAll('[data-word-page-field="PAGE"]')].indexOf(field) : -1;
    wordSearchDialog?.close();
    navOrigin = undefined;
    wordTyping = undefined;
    captureWordFindStory(region);
    wordStoryEdit = { target, page: page || wordPage, field:at,
      bodyRange: wordStoryEdit?.bodyRange ?? wordBodyRange ?? currentWordRange(),
      bodyScroll: wordStoryEdit?.bodyScroll ?? { top: documentRoot.scrollTop, left: documentRoot.scrollLeft } };
    const id = pageStoryParagraphId(target, index);
    wordHistorySelection = wordParagraphSelection(id, position, position);
    content();
    syncRibbon();
    officeRibbon.activate('story');
  }

  function wordBodySiblings(id: string, blocks = list(obj(snapshot.word).blocks)): Fields[] | undefined {
    if (blocks.some(block => block.id === id)) return blocks;
    for (const block of blocks) if (block.type === 'table') {
      for (const row of list(block.rows)) for (const cell of list(row.cells)) {
        const candidate = wordBodySiblings(id, list(cell.blocks));
        if (candidate) return candidate;
      }
    }
  }
  function wordBodyParagraphBefore(id: string): Fields | undefined {
    const siblings = wordBodySiblings(id);
    const previous = siblings?.[siblings.findIndex(block => block.id === id) - 1];
    return previous?.type === 'paragraph' ? previous : undefined;
  }
  function paperEdit(input: WordPaperInput, range: WordHistorySelection, target?: WordHistorySelection) {
    const paragraphId = range.start.paragraphId;
    const block = wordNodes.get(paragraphId);
    if (!block) return;
    const sameOffset = range.start.paragraphId === range.end.paragraphId && range.start.offset === range.end.offset;
    if (!sameOffset) {
      const endId = range.end.paragraphId;
      if (paragraphId !== endId && (wordControlParagraphs.has(paragraphId) || wordControlParagraphs.has(endId))) {
        throw new Error(local(['选区跨越内容控件边界，请只选择控件内或控件外的文字。','Select text within one content control or outside it.']));
      }
      const permits = wordRangePermission(obj(snapshot.word));
      if (permits && (paragraphId!==endId || !permits(paragraphId,range.start.offset,range.end.offset))) {
        throw new Error(local(['选区超出了允许编辑的区间，请仅选择可编辑的文字。','Select only text in an editable range.']));
      }
    }
    const inlinePicture = sameOffset && range.start.inlinePicture;
    if (input.type.startsWith('delete') && sameOffset) {
      if (range.start.inlinePicture?.side !== range.end.inlinePicture?.side
        || range.start.inlinePicture?.id !== range.end.inlinePicture?.id) return;
      const offset = range.start.offset;
      const value = text(block.text);
      const backward = input.type.endsWith('Backward');
      const byCharacter = input.type === 'deleteContentBackward' || input.type === 'deleteContentForward';
      const atBoundary = backward ? offset === 0 : offset === value.length;
      if (atBoundary) {
        // Text box paragraphs belong to their logical story, including
        // fragments displayed in linked frames. Never join to the body
        // paragraph underneath a floating box.
        const owner = wordTextBoxParagraphs.get(paragraphId);
        const siblings = owner ? undefined : wordBodySiblings(paragraphId);
        const step = backward ? -1 : 1;
        const neighbor = owner
          ? wordNodes.get(wordBoxParagraphId(owner.drawingId, owner.index + step))
          : siblings?.[siblings.findIndex(item => item.id === paragraphId) + step];
        if (neighbor?.type !== 'paragraph') return;
        const first = backward ? neighbor : block;
        const last = backward ? block : neighbor;
        range = { start: { paragraphId: text(first.id), offset: text(first.text).length },
          end: { paragraphId: text(last.id), offset: 0 } };
      } else if (!byCharacter && target && target.start.paragraphId === paragraphId && target.end.paragraphId === paragraphId
        && target.start.offset !== target.end.offset) {
        range = target;
      } else {
        const segment = new Intl.Segmenter(undefined, { granularity: input.type.startsWith('deleteWord') ? 'word' : 'grapheme' })
          .segment(value).containing(backward ? offset - 1 : offset);
        if (!segment) return;
        range = wordParagraphSelection(paragraphId, segment.index, segment.index + segment.segment.length);
      }
    }
    const { start, end } = range;
    const insert = input.type === 'insertLineBreak' ? '\n' : input.text;
    const commands: Fields[] = [];
    const typingFormat = wordTyping?.paragraphId === start.paragraphId && wordTyping.offset === start.offset
      ? wordTyping.format : undefined;
    const beforeInlinePictureId = inlinePicture && inlinePicture.side === 'before' && start.offset === end.offset
      ? inlinePicture.id : undefined;
    const replace = (id: string, from: number, to: number, value: string) => {
      const model = wordNodes.get(id);
      return { kind: 'word.editTextSelection', paragraphId: id, startOffset: from, endOffset: to,
        ...(!isWordTextEditable(list(model?.runs)) ? { expectedLength: text(model?.text).length } : {}),
        ...(beforeInlinePictureId ? { beforeInlinePictureId } : {}),
        ...(value && typingFormat ? { runs: [{ text: value, format: typingFormat }], styleMode: 'destination' } : { text: value }) };
    };
    const caret = start.offset + insert.length;
    let after = wordParagraphSelection(start.paragraphId, caret, caret, start.repeatedOnPage);
    if (inlinePicture && start.paragraphId === end.paragraphId && (!insert || inlinePicture.side === 'before')) {
      after.start.inlinePicture = after.end.inlinePicture = inlinePicture;
    }
    const box = wordTextBoxParagraphs.get(start.paragraphId);
    const control = wordControlParagraphs.get(start.paragraphId);
    const story = wordPageStoryParagraphs.get(start.paragraphId);
    const note = wordNoteParagraphs.get(start.paragraphId);
    if (story && start.paragraphId === end.paragraphId) {
      const split = input.type === 'insertParagraph';
      if (!split && !insert && start.offset === end.offset) return;
      const { target, index } = story;
      if (split) after = wordParagraphSelection(pageStoryParagraphId(target, index + 1), 0, 0);
      return { command: { kind: 'word.editPageStory', action: 'editRange', ...target, paragraph: index,
        startOffset: start.offset, endOffset: end.offset, text: insert, split,
        expectedLength: text(block.text).length }, after };
    }
    if (note && start.paragraphId === end.paragraphId) {
      const split = input.type === 'insertParagraph';
      if (!split && !insert && start.offset === end.offset) return;
      if (split) after = wordParagraphSelection(wordNoteParagraphId(note.noteType, note.noteId, note.paragraph + 1), 0, 0);
      return { command: { ...replace(start.paragraphId, start.offset, end.offset, insert), ...note, kind: 'word.editNoteRange', split,
        expectedLength: text(block.text).length }, after };
    }
    if (control && start.paragraphId === end.paragraphId) {
      const multiline = control.multiline === true || control.type === 'rich-text';
      if (input.type === 'insertParagraph' && !multiline) return;
      const value = input.type === 'insertParagraph' || input.type === 'insertLineBreak' ? (multiline ? '\n' : '') : insert;
      if (!value && (start.offset === end.offset || input.type === 'insertLineBreak')) return;
      const from = control.showingPlaceholder ? 0 : start.offset;
      const to = control.showingPlaceholder ? text(block.text).length : end.offset;
      const endOffset = from + value.length;
      return { command: { kind: 'word.updateContentControl', contentControlId: control.contentControlId,
        range: { startOffset: from, endOffset: to, text: value, format: typingFormat } },
      after: wordParagraphSelection(start.paragraphId, endOffset, endOffset) };
    }
    if (box) {
      const finish=wordTextBoxParagraphs.get(end.paragraphId);
      if (!finish||finish.drawingId!==box.drawingId||finish.index<box.index)return;
      const split = input.type === 'insertParagraph';
      if (!split && !insert && finish.index===box.index && start.offset === end.offset) return;
      if (split) after = wordParagraphSelection(wordBoxParagraphId(box.drawingId, box.index + 1), 0, 0);
      const { index, drawingId } = box;
      return { command: { ...replace(start.paragraphId, start.offset, end.offset, insert),
        kind: 'word.editTextBoxParagraph', drawingId, paragraphIndex: index, endParagraphIndex:finish.index, split }, after };
    }
    if (start.paragraphId !== end.paragraphId) {
      const siblings = wordBodySiblings(start.paragraphId);
      const first = siblings?.findIndex(item => item.id === start.paragraphId) ?? -1;
      const last = siblings?.findIndex(item => item.id === end.paragraphId) ?? -1;
      const selected = first >= 0 && last > first && siblings?.slice(first, last + 1);
      if (!selected || selected.some(item => item.type === 'table' ? !input.type.startsWith('delete')
        : item.type !== 'paragraph' || !clipboardText(item))
        || obj(snapshot.word).trackChanges === true) {
        throw new Error(local(['所选范围跨越了无法合并的文档结构。', 'The selection crosses document structures that cannot be joined.']));
      }
      commands.push(replace(start.paragraphId, start.offset, text(selected[0]?.text).length, insert));
      let tables: string[] = [];
      for (const item of selected.slice(1)) {
        const id = text(item.id);
        if (item.type === 'table') { tables.push(id); continue }
        commands.push(replace(id, 0, id === end.paragraphId ? end.offset : text(item.text).length, ''),
          { kind: 'word.joinParagraphs', paragraphId: start.paragraphId, nextParagraphId: id,
            ...(tables.length ? {deleteTableIds:tables} : {}) });
        tables = [];
      }
    } else if (input.type !== 'insertParagraph') {
      if (!insert && start.offset === end.offset) return;
      if (obj(snapshot.word).trackChanges === true) {
        const runs = list(block.runs);
        const value = text(block.text);
        const updated = value.slice(0, start.offset) + insert + value.slice(end.offset);
        commands.push({ kind: 'word.setParagraph', paragraphId: start.paragraphId, runs: replaceRunText(runs, updated) });
        // Markup retains the deleted middle before the insertion. Common
        // prefix/suffix text stays unmarked, even when selected in the UI.
        if (wordReview.mode === 'markup' && insert && start.offset < end.offset) {
          const changed = textReplacement(value, updated);
          if (changed.start < caret && changed.start < changed.end) {
            const offset = caret + changed.end - changed.start;
            after = wordParagraphSelection(start.paragraphId, offset, offset, start.repeatedOnPage);
          }
        }
      } else {
        if (input.type==='insertText' && insert===' ' && !input.composed && !wordTyping && sameOffset &&
            start.offset>0 && start.offset<=5 && start.offset===text(block.text).length && !block.numberingId &&
            !inlinePicture && !box && !wordStoryEdit && !wordTarget.table && !block.parentContentControlId &&
            (!target || target.start.paragraphId===paragraphId && target.end.paragraphId===paragraphId &&
              target.start.offset===start.offset && target.end.offset===start.offset) &&
            !obj(obj(obj(snapshot.word).settings).documentProtection).enforcement && isWordTextEditable(list(block.runs))) {
          const automatic=wordAutomaticList(app,paragraphId,text(block.text));
          if (automatic && list(obj(snapshot.word).blocks).some(b=>b.id===paragraphId)) {
            return {command:{kind:'document.batch',commands:[replace(paragraphId,0,start.offset,''),automatic]},
              after:wordParagraphSelection(paragraphId,0,0)};
          }
        }
        // Apply a delimiter-triggered correction and the typed delimiter in one undo step.
        const correction = sameOffset && !box && !inlinePicture && input.type==='insertText'
          && !obj(obj(obj(snapshot.word).settings).documentProtection).enforcement && isWordTextEditable(list(block.runs))
          && wordCorrection(app,text(block.text),start.offset,insert,offset=>wordProofingLocale(block,offset,defaultWordLocale()));
        if (correction) {
          const replacement=correction.replacement+insert;
          commands.push(replace(start.paragraphId,correction.start,end.offset,replacement));
          const offset=correction.start+replacement.length;
          after=wordParagraphSelection(start.paragraphId,offset,offset,start.repeatedOnPage);
        } else commands.push(replace(start.paragraphId, start.offset, end.offset, insert));
      }
    }
    if (input.type === 'insertParagraph') {
      if (sameOffset && !start.offset && block.numberingId && !text(block.text) && !inlinePicture
        && isWordTextEditable(list(block.runs))
        && obj(snapshot.word).trackChanges!==true && !obj(obj(obj(snapshot.word).settings).documentProtection).enforcement) {
        const level=Number(block.numberingLevel ?? 0);
        const instance=list(obj(obj(snapshot.word).numbering).instances).find(item=>item.id===block.numberingId);
        // An empty nested item moves up by one level. Only the first level exits the list.
        if (level===0 || list(instance?.levels).some(item=>item.index===level-1)) {
          return { command:{kind:'word.editList', startParagraphId:paragraphId,
            ...(level===0 ? {action:'set',listType:'none'} : {action:'level',delta:-1})}, after };
        }
      }
      const next = newWordParagraphId();
      commands.push({ kind: 'word.splitAtSelection', paragraphId: start.paragraphId, startOffset: start.offset,
        endOffset: commands.length ? start.offset : end.offset, newParagraphId: next,
        ...(start.paragraphId === end.paragraphId && end.offset === text(block.text).length ? { followNextStyle: true } : {}) });
      after = wordParagraphSelection(next, 0, 0, start.repeatedOnPage);
    }
    return { command: commands.length === 1 ? commands[0]! : { kind: 'document.batch', commands }, after };
  }
  const typingSession = crypto.randomUUID();
  let paperInteraction = 0;
  let paperReceipt: { revision: number; interaction: number; range: WordHistorySelection; editedParagraph?: string } | undefined;
  // Accumulate only keys waiting behind an outstanding commit, at the same
  // collapsed caret. No timer, no speculative DOM. Seal before the AST edit.
  let waitingKeys: {input:WordPaperInput; tail:Promise<void>; interaction:number; revision:number} | undefined;
  function applyWordPaperInput(input: WordPaperInput): void {
    // A cell selected from the inner edge has a native insertion anchor for
    // IME, while the replacement range comes from the logical cell contents.
    const selectedCell = wordTarget.cellRange;
    if (selectedCell && selectedCell.startCellId === selectedCell.endCellId
      && (input.type === 'insertText' || input.type === 'insertReplacementText') && input.text) {
      const blocks = list(wordTarget.cell?.blocks);
      const first = blocks[0], last = blocks.at(-1);
      if (!first || !last || first.id !== input.range.start.paragraphId
        || blocks.some(block => block.type !== 'paragraph' || block.parentContentControlId || !isWordTextEditable(list(block.runs)))) return;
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
      const edit = before && paperEdit(input, before, original ? input.targetRange : undefined);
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
      const mapped = changes && mapWordComposition(input.range, changes);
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
  const paperInput = bindWordPaperInput(documentRoot, viewEvents.signal, {
    input: applyWordPaperInput,
    restore: range => { placeWordRange?.(range) },
    history: direction => command({ direction }),
  });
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
        const nextId = newWordParagraphId();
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
      const members=grouping.ids();
      const multi=members.length>1 && members.includes(event.target.getAttribute('data-word-picture')!);
      syncRibbon();
      officeRibbon.activate(multi?'word-shapes':'picture');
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
  function wordNoteParagraphId(type: string, id: string, paragraph: number): string {
    return 'word:' + type + ':' + id + '/paragraph/' + paragraph;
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
      const id = wordNoteParagraphId(noteType, noteId, paragraph);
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
    if (!source || !context && !includeCaret && source.collapsed) return;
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
    return { range: wordPaperSelection(documentRoot) ?? { start: { paragraphId: firstId, offset: start }, end: { paragraphId: lastId, offset: end }, backward },
      parts, plain: plainWordSelection(documentRoot, live), html: wordClipboardMarkup(live, wordNodes),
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
    const {aligned}=wordFormattingTarget(list(word.blocks),paragraph,selection.range,start.offset,end.offset);
    const formatting=wordRunFormatting(selection.parts);
    const selectedTools=wordQuickTools(selection);
    const target={...view,tools:selectedTools};
    const mac=navigator.platform.startsWith('Mac');
    const dialogs:MenuAction[]=[];
    if (formatting.canFormat) dialogs.push({label:local(['字体','Font']),icon:'type',shortcut:mac?'⌘D':'Ctrl+D',
      run:()=>wordFontSettings(target,formatting,selection.plain,word).launcher.click()});
    if (aligned.length && aligned.length>=selection.parts.length) dialogs.push({label:local(['段落','Paragraph']),icon:'pilcrow',
      shortcut:mac?'⌥⌘M':'Ctrl+Alt+M',run:()=>wordParagraphSettings(target,aligned).click()});
    if (formatting.canFormat && start.paragraphId===end.paragraphId && word.trackChanges!==true)
      dialogs.push({label:local(['超链接','Hyperlink']),icon:'link',shortcut:mac?'⌘K':'Ctrl+K',run:()=>
        openWordLink(selectedTools,documentRoot,word,{paragraph,start:start.offset,end:end.offset},holdWordColorTarget(),view.wordLinkLocation?.())});
    return dialogs;
  }
  function selectionPainter(selection: WordQuickSelection,persistent=false) {
    if (obj(obj(obj(snapshot.word).settings).documentProtection).enforcement === true) return;
    const part = selection.parts[0];
    const sample = part?.paragraph && wordFormatSample(part.paragraph,part.start,part.end);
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
    return wordSelectionFormatBar(wordQuickTools(selected, true), selected.parts, word, {
      ribbon:tools, typography:wordTypography, previewFont:previewWordFont, previewColor:previewWordColor, hold:holdWordColorTarget,
      copy:() => app.act(() => copyWordText(selected.plain, selected.html, selected.range)),
      cut:clipboard && (() => write(() => cutWord(clipboard,selected,selected.range))),
      paste:clipboard && (() => write(() => pasteWord(defaultWordPaste(),undefined,clipboard,selected.range))),
      options:anchor => app.act(() => wordPasteSpecial(anchor,true,selected)),
      available:clipboard && wordPasteFormats(!wordLocalPaste(selected.range)).then(value=>value?.any), paint:selectionPainter(selected),
    });
  }

  function showWordFormatBar(event?: MouseEvent): void {
    closeWordFormatBar?.();
    if (document?.format !== 'docx' || wordTarget.cellRange || pictureCrop || wordFormatBrush) return;
    const word = obj(snapshot.word);
    const protection = obj(obj(word.settings).documentProtection);
    if (protection.enforcement===true && protection.edit!=='readOnly') return;
    const selected = wordQuickSelection(event);
    if (selected && !wordRangeAllowed(word,selected.parts)) return;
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
    const toolbar = wordTableSelectionToolbar(tools, wordTarget, word, previewTableBorder, wordTablePen);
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
    const chosen=new Set(wordTableCells(documentRoot,text(table.id))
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
    const paragraph = wordCellParagraph(cell);
    if (range.startCellId === range.endCellId && paragraph?.hasAttribute('data-word-paper-text')
      && !cell.closest('[data-word-repeated-header]')) window.getSelection()?.collapse(paragraph, 0);
    selectWord(paragraph ?? cell, undefined, { start: 0, end: 0 }, range);
  }

  function selectWordTablePart(scope: 'cell' | 'row' | 'column' | 'table'): void {
    if (!wordEditable() || !wordTarget.table || !wordTarget.cell) return;
    const cells = wordTableCells(documentRoot, text(wordTarget.table.id));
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
    const range = wordCellRange(selected[0], selected.at(-1), true);
    if (range) {
      selectWordCells(cell, scope === 'column' ? { ...range, gridColumn: column } : range);
      showWordTableSelectionTools();
    }
  }

  function enterWordTableCell(cell: HTMLTableCellElement): void {
    const paragraph = wordCellParagraph(cell);
    if (paragraph?.dataset.paragraph && placeWordRange?.(wordParagraphSelection(paragraph.dataset.paragraph, 0, 0), true)) return;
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
    const selected = wordTableCells(documentRoot, tableId).filter(cell => cell.hasAttribute('data-word-cell-selected'));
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
        if (!isWordTextEditable(list(block.runs))) return false;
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
    const cells = wordTableCells(documentRoot, tableId);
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
      const next = wordAdjacentTableCell(cells, rows, end, key);
      if (!next) return true;
      closeWordFormatBar?.();
      if (event.shiftKey) {
        const extended = wordCellRange(start, next, true);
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
      && !wordTextBoxParagraphs.has(id) && !wordControlParagraphs.has(id) && isWordTextEditable(list(wordNodes.get(id)?.runs));
    mountWordTextDrag(documentRoot, signal, {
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
        const after = { ...wordParagraphSelection(target.paragraphId, offset, offset + length), backward };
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
    const dom = active?.rangeCount && !active.isCollapsed && wordPaperSelection(documentRoot) ? active.getRangeAt(0).cloneRange() : undefined;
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
      const range=wordParagraphSelection(id,start,end);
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
        !node.closest('[hidden],[data-word-repeated-header]') && node.getClientRects().length && point.offset <= wordFragmentEnd(node));
      const first = resolve(selection.start);
      const last = resolve(selection.end);
      if (!first || !last) return;
      range.setStart(first, 0);
      range.setEnd(last, last.childNodes.length);
    } else if (original && documentRoot.contains(original.startContainer) && documentRoot.contains(original.endContainer)) {
      range.setStart(original.startContainer, original.startOffset);
      range.setEnd(original.endContainer, original.endOffset);
    } else return;
    restoreWordFontHover = paintWordFontHover(range, typeof format.fontFamily === 'string'
      ? { ...format, fontFamily: wordFontFamily(format.fontFamily, wordTypography) } : format);
  }

  function previewWordColor(color?: string): void {
    if (!CSS.highlights) return;
    if (wordColorPreview && CSS.highlights.get('word-color-preview') === wordColorPreview) CSS.highlights.delete('word-color-preview');
    wordColorPreview = undefined;
    documentRoot.style.removeProperty('--word-preview-color');
    if (!color) return;
    const selection = window.getSelection();
    const direct = selection?.rangeCount && !selection.isCollapsed && wordPaperSelection(documentRoot) ? selection.getRangeAt(0) : undefined;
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
    const cell=wordCell(target);
    if (!cell || cell.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable!==wordTarget.table.id) return;
    const selection = !wordTarget.cellRange && wordQuickSelection();
    if (selection && selection.plain.trim() && selection.parts.length === 1
      && selection.parts[0]?.paragraph?.id === wordTarget.paragraph?.id && wordRangeAllowed(word, selection.parts)) {
      const textBar = wordQuickFormatToolbar(selection, word);
      if (textBar) {
        textBar.style.position = 'static';
        return textBar;
      }
    }
    const cellRange=wordTarget.cellRange ?? wordCellRange(cell,cell,true);
    const toolbar=wordTableSelectionToolbar(tools,{...wordTarget,cellRange},word,previewTableBorder,wordTablePen);
    if (toolbar) toolbar.style.position='static';
    return toolbar;
  }

  function wordContextActions(event: MouseEvent, target: Element): MenuAction[] {
    if (!wordEditable()) return [];
    const activeDrawing = wordFloatingObjectsAt(event.clientX, event.clientY).find(object => object.hasAttribute('data-selected'));
    if (activeDrawing) target = activeDrawing;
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
    const canEditText = canChange || protection.edit==='readOnly' && wordRangeAllowed(word,activeParts)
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
    const correction = clipboard && paragraph && wordProofingRange(text(paragraph.text), clipboard.startOffset, clipboard.endOffset);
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
        const offset = wordSourceOffset(owner, { node: link.parentNode,
          offset: Array.prototype.indexOf.call(link.parentNode.childNodes, link) });
        const revision = document?.revision;
        const edit = async (href: string | null) => {
          if (document?.revision !== revision) throw new Error(local(['链接位置已更改，请重新选择。', 'The link changed. Select it again.']));
          const retained = wordParagraphSelection(paragraphId, offset, offset + (link.textContent?.length ?? 0));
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
    const formats = clipboard && range && wordPasteFormats(!wordLocalPaste(range));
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
      run: () => app.act(async () => { if (clipboard && await prepareWordQuickAction(selection)) await pasteWord(defaultWordPaste(), undefined, clipboard, range) }) });
    if (selection && range && clipboard) {
      const point = new DOMRect(event.clientX,event.clientY,0,0);
      const mac = navigator.platform.startsWith('Mac');
      if (!wordControlParagraphs.has(clipboard.paragraphId) || wordControlParagraphs.get(clipboard.paragraphId)?.type==='rich-text') actions.push({
        label:local(['保留源格式粘贴','Keep source formatting']),icon:'clipboard-pen',sample:pasteState('rich',true),
        run:()=>app.act(async()=>{
          if (!await prepareWordQuickAction(selection)) return;
          const revision=document?.revision;
          const data=await readWordClipboard('source');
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
      const formats = canEditText ? wordTextFormatMenu(selectedTools, activeParts) : [];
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
          await copyWordPicture(current,data);
          if(cut && valid())await applyCommand({command:{kind:'word.deleteDrawing',drawingId}});
        });
        const formats=wordPasteFormats(true);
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
            const image=(await readWordClipboard('source')).images?.[0];
            if(!image){app.alert(local(['剪贴板中没有可用图片。','No picture on the clipboard.']));return}
            const data=await clipboardPictureData(image);
            const suffix=image.type==='image/jpeg'?'jpg':image.type.slice(6);
            if(valid())await applyCommand({command:{kind:'word.replaceImage',drawingId,...data,fileName:'Clipboard.'+suffix}});
          })},
        );
        actions.push(
          {label:local(['预览','Preview']),icon:'eye',run:()=>frame.querySelector<HTMLButtonElement>('[data-word-image-preview]')?.click()},
          {label:local(['旋转','Rotate']),icon:'rotate-cw',children:wordPictureTurns(view,current),run:()=>{}},
          {...tools.item(['删除','Delete'],{kind:'word.deleteDrawing',drawingId},'trash-2'),separated:true},
          {label:local(['更改图片','Change picture']),icon:'image-up',run:()=>{},children:[{
            label:local(['本地图片','Local picture']),icon:'image',run:()=>replaceWordPicture(view,frame,drawingId),
          }]},
          {label:local(['文字环绕','Wrap text']),icon:'text-wrap',children:wordPictureWrapActions(view,current,true),run:()=>{}},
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
      const tableActions: MenuAction[] = wordTableContextActions(tools, wordTarget);
      if (wordTarget.cell && wordTarget.row) {
        const select = (scope: 'cell' | 'row' | 'column' | 'table', caption: [string, string]) =>
          ({label:local(caption),run:()=>selectWordTablePart(scope)});
        tableActions.push({ label:local(['选择','Select']), icon:'mouse-pointer-2', separated: true,
          children:[select('cell',['单元格','Cell']),select('row',['行','Row']),
            select('column',['列','Column']),select('table',['表格','Table'])], run:()=>{} });
      }
      actions.push(...wordTableContextMenu(tools,{...wordTarget},target.closest<HTMLElement>('[data-word-cell]')!,word.trackChanges===true));
      actions.push({label:local(['全选表格','Select table']),icon:'table-2',separated:true,
        run:()=>selectWordTablePart('table')});
      if (wordTarget.cell && wordTarget.row) {
        const tableTarget = {...wordTarget};
        actions.push({label:local(['边框和底纹…','Borders and shading…']),icon:'square',disabled:word.trackChanges===true,
          run:()=>openWordCellBorders(tools,tableTarget,documentRoot,tableTarget.cellRange?undefined:holdWordColorTarget())});
        actions.push({label:local(['表格属性','Table properties']),icon:'table-properties',disabled:!canChange || word.trackChanges===true,
          run:()=>tableProperties(tools,tableTarget,documentRoot,tableTarget.cellRange ? undefined : holdWordColorTarget())});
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
    if (bookmark) openWordBookmark?.(bookmark);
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
    const target = wordCell(event.target);
    if (pictureCrop && !pictureCrop.frame.contains(event.target)) closeWordPictureCrop();
    const table = target?.closest('[data-word-table]');
    const previous = wordTarget.cell?.id;
    const shiftAnchor = event.shiftKey && previous
      ? [...(table?.querySelectorAll<HTMLTableCellElement>('[data-word-cell]') ?? [])].find(cell => cell.dataset.wordCell === previous)
      : undefined;
    wordPointerCell = shiftAnchor || target;
  });
  // Keep the browser's character anchor intact while the drag can return to
  // its source cell. Only the rectangular preview is visible across cells.
  let wordDragEnd: HTMLTableCellElement | undefined;
  const clearTablePreview = () => {
    if (!wordDragEnd) return;
    wordDragEnd = undefined;
    documentRoot.removeAttribute('data-word-cell-drag');
    paintWordCellRange(documentRoot, wordTarget.cellRange);
  };
  documentRoot.addEventListener('pointermove', event => {
    if (!wordPointerCell || !wordEditable() || !(event.buttons & 1) || !(event.target instanceof Element)) return;
    const next = wordCell(event.target);
    const range = wordCellRange(wordPointerCell, next);
    if (!range || !next) { clearTablePreview(); return }
    if (next === wordDragEnd) return;
    wordDragEnd = next;
    documentRoot.setAttribute('data-word-cell-drag','');
    paintWordCellRange(documentRoot,range);
  });
  const cancelTablePreview = () => { clearTablePreview(); wordPointerCell = undefined };
  window.addEventListener('pointerup', event => {
    if (!(event.target instanceof Node) || !documentRoot.contains(event.target)) cancelTablePreview();
    else clearTablePreview();
  }, { capture:true,signal:viewEvents.signal });
  window.addEventListener('pointercancel', cancelTablePreview, { signal:viewEvents.signal });
  window.addEventListener('blur', cancelTablePreview, { signal:viewEvents.signal });

  documentRoot.addEventListener('pointerup', event => {
    if (event.button !== 0 && document?.format === 'docx') return;
    const start = lastPaperClick;
    lastPaperClick = undefined;
    const paragraph = wordInputTarget(event.target);
    if (paragraph) {
      const range = window.document.caretRangeFromPoint(event.clientX, event.clientY);
      if (range && paragraph.contains(range.startContainer)) wordCarets.set(paragraph,
        wordSourceOffset(paragraph, { node: range.startContainer, offset: range.startOffset }));
    }
    if (event.target instanceof Element) {
      const page = event.target.closest<HTMLElement>('.office-page');
      const simpleClick = start?.id === event.pointerId && Math.hypot(event.clientX - start.x, event.clientY - start.y) <= 4
        && event.button === 0 && !event.shiftKey && wordEditable();
      const marker = simpleClick && event.target.closest('.word-list-marker');
      const item = marker && marker.closest<HTMLElement>('p[data-word-paper-text]')?.dataset.paragraph;
      if (item) {
        event.preventDefault();
        placeWordRange?.(wordParagraphSelection(item, 0, 0), true);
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
      if (paperBlank && !wordPaperSelection(documentRoot)) {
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
          const offset = after ? wordFragmentEnd(nearest) : wordFragmentStart(nearest);
          placeWordRange?.(wordParagraphSelection(id, offset, offset), true);
        }
      }
      documentRoot.querySelector('[data-word-revision-located]')?.removeAttribute('data-word-revision-located');
      const cells = wordCellRange(wordPointerCell, wordCell(event.target));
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
          paintWordCellRange(documentRoot);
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
        selection?.anchorNode && selection.focusNode && textTarget.contains(selection.focusNode) && wordPaperSelection(documentRoot)) {
        const { anchorNode, anchorOffset, focusNode, focusOffset } = selection;
        documentRoot.focus({ preventScroll:true });
        selection.setBaseAndExtent(anchorNode,anchorOffset,focusNode,focusOffset);
      }
      if (cells && event.button === 0) {
        const last = wordCell(event.target);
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
        const range = wordPaperSelection(documentRoot) ?? visibleWordTextRange();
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
        if (!ranges || !wordRangeAllowed(obj(snapshot.word),ranges)) return;
        const native = wordFormatBrush.marker ? wordRunFormatting(ranges).patch(wordFormatBrush.format)
          : wordPaintFormat(wordFormatBrush,ranges);
        if (native && selected) {
          const first=ranges[0];
          const after=first?.paragraph && ranges.length===1 && !selected.plain
            ? wordParagraphSelection(text(first.paragraph.id),first.start,first.end) : selected.range;
          if (!wordFormatBrush.persistent) setWordFormatBrush();
          app.act(async () => {
            if (await prepareWordQuickAction(selected)) {
              await applyCommand({ command: native }, undefined, { before: selected.range, after });
            }
          });
          return;
        }
      }
      if (wordEquationAddress(event.target)) {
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
  });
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
  });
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
  function clearWordInactiveSelection(): void {
    if (wordInactiveHighlight && CSS.highlights?.get('word-paper-inactive') === wordInactiveHighlight) {
      CSS.highlights.delete('word-paper-inactive');
    }
    wordInactiveHighlight = undefined;
  }
  documentRoot.addEventListener('focusout', () => {
    if (document?.format !== 'docx' || !CSS.highlights) return;
    const selection = window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed || !wordPaperSelection(documentRoot)) return;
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
  function editWordEquationSlot(target: EventTarget | null, placeholderOnly = false): boolean {
    if (!(target instanceof Element) || !wordEditable() || obj(snapshot.word).trackChanges === true) return false;
    const slot = target.closest('[data-word-math-slot]');
    if (!slot || placeholderOnly && !slot.hasAttribute('data-word-math-placeholder')) return false;
    const term=equationTermCommand(slot);
    if (!term) return false;
    app.form(slot.getBoundingClientRect(), [{ id: 'text', label: local(['公式项内容', 'Equation term']), value: term.expected }], ({ text: value }) =>
      applyCommand({ command: { ...term,text:value ?? '' } }));
    return true;
  }
  function equationTermCommand(slot:Element) {
    const address = slot.getAttribute('data-word-math-slot') ?? '';
    if (!/^\d+(?:\.\d+)*$/u.test(address)) return;
    const math = slot.closest('[data-word-math-ordinal]');
    const paragraphId = math?.closest<HTMLElement>('[data-paragraph]')?.dataset.paragraph;
    if (!paragraphId) return;
    const ordinal = Number(math?.getAttribute('data-word-math-ordinal'));
    const run = list(wordNodes.get(paragraphId)?.runs).find(run => obj(run.math).ordinal === ordinal);
    const source = run && wordMathNode(obj(run.math), address);
    const expected = source && wordMathSlot(source);
    if (expected === undefined) return;
    return { kind:'word.editMathSlot',paragraphId,ordinal,path:address.split('.').map(Number),expected };
  }
  documentRoot.addEventListener('mousedown', event => {
    if (document?.format !== 'docx' || !wordEditable() || event.detail !== 3 || event.button !== 0
      || event.shiftKey || event.altKey || event.metaKey || event.ctrlKey || !(event.target instanceof Element)
      || event.target.closest('button, input, select, [data-word-picture], [data-word-equation-ordinal]')) return;
    const paragraph = wordBodyParagraph(event.target);
    const id = paragraph?.dataset.paragraph;
    const model = id && wordNodes.get(id);
    if (!paragraph || !id || !model || !request || !placeWordRange?.(wordParagraphSelection(id, 0, text(model.text).length), true)) return;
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
    if (editWordEquationSlot(event.target, true)) {event.preventDefault();return}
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
    placeWordRange?.(wordParagraphSelection(paragraphId,right?tab+1:0,right?content.length:tab),false);
  });
  documentRoot.addEventListener('dblclick', event => {
    if (editWordEquationSlot(event.target)) { event.preventDefault(); return }
    if (editWordTextBox(event.target)) { event.preventDefault(); return }
    const region = event.target instanceof Element ? event.target.closest<HTMLElement>('[data-word-story]') : null;
    const target = region && wordPageStoryTarget(region);
    if (target) {
      event.preventDefault();
      if (!region.hasAttribute('data-word-story-active')) enterWordPageStory(region, target, event);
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
    if (event.key === 'Escape') return placeWordRange?.(wordParagraphSelection(anchor, 0, 0), true) ?? false;
    if (documentRoot.hasAttribute('data-word-floating-moving')
      || !object.matches(':is([data-word-picture],[data-word-native-shape],[data-word-text-box]):not([data-word-connector])')) return false;
    const word = obj(snapshot.word);
    if (word.trackChanges === true || obj(obj(word.settings).documentProtection).enforcement === true) return false;
    const position = wordFloatingPlacement(object);
    const page = object.closest<HTMLElement>('.office-page');
    if (!position || !page) return false;
    const x = event.key === 'ArrowLeft' ? -1 : event.key === 'ArrowRight' ? 1 : 0;
    const y = event.key === 'ArrowUp' ? -1 : event.key === 'ArrowDown' ? 1 : 0;
    if (!x && !y) return false;
    const nextX = position.x + x * 4 / 3;
    const nextY = position.y + y * 4 / 3;
    const withinPage = x ? nextX >= 0 && nextX <= page.offsetWidth - position.width
      : nextY >= 0 && nextY <= page.offsetHeight - position.height;
    if (withinPage && !event.repeat) command({ command: wordFloatingPositionCommand(position, x ? { x: nextX } : { y: nextY }) });
    return true;
  }
  documentRoot.addEventListener('keydown', event => {
    if (document?.format === 'docx' && (event.isComposing || paperInput.composing || event.keyCode === 229)) return;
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
    if (document?.format === 'docx' && moveWordEquationSlot(event)) {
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
      const range = wordPaperSelection(documentRoot);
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
      const {aligned,paragraphCommand}=wordFormattingTarget(list(word.blocks),first,selected.range,start.offset,end.offset);
      if (!aligned.length || start.paragraphId!==end.paragraphId && aligned.length<selected.parts.length
        || !wordRangeAllowed(word,selected.parts)) return;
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
        const ids=wordLogicalRevisions(list(word.revisions)).map(r=>text(r.id));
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
          && !word.trackChanges && !obj(obj(word.settings).documentProtection).enforcement && wordRangeAllowed(word,selected.parts)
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
      const formatting = wordRunFormatting(selected.parts, collapsed ? wordTyping?.format ?? {} : undefined, wordRangeAllowed(obj(snapshot.word),selected.parts));
      const key = event.key.toLowerCase();
      event.preventDefault();
      event.stopPropagation();
      if (event.repeat || !formatting.canFormat) return;
      const position=event.shiftKey?'superscript':'subscript';
      if (scriptKey) lastWordFormat(tools).script=position;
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
          clearDiagramNode(object);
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
          ? wordSourceOffset(wordParagraph, { node: object.parentNode, offset: Array.prototype.indexOf.call(object.parentNode.childNodes, object) }) : 0;
        const caret = paragraphId ? wordParagraphSelection(paragraphId, offset, offset) : undefined;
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
          placeWordRange?.(wordParagraphSelection(anchor, offset, offset), true);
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
            const offset = next && right ? wordFragmentStart(destination) : wordFragmentEnd(destination);
            placeWordRange?.(wordParagraphSelection(destination.dataset.paragraph,offset,offset),true);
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
      const range = wordPaperSelection(documentRoot);
      if (range) {
        event.preventDefault();
        event.stopPropagation();
        applyWordPaperInput({ type: event.key === 'Backspace' ? 'deleteContentBackward' : 'deleteContentForward', text: '', range });
        return;
      }
    }
    // Locating a hit moves focus out of the modeless Find window and back
    // to the page. Escape still dismisses Find before exiting the story.
    if (wordSearchDialog?.open && event.key === 'Escape' && !event.isComposing && !paperInput.composing
      && !event.defaultPrevented && (event.target === documentRoot ||
        event.target instanceof HTMLElement && !!event.target.closest('[data-paragraph]'))) {
      event.preventDefault();
      event.stopPropagation();
      wordSearchDialog.close();
      return;
    }
    if (event.target === documentRoot && event.key === 'Escape') {
      if (wordEditable() && !event.defaultPrevented && !wordStoryEdit && !wordTarget.cellRange
          && !wordFormatBrush && !wordTableBorderMode && !wordBoxTool && !pictureCrop && !grouping.boxActive()) {
        const range=wordPaperSelection(documentRoot);
        if (range && (range.start.paragraphId!==range.end.paragraphId || range.start.offset!==range.end.offset)) {
          event.preventDefault();
          closeWordFormatBar?.();
          wordCopySelection.clear();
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
      const next = wordEditable() ? moveWordPaperBoundary(documentRoot, event) : undefined;
      if (next) {
        selectWord(next, window.getSelection());
        return;
      }
      if (wordEditable() && event.shiftKey && !event.altKey && !event.ctrlKey && !event.metaKey
        && (event.key === 'ArrowLeft' || event.key === 'ArrowRight')) {
        const selection = window.getSelection();
        if (selection && wordPaperSelection(documentRoot)) {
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
        if (selection?.direction === 'none' && !selection.isCollapsed && selection.anchorNode && selection.focusNode && wordPaperSelection(documentRoot)) {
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
      const outer = wordCell(selected?.parentElement);
      const range = wordCellRange(outer, outer, true);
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
      const current = owner && wordCell(owner);
      const tableId = current?.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable;
      if (current && tableId) {
        const positions = wordTableCells(documentRoot, tableId);
        const index = positions.findIndex(cell => cell.dataset.wordCell === current.dataset.wordCell);
        const next = index >= 0 ? positions[index + (event.shiftKey ? -1 : 1)] : undefined;
        if (next) {
          event.preventDefault();
          const page = Number(next.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
          if (page && page !== wordPage) openPage?.(page);
          const target = next.querySelector<HTMLElement>('[data-inline-editable]') ?? next;
          const paragraphId = target.dataset.paragraph;
          if (paragraphId && placeWordRange?.(wordParagraphSelection(paragraphId, 0, 0), true)) return;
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
      const range = wordPaperSelection(documentRoot);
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
      enterWordPageStory(event.target as HTMLElement, target);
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
      const offset = wordFragmentStart(body);
      return placeWordRange?.(wordParagraphSelection(body.dataset.paragraph, offset, offset), true) ?? false;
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
  function clearSheetTracing(): void {
    sheetTraces = [];
    sheetView?.trace(sheetTraces);
    scheduleRibbon();
  }
  function auditFormula(direction: SheetAuditAction, anchor: HTMLElement, showList=false): void {
    if (direction==='clearPrecedents' || direction==='clearDependents') {
      sheetTraces=sheetTraces.filter(t=>t.kind!==(direction==='clearPrecedents'?'precedents':'dependents'));
      sheetView?.trace(sheetTraces);
      scheduleRibbon();
      return;
    }
    if (direction === 'clear') {
      clearSheetTracing();
      return;
    }
    const selected = sheetTarget;
    if (!selected) return;
    const fallbackAnchor = anchor.getBoundingClientRect();
    app.act(async () => {
      await pendingMutation;
      const revision = document?.revision;
      const { content } = await get({ view: 'formulaAudit', sheet: selected.sheet, cell: selected.cell, direction }, request?.signal);
      if (!document || document.revision!==revision
        || selected.sheet!==sheetTarget?.sheet || selected.cell!==sheetTarget.cell) return;
      const targets = list(content.targets);
      if (direction !== 'errors') {
        sheetTraces = sheetTraces.filter(area => area.kind !== direction);
        for (const target of targets) sheetTraces.push({ kind: direction, sheetId: text(target.sheetId), top: number(target.top),
          bottom: number(target.bottom), left: number(target.left), right: number(target.right),
          source:{sheetId:selected.sheet,cell:selected.cell} });
        sheetView?.trace(sheetTraces);
      }
      const caption = direction === 'precedents' ? local(['引用位置', 'Precedents']) : direction === 'dependents'
        ? local(['从属公式', 'Dependents']) : local(['公式错误', 'Formula errors']);
      const openResults = (offset = 0) => {
        const pageSize = 30;
        let navigate = false;
        const follow = (run:()=>void) => () => { navigate=true; run() };
        const items = targets.slice(offset, offset + pageSize).map(target => {
          const start = text(target.start);
          const end = text(target.end);
          const address = start === end ? start : start + ':' + end;
          const state = obj(target.calculationIssue).state;
          const warning=state?calculationDescription(obj(target.calculationIssue),app.language.startsWith('zh')):'';
          return { label: [text(target.name)+'!'+address, warning, text(target.error)].filter(Boolean).join(' · '),
            icon: target.sheetId === selected.sheet ? 'corner-down-right' : 'external-link', disabled: target.visible === false,
            run: follow(() => { sheetView?.locate(text(target.sheetId), start, end) }) };
        });
        if (offset > 0) items.unshift({ label: app.tr('previousPage'), icon: 'chevron-left', disabled: false, run: follow(() => openResults(offset - pageSize)) });
        if (offset + pageSize < targets.length) items.push({ label: app.tr('nextPage'), icon: 'chevron-right', disabled: false, run: follow(() => openResults(offset + pageSize)) });
        const issue = obj(content.calculationIssue);
        if (issue.state) {
          const explanation=calculationDescription(issue,app.language.startsWith('zh'));
          const source = text(issue.source);
          const sheet = sheets().find(s=>s.name===source.slice(0,source.lastIndexOf('!')));
          items.unshift({label:[explanation,issue.name,source].join(' · '),icon:'circle-alert',disabled:!sheet,
            run:follow(()=>{if(sheet) sheetView?.locate(text(sheet.id),source.slice(source.lastIndexOf('!')+1))})});
        }
        const offline = obj(content.offlineFormula);
        if (offline.state === 'cached' || offline.state === 'pending') {
          const sources = Array.isArray(offline.sources) ? offline.sources.map(String).join(', ') : '';
          const message = offline.state === 'cached'
            ? local(['外部依赖未载入 · 使用已保存值','External dependency unavailable · Saved value'])
            : local(['外部依赖未载入 · 暂无缓存','External dependency unavailable · No cached value']);
          items.unshift({label:message+' · '+sources,icon:'circle-alert',disabled:true,run:()=>{}});
        }
        if (!items.length) items.push({ label: app.tr('noMatch'), icon: 'minus', disabled: true, run: () => {} });
        const visibleTrace = sheetTraces;
        // Changing sheets can replace the ribbon while the dependency graph is being read.
        const bounds=anchor.isConnected ? anchor.getBoundingClientRect() : fallbackAnchor;
        app.popups.menu({x:bounds.x,y:bounds.bottom,width:bounds.width,height:0},items,{caption,restoreFocus:anchor,onClose:()=>{
          if (direction==='errors') return;
          queueMicrotask(()=>{ if (!navigate && sheetTraces===visibleTrace) clearSheetTracing() });
        } });
      };
      const direct=!showList && anchor.closest('.document-ribbon') && direction!=='errors' && targets.length>0;
      if (!direct) openResults();
      else scheduleRibbon();
      if (direction !== 'errors') {
        const clear = ribbon.querySelector<HTMLButtonElement>('[data-office-command="' + CSS.escape(local(['清除公式追踪', 'Clear tracing'])) + '"]');
        if (clear) clear.disabled = sheetTraces.length === 0;
      }
    });
  }
  function requiresDataValidation(command: Fields): boolean {
    if (command.kind === 'document.batch') return list(command.commands).some(requiresDataValidation);
    const kind = text(command.kind);
    const transfer = ['sheet.copyCell','sheet.copyRange','sheet.moveCell','sheet.moveRange'].includes(kind);
    if (transfer ? ['formats','validation'].includes(text(command.paste))
      : !['sheet.setCell','sheet.setRange','sheet.setTypedCell','sheet.autoSumSelection','sheet.appendRecord',
        'sheet.categorizedSubtotal','sheet.consolidateRanges','sheet.createPivotTable'].includes(kind)) return false;
    const id = transfer ? command.destinationSheetId : command.sheet ?? command.sheetId;
    return list(sheets().find(sheet => sheet.id === id)?.dataValidations).some(rule => rule.showErrorMessage === true);
  }
  async function applySheetSelectionPlan(fields: Fields): Promise<void> {
    const revision = document?.revision;
    if (revision === undefined || document?.format !== 'xlsx') return;
    const plan = await get(fields,request?.signal);
    if (plan.document.revision !== revision || document?.revision !== revision) throw new Error(local([
      '工作簿已修改，请重新选择后重试','The workbook changed. Select the cells and try again.',
    ]));
    const commands = list(plan.content.commands);
    if (fields.view==='selection-edit' && fields.operation!=='insert-text') {
      const skipped=Array.isArray(plan.content.skipped)?plan.content.skipped:[];
      const cells=commands.map(item=>text(item.cell)+' → '+String(item.value));
      const title=local(['转换会更改数据类型','Conversion changes the value type'])+' · '+commands.length;
      const details=skipped.length?' · '+local(['无法转换','Cannot convert'])+' '+skipped.join(', '):'';
      app.popups.menu(host,[{label:local(['确认转换','Confirm conversion']),disabled:!commands.length,run:()=>app.act(async()=>{
        if (document?.revision!==revision || document?.mode!=='edit' || !sheetTarget || sheetTarget.sheet!==fields.sheet ||
          JSON.stringify(sheetTarget.ranges??[sheetTarget.range])!==JSON.stringify(fields.ranges)) throw new Error(local(['请重新预览','Preview the selection again']));
        await applyCommand({command:{kind:'document.batch',commands}});
      })},{label:app.tr('cancel'),run:()=>sheetView?.focus()}],{caption:title+' · '+cells.join(', ')+details});
      return;
    }
    if (commands.length) await applyCommand({command:{kind:'document.batch',commands}});
  }
  function sheetProtection(sheetId: string): Fields {
    return obj(sheets().find(worksheet => worksheet.id === sheetId)?.protection);
  }
  function setSheetPainter(source?: SheetFormatPainter): void {
    sheetPainter = source;
    sheetView?.setPainter(source);
    if (source) sheetView?.focus();
    scheduleRibbon();
  }
  async function openSheetMerge(anchor: HTMLElement, selection: SheetSelection,variant:'all'|'rows'|'center'|'join'|'equal'='center'): Promise<void> {
    const position = anchor.getBoundingClientRect();
    await pendingMutation;
    if (document?.format !== 'xlsx' || document.mode !== 'edit') return;
    const { id: documentId, revision } = document;
    const current = () => document?.id === documentId && document.revision === revision && document.mode === 'edit'
      && sheetTarget?.sheet === selection.sheet && sheetTarget.range === selection.range && (sheetTarget.ranges?.length ?? 1) === 1;
    if (!current()) return;
    const { document: projected, content } = await get({ view:'selection-merge',sheet:selection.sheet,range:selection.range,variant,layout:'lines',
      checkBelow:variant==='equal'&&mergePreference(app,'continue')==='ask' },request?.signal);
    if (!current() || projected.revision !== revision) return;
    const range = text(content.range);
    const keep = text(content.anchor);
    if(variant==='join'||variant==='equal'){
      const spans=variant==='join'?[range]:Array.isArray(content.spans)?content.spans.filter((ref):ref is string=>typeof ref==='string'):[];
      if(!spans.length)throw new Error(local(['没有相邻的相同值','No adjacent equal values']));
      const apply=async(extend:boolean)=>{
        if(!current())return;
        const commands:Fields[]=spans.map((reference,index)=>({kind:'sheet.mergeCells',sheetId:selection.sheet,
          range:extend&&index===spans.length-1?text(content.extended):reference,discardCoveredContent:true}));
        if(variant==='join'&&content.count)commands.push(
          {kind:'sheet.setCell',sheet:selection.sheet,cell:keep,value:text(content.joined)},
          {kind:'sheet.setRangeStyle',sheetId:selection.sheet,range,style:{alignment:{wrapText:true,vertical:'top'}}});
        await tools.dispatch({kind:'document.batch',commands});
      };
      if(variant==='equal'&&content.extended){
        askMerge(app,'continue',local(['下方还有相同的值','More matching cells below'])+' · '+text(content.extended),
          local(['仅合并选区','Selection only']),local(['一并合并','Include matching cells']),value=>app.act(()=>apply(value)),false);
        return;
      }
      return apply(false);
    }
    const count = number(content.count);
    const hiddenRows = number(content.hiddenRows);
    const hiddenColumns = number(content.hiddenColumns);
    const values = list(content.contents).map(item => text(item.cell) + (item.value ? ' ' + text(item.value) : ''));
    if (count > values.length) values.push(local(['另有 '+(count-values.length)+' 格','and '+(count-values.length)+' more']));
    const caption = [range+' · '+(variant==='rows'?local(['每行保留首格','Keep the first cell in each row']):
      local(['保留 '+keep,'Keep '+keep])+(variant==='center'?local([' 并居中',' and center']):''))];
    if (count) caption.push(local(['将清除 '+count+' 格 '+values.join('、'),'Clear '+count+' cells · '+values.join(', ')]));
    if (hiddenRows || hiddenColumns) caption.push(local(['含 '+hiddenRows+' 个隐藏行、'+hiddenColumns+' 个隐藏列',
      'Includes '+hiddenRows+' hidden rows and '+hiddenColumns+' hidden columns']));
    const merge = (discardCoveredContent: boolean) => {
      if (!current()) return;
      const bounds=sheetRange(range)!;
      const command={kind:'sheet.mergeCells',sheetId:selection.sheet,range,discardCoveredContent};
      if(variant==='all')return tools.dispatch(command);
      const commands=variant==='center'?
        [command,{kind:'sheet.setRangeStyle',sheetId:selection.sheet,range,style:{alignment:{horizontal:'center',vertical:'center'}}}]:
        Array.from({length:bounds.end.row-bounds.start.row+1},(_,index)=>{
          const row=bounds.start.row+index;
          return {...command,range:sheetColumn(bounds.start.column)+row+':'+sheetColumn(bounds.end.column)+row};
        });
      return tools.dispatch({kind:'document.batch',commands});
    };
    if(!count)return merge(false);
    if(variant==='rows'){
      app.popups.menu(position,[
        {label:local(['保留各行首格并清空其余内容','Keep each first cell and clear the rest']),danger:true,run:()=>app.act(()=>merge(true))},
        {label:app.tr('cancel'),run:()=>{}},
      ],{caption:caption.join(' · ')});
      return;
    }
    const bounds=sheetRange(range)!;
    const single=bounds.start.column===bounds.end.column;
    const key=single?'column':'columns';
    const pref=mergePreference(app,key);
    const alternate=single?'equal':'join';
    const decide=(useAlternate:boolean)=>{
      if(!current())return;
      if(useAlternate)app.act(()=>openSheetMerge(anchor,selection,alternate));
      else app.act(()=>merge(true));
    };
    if(pref==='normal'||pref===alternate){decide(pref===alternate);return}
    askMerge(app,key,caption.join(' · '),local(['保留左上格并清空其他内容','Keep top-left and clear other content']),
      single?local(['合并相同单元格','Merge equal cells']):local(['合并内容','Merge contents']),decide);
  }
  async function applySheetPainter(selection: SheetSelection): Promise<void> {
    const source = sheetPainter;
    if (!source || !sheetSelectionStyle(selection,sheetProtection(selection.sheet),{})) return;
    if (!source.persistent) setSheetPainter();
    const apply=(ranges:string[])=>{
      const commands=ranges.map(range=>({
        kind:'sheet.setRangeStyle',sheetId:selection.sheet,range,
        source:{sheetId:source.sheetId,cell:source.cell,range:source.range},
      }));
      return commands.length===1 ? commands[0]! : {kind:'document.batch',commands};
    };
    const before=document?.revision;
    await tools.dispatch(apply([...(selection.ranges??[selection.range])]));
    if(source.persistent || !document || document.revision===before || (selection.ranges?.length??1)>1) return;
    const revision=document.revision;
    const current=()=>document?.revision===revision && document.mode==='edit' && sheetTarget?.sheet===selection.sheet
      && sheetTarget.cell===selection.cell && sheetTarget.range===selection.range;
    if(!current())return;
    sheetView?.offerPainterChoice({sheet:selection.sheet,range:selection.range,choose:async action=>{
      if(!current())return;
      if(action==='repeat'){setSheetPainter({...source,persistent:true});return}
      const {content}=await get({view:'selection-painter',sheet:selection.sheet,cell:selection.cell,mode:action},request?.signal);
      if(!current())return;
      const targets=Array.isArray(content.ranges)?content.ranges.filter((r):r is string=>typeof r==='string'&&!!sheetRange(r)):[];
      if(!targets.length)throw new Error(local(action==='below'
        ?['下方没有连续的非空单元格','No consecutive data below the selection']
        :['没有其他相同内容的单元格','No matching cells found']));
      if(!sheetSelectionStyle(selection,sheetProtection(selection.sheet),{}))return;
      const address=sheetAddress(selection.cell)!;
      await applyCommand({command:apply(targets)},undefined,undefined,{
        sheet:selection.sheet,active:address,origin:address,extent:action==='below'?sheetRange(targets[0]!)!.end:address,
        additional:action==='below'?[]:targets.map(ref=>sheetRange(ref)!),pane:sheetView?.selectionAnchor()?.pane,
      });
    }});
  }
  async function transferSheetRange(edit: SheetRangeTransfer, anchor: Anchor): Promise<void> {
    const { sheet, source, destination, end, copy, insert, reorder } = edit;
    const before = document;
    if (!before || before.format !== 'xlsx' || before.mode !== 'edit') return;
    const { id: sourceDocument, revision } = before;
    const from = sheetColumn(destination.column)+destination.row;
    const last = sheetColumn(end.column)+end.row;
    const destinationRange = from === last ? from : from + ':' + last;
    const current = () => document?.id === sourceDocument && document.revision === revision && document.mode === 'edit'
      && sheetTarget?.sheet === sheet && sheetTarget.range === source;
    const transfer = {
      kind:copy ? 'sheet.copyRange' : 'sheet.moveRange', sourceSheetId:sheet,destinationSheetId:sheet,
      range:source,destinationCell:from,
    };
    const place = (command:Fields = transfer) => {
      if (!current()) return;
      return applyCommand({command},undefined,undefined,{ sheet,active:destination,origin:destination,extent:end,additional:[],
        pane:sheetView?.selectionAnchor()?.pane });
    };
    if (reorder) {
      const {axis,before} = reorder;
      const bounds = sheetRange(source)!;
      return place({ kind:axis==='row' ? 'sheet.moveRows' : 'sheet.moveColumns',sheetId:sheet,before,
        [axis==='row' ? 'startRow' : 'startColumn']:bounds.start[axis], count:bounds.end[axis]-bounds.start[axis]+1,
      });
    }
    if (insert) {
      const bounds = sheetRange(source)!;
      const axis = insert==='right' ? 'column' : 'row';
      const cross = axis==='column' ? 'row' : 'column';
      const intersects = bounds.end[axis]>=destination[axis] && bounds.start[cross]<=end[cross] && bounds.end[cross]>=destination[cross];
      if (intersects) {
        if (bounds.start[axis]<destination[axis] || bounds.start[cross]<destination[cross] || bounds.end[cross]>end[cross]) {
          throw new Error(local(['插入会将源选区分开，请选择其他插入位置','The insertion would split the source range. Choose another destination.']));
        }
        const shift = end[axis]-destination[axis]+1;
        if (bounds.end[axis]+shift>(axis==='column'?sheetLimits.columns:sheetLimits.rows)) {
          throw new RangeError(local(['移位会超出工作表边界','The insertion would shift the source beyond the worksheet']));
        }
        bounds.start[axis] += shift;
        bounds.end[axis] += shift;
        const first = sheetColumn(bounds.start.column)+bounds.start.row;
        const last = sheetColumn(bounds.end.column)+bounds.end.row;
        transfer.range = first===last ? first : first+':'+last;
      }
      return place({kind:'document.batch',commands:[
        {kind:'sheet.insertCells',sheetId:sheet,range:destinationRange,direction:insert},transfer,
      ]});
    }
    if (sheetProtection(sheet).sheet === true) {
      const preview = await get({view:'validateInput',command:transfer},request?.signal);
      if (!current() || preview.document.revision !== revision) return;
    }
    const preview = await get({view:'selection-transfer',sheet,source,destination:destinationRange,copy},request?.signal);
    if (!current() || preview.document.revision !== revision) return;
    const count = number(preview.content.count);
    const hidden = sheetHiddenDimensions(sheets().find(item=>item.id===sheet)?.layout as SheetLayout | undefined,destination,end);
    if (!count && !hidden.rows && !hidden.columns) return place();
    const caption = [count ? local([destinationRange + ' 中将覆盖 ' + count + ' 个非空单元格',
      destinationRange + ' will replace ' + count + (count === 1 ? ' occupied cell' : ' occupied cells')]) : destinationRange];
    if (hidden.rows || hidden.columns) caption.push(local(['目标包含 '+hidden.rows+' 个隐藏行、'+hidden.columns+' 个隐藏列',
      'Includes '+hidden.rows+' hidden rows and '+hidden.columns+' hidden columns']));
    app.popups.menu(anchor, [
      { label:count ? local(['覆盖目标内容','Replace destination contents']) : copy
        ? local(['复制到整个区域','Copy into the entire range']) : local(['移动到整个区域','Move into the entire range']),
        icon:count ? 'replace' : copy ? 'copy' : 'move', danger:count>0, run:() => app.act(()=>place()) },
      { label:app.tr('cancel'), icon:'x', run:() => {} },
    ], { caption:caption.join(' · ') });
  }
  function transformSheetSelection(edit: SheetSelectionEdit): Promise<void> {
    const selection = sheetTarget;
    if (!selection) return Promise.resolve();
    return applySheetSelectionPlan({view:'selection-edit',sheet:selection.sheet,ranges:selection.ranges ?? [selection.range],...edit});
  }
  function showSheetSmartFill(selection = sheetTarget,gesture?:SheetGestureFill): void {
    if (!selection || document?.format !== 'xlsx' || document.mode !== 'edit') return;
    if ((selection.ranges?.length ?? 1) > 1) {
      app.alert(local(['请选择连续的单列区域','Select a contiguous range in one column']));
      return;
    }
    const fillInteraction=gesture?.transaction?.id;
    if(gesture&&(gesture.sheet!==selection.sheet||gesture.range!==selection.range||gesture.transaction?.revision!==document.revision))return;
    smartFillDialog?.close();
    smartFillDialog = openSheetSmartFill(app,host,{
      range:selection.range,
      async load(signal) {
        commitInput();
        await pendingMutation;
        if (document?.format !== 'xlsx' || document.mode !== 'edit') throw new Error(local(['工作表已关闭','The worksheet closed']));
        const revision = document.revision;
        const {content} = await get({view:'selection-smart-fill',sheet:selection.sheet,range:selection.range,fillInteraction,suggestFirst:true},signal);
        if (document?.revision !== revision) throw new Error(local(['工作簿已更改，请重新预览','The workbook changed. Open the preview again.']));
        const proposals = list(content.proposals).map(item=>({cell:text(item.cell),value:text(item.value)}));
        return {revision,status:text(content.status),examples:number(content.examples),proposals};
      },
      async apply(revision,proposals) {
        if (document?.revision !== revision || document.mode !== 'edit') throw new Error(local(['工作簿已更改，请重新预览','The workbook changed. Open the preview again.']));
        const {content}=await get({view:'selection-smart-fill',sheet:selection.sheet,range:selection.range,fillInteraction,
          suggestFirst:true,accepted:proposals},request?.signal);
        if(document?.revision!==revision||!content.command||list(content.skipped).length)
          throw new Error(local(['工作簿已更改，请重新预览','The workbook changed. Open the preview again.']));
        await applyCommand({command:obj(content.command)});
        return document?.revision !== revision;
      },
      locate: cell=>{ sheetView?.locate(selection.sheet,cell) },
    });
  }
  async function gestureSheetFill(edit: SheetGestureFill): Promise<void> {
    const revision = document?.revision;
    if (revision === undefined || document?.format !== 'xlsx') return;
    const {transaction,...fill} = edit;
    if (transaction && transaction.revision!==revision) throw new Error(local([
      '工作簿已修改，请重新填充','The workbook changed. Fill the range again.',
    ]));
    const cursor = document.cursor;
    const plan = await get({ view:'selection-fill',...fill,visibleOnly:true },request?.signal);
    if (plan.document.revision !== revision || document?.revision !== revision) throw new Error(local([
      '工作簿已修改，请重新选择后重试','The workbook changed. Select the cells and try again.',
    ]));
    const commands = list(plan.content.commands);
    const range = sheetRange(text(plan.content.range));
    if (!commands.length || !range) return;
    const interaction = transaction?.id ?? crypto.randomUUID();
    await applyCommand({command:{kind:'document.batch',commands,xlsxInteraction:{id:interaction,...(transaction ? {replace:true} : {})}}},undefined,undefined,{
      sheet:edit.sheet,active:sheetAddress(edit.source.split(':')[0]!) ?? range.start,origin:range.start,extent:range.end,additional:[],
      pane:sheetView?.selectionAnchor()?.pane,
    });
    if (document && document.revision !== revision && document.cursor>=cursor && edit.mode !== 'shrink') sheetView?.offerFillChoice({
      sheet:edit.sheet,source:edit.source,range:text(plan.content.range),mode:edit.mode,
      sequence:edit.mode==='series' || edit.mode!=='repeat' && edit.sequence===true,
      transaction:{id:interaction,revision:document.revision},
    });
  }
  function fillSheetSelection(edit: SheetFillEdit): Promise<void> {
    const selection = sheetTarget;
    if (!selection || (selection.ranges?.length ?? 1)>1 && !selection.visibleRange) return Promise.resolve();
    const range = selection.visibleRange ?? selection.range;
    const first = sheetRange(range)?.start;
    return applySheetSelectionPlan({view:'selection-fill',sheet:selection.sheet,range,
      ...(edit.mode === 'repeat' && first ? {source:sheetColumn(first.column)+first.row} : {}),...edit,
      visibleOnly:Boolean(selection.visibleRange) || edit.visibleOnly}).then(()=>{if(edit.mode==='direction')sheetView?.focus()});
  }
  async function setCell(sheetId: string, cell: string, value: string, dateOrder: SheetDateOrder | undefined,
    change: SheetInputChange): Promise<SheetInputResult> {
    const source = document;
    const signal = request?.signal;
    const dateSystem = obj(snapshot.workbook).dateSystem === '1904' ? '1904' : '1900';
    function entryCommands(target: string, format: Pick<SheetInputChange,'numberFormat'|'textOnly'|'richTextEdits'>): Fields[] | Promise<Fields[]> {
      if (format.richTextEdits?.length) return [{kind:'sheet.setCell',sheet:target,cell,value:value || null,
        ...(value ? {richTextEdits:format.richTextEdits} : {})}];
      const asNumber = (numberValue: number, implicitFormat?: string) => {
        const command = {kind:'sheet.setCell',sheet:target,cell,value:numberValue};
        return implicitFormat && (!format.numberFormat || format.numberFormat.toLowerCase()==='general') ? [command,
          {kind:'sheet.setRangeStyle',sheetId:target,range:cell,style:{numberFormat:implicitFormat}},
        ] : [command];
      };
      const multiline = value.includes('\n');
      const date = !format.textOnly && !multiline && dateOrder && parseSheetDateEntry(value,dateOrder,dateSystem);
      if (date) return asNumber(date.value,date.format);
      const formula = !format.textOnly && value.startsWith('=') && value.length > 1 ? value.slice(1) : undefined;
      const explicitText = value.startsWith("'");
      const interpret = !format.textOnly && !multiline && !formula && !explicitText;
      if (interpret) {
        const literal = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)(%)?$/iu.exec(value);
        if (literal) {
          const numericValue = Number(literal[1]) / (literal[2] ? 100 : 1);
          if (Number.isFinite(numericValue)) return asNumber(numericValue,literal[2] ? (literal[1]?.includes('.') ? '0.00%' : '0%') : undefined);
        }
      }
      const input = explicitText ? value.slice(1) : formula || value === '' ? null : format.textOnly || multiline ? value
        : /^(?:true|false)$/i.test(value) ? /^true$/i.test(value) : value;
      const fallback = [{kind:'sheet.setCell',sheet:target,cell,value:input,...(formula ? {formula:{kind:'normal',text:formula}} : {})}];
      if (!interpret || value.length>128 || !/\p{Nd}/u.test(value)
          || !/\p{Sc}|(?<!\p{L})[A-Za-z]{3}(?!\p{L})/u.test(value)) return fallback;
      return get({view:'number-format',action:'currency-entry',sheet:target,cell,input:value,locale:app.language},signal).then(currency=>
        typeof currency.content.value==='number' ? [{kind:'sheet.setCell',sheet:target,cell,value:currency.content.value}] : fallback);
    }
    async function groupedEntry(target: string): Promise<Fields[]> {
      const peer = sheets().find(item=>item.id===target);
      const address = sheetAddress(cell);
      if (!peer || !address) throw new Error(local(['工作表组已变更，请重新选择。','The worksheet group changed. Select it again.']));
      const location = text(peer.name)+'!'+cell;
      const inside = (range: string) => {
        const bounds = sheetRange(range);
        return bounds && address.row>=bounds.start.row && address.row<=bounds.end.row
          && address.column>=bounds.start.column && address.column<=bounds.end.column;
      };
      const merge = list(peer.merges).find(item=>inside(text(item.reference)));
      if (merge && merge.topLeftCell!==cell) throw new Error(local([
        location+' 属于合并区域 '+text(merge.reference)+'。请选择合并起始格。',
        location+' is within '+text(merge.reference)+'. Select the merged anchor.',
      ]));
      const spill = list(peer.spills).find(item=>!item.blocked && item.anchor!==cell && inside(text(item.range)));
      if (spill) throw new Error(local([location+' 由溢出源格 '+text(spill.anchor)+' 生成。',location+' is a result of the spill in '+text(spill.anchor)+'.']));
      const response = await get({view:'grid',sheet:target,rowStart:address.row,rowCount:1,columnStart:address.column,columnCount:1},signal);
      const previous = list(list(response.content.rows)[0]?.cells).find(item=>item.ref===cell);
      const style = obj(previous?.style);
      const allowed = (Array.isArray(peer.protectedRanges) ? peer.protectedRanges : []) as SheetProtectionRanges;
      if (!sheetCellWritable(obj(peer.protection).sheet===true,allowed,address.row,address.column,style.locked!==false)) {
        throw new Error(local([location+' 已锁定。',location+' is locked.']));
      }
      const numberFormat = text(style.numberFormat);
      return entryCommands(target,{numberFormat,textOnly:numberFormat==='@' && !previous?.formula});
    }
    const primary = entryCommands(sheetId,change);
    const commands = Array.isArray(primary) ? primary : await primary;
    for (const target of change.groupedSheets ?? []) commands.push(...await groupedEntry(target));
    if (source?.id!==document?.id || signal?.aborted) return 'cancelled';
    const write: SheetInputChange & { result?: SheetInputResult } = { ...change };
    const command = commands.length===1 ? commands[0]! : {kind:'document.batch',commands};
    await applyCommand({ command }, undefined, undefined, undefined, write);
    return write.result ?? 'cancelled';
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

  let sheetLanguage = app.language;
  function content(continued?: ResumePapers): void {
    if (slideViewport && slideViewport.mode === document?.mode) slideViewport.remember();
    slideViewport = undefined;
    const restoreSheetFocus = document?.format === 'xlsx' && document.mode === 'edit'
      && window.document.activeElement?.matches('.worksheet-scroll, .worksheet-grid[data-entry-mode="ready"] .worksheet-cell-input')
      && documentRoot.contains(window.document.activeElement);
    if (document?.format !== 'xlsx' || document.mode !== 'edit') sheetPainter = undefined;
    const wordViewport = document?.format === 'docx' ? wordViewportToRestore ?? wordViewportAnchor() : undefined;
    paperInput.cancel();
    previewWordFont();
    wrapPreview.clear();
    clearWordInactiveSelection();
    placeWordRange = undefined;
    focusedWordField = undefined;
    focusedWordControl = undefined;
    wordViewportToRestore = undefined;
    clearWordSearch();
    request?.abort();
    clearWordTableBorderTool = undefined;
    refreshWordRulers = undefined;
    refreshWordFormattingMarks = undefined;
    refreshWordThumbnail = undefined;
    wordSpelling = undefined;
    updateSlideRulers = undefined;
    const controller = new AbortController();
    request = controller;
    closeSlideViewOptions?.();
    slideReadPageView.replaceChildren();
    slideEditPageView.replaceChildren();
    wordCopySelection.clear();
    closeWordFormatBar?.();
    closeWordPictureCrop(false);
    const groupedObjects = grouping.ids(), groupedMembers = grouping.childIds();
    const resumeGroupTab = groupedObjects.length && officeRibbon.snapshot().current==='word-shapes';
    grouping.clear();
    documentRoot.replaceChildren();
    pageTools.replaceChildren();
    wordStatusTools.replaceChildren();
    slideStatusTools.replaceChildren();
    if (document?.format === 'docx' && !navigation.hidden && navContent.childElementCount) {
      navScroll.set(wordNavMode, navigation.scrollTop);
    }
    navContent.replaceChildren();
    pdfAttachments.replaceChildren();
    pdfLayers.replaceChildren();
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
      trackWordCaretOnResize(documentRoot, controller.signal);
    } else {
      documentRoot.removeAttribute('contenteditable');
      documentRoot.removeAttribute('spellcheck');
    }
    lastMatch = undefined;
    lastFoundText = '';
    openPage = undefined;
    openWordBookmark = undefined;
    pdfReader = undefined;
    sheetView = undefined;
    companion = undefined;
    const editable = document?.mode === 'edit';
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
          clearWordTableBorderTool = mountWordTableBorderTool(documentRoot, controller.signal, {
            pen: wordTablePen, mode: () => wordTableBorderMode, exit: () => setWordTableBorderMode(), commit: writeTable,
          });
          tableResize = wordColumnResize(documentRoot, writeTable, local, controller.signal);
          mountWordTableHandles(documentRoot, controller.signal, {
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
        if (wordEditable()) wordPaperSelectionBand(documentRoot, controller.signal, {
          enabled: () => wordEditable() && !wordStoryEdit && !wordBoxTool && !pictureCrop && !wordFormatBrush,
          selectParagraph: paragraphId => {
            const paragraph = wordNodes.get(paragraphId);
            if (!paragraph) return;
            placeWordRange?.(wordParagraphSelection(paragraphId, 0, text(paragraph.text).length), true);
            showWordFormatBar();
          },
          selectionChanged: paragraph => {
            selectWord(paragraph, window.getSelection());
            showWordFormatBar();
          },
        });
        if (wordEditable()) mountWordPaperTouch(documentRoot, controller.signal, {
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
          mountWordFloatingMove(documentRoot, controller.signal, {
            enabled: () => wordEditable() && !wordStoryEdit && !wordBoxTool && !pictureCrop && !wordFormatBrush && !wordTableBorderMode,
            revision: () => document?.revision,
            select: node => selectWord(node),
            commit: command => app.act(() => applyCommand({ command })),
          });
        }

        const bookmarkMarks = wordBookmarkMarks(word);
        if (editable || bookmarkMarks.missing.size) refreshWordFormattingMarks = mountWordFormattingMarks(documentRoot, controller.signal, {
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
        const foldRanges = flowMode ? undefined : wordPaperHeadingRanges(word);
        const foldedBlocks = foldRanges && foldedPaperHeadings.size ? hiddenWordPaperBlocks(foldRanges, foldedPaperHeadings) : undefined;
        const initial=firstWordPass && !editable && !flowMode && wordPage===1 && !foldedBlocks;
        const boundary=initial ? initialDocxExtent(word) : undefined;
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
            show('marks'),fontEpoch,wordFontMetricsId(wordTypography),navigator.language]);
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
        if (foldRanges?.size) mountWordPaperFolds(pages, foldRanges, foldedPaperHeadings, local, (heading, node) => {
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
            if (!placeWordRange?.(range)) placeWordRange?.(wordParagraphSelection(heading, 0, 0));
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
        const noteTarget = wordReadingOrder(pages, id, local, wordEditable());
        for (const region of pages.flatMap(page => [...page.querySelectorAll<HTMLElement>('[data-word-story]')])) {
          const header = region.dataset.wordStory === 'header';
          if (!wordEditable()) region.setAttribute('role', header ? 'doc-pageheader' : 'doc-pagefooter');
          region.setAttribute('aria-label', local(wordEditable() ? (header ? ['编辑页眉', 'Edit header'] : ['编辑页脚', 'Edit footer'])
            : (header ? ['页眉', 'Header'] : ['页脚', 'Footer'])));
        }
        let thumbs: ReturnType<typeof wordReaderThumbnails> | undefined;
        let markHeadingPage: ((page: number) => void) | undefined;
        const pagesView = !flowMode ? mountDocumentPages(app, documentRoot, pageTools, pages, {
          initial: wordPage, signal: controller.signal, modeKey: savedWord + ':mode',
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
            thumbs?.select(index);
            markHeadingPage?.(index);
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
            layoutWordTabs(pages[0]!);
          });
          observer.observe(pages[0]!);
          controller.signal.addEventListener('abort', () => observer.disconnect(), { once: true });
        }
        setWordBodyCount(countWordBody(word));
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
        if (editable) refreshWordRulers = wordRulers(ruler, center, documentRoot, rulerPage, kind => {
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
            const {start:left,end:right,first}=wordParagraphInsets(format,size);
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
        mountWordPageStoryEditor(pages);
        const bodyParagraphs = new Map<string, HTMLElement[]>();
        for (const node of documentRoot.querySelectorAll<HTMLElement>('[data-paragraph]')) {
          const id = node.dataset.paragraph!;
          if (node.closest('.word-page-notes') && !wordNoteParagraphs.has(id)) continue;
          const fragments = bodyParagraphs.get(id) ?? [];
          fragments.push(node);
          bodyParagraphs.set(id, fragments);
        }
        for (const fragments of bodyParagraphs.values()) {
          if (fragments.length > 1) fragments.sort((a, b) => wordFragmentStart(a) - wordFragmentStart(b));
        }
        editableWordFragments = editable && !flowMode ? bodyParagraphs : undefined;
        const stream = !editable && !flowMode ? wordPageWindow(pages, documentRoot, wordTypography,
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
        if (pages.some(page => page.querySelector('[data-word-connector]'))) void placeWordDrawingConnections(documentRoot, controller.signal);
        const fragmentAt = (id: string, offset = 0, end = false, repeatedOnPage?: number) => {
          const fragments = bodyParagraphs.get(id);
          const repeated = repeatedOnPage && fragments?.filter(node => node.closest('[data-word-repeated-header]') && pageOf(node) === repeatedOnPage);
          const candidates = repeated && repeated.length ? repeated : fragments?.filter(node => !node.closest('[data-word-repeated-header]'));
          const result=candidates?.find((node,index) => {
            const boundary = wordFragmentEnd(node);
            const next = candidates[index+1];
            // Soft wraps share an offset. An explicit break consumes a character
            // so a caret immediately before it stays on the preceding fragment.
            return offset < boundary || offset === boundary && (end || !next || wordFragmentStart(next) > offset);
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
              const a=wordTextPoint(first,start.offset,start.inlinePicture),b=wordTextPoint(last,end.offset,end.inlinePicture);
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
          const first = wordTextPoint(firstFragment, range.start.offset, range.start.inlinePicture);
          const last = wordTextPoint(lastFragment, range.end.offset, range.end.inlinePicture);
          const [anchor, focus] = range.backward ? [last, first] : [first, last];
          const owner = range.backward ? firstFragment : lastFragment;
          if (reveal) {
            stream?.holdRange(pageOf(firstFragment), pageOf(lastFragment));
            if (owner.closest<HTMLElement>('.office-page')?.hidden || !owner.isConnected) pagesView?.jump(pageOf(owner));
            else if (!firstFragment.isConnected || !lastFragment.isConnected) stream?.select(pageOf(owner));
            revealWordOutline(firstFragment, documentRoot);
            if (lastFragment !== firstFragment) revealWordOutline(lastFragment, documentRoot);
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
          revealWordOutline(node, documentRoot);
          node.scrollIntoView({ block: 'nearest' });
          selectWord(node);
        };
        if (wordEditable()) markWordEditableRanges(word, bodyParagraphs, controller.signal);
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
        openWordBookmark = name => {
          const bookmark = bookmarks.find(item => item.name === name);
          if (bookmark) jumpToBookmark(bookmark);
        };
        const outline = list(word.outline).flatMap(entry => {
          const node = bodyParagraphs.get(text(entry.paragraphId))?.[0];
          return node ? [{ entry, node }] : [];
        });
        const headings = element('div', 'word-navigation-headings');
        if (outline.length) {
          const headingBlocks = list(word.blocks);
          const positions = new Map(headingBlocks.map((block, index) => [text(block.id), index]));
          const sections = list(word.sections);
          const sectionOf = (index: number) => sections.findIndex(section => index >= number(section.startBlockIndex)
            && index < number(section.endBlockIndex));
          const endOf = (index: number, level: number) => {
            const scope = sections[sectionOf(index)];
            const limit = scope ? number(scope.endBlockIndex) : headingBlocks.length;
            const next = headingBlocks.findIndex((block, i) => i > index && i < limit
              && typeof block.outlineLevel === 'number' && number(block.outlineLevel) <= level);
            return next < 0 ? limit : next;
          };
          const sourceAt = (heading: WordHeading) => {
            const index = positions.get(heading.id);
            if (index === undefined || headingBlocks[index]?.parentContentControlId) return;
            const end = endOf(index, heading.level);
            const blocks = headingBlocks.slice(index, end);
            const membership = new Set<string>();
            function add(block: Fields) {
              if (block.type === 'paragraph') membership.add(text(block.id));
              if (block.type === 'table') for (const row of list(block.rows)) for (const cell of list(row.cells)) {
                for (const child of list(cell.blocks)) add(child);
              }
            }
            for (const block of blocks) add(block);
            if ([...list(word.bookmarks), ...list(word.comments)].some(mark =>
              membership.has(text(mark.startParagraphId)) !== membership.has(text(mark.endParagraphId)))) return;
            return { index, end };
          };
          const plan = (dragged: WordHeading, target: WordHeading, side: 'before' | 'after') => {
            const source = sourceAt(dragged);
            const at = positions.get(target.id);
            if (!source || at === undefined || headingBlocks[at]?.parentContentControlId
              || dragged.level !== target.level || sectionOf(source.index) !== sectionOf(at)) return;
            const insert = side === 'before' ? at : endOf(at, target.level);
            if (insert >= source.index && insert <= source.end) return;
            return { kind: 'word.moveChapter', sourceHeadingId: dragged.id, targetHeadingId: target.id, position: side };
          };
          const rows = outline.map(({ entry, node }) => {
            const id = text(entry.paragraphId), title = text(entry.text);
            const control = navigationItem(title, String(pageOf(node)), () => {
              openPage?.(pageOf(node));
              revealWordOutline(node, documentRoot);
              node.scrollIntoView({ block: 'nearest' });
              tree.select(id);
            });
            return { id, title, level: Math.max(0, number(entry.level)), page: pageOf(node), control };
          });
          const canMove = wordEditable() && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true;
          const tree = wordHeadingTree(rows, collapsedNavigationHeadings, local, controller.signal, canMove ? {
            available: heading => Boolean(sourceAt(heading)),
            accepts: (source, target, side) => Boolean(plan(source, target, side)),
            commit: (source, target, side) => {
              const command = plan(source, target, side);
              if (!command || !document) return;
              const revision = document.revision;
              const modal = element('dialog', 'editor-close-dialog word-heading-move-dialog');
              const caption = local(['重排标题和内容', 'Reorder heading and its contents']);
              const message = side === 'before'
                ? local([`将“${source.title}”及其内容移到“${target.title}”之前。`, `Move “${source.title}” and its contents before “${target.title}”.`])
                : local([`将“${source.title}”及其内容移到“${target.title}”之后。`, `Move “${source.title}” and its contents after “${target.title}”.`]);
              modal.setAttribute('aria-label', caption);
              const actions = element('div', 'actions');
              actions.append(button(app.tr('cancel'), () => modal.close(), undefined, 'flat-button'),
                button(app.tr('confirm'), () => {
                  modal.close();
                  if (document?.revision !== revision || !wordEditable()) return;
                  const range = currentWordRange();
                  app.act(() => applyCommand({ command }, undefined, range && { before: range, after: range }));
                }, undefined, 'primary-button'));
              modal.append(element('header', '', caption), element('p', '', message), actions);
              host.append(modal);
              modal.addEventListener('close', () => modal.remove(), { once: true });
              modal.showModal();
            },
          } : undefined);
          headings.append(tree.tree);
          markHeadingPage = page => tree.select(rows.findLast(heading => heading.page <= page)?.id ?? rows[0]!.id);
          markHeadingPage(wordPage);
        }
        const namedBookmarks = bookmarks.filter(item => !text(item.name).startsWith('_'));
        if (namedBookmarks.length) headings.append(element('div', 'office-word-nav-caption', local(['书签', 'Bookmarks'])));
        for (const bookmark of namedBookmarks) {
          const row = navigationItem(text(bookmark.name), String(pageOf(fragmentAt(text(bookmark.startParagraphId), number(bookmark.startOffset)))), () => jumpToBookmark(bookmark));
          row.dataset.wordBookmark = text(bookmark.name);
          headings.append(row);
        }
        refreshNavFind = undefined;
        if (pagesView) {
          thumbs = wordReaderThumbnails(pages, () => stream?.roots(true) ?? pages, pagesView.jump,
            (page, label) => local(['缩略图  ', 'Thumbnail ']) + label + (label === String(page) ? '' : ' · ' + page),
            controller.signal, pictureUrl);
          refreshWordThumbnail = thumbs.invalidate;
          thumbs.select(wordPage);
          const types = element('div', 'word-navigation-tabs');
          const sectionPane = element('div','word-navigation-sections');
          const sections = list(word.sections);
          const canEditNavigation=wordEditable() && word.trackChanges!==true && obj(obj(word.settings).documentProtection).enforcement!==true;
          const sectionRows:HTMLButtonElement[]=[];
          let activeSection=Math.max(0,sections.findIndex(s=>s.id===wordSection));
          const navTools=element('div','word-nav-actions');
          for(const direction of [-1,1]) {
            const control=button(local(direction<0?['上一节','Previous section']:['下一节','Next section']),
              ()=>sectionRows[activeSection+direction]?.click(),direction<0?'chevron-up':'chevron-down');
            navTools.append(control);
          }
          if (canEditNavigation) {
            navTools.append(button(local(['插入分节符','Insert section break']),()=>{
              const at=currentWordRange()?.start;
              if (at) app.act(()=>applyCommand({command:{kind:'word.insertSectionBreak',paragraphId:at.paragraphId,offset:at.offset,sectionStart:'nextPage'}}));
            },'plus'),button(local(['删除分节符','Delete section break']),event=>{
              const section=sections[activeSection], next=sections[activeSection+1];
              if (!next || !section) {app.alert(local(['末节没有后续分节符。','The last section has no following break.'])); return}
              const layout=obj(next.pageLayout);
              app.popups.menu(event.currentTarget as HTMLElement,[{
                label:local(['合并后使用下一节版式','Merge using following layout'])+' · '+number(layout.width)+' × '+number(layout.height)+' pt',
                run:()=>app.act(()=>applyCommand({command:{kind:'word.deleteSectionBreak',sectionId:section.id}})),
              }]);
            },'trash-2'));
          }
          const deleteSection=button(local(['删除本节','Delete section']),event=>{
            const section=sections[activeSection];
            if (!section || !canEditNavigation || activeSection<1) return;
            app.popups.menu(event.currentTarget as HTMLElement,[{
              label:local(['删除第 '+(activeSection+1)+' 节及其正文','Delete section '+(activeSection+1)+' and its contents']),
              run:()=>app.act(()=>applyCommand({command:{kind:'word.deleteSection',sectionId:section.id}})),
            },{label:local(['取消','Cancel']),run:()=>{}}]);
          },'trash-2');
          if (canEditNavigation) navTools.append(deleteSection);
          const refreshSectionActions=()=>{
            const [previous,next,,merge]=navTools.querySelectorAll('button');
            if (previous) previous.disabled=activeSection<=0;
            if (next) next.disabled=activeSection>=sections.length-1;
            if (merge) merge.disabled=activeSection>=sections.length-1;
            deleteSection.disabled=activeSection<=0;
          };
          refreshSectionActions();
          sectionPane.append(navTools);
          for (const [i,section] of sections.entries()) {
            const first = list(word.blocks).slice(number(section.startBlockIndex),number(section.endBlockIndex))
              .map(block=>bodyParagraphs.get(text(block.id))?.[0]).find(Boolean);
            const row = navigationItem(local(['第 ' + (i+1) + ' 节','Section ' + (i+1)]),first ? String(pageOf(first)) : '',()=>{
              if (!first) return;
              jumpToParagraph(first);
              const point = {paragraphId:first.dataset.paragraph!,offset:0};
              placeWordRange?.({start:point,end:point},true);
              activeSection=i;
              refreshSectionActions();
              for (const other of sectionRows) other.setAttribute('aria-pressed',String(other===row));
            });
            row.disabled=!first;
            row.setAttribute('aria-pressed',String(activeSection===i));
            sectionRows.push(row);
            sectionPane.append(row);
          }
          const bookmarkPane = element('div','word-navigation-bookmarks');
          if (!namedBookmarks.length) bookmarkPane.append(element('p','',local(['没有书签','No bookmarks'])));
          for (const bookmark of namedBookmarks) {
            const row = navigationItem(text(bookmark.name),String(pageOf(fragmentAt(text(bookmark.startParagraphId),number(bookmark.startOffset)))),()=>jumpToBookmark(bookmark));
            const actions=element('div','word-nav-actions');
            actions.append(row);
            if (canEditNavigation) {
              const name=text(bookmark.name);
              actions.append(button(local(['重命名书签','Rename bookmark']),event=>{
                app.form(event.currentTarget as HTMLElement,[{id:'name',label:local(['书签名','Bookmark name']),value:name}],
                  values=>applyCommand({command:{kind:'word.renameBookmark',bookmarkId:bookmark.id,name:values.name}}));
              },'pencil'),button(local(['删除书签','Delete bookmark']),event=>{
                const refs=list(word.fields).filter(f=>text(f.instruction).split(/[\\s"]+/u).includes(name)).length;
                app.popups.menu(event.currentTarget as HTMLElement,[{
                  label:local(['确认删除，受影响的引用域','Confirm deletion, affected fields'])+' · '+refs,
                  run:()=>app.act(()=>applyCommand({command:{kind:'word.deleteBookmark',bookmarkId:bookmark.id}})),
                }],{caption:name});
              },'trash-2'));
            }
            bookmarkPane.append(actions);
          }
          const tabs = new Map<WordNavMode,{button: HTMLButtonElement; pane: HTMLElement}>();
          const showTab = (mode: WordNavMode, initial = false) => {
            if (!initial) navScroll.set(wordNavMode,navigation.scrollTop);
            if (mode !== 'find' && wordNavMode === 'find' && !wordSearchDialog?.open) dismissWordSearch();
            wordNavMode = mode;
            for (const [name,tab] of tabs) {
              tab.pane.hidden = name !== mode;
              tab.button.setAttribute('aria-pressed',String(name === mode));
            }
            if (mode === 'find' && !wordSearchDialog?.open && !navigation.hidden) refreshNavFind?.();
            localStorage.setItem(savedWord + ':nav-pane', mode);
            navigation.scrollTop = navScroll.get(mode) ?? 0;
          };
          const findPane = wordNavigationFind(local,navFindState,wordSearchSource(navFindState,true),advancedWordSearch,()=>showTab('outline'));
          refreshNavFind = findPane.refresh;
          navContent.append(types);
          const add = (id: WordNavMode, title: Caption, pane: HTMLElement) => {
            const tab = button(local(title),()=>showTab(id));
            tab.dataset.wordNavTab = id;
            tabs.set(id,{button:tab,pane});
            types.append(tab);
            navContent.append(pane);
          };
          add('outline',['标题','Headings'],headings);
          add('sections',['章节','Sections'],sectionPane);
          add('bookmarks',['书签','Bookmarks'],bookmarkPane);
          add('find',['查找','Find'],findPane.panel);
          add('pages',['缩略图','Thumbnails'],thumbs.rail);
          showTab(!headings.childElementCount && wordNavMode === 'outline' ? 'pages' : wordNavMode,true);
        } else navContent.append(headings);
        documentRoot.addEventListener('click', event => {
          if (event.target instanceof Element) {
            const missing=event.target.closest<HTMLElement>('[data-word-missing-reference]');
            if (missing && (!wordEditable() || (navigator.platform.startsWith('Mac') ? event.metaKey : event.ctrlKey))) {
              event.preventDefault();
              const panel=element('div','menu word-missing-reference');
              const message=element('span','',missing.title);
              message.setAttribute('role','alert');
              const close=button(local(['返回原域','Return to field']),()=>app.popups.close());
              panel.append(message,close);
              app.popups.open(missing.getBoundingClientRect(),panel,true,false,'bottom',()=>focusMissingReference(missing));
              close.focus({preventScroll:true});
              return;
            }
            const hyperlink = event.target.closest<HTMLAnchorElement>('a.office-word-link[href]');
            if (hyperlink) {
              const editing = document?.mode === 'edit';
              const explicit = navigator.platform.startsWith('Mac') ? event.metaKey : event.ctrlKey;
              if (editing || hyperlink.dataset.wordBookmarkRef) {
                event.preventDefault();
                if (!editing || explicit) followWordLink(hyperlink);
              }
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
              const first = wordTextPoint(start, retained.start);
              const last = wordTextPoint(end, retained.end);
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
          wordSpelling = mountWordSpelling(documentRoot, controller.signal, id => wordNodes.get(id), defaultWordLocale,
            wordSpellingCache, obj(obj(word.settings).flags), ignored);
        }
        wordHistorySelection = undefined;
        restoreWordSelection = false;
        break;
      }
      case 'xlsx': {
        sheetLanguage = app.language;
        const revision = document.revision;
        if (savedSheet !== priorSheetStorage && localStorage.getItem(savedSheet) === null) {
          for (const key of Object.keys(localStorage).filter(key => key === priorSheetStorage || key.startsWith(priorSheetStorage + ':'))) {
            const value = localStorage.getItem(key);
            if (value !== null) localStorage.setItem(savedSheet + key.slice(priorSheetStorage.length), value);
          }
        }
        const sheetModeStorage = savedSheet + (editable ? ':edit' : ':read');
        const savedIndex = localStorage.getItem(savedSheet) ?? localStorage.getItem(sheetModeStorage);
        const source: Parameters<typeof createSheetCompanion>[3] = {
          sheets: sheets() as unknown as Parameters<typeof mountSheetView>[3]['sheets'],
          referenceMode: obj(obj(snapshot.workbook).calculation).referenceMode === 'R1C1' ? 'R1C1' as const : 'A1' as const,
          definedNames: list(obj(snapshot.workbook).definedNames) as unknown as Parameters<typeof mountSheetView>[3]['definedNames'],
          customViews: list(obj(snapshot.workbook).customWorkbookViews) as unknown as Parameters<typeof mountSheetView>[3]['customViews'],
          signal: controller.signal, revision, current: () => sheet, picture: pic, pictureUrl,
          comparisonChanged: () => sheetView?.refreshComparison(), focusPrimary:()=>sheetView?.focus(),
          read: async (fields, signal) => {
            const reply = await get(fields, signal);
            if (controller.signal.aborted || reply.document.revision !== revision) {
              throw new DOMException('The worksheet projection is no longer current.', 'AbortError');
            }
            return reply.content;
          },
        };
        const duplicateName = (name:string) => availableWorksheetName(name,new Set(sheets().map(item=>text(item.name).toLocaleLowerCase('und'))));
        const finalized=list(obj(obj(snapshot.workbook).documentProperties).custom).some(c=>c.name==='_MarkAsFinal'&&c.value===true);
        const tabCommands = editable && !finalized && obj(obj(snapshot.workbook).protection).lockStructure !== true ? {
          move:(sheetId: string,position: number) => tools.dispatch({ kind:'workbook.moveSheet',sheetId,position }),
          rename:(sheetId: string,name: string) => tools.dispatch({ kind:'workbook.renameSheet',sheetId,name }),
          copy:(sheetId:string,position:number) => tools.dispatch({kind:'workbook.copySheet',sheetId,position,
            name:duplicateName(text(sheets().find(item=>item.id===sheetId)?.name) || 'Sheet')}),
        } : undefined;
        if (!editable) groupedSheetIds = [];
        const restoreSelection = sheetHistoryAnchor?.navigation === sheetNavigationVersion ? sheetHistoryAnchor.selection : undefined;
        sheetHistoryAnchor = undefined;
        const pictureMenu = sheetPictureContext(view,()=>sheetTarget,fields=>source.read(fields,controller.signal),
          change=>sheetView?.pickLocalRange(change),pictureUrl);
        app.worksheetBeforeSave.set(id,flushWorkbookZoom);
        sheetView = mountSheetView(app, documentRoot, pageTools, {
          circledValidationSheets,zoomEdits,
          spell:window.mokrew?.checkSpelling?(anchor,selection)=>checkSheetSpelling(anchor,selection):undefined,
          ...source, reservedNames:list(obj(snapshot.workbook).definedNameEntries).map(row=>text(obj(row).name)),
          retainDrawing:sheetDrawingRestore, companion: mode => companion?.open(mode), companionControls:()=>companion, compareTo: own => companion?.compareTo(own),
          calculation: obj(obj(snapshot.workbook).calculation),
          auditFormula,
          initial: savedIndex === null ? number(list(obj(snapshot.workbook).views)[0]?.activeTab) || 0 : Number(savedIndex),
          statusTools: sheetStatusTools, ...(editable && !finalized ? { numberFormat: editSheetCellFormat } : {}),
          editable: editable && !finalized, signal: controller.signal, finalized,
          ...(editable && finalized ? {resumeEditing:()=>tools.dispatch({kind:'workbook.setFinal',final:false})} : {}),
          storage: savedSheet, select: index => {
            if (sheet !== index) sheetNavigationVersion++;
            sheet = index;
            localStorage.setItem(savedSheet, String(index));
            localStorage.setItem(sheetModeStorage, String(index));
            companion?.primaryChanged();
            renderInspector();
          },
          commit: setCell,
          ...(editable ? { group:{sheets:groupedSheetIds,changed:ids=>{groupedSheetIds=ids}} } : {}),
          clipboardSource: sheetClipboard.source,
          clearClipboardSource: sheetClipboard.clear,
          downloadAttachment: downloadSheetAttachment,
          pictureMenu,
          cellMenu:(anchor,cell,selection) => {
            const reference = documentReferenceAt(cell);
            sheetCellMenu(tools,anchor,selection,{...sheetProtection(selection.sheet),readOnly:!editable||finalized},sheetClipboard,
              () => editSheetCellFormat(cell,selection),sheetPalette(selection),reference ? {
                label:app.tr('addToConversation'),icon:'link',run:() => app.act(() => addDocumentReference(reference)),
              } : undefined,pictureMenu(selection.sheet,selection.ranges??[selection.range]));
          },

          ...(editable && !finalized ? {
            copyNative:sheetClipboard.copy, cutNative:sheetClipboard.cut, pasteNative:() => sheetClipboard.paste('all'),
            copyChart:sheetClipboard.copyChart,
            editHyperlink:(anchor,sheetId,range,link)=>editSheetHyperlink(tools,anchor,sheetId,range,link),
            clearCells:selection => clearSheetSelection(tools,selection),
            quickFormat:selection => sheetQuickFormat(tools,selection,sheetProtection(selection.sheet),sheetPalette(selection)),
            toggleFilter:()=>toggleSheetFilter?.(),
            painter:{ active:() => Boolean(sheetPainter), cancel:() => setSheetPainter(), apply:applySheetPainter },
            transfer:transferSheetRange,
            fill:gestureSheetFill,smartFill:gesture=>showSheetSmartFill(sheetTarget,gesture),
          } : {}),
          commitValue: (sheetId, cell, value) => applyCommand({ command: { kind: 'sheet.setCell', sheet: sheetId, cell, value } }),
          selected: value => {
            sheetTarget = value; sheetPresence.notify(); scheduleRibbon();
            if(editable&&!finalized)queryReportSelection(value);
          },
          traces: editable ? sheetTraces : [], ...(editable ? {clearTrace:clearSheetTracing} : {}),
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
              officeRibbon.activate(value.slicer?'slicer':value.editingText?'drawingText':
                sameDrawing&&value.chart&&['chartDesign','drawing','chartText'].includes(last)?last:'drawing');
              if(panel&&value.chart&&value.partKind!=='axis'){
                officeRibbon.activate('drawing');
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
          ...(editable ? {sheetTools:(anchor,item,named)=>openTabMenu({
            view,commands:tabCommands,order:sheets(),finalized,duplicateName,copyTo:copySheetToWorkbook,
            theme:obj(obj(snapshot.workbook).theme),tabSize:()=>sheetView?.tabSize()??12,setTabSize:n=>sheetView?.setTabSize(n),
          },anchor,item,named)} : {}),
        });
        if (restoreSelection) sheetView.restoreSelection(restoreSelection);
        sheetPresence.notify();
        // Restore the object after the cell selection. Restoring cells clears object focus.
        const retained=sheetDrawingRestore;
        sheetDrawingRestore = undefined;
        sheetView.setPainter(sheetPainter);
        if (retained) sheetView.restoreDrawing();
        else if (restoreSheetFocus) sheetView.focus();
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
    if (resumeGroupTab && grouping.ids().length) officeRibbon.activate('word-shapes');
  }
  function setWordBodyCount(count: number, selection = '', whole = false): void {
    wordBodyWords = count;
    const label = selection ? local(['字数 ', 'Words ']) + (whole ? count : countWordText(selection)) + '/' + count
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
      { word, markup: true, printing: false, deferredImages: false, floats: new Map(), textBoxFlows: emptyWordBoxFlows });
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
    clearWordSearch();
    lastMatch = undefined;
    lastFoundText = '';
    wordCopySelection.clear();
    setWordBodyCount(wordBodyWords + countWordParagraph(block) - countWordParagraph(previous));
    refreshWordThumbnail?.(numberOnPaper);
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
      const merge = document?.format === 'docx' ? wordMailMerge?.request() : undefined;
      const markup = !merge && wordReview.mode === 'markup';
      const patch = markup && document?.format === 'docx' && wordMarkupRevision === document.revision && textUpdate?.paragraph
        ? patchWordProjection(snapshot, id, document.revision, textUpdate.revision, textUpdate.paragraph, textUpdate.update.change)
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
        const typography = await readWordTypography(list(obj(value.content.word).fonts), resource =>
          app.api<{ base64: string }>('document.resource', { ...scope, resource },controller.signal),wordTypography);
        if (disposed || controller.signal.aborted || generation !== sequence) return;
        if(typography!==wordTypography){
          for (const face of wordTypography?.faces ?? []) window.document.fonts.delete(face);
          for (const face of typography.faces) window.document.fonts.add(face);
          wordTypography = typography;
        }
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
      if (changed && !textOnly) { pictures.clear(); pictureVariants.clear(); resetSlideMedia() }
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
        if (!wordHistorySelection && !value.document.path && value.document.mode==='edit') {
          const blocks=list(obj(value.content.word).blocks);
          const first=blocks[0];
          if (blocks.length===1 && first?.id && first.type==='paragraph' && !text(first.text))
            wordHistorySelection=wordParagraphSelection(text(first.id),0,0);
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
        const range = wordPaperSelection(documentRoot);
        if (range) {
          const start = mapWordPoint(range.start, movement.changes);
          const end = mapWordPoint(range.end, movement.changes);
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
        rememberWordDocument(app, tab.workspaceId, value.document.path);
      if (wordSuggestionsOpen && (value.document.revision!==document?.revision
          || value.document.mode!=='edit' || value.document.id!==document?.id)) app.popups.close();
      document = value.document;
      snapshot = value.content;
      wordMarkupRevision = document.format === 'docx' && markup ? document.revision : undefined;
      if (patch) documentRoot.dataset.wordParagraphRevision = String(document.revision);
      else delete documentRoot.dataset.wordParagraphRevision;
      if (document.format === 'pptx') {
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
      revealDocumentReference();
      if (document.format==='xlsx' && document.mode==='edit') {
        const parked=pausedSheetFind.get(app);
        const restored=parked?.get(id);
        if (restored) {
          parked?.delete(id);
          openSheetSearch(restored.replace,restored);
        }
      }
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
        if ((watchSlideAfterLoad || sourcePending) && !disposed) {
          watchSlideAfterLoad = false;
          app.act(watch);
        }
      }
    }
  }
  const watch = async () => {
    if (disposed || !document || checking) return;
    if (document.format === 'docx') wordPair.checkTabs();
    const editingInput = () => {
      const active = window.document.activeElement;
      // The paper host retains focus after a committed command. Only an uncommitted
      // composition or an actual form input must defer an incoming DOCX revision.
      if (document?.format === 'docx' && active === documentRoot) return paperInput.composing;
      return Boolean(sheetView?.hasDraft() || pdfReader?.hasTextEdit() || active instanceof HTMLElement && host.contains(active)
        && (active.matches('.document-inline-input, .office-properties :is(input, textarea, select)')
          || documentRoot.contains(active) && !active.matches('.worksheet-grid[data-entry-mode="ready"] .worksheet-cell-input')
            && (active.isContentEditable || active.matches('input,textarea,select'))));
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
      if (keepDraft || editingInput()) return;
      if (busy) {
        if (document.format === 'pptx') watchSlideAfterLoad = true;
        return;
      }
      if (state.revision < document.revision) return;
      observeSlideRevision(state);
      if (state.format==='xlsx') paintSheetPeerStatus(state);
      if (state.revision !== document.revision || state.astRevision !== document.astRevision && state.astRevision !== undefined) {
        if (document.format==='xlsx') sheetTraces=[];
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
    } finally {
      checking = false;
      if (sourcePending && !busy && !disposed) app.act(watch);
    }
  };
  host.addEventListener('focusout', () => {
    if (sourceDeferred) {
      sourcePending = true;
      sourceDeferred = false;
      queueMicrotask(() => app.act(watch));
    }
  });
  const initialLoad = Promise.resolve().then(() => load());
  app.act(() => initialLoad);
  let wordDockLocation: { revision: number; top: number; left: number; range?: WordHistorySelection;
    restoreSettings?: () => void } | undefined;
  function preserveWordDockLayout() {
    if (document?.format !== 'docx') return;
    if (documentRoot.isConnected) {
      const range = wordEditable() ? wordPaperSelection(documentRoot) : visibleWordTextRange();
      wordDockLocation = { revision: document.revision, range, top: documentRoot.scrollTop, left: documentRoot.scrollLeft,
        restoreSettings: preserveWordSettings(host) };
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
        if(equationModes.changed)return 'draft' as const;
        return 'ready' as const;
      };
    },
    get preserveCloseSelection() {
      if (document?.format !== 'docx' || !wordEditable()) return;
      return () => {
        const revision = document?.revision;
        const range = wordPaperSelection(documentRoot) ?? visibleWordTextRange();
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
    refreshFiles: async paths => {
      if (!observedPath || !paths.has(observedPath)) return;
      sourcePending = true;
      await watch();
    },
    get saveWordTab() {
      if (document?.format !== 'docx') return;
      return (asCopy:boolean) => asCopy || !document?.path ? saveCurrentAs() : app.act(save);
    },
    get flushEdits() {
      if (document?.format === 'docx') return async () => {
        await commitInput(true);
        await equationModes.commitAll(commands => applyCommand({ command: { kind:'document.batch', commands } }));
        await pendingMutation;
      };
      return document?.format === 'pdf' ? flushPdfEdits :
      document?.format==='xlsx'?async()=>{
        await commitInput(true);await pendingMutation;
        if(sheetView?.hasDraft())throw new Error(local(['请先完成工作表输入。','Finish the current entry first.']));
      }:undefined },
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
        const pending = Promise.resolve().then(() => pendingMutation);
        const documents = officePendingPanels.get(app) ?? new Map<string,Promise<void>>();
        officePendingPanels.set(app,documents);
        documents.set(id,pending);
        void pending.then(() => { if (documents.get(id) === pending) documents.delete(id) });
      }
      if(app.worksheetBeforeSave.get(id)===flushWorkbookZoom)app.worksheetBeforeSave.delete(id);
      disposed = true;
      window.clearTimeout(paperPositionsTimer);
      app.observeFiles(host, []);
      cancelSlidePreviewRetry();
      loadController?.abort();
      wordPair.stop();
      closeWordFormatBar?.();
      closeWordPasteResult?.();
      closeWordPictureCrop(false);
      wordCopySelection.clear();
      if (wordSuggestionsOpen) app.popups.close();
      viewEvents.abort();
      if (rtdFeed.current()) void get({ view: 'rtd-feed', payload: null, connection: rtdConnection }).catch(() => undefined);
      wordSearchDialog?.close();
      if (sheetSearchDialog?.dialog.open) {
        const parked=pausedSheetFind.get(app) ?? new Map<string,SheetFindSnapshot>();
        if (parked.size>=16) parked.delete(parked.keys().next().value!);
        parked.set(id,sheetSearchDialog.snapshot());
        pausedSheetFind.set(app,parked);
      }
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
      printPreview?.close();
      for (const face of wordTypography?.faces ?? []) window.document.fonts.delete(face);
      for (const face of slideTypography?.faces ?? []) window.document.fonts.delete(face);
      pictures.clear();
      pictureVariants.clear();
      resetSlideMedia();
    },
  };
}
