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
// Entries are loaded by check-desktop only for requested PDF scenarios.
// Keep both width variants beside the same sample list.
import assert from 'node:assert/strict';

export const pdfDesktopScenarios = Object.create(null);
function register(module, rows) {
  for (const [name, fixtures, run] of rows) {
    assert(!Object.hasOwn(pdfDesktopScenarios, name), name);
    pdfDesktopScenarios[name] = ['./check-pdf-' + module + '-desktop.mjs', fixtures, run];
  }
}

function sizes(name, fixtures, wide, compact) {
  return [[name + 'Wide', fixtures, wide], [name + 'Compact', fixtures, compact]];
}

register('text-tools', [
  ...sizes('pdfTextTools', 'fixtures', 'checkWide', 'checkCompact'),
  ...sizes('pdfTextHistory', 'fixtures', 'checkHistoryWide', 'checkHistoryCompact'),
  ...sizes('pdfTextColor', 'fixtures', 'checkColorWide', 'checkColorCompact'),
  ...sizes('pdfTextSwitch', 'fixtures', 'checkSwitchWide', 'checkSwitchCompact'),
]);
register('paper-colors', [
  ...sizes('pdfPaperNote', 'notePaper', 'noteWide', 'noteCompact'),
  ...sizes('pdfPaperField', 'fieldPaper', 'fieldWide', 'fieldCompact'),
  ...sizes('pdfPaperBase', 'basePapers', 'baseWide', 'baseCompact'),
  ...sizes('pdfPaperImage', 'imagePaper', 'imageWide', 'imageCompact'),
  ...sizes('pdfPaperChrome', 'imagePaper', 'chromeWide', 'chromeCompact'),
]);
register('workbench-boundaries', [
  ...sizes('pdfBenchPages', 'pageFixtures', 'pagesWide', 'pagesCompact'),
  ...sizes('pdfBenchFocus', 'quickFixtures', 'focusWide', 'focusCompact'),
  ...sizes('pdfBenchQuick', 'quickFixtures', 'quickWide', 'quickCompact'),
  ...sizes('pdfBenchSwitch', 'quickFixtures', 'switchWide', 'switchCompact'),
  ...sizes('pdfBenchTiles', 'markFixtures', 'tilesWide', 'tilesCompact'),
  ...sizes('pdfBenchSaveWater', 'waterStyleSamples', 'saveWaterWide', 'saveWaterCompact'),
  ...sizes('pdfBenchWater', 'pageFixtures', 'waterWide', 'waterCompact'),
  ...sizes('pdfBenchRemove', 'markFixtures', 'removeWide', 'removeCompact'),
  ...sizes('pdfBenchMarkQueue', 'quickFixtures', 'markQueueWide', 'markQueueCompact'),
  ...sizes('pdfBenchTagged', 'taggedGrid', 'taggedWide', 'taggedCompact'),
  ...sizes('pdfBenchHarbor', 'harborGrid', 'harborWide', 'harborCompact'),
  ...sizes('pdfBenchWidths', 'harborGrid', 'columnWidthsWide', 'columnWidthsCompact'),
  ...sizes('pdfBenchMerged', 'mergedGrid', 'mergedWide', 'mergedCompact'),
  ...sizes('pdfBenchFinalizeDraft', 'draftFinalizeFixtures', 'finalizeDraftWide', 'finalizeDraftCompact'),
  ...sizes('pdfBenchFinalizeSelected', 'signoffFixtures', 'finalizeSelectedWide', 'finalizeSelectedCompact'),
  ...sizes('pdfBenchLocal', 'draftFinalizeFixtures', 'localWide', 'localCompact'),
  ...sizes('pdfBenchReviewQuick', 'sideFixtures', 'reviewQuickWide', 'reviewQuickCompact'),
  ...sizes('pdfBenchWidth', 'sideFixtures', 'widthWide', 'widthCompact'),
  ...sizes('pdfBenchPhysical', 'physicalFixtures', 'physicalWide', 'physicalCompact'),
  ...sizes('pdfBenchLinkFlow', 'canalFixtures', 'linkFlowWide', 'linkFlowCompact'),
  ...sizes('pdfBenchReplaceCurrent', 'draftFinalizeFixtures', 'replaceCurrentWide', 'replaceCurrentCompact'),
  ...sizes('pdfBenchInspectField', 'formSamples', 'inspectFieldWide', 'inspectFieldCompact'),
  ...sizes('pdfBenchLines', 'formSamples', 'linesWide', 'linesCompact'),
  ...sizes('pdfBenchValidateNumber', 'validationSamples', 'validateNumberWide', 'validateNumberCompact'),
  ...sizes('pdfBenchLocalOcr', 'offlineScanFixtures', 'localOcrWide', 'localOcrCompact'),
]);
register('page-output', [
  ...sizes('pdfBenchPageChosen', 'chosenPages', 'chosenWide', 'chosenCompact'),
  ...sizes('pdfBenchPageArchive', 'pageFixtures', 'archiveWide', 'archiveCompact'),
  ...sizes('pdfBenchPageQuality', 'draftFinalizeFixtures', 'qualityWide', 'qualityCompact'),
]);
register('converted-editing', [
  ['pdfBenchConvertedWord', 'pdfDocxConversionFixtures', 'wordPicture'],
  ['pdfBenchConvertedCells', 'pdfXlsxConversionFixtures', 'computeCells'],
  ['pdfBenchWordNarrow', 'pdfDocxConversionFixtures', 'wordNarrow'],
  ['pdfBenchCellsNarrow', 'pdfXlsxConversionFixtures', 'cellsNarrow'],
  ['pdfBenchSlidesWide', 'pdfPptxConversionFixtures', 'slidesWide'],
  ['pdfBenchSlidesNarrow', 'pdfPptxConversionFixtures', 'slidesNarrow'],
]);
register('owner-copy', [
  ...sizes('pdfBenchPassword', 'fixtures', 'wide', 'compact'),
]);
register('redact-style', [
  ...sizes('pdfBenchRedact', 'pageFixtures', 'wide', 'compact'),
]);
register('object-routing', [
  ...sizes('pdfBenchCrop', 'pdfPictureEditFixtures', 'cropWide', 'cropCompact'),
  ...sizes('pdfBenchTextFilter', 'imageFixtures', 'textWide', 'textCompact'),
  ...sizes('pdfBenchAlpha', 'imageFixtures', 'alphaWide', 'alphaCompact'),
]);
register('ocr-boundaries', [
  ...sizes('pdfBenchOcrPending', 'scans', 'pendingWide', 'pendingCompact'),
  ...sizes('pdfBenchOcrOverlap', 'amounts', 'overlapWide', 'overlapCompact'),
]);
register('review-boundaries', [
  ...sizes('pdfBenchQuote', 'fixtures', 'quoteWide', 'quoteCompact'),
  ...sizes('pdfBenchHidden', 'fixtures', 'hiddenWide', 'hiddenCompact'),
]);
register('glyph-boundaries', [
  ...sizes('pdfBenchSkew', 'affineFixtures', 'skewWide', 'skewCompact'),
  ...sizes('pdfBenchCluster', 'clusterFixtures', 'clusterWide', 'clusterCompact'),
  ...sizes('pdfBenchMissing', 'missingFixtures', 'missingWide', 'missingCompact'),
  ...sizes('pdfBenchRed', 'returnedFixtures', 'redWide', 'redCompact'),
  ...sizes('pdfBenchLinked', 'linkedFixtures', 'linkedWide', 'linkedCompact'),
]);
register('imposition', [
  ...sizes('pdfBenchImpose', 'organization', 'bookWide', 'bookCompact'),
  ...sizes('pdfBenchImposeBatch', 'reordered', 'batchWide', 'batchCompact'),
  ...sizes('pdfBenchImposeMix', 'mixed', 'mixWide', 'mixCompact'),
]);
register('ribbon-inspection', [
  ...sizes('pdfBenchInspectRibbon', 'fixtures', 'ribbonWide', 'ribbonCompact'),
  ...sizes('pdfBenchInspectSearch', 'fixtures', 'searchWide', 'searchCompact'),
  ...sizes('pdfBenchPageContext', 'taggedGrid', 'pageWide', 'pageCompact'),
  ...sizes('pdfBenchImageContext', 'imageFixtures', 'imageWide', 'imageCompact'),
  ...sizes('pdfBenchTextContext', 'textFixtures', 'textWide', 'textCompact'),
]);
register('repeat-conversion', [
  ...sizes('pdfBenchConversionQueue', 'files', 'queueWide', 'queueCompact'),
  ...sizes('pdfBenchRepeatConversion', 'single', 'repeatWide', 'repeatCompact'),
  ...sizes('pdfBenchSplitAfterMerge', 'organization', 'splitWide', 'splitCompact'),
]);
register('validation-widths', [
  ...sizes('pdfBenchValidate', 'pdfFormValidationFixtures', 'validateWide', 'validateCompact'),
  ...sizes('pdfBenchCalculate', 'pdfFormCalculationFixtures', 'calculateWide', 'calculateCompact'),
]);
register('certification-restrictions', [
  ...sizes('pdfBenchCertification', 'fixtures', 'wide', 'compact'),
]);
register('resource-feedback', [
  ...sizes('pdfBenchLanguage', 'offlineScanFixtures', 'ocrWide', 'ocrCompact'),
  ...sizes('pdfBenchDependency', 'native', 'resourceWide', 'resourceCompact'),
  ...sizes('pdfBenchOrdinaryWords', 'membershipWords', 'wordsWide', 'wordsCompact'),
]);
register('hit-boundaries', [
  ...sizes('pdfHit', 'fixtures', 'wide', 'compact'),
  ...sizes('pdfOverlapCopy', 'clipboardFixtures', 'copyWide', 'copyCompact'),
  ...sizes('pdfOverlapComments', 'fixtures', 'commentsWide', 'commentsCompact'),
  ...sizes('pdfReplyFocus', 'clipboardFixtures', 'replyWide', 'replyCompact'),
]);
register('local', [
  ['pdfRestrictedRegion', 'pdfRegionTextFixtures', 'checkPdfRestrictedRegionDesktop'],
  ['pdfSurfaceFront', 'layerSamples', 'surfaceFront'],
  ['pdfSurfaceBack', 'layerSamples', 'surfaceBack'],
  ['pdfBackgroundSource', 'backgroundSamples', 'backgroundSource'],
  ['pdfRevisionCopy', 'pdfRevisionFiles', 'checkRevisionCopy'],
  ['pdfPublicSamples', 'publicSamples', 'checkPublicSamples'],
  ['pdfConfidence', 'confidenceSamples', 'checkConfidence'],
  ['pdfLocalAxis', 'pdfLocalTextFixtures', 'checkPictureAxis'],
  ['pdfLocalOpacity', 'singleSharedImage', 'checkPictureOpacity'],
  ['pdfLocalCenter', 'singleSharedImage', 'checkImageCenter'],
  ['pdfBrushItalic', 'pdfLocalTextFixtures', 'checkBrushItalic'],
  ['pdfRibbonCaptions', 'pdfLocalTextFixtures', 'checkPdfRibbonCaptionsDesktop'],
  ['pdfAuthorExchange', 'authorExchangeFiles', 'checkAuthorExchange'],
  ['pdfInsertComment', 'pdfLocalTextFixtures', 'checkInsertReview'],
  ['pdfInlineRanges', 'pdfLocalTextFixtures', 'checkInlineRanges'],
  ['pdfIncreaseLimit', 'pdfLocalTextFixtures', 'checkIncreaseLimit'],
  ['pdfSecondIndent', 'pdfLocalLayoutFixtures', 'checkSecondIndent'],
  ['pdfDraftOverflow', 'pdfLocalTextFixtures', 'checkDraftOverflow'],
  ['pdfSlantedSpacing', 'pdfLocalTextFixtures', 'checkSlantedSpacing'],
  ['pdfInspectorSwitch', 'pdfLocalPhotosFixtures', 'checkInspectorSwitch'],
  ['pdfMergeSources', 'pdfMergeSources', 'checkMergeSources'],
]);
register('archival-text', [
  ['pdfArchiveCopy', 'archivalTextFixtures', 'checkArchivalText'],
]);
register('choice-index', [
  ['pdfChoiceIndex', 'choiceIndexFixtures', 'checkChoiceIndex'],
]);
register('review-exchange', [
  ['pdfReviewExchange', 'reviewExchangeFixtures', 'checkReviewExchange'],
]);
register('page-plans', [
  ['pdfPlanOrder', 'pageFixtures', 'order'],
  ['pdfPlanBlank', 'pageFixtures', 'blank'],
  ['pdfPlanSize', 'pageFixtures', 'size'],
  ['pdfPlanStitch', 'pageFixtures', 'stitch'],
  ['pdfPlanSplit', 'pageFixtures', 'split'],
]);
register('word-output', [
  ['pdfWordOutput', 'wordFixtures', 'checkWordOutput'],
]);
register('custom-stamp', [
  ['pdfCustomStamp', 'customStampFixtures', 'checkCustomStamps'],
  ['pdfApprovalStamp', 'customStampFixtures', 'checkApprovalStamps'],
  ['pdfMovingStamp', 'customStampFixtures', 'checkMovingStamps'],
  ['pdfSignedStamp', 'signedStampFixtures', 'checkSignedStamps'],
]);
register('reader-state', [
  ['pdfReaderState', 'readerStateFixtures', 'checkReaderState'],
]);
register('scope', [
  ['pdfScope', 'pdfScopeFixtures', 'checkPdfScopeDesktop'],
]);
register('office-source', [
  ['pdfOfficeInsert', 'officeSourceFixtures', 'checkOfficeInsert'],
  ['pdfOfficeSourceBatch', 'officeSourceFixtures', 'checkOfficeBatch'],
]);
register('file-scope', [
  ['pdfFileScope', 'fileScopeFixtures', 'checkFileScope'],
]);
register('source-pages', [
  ['pdfSourcePages', 'sourcePageFixtures', 'checkSourcePages'],
]);
register('compression', [
  ['pdfCompression', 'pdfCompressionFixtures', 'checkPdfCompression'],
]);
register('local-help', [
  ['pdfLocalHelp', 'pdfLocalHelpFixtures', 'checkPdfLocalHelp'],
]);
register('visual-erase', [
  ['pdfVisualErase', 'pdfVisualEraseFixtures', 'checkVisualErase'],
]);
register('page-capture', [
  ['pdfPageCapture', 'pdfPageCaptureFixtures', 'checkPdfPageCaptureDesktop'],
  ['pdfRoundedArt', 'roundedArtFixtures', 'checkRoundedArt'],
]);
register('view-contracts', [
  ['pdfViewContracts', 'viewFixtures', 'checkViewContracts'],
]);
register('decorations', [
  ['pdfDecorations', 'decorationFixtures', 'checkDecorations'],
]);
register('image-extract', [
  ['pdfImageExtract', 'imageExtractFixtures', 'checkImageExtract'],
]);
register('scan-copy', [
  ['pdfScanCopy', 'scanCopyFixtures', 'checkScanCopy'],
]);
register('scan-correction', [
  ['pdfScanCorrection', 'correctionFixtures', 'checkScanCorrection'],
]);
register('scan-input', [
  ['pdfScanInput', 'scanInputFixtures', 'checkScanInput'],
]);
register('edit-cycle', [
  ['pdfEditCycle', 'editFixtures', 'checkEditCycle'],
]);
register('form-interaction', [
  ['pdfFormRule', 'pdfFormRuleFixtures', 'checkPdfFormRuleDesktop'],
]);
register('page-import', [
  ['pdfDividerReplacement', 'dividerSamples', 'replaceDivider'],
]);
register('core-alignment', [
  ['pdfRevisionChanges', 'pdfCoreAlignmentFixtures', 'checkPdfRevisionChanges'],
]);
register('xlsx-conversion', [
  ['pdfLedger', 'ledgerFixtures', 'checkLedger'],
  ['pdfPerPage', 'pdfXlsxConversionFixtures', 'checkPerPage'],
  ['pdfSelected', 'pdfXlsxConversionFixtures', 'checkSelected'],
]);
register('reader-edges', [
  ['pdfReaderEdges', 'pdfEdgeFixtures', 'checkPdfReaderEdges'],
]);
register('docx-conversion', [
  ['pdfFlowColumns', 'pdfTwoColumnFixtures', 'checkReflowColumns'],
]);
register('fast-web-copy', [
  ['pdfWebOutput', 'pdfWebOutputFixtures', 'checkWebOutput'],
]);
register('alternate', [
  ['pdfAlternate', 'alternateFixtures', 'alternatePresentation'],
]);
register('fixed-word', [
  ['pdfFixedWord', 'fixedWordFixtures', 'fixedWord'],
]);
register('linked-contents', [
  ['pdfContentsRevision', 'pdfLinkedContentsFixtures', 'checkPdfContentsRevision'],
]);
register('icc-intents', [
  ['pdfSourceProfiles', 'pdfIccIntentFixtures', 'checkSourceProfiles'],
]);
register('standard-form-reading', [
  ['pdfTaggedForm', 'pdfTaggedFormFiles', 'checkPdfTaggedFormDesktop'],
]);
register('standard-viewport', [
  ['pdfStandardViewport', 'standardViewportFixtures', 'checkPdfStandardViewportDesktop'],
]);
register('standard-press', [
  ['pdfStandardPress', 'standardPressFixtures', 'checkPdfStandardPressDesktop'],
]);
register('standard-print-layers', [
  ['pdfStandardPrint', 'standardPrintFixtures', 'checkPdfStandardPrintDesktop'],
]);
register('standard-reading', [
  ['pdfStandardReading', 'pdfReadingStandardFiles', 'checkPdfReadingStandardDesktop'],
]);
register('signed-revision', [
  ['pdfHistoryScope', 'pdfHistoryScopeFixtures', 'checkPdfHistoryScope'],
]);
register('vector-objects', [
  ['pdfTopBounds', 'pdfVectorFixtures', 'checkTopBounds'],
]);
register('ime', [
  ...sizes('pdfIme', 'pdfImeFixtures', 'checkPdfInlineImeDesktop', 'checkPdfInlineImeDesktop'),
]);
Object.freeze(pdfDesktopScenarios);
