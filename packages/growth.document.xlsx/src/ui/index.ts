export const uiVersion = 1;
export { default as stylesheet } from './controls.css.js';
export { chooseWorkbook, newWorkbook, showSheetFiles, showSheetTabMenu, rememberWorkbook, type SheetTabAction } from './sheet-file-menu.js';
type ChartPreview = { node: HTMLElement; render: () => HTMLElement };

export function mountSheetChartViewport(viewport: HTMLElement, charts: ChartPreview[]): () => void {
  const preview = new Map(charts.map(chart => [chart.node, chart]));
  const pending = new Map<HTMLElement, number>();
  const visible = (node: HTMLElement) => {
    const view = viewport.getBoundingClientRect();
    const chart = node.getBoundingClientRect();
    return viewport.isConnected && node.isConnected && chart.width > 0 && chart.height > 0
      && chart.left < view.right && view.left < chart.right && chart.top < view.bottom && view.top < chart.bottom;
  };
  const cancel = (node: HTMLElement) => {
    const id = pending.get(node);
    if (id !== undefined) cancelIdleCallback(id);
    pending.delete(node);
    if (preview.has(node)) node.dataset.chartPreview = 'waiting';
  };
  const observer = new IntersectionObserver(entries => {
    for (const entry of entries) {
      const node = entry.target as HTMLElement;
      const chart = preview.get(node);
      if (!chart) continue;
      if (!entry.isIntersecting || !visible(node)) {
        cancel(node);
        continue;
      }
      if (pending.has(node)) continue;
      const id = requestIdleCallback(function paintChart() {
        if (pending.get(node) !== id) return;
        pending.delete(node);
        if (!visible(node)) {
          node.dataset.chartPreview = 'waiting';
          return;
        }
        node.prepend(chart.render());
        node.dataset.chartPreview = 'painted';
        observer.unobserve(node);
        preview.delete(node);
      }, { timeout: 250 });
      pending.set(node, id);
      node.dataset.chartPreview = 'queued';
    }
  }, { root: viewport });
  for (const { node } of charts) {
    node.dataset.chartPreview = 'waiting';
    observer.observe(node);
  }
  return () => {
    for (const node of pending.keys()) cancel(node);
    observer.disconnect();
    preview.clear();
  };
}

export { openSheetFindReplace, type SheetFindSnapshot, type SheetFindHit } from './sheet-find-replace.js';
export { openSheetFormulaFreeze } from './sheet-formula-freeze.js';
export { openSheetFormulaGroup } from './sheet-formula-group.js';
export { openSheetFormulaSteps } from './sheet-formula-steps.js';
export { openSheetNumberFormat } from './sheet-number-format.js';
export { openSheetPivotDetails } from './sheet-pivot-details.js';
export { openSheetPivot } from './sheet-pivot-tool.js';
export { openSheetPreferences } from './sheet-preferences.js';
export { openSheetRecordForm } from './sheet-record-form.js';
export { openRecordTools } from './sheet-record-tools.js';
export { openSheetReview, type SheetReviewRequest } from './sheet-review.js';
export { openSheetRevisionHistory } from './sheet-revision-history.js';
export { openSheetSmartFill } from './sheet-smart-fill.js';
export { openSheetSolver, type SheetSolverPlan } from './sheet-solver.js';
export { openTableRecommendations } from './sheet-table-recommendations.js';
export { openSheetWhatIf, type SheetWhatIfTool } from './sheet-what-if.js';
export { openSheetWorkbookSplit } from './sheet-workbook-split.js';
export { openWorkbookPackageInspection } from './workbook-package-inspection.js';
export { newWorksheetSelection } from './worksheet-selection.js';

export { sheetPictureTools } from './sheet-picture-tools.js';
export { compress, pictureBytes, type Encoded } from './sheet-picture-processing.js';

export { sheetAdvancedSplit } from './sheet-advanced-split.js';
export { sheetBlankRows } from './sheet-blank-rows.js';
export { chartControls } from './sheet-chart-controls.js';
export { openSheetRangeSharing, openSheetSurveyIntake } from './sheet-distribution.js';
export { cancelHeaderFreeze, queueHeaderFreeze } from './sheet-freeze.js';
export { sheetMatchTools } from './sheet-match-tools.js';
export { askMerge, mergePreference, mergeSettings } from './sheet-merge-actions.js';
export { openSheetNames, createNamesFromLabels } from './sheet-names.js';
export { sheetObjectRemoval } from './sheet-object-removal.js';
export { sheetOrganizeTools } from './sheet-organize-tools.js';
export { sheetPictureEffects } from './sheet-picture-effects.js';
export { sheetPictureOcr } from './sheet-picture-ocr.js';
export { openSpellingLanguage, openProofTools } from './sheet-proof-tools.js';
export { seriesTools } from './sheet-series.js';
export { openSheetSort, warnSortScope } from './sheet-sorting.js';
export { openSheetSpelling, type SpellingPage } from './sheet-spelling.js';
export { tableStyleTools, tableStyleGallery } from './sheet-table-styles.js';
export { openSheetXmlMaps } from './sheet-xml-maps.js';

export { sheetRibbon, type SheetAuditAction } from './office-sheet.js';
export { openSheetAnalysisTool } from './sheet-analysis-tools.js';
export { captureSheetCamera, type SheetCameraPage } from './sheet-camera.js';
export { openSheetCellFormat } from './sheet-cell-format.js';
export { type Cell } from './sheet-cell.js';
export { createSheetClipboard } from './sheet-clipboard.js';
export { createSheetCompanion } from './sheet-companion.js';
export { sheetCompatibleCopy } from './sheet-compatible-copy.js';
export { sheetCompressCopy } from './sheet-compress-copy.js';
export { openSheetConditionalFormatting, type SheetConditionalRule } from './sheet-conditional-format.js';
export { worksheetPicture } from './sheet-copy-picture.js';
export { openSheetDataTool } from './sheet-data-tools.js';
export { parseSheetDateEntry, type SheetDateOrder } from './sheet-date-entry.js';
export { type SheetMenuExtras, clearSheetSelection, editSheetHyperlink, sheetCellMenu, sheetFontToggle, sheetQuickFormat, sheetSelectionStyle } from './sheet-edit-controls.js';
export { type SheetPalette } from './sheet-format-pickers.js';
export { calculationDescription } from './sheet-function-catalog.js';
export { workbookTools, type DataContext } from './sheet-local-data.js';
export { type RangePicker } from './sheet-page-setup.js';
export { sheetPictureContext } from './sheet-picture-import.js';
export { openSheetPivotFieldFilter } from './sheet-pivot-field-filter.js';
export { openSheetPivotFields } from './sheet-pivot-fields.js';
export { openPivotSlicerInsertion } from './sheet-pivot-slicer-editor.js';
export { connectSheetPresence } from './sheet-presence.js';
export { openSheetPrintOutput } from './sheet-print-output.js';
export { type renderSheetPaper, resolveSheetPaper } from './sheet-print-view.js';
export { createSheetRtdFeed } from './sheet-rtd-feed.js';
export { styleRanges } from './sheet-style-actions.js';
export { openTabMenu } from './sheet-tab-menu.js';
export { openSheetDataValidation, promptSheetValidation, type SheetValidationRule } from './sheet-validation.js';
export { mountSheetView, type SheetFormatPainter, type SheetGestureFill, type SheetInputChange, type SheetInputResult, type SheetRangeTransfer, type SheetViewAnchor, type SheetTrace } from './sheet-view.js';
export { bindSheetWindow, nativeSheetGroup, notifySheetRevision, type SheetWindowInfo, type SheetWindowMessage } from './sheet-window-state.js';
export { worksheetZoomEdits } from './sheet-zoom-state.js';
export { openWorkbookSourceCompatibility } from './workbook-source-compatibility.js';
