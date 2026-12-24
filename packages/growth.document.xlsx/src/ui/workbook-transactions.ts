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
import { object as obj, records as list, stringValue as text, numeric as number, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { SelectionHistory } from '@mokrew/document/ui/selection-history';
import { newWorksheetSelection } from './worksheet-selection.js';
import { requiresDataValidation, promptSheetValidation } from './sheet-validation.js';
import { notifySheetRevision } from './sheet-window-state.js';
import { worksheetZoomEdits } from './sheet-zoom-state.js';
import { workbookFinalized } from './workbook-view.js';
import type { SheetWrite, WorkbookContext } from './sheet-workbench.js';
import type { mountSheetView, SheetViewAnchor } from './sheet-view.js';

export type WorkbookEdit = {
  selection?: SheetViewAnchor;
  input?: SheetWrite;
  sortOrigin?: SheetViewAnchor;
};

type Update = { cursor: number; revision: number };

export function createWorkbookTransactions(shared: WorkbookContext, clearAudit: () => void, clearDrawing: () => void) {
  const { app, host, sheets, documentRoot } = shared;
  const local = (caption: Caption) => officeLabel(app, caption);
  const history = new SelectionHistory<SheetViewAnchor>();
  const zoomEdits = worksheetZoomEdits();
  let navigation = 0;
  let restoring: { selection: SheetViewAnchor; navigation: number } | undefined;
  let drawing: Parameters<typeof mountSheetView>[3]['retainDrawing'];
  let savingZoom: Promise<void> | undefined;

  function flushZoom(): Promise<void> {
    if (savingZoom) return savingZoom;
    async function flush() {
      await shared.pending;
      if (shared.lifetime.aborted || shared.document?.mode !== 'edit' || workbookFinalized(shared.workbook)) return;
      await zoomEdits.flush(sheets().map(sheet => ({ id: text(sheet.id), view: obj(sheet.view) })), shared.write);
    }
    savingZoom = flush().finally(() => { savingZoom = undefined });
    return savingZoom;
  }

  // Capture the selection when enqueuing. Validate against the AST only when
  // the preceding change has committed. A cancelled prompt produces no edit.
  function begin(data: Fields, { selection: sheetSelection, input: sheetInput, sortOrigin }: WorkbookEdit = {}) {
    const origin = navigation;
    const beforeSheet = !data.direction ? sortOrigin ?? sheetInput?.before ?? shared.grid?.selectionAnchor() : undefined;
    return async function prepare(document: Update) {
      const originalMutation = obj(data.command);
      let mutation = originalMutation;
      if (sheetInput && (document.revision !== sheetInput.revision || shared.remoteRevision > sheetInput.revision)) {
        throw new Error(local(['工作簿已更新，请核对当前单元格后重试。', 'The workbook has changed. Check the cell and try again.']));
      }
      if (!data.direction) {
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
      const viewport = !data.direction ? shared.grid?.formulaViewport() : undefined;
      const proposedMutation = viewport ? { ...mutation, formulaViewport: viewport } : mutation;
      let commandData = proposedMutation === originalMutation ? data : { ...data, command: proposedMutation };
      let information:{sheet:string;cell:string;title:string;message:string}|undefined;
      if (!data.direction && requiresDataValidation(mutation, sheets())) {
        const { content } = await shared.read({ view: 'validateInput', command: proposedMutation }, shared.signal);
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
            shared.grid?.retry(text(mutation.sheet), text(mutation.cell), formula ? '=' + formula : String(mutation.value ?? ''));
          }
          if (decision !== 'accepted' || rejected) {
            if (sheetInput) sheetInput.result = decision === 'retry' ? 'retry' : 'cancelled';
            // A special-paste menu can be gone when its rejection closes. Keep
            // keyboard actions, including Esc on the copy outline, on the sheet.
            else if (sheetSelection && !inTool && origin === navigation) shared.grid?.focus();
            if (inTool) throw new Error(mutation.kind === 'sheet.appendRecord'
              ? local(['录入记录待修改', 'Revise the record before adding it'])
              : local(['请调整输出后重试', 'Revise the report output before retrying']));
            return;
          }
          commandData = { ...data, command: { ...proposedMutation, validationApproval: content.approval } };
        }
      }

      function accepted(previousCursor: number, update: Update) {
        if (!shared.lifetime.aborted&&update.revision!==document.revision) notifySheetRevision(update.revision);
        if (sheetInput) sheetInput.result = 'applied';
        const movedSheetCursor = update.cursor !== previousCursor;
        const outlineChange = movedSheetCursor && !data.direction &&
          (mutation.kind==='sheet.setOutline'||mutation.kind==='document.batch') ? shared.grid?.outlineChange(mutation) : undefined;
        if (movedSheetCursor || update.revision !== document.revision) {
          clearAudit();
        }
        const changedSheetInteraction = obj(mutation.xlsxInteraction).replace===true
          && update.revision!==document.revision;
        const relocatedChart = movedSheetCursor && mutation.kind==='sheet.moveChartToSheet';
        if (relocatedChart) clearDrawing();
        let restoredSheet = movedSheetCursor ? history.restore(data.direction, previousCursor, update.cursor) : undefined;
        if(movedSheetCursor&&['sheet.addShape','sheet.addTextBox','sheet.addWordArt','sheet.addCamera','sheet.addFormControl'].includes(text(mutation.kind))){
          const previous=list(sheets().find(item=>item.id===mutation.sheetId)?.drawings).map(item=>text(item.id));
          drawing={sheet:text(mutation.sheetId),id:'',previous};
        }
        if (movedSheetCursor && ['sheet.setDrawingAnchor','sheet.setDrawingCrop','sheet.setDrawingAppearance','sheet.setDrawingRotation','sheet.updateChartSeries','sheet.setShapeText',
          'sheet.setChartSource','sheet.setChartAppearance','sheet.setChartTitle','sheet.setChartSelection'].includes(text(mutation.kind))) {
          drawing = {sheet:text(mutation.sheetId),id:text(mutation.drawingId),
            ...(mutation.kind==='sheet.updateChartSeries' ? {seriesIndex:number(mutation.seriesIndex)} : {})};
        }
        if ((movedSheetCursor || changedSheetInteraction) && (sheetInput || sheetSelection)) restoredSheet = information ? sheetInput?.before : sheetInput?.after ?? sheetSelection;
        else if (movedSheetCursor && mutation.kind === 'workbook.moveSheet') restoredSheet = beforeSheet;
        if (restoredSheet) restoring = { selection: restoredSheet, navigation: origin };

        return function afterRender() {
          if(information&&movedSheetCursor)shared.grid?.showValidationInfo(information);
          if(outlineChange&&shared.document?.revision===update.revision)shared.grid?.showOutlineResult(outlineChange);
          if (relocatedChart) {
            const destination=sheets().find(item=>mutation.targetSheetId?item.id===mutation.targetSheetId:item.kind==='chartSheet' && item.name===mutation.name);
            if (destination) shared.grid?.activate(text(destination.id));
          }
          if (movedSheetCursor && !restoredSheet) {
            const created = newWorksheetSelection(mutation, sheets());
            if (created) {
              shared.grid?.restoreSelection(created);
              if (mutation.kind==='workbook.addSheet'&&window.document.activeElement===window.document.body&&host.isConnected)
                shared.grid?.focus();
            }
          }
          if (changedSheetInteraction && movedSheetCursor) {
            // The provisional step disappeared when the interaction was replaced.
            history.discardFrom(previousCursor);
          } else if (changedSheetInteraction || movedSheetCursor && !data.direction) {
            history.record(update.cursor, beforeSheet, restoredSheet ?? shared.grid?.selectionAnchor(), changedSheetInteraction);
          }
        };
      }
      return { commandData, accepted };
    };
  }

  return {
    begin, flushZoom, zoomEdits,
    clear: () => history.clear(),
    navigate() { navigation++ },
    planRemap() {
      const origin = navigation;
      return (selection: SheetViewAnchor) => { restoring = { selection, navigation: origin } };
    },
    consumeRestore() {
      const selection = restoring?.navigation === navigation ? restoring.selection : undefined;
      const restore = { selection, drawing };
      restoring = undefined;
      drawing = undefined;
      return restore;
    },
  };
}
