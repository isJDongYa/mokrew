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
import { readCellEdits, readRecordEdits } from './sheet-planned-edits.js';
import type { SpreadsheetEdit, SelectedDrawing, WorkbookContext, SheetSelection, SheetWorkbench } from './sheet-workbench.js';
import { readSolverPlan } from './sheet-action-results.js';
import { isStringList, booleanFields, textFields, optionalText } from './sheet-inputs.js';
import { workbookFinalized } from './workbook-view.js';
import { omitUndefined, optionalField, itemAt, numeric as number, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { sheetRange } from '@mokrew/document/sheet-layout';
import type { SheetMenuExtras } from './sheet-edit-controls.js';
import type { createSheetSelectionActions } from './sheet-selection-actions.js';
import type { createSheetSearch } from './sheet-search.js';
import type { createSheetClipboard } from './sheet-clipboard.js';
import { createCellFormatting } from './workbook-formatting.js';
import { createWorkbookReview } from './workbook-review.js';
import { openSheetFormulaFreeze } from './sheet-formula-freeze.js';
import { openSheetFormulaGroup } from './sheet-formula-group.js';
import { openSheetFormulaSteps } from './sheet-formula-steps.js';
import { openSheetPivotDetails } from './sheet-pivot-details.js';
import { openSheetPivot } from './sheet-pivot-tool.js';
import { openSheetRecordForm } from './sheet-record-form.js';
import { openRecordTools } from './sheet-record-tools.js';
import { openSheetSolver } from './sheet-solver.js';
import { openTableRecommendations } from './sheet-table-recommendations.js';
import { openSheetWhatIf } from './sheet-what-if.js';
import { openSheetWorkbookSplit } from './sheet-workbook-split.js';
import { sheetRibbon } from './office-sheet.js';
import { openSheetAnalysisTool } from './sheet-analysis-tools.js';
import { openSheetConditionalFormatting, type SheetConditionalRule } from './sheet-conditional-format.js';
import { openSheetDataTool } from './sheet-data-tools.js';
import { openSheetPivotFieldFilter } from './sheet-pivot-field-filter.js';
import { openSheetPivotFields } from './sheet-pivot-fields.js';
import { openPivotSlicerInsertion } from './sheet-pivot-slicer-editor.js';
import { openSheetDataValidation, type SheetValidationRule } from './sheet-validation.js';

function isValidationRule(rule: Fields): rule is SheetValidationRule {
  return (rule.source === 'base' || rule.source === 'x14') && isStringList(rule.ranges)
    && textFields(rule,'id','type','errorStyle','operator')
    && booleanFields(rule,'allowBlank','showDropDown','showInputMessage','showErrorMessage')
    && [rule.promptTitle,rule.prompt,rule.errorTitle,rule.error,rule.formula1,rule.formula2,rule.listText,rule.imeMode].every(optionalText);
}

function isConditionalRule(rule: Fields): rule is SheetConditionalRule {
  return typeof rule.id === 'string' && typeof rule.priority === 'number' && typeof rule.stopIfTrue === 'boolean'
    && isStringList(rule.ranges) && isStringList(rule.formulas)
    && optionalText(rule.type) && optionalText(rule.operator);
}

export function createWorkbookRibbon(shared: WorkbookContext, sheetHost: SheetWorkbench,
    sheetActions: ReturnType<typeof createSheetSelectionActions>, sheetSearch: ReturnType<typeof createSheetSearch>,
    sheetClipboard: ReturnType<typeof createSheetClipboard>) {
  const { app, scope, documentRoot, sheets, pictureUrl } = shared;
  const local = (caption: Caption) => officeLabel(app, caption);

  const review = createWorkbookReview(shared);
  const { spell: checkSheetSpelling, annotations: showSheetAnnotations,
    revisionHistory: showSheetRevisionHistory, hasAnnotations: hasSheetAnnotations } = review;
  const { palette: sheetPalette, cellFormat: editSheetCellFormat, numberFormat: editSheetNumberFormat } = createCellFormatting(shared);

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
    const revision=shared.document?.revision;
    requestAnimationFrame(()=>{
      if(shared.lifetime.aborted||shared.document?.mode!=='edit'||shared.document.revision!==revision||shared.selection!==point)return;
      const wrapper=documentRoot.querySelector<HTMLElement>('.worksheet');
      if(!wrapper)return;
      const key=text(report.id)+'/'+revision;
      if(activePivotReport?.wrapper===wrapper&&activePivotReport.key===key)return;
      activePivotReport={key,wrapper};
      const mount=()=>{
        if(!wrapper.isConnected||shared.document?.revision!==revision||activePivotReport?.key!==key)return;
        openSheetPivotFields(app,wrapper,point,async(fields,signal)=>{
          await shared.pending;return (await shared.read(fields,signal)).content;
        },command=>{
          if(shared.document?.revision!==revision||shared.selection?.sheet!==point.sheet)
            throw Error(local(['工作簿已更改，请重新选择透视表。','Workbook changed. Select the PivotTable again.']));
          return shared.dispatch(command);
        },{wrapper,design:false,current:()=>shared.selection,again:mount,automatic:true});
      };
      mount();
    });
  }

  function tabs(drawing: SelectedDrawing | undefined, bindMenus: (toggle: () => void, menu: SheetMenuExtras) => void) {
    return sheetRibbon(sheetHost, sheets(), () => shared.selection, drawing, obj(shared.workbook.calculation),
        list(shared.workbook.namedStyles), obj(shared.workbook.theme), {...obj(shared.workbook.protection),
          final:workbookFinalized(shared.workbook)},
        () => list(shared.workbook.definedNameEntries), () => shared.workbook.dateSystem === '1904' ? '1904' : '1900',
        sheetActions.audit.run, sheetActions.audit.traces.length > 0, editSheetNumberFormat, editSheetCellFormat, (anchor, selection,quick) => {
          if(quick==='circle'||quick==='clearCircles'){
            shared.grid?.circleInvalid(selection.sheet,quick==='circle');
            return;
          }
          const sheet = sheets().find(entry => entry.id === selection.sheet);
          const rules = list(sheet?.dataValidations).filter(isValidationRule);
          const rule = rules.find(item => item.ranges.some(range => {
            const area = sheetRange(String(range));
            return area && selection.row >= area.start.row && selection.row <= area.end.row
              && selection.column >= area.start.column && selection.column <= area.end.column;
          }));
          openSheetDataValidation(app, anchor, selection.sheet, selection.range, rule, command => shared.dispatch(command),
            change=>shared.grid?.pickLocalRange(change),quick,rules,
            selection.cell,async fields=>(await shared.read({view:'validationOptions',sheet:selection.sheet,cell:selection.cell,...fields},shared.signal)).content,
            shared.workbook.dateSystem==='1904'?'1904':'1900');
        }, (anchor, selection) => {
          const sheet = sheets().find(entry => entry.id === selection.sheet);
          const rules = list(sheet?.conditionalFormattingRules).filter(isConditionalRule);
          openSheetConditionalFormatting(app, anchor, selection.sheet, selection.range, rules, command => shared.dispatch(command),
            rule => shared.grid?.previewConditional(selection.sheet, rule),
            async()=> (await shared.read({view:'conditional-scale',sheet:selection.sheet,range:selection.range},shared.signal)).content);
        }, (tool, anchor, selection) => {
          const read = async (fields: Fields, signal: AbortSignal) => {
            await shared.pending;
            return (await shared.read(fields, signal)).content;
          };
          const apply = (command: SpreadsheetEdit) => shared.dispatch(command);
          const locate = (cell: string, end?:string) => { shared.grid?.locate(selection.sheet, cell, end, end!==undefined); };
          if (tool==='appendSheets'||tool==='compareRanges') {
            const book=shared.document?.id;
            const stale=()=>new Error(local(['工作簿已更改，请重新预览。','The workbook changed. Preview it again.']));
            openRecordTools(app,tool==='compareRanges',sheets(),selection,change=>shared.grid?.pickLocalRange(change),async(criteria,signal)=>{
              await shared.pending;
              const revision=shared.document?.revision;
              const snapshot=await read(criteria,signal);
              if(book!==shared.document?.id||revision!==shared.document?.revision)throw stale();
              return {...snapshot,revision};
            },async plan=>{
              if(shared.document?.id!==book||shared.document?.revision!==plan.revision||shared.document?.mode!=='edit')throw stale();
              await apply({kind:'document.batch',commands:readRecordEdits(plan.commands)});
            },(sheet,ref)=>{if(book===shared.document?.id)shared.grid?.locate(sheet,ref)});
          } else if (tool === 'splitWorksheet') {
            openSheetWorkbookSplit(app,anchor,selection,scope,async()=>{
              shared.commitInput();
              await shared.pending;
              if(shared.document?.id!==scope.id||shared.document.mode!=='edit')throw new Error(local(['工作簿不可编辑','The workbook cannot be edited.']));
              return shared.document.revision;
            },async commands=>shared.write({kind:'document.batch',commands}));
          }
          else if (tool === 'whatIfScenario' || tool === 'whatIfTable' || tool === 'whatIfSeek') {
            const revision=()=>shared.document?.id===scope.id&&shared.document.mode==='edit'?shared.document.revision:undefined;
            const guard=(version:number|undefined)=>{
              if(version===undefined||revision()!==version)
                throw new Error(local(['工作簿已更改，请重新预览。','Workbook changed. Preview again.']));
                return version;
            };
            openSheetWhatIf(app,anchor,tool,selection,read,apply,{
              pick:change=>shared.grid?.pickLocalRange(change),
              preview:async(fields,signal)=>{
                await shared.pending;
                const version=revision();
                const result=await read(fields,signal);
                const checked=guard(version);
                return {version:checked,result:obj(result)};
              },
              submit:async(command,version)=>{
                await shared.pending;
                guard(version);
                await apply(command);
              }
            });
          }
          else if (tool === 'solver') openSheetSolver(app,anchor,selection,async (criteria,signal)=>{
            shared.commitInput();
            await shared.pending;
            signal.throwIfAborted();
            const current=shared.document;
            const projection=await shared.read({view:'solver',sheetId:selection.sheet,...criteria},signal);
            if (!current || shared.document?.id!==current.id || shared.document.revision!==current.revision || projection.document.revision!==current.revision) throw new Error(local(
              ['工作簿已更改，请重新求解。','The workbook changed. Run Solver again.']));
            return readSolverPlan({...projection.content,id:current.id,revision:current.revision});
          },async plan=>{
            shared.commitInput();
            await shared.pending;
            if (shared.document?.id!==plan.id || shared.document.revision!==plan.revision || shared.document.mode!=='edit') throw new Error(local(
              ['工作簿已更改，请重新求解。','The workbook changed. Run Solver again.']));
            await shared.write({kind:'document.batch',commands:plan.commands??[]});
            return shared.document.revision!==plan.revision;
          });
          else if (tool === 'spelling') checkSheetSpelling(anchor,selection);
          else if (tool === 'formulaSteps') openSheetFormulaSteps(app,anchor,selection,read);
          else if (tool === 'freezeFormula') openSheetFormulaFreeze(app,anchor,selection.ranges ?? [selection.range],async signal=>{
            shared.commitInput();
            await shared.pending;
            const current=shared.document;
            const {content}=await shared.read({view:'selection-edit',operation:'freeze-formulas',sheet:selection.sheet,
              ranges:selection.ranges ?? [selection.range]},signal);
            if (!current || shared.document?.revision!==current.revision || shared.document.id!==current.id) throw new Error(local(
              ['工作簿已更改，请重新预览。','The workbook changed. Preview it again.']));
            return {id:current.id,revision:current.revision,skipped:number(content.skipped),
              values:list(content.values).map(value=>({cell:text(value.cell),value:number(value.value)})),commands:readCellEdits(content.commands ?? [])};
          },async plan=>{
            if (shared.document?.id!==plan.id || shared.document.revision!==plan.revision || shared.document.mode!=='edit') throw new Error(local(
              ['工作簿已更改，请重新预览。','The workbook changed. Preview it again.']));
            await shared.write({kind:'document.batch',commands:plan.commands});
            return shared.document.revision!==plan.revision;
          });
          else if (tool === 'formulaGroup') openSheetFormulaGroup(app,anchor,selection,read,apply);
          else if (tool === 'smartFill') sheetActions.smartFill(selection);
          else if (tool === 'records') openSheetRecordForm(app, anchor, selection.sheet, selection.range, read, apply, locate);
          else if (tool === 'pivotFields' || tool==='pivotDock' || tool==='pivotDesign') {
            const mount=()=>{
              const wrapper=documentRoot.querySelector<HTMLElement>('.worksheet');
              openSheetPivotFields(app,anchor,selection,read,apply,tool==='pivotFields'||!wrapper?undefined:{
                wrapper,design:tool==='pivotDesign',current:()=>shared.selection,
                again:()=>{if(shared.selection?.sheet===selection.sheet)mount()},
              });
            };
            mount();
          }
          else if (tool === 'pivotFieldFilter') openSheetPivotFieldFilter(app,anchor,selection,read,apply);
          else if (tool === 'pivotSlicer') openPivotSlicerInsertion(app,anchor,selection,read,apply);
          else if (tool === 'pivotDetails') openSheetPivotDetails(app, anchor, selection, read, (sheet, cell) => {
            shared.grid?.locate(sheet, cell);
          });
          else if(tool==='tablePivot'){
            const table=list(sheets().find(s=>s.id===selection.sheet)?.tables).find(item=>{
              const bounds=sheetRange(text(item.range));
              return bounds&&selection.row>=bounds.start.row&&selection.row<=bounds.end.row
                &&selection.column>=bounds.start.column&&selection.column<=bounds.end.column;
            });
            if(!table)return;
            const sources=sheets().map(s=>({id:text(s.id),name:text(s.name)}));
            const book=shared.document?.id,revision=shared.document?.revision;
            openTableRecommendations(app,documentRoot,{sourceTableId:text(table.id),sourceSheetId:selection.sheet,range:selection.range},
              sources.map(s=>s.name),read,async(command,name)=>{
                await shared.pending;
                if(shared.lifetime.aborted||shared.document?.id!==book||shared.document?.revision!==revision||shared.document?.mode!=='edit')
                  throw Error(local(['工作簿已更改，请重新生成推荐。','Workbook changed. Reopen recommendations.']));
                await apply(command);
                const added=sheets().find(s=>s.name===name);
                if(added)shared.grid?.locate(text(added.id),'A1');
              },()=>openSheetPivot(app,anchor,selection.sheet,selection.range,sources,read,apply,
                (sheet,cell)=>shared.grid?.locate(sheet,cell)));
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
              openSheetPivot(app,anchor,selection.sheet,range,sources,read,apply,(target,cell)=>{
                const id=target.startsWith('@new:')?sheets().find(s=>s.name===target.slice(5))?.id:target;
                if(id)shared.grid?.locate(text(id),cell);
              },tool==='pivotChart',{...optionalField('table', source),consolidate:destination=>{
                openSheetAnalysisTool(app,anchor,'consolidate',selection.sheet,destination,sources,read,apply,locate,{
                  scope,editor:Boolean(shared.tab.localFile),pick:change=>shared.grid?.pickLocalRange(change,true),
                  revision:()=>!shared.lifetime.aborted&&shared.document?.id===scope.id&&shared.document.mode==='edit'?shared.document.revision:undefined,
                  pivotSource:result=>show(result),
                });
              }});
            };
            show(named?.range??selection.range,named);
          } else if (tool === 'subtotal' || tool === 'consolidate' || tool === 'cleanup') {
            const sources = sheets().map(item => ({ id: text(item.id), name: text(item.name) }));
            openSheetAnalysisTool(app, anchor, tool, selection.sheet, selection.range, sources, read, apply, locate, {
              scope,editor:Boolean(shared.tab.localFile),pick:change=>shared.grid?.pickLocalRange(change,true),
              revision:()=>!shared.lifetime.aborted&&shared.document?.id===scope.id&&shared.document.mode==='edit'?shared.document.revision:undefined,
            });
          } else openSheetDataTool(app, anchor, tool, selection.sheet, selection.range, read, apply, locate,change=>shared.grid?.pickLocalRange(change));
        }, shared.workbook.revisionHistory ? anchor => showSheetRevisionHistory(anchor.getBoundingClientRect()) : undefined,
          { open: showSheetAnnotations, available: hasSheetAnnotations() }, sheetActions.transform, sheetClipboard, sheetActions.fill,
          { ...optionalField('mode', sheetActions.painter ? sheetActions.painter.persistent ? 'persistent' : 'once' : undefined),
            toggle: sheetActions.togglePainting },
          drawing?.kind === 'image' ? () => shared.grid?.cropSelectedPicture() : undefined,sheetPalette(),{
            previewSort:range=>shared.grid?.previewSort(range),
            sort:(command,undoRange)=>{
              const at=shared.grid?.selectionAnchor();
              const area=undoRange&&sheetRange(undoRange);
              // The ribbon expands a single cell while planning. Undo focuses
              // that full block, while a filter-header sort retains the cell.
              const before=area&&at&&at.sheet===command.sheetId&&at.origin.row===at.extent.row&&at.origin.column===at.extent.column
                ? omitUndefined({...at,origin:area.start,extent:area.end,additional:[],visibleRange:undefined}):undefined;
              return shared.write(command,at,undefined,before);
            },
            insert:(category,name)=>shared.grid?.insertFunction(category,name),sum:fn=>shared.grid?.autoSum(fn),names:anchor=>shared.grid?.pickName(anchor),symbol:s=>shared.grid?.insertSymbol(s),locate:(id,ref)=>shared.grid?.locate(id,itemAt(ref.split(':'), 0),ref.split(':')[1]),pick:change=>shared.grid?.pickLocalRange(change),
            pickSheet:change=>shared.grid?.pickLocalRange(change,true),selectAreas:refs=>shared.grid?.selectAreas(refs),
            drawingGrid:()=>shared.grid?.drawingGrid(),
            goTo:()=>sheetSearch.special(),
            selectObjects:()=>shared.grid?.selectObjects(),
            reviewVisibility:toggle=>shared.grid?.reviewVisibility(toggle)??false,
            groupedSheets:()=>shared.grid?.groupedSheets()??[],openSheetMenu:a=>shared.grid?.openSheetMenu(a),
            viewMode:mode=>shared.grid?.viewMode(mode),showLines:()=>shared.grid?.showLines()??false,
            read:async fields=>(await shared.read(fields,shared.signal)).content,
            pageHeadings:async fields=>(await shared.read({...fields,view:'print-band-preview'},shared.signal)).content,pictureUrl},bindMenus);
  }
  return { tabs, review, pivot: pivotReportSelection, palette: sheetPalette, format: editSheetCellFormat };
}
