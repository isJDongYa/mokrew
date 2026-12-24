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
import { readCellEdits, readCellBatch, readFillEdits } from './sheet-planned-edits.js';
import type { SingleEdit, SpreadsheetEdit, SelectionHost, SheetWrite, SheetSelection, SheetSelectionEdit, SheetFillEdit } from './sheet-workbench.js';
import { list as checkList, optional, reader, shape, strings } from '@mokrew/contracts/response-checks';
import { readSheetLayout } from './sheet-grid-results.js';
import { optionalField, itemAt, isList, object as obj, numeric as number, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { longDigitString, numericTarget } from './sheet-value-entry.js';
import { createSheetAudit } from './sheet-audit.js';
import type { Anchor } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { sheetAddress, sheetCellWritable, sheetColumn, sheetHiddenDimensions, sheetLimits, sheetRange,
  type SheetProtectionRanges } from '@mokrew/document/sheet-layout';
import type { SheetFormatPainter, SheetGestureFill, SheetInputChange, SheetInputResult,
  SheetRangeTransfer } from './sheet-view.js';
import { openSheetSmartFill } from './sheet-smart-fill.js';
import { askMerge, mergePreference } from './sheet-merge-actions.js';
import { parseSheetDateEntry, type SheetDateOrder } from './sheet-date-entry.js';
import { sheetSelectionStyle } from './sheet-edit-controls.js';

export function createSheetSelectionActions(context: SelectionHost) {
  const { app, host, sheets, read: get, write, commitInput, scheduleRibbon } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  let sheetPainter: SheetFormatPainter | undefined;
  let smartFillDialog: HTMLDialogElement | undefined;

  async function applySheetSelectionPlan(fields: Fields): Promise<void> {
    const revision = context.document?.revision;
    if (revision === undefined || context.document?.format !== 'xlsx') return;
    const plan = await get(fields,context.signal);
    if (plan.document.revision !== revision || context.document?.revision !== revision) throw new Error(local([
      '工作簿已修改，请重新选择后重试','The workbook changed. Select the cells and try again.',
    ]));
    if(fields.view==='selection-fill'){
      const commands=readFillEdits(plan.content.commands ?? []);
      if(commands.length)await write({kind:'document.batch',commands});
      return;
    }
    const commands = readCellEdits(plan.content.commands ?? []);
    if (fields.view==='selection-edit' && fields.operation!=='insert-text') {
      const skipped=isList(plan.content.skipped)?plan.content.skipped:[];
      const cells=commands.map(item=>text(item.cell)+' → '+String(item.value));
      const title=local(['转换会更改数据类型','Conversion changes the value type'])+' · '+commands.length;
      const details=skipped.length?' · '+local(['无法转换','Cannot convert'])+' '+skipped.join(', '):'';
      app.popups.menu(host,[{label:local(['确认转换','Confirm conversion']),disabled:!commands.length,run:()=>app.act(async()=>{
        if (context.document?.revision!==revision || context.document?.mode!=='edit' || !context.selection || context.selection.sheet!==fields.sheet ||
          JSON.stringify(context.selection.ranges??[context.selection.range])!==JSON.stringify(fields.ranges)) throw new Error(local(['请重新预览','Preview the selection again']));
        await write({kind:'document.batch',commands});
      })},{label:app.tr('cancel'),run:()=>context.grid?.focus()}],{caption:title+' · '+cells.join(', ')+details});
      return;
    }
    if (commands.length) await write({kind:'document.batch',commands});
  }
  function sheetProtection(sheetId: string): Fields {
    return obj(sheets().find(worksheet => worksheet.id === sheetId)?.protection);
  }
  function setSheetPainter(source?: SheetFormatPainter): void {
    sheetPainter = source;
    context.grid?.setPainter(source);
    if (source) context.grid?.focus();
    scheduleRibbon();
  }
  async function openSheetMerge(anchor: HTMLElement, selection: SheetSelection,variant:'all'|'rows'|'center'|'join'|'equal'='center'): Promise<void> {
    const position = anchor.getBoundingClientRect();
    await context.pending;
    if (context.document?.format !== 'xlsx' || context.document.mode !== 'edit') return;
    const { id: documentId, revision } = context.document;
    const current = () => context.document?.id === documentId && context.document.revision === revision && context.document.mode === 'edit'
      && context.selection?.sheet === selection.sheet && context.selection.range === selection.range && (context.selection.ranges?.length ?? 1) === 1;
    if (!current()) return;
    const { document: projected, content } = await get({ view:'selection-merge',sheet:selection.sheet,range:selection.range,variant,layout:'lines',
      checkBelow:variant==='equal'&&mergePreference(app,'continue')==='ask' },context.signal);
    if (!current() || projected.revision !== revision) return;
    const range = text(content.range);
    const keep = text(content.anchor);
    if(variant==='join'||variant==='equal'){
      const spans=variant==='join'?[range]:isList(content.spans)?content.spans.filter((ref):ref is string=>typeof ref==='string'):[];
      if(!spans.length)throw new Error(local(['没有相邻的相同值','No adjacent equal values']));
      const apply=async(extend:boolean)=>{
        if(!current())return;
        const commands:SingleEdit[]=spans.map((reference,index)=>({kind:'sheet.mergeCells',sheetId:selection.sheet,
          range:extend&&index===spans.length-1?text(content.extended):reference,discardCoveredContent:true}));
        if(variant==='join'&&content.count)commands.push(
          {kind:'sheet.setCell',sheet:selection.sheet,cell:keep,value:text(content.joined)},
          {kind:'sheet.setRangeStyle',sheetId:selection.sheet,range,style:{alignment:{wrapText:true,vertical:'top'}}});
        await context.dispatch({kind:'document.batch',commands});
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
      const bounds=selectionRange(range);
      const command:SingleEdit={kind:'sheet.mergeCells',sheetId:selection.sheet,range,discardCoveredContent};
      if(variant==='all')return context.dispatch(command);
      const commands:SingleEdit[]=variant==='center'?
        [command,{kind:'sheet.setRangeStyle',sheetId:selection.sheet,range,style:{alignment:{horizontal:'center',vertical:'center'}}}]:
        Array.from({length:bounds.end.row-bounds.start.row+1},(_,index)=>{
          const row=bounds.start.row+index;
          return {...command,range:sheetColumn(bounds.start.column)+row+':'+sheetColumn(bounds.end.column)+row};
        });
      return context.dispatch({kind:'document.batch',commands});
    };
    if(!count)return merge(false);
    if(variant==='rows'){
      app.popups.menu(position,[
        {label:local(['保留各行首格并清空其余内容','Keep each first cell and clear the rest']),danger:true,run:()=>app.act(()=>merge(true))},
        {label:app.tr('cancel'),run:()=>{}},
      ],{caption:caption.join(' · ')});
      return;
    }
    const bounds=selectionRange(range);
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
    const apply=(ranges:string[]):SpreadsheetEdit=>{
      const commands=ranges.map<SingleEdit>(range=>({
        kind:'sheet.setRangeStyle',sheetId:selection.sheet,range,
        source:{sheetId:source.sheetId,cell:source.cell,range:source.range},
      }));
      return commands.length===1 ? itemAt(commands, 0) : {kind:'document.batch',commands};
    };
    const before=context.document?.revision;
    await context.dispatch(apply([...(selection.ranges??[selection.range])]));
    if(source.persistent || !context.document || context.document.revision===before || (selection.ranges?.length??1)>1) return;
    const revision=context.document.revision;
    const current=()=>context.document?.revision===revision && context.document.mode==='edit' && context.selection?.sheet===selection.sheet
      && context.selection.cell===selection.cell && context.selection.range===selection.range;
    if(!current())return;
    context.grid?.offerPainterChoice({sheet:selection.sheet,range:selection.range,choose:async action=>{
      if(!current())return;
      if(action==='repeat'){setSheetPainter({...source,persistent:true});return}
      const {content}=await get({view:'selection-painter',sheet:selection.sheet,cell:selection.cell,mode:action},context.signal);
      if(!current())return;
      const targets=isList(content.ranges)?content.ranges.filter((r):r is string=>typeof r==='string'&&!!sheetRange(r)):[];
      if(!targets.length)throw new Error(local(action==='below'
        ?['下方没有连续的非空单元格','No consecutive data below the selection']
        :['没有其他相同内容的单元格','No matching cells found']));
      if(!sheetSelectionStyle(selection,sheetProtection(selection.sheet),{}))return;
      const address=sheetAddress(selection.cell);
      if(!address)return;
      await write(apply(targets),{
        sheet:selection.sheet,active:address,origin:address,extent:action==='below'?selectionRange(itemAt(targets, 0)).end:address,
        additional:action==='below'?[]:targets.map(ref=>selectionRange(ref)),...optionalField('pane', context.grid?.selectionAnchor()?.pane),
      });
    }});
  }
  async function transferSheetRange(edit: SheetRangeTransfer, anchor: Anchor): Promise<void> {
    const { sheet, source, destination, end, copy, insert, reorder } = edit;
    const before = context.document;
    if (!before || before.format !== 'xlsx' || before.mode !== 'edit') return;
    const { id: sourceDocument, revision } = before;
    const from = sheetColumn(destination.column)+destination.row;
    const last = sheetColumn(end.column)+end.row;
    const destinationRange = from === last ? from : from + ':' + last;
    const current = () => context.document?.id === sourceDocument && context.document.revision === revision && context.document.mode === 'edit'
      && context.selection?.sheet === sheet && context.selection.range === source;
    const transfer = {
      kind:copy ? 'sheet.copyRange' as const : 'sheet.moveRange' as const, sourceSheetId:sheet,destinationSheetId:sheet,
      range:source,destinationCell:from,
    };
    const place = (command:SpreadsheetEdit = transfer) => {
      if (!current()) return;
      return write(command,{ sheet,active:destination,origin:destination,extent:end,additional:[],
        ...optionalField('pane', context.grid?.selectionAnchor()?.pane) });
    };
    if (reorder) {
      const {axis,before} = reorder;
      const bounds = selectionRange(source);
      const count=bounds.end[axis]-bounds.start[axis]+1;
        return place(axis==='row'?{kind:'sheet.moveRows',sheetId:sheet,before,startRow:bounds.start.row,count}:
        {kind:'sheet.moveColumns',sheetId:sheet,before,startColumn:bounds.start.column,count});
    }
    if (insert) {
      const bounds = selectionRange(source);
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
      const preview = await get({view:'validateInput',command:transfer},context.signal);
      if (!current() || preview.document.revision !== revision) return;
    }
    const preview = await get({view:'selection-transfer',sheet,source,destination:destinationRange,copy},context.signal);
    if (!current() || preview.document.revision !== revision) return;
    const count = number(preview.content.count);
    const hidden = sheetHiddenDimensions(readSheetLayout(sheets().find(item=>item.id===sheet)?.layout),destination,end);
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
    const selection = context.selection;
    if (!selection) return Promise.resolve();
    return applySheetSelectionPlan({view:'selection-edit',sheet:selection.sheet,ranges:selection.ranges ?? [selection.range],...edit});
  }
  function showSheetSmartFill(selection = context.selection,gesture?:SheetGestureFill): void {
    if (!selection || context.document?.format !== 'xlsx' || context.document.mode !== 'edit') return;
    if ((selection.ranges?.length ?? 1) > 1) {
      app.alert(local(['请选择连续的单列区域','Select a contiguous range in one column']));
      return;
    }
    const fillInteraction=gesture?.transaction?.id;
    if(gesture&&(gesture.sheet!==selection.sheet||gesture.range!==selection.range||gesture.transaction?.revision!==context.document.revision))return;
    smartFillDialog?.close();
    smartFillDialog = openSheetSmartFill(app,host,{
      range:selection.range,
      async load(signal) {
        commitInput();
        await context.pending;
        if (context.document?.format !== 'xlsx' || context.document.mode !== 'edit') throw new Error(local(['工作表已关闭','The worksheet closed']));
        const revision = context.document.revision;
        const {content, document: projected} = await get({view:'selection-smart-fill',sheet:selection.sheet,range:selection.range,fillInteraction,suggestFirst:true},signal);
        if (projected.revision !== revision || context.document?.revision !== revision) throw new Error(local(['工作簿已更改，请重新预览','The workbook changed. Open the preview again.']));
        const proposals = list(content.proposals).map(item=>({cell:text(item.cell),value:text(item.value)}));
        return {revision,status:text(content.status),examples:number(content.examples),proposals};
      },
      async apply(revision,proposals) {
        if (context.document?.revision !== revision || context.document.mode !== 'edit') throw new Error(local(['工作簿已更改，请重新预览','The workbook changed. Open the preview again.']));
        const {content, document: projected}=await get({view:'selection-smart-fill',sheet:selection.sheet,range:selection.range,fillInteraction,
          suggestFirst:true,accepted:proposals},context.signal);
        if(projected.revision!==revision||context.document?.revision!==revision||!content.command||list(content.skipped).length)
          throw new Error(local(['工作簿已更改，请重新预览','The workbook changed. Open the preview again.']));
        await write(readCellBatch(content.command));
        return context.document?.revision !== revision;
      },
      locate: cell=>{ context.grid?.locate(selection.sheet,cell) },
    });
  }
  async function gestureSheetFill(edit: SheetGestureFill): Promise<void> {
    const revision = context.document?.revision;
    if (revision === undefined || context.document?.format !== 'xlsx') return;
    const {transaction,...fill} = edit;
    if (transaction && transaction.revision!==revision) throw new Error(local([
      '工作簿已修改，请重新填充','The workbook changed. Fill the range again.',
    ]));
    const cursor = context.document.cursor;
    const plan = await get({ view:'selection-fill',...fill,visibleOnly:true },context.signal);
    if (plan.document.revision !== revision || context.document?.revision !== revision) throw new Error(local([
      '工作簿已修改，请重新选择后重试','The workbook changed. Select the cells and try again.',
    ]));
    const commands = readFillEdits(plan.content.commands ?? []);
    const range = sheetRange(text(plan.content.range));
    if (!commands.length || !range) return;
    const interaction = transaction?.id ?? crypto.randomUUID();
    await write({kind:'document.batch',commands,xlsxInteraction:{id:interaction,...(transaction ? {replace:true} : {})}},{
      sheet:edit.sheet,active:sheetAddress(itemAt(edit.source.split(':'), 0)) ?? range.start,origin:range.start,extent:range.end,additional:[],
      ...optionalField('pane', context.grid?.selectionAnchor()?.pane),
    });
    if (context.document && context.document.revision !== revision && context.document.cursor>=cursor && edit.mode !== 'shrink') context.grid?.offerFillChoice({
      sheet:edit.sheet,source:edit.source,range:text(plan.content.range),mode:edit.mode,
      sequence:edit.mode==='series' || edit.mode!=='repeat' && edit.sequence===true,
      transaction:{id:interaction,revision:context.document.revision},
    });
  }
  function fillSheetSelection(edit: SheetFillEdit): Promise<void> {
    const selection = context.selection;
    if (!selection || (selection.ranges?.length ?? 1)>1 && !selection.visibleRange) return Promise.resolve();
    const range = selection.visibleRange ?? selection.range;
    const first = sheetRange(range)?.start;
    return applySheetSelectionPlan({view:'selection-fill',sheet:selection.sheet,range,
      ...(edit.mode === 'repeat' && first ? {source:sheetColumn(first.column)+first.row} : {}),...edit,
      visibleOnly:Boolean(selection.visibleRange) || edit.visibleOnly}).then(()=>{if(edit.mode==='direction')context.grid?.focus()});
  }
  async function setCell(sheetId: string, cell: string, value: string, dateOrder: SheetDateOrder | undefined,
    change: SheetInputChange): Promise<SheetInputResult> {
    const source = context.document;
    const signal = context.signal;
    if (source?.format !== 'xlsx' || source.mode !== 'edit' || signal?.aborted) return 'cancelled';
    const dateSystem = context.workbook.dateSystem === '1904' ? '1904' : '1900';
    function entryCommands(target: string, format: Pick<SheetInputChange,'numberFormat'|'textOnly'|'richTextEdits'>): SingleEdit[] | Promise<SingleEdit[]> {
      if (format.richTextEdits?.length) return [{kind:'sheet.setCell',sheet:target,cell,value:value || null,
        ...(value ? {richTextEdits:format.richTextEdits} : {})}];
      const asNumber = (numberValue: number, implicitFormat?: string):SingleEdit[] => {
        const command: SingleEdit = {kind:'sheet.setCell',sheet:target,cell,value:numberValue};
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
      const fallback: SingleEdit[] = [{kind:'sheet.setCell',sheet:target,cell,value:input,...(formula ? {formula:{kind:'normal',text:formula}} : {})}];
      if (!interpret || value.length>128 || !/\p{Nd}/u.test(value)
          || !/\p{Sc}|(?<!\p{L})[A-Za-z]{3}(?!\p{L})/u.test(value)) return fallback;
      return get({view:'number-format',action:'currency-entry',sheet:target,cell,input:value,locale:app.language},signal).then(currency=>
        typeof currency.content.value==='number' ? [{kind:'sheet.setCell',sheet:target,cell,value:currency.content.value}] : fallback);
    }
    async function groupedEntry(target: string): Promise<SingleEdit[]> {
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
      const allowed:SheetProtectionRanges=readProtectionRanges(isList(peer.protectedRanges)?peer.protectedRanges:[]);
      if (!sheetCellWritable(obj(peer.protection).sheet===true,allowed,address.row,address.column,style.locked!==false)) {
        throw new Error(local([location+' 已锁定。',location+' is locked.']));
      }
      const numberFormat = text(style.numberFormat);
      return entryCommands(target,{numberFormat,textOnly:numberFormat==='@' && !previous?.formula
        || longDigitString(value) && !numericTarget(previous?.textKind,numberFormat)});
    }
    const primary = entryCommands(sheetId,change);
    const commands = isList(primary) ? primary : await primary;
    for (const target of change.groupedSheets ?? []) commands.push(...await groupedEntry(target));
    if (source.id !== context.document?.id || signal?.aborted) return 'cancelled';
    const input: SheetWrite = { ...change };
    const command: SpreadsheetEdit = commands.length===1 ? itemAt(commands, 0) : {kind:'document.batch',commands};
    await write(command, undefined, input);
    return input.result ?? 'cancelled';
  }

  function reset() {
    smartFillDialog?.close();
    smartFillDialog = undefined;
    sheetPainter = undefined;
  }

  return {
    audit: createSheetAudit(context),
    commit: setCell, merge: openSheetMerge, transform: transformSheetSelection,
    fill: fillSheetSelection, dragFill: gestureSheetFill, smartFill: showSheetSmartFill, transfer: transferSheetRange,
    protection: sheetProtection,
    get painter() { return sheetPainter },
    cancelPainting: () => setSheetPainter(),
    togglePainting(selection: SheetSelection, persistent = false) {
      setSheetPainter(sheetPainter?.persistent === persistent ? undefined :
        { sheetId: selection.sheet, cell: selection.cell, range: selection.range, persistent });
    },
    paint: applySheetPainter,
    reset,
  };
}

function selectionRange(reference:string) {
  const area=sheetRange(reference);
  if(!area)throw new RangeError('Invalid worksheet selection '+reference);
  return area;
}

const readProtectionRanges = reader(checkList(shape({
  ranges: strings, securityDescriptors: optional(strings),
})), 'worksheet protected ranges');
