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
import type { SingleEdit, SpreadsheetEdit, SheetSelection } from './sheet-workbench.js';
import { longDigitString } from './sheet-value-entry.js';
import { encodeBase64 } from '@mokrew/workbench/ui/values';
import { sheetAddress, sheetAxes, sheetColumn, sheetHiddenDimensions, sheetLimits, sheetRange, sheetRangeAxis } from '@mokrew/document/sheet-layout';
import type { SheetLayout } from '@mokrew/document/sheet-layout';
import { button, element } from '@mokrew/workbench/ui/elements';
import { omitUndefined, optionalField, itemAt, object, records, type Fields } from '@mokrew/contracts/field-values';
import { choosePicture, type PictureChoice } from './sheet-copy-picture.js';
import { showPasteSpecial } from './sheet-paste-special.js';
import type { PasteSpecialSettings, SpecialPasteMode } from './sheet-paste-special.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type SheetPasteMode = 'comments'|'formula-number'|'value-number'|'except-borders'|'text'|'picture'|'all' | 'values' | 'visible-values' | 'formulas' | 'formats' | 'validation' | 'column-widths' | 'transpose';
type PasteChoiceMode = Extract<SheetPasteMode,'all'|'values'|'formulas'|'formats'|'transpose'>;
export type SheetPasteChoice = { sheet: string; range: string; revision: number; mode: PasteChoiceMode;
  modes: readonly PasteChoiceMode[]; choose(mode: PasteChoiceMode): Promise<void> };
type Range = NonNullable<ReturnType<typeof sheetRange>>;
type PasteArea = { sheet: string; active: Range['start']; start: Range['start']; end: Range['end']; additional?: Range[]; visibleRange?: string };
export type SheetClipboardSource = { sheet: string; range: Range; cut: boolean };
type ClipboardVersion = { revision: number; clipboardVersion?: string };
type Copy = SheetClipboardSource & ClipboardVersion & { token?: string; source: string; widths: readonly number[];
  axis?: NonNullable<ReturnType<typeof sheetRangeAxis>>; portable?: unknown };

type PreparedSpecial = PasteSpecialSettings & { height: number; width: number; copied?: Copy; plain?: string };
const own = new WeakMap<Workbench, Copy>();
const marker = 'web application/x-mokrew-sheet-selection';
type CopiedChart = ClipboardVersion & { source:string;sheet:string;drawingId:string;width:number;height:number;token:string };
const charts = new WeakMap<Workbench,CopiedChart>();
const chartMarker = 'web application/x-mokrew-sheet-chart';

function sameContents(first: ClipboardVersion, second: ClipboardVersion): boolean {
  return first.clipboardVersion && second.clipboardVersion ? first.clipboardVersion===second.clipboardVersion : first.revision===second.revision;
}

type Model = {
  current: () => (ClipboardVersion & { id: string; cursor: number }) | undefined;
  selection: () => SheetSelection | undefined;
  layout: (sheet: string) => SheetLayout | undefined;
  sheetName: (sheet: string) => string | undefined;
  signal: () => AbortSignal | undefined;
  read: (sheet: string, range: string, trimAxisExtent?: boolean, includeHidden?:boolean) => Promise<string>;
  picture:(sheet:string,range:string,choice:PictureChoice)=>Promise<Record<string,Blob>>;
  numericTargets: (sheet:string,start:Range['start'],rows:number,columns:number) => Promise<ReadonlySet<string>>;
  exportSource: (sheet: string, range: string, tableAppearance?:boolean) => Promise<unknown>;
  foreignPaste: (request: Fields) => Promise<SingleEdit[]>;
  dispatch: (command: SpreadsheetEdit, area: PasteArea) => Promise<void>;
  offerChoice: (choice: SheetPasteChoice) => void;
  changed: () => void;
  message: (zh: string, en: string) => string;
};

export function createSheetClipboard(app: Workbench, model: Model) {
  function replaceClipboard(copy?: Copy): void {
    if (copy) { own.set(app, copy); charts.delete(app) }
    else own.delete(app);
    model.changed();
  }
  async function copyPicture(){
    const target=model.selection(),before=model.current();
    if(!target||!before||(target.ranges?.length??1)!==1)return;
    const current=()=>model.current()?.revision===before.revision&&model.current()?.id===before.id&&
      model.selection()?.range===target.range&&model.selection()?.sheet===target.sheet;
    const choice=await choosePicture(model.message,model.signal());
    if (!choice||!current()) return;
    const types=await model.picture(target.sheet,target.range,choice);
    if (!current()) return;
    await navigator.clipboard.write([new ClipboardItem(types)]);
    charts.delete(app);replaceClipboard();
  }
  async function copyChart(sheet:string,drawingId:string,width:number,height:number): Promise<void> {
    const source = model.current();
    if (!source || !drawingId) return;
    if (typeof ClipboardItem==='undefined' || !navigator.clipboard.write) throw new Error(model.message(
      '图表复制需要应用的原生剪贴板','Copying a chart requires the native worksheet clipboard'));
    const token = crypto.randomUUID();
    await navigator.clipboard.write([new ClipboardItem({
      [chartMarker]:new Blob([token],{type:'application/x-mokrew-sheet-chart'}),
    })]);
    charts.set(app,{source:source.id,revision:source.revision,...optionalField('clipboardVersion', source.clipboardVersion),sheet,drawingId,width,height,token});
    replaceClipboard();
  }
  async function nativeChart(): Promise<CopiedChart | undefined> {
    const chart = charts.get(app);
    if (!chart || !navigator.clipboard.read) return;
    try {
      const items = await navigator.clipboard.read();
      const item = items.find(item=>item.types.includes(chartMarker));
      if (item && await (await item.getType(chartMarker)).text()===chart.token) return chart;
      if (charts.get(app)===chart) charts.delete(app);
    } catch { /* External text remains available through the ordinary sheet clipboard. */ }
    return undefined;
  }
  function source(): SheetClipboardSource | undefined {
    const copy = own.get(app);
    const current = model.current();
    if (copy && current?.id === copy.source && sameContents(copy,current)) return copy;
    return undefined;
  }
  function clear(force = false): boolean {
    const copy = own.get(app);
    if (!copy || !force && copy.source !== model.current()?.id) return false;
    replaceClipboard();
    return true;
  }
  function finishPaste(copied: Copy, target: NonNullable<ReturnType<Model['current']>>): void {
    const current = model.current();
    if (own.get(app) === copied && current?.id === target.id && !sameContents(current,target)) replaceClipboard();
  }
  async function copy(cut = false): Promise<void> {
    const selection = model.selection();
    const source = model.current();
    // A visible-only selection may comprise several ranges separated by a
    // hidden row or column. A rectangular copy token would include those gaps.
    if(!cut&&selection?.visibleRange&&source) {
      const text=await model.read(selection.sheet,selection.visibleRange,false,false);
      if(model.current()?.id!==source.id||model.current()?.revision!==source.revision||
        model.selection()?.sheet!==selection.sheet||model.selection()?.visibleRange!==selection.visibleRange)return;
      await navigator.clipboard.writeText(text);
      clear(true);
      return;
    }
    const range = selection && sheetRange(selection.range);
    if (!selection || !source || !range || (selection.ranges?.length ?? 1) !== 1) return;
    const axis = sheetRangeAxis(range);
    const native = typeof ClipboardItem!=='undefined' && Boolean(navigator.clipboard.write);
    if (axis && (!native || cut)) throw new Error(model.message('整行列复制需要原生剪贴板。若要剪切，请选中实际单元格范围。',
      'Copy whole rows or columns through the native clipboard. To cut, select the cell range.'));
    const [text,portable] = await Promise.all([
      model.read(selection.sheet,selection.range,Boolean(axis)),
      cut || axis ? undefined : model.exportSource(selection.sheet,selection.range,true).catch(()=>undefined),
    ]);
    if (model.current()?.id !== source.id || model.current()?.revision !== source.revision) throw new Error(model.message(
      '工作簿已修改，请重新选取','The workbook changed. Select the range again.'));
    const layout = model.layout(selection.sheet);
    const widths = axis ? [] : Array.from({length: range.end.column - range.start.column + 1},(_, offset) => {
      const column = range.start.column + offset;
      const width = layout?.columns?.find(item=>column >= item.min && column <= item.max)?.width;
      return width ?? layout?.defaultColumnWidth ?? layout?.baseColumnWidth ?? 8.43;
    });
    const selectionCopy: Copy = { source:source.id,sheet:selection.sheet,range,revision:source.revision,
      ...optionalField('clipboardVersion', source.clipboardVersion),widths,cut,...optionalField('axis', axis),portable };
    if (!native) {
      if (cut) throw new Error(model.message('剪切需要应用的原生剪贴板','Cut requires the native worksheet clipboard'));
      await navigator.clipboard.writeText(text);
      replaceClipboard(selectionCopy);
      return;
    }
    const token = crypto.randomUUID();
    try {
      await navigator.clipboard.write([new ClipboardItem({
        'text/plain': new Blob([text],{type:'text/plain'}),
        [marker]: new Blob([token],{type:'application/x-mokrew-sheet-selection'}),
      })]);
      replaceClipboard({ ...selectionCopy, token });
    } catch (error) {
      if (cut || axis) throw error;
      await navigator.clipboard.writeText(text);
      replaceClipboard(selectionCopy);
    }
  }

  async function nativeSelection(): Promise<Copy | undefined> {
    const copy = own.get(app);
    if (!copy?.token || !navigator.clipboard.read) return;
    try {
      const items = await navigator.clipboard.read();
      const item = items.find(item=>item.types.includes(marker));
      if (item && await (await item.getType(marker)).text() === copy.token) return copy;
      if (own.get(app)===copy) replaceClipboard();
    } catch { /* External or unavailable typed clipboard falls back to text. */ }
    return undefined;
  }

  // Check advertised types only when opening the menu. A plain-text
  // representation of our own cells is not an external text selection.
  async function formats() {
    if (!navigator.clipboard.read) return;
    try {
      const items=await navigator.clipboard.read();
      const copied=own.get(app);
      const item=copied?.token && items.find(entry=>entry.types.includes(marker));
      const range=item && await (await item.getType(marker)).text()===copied.token ? copied : undefined;
      const has=(type:string)=>items.some(entry=>entry.types.includes(type));
      return { range, sameBook:range?.source===model.current()?.id, chart:has(chartMarker),
        picture:has('image/png'),text:!range && has('text/plain') };
    } catch { return undefined }
  }

  function pasteArea(selection: SheetSelection, selected: Range, mode: SheetPasteMode, height: number, width: number): PasteArea {
    const {start} = selected;
    const rows = selected.end.row-start.row+1;
    const columns = selected.end.column-start.column+1;
    const widthsOnly = mode==='column-widths';
    if ((rows>1 || columns>1) && (columns!==width || !widthsOnly && rows!==height)) throw new RangeError(model.message(
      '粘贴尺寸与选区不同。请选择左上目标格或同尺寸连续区域。','The paste dimensions differ from the selection. Select the top-left destination cell or a range of the same size.'));
    const end = {row:widthsOnly ? sheetLimits.rows : start.row+height-1,column:start.column+width-1};
    if (end.row>sheetLimits.rows || end.column>sheetLimits.columns) throw new RangeError(model.message(
      '粘贴区域超出工作表边界','The paste area extends beyond the worksheet'));
    return {sheet:selection.sheet,active:start,start:widthsOnly ? {row:1,column:start.column} : start,end};
  }

  function axisPasteArea(selection:SheetSelection,selected:Range,copied:Copy,mode:SheetPasteMode,transpose=false): PasteArea {
    const {axis,range} = copied;
    if (!axis || transpose || mode==='visible-values' || mode==='column-widths' && axis!=='column') throw new Error(model.message(
      '请选择常规粘贴，或复制较小的单元格区域使用此选项。','Use normal paste, or copy a cell range to use this option.'));
    const height = range.end.row-range.start.row+1, width = range.end.column-range.start.column+1;
    if (selected.start.row!==selected.end.row || selected.start.column!==selected.end.column) {
      if (sheetRangeAxis(selected)!==axis) throw new Error(model.message('请选择同方向的整行列或一个目标单元格。',
        'Select matching whole rows or columns, or a single destination cell.'));
      return pasteArea(selection,selected,mode,height,width);
    }
    const start = axis==='row' ? {row:selected.start.row,column:1} : {row:1,column:selected.start.column};
    return pasteArea(selection,{...selected,start,end:start},mode,height,width);
  }

  async function openSpecial(): Promise<void> {
    const target = model.current();
    const selection = model.selection();
    const selected = selection && sheetRange(selection.range);
    const signal = model.signal();
    if (!target || !selection || !selected || signal?.aborted) return;
    if (await nativeChart()) throw new Error(model.message(
      '请选择常规粘贴以保留可编辑图表','Use normal paste to keep the chart editable'));
    if ((selection.ranges?.length ?? 1)!==1) throw new Error(model.message(
      '请选择一个单元格或一个连续区域后重试','Select one cell or a continuous range and try again'));
    const copied = await nativeSelection();
    const sameBook = copied?.source===target.id;
    if (copied?.axis && !sameBook) throw new Error(model.message('请在源工作簿内粘贴整行列，或复制实际单元格区域。',
      'Paste whole rows or columns in the source workbook, or copy a cell range.'));
    if (copied?.cut && !sameBook) throw new Error(model.message('请在同一工作簿内粘贴剪切的选区',
      'Paste the cut selection in the same workbook'));
    const plain = sameBook || copied?.portable ? undefined : await navigator.clipboard.readText();
    if (!sameBook && !copied?.portable && !plain) throw new Error(model.message('剪贴板没有表格数据','The clipboard has no worksheet data'));
    const matrix = plain ? readDelimited(plain) : undefined;
    const height = matrix?.length ?? (copied ? copied.range.end.row-copied.range.start.row+1 : 0);
    const width = matrix?.[0]?.length ?? (copied ? copied.range.end.column-copied.range.start.column+1 : 0);
    const modes: SpecialPasteMode[] = copied?.cut ? ['all'] : sameBook
      ? ['all','values','formulas','formats','validation','column-widths']
      : copied?.portable ? ['all','values','formulas','formats','validation'] : ['values'];
    if (sameBook && !copied?.cut && !copied?.axis) {
      modes.push('comments');
      if (copied?.portable) modes.push('except-borders','formula-number','value-number');
    }
    if (copied?.axis==='row') modes.splice(modes.indexOf('column-widths'),1);
    const stillSelected = () => {
      const current = model.current(), active = model.selection();
      return !signal?.aborted && current?.id===target.id && current.revision===target.revision
        && active?.sheet===selection.sheet && active.range===selection.range && active.cell===selection.cell
        && (active.ranges?.length ?? 1)===1;
    };
    if (!stillSelected()) return;
    const sheet = model.sheetName(selection.sheet);
    const settings = await showPasteSpecial(model.message,{
      modes,...optionalField('signal', signal),limitToMove:copied?.cut===true,canReadBlanks:Boolean(copied?.portable || matrix && height*width<=500),
      size:model.message('源范围 '+height+' 行 × '+width+' 列','Source range '+height+' rows × '+width+' columns'),
      destination: settings => {
        const area = copied?.axis ? axisPasteArea(selection,selected,copied,settings.mode,settings.transpose)
          : pasteArea(selection,selected,settings.mode,settings.transpose ? width : height,settings.transpose ? height : width);
        const widths = settings.mode==='column-widths';
        const first = sheetColumn(area.start.column)+(widths ? '' : area.start.row);
        const last = sheetColumn(area.end.column)+(widths ? '' : area.end.row);
        return model.message('目标 ','Destination ')+(sheet ? sheet+'!' : '')+(first===last && !widths ? first : first+':'+last);
      },
    });
    if (!settings || !stillSelected()) return;
    await paste(settings.mode,undefined,{...settings,height,width,...optionalField('copied', copied),...optionalField('plain', plain)});
  }

  type PastPaste = { interaction: string; revision: number; range: string; targetCell:string; selection: SheetSelection; copied?: Copy; plain?: string };
  async function paste(mode: SheetPasteMode, past?: PastPaste, special?: PreparedSpecial, keepFormatting=false): Promise<void> {
    const target = model.current();
    const selection = past?.selection ?? model.selection();
    const visibleRange = mode==='visible-values' ? selection?.visibleRange : undefined;
    const selected = selection && sheetRange(visibleRange ?? selection.range);
    if (!target || !selection || !selected) return;
    if ((selection.ranges?.length ?? 1) !== 1 && !visibleRange) throw new Error(selection.visibleRange ? model.message(
      '请使用“仅向可见格粘贴值”保留隐藏内容','Choose “Paste values into visible cells” to preserve hidden content') : model.message(
      '请选择一个单元格或一个连续区域后重试','Select one cell or a continuous range and try again'));
    const address = selected.start;
    const reference = sheetColumn(address.column)+address.row;
    const matchesSelection = () => {
      const current = model.current();
      const active = model.selection();
      return current?.id === target.id && current.revision === target.revision && active?.sheet === selection.sheet
        && active.cell === (past?.targetCell ?? selection.cell) && active.range === (past?.range ?? selection.range)
        && (!past || current.revision===past.revision)
        && (visibleRange ? active.visibleRange===visibleRange && active.ranges?.join(',')===selection.ranges?.join(',')
          : (active.ranges?.length ?? 1) === 1);
    };
    const areaFor = (height: number,width: number) => pasteArea(selection,selected,mode,height,width);
    if(mode==='picture'){
      const available=await navigator.clipboard.read();
      const item=available.find(v=>v.types.includes('image/png'));
      if(!item)throw new Error(model.message('剪贴板中没有图片','No picture on the clipboard'));
      const blob=await item.getType('image/png');
      const bitmap=await createImageBitmap(blob);
      const {width,height}=bitmap;
      bitmap.close();
      const data=new Uint8Array(await blob.arrayBuffer());
      if(!matchesSelection())throw new Error(model.message('目标选区已改变','The destination changed'));
      await model.dispatch({kind:'sheet.addImage',sheetId:selection.sheet,name:model.message('粘贴图片','Pasted picture'),
        mimeType:'image/png',dataBase64:encodeBase64(data),anchor:{kind:'oneCell',from:{...address,rowOffset:0,columnOffset:0},width,height}},
        {sheet:selection.sheet,active:address,start:selected.start,end:selected.end});
      return;
    }
    const chart = !past && !special ? await nativeChart() : undefined;
    if (chart) {
      if (chart.source!==target.id) throw new Error(model.message(
        '可在源工作簿内粘贴可编辑图表','Paste the editable chart within its source workbook'));
      if (mode!=='all') throw new Error(model.message('请选择常规粘贴以保留可编辑图表','Use normal paste to keep the chart editable'));
      if (!sameContents(chart,target)) throw new Error(model.message('工作簿已修改，请重新复制图表','The workbook changed. Copy the chart again.'));
      if (!matchesSelection()) throw new Error(model.message('目标选区已更改，请重新粘贴','The destination changed. Paste again.'));
      const from = sheetAddress(selection.cell) ?? address;
      await model.dispatch({kind:'sheet.copyChart',sourceSheetId:chart.sheet,sheetId:selection.sheet,drawingId:chart.drawingId,
        anchor:{kind:'oneCell',from,width:chart.width,height:chart.height}},
      {sheet:selection.sheet,active:from,start:selected.start,end:selected.end});
      const updated = model.current();
      if (updated?.id===target.id && charts.get(app)===chart) {
        charts.set(app,omitUndefined({...chart,revision:updated.revision,clipboardVersion:updated.clipboardVersion}));
      }
      return;
    }
    const copied = past ? past.copied : special ? special.copied : await nativeSelection();
    let plain = past?.plain ?? special?.plain;
    const transpose = mode==='transpose' || special?.transpose===true;
    const skipBlanks = special?.skipBlanks===true;
    if (!matchesSelection()) throw new Error(model.message('目标选区已更改，请重新粘贴','The destination changed. Paste again.'));
    const write = async (command: SpreadsheetEdit, area: PasteArea) => {
      if (!matchesSelection()) throw new Error(model.message('目标选区已更改，请重新粘贴','The destination changed. Paste again.'));
      const hidden = sheetHiddenDimensions(model.layout(area.sheet),area.start,area.end);
      const hiddenRows = mode === 'column-widths' ? 0 : hidden.rows;
      const hiddenColumns = hidden.columns;
      if (hiddenRows || hiddenColumns) {
        const first = sheetColumn(area.start.column) + area.start.row;
        const last = sheetColumn(area.end.column) + area.end.row;
        const range = mode === 'column-widths' ? sheetColumn(area.start.column) + ':' + sheetColumn(area.end.column)
          : first === last ? first : first+':'+last;
        const approved = await confirmHiddenPaste(app, model.message('粘贴到 '+range,'Paste to '+range),model.message(
          '目标包含 '+hiddenRows+' 个隐藏行、'+hiddenColumns+' 个隐藏列。继续会写入整个区域。',
          'The destination includes '+hiddenRows+' hidden rows and '+hiddenColumns+' hidden columns. Continue to paste into the entire range.'));
        if (!approved || !matchesSelection()) return;
      }
      const modes: PasteChoiceMode[] = copied && !copied.cut && (copied.source===target.id || copied.portable)
        ? copied.axis ? ['all','values','formulas','formats'] : ['all','values','formulas','formats','transpose']
        : plain ? ['values','transpose'] : [];
      const rows = selected.end.row-selected.start.row+1, columns = selected.end.column-selected.start.column+1;
      const transpose = modes.indexOf('transpose');
      if (transpose>=0 && (rows>1 || columns>1) && rows!==columns) modes.splice(transpose,1);
      const selectedMode=mode==='all' ? modes.includes('all')?'all':'values' : modes.find(entry=>entry===mode);
      if (special || modes.length<2 || !selectedMode) {
        await model.dispatch(command,area);
        return;
      }
      const id = past?.interaction ?? crypto.randomUUID();
      const commands = command.kind==='document.batch' ? command.commands : [command];
      await model.dispatch({kind:'document.batch',commands,xlsxInteraction:{id,...(past ? {replace:true} : {})}},area);
      const updated = model.current();
      if (updated?.id!==target.id || updated.revision===target.revision || updated.cursor<target.cursor) return;
      const first = sheetColumn(area.start.column)+area.start.row;
      const last = sheetColumn(area.end.column)+area.end.row;
      const range = first===last ? first : first+':'+last;
      const receipt: PastPaste = {interaction:id,revision:updated.revision,range,targetCell:sheetColumn(area.active.column)+area.active.row,
        selection,...optionalField('copied', copied),...optionalField('plain', plain)};
      model.offerChoice({sheet:area.sheet,range,revision:updated.revision,mode:selectedMode,
        modes,choose:next=>paste(next,receipt)});
    };
    if(mode==='text'&&!copied?.cut){
      const text=await navigator.clipboard.readText();
      if(!text)return;
      const matrix=readDelimited(text);
      const area=areaFor(matrix.length,itemAt(matrix, 0).length);
      await write({kind:'sheet.setRange',sheet:selection.sheet,startCell:reference,values:matrix},area);
      if(copied)finishPaste(copied,target);
      return;
    }
    if(mode==='except-borders'&&!copied?.cut && copied?.source!==target.id){
      if(!copied?.portable)throw new Error(model.message('请先复制单元格区域','Copy a cell range first'));
      const area=areaFor(copied.range.end.row-copied.range.start.row+1,copied.range.end.column-copied.range.start.column+1);
      const destination=reference+':'+sheetColumn(area.end.column)+area.end.row;
      const previous=records(object(await model.exportSource(selection.sheet,destination)).cells);
      const source=object(copied.portable);
      const cells=records(source.cells).map((cell,i)=>({...cell,style:{...object(cell.style),border:object(previous[i]?.style).border??{}}}));
      if(previous.length!==cells.length||!cells.length)throw new Error(model.message('请缩小复制区域','Copy a smaller range'));
      const commands=await model.foreignPaste({mode:'all',sheet:selection.sheet,cell:reference,source:{...source,cells}});
      if(commands.length)await write({kind:'document.batch',commands},area);
      finishPaste(copied,target);return;
    }
    if (copied?.cut) {
      if (copied.source !== target.id || mode !== 'all') throw new Error(model.message(
        '请在同一工作簿内直接粘贴剪切的选区','Use normal paste in the same workbook to move the cut selection'));
      const current = model.current();
      if (current?.id !== target.id || !sameContents(current,copied)) throw new Error(model.message(
        '源选区可能已修改，请重新剪切','The source selection may have changed. Cut it again.'));
      const range = sheetColumn(copied.range.start.column)+copied.range.start.row
        +':'+sheetColumn(copied.range.end.column)+copied.range.end.row;
      await write({kind:'sheet.moveRange',sourceSheetId:copied.sheet,destinationSheetId:selection.sheet,
        range,destinationCell:reference},areaFor(copied.range.end.row-copied.range.start.row+1,copied.range.end.column-copied.range.start.column+1));
      finishPaste(copied, target);
      return;
    }
    if (copied?.source===target.id && ((!past && !sameContents(copied,target)) || model.current()?.revision!==target.revision)) {
      throw new Error(model.message('源选区可能已修改，请重新复制','The source selection may have changed. Copy it again.'));
    }
    if (copied?.axis) {
      if (copied.source!==target.id) throw new Error(model.message('请在源工作簿内粘贴整行列，或复制实际单元格区域。',
        'Paste whole rows or columns in the source workbook, or copy a cell range.'));
      const area = axisPasteArea(selection,selected,copied,mode,transpose);
      if(mode!=='all'&&mode!=='values'&&mode!=='formulas'&&mode!=='formats'&&mode!=='comments'&&mode!=='validation'&&mode!=='column-widths')
        throw new Error(model.message('请选择适用于整行列的粘贴选项。','Choose a valid whole-axis paste option.'));
      const range = sheetColumn(copied.range.start.column)+copied.range.start.row
        +':'+sheetColumn(copied.range.end.column)+copied.range.end.row;
      await write({kind:'sheet.copyRange',sourceSheetId:copied.sheet,destinationSheetId:selection.sheet,range,
        destinationCell:sheetColumn(area.start.column)+area.start.row,paste:mode},area);
      finishPaste(copied,target);
      return;
    }
    if (special?.operation) {
      const copiedValues = copied?.portable ?? portableText(readDelimited(plain??'').map(row=>row.map(plainValue)));
      const {height:rows,width:columns} = special;
      const area = transpose ? areaFor(columns,rows) : areaFor(rows,columns);
      const commands = await model.foreignPaste({mode:'values',sheet:selection.sheet,cell:reference,source:copiedValues,transpose,skipBlanks,
        operation:special.operation});
      if (!commands.length) throw new Error(model.message('目标范围没有可运算的数值','The destination has no values for this operation'));
      await write({kind:'document.batch',commands},area);
      if (copied) finishPaste(copied,target);
      return;
    }
    if (mode === 'visible-values') {
      const portable = copied?.portable;
      const plain = portable ? undefined : await navigator.clipboard.readText();
      if (!portable && !plain) return;
      if (!portable && copied?.source === target.id) throw new RangeError(model.message(
        '原生可见区域粘贴超出可复制的值范围。请缩小源区域。','The copied range is too large for a native visible-cell paste. Select a smaller source range.'));
      const matrix = plain ? readDelimited(plain) : undefined;
      const height = matrix?.length ?? (copied ? copied.range.end.row-copied.range.start.row+1 : 0);
      const width = matrix?.[0]?.length ?? (copied ? copied.range.end.column-copied.range.start.column+1 : 0);
      const axes = sheetAxes(model.layout(selection.sheet));
      const explicit = selected.start.row !== selected.end.row || selected.start.column !== selected.end.column;
      const rows = visibleIndices(axes.rows,selected.start.row,explicit ? selected.end.row : sheetLimits.rows,height+Number(explicit));
      const columns = visibleIndices(axes.columns,selected.start.column,explicit ? selected.end.column : sheetLimits.columns,width+Number(explicit));
      if (rows.length !== height || columns.length !== width) throw new RangeError(model.message(
        '可见格尺寸与剪贴板不符。请选择左上目标格或可见行列数量相同的区域。',
        'The visible cells do not match the clipboard dimensions. Select the top-left cell or a range with matching visible rows and columns.'));
      const blocks = contiguousOffsets(rows).flatMap(row => contiguousOffsets(columns).map(column => ({row,column,
        start:{row:itemAt(rows, row.first),column:itemAt(columns, column.first)},end:{row:itemAt(rows, row.last),column:itemAt(columns, column.last)} })));
      if (blocks.length > 64) throw new RangeError(model.message('可见粘贴含超过 64 个区域，请缩小范围。',
        'The visible paste spans more than 64 areas. Select a smaller range.'));
      const first = itemAt(blocks, 0);
      const commands = matrix ? [] : await model.foreignPaste({mode:'values',sheet:selection.sheet,source:portable,rows,columns,
        cell:sheetColumn(first.start.column)+first.start.row});
      if (matrix) for (const block of blocks) {
        const fields = matrix.slice(block.row.first,block.row.last+1).map(row=>row.slice(block.column.first,block.column.last+1));
        commands.push({kind:'sheet.setRange',sheet:selection.sheet,startCell:sheetColumn(block.start.column)+block.start.row,
          values:await plainValues(model,selection.sheet,block.start,fields)});
      }
      if (!matchesSelection()) throw new Error(model.message('目标选区已更改，请重新粘贴','The destination changed. Paste again.'));
      if (!commands.length) return;
      await model.dispatch(commands.length === 1 ? itemAt(commands, 0) : {kind:'document.batch',commands},{
        sheet:selection.sheet,active:first.start,start:first.start,end:first.end,
        additional:blocks.slice(1).map(({start,end})=>({start,end,sheet:undefined})),
        ...optionalField('visibleRange', visibleRange),
      });
      if (copied) finishPaste(copied,target);
      return;
    }
    const foreign = copied && copied.source !== target.id && copied.portable
      && (mode === 'all' || mode === 'values' || mode === 'formats' || mode === 'formulas' || mode === 'transpose' || mode === 'validation');
    if (foreign) {
      const rows = copied.range.end.row-copied.range.start.row+1, columns = copied.range.end.column-copied.range.start.column+1;
      const area = transpose ? areaFor(columns,rows) : areaFor(rows,columns);
      const commands = await model.foreignPaste({mode,sheet:selection.sheet,cell:reference,source:copied.portable,transpose,skipBlanks});
      if (!matchesSelection()) throw new Error(model.message('目标选区已更改，请重新粘贴','The destination changed. Paste again.'));
      if (commands.length) await write(commands.length===1 ? itemAt(commands, 0) : {kind:'document.batch',commands},area);
      return;
    }
    if (!copied || copied.source !== target.id) {
      if (mode !== 'all' && mode !== 'values' && mode !== 'transpose') {
        throw new Error(model.message('请先复制当前工作簿的选区','Copy a selection from this workbook first'));
      }
      plain ??= await navigator.clipboard.readText();
      if (!plain) return;
      const matrix = readDelimited(plain);
      const fields = transpose ? itemAt(matrix, 0).map((_,column)=>matrix.map(row=>itemAt(row, column))) : matrix;
      const area = areaFor(fields.length,itemAt(fields, 0).length);
      const values = await plainValues(model,selection.sheet,area.start,fields);
      if (skipBlanks) {
        const source = portableText(values);
        const commands = await model.foreignPaste({mode:'values',sheet:selection.sheet,cell:reference,source,skipBlanks});
        if (commands.length) await write({kind:'document.batch',commands},area);
        return;
      }
      if (!matchesSelection()) throw new Error(model.message('目标选区已更改，请重新粘贴','The destination changed. Paste again.'));
      await write({kind:'sheet.setRange',sheet:selection.sheet,startCell:reference,values},area);
      return;
    }
    const { start, end } = copied.range;
    const height = end.row-start.row+1;
    const width = end.column-start.column+1;
    const area = transpose ? areaFor(width,height) : areaFor(height,width);
    const portable=records(object(copied.portable).cells);
    const appendAppearance=(commands:SingleEdit[])=>{
      for (const [index,cell] of portable.entries()) {
        if (!cell.tableStyle) continue;
        const range=sheetColumn(address.column+index%width)+(address.row+Math.floor(index/width));
        commands.push({kind:'sheet.setRangeStyle',sheetId:selection.sheet,range,style:cell.tableStyle});
      }
    };
    if ((mode === 'all' || mode==='comments') && !skipBlanks && !transpose) {
      const range = sheetColumn(start.column)+start.row+':'+sheetColumn(end.column)+end.row;
      const full:SingleEdit[]=[{kind:'sheet.copyRange',sourceSheetId:copied.sheet,destinationSheetId:selection.sheet,
        range,destinationCell:reference,paste:mode}];
      if (keepFormatting) appendAppearance(full);
      await write(full.length===1 ? itemAt(full, 0) : {kind:'document.batch',commands:full},area);
      finishPaste(copied, target);
      return;
    }
    const last = area.end;
    const commands: SingleEdit[] = [];
    if (mode === 'column-widths') {
      if (width > 1_000) throw new RangeError(model.message('粘贴列数过多','Too many columns to paste in one operation'));
      copied.widths.forEach((width,index)=>{
        const column = address.column+index;
        commands.push({kind:'sheet.setColumnProperties',sheetId:selection.sheet,min:column,max:column,width,bestFit:false});
      });
    } else {
      if (height*width > 1_000) throw new RangeError(model.message('原生粘贴区域超过 1000 格','Native paste supports up to 1,000 cells per operation'));
      const sameSheet = copied.sheet === selection.sheet;
      const overlap = sameSheet && address.row <= end.row && last.row >= start.row && address.column <= end.column && last.column >= start.column;
      if (overlap && transpose) throw new Error(model.message(
        '请在与原选区不相交的位置转置粘贴','Choose a nonoverlapping destination for transposed paste'));
      const numeric=mode==='formula-number' || mode==='value-number';
      const except=mode==='except-borders';
      const previous=except ? records(object(await model.exportSource(selection.sheet,
        reference+':'+sheetColumn(area.end.column)+area.end.row)).cells) : [];
      if ((numeric||except) && (portable.length!==height*width || except && previous.length!==portable.length)) {
        throw new Error(model.message('请缩小复制区域','Copy a smaller range'));
      }
      const order = Array.from({length:height*width},(_,index)=>index);
      if (sameSheet && (address.row>start.row || address.row===start.row && address.column>start.column)) order.reverse();
      const sourceCells = skipBlanks ? portable : undefined;
      for (const index of order) {
        const source = sourceCells?.[index];
        if (source && object(source.content).kind==='blank' && !source.formula) continue;
        const row = Math.floor(index/width);
        const column = index%width;
        const sourceCell=sheetColumn(start.column+column)+(start.row+row);
        const destinationCell=sheetColumn(address.column+(transpose?row:column))+(address.row+(transpose?column:row));
        const paste=mode==='transpose'||except?'all':mode==='formula-number'?'formulas':mode==='value-number'?'values':mode;
        const transfer={sourceSheetId:copied.sheet,destinationSheetId:selection.sheet,destinationCell};
        commands.push(mode==='comments' ? {kind:'sheet.copyRange',...transfer,paste:mode,range:sourceCell+':'+sourceCell} :
          {kind:'sheet.copyCell',...transfer,paste:paste==='comments'||paste==='text'?'all':paste,sourceCell});
        if (numeric || except) {
          const style=object(portable[index]?.style);
          const prior=previous[transpose?column*height+row:index];
          commands.push({kind:'sheet.setRangeStyle',sheetId:selection.sheet,range:destinationCell,
            style:except?{...style,border:object(object(prior?.style).border)}:{numberFormat:typeof style.numberFormat==='string'?style.numberFormat:'General'},
            ...(except?{replace:true}:{})});
        }
      }
    }
    if (mode==='formats' && !transpose && !skipBlanks) appendAppearance(commands);
    if (!commands.length) return;
    await write(commands.length===1?itemAt(commands, 0):{kind:'document.batch',commands},area);
    finishPaste(copied, target);
  }
  return {formats,copyPicture,copy: () => copy(),cut: () => copy(true),copyChart,paste:(mode: SheetPasteMode,keep=false)=>paste(mode,undefined,undefined,keep),openSpecial,source,clear};
}

function portableText(values: (string | number | boolean | null)[][]) {
  return {start:{row:1,column:1},height:values.length,width:values[0]?.length??0,dateSystem:'1900',
    cells:values.flatMap((row,r)=>row.map((value,c)=>({row:r+1,column:c+1,style:{},
      content:value===null ? {kind:'blank'} : typeof value==='string'
        ? {kind:'inlineString',value:{kind:'plain',text:value}} : {kind:typeof value,value},
    })))};
}

function visibleIndices(axis: ReturnType<typeof sheetAxes>['rows'], start: number, end: number, count: number): number[] {
  const result: number[] = [];
  for (let index = axis.at(axis.offset(start)); index >= start && index <= end && result.length < count && axis.size(index)>0;) {
    result.push(index);
    const next = axis.at(axis.offset(index+1));
    if (next <= index) break;
    index = next;
  }
  return result;
}

function contiguousOffsets(indices: number[]): {first:number;last:number}[] {
  const groups: {first:number;last:number}[] = [];
  for (const [offset,index] of indices.entries()) {
    const last = groups.at(-1);
    if (last && index === itemAt(indices, last.last)+1) last.last = offset;
    else groups.push({first:offset,last:offset});
  }
  return groups;
}

function confirmHiddenPaste(app: Workbench, title: string, detail: string): Promise<boolean> {
  const panel = element('div','menu sheet-paste-extent');
  panel.setAttribute('role','alertdialog');
  panel.setAttribute('aria-modal','true');
  panel.setAttribute('aria-label',title);
  return new Promise(resolve => {
    let approved = false;
    const cancel = button(app.tr('cancel'),() => app.popups.close(true));
    const confirm = button(app.tr('confirm'),() => { approved = true; app.popups.close(true) },undefined,'primary-button');
    const actions = element('div','sheet-validation-actions');
    actions.append(cancel,confirm);
    panel.append(element('strong','',title),element('p','',detail),actions);
    app.popups.open(new DOMRect(innerWidth/2-162,innerHeight/2-60,0,0),panel,true,true,'bottom',() => resolve(approved));
    cancel.focus();
  });
}

function readDelimited(source: string): string[][] {
  const rows: string[][] = [];
  let current: string[] = [];
  let field = '';
  let quoted = false;
  for (let index=0;index<source.length;index++) {
    const character = source[index];
    if (character === '"' && (quoted || !field)) {
      if (quoted && source[index+1] === '"') { field += '"'; index++ }
      else quoted = !quoted;
    } else if (!quoted && (character === '\t' || character === '\n' || character === '\r')) {
      current.push(field);
      field = '';
      if (character !== '\t') {
        if (character === '\r' && source[index+1] === '\n') index++;
        rows.push(current);
        current = [];
      }
    } else field += character;
  }
  if (current.length || field.length || !rows.length) rows.push([...current,field]);
  const width = rows.reduce((count,row)=>Math.max(count,row.length),0);
  if (rows.length*width>20_000) throw new RangeError('Spreadsheet clipboard range is too large');
  return rows.map(row=>Array.from({length:width},(_,index)=>row[index]??''));
}
async function plainValues(model: Model, sheet: string, start: Range['start'], fields: string[][]) {
  if (!fields.some(row=>row.some(longDigitString))) return fields.map(row=>row.map(plainValue));
  const numeric = await model.numericTargets(sheet,start,fields.length,itemAt(fields, 0).length);
  return fields.map((row,r)=>row.map((value,c)=>longDigitString(value)
    && !numeric.has(sheetColumn(start.column+c)+(start.row+r)) ? value : plainValue(value)));
}

function plainValue(value: string): string | number | boolean | null {
  if (value === '') return null;
  if (/^(?:true|false)$/iu.test(value)) return value.toLowerCase()==='true';
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:e[+-]?\d+)?$/iu.test(value) && Number.isFinite(Number(value))) return Number(value);
  return value;
}
