import { sheetAddress, sheetColumn, sheetLimits, sheetRange } from '@mokrew/document/sheet-layout';
import type { SheetLayout } from '@mokrew/document/sheet-layout';
import type { Fields } from './office-ribbon.js';
import type { SheetSelection } from './office-workbench.js';
import type { Workbench } from './web.js';

export type SheetPasteMode = 'all' | 'values' | 'formulas' | 'formats' | 'validation' | 'column-widths' | 'transpose';
type Range = NonNullable<ReturnType<typeof sheetRange>>;
type Copy = { token: string; source: string; sheet: string; range: Range; revision: number; widths: readonly number[]; cut: boolean; portable?: unknown };
const own = new WeakMap<Workbench, Copy>();
const marker = 'web application/x-mokrew-sheet-selection';

type Model = {
  current: () => { id: string; revision: number } | undefined;
  selection: () => SheetSelection | undefined;
  layout: (sheet: string) => SheetLayout | undefined;
  read: (sheet: string, range: string) => Promise<string>;
  exportSource: (sheet: string, range: string) => Promise<unknown>;
  foreignPaste: (request: Fields) => Promise<Fields[]>;
  dispatch: (command: Fields) => Promise<void>;
  message: (zh: string, en: string) => string;
};

export function createSheetClipboard(app: Workbench, model: Model) {
  async function copy(cut = false): Promise<void> {
    const selection = model.selection();
    const source = model.current();
    const range = selection && sheetRange(selection.range);
    if (!selection || !source || !range || (selection.ranges?.length ?? 1) !== 1) return;
    const [text,portable] = await Promise.all([
      model.read(selection.sheet,selection.range),
      cut ? undefined : model.exportSource(selection.sheet,selection.range).catch(()=>undefined),
    ]);
    if (model.current()?.id !== source.id || model.current()?.revision !== source.revision) throw new Error(model.message(
      '工作簿已修改，请重新选取','The workbook changed. Select the range again.'));
    own.delete(app);
    const layout = model.layout(selection.sheet);
    const widths = Array.from({length: range.end.column - range.start.column + 1},(_, offset) => {
      const column = range.start.column + offset;
      const width = layout?.columns?.find(item=>column >= item.min && column <= item.max)?.width;
      return width ?? layout?.defaultColumnWidth ?? layout?.baseColumnWidth ?? 8.43;
    });
    if (typeof ClipboardItem === 'undefined' || !navigator.clipboard.write) {
      if (cut) throw new Error(model.message('剪切需要应用的原生剪贴板','Cut requires the native worksheet clipboard'));
      await navigator.clipboard.writeText(text);
      return;
    }
    const token = crypto.randomUUID();
    try {
      await navigator.clipboard.write([new ClipboardItem({
        'text/plain': new Blob([text],{type:'text/plain'}),
        [marker]: new Blob([token],{type:'application/x-mokrew-sheet-selection'}),
      })]);
      own.set(app,{token,source:source.id,sheet:selection.sheet,range,revision:source.revision,widths,cut,portable});
    } catch (error) {
      if (cut) throw error;
      await navigator.clipboard.writeText(text);
    }
  }

  async function nativeSelection(): Promise<Copy | undefined> {
    const copy = own.get(app);
    if (!copy || !navigator.clipboard.read) return;
    try {
      const items = await navigator.clipboard.read();
      const item = items.find(item=>item.types.includes(marker));
      if (item && await (await item.getType(marker)).text() === copy.token) return copy;
    } catch { /* External or unavailable typed clipboard falls back to text. */ }
  }

  async function paste(mode: SheetPasteMode): Promise<void> {
    const target = model.current();
    const selection = model.selection();
    const address = selection && sheetAddress(selection.cell);
    if (!target || !selection || !address) return;
    const copied = await nativeSelection();
    if (copied?.cut) {
      if (copied.source !== target.id || mode !== 'all') throw new Error(model.message(
        '请在同一工作簿内直接粘贴剪切的选区','Use normal paste in the same workbook to move the cut selection'));
      const current = model.current();
      if (current?.id !== target.id || current.revision !== copied.revision) throw new Error(model.message(
        '源选区可能已修改，请重新剪切','The source selection may have changed. Cut it again.'));
      const range = sheetColumn(copied.range.start.column)+copied.range.start.row
        +':'+sheetColumn(copied.range.end.column)+copied.range.end.row;
      await model.dispatch({kind:'sheet.moveRange',sourceSheetId:copied.sheet,destinationSheetId:selection.sheet,
        range,destinationCell:selection.cell});
      if (own.get(app) === copied) own.delete(app);
      return;
    }
    const foreign = copied && copied.source !== target.id && copied.portable
      && (mode === 'all' || mode === 'values' || mode === 'formats' || mode === 'formulas' || mode === 'transpose');
    if (foreign) {
      const commands = await model.foreignPaste({mode,sheet:selection.sheet,cell:selection.cell,source:copied.portable});
      if (model.current()?.id !== target.id || model.current()?.revision !== target.revision) throw new Error(
        model.message('工作簿已修改，请重新粘贴','The workbook changed. Paste again.'));
      if (commands.length) await model.dispatch(commands.length===1 ? commands[0]! : {kind:'document.batch',commands});
      return;
    }
    if (!copied || copied.source !== target.id) {
      if (mode !== 'all' && mode !== 'values' && mode !== 'transpose') {
        throw new Error(model.message('请先复制当前工作簿的选区','Copy a selection from this workbook first'));
      }
      const source = await navigator.clipboard.readText();
      if (!source) return;
      const matrix = readDelimited(source);
      let values = matrix.map(row=>row.map(plainValue));
      if (mode === 'transpose') values = values[0]!.map((_, column)=>values.map(row=>row[column] ?? null));
      if (model.current()?.revision !== target.revision) throw new Error(model.message('工作簿已修改，请重新粘贴','The workbook changed. Paste again.'));
      await model.dispatch({kind:'sheet.setRange',sheet:selection.sheet,startCell:selection.cell,values});
      return;
    }
    if (copied.revision !== target.revision || model.current()?.revision !== target.revision) throw new Error(model.message(
      '源选区可能已修改，请重新复制','The source selection may have changed. Copy it again.'));
    const { start, end } = copied.range;
    if (mode === 'all') {
      const range = sheetColumn(start.column)+start.row+':'+sheetColumn(end.column)+end.row;
      await model.dispatch({kind:'sheet.copyRange',sourceSheetId:copied.sheet,destinationSheetId:selection.sheet,
        range,destinationCell:selection.cell});
      if (own.get(app) === copied) own.delete(app);
      return;
    }
    const height = end.row-start.row+1;
    const width = end.column-start.column+1;
    const transpose = mode === 'transpose';
    const last = { row:address.row+(transpose?width:height)-1, column:address.column+(transpose?height:width)-1 };
    if (last.column > sheetLimits.columns || (mode !== 'column-widths' && last.row > sheetLimits.rows)) throw new RangeError(
      model.message('粘贴区域超出工作表边界','The paste area extends beyond the worksheet'));
    const commands: Fields[] = [];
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
      const order = Array.from({length:height*width},(_,index)=>index);
      if (sameSheet && (address.row>start.row || address.row===start.row && address.column>start.column)) order.reverse();
      for (const index of order) {
        const row = Math.floor(index/width);
        const column = index%width;
        commands.push({kind:'sheet.copyCell',sourceSheetId:copied.sheet,destinationSheetId:selection.sheet,
          sourceCell:sheetColumn(start.column+column)+(start.row+row),
          destinationCell:sheetColumn(address.column+(transpose?row:column))+(address.row+(transpose?column:row)),
          paste:transpose?'all':mode});
      }
    }
    await model.dispatch(commands.length===1?commands[0]!:{kind:'document.batch',commands});
    if (own.get(app) === copied) own.delete(app);
  }
  return {copy: () => copy(),cut: () => copy(true),paste};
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
function plainValue(value: string): string | number | boolean | null {
  if (value === '') return null;
  if (/^(?:true|false)$/iu.test(value)) return value.toLowerCase()==='true';
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:e[+-]?\d+)?$/iu.test(value) && Number.isFinite(Number(value))) return Number(value);
  return value;
}
