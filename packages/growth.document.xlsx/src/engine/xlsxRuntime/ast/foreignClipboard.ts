import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetAddress, sheetColumn, sheetLimits, sheetRange } from '@mokrew/document/sheet-layout';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { resolveXlsxStyle } from '../spreadsheet/styles.js';
import { xlsxDateTimeToSerial } from '../spreadsheet/dateSerial.js';

type DateSystem = '1900' | '1904';
type Address = { row: number; column: number };
type Content = DocumentFields & { kind: string; index?: number; value?: unknown };
type SemanticCell = Address & { reference: string; content?: Content; formula?: { kind: string; text?: string } };
type Presentation = { effectiveStyleIndex?: number; resolvedStyle?: DocumentFields; displayValue?: unknown;
  temporal?: { kind?: string; value?: DocumentFields } };
type Worksheet = { opaqueSource?: boolean; cells: SemanticCell[]; cellPresentations: ReadonlyMap<string,Presentation>;
  rows: { index: number; styleIndex?: number; customFormat?: boolean }[]; columnRanges: { min:number; max:number; styleIndex?:number }[] };
type Workbook = { worksheets: ReadonlyMap<string,Worksheet>; workbook: { properties: { dateSystem: DateSystem } };
  textResources?: { styles?: unknown; theme?: unknown }; sharedStrings: readonly unknown[] };
type TransferCell = Address & { content: Content; formula?: string; style: DocumentFields; date?: DocumentFields; display?: string };
type Transfer = { start: Address; height: number; width: number; dateSystem: DateSystem; cells: TransferCell[] };

const maximumCells = 500;
const reference = (row:number,column:number) => sheetColumn(column)+row;

function object(value: unknown): DocumentFields {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as DocumentFields : {};
}

function rgb(color: unknown): DocumentFields | undefined {
  const value = object(color).rgb;
  if (typeof value === 'string' && /^[0-9a-f]{8}$/iu.test(value)) return {kind:'rgb',rgb:value};
}

export function xlsxPortableCellStyle(resolved: DocumentFields): DocumentFields {
  const font=object(resolved.font),fill=object(resolved.fill),border=object(resolved.border);
  const stops = Array.isArray(fill.stops) ? fill.stops.map(value=>{
    const stop=object(value);
    return {position:stop.position,color:rgb(stop.color)};
  }) : undefined;
  const sides = ['left','right','top','bottom','diagonal','vertical','horizontal','start','end'];
  const edges = Object.fromEntries(sides.flatMap(side=>{
    const edge = object(border[side]);
    return Object.keys(edge).length ? [[side,{...edge,color:rgb(edge.color)}]] : [];
  }));
  return {
    numberFormat: object(resolved.numberFormat).code ?? 'General',
    font: {...font,scheme:'none',color:rgb(font.color)},
    fill: {...fill,foreground:rgb(fill.foreground),background:rgb(fill.background),...(stops?{stops}:{})},
    border: {...border,...edges},
    alignment: object(resolved.alignment),
    protection: object(resolved.protection),
    quotePrefix: Boolean(resolved.quotePrefix), pivotButton:Boolean(resolved.pivotButton),
  };
}

export function readForeignClipboardSource(ast: Workbook, request: DocumentFields): Transfer | undefined {
  const sheet = typeof request.sheet === 'string' ? ast.worksheets.get(request.sheet) : undefined;
  const range = typeof request.range === 'string' ? sheetRange(request.range) : undefined;
  if (!sheet || sheet.opaqueSource || !range || range.sheet !== undefined) throw new RangeError('The copied worksheet range is unavailable');
  const {start,end}=range;
  const height=end.row-start.row+1,width=end.column-start.column+1;
  if (height*width>maximumCells) return;
  const source = new Map(sheet.cells.filter(cell=>cell.row>=start.row && cell.row<=end.row&&cell.column>=start.column&&cell.column<=end.column)
    .map(cell=>[cell.reference,cell]));
  const rowFormats = new Map(sheet.rows.filter(row=>row.customFormat&&row.styleIndex!==undefined).map(row=>[row.index,row.styleIndex]));
  const cells: TransferCell[]=[];
  for(let row=start.row;row<=end.row;row++) for(let column=start.column;column<=end.column;column++){
    const id=reference(row,column);
    const sourceCell=source.get(id);
    const paint=sheet.cellPresentations.get(id);
    const defaultStyle=()=>resolveXlsxStyle(ast.textResources?.styles,ast.textResources?.theme,rowFormats.get(row)
      ?? sheet.columnRanges.find(group=>column>=group.min && column<=group.max)?.styleIndex ?? 0);
    const native=sourceCell?.content;
    let content: Content = native ?? {kind:'blank'};
    if (native?.kind==='sharedString') {
      const value = ast.sharedStrings[native.index ?? -1];
      content=value ? {kind:'inlineString',value} : {kind:'blank'};
    }
    const date=paint?.temporal?.kind==='calendar' || paint?.temporal?.kind==='excel1900LeapDay' ? paint.temporal.value : undefined;
    const display=typeof paint?.displayValue==='string' ? paint.displayValue : undefined;
    cells.push({row,column,content,style:xlsxPortableCellStyle(paint?.resolvedStyle ?? defaultStyle()),
      ...(sourceCell?.formula?.kind==='normal' && sourceCell.formula.text ? {formula:sourceCell.formula.text} : {}),
      ...(date?{date}:{}),...(display?{display}:{})});
  }
  return {start,width,height,cells,dateSystem:ast.workbook.properties.dateSystem};
}

export function planForeignClipboardPaste(dateSystem: DateSystem,request: DocumentFields) {
  const {mode}=request;
  if (!['all','values','formulas','formats','transpose'].includes(String(mode))) throw new RangeError('Invalid cross-workbook paste mode');
  const target=typeof request.cell==='string' ? sheetAddress(request.cell):undefined;
  const sheet=request.sheet;
  const copied=request.source as Transfer | undefined;
  if (!target || typeof sheet!=='string' || !copied || !copied.start || !Array.isArray(copied.cells)
    || [copied.height,copied.width,copied.start.row,copied.start.column].some(value=>!Number.isSafeInteger(value)||value<1)
    || copied.width*copied.height>maximumCells || copied.cells.length!==copied.width*copied.height
    || !['1900','1904'].includes(copied.dateSystem)) throw new RangeError('Invalid cross-workbook clipboard range');
  const transpose=mode==='transpose';
  if (target.row+(transpose?copied.width:copied.height)-1>sheetLimits.rows
    || target.column+(transpose?copied.height:copied.width)-1>sheetLimits.columns) throw new RangeError('The pasted range exceeds worksheet bounds');
  const values=mode!=='formats';
  const format=mode==='all'||mode==='formats'||transpose;
  const formulas=mode==='all'||mode==='formulas'||transpose;
  const commands:DocumentFields[]=[];
  for (const [index,cell] of copied.cells.entries()){
    const rowOffset=Math.floor(index/copied.width),columnOffset=index%copied.width;
    if(!cell||cell.row!==copied.start.row+rowOffset||cell.column!==copied.start.column+columnOffset
      || !cell.content||typeof cell.content.kind!=='string'||!cell.style||typeof cell.style!=='object') throw new RangeError('Invalid native clipboard cell');
    const row=target.row+(transpose?columnOffset:rowOffset);
    const column=target.column+(transpose?rowOffset:columnOffset);
    const ref=reference(row,column);
    if(values){
      let content=cell.content;
      if(cell.date&&copied.dateSystem!==dateSystem){
        try {content={kind:'number',value:xlsxDateTimeToSerial(cell.date,dateSystem)}}
        catch {
          if(!cell.display) throw new RangeError('Clipboard date is outside the target workbook calendar');
          content={kind:'inlineString',value:{kind:'plain',text:cell.display}};
        }
      }
      const formula=typeof cell.formula==='string'&&formulas
        ? {kind:'normal',text:translateXlsxFormulaA1References(cell.formula,row-cell.row,column-cell.column)} : undefined;
      if(content.kind==='formulaString'&&!formula) content={kind:'inlineString',value:{kind:'plain',text:String(content.value??'')}};
      commands.push({kind:'sheet.setTypedCell',sheetId:sheet,cell:ref,content,...(formula?{formula}:{})});
    }
    if(format) commands.push({kind:'sheet.setRangeStyle',sheetId:sheet,range:ref,style:cell.style,replace:true});
  }
  return {commands};
}
