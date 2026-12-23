import type { CalculationContext, SpreadsheetSnapshot, XlsxWorkbookSheetModel, XlsxWorksheetCellModel } from '../spreadsheet/spreadsheetTypes.js';
import type { XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { containsSubtotal, dataToolContext } from './dataToolsView.js';
import { inPlaceSubtotalSettings, planInPlaceSubtotal } from './inPlaceSubtotal.js';
import { assertXlsxPasteValues } from './foreignClipboard.js';
import { XLSX_CELL_ERROR_CODES } from '../spreadsheet/cellContent.js';
import { subtotalFunction } from '../spreadsheet/subtotalFunctions.js';
import { xlsxFilterEffectRows } from './worksheetFilters.js';
import { formatXlsxCellReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { evaluateNumericAggregate } from '../spreadsheet/formulaCalculation.js';

const maximumCells = 50_000;
const ref = (row: number,column: number) => formatXlsxCellReference({row,column});
const span = (start: string,end: string) => start===end ? start : start+':'+end;
const text = (value: unknown) => ({kind:'text',value});
const blank = () => ({kind:'blank'});
const intersects = (a: XlsxCellRangeReference,b: XlsxCellRangeReference) => a.start.row<=b.end.row && a.end.row>=b.start.row && a.start.column<=b.end.column && a.end.column>=b.start.column;
const occupied = (cell: XlsxWorksheetCellModel) => cell?.formula || cell?.content && (cell.content.kind as string | undefined)!=='blank' || cell?.metadata || cell?.phonetic;
const display = (cell: Record<string, unknown>) => cell.kind==='error' ? cell.code : cell.value ?? null;
const identity = (cell: Record<string, any>) => JSON.stringify([cell.kind,cell.kind==='text' ? cell.value.normalize('NFC').toLocaleLowerCase('und') : display(cell)]);
const qualify = (sheet: XlsxWorkbookSheetModel,cell: string) => "'"+sheet.name.replaceAll("'","''")+"'!"+cell;
const typed = (result: Record<string, unknown>,formula: string) => result.kind === 'text' ? formula
  ? {kind:'formulaString',value:result.value} : {kind:'inlineString',value:{kind:'plain',text:result.value}} : result;

function aggregate(operation: string,values: any[]) {
  if (operation === 'COUNTA') return {kind:'number',value:values.filter(value=>value.kind!=='blank').length};
  if (operation !== 'COUNT') {
    const error=values.find(value=>value.kind==='error');
    if (error) return error;
  }
  return evaluateNumericAggregate(operation,values.filter(value=>value.kind==='number').map(value=>value.value));
}

function destinationFor(ast: SpreadsheetSnapshot,query: Record<string, any>) {
  const sheet=ast.worksheets.get(query.sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error('Destination worksheet is unavailable');
  if (sheet.protection?.sheet) throw new Error('Destination worksheet is protected');
  return {sheet,point:parseXlsxCellReference(query.destination)};
}

function outputPlan(ast: SpreadsheetSnapshot,query: Record<string, any>,matrix: any[],meta: Record<string, any>,inputs: any[],schema: any) {
  const {sheet,point}=destinationFor(ast,query);
  const width=matrix[0]?.fields.length ?? 0;
  const height=matrix.length;
  if (!width || !height || width*height>maximumCells || point.row+height-1>MAX_XLSX_ROW || point.column+width-1>MAX_XLSX_COLUMN) {
    throw new RangeError('Invalid worksheet report output size');
  }
  const destination=span(ref(point.row,point.column),ref(point.row+height-1,point.column+width-1));
  const range=parseXlsxCellRangeReference(destination);
  const participants=inputs.filter(input=>input.sheet.id===sheet.id);
  const blockers: any[]=[];
  if (participants.some(input=>intersects(input.range,range))) blockers.push('The output overlaps a source range');
  for (const [structures,label] of [[sheet.mergedRanges,'merged range'],[sheet.tables,'native table']]) {
    if (structures?.some((item: Record<string, any>)=>intersects(parseXlsxCellRangeReference(item.reference ?? item.range),range))) blockers.push('The output overlaps a '+label);
  }
  for (const table of ast.workbook.advancedData?.pivotTables ?? []) {
    if (table.sourcePart===sheet.partPath && table.location?.reference
        && intersects(parseXlsxCellRangeReference(table.location.reference),range)) blockers.push('The output overlaps a PivotTable');
  }
  const cells=new Map(sheet.cells.map((cell: XlsxWorksheetCellModel)=>[cell.reference,cell]));
  const collisions: any[]=[];
  const rows=matrix.map(({fields,kind}: Record<string, any>,index)=>({
    kind,fields:fields.map(({value=blank(),formula}: Record<string, any>,offset: number)=>{
      const cell=ref(point.row+index,point.column+offset);
      const previous=cells.get(cell) as Record<string, any>;
      if (occupied(previous as XlsxWorksheetCellModel)) collisions.push(cell);
      if (previous?.formulaMembership || previous?.formula && previous.formula.kind!=='normal') {
        if (!blockers.includes('The output overlaps a grouped formula')) blockers.push('The output overlaps a grouped formula');
      }
      return {cell,value:display(value),content:typed(value,formula),formula:formula ? {kind:'normal',text:formula} : undefined};
    }),
  }));
  return {sheet,rows,destination,collisions,blockers,meta,schema};
}

const field = (value: unknown,formula?: string) => ({value,formula});
const item = (kind: string,fields: any[]) => ({kind,fields});
const numberList = (values: any[],width: number) => Array.isArray(values) && values.length && new Set(values).size===values.length
  && values.every(value=>Number.isSafeInteger(value) && value>=1 && value<=width);

function summaryReferences(entries: readonly {row:number}[],column: number) {
  const spans: any[]=[];
  for (const {row} of entries) {
    const previous=spans.at(-1);
    if (previous && previous.end===row-1) previous.end=row;
    else spans.push({start:row,end:row});
  }
  if (spans.length>254) throw new RangeError('Too many non-contiguous ranges for one SUBTOTAL');
  return spans.map(({start,end})=>span(ref(start,column),ref(end,column))).join(',');
}

export function planCategorizedSubtotal(ast: SpreadsheetSnapshot, query: Record<string, any>, formulaEnvironment: CalculationContext) {
  const {name:operation, code:baseCode}=subtotalFunction(query.operation ?? 'SUM');
  const source=dataToolContext(ast,query);
  const {sheet,range,value,width,height}=source;
  if (height<2 || width<2 || width*height>maximumCells) throw new Error('Select a header row and at least one row of category data');
  if (query.excludeHidden!==undefined && typeof query.excludeHidden!=='boolean') throw new TypeError('Invalid excludeHidden flag');
  assertXlsxPasteValues(ast,sheet.id,range,formulaEnvironment);
  const headers=Array.from({length:width},(_,i)=>value(ref(range.start.row,range.start.column+i)));
  const defaultGroup=1;
  const groupColumn=query.groupColumn ?? defaultGroup;
  if (!numberList([groupColumn],width)) throw new Error('The category must be one source column');
  const columns=query.columns ?? Array.from({length:width},(_,i)=>i+1).filter(i=>i!==groupColumn).slice(0,1);
  if (!numberList(columns,width) || columns.includes(groupColumn)) throw new Error('Select at least one different summary column');
  const {point}=destinationFor(ast,query);
  const groups=new Map();
  const details=[];
  let contiguous=true, prior;
  const summaryBelow=sheet.properties?.summaryBelow!==false;
  const excludeHidden=query.excludeHidden===true;
  const code=baseCode+(excludeHidden?100:0);
  for(let row=range.start.row+1;row<=range.end.row;row+=1) {
    const values=headers.map((_,index)=>value(ref(row,range.start.column+index)));
    if (values.every(item=>item.kind==='blank')) continue;
    const valueIdentity=identity(values[groupColumn-1]);
    if (!groups.has(valueIdentity)) groups.set(valueIdentity,{label:display(values[groupColumn-1]),entries:[]});
    const owner=groups.get(valueIdentity);
    if (owner!==prior && owner.entries.length) contiguous=false;
    prior=owner;
    const entry={row,values};
    owner.entries.push(entry);
    details.push(entry);
  }
  if (!groups.size) throw new Error('The selected source contains no detail rows');
  const outputHeight=details.length+groups.size+2;
  if (outputHeight*width>maximumCells || point.row+outputHeight-1>MAX_XLSX_ROW || point.column+width-1>MAX_XLSX_COLUMN)
    throw new RangeError('The subtotal report extends beyond the worksheet or operation size');
  const filtered=xlsxFilterEffectRows(sheet,ast.sharedStrings,undefined,ast.workbook.properties.dateSystem);
  const hidden=new Set(sheet.rows.filter((row: Record<string, unknown>)=>row.hidden).map((row: Record<string, unknown>)=>row.index));
  const hasFilter=[sheet.autoFilter,...sheet.tables.map((table: any[])=>table.filter)].some(filter=>filter?.reference
    && intersects(parseXlsxCellRangeReference(filter.reference),range));
  const nested=new Set();
  for (const {row} of details) for (const column of columns) {
    const address=ref(row,range.start.column+column-1);
    if (containsSubtotal(source.cells.get(address) as XlsxWorksheetCellModel)) nested.add(address);
  }
  // A grouped source can be referenced directly, keeping later filtering and
  // newly populated blanks live. Mixed categories use the existing linked,
  // regrouped output ranges unless visibility or nested totals require source rows.
  const sourceRefs=contiguous || hasFilter || nested.size>0 || excludeHidden ||
    details.some(entry=>filtered.has(entry.row));
  const basis=sourceRefs?'source':'report';
  const totals=(label: string,entries: any[],start: number,end: number)=>headers.map((_,index)=>{
    if (groupColumn===index+1) return field(text(label));
    if (!columns.includes(index+1)) return field(blank());
    const src=range.start.column+index, dest=point.column+index;
    const refs=sourceRefs?summaryReferences(entries,src):span(ref(start,dest),ref(end,dest));
    const values=entries.filter(({row,target})=>{
      const at=sourceRefs?row:target;
      return !filtered.has(at) && !(excludeHidden && hidden.has(at)) && !nested.has(ref(row,src));
    }).map(({values})=>values[index]);
    return field(aggregate(operation,values),'SUBTOTAL('+code+','+refs+')');
  });
  const matrix: any[]=[item('header',headers.map(value=>field(value)))];
  if (!summaryBelow) matrix.push(null);
  for (const {label,entries} of groups.values()) {
    const start=point.row+matrix.length+Number(!summaryBelow);
    const end=start+entries.length-1;
    const lines=entries.map((entry: Record<string, any>,index: number)=>{
      entry.target=start+index;
      return item('detail',entry.values.map((cell: Record<string, any>,i: number)=>field(cell,cell.kind==='blank' ? undefined :
        qualify(sheet,ref(entry.row,range.start.column+i)))));
    });
    const subtotal=item('subtotal',totals((label ?? '(Blank)')+' Total',entries,start,end));
    if (!summaryBelow) matrix.push(subtotal);
    for (const line of lines) matrix.push(line);
    if (summaryBelow) matrix.push(subtotal);
  }
  const grand=item('grand-total',totals('Grand Total',details,point.row+1+Number(!summaryBelow),
    point.row+outputHeight-1-Number(summaryBelow)));
  if (summaryBelow) matrix.push(grand);
  else matrix[1]=grand;
  const plan=outputPlan(ast,query,matrix,{groups:groups.size,operation,summaryBelow,excludeHidden,basis},[source],headers.map(display));
  const levels=new Map(matrix.map(({kind},i)=>[point.row+i,kind==='detail'?2:kind==='subtotal'?1:0]));
  const conflict=sheet.rows.some((row: Record<string, any>)=>levels.has(row.index) && row.outlineLevel && levels.get(row.index)!==row.outlineLevel);
  if (conflict) plan.blockers.push('The output overlaps an existing row outline');
  return {...plan,levels};
}

// The source document service projects a bounded rectangle of typed values.
// Neither filenames nor external formulas are resolved by the target workbook.
function snapshotValue(item: Record<string, any>) {
  const {kind,value,code}=item ?? {};
  if (kind==='blank') return blank();
  if (kind==='error' && XLSX_CELL_ERROR_CODES.includes(code)) return {kind,code};
  if (kind==='number' && Number.isFinite(value) || kind==='boolean' && typeof value==='boolean' ||
      kind==='text' && typeof value==='string' && value.length<=32767) return {kind,value};
  throw new TypeError('Invalid consolidation snapshot value');
}

function capturedSource(from: Record<string, any>) {
  const range=parseXlsxCellRangeReference(from.range);
  const width=range.end.column-range.start.column+1, height=range.end.row-range.start.row+1;
  const {book,name,values}=from.snapshot ?? {};
  if (typeof book!=='string'||!book||typeof name!=='string'||!name||width*height>maximumCells||
      !Array.isArray(values)||values.length!==width*height) throw new TypeError('Invalid consolidation snapshot');
  const cells=new Map();
  for (let i=0;i<values.length;i++)
    cells.set(ref(range.start.row+Math.floor(i/width),range.start.column+i%width),snapshotValue(values[i]));
  const sheet={id:JSON.stringify([book,from.sheetId]),name};
  return {sheet,range,width,height,external:true,value:(address: string)=>cells.get(address)};
}

function sourceFor(ast: SpreadsheetSnapshot,from: Record<string, unknown>,formulaEnvironment: CalculationContext) {
  if (typeof from?.sheetId!=='string' || typeof from.range!=='string') throw new TypeError('Invalid consolidation source');
  if (from.snapshot!==undefined) return capturedSource(from);
  const sheet=ast.workbook.sheets.find(sheet=>sheet.id===from.sheetId) ?? ast.workbook.sheets.find(sheet=>sheet.name===from.sheetId);
  if (!sheet) throw new Error('Unknown source worksheet: '+from.sheetId);
  const context=dataToolContext(ast,{sheetId:sheet.id,range:from.range});
  assertXlsxPasteValues(ast,sheet.id,context.range,formulaEnvironment);
  return context;
}

export function planMultiRangeConsolidation(ast: SpreadsheetSnapshot,query: Record<string, any>,formulaEnvironment: CalculationContext) {
  const {name:operation, consolidation}=subtotalFunction(query.operation ?? 'SUM');
  if (!Array.isArray(query.sources) || query.sources.length<1) throw new Error('Add at least one source range');
  for (const flag of ['useLeftColumn','useTopRow','link']) if (query[flag]!==undefined && typeof query[flag]!=='boolean')
    throw new TypeError('Invalid consolidation option: '+flag);
  const inputs=[];
  let total=0;
  for (const from of query.sources) {
    const source=sourceFor(ast,from,formulaEnvironment);
    total+=source.width*source.height;
    if (total>maximumCells) throw new RangeError('Source ranges contain too many cells');
    inputs.push(source);
  }
  if (new Set(inputs.map(({sheet,range})=>sheet.id+'!'+range.reference)).size!==inputs.length) throw new Error('Source ranges must be distinct');
  const external=inputs.some(source=>(source as Record<string, any>).external);
  if (external && query.link===true) throw new Error('An external snapshot cannot supply live references');
  const linked=!external && query.link!==false;
  const left=query.useLeftColumn===true;
  const top=query.useTopRow===true;
  const rowAxes=new Map();
  const columnAxes=new Map();
  const matching=new Map();
  let corner;
  function indexFor(axes: Map<string, any>,label: Record<string, any>,index: number,useLabel: boolean,source: string) {
    if (useLabel && (label.kind==='blank' || label.kind==='error' || label.kind==='text' && !label.value.trim())) {
      throw new Error('Missing consolidation label at '+source);
    }
    const key=useLabel ? identity(label) : String(index);
    if (!axes.has(key)) axes.set(key,{index:axes.size,label});
    return axes.get(key).index;
  }
  for (const {sheet,range,value,width,height} of inputs) {
    if (width<=Number(left) || height<=Number(top)) throw new Error('Each consolidation range needs at least one value');
    if (linked && left && top) corner??=value(range.startCell);
    const rows=Array.from({length:height-Number(top)},(_,index)=>{
      const row=range.start.row+index+Number(top);
      const at=ref(row,range.start.column);
      return {row,index:indexFor(rowAxes,left ? value(at) : blank(),index,left,qualify(sheet,at))};
    });
    const columns=Array.from({length:width-Number(left)},(_,index)=>{
      const column=range.start.column+index+Number(left);
      const at=ref(range.start.row,column);
      return {column,index:indexFor(columnAxes,top ? value(at) : blank(),index,top,qualify(sheet,at))};
    });
    for (const {row,index:rowIndex} of rows) for (const {column,index:colIndex} of columns) {
      const cell=ref(row,column);
      const key=rowIndex+'!'+colIndex;
      const inputs=matching.get(key) ?? [];
      inputs.push({value:value(cell),source:qualify(sheet,cell)});
      matching.set(key,inputs);
    }
  }
  if ((rowAxes.size+Number(top))*(columnAxes.size+Number(left))>maximumCells) throw new RangeError('The consolidation result contains too many cells');
  const columns=[...columnAxes.values()];
  const matrix=[];
  if (top) matrix.push(item('header',[...(left ? [field(corner ?? blank())] : []),...columns.map(column=>field(column.label))]));
  for (const {index:rowIndex,label} of rowAxes.values()) {
    matrix.push(item('consolidated',[...(left ? [field(label)] : []),...columns.map(({index:colIndex})=>{
      const items=matching.get(rowIndex+'!'+colIndex);
      if (!items?.length) return field(blank());
      if (!linked) return field(aggregate(operation,items.map((item: Record<string, unknown>)=>item.value)));
      const formula=operation+'('+items.map((item: Record<string, unknown>)=>item.source).join(',')+')';
      if (items.length>255 || formula.length>8192) throw new RangeError('Too many references for one consolidation result');
      return field(aggregate(operation,items.map((item: Record<string, unknown>)=>item.value)),formula);
    })]));
  }
  const plan=outputPlan(ast,query,matrix,{sources:inputs.length,operation},inputs,columns.map(({label})=>display(label)));
  if (external) return plan;
  const refs=inputs.map(({sheet,range})=>Object.freeze({sheet:sheet.name,ref:range.reference}));
  const xmlSpace=plan.sheet.dataConsolidate?.xmlSpace;
  const dataConsolidate=Object.freeze({function:consolidation,topLabels:top,startLabels:left,link:linked,
    ...(xmlSpace!==undefined && {xmlSpace}),refs:Object.freeze(refs)});
  return {...plan,dataConsolidate};
}

export function planCleanupPreview(ast: SpreadsheetSnapshot,query: Record<string, any>) {
  const {sheet,cells,range,width,height,value}=dataToolContext(ast,query);
  if (width*height>maximumCells) throw new RangeError('The cleanup preview range contains too many cells');
  if (!Array.isArray(query.rules) || !query.rules.length || query.rules.length>32) throw new Error('Choose at least one cleanup rule');
  const supported=new Set(['trim','collapse-space','remove-controls','upper','lower','replace','convert-number']);
  const columns=query.columns;
  if (columns!==undefined && !numberList(columns,width)) throw new Error('Cleanup columns must belong to the source range');
  const rules=query.rules.map(rule=>{
    if (!supported.has(rule?.kind)) throw new Error('Unknown cleanup rule');
    if (rule.kind==='replace' && (!rule.find || typeof rule.find!=='string' || typeof rule.replace!=='string')) {
      throw new Error('Literal replacement needs text to find');
    }
    return rule;
  });
  const changes=[];
  for(let row=range.start.row+Number(query.hasHeader===true);row<=range.end.row;row+=1) for(let i=0;i<width;i+=1) {
    if (columns && !columns.includes(i+1)) continue;
    const cell=ref(row,range.start.column+i);
    const candidate=value(cell);
    if ((cells.get(cell) as Record<string, any>)?.formula || candidate.kind!=='text') continue;
    let after=candidate.value;
    for (const rule of rules) {
      if (typeof after!=='string') break;
      if (rule.kind==='trim') after=after.trim();
      if (rule.kind==='collapse-space') after=after.replace(/[ \u00a0\t]+/gu,' ');
      if (rule.kind==='remove-controls') after=after.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/gu,'');
      if (rule.kind==='upper') after=after.toLocaleUpperCase('und');
      if (rule.kind==='lower') after=after.toLocaleLowerCase('und');
      if (rule.kind==='replace') after=after.replaceAll(rule.find,()=>rule.replace);
      if (rule.kind==='convert-number' && /^[-+]?(?:\d+\.?\d*|\.\d+)$/u.test(after) && Number.isFinite(Number(after))
          && (rule.preserveLeadingZeros===false || !/^[-+]?0\d/u.test(after))) after=Number(after);
    }
    if (after!==candidate.value) changes.push({cell,before:candidate.value,after,type:typeof after});
  }
  return {sheetId:sheet.id,range:range.reference,changes:changes.slice(0,300),totalChanges:changes.length};
}

export function readXlsxAnalysisTool(ast: SpreadsheetSnapshot,query: Record<string, any>,formulaEnvironment: CalculationContext) {
  if (query.view==='categorizedSubtotal' && query.inPlace===true) {
    if (query.settingsOnly===true) return inPlaceSubtotalSettings(ast,query,formulaEnvironment);
    const plan=planInPlaceSubtotal(ast,query,formulaEnvironment);
    return {...plan.settings,destination:plan.range,groups:plan.groups,changed:plan.commands.length>0};
  }
  if (query.view==='consolidateRanges' && query.captureRange!==undefined) {
    const {sheet,range,width,height,value}=sourceFor(ast,{sheetId:query.sheetId,range:query.captureRange},formulaEnvironment);
    if (width*height>maximumCells) throw new RangeError('Source range contains too many cells');
    const values=Array.from({length:width*height},(_,i)=>snapshotValue(
      value(ref(range.start.row+Math.floor(i/width),range.start.column+i%width))));
    return {name:sheet.name,range:range.reference,values};
  }
  if (query.view==='cleanupPreview') return planCleanupPreview(ast,query);
  const plan=query.view==='categorizedSubtotal' ? planCategorizedSubtotal(ast,query,formulaEnvironment) : planMultiRangeConsolidation(ast,query,formulaEnvironment);
  return {...plan.meta,schema:plan.schema,destination:plan.destination,rowCount:plan.rows.length,collisions:plan.collisions.slice(0,80),
    collisionCount:plan.collisions.length,blockers:plan.blockers,rows:plan.rows.slice(0,150).map(({kind,fields})=>({
      kind,fields:fields.map(({cell,value,formula}: Record<string, any>)=>({cell,value,formula:formula?.text})),
    }))};
}
