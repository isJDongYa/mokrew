// @ts-nocheck
import { dataToolContext } from './dataToolsView.js';
import { formatXlsxCellReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { evaluateNumericAggregate } from '../spreadsheet/formulaCalculation.js';

const operations = new Map([['AVERAGE',1],['COUNT',2],['COUNTA',3],['MAX',4],['MIN',5],['PRODUCT',6],['STDEV',7],
  ['STDEVP',8],['SUM',9],['VAR',10],['VARP',11]]);
const maximumCells = 50_000;
const ref = (row,column) => formatXlsxCellReference({row,column});
const span = (start,end) => start===end ? start : start+':'+end;
const text = value => ({kind:'text',value});
const blank = () => ({kind:'blank'});
const intersects = (a,b) => a.start.row<=b.end.row && a.end.row>=b.start.row && a.start.column<=b.end.column && a.end.column>=b.start.column;
const occupied = cell => cell?.formula || cell?.content && cell.content.kind!=='blank' || cell?.metadata || cell?.phonetic;
const display = cell => cell.kind==='error' ? cell.code : cell.value ?? null;
const identity = cell => JSON.stringify([cell.kind,cell.kind==='text' ? cell.value.normalize('NFC').toLocaleLowerCase('und') : display(cell)]);
const qualify = (sheet,cell) => "'"+sheet.name.replaceAll("'","''")+"'!"+cell;
const typed = (result,formula) => result.kind === 'text' ? formula
  ? {kind:'formulaString',value:result.value} : {kind:'inlineString',value:{kind:'plain',text:result.value}} : result;

const operationName = query => {
  const name = query.operation ?? 'SUM';
  if (!operations.has(name)) throw new Error('Unsupported aggregate function: '+name);
  return name;
};

function aggregate(operation,values) {
  if (operation === 'COUNTA') return {kind:'number',value:values.filter(value=>value.kind!=='blank').length};
  if (operation !== 'COUNT') {
    const error=values.find(value=>value.kind==='error');
    if (error) return error;
  }
  return evaluateNumericAggregate(operation,values.filter(value=>value.kind==='number').map(value=>value.value));
}

function destinationFor(ast,query) {
  const sheet=ast.worksheets.get(query.sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error('Destination worksheet is unavailable');
  if (sheet.protection?.sheet) throw new Error('Destination worksheet is protected');
  return {sheet,point:parseXlsxCellReference(query.destination)};
}

function outputPlan(ast,query,matrix,meta,inputs,schema) {
  const {sheet,point}=destinationFor(ast,query);
  const width=matrix[0]?.fields.length ?? 0;
  const height=matrix.length;
  if (!width || !height || width*height>maximumCells || point.row+height-1>MAX_XLSX_ROW || point.column+width-1>MAX_XLSX_COLUMN) {
    throw new RangeError('Invalid worksheet report output size');
  }
  const destination=span(ref(point.row,point.column),ref(point.row+height-1,point.column+width-1));
  const range=parseXlsxCellRangeReference(destination);
  const participants=inputs.filter(input=>input.sheet.id===sheet.id);
  const blockers=[];
  if (participants.some(input=>intersects(input.range,range))) blockers.push('The output overlaps a source range');
  for (const [structures,label] of [[sheet.mergedRanges,'merged range'],[sheet.tables,'native table']]) {
    if (structures?.some(item=>intersects(parseXlsxCellRangeReference(item.reference ?? item.range),range))) blockers.push('The output overlaps a '+label);
  }
  const cells=new Map(sheet.cells.map(cell=>[cell.reference,cell]));
  const collisions=[];
  const rows=matrix.map(({fields,kind},index)=>({
    kind,fields:fields.map(({value=blank(),formula},offset)=>{
      const cell=ref(point.row+index,point.column+offset);
      const previous=cells.get(cell);
      if (occupied(previous)) collisions.push(cell);
      if (previous?.formulaMembership || previous?.formula && previous.formula.kind!=='normal') {
        if (!blockers.includes('The output overlaps a grouped formula')) blockers.push('The output overlaps a grouped formula');
      }
      return {cell,value:display(value),content:typed(value,formula),formula:formula ? {kind:'normal',text:formula} : undefined};
    }),
  }));
  return {sheet,rows,destination,collisions,blockers,meta,schema};
}

const field = (value,formula) => ({value,formula});
const item = (kind,fields) => ({kind,fields});
const numberList = (values,width) => Array.isArray(values) && values.length && new Set(values).size===values.length
  && values.every(value=>Number.isSafeInteger(value) && value>=1 && value<=width);

export function planCategorizedSubtotal(ast, query) {
  const operation=operationName(query);
  const source=dataToolContext(ast,query);
  const {sheet,range,value,width,height}=source;
  if (height<2 || width<2 || width*height>maximumCells) throw new Error('Select a header row and at least one row of category data');
  const headers=Array.from({length:width},(_,i)=>value(ref(range.start.row,range.start.column+i)));
  const defaultGroup=1;
  const groupColumn=query.groupColumn ?? defaultGroup;
  if (!numberList([groupColumn],width)) throw new Error('The category must be one source column');
  const columns=query.columns ?? Array.from({length:width},(_,i)=>i+1).filter(i=>i!==groupColumn).slice(0,1);
  if (!numberList(columns,width) || columns.includes(groupColumn)) throw new Error('Select at least one different summary column');
  const {point}=destinationFor(ast,query);
  const groups=new Map();
  for(let row=range.start.row+1;row<=range.end.row;row+=1) {
    const values=headers.map((_,index)=>value(ref(row,range.start.column+index)));
    if (values.every(item=>item.kind==='blank')) continue;
    const valueIdentity=identity(values[groupColumn-1]);
    if (!groups.has(valueIdentity)) groups.set(valueIdentity,{label:display(values[groupColumn-1]),entries:[]});
    groups.get(valueIdentity).entries.push({row,values});
  }
  if (!groups.size) throw new Error('The selected source contains no detail rows');
  const matrix=[item('header',headers.map(value=>field(value)))];
  for (const {label,entries} of groups.values()) {
    const start=point.row+matrix.length;
    for (const {row,values} of entries) {
      matrix.push(item('detail',values.map((cell,index)=>field(cell,cell.kind==='blank' ? undefined : qualify(sheet,ref(row,range.start.column+index))))));
    }
    const end=point.row+matrix.length-1;
    if (end>=MAX_XLSX_ROW) throw new RangeError('The subtotal report extends beyond the worksheet');
    matrix.push(item('subtotal',headers.map((_,index)=> {
      if (groupColumn===index+1) return field(text((label ?? '(Blank)')+' Total'));
      if (!columns.includes(index+1)) return field(blank());
      const col=point.column+index;
      return field(aggregate(operation,entries.map(({values})=>values[index])),
        'SUBTOTAL('+operations.get(operation)+','+span(ref(start,col),ref(end,col))+')');
    })));
  }
  matrix.push(item('grand-total',headers.map((_,index)=>{
    if (groupColumn===index+1) return field(text('Grand Total'));
    if (!columns.includes(index+1)) return field(blank());
    const col=point.column+index;
    return field(aggregate(operation,[...groups.values()].flatMap(({entries})=>entries.map(({values})=>values[index]))),
      'SUBTOTAL('+operations.get(operation)+','+span(ref(point.row+1,col),ref(point.row+matrix.length-1,col))+')');
  })));
  return outputPlan(ast,query,matrix,{groups:groups.size,operation},[source],headers.map(display));
}

function sourceFor(ast,from) {
  const sheet=ast.workbook.sheets.find(sheet=>sheet.id===from.sheetId || sheet.name===from.sheetId);
  if (!sheet) throw new Error('Unknown source worksheet: '+from.sheetId);
  return dataToolContext(ast,{sheetId:sheet.id,range:from.range});
}

export function planMultiRangeConsolidation(ast,query) {
  const operation=operationName(query);
  if (!Array.isArray(query.sources) || query.sources.length<2) throw new Error('Add two or more source ranges');
  const inputs=query.sources.map(source=>sourceFor(ast,source));
  if (new Set(inputs.map(({sheet,range})=>sheet.id+'!'+range.reference)).size!==inputs.length) throw new Error('Source ranges must be distinct');
  if (inputs.reduce((sum,{width,height})=>sum+width*height,0)>maximumCells) throw new RangeError('Source ranges contain too many cells');
  const left=query.useLeftColumn===true;
  const top=query.useTopRow===true;
  const rowAxes=new Map();
  const columnAxes=new Map();
  const matching=new Map();
  let corner;
  function indexFor(axes,label,index,useLabel,source) {
    if (useLabel && (label.kind==='blank' || label.kind==='error' || label.kind==='text' && !label.value.trim())) {
      throw new Error('Missing consolidation label at '+source);
    }
    const key=useLabel ? identity(label) : String(index);
    if (!axes.has(key)) axes.set(key,{index:axes.size,label});
    return axes.get(key).index;
  }
  for (const {sheet,range,value,width,height} of inputs) {
    if (width<=Number(left) || height<=Number(top)) throw new Error('Each consolidation range needs at least one value');
    if (left && top) corner??=value(range.startCell);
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
      const formula=operation+'('+items.map(item=>item.source).join(',')+')';
      if (items.length>255 || formula.length>8192) throw new RangeError('Too many references for one consolidation result');
      return field(aggregate(operation,items.map(item=>item.value)),formula);
    })]));
  }
  return outputPlan(ast,query,matrix,{sources:inputs.length,operation},inputs,columns.map(({label})=>display(label)));
}

export function planCleanupPreview(ast,query) {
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
    if (cells.get(cell)?.formula || candidate.kind!=='text') continue;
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

export function readXlsxAnalysisTool(ast,query) {
  if (query.view==='cleanupPreview') return planCleanupPreview(ast,query);
  const plan=query.view==='categorizedSubtotal' ? planCategorizedSubtotal(ast,query) : planMultiRangeConsolidation(ast,query);
  return {...plan.meta,schema:plan.schema,destination:plan.destination,rowCount:plan.rows.length,collisions:plan.collisions.slice(0,80),
    collisionCount:plan.collisions.length,blockers:plan.blockers,rows:plan.rows.slice(0,150).map(({kind,fields})=>({
      kind,fields:fields.map(({cell,value,formula})=>({cell,value,formula:formula?.text})),
    }))};
}
