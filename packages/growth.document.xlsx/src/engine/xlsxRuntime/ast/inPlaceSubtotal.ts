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
import { itemAt } from '@mokrew/contracts/field-values';
import type { CalculationContext, SpreadsheetDataToolView, XlsxPageBreakEdit, ToolCell } from '../spreadsheet/spreadsheetTypes.js';
import type { FormulaValue } from '../spreadsheet/calculationTypes.js';
import type { SubtotalQuery } from './analysisTools.js';
import { isList } from '../spreadsheet/array.js';
import { subtotalFunction, subtotalFunctions } from '../spreadsheet/subtotalFunctions.js';
import { dataToolContext } from './dataToolsView.js';
import { assertXlsxPasteValues } from './foreignClipboard.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW } from '../spreadsheet/cellReference.js';
import { projectXlsxWorksheetOutline } from '../spreadsheet/worksheetOutline.js';

type Source = ReturnType<typeof dataToolContext>;
type Detail = {row:number;level:number;target:number;summary?:boolean;grand?:boolean;first?:number;last?:number;fresh?:false};
type Section = {first:Detail;last:Detail;label:ReturnType<typeof display>;identity:string};
type Total = {first:Detail;last:Detail;level:number;grand?:boolean;fresh:true;label?:ReturnType<typeof display>;summary?:false};
type Actions = {
  setOutline:{action:'expand';axis:'row';first:number;last:number;level:number};
  setPrintSettings:{rowBreaks:readonly XlsxPageBreakEdit[]|null};
  deleteRows:{startRow:number;count:number};insertColumns:{beforeColumn:number;count:number};
  setProperties:{summaryBelow:boolean};insertRows:{beforeRow:number;count:number};
  setRowProperties:{row:number;outlineLevel:number|null};
  setRangeStyle:{range:string;additionalRanges:string[];style:{font:{bold:true}}};
  setViewState:{workbookViewId:number;selections:{ranges:string[];activeCell:string}[]};
};
type SubtotalCommand =
  | { [K in keyof Actions]: {kind:`sheet.${K}`;sheetId:string}&Actions[K] }[keyof Actions]
  | {kind:'sheet.copyRange';sourceSheetId:string;destinationSheetId:string;range:string;destinationCell:string;paste:'formats'}
  | {kind:'sheet.setCell';sheet:string;cell:string;value:string|null;formula?:{kind:'normal';text:string}};

const ref = (row: number,column: number) => formatXlsxCellReference({row,column});
const area = (row: number,column: number,last: number,right: number) => row===last && column===right ? ref(row,column) : ref(row,column)+':'+ref(last,right);
const metadata = (cell: ToolCell | undefined) => cell?.metadata || cell?.phonetic || cell?.cellMetadataIndex!=null || cell?.valueMetadataIndex!=null;
const occupied = (cell: ToolCell|undefined) => cell?.formula || metadata(cell) || cell?.content;
const display = (cell: FormulaValue) => cell.kind==='error' ? cell.code : cell.value ?? '';
const key = (cell: FormulaValue) => JSON.stringify([cell.kind,cell.kind==='text' ? cell.value.normalize('NFC').toLowerCase() : display(cell)]);
const labels = {
  SUM:['汇总','总计','Total'], COUNTA:['计数','总计数','Count'], AVERAGE:['平均值','总平均值','Average'],
  MAX:['最大值','总最大值','Max'], MIN:['最小值','总最小值','Min'], PRODUCT:['乘积','总乘积','Product'],
  COUNT:['计数值','总计数值','Count Numbers'], STDEV:['标准偏差','总标准偏差','StdDev'],
  STDEVP:['总体标准偏差','总总体标准偏差','StdDevp'], VAR:['方差','总方差','Var'], VARP:['总体方差','总总体方差','Varp'],
} as const;
const budget=50_000;
const conflict=()=>new Error('选区有其他分级、汇总或已编辑的汇总行。请先选中完整数据区域，并保留原汇总公式与标签。');

// A single active cell expands to the contiguous region. Explicit selections
// are exact, including blank headers or blank cells at the edges.
function region(source: Source) {
  const {range,cells}=source;
  if (source.width!==1 || source.height!==1 || !occupied(cells.get(range.startCell))) return range.reference;
  let top=range.start.row, left=range.start.column, bottom=top, right=left;
  const rowFilled=(row: number)=>{
    for (let column=left;column<=right;column++) if (occupied(cells.get(ref(row,column)))) return true;
    return undefined;
  };
  const columnFilled=(column: number)=>{
    for (let row=top;row<=bottom;row++) if (occupied(cells.get(ref(row,column)))) return true;
    return undefined;
  };
  for(;;) {
    if ((bottom-top+1)*(right-left+1)>budget) throw RangeError('分类汇总区域过大，请缩小选区。');
    if (left>1 && columnFilled(left-1)) left--;
    else if (right<MAX_XLSX_COLUMN && columnFilled(right+1)) right++;
    else if (top>1 && rowFilled(top-1)) top--;
    else if (bottom<MAX_XLSX_ROW && rowFilled(bottom+1)) bottom++;
    else return area(top,left,bottom,right);
  }
}

function sourceFor(ast: SpreadsheetDataToolView,query: SubtotalQuery,environment: CalculationContext) {
  let source=dataToolContext(ast,query);
  const range=region(source);
  if (range!==source.range.reference) source=dataToolContext(ast,{...query,range});
  const {sheet,width,height,value}=source;
  if (width*height>budget) throw RangeError('分类汇总区域过大，请缩小选区。');
  if (sheet.protection?.sheet) throw Error('工作表受保护，无法分类汇总。');
  assertXlsxPasteValues(ast,sheet.id,source.range,environment);
  const {start,end}=source.range;
  const schema=Array.from({length:width},(_,i)=>display(value(ref(start.row,start.column+i))));
  const below=sheet.properties?.summaryBelow!==false;
  const settings={range,schema,summaryBelow:below,hasSubtotals:sheet.rows.some((r)=>r.index>start.row && r.index<=end.row && r.outlineLevel)};
  return {source,settings};
}

// Totals are native workbook rows. Recognize them from the stored outline,
// label and single-column SUBTOTAL formulas after reopening, never from hidden
// app state. A partial selection or an edited summary must not drop user data.
function readRows(source: Source,below: boolean) {
  const {sheet,range:{start,end},value}=source;
  const rows=new Map(sheet.rows.map((r)=>[r.index,r]));
  const level=(row: number)=>rows.get(row)?.outlineLevel ?? 0;
  const columns=new Map<number,ToolCell[]>();
  for(const cell of sheet.cells) {
    if (cell.row<=start.row || cell.row>end.row || !occupied(cell)) continue;
    const list=columns.get(cell.row) ?? [];
    list.push(cell);
    columns.set(cell.row,list);
  }
  const detail:Detail[]=[], summaries:Detail[]=[], all:Detail[]=[];
  let depth=0;
  for(let row=start.row+1;row<=end.row;row++) {
    const data=columns.get(row)??[];
    const fields=data.filter((c)=>c.column>=start.column && c.column<=end.column);
    const formulas=fields.filter((c)=>/^SUBTOTAL\s*\(/iu.test(c.formula?.text ?? ''));
    const record:Detail={row,level:level(row),target:row};
    all.push(record);
    if(!formulas.length) {
      depth=Math.max(depth,record.level);
      detail.push(record);
      continue;
    }
    const label=fields.find((c)=>!c.formula);
    if (!label || formulas.length+1!==fields.length || fields.length!==data.length ||
        data.some((c)=>metadata(c)||c.formulaMembership)) throw conflict();
    const title=display(value(label.reference));
    let code: number | undefined;
    for(const cell of formulas) {
      const match=/^SUBTOTAL\((\d+),([A-Z]+)(\d+)(?::\2(\d+))?\)$/iu.exec(cell.formula?.text??'');
      if (!match || match[2]?.toUpperCase()!==cell.reference.replace(/\d+$/u,'') ||
          code!==undefined && code!==Number(match[1])) throw conflict();
      code=Number(match[1]);
      const first=Number(match[3]),last=Number(match[4]??match[3]);
      if (first>last || first<=start.row || last>end.row || (below ? last>=row : first<=row)) throw conflict();
      if (record.first && (record.first!==first || record.last!==last)) throw conflict();
      Object.assign(record,{first,last});
    }
    const average=code!==undefined?subtotalFunctions[code-1]:undefined;
    const names=average&&labels[average.name];
    if (!names || typeof title!=='string') throw conflict();
    record.grand=record.level===0;
    if(record.grand ? title!==names[1] && title!=='Grand '+names[2] :
      !title.endsWith(' '+names[0]) && !title.endsWith(' '+names[2])) throw conflict();
    record.summary=true;
    summaries.push(record);
  }
  const grands=summaries.filter(r=>r.grand);
  if(!detail.length || !detail.some(r=>columns.get(r.row)?.some((c)=>c.column>=start.column && c.column<=end.column))) {
    throw Error('请选择包含标题和明细行的区域。');
  }
  if (depth || summaries.length) {
    if (!grands.length || !summaries.some(r=>!r.grand) || depth!==grands.length+1 ||
        detail.some(r=>r.level!==depth) || summaries.some(r=>r.level>=depth) ||
        grands.some((r,i)=>r.row!==(below?end.row-grands.length+1:start.row+1)+i ||
          r.first===undefined||r.last===undefined||r.first>itemAt(detail, 0).row || r.last<itemAt(detail,detail.length-1).row)) throw conflict();
  }
  return {all,detail,summaries,grands};
}

export function inPlaceSubtotalSettings(ast: SpreadsheetDataToolView,query: SubtotalQuery,environment: CalculationContext) {
  return sourceFor(ast,query,environment).settings;
}

export function planInPlaceSubtotal(ast: SpreadsheetDataToolView,query: SubtotalQuery,environment: CalculationContext) {
  for (const flag of ['replace','pageBreaks','summaryBelow','remove'] as const) if (query[flag]!==undefined && typeof query[flag]!=='boolean')
    throw TypeError('Invalid subtotal option: '+flag);
  if (query.destination!==undefined || query.allowOverwrite!==undefined || query.excludeHidden!==undefined)
    throw TypeError('A separate destination is not valid for in-place subtotals');
  const {source,settings}=sourceFor(ast,query,environment);
  const {sheet,range:{start,end},width,height,value}=source;
  const intersect=(reference: string)=>{
    const range=parseXlsxCellRangeReference(reference);
    return range.start.row<=end.row && range.end.row>=start.row && range.start.column<=end.column && range.end.column>=start.column;
  };
  if (height<2) throw Error('请选择包含标题和明细行的区域。');
  if (sheet.tables.some((t)=>intersect(t.range)) || sheet.mergedRanges.some((m)=>intersect(m.reference)) ||
      sheet.autoFilter?.reference && intersect(sheet.autoFilter.reference) ||
      ast.workbook.advancedData?.pivotTables?.some((t)=>t.sourcePart===sheet.partPath && t.location?.reference && intersect(t.location.reference)) ||
      sheet.cells.some((c: ToolCell)=>c.row>=start.row && c.row<=end.row && (c.formulaMembership || c.formula && c.formula.kind!=='normal')))
    throw Error('分类汇总需要不含合并单元格、筛选、表格、透视表或成组公式的普通区域。');
  const {all,detail,summaries,grands}=readRows(source,settings.summaryBelow);
  const remove=query.remove===true;
  const keep=!remove && query.replace===false && summaries.length>0;
  const below=keep||remove ? settings.summaryBelow : query.summaryBelow??settings.summaryBelow;
  const {name:operation, code}=subtotalFunction(query.operation ?? 'SUM');
  const group=query.groupColumn??1, fields=query.columns??[width];
  const valid=(i: number)=>Number.isSafeInteger(i)&&i>=1&&i<=width;
  if(!remove && (!valid(group)||!isList(fields)||!fields.length||!fields.every(valid)||new Set(fields).size!==fields.length))
    throw Error('请选择分类字段和至少一项汇总列。');
  if (keep && grands.length>=6) throw Error('工作表最多允许七级分级显示。');
  const sheetId=sheet.id, commands: SubtotalCommand[]=[];
  const noEdit={commands,range:settings.range,groups:0,settings};
  if(remove && !summaries.length)return noEdit;
  if (!keep && summaries.length) {
    // A row deletion affects the entire width, including otherwise empty
    // cells hosting a note, drawing, hyperlink, merged area or a table.
    const deleted=new Set(summaries.map(r=>r.row));
    const touches=(first: number,last=first)=>first===last ? deleted.has(first) : summaries.some(r=>r.row>=first && r.row<=last);
    for (const objects of [sheet.comments,sheet.reviewConversations,sheet.hyperlinks,sheet.tables,sheet.mergedRanges]) {
      for (const object of objects??[]) {
        const reference='reference' in object ? object.reference : 'range' in object ? object.range : undefined;
        if (!reference) throw conflict();
        const bounds=parseXlsxCellRangeReference(reference);
        if (touches(bounds.start.row,bounds.end.row)) throw conflict();
      }
    }
    for (const shape of sheet.drawings??[]) {
      const from='from' in shape.anchor?shape.anchor.from:undefined;
      const to='to' in shape.anchor?shape.anchor.to:undefined;
      if (from && touches(from.row,to?.row??from.row)) throw conflict();
    }
  }
  const insertLabel=!remove && fields.includes(group);
  const index=(i: number)=>start.column+i-1;
  const left=index(group),right=end.column+Number(insertLabel);
  if (right>MAX_XLSX_COLUMN) throw RangeError('新增标签列将超出工作表边界。');
  const selected=fields.map((i)=>index(i)+Number(insertLabel && i>=group));
  const before=keep ? all : detail;
  const segments:Section[]=[];
  if(!remove) for(const row of detail){
    const grouping=value(ref(row.row,left));
    const identity=key(grouping), prev=segments.at(-1);
    if (!prev || identity!==prev.identity || keep && prev.last.row+1!==row.row) {
      segments.push({identity,first:row,last:row,label:display(grouping)});
    } else prev.last=row;
  }
  const resultEnd=start.row+before.length+(remove?0:segments.length+1);
  const resultRange=area(start.row,start.column,resultEnd,right);
  if (resultEnd>MAX_XLSX_ROW || (resultEnd-start.row+1)*(right-start.column+1)>budget)
    throw RangeError('分类汇总结果超出工作表或可处理范围。');

  // Do not leave hidden detail rows behind when removing a collapsed report.
  for (const g of projectXlsxWorksheetOutline(sheet)) if (g.axis==='row' && g.last>start.row && g.first<=end.row) {
    if (g.first<=start.row || g.last>end.row || g.summary<=start.row || g.summary>end.row) throw conflict();
    if (g.collapsed) commands.push({kind:'sheet.setOutline',sheetId,action:'expand',axis:'row',first:g.first,last:g.last,level:g.level});
  }
  const breaks=sheet.rowBreaks?.breaks??[];
  const boundaries=new Set(summaries.map(s=>settings.summaryBelow ? s.row : s.row-1));
  boundaries.add(end.row);
  const oldBreaks=breaks.filter(b=>b.manual && b.min===0 && b.max===16383 && summaries.length && boundaries.has(b.position));
  const retained=breaks.filter(b=>!oldBreaks.includes(b));
  const asBreak=(b:typeof breaks[number])=>({id:b.position,min:b.min,max:b.max,manual:b.manual,pivotCreated:b.pivotCreated});
  // Let the ordinary axis rewriter move unrelated breaks and all dependent
  // references. Only the breaks at former subtotal boundaries are retired.
  if(oldBreaks.length) commands.push({kind:'sheet.setPrintSettings',sheetId,rowBreaks:retained.length?retained.map(asBreak):null});
  if(!keep) for(let i=summaries.length-1;i>=0;i--){
    let first=itemAt(summaries, i).row,last=first;
    while(i>0 && itemAt(summaries, i-1).row===first-1)first=itemAt(summaries, --i).row;
    commands.push({kind:'sheet.deleteRows',sheetId,startRow:first,count:last-first+1});
  }
  if(insertLabel) commands.push({kind:'sheet.insertColumns',sheetId,beforeColumn:left,count:1});
  if (!remove && below!==settings.summaryBelow) commands.push({kind:'sheet.setProperties',sheetId,summaryBelow:below});

  // Preserve input order. Equal keys separated by another key belong to
  // distinct runs. Additional summaries are adjacent to the same details.
  const byBoundary=new Map(segments.map(s=>[below?s.last:s.first,s]));
  const out:(Detail | Total & {target:number})[]=[], fresh:(Total & {target:number})[]=[];
  const emit=(item:Detail|Total)=>{
    const target=start.row+1+out.length;
    if (item.fresh) {
      const total={...item,target};
      fresh.push(total);
      out.push(total);
    } else {
      item.target=target;
      out.push(item);
    }
  };
  const grand:Total={fresh:true,grand:true,level:0,first:itemAt(detail, 0),last:itemAt(detail,detail.length-1)};
  const depth=remove?0:keep?grands.length+2:2;
  for(const row of before){
    const segment=byBoundary.get(row);
    const total:Total|undefined=segment && {...segment,level:1,fresh:true};
    if (!remove && !below && row===before[grands.length*Number(keep)]) emit(grand);
    if (total && !below) emit(total);
    if(!row.summary)row.level=depth;
    emit(row);
    if (total && below) emit(total);
    if (!remove && below && row===before[before.length-1-grands.length*Number(keep)]) emit(grand);
  }
  for(let i=0;i<fresh.length;i++){
    const beforeRow=itemAt(fresh, i).target;
    let count=1;
    while (fresh[i+1]?.target===beforeRow+count) {count++;i++}
    commands.push({kind:'sheet.insertRows',sheetId,beforeRow,count});
  }
  for(const row of out) if (!row.summary) commands.push({kind:'sheet.setRowProperties',sheetId,row:row.target,outlineLevel:row.level||null});
  const [suffix,grandName,en]=labels[operation];
  const english=query.language==='en';
  const bold: string[]=[];
  for(const row of fresh){
    const rowIndex=row.target;
    const donor=below?row.last.target:row.first.target;
    commands.push({kind:'sheet.copyRange',sourceSheetId:sheetId,destinationSheetId:sheetId,
      range:area(donor,start.column,donor,right),destinationCell:ref(rowIndex,start.column),paste:'formats'});
    const cell=ref(rowIndex,left);
    const title=row.grand ? (english?'Grand '+en:grandName) : String(row.label)+' '+(english?en:suffix);
    commands.push({kind:'sheet.setCell',sheet:sheetId,cell,value:title});
    bold.push(cell);
    for (const column of selected) {
      const first=row.grand && keep && !below ? rowIndex+1 : row.first.target;
      const last=row.grand && keep && below ? rowIndex-1 : row.last.target;
      const text='SUBTOTAL('+code+','+area(first,column,last,column)+')';
      commands.push({kind:'sheet.setCell',sheet:sheetId,cell:ref(rowIndex,column),value:null,formula:{kind:'normal',text}});
    }
  }
  if (bold.length) commands.push({kind:'sheet.setRangeStyle',sheetId,range:itemAt(bold, 0),additionalRanges:bold.slice(1),style:{font:{bold:true}}});
  if(!remove && query.pageBreaks){
    const updated: {id:number;min?:number;max?:number;manual?:boolean;pivotCreated?:boolean}[]=retained.map((b)=>{
      let id=b.position;
      for(const cmd of commands){
        if(cmd.kind==='sheet.deleteRows' && id>=cmd.startRow) id=Math.max(cmd.startRow-1,id-cmd.count);
        if(cmd.kind==='sheet.insertRows' && id>=cmd.beforeRow) id+=cmd.count;
      }
      return {...asBreak(b),id};
    });
    const ids=segments.slice(1).map(s=>below?s.first.target-1:s.first.target-2);
    ids.push(resultEnd);
    for(const id of ids) if (!updated.some((b)=>b.id===id)) updated.push({id,min:0,max:16383,manual:true});
    commands.push({kind:'sheet.setPrintSettings',sheetId,rowBreaks:updated.sort((a,b)=>a.id-b.id)});
  }
  const view=sheet.views.find(v=>v.workbookViewId===0);
  if(!view?.pane && (view?.selections?.length??0)<=1)
    commands.push({kind:'sheet.setViewState',sheetId,workbookViewId:0,selections:[{ranges:[resultRange],activeCell:ref(start.row,start.column)}]});
  return {commands,range:resultRange,groups:segments.length,settings};
}
