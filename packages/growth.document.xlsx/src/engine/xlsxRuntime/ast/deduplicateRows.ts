// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { formatXlsxCellReference, parseXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { planDuplicateRows } from './dataToolsView.js';
import { updateGridShape, updateSharedStringReferences } from './gridIndex.js';

// Pending formats are compiled after grid edits. Retained source rows are
// ordered, so an interval of source rows maps to at most one new interval.
// Leave the header, unrelated columns and the styles of cleared tails intact.
function compactFormats(formats, {sheet,range,retained,first}, last) {
  if (!formats.length) return formats;
  const result=[];
  const destination=row=>{
    let low=0,high=retained.length;
    while (low<high) {
      const mid=(low+high)>>>1;
      if (retained[mid]<row) low=mid+1; else high=mid;
    }
    return first+low;
  };
  for (const item of formats) {
    const {start,end}=item.range;
    const left=Math.max(start.column,range.start.column),right=Math.min(end.column,range.end.column);
    if (item.sheetId!==sheet.id || right<left || end.row<first || start.row>range.end.row) {
      result.push(item);
      continue;
    }
    const add=(top,bottom,min=left,max=right)=>{
      if (top>bottom || min>max) return;
      const a=formatXlsxCellReference({row:top,column:min});
      const b=formatXlsxCellReference({row:bottom,column:max});
      result.push(Object.freeze({...item,range:parseXlsxCellRangeReference(a+':'+b)}));
    };
    add(start.row,end.row,start.column,left-1);
    add(start.row,end.row,right+1,end.column);
    add(start.row,first-1);
    add(destination(start.row),destination(end.row+1)-1);
    add(Math.max(last+1,start.row),end.row);
  }
  return Object.freeze(result);
}

export function planRowCompaction(ast, command, options = {}) {
  const {sheet,range,first,selected,retained,duplicates} = planDuplicateRows(ast,command,options);
  if (!duplicates.length) return;
  const targetOf=new Map(retained.map((row,index)=>[row,first+index]));
  const active=sheet.cells.filter(selected);
  const styles={};
  const customRows=new Set(sheet.rows.filter(row=>row.customFormat).map(row=>row.index));
  for (const cell of active) {
    const row=targetOf.get(cell.row);
    if (row===undefined || row===cell.row || cell.styleIndex!==undefined) continue;
    // Preserve a source row's inherited style, including the default when
    // the target would otherwise inherit a different row format.
    const style=sheet.cellPresentations.get(cell.reference)?.effectiveStyleIndex;
    if (style!==undefined || customRows.has(row))
      styles[formatXlsxCellReference({row,column:cell.column})]=style ?? 0;
  }
  const edit=Object.freeze({kind:'sheet.compactDataRows',sheetId:sheet.id,range:range.reference,first,
    retained:Object.freeze(retained),styles:Object.freeze(styles)});
  return {sheet,range,first,selected,retained,active,targetOf,edit};
}

export function deduplicateXlsxRows(ast, command) {
  const plan=planRowCompaction(ast,command,{verified:true});
  if (!plan) return {ast,changed:false,validateMaterialization:true};
  const {sheet,range,first,selected,retained,active,targetOf,edit}=plan;
  const last=first+retained.length-1;
  const numberFormatRanges=compactFormats(ast.numberFormatRanges,plan,last);
  const tailFormats=numberFormatRanges.filter(item=>item.sheetId===sheet.id && item.range.end.row>last &&
    item.range.start.row<=range.end.row && item.range.start.column<=range.end.column && item.range.end.column>=range.start.column);
  const format=cell=>sheet.cellPresentations.get(cell.reference);
  const cells=sheet.cells.filter(cell=>!selected(cell));
  const presentations=new Map(sheet.cellPresentations);
  const references=new Set();
  const removed=[];
  const touchedRows=new Set();
  for (const cell of active) {
    touchedRows.add(cell.row);
    if (!targetOf.has(cell.row) && cell.content?.kind==='sharedString') removed.push({previous:cell});
    references.add(cell.reference);
    presentations.delete(cell.reference);
    if (cell.row<=last || cell.styleIndex===undefined && !tailFormats.some(({range:{start,end}})=>
      cell.row>=start.row && cell.row<=end.row && cell.column>=start.column && cell.column<=end.column)) continue;
    cells.push(Object.freeze({
      id:cell.id,reference:cell.reference,row:cell.row,column:cell.column,styleIndex:cell.styleIndex,storageType:'n',
    }));
    if (format(cell)) {
      const {displayValue,temporal,numberFormatEvaluation,...rest}=format(cell);
      presentations.set(cell.reference,Object.freeze(rest));
    }
  }
  for (const cell of active) {
    const row=targetOf.get(cell.row);
    if (row===undefined) continue;
    touchedRows.add(row);
    const ref=formatXlsxCellReference({row,column:cell.column});
    const presentation=format(cell);
    if (row===cell.row) cells.push(cell);
    else {
      const styleIndex=cell.styleIndex ?? edit.styles[ref];
      const formula=cell.formula && Object.freeze({...cell.formula,text:translateXlsxFormulaA1References(cell.formula.text,row-cell.row,0)});
      cells.push(Object.freeze({...cell,id:`${sheet.id}:cell:${ref}`, reference:ref,row,
        ...(styleIndex!==undefined ? {styleIndex} : {}),...(formula?{formula}:{})}));
    }
    if (presentation) presentations.set(ref,Object.freeze({...presentation, reference:ref,row}));
    references.add(ref);
  }
  cells.sort((a,b)=>a.row-b.row || a.column-b.column);
  const sharedStrings=updateSharedStringReferences(ast.sharedStrings,removed);
  const shape=updateGridShape(sheet,cells,Array.from(touchedRows,row=>({reference:{row,column:range.start.column}})));
  const meta=createNodeMeta({...ast.meta,dirtyState:'modified'});
  const worksheets=new Map(ast.worksheets);
  worksheets.set(sheet.id,Object.freeze({...sheet,cells:Object.freeze(cells),cellPresentations:presentations,
    ...(shape && {rows:shape.rows,dimension:shape.dimension}),
    meta:createNodeMeta({...sheet.meta,dirtyState:'modified'})}));
  const preview=ast.preview;
  const allSheets=preview.workbook.sheets.map(item=>{
    if(item.id!==sheet.id) return item;
    const original=item.rows;
    const rows=new Map(original.map(row=>[row.index,{...row,cells:row.cells.filter(cell=>!selected(cell))}]));
    for(const source of original) {
      const row=targetOf.get(source.index);
      if(row===undefined) continue;
      const target=rows.get(row) ?? {index:row,cells:[]};
      for(const cell of source.cells) {
        if(!selected(cell)) continue;
        const ref=formatXlsxCellReference({row,column:cell.column});
        const formula=typeof cell.formula==='string' ? translateXlsxFormulaA1References(cell.formula,row-source.index,0) : undefined;
        target.cells.push({...cell,ref,row,...(formula?{formula,formulaBarValue:'='+formula}:{})});
      }
      rows.set(row,target);
    }
    const present=shape && new Set(shape.rows.map(row=>row.index));
    return Object.freeze({...item,...(shape && {maxRow:Math.max(shape.maxRow,shape.rows.at(-1)?.index??0),maxColumn:shape.maxColumn}),
      rows:Object.freeze([...rows.values()].filter(row=>!present || row.cells.length || present.has(row.index)).sort((a,b)=>a.index-b.index)
      .map(row=>Object.freeze({...row,cells:Object.freeze(row.cells.sort((a,b)=>a.column-b.column))})))});
  });
  const changedNodeIds=Object.freeze([...references].map(cell=>`xlsx:cell:${sheet.id}:${cell}`));
  // Cached results compile after structural edits. If a retained formula
  // recomputes to the same result, no later calculation will enqueue it again.
  const formulaCacheEdits=[];
  for (const entry of ast.formulaCacheEdits) {
    if (entry.sheetId!==sheet.id || !references.has(entry.reference)) {
      formulaCacheEdits.push(entry);
      continue;
    }
    const point=parseXlsxCellReference(entry.reference);
    const row=targetOf.get(point.row);
    if (row!==undefined) formulaCacheEdits.push(row===point.row ? entry :
      Object.freeze({...entry,reference:formatXlsxCellReference({row,column:point.column})}));
  }
  const changes=Object.freeze([{kind:'property',nodeId:'xlsx:worksheet:'+sheet.id,property:'dataRows',
    before:{range:range.reference,first},after:{retained}}]);
  return Object.freeze({ast:Object.freeze({...ast,meta,workbook:Object.freeze({...ast.workbook,meta}),worksheets,
    numberFormatRanges,sharedStrings,...(sharedStrings!==ast.sharedStrings && {sharedStringCountsDirty:true}),
    gridEdits:Object.freeze([...ast.gridEdits,edit]),
    formulaCacheEdits:Object.freeze(formulaCacheEdits),
    dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,...changedNodeIds])]),
    preview:Object.freeze({...preview,workbook:Object.freeze({...preview.workbook,sheets:Object.freeze(allSheets)})}),
  }),changed:true,validateMaterialization:true,changedNodeIds,structuralChanges:changes,
    inverse:Object.freeze({kind:'xlsx.internal.restore',commandKind:command.kind})});
}
