// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { planDuplicateRows } from './dataToolsView.js';

export function deduplicateXlsxRows(ast, command) {
  const {sheet,range,first,retained,duplicates} = planDuplicateRows(ast,command);
  if (!duplicates.length) return {ast,changed:false,validateMaterialization:true};
  if (sheet.mergedRanges?.some(merge => {
    const box = parseXlsxCellRangeReference(merge.reference);
    return box.start.row <= range.end.row && box.end.row >= first
      && box.start.column <= range.end.column && box.end.column >= range.start.column;
  })) throw new Error('XLSX duplicate removal intersects merged cells');
  const selected = cell => cell.row >= first && cell.row <= range.end.row
    && cell.column >= range.start.column && cell.column <= range.end.column;
  const active = sheet.cells.filter(selected);
  if (active.some(cell => cell.formula && cell.formula.kind !== 'normal' || cell.formulaMembership)) {
    throw new Error('XLSX duplicate removal intersects a grouped formula');
  }
  const targetOf=new Map(retained.map((row,index)=>[row,first+index]));
  const last=first+retained.length-1;
  const format=cell=>sheet.cellPresentations.get(cell.reference);
  const cells=sheet.cells.filter(cell=>!selected(cell));
  const presentations=new Map(sheet.cellPresentations);
  const references=new Set();
  const styles={};
  for (const cell of active) {
    references.add(cell.reference);
    if (cell.row<=last) presentations.delete(cell.reference);
    if (cell.row>last && cell.styleIndex!==undefined) cells.push(Object.freeze({
      id:cell.id,reference:cell.reference,row:cell.row,column:cell.column, styleIndex:cell.styleIndex, storageType:'n',
    }));
  }
  for (const cell of active) {
    const row=targetOf.get(cell.row);
    if (row===undefined) continue;
    const ref=formatXlsxCellReference({row,column:cell.column});
    const presentation=format(cell);
    if (row===cell.row) cells.push(cell);
    else {
      const styleIndex=cell.styleIndex ?? presentation?.effectiveStyleIndex;
      if (cell.styleIndex===undefined && styleIndex!==undefined) styles[ref]=styleIndex;
      const formula=cell.formula && Object.freeze({...cell.formula,text:translateXlsxFormulaA1References(cell.formula.text,row-cell.row,0)});
      cells.push(Object.freeze({...cell,id:`${sheet.id}:cell:${ref}`, reference:ref,row,
        ...(styleIndex!==undefined ? {styleIndex} : {}),...(formula?{formula}:{})}));
    }
    if (presentation) presentations.set(ref,Object.freeze({...presentation, reference:ref,row}));
    references.add(ref);
  }
  cells.sort((a,b)=>a.row-b.row || a.column-b.column);
  const meta=createNodeMeta({...ast.meta,dirtyState:'modified'});
  const worksheets=new Map(ast.worksheets);
  worksheets.set(sheet.id,Object.freeze({...sheet,cells:Object.freeze(cells),cellPresentations:presentations,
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
    return Object.freeze({...item,rows:Object.freeze([...rows.values()].sort((a,b)=>a.index-b.index)
      .map(row=>Object.freeze({...row,cells:Object.freeze(row.cells.sort((a,b)=>a.column-b.column))})))});
  });
  const changedNodeIds=Object.freeze([...references].map(cell=>`xlsx:cell:${sheet.id}:${cell}`));
  const changes=Object.freeze([{kind:'property',nodeId:'xlsx:worksheet:'+sheet.id,property:'dataRows',
    before:{range:range.reference,first},after:{retained}}]);
  const edit=Object.freeze({kind:'sheet.compactDataRows',sheetId:sheet.id,range:range.reference,first,
    retained:Object.freeze(retained),styles:Object.freeze(styles)});
  return Object.freeze({ast:Object.freeze({...ast,meta,workbook:Object.freeze({...ast.workbook,meta}),worksheets,
    gridEdits:Object.freeze([...ast.gridEdits,edit]),
    formulaCacheEdits:Object.freeze(ast.formulaCacheEdits.filter(entry=>entry.sheetId!==sheet.id || !references.has(entry.reference))),
    dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,...changedNodeIds])]),
    preview:Object.freeze({...preview,workbook:Object.freeze({...preview.workbook,sheets:Object.freeze(allSheets)})}),
  }),changed:true,validateMaterialization:true,changedNodeIds,structuralChanges:changes,
    inverse:Object.freeze({kind:'xlsx.internal.restore',commandKind:command.kind})});
}
