import type { SpreadsheetSnapshot } from '../spreadsheet/spreadsheetTypes.js';
import { terminalExpression } from '../spreadsheet/gridSource.js';
import { markXlsxNodeEdited } from './workbookAst.js';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { parseXlsxCellReference } from '../spreadsheet/cellReference.js';

export function updatePagedWorksheet(ast: SpreadsheetSnapshot,worksheet: Record<string, any>,pages: Record<string, any>,nodes: string[]) {
  const meta=markXlsxNodeEdited(ast.meta);
  const next=Object.freeze({...worksheet,pages,cells:pages.cells,rows:pages.rows,dimension:pages.dimension,
    meta:markXlsxNodeEdited(worksheet.meta)});
  const worksheets=new Map(ast.worksheets).set(worksheet.id,next);
  const prior=ast.preview.workbook;
  const sheets=prior.sheets.map((sheet: Record<string, any>)=>sheet.id!==worksheet.id ? sheet : Object.freeze({
    ...sheet,rows:pages.preview(),maxRow:pages.number(pages.rowCount-1),maxColumn:pages.last,
  }));
  return Object.freeze({...ast,meta,worksheets,workbook:Object.freeze({...ast.workbook,meta}),
    dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,...nodes])]),
    preview:Object.freeze({...ast.preview,workbook:Object.freeze({...prior,sheets:Object.freeze(sheets)})})});
}

export function independentPages(ast: SpreadsheetSnapshot) {
  return ast.paged && !ast.workbook.localCubes?.length && !ast.workbook.definedNames?.length
    && !ast.workbook.calculationChain && !ast.metadataCatalog
    && [...ast.worksheets.values()].every(sheet=>sheet.pages);
}

export function recalculatePages(ast: SpreadsheetSnapshot,selection: Record<string, any>,options: Record<string, any>) {
  const changedParts=[],changes=[],nodes=[];
  const metrics: Record<string, any>={targetedFormulas:0,evaluatedFormulas:0,parsedFormulas:0,indexedCells:0,reusedBindings:false};
  const changedRows=new Map();
  const targets=selection.references && Map.groupBy(selection.references as [string, string][],([id])=>id);
  for (const [id,sheet] of ast.worksheets) {
    if (selection.sheetId && selection.sheetId!==id || targets && !targets.has(id)) continue;
    const pages=sheet.pages;
    const rows=targets ? [...new Set(targets.get(id).map(([,ref]: [any, any])=>parseXlsxCellReference(ref).row))] : undefined;
    if (rows) changedRows.set(id,new Set(rows));
    if(!sheet.pages.formulas) continue;
    const size=rows?.length ?? pages.rowCount;
    const patches=[];
    for(let i=0;i<size;i+=512) {
      options.signal?.throwIfAborted();
      const cells=[];
      for(let j=i;j<Math.min(i+512,size);j++) {
        const row=rows ? rows[j] : pages.number(j);
        if(row!==pages.terminal?.row)cells.push(...pages.read(row));
      }
      if (!cells.some(cell=>cell.formula)) continue;
      const model=new Map([[id,{...sheet,cells}]]);
      // Eligibility is established when indexing. Every referenced coordinate
      // is on this row and therefore in the same calculation block.
      const block=calculateXlsxModel(ast.workbook,model,ast.sharedStrings,{...options,preserveUnavailable:true});
      options.traceCalculation?.(block,selection);
      for (const key of ['targetedFormulas','evaluatedFormulas','parsedFormulas','indexedCells']) metrics[key]+=block.metrics[key as keyof typeof block.metrics] as number;
      for(const cell of cells){
        if(!cell.formula) continue;
        const result=block.value(id,cell.reference);
        if(result.kind===cell.content?.kind && result.value===cell.content?.value && result.code===cell.content?.code) continue;
        const nodeId='xlsx:cell:'+id+':'+cell.reference;
        patches.push({row:cell.row,column:cell.column,value:Object.freeze({...cell,content:result,formulaResultSource:'calculated'})});
        nodes.push(nodeId);
        changes.push(Object.freeze({kind:'property',nodeId,property:'formulaCache',before:cell.content,after:result}));
      }
    }
    if(patches.length){
      ast=updatePagedWorksheet(ast,sheet,pages.patch(patches),nodes);
      changedParts.push(sheet.partPath);
    }
  }
  for(const [id,sheet] of ast.worksheets){
    const cell=sheet.pages.terminal;
    if(!cell || selection.sheetId && selection.sheetId!==id)continue;
    const range=terminalExpression(cell.formula.text,cell.row);
    const source=range!.kind==='sum'?sheet:[...ast.worksheets.values()].find(other=>other.name.toLowerCase()===range!.sheet.toLowerCase());
    if(!source || source.pages.terminal?.row>=range!.top && source.pages.terminal?.row<=range!.bottom)
      throw Object.assign(new Error('Unresolved or nested paged reference'),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
    if(targets&&!changedRows.get(id)?.has(cell.row)&&
        ![...changedRows.get(source.id)??[]].some(row=>row>=range!.top && row<=range!.bottom))continue;
    let value;
    if(range!.kind==='sum'){
      const result=source.pages.sum(range!.column,range!.top,range!.bottom,options.signal);
      metrics.indexedCells+=result.scanned;
      metrics.reusedBlocks=(metrics.reusedBlocks??0)+result.reusedBlocks;
      value=result.value;
      if(!Number.isFinite(value))throw Object.assign(new Error('Paged sum requires error propagation'),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
    }else{
      const input=source.pages.read(range!.top).find((c: Record<string, unknown>)=>c.column===range!.column)?.content;
      metrics.indexedCells++;
      if(input&&input.kind!=='number'&&input.kind!=='blank')throw new Error('Paged cross-sheet links require numeric data');
      value=input?.value??0;
    }
    metrics.targetedFormulas++;metrics.evaluatedFormulas++;metrics.parsedFormulas++;
    options.traceCalculation?.({targets:[],order:[id+'!'+cell.reference],unavailable:[],metrics:{evaluatedFormulas:1}},selection);
    if(cell.content?.kind==='number' && cell.content.value===value)continue;
    const content=Object.freeze({kind:'number',value});
    const nodeId='xlsx:cell:'+id+':'+cell.reference;
    const pages=sheet.pages.patch([{row:cell.row,column:cell.column,value:{...cell,content,formulaResultSource:'calculated'}}]);
    ast=updatePagedWorksheet(ast,sheet,pages,[nodeId]);
    nodes.push(nodeId);
    if(!changedParts.includes(sheet.partPath))changedParts.push(sheet.partPath);
    changes.push(Object.freeze({kind:'property',nodeId,property:'formulaCache',before:cell.content,after:content}));
  }
  return {ast,changed:!!nodes.length,changedParts,metrics:Object.freeze(metrics),calculationFinished:true,
    changedNodeIds:Object.freeze(nodes),structuralChanges:Object.freeze(changes),
    inverse:{kind:'xlsx.internal.restore',commandKind:'workbook.recalculate'}};
}
