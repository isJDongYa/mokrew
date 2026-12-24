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
import { formulaText } from '../spreadsheet/formulaCalculation.js';
import { rewriteXlsxFormulaSheetReference } from '../spreadsheet/formulaReferences.js';

type Model = {
  workbook: {
    properties:{dateSystem:string};
    sheets:readonly {id:string;name:string;partPath:string}[];
    definedNames:readonly {name:string;scope:{kind:string;sheetId?:string};formula:string}[];
    advancedData?:{pivotTables?:readonly {sourcePart:string;cacheId:number}[]};
    security?:{protection?:{lockStructure?:boolean}};
  };
  worksheets:ReadonlyMap<string,{
    opaqueSource?:unknown;pages?:unknown;
    cells:readonly {reference:string;metadata?:unknown;valueMetadata?:unknown;formula?:{text:string;kind:string}}[];
    tables?:readonly {name:string;displayName?:string}[];
    drawings?:readonly {kind:string;id:string}[];
  }>;
};

type Query={scope:string;sheetId:string;offset?:number;limit?:number;scanLimit?:number};

// This is a read-only dependency inventory. Portability can only be decided
// after checking both documents and all related parts in the copy transaction.
export function sheetDependencies(ast:Model,query:Query,signal?:AbortSignal){
  const {scope,sheetId,offset=0,limit=32,scanLimit=16384,...other}=query;
  if(Object.keys(other).length||![offset,limit,scanLimit].every(Number.isSafeInteger)||
     offset<0||limit<1||limit>100||scanLimit<1||scanLimit>16384)throw new TypeError('Invalid dependency page');
  const book=ast.workbook;
  const sheet=ast.worksheets.get(sheetId);
  const owner=book.sheets.find(s=>s.id===sheetId);
  if(!sheet||!owner)throw new Error('Worksheet not found');
  const names=book.definedNames??[],tables=sheet.tables??[],drawings=sheet.drawings??[];
  const pivots=book.advancedData?.pivotTables??[];
  const siblings=book.sheets.filter(s=>s!==owner);
  const items:Record<string,unknown>[]=[];
  const total=names.length+tables.length+drawings.length+pivots.length+sheet.cells.length;
  const references=(formula:string)=>{
    const external=/\[(?:\d+|[^\]]+\.(?:xlsx|xlsm|xltx|xltm|xlsb))\]/iu.test(formula);
    const dynamic=/\b(?:INDIRECT|OFFSET)\s*\(/iu.test(formula);
    const sheets=siblings.filter(other=>rewriteXlsxFormulaSheetReference(formula,other.name,null)!==formula);
    return {external,dynamic,sheets:sheets.slice(0,32).map(s=>s.id),more:sheets.length>32,
      ...(external||sheets.length?{blocker:'external-reference'}:{})};
  };
  let index=offset;
  for(;index<total&&index-offset<scanLimit&&items.length<limit;){
    signal?.throwIfAborted();
    let i=index++;
    if(i<names.length){
      const n=itemAt(names, i);
      if(n.scope.sheetId===undefined||n.scope.sheetId===sheetId)
        items.push({kind:'name',scope:n.scope.kind,name:n.name,...references(n.formula)});
      continue;
    }
    i-=names.length;
    if(i<tables.length){items.push({kind:'table',name:itemAt(tables, i).name});continue;}
    i-=tables.length;
    if(i<drawings.length){const d=itemAt(drawings, i);items.push({kind:'drawing',type:d.kind,id:d.id});continue;}
    i-=drawings.length;
    if(i<pivots.length){
      const pivot=itemAt(pivots, i);
      if(pivot.sourcePart===owner.partPath)items.push({kind:'pivot',cache:pivot.cacheId,blocker:'shared-cache'});
      continue;
    }
    const cell=itemAt(sheet.cells, i-pivots.length);
    const metadata=cell.metadata!==undefined||cell.valueMetadata!==undefined;
    if(!cell.formula&&!metadata)continue;
    items.push({kind:'cell',address:cell.reference,formulaKind:cell.formula?.kind,
      ...(cell.formula?references(formulaText(cell)??cell.formula.text):{}),
      ...(metadata?{blocker:'cell-metadata'}:{})});
  }
  return {scope,sheetId,offset,items,scanned:index-offset,scanLimit,scanUnit:'input-records',dateSystem:book.properties.dateSystem,
    protected:!!book.security?.protection?.lockStructure,opaque:!!sheet.opaqueSource,paged:!!sheet.pages,
    ...(index<total?{nextOffset:index}:{}),truncated:index<total};
}
