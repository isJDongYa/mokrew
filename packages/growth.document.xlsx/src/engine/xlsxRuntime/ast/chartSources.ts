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
import {chartSourceRange} from '../spreadsheet/chartSourceRange.js';
import type {XlsxReadAst} from './agentView.js';
import {parseXlsxFormula,serializeXlsxFormula,visitXlsxFormula} from '../spreadsheet/formulaLanguage.js';
import {cellAt} from './gridIndex.js';
import {xlsxNumberFormatSource} from './numberFormatView.js';

const formulaFields=['nameFormula','categoryFormula','valueFormula','xFormula','yFormula','bubbleSizeFormula'] as const;
type FormulaReferences=Partial<Record<typeof formulaFields[number],string>>;
type Chart={
  titleSource?:{formula?:string};
  plots?:readonly {series?:readonly FormulaReferences[]}[];
};
type Value=number|string|undefined;
type Change={sheetId:string;drawingId:string;values:Map<string,Value[]>};

export function* chartSheetOwners(sheets:XlsxReadAst['workbook']['sheets']) {
  for(const sheet of sheets)if(sheet.kind==='chartSheet'&&sheet.chartDrawings)
    yield [sheet.id,{id:sheet.id,partPath:sheet.partPath,drawings:sheet.chartDrawings}] as const;
}

function references(chart:Chart) {
  const refs=new Set<string>();
  if(chart.titleSource?.formula)refs.add(chart.titleSource.formula);
  for(const plot of chart.plots??[])for(const series of plot.series??[]){
    for(const field of formulaFields){
      const address=series[field];
      if(typeof address==='string')refs.add(address);
    }
  }
  return refs;
}

function localVector(ast:XlsxReadAst,owner:string,formula:string) {
  const range=chartSourceRange(ast.workbook,owner,formula);
  if(!range)return;
  const sheet=range.sheet===undefined?ast.worksheets.get(owner):
    [...ast.worksheets.values()].find(w=>w.name.toLowerCase()===range.sheet?.toLowerCase());
  if(!sheet||sheet.opaqueSource||sheet.pages)return;
  const {start,end}=range;
  if(start.row!==end.row&&start.column!==end.column)return;
  const count=end.row-start.row+end.column-start.column+1;
  if(count>10_000)return;
  const at=(i:number)=>cellAt(sheet.cells,{
    row:start.row+(start.row===end.row?0:i),column:start.column+(start.column===end.column?0:i),
  });
  return {sheet,start,end,count,value:(index:number)=>xlsxNumberFormatSource(at(index),ast.sharedStrings)};
}

// A cross-sheet cut can split a live chart series into several disjoint
// vectors. Resolve only native cell references and preserve authored point order.
// An explicit #REF! is different from a source we cannot interpret offline.
export function chartUnionValues(ast:XlsxReadAst,owner:string,formula:unknown):Value[]|undefined{
  if(typeof formula!=='string'||!(formula.includes(',')||/#REF!/iu.test(formula)))return;
  let tree: ReturnType<typeof parseXlsxFormula>;
  try{tree=parseXlsxFormula(formula.trim().replace(/^=/u,''))}catch{return}
  const points:Value[]=[];
  let broken=false,unsupported=false,union=false;
  visitXlsxFormula(tree,(node:typeof tree)=>{
    if(unsupported)return false;
    if(node.kind==='group')return true;
    if(node.kind==='union'){union=true;return true}
    if(node.workbook!==undefined||node.sheetEnd!==undefined)unsupported=true;
    else if(node.kind==='error'&&node.code==='#REF!')broken=true;
    else if(union&&(node.kind==='reference'||node.kind==='range'&&node.start.kind==='reference'&&node.end.kind==='reference'
      &&node.start.workbook===undefined&&node.start.sheetEnd===undefined&&node.end.workbook===undefined&&node.end.sheet===undefined)){
      const vector=localVector(ast,owner,serializeXlsxFormula(node));
      if(!vector||points.length+vector.count>10_000)unsupported=true;
      else for(let i=0;i<vector.count;i++)points.push(vector.value(i));
    }else unsupported=true;
    return false;
  });
  return unsupported?undefined:broken?[]:points;
}

// Detect changes to the effective source, not a difference between a
// producer's cache and the sheet. Opening a file or touching an unrelated
// cell must leave pre-existing cache data alone.
export function changedChartSources(before:XlsxReadAst,after:XlsxReadAst){
  const edits:Change[]=[];
  for(const [,sheet] of [...after.worksheets,...chartSheetOwners(after.workbook.sheets)])for(const drawing of sheet.drawings??[]){
    const chart=drawing.chart;
    if(!drawing.id||chart?.format!=='classic'||chart.pivotSource)continue;
    const values=new Map<string,Value[]>();
    for(const formula of references(chart)){
      const old=localVector(before,sheet.id,formula),next=localVector(after,sheet.id,formula);
      if(!next||!old){
        if(!chart.unionHint){
          const current=chartUnionValues(after,sheet.id,formula);
          const previous=current?.length&&chartUnionValues(before,sheet.id,formula);
          if(current&&previous&&(previous.length!==current.length||current.some((v,i)=>v!==previous[i])))
            values.set(formula,current);
        }
        continue;
      }
      let changed=old.count!==next.count||old.sheet.id!==next.sheet.id||
        old.start.row!==next.start.row||old.start.column!==next.start.column;
      if(!changed&&old.sheet.cells===next.sheet.cells&&before.sharedStrings===after.sharedStrings)continue;
      for(let i=0;!changed&&i<next.count;i++)changed=old.value(i)!==next.value(i);
      if(changed)values.set(formula,Array.from({length:next.count},(_,i)=>next.value(i)));
    }
    if(values.size)edits.push({sheetId:sheet.id,drawingId:drawing.id,values});
  }
  return edits;
}
