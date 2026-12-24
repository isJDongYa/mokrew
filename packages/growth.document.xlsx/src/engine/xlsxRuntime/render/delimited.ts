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
import { parseXlsxCellRangeReference } from '@mokrew/document/xlsx/cell-reference';
import { calculationStatus, formattedXlsxValue, scalarValue } from '../ast/agentView.js';
import { cellAt } from '../ast/gridIndex.js';

type Workbook=import('../ast/agentView.js').XlsxReadAst;
type ExportRequest={sheetId:string;range:string;resultPolicy?: "cached" | "current";delimiter?:','|'\t'|';';formatted?:boolean;signal?:AbortSignal};

// Explicit rectangular export. Bound both coordinate expansion and serialized size.
export function exportDelimited(ast:Workbook,request:ExportRequest) {
  const sheet=ast.worksheets.get(request.sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error('The selected worksheet is unavailable');
  const {start,end}=parseXlsxCellRangeReference(request.range);
  const rows=end.row-start.row+1, columns=end.column-start.column+1;
  const separator=request.delimiter??',';
  if (![',','\t',';'].includes(separator) || rows<1 || columns<1 || rows*columns>100_000)
    throw new RangeError('Invalid XLSX text export or selection larger than 100000 cells');
  let formulas=0,guarded=0,volume=0;
  const stale:{cell:string;reason:string}[]=[];
  if(request.resultPolicy!==undefined && !['cached','current'].includes(request.resultPolicy))
    throw new TypeError('Invalid XLSX result policy');
  const lines: string[]=[];
  for(let row=start.row; row<=end.row;row++){
    request.signal?.throwIfAborted();
    const fields: string[]=[];
    for(let column=start.column;column<=end.column;column++){
      const cell=cellAt(sheet.cells,{row,column});
      let text='';
      if(cell){
        const raw=scalarValue(cell,ast.sharedStrings);
        if(cell.formula || cell.formulaMembership) {
          formulas++;
          const issue=calculationStatus(ast,sheet,cell).calculationIssue;
          if(issue){
            if(request.resultPolicy!=='cached'|| raw===null) throw Object.assign(
              new Error('公式值不可用，请重算或明确选择导出已有缓存 · '+cell.reference),
              {code:'XLSX_VALUE_UNAVAILABLE',cell:cell.reference,reason:issue.code});
            stale.push({cell:cell.reference,reason:issue.code});
          }
        }
        text=request.formatted ? formattedXlsxValue(ast,sheet,cell,raw) : String(raw??'');
        if((typeof raw==='string'||request.formatted && text!==String(raw)) && /^\s*[=+@-]/u.test(text)){
          text="'"+text;
          guarded++;
        }
      }
      const field='"'+text.replaceAll('"','""')+'"';
      volume+=Buffer.byteLength(field)+1;
      if(volume>16*1024*1024) throw new RangeError('XLSX text export exceeds 16 MiB');
      fields.push(field);
    }
    lines.push(fields.join(separator));
  }
  return {bytes:Buffer.from(lines.join('\r\n')+'\r\n'),rows,columns,range:request.range,
    losses:[...(stale.length?[{kind:'stale-results',cells:stale}]:[]),{kind:'selection-only',sheetId:sheet.id},{kind:'values-only',formulas,source:'stored-results'},
      {kind:'excluded',items:['objects','styles','rules','relationships']},{kind:'guarded-text',count:guarded}]};
}
