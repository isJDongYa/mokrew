import { parseXlsxCellRangeReference } from '@mokrew/document/xlsx/cell-reference';
import { formattedXlsxValue, scalarValue } from '../ast/agentView.js';
import { cellAt } from '../ast/gridIndex.js';

type Workbook=Parameters<typeof formattedXlsxValue>[0];
type ExportRequest={sheetId:string;range:string;delimiter?:','|'\t'|';';formatted?:boolean;signal?:AbortSignal};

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
  const lines=[];
  for(let row=start.row; row<=end.row;row++){
    request.signal?.throwIfAborted();
    const fields=[];
    for(let column=start.column;column<=end.column;column++){
      const cell=cellAt(sheet.cells,{row,column});
      let text='';
      if(cell){
        const raw=scalarValue(cell,ast.sharedStrings);
        if(cell.formula || cell.formulaMembership) formulas++;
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
    losses:[{kind:'selection-only',sheetId:sheet.id},{kind:'values-only',formulas,source:'stored-results'},
      {kind:'excluded',items:['objects','styles','rules','relationships']},{kind:'guarded-text',count:guarded}]};
}
