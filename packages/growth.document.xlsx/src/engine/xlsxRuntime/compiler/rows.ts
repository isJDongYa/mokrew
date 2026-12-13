import { encodeSpreadsheetText } from '../spreadsheet/spreadsheetText.js';
import type { XlsxRowPages } from '../ast/rowPages.js';

function escapeXml(text:string){
  return text.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
}

// Leave unmodified runs in their original lexical form. Only materialize
// the affected rows when the caller explicitly requests output bytes.
export function compileGrid(pages:XlsxRowPages, signal?:AbortSignal) {
  const chunks:Buffer[]=[];
  let text=pages.source.prefix;
  let run=-1;
  function flush(end:number){
    if(run<0) return;
    text+=pages.source.raw(run,end);
    run=-1;
  }
  for(let at=0;at<pages.rowCount;at++){
    if((at&1023)===0) signal?.throwIfAborted();
    if(pages.unchanged(at)){ if(run<0) run=at; continue; }
    flush(at);
    const row=pages.number(at);
    text+='<row r="'+row+'"'+(pages.hidden(row)?' hidden="1"':'')+'>';
    for(const cell of pages.read(row)){
      const content=cell.content;
      const formula=cell.formula ? '<f>'+escapeXml(cell.formula.text)+'</f>' : '';
      const head='<c r="'+cell.reference+'"';
      if(content?.kind==='inlineString'){
        const value=(content.value as {text:string}).text;
        text+=head+' t="inlineStr"><is><t xml:space="preserve">'+escapeXml(encodeSpreadsheetText(value))+'</t></is></c>';
      } else if(content?.kind==='boolean'){
        text+=head+' t="b"><v>'+(content.value?'1':'0')+'</v></c>';
      } else if(content?.kind==='number'){
        text+=head+'>'+formula+'<v>'+(content.lexical??String(content.value))+'</v></c>';
      } else if(!content && formula){
        text+=head+'>'+formula+'</c>';
      } else throw new TypeError('Unsupported XLSX grid content at '+cell.reference);
    }
    text+='</row>';
    if(text.length>=1024*1024){chunks.push(Buffer.from(text));text='';}
  }
  flush(pages.rowCount);
  const filter=pages.filter;
  if(filter || pages.source.filter) {
    text+='</sheetData>';
    if(filter) {
      text+='<autoFilter ref="'+filter.reference+'"><filterColumn colId="'+filter.columnId+'"><filters>';
      for(const value of filter.values) text+='<filter val="'+escapeXml(value)+'"/>';
      text+='</filters></filterColumn></autoFilter>';
    }
    text+='</worksheet>';
  } else text+=pages.source.suffix;
  chunks.push(Buffer.from(text));
  return chunks.length===1 ? chunks[0]! : Buffer.concat(chunks);
}
