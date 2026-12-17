import assert from 'node:assert/strict';
import {test} from 'node:test';
import {join,resolve} from 'node:path';
import {readFileSync} from 'node:fs';
import {unzipSync,zipSync} from 'fflate';
import {createEmptyXlsxDocumentSession as blank,createXlsxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const sample=process.argv[3];
const part='xl/worksheets/sheet1.xml',sheetId='workbook:sheet:1';
const options={preview:false};
const read=(book,selector)=>book.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const select=book=>book.ast().worksheets.get(sheetId).views[0];
const change=patch=>({kind:'sheet.setViewState',sheetId,workbookViewId:0,...patch});
const raw=blank('view.xlsx',options);
const input=unzipSync(raw.serialize());
raw.close();
const source=Buffer.from(input[part]).toString();
function file(selection,merge=''){
  const data=source.replace(/<selection[^>]*\/>/u,selection).replace('</worksheet>',merge+'</worksheet>');
  return zipSync({...input,[part]:Buffer.from(data)});
}
const multiple='<selection activeCell="$B$7" activeCellId="1" sqref="$A3:$XFD5 B$1:B$1048576 $XFD$1048576"/>';
const valid=file(multiple,'<mergeCells count="1"><mergeCell ref="D3:E4"/></mergeCells>');

test('I08 S-30 mixed row, column and corner anchors preserve range ordering and formula absolutes',()=>{
  const book=open('multi.xlsx',valid,options);
  const prior=select(book);
  assert.equal(prior.pane,undefined);
  assert.deepEqual(prior.selections[0].ranges,['A3:XFD5','B1:B1048576','XFD1048576']);
  assert.equal(prior.selections[0].activeCellId,1);
  assert.equal(prior.selections[0].activeCell,'B7');
  const issue=read(book,{scope:'diagnostics',sheetId}).items.find(x=>x.code==='XLSX_SELECTION_ABSOLUTE');
  assert.deepEqual([issue.partPath,issue.raw,issue.activeCell],[part,'$A3:$XFD5 B$1:B$1048576 $XFD$1048576','B7']);
  const [merge]=book.ast().worksheets.get(sheetId).mergedRanges;
  assert.deepEqual([merge.reference,merge.topLeftCell,merge.rowCount,merge.columnCount],['D3:E4','D3',2,2]);
  const text='$A$1+A$2+$B1';
  book.apply({kind:'sheet.setCell',sheet:sheetId,cell:'F1',value:null,formula:{kind:'normal',text}});
  for(const mode of ['incremental','full']){
    const output=book.compile({mode}).bytes;
    assert.ok(Buffer.from(unzipSync(output)[part]).toString().includes('sqref="'+issue.raw+'"'));
    const again=open('again.xlsx',output,options);
    assert.deepEqual(select(again),prior);
    assert.equal(read(again,{scope:'cell',sheetId,cell:'F1'}).cell.formula.text,text);
    again.close();
  }
  book.close();
});

test('S-30 split, frozen, multiple panes, custom view and chart sheet boundaries',()=>{
  const book=blank('work.xlsx',options);
  const selections=[{pane:'topRight',ranges:['$B$1']},
    {pane:'bottomRight',ranges:['$B3:$D4','E$7:G$9'],activeCell:'$G$8',activeCellId:1}];
  for(const [state,xSplit] of [['frozen',1],['split',35.25],['frozenSplit',2]]){
    book.apply(change({topLeftCell:'$A$2',pane:{state,xSplit,ySplit:2,topLeftCell:'$D3',activePane:'bottomRight'},selections}));
    const view=select(book);
    assert.equal(view.topLeftCell,'A2');
    assert.deepEqual(view.pane,{state,xSplit,ySplit:2,topLeftCell:'D3',activePane:'bottomRight'});
    assert.deepEqual(view.selections[1],{pane:'bottomRight',ranges:['B3:D4','E7:G9'],activeCell:'G8',activeCellId:1});
    const again=open('split.xlsx',book.serialize(),options);
    assert.deepEqual(select(again),view);
    again.close();
  }
  const guid='{ABCDEFBC-8555-4FFD-9CAC-644853637B57}';
  book.apply({kind:'workbook.upsertCustomView',name:'Selection',activeSheet:0,guid});
  book.apply({kind:'sheet.setCustomViews',sheetId,views:[{guid,selection:selections[1]}]});
  assert.equal(book.ast().worksheets.get(sheetId).customViews[0].selection.activeCell,'G8');
  book.close();
  const types=open('chart.xlsx',readFileSync(join(fixtures,'xlsx-44-retention-workbook-structure.xlsx')),options);
  const chart=types.ast().workbook.sheets.find(x=>x.kind==='chartSheet');
  assert.equal(read(types,{scope:'sheet',sheetId:chart.id}).incomplete,true);
  assert.throws(()=>types.apply({...change({selections}),sheetId:chart.id}));
  types.close();
});

test('S-30 I08 index recovery and rejection of malformed selections and merge conflicts',()=>{
  const recovered=open('fallback.xlsx',file(multiple.replace('Id="1"','Id="9"')),options);
  assert.equal(select(recovered).selections[0].activeCellId,1);
  recovered.close();
  const book=blank('fresh.xlsx',options);
  for(const selection of [{ranges:[]},{ranges:['$$A1']},{ranges:['$XFE1']},{ranges:['A$1048577']},
      {ranges:['$B2:$A1']},{ranges:['B2'],activeCell:'A1'},{ranges:['A1','B2'],activeCell:'A1',activeCellId:5}]){
    const before=book.ast();
    assert.throws(()=>book.apply(change({selections:[selection]})));
    assert.equal(book.ast(),before);
  }
  book.close();
  for(const [count,extra] of [[2,''],[2,'<mergeCell ref="B2:C3"/>']]){
    const invalid=open('invalid.xlsx',file(multiple,'<mergeCells count="'+count+'"><mergeCell ref="A1:B2"/>'+extra+'</mergeCells>'),options);
    const issue=read(invalid,{scope:'diagnostics'}).items.find(x=>x.partPath===part);
    assert.match(issue.message,/mergeCells count|ranges overlap/u);
    invalid.close();
  }
});

if(sample)for(const fileName of ['UI-run-RST.xlsx','stgo.xlsx'])test('I08 External '+fileName+' stays editable with a full-row selection',()=>{
  const original=readFileSync(join(sample,'RST',fileName));
  const book=open(fileName,original,options);
  assert.deepEqual(book.serialize(),original);
  const issue=read(book,{scope:'diagnostics'}).items.find(x=>x.code==='XLSX_SELECTION_ABSOLUTE');
  assert.deepEqual([issue.partPath,issue.raw,issue.range,issue.activeCell],[part,'$A17:$XFD17','A17:XFD17','A17']);
  assert.ok(read(book,{scope:'cell',sheetId,cell:'A1'}).cell.present);
  book.apply({kind:'sheet.setCell',sheet:sheetId,cell:'Z81',value:123});
  for(const mode of ['incremental','full']){
    const again=open(fileName,book.compile({mode}).bytes,options);
    assert.equal(read(again,{scope:'cell',sheetId,cell:'Z81'}).cell.value,123);
    assert.deepEqual(select(again).selections,select(book).selections);
    again.close();
  }
  book.close();
});
