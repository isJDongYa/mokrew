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
import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {existsSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';
import {documentCheck,installed} from './document-check.mjs';
import {blank,open,sha} from './xlsx-function-roundtrip.mjs';

const {fixtures,output}=documentCheck('pdf','xlsx-conversion');
const [{create:pdfDriver},{create:xlsxDriver},{createBlankXlsx},{convertPdfToXlsx},
  {pdfTableCommands,previewPdfTables,sheetPdfImport}]=await Promise.all([
  installed('growth.document.pdf/dist/format.js'),installed('growth.document.xlsx/dist/format.js'),
  installed('growth.document.xlsx/dist/blank.js'),installed('growth.documents/dist/pdfXlsxConversion.js'),
  installed('growth.document.xlsx/dist/ui/sheet-pdf-import.js'),
]);
function drivers(t) {
  const canvas={context:async()=>({createCanvas,DOMMatrix,Image})};
  const pdf=pdfDriver(canvas,{existsSync,readFileSync},{spawn});
  const xlsx=xlsxDriver(canvas);
  t.after(()=>Promise.all([pdf.release(),xlsx.release()]));
  return {pdf,xlsx};
}
const fixture='pdf-84-tagged-and-ruled-table-conversion.pdf',filename='pdf-84-native-tables.xlsx';
const signal=new AbortController().signal;
const opened=(id,name,bytes)=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
const oracle=`
if not __debug__: raise RuntimeError("Independent checks require enabled assertions")
from json import dumps
from sys import argv
from openpyxl import load_workbook
from pypdf import PdfReader
source=PdfReader(argv[1])
page=source.pages[0]
assert len(source.pages)==2 and 'Author note outside the tables.' in page.extract_text()
assert page.get('/StructParents')==0
tree=source.trailer['/Root']['/StructTreeRoot']
assert tree['/ClassMap']['/manifestColSpan']['/ColSpan']==3
assert tree['/ParentTree']['/Nums'][1][4].get_object()['/A']['/RowSpan']==2
result=[]
for path in argv[2:]:
    book=load_workbook(path)
    result.append([{'name':sheet.title,'cells':[[cell.value for cell in row] for row in sheet.iter_rows()],
        'merges':sorted(str(value) for value in sheet.merged_cells.ranges),
        'types':[sheet['B3'].data_type,sheet['C3'].data_type,sheet['C4'].data_type],
        'bold':[sheet['A1'].font.bold,sheet['A2'].font.bold,sheet['A3'].font.bold]} for sheet in book])
print(dumps(result))
`;
const names=['Table 1 · p1','Table 2 · p1'];

test('PDF-E214 reopens a native XLSX with real merged tagged cells and a separate visible vector table',async t=>{
  const {pdf,xlsx}=drivers(t);
  const original=readFileSync(join(fixtures,fixture));
  await pdf.open(opened('pdf',fixture,original));
  const before=Buffer.from((await pdf.render('pdf',1,signal)).bytes);
  pdf.apply('pdf',{kind:'pdf.setCatalogMetadata',language:'en-GB'});
  const source=join(output,'pdf-84-native-reopened-source.pdf');
  writeFileSync(source,await pdf.serialize('pdf',false));
  await pdf.open(opened('pdf-reopened',fixture,readFileSync(source)));
  const after=Buffer.from((await pdf.render('pdf-reopened',1,signal)).bytes);
  assert.deepEqual(after,before);
  writeFileSync(join(output,'pdf-84-source-render.png'),after);
  await assert.rejects(()=>convertPdfToXlsx(pdf,'pdf-reopened',xlsx,createBlankXlsx(),filename,[2],signal),/没有可转换/u);
  const converted=await convertPdfToXlsx(pdf,'pdf-reopened',xlsx,createBlankXlsx(),filename,[1,2],signal);
  assert.deepEqual(converted.worksheets.map(sheet=>[sheet.name,sheet.rows,sheet.columns]),
    [[names[0],4,3],[names[1],3,3]]);
  const [tagged,ruled]=converted.worksheets;
  const cell=(sheet,row,column)=>sheet.data.find(value=>value.row===row&&value.column===column);
  assert.deepEqual(tagged.merges.map(range=>range.reference),['A1:C1','A3:A4']);
  assert.equal(cell(tagged,1,1).bold,true);
  assert.equal(cell(tagged,3,2).value,24);
  assert.equal(cell(tagged,3,3).value,'0042');
  assert.equal(cell(tagged,4,3).value,'=2+3');
  assert.equal(cell(ruled,2,2).value,5.25);
  const target=join(output,filename);
  writeFileSync(target,converted.bytes);
  await xlsx.open(opened('xlsx',filename,readFileSync(target)));
  const structure=(await xlsx.project('xlsx',{view:'workbench'},signal)).workbook;
  assert.deepEqual(structure.sheets.map(sheet=>sheet.name),names);
  xlsx.apply('xlsx',{kind:'sheet.setCell',sheet:structure.sheets[0].id,cell:'B3',value:25});
  const edited=join(output,'pdf-84-native-tables-after-edit.xlsx');
  writeFileSync(edited,await xlsx.serialize('xlsx',false));
  await xlsx.open(opened('xlsx-reopened',filename,readFileSync(edited)));
  const projected=await xlsx.project('xlsx-reopened',{view:'grid',sheet:structure.sheets[0].id,
    rowStart:1,columnStart:1,rowCount:4,columnCount:3},signal);
  const revised=projected.rows[2].cells.find(cell=>cell.ref==='B3');
  assert.equal(revised.textKind,'number');
  assert.equal(Number(revised.rawValue),25);
  const check=spawnSync(process.env.MOKREW_PDF_COMPARE_PYTHON??'python3',['-c',oracle,source,target,edited],
    {encoding:'utf8',timeout:15_000});
  assert.equal(check.status,0,check.stderr||check.error?.message);
  writeFileSync(join(output,'independent-openpyxl-and-pypdf.json'),check.stdout);
  const [external,nativeEdit]=JSON.parse(check.stdout);
  assert.deepEqual(external[0].cells,[['Harbor manifest',null,null],['Vessel','Crates','Code'],['Gannet',24,'0042'],[null,37.5,'=2+3']]);
  assert.deepEqual(external[0].merges,['A1:C1','A3:A4']);
  assert.deepEqual(external[0].types,['n','s','s']);
  assert.deepEqual(external[0].bold,[true,true,false]);
  assert.deepEqual(external[1].cells,[['Vessel','Depth','Tide'],['Skua',5.25,'High'],['Tern',-3,'Low']]);
  assert.equal(nativeEdit[0].cells[2][1],25);
  assert.deepEqual(nativeEdit[1],external[1]);
  assert.equal(sha(readFileSync(join(fixtures,fixture))),sha(original));
});

const source={id:'pdf-source',name:fixture,revision:0,format:'pdf'};
const name='converted.xlsx',zh=cn=>cn;
const sheet='workbook:sheet:2';
const read=(book,cell)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;

test('V098 converts PDF 84 through the local document drivers and imports chosen table regions as a single undoable operation',async t=>{
  const {pdf,xlsx}=drivers(t);
  const bytes=readFileSync(join(fixtures,source.name));
  const sig=new AbortController().signal;
  await pdf.open({...source,bytes,history:[],cursor:0,cleanCursor:0});
  const total=(await pdf.project(source.id,{view:'workbench',pageLimit:0},sig)).pageCount;
  assert.equal(total,2);
  let converted;
  const preview=async(id,req)=>{
    assert.equal(id,source.id);assert.equal(req.view,'pdf-xlsx-conversion');
    converted=await convertPdfToXlsx(pdf,id,xlsx,createBlankXlsx(),name,req.pages,sig);
    return {document:source,content:{filename:name,resource:'workbook-1',worksheets:converted.worksheets}};
  };
  await assert.rejects(previewPdfTables(preview,source,'0',total,zh),/有效页码/u);
  await assert.rejects(previewPdfTables(preview,source,'2',total,zh),/没有可转换/u);
  const result=await previewPdfTables(preview,source,'1–2',total,zh);
  assert.deepEqual(result.missing,[2]);
  assert.equal(result.resource,'workbook-1');
  assert.deepEqual(result.tables.map(t=>t.types),[['文本','数值','文本'],['文本','数值','文本']]);
  const all=open(name,converted.bytes);
  assert.deepEqual(all.ast().workbook.sheets.map(sheet=>sheet.name),['Table 1 · p1','Table 2 · p1']);all.close();

  const s=blank('active.xlsx');
  const state=()=>s.readWorkbookView({view:'sheet-organization'});
  const command=tables=>({kind:'document.batch',commands:pdfTableCommands(tables,'PDF 表格',state(),zh)});
  assert.throws(()=>command([]),/表区/u);
  assert.throws(()=>pdfTableCommands(result.tables,'Sheet1',state(),zh),/工作表名称/u);
  assert.throws(()=>pdfTableCommands(result.tables,'Import',{...state(),locked:true},zh),/保护/u);
  const filtered=command([result.tables[1]]);
  assert.equal(state().sheets.length,1);
  s.apply(filtered);assert.equal(read(s,'B2').value,5.25);assert.equal(read(s,'C3').value,'Low');
  s.undo();assert.equal(state().sheets.length,1);s.close();
  const book=blank('combined.xlsx');
  book.apply({kind:'document.batch',commands:pdfTableCommands(result.tables,'Combined',book.readWorkbookView({view:'sheet-organization'}),zh)});
  book.undo();assert.equal(book.ast().workbook.sheets.length,1);book.redo();
  for(const mode of ['incremental','full']){
    const target=join(output,'combined-'+mode+'.xlsx');
    const dataToSave=book.compile({mode}).bytes;
    writeFileSync(target,dataToSave);
    const disk=readFileSync(target);
    assert.equal(sha(disk),sha(dataToSave));
    const saved=open(target,disk);
    const data=saved.ast().worksheets.get(sheet);
    assert.deepEqual(['A1','B3','C3','C4','A5','A6','A7','B7','B8'].map(cell=>read(saved,cell)?.value??null),
      ['Harbor manifest',24,'0042','=2+3',null,'Vessel','Skua',5.25,-3]);
    assert.equal(read(saved,'C4').formula,undefined);
    assert.deepEqual(data.mergedRanges.map(m=>m.reference),['A1:C1','A3:A4']);
    assert.equal(saved.readWorkbookView({view:'foreign-clipboard',sheet,range:'A1'}).content.cells[0].style.font.bold,true);
    saved.close();
  }
  book.close();
  assert.deepEqual(readFileSync(join(fixtures,source.name)),bytes);
});

test('V098 remote runtime and prohibited copying do not trigger a fallback reader, changed documents reject stale previews',async()=>{
  const menu=sheetPdfImport({tools:{label:([cn])=>cn,app:{localRuntime:false,act:fn=>fn()}}});
  assert.ok(menu.disabled);await assert.rejects(menu.run(),/本机/u);
  const denied=async()=>{throw new Error('当前 PDF 的权限不允许转换页面。')};
  await assert.rejects(previewPdfTables(denied,source,'1',2,zh),/权限/u);
  const stale=async()=>({document:{...source,revision:1}});
  await assert.rejects(previewPdfTables(stale,source,'1',2,zh),/已变化/u);
});
