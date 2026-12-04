import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-xlsx-conversion');
const packages=resolve(process.env.MOKREW_OFFICE_NATIVE_PACKAGES??'dist/tree/node_modules/@mokrew');
const imported=(name,part)=>import(pathToFileURL(join(packages,name,'dist',part+'.js')).href);
const [{create:pdfDriver},{create:xlsxDriver},{createBlankXlsx},{convertPdfToXlsx}]=await Promise.all([
  imported('growth.document.pdf','format'),imported('growth.document.xlsx','format'),imported('growth.document.xlsx','blank'),
  imported('growth.documents','pdfXlsxConversion'),
]);
const fixture='pdf-84-tagged-and-ruled-table-conversion.pdf',filename='pdf-84-native-tables.xlsx';
const signal=new AbortController().signal;
const opened=(id,name,bytes)=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
const oracle=`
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

test('PDF-E214 reopens a native XLSX with real merged tagged cells and a separate visible vector table',async()=>{
  mkdirSync(output,{recursive:true});
  const canvas={context:async()=>({createCanvas,DOMMatrix,Image})};
  const pdf=pdfDriver(canvas,{existsSync,readFileSync},{spawn});
  const xlsx=xlsxDriver(canvas);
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
  await pdf.release();
  await xlsx.release();
});
