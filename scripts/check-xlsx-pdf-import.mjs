import assert from 'node:assert/strict';
import {test} from 'node:test';
import {spawn} from 'node:child_process';
import {readFileSync,existsSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';
import {pdfTableCommands,previewPdfTables,sheetPdfImport} from '../dist/tree/node_modules/@mokrew/growth.web/dist/ui/sheet-pdf-import.js';

const packages=resolve(process.env.MOKREW_OFFICE_NATIVE_PACKAGES??'dist/tree/node_modules/@mokrew');
const load=(pkg,file)=>import(pathToFileURL(join(packages,pkg,'dist',file+'.js')).href);
const [{create:pdfDriver},{create:xlsxDriver},{createBlankXlsx},{convertPdfToXlsx},sessions]=await Promise.all([
  load('growth.document.pdf','format'),load('growth.document.xlsx','format'),load('growth.document.xlsx','blank'),
  load('growth.documents','pdfXlsxConversion'),load('growth.document.xlsx','engine/xlsxRuntime/session'),
]);
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const source={id:'pdf-source',name:'pdf-84-tagged-and-ruled-table-conversion.pdf',revision:0,format:'pdf'};
const name='converted.xlsx',zh=cn=>cn;
const sheet='workbook:sheet:2';
const read=(book,cell)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;

test('V098 converts PDF 84 through the local document drivers and imports chosen table regions as a single undoable operation',async()=>{
  const canvas={context:async()=>({createCanvas,DOMMatrix,Image})};
  const pdf=pdfDriver(canvas,{existsSync,readFileSync},{spawn}),xlsx=xlsxDriver(canvas);
  const bytes=readFileSync(join(fixtures,source.name));
  const sig=new AbortController().signal;
  await pdf.open({...source,bytes,history:[],cursor:0,cleanCursor:0});
  try{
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
    const all=sessions.createXlsxDocumentSession(name,converted.bytes);
    assert.deepEqual(all.ast().workbook.sheets.map(sheet=>sheet.name),['Table 1 · p1','Table 2 · p1']);all.close();

    const s=sessions.createEmptyXlsxDocumentSession('active.xlsx');
    const state=()=>s.readWorkbookView({view:'sheet-organization'});
    const command=tables=>({kind:'document.batch',commands:pdfTableCommands(tables,'PDF 表格',state(),zh)});
    assert.throws(()=>command([]),/表区/u);
    assert.throws(()=>pdfTableCommands(result.tables,'Sheet1',state(),zh),/工作表名称/u);
    assert.throws(()=>pdfTableCommands(result.tables,'Import',{...state(),locked:true},zh),/保护/u);
    const filtered=command([result.tables[1]]);
    assert.equal(state().sheets.length,1);
    s.apply(filtered);assert.equal(read(s,'B2').value,5.25);assert.equal(read(s,'C3').value,'Low');
    s.undo();assert.equal(state().sheets.length,1);s.close();
    const book=sessions.createEmptyXlsxDocumentSession('combined.xlsx');
    book.apply({kind:'document.batch',commands:pdfTableCommands(result.tables,'Combined',book.readWorkbookView({view:'sheet-organization'}),zh)});
    book.undo();assert.equal(book.ast().workbook.sheets.length,1);book.redo();
    for(const mode of ['incremental','full']){
      const saved=sessions.createXlsxDocumentSession('saved.xlsx',book.compile({mode}).bytes);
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
  }finally{await pdf.release();await xlsx.release()}
});

test('V098 remote runtime and prohibited copying do not trigger a fallback reader, changed documents reject stale previews',async()=>{
  const menu=sheetPdfImport({tools:{label:([cn])=>cn,app:{localRuntime:false,act:fn=>fn()}}});
  assert.ok(menu.disabled);await assert.rejects(menu.run(),/本机/u);
  const denied=async()=>{throw new Error('当前 PDF 的权限不允许转换页面。')};
  await assert.rejects(previewPdfTables(denied,source,'1',2,zh),/权限/u);
  const stale=async()=>({document:{...source,revision:1}});
  await assert.rejects(previewPdfTables(stale,source,'1',2,zh),/已变化/u);
});
