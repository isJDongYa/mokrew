import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-tag-order-proof');
const runtime=resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=path=>import(pathToFileURL(join(runtime,path)).href);
const name='pdf-53-harbor-tagged-page-duplication.pdf';

test('PDF-E120 page move keeps each page’s authored structural sequence and links to the same marked content',async()=>{
  const { createPdf2DocumentSession }=await load('editing/pdfDocumentSession.js');
  const { parsePdfDocumentModel }=await load('document/pdfDocumentModel.js');
  const { readPdfDocumentModel }=await load('pdfEngine.js');
  const original=join(fixtures,name);
  const bytes=readFileSync(original);
  const model=parsePdfDocumentModel(bytes);
  const before=await readPdfDocumentModel(name,model);
  assert.deepEqual(before.pages[0].markedContent.map(({tag,mcid})=>[tag,mcid]),[['H1',0],['P',2]]);
  const session=createPdf2DocumentSession(name,bytes);
  session.apply({kind:'pdf.movePage',pageNumber:1,position:2});
  mkdirSync(output,{recursive:true});
  const path=join(output,'pdf-53-tagged-page-order-reopened.pdf');
  writeFileSync(path,session.serialize());
  const reopened=parsePdfDocumentModel(readFileSync(path));
  const state=await readPdfDocumentModel(name,reopened);
  assert.deepEqual(reopened.getPages().map(page=>page.pageRef),model.getPages().map(page=>page.pageRef).reverse());
  assert.deepEqual(state.logicalStructure,before.logicalStructure);
  for (const [oldPage,newPage] of [[0,1],[1,0]]) {
    assert.deepEqual(state.pages[newPage].markedContent,before.pages[oldPage].markedContent);
    assert.deepEqual(state.pages[newPage].readingOrder,before.pages[oldPage].readingOrder);
    assert.deepEqual(state.pages[newPage].textItems.map(item=>item.text),before.pages[oldPage].textItems.map(item=>item.text));
    const raster=(file,page)=>execFileSync('pdftoppm',['-r','36','-f',String(page),'-l',String(page),'-singlefile','-png',file]);
    assert.deepEqual(raster(path,newPage+1),raster(original,oldPage+1));
  }
});
