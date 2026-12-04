import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-resource-cleanup-proof');
const engine=resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=file=>import(pathToFileURL(join(engine,file)).href);
const name='pdf-72-unused-resource-witness.pdf';
const expected=['DeadFont','DeadForm','DeadGraphics','DeadSpace','DeadPattern','DeadShade','DeadProps','UnusedFormFont','UnusedAPGraphics'];

test('PDF-E218 previews known resource-name removals and writes a native copy with identical rendering',async()=>{
  const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
  const {inspectPdfResourceCleanup,createPdfResourceCleanupCopy}=await load('editing/pdfResourceCleanup.js');
  const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
  const {readPdfDocumentModel}=await load('pdfEngine.js');
  mkdirSync(output,{recursive:true});
  const from=join(fixtures,name);
  const bytes=readFileSync(from);
  const source=parsePdfDocumentModel(bytes);
  const plan=inspectPdfResourceCleanup(source);
  assert.deepEqual(plan.removals.map(item=>item.name),expected);
  assert.deepEqual(plan.removals.map(item=>item.pages),[...[...Array(7)].map(()=>[1,2]),[2],[2]]);
  assert.equal(new Set(plan.removals.map(item=>item.category)).size,7);
  assert.equal(plan.skipped,1);
  assert.equal(plan.scopes,6);
  const result=createPdfResourceCleanupCopy(source);
  assert.equal(result.removed,expected.length);
  const saved=join(output,'resource-cleaned-copy.pdf');
  const data=Buffer.from(result.base64,'base64');
  writeFileSync(saved,data);
  for (const resource of expected) assert.equal(data.includes(Buffer.from('/'+resource+' ')),false,resource);
  assert.doesNotMatch(data.toString('latin1'),/SYNTHETIC DEAD (?:FORM|PATTERN) PROGRAM/u);
  assert.match(data.toString('latin1'),/\/UnverifiedFont\s/u);
  const session=createPdf2DocumentSession(name,readFileSync(saved));
  const reopened=session.ast().model;
  assert.equal(reopened.xref.revisions.length,1);
  assert.equal(reopened.objectReferences.unresolved.length,0);
  assert.ok(reopened.objects.size<source.objects.size);
  const again=inspectPdfResourceCleanup(reopened);
  assert.equal(again.skipped,1);
  assert.deepEqual(again.removals,[]);
  assert.throws(()=>createPdfResourceCleanupCopy(reopened),/没有可清理/u);
  const native=await readPdfDocumentModel(name,reopened);
  assert.equal(native.pages.length,3);
  assert.ok(native.pages.every(page=>page.renderOps.length>5));
  assert.match(JSON.stringify(native.pages[1]),/Retained form type/u);
  for (const [path,stem] of [[from,'source'],[saved,'clean']]) {
    execFileSync('pdftoppm',['-r','72','-png',path,join(output,stem)]);
  }
  for(let page=1;page<=3;page++) assert.deepEqual(readFileSync(join(output,'source-'+page+'.png')),readFileSync(join(output,'clean-'+page+'.png')));
  assert.deepEqual(readFileSync(from),bytes);
  writeFileSync(join(output,'reviewed-plan.json'),JSON.stringify(plan,null,2));
});
