import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import * as fs from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';

const source=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-fast-web-proof');
const engine=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf');
const from=file=>import(pathToFileURL(join(engine,'dist',file)).href);
const processPackage=join(engine,'..','sand.process');
const helper=process.env.MOKREW_TEST_QPDF ?? join(processPackage,'qpdf','bin','qpdf');
const files={...fs,atomicWrite:(path,data)=>fs.writeFileSync(path,data,{mode:0o600})};
const witness='FAST WEB NATIVE EDIT WITNESS';

async function resolveQpdf(_role,signal) {
  const {programCandidates,inspectProgram}=await import(pathToFileURL(join(processPackage,'dist','programs.js')).href);
  const candidate=process.env.MOKREW_TEST_QPDF ? {path:helper,source:'manual'} : programCandidates('qpdf').find(program=>program.source==='runtime');
  assert.equal(candidate.path,helper);
  const probe=await inspectProgram('qpdf',candidate.path,signal);
  assert.equal(probe.version,'12.4.2');
  return {...candidate,...probe};
}

test('PDF-E219 serializes pending native AST edits, writes a valid Annex F copy and reopens every page',async()=>{
  fs.mkdirSync(output,{recursive:true});
  assert.match(execFileSync(helper,['--version'],{encoding:'utf8'}),/qpdf version 12\.4\.2/u);
  const {pdfFastWebCopy}=await from('fast-web-copy.js');
  const {createPdf2DocumentSession}=await from('engine/pdfRuntime/editing/pdfDocumentSession.js');
  const {parsePdfDocumentModel}=await from('engine/pdfRuntime/document/pdfDocumentModel.js');
  const {inspectPdfLinearization}=await from('engine/pdfRuntime/document/pdfLinearization.js');
  const {readPdfDocumentModel}=await from('engine/pdfRuntime/pdfEngine.js');
  const {extractPdfActionRegistry}=await from('engine/pdfRuntime/document/pdfActionRegistry.js');
  let tracked=0;
  const programs={
    resolveProgram:resolveQpdf,
    track:()=>{ tracked++; return ()=>tracked-- },
  };
  const renderer=pdfFastWebCopy(files,spawn,programs);
  const cancel=new AbortController().signal;
  const expectedSource=process.env.MOKREW_TEST_QPDF ? 'managed' : 'bundled';
  assert.deepEqual(await renderer.options(cancel),{available:true,version:'12.4.2',source:expectedSource});

  const name='pdf-64-passive-action-trigger-atlas.pdf';
  const path=join(source,name), bytes=fs.readFileSync(path);
  const session=createPdf2DocumentSession(name,bytes);
  session.apply({kind:'pdf.appendText',pageNumber:2,x:44,y:59,text:witness,fontSize:11});
  const native=Buffer.from(session.serialize());
  const baseline=join(output,'native-ast-copy.pdf');
  fs.writeFileSync(baseline,native);
  const result=await renderer.copy(native,cancel);
  assert.equal(tracked,0);
  assert.equal(result.pages,2);
  const data=Buffer.from(result.base64,'base64');
  assert.equal(data.length,result.size);
  const saved=join(output,'linearized-native-copy.pdf');
  fs.writeFileSync(saved,data);
  const reopened=parsePdfDocumentModel(fs.readFileSync(saved));
  const structure=inspectPdfLinearization(reopened);
  assert.equal(structure.status,'valid');
  assert.equal(structure.firstPage.endOffset,result.firstPageBytes);
  assert.ok(result.firstPageBytes>0 && result.firstPageBytes<data.length);
  assert.equal(structure.mainXrefOffset>result.firstPageBytes,true);
  assert.equal(structure.hints.pageHints.pages.length,2);
  const after=await readPdfDocumentModel(name,reopened);
  assert.match(JSON.stringify(after.pages[1]),new RegExp(witness,'u'));
  const types=model=>extractPdfActionRegistry(model).actions.map(row=>[row.trigger.scope,row.trigger.page,row.trigger.event,row.action.type].join('/')).sort();
  assert.deepEqual(types(reopened),types(parsePdfDocumentModel(native)));
  execFileSync(helper,['--check-linearization',saved]);
  assert.match(execFileSync('pdfinfo',[saved],{encoding:'utf8'}),/Optimized:\s+yes/u);
  for(const [input,stem] of [[baseline,'ast'],[saved,'reopened']]) {
    execFileSync('pdftoppm',['-r','72','-png',input,join(output,stem)]);
  }
  for(let page=1;page<=2;page++) assert.deepEqual(fs.readFileSync(join(output,'ast-'+page+'.png')),fs.readFileSync(join(output,'reopened-'+page+'.png')));
  const second=createPdf2DocumentSession(name,data);
  second.apply({kind:'pdf.appendText',pageNumber:1,x:44,y:57,text:'EDIT AFTER FAST WEB COPY',fontSize:10});
  const next=Buffer.from(second.serialize());
  assert.equal(inspectPdfLinearization(parsePdfDocumentModel(next)),undefined);
  assert.deepEqual(next.subarray(0,data.length),data);
  fs.writeFileSync(join(output,'second-edit-reopened.pdf'),next);
  assert.deepEqual(fs.readFileSync(path),bytes);
});

test('PDF-E219 upgrades a real PDF 1.1 source to the required PDF 1.2 linearization header',async()=>{
  fs.mkdirSync(output,{recursive:true});
  const {pdfFastWebCopy}=await from('fast-web-copy.js');
  const {parsePdfDocumentModel}=await from('engine/pdfRuntime/document/pdfDocumentModel.js');
  const {inspectPdfLinearization}=await from('engine/pdfRuntime/document/pdfLinearization.js');
  const {readPdfDocumentModel}=await from('engine/pdfRuntime/pdfEngine.js');
  const file='comparison-64-legacy-pdf11-fast-web.pdf';
  const input=join(source,file);
  const bytes=fs.readFileSync(input);
  assert.equal(parsePdfDocumentModel(bytes).header.version,'1.1');
  const renderer=pdfFastWebCopy(files,spawn,{
    resolveProgram:resolveQpdf,
    track:()=>()=>{},
  });
  const result=await renderer.copy(bytes,new AbortController().signal);
  const path=join(output,'legacy-pdf11-linearized-to-pdf12.pdf');
  fs.writeFileSync(path,Buffer.from(result.base64,'base64'));
  const reopened=parsePdfDocumentModel(fs.readFileSync(path));
  assert.equal(reopened.header.version,'1.2');
  assert.equal(inspectPdfLinearization(reopened).status,'valid');
  execFileSync(helper,['--check-linearization',path]);
  const {pages}=await readPdfDocumentModel(file,reopened);
  assert.equal(pages.length,2);
  assert.match(JSON.stringify(pages[1]),/Retained survey notes and reference dimensions/u);
  for (const [source,stem] of [[input,'legacy-source'],[path,'legacy-fast-web']]) {
    execFileSync('pdftoppm',['-r','72','-png',source,join(output,stem)]);
  }
  for(let page=1;page<=2;page++) assert.deepEqual(fs.readFileSync(join(output,'legacy-source-'+page+'.png')),fs.readFileSync(join(output,'legacy-fast-web-'+page+'.png')));
  assert.deepEqual(fs.readFileSync(input),bytes);
});
