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
  const checks=[];
  const renderer=pdfFastWebCopy(files,(path,args,options)=>{
    assert.deepEqual(args.slice(0,-1),['--check-linearization']);
    checks.push(fs.readFileSync(args.at(-1)));
    return spawn(path,args,options);
  },programs);
  const cancel=new AbortController().signal;
  assert.deepEqual(await renderer.options(cancel),{available:true,source:'native',checkVersion:'12.4.2'});

  const name='pdf-64-passive-action-trigger-atlas.pdf';
  const path=join(source,name), bytes=fs.readFileSync(path);
  const session=createPdf2DocumentSession(name,bytes);
  session.apply({kind:'pdf.appendText',pageNumber:2,x:44,y:59,text:witness,fontSize:11});
  const native=Buffer.from(session.serialize());
  const baseline=join(output,'native-ast-copy.pdf');
  fs.writeFileSync(baseline,native);
  const result=await renderer.copy(session.ast(),cancel);
  assert.equal(tracked,0);
  assert.equal(result.pages,2);
  const data=Buffer.from(result.base64,'base64');
  assert.equal(data.length,result.size);
  assert.deepEqual(checks,[data]);
  const saved=join(output,'linearized-native-copy.pdf');
  fs.writeFileSync(saved,data);
  const reopened=parsePdfDocumentModel(fs.readFileSync(saved));
  const structure=inspectPdfLinearization(reopened);
  assert.equal(structure.status,'valid');
  assert.equal(structure.firstPage.endOffset,result.firstPageBytes);
  assert.ok(result.firstPageBytes>0 && result.firstPageBytes<data.length);
  assert.equal(structure.mainXrefOffset>result.firstPageBytes,true);
  assert.equal(structure.hints.pageHints.pages.length,2);
  const {planPdfLinearizedFirstWindow}=await from('engine/pdfRuntime/document/pdfLinearizedWindow.js');
  const first=data.subarray(0,result.firstPageBytes);
  assert.equal(planPdfLinearizedFirstWindow(first,data.length).kind,'first-page');
  // A DPart endpoint names the second page, but an appearance or stream must
  // never be deferred, even if its reference coincides with that page number.
  const malicious=Buffer.from(first);
  const content=malicious.toString('latin1').match(/\/Contents (\d+) 0 R/u);
  assert.ok(content);
  malicious.write('1'.padStart(content[1].length,'0'),content.index+'/Contents '.length,'ascii');
  assert.equal(planPdfLinearizedFirstWindow(malicious,data.length).kind,'full-file');
  const invalid=Buffer.from(first);
  const endpoint=invalid.indexOf('/End 1 0 R');
  assert.ok(endpoint>0);
  invalid.write('/End 2 0 R',endpoint,'ascii');
  assert.equal(planPdfLinearizedFirstWindow(invalid,data.length).kind,'full-file');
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
  const {parsePdfDocumentAst}=await from('engine/pdfRuntime/document/pdfDocumentAst.js');
  const result=await renderer.copy(parsePdfDocumentAst(bytes),new AbortController().signal);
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

test('Annex F first-page range is independently usable without any external process', async()=>{
  const {pdfFastWebCopy}=await from('fast-web-copy.js');
  const {parsePdfDocumentAst}=await from('engine/pdfRuntime/document/pdfDocumentAst.js');
  const {planPdfLinearizedFirstWindow}=await from('engine/pdfRuntime/document/pdfLinearizedWindow.js');
  const unexpected=()=>assert.fail('a missing checker must not create temporary files or launch a subprocess');
  const native=pdfFastWebCopy({mkdirSync:unexpected,atomicWrite:unexpected,rmSync:unexpected},unexpected,{
    resolveProgram:async()=>{throw new Error('not installed')},track:unexpected,
  });
  const signal=new AbortController().signal;
  const options=await native.options(signal);
  assert.equal(options.available,true);
  assert.equal(options.source,'native');
  assert.equal(options.checkVersion,undefined);
  const file='pdf-38-linearized-first-window-and-hints.pdf';
  const input=fs.readFileSync(join(source,file));
  const ast=parsePdfDocumentAst(input);
  await assert.rejects(native.copy(ast,AbortSignal.abort()),{name:'AbortError'});
  const result=await native.copy(ast,signal);
  const bytes=Buffer.from(result.base64,'base64');
  const reopened=parsePdfDocumentAst(bytes,{strictPageTree:true,strictContainers:true,strictLinearization:true});
  const range=planPdfLinearizedFirstWindow(bytes.subarray(0,result.firstPageBytes),bytes.length);
  assert.equal(range.kind,'first-page');
  assert.equal(range.firstPageObject,Number(reopened.source.linearization.firstPage.objectRef.split(':')[0]));
  assert.equal(range.pageCount,3);
  assert.equal(range.end,result.firstPageBytes);
  assert.ok(range.dependencies.every(item=>item.end<=range.end));
  assert.deepEqual(ast.baseModel.originalBytes,input);
  fs.writeFileSync(join(output,'native-without-checker.pdf'),bytes);
  fs.writeFileSync(join(output,'native-first-window.json'),JSON.stringify(range,null,2));
});
