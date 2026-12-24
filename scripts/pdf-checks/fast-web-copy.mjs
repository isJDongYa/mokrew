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
import {execFileSync} from 'node:child_process';
import * as fs from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';

import { installed, testQpdf } from '../document-check.mjs';
import { engine, fixtures as source, out as output } from './support/runtime.mjs';

const witness='FAST WEB NATIVE EDIT WITNESS';

test('PDF-E219 serializes pending native AST edits, writes a valid Annex F copy and reopens every page',async()=>{
  fs.mkdirSync(output,{recursive:true});
  assert.match(execFileSync(testQpdf,['--version'],{encoding:'utf8'}),/^qpdf version \d+\.\d+\.\d+/u);
  const {pdfFastWebCopy}=await installed('growth.document.pdf/dist/fast-web-copy.js');
  const {createPdf2DocumentSession}=await engine('editing/pdfDocumentSession');
  const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
  const {inspectPdfLinearization}=await engine('document/pdfLinearization');
  const {readPdfDocumentModel}=await engine('pdfEngine');
  const {extractPdfActionRegistry}=await engine('document/pdfActionRegistry');
  const cancel=new AbortController().signal;

  const name='pdf-64-passive-action-trigger-atlas.pdf';
  const path=join(source,name), bytes=fs.readFileSync(path);
  const session=createPdf2DocumentSession(name,bytes);
  session.apply({operation:'appendText',pageNumber:2,x:44,y:59,text:witness,fontSize:11});
  const native=Buffer.from(session.serialize());
  const baseline=join(output,'native-ast-copy.pdf');
  fs.writeFileSync(baseline,native);
  const result=pdfFastWebCopy(session.ast(),cancel);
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
  const {planPdfLinearizedFirstWindow}=await engine('document/pdfLinearizedWindow');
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
  execFileSync(testQpdf,['--check-linearization',saved]);
  assert.match(execFileSync('pdfinfo',[saved],{encoding:'utf8'}),/Optimized:\s+yes/u);
  for(const [input,stem] of [[baseline,'ast'],[saved,'reopened']]) {
    execFileSync('pdftoppm',['-r','72','-png',input,join(output,stem)]);
  }
  for(let page=1;page<=2;page++) assert.deepEqual(fs.readFileSync(join(output,'ast-'+page+'.png')),fs.readFileSync(join(output,'reopened-'+page+'.png')));
  const second=createPdf2DocumentSession(name,data);
  second.apply({operation:'appendText',pageNumber:1,x:44,y:57,text:'EDIT AFTER FAST WEB COPY',fontSize:10});
  const next=Buffer.from(second.serialize());
  assert.equal(inspectPdfLinearization(parsePdfDocumentModel(next)),undefined);
  assert.deepEqual(next.subarray(0,data.length),data);
  fs.writeFileSync(join(output,'second-edit-reopened.pdf'),next);
  assert.deepEqual(fs.readFileSync(path),bytes);
});

test('PDF-E219 upgrades a real PDF 1.1 source to the required PDF 1.2 linearization header',async()=>{
  fs.mkdirSync(output,{recursive:true});
  const {pdfFastWebCopy}=await installed('growth.document.pdf/dist/fast-web-copy.js');
  const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
  const {inspectPdfLinearization}=await engine('document/pdfLinearization');
  const {readPdfDocumentModel}=await engine('pdfEngine');
  const file='comparison-64-legacy-pdf11-fast-web.pdf';
  const input=join(source,file);
  const bytes=fs.readFileSync(input);
  assert.equal(parsePdfDocumentModel(bytes).header.version,'1.1');
  const {parsePdfDocumentAst}=await engine('document/pdfDocumentAst');
  const result=pdfFastWebCopy(parsePdfDocumentAst(bytes),new AbortController().signal);
  const path=join(output,'legacy-pdf11-linearized-to-pdf12.pdf');
  fs.writeFileSync(path,Buffer.from(result.base64,'base64'));
  const reopened=parsePdfDocumentModel(fs.readFileSync(path));
  assert.equal(reopened.header.version,'1.2');
  assert.equal(inspectPdfLinearization(reopened).status,'valid');
  execFileSync(testQpdf,['--check-linearization',path]);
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
  const {pdfFastWebCopy}=await installed('growth.document.pdf/dist/fast-web-copy.js');
  const {parsePdfDocumentAst}=await engine('document/pdfDocumentAst');
  const {planPdfLinearizedFirstWindow}=await engine('document/pdfLinearizedWindow');
  const signal=new AbortController().signal;
  const file='pdf-38-linearized-first-window-and-hints.pdf';
  const input=fs.readFileSync(join(source,file));
  const ast=parsePdfDocumentAst(input);
  assert.throws(()=>pdfFastWebCopy(ast,AbortSignal.abort()),{name:'AbortError'});
  const result=pdfFastWebCopy(ast,signal);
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
