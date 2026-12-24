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
import { documentCheck, installed } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'inspection-copies');
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join} from 'node:path';
import { test } from 'node:test';
import { strFromU8, unzipSync } from 'fflate';
const { create } = await installed('growth.document.docx/dist/format.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import { linkedFieldFixtures } from '../docx-linked-field-cases.mjs';
import { sha, main } from '../docx-edition-inputs.mjs';
import { name, inspectionInput, verifyCopy } from '../docx-inspection-copies.mjs';

const input=checkFiles.root;
const output=checkFiles.output;
const read=name=>readFileSync(join(input,'__echoink_document_fixtures__','docx',name));
const save=(file,bytes)=>writeFileSync(join(output,file),bytes);

const bytes=read(name),original=inspectionInput(bytes);

test('SV-13 two independent inspection copies, including unsaved changes, preserve the live working state',async()=>{
  const d=open(name,original);
  const live='Retained unsaved handover';
  assert.ok(d.apply({kind:'word.insertParagraph',text:live}).changed);
  const source=d.ast(),before=d.state(),saved=sha(d.serialize()),receipts={};
  const projected=d.preview({reviewMode:'final'}).word;
  assert.equal(source.word.revisions.length,6);
  assert.ok(!projected.blocks.some(b=>b.runs?.some(r=>r.revision)));
  const scope=d.inspectionScope();
  assert.equal(scope.reviewers,2);
  assert.equal(scope.metadata.length,2);
  assert.equal(scope.external,1);
  assert.equal(scope.hiddenRuns,1);
  assert.equal(scope.linkedFields,1);
  for(const mode of ['reviewers','clean']){
    let copy;
    d.publishInspectionCopy(mode,value=>{assert.equal(copy,undefined);copy=value});
    receipts[mode]=await verifyCopy(copy,mode==='clean');
    assert.ok(strFromU8(unzipSync(copy)[main]).includes(live));
    assert.strictEqual(d.ast(),source);
    assert.deepEqual(d.state(),before);
    assert.equal(sha(d.serialize()),saved);
    save(mode+'.docx',copy);
  }
  assert.equal(sha(read(name)),sha(bytes));
  assert.ok(d.undo());
  assert.ok(!d.ast().word.blocks.some(p=>p.text===live));
  assert.ok(d.redo());
  assert.ok(d.ast().word.blocks.some(p=>p.text===live));
  d.close();
  save('inspection-source.docx',original);
  save('copies.json',JSON.stringify({input:sha(original),scope,receipts},null,2));
});

test('SV-13 final view inspection and targeted publication pass through the format driver',async()=>{
  const driver=create(),id='inspect';
  try{
    await driver.open({id,name,bytes:original,history:[],cursor:0,cleanCursor:0});
    const inspect=()=>driver.project(id,{view:'word-document-inspection',reviewMode:'final'});
    const report=await inspect();
    assert.equal(report.comments.length,1);
    assert.equal(report.revisions.length,6);
    assert.equal(report.scope.reviewers,2);
    assert.equal(report.scope.external,1);
    assert.equal(report.people.reviewers.length,2);
    assert.equal(report.comments[0].author,'Inez Ramos');
    let bytes;
    await driver.project(id,{view:'word-inspection-copy',mode:'clean',publish:value=>{bytes=value}});
    await verifyCopy(bytes,true);
    assert.deepEqual(await inspect(),report);
  }finally{await driver.release()}
});

test('SV-13 a linked cache keeps its visible result while clearing field paths, metadata and the old thumbnail',async()=>{
  const [master]=linkedFieldFixtures;
  const source=read(master),d=open(master,source);
  assert.equal(sha(source),'a41e96ae161dc0d0683fbb9c0cf8a96f17898d43f27dcbb9f5b0defa427cddb6');
  const before=d.inspectionScope();
  assert.equal(before.linkedFields,5);
  assert.equal(before.metadata.length,3);
  let bytes;
  d.publishInspectionCopy('clean',value=>{bytes=value});
  const result=open(master,bytes),parts=unzipSync(bytes),xml=strFromU8(parts[main]);
  assert.match(xml,/Previous approved excerpt/u);
  assert.match(xml,/Earlier diagram placeholder/u);
  assert.doesNotMatch(xml,/INCLUDETEXT|INCLUDEPICTURE|\bLINK\b|\bRD\b|docx-72-/u);
  assert.ok(result.ast().word.contentsTables.length);
  assert.equal(result.inspectionScope().linkedFields,0);
  for(const path of before.metadata)assert.equal(parts[path],undefined);
  assert.equal((await result.validateSchema()).issueCount,0);
  save('links-clean.docx',bytes);
  assert.equal(sha(d.serialize()),sha(source));
  result.close();
  d.close();
});

test('SV-13 incomplete, unconfirmed and cancelled operations publish nothing',()=>{
  const d=open(name,inspectionInput(bytes,true));
  const source=d.ast(),before=d.state();
  let copies=0;
  const publish=()=>copies++;
  assert.throws(()=>d.publishInspectionCopy('clean',publish),/未生成副本/u);
  assert.throws(()=>d.publishInspectionCopy('other',publish),/范围/u);
  assert.throws(()=>d.publishInspectionCopy('clean',publish,AbortSignal.abort()),{name:'AbortError'});
  assert.strictEqual(d.ast(),source);
  assert.deepEqual(d.state(),before);
  d.close();
  const signed='docx-41-signed-ledger.docx',s=open(signed,read(signed));
  assert.throws(()=>s.publishInspectionCopy('clean',publish),/未签名/u);
  s.close();
  assert.equal(copies,0);
});
