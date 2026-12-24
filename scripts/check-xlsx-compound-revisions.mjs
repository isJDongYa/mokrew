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
import {copyFileSync,mkdirSync,mkdtempSync,readFileSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {unzipSync} from 'fflate';

const filename='xlsx-113-compound-revisions.xlsx';
const fixture=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx',filename);
const output=resolve(process.argv[3] ?? 'dist/test-results/xlsx-compound-revisions');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree','node_modules/@mokrew');
const { createXlsxDocumentSession }=await import(pathToFileURL(join(tree,'growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const { xlsxSaveConflictCode }=await import(pathToFileURL(join(tree,'contracts/dist/document-version.js')).href);
const { Host }=await import(pathToFileURL(join(tree,'tree/dist/transport.js')).href);
const original=readFileSync(fixture);
const open=(bytes=original)=>createXlsxDocumentSession(filename,bytes);
const sheetId='workbook:sheet:42';
const identity={guid:'{7195DDB9-736A-4DD3-9126-FAA02E8B81A4}',dateTime:'2026-09-06T10:30:00.000Z',author:'mokrew review'};
const typed=(cell,text)=>({kind:'sheet.setTypedCell',sheetId,cell,content:{kind:'inlineString',value:{kind:'plain',text}}});

test('XLSX-E287 creates one native identity and one revision log for two accepted compound changes',async()=>{
  const document=open();
  const first=document.ast().workbook.revisionHistory;
  assert.ok(first.headers.trackRevisions);
  const result=document.apply({kind:'document.batch',commands:[typed('F4','Reviewed'),typed('F5','Reviewed')],revisionIdentity:identity});
  assert.equal(result.revision,1);
  const pkg=document.ast().workbook.revisionHistory;
  assert.equal(pkg.batches.length,first.batches.length+1);
  const added=pkg.batches.at(-1);
  assert.equal(added.id,identity.guid);
  assert.equal(added.author,identity.author);
  assert.equal(added.dateTime,identity.dateTime);
  assert.deepEqual(added.records.map(row=>[row.reference,row.before.value,row.after.value]),
    [['F4','Review pending','Reviewed'],['F5','Review pending','Reviewed']]);
  assert.deepEqual(added.records.map(row=>row.revisionId),[13,14]);
  document.undo();
  assert.deepEqual(document.serialize(),original);
  document.redo();
  const saved=document.save();
  const reopened=open(saved);
  assert.deepEqual(reopened.ast().workbook.revisionHistory.batches.at(-1),added);
  for (const part of [added.logPart,pkg.headers.partPath]) {
    const schema=await reopened.validateSchema({part});
    assert.equal(schema.checkedParts,1);
    assert.equal(schema.invalidParts,0);
  }
  const archive=unzipSync(saved);
  assert.match(Buffer.from(archive[added.logPart]).toString(),/<rcc rId="13" sId="42">.*?<rcc rId="14" sId="42">/u);
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'xlsx113-native-revision-batch-reopened.xlsx'),saved);
});

test('XLSX-E288 reports a distinct session’s pending draft and a newer saved source through the scoped native runtime',async()=>{
  const folder=mkdtempSync(join(tmpdir(),'mokrew-revision-peer-'));
  let host;
  try {
    const file=join(folder,filename);
    copyFileSync(fixture,file);
    host=await Host.open(join(folder,'state'));
    const dispatch=(name,args)=>host.runtime.dispatch(name,args);
    const workspace=(await dispatch('workspace.add',{name:'Check document peers',path:folder})).id;
    const first=(await dispatch('session.new',{name:'Ledger first owner',workspace})).id;
    const second=(await dispatch('session.new',{name:'Ledger second owner',workspace})).id;
    const left=await dispatch('document.open',{path:file,workspace,session:first});
    const right=await dispatch('document.open',{path:file,workspace,session:second});
    assert.notEqual(left.id,right.id);
    const status=()=>dispatch('document.status',{id:left.id,session:first,workspace});
    assert.deepEqual((await status()).peerChanges,{drafts:0,saved:false});
    await dispatch('document.mode',{id:right.id,session:second,workspace,edit:true});
    await dispatch('document.command',{id:right.id,session:second,workspace,command:typed('F4','Peer review')});
    assert.deepEqual((await status()).peerChanges,{drafts:1,saved:false});
    await dispatch('document.save',{id:right.id,session:second,workspace});
    assert.deepEqual((await status()).peerChanges,{drafts:0,saved:true});
    await dispatch('document.mode',{id:left.id,session:first,workspace,edit:true});
    await dispatch('document.command',{id:left.id,session:first,workspace,command:typed('F4','Locally drafted')});
    await assert.rejects(()=>dispatch('document.save',{id:left.id,session:first,workspace}),error=>error.code===xlsxSaveConflictCode);
    assert.equal((await status()).dirty,true);
    const reopened=open(readFileSync(file));
    assert.equal(reopened.readWorkbookView({view:'grid',sheet:sheetId,rowStart:4,columnStart:6,rowCount:1,columnCount:1}).rows[0].cells[0].value,'Peer review');
  } finally {
    await host?.close();
    rmSync(folder,{force:true,recursive:true});
  }
});
