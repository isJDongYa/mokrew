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
import { installed, documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'zoom-persistence');
const {worksheetZoomEdits}=await installed('growth.document.xlsx/dist/ui/sheet-zoom-state.js');
const fixtures=checkFiles.fixtures;
const name='xlsx-01-operations-workbook.xlsx',first='workbook:sheet:1',second='workbook:sheet:2';
const original=readFileSync(resolve(fixtures,name));
const agent=(doc,id=first)=>doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'sheet',sheetId:id}}).xlsx.views.items[0];
const sheets=doc=>doc.ast().workbook.sheets.map(({id})=>({id,view:agent(doc,id)}));
const command=(value,field='zoomScaleNormal')=>{
  const tag=value===null?'null':'number';
  return {kind:'sheet.setViewState',sheetId:first,workbookViewId:0,zoomScale:value,[field]:value,
    commandVersion:1,requires:['argumentProfiles'],
    argumentProfile:'sheetId=string,workbookViewId=number,zoomScale='+tag+','+field+'='+tag};
};

test('U-I13 coalesce per-sheet zoom at save, preserve unrelated parts and undo both sheets together', async()=>{
  const doc=open(name,original),draft=worksheetZoomEdits(),[a,b]=sheets(doc);
  const before=doc.state();
  draft.record(a,75);draft.record(a,85);draft.record(a,75);
  draft.record(b,125);
  assert.deepEqual(doc.state(),before);assert.deepEqual(Buffer.from(doc.serialize()),original);
  const applied=[];
  const apply=async c=>{applied.push(c);doc.apply(c)};
  await draft.flush(sheets(doc),apply);
  assert.equal(applied.length,1);assert.equal(applied[0].kind,'document.batch');
  assert.deepEqual(applied[0].commands.map(x=>[x.sheetId,x.zoomScale,x.zoomScaleNormal]),[[first,75,75],[second,125,125]]);
  const bytes=doc.serialize();
  const input=unzipSync(original),output=unzipSync(bytes);
  assert.deepEqual(Object.keys(output).sort(),Object.keys(input).sort());
  for(const key of Object.keys(input))if(!/^xl\/worksheets\/sheet[12].xml$/u.test(key))assert.deepEqual(output[key],input[key],key);
  const reopened=open(name,bytes);
  assert.equal(agent(reopened).zoomScaleNormal,75);assert.equal(agent(reopened,second).zoomScale,125);
  assert.ok(doc.undo());assert.equal(agent(doc).zoomScale,undefined);assert.equal(agent(doc,second).zoomScale,undefined);
  await draft.flush(sheets(doc),apply);assert.equal(applied.length,1);
  assert.deepEqual(Buffer.from(doc.serialize()),original);
  assert.ok(doc.redo());assert.equal(agent(doc).zoomScale,75);assert.equal(agent(doc,second).zoomScale,125);
});

test('U-I13 retries retain only pending intentions, stale sheet zoom never overwrites a newer AST',async()=>{
  const doc=open(name,original),draft=worksheetZoomEdits(),[a,b]=sheets(doc);
  draft.record(a,75);draft.record(a,100);
  const apply=async c=>doc.apply(c);
  await draft.flush(sheets(doc),async()=>assert.fail('return to initial zoom is a no-op'));
  draft.record(a,115);draft.record(b,125);
  await assert.rejects(draft.flush(sheets(doc),async()=>{throw Error('conflict')}),/conflict/);
  doc.apply(command(150));
  await draft.flush(sheets(doc),apply);
  assert.equal(agent(doc).zoomScale,150);assert.equal(agent(doc,second).zoomScale,125);
  await draft.flush(sheets(doc),async()=>assert.fail('double flush'));
  draft.record(sheets(doc)[0],100);await draft.flush(sheets(doc),apply);
  const xml=strFromU8(unzipSync(doc.serialize())['xl/worksheets/sheet1.xml']);
  assert.doesNotMatch(xml,/zoomScale/u);
  assert.equal(agent(open(name,doc.serialize())).zoomScaleNormal,undefined);
});

test('U-I13 versioned Agent zoom profiles are visible from the sheet AST, atomic on invalid ranges',()=>{
  for(const field of ['zoomScaleNormal','zoomScalePageLayoutView','zoomScaleSheetLayoutView']){
    const doc=open(name,original);
    for(const value of [10,400,null]){
      doc.apply(command(value,field));
      const view=agent(open(name,doc.serialize()));
      assert.equal(view.workbookViewId,0);assert.equal(view.zoomScale,value??undefined);
      assert.equal(view[field],value??undefined);
    }
    for(const invalid of [9,401,3.5]){
      const state=doc.state();
      assert.throws(()=>doc.apply({kind:'document.batch',commands:[command(120,field),command(invalid,field)]}));
      assert.deepEqual(doc.state(),state);
    }
  }
});
