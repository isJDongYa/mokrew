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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.env.MOKREW_XLSX_FIXTURES??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
const name='xlsx-117-shared-harbor-pivot.xlsx';
const source=readFileSync(join(fixtures,name));
const sheets=doc=>doc.readWorkbookView({view:'workbench'}).workbook.sheets;
const view=doc=>sheets(doc).flatMap(s=>s.pivotReports.map(p=>[s.name,p.name,p.reference,p.cacheId]));
const batch=(...commands)=>({kind:'document.batch',commands});
const sample=(title,run)=>test(title,async()=>{
  const doc=open(name,source);
  const port=sheets(doc)[1];
  const base={sheetId:port.id,pivotId:port.pivotReports[0].id};
  const reject=(edit,reason)=>{
    const old=doc.ast();
    assert.throws(()=>doc.apply(edit),reason);
    assert.equal(doc.ast(),old);
  };
  try{
    await run(doc,base,reject);
    const result=view(doc);
    for(const mode of ['full','incremental']){
      const copy=open(name,doc.compile({mode}).bytes);
      try{
        assert.deepEqual(view(copy),result);
        assert.equal((await copy.validateSchema({})).invalidParts,0);
      }finally{copy.close()}
    }
  }finally{doc.close()}
});
sample('Pivot ownership moves atomically with the result and never displaces occupied cells',async(doc,base,reject)=>{
  const move=(destinationSheet,destination='A3')=>({...base,kind:'sheet.setPivotOptions',destinationSheet,destination});
  const add={kind:'workbook.addSheet',name:'Third'};
  reject(move('Source data'),/重叠/);
  reject(move('Shift summary'),/重叠/);
  reject(batch(add,move('Third','XFD1048576')),/.+/);
  assert.equal(sheets(doc).length,3);
  const original=view(doc);
  doc.apply(batch(add,move('Third','B6')));
  assert.deepEqual(view(doc),[original[1],['Third','PortTotals','B6:C9',1]]);
  assert.ok(doc.undo());assert.deepEqual(view(doc),original);
  assert.ok(doc.redo());
});
sample('Shared reports isolate before a local calculation and roll back an invalid expression',async(doc,base,reject)=>{
  const refresh={...base,kind:'sheet.refreshPivotCache',isolate:true,separateCache:true,sourceRange:'A1:E7'};
  const calculation=formula=>({...base,kind:'sheet.setPivotCalculation',mode:'field',name:'Double',formula});
  reject(calculation('Amount*2'),/共享缓存/);
  reject(batch(refresh,calculation('Amount/0')),/除数/);
  const original=view(doc);
  doc.apply(batch(refresh,calculation('Amount*2')));
  assert.deepEqual(view(doc),[['Port summary','PortTotals','A3:B6',2],original[1]]);
  assert.ok(doc.undo());assert.deepEqual(view(doc),original);
  assert.ok(doc.redo());
});
