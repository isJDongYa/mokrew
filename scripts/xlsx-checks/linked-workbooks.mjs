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
import { documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('xlsx', 'linked-workbooks');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, readFileSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
import { createXlsxDocumentSession } from '../xlsx-session.mjs';
const filename='xlsx-87-harbor-linked-workbooks.xlsx';
const upstream='xlsx-87-authorized-metrology.xlsx';
const part='xl/externalLinks/upstream.xml';
const pending='xl/externalLinks/forecast.xml';
const oldTarget='file:///fixture/absent/North%20Station%20Readings.xlsx';
const reportRequest={view:'workbook-package',section:'data-sources'};
const nativeRange={kind:'sheet.setQueryTableRange',sheetId:'workbook:sheet:1',part:'xl/cached-query.xml',range:'A4:B7'};
const snapshots=[
  ['North Station','A5','n','31.875'],['North Station','B5','str','Rebuilt pressure gate'],
  ['North Station','C5','b','0'],['North Station','D5','e','#DIV/0!'],
  ['Harbor History','A2','str','2026 Historical archive'],
];
const cells=(rows,source=part)=>rows.filter(row=>row.kind==='external-cell'&&row.part===source)
  .map(row=>[row.sheet,row.reference,row.dataType,row.value]);
const book=(rows,source=part)=>rows.find(row=>row.kind==='external-book'&&row.part===source);
const check=(rows,reference)=> {
  assert.deepEqual([book(rows).title,book(rows).target,book(rows).cacheState],[upstream,reference,'saved']);
  assert.deepEqual(cells(rows),snapshots);
  const query=rows.find(row=>row.kind==='query');
  assert.deepEqual([query.part,query.reference,query.detail],['xl/cached-query.xml','A4:B7',['Station · 1','North gate · 2']]);
};

test('XLSX E226–E230 native relink, authorized cache refresh, query-table range, and no-data preservation',async()=>{
  assert.equal(existsSync(fileURLToPath(oldTarget)),false);
  const dest=join(fixtures,filename);
  const input=readFileSync(dest);
  const original=unzipSync(input);
  const sourceBytes=readFileSync(join(fixtures,upstream));
  const command=(kind,path,options={})=>({kind,part,path,base64:sourceBytes.toString('base64'),...options});
  const native=createXlsxDocumentSession(dest,input);
  try {
    const source=join(fixtures,upstream);
    const rows=()=>native.inspectPackage(reportRequest).rows;
    assert.deepEqual([book(rows()).target,book(rows()).cacheState],[oldTarget,'saved']);
    assert.equal(book(rows(),pending).cacheState,'unavailable');
    assert.throws(()=>native.apply(command('workbook.refreshLinkedWorkbook',source)),/current local link target/u);
    assert.throws(()=>native.apply(command('workbook.replaceLinkedWorkbook',dest)),/cannot link to itself/u);
    assert.deepEqual(native.apply(command('workbook.replaceLinkedWorkbook',source)).changedParts,['xl/externalLinks/_rels/upstream.xml.rels']);
    assert.equal(cells(rows())[0][3],'27.625');
    assert.deepEqual(native.apply(command('workbook.refreshLinkedWorkbook',source)).changedParts,[part]);
    assert.equal(native.apply(command('workbook.refreshLinkedWorkbook',source)).changed,false);
    assert.deepEqual(native.apply(nativeRange).changedParts,['xl/tables/soundings.xml']);
    check(rows(),pathToFileURL(source).href);
    native.apply(command('workbook.replaceLinkedWorkbook',source,{part:pending}));
    assert.deepEqual(native.apply(command('workbook.refreshLinkedWorkbook',source,{part:pending})).changedParts,[pending]);
    assert.equal(book(rows(),pending).cacheState,'saved');
    assert.ok(cells(rows(),pending).some(row=>row.join(':')==='Projected weather:B2:n:4.25'));
    assert.ok(native.undo());
    assert.equal(book(rows(),pending).cacheState,'unavailable');
    assert.ok(native.redo());
  } finally { native.close() }

  await withDocumentWorkspace(checkFiles.output, 'Authorized harbor source', async (root, call) => {
    const path=join(root,filename);
    const source=join(root,upstream);
    copyFileSync(dest,path);
    copyFileSync(join(fixtures,upstream),source);
    const open=async()=>(await call('document.open',{path})).id;
    const report=async id=>(await call('document.preview',{id,...reportRequest})).content.rows;
    const id=await open();
    await call('document.mode',{id,edit:true});
    for (const operation of [command('workbook.replaceLinkedWorkbook',source),command('workbook.refreshLinkedWorkbook',source),nativeRange]) {
      await call('document.command',{id,command:operation});
    }
    await call('document.save',{id});
    const after=unzipSync(readFileSync(path));
    const delta=Object.keys(original).filter(name=>!Buffer.from(original[name]).equals(after[name])).sort();
    assert.deepEqual(delta,[part,'xl/externalLinks/_rels/upstream.xml.rels','xl/tables/soundings.xml'].sort());
    const xml=new TextDecoder().decode(after[part]);
    assert.match(xml,/<(?:\w+:)?cell r="A5" t="n"><(?:\w+:)?v>31\.875/u);
    assert.match(xml,/2026 Historical archive/u);
    assert.match(new TextDecoder().decode(after['xl/tables/soundings.xml']),/ref="A4:B7"/u);
    await call('document.discard',{id});
    rmSync(source);
    const reopened=await open();
    check(await report(reopened),pathToFileURL(source).href);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-87-native-refreshed-reopened.xlsx'));
  });
});
