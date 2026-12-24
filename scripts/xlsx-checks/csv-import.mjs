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
const checkFiles = documentCheck('xlsx', 'csv-import');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
import { createXlsxDocumentSession } from '../xlsx-session.mjs';
const filename = 'xlsx-77-harbor-tabular-intake.xlsx';
const csv = 'xlsx-77-harbor-readings-gb18030.csv';
const external = 'file:///fixture/absent/Forecast%20Feed.xlsx';
const values = [
  ['站号','水位','备注','可用'],
  ['0014',27.5,"北岸;复核 '通过'",true],
  ['0015',19,'两行\n记录',false],
  ['0016',26,'=1+1',true],
];
const decoder = new TextDecoder();

test('XLSX R055/R056/E219–E222 cache states and typed native import to range and new sheet',async () => {
  assert.equal(existsSync(fileURLToPath(external)),false);
  const raw = readFileSync(join(fixtures,csv));
  assert.throws(()=>new TextDecoder('utf-8',{fatal:true}).decode(raw));
  assert.equal(new TextDecoder('gb18030',{fatal:true}).decode(raw),[
    '站号;水位;备注;可用',"'0014';'27.50';'北岸;复核 ''通过''';true",
    "'0015';'19';'两行","记录';false","'0016';'26';'=1+1';1",'',
  ].join('\r\n'));
  const direct = createXlsxDocumentSession(filename,readFileSync(join(fixtures,filename)));
  try {
    const oldCount = direct.ast().workbook.sheets.length;
    assert.throws(()=>direct.apply({kind:'workbook.importDelimitedSheet',name:'Unusable',values:[[Infinity]]}),/finite/u);
    assert.equal(direct.ast().workbook.sheets.length,oldCount);
    const change = direct.apply({kind:'workbook.importDelimitedSheet',name:'接收记录',values});
    assert.deepEqual(change.changedNodeIds,['xlsx:workbook:structure']);
    assert.equal(direct.ast().workbook.sheets.length,oldCount+1);
    assert.ok(direct.undo());
    assert.equal(direct.ast().workbook.sheets.length,oldCount);
    assert.ok(direct.redo());
    assert.equal(direct.ast().workbook.sheets.length,oldCount+1);
  } finally { direct.close() }
  await withDocumentWorkspace(checkFiles.output, 'Harbor tabular intake', async (root, call) => {
    const path = join(root,filename);
    copyFileSync(join(fixtures,filename),path);
    const open = async () => (await call('document.open',{ path })).id;
    const preview = async (id,view,options={}) => (await call('document.preview',{ id,view,...options })).content;
    const edit = (id,command) => call('document.command',{ id,command });
    const original = unzipSync(readFileSync(path));
    const sheets = async id => (await preview(id,'workbench')).workbook.sheets;
    async function states(id) {
      const rows = (await preview(id,'workbook-package',{section:'data-sources'})).rows;
      const books = rows.filter(row=>row.kind==='external-book').map(row=>[row.title,row.target,row.cacheState]);
      assert.deepEqual(books,[
        ['North Station Readings.xlsx','file:///fixture/absent/North%20Station%20Readings.xlsx','saved'],
        ['Forecast Feed.xlsx',external,'unavailable'],
      ]);
      assert.equal(rows.filter(row=>row.kind==='external-cell').length,5);
      assert.ok(rows.some(row=>row.kind==='external-cell' && row.value==='27.625'));
    }
    async function grid(id,sheet,rowStart,columnStart) {
      return (await preview(id,'grid',{sheet,rowStart,rowCount:4,columnStart,columnCount:4})).rows.map(row=>row.cells.map(cell=>cell.value));
    }
    const id = await open();
    const sheet = (await sheets(id))[0].id;
    await states(id);
    await call('document.mode',{ id,edit:true });
    await assert.rejects(()=>edit(id,{kind:'workbook.importDelimitedSheet',name:'Invalid',values:[[]]}));
    assert.ok(!(await sheets(id)).some(sheet=>sheet.name==='Invalid'));
    await edit(id,{kind:'sheet.setRange',sheet,startCell:'H3',values});
    await edit(id,{kind:'workbook.importDelimitedSheet',name:'接收记录',values});
    const addition = (await sheets(id)).find(sheet=>sheet.name==='接收记录');
    assert.ok(addition);
    await call('document.save',{ id });
    const saved = unzipSync(readFileSync(path));
    for (const part of Object.keys(original).filter(part=>part.includes('/externalLinks/'))) {
      assert.deepEqual(saved[part],original[part],part);
    }
    const originals = Object.keys(original);
    const created = Object.keys(saved).find(part=>!originals.includes(part) && /\/worksheets\/.+\.xml$/u.test(part));
    assert.ok(created);
    const sheetXml = decoder.decode(saved[created]);
    assert.match(sheetXml,/<c r="A2" t="inlineStr"><is><t>0014<\/t><\/is><\/c>/u);
    assert.match(sheetXml,/<c r="B2"><v>27\.5<\/v><\/c>/u);
    assert.match(sheetXml,/<c r="D3" t="b"><v>0<\/v><\/c>/u);
    assert.match(sheetXml,/<c r="C4" t="inlineStr"><is><t>=1\+1<\/t><\/is><\/c>/u);
    assert.doesNotMatch(sheetXml,/<f[ >]/u);
    await call('document.discard',{ id });
    const reopened = await open();
    await states(reopened);
    const actual = values.map(row=>row.map(value=>typeof value==='boolean'?(value?'TRUE':'FALSE'):String(value)));
    assert.deepEqual(await grid(reopened,sheet,3,8),actual);
    assert.deepEqual(await grid(reopened,addition.id,1,1),actual);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-77-native-csv-intake-reopened.xlsx'));
  });
});
