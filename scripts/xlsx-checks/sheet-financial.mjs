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
const checkFiles = documentCheck('xlsx', 'sheet-financial');
import { xlsxPart } from '../xlsx-session.mjs';
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
import { createXlsxDocumentSession } from '../xlsx-session.mjs';
const {parseXlsxCurrencyEntry}=await xlsxPart('spreadsheet/currencyEntry.js');
const workbook='xlsx-108-harbor-budget-comparison.xlsx';
const source=readFileSync(join(fixtures,workbook));
const sheet='workbook:sheet:1';
const peer='workbook:sheet:2';
const project={view:'grid',sheet,compareSheet:peer,rowStart:1,rowCount:10,columnStart:1,columnCount:6};
const freeze={view:'selection-edit',operation:'freeze-formulas',sheet,ranges:['F4:F6']};
const currency={view:'number-format',action:'currency-entry',sheet,locale:'en-US'};
const differences=result=>Object.fromEntries(result.differences.map(({cell,kind})=>[cell,kind]));

test('XLSX E275–E277 workbook differences, explicit numeric freeze and format-bound currencies',async()=>{
  const direct=createXlsxDocumentSession(workbook,source);
  const quote={kind:'sheet.setCell',sheet,cell:'E8',value:'USD 1,234.567'};
  function currencyEdits(read) {
    const transform=(cell,input)=>read({...currency,cell,input});
    const usd=transform('E4','USD 1,234.567');
    const euro=transform('E5','(€ 1.234,56)');
    return Promise.all([usd,euro,transform('E6','€ 10,00'),transform('E7','USD 120.75'),transform('E5','€ 1,234,56')]);
  }
  const verifyAmounts=values=>assert.deepEqual(values,[{value:1234.567},{value:-1234.56},{},{},{}]);
  let expectations;
  try {
    assert.deepEqual(differences(direct.readWorkbookView(project)),{
      B4:'different',F4:'different',F5:'different',B6:'different',F7:'different',A8:'only-other',A7:'only-here',
    });
    const mirror=differences(direct.readWorkbookView({...project,sheet:peer,compareSheet:sheet}));
    assert.equal(mirror.A8,'only-here');
    assert.equal(mirror.A7,'only-other');
    assert.equal(mirror.B6,'different','same displayed result with different authored formula');
    assert.ok(!Object.hasOwn(mirror,'B5'),'unchanged values stay unmarked');
    verifyAmounts(await currencyEdits(request=>direct.readWorkbookView(request)));
    assert.equal(parseXlsxCurrencyEntry('¥ 2,003.250','¥#,##0.00','zh-CN'),2003.25);
    assert.equal(parseXlsxCurrencyEntry('1\u202f234,50 €','[$€-40C] #,##0.00','en-US'),1234.5);
    assert.equal(parseXlsxCurrencyEntry('-€ 1,25','[$€-407] #,##0.00;([$USD-409] #,##0.00)','en-US'),undefined);
    assert.equal(parseXlsxCurrencyEntry('INR 12,34,567.5','[$INR-439] #,##0.00','en-US'),1234567.5);
    assert.equal(parseXlsxCurrencyEntry('INR 1,234,567.5','[$INR-439] #,##0.00','en-US'),undefined);
    assert.equal(parseXlsxCurrencyEntry('USD 12.5','"USD" 0.00%','en-US'),undefined);
    const plan=direct.readWorkbookView(freeze);
    assert.deepEqual(plan.values,[{cell:'F4',value:1893.625},{cell:'F5',value:555}]);
    assert.equal(plan.skipped,1);
    const command={kind:'document.batch',commands:[...plan.commands,{kind:'sheet.setCell',sheet,cell:'E4',value:1234.567},
      {kind:'sheet.setCell',sheet,cell:'E5',value:-1234.56},{kind:'sheet.setCell',sheet,cell:'E6',value:'€ 10,00'},
      {kind:'sheet.setCell',sheet,cell:'E7',value:'USD 120.75'},quote]};
    assert.equal(direct.ast().worksheets.get(sheet).cells.find(cell=>cell.reference==='F4').formula.kind,'normal','preview is read-only');
    assert.ok(direct.apply(command).changed);
    assert.ok(direct.undo());
    assert.equal(direct.ast().worksheets.get(sheet).cells.find(cell=>cell.reference==='F4').formula.kind,'normal');
    assert.ok(direct.redo());
    expectations=new Map(direct.ast().worksheets.get(sheet).cells
      .filter(cell=>['E4','E5','E6','E7','E8','F4','F5','F6','F7'].includes(cell.reference))
      .map(cell=>[cell.reference,desc(cell)]));
    assert.deepEqual(expectations.get('F4'),['number',1893.625,undefined]);
    assert.deepEqual(expectations.get('F5'),['number',555,undefined]);
    assert.deepEqual(expectations.get('F6'),['error','#DIV/0!','1/0']);
    assert.deepEqual(expectations.get('F7'),['number',3787.25,'F4*2']);
  } finally {direct.close()}

  await withDocumentWorkspace(checkFiles.output, 'Authorized budget', async (root, dispatch) => {
    const path=join(root,workbook);
    copyFileSync(join(fixtures,workbook),path);
    const open=async()=>(await dispatch('document.open',{path})).id;
    const preview=async(id,request)=>(await dispatch('document.preview',{id,...request})).content;
    const id=await open();
    await dispatch('document.mode',{id,edit:true});
    const plan=await preview(id,freeze);
    verifyAmounts(await currencyEdits(request=>preview(id,request)));
    await dispatch('document.command',{id,command:{kind:'document.batch',commands:[...plan.commands,
      ...[['E4',1234.567],['E5',-1234.56],['E6','€ 10,00'],['E7','USD 120.75']].map(([cell,value])=>({kind:'sheet.setCell',sheet,cell,value})),quote]}});
    await dispatch('document.save',{id});
    const initial=unzipSync(source);
    const saved=unzipSync(readFileSync(path));
    for(const key of ['xl/styles.xml','xl/worksheets/sheet2.xml']) assert.deepEqual(saved[key],initial[key],key);
    assert.match(Buffer.from(saved['xl/workbook.xml']).toString(),/forceFullCalc="1"/u);
    await dispatch('document.discard',{id});
    const id2=await open();
    const reopened=createXlsxDocumentSession(workbook,readFileSync(path));
    try {
      for(const cell of reopened.ast().worksheets.get(sheet).cells) if(expectations.has(cell.reference))
        assert.deepEqual(desc(cell),expectations.get(cell.reference),cell.reference);
      assert.equal((await reopened.validateSchema({})).invalidParts,0);
    } finally {reopened.close()}
    const view=await preview(id2,project);
    assert.equal(differences(view).E4,'only-here');
    assert.equal(differences(view).F4,'different');
    assert.equal(view.rows.flatMap(row=>row.cells).find(cell=>cell.ref==='E4').value,'USD 1,234.57');
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-108-native-budget-reopened.xlsx'));
  });
});

function desc(cell) {
  const content=cell.content;
  const value=content?.kind==='inlineString'?content.value.text:content?.kind==='error'?content.code:content?.value;
  return [content?.kind,value,cell.formula?.text];
}
