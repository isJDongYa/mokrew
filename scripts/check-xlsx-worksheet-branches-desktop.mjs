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
import { readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { editWorkbook } from './xlsx-edit-mode.mjs';
import { inspectRegularSave } from './xlsx-review-panel.mjs';
import { createXlsxDocumentSession as open } from './xlsx-session.mjs';
import { family,fixture,patch,sheet,ledger } from './xlsx-review-fixtures.mjs';

const guarded='xlsx-39-transitional-inactive.xlsx';
const locked='xl/worksheets/locked.xml';
const controls=[guarded,...(process.env.MOKREW_XLSX_BRANCH_GUARD?.split(',')??[])];
export const branchFixtures=[family('strict'),family('transitional'),{
  name:guarded,create:path=>writeFileSync(path,patch(fixture('transitional'),{
    [locked]:xml=>xml.replace('<x:sheetData/>','<x:sheetData><x:row r="9"><x:c r="H9"><x:v>924</x:v></x:c></x:row></x:sheetData>'),
  })),
},...controls.slice(1)];

export async function checkWorksheetBranches(ctx) {
  const {openOffice,resize,gridValue,until,hit,ui,evaluate,project,toggleMax,savedChecklistSamples,
    pressEnter,saveDocument,reopenSavedOffice}=ctx;
  await resize(1440,920);
  for(const fixture of branchFixtures) {
    const file=typeof fixture==='string'?fixture:fixture.name;
    const profile=file.split('-')[2],id=file.replace(/\.xlsx$/,'');
    const path=join(project,file),before=readFileSync(path);
    await openOffice(file,'.worksheet-grid');
    await gridValue('Calibration','B4','14');
    await editWorkbook(ctx);
    const rows=await inspectRegularSave(ctx,path,id+'-review');
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,id+'.txt'),rows.join('\n'));
    for(const row of rows)assert.ok(row.includes(sheet+' · sheet-protected'));
    if(controls.includes(file)){
      for(const row of rows)assert.ok(row.includes(sheet+'!H9 · branch-alternative-only'));
    }else{
      for(const [i,code] of ['recipient-may-read-empty','recipient-reads-choice'].entries()){
        for(const ref of ['A1','A3','B3','A4','B4'])assert.ok(rows[i].includes(sheet+'!'+ref+' · '+code));
      }
      assert.ok(rows[0].includes(sheet+' · protected-range-descriptors'));
    }
    await gridValue('Survey Ledger','B4','5');
    await pressEnter('.worksheet-formula > input:first-child','B4');
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==="B4"'),'select Ledger B4');
    await pressEnter('.worksheet-formula-input','9');
    await gridValue('Survey Ledger','B6','27');
    for(const [label,value] of [['撤销','23'],['重做','27']]){
      await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
      await gridValue('Survey Ledger','B6',value);
    }
    assert.deepEqual(readFileSync(path),before);
    await saveDocument(90000);
    await reopenSavedOffice(file,'.worksheet-grid',90000);
    await gridValue('Survey Ledger','B6','27');
    await gridValue('Calibration','B4','14');
    const bytes=readFileSync(path);
    assert.notDeepEqual(bytes,before);
    assert.deepEqual(unzipSync(bytes)[locked],unzipSync(before)[locked]);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,file),bytes);
    const b=open(file,bytes,{preview:false});
    try{
      const lockedSheet=b.ast().worksheets.get(sheet);
      assert.equal(lockedSheet.cells.length,5);
      assert.equal(lockedSheet.cells.find(c=>c.reference==='B4').content.value,14);
      assert.equal(lockedSheet.protection.sheet,true);
      assert.deepEqual(lockedSheet.protectedRanges[0].ranges,['B4:C4','E6']);
      assert.equal(b.ast().source.standard.profile,profile);
      assert.equal(b.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:ledger,cell:'B6'}}).xlsx.cell.value,27);
    }finally{b.close();}
    await toggleMax(false);
  }
}
