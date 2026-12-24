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
import { copyFileSync,mkdirSync,readFileSync,renameSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { feedFor,firstValues,rtdFeedFile,rtdFixture,rtdSheet,testRtdPackage,tripleRtd,updatedValues } from './check-xlsx-rtd.mjs';

export const rtdFixtures=[rtdFixture,rtdFeedFile];

export async function checkXlsxRtd({openOffice,reopenSavedOffice,saveDocument,evaluate,ui,until,shot,hit,toggleMax,
  pressEnter,resize,project,savedChecklistSamples,gridValue,passed}) {
  const file=join(project,rtdFixture), feed=join(project,rtdFeedFile);
  const grid='.worksheet-grid:not([hidden])', nameBox='.worksheet-formula-editing input:first-child', formula='.worksheet-formula-editing .worksheet-formula-input';
  const ribbon='.document-ribbon:not([hidden])';
  const menu='.menu-item[aria-label="实时数据连接"], '+ribbon+' button[aria-label="实时数据连接"]';
  const item=label=>'[role=menuitem][aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const ready=(sel,label)=>until(()=>evaluate('Boolean('+ui(sel)+')'),label);
  const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const pick='.path-picker[open]', idle=pick+' .path-picker-list[aria-busy="false"]', address=pick+' .path-picker-toolbar input';

  async function realTimeMenu() {
    await hit('open workbook calculation tools',ribbon+' [role=tab][aria-label="公式"]');
    await hit('open the real-time data connection controls',menu);
  }
  async function authoredFeed() {
    await realTimeMenu();
    await hit('choose the local read-only provider data',item('选择实时数据 JSON 文件'));
    await ready(idle,'open the workspace file picker');
    if (await evaluate(ui(address)+'.value')!==project) {
      await evaluate('(() => { const directory='+ui(address)+'; directory.value='+JSON.stringify(project)+'; directory.form.requestSubmit(); })()');
    }
    const row=idle+' .path-picker-row[data-path='+JSON.stringify(feed)+']';
    await hit('select the external RTD provider data file',row);
    await ready(row+'[aria-selected=true]','confirm chosen RTD fixture path');
    await hit('connect the selected data file',pick+' .path-picker-accept:not(:disabled)');
    await until(()=>evaluate('!'+ui(pick)),'the workbook accepted the data source');
  }
  async function values(v) {
    await gridValue(rtdSheet,'D4',String(v[0]));
    for (const [index,number] of v.entries()) await gridValue(rtdSheet,'DEF'[index]+'5',String(number));
    await gridValue(rtdSheet,'D6',String(v.reduce((a,b)=>a+b,0)));
  }

  await resize(1610,1000);
  await openOffice(rtdFixture,grid);
  await gridValue(rtdSheet,'C2','RTD formulas and live topic values');
  await hit('enable actual workbook editing','button.document-mode[aria-label="编辑"]');
  await ready(nameBox,'mount the Excel-style formula bar');
  await authoredFeed();
  await gridValue(rtdSheet,'D4',String(firstValues[0]));
  await gridValue(rtdSheet,'D7','#N/A');

  await pressEnter(nameBox,'D5');
  await ready(cell('D5')+'.worksheet-active-cell','select the native array anchor');
  await pressEnter(formula,'='+tripleRtd);
  await values(firstValues);
  await shot('xlsx-127-native-rtd-initial-values');
  const publish=payload=>{ writeFileSync(feed+'.pending',payload); renameSync(feed+'.pending',feed) };
  publish('{incomplete publisher record');
  await values(firstValues);
  publish(feedFor(updatedValues));
  await values(updatedValues);
  await shot('xlsx-127-native-rtd-publisher-update');

  await realTimeMenu();
  await hit('apply current calculated RTD results',item('保存这次计算结果'));
  await values(updatedValues);
  await saveDocument();
  testRtdPackage(readFileSync(file));
  await realTimeMenu();
  await hit('disconnect RTD provider',item('断开实时数据'));
  await reopenSavedOffice(rtdFixture,grid);
  await values(updatedValues);
  assert.notEqual(await gridValue(rtdSheet,'D8'),'#N/A');
  await shot('xlsx-127-native-rtd-caches-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,rtdFixture));
    copyFileSync(feed,join(savedChecklistSamples,rtdFeedFile));
  }
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-V312');
}
