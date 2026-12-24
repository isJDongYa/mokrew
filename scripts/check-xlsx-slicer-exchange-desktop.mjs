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
import {copyFileSync} from 'node:fs';
import {join} from 'node:path';

const table='K11-W-source.xlsx',pivot='M07-W-source.xlsx';
export const slicerExchangeFixtures=[
  {source:'xlsx-04-tables-validation-review.xlsx',name:table},
  {source:'xlsx-117-shared-harbor-pivot.xlsx',name:pivot},
];
export async function checkSlicerExchange(ctx){
  const {openOffice,reopenSavedOffice,hit,until,gridValue,ui,evaluate,shot,saveDocument,project,
    passed,resize,toggleMax,mouseClick}=ctx;
  const dir=process.env.MOKREW_EXTERNAL_SLICER_DIR;
  assert.ok(dir,'Set MOKREW_EXTERNAL_SLICER_DIR to design2/xlsx_list/assets/03/U-K11-U-M07');
  // Only overwrite the temporary scenario copies, never the original fixtures.
  for(const file of [table,pivot])copyFileSync(join(dir,file),join(project,file));
  const grid='.worksheet-grid:not([hidden])';
  const wait=sel=>until(()=>evaluate('Boolean('+ui(sel)+')'),sel);
  const choose=async text=>{
    const selector='.worksheet-slicer-item[title="'+text+'"]';
    await hit('edit','.document-mode[aria-label="编辑"]');
    await wait('button'+selector);
    if(text==='Pending'){await mouseClick('td[data-cell="C4"]');await rowCount(6)}
    await mouseClick('button'+selector);
  };
  const save=async file=>{await saveDocument();await reopenSavedOffice(file,grid)};
  const rowCount=count=>wait('.worksheet-filter-summary[data-total="18"][data-visible="'+count+'"]');
  await resize(1536,960);
  await openOffice(table,grid);
  await wait('.worksheet-slicer-item[title="Reviewed"][aria-selected=true]');
  await shot('K11-External-before');
  await choose('Pending');
  await rowCount(12);
  await wait('.worksheet-slicer-item[title="North Pier"][data-no-data=true]');
  await wait('.worksheet-slicer-item[title="Outer Bay"][data-no-data=false]');
  await shot('K11-External-pending');
  await save(table);
  await wait('.worksheet-slicer-item[title="Pending"][aria-selected=true]');
  await shot('K11-External-reopen');
  passed('U-K11-External');await toggleMax(false);
  await openOffice(pivot,grid);
  await gridValue('Shift summary','B6','120');
  await gridValue('Port summary','B6','120');
  await choose('Gate 1');
  await gridValue('Port summary','B6','90');
  await wait('.worksheet-slicer-item[title="Gate 1"][aria-selected=true]');
  await shot('M07-External-gate1');
  await save(pivot);
  await gridValue('Shift summary','B4','10');
  await gridValue('Shift summary','B5','80');
  await gridValue('Shift summary','B6','90');
  await shot('M07-External-reopen');
  passed('U-M07-External');await toggleMax(false);
}
