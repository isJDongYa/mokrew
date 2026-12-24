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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const filename = 'xlsx-62-soundings-standard-parts.xlsx';
const dialog = '.workbook-package-dialog[open]';
const body = dialog+' .workbook-package-records';
const grid = '.worksheet-grid';
const registered = [
  ['rCalculationOrder','calcChain','xl/inspection-order.xml'],
  ['rMapDefinitions','xmlMaps','xl/sounding-maps.xml'],
  ['rVolatileReadings','volatileDependencies','xl/volatile-readings.xml'],
  ['rIndividualCells','tableSingleCells','xl/worksheet-soundings.xml'],
  ['rSavedQuery','queryTable','xl/cached-query.xml'],
];
export const xlsxStandardPartFixtures = [filename];

export async function checkXlsxStandardParts(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,valueOf,toggleMax,project,savedChecklistSamples,
    ui,passed,gridValue } = context;
  const path = join(project,filename);
  const source = unzipSync(readFileSync(path));
  const display = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  async function openInspection() {
    await hit('open workbook File actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('inspect authored workbook catalog','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('show standard part relationships',dialog + ' [data-workbook-package-section="relationships"]');
  }
  async function filter(query) {
    await valueOf(dialog+' input[type=search]',query);
    await hit('find standard package record',dialog+' button[aria-label="查找"]');
  }
  const close = () => hit('close the workbook parts inspector',dialog+' button[aria-label="关闭"]');
  const edit = () => hit('enable workbook native editing','.document-mode[aria-label="编辑"]');

  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','SOUNDINGS STANDARD PARTS');
  await gridValue('Intake Ledger','D9','94');
  await gridValue('Field Notes','A1','INTAKE FIELD NOTES');
  await until(()=>evaluate('Boolean('+ui('.worksheet-drawings .office-chart')+')'),'paint workbook chart with a registered native drawing and companion');
  await shot('checklist-xlsx-62-chart-package-paint');
  await gridValue('Intake Ledger','B5','14');
  await edit();
  await openInspection();
  for (const [id,role,part] of registered) {
    await filter(id);
    for (const term of [id,'/'+role,part,'Internal']) await display(body,term);
  }
  await shot('checklist-xlsx-62-query-table-part-relationship');
  await hit('show independently typed part',dialog+' [data-workbook-package-section="parts"]');
  await filter('xl/worksheet-soundings.xml');
  await display(body,'application/vnd.openxmlformats-officedocument.spreadsheetml.tableSingleCells+xml');
  await display(body,'Override');
  await shot('checklist-xlsx-62-single-map-part');
  await close();

  await hit('open workbook view tools','[role=tab][aria-label="视图"]');
  await hit('change native sheet view gridlines','.document-ribbon button[aria-label="网格线"]');
  await until(()=>evaluate(ui(grid)+'?.dataset.gridlines === "false"'),'grid lines removed in the current view');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  for (const [, ,part] of registered) assert.deepEqual(saved[part],source[part],part);
  await reopenSavedOffice(filename,grid);
  await gridValue('Intake Ledger','B5','14');
  await gridValue('Intake Ledger','D9','94');
  await until(()=>evaluate(ui(grid)+'?.dataset.gridlines === "false"'),'disk reopen reads native gridline setting');
  await shot('checklist-xlsx-62-native-view-reopened');
  await edit();
  await openInspection();
  await filter('rCalculationOrder');
  await display(body,'xl/inspection-order.xml');
  await close();
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-62-desktop-standard-parts-reopened.xlsx'));
  }
  passed('XLSX-V001');
}
