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
import { createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const filename = 'xlsx-64-harbor-audit-checkpoint.xlsx';
const restored = filename.replace('.xlsx','-restored.xlsx');
const packageDialog = '.workbook-package-dialog[open]';
const versions = '.xlsx-file-versions[open]';
const grid = '.worksheet-grid';
const media = 'xl/media/stale-gauge.png';
const candidates = ['customXml/previous-survey.xml','customXml/_rels/previous-survey.xml.rels',media];
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
export const xlsxHistoryCleanupFixtures = [filename];

export async function checkXlsxHistoryCleanup(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,click,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue } = context;
  const file = join(project,filename);
  const backup = join(project,restored);
  const initial = readFileSync(file);
  const first = unzipSync(initial);
  const contains = (selector,value) => until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'show '+value);
  const edit = () => hit('open native spreadsheet edit mode','.document-mode[aria-label="编辑"]');
  const close = dialog => hit('close workbook panel',dialog+' button[aria-label="关闭"]');
  async function menu(label) {
    await hit('open workbook File actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('open '+label,'[role=menuitem][aria-label='+JSON.stringify(label)+']');
  }
  async function inspect() {
    await menu('检查工作簿封装');
    await hit('preview resources eligible for cleanup',packageDialog+' [data-workbook-package-section="unreferenced"]');
    for (const [name,reason] of [[candidates[0],'unlinked'],[candidates[1],'relationship-part'],[candidates[2],'unreachable']]) {
      await contains(packageDialog+' [data-workbook-unreferenced="'+reason+'"]',name);
    }
    const panel = packageDialog+' .workbook-package-records';
    const all = await evaluate(ui(panel)+'.innerText');
    assert.doesNotMatch(all,/current-survey\.xml/u);
    assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(panel+' [data-workbook-unreferenced]')+').length'),3);
    await shot('checklist-xlsx-64-cleanup-preview');
    await close(packageDialog);
  }

  await openOffice(filename,grid);
  await gridValue('Intake Ledger','A1','HARBOR AUDIT CHECKPOINT');
  await gridValue('Intake Ledger','B5','14');
  await edit();
  await inspect();
  assert.deepEqual(readFileSync(file),initial);
  await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'show writable formula bar');
  await pressEnter('.worksheet-formula > input:first-child','B5');
  await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === "B5"'),'select B5 in the native worksheet');
  await pressEnter('.worksheet-formula-input','24');
  await gridValue('Intake Ledger','D9','104');
  await saveDocument();
  const latest = readFileSync(file);
  const saved = unzipSync(latest);
  for (const part of candidates) assert.deepEqual(saved[part],first[part]);
  await reopenSavedOffice(filename,grid);
  await gridValue('Intake Ledger','D9','104');
  await edit();
  await menu('文件版本');
  for (const label of ['当前磁盘版本',hash(latest),'上次保存前备份',hash(initial)]) await contains(versions,label);
  await shot('checklist-xlsx-64-workbook-history');
  await hit('choose an independent XLSX backup copy',versions+' button[aria-label="恢复备份副本"]');
  const picker = '.path-picker[open]';
  const confirm = picker+' .path-picker-accept:not(:disabled)';
  await until(()=>evaluate('Boolean('+ui(confirm)+')'),'show independent copy destination');
  assert.equal(await evaluate(ui(picker+' .path-picker-details input')+'.value'),restored);
  await click(confirm);
  await until(()=>evaluate('Boolean('+ui('.tab[data-active=true] button[aria-label='+JSON.stringify(restored)+']')+' && '+ui(grid)+')'),'open the restored workbook tab from disk');
  await gridValue('Intake Ledger','B5','14');
  await gridValue('Intake Ledger','D9','94');
  assert.deepEqual(readFileSync(backup),initial);
  assert.deepEqual(readFileSync(file),latest);
  await shot('checklist-xlsx-64-restored-independent-workbook');
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(backup,join(savedChecklistSamples,'xlsx-64-restored-desktop.xlsx'));
    copyFileSync(file,join(savedChecklistSamples,'xlsx-64-current-desktop.xlsx'));
  }
  passed('XLSX-E295','XLSX-E296');
}
