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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { databaseFixtures, expectedRows } from './docx-database-cases.mjs';

export { databaseFixtures };

export async function checkDocxDatabase(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, toggleMax,
    resize, project, savedChecklistSamples, ui } = context;
  const [master, csv] = databaseFixtures;
  const q = JSON.stringify;
  const tableSelector = '.document-body .office-page table';
  const picker = '.path-picker[open]';
  const address = picker + ' .path-picker-toolbar input';
  const painted = () => until(() => evaluate(`(() => {
    const table = ${ui(tableSelector)};
    if (!table || table.getBoundingClientRect().height < 1) return false;
    const values = [...table.rows].map(row => [...row.cells].map(cell => cell.innerText.trim()));
    return JSON.stringify(values) === ${q(JSON.stringify(expectedRows))};
  })()`), 'The native table paints the filtered, ordered and windowed data cells');

  await resize(1640, 1000);
  await openOffice(master, '.office-page table');
  await until(() => evaluate(`${ui(tableSelector)}.innerText.includes('Previous cache')`), 'The unchanged native cache renders before explicit refresh');
  await hit('Enter Word edit mode', 'button.document-mode[aria-label="编辑"]');
  await hit('Open References ribbon', '[role=tab][aria-label="引用"]');
  await hit('Refresh the native database field', '.document-ribbon button[aria-label="从文件刷新数据库域"]:not(:disabled)');
  const idle = picker + ' .path-picker-list[aria-busy="false"]';
  await until(() => evaluate('Boolean(' + ui(idle) + ')'), 'The local database picker has loaded');
  if (await evaluate(ui(address) + '.value') !== project) {
    await evaluate('(() => { const address = ' + ui(address) + '; address.value = ' + q(project)
      + '; address.form.requestSubmit(); })()');
  }
  const row = idle + ' .path-picker-row[data-path=' + q(join(project, csv)) + ']';
  await hit('Select the fixture CSV', row);
  await until(() => evaluate('Boolean(' + ui(row + '[aria-selected="true"]') + ')'), 'The data source is selected');
  await hit('Confirm the requested local input', picker + ' .path-picker-accept:not(:disabled)');
  await until(() => evaluate('!' + ui(picker)), 'The selected native data source is accepted');
  await painted();
  await shot('docx-74-queried-native-table');
  await saveDocument();

  const native = readFileSync(join(project, master));
  const entries = unzipSync(native);
  const body = Buffer.from(entries['word/document.xml']).toString();
  assert.match(body, /w:fldCharType="separate".*<w:tbl\b[^>]*>.*<w:tblHeader\/>.*w:fldCharType="end"/u);
  assert.match(body, /DATABASE.*SELECT.*ORDER BY/u);
  assert.doesNotMatch(body, /Previous cache|Highest of accepted|Pending approval/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-74-saved-query-result.docx'), native);
  }
  await reopenSavedOffice(master, '.office-page table');
  await painted();
  await shot('docx-74-reopened-native-table');
  await toggleMax(false);
  passed('DOCX-V032');
}
