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
import { clickWordRibbon } from './docx-ribbon-controls.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { fieldDirectiveFixtures, readoutPositions } from './docx-field-directives-cases.mjs';

export { fieldDirectiveFixtures };

export async function checkDocxFieldDirectives({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, mouseClick,
  toggleMax, resize, project, savedChecklistSamples, waitForForm, ui }) {
  const [name] = fieldDirectiveFixtures;
  const surface = '.office-page[data-document-page="1"]';
  const paragraphs = '.document-body ' + surface + ' p[data-paragraph]';
  const command = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const paragraph = prefix => '([...document.querySelectorAll(' + JSON.stringify(paragraphs) + ')].find(p => p.textContent.startsWith('
    + JSON.stringify(prefix) + ')))';
  async function checkPositions(distance = 18) {
    const cases = readoutPositions.map(row => row[0] === 'Offset right:' ? [...row.slice(0, 3), distance] : row);
    await until(() => evaluate('(() => {const rows = [...document.querySelectorAll(' + JSON.stringify(paragraphs) + ')];return '
      + JSON.stringify(cases) + '.every(([prefix, value, axis, points]) => { const row = rows.find(p => p.textContent.startsWith(prefix));'
      + ' if (!row) return false; const before = [...row.children].find(item => item.textContent === prefix)?.getClientRects()[0];'
      + 'const after = [...row.children].find(item => item.textContent === value)?.getClientRects()[0]; if (!before || !after) return false;'
      + 'const left = row.getBoundingClientRect().left - (parseFloat(getComputedStyle(row).marginLeft) || 0);'
      + 'const movement = axis === "vertical" ? after.top - before.top : axis === "absoluteX" ? after.left - left : after.left - before.right;'
      + 'return Math.abs(movement - points * (4/3)) < 1.25; });})()'), 'every Word field advances its visible text by the authored physical distance');
  }
  async function checkHidden() {
    await until(() => evaluate(paragraph('Archive copy:') + '?.innerText.trim() === "Archive copy: reviewed." && '
      + paragraph('Printer set:') + '?.innerText.trim() === "Printer set: preserved."'), 'private and printer directives leave no screen text');
  }
  await resize(1840, 1000);
  await openOffice(name, surface);
  await checkPositions();
  await checkHidden();
  await hit('open the native Word editor', 'button.document-mode[aria-label="编辑"]');
  await hit('open References field commands', '[role=tab][aria-label="引用"]');
  await hit('view the retained native field code', command('显示域代码'));
  await until(() => evaluate(paragraph('Archive copy:') + '?.querySelector("[data-word-field-code]")?.textContent.includes("GaugeAudit")'),
    'the native PRIVATE instruction is present in the code view');
  await hit('return to rendered word content', command('显示域代码'));
  await clickWordRibbon({evaluate, mouseClick, until}, command('调整文字位移'));
  const form = ui('.form-popover form');
  await until(() => evaluate('Boolean(' + form + ')'), 'show the native advance controls');
  await evaluate('(() => {const form = ' + form + '; const select = form.querySelector(\'select[aria-label="域"]\');'
    + 'select.value = [...select.options].find(o=>o.text===' + JSON.stringify('ADVANCE \\r 18') + ').value;'
    + 'form.querySelector(\'select[aria-label="位移方向"]\').value = "r";'
    + 'form.querySelector(\'input[aria-label="距离（pt）"]\').value = "27";form.requestSubmit();})()');
  await waitForForm();
  await checkPositions(27);
  await saveDocument();
  await reopenSavedOffice(name, surface);
  await checkPositions(27);
  await checkHidden();
  const saved = join(project, name);
  const parts = unzipSync(readFileSync(saved));
  const main = Buffer.from(parts['word/document.xml']).toString();
  assert.match(main, /w:instr="ADVANCE \\r 27"/u);
  assert.match(main, /w:instr="PRIVATE &quot;GaugeAudit&quot; &quot;rev-2026-5&quot;"[^>]*>[\s\S]{0,150}private-vendor-cache-42/u);
  assert.match(main, /w:instr="PRINT \\p para &quot;0 setgray&quot;"[^>]*>[\s\S]{0,150}printer-cache-artifact-27/u);
  await shot('docx-native-field-directive-positions');
  if (savedChecklistSamples) copyFileSync(saved, join(savedChecklistSamples, 'docx-62-native-field-directives-edited.docx'));
  passed('DOCX-V022', 'DOCX-V068');
  await toggleMax(false);
  await resize(1280, 900);
}
