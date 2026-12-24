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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { generatedIndex, referenceEntryFixtures, referenceResults } from './docx-reference-entry-cases.mjs';

export { referenceEntryFixtures };

export async function checkDocxReferenceEntries({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
  toggleMax, resize, project, savedChecklistSamples, waitForForm, ui }) {
  const [name] = referenceEntryFixtures;
  const surface = '.office-page[data-document-page="1"]';
  const paragraphs = '.document-body .office-page p[data-paragraph]';
  const command = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const expression = label => '([...document.querySelectorAll(' + JSON.stringify(paragraphs) + ')].find(p => p.textContent.startsWith('
    + JSON.stringify(label) + ')))';
  const waitForLine = (label, text) => until(() => evaluate(expression(label + ':') + '?.innerText.trim() === ' + JSON.stringify(label + ': ' + text)),
    'Word paints ' + label + ' with the expected content');

  async function fill(label, values) {
    await hit(label, command(label));
    const form = ui('.form-popover form');
    await until(() => evaluate('Boolean(' + form + ')'), 'open form ' + label);
    await evaluate('(() => { const form = ' + form + '; for (const [label, value] of Object.entries(' + JSON.stringify(values)
      + ')) { const input = form.querySelector("[aria-label=" + JSON.stringify(label) + "]"); input.value = value; } form.requestSubmit(); })()');
    await waitForForm();
  }

  async function setCaret(label) {
    await until(() => evaluate('(() => { const line = ' + expression(label) + '; if (!line) return false;'
      + 'line.scrollIntoView({ block: "center" }); const selection = getSelection(); const range = document.createRange();'
      + 'range.selectNodeContents(line); range.collapse(false); selection.removeAllRanges(); selection.addRange(range);'
      + 'line.dispatchEvent(new PointerEvent("pointerup", { bubbles: true })); return line.classList.contains("office-active-object"); })()'),
    'place the insertion point at ' + label);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  }

  await resize(1600, 1000);
  await openOffice(name, surface);
  await waitForLine('Subject index', 'Index cache awaits refresh');
  await hit('activate the native Word editor', 'button.document-mode[aria-label="编辑"]');
  await hit('Word references ribbon', '[role=tab][aria-label="引用"]');
  await hit('recalculate the index, authority list, and contents with measured page numbers', command('更新所有正文域'));
  for (const [label, result] of Object.entries(referenceResults)) await waitForLine(label, result);

  await hit('view the field instructions', command('显示域代码'));
  for (const [label, expected] of [
    ['Gauge calibration', 'XE "Gauge:Calibration"'], ['The commission charter', 'TA \\l "Canal Commission Charter (2018)"'],
    ['Use the marked inspection', 'TC "Inspection route" \\f p \\l 2 \\n'],
  ]) {
    await until(() => evaluate(expression(label) + '?.querySelector("[data-word-field-code]")?.textContent.includes('
      + JSON.stringify(expected) + ')'), 'the document exposes the native marker ' + expected);
  }
  await hit('hide field instructions', command('显示域代码'));
  await setCaret('Floodgate protocols');
  await fill('标记索引条目', { 主条目: 'Floodgate protocols' });
  await until(() => evaluate(expression('Floodgate protocols') + '?.querySelector("[data-word-field-id]") !== null'), 'a native zero-width XE marker is present');
  assert.equal(await evaluate(expression('Floodgate protocols') + '?.innerText.trim()'), 'Floodgate protocols explain when to call the permit desk.');
  await setCaret('Expanded index');
  await fill('插入索引', { 子条目布局: 'runIn' });
  await waitForLine('Expanded index', generatedIndex);

  await saveDocument();
  await reopenSavedOffice(name, surface);
  for (const [label, result] of Object.entries(referenceResults)) await waitForLine(label, result);
  await waitForLine('Expanded index', generatedIndex);
  await evaluate(expression('Subject index') + '?.scrollIntoView({block: "start"})');
  await shot('docx-native-reference-registers-on-reopen');
  const file = join(project, name);
  const parts = unzipSync(readFileSync(file));
  const xml = Buffer.from(parts['word/document.xml']).toString();
  assert.match(xml, /<w:vanish\/><\/w:rPr><w:instrText[^>]*>XE "Floodgate protocols"<\/w:instrText>/u);
  assert.match(xml, /<w:instrText[^>]*>INDEX \\r<\/w:instrText>[\s\S]{0,430}<w:br\/>/u);
  assert.doesNotMatch(xml, /(?:Index|Authority|Contents) cache awaits refresh/u);
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-49-reference-handbook-edited.docx'));
  passed('DOCX-V049', 'DOCX-V082', 'DOCX-V083', 'DOCX-V087', 'DOCX-V088', 'DOCX-V092', 'DOCX-E211', 'DOCX-E212');
  await toggleMax(false);
  await resize(1280, 900);
}
