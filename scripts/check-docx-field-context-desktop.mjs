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
import { contextExpected, expectedFileSizeFields, fieldContextFixtures } from './docx-field-context-cases.mjs';

export { fieldContextFixtures };

export async function checkDocxFieldContext({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
  toggleMax, resize, project, savedChecklistSamples }) {
  const [name] = fieldContextFixtures;
  const file = join(project, name);
  const expected = { ...expectedFileSizeFields(readFileSync(file).length), ...contextExpected };
  const surface = '.office-page[data-document-page="1"]';
  const selector = '.document-body ' + surface + ' p[data-paragraph]';
  const expression = title => '([...document.querySelectorAll(' + JSON.stringify(selector) + ')].find(p => p.textContent.includes('
    + JSON.stringify(title + ': ') + ')))';
  async function paintedFields(entries) {
    await until(() => evaluate('(() => { const rows = [...document.querySelectorAll(' + JSON.stringify(selector) + ')]; return '
      + JSON.stringify(Object.entries(entries)) + '.every(([title, result]) => { const row = rows.find(node => node.textContent.includes(title + ": "));'
      + ' return [...(row?.querySelectorAll("[data-word-field-id]") ?? [])].map(node => node.textContent).join("") === result; }); })()'),
    'the Word editor paints each calculated field result');
  }
  await resize(1600, 1000);
  await openOffice(name, surface);
  await paintedFields({ 'Bytes recorded': 'Pending field refresh', 'First roman subitem': 'Pending field refresh' });
  await hit('open native DOCX editing', 'button.document-mode[aria-label="编辑"]');
  await hit('open the references ribbon', '[role=tab][aria-label="引用"]');
  await hit('recalculate the Word size and numbering fields', 'button[aria-label="更新所有正文域"]:not(:disabled)');
  await paintedFields(expected);
  await saveDocument();
  await reopenSavedOffice(name, surface);
  await paintedFields(expected);
  const numbered = expression('Paragraph numbering supplies the following field');
  assert.equal(await evaluate(numbered + '?.querySelector("[data-list-marker]")?.dataset.listMarker === "[7]"'), true);
  const parts = unzipSync(readFileSync(file));
  const nativeWord = Buffer.from(parts['word/document.xml']).toString();
  assert.match(nativeWord, /w:instr="FILESIZE"[^>]*>[\s\S]{0,100}<w:t[^>]*>\d+<\/w:t>/u);
  assert.match(nativeWord, /w:instr="LISTNUM NumberDefault \\l 6"[^>]*>[\s\S]{0,100}<w:t[^>]*>\(ii\)<\/w:t>/u);
  assert.match(nativeWord, /w:instr="MACROBUTTON Handover\.PrintSigned &quot;Print signed handover&quot;"/u);
  assert.match(nativeWord, /w:lang w:val="de-DE"/u);
  await shot('docx-field-context-native-reopen');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-56-field-context-edited.docx'));
  passed('DOCX-V038', 'DOCX-V053', 'DOCX-V054');
  await toggleMax(false);
  await resize(1280, 900);
}
