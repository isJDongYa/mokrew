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
import { captionNoteFixtures, chartCaption, noteLink, noteText, pictureCaption } from './docx-caption-note-cases.mjs';

export { captionNoteFixtures };

export async function checkDocxCaptionNotes({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
  toggleMax, resize, project, savedChecklistSamples, waitForForm, ui, mouseClick }) {
  const [name] = captionNoteFixtures;
  const surface = '.office-page[data-document-page="1"]';
  const paragraphs = '.document-body .office-page p[data-paragraph]';
  const command = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const expression = label => '([...document.querySelectorAll(' + JSON.stringify(paragraphs) + ')].find(p => p.textContent.startsWith('
    + JSON.stringify(label) + ')))';
  const previewedCaption = text => until(() => evaluate(expression(text) + '?.textContent.trim() === ' + JSON.stringify(text)),
    'a native caption renders as ' + text);
  const references = '[role=tab][aria-label="引用"]';
  const noteBody = '.document-body .word-note-entry:has([data-word-note-back="endnote:8"])';
  const bodyAnchor = label => '.document-body a[data-word-note-ref=' + JSON.stringify(label) + ']';

  async function fill(label, values) {
    await hit(label, command(label));
    const form = ui(label === '题注' ? 'dialog.word-settings form' : '.form-popover form');
    await until(() => evaluate('Boolean(' + form + ')'), 'open form ' + label);
    await evaluate('(() => { const form = ' + form + '; for (const [label, value] of Object.entries(' + JSON.stringify(values)
      + ')) { const input = form.querySelector("[aria-label=" + JSON.stringify(label) + "]");'
      + 'if (input instanceof HTMLSelectElement && value.startsWith("text:")) {'
      + ' const option = [...input.options].find(opt => opt.text === value.slice(5)); if (!option) throw new Error("missing caption option"); input.value = option.value;'
      + ' } else { input.value = value; } input.dispatchEvent(new Event("input",{bubbles:true})); } form.requestSubmit(); })()');
    if (label==='题注') await until(()=>evaluate('!document.querySelector("dialog.word-settings")'),'insert native caption');
    else await waitForForm();
  }

  async function setCaret(label) {
    await until(() => evaluate('(() => { const line = ' + expression(label) + '; if (!line) return false;'
      + 'line.scrollIntoView({ block: "center" }); const selection = getSelection(); const range = document.createRange();'
      + 'range.selectNodeContents(line); range.collapse(false); selection.removeAllRanges(); selection.addRange(range);'
      + 'line.dispatchEvent(new PointerEvent("pointerup", { bubbles: true })); return line.classList.contains("office-active-object"); })()'),
    'place the insertion point at ' + label);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  }

  async function selectFigure(selector) {
    await until(() => evaluate('(() => { const figure = document.querySelector(' + JSON.stringify(selector)
      + '); if (!figure) return false; figure.scrollIntoView({ block: "center" }); return figure.getBoundingClientRect().width > 0; })()'),
    'the actual document drawing is visible');
    await mouseClick(selector.includes('data-word-chart') ? selector + ' img' : selector);
    await until(() => evaluate('Boolean(' + ui(selector + '[data-selected]') + ')'), 'the native drawing is selected');
    const tab = selector.includes('data-word-chart') ? '图表设计' : '图片格式';
    await hit('activate the selected drawing’s contextual ribbon', '[role=tab][aria-label=' + JSON.stringify(tab) + ']');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  }

  await resize(1600, 1000);
  await openOffice(name, surface);
  await until(() => evaluate('Boolean(document.querySelector(' + JSON.stringify(bodyAnchor('footnote:7')) + '))'),
    'the existing footnote link paints in the document');
  await hit('open the native DOCX editor', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.document-body [data-word-picture="1"] .word-picture-resize') + ')'),
    'native picture edit handles are mounted');
  await selectFigure('.document-body [data-word-picture="1"]');
  await hit('open references for the selected picture', references);
  await fill('题注', { 标签: '', 新标签: 'Figure', 题注文字: 'Control console close-up' });
  await previewedCaption(pictureCaption);
  await selectFigure('.document-body [data-word-chart="11"]');
  await hit('open references for the selected chart', references);
  await fill('题注', { 标签: '', 新标签: 'Figure', 题注文字: 'Inspection pressure chart' });
  await previewedCaption(chartCaption);
  await setCaret('For the inspection see:');
  await fill('题注交叉引用', { 题注: 'text:' + chartCaption });
  await until(() => evaluate(expression('For the inspection see:') + '?.querySelector("[data-word-bookmark-ref]")?.textContent === '
    + JSON.stringify(chartCaption)), 'a native hyperlink field renders the selected chart caption');
  await fill('脚注转尾注', { 脚注: '7' });
  await until(() => evaluate('Boolean(document.querySelector(' + JSON.stringify(bodyAnchor('endnote:8')) + '))'),
    'the converted reference is now an endnote marker');
  assert.equal(await evaluate('Boolean(document.querySelector(' + JSON.stringify(bodyAnchor('footnote:8')) + '))'), true);

  await saveDocument();
  await reopenSavedOffice(name, surface);
  await previewedCaption(pictureCaption);
  await previewedCaption(chartCaption);
  await until(() => evaluate('Boolean(document.querySelector(' + JSON.stringify(bodyAnchor('endnote:8')) + '))'),
    'the endnote marker still targets the new native note on disk');
  assert.equal(await evaluate('Boolean(document.querySelector(' + JSON.stringify(bodyAnchor('footnote:7')) + '))'), false);
  await hit('follow the rendered endnote marker', bodyAnchor('endnote:8'));
  const noteInApp = '([...document.querySelectorAll(' + JSON.stringify(noteBody) + ')].find(p => p.textContent.includes('
    + JSON.stringify(noteText) + ')))';
  await until(() => evaluate(noteInApp + '?.querySelector("a[href=" + ' + JSON.stringify(JSON.stringify(noteLink))
    + ' + "]")?.textContent === "Field review source"'), 'the converted endnote paints its preserved hyperlink');
  await shot('docx-caption-note-endnote-reopened');

  const file = join(project, name);
  const parts = unzipSync(readFileSync(file));
  const main = Buffer.from(parts['word/document.xml']).toString();
  const notes = Buffer.from(parts['word/endnotes.xml']).toString();
  assert.match(main, /w:instr="SEQ Figure \\\* ARABIC"/u);
  assert.match(main, /w:instr="REF _RefCaption[0-9A-F]+ \\h"/u);
  assert.match(main, /<w:endnoteReference w:id="8"\/>/u);
  assert.match(notes, /ext:ledger="QA-21"/u);
  assert.match(Buffer.from(parts['word/_rels/endnotes.xml.rels']).toString(), /Target="https:\/\/example.org\/inspection-note" TargetMode="External"/u);
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-52-caption-note-register-edited.docx'));
  passed('DOCX-E203', 'DOCX-E204', 'DOCX-E207');
  await toggleMax(false);
  await resize(1280, 900);
}
