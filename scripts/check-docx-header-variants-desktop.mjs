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

const filename = 'docx-69-tidal-intake-headers.docx';
const first = 'Tidal intake · first briefing · ';
const even = 'Tidal intake · even readings · ';
const odd = 'Tidal intake · odd watch · ';
const revised = 'Tidal intake · verified even readings · ';
const header = page => '.document-body .office-page[data-document-page="' + page + '"] > header.word-page-story';
const field = '[data-word-page-field="PAGE"]';
const stories = ['first','even','default','first','default','even'];

export const wordHeaderVariantFixtures = [filename];

export async function checkDocxHeaderVariants(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, hit, mouseClick, toggleMax, project,
    savedChecklistSamples, ui, call, passed } = context;
  const file = join(project,filename);
  const original = unzipSync(readFileSync(file));
  const action = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']';
  const editing = page => header(page) + '[data-word-story-active]';
  const assertRenderedHeaders = async evenHeader => {
    const sample = [first,evenHeader,odd,first,odd,evenHeader];
    for (const [index, title] of sample.entries()) {
      const page = index + 1;
      await until(() => evaluate(`(() => {
        const header = ${ui(header(page))};
        return header?.innerText.includes(${JSON.stringify(title + page)})
          && header.querySelector(${JSON.stringify(field)})?.textContent === ${JSON.stringify(String(page))}
          && header.parentElement.dataset.wordStoryType === ${JSON.stringify(stories[index])};
      })()`), 'paint the correct ' + stories[index] + ' header and field on page ' + page);
    }
    assert.equal(await evaluate(ui(header(6) + ' a') + '.getAttribute("href")'), 'https://example.org/tidal-gate#observations');
    assert.equal(await evaluate('document.querySelectorAll(".document-body .office-page").length'), 6);
  };
  const scroll = page => evaluate(ui(header(page)) + '.scrollIntoView({ block:"center" })');

  await openOffice(filename, '.office-page[data-document-page="6"]');
  await assertRenderedHeaders(even);
  await scroll(2);
  await shot('checklist-docx-69-source-even-header');
  await hit('switch the Word page to the native editor','.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.document-body[data-word-paper-editor]') + ')'), 'the paper editing surface is active');
  const glyph = (page, witness = 'even readings') => evaluate(`(() => {
    const heading = ${ui(header(page))};
    const walker = document.createTreeWalker(heading.querySelector('p'), NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) {
      const offset = node.data.indexOf(${JSON.stringify(witness)});
      if (offset < 0) continue;
      const range = new Range();
      range.setStart(node, offset); range.collapse(true);
      const rect = range.getBoundingClientRect();
      return { x: rect.left + .1, y: rect.top + rect.height / 2 };
    }
  })()`);
  const clickAt = async (point, clickCount = 1) => {
    await call('Input.dispatchMouseEvent',{ type:'mousePressed', ...point, button:'left', buttons:1, clickCount });
    await call('Input.dispatchMouseEvent',{ type:'mouseReleased', ...point, button:'left', clickCount });
  };
  const enter = async (page, witness) => {
    await scroll(page);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    const at = await glyph(page, witness);
    await clickAt(at);
    await clickAt(at, 2);
    await until(() => evaluate('Boolean(' + ui(editing(page)) + ')'), 'the actual header accepts input on page ' + page);
    return evaluate(ui(editing(page) + ' .word-story-editor-label') + '.innerText');
  };
  assert.match(await enter(2), /第 1 节.*偶数页/u);
  await clickAt(await glyph(2));
  await call('Input.insertText', { text: 'verified ' });
  await assertRenderedHeaders(revised);
  await mouseClick(action('撤销'));
  await assertRenderedHeaders(even);
  await mouseClick(action('重做'));
  await assertRenderedHeaders(revised);
  await shot('checklist-docx-69-edit-even-header');
  assert.match(await enter(6), /第 2 节.*偶数页.*与上一节相同/u);
  await mouseClick(editing(6) + ' button[aria-label="关闭页眉页脚编辑"]');
  await until(() => evaluate('!document.querySelector("[data-word-story-active]")'), 'the header editing surface closes');
  await saveDocument();

  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(Object.keys(saved).sort(),Object.keys(original).sort());
  assert.deepEqual(Object.keys(saved).filter(part => !Buffer.from(saved[part]).equals(Buffer.from(original[part]))), ['word/header2.xml']);
  assert.match(Buffer.from(saved['word/header2.xml']).toString(), /<w:fldSimple w:instr=" PAGE ">/u);
  await reopenSavedOffice(filename,'.office-page[data-document-page="6"]');
  await assertRenderedHeaders(revised);
  for (const page of [1,2,3,4,5,6]) {
    await evaluate(ui(header(page)) + '.closest(".office-page").scrollIntoView({ block:"start" })');
    await shot('checklist-docx-69-reopened-page-' + page);
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,'docx-69-edited-desktop.docx'));
  }
  const startEditing = async () => {
    await mouseClick('button.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.document-body[data-word-paper-editor]') + ')'), 'the reopened header is now editable');
  };
  const link = editing(6) + ' button[aria-label="链接到上一节"]';
  const linkState = active => until(() => evaluate(`document.querySelector(${JSON.stringify(link)})?.getAttribute('aria-pressed') === ${JSON.stringify(String(active))}`),
    'page 6 shows the current linkage of its native header');
  const checkIsolated = async word => {
    const parts = [first, revised, odd, first, odd, word];
    for (const [index, title] of parts.entries()) {
      const page = index + 1;
      await until(() => evaluate(`${ui(header(page))}.innerText.includes(${JSON.stringify(title + page)})`),
        'page ' + page + ' renders only its own effective header');
      assert.equal(await evaluate(ui(header(page) + ' ' + field) + '.textContent'), String(page));
    }
    assert.equal(await evaluate(ui(header(6) + ' a') + '.getAttribute("href")'), 'https://example.org/tidal-gate#observations');
  };
  const isolated = revised.replace('even readings', 'isolated even readings');
  await startEditing();
  assert.match(await enter(1, 'first briefing'), /第 1 节.*首页/u);
  await mouseClick(editing(1) + ' button[aria-label="关闭页眉页脚编辑"]');
  assert.match(await enter(3, 'odd watch'), /第 1 节.*奇数页/u);
  await mouseClick(editing(3) + ' button[aria-label="关闭页眉页脚编辑"]');
  assert.match(await enter(6), /第 2 节.*偶数页.*与上一节相同/u);
  await linkState(true);
  await mouseClick(link);
  await linkState(false);
  await mouseClick(action('撤销'));
  await linkState(true);
  await mouseClick(action('重做'));
  await linkState(false);
  await clickAt(await glyph(6));
  await call('Input.insertText', { text: 'isolated ' });
  await checkIsolated(isolated);
  await mouseClick(action('撤销'));
  await checkIsolated(revised);
  await mouseClick(action('重做'));
  await checkIsolated(isolated);
  await shot('checklist-docx-69-independent-even-header');
  await mouseClick(editing(6) + ' button[aria-label="关闭页眉页脚编辑"]');
  await saveDocument();
  const independent = unzipSync(readFileSync(file));
  const additions = Object.keys(independent).filter(part => /word\/header\d+\.xml$/u.test(part) && !saved[part]);
  assert.equal(additions.length, 1);
  assert.deepEqual(independent['word/header2.xml'], saved['word/header2.xml']);
  assert.match(Buffer.from(independent[additions[0]]).toString(), /isolated[\s\S]*even readings/u);
  assert.match(Buffer.from(independent[additions[0]]).toString(), /<w:fldSimple w:instr=" PAGE ">/u);
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples,'docx-69-independent-header.docx'));
  await reopenSavedOffice(filename, '.office-page[data-document-page="6"]');
  await checkIsolated(isolated);
  await startEditing();
  assert.doesNotMatch(await enter(6), /与上一节相同/u);
  await linkState(false);
  await mouseClick(link);
  await linkState(true);
  await checkIsolated(revised);
  await mouseClick(action('撤销'));
  await linkState(false);
  await checkIsolated(isolated);
  await mouseClick(action('重做'));
  await linkState(true);
  await checkIsolated(revised);
  await shot('checklist-docx-69-relinked-even-header');
  await mouseClick(editing(6) + ' button[aria-label="关闭页眉页脚编辑"]');
  await saveDocument();
  await reopenSavedOffice(filename, '.office-page[data-document-page="6"]');
  await assertRenderedHeaders(revised);
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-69-relinked-header.docx'));
  await toggleMax(false);
  passed('DOCX-P166','DOCX-V015','DOCX-042-story-variant-link-and-native-roundtrip');
}
