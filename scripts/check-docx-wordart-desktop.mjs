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

const name = 'docx-98-pumping-station-wordart.docx';
export const wordArtFixtures = [name];

export async function checkDocxWordArt({ openOffice, reopenSavedOffice, saveDocument, activeDocument, host, call,
  evaluate, until, shot, passed, hit, click, mouseClick, valueOf, waitForForm, toggleMax, resize, project, savedChecklistSamples, ui }) {
  const paper = '.document-body .office-page';
  const graphic = paper + ' .word-text-box[data-word-art="textArchUp"]';
  const ribbon = '.document-ribbon:not([hidden])';
  const initial = 'VALVE RETURN';
  const revised = 'INTAKE MONITORING';
  const final = 'INTAKE ROUND VERIFIED';
  const button = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const field = '.form-popover input[aria-label="艺术字正文"]';
  const art = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.word.blocks.find(item => item.box?.wordArtPreset);
  const shown = value => until(() => evaluate('(() => { const figure = ' + ui(graphic + ' svg')
    + '; const glyph = figure?.querySelector("text"); if (!glyph || glyph.textContent !== ' + JSON.stringify(value)
    + ' || glyph.getAttribute("fill") !== "#166080") return false;'
    + ' const count = glyph.getNumberOfChars(); const low = glyph.getStartPositionOfChar(0).y;'
    + ' const high = glyph.getStartPositionOfChar(Math.floor(count / 2)).y;'
    + ' return count >= 10 && low - high > 4 && glyph.getBBox().width > 140 && figure.getBoundingClientRect().height > 100; })()'),
  'The native WordArt glyphs paint on the authored arc: ' + value);
  const editor = () => hit('Enter the native DOCX editor', 'button.document-mode[aria-label="编辑"]');
  const chooseArt = async () => {
    await until(() => evaluate('Boolean(' + ui(graphic + '[data-word-text-box]') + ')'), 'The editable WordArt shape is visible');
    await evaluate(ui(graphic) + '.scrollIntoView({ block:"center" })');
    await mouseClick(graphic);
    await until(() => evaluate('Boolean(' + ui(graphic + '[data-selected]') + ')'), 'Select the WordArt frame');
    const tab = ribbon + ' [role=tab][aria-label="艺术字格式"]';
    await until(() => evaluate('Boolean(' + ui(tab) + ')'), 'Select the WordArt formatting ribbon');
    if (await evaluate(ui(tab) + '.getAttribute("aria-selected") !== "true"')) await mouseClick(tab);
    await until(() => evaluate('Boolean(' + ui(button('编辑艺术字')) + '?.getClientRects().length)'), 'The selected frame has an edit action');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const submit = async text => {
    await until(() => evaluate('Boolean(' + ui(field) + ')'), 'Open the native WordArt text form');
    await valueOf(field, text);
    await click('.form-popover form button[type=submit]');
    await waitForForm();
  };

  await resize(1660, 1000);
  await openOffice(name, paper);
  await until(() => evaluate(ui(paper) + '?.innerText.includes("Pumping Station Title Guide")'), 'The authored station guide renders');
  await editor();
  await hit('Open Word Insert tools', ribbon + ' [role=tab][aria-label="插入"]');
  await hit('Open the native WordArt form', button('插入艺术字'));
  const preset = '.form-popover select[aria-label="形态"]';
  await until(() => evaluate('Boolean(' + ui(preset) + ')'), 'The available WordArt transforms load');
  await valueOf(preset, 'textArchUp');
  await valueOf('.form-popover input[aria-label="文字颜色"]', '#166080');
  await submit(initial);
  await shown(initial);
  const initialArt = await art();
  assert.ok(initialArt.box.simple);
  assert.equal(initialArt.box.wordArtPreset, 'textArchUp');

  await chooseArt();
  await mouseClick(button('编辑艺术字'));
  await until(() => evaluate('Boolean(' + ui(field) + ')'), 'Load the selected WordArt in the text form');
  assert.equal(await evaluate(ui(field) + '?.value'), initial);
  await submit(revised);
  await shown(revised);
  await saveDocument();
  await reopenSavedOffice(name, paper);
  await shown(revised);
  await shot('docx-98-reopened-editable-wordart');

  await editor();
  await chooseArt();
  await evaluate(`(() => {
    window.wordArtKeys = [];
    window.addEventListener('keydown', event => {
      if (event.key === 'F2') queueMicrotask(() => window.wordArtKeys.push({
        target:event.target.className, active:document.activeElement.className, handled:event.defaultPrevented,
        inline:!!document.querySelector('.document-inline-input'),
      }));
    }, {capture:true,once:true});
    ${ui(graphic)}.focus();
  })()`);
  await call('Input.dispatchKeyEvent', { type:'keyDown', key:'F2', code:'F2', windowsVirtualKeyCode:113 });
  await call('Input.dispatchKeyEvent', { type:'keyUp', key:'F2', code:'F2', windowsVirtualKeyCode:113 });
  const inline = graphic + ' textarea[aria-label="艺术字正文"]';
  try {
    await until(() => evaluate('Boolean(' + ui(inline) + ')'), 'Direct F2 editing preserves the WordArt heading data');
  } catch (error) {
    console.error(await evaluate('window.wordArtKeys'));
    throw error;
  }
  await evaluate('(() => { const field = ' + ui(inline) + '; field.value = ' + JSON.stringify(final) + '; field.blur(); })()');
  await shown(final);
  await saveDocument();
  const bytes = readFileSync(join(project, name));
  const xml = Buffer.from(unzipSync(bytes)['word/document.xml']).toString();
  assert.match(xml, /<a:prstTxWarp prst="textArchUp">/u);
  assert.match(xml, /<w:color w:val="166080"/u);
  assert.match(xml, /<w:t xml:space="preserve">INTAKE ROUND VERIFIED<\/w:t>/u);
  assert.doesNotMatch(xml, /INTAKE MONITORING|VALVE RETURN/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-98-native-wordart-saved.docx'), bytes);
  }
  await reopenSavedOffice(name, paper);
  await shown(final);
  const reopened = await art();
  assert.equal(reopened.drawingId, initialArt.drawingId);
  assert.equal(reopened.box.paragraphs[0].nativeId, initialArt.box.paragraphs[0].nativeId);
  assert.equal(reopened.box.paragraphs[0].runs[0].text, final);
  await shot('docx-98-native-wordart-final');
  await toggleMax(false);
  passed('DOCX-E182');
}
