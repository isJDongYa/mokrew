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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { commitSlideText, enterSlideFormat, selectSlideText, slideFormatInput, slideTextEditor } from './check-pptx-text-input.mjs';

const name = 'pptx-13-native-text-replacement.pptx';
const canvas = '.document-body .slide-surface[data-document-page="3"]:not([hidden])';
const table = canvas + ' [data-slide-shape="3"]';
const cell = table + ' td[data-slide-cell="3:cell:1:1"]';
const editor = cell + slideTextEditor;
const ribbon = '.document-ribbon';
const bold = ribbon + ' button[aria-label="加粗"]';
const font = slideFormatInput('字体');
const size = slideFormatInput('字号');
const attributes = cell => cell.textBody.paragraphs.flatMap(paragraph => paragraph.runs.flatMap(run =>
  Array.from(run.text).map(character => ({
    character, family: run.fontFamily, size: run.fontSize, bold: Boolean(run.bold), color: run.color, italic: run.italic,
  }))));
export const pptxCellTextFormatFixtures = [name];

export async function checkPptxCellTextFormatDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const path = join(project, name);
  const originalArchive = unzipSync(readFileSync(path));
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const slide = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'workbench',
  })).content.presentation.slides[2];
  const snapshot = async () => {
    const slideState = await slide();
    const tableState = slideState.elements.find(shape => shape.id === '3');
    return { slide: slideState, table: tableState, cell: tableState.rows[1].cells[1] };
  };
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const glyph = cell + ' [data-slide-text-offset="0"]';
  const selectRange = (start, end = start) => evaluate(selectSlideText(ui(editor), start, end));
  const waitEditor = () => until(() => evaluate(`document.activeElement === ${ui(editor)}`), 'focus the native table cell editor');
  const tab = (label, scoped = ribbon) => `${scoped} [role="tab"][aria-label="${label}"]`;
  const history = label => hit(label, `.office-quick-actions button[aria-label="${label}"]:not(:disabled)`);
  const go = async () => {
    await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'finish entering edit mode');
    await hit('open slide three from the thumbnail pane', '.office-nav [data-slide-number="3"]');
    const revision = (await status()).revision;
    await until(() => evaluate(`${ui(canvas)}?.dataset.documentRevision === ${JSON.stringify(String(revision))} && Boolean(${ui(glyph)})`),
      'render the current native revision of the table');
  };
  const choose = async (selector, value) => {
    await enterSlideFormat(context, selector, value);
    await until(() => evaluate(`document.activeElement === ${ui(editor)} && ${ui(selector)}?.value === ${JSON.stringify(value)}`),
      'keep editing the cell after choosing the character format');
  };

  await resize(1640, 980);
  await openOffice(name, '.slide-surface:not([hidden])');
  await hit('enter the native presentation editor', '.document-mode[aria-label="编辑"]');
  await go();
  await hit('show the Home ribbon and the contextual Table tab', tab('开始'));
  const before = await snapshot();
  const start = await status();
  const original = attributes(before.cell);
  const authoredRunEnd = before.cell.textBody.paragraphs[0].runs[0].text.length;
  const border = await until(() => evaluate(`(() => {
    const rect = ${ui(table + ' .office-slide-move-border > rect')};
    const box = rect?.getBoundingClientRect();
    if (!box?.width) return;
    const positions = [
      { x: box.left + box.width * .33, y: box.top }, { x: box.left + box.width * .67, y: box.bottom },
      { x: box.left, y: box.top + box.height * .33 }, { x: box.right, y: box.top + box.height * .67 },
    ];
    return positions.find(at => document.elementFromPoint(at.x, at.y) === rect);
  })()`), 'find the actual outer edge of the table outside its cell hit areas');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...border, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...border, button: 'left', clickCount: 1 });
  await until(() => evaluate(`document.activeElement === ${ui(table)} && ${ui(table)}?.classList.contains('office-active-object')
    && !${ui(table + ' td[aria-selected="true"]')}`), 'select the whole table through its outer edge');
  const tableOnlyCellShadow = await evaluate(`getComputedStyle(${ui(cell)}).boxShadow`);
  await shot('pptx-085-table-outer-edge-selection');

  await mouseClick(glyph);
  await waitEditor();
  const feedbackRange = { start: 1, end: 4 };
  await selectRange(feedbackRange.start, feedbackRange.end);
  const textFeedback = await evaluate(`(() => {
    const selected = window.getSelection();
    const span = ${ui(editor)}.querySelector('span');
    return { text: selected.toString(), selectionColor: getComputedStyle(span, '::selection').backgroundColor };
  })()`);
  assert.equal(textFeedback.text, before.cell.text.slice(feedbackRange.start, feedbackRange.end));
  assert.notEqual(textFeedback.selectionColor, 'rgba(0, 0, 0, 0)');
  await shot('pptx-085-native-text-selection');
  const editingId = await activeDocument();
  const editMode = '.document-mode[aria-label="编辑"]:not([aria-busy])';
  const readMode = '.document-mode[aria-label="只读"]:not([aria-busy])';
  await hit('read the slide without changing its cell selection', readMode);
  await until(() => evaluate(`Boolean(${ui(editMode)})`), 'finish entering reader mode from the selected cell text');
  assert.equal(await activeDocument(), editingId);
  await hit('return to the same current slide and cell', editMode);
  await until(() => evaluate(`Boolean(${ui(readMode)} && ${ui('.office-nav [data-slide-number="3"][aria-current="page"]')}
    && ${ui(table + '.office-active-object')} && ${ui(cell + '[aria-selected="true"]')})`), 'restore the same active page, table and cell');
  await evaluate(`${ui(cell)}.focus({ preventScroll: true })`);
  await key('F2', 113);
  await waitEditor();
  const restoredRange = await evaluate('window.getSelection().toString()');
  assert.equal(restoredRange, textFeedback.text);
  assert.equal((await status()).cursor, start.cursor);
  await shot('pptx-ui-037-restored-cell-text-range');
  passed('PPTX-UI-037 restores a native table and its selected characters after returning to edit mode');
  const quickTools = '.overlay-layer .office-slide-quick-tools';
  if (await evaluate(`Boolean(${ui(quickTools)})`)) {
    await key('Escape', 27);
    await until(() => evaluate(`Boolean(${ui(editor)}) && !${ui(quickTools)}`),
      'dismiss the text tools before leaving the active cell editor');
    assert.equal(await evaluate('window.getSelection().toString()'), restoredRange);
  }
  await key('Escape', 27);
  await until(() => evaluate(`document.activeElement === ${ui(cell)} && ${ui(cell)}?.getAttribute('aria-selected') === 'true'
    && !${ui(editor)}`), 'exit text while keeping the current table cell selected');
  const cellShadow = await evaluate(`getComputedStyle(${ui(cell)}).boxShadow`);
  assert.notEqual(cellShadow, tableOnlyCellShadow);
  assert.equal(await evaluate('window.getSelection().toString()'), '');
  await shot('pptx-085-native-cell-selection');
  await key('Escape', 27);
  await until(() => evaluate(`document.activeElement === ${ui(table)} && !${ui(table + ' td[aria-selected="true"]')}`),
    'exit cell selection while keeping the whole table selected');
  await key('Escape', 27);
  await until(() => evaluate(`document.activeElement === ${ui(canvas)} && !${ui(table)}?.classList.contains('office-active-object')`),
    'return to the canvas from table selection');
  const afterSelection = await status();
  assert.deepEqual([afterSelection.astRevision, afterSelection.cursor, afterSelection.dirty], [start.astRevision, start.cursor, start.dirty]);

  await mouseClick(glyph);
  await waitEditor();
  assert.ok(await evaluate(`Boolean(${ui(tab('表格工具'))})`));
  await selectRange(2);
  await until(() => evaluate(`${ui(font)}?.value === "Liberation Serif" && ${ui(bold)}?.getAttribute("aria-pressed") === "true"`),
    'show the authored font and bold style at the caret');
  await selectRange(authoredRunEnd + 2);
  await until(() => evaluate(`${ui(bold)}?.getAttribute("aria-pressed") === "false"`), 'reflect the style beyond the run boundary');
  await selectRange(3);
  await choose(font, 'Georgia');
  await choose(size, '32');
  await call('Input.insertText', { text: '✓' });
  assert.equal((await status()).cursor, start.cursor);
  assert.deepEqual(attributes((await snapshot()).cell), original);
  await shot('pptx-table-cell-preset-style-at-caret');
  await commitSlideText(context);
  const typed = await until(async () => {
    const result = await snapshot();
    return result.cell.text.includes('✓') && result.cell;
  }, 'write the styled character to the native cell');
  const typedAttributes = attributes(typed);
  assert.deepEqual(typedAttributes.filter(item => item.character !== '✓'), original);
  assert.deepEqual(typedAttributes[3], { ...original[3], character: '✓', family: 'Georgia', size: 32 });
  assert.equal((await status()).cursor, start.cursor + 1);
  await until(() => evaluate(`${ui(cell)}?.textContent.includes('✓')`), 'display the committed cell text');

  const typedRevision = (await status()).revision;
  await until(() => evaluate(`document.activeElement === ${ui(cell)} &&
    ${ui(canvas)}?.dataset.documentRevision === ${JSON.stringify(String(typedRevision))}
    && !${ui(cell)}.hasAttribute('data-slide-text-committing')`), 'retain the selected cell after repainting the committed revision');
  await key('F2', 113);
  await waitEditor();
  const range = { start: authoredRunEnd - 1, end: authoredRunEnd + 4 };
  await selectRange(range.start, range.end);
  await until(() => evaluate(`${ui(bold)}?.getAttribute("aria-pressed") === "mixed"`), 'show mixed bold across the selected cell runs');
  await shot('pptx-ui-013-cell-range-mixed-format');
  await mouseClick(bold + ':not(:disabled)');
  const styled = await until(async () => {
    const result = await snapshot();
    return attributes(result.cell).slice(range.start, range.end).every(item => item.bold) && result.cell;
  }, 'apply bold only to the selected characters in the native table');
  assert.deepEqual(attributes(styled), typedAttributes.map((item, index) =>
    index >= range.start && index < range.end ? { ...item, bold: true } : item));
  await waitEditor();
  assert.equal(await evaluate('window.getSelection().toString()'), styled.text.slice(range.start, range.end));
  await mouseClick(ribbon + ' button[aria-label="右对齐"]:not(:disabled)');
  const changed = await until(async () => {
    const result = await snapshot();
    return result.cell.textBody.paragraphs[0].alignment === 'right' && result;
  }, 'write paragraph alignment only to the active cell');
  assert.deepEqual(attributes(changed.cell), attributes(styled));
  assert.deepEqual(changed.table.rows[0], before.table.rows[0]);
  assert.deepEqual(changed.table.rows[1].cells[0], before.table.rows[1].cells[0]);
  assert.deepEqual(changed.table.bounds, before.table.bounds);
  assert.deepEqual(changed.cell.fill, before.cell.fill);
  assert.equal((await status()).cursor, start.cursor + 3);
  for (const [label, cursor, expected] of [
    ['撤销', start.cursor + 2, styled], ['撤销', start.cursor + 1, typed],
    ['重做', start.cursor + 2, styled], ['重做', start.cursor + 3, changed.cell],
  ]) {
    const { revision } = await status();
    await until(() => evaluate(`${ui(canvas)}?.dataset.documentRevision === ${JSON.stringify(String(revision))}
      && !${ui(cell)}.hasAttribute('data-slide-text-committing')`), 'render the current table revision before ' + label);
    await history(label);
    await until(async () => (await status()).cursor === cursor, label + ' the exact native table edit');
    const restored = (await snapshot()).cell;
    assert.deepEqual(attributes(restored), attributes(expected));
    assert.equal(restored.textBody.paragraphs[0].alignment, expected.textBody.paragraphs[0].alignment);
  }
  await saveDocument();
  await reopenSavedOffice(name, '.slide-surface:not([hidden])');
  const reopened = await snapshot();
  assert.deepEqual(attributes(reopened.cell), attributes(changed.cell));
  assert.equal(reopened.cell.textBody.paragraphs[0].alignment, 'right');
  assert.equal(reopened.slide.layout.partPath, before.slide.layout.partPath);
  assert.equal(reopened.slide.master.partPath, before.slide.master.partPath);
  const saved = unzipSync(readFileSync(path));
  for (const part of [before.slide.layout.partPath, before.slide.master.partPath]) assert.deepEqual(saved[part], originalArchive[part]);
  await hit('return to edit mode for the actual slideshow', '.document-mode[aria-label="编辑"]');
  await go();
  await hit('show presentation controls', tab('放映'));
  await hit('play the saved table slide', ribbon + ' button[aria-label="从当前页放映"]');
  const shownCell = '.office-slideshow[open] .office-slideshow-viewport [data-presentation-shape="3"] td[data-slide-cell="3:cell:1:1"]';
  await until(() => evaluate(`Boolean(${ui(shownCell)}?.textContent.includes('✓'))`), 'show the native cell on the real stage');
  const stage = await evaluate(`(() => {
    const cell = ${ui(shownCell)};
    return { align: getComputedStyle(cell.querySelector('.slide-table-paragraph')).textAlign, runs: [...cell.querySelectorAll('span')].map(run => ({
      text: run.textContent, font: getComputedStyle(run).fontFamily, weight: getComputedStyle(run).fontWeight,
    })) };
  })()`);
  assert.equal(stage.align, 'right');
  assert.ok(stage.runs.some(run => run.text === '✓' && run.font.includes('Georgia')));
  assert.deepEqual(stage.runs.flatMap(run => [...run.text].map(character => [character, run.weight === '700'])),
    attributes(changed.cell).map(item => [item.character, item.bold]));
  await shot('pptx-ui-013-cell-format-reopened-on-stage');
  await hit('close the slideshow', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'table-cell-format-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'table-cell-format-proof.json'),
      JSON.stringify({ selection: { border, tableOnlyCellShadow, cellShadow, textFeedback, restoredRange }, before: original,
        inserted: typedAttributes, range, after: attributes(changed.cell), stage }, null, 2) + '\n');
  }
  await toggleMax(false);
  passed('PPTX-UI-013 PPTX-085 PPTX-112 native cell caret, mixed range, paragraph, history and saved stage');
}
