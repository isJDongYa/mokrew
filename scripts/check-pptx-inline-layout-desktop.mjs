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
import { copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { commitSlideText, enterSlideFormat, selectSlideText, slideFormatInput, slideTextEditor } from './check-pptx-text-input.mjs';

const ranges = 'pptx-21-text-ranges-symbols-and-fields.pptx';
const tables = 'pptx-13-native-text-replacement.pptx';
const flow = 'pptx-45-native-text-flow-and-fit.pptx';
const lists = 'pptx-22-paragraph-properties-and-lists.pptx';
const centered = 'pptx-18-canvas-geometry-and-groups.pptx';
export const pptxInlineLayoutFixtures = [ranges, tables, flow, lists, centered];

const canvas = (page = 1) => `.document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
const shape = (id, page) => `${canvas(page)} [data-slide-shape="${id}"]`;
const properties = ({ text, fontFamily, fontSize, bold, italic, color, underline, language }) =>
  [...text].map(character => [character, fontFamily, fontSize, bold, italic, color, underline, language]);
const characters = body => body.paragraphs.flatMap(line => line.runs.flatMap(properties));
const editButton = '.document-mode[aria-label="编辑"]';

export async function checkPptxInlineLayout(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const native = async (page, id) => {
    const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' });
    return content.presentation.slides[page - 1].elements.find(shape => shape.id === id);
  };
  const cursor = async () => (await host.runtime.dispatch('document.status', { id: await activeDocument() })).cursor;
  const open = async name => {
    await openOffice(name, canvas());
    await hit('edit the actual presentation file', editButton);
  };
  const page = async index => {
    await hit('switch to page ' + index, '.office-nav [data-slide-number="' + index + '"]');
    await until(() => evaluate('Boolean(' + ui(canvas(index)) + ')'), 'the selected native slide is visible');
  };
  const key = async (key, windowsVirtualKeyCode, modifiers = 0) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode, modifiers });
  };
  const input = text => call('Input.insertText', { text });
  const edit = async (owner, selector) => {
    await until(() => evaluate('Boolean(' + ui(owner) + ')'), 'mount the editable object');
    await evaluate(ui(owner) + '.focus()');
    await key('F2', 113);
    await until(() => evaluate('document.activeElement === ' + ui(selector)), 'focus the text inside the original canvas object');
  };
  const paint = selector => evaluate(`(() => {
    const root = ${ui(selector)};
    return [...root.querySelectorAll('[data-slide-text-offset]')].map(span => {
      const style = getComputedStyle(span);
      return [span.textContent, style.fontFamily, style.fontSize, style.fontWeight,
        style.fontStyle, style.color, style.textDecorationLine, style.backgroundColor];
    });
  })()`);
  const undo = label => hit(label, `.office-quick-actions button[aria-label="${label}"]:not(:disabled)`);
  const preserve = name => {
    if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, name));
  };

  await resize(1620, 970);
  await open(ranges);
  await hit('show the slide Home tab', '[role=tab][aria-label="开始"]');
  const note = shape('4', 1);
  const noteBox = note + ' > .slide-text-box';
  const noteEditor = noteBox + slideTextEditor;
  await until(() => evaluate('Boolean(' + ui(noteBox) + ')'), 'mount the styled native text box');
  const before = await native(1, '4');
  const styles = characters(before.textBody);
  const originalPaint = await paint(noteBox);
  const position = before.textBody.paragraphs[0].runs[0].text.length + 1;
  const baseline = await cursor();
  await shot('pptx-111-mixed-styles-before');
  await edit(note, noteEditor);
  assert.deepEqual(await paint(noteEditor), originalPaint);
  const italicButton = '.document-ribbon button[aria-label="斜体"]:not(:disabled)';
  const sameSize = before.textBody.paragraphs[0].runs.slice(0, 4).map(run => run.text).join('').length;
  await evaluate(selectSlideText(ui(noteEditor), 0, sameSize));
  await until(() => evaluate(`${ui(italicButton)}?.getAttribute('aria-pressed') === 'mixed'
    && ${ui(slideFormatInput('字号'))}?.value === '26'`), 'the live range shows mixed italics and its shared point size');
  const italicRun = before.textBody.paragraphs[0].runs.slice(0, 3).reduce((total, run) => total + run.text.length, 0) + 2;
  await evaluate(selectSlideText(ui(noteEditor), italicRun));
  await until(() => evaluate(`${ui(italicButton)}?.getAttribute('aria-pressed') === 'true'`), 'report italics at the caret in the authored run');
  await evaluate(selectSlideText(ui(noteEditor), position));
  await until(() => evaluate(`${ui(italicButton)}?.getAttribute('aria-pressed') === 'false'`), 'update the caret format when it crosses the style boundary');
  const chooseFormat = async (label, value) => {
    const field = ui(slideFormatInput(label));
    await enterSlideFormat(context, slideFormatInput(label), value);
    await until(() => evaluate(`document.activeElement === ${ui(noteEditor)} && ${field}?.value === ${JSON.stringify(value)}`),
      'continue typing at the original caret with the chosen ' + label);
  };
  await chooseFormat('字体', 'Georgia');
  await chooseFormat('字号', '32');
  await mouseClick(italicButton);
  await until(() => evaluate(`document.activeElement === ${ui(noteEditor)}`), 'the physical font button returns focus to the caret');
  assert.equal(await cursor(), baseline);
  assert.deepEqual(await paint(noteEditor), originalPaint);
  await input('✓');
  const typed = await paint(noteEditor);
  const product = typed.find(row => row[0] === '✓');
  assert.ok(product?.[1].includes('Georgia'));
  assert.equal(product[4], 'italic');
  assert.equal((await native(1, '4')).text, before.text);
  await shot('pptx-112-insertion-format-live');
  await commitSlideText(context);
  const changed = await until(async () => {
    const note = await native(1, '4');
    return note.text.includes('✓') && note;
  }, 'the regular canvas insertion is saved as native runs');
  const styled = characters(changed.textBody);
  assert.equal(styled[position][0], '✓', `Insert at ${position}: ${JSON.stringify(before.text)} to ${JSON.stringify(changed.text)}`);
  assert.equal(styled[position][1], 'Georgia');
  assert.equal(styled[position][2], 32);
  assert.equal(styled[position][4], true);
  assert.deepEqual(styled.filter(([character]) => character !== '✓'), styles);
  assert.equal(await cursor(), baseline + 1);
  await undo('撤销');
  await until(async () => (await native(1, '4')).text === before.text, 'undo the one native insertion');
  await undo('重做');
  await until(async () => (await native(1, '4')).text === changed.text, 'redo the styled native insertion');
  await until(() => evaluate(`${ui(noteBox)}?.textContent.includes('✓')`), 'paint the redone text on the editing surface');

  await edit(note, noteEditor);
  const firstLine = changed.textBody.paragraphs[0].text;
  await evaluate(selectSlideText(ui(noteEditor), firstLine.length - 2, firstLine.length + 3));
  await input('续');
  assert.equal(await evaluate(ui(noteEditor) + '.querySelectorAll(".slide-text-paragraph").length'), 1);
  await key('Backspace', 8);
  await key('Delete', 46);
  assert.ok(await evaluate(`Boolean(${ui(noteEditor)})`));
  assert.equal((await native(1, '4')).text, changed.text);
  if (await evaluate("Boolean(document.querySelector('.office-slide-quick-tools'))")) {
    await key('Escape', 27);
    await until(() => evaluate("!document.querySelector('.office-slide-quick-tools')"), 'close the floating selection tools first');
  }
  if (await evaluate('Boolean(' + ui(noteEditor) + ')')) await key('Escape', 27);
  await until(() => evaluate(`!${ui(noteEditor)} && document.activeElement === ${ui(note)}
    && ${ui(note)}.classList.contains('office-active-object')`), 'Escape returns to selection without removing the object');
  await key('Delete', 46);
  const deletion = await until(async () => !await native(1, '4') ? 'deleted'
    : await evaluate("document.querySelector('#notice')?.innerText"), 'Delete in object mode deletes the selected native object');
  assert.equal(deletion, 'deleted');
  await undo('撤销');
  await until(async () => (await native(1, '4'))?.text === changed.text, 'undo object deletion independently of text editing');
  await saveDocument();
  await reopenSavedOffice(ranges, canvas());
  assert.deepEqual(characters((await native(1, '4')).textBody), styled);
  preserve(ranges);
  await shot('pptx-112-insertion-format-reopened');
  passed('PPTX-077', 'PPTX-080', 'PPTX-112');
  await toggleMax(false);

  await open(tables);
  await page(3);
  const td = shape('3', 3) + ' td[data-slide-cell="3:cell:1:1"]';
  const cellEditor = td + slideTextEditor;
  const cell = async () => (await native(3, '3')).rows[1].cells[1];
  await until(() => evaluate('Boolean(' + ui(td) + ')'), 'render the mixed-format native cell');
  const originalCell = await cell();
  const fill = await evaluate(`getComputedStyle(${ui(td)}).backgroundColor`);
  const cellPaint = await paint(td);
  assert.equal(cellPaint.length, 2);
  assert.notEqual(cellPaint[0][3], cellPaint[1][3]);
  await shot('pptx-111-table-mixed-before');
  const cellGlyph = td + ' [data-slide-text-offset="0"]';
  await mouseClick(cellGlyph);
  await until(() => evaluate(`document.activeElement === ${ui(cellEditor)} &&
    ${ui(cellGlyph)}.contains(window.getSelection().anchorNode)`), 'single-click editing locates the caret on the original cell glyph');
  assert.deepEqual(await paint(cellEditor), cellPaint);
  await evaluate(selectSlideText(ui(cellEditor), 3));
  await input('✓');
  assert.deepEqual((await paint(cellEditor)).map(row => row.slice(1)), cellPaint.map(row => row.slice(1)));
  assert.equal(await evaluate(`getComputedStyle(${ui(cellEditor)}).backgroundColor`), fill);
  await shot('pptx-111-table-mixed-live');
  await commitSlideText(context);
  await until(async () => (await cell()).text.includes('✓'), 'the mixed cell changes in the current presentation');
  const edited = await cell();
  assert.deepEqual(characters(edited.textBody).filter(([char]) => char !== '✓'), characters(originalCell.textBody));
  await undo('撤销');
  await until(async () => (await cell()).text === originalCell.text, 'undo mixed cell input');
  await undo('重做');
  await until(async () => (await cell()).text === edited.text, 'redo mixed cell input');
  await until(() => evaluate(`${ui(td)}?.textContent.includes('✓')`), 'paint the redone text in its table');
  await mouseClick(cellGlyph);
  await until(() => evaluate('Boolean(' + ui(cellEditor) + ')'), 'reenter the cell editor');
  await key('Escape', 27);
  await until(() => evaluate(`!${ui(cellEditor)} && ${ui(td)}?.matches('[aria-selected="true"]')`), 'first Escape keeps the cell selected');
  await key('Escape', 27);
  await until(() => evaluate(`!${ui(td)}?.hasAttribute('aria-selected') &&
    ${ui(shape('3', 3))}?.classList.contains('office-active-object')`), 'second Escape keeps only the table selected');
  await key('Escape', 27);
  await until(() => evaluate(`!${ui(shape('3', 3))}?.classList.contains('office-active-object')`), 'third Escape returns to the slide');
  passed('PPTX-085 cell glyph and Escape hierarchy');
  await saveDocument();
  await reopenSavedOffice(tables, canvas());
  assert.deepEqual(characters((await cell()).textBody), characters(edited.textBody));
  preserve(tables);
  passed('PPTX-111 mixed style table and text box');
  await toggleMax(false);

  await open(flow);
  const checkDirectionalCaret = async (id, sample, writingMode, label, alignment) => {
    const shapeSelector = shape(id, 1);
    const editor = shapeSelector + ' > ' + slideTextEditor;
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true)))))');
    const point = await until(() => evaluate(`(() => {
      const runs = [...(${ui(shapeSelector)}?.querySelectorAll('[data-slide-text-offset]') ?? [])];
      const run = runs.find(node => node.textContent.includes(${JSON.stringify(sample)}));
      if (!(run?.firstChild instanceof Text)) return;
      const glyph = document.createRange();
      glyph.setStart(run.firstChild, 1);
      glyph.setEnd(run.firstChild, 2);
      const box = glyph.getBoundingClientRect();
      for (const share of [.25, .75]) {
        const x = Math.round(box.x + box.width * share);
        const y = Math.round(box.y + box.height * share);
        const caret = document.caretPositionFromPoint(x, y);
        if (caret?.offsetNode === run.firstChild && run.contains(document.elementFromPoint(x, y))) {
          return { x, y, offset: caret.offset, run: run.textContent };
        }
      }
    })()`), 'locate a rendered glyph for ' + label);
    const { x, y, offset, run } = point;
    await call('Input.dispatchMouseEvent', { x, y, type: 'mousePressed', button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { x, y, type: 'mouseReleased', button: 'left', clickCount: 1 });
    const caretState = () => evaluate(`(() => {
      const root = ${ui(editor)};
      const selection = window.getSelection();
      const line = selection?.anchorNode?.parentElement?.closest('.slide-text-paragraph');
      return { writingMode: root && getComputedStyle(root).writingMode, collapsed: selection?.isCollapsed,
        alignment: line && getComputedStyle(line).textAlign,
        run: selection?.anchorNode?.textContent, offset: selection?.anchorOffset };
    })()`);
    await until(async () => {
      const actual = await caretState();
      return actual?.writingMode === writingMode && actual.collapsed && actual.run === run && actual.offset === offset
        && (!alignment || actual.alignment === alignment);
    }, 'use the real editable caret on ' + label).catch(async error => {
      throw new Error(error.message + ' · ' + JSON.stringify({ expected: point, actual: await caretState() }), { cause: error });
    });
    await input('✓');
    assert.ok(await evaluate(ui(editor) + '.textContent.includes("✓")'));
    await shot('pptx-079-' + label);
    await key('Escape', 27);
  };
  await checkDirectionalCaret('6', '北岸', 'vertical-rl', 'east-asian-vertical');
  await checkDirectionalCaret('5', 'A12-34', 'horizontal-tb', 'bidirectional');
  passed('PPTX-079 vertical and bidirectional native caret');
  await page(2);
  const shrink = shape('5', 2);
  const box = shrink + ' > .slide-text-box';
  const editor = box + slideTextEditor;
  const scaleBox = canvas(2) + ' [data-slide-text-object="slide:5"] > .slide-text-box';
  const scale = () => evaluate(`Number(${ui(scaleBox)}?.style.getPropertyValue('--slide-text-scale'))`);
  const measured = () => evaluate(ui(scaleBox)+'?.dataset.slideTextOwner==="engine"');
  const originalScale = await until(async () => await measured() && scale(), 'measure the authored autofit geometry');
  const original = (await native(2, '5')).text;
  await edit(shrink, editor);
  const extension = ' Verify south gate access.'.repeat(10);
  await input(extension);
  const liveScale = await until(async () => {
    const value = await scale();
    return value > 0 && value < originalScale - .03 && await measured() && value;
  }, 'font shrink-to-fit recalculates while the caret is still in the original line boxes');
  await shot('pptx-081-live-shrink');
  await page(1);
  await until(async () => (await native(2, '5')).text === original + extension, 'switching slides writes the text to the original page');
  await undo('撤销');
  await until(async () => (await native(2, '5')).text === original, 'undo the committed layout edit');
  await undo('重做');
  await until(async () => (await native(2, '5')).text === original + extension, 'redo the committed layout edit');
  await saveDocument();
  await reopenSavedOffice(flow, canvas());
  assert.equal((await native(2, '5')).text, original + extension);
  await page(2);
  await until(async () => await measured() && Math.abs(await scale() - liveScale) < .03, 'reopened text fits the original geometry');
  const reopened = await scale();
  assert.equal(reopened, liveScale);
  console.log('Reopened shrink', JSON.stringify({ originalScale, liveScale, reopened }));
  await shot('pptx-081-reopened-shrink');
  preserve(flow);
  passed('PPTX-081 live autofit and page switch');
  await toggleMax(false);

  await open(lists);
  const steps = shape('6', 1);
  const stepsEditor = steps + ' > ' + slideTextEditor;
  const markers = () => evaluate(`[...${ui(canvas() + ' [data-slide-text-object="slide:6"]')}.querySelectorAll('.slide-paragraph-marker')]
    .map(node => node.textContent).join(' ')`);
  await until(async () => await markers() === '3. 4. 7.', 'paint the original numbering, continuation and explicit restart');
  await edit(steps, stepsEditor);
  const oldSteps = await native(1, '6');
  await evaluate(selectSlideText(ui(stepsEditor), 6));
  await key('Enter', 13);
  await input(' ✓');
  assert.equal(await markers(), '3. 4. 5. 7.', 'continue the numbered sequence while inserting an editable paragraph');
  await shot('pptx-111-authored-list-live');
  await commitSlideText(context);
  const newSteps = await until(async () => {
    const shape = await native(1, '6');
    return shape.textBody.paragraphs.length === 4 && shape;
  }, 'commit the inserted numbered paragraph');
  assert.deepEqual(newSteps.textBody.paragraphs.map(line => line.bullet.explicitStart), [3, undefined, undefined, 7]);
  await undo('撤销');
  await until(async () => (await native(1, '6')).text === oldSteps.text, 'undo the numbered paragraph and its text');
  await undo('重做');
  await until(async () => (await native(1, '6')).text === newSteps.text, 'redo the numbered paragraph and its text');
  await saveDocument();
  await reopenSavedOffice(lists, canvas());
  const authoredList = shape => shape.textBody.paragraphs.map(({ id, bullet, endParagraphRunProperties, ...paragraph }) => ({
    ...paragraph, endParagraphRunProperties: endParagraphRunProperties ?? {}, bullet: { ...bullet, startAt: bullet.startAt ?? 1 },
  }));
  assert.deepEqual(authoredList(await native(1, '6')), authoredList(newSteps));
  await until(async () => await markers() === '3. 4. 5. 7.', 'preserve the authored numbering and spacing after reopening');
  await shot('pptx-111-authored-list-reopened');
  preserve(lists);
  passed('PPTX-111 insertion and numbering in the original list');
  await toggleMax(false);

  await open(centered);
  const centeredText = (await native(1, '5')).text;
  assert.equal(centeredText, 'Process check');
  const centeredCursor = await cursor();
  await checkDirectionalCaret('5', centeredText, 'horizontal-tb', 'center-aligned', 'center');
  assert.equal(await cursor(), centeredCursor);
  assert.equal((await native(1, '5')).text, centeredText);
  passed('PPTX-079 painted center-aligned line and reversible caret input');
  await toggleMax(false);
}
