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
import { commitSlideText, selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';

const ranges = 'pptx-21-text-ranges-symbols-and-fields.pptx';
const tables = 'pptx-13-native-text-replacement.pptx';
const pages = 'pptx-19-object-clipboard-and-trigger.pptx';
const geometry = 'pptx-18-canvas-geometry-and-groups.pptx';
export const pptxTextClipboardFixtures = [ranges, tables];
export const pptxPageClipboardFixtures = [pages, geometry];
const paper = n => `.document-body .slide-surface[data-document-page="${n}"]:not([hidden])`;
const object = (n, id) => paper(n) + ` [data-slide-shape="${id}"]`;
const thumbnail = n => `.office-nav [data-slide-number="${n}"]`;
const ribbon = '.document-ribbon:not([hidden])';
const button = label => `button[aria-label="${label}"]:not(:disabled)`;
const overlay = '.overlay-layer select[aria-label="粘贴选项"]';
const stage = '.office-slideshow[open]';

function clipboardDriver(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, reopenSavedOffice, ui, until } = context;
  const platformModifier = process.platform === 'darwin' ? 4 : 2;
  const deck = async () => (await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  async function key(key, code, modifiers = 0, command) {
    const event = { key, code: key.length === 1 ? 'Key' + key.toUpperCase() : key, windowsVirtualKeyCode: code, modifiers };
    await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...event, ...(command ? { commands: [command] } : {}) });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...event });
  }
  const shortcut = (keyName, command, shift = false) =>
    key(keyName, keyName.toUpperCase().charCodeAt(0), platformModifier | (shift ? 8 : 0), command);
  const paint = async n => {
    const revision = String((await state()).revision);
    await until(() => evaluate(`${ui(paper(n))}?.dataset.documentRevision === ${JSON.stringify(revision)}`),
      'paint the current native slide revision').catch(async cause => {
      const actual = await evaluate(`({
        pages: [...document.querySelectorAll('.document-body .slide-surface:not([hidden])')].map(node => node.dataset),
        current: document.querySelector('.office-nav [aria-current="page"]')?.dataset,
        notice: document.querySelector('#notice')?.textContent,
      })`);
      throw new Error(JSON.stringify({ n, revision, actual }), { cause });
    });
  };
  const open = async file => {
    await openOffice(file, paper(1));
    const edit = '.document-mode[aria-label="编辑"]';
    if (await evaluate(`Boolean(${ui(edit)})`)) await hit('edit the live native specimen', edit);
    await until(() => evaluate(`Boolean(${ui('.document-mode[aria-label="只读"]:not([aria-busy])')})`), 'settle presentation editing');
    await paint(1);
  };
  const page = async n => {
    const id = (await deck()).slides[n - 1].id;
    await until(() => evaluate(`${ui(thumbnail(n))}?.dataset.slideId === ${JSON.stringify(id)}`), 'mount the matching native thumbnail before clicking it');
    await mouseClick(thumbnail(n));
    await paint(n);
  };
  const select = (editor, start, end = start) => evaluate(selectSlideText(ui(editor), start, end));
  const ready = editor => until(() => evaluate(`document.activeElement === ${ui(editor)}`), 'focus the active native text or cell editor');
  const back = label => hit(label, '.office-quick-actions ' + button(label));
  const readText = () => evaluate('navigator.clipboard.readText()');
  const writeText = value => evaluate('navigator.clipboard.writeText(' + JSON.stringify(value) + ')');
  const writeRich = (plain, html) => evaluate(`navigator.clipboard.write([new ClipboardItem({
    'text/plain': new Blob([${JSON.stringify(plain)}], { type: 'text/plain' }),
    'text/html': new Blob([${JSON.stringify(html)}], { type: 'text/html' })
  })])`);
  async function cold(file, focusPage = 1) {
    await reopenSavedOffice(file, paper(1));
    await hit('open editing tools after reopening the saved source', '.document-mode[aria-label="编辑"]');
    await paint(1);
    if (focusPage !== 1) await page(focusPage);
  }
  async function show(mark, verify) {
    await hit('show slideshow commands', ribbon + ' [role=tab][aria-label="放映"]');
    await hit('play the current native slide', ribbon + ' ' + button('从当前页放映'));
    await until(() => evaluate(`Boolean(${ui(stage)})`), 'open the actual slideshow stage');
    await verify();
    await context.shot(mark);
    await hit('close the actual slideshow', stage + ' ' + button('关闭'));
  }
  return { deck, state, key, shortcut, paint, open, page, select, ready, back, readText, writeText, writeRich, cold, show };
}

export async function checkPptxTextClipboardDesktop(context) {
  const { call, evaluate, hit, mouseClick, mousePoint, passed, project, resize, saveDocument, savedChecklistSamples,
    shot, toggleMax, ui, until, valueOf } = context;
  const { deck, state, key, shortcut, open, page, select, ready, back, readText, writeRich, cold, show } = clipboardDriver(context);
  const note = object(1, '4');
  const noteEditor = note + ' > ' + slideTextEditor;
  const noteModel = async () => (await deck()).slides[0].elements.find(node => node.id === '4');
  const profile = (editor, offset) => evaluate(`(() => {
    const root = ${ui(editor)};
    const run = [...root.querySelectorAll('[data-slide-text-offset]')].find(node => {
      const start = Number(node.dataset.slideTextOffset);
      return start <= ${offset} && start + Number(node.dataset.slideTextLength) > ${offset};
    });
    if (!run) return;
    const style = getComputedStyle(run);
    return { family: style.fontFamily, ink: style.color, weight: style.fontWeight, slope: style.fontStyle };
  })()`);
  const caret = editor => evaluate(`(() => {
    const root = ${ui(editor)}, selected = document.getSelection();
    const run = selected.anchorNode?.parentElement?.closest('[data-slide-text-offset]');
    if (!run || !root.contains(run) || !selected.isCollapsed) return;
    return Number(run.dataset.slideTextOffset) + selected.anchorOffset;
  })()`);
  const hasText = (editor, expected) => until(() => evaluate(`${ui(editor)}?.textContent === ${JSON.stringify(expected.replace(/\n/gu, ''))}`),
    'paint exactly one copy of the pasted text');

  await resize(1640, 980);
  await open(ranges);
  await hit('show the Home clipboard controls', ribbon + ' [role=tab][aria-label="开始"]');
  const original = await noteModel();
  const beforeParts = unzipSync(readFileSync(join(project, ranges)));
  await mouseClick(note + ' [data-slide-text-offset="5"]');
  await ready(noteEditor);
  await select(noteEditor, 6, 16);
  await shortcut('c', 'Copy');
  await until(async () => (await readText()) === original.text.slice(6, 16), 'copy only the selected native styled range to the system clipboard');
  const copiedHTML = await evaluate(`navigator.clipboard.read().then(async items => {
    const item = items.find(item => item.types.includes('text/html'));
    return item ? (await item.getType('text/html')).text() : '';
  })`);
  assert.match(copiedHTML, /<span[^>]*style=/u);
  assert.match(copiedHTML, /exact/u);

  const prefix = 1, finish = 4;
  const value = 'Harbor route';
  const expected = original.text.slice(0, prefix) + value + original.text.slice(finish);
  const formatted = '<span style="font-family:Georgia;font-size:28pt;color:#8B1266"><b>Harbor</b></span><i> route</i>';
  const destination = await profile(noteEditor, prefix);
  await select(noteEditor, prefix, finish);
  await writeRich(value, formatted);
  const baseline = await state();
  await evaluate(`(() => {
    window.slidePasteEvents = [];
    ${ui(noteEditor)}.addEventListener('paste', event => slidePasteEvents.push({
      trusted: event.isTrusted, html: event.clipboardData.types.includes('text/html')
    }));
  })()`);
  await shortcut('v', 'Paste');
  await hasText(noteEditor, expected);
  const sourceProfile = await profile(noteEditor, prefix);
  assert.match(sourceProfile.family, /Georgia/u);
  assert.equal(sourceProfile.ink, 'rgb(139, 18, 102)');
  assert.equal(sourceProfile.weight, '700');
  assert.deepEqual(await evaluate('window.slidePasteEvents'), [{ trusted: true, html: true }]);
  assert.equal(await caret(noteEditor), prefix + value.length);
  assert.equal((await state()).cursor, baseline.cursor);
  await shot('pptx-ui-027-source-text-paste');

  await writeRich('Ignored replacement', '<b>Ignored replacement</b>');
  await valueOf(overlay, 'destination');
  await ready(noteEditor);
  await hasText(noteEditor, expected);
  const matched = await profile(noteEditor, prefix);
  assert.deepEqual(matched, { ...destination, weight: '700' });
  assert.equal(await caret(noteEditor), prefix + value.length);
  await valueOf(overlay, 'plain');
  await ready(noteEditor);
  await hasText(noteEditor, expected);
  const plain = await profile(noteEditor, prefix);
  assert.deepEqual(plain, destination);
  assert.equal(await caret(noteEditor), prefix + value.length);
  await shortcut('z');
  await hasText(noteEditor, original.text);
  assert.equal(await evaluate('document.getSelection().toString()'), original.text.slice(prefix, finish));
  await shortcut('z', undefined, true);
  await hasText(noteEditor, expected);
  assert.equal((await state()).cursor, baseline.cursor);
  await commitSlideText(context);
  await until(async () => (await noteModel()).text === expected, 'commit the final paste mode as a single native edit');
  assert.equal((await state()).cursor, baseline.cursor + 1);
  for (const [label, text] of [['撤销', original.text], ['重做', expected]]) {
    await back(label);
    await until(async () => (await noteModel()).text === text, 'replay the same native text paste');
  }
  await saveDocument();
  await cold(ranges);
  assert.equal((await noteModel()).text, expected);
  await show('pptx-ui-027-reopened-text-in-show', () => until(() => evaluate(`${ui(stage + ' [data-presentation-shape="4"]')}?.textContent.includes(${JSON.stringify(value)})`),
    'display the saved replacement in the actual show'));
  const afterParts = unzipSync(readFileSync(join(project, ranges)));
  assert.deepEqual(Object.keys(afterParts).filter(part => !Buffer.from(afterParts[part]).equals(beforeParts[part])), ['ppt/slides/slide1.xml']);

  await toggleMax(false);
  await open(tables);
  await page(3);
  const table = object(3, '3');
  const cell = table + ' td[data-slide-cell="3:cell:1:1"]';
  const cellEditor = cell + slideTextEditor;
  const tableModel = async () => (await deck()).slides[2].elements.find(node => node.id === '3');
  const cellData = async () => (await tableModel()).rows[1].cells[1];
  const cellBefore = await cellData();
  const cells = (await tableModel()).rows.flatMap(row => row.cells).map(({ id, text }) => [id, text]);
  const clickCellMargin = await until(() => evaluate(`(() => {
    const cell = ${ui(cell)}, box = cell.getBoundingClientRect();
    for (const y of [7, box.height - 7]) for (const x of [box.width - 9, 11]) {
      const point = { x: box.left + x, y: box.top + y };
      const hit = document.elementFromPoint(point.x, point.y);
      if (cell.contains(hit) && !hit.closest('[data-slide-text-offset], button')) return point;
    }
  })()`), 'find the actual cell padding outside its glyphs and resize handles');
  for (const type of ['mousePressed', 'mouseReleased']) {
    await call('Input.dispatchMouseEvent', { type, ...clickCellMargin, button: 'left', clickCount: 1 });
  }
  await until(() => evaluate(`document.activeElement === ${ui(cell)} && !${ui(cellEditor)}`), 'select the whole cell from its padding');
  await shortcut('c');
  await until(async () => (await readText()) === cellBefore.text, 'cell copy reads only the selected cell');
  await writeRich(value, formatted);
  const cellBaseline = await state();
  await shortcut('v');
  await ready(cellEditor);
  await hasText(cellEditor, value);
  await valueOf(overlay, 'destination');
  await ready(cellEditor);
  await hasText(cellEditor, value);
  assert.equal(await caret(cellEditor), value.length);
  const cellStyle = await profile(cellEditor, 0);
  assert.equal(cellStyle.weight, '700');
  assert.notEqual(cellStyle.ink, sourceProfile.ink);
  await shot('pptx-ui-027-cell-destination-style');
  await commitSlideText(context);
  await until(async () => (await cellData()).text === value, 'commit to the original cell');
  assert.equal((await state()).cursor, cellBaseline.cursor + 1);
  assert.deepEqual((await tableModel()).rows.flatMap(row => row.cells).map(({ id, text }) => [id, text]),
    cells.map(([id, old]) => [id, id === cellBefore.id ? value : old]));
  for (const [label, text] of [['撤销', cellBefore.text], ['重做', value]]) {
    await back(label);
    await until(async () => (await cellData()).text === text, 'replay only the native cell paste');
  }
  await saveDocument();
  await cold(tables, 3);
  assert.equal((await cellData()).text, value);
  await show('pptx-ui-027-reopened-cell-in-show', () => until(() => evaluate(`${ui(stage + ' [data-slide-cell="3:cell:1:1"]')}?.textContent === ${JSON.stringify(value)}`),
    'paint the saved text in the actual slideshow table cell'));
  if (savedChecklistSamples) {
    for (const name of pptxTextClipboardFixtures) copyFileSync(join(project, name), join(savedChecklistSamples, name));
    writeFileSync(join(savedChecklistSamples, 'pptx-text-clipboard-proof.json'), JSON.stringify({
      copiedRange: original.text.slice(6, 16), copiedHTML, sourceProfile, matched, plain, original: original.text,
      expected, originalCell: cellBefore.text, cellId: cellBefore.id, cellStyle, finalCell: value,
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-027 trusted rich text paste, in-place mode replacement, range and cell routing, history and cold playback');
}

export async function checkPptxPageClipboardDesktop(context) {
  const { evaluate, hit, mouseClick, mousePoint, passed, project, resize, saveDocument, savedChecklistSamples,
    shot, toggleMax, ui, until, call } = context;
  const { deck, state, shortcut, open, page, back, cold, readText, writeText, show } = clipboardDriver(context);
  const marker = 'web application/x-mokrew-presentation-selection';
  const native = () => evaluate(`navigator.clipboard.read().then(items => items.some(item => item.types.includes(${JSON.stringify(marker)})))`);
  const ids = document => document.slides.map(slide => slide.id);
  const shapeSignature = slide => slide.elements.map(item => [item.id, item.type, item.name, item.text]);
  const selected = () => evaluate(`[...document.querySelectorAll('.office-nav [data-slide-id][aria-pressed="true"]')].map(node => node.dataset.slideId)`);
  const triggerInShow = () => {
    const trigger = stage + ' [data-presentation-shape="4"]';
    const outcome = stage + ' [data-presentation-shape="5"]';
    return (async () => {
      await until(() => evaluate(`${ui(trigger)}?.getAttribute('role') === 'button' && ${ui(outcome)}?.style.opacity === '0'`),
        'render the pasted native click trigger and hidden destination');
      await mouseClick(trigger);
      await until(() => evaluate(`Number(getComputedStyle(${ui(outcome)}).opacity) > .99`),
        'fire the copied native animation in the real slideshow');
    })();
  };

  await resize(1680, 1010);
  await open(pages);
  const original = await deck();
  assert.equal(original.slides.length, 2);
  const originalSource = unzipSync(readFileSync(join(project, pages)));
  await page(1);
  await shortcut('x');
  await until(async () => JSON.stringify(ids(await deck())) === JSON.stringify(ids(original).slice(1)),
    'cut exactly the focused thumbnail to the native clipboard');
  await until(native, 'keep the cut slide on the native clipboard');
  await back('撤销');
  await until(async () => JSON.stringify(ids(await deck())) === JSON.stringify(ids(original)), 'undo the single cut page transaction');
  await page(1);
  const second = await mousePoint(thumbnail(2));
  for (const type of ['mousePressed', 'mouseReleased']) await call('Input.dispatchMouseEvent', {
    type, ...second, button: 'left', buttons: type === 'mousePressed' ? 1 : 0, clickCount: 1, modifiers: 8,
  });
  await until(async () => JSON.stringify(await selected()) === JSON.stringify(ids(original)),
    'select both authored pages in range order');
  await hit('show Home for the selected thumbnail range', ribbon + ' [role=tab][aria-label="开始"]');
  await evaluate(`${ui(thumbnail(2))}.focus({ preventScroll: true })`);
  const markerValue = () => evaluate(`navigator.clipboard.read().then(async items => {
    const item = items.find(item => item.types.includes(${JSON.stringify(marker)}));
    return item ? (await item.getType(${JSON.stringify(marker)})).text() : '';
  })`);
  const cutToken = await markerValue();
  await mouseClick(ribbon + ' ' + button('复制'));
  await until(async () => {
    const token = await markerValue();
    return token && token !== cutToken;
  }, 'copy the entire thumbnail range from the Home ribbon');
  await until(native, 'publish the native thumbnail clipboard marker');
  const copiedTitle = await readText();
  assert.equal(copiedTitle.split('\n').length, 2);
  assert.equal((await state()).dirty, false);

  const starting = await state();
  await hit('open the Home clipboard controls for the thumbnail focus', ribbon + ' [role=tab][aria-label="开始"]');
  await evaluate(`${ui(thumbnail(2))}.focus({ preventScroll: true })`);
  await mouseClick(ribbon + ' ' + button('粘贴'));
  const after = await until(async () => {
    const current = await deck();
    return current.slides.length === 4 && current;
  }, 'paste the two native pages beside the selected thumbnail');
  const copied = after.slides.slice(2);
  assert.deepEqual(ids(after).slice(0, 2), ids(original));
  assert.deepEqual(copied.map(slide => slide.layout.partPath), original.slides.map(slide => slide.layout.partPath));
  assert.deepEqual(copied.map(shapeSignature), original.slides.map(shapeSignature));
  await until(async () => JSON.stringify(await selected()) === JSON.stringify(copied.map(slide => slide.id)),
    'select the page clipboard results');
  assert.equal((await state()).cursor, starting.cursor + 1);
  await shot('pptx-ui-027-pasted-thumbnail-selection');
  await back('撤销');
  await until(async () => (await deck()).slides.length === 2, 'undo the copied page range together');
  await back('重做');
  await until(async () => JSON.stringify(ids(await deck())) === JSON.stringify(ids(after)), 'redo the same copied page identities');
  await saveDocument();
  await cold(pages, 3);
  assert.deepEqual((await deck()).slides.slice(2).map(shapeSignature), copied.map(shapeSignature));
  await show('pptx-ui-027-reopened-copied-page-trigger', triggerInShow);

  await toggleMax(false);
  await open(geometry);
  const target = await deck();
  await page(1);
  await shortcut('v');
  const imported = await until(async () => {
    const model = await deck();
    return model.slides.length === target.slides.length + copied.length && model;
  }, 'paste the frozen native page selection between documents');
  assert.deepEqual(imported.slides.slice(1, 3).map(shapeSignature), original.slides.map(shapeSignature));
  assert.notEqual(imported.slides[1].layout.partPath, target.slides[0].layout.partPath);
  assert.deepEqual(imported.slides.filter(slide => ids(target).includes(slide.id)).map(slide => slide.layout.partPath),
    target.slides.map(slide => slide.layout.partPath));
  await page(2);
  await show('pptx-ui-027-cross-deck-source-theme', triggerInShow);

  await page(1);
  const objectBefore = (await deck()).slides[0].elements;
  const known = objectBefore.find(shape => shape.id === '4');
  assert.ok(known);
  const targetShape = object(1, '4');
  await hit('select a drawing on the original destination page', targetShape);
  await evaluate(`${ui(targetShape)}.focus({ preventScroll: true })`);
  await shortcut('c');
  await until(async () => await readText() === (known.text || known.name) && await native(), 'copy the native drawing at canvas focus');
  const textFallback = 'Clipboard handoff\nCanvas text can be saved.';
  await writeText(textFallback);
  assert.equal(await native(), false);
  await shortcut('v');
  const box = await until(async () => {
    const model = (await deck()).slides[0];
    return model.elements.find(node => node.text === textFallback);
  }, 'paste external clipboard text as one usable native text box');
  assert.equal(box.textBox, true);
  assert.equal((await deck()).slides[0].elements.length, objectBefore.length + 1);
  await until(() => evaluate(`Boolean(${ui(object(1, box.id) + '.office-active-object')})`), 'select the canvas paste result');

  const png = Object.entries(originalSource).find(([path]) => /^ppt\/media\/.*\.png$/u.test(path))?.[1];
  assert.ok(png);
  await evaluate(`navigator.clipboard.write([new ClipboardItem({ 'image/png': new Blob([
    Uint8Array.from(atob(${JSON.stringify(Buffer.from(png).toString('base64'))}), c => c.charCodeAt(0))
  ], { type: 'image/png' }) })])`);
  await evaluate(`${ui(object(1, box.id))}.focus({ preventScroll: true })`);
  await shortcut('v');
  const picture = await until(async () => {
    const model = (await deck()).slides[0];
    return model.elements.find(node => node.type === 'image' && !objectBefore.some(shape => shape.id === node.id));
  }, 'paste a PNG as a usable native picture');
  const imageSelector = object(1, picture.id) + ' img';
  const dimensions = await until(() => evaluate(`${ui(imageSelector)}?.naturalWidth > 0 &&
    [${ui(imageSelector)}.naturalWidth, ${ui(imageSelector)}.naturalHeight]`), 'paint the clipboard picture at observed size');
  assert.ok(Math.abs(picture.bounds.width / picture.bounds.height - dimensions[0] / dimensions[1]) < .001);
  await back('撤销');
  await until(async () => (await deck()).slides[0].elements.length === objectBefore.length + 1, 'undo the clipboard image');
  await back('重做');
  await until(async () => (await deck()).slides[0].elements.some(node => node.id === picture.id), 'redo the clipboard image');
  await saveDocument();
  await cold(geometry);
  assert.deepEqual((await deck()).slides[0].elements.find(node => node.id === picture.id).bounds, picture.bounds);
  assert.equal((await deck()).slides[0].elements.find(node => node.id === box.id).text, textFallback);
  assert.deepEqual((await deck()).slides.slice(1, 3).map(shapeSignature), original.slides.map(shapeSignature));
  await show('pptx-ui-027-external-clipboard-in-show', () => until(() => evaluate(`
    ${ui(stage + ' [data-presentation-shape="' + picture.id + '"] img')}?.naturalWidth === ${dimensions[0]}
    && ${ui(stage + ' [data-presentation-shape="' + box.id + '"]')}?.textContent.includes('Clipboard handoff')`),
    'paint the original clipboard text and image together after reopening'));
  if (savedChecklistSamples) {
    for (const name of pptxPageClipboardFixtures) copyFileSync(join(project, name), join(savedChecklistSamples, name));
    writeFileSync(join(savedChecklistSamples, 'pptx-page-clipboard-proof.json'), JSON.stringify({
      source: ids(original), pasted: copied.map(slide => [slide.id, slide.layout.partPath]), titleClipboard: copiedTitle,
      insertedAcrossDecks: imported.slides.slice(1, 3).map(slide => [slide.id, slide.layout.partPath]),
      textBox: { id: box.id, text: box.text }, picture: { id: picture.id, dimensions, bounds: picture.bounds },
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-027 native thumbnail ranges and canvas fallback from the real system clipboard, history and cold playback');
}
export const pptxCutFixtures = [ranges, pages];
export async function checkPptxHomeCutDesktop(context) {
  const { evaluate, hit, mouseClick, passed, project, resize, saveDocument, savedChecklistSamples, toggleMax, ui, until } = context;
  const { deck, state, shortcut, open, select, ready, back, readText, writeText, cold } = clipboardDriver(context);
  const action = label => hit(label, ribbon + ' ' + button(label));
  const notes = () => deck().then(d => d.slides[0].elements.find(e => e.id === '4').text);
  const identities = () => deck().then(d => d.slides[0].elements.map(e => e.id));
  async function verify(tag, file, read, initial, result, cursor) {
    const expect = value => until(async () => JSON.stringify(await read()) === JSON.stringify(value), tag + ' AST');
    await expect(result);
    assert.equal((await state()).cursor, cursor + 1);
    await back('撤销');
    await expect(initial);
    await back('重做');
    await expect(result);
    await saveDocument();
    await cold(file);
    assert.deepEqual(await read(), result);
    if (savedChecklistSamples) copyFileSync(join(project, file), join(savedChecklistSamples, tag + '.pptx'));
    passed(tag);
  }
  await resize(1640, 980);
  await open(ranges);
  const note = object(1, '4'), editor = note + ' > ' + slideTextEditor;
  const original = await notes(), cursor = (await state()).cursor;
  await mouseClick(note + ' [data-slide-text-offset="5"]');
  await ready(editor);
  await select(editor, 6, 16);
  await writeText('');
  await action('剪切');
  await until(async () => await readText() === original.slice(6, 16), 'cut only selected characters');
  const shortened = original.slice(0, 6) + original.slice(16);
  const matches = text => until(() => evaluate(ui(editor) + '?.textContent===' + JSON.stringify(text.replace(/\n/gu, ''))), 'inline cut');
  await matches(shortened);
  await shortcut('z');
  await matches(original);
  assert.equal(await evaluate('document.getSelection().toString()'), original.slice(6,16));
  await shortcut('z', undefined, true);
  await matches(shortened);
  await commitSlideText(context);
  await verify('U-B02-text', ranges, notes, original, shortened, cursor);
  await toggleMax(false);
  await open(pages);
  const initial = await identities(), before = (await state()).cursor;
  const picture = object(1, '9');
  await mouseClick(picture);
  await until(() => evaluate(ui(picture) + '?.classList.contains("office-active-object")'), 'select the native picture');
  await hit('show clipboard', ribbon + ' [role=tab][aria-label="开始"]');
  await action('剪切');
  await until(() => evaluate('navigator.clipboard.read().then(items=>items.some(i=>i.types.includes("web application/x-mokrew-presentation-selection")))'), 'picture selection on clipboard');
  await verify('U-B02-object', pages, identities, initial, initial.filter(id => id !== '9'), before);
  assert.equal((await deck()).slides.length, 2);
  await toggleMax(false);
}
