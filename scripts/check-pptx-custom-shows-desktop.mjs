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
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const fixture = 'pptx-09-native-show-settings.pptx';
const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const dialog = '.office-slideshow[open]';
const stage = dialog + ' .office-slideshow-stage';
const picker = dialog + ' select[aria-label="跳转幻灯片"]';
const button = (name, scope = '.document-ribbon:not([hidden])') =>
  scope + ' button[aria-label=' + JSON.stringify(name) + ']';
const next = button('下一页', dialog);
const previous = button('上一页', dialog);
const originalTitles = [
  'Section A opening', 'Section A main', 'Hidden verification slide', 'Section B opening', 'Section B final',
];
const changedParts = ['ppt/presProps.xml', 'ppt/presentation.xml'];
export const pptxCustomShowFixtures = [fixture];

export async function checkPptxCustomShowsDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, tree, ui, until, waitForForm } = context;
  const file = join(project, fixture);
  const sourceBytes = readFileSync(file);
  const sourceParts = unzipSync(sourceBytes);
  const name = 'Inspection briefing';
  const renamed = 'Revised inspection briefing';
  const showMenu = name => '[role=menuitem][aria-label=' + JSON.stringify(name) + ']';
  const state = async () => {
    const id = await activeDocument();
    return (await host.runtime.dispatch('document.preview', { id })).content.presentation;
  };
  const untilState = (evaluatePresentation, description) =>
    until(async () => evaluatePresentation(await state()), description);
  const slideTab = () => hit('open slideshow editing controls', '.document-ribbon:not([hidden]) [role=tab][aria-label="放映"]');
  const edit = async () => {
    await hit('enter slideshow edit mode', '.document-mode[aria-label="编辑"]');
    await slideTab();
  };
  const closeShow = async () => {
    await hit('close slide show', button('关闭', dialog));
    await until(() => evaluate('!' + ui(dialog)), 'slide show is closed');
  };
  const configure = async (fields, expected = {}) => {
    await until(() => evaluate('Boolean(' + ui('.form-popover form') + ')'), 'the show settings form appears');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      const field = (name) => form.querySelector('[aria-label=' + JSON.stringify(name) + ']');
      for (const [label, value] of Object.entries(${JSON.stringify(expected)})) {
        if (field(label).value !== value) throw new Error('Unexpected value for ' + label);
      }
      for (const [label, value] of Object.entries(${JSON.stringify(fields)})) field(label).value = value;
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  const comparePages = async pages => {
    const labels = await evaluate('Array.from(' + ui(picker) + '.options, option => Number(option.text.split(" · ")[0]))');
    assert.deepEqual(labels, pages);
  };
  const observe = async (number, occurrence) => {
    const id = expectedIds[number - 1];
    const title = originalTitles[number - 1];
    await until(() => evaluate(`(() => {
      const stage = ${ui(stage)};
      return stage?.dataset.slideId === ${JSON.stringify(id)} && stage.innerText.includes(${JSON.stringify(title)})
        && ${ui(picker)}.value === ${JSON.stringify(String(occurrence))};
    })()`), 'actual displayed show page ' + number + ' at occurrence ' + occurrence);
    const hidden = await evaluate(`[...document.querySelectorAll('.office-slideshow[open] [role=status]')]
      .some(node=>!node.hidden && node.textContent.includes('隐藏幻灯片'))`);
    assert.equal(hidden,number===3);
    return { page: number, position: occurrence, slideId: id, title, hidden };
  };
  const play = async (pages, customName) => {
    if (customName) {
      await hit('open the playable show menu', button('放映指定方案') + ':not(:disabled)');
      await hit('start the persisted custom show', showMenu(customName));
    } else {
      await hit('start the persisted slide range', button('从头放映'));
    }
    const occurrences = [await observe(pages[0], 0)];
    await comparePages(pages);
    for (const [index, number] of pages.entries()) {
      if (index) {
        await hit('advance to the next authored occurrence', next + ':not(:disabled)');
        occurrences.push(await observe(number, index));
      }
    }
    return occurrences;
  };
  const saveAndReopen = async () => {
    await saveDocument();
    const fileBytes = readFileSync(file);
    await reopenSavedOffice(fixture, page);
    return fileBytes;
  };

  await resize(1540, 950);
  await openOffice(fixture, page);
  const source = await state();
  const expectedIds = source.slides.map(slide => slide.id);
  assert.deepEqual(expectedIds, ['256', '257', '258', '259', '260']);
  assert.equal(source.slides[2].hidden, true);
  assert.deepEqual(source.showProperties.selection, { kind: 'range', start: 2, end: 4 });
  assert.equal(source.showProperties.loop, true);
  const sourceIds = numbers => numbers.map(number => expectedIds[number - 1]);
  const createdPages = [5, 2, 3, 5, 1];
  const updatedPages = [4, 1, 5, 1];
  const range = { kind: 'range', start: 4, end: 5 };

  await edit();
  const defaultPlayback = await play([2,4]);
  await hit('loop past the hidden slide in the default range',next);
  defaultPlayback.push(await observe(2,0));
  await hit('go backwards in the default range',previous);
  defaultPlayback.push(await observe(4,1));
  await closeShow();
  await hit('create a custom show', button('新建放映方案') + ':not(:disabled)');
  await configure({ 名称: name, '页号（逗号分隔）': '5，2，3，5，1' });
  const created = await untilState(current => current.customShows.find(show => show.name === name), 'the added native show is projected');
  assert.deepEqual(created.slideIds, sourceIds(createdPages));
  assert.deepEqual(readFileSync(file), sourceBytes);
  const replay = label => hit(label + ' custom show creation','.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
  await replay('撤销');
  await untilState(current => current.customShows.every(show => show.id !== created.id),'remove the created show');
  await replay('重做');
  await untilState(current => current.customShows.some(show => show.id === created.id),'restore the created show');
  assert.deepEqual((await state()).customShows,[...source.customShows,created]);
  const createdBytes = await saveAndReopen();
  const coldCreated = await state();
  assert.deepEqual(coldCreated.customShows, [...source.customShows, created]);
  await edit();
  const creationPlayback = await play(createdPages, name);
  const hiddenPlayback = [];
  await hit('wrap the custom show',next);
  hiddenPlayback.push(await observe(5,0));
  await hit('backwards from the first custom occurrence',previous);
  hiddenPlayback.push(await observe(1,4));
  await context.valueOf(picker,'2');
  hiddenPlayback.push(await observe(3,2));
  await hit('return to the preceding custom occurrence',previous);
  hiddenPlayback.push(await observe(2,1));
  await hit('enter the hidden page from its preceding occurrence',next);
  hiddenPlayback.push(await observe(3,2));
  await shot('checklist-pptx-created-custom-show-cold');
  await closeShow();

  await hit('open menu for editing the existing custom show', button('编辑放映方案') + ':not(:disabled)');
  await hit('edit the same show ID', showMenu(name));
  await configure({ 名称: renamed, '页号（逗号分隔）': '4, 1, 5, 1' },
    { 名称: name, '页号（逗号分隔）': '5, 2, 3, 5, 1' });
  const updated = await untilState(current =>
    current.customShows.find(show => show.id === created.id && show.name === renamed), 'the same show ID has a different ordered native list');
  assert.deepEqual(updated.slideIds, sourceIds(updatedPages));
  await hit('configure slide number limits', button('设置放映'));
  await configure({ 起始页: '4', 结束页: '5' }, { 放映范围: 'range', 起始页: '2', 结束页: '4' });
  await untilState(current => current.showProperties.selection.start === 4 && current.showProperties.selection.end === 5,
    'the selected native range changes to pages four through five');
  await hit('disable looping', button('循环播放') + '[aria-pressed="true"]');
  await untilState(current => current.showProperties.loop === false, 'native continuous loop is off');
  const updatedBytes = await saveAndReopen();
  const coldUpdated = await state();
  assert.deepEqual(coldUpdated.customShows, [...source.customShows, updated]);
  assert.deepEqual(coldUpdated.showProperties, { ...source.showProperties, loop: false, selection: range });
  await edit();

  const updatedPlayback = await play(updatedPages, renamed);
  // The player must use the actual occurrence chosen by keyboard, including repeated slide IDs.
  await evaluate(`(() => {
    const picker = ${ui(picker)};
    window.pptxShowJump = [];
    picker.addEventListener('change', event => window.pptxShowJump.push({ trusted: event.isTrusted, value: picker.value }));
    picker.focus();
  })()`);
  const digit = { key: '4', code: 'Digit4', windowsVirtualKeyCode: 52 };
  await call('Input.dispatchKeyEvent', { type: 'keyDown', ...digit, text: '4', unmodifiedText: '4' });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', ...digit });
  const jump = await observe(4, 0);
  assert.deepEqual(await evaluate('window.pptxShowJump'), [{ trusted: true, value: '0' }]);
  await shot('checklist-pptx-custom-show-jump-cold');
  await closeShow();

  const boundedPlayback = await play([4, 5]);
  const end = button('结束放映', dialog);
  await until(() => evaluate('Boolean(' + ui(end + ':not(:disabled)') + ')'), 'the final ranged slide exposes the actual end-of-show control');
  await hit('return to the first page in the range', previous + ':not(:disabled)');
  await observe(4, 0);
  assert.equal(await evaluate(ui(previous) + '.disabled'), true);
  await shot('checklist-pptx-bounded-unlooped-show-cold');
  await hit('advance to the last occurrence',next);
  boundedPlayback.push(await observe(5,1));
  await hit('finish playback from its actual last page',end);
  await until(() => evaluate('!' + ui(dialog)),'finish the unlooped show');

  await hit('enable looping', button('循环播放') + '[aria-pressed="false"]');
  await untilState(current => current.showProperties.loop === true, 'native continuous loop is on');
  const loopedBytes = await saveAndReopen();
  const coldLooped = await state();
  assert.deepEqual(coldLooped.customShows, [...source.customShows, updated]);
  assert.deepEqual(coldLooped.showProperties, { ...source.showProperties, selection: range });
  await edit();
  const loopedPlayback = await play([4, 5]);
  await hit('loop to the first selected page', next + ':not(:disabled)');
  loopedPlayback.push(await observe(4, 0));
  await hit('loop backwards to the last selected page', previous + ':not(:disabled)');
  loopedPlayback.push(await observe(5, 1));
  await shot('checklist-pptx-looped-show-cold');
  await closeShow();

  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  const packages = [
    { suffix: 'created', bytes: createdBytes, parts: [changedParts[1]] },
    { suffix: 'updated', bytes: updatedBytes, parts: changedParts },
    { suffix: 'looped', bytes: loopedBytes, parts: changedParts },
  ];
  for (const { suffix, bytes, parts } of packages) {
    const archive = unzipSync(bytes);
    assert.deepEqual(Object.keys(archive).sort(), Object.keys(sourceParts).sort());
    assert.deepEqual(Object.keys(archive).filter(part => !Buffer.from(archive[part]).equals(sourceParts[part])).sort(), parts);
    const session = createPptxDocumentSession(file, bytes);
    try {
      assert.equal((await session.validateSchema({})).invalidParts, 0);
      assert.deepEqual(session.ast().presentation.customShows, [...source.customShows, suffix === 'created' ? created : updated]);
    } finally { session.close(); }
  }
  const nativeInk = async () => (await state()).slides[0].elements.filter(shape => shape.type === 'ink');
  assert.equal((await nativeInk()).length, 0);
  await hit('retain slideshow annotations', button('保留放映墨迹') + '[aria-pressed="false"]');
  await hit('open the updated show for an annotation', button('放映指定方案'));
  await hit('play the repeated-slide sequence', showMenu(renamed));
  await observe(4, 0);
  await hit('advance to the first appearance of the repeated slide', next + ':not(:disabled)');
  await observe(1, 1);
  await hit('enable the slideshow annotation pen', button('放映墨迹笔', dialog));
  const bounds = await evaluate(`(() => {
    const { left, top, width, height } = ${ui(stage + ' .slide-surface')}.getBoundingClientRect();
    return { left, top, width, height };
  })()`);
  const points = [[.25, .7], [.35, .68], [.42, .72]].map(([x, y]) =>
    ({ x: bounds.left + bounds.width * x, y: bounds.top + bounds.height * y }));
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...points[0], button: 'left', buttons: 1, clickCount: 1 });
  for (const point of points.slice(1)) await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...points.at(-1), button: 'left', clickCount: 1 });
  const renderedInk = stage + ' .office-slide-ink-layer polyline';
  await until(() => evaluate('Boolean(' + ui(renderedInk) + ')'), 'draw the retained stroke');
  await hit('advance to the distinct middle slide', next + ':not(:disabled)');
  await observe(5, 2);
  await hit('return to the repeated slide', next + ':not(:disabled)');
  await observe(1, 3);
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(renderedInk) + ').length'), 1);
  await closeShow();
  const recordedInk = await until(async () => (await nativeInk()).length || undefined, 'record the annotation in the native slide AST');
  assert.equal(recordedInk, 1);
  const annotationBytes = await saveAndReopen();
  assert.equal((await nativeInk()).length, 1);
  await shot('checklist-pptx-annotation-on-repeated-slide-cold');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    for (const { suffix, bytes } of packages) writeFileSync(join(savedChecklistSamples, 'pptx-09-custom-show-' + suffix + '.pptx'), bytes);
    writeFileSync(join(savedChecklistSamples, 'pptx-09-custom-show-with-annotation.pptx'), annotationBytes);
    writeFileSync(join(savedChecklistSamples, 'custom-show-proof.json'), JSON.stringify({
      source: source.showProperties, created, updated, range, defaultPlayback, creationPlayback, hiddenPlayback, updatedPlayback,
      jump: { ...jump, trusted: true }, boundedPlayback, loopedPlayback, recordedInk,
      archives: packages.map(({ suffix, parts }) => ({ suffix, parts })),
    }, null, 2) + '\n');
  }
  passed('PC-064', 'PL-02', 'PPTX-E306', 'PPTX-E307', 'PPTX-E308', 'PPTX-E309', 'PPTX-E313');
  await toggleMax(false);
}
