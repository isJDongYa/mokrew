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

const fixture = 'pptx-17-master-layout-design.pptx';
export const pptxPlaceholderTextFixtures = [fixture];

export async function checkPptxPlaceholderText(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const surface = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const action = label => hit(label, `button[aria-label="${label}"]:not(:disabled)`);
  const edit = () => hit('switch the saved document to edit mode', '.document-mode[aria-label="编辑"]');
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' }))
    .content.presentation;
  const playback = async (caption, expected) => {
    const stage = '.office-slideshow[open] .office-slideshow-stage';
    const selectedSlide = (await deck()).slides[0].id;
    await hit('open the playback tools', '[role=tab][aria-label="放映"]');
    await action('从头放映');
    await until(() => evaluate(`${ui(stage)}?.dataset.slideId === ${JSON.stringify(selectedSlide)}`), 'paint the native slideshow stage');
    const text = await evaluate(ui(stage) + '.textContent');
    assert.ok(!text.includes('单击填写占位文字'));
    if (expected) assert.ok(text.includes(expected));
    await shot(caption);
    await key('Escape', 27);
    await until(() => evaluate('!' + ui(stage)), 'leave the slideshow');
  };
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  await resize(1536, 944);
  await openOffice(fixture, surface);
  const original = (await deck()).slides[0].elements.find(node => node.text === 'Arrival checks');
  assert.ok(original.placeholder?.type);
  const title = async () => (await deck()).slides[0].elements.find(node => node.id === original.id);
  const shape = surface + ' [data-slide-shape=' + JSON.stringify(original.id) + ']';
  const box = shape + ' > .slide-text-box';
  const editor = box + slideTextEditor;
  await edit();
  // The same page has an ordinary rectangle with an empty native text body.
  // Its bounds are still editable even when the file has no visible text.
  const rect = async () => (await deck()).slides[0].elements.find(node => node.id === '3');
  const shapeBefore = await rect();
  assert.ok(!shapeBefore.placeholder && !shapeBefore.textBox && !shapeBefore.text);
  const rectNode = surface + ' [data-slide-shape="3"]';
  const rectBox = rectNode + ' > .slide-text-box';
  const checkDecoration = async () => {
    await until(() => evaluate('Boolean(' + ui(rectBox) + ')'), 'ordinary rectangle mounted');
    assert.equal(await evaluate('getComputedStyle(' + ui(rectBox) + ', "::before").content'), 'none');
  };
  await checkDecoration();
  await evaluate(ui(rectNode) + '.focus({preventScroll:true})');
  await key('F2', 113);
  await until(() => evaluate('document.activeElement===' + ui(rectBox + slideTextEditor)), 'caret in empty shape');
  const caption = 'Check-in';
  await call('Input.insertText', { text: caption });
  await commitSlideText(context);
  await until(async () => (await rect()).text === caption, 'type in a native rectangle');
  await action('撤销');
  await until(async () => !(await rect()).text, 'undo rectangle text');
  await checkDecoration();
  await action('重做');
  await until(async () => (await rect()).text === caption, 'redo rectangle text');
  assert.equal((await title()).text, original.text);
  await shot('native-shape-without-title-prompt');
  const glyph = await until(() => evaluate(`(() => {
    const text = ${ui(box + ' [data-slide-text-offset="0"]')}?.firstChild;
    if (!(text instanceof Text)) return;
    const word = document.createRange();
    word.setStart(text, 1);
    word.setEnd(text, 2);
    const rect = word.getBoundingClientRect();
    return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
  })()`), 'locate the first word in the inherited title');
  for (const clickCount of [1, 2]) {
    await call('Input.dispatchMouseEvent', { ...glyph, type: 'mousePressed', button: 'left', buttons: 1, clickCount });
    await call('Input.dispatchMouseEvent', { ...glyph, type: 'mouseReleased', button: 'left', clickCount });
  }
  await until(() => evaluate(`document.activeElement === ${ui(editor)} && window.getSelection().toString() === 'Arrival'`),
    'double-click selects a word inside the real title');
  await evaluate(selectSlideText(ui(editor), 0, original.text.length));
  await key('Backspace', 8);
  assert.equal(await evaluate(`${ui(editor)}?.textContent`), '', 'Backspace removes the full selected title inside the editor');
  await commitSlideText(context);
  const cleared = await until(async () => (await title())?.text === '' && await evaluate(`Boolean(${ui(box + '[data-slide-empty-text]')})`)
    ? 'empty' : evaluate("document.querySelector('#notice')?.innerText"),
  'clearing all editable title text exposes the empty placeholder prompt');
  assert.equal(cleared, 'empty');
  await shot('pptx-084-empty-title-prompt');
  await saveDocument();
  await reopenSavedOffice(fixture, surface);
  assert.equal((await title()).text, '');
  assert.ok(await evaluate(`!${ui(surface + ' [data-slide-empty-text]')}`));
  await shot('pptx-083-reader-hides-empty-title-prompt');
  await edit();
  await hit('activate the page containing the cleared title', '.office-nav [data-slide-number="1"]');
  await playback('pptx-083-slideshow-hides-empty-title-prompt');
  await hit('open the slide Home ribbon', '[role=tab][aria-label="开始"]');
  try {
    await until(() => evaluate('Boolean(' + ui(box + '[data-slide-empty-text]') + ')'), 'reopen the editable empty placeholder');
  } catch (error) {
    const mode = await evaluate(`({
      view: document.querySelector('.document-mode')?.getAttribute('aria-label'),
      current: document.querySelector('[data-slide-number][aria-current="page"]')?.getAttribute('data-slide-number'),
      surface: ${ui(surface)}?.outerHTML.slice(0, 200),
      title: ${ui(shape)}?.outerHTML.slice(0, 1800),
      notice: document.querySelector('#notice')?.innerText
    })`);
    throw new Error(JSON.stringify({ mode, placeholder: (await title())?.placeholder }), { cause: error });
  }
  await mouseClick(box);
  await until(() => evaluate(`document.activeElement === ${ui(editor)} && window.getSelection().isCollapsed`),
    'click the empty title area to place its caret');
  const fontFamily = ui(slideFormatInput('字体'));
  await enterSlideFormat(context, slideFormatInput('字体'), 'Georgia');
  await until(() => evaluate(`document.activeElement === ${ui(editor)} && ${fontFamily}.value === 'Georgia'`),
    'font selection returns focus to the empty title caret');
  const newTitle = 'Arrival report';
  await call('Input.insertText', { text: newTitle });
  await shot('pptx-112-empty-title-insertion-style');
  await commitSlideText(context);
  const edited = await until(async () => {
    const shape = await title();
    return shape.text === newTitle && shape;
  }, 'write the title to the original placeholder');
  assert.deepEqual(edited.placeholder, original.placeholder);
  assert.equal(edited.placeholderSources.layout.partPath, original.placeholderSources.layout.partPath);
  assert.equal(edited.textBody.paragraphs[0].runs[0].fontFamily, 'Georgia');
  await action('撤销');
  await until(async () => (await title()).text === '', 'undo the styled title without changing its placeholder');
  await action('重做');
  await until(async () => (await title()).text === newTitle, 'redo the styled title');
  await saveDocument();
  await reopenSavedOffice(fixture, surface);
  assert.equal((await rect()).text, caption);
  assert.deepEqual((await rect()).bounds, shapeBefore.bounds);
  assert.deepEqual((await title()).placeholder, original.placeholder);
  assert.equal((await title()).placeholderSources.layout.partPath, original.placeholderSources.layout.partPath);
  assert.equal((await title()).textBody.paragraphs[0].runs[0].fontFamily, 'Georgia');
  if (savedChecklistSamples) copyFileSync(join(project, fixture), join(savedChecklistSamples, fixture));
  await shot('pptx-084-title-placeholder-reopened');
  await edit();
  await playback('pptx-084-saved-title-in-slideshow', newTitle);
  passed('PPTX-078 double-click and empty title', 'PPTX-083', 'PPTX-084', 'PPTX-112 empty insertion');
  await toggleMax(false);
}
