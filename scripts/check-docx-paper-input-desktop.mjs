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
import { execFile } from 'node:child_process';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { unzipSync } from 'fflate';
import { useMacInput } from './check-pdf-ime-desktop.mjs';

const sample = 'docx-46-cedar-well-input-clipboard.docx';
export const paperInputFixtures = [sample];
const paragraph = id => '.document-body p[data-paragraph="word:para:000046' + id + '"]';
const editor = '.document-body[data-word-paper-editor]';

export async function checkDocxPaperInput({ activeDocument, openOffice, reopenSavedOffice, saveDocument, evaluate,
  until, shot, passed, mouseClick, call, project, host, savedChecklistSamples, resize, ui, desktopPid }) {
  const nativeHelper = process.env.MOKREW_DOCX_MACOS_IME_HELPER;
  const evidence = [];
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const value = selector => evaluate(ui(selector) + '?.textContent');
  const waitText = (selector, expected) => until(async () => await value(selector) === expected, 'paper text ' + expected);
  const sendKey = async (key, code, keyCode, modifiers = 0, text) => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key, code, windowsVirtualKeyCode: keyCode, modifiers, text });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, code, windowsVirtualKeyCode: keyCode, modifiers });
  };
  const point = async (selector, offset) => evaluate(`(() => {
    const source = ${ui(selector)};
    source.scrollIntoView({ block: 'center', inline: 'nearest' });
    const walker = document.createTreeWalker(source, NodeFilter.SHOW_TEXT);
    let node = walker.nextNode();
    let remaining = ${offset};
    while (node && node.length < remaining) { remaining -= node.length; node = walker.nextNode(); }
    const caret = new Range();
    caret.setStart(node, remaining);
    caret.collapse(true);
    const rect = caret.getBoundingClientRect();
    return { x: rect.left + 0.1, y: (rect.top + rect.bottom) / 2 };
  })()`);
  const clickAt = async (selector, offset) => {
    const location = await point(selector, offset);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...location, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...location, button: 'left', clickCount: 1 });
    const observed = await evaluate(`(() => {
      const selection = getSelection();
      const p = ${ui(selector)};
      if (!selection.isCollapsed || !p.contains(selection.anchorNode)) return;
      const prefix = new Range();
      prefix.selectNodeContents(p);
      prefix.setEnd(selection.anchorNode, selection.anchorOffset);
      return { offset: prefix.toString().length,
        paper: document.activeElement === ${ui(editor)}, textarea: !!p.querySelector('textarea') };
    })()`);
    assert.deepEqual(observed, { offset, paper: true, textarea: false });
    return location;
  };
  const source = join(project, sample);
  const original = readFileSync(source);
  if (!nativeHelper) await resize(1536, 960);
  await openOffice(sample, '.office-page');
  if (!await evaluate('Boolean(' + ui(editor) + ')')) await mouseClick('button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(editor) + ')'), 'the editable paper is available');

  const mixed = paragraph('03');
  const mixedOriginal = await value(mixed);
  const authored = await evaluate(`[...${ui(mixed)}.children].map(run => [run.textContent, run.style.fontWeight, run.style.color])`);
  const anchor = 'Break here: keep'.length;
  const pointAt = await clickAt(mixed, anchor);
  await shot('docx-paper-input-before');
  await sendKey('X', 'KeyX', 88, 0, 'X');
  await sendKey('Y', 'KeyY', 89, 0, 'Y');
  const mixedExpected = mixedOriginal.slice(0, anchor) + 'XY' + mixedOriginal.slice(anchor);
  await waitText(mixed, mixedExpected);
  const painted = await evaluate(`[...${ui(mixed)}.children].map(run => [run.textContent, run.style.fontWeight, run.style.color])`);
  assert.ok(painted.some(([text, bold, color]) => text.includes('X') && bold === 'bold' && color === 'rgb(150, 53, 81)'));
  assert.equal(await evaluate('Boolean(' + ui('.document-inline-input') + ')'), false);
  await shot('docx-paper-input-typed');
  evidence.push({ sample, action: 'Click within a bold and colored run, immediately type X and Y',
    target: mixed, point: pointAt, original: authored, painted });

  const simple = paragraph('02');
  const simpleOriginal = await value(simple);
  const offset = 6;
  const imePoint = await clickAt(simple, offset);
  const baseline = await status();
  await evaluate(`(() => {
    window.paperImeTrace = [];
    for (const type of ['compositionstart','compositionupdate','compositionend','beforeinput','input','keydown']) {
      ${ui(editor)}.addEventListener(type, event => paperImeTrace.push({
        type, data: event.data ?? null, key: event.key ?? null, trusted: event.isTrusted,
        inputType: event.inputType ?? null, composing: Boolean(event.isComposing)
      }));
    }
  })()`);
  const trace = () => evaluate('window.paperImeTrace');
  const marked = async () => {
    await until(async () => (await trace()).some(event => event.type === 'compositionupdate' && event.trusted && event.data),
      'receive marked text in the paper editor');
    assert.notEqual(await value(simple), simpleOriginal);
    assert.equal((await status()).cursor, baseline.cursor, 'marked text is not an AST edit');
    await shot('docx-paper-input-ime-marked');
  };
  const cancelChecked = async () => {
    await waitText(simple, simpleOriginal);
    assert.equal((await status()).cursor, baseline.cursor, 'canceled composition has no history entry');
  };
  let entered = '中文';
  if (nativeHelper) {
    assert.equal(process.platform, 'darwin');
    await call('Page.bringToFront');
    await useMacInput(nativeHelper, desktopPid, async native => {
      await until(() => evaluate(`document.hasFocus() && document.activeElement === ${ui(editor)}`), 'focus the real paper editor');
      await native('compose');
      await marked();
      if (savedChecklistSamples) {
        const window = await evaluate('({ x: screenX, y: screenY + outerHeight - innerHeight, width: innerWidth, height: innerHeight })');
        const left = Math.round(Math.max(0, imePoint.x - 32)), top = Math.round(Math.max(0, imePoint.y - 26));
        const rect = [Math.round(window.x + left), Math.round(window.y + top),
          Math.min(490, window.width - left), Math.min(184, window.height - top)];
        const filename = join(savedChecklistSamples, 'macos-pinyin-candidate.png');
        try {
          await promisify(execFile)('/usr/sbin/screencapture', ['-x', '-R', rect.join(','), filename], { timeout: 3500 });
          evidence.push({ sample, ime: 'macOS candidate crop', displayRegion: rect, screenshot: 'macos-pinyin-candidate.png' });
        } catch (error) {
          console.error('macOS did not return a candidate-window capture: ' + error.message);
        }
      }
      await native('cancel');
      await cancelChecked();
      const canceled = (await trace()).find(event => event.type === 'compositionend');
      assert.equal(canceled?.data, '', 'macOS cancelled marked text');
      await native('compose');
      await until(async () => (await trace()).filter(event => event.type === 'compositionstart').length === 2,
        'start a fresh macOS composition after cancel');
      await native('confirm');
      try {
        entered = await until(async () => {
          const events = await trace();
          if (!events.some(event => event.type === 'keydown' && event.key === ' ' && event.composing && event.trusted)) return;
          return events.findLast(event => event.type === 'compositionend' && /\p{Script=Han}/u.test(event.data ?? ''))?.data;
        }, 'confirm macOS Pinyin candidate');
      } finally {
        if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'macos-ime-events.json'),
          JSON.stringify(await trace(), null, 2) + '\n');
      }
    });
  } else {
    await call('Input.imeSetComposition', { text: 'zhong', selectionStart: 5, selectionEnd: 5 });
    await marked();
    await call('Input.imeSetComposition', { text: '', selectionStart: 0, selectionEnd: 0 });
    await cancelChecked();
    await call('Input.imeSetComposition', { text: 'zhongwen', selectionStart: 8, selectionEnd: 8 });
    await call('Input.insertText', { text: entered });
  }
  const simpleExpected = simpleOriginal.slice(0, offset) + entered + simpleOriginal.slice(offset);
  await waitText(simple, simpleExpected);
  assert.equal((await status()).cursor, baseline.cursor + 1, 'one confirmed composition is one edit');

  const platform = await evaluate('navigator.platform');
  const primary = platform.startsWith('Mac') ? 4 : 2;
  await sendKey('z', 'KeyZ', 90, primary);
  await waitText(simple, simpleOriginal);
  await sendKey('Z', 'KeyZ', 90, primary | 8);
  await waitText(simple, simpleExpected);
  evidence.push({ sample, action: 'Click paper, compose, cancel, compose, confirm, undo, redo',
    ime: nativeHelper ? 'macOS Pinyin' : 'Chromium IME protocol', target: simple, point: imePoint,
    before: simpleOriginal, after: simpleExpected, events: await trace() });
  assert.deepEqual(readFileSync(source), original);

  await saveDocument();
  const written = readFileSync(source);
  const { ['word/document.xml']: content, ['word/styles.xml']: styles } = unzipSync(written);
  assert.ok(Buffer.from(content).toString().includes(entered));
  assert.deepEqual(styles, unzipSync(original)['word/styles.xml']);
  await reopenSavedOffice(sample, simple);
  await waitText(simple, simpleExpected);
  await waitText(mixed, mixedExpected);
  assert.deepEqual(await evaluate(`[...${ui(mixed)}.children].map(run => [run.textContent, run.style.fontWeight, run.style.color])`), painted);
  await shot('docx-paper-input-reopened');
  if (savedChecklistSamples) {
    copyFileSync(source, join(savedChecklistSamples, 'docx-paper-input-saved.docx'));
    writeFileSync(join(savedChecklistSamples, 'paper-input.json'), JSON.stringify(evidence, null, 2) + '\n');
  }
  passed('DOCX-015-paper-hit', 'DOCX-094-direct-input', 'DOCX-095-format-roundtrip',
    nativeHelper ? 'DOCX-026-Mac-Pinyin' : 'DOCX-026-ime-protocol');
}
