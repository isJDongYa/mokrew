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
import { checkPptxGroupedTextDesktop, pptxGroupedTextFixtures } from './check-pptx-grouped-text-desktop.mjs';
import { commitSlideText, enterSlideFormat, selectSlideText, slideFormatInput, slideTextEditor } from './check-pptx-text-input.mjs';

const fixture = 'pptx-21-text-ranges-symbols-and-fields.pptx';
export const pptxMacCoordinateImeFixtures = [fixture, ...pptxGroupedTextFixtures];
const listFixture = 'pptx-22-paragraph-properties-and-lists.pptx';
export const pptxMacListImeFixtures = [listFixture];

export async function checkPptxNativeCoordinateIme(context, { send, key, mark, evidence, nativeInputTimeout }) {
  const { activeDocument, call, evaluate, hit, host, passed, project, reopenSavedOffice, saveDocument, shot,
    toggleMax, ui, until } = context;
  const quick = '.overlay-layer .office-slide-quick-tools';
  const surface = '.slide-surface[data-document-page="1"]:not([hidden])';
  const frame = surface + ' [data-slide-shape="4"]';
  const inline = frame + ' > ' + slideTextEditor;
  const source = join(project, fixture);
  const beforeParts = unzipSync(readFileSync(source));
  const slide = async () => {
    const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' });
    return content.presentation.slides[0];
  };
  const model = async () => (await slide()).elements.find(shape => shape.id === '4');
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const authored = await model();
  const initial = await status();

  const windows = async () => {
    const response = (await send('windows')).find(line => line.startsWith('windows '));
    return JSON.parse(response.slice('windows '.length));
  };
  const watch = selector => evaluate(`(() => {
    window.coordinateImeTrace = [];
    window.coordinateImePointer = undefined;
    document.addEventListener('pointermove', event => {
      window.coordinateImePointer = { x: event.clientX, y: event.clientY, screenX: event.screenX,
        screenY: event.screenY, trusted: event.isTrusted };
    }, true);
    for (const type of ['compositionstart', 'compositionupdate', 'compositionend', 'keydown']) {
      document.addEventListener(type, event => {
        if (!event.target.matches(${JSON.stringify(selector)})) return;
        coordinateImeTrace.push({ type, data: event.data, key: event.key, composing: event.isComposing,
          trusted: event.isTrusted, toolbar: Boolean(${ui(quick)}) });
      }, true);
    }
  })()`);
  const trace = () => evaluate('window.coordinateImeTrace');
  const selection = selector => evaluate(`(() => {
    const root = ${ui(selector)}, picked = document.getSelection();
    if (document.activeElement !== root || !picked.rangeCount) return;
    const range = picked.getRangeAt(0);
    const at = (node, offset) => {
      const run = node.parentElement?.closest('[data-slide-text-offset]');
      if (!run || !root.contains(run)) return undefined;
      const prefix = document.createRange();
      prefix.setStart(run, 0);
      prefix.setEnd(node, offset);
      return Number(run.dataset.slideTextOffset) + prefix.toString().length;
    };
    const start = range.cloneRange(), end = range.cloneRange();
    start.collapse(true);
    end.collapse(false);
    return { start: at(range.startContainer, range.startOffset), end: at(range.endContainer, range.endOffset),
      first: start.getBoundingClientRect().toJSON(), last: end.getBoundingClientRect().toJSON(),
      text: picked.toString(), collapsed: picked.isCollapsed };
  })()`);
  const glyph = (selector, offset) => until(() => evaluate(`(() => {
    const root = ${ui(selector)};
    if (!root) return;
    const runs = [...root.querySelectorAll('[data-slide-text-offset]')];
    for (const run of runs) {
      const local = ${offset} - Number(run.dataset.slideTextOffset);
      const node = run.firstChild;
      if (!(node instanceof Text) || local < 0 || local > node.length) continue;
      for (const index of [local - 1, local]) {
        if (index < 0 || index >= node.length) continue;
        const character = document.createRange();
        character.setStart(node, index);
        character.setEnd(node, index + 1);
        const box = character.getBoundingClientRect();
        for (const v of [.5, .35, .65]) for (const u of [.25, .75, .5, .1, .9]) {
          const point = { x: box.x + box.width * u, y: box.y + box.height * v };
          const hit = document.caretPositionFromPoint(point.x, point.y);
          if (run.contains(document.elementFromPoint(point.x, point.y)) && hit?.offsetNode === node && hit.offset === local)
            return point;
        }
      }
    }
  })()`), 'locate logical offset ' + offset + ' in the painted native text');
  const mouse = (type, point, pressed) => call('Input.dispatchMouseEvent', { type, ...point,
    button: type === 'mouseMoved' && !pressed ? 'none' : 'left', buttons: pressed ? 1 : 0, clickCount: 1 });
  const click = async point => {
    await mouse('mousePressed', point, true);
    await mouse('mouseReleased', point, false);
  };
  const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const screenOrigin = async point => {
    await mouse('mouseMoved', point, false);
    const cdp = await until(() => evaluate('window.coordinateImePointer'), 'receive a trusted renderer pointer');
    assert.ok(cdp.trusted);
    const origin = { x: cdp.screenX - cdp.x, y: cdp.screenY - cdp.y };
    await evaluate('window.coordinateImePointer = undefined');
    const quartz = { x: Math.round(point.x + origin.x - 2), y: Math.round(point.y + origin.y + 3) };
    await send(`move ${quartz.x} ${quartz.y}`);
    const os = await until(() => evaluate('window.coordinateImePointer'), 'receive the physical Quartz pointer');
    assert.ok(os.trusted);
    const error = { x: Math.abs(os.x - (quartz.x - origin.x)), y: Math.abs(os.y - (quartz.y - origin.y)) };
    assert.ok(error.x <= 1 && error.y <= 1, JSON.stringify({ quartz, os, cdp, error }));
    return { origin, cdp, quartz, os, error, dpr: await evaluate('devicePixelRatio') };
  };
  const composes = (list, type, data) => list.some(event => event.type === type && event.data === data
    && (type === 'compositionend' || event.trusted));
  const begin = async () => {
    await settle();
    await evaluate('window.coordinateImeTrace.length = 0');
    await send('compose');
    if ((await trace()).filter(event => event.type === 'compositionupdate').at(-1)?.data === 'hong wen') {
      await send('cancel');
      await until(async () => composes(await trace(), 'compositionend', ''), 'reset the first Pinyin keystroke', nativeInputTimeout);
      await settle();
      await evaluate('window.coordinateImeTrace.length = 0');
      await send('compose');
    }
    await until(async () => composes(await trace(), 'compositionupdate', 'zhong wen'),
      'receive a trusted marked Pinyin string', nativeInputTimeout);
  };
  const observeCandidate = async (phase, selector, calibration) => {
    const previous = await windows();
    const before = await selection(selector);
    assert.ok(before?.first?.height, JSON.stringify(before));
    await begin();
    const current = await windows();
    const typed = await selection(selector);
    const marked = await evaluate(`(() => {
      const root = ${ui(selector)}, text = root.textContent;
      const start = text.indexOf('zhong wen');
      if (start < 0) return;
      const range = document.createRange();
      const nodes = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
      let offset = 0, found = false;
      for (let node = nodes.nextNode(); node; node = nodes.nextNode()) {
        const end = offset + node.length;
        if (!found && end > start) { range.setStart(node, start - offset); found = true }
        if (end >= start + 'zhong wen'.length) {
          range.setEnd(node, start + 'zhong wen'.length - offset);
          return range.getBoundingClientRect().toJSON();
        }
        offset = end;
      }
    })()`);
    const candidate = current.find(window => (window.owner === 'input' || window.layer === 20)
      && window.bounds.Width > 30 && window.bounds.Height > 12
      && !previous.some(item => item.id === window.id && JSON.stringify(item.bounds) === JSON.stringify(window.bounds)));
    const result = { previous, current, candidate, before, typed, marked, calibration, trace: await trace() };
    mark(phase, result);
    assert.ok(candidate, 'real macOS candidate window missing: ' + JSON.stringify(current));
    const { X, Y, Height } = candidate.bounds;
    const { origin } = calibration;
    assert.ok(marked?.height, 'measure the on-canvas marked text through its transformed line boxes');
    const box = before.first;
    const x = X - origin.x, y = Y - origin.y;
    const xError = Math.max(marked.left - x, x - marked.right, 0);
    const yGap = Math.min(Math.abs(y - marked.bottom), Math.abs(y + Height - marked.top));
    const distance = { x: xError, y: yGap };
    mark(phase, { ...result, distance });
    // The native window can include a shadow around its frame or open above the caret.
    assert.ok(xError <= 18 && yGap <= Math.max(20, box.height), JSON.stringify({ distance, box, candidate }));
    return { candidate, before, marked, distance };
  };
  const cancel = async (selector, { before: picked, candidate }) => {
    await send('cancel');
    mark('last-candidate-cancel', { picked, actual: await selection(selector), trace: await trace(), windows: await windows(),
      editor: await evaluate(`${ui(selector)}?.textContent`) });
    await until(async () => composes(await trace(), 'compositionend', '')
      && (await selection(selector))?.start === picked.start && (await selection(selector))?.end === picked.end,
    'cancel native marked text and recover its original range', nativeInputTimeout);
    assert.ok((await trace()).some(event => event.type === 'keydown' && event.key === 'Escape' && event.trusted && event.composing));
    assert.ok(!(await windows()).some(window => window.id === candidate.id), 'the native candidate window closes');
  };

  await hit('fit the mixed-style document on its real display', '.slide-status-tools button[aria-label="适应整页"]');
  await evaluate('document.fonts.ready.then(() => true)');
  await watch(inline);
  const start = 6;
  const end = authored.text.indexOf('\n') + 3;
  assert.ok(end > start);
  const point = await glyph(frame, start);
  const calibration = await screenOrigin(point);
  await click(point);
  await until(async () => (await selection(inline))?.start === start, 'enter directly at the clicked styled glyph');
  const startPoint = await glyph(inline, start);
  const target = await glyph(inline, end);
  await mouse('mousePressed', startPoint, true);
  for (let step = 1; step <= 8; step++) await mouse('mouseMoved',
    { x: startPoint.x + (target.x - startPoint.x) * step / 8, y: startPoint.y + (target.y - startPoint.y) * step / 8 }, true);
  await mouse('mouseReleased', target, false);
  mark('cross-paragraph-drag', { start, end, startPoint, target, actual: await selection(inline) });
  const picked = await until(async () => {
    const range = await selection(inline);
    return range?.start === start && range.end === end && range;
  }, 'physically drag a selection across styled runs and paragraphs');
  assert.equal(picked.text.replace(/\n+/g, '\n'), authored.text.slice(start, end));
  await until(() => evaluate(`Boolean(${ui(quick)})`), 'show the formatting toolbar above the live selection');
  const crossParagraphCandidate = await observeCandidate('mixed-selection-candidate', inline, calibration);
  assert.equal((await status()).cursor, initial.cursor);
  assert.deepEqual(await model(), authored);
  await cancel(inline, crossParagraphCandidate);
  await until(() => evaluate(`Boolean(${ui(quick)})`), 'first Escape keeps the toolbar and text selection after dismissing the candidate');
  const afterCandidate = await selection(inline);
  await send('cancel');
  await until(() => evaluate(`!${ui(quick)}`), 'second Escape dismisses the toolbar');
  const afterToolbar = await selection(inline);
  mark('escape-sequence', { picked, afterCandidate, afterToolbar, trace: await trace() });
  assert.deepEqual(afterToolbar, afterCandidate, 'dismissing the toolbar must preserve the text editor and its logical range');
  await send('cancel');
  await until(() => evaluate(`!${ui(inline)} && ${ui(frame)}.classList.contains('office-active-object')`),
    'third Escape returns to the selected drawing');
  assert.deepEqual(await model(), authored);

  await click(await glyph(frame, start));
  await until(async () => (await selection(inline))?.start === start, 'return to the same styled insertion point');
  await mouse('mousePressed', await glyph(inline, start), true);
  await mouse('mouseMoved', await glyph(inline, end), true);
  await mouse('mouseReleased', await glyph(inline, end), false);
  await until(async () => (await selection(inline))?.end === end, 'reselect the range to confirm native Chinese');
  await begin();
  await send('confirm');
  await until(async () => composes(await trace(), 'compositionend', '中文'), 'commit the macOS candidate once', nativeInputTimeout);
  const expected = authored.text.slice(0, start) + '中文' + authored.text.slice(end);
  assert.equal(await evaluate(`${ui(inline)}.textContent`), expected);
  assert.equal((await status()).cursor, initial.cursor);
  await commitSlideText(context);
  const after = await until(async () => {
    const result = await model();
    return result.text === expected && result;
  }, 'store the cross-paragraph IME edit as one native transaction');
  assert.equal((await status()).cursor, initial.cursor + 1);
  assert.equal(after.textBody.paragraphs.length, authored.textBody.paragraphs.length - 1);
  assert.deepEqual(after.textBody.paragraphs[0].runs[0], authored.textBody.paragraphs[0].runs[0]);
  for (const [label, text] of [['撤销', authored.text], ['重做', expected]]) {
    await hit(label, `.office-quick-actions button[aria-label="${label}"]:not(:disabled)`);
    await until(async () => (await model()).text === text, 'replay the single native cross-paragraph edit');
  }
  await saveDocument();
  await reopenSavedOffice(fixture, surface);
  const authoredParagraphs = shape => shape.textBody.paragraphs.map(paragraph => ({
    ...paragraph, runs: paragraph.runs.map(({ id, ...run }) => run),
  }));
  assert.deepEqual(authoredParagraphs(await model()), authoredParagraphs(after));
  const afterParts = unzipSync(readFileSync(source));
  assert.deepEqual(Object.keys(afterParts).sort(), Object.keys(beforeParts).sort());
  assert.deepEqual(Object.keys(afterParts).filter(path => !Buffer.from(afterParts[path]).equals(beforeParts[path])), [(await slide()).partPath]);
  await hit('show presentation commands for the reopened file', '.document-mode[aria-label="编辑"]');
  await hit('go to slide show', '.document-ribbon [role=tab][aria-label="放映"]');
  await hit('play the reopened native specimen', '.document-ribbon button[aria-label="从头放映"]');
  const show = '.office-slideshow[open]';
  await until(() => evaluate(`${ui(show + ' [data-presentation-shape="4"]')}?.textContent === ${JSON.stringify(expected)}`),
    'render the persisted Chinese replacement in slideshow');
  await shot('pptx-079-cold-cross-paragraph-chinese-in-show');
  await hit('close the running show', show + ' button[aria-label="关闭"]');
  copyFileSync(source, join(evidence, 'pptx-21-cross-paragraph-native-ime.pptx'));
  mark('cross-paragraph-verified', { start, end, original: authored.text, text: expected, path: (await slide()).partPath, trace: await trace() });
  passed('PPTX-079 cross-paragraph system IME confirmation, native undo and redo, and cold playback');
  passed('PPTX-080 native Escape dismisses the candidate, then the formatting toolbar, then the inline editor');

  await toggleMax(false);
  await checkPptxGroupedTextDesktop(context, async ({ editor, placed, status }) => {
    await watch(editor);
    const calibration = await screenOrigin(placed.point);
    const baseline = await status();
    const initial = await observeCandidate('nested-first-candidate', editor, calibration);
    await cancel(editor, initial);
    await click(await glyph(editor, 11));
    const next = await observeCandidate('nested-second-candidate', editor, calibration);
    await cancel(editor, next);
    assert.equal((await status()).cursor, baseline.cursor);
    assert.equal(next.before.start, 11);
    const movement = { nativeX: next.candidate.bounds.X - initial.candidate.bounds.X,
      nativeY: next.candidate.bounds.Y - initial.candidate.bounds.Y,
      caretX: next.before.first.left - initial.before.first.left, caretY: next.before.first.top - initial.before.first.top,
      markedY: next.marked.bottom - initial.marked.bottom };
    mark('nested-candidate-motion', { movement, baseline: baseline.cursor });
    assert.ok(Math.hypot(movement.caretX, movement.caretY) > 20);
    assert.ok(Math.sign(movement.nativeX) === Math.sign(movement.caretX) && Math.abs(movement.nativeY - movement.markedY) <= 3,
      JSON.stringify(movement));
  }, true);
  passed('PPTX-UI-001 native candidate follows the rotated and reflected nested caret');
}

export async function checkPptxNativeListIme(context, { send, key, mark, evidence, nativeInputTimeout }) {
  const { activeDocument, evaluate, hit, host, passed, project, reopenSavedOffice, saveDocument,
    shot, ui, until, valueOf } = context;
  const surface = '.slide-surface[data-document-page="1"]:not([hidden])';
  const object = surface + ' [data-slide-shape="6"]';
  const box = object + ' > .slide-text-box';
  const editor = box + slideTextEditor;
  const home = '.document-ribbon [role=tab][aria-label="开始"]';
  const form = '.form-popover';
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const ready = revision => until(() => evaluate(`${ui(surface)}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
    'paint the current native revision of the numbered slide');
  const model = async () => {
    const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' });
    return content.presentation.slides[0].elements.find(shape => shape.id === '6');
  };
  const edit = async () => {
    await evaluate(`${ui(object)}.focus({ preventScroll: true })`);
    await key('F2', 113);
    await until(() => evaluate(`document.activeElement === ${ui(editor)}`), 'focus the original numbered text box');
  };
  const lineHeight = { kind: 'points', value: 31 };
  const baseline = await model();
  const measureList = () => evaluate(`(() => {
    const text = ${ui(box)}, line = text.querySelector('.slide-text-paragraph');
    const layout = getComputedStyle(line), insets = getComputedStyle(text);
    return { alignment: layout.textAlign, height: layout.lineHeight, indent: layout.textIndent,
      marginLeft: layout.marginInlineStart, boxInset: insets.paddingLeft,
      markers: [...text.querySelectorAll('.slide-paragraph-marker')].map(marker => marker.textContent),
      runs: [...line.querySelectorAll('[data-slide-text-offset]')].map(run => {
        const style = getComputedStyle(run);
        return { family: style.fontFamily, size: style.fontSize, weight: style.fontWeight, color: style.color };
      }) };
  })()`);

  assert.equal(baseline.name, 'Decision steps');
  await hit('fit the numbered slide on the current display', '.slide-status-tools button[aria-label="适应整页"]');
  await hit('open the live paragraph controls', home);
  await hit('select the original numbered list object', object);
  await hit('open the paragraph line spacing form', '.document-ribbon button[aria-label="行距"]:not(:disabled)');
  await valueOf(form + ' select[aria-label="单位"]', 'points');
  await valueOf(form + ' input[aria-label="行距数值"]', '31');
  await hit('apply fixed 31-point line spacing', form + ' button[type="submit"]');
  await until(async () => (await model()).textBody.paragraphs[0].lineSpacing?.value === 31,
    'store a fixed line height in the authored numbered list');
  const { revision: spacingRevision } = await status();
  await ready(spacingRevision);

  await edit();
  await evaluate(selectSlideText(ui(editor), 0, 'Verify'.length));
  await until(() => evaluate(`Boolean(${ui('.office-slide-quick-tools')}) && document.getSelection().toString() === 'Verify'`),
    'bind the ribbon to the first word of the actual numbered list');
  const word = editor + ' [data-slide-text-offset="0"]';
  const painted = (style, value) => until(() => evaluate(`Boolean(${ui(word)}) &&
    getComputedStyle(${ui(word)})[${JSON.stringify(style)}].includes(${JSON.stringify(value)})`),
  'paint the selected word with its new ' + style);
  await enterSlideFormat(context, slideFormatInput('字体'), 'Georgia');
  await painted('fontFamily', 'Georgia');
  await enterSlideFormat(context, slideFormatInput('字号'), '27');
  await until(() => evaluate(`${ui(word)}?.textContent === 'Verify'`), 'keep the formatted first word distinct');
  await hit('emphasize only the selected word', '.document-ribbon button[aria-label="加粗"]:not(:disabled)');
  const fontColor = '.document-ribbon input[type=color][aria-label="文字颜色"]:not(:disabled)';
  await until(() => evaluate(`Boolean(${ui(fontColor)})`), 'use the native ribbon color input for the selected word');
  await valueOf(fontColor, '#623d88');
  if (await evaluate(`Boolean(${ui(editor)})`)) {
    await evaluate(`${ui(editor)}.focus({ preventScroll: true })`);
    await commitSlideText(context);
  }
  mark('format-preparation', { before: baseline.text, prepared: (await model()).textBody.paragraphs[0] });
  await until(async () => {
    const next = await model(), run = next.textBody.paragraphs[0].runs[0];
    return run.text === 'Verify' && run.fontFamily === 'Georgia' && run.fontSize === 27 && run.bold && run.color === '#623D88' && next;
  }, 'persist the distinct font, point size, emphasis and ink in the first run');
  await saveDocument();
  await reopenSavedOffice(listFixture, surface);
  const authored = await model();
  assert.deepEqual(authored.textBody.paragraphs[0].lineSpacing, lineHeight);
  assert.equal(authored.textBody.paragraphs[0].bullet.explicitStart, 3);
  await hit('edit the formatted list after reopening its actual file', '.document-mode[aria-label="编辑"]');
  await hit('fit the authored list before native typing', '.slide-status-tools button[aria-label="适应整页"]');
  const revision = await status();
  await edit();
  await evaluate(selectSlideText(ui(editor), 3));
  const before = await measureList();
  mark('list-layout-before', { before, runs: authored.textBody.paragraphs[0].runs });
  assert.deepEqual(before.markers, ['3.', '4.', '7.']);
  assert.ok(before.runs.length > 1 && before.runs[0].family !== before.runs[1].family
    && before.runs[0].color !== before.runs[1].color && before.runs[0].size !== before.runs[1].size);
  await shot('pptx-111-fixed-numbered-list-before-native-input');
  await evaluate(`(() => {
    window.nativeListTrace = [];
    const target = ${ui(editor)};
    for (const type of ['compositionstart', 'compositionupdate', 'compositionend']) {
      target.addEventListener(type, event => nativeListTrace.push({ type, data: event.data, trusted: event.isTrusted }));
    }
  })()`);
  await send('compose');
  let trace = await evaluate('nativeListTrace');
  if (trace.at(-1)?.data === 'hong wen') {
    await send('cancel');
    await evaluate('nativeListTrace.length = 0');
    await send('compose');
  }
  await until(() => evaluate("nativeListTrace.some(entry => entry.type === 'compositionupdate' && entry.trusted && entry.data === 'zhong wen')"),
    'receive real marked characters in the mixed numbered list', nativeInputTimeout);
  const composing = await measureList();
  assert.deepEqual(composing, before);
  assert.equal((await status()).cursor, revision.cursor);
  await shot('pptx-111-fixed-numbered-list-native-marked-input');

  await send('confirm');
  const expected = authored.text.slice(0, 3) + '中文' + authored.text.slice(3);
  await until(() => evaluate(`${ui(editor)}.textContent.includes('Ver中文ify')`), 'confirm Chinese in the original styled run');
  trace = await evaluate('nativeListTrace');
  assert.ok(trace.some(entry => entry.type === 'compositionend' && entry.data === '中文'));
  await commitSlideText(context);
  const updated = await until(async () => {
    const next = await model();
    return next.text === expected && next;
  }, 'persist the styled system IME replacement');
  assert.equal((await status()).cursor, revision.cursor + 1);
  const { text: previousWord, ...wordFormat } = authored.textBody.paragraphs[0].runs[0];
  assert.deepEqual(updated.textBody.paragraphs[0].runs[0], { ...wordFormat, text: previousWord.slice(0, 3) + '中文' + previousWord.slice(3) });
  assert.deepEqual(updated.textBody.paragraphs[0].lineSpacing, lineHeight);
  for (const [label, text] of [['撤销', authored.text], ['重做', expected]]) {
    await hit(label, `.office-quick-actions button[aria-label="${label}"]:not(:disabled)`);
    await until(async () => (await model()).text === text, 'replay the single native list edit');
  }
  await saveDocument();
  await reopenSavedOffice(listFixture, surface);
  const cold = await model();
  assert.equal(cold.text, expected);
  assert.deepEqual(cold.textBody.paragraphs.map(line => line.lineSpacing), updated.textBody.paragraphs.map(line => line.lineSpacing));
  assert.deepEqual(cold.textBody.paragraphs.map(line => line.bullet.explicitStart), [3, undefined, 7]);
  await hit('return to the original edit viewport after reopening', '.document-mode[aria-label="编辑"]');
  await hit('restore the same fit for the cold rendering', '.slide-status-tools button[aria-label="适应整页"]');
  await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))');
  const reopened = await measureList();
  assert.deepEqual(reopened, before);
  await hit('open the slide show controls', '.document-ribbon [role=tab][aria-label="放映"]');
  await hit('play the saved numbered slide', '.document-ribbon button[aria-label="从头放映"]');
  const show = '.office-slideshow[open]';
  await until(() => evaluate(`${ui(show + ' [data-presentation-shape="6"]')}?.textContent.includes('Ver中文ify')`),
    'display the saved list and Chinese text on the real stage');
  await shot('pptx-111-fixed-numbered-list-reopened-show');
  await hit('close the stage', show + ' button[aria-label="关闭"]');
  copyFileSync(join(project, listFixture), join(evidence, listFixture));
  mark('fixed-list-verified', { before, composing, reopened, expected, trace, cursor: revision.cursor + 1 });
  passed('PPTX-111 real Pinyin in a mixed numbered list preserves authored fixed lines, indent, styling and playback');
}
