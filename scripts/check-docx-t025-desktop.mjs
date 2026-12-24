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
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t025Fixtures = ['docx-01-operations-handbook.docx', 'docx-54-editable-ranges.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const action = label => ribbon + ' button[aria-label="' + label + '"]';
const cut = action('剪切');
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const outline = w => w.blocks.map(p => [p.type, p.text, p.styleId]);
const shape = p => ({
  text: p.text, style: p.styleId,
  runs: p.runs.map(({text, bold, italic, color, fontSize}) => ({text, bold, italic, color, fontSize})),
});

export async function checkDocxT025(context) {
  const clipboard = await installMemoryClipboard(context);
  try {
    await verifyCut(context, clipboard);
  } finally {
    await clipboard.dispose();
  }
}

async function verifyCut(context, clipboard) {
  const { resize, mouseClick, evaluate, ui, shot, until, project, mediaFixture, toggleMax, passed,
    saveDocument, reopenSavedOffice } = context;
  const { scenario, word, observe, clickGlyph, status, cursor, line, select, expect, roundtrip, history, record } = localDocxDriver(context);
  const [name, lockedName] = t025Fixtures;
  const source = file => join(mediaFixture, '__echoink_document_fixtures__', 'docx', file);
  const sources = t025Fixtures.map(file => hash(source(file)));
  const checkSource = () => assert.deepEqual(t025Fixtures.map(file => hash(source(file))), sources);
  const click = async selector => {
    await observe(selector);
    assert.equal(await evaluate('Boolean(window.__docxMemoryClipboard)'), true);
    await mouseClick(selector);
  };
  const caretAt = async (paragraph, offset) => until(async () => {
    const point = await cursor();
    return point?.id === paragraph.id && point.offset === offset && point.visible && point;
  }, 'caret at ' + paragraph.id + ' offset ' + offset);
  const reverse = async (start, end, from, to) => {
    const value = await select(start, end, from, to, true);
    assert.equal(await evaluate('getSelection().direction'), 'backward');
    return value;
  };

  await resize(1760, 1002);
  await scenario(name);
  assert.equal(hash(join(project, name)), sources[0]);
  const initial = await word();
  const [first, middle, last] = initial.blocks.slice(3, 6);
  const target = line('E0000003');
  const end = line('E0000005');
  const from = 2, to = 2;
  const remaining = first.text.slice(0, from) + last.text.slice(to);
  const copied = [first.text.slice(from), middle.text, last.text.slice(0, to)];
  const before = await status();
  assert.equal(before.path, join(project, name));
  await clickGlyph(target, from);
  await observe(cut + ':disabled');
  const selected = await reverse(target, end, from, to);
  await observe(cut + ':enabled');
  await shot('t025-01-reverse');
  await click(cut);
  const edited = w => w.blocks.length === initial.blocks.length - 2 && w.blocks[3].text === remaining;
  await until(async () => edited(await word()), 'join three paragraphs in a single cut');
  const removed = await word();
  const fragment = await clipboard.read();
  const firstCut = shape(removed.blocks[3]);
  assert.equal(fragment['text/plain'], copied.join('\n'));
  assert.match(fragment['text/html'], /data-echo-word-selection/u);
  const rich = await evaluate(`(() => {
    const body = new DOMParser().parseFromString(${JSON.stringify(fragment['text/html'])}, 'text/html').body;
    const selection = body.querySelector('[data-echo-word-selection]');
    return [...selection.children].map(node => ({text: node.textContent,
      bold: [...node.querySelectorAll('span')].filter(n => n.style.fontWeight === 'bold').map(n => n.textContent)}));
  })()`);
  assert.deepEqual(rich.map(item => item.text), copied);
  assert.ok(rich[1].bold.includes(middle.runs[0].text));
  assert.equal(firstCut.style, 'Heading1');
  assert.equal(firstCut.runs[0].text, first.text.slice(0, from));
  assert.equal(firstCut.runs[0].bold, true);
  assert.equal(firstCut.runs[0].fontSize, first.runs[0].fontSize);
  assert.deepEqual(removed.blocks[3].paragraphFormat, first.paragraphFormat);
  assert.deepEqual(outline(removed).slice(0, 3), outline(initial).slice(0, 3));
  assert.deepEqual(outline(removed).slice(4), outline(initial).slice(6));
  assert.equal((await status()).cursor, before.cursor + 1);
  await expect(target, remaining);
  const cutCaret = await caretAt(first, from);
  await shot('t025-01-cut');
  await history('撤销');
  await until(async () => (await status()).cursor === before.cursor, 'one undo restores all cut paragraphs');
  await observe(action('重做') + ':enabled');
  const restored = await word();
  assert.deepEqual(outline(restored), outline(initial));
  assert.deepEqual(restored.blocks.slice(3, 6).map(shape), [first, middle, last].map(shape));
  await until(() => evaluate('getSelection().direction === "backward" && getSelection().toString() === ' +
    JSON.stringify(selected)), 'undo restores the backward selection');
  await shot('t025-01-undo');
  await history('重做');
  await until(async () => edited(await word()) && (await status()).cursor === before.cursor + 1, 'redo restores the cut');
  await observe(action('重做') + ':disabled');
  await caretAt(first, from);
  assert.deepEqual(shape((await word()).blocks[3]), firstCut);
  assert.deepEqual(await clipboard.read(), fragment);
  await saveDocument();
  await reopenSavedOffice(name, target);
  const reopened = await word();
  assert.deepEqual(outline(reopened), outline(removed));
  assert.deepEqual(shape(reopened.blocks[3]), firstCut);
  await expect(target, remaining);
  await evaluate(ui(target) + '.scrollIntoView({block:"center"})');
  await shot('t025-01-reopen');
  checkSource();
  record('t025-01', name, {name, selected, copied, fragment, rich, original: [first, middle, last].map(shape),
    firstCut, cutCaret, reopened: shape(reopened.blocks[3]), originalHash: sources[0], savedHash: hash(join(project, name))});

  await toggleMax(false);
  await scenario(lockedName);
  const initialLock = await word();
  const entry = initialLock.blocks.find(p => p.text?.startsWith('Protected text.'));
  const p = line('E0000006'), next = line('E0000007');
  const start = entry.text.indexOf('Flow'), stop = entry.text.indexOf('. Locked');
  assert.equal(hash(join(project, lockedName)), sources[1]);
  assert.equal(initialLock.editableRanges.length, 0);
  await clickGlyph(p, start);
  await select(p, p, start, stop);
  await click(ribbon + ' [data-office-tab=review]');
  await click(action('允许编辑选区') + ':enabled');
  await until(async () => (await word()).editableRanges?.length === 1, 'allow edits only in Flow setting');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  await click(action('设置保护') + ':enabled');
  await observe('.form-popover select');
  await evaluate('Promise.allSettled(document.querySelector(".form-popover").getAnimations().map(a => a.finished))');
  await click('.form-popover button[type=submit]');
  await until(async () => (await word()).settings.documentProtection?.enforcement, 'activate read-only protection');
  await until(() => evaluate('!document.querySelector(".backdrop")'), 'close protection options');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  await click(ribbon + ' [data-office-tab=home]');
  const protectedWord = await word();
  const range = protectedWord.editableRanges[0];
  assert.deepEqual([range.start.offset, range.end.offset], [start, stop]);
  const enabled = w => w.settings.documentProtection?.enforcement === true;
  const hasRange = w => w.editableRanges?.length === 1 && w.editableRanges[0].start.offset === start
    && w.editableRanges[0].end.offset === stop;
  await roundtrip(w=>!enabled(w)&&hasRange(w),w=>enabled(w)&&hasRange(w));
  assert.deepEqual((await word()).settings.documentProtection,protectedWord.settings.documentProtection);
  const baseline = await status();
  assert.equal(baseline.path, join(project, lockedName));
  const blocked = [];
  for (const [kind, finish, left, right] of [['prefix', p, start - 3, start + 4],
    ['suffix', p, start + 3, stop + 3], ['cross-paragraph', next, start + 1, 5]]) {
    const text = await reverse(p, finish, left, right);
    await observe(cut + ':disabled');
    const reason = await evaluate(ui(cut) + '.getAttribute("aria-description")');
    assert.match(reason, /保护|只读/u);
    await shot('t025-54-blocked-' + kind);
    await click(cut + ':disabled');
    assert.deepEqual(await clipboard.read(), fragment);
    const unchanged = await word();
    assert.deepEqual(outline(unchanged), outline(protectedWord));
    assert.deepEqual(unchanged.editableRanges, protectedWord.editableRanges);
    const current = await status();
    for (const key of ['cursor','revision','dirty']) assert.equal(current[key], baseline[key]);
    blocked.push({kind, text, reason});
  }
  await reverse(p, p, start, start + 4);
  await click(cut + ':enabled');
  const afterText = entry.text.slice(0, start) + entry.text.slice(start + 4);
  const textOf = w => w.blocks.find(b => b.id === entry.id)?.text;
  const allowed = w => textOf(w) === afterText && w.settings.documentProtection?.enforcement;
  await until(async () => allowed(await word()), 'cut only within the permitted range');
  assert.equal((await clipboard.read())['text/plain'], 'Flow');
  await caretAt(entry, start);
  await shot('t025-54-allowed');
  await roundtrip(w => textOf(w) === entry.text, allowed);
  const changed = await word();
  assert.deepEqual(changed.editableRanges, [{...range, end: {...range.end, offset: stop - 4}}]);
  assert.equal((await status()).cursor, baseline.cursor + 1);
  await saveDocument();
  await reopenSavedOffice(lockedName, p);
  const saved = await word();
  assert.ok(allowed(saved));
  assert.deepEqual(saved.editableRanges, changed.editableRanges);
  assert.deepEqual(outline(saved), outline(changed));
  await expect(p, afterText);
  await evaluate(ui(p) + '.scrollIntoView({block:"center"})');
  await shot('t025-54-reopen');
  checkSource();
  record('t025-54', lockedName, {name: lockedName, originalHash: sources[1], savedHash: hash(join(project, lockedName)),
    before: entry.text, after: afterText, blocked, rangeBefore: protectedWord.editableRanges, rangeAfter: saved.editableRanges});
  passed('DOCX-T-025','WC-161');
}
