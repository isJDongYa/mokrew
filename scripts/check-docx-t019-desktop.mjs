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
import { paperTextDrag } from './docx-paper-drag.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t019Fixtures = ['docx-04-multilingual-formatting.docx', 'docx-01-operations-handbook.docx'];
const digest = path => createHash('sha256').update(readFileSync(path)).digest('hex');
const face = run => [run.fontFamily, run.eastAsiaFont, run.fontSize, run.color, !!run.bold, !!run.italic];
const chars = p => p.runs.flatMap(run => Array.from(run.text, () => face(run)));
const view = p => ({ text: p.text, paragraph: p.directParagraphFormat, runs: p.runs.map(run => [run.text, ...face(run)]) });

export async function checkDocxT019(context) {
  const { call, evaluate, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, shot, toggleMax, until } = context;
  const { scenario, word, line, clickGlyph, select, status, observe, record, roundtrip } = localDocxDriver(context);
  const fixtures = join(process.env.MOKREW_TEST1_DIR || process.env.MOKREW_TEST_FIXTURES ||
    fileURLToPath(new URL('../../../test_echo_code/test1/', import.meta.url)), '__echoink_document_fixtures__', 'docx');
  const ribbon = '.document-ribbon:not([hidden])';
  const brush = ribbon + ' button[aria-label="格式刷"]';
  const idle = () => evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const mode = selector => evaluate('(' + ((selector, brush) => {
    const p = document.querySelector(selector);
    const cursor = getComputedStyle(p.querySelector('.word-run') ?? p).cursor;
    return { armed: p.closest('.document-body').dataset.wordFormatBrush ?? null,
      pressed: document.querySelector(brush).ariaPressed, brushCursor: cursor.includes('data:image/svg+xml') && cursor.includes('copy') };
  }).toString() + ')(' + JSON.stringify(selector) + ',' + JSON.stringify(brush) + ')');
  const drag = paperTextDrag(call, evaluate);

  await resize(1760, 980);
  for (const [index, name] of t019Fixtures.entries()) {
    const code = index ? '01' : '04';
    const original = join(fixtures, name), copy = join(project, name);
    const src = statSync(original), dst = statSync(copy), hash = digest(original);
    assert.ok(src.dev !== dst.dev || src.ino !== dst.ino);
    assert.equal(digest(copy), hash);
    if (index) await toggleMax(false);
    await scenario(name);
    const before = await word(), initial = await status();
    const source = index ? 3 : 0, target = index ? 4 : 1, whole = index ? 5 : 1;
    const para = i => line(before.blocks[i].id.split(':').at(-1));
    const sample = before.blocks[source], style = sample.directParagraphFormat.styleId;
    const sampleFace = face(sample.runs[0]);
    const term = index ? '站点编号' : '混排文字';
    const offset = before.blocks[target].text.indexOf(term);
    assert.ok(offset > 0);
    assert.equal(style, index ? 'Heading1' : 'Title');
    const steps = [];
    async function paint(kind, dest, selection, partialSource = false) {
      const data = await word(), entry = data.blocks[dest], prev = view(entry), history = (await status()).cursor;
      const sourceEnd = partialSource ? 2 : sample.text.length;
      await mouseClick(ribbon + ' [data-office-tab=home]');
      const copied = await select(para(source), para(source), 0, sourceEnd, index === 1);
      assert.equal(copied, sample.text.slice(0, sourceEnd));
      await observe(brush + ':enabled');
      await mouseClick(brush);
      await idle();
      const armed = await mode(para(dest));
      assert.deepEqual(armed, { armed: 'once', pressed: 'true', brushCursor: true });
      assert.equal((await status()).cursor, history);
      await shot('t019-' + code + '-' + kind + '-armed');
      const gesture = selection ? await drag(para(dest), offset, offset + term.length, index === 1) : await clickGlyph(para(dest), 2);
      await until(async () => (await status()).cursor === history + 1, 'one AST history step for ' + code + '/' + kind);
      const highlighted = selection ? term : entry.text;
      await until(() => evaluate('getSelection().toString().trim() === ' + JSON.stringify(highlighted.trim())), 'target highlight ' + highlighted);
      await idle();
      const painted = (await word()).blocks[dest], next = view(painted);
      assert.equal(painted.text, entry.text);
      const expected = chars(entry).map((old, i) => !selection || (i >= offset && i < offset + term.length) ? sampleFace : old);
      assert.deepEqual(chars(painted), expected, 'sampled face only in painted range');
      assert.deepEqual(next.paragraph, selection || partialSource ? prev.paragraph : sample.directParagraphFormat,
        'paragraph format requires complete source and target');
      const released = await mode(para(dest));
      assert.deepEqual(released, { armed: null, pressed: 'false', brushCursor: false });
      await shot('t019-' + code + '-' + kind + '-applied');
      const matches = (w, value) => JSON.stringify(view(w.blocks[dest])) === JSON.stringify(value);
      await roundtrip(w => matches(w, prev), w => matches(w, next));
      await clickGlyph(para(source), 2);
      await idle();
      assert.equal((await status()).cursor, history + 1, 'a subsequent click must not paint again');
      assert.deepEqual(view((await word()).blocks[source]), view(sample));
      steps.push({ kind, source: sample.id, target: entry.id, copied, highlighted, gesture, armed, released, history, prev, next });
    }
    await paint('word', target, true);
    if (!index) await paint('without-mark', 2, false, true);
    await paint('paragraph', whole, false);
    const edited = await word();
    assert.equal((await status()).cursor, initial.cursor + steps.length);
    assert.equal(digest(copy), hash);
    await saveDocument();
    assert.notEqual(digest(copy), hash);
    await reopenSavedOffice(name, para(whole));
    const saved = await word();
    for (const i of new Set([source, target, whole, ...(index ? [] : [2])])) assert.deepEqual(view(saved.blocks[i]), view(edited.blocks[i]));
    assert.deepEqual(saved.blocks.map(p => p.text), before.blocks.map(p => p.text));
    assert.equal(digest(original), hash);
    await evaluate('document.querySelector(' + JSON.stringify(para(whole)) + ').scrollIntoView({block:"center"})');
    await idle();
    const appearance = async (selector, offset) => evaluate('(' + ((selector, offset) => {
      const p = document.querySelector(selector);
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      while (walker.nextNode()) {
        const node = walker.currentNode;
        if (node.parentElement.closest('[aria-hidden=true]')) continue;
        if (offset >= node.length) { offset -= node.length; continue }
        const style = getComputedStyle(node.parentElement);
        const rect = node.parentElement.getBoundingClientRect();
        return { size: style.fontSize, weight: style.fontWeight, color: style.color,
          visible: rect.height > 0 && rect.top >= 0 && rect.bottom <= innerHeight };
      }
      throw new Error('No visible glyph in ' + selector);
    }).toString() + ')(' + JSON.stringify(selector) + ',' + offset + ')');
    const sourceFace = await appearance(para(source), 0);
    const wholeFace = await appearance(para(whole), 1);
    assert.equal(wholeFace.visible, true);
    assert.deepEqual(wholeFace, sourceFace);
    if (index) {
      assert.deepEqual(await appearance(para(target), offset), sourceFace);
      assert.notEqual((await appearance(para(target), offset - 1)).size, sourceFace.size);
    }
    await shot('t019-' + code + '-reopened');
    record('t019-' + code, name, { sample: name, hash, saved: digest(copy), steps, sourceFace, wholeFace });
  }
  passed('DOCX-T-019 single-use painter on 04 and 01, word and paragraph, paragraph mark, live cursor, highlight, undo/redo and reopen');
}
