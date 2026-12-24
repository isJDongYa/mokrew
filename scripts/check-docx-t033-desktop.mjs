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
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t033Fixtures = ['docx-16-character-formatting.docx'];

export async function checkDocxT033(context) {
  const { evaluate, until, shot, passed, saveDocument, reopenSavedOffice } = context;
  const { select, word, history, idle, click, name, p, status, record } = await setupWordRibbon(context, t033Fixtures[0]);
  const original = (await word()).blocks[4];
  assert.equal(original.text, 'START  alpha gauge omega  END');
  const grow = '.document-ribbon:not([hidden]) button[aria-label="增大字号"]';
  const read = async () => (await word()).blocks[4];
  const chars = block => block.runs.flatMap(run => Array.from(run.text, char => ({
    char, size:run.fontSize, font:run.fontFamily, href:run.href, color:run.color, bold:run.bold, italic:run.italic,
  })));
  const base = chars(original);
  const expand = ([left, middle, right]) => base.map((c, i) => ({ ...c,
    size:i < 7 || i >= 24 ? c.size : i < 12 ? left : i < 19 ? middle : right,
  }));
  const metrics = async () => evaluate('(' + (selector => {
    const paragraph = document.querySelector(selector);
    const iterator = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    const lines = [];
    for (let t = iterator.nextNode(); t; t = iterator.nextNode()) {
      if (!t.textContent) continue;
      const range = new Range(); range.selectNodeContents(t);
      const css = getComputedStyle(t.parentElement);
      lines.push({ text:t.textContent, size:css.fontSize, line:css.lineHeight,
        rects:[...range.getClientRects()].map(r => [r.top, r.height]) });
    }
    return { page:paragraph.closest('[data-document-page]')?.dataset.documentPage, lines,
      text:getSelection().toString(), direction:getSelection().direction,
      height:paragraph.getBoundingClientRect().height, lineHeight:getComputedStyle(paragraph).lineHeight };
  }).toString() + ')(' + JSON.stringify(p) + ')');
  assert.equal(await select(p, p, 7, 24, true), 'alpha gauge omega');
  const initial = await status();
  const rows = [];
  let last = await metrics();
  const first = last;
  const stages = [[12,14,14],[14,16,16],[16,18,18],[18,20,20],[20,22,22],[22,24,24],[24,26,26],[26,28,28],[28,30,30]];
  for (const [index, after] of stages.entries()) {
    const cursor = (await status()).cursor;
    await click(grow);
    await until(async () => (await status()).cursor === cursor + 1, 'single relative size transaction');
    await idle();
    const next = await read();
    assert.deepEqual(chars(next), expand(after));
    const rendered = await metrics();
    assert.equal(rendered.text, 'alpha gauge omega');
    assert.equal(rendered.direction, 'backward');
    assert.ok(rendered.height >= last.height - .1);
    assert.ok(rendered.lines.length);
    rows.push({ before:index === 0 ? [11,13,12] : stages[index-1], after, rendered });
    if ([0, 4, 8].includes(index)) await shot('t033-step-' + (index + 1));
    last = rendered;
  }
  assert.ok(last.height > first.height);
  assert.equal((await status()).cursor, initial.cursor + stages.length);
  await history('撤销'); await idle();
  assert.deepEqual(chars(await read()), expand(stages.at(-2)));
  const undo = await metrics();
  await history('重做'); await idle();
  const redo = await metrics();
  assert.deepEqual(chars(await read()), expand(stages.at(-1)));
  assert.ok(Math.abs(redo.height - last.height) < .1);
  await saveDocument();
  await reopenSavedOffice(name, p);
  await idle();
  assert.deepEqual(chars(await read()), expand(stages.at(-1)));
  const reopened = await metrics();
  assert.ok(Math.abs(reopened.height - last.height) < .1);
  await shot('t033-reopened');
  record('t033-size',name,{first,rows,undo,redo,reopened});
  passed('DOCX-T-033 mixed run sizes and measured line layout, history and reopen');
}
