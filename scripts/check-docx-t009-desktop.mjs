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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t009Fixtures = ['docx-30-actuator-release-print-layout.docx'];

const ribbon = '.document-ribbon:not([hidden])';
const dialog = 'dialog.word-print-preview[open]';
const direct = dialog + '[data-word-direct-print][aria-label="打印"]';
const flip = 'dialog.word-print-flip[open]';
const print = direct + ' [data-word-print]:enabled';
const option = key => direct + ' [data-word-print-' + key + ']';
const preview = direct + ' .word-print-sheets > .word-print-sheet > .word-print-paper';

export async function checkDocxT009(context) {
  const { resize, mouseClick, valueOf, evaluate, ui, shot, until, project, mediaFixture, passed } = context;
  const { scenario, observe, clickGlyph, status, cursor, press, typing, record } = localDocxDriver(context);
  // Only the isolated main process in docx-capture-main.cjs may run this test.
  const isolated = async () => assert.equal(await evaluate('window.__isolatedPrintSink === true'), true);
  await until(() => evaluate('window.__isolatedPrintSink === true'), 'isolated print interception installed');
  const [name] = t009Fixtures;
  const source = join(mediaFixture, '__echoink_document_fixtures__', 'docx', name);
  const original = readFileSync(source);
  const copy = join(project, name);
  assert.deepEqual(readFileSync(copy), original);
  await resize(1760, 1002);
  await scenario(name);
  await clickGlyph('.document-body p[data-paragraph="word:para:30A00009"]', 2);
  const before = await status();
  assert.equal(before.path, copy);
  const caret = await cursor();
  assert.equal(caret.page, 3);

  await evaluate(`(() => {
    window.__jobs = [];
    window.__capturePrint = options => {
      const sides = Array.from(document.querySelectorAll('.word-print-export > .print-page > .word-print-paper'),
        n => ({ page: n.hasAttribute('data-word-print-blank') ? null : Number(n.dataset.wordPrintPage),
          label: n.dataset.wordPrintLabel, size: [n.style.inlineSize, n.style.blockSize],
          empty: !n.children.length && !n.textContent }));
      window.__jobs.push({ options, sides });
      return window.__acceptFront === true;
    };
  })()`);
  const click = async selector => {
    await observe(selector);
    await mouseClick(selector);
  };
  const jobs = () => evaluate('window.__jobs');
  const close = async () => {
    await press('Escape', 'Escape', 27);
    await until(() => evaluate('!document.querySelector(".word-print-preview")'), 'close preview and return to editor');
    await until(async () => (await cursor())?.id === caret.id, 'restore the editing target');
    assert.deepEqual(await cursor(), caret);
  };
  const ready = async pages => {
    await until(() => evaluate(`Boolean(${ui(print)}) && !document.querySelector('.word-print-export') &&
      JSON.stringify(Array.from(document.querySelectorAll(${JSON.stringify(preview)}), n => Number(n.dataset.wordPrintPage))) ===
      ${JSON.stringify(JSON.stringify(pages))}`), 'preview of physical pages ' + pages.join(','));
  };
  const range = async (text, pages) => {
    await valueOf(option('scope'), 'range');
    await click(option('range'));
    await evaluate(ui(option('range')) + '.select()');
    await typing(text);
    await ready(pages);
  };
  const steps = [];
  const run = async (label, outcome, pages, fronts, backs) => {
    await ready(pages);
    const count = (await jobs()).length;
    await evaluate('window.__acceptFront = ' + String(outcome !== 'cancel-device'));
    await isolated();
    await click(print);
    await until(async () => (await jobs()).length === count + 1, label + ' first intercepted pass');
    if (outcome === 'cancel-flip' || outcome === 'confirm') {
      await observe(flip);
      await shot('t009-' + label);
      assert.equal((await jobs()).length, count + 1, 'do not send backs before confirmation');
      await isolated();
      await click(flip + (outcome === 'confirm' ? ' button.primary-button' : ' button[aria-label="取消"]'));
      if (outcome === 'confirm') await until(async () => (await jobs()).length === count + 2, label + ' backs intercepted');
    }
    await ready(pages);
    assert.equal(await evaluate('!' + ui(flip)), true);
    const captured = (await jobs()).slice(count);
    assert.deepEqual(captured.map(j => j.sides.map(p => p.page)), backs ? [fronts, backs] : [fronts]);
    for (const {options, sides} of captured) {
      assert.equal(options.duplexMode, label === 'direct' ? 'longEdge' : 'simplex');
      assert.equal(options.silent, false);
      for (const side of sides) {
        assert.equal(side.empty, side.page === null);
        assert.ok(side.size.every(size => parseFloat(size) > 0));
      }
    }
    if (backs?.[0] === null) assert.deepEqual(captured[1].sides[0].size, captured[0].sides.at(-1).size);
    steps.push({label, outcome, pages, captured});
  };

  await click(ribbon + ' button[data-word-direct-print][aria-label="打印"]');
  await observe(print);
  assert.equal(await evaluate(ui(option('duplex')) + '.value'), 'simplex');
  assert.equal(await evaluate('!' + ui(option('export-pdf'))), true);
  await valueOf(option('duplex'), 'longEdge');
  await range('2-4', [2,3,4]);
  await shot('t009-direct');
  await run('direct', 'cancel-device', [2,3,4], [2,3,4]);
  await close();

  await click(ribbon + ' .office-file-menu');
  await click('.word-file-commands [aria-label="打印"] + .word-file-expand');
  const manual = '.word-file-submenu:not([hidden]) [aria-label="手动双面打印"]';
  await observe(manual);
  await shot('t009-menu');
  await click(manual);
  await observe(print);
  assert.equal(await evaluate(ui(option('duplex')) + '.value'), 'manual');
  const summary = direct + ' .word-print-status-manual:not([hidden])';
  await observe(summary);
  assert.match(await evaluate(ui(summary) + '.textContent'), /末张背面留白/u);
  await shot('t009-manual');
  await run('front-cancel', 'cancel-device', [1,2,3,4,5], [1,3,5]);
  await run('odd', 'confirm', [1,2,3,4,5], [1,3,5], [null,4,2]);
  await range('2-5', [2,3,4,5]);
  assert.doesNotMatch(await evaluate(ui(summary) + '.textContent'), /留白/u);
  await run('cancel', 'cancel-flip', [2,3,4,5], [2,4]);
  await run('even', 'confirm', [2,3,4,5], [2,4], [5,3]);
  await click(option('option="reverse"'));
  await run('reverse', 'confirm', [5,4,3,2], [5,3], [2,4]);
  await valueOf(option('scope'), 'current');
  await run('current', 'single', [3], [3]);
  await close();
  const end = await status();
  for (const key of ['revision','path','cursor','dirty']) assert.equal(end[key], before[key]);
  assert.deepEqual(readFileSync(copy), original);
  assert.deepEqual(readFileSync(source), original);
  record('t009-print', name, {name, caret, steps, isolated: true, sentToPrinter: false});
  passed('DOCX-T-009');
}
