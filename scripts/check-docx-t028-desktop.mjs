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

export const t028Fixtures = ['docx-20-reservoir-table-register.docx', 'docx-54-editable-ranges.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const home = ribbon + ' [data-office-tab=home]';
const button = label => ' button[aria-label="' + label + '"]';
const clear = button('清除内容');
const popup = '.office-group-popup[data-word-popup]';
const tableList = w => w.blocks.filter(b => b.type === 'table');
const table = w => tableList(w)[1];
const target = w => table(w).rows[1].cells[1].blocks[0];
const hash = path => createHash('sha256').update(readFileSync(path)).digest('hex');
const grid = t => t.rows.map(r => r.cells.map(c => c.blocks.map(b => b.text).join('')));
const structure = t => ({...t, rows: t.rows.map(r => ({...r, cells: r.cells.map(c => ({...c,
  blocks: c.blocks.map(({text, runs, ...block}) => block),
}))}))});

export async function checkDocxT028(context) {
  const clipboard = await installMemoryClipboard(context);
  try {
    await clipboard.write({'text/plain': 'T028 clipboard sentinel'});
    await clearContents(context);
    assert.deepEqual(await clipboard.read(), {'text/plain': 'T028 clipboard sentinel'});
    context.passed('DOCX-T-028');
  } finally {
    await clipboard.dispose();
  }
}

async function clearContents(context) {
  const { resize, mouseClick, evaluate, ui, shot, until, project, mediaFixture, toggleMax, call,
    saveDocument, reopenSavedOffice } = context;
  const { scenario, word, observe, command, clickGlyph, status, cursor, line, select, history,
    roundtrip, record, press, typing } = localDocxDriver(context);
  const [name, lockedName] = t028Fixtures;
  const source = file => join(mediaFixture, '__echoink_document_fixtures__', 'docx', file);
  const originals = t028Fixtures.map(file => hash(source(file)));
  const settled = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const click = async selector => {
    await observe(selector);
    await mouseClick(selector);
  };
  const showHome = async () => {
    if (await evaluate(ui(home) + '.ariaSelected !== "true"')) await click(home);
    await observe(home + '[aria-selected=true]');
  };
  const visible = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    return !!node?.offsetWidth && !node.closest('[inert],[hidden]');
  })()`);
  const clearButton = async () => {
    await showHome();
    if (await visible(ribbon + clear)) return ribbon + clear;
    const trigger = ribbon + ' .office-group-trigger[aria-label="文本整理"]';
    if (await visible(trigger)) await click(trigger);
    else {
      await click(ribbon + ' .office-group-overflow:not([hidden])');
      await click('.menu [role=menuitem][aria-label="文本整理"]');
    }
    await observe(popup + clear);
    await evaluate('Promise.allSettled(' + ui(popup) + '.getAnimations().map(a => a.finished))');
    await observe(popup + clear);
    return popup + clear;
  };
  const runClear = async stage => {
    const control = await clearButton();
    assert.equal(await evaluate(ui(control) + '.disabled'), false, stage + ' should be enabled');
    await shot(stage);
    await click(control);
  };
  const restore = async check => {
    await history('撤销');
    await until(async () => check(await word()), 'restore before next command');
    await observe(ribbon + button('重做') + ':enabled');
  };

  await resize(1760, 1002);
  await scenario(name);
  assert.equal(hash(join(project, name)), originals[0]);
  const original = await word();
  const bold = target(original);
  const text = bold.text;
  const p = line('E000001D');
  assert.equal(bold.runs[0].bold, true);
  assert.equal(text, 'Gauge reading 4.8 bar');
  const before = w => target(w).text === text && target(w).runs[0].bold;
  await clickGlyph(p, 2);
  await showHome();
  await observe(ribbon + clear + ':disabled');
  await select(p, p, 0, 5, true);
  await command('文字效果');
  await click('.menu [aria-label="清除文字格式"]:enabled');
  const formatted = w => target(w).text === text && !target(w).runs[0].bold;
  await until(async () => formatted(await word()), 'clear formatting leaves cell text in place');
  await shot('t028-20-format');
  await roundtrip(before, formatted);
  await restore(before);
  await select(p, p, 0, 5, true);
  await runClear('t028-20-text');
  const partial = w => target(w).text === text.slice(5) && target(w).runs[0].bold;
  await until(async () => partial(await word()), 'clear contents leaves bold suffix and cell in place');
  assert.deepEqual(structure(table(await word())), structure(table(original)));
  await until(async () => (await cursor())?.id === bold.id && (await cursor())?.offset === 0, 'caret at deletion start');
  await shot('t028-20-suffix');
  await roundtrip(before, partial);
  await restore(before);

  // Drag a real 2 × 2 rectangle, not a text selection across cells.
  const selector = '.document-body table[data-word-table="' + table(original).id + '"]';
  const cells = table(original).rows.slice(1, 3).flatMap(r => r.cells.slice(0, 2).map(c => c.id));
  const chosen = () => evaluate('Array.from(document.querySelectorAll(' +
    JSON.stringify(selector + ' [data-word-cell-selected]') + '), n => n.dataset.wordCell)');
  const [first, last] = await evaluate(`(() => {
    const table = ${ui(selector)};
    table.scrollIntoView({block:"center"});
    return [table.rows[1].cells[0],table.rows[2].cells[1]].map((cell,i) => {
      const rect = cell.getBoundingClientRect();
      return {x: rect.left + (i ? rect.width / 2 : 7), y: rect.top + rect.height / 2};
    });
  })()`);
  for (const [type, point, buttons] of [['mousePressed', first, 1], ['mouseMoved', last, 1], ['mouseReleased', last, 0]]) {
    await call('Input.dispatchMouseEvent', {type, ...point, buttons, button:'left', clickCount:1});
  }
  await until(async () => (await chosen()).length === cells.length, 'selected four logical cells');
  await settled();
  await showHome();
  await settled();
  assert.deepEqual(await chosen(), cells);
  await shot('t028-20-selected');
  const start = await status();
  await runClear('t028-20-cells');
  const expected = grid(table(original)).map((r, i) => r.map((value, j) => i >= 1 && i <= 2 && j <= 1 ? '' : value));
  const cleared = w => JSON.stringify(grid(table(w))) === JSON.stringify(expected);
  await until(async () => cleared(await word()), 'clear only the four selected cells');
  const empty = await word();
  assert.equal((await status()).cursor, start.cursor + 1);
  assert.deepEqual(structure(table(empty)), structure(table(original)));
  assert.deepEqual(tableList(empty)[0], tableList(original)[0], 'merged and nested table remains unchanged');
  await shot('t028-20-empty');
  await roundtrip(w => JSON.stringify(table(w)) === JSON.stringify(table(original)), cleared);
  await saveDocument();
  await reopenSavedOffice(name, p);
  const reopened = await word();
  assert.ok(cleared(reopened));
  assert.deepEqual(structure(table(reopened)), structure(table(original)));
  assert.deepEqual(tableList(reopened)[0], tableList(original)[0]);
  await evaluate(ui(p) + '.scrollIntoView({block:"center"})');
  await shot('t028-20-reopen');
  if (await visible('button.document-mode[aria-label="编辑"]')) await click('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  await evaluate(ui(p) + '.scrollIntoView({block:"center"})');
  await click(p);
  await typing('Recheck');
  await until(async () => target(await word()).text === 'Recheck', 'insert into the reopened empty cell');
  const typed = target(await word());
  assert.equal(typed.runs.find(r => r.text === 'Recheck')?.bold, true);
  await shot('t028-20-retype');
  await restore(cleared);
  record('t028-20', name, {name, cells, before: grid(table(original)), after: grid(table(reopened)), retyped: typed,
    originalHash: originals[0], savedHash: hash(join(project, name))});

  await toggleMax(false);
  await scenario(lockedName);
  assert.equal(hash(join(project, lockedName)), originals[1]);
  const locked = line('E0000006');
  const entry = w => w.blocks.find(b => b.id === 'word:para:E0000006');
  const initial = entry(await word());
  const startAt = initial.text.indexOf('Flow'), stopAt = initial.text.indexOf('. Locked');
  await clickGlyph(locked, startAt);
  await select(locked, locked, startAt, stopAt);
  await click(ribbon + ' [data-office-tab=review]');
  await click(ribbon + button('允许编辑选区') + ':enabled');
  await until(async () => (await word()).editableRanges.length === 1, 'allow Flow setting only');
  await settled();
  await click(ribbon + button('设置保护') + ':enabled');
  await observe('.form-popover select');
  await evaluate('Promise.allSettled(document.querySelector(".form-popover").getAnimations().map(a=>a.finished))');
  await click('.form-popover button[type=submit]');
  await until(async () => (await word()).settings.documentProtection?.enforcement, 'enforce read only protection');
  await until(() => evaluate('!document.querySelector(".backdrop")'), 'close settings');
  await settled();
  await showHome();
  const prior = await status();
  // Permission markers split the original run around Flow setting.
  const protectedWord = await word();
  assert.equal(entry(protectedWord).text, initial.text);
  const blocked = [];
  for (const [type, from, to] of [['locked', 0, 4], ['mixed', startAt - 3, startAt + 4]]) {
    const selection = await select(locked, locked, from, to, true);
    const control = await clearButton();
    assert.equal(await evaluate(ui(control) + '.disabled'), true);
    const reason = await evaluate(ui(control) + '.getAttribute("aria-description")');
    assert.match(reason, /保护|只读/u);
    await shot('t028-54-' + type);
    await click(control);
    if (await visible(popup)) await press('Escape', 'Escape', 27);
    assert.equal((await status()).cursor, prior.cursor);
    assert.equal((await status()).revision, prior.revision);
    const unchanged = await word();
    assert.deepEqual(entry(unchanged), entry(protectedWord));
    assert.deepEqual(unchanged.editableRanges, protectedWord.editableRanges);
    blocked.push({type, selection, reason});
  }
  await select(locked, locked, startAt, startAt + 4, true);
  await runClear('t028-54-allowed');
  const changed = w => entry(w).text === initial.text.slice(0, startAt) + initial.text.slice(startAt + 4);
  await until(async () => changed(await word()), 'clear only the permitted word');
  await roundtrip(w => entry(w).text === initial.text, changed);
  await saveDocument();
  await reopenSavedOffice(lockedName, locked);
  const saved = await word();
  assert.ok(changed(saved) && saved.settings.documentProtection.enforcement);
  assert.deepEqual([saved.editableRanges[0].start.offset, saved.editableRanges[0].end.offset], [startAt, stopAt - 4]);
  assert.deepEqual(entry(saved).paragraphFormat, initial.paragraphFormat);
  await evaluate(ui(locked) + '.scrollIntoView({block:"center"})');
  await shot('t028-54-reopen');
  record('t028-54', lockedName, {name: lockedName, blocked, before: initial.text, after: entry(saved).text,
    range: saved.editableRanges[0], originalHash: originals[1], savedHash: hash(join(project, lockedName))});
  assert.deepEqual(t028Fixtures.map(file => hash(source(file))), originals);
}
