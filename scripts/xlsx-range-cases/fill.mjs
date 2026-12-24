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

export const width = 750;
export const height = 600;
export const body = '<button>填充</button>';

export function mount({ app, read, tools, sheetFillTools }) {
  const batch = async commands => { window.commands = commands };
  const items = sheetFillTools(tools, () => window.selection, read, batch);
  window.choose = (range, title) => {
    window.request = window.commands = window.failure = null;
    window.selection = { range, cell: range.split(':')[0], sheet: 'workbook:sheet:1' };
    app.popups.menu(document.querySelector('button'), items);
    const menu = [...document.querySelectorAll('[role=menuitem]')];
    if (menu.length !== 8) throw new Error('Unexpected menu size ' + menu.length);
    const action = menu.find(item => item.getAttribute('aria-label') === title);
    if (!action || action.disabled) throw new Error('Unavailable command ' + title);
    action.click();
  };
  window.panel = () => document.querySelector('dialog[open]');
  window.confirmFill = () => panel().querySelector('[type=submit]').click();
  window.setInput = value => {
    const control = panel().querySelector('input:not([type=radio])');
    control.value = value; control.dispatchEvent(new Event('input', { bubbles: true }));
  };
  window.pick = value => panel().querySelector('input[value="' + value + '"]').click();
  window.cancelFill = () => panel().querySelector('button[type=button]').click();
}

export async function check({ run, open, blank }) {
  const doc = blank('fill.xlsx');
  const sheet = 'workbook:sheet:1';
  const query = (book, cell) => book.readWorkbookView({ view: 'xlsx-agent-ast', selector: { scope: 'cell', sheetId: sheet, cell } }).xlsx.cell;
  const values = (name, n = 5, book = doc) => Array.from({ length: n }, (_, i) => query(book, name + (i + 4))?.value ?? null);
  const choose = (range, title) => run('choose(' + JSON.stringify(range) + ',' + JSON.stringify(title) + ')');
  const finish = async () => {
    const request = await run('window.request');
    assert.ok(request, await run('window.failure'));
    const plan = doc.readWorkbookView(request);
    await run('window.deliver(' + JSON.stringify(plan) + ')');
    const commands = await run('window.commands');
    assert.deepEqual(commands, JSON.parse(JSON.stringify(plan.commands)));
    assert.ok(commands.length);
    const revision = doc.state().revision;
    doc.apply({ kind: 'document.batch', commands });
    assert.equal(doc.state().revision, revision + 1);
    assert.equal(await run('!!panel()'), false);
  };
  try {
    for (const [range, label, expected] of [
      ['H4:H8', '录入 123 序列', [1, 2, 3, 4, 5]], ['I4:I8', '录入 ABC 序列', ['A', 'B', 'C', 'D', 'E']],
      ['J4:J8', '录入罗马数字序列', ['I', 'II', 'III', 'IV', 'V']],
    ]) {
      await choose(range, label);
      await finish();
      assert.deepEqual(values(range[0]), expected);
      doc.undo();
      assert.deepEqual(values(range[0]), Array(5).fill(null));
      doc.redo();
    }
    const write = (startCell, values) => doc.apply({ kind: 'sheet.setRange', sheet, startCell, values });
    write('H4', [[12], [10], [null], [3], [null], [null]]);
    await choose('H4:H9', '填充空白单元格');
    assert.equal(await run('panel().querySelector("input:checked").value'), 'above');
    assert.ok(await run('panel().scrollWidth<=panel().clientWidth'));
    await run('confirmFill()');
    await finish();
    assert.deepEqual(values('H', 6), [12, 10, 10, 3, 3, 3]);
    doc.undo();
    assert.deepEqual(values('H', 6), [12, 10, null, 3, null, null]);
    doc.redo();
    for (const [direction, range, expected] of [
      ['below', 'L4:L6', 2], ['left', 'K5:M5', 3], ['right', 'K5:M5', 4], ['text', 'L4:L6', '甲'],
    ]) {
      write('K4', [[null, 1, null], [3, null, 4], [null, 2, null]]);
      await choose(range, '填充空白单元格');
      await run('pick(' + JSON.stringify(direction) + ')');
      if (direction === 'text') await run('setInput("甲")');
      await run('confirmFill()');
      await finish();
      assert.equal(query(doc, 'L5').value, expected);
      doc.undo();
    }
    write('E4', [[1], [2], [3], [4]]);
    for (const [action, expected] of [
      ['加上常数', [3, 4, 5, 6]], ['减去常数', [1, 2, 3, 4]], ['乘以常数', [2, 4, 6, 8]], ['除以常数', [1, 2, 3, 4]],
    ]) {
      await choose('E4:E7', action);
      assert.equal(await run('panel().getAttribute("aria-label")'), '统一计算');
      assert.ok(await run('panel().scrollWidth<=panel().clientWidth'));
      if (action === '除以常数') {
        await run('setInput("0");confirmFill()');
        assert.equal(await run('window.request'), null);
        assert.ok(await run('panel().querySelector("[role=alert]").textContent'));
      }
      await run('setInput("2");confirmFill()');
      await finish();
      assert.deepEqual(values('E', 4), expected);
    }
    await choose('H4:H9', '填充空白单元格');
    await run('cancelFill()');
    assert.equal(await run('window.request'), null);
    await choose('H4:H9', '填充空白单元格');
    await run('window.selection={...window.selection,range:"K4:K9"};confirmFill()');
    assert.equal(await run('window.request'), null);
    assert.ok(await run('panel().querySelector("[role=alert]").textContent.includes("选区已更改")'));
    await run('cancelFill()');
    write('N4', [[0], ['2'], [false], [null], [3]]);
    doc.apply({ kind: 'sheet.setCell', sheet, cell: 'N9', value: null, formula: { kind: 'normal', text: 'N8+1' } });
    await choose('N4:N9', '加上常数');
    await run('setInput("2");confirmFill()');
    await finish();
    assert.deepEqual(values('N', 6), [2, '2', false, null, 5, 6]);
    assert.equal(query(doc, 'N9').formula.text, 'N8+1');
    await choose('P1:P27', '录入 ABC 序列');
    await finish();
    assert.equal(query(doc, 'P27').value, 'AA');
    const reopened = open('fill.xlsx', doc.compile({ mode: 'full' }).bytes);
    assert.deepEqual(values('E', 4, reopened), [1, 2, 3, 4]);
    assert.deepEqual(values('H', 6, reopened), [12, 10, 10, 3, 3, 3]);
    assert.deepEqual(values('I', 5, reopened), ['A', 'B', 'C', 'D', 'E']);
    assert.deepEqual(values('J', 5, reopened), ['I', 'II', 'III', 'IV', 'V']);
    reopened.close();
    console.log('V-030–037 local menus, five blank modes, four calculations, zero rejection, cancel, undo and reopen passed.');
  } finally {
    doc.close();
  }
}
