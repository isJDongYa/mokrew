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
export const body = '<section id="tools"></section><div id="overlays"></div>';

export function mount({ app, read, tools, rangeOperations, newWorksheetSelection }) {
  window.choose = (sheet, range, title, sheets) => {
    window.request = window.command = window.failure = null;
    window.selection = { range, cell: range.split(':')[0], sheet };
    const toolsRange = rangeOperations(tools, read, sheets, () => window.selection);
    const control = toolsRange.compare({ label: 'More' });
    document.querySelector('#tools').replaceChildren(control);
    if (title === 'rank' || title === 'count') { app.act(() => toolsRange.compute(control, title)); return }
    control.click();
    const menu = [...document.querySelectorAll('[role=menuitem]')];
    const action = menu.find(item => item.getAttribute('aria-label') === title);
    if (!action || action.disabled) throw new Error('Unavailable command ' + title);
    action.click();
  };
  window.resultSelection = newWorksheetSelection;
  window.panel = () => document.querySelector('.sheet-range-analysis');
  window.control = label => [...panel().querySelectorAll('input,select')].find(el => el.getAttribute('aria-label') === label);
  window.setValue = (label, value) => {
    const el = control(label);
    el.value = value;
    for (const type of ['input', 'change']) el.dispatchEvent(new Event(type, { bubbles: true }));
  };
  window.preview = () => [...panel().querySelectorAll('tr')].map(row => [...row.cells].map(c => c.textContent));
  window.ok = () => panel().querySelector('.primary-button');
  window.cancel = () => panel().querySelector('.sheet-range-footer button').click();
}

export async function check({ run, respond, open, file, fixture }) {
  const doc = open(file, fixture);
  const sheets = () => doc.readWorkbookView({ view: 'workbench' }).workbook.sheets.map(({ name, id, usedCell }) => ({ name, id, usedCell }));
  const sheet = sheets().find(s => s.name === 'Review').id;
  const cells = (range, id = sheet, book = doc) => book.readWorkbookView({ view: 'foreign-clipboard', sheet: id, range }).content.cells;
  const colors = (range, book = doc) => cells(range, sheet, book).map(c => c.style.fill.foreground?.rgb);
  const raw = (range, id = sheet, book = doc) => cells(range, id, book).map(c => c.content.value?.text ?? c.content.value ?? null);
  const choose = async (range, title) => {
    await run('choose(...' + JSON.stringify([sheet, range, title, sheets()]) + ')');
    await respond(doc);
    assert.ok(await run('!!panel()'));
    assert.ok(await run('panel().scrollWidth<=panel().clientWidth'));
    assert.ok(await run('!/(VIP|会员|开通)/i.test(panel().textContent)'));
  };
  const finish = async () => {
    assert.ok(await run('!ok().disabled'), await run('panel().textContent'));
    await run('ok().click()');
    await respond(doc);
    const command = await run('window.command');
    assert.ok(command);
    const revision = doc.state().revision;
    doc.apply(command);
    assert.equal(doc.state().revision, revision + 1);
    assert.equal(await run('!!panel()'), false);
    const result = await run('resultSelection(window.command,' + JSON.stringify(sheets()) + ')');
    const added = command.commands?.[0]?.kind === 'workbook.addSheet';
    if (added && command.commands.length === 2) {
      assert.equal(result.sheet, command.commands[1].sheet);
      assert.deepEqual(result.active, { row: 1, column: 1 });
      assert.deepEqual(result.origin, result.extent);
    } else assert.equal(result, undefined);
    return result?.sheet;
  };
  const orange = n => Array(n).fill('FFED7D31');
  const sites = ['North Pier', 'Outer Bay', 'Tide Beacon'];
  try {
    const records = raw('A4:B10'), initial = colors('A4:A10'), outside = colors('B11:B12');
    await choose('B4:B10', '标记重复数据');
    assert.equal(await run('control("标记颜色").value'), '#ed7d31');
    assert.equal(await run('control("对比方式").value'), 'rows');
    assert.equal(await run('control("对比范围").value'), 'range');
    assert.equal(await run('preview().length'), 7);
    await finish();
    assert.deepEqual(colors('B4:B10'), orange(7));
    assert.deepEqual(colors('B11:B12'), outside);
    await choose('B4:B10', '提取重复数据');
    assert.equal(await run('control("数据包含标题").checked || control("显示重复次数").checked'), false);
    assert.equal(await run('control("工作表名").value'), 'Sheet1');
    const first = await finish();
    assert.deepEqual(raw('A1:A4', first), [...sites, null]);
    assert.deepEqual(raw('B1:B3', first), [null, null, null]);
    await choose('A4:A9', '标记唯一数据');
    await finish();
    assert.deepEqual(colors('A4:A9'), orange(6));
    assert.deepEqual(colors('B4:B10'), orange(7));
    doc.undo();
    assert.deepEqual(colors('A4:A10'), initial);
    assert.deepEqual(colors('B4:B10'), orange(7));
    doc.redo();
    await choose('B4:B10', '提取唯一数据');
    assert.equal(await run('control("重复数据保留一条").checked'), true);
    assert.equal(await run('control("工作表名").value'), 'Sheet2');
    const second = await finish();
    assert.deepEqual(raw('A1:A4', second), [...sites, null]);
    assert.deepEqual(raw('A4:B10'), records);
    assert.deepEqual(sheets().map(s => s.name), ['Review', 'Sheet1', 'Sheet2']);
    doc.undo();
    assert.deepEqual(sheets().map(s => s.name), ['Review', 'Sheet1']);
    doc.redo();
    assert.deepEqual(raw('A1:A4', second), [...sites, null]);
    await choose('B3:B10', '提取重复数据');
    await run('control("数据包含标题").click();control("显示重复次数").click()');
    const third = await finish();
    assert.deepEqual(raw('A1:B4', third), ['Station', '重复次数', sites[0], 3, sites[1], 2, sites[2], 2]);
    const reopened = open(file, doc.compile({ mode: 'full' }).bytes);
    assert.deepEqual(colors('B4:B10', reopened), orange(7));
    assert.deepEqual(colors('A4:A9', reopened), orange(6));
    assert.deepEqual(raw('A1:A3', first, reopened), sites);
    assert.deepEqual(raw('A1:A3', second, reopened), sites);
    assert.deepEqual(raw('A1:B4', third, reopened), ['Station', '重复次数', sites[0], 3, sites[1], 2, sites[2], 2]);
    reopened.close();
    doc.undo();
    doc.apply({ kind: 'sheet.setRange', sheet, startCell: 'H3', values: [['Key', 'Data'], ['Sun', 1], ['sun', 2], ['Sky', 2], ['Sun', 1], [false, 3], [0, 3]] });
    await choose('H4:I9', '提取重复数据');
    assert.deepEqual(await run('preview()'), [['Sun', '1']]);
    await run('panel().querySelectorAll("fieldset input")[1].click();control("显示重复次数").click()');
    assert.deepEqual(await run('preview()'), [['Sun', '1', '3']]);
    await run('control("区分大小写").click()');
    assert.deepEqual(await run('preview()'), [['Sun', '1', '2']]);
    const fourth = await finish();
    assert.notEqual(fourth, third, 'The worksheet ID issued before undo is reserved');
    assert.deepEqual(raw('A1:C1', fourth), ['Sun', 1, 2]);
    await choose('H4:H9', '提取唯一数据');
    assert.deepEqual(await run('preview()'), [['Sun'], ['Sky'], ['false'], ['0']]);
    await run('control("重复数据全部删除").click()');
    assert.deepEqual(raw('A1:A4', await finish()), ['Sky', false, 0, null]);
    const old = colors('H3:I9');
    await choose('H3:I9', '标记重复数据');
    await run('control("数据包含标题").click();setValue("标记颜色","#008800")');
    await finish();
    assert.deepEqual(colors('H4:I4'), Array(2).fill('FF008800'));
    assert.deepEqual(colors('H7:I7'), Array(2).fill('FF008800'));
    assert.deepEqual(colors('H3:I3'), old.slice(0, 2));
    assert.deepEqual(colors('H5:I6'), old.slice(4, 8));
    doc.undo();
    assert.deepEqual(colors('H3:I9'), old);
    await choose('B4:B10', '提取唯一数据');
    await run('setValue("对比范围","ranges")');
    await respond(doc);
    await run('setValue("对比区域","Sheet1!A1:A2")');
    await respond(doc);
    assert.deepEqual(await run('preview()'), [['Tide Beacon']]);
    await run('setValue("对比范围","sheets")');
    await respond(doc);
    await run('setValue("列表工作表",' + JSON.stringify(second) + ')');
    await respond(doc);
    assert.deepEqual(await run('preview()'), []);
    await run('setValue("对比范围","sheet")');
    await respond(doc);
    assert.deepEqual(await run('preview()'), sites.map(s => [s]));
    await run('setValue("对比范围","cells")');
    await respond(doc);
    assert.deepEqual(await run('preview()'), sites.map(s => [s]));
    await run('cancel()');
    assert.equal(await run('window.command'), null);
    await choose('B4:B10', '标记重复数据');
    await run('window.selection.range="B5:B8";ok().click()');
    assert.match(await run('window.errors.shift()'), /选区已更改/);
    assert.equal(await run('window.command'), null);
    await run('cancel()');
    await choose('I4:I9', 'rank');
    assert.deepEqual(await run('preview().map(r=>r[1])'), ['5', '3', '3', '5', '1', '1']);
    await run('cancel()');
    await choose('B4:B10', 'count');
    assert.deepEqual(await run('preview()'), sites.map((s, i) => [s, i === 0 ? '3' : '2']));
    await run('cancel()');
    console.log('V-016–019 pass: four menus, External defaults, full rows, key columns, case, headers, counts, scope, A1 selection, undo/redo, ID reservation, reopen.');
  } finally {
    doc.close();
  }
}
