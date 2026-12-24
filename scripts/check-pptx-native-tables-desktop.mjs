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
import { selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const pptxNativeTableFixtures = [
  'pptx-28-native-table-valve-handover.pptx',
  'pptx-29-native-table-selection-and-margins.pptx',
  'pptx-30-native-table-borders-fills-and-style-presets.pptx',
];
const nativeTableCreatedFixture = 'pptx-28-create-table.pptx';
const nativeTableOpenedFixture = 'pptx-28-reopened-table.pptx';
const tableRangeReopened = 'pptx-29-reopened-range.pptx';
const savedName = item => `pptx-table-saved-e${item}.pptx`;

export function preparePptxNativeTableCopies(project) {
  for (const [source, names] of [
    [pptxNativeTableFixtures[0], [nativeTableCreatedFixture, nativeTableOpenedFixture, ...[224, 225, 226].map(savedName)]],
    [pptxNativeTableFixtures[1], [tableRangeReopened, ...[228, 229, 230, 231].map(savedName)]],
    [pptxNativeTableFixtures[2], ['pptx-30-rounded-trip.pptx', ...[233, 234, 235].map(savedName)]],
  ]) {
    for (const name of names) copyFileSync(join(project, source), join(project, name));
  }
}

export async function checkPptxNativeTablesDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project, readable, reopenSavedOffice,
    resize, saveDocument, shot, toggleMax, ui, until, valueOf, call } = context;
  const showReaderPage = async page => {
    if (await evaluate('Boolean(' + ui('button.document-mode[aria-label="只读"]') + ')')) {
      await readable('enter reader view of the saved presentation');
    }
    const switcher = '.document-reading-controls:not([hidden]) button[aria-label="单页查看"]';
    if (await evaluate(`${ui(switcher)}?.getAttribute('aria-pressed') === 'false'`)) {
      await hit('show one complete saved slide', switcher);
    }
    await valueOf('select.slide-picker', String(page));
    const surface = ui(`.document-body [data-document-page="${page}"]:not([hidden])`);
    await until(() => evaluate(`Boolean(${surface})`), 'render the selected saved slide');
    await evaluate(`${surface}.scrollIntoView({ block: 'start' })`);
  };
  {
    const name = 'pptx-28-native-table-valve-handover.pptx';
    const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
    const table = page => paper(page) + ' .office-slide-table';
    const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
    const ribbonTab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
    const ready = async (page, rows, columns) => until(() => evaluate(`(() => {
      const table = ${ui(table(page))};
      return table?.rows.length === ${rows} && table?.querySelectorAll('col').length === ${columns};
    })()`), 'the current slide displays a ' + rows + '×' + columns + ' native table');
    const edit = async () => {
      const reader = caption('编辑') + '.document-mode';
      if (await evaluate('Boolean(' + ui(reader) + ')')) await hit('enter editable presentation', reader);
      await until(() => evaluate('Boolean(' + ui('.document-body [data-slide-shape]') + ')'), 'the presentation edit surface is ready');
    };
    const page = async index => {
      const nav = '.office-nav [data-slide-number="' + index + '"]';
      await hit('select slide ' + index, nav);
      await until(() => evaluate('Boolean(' + ui(nav + '[aria-current="page"]') + ' && ' + ui(paper(index)) + ')'),
        'slide ' + index + ' is the active editor page');
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    };
    const cell = async (row, column, id = 6, pageNumber = 1) => hit('select table cell in row ' + (row + 1),
      paper(pageNumber) + ' [data-slide-cell="' + id + ':cell:' + row + ':' + column + '"]');
    const archive = path => unzipSync(readFileSync(path));
    const originalPath = join(project, name);
    const source = archive(originalPath);
    const assertChanges = (path, part) => {
      const edited = archive(path);
      assert.deepEqual(Object.keys(edited).sort(), Object.keys(source).sort());
      assert.deepEqual(Object.keys(edited).filter(key => !Buffer.from(edited[key]).equals(Buffer.from(source[key]))), [part]);
      return Buffer.from(edited[part]).toString();
    };
    const capture = (item, path) => {
      if (item > 223 && item < 227) copyFileSync(path, join(project, savedName(item)));
      if (process.env.MOKREW_TEST_SCREENSHOTS) copyFileSync(path, join(process.env.MOKREW_TEST_SCREENSHOTS, `pptx-28-ui-e${item}.pptx`));
    };
    await resize(1690, 1050);
    await openOffice(nativeTableCreatedFixture, paper(1));
    await edit();
    await page(2);
    await ribbonTab('插入');
    const id = await activeDocument();
    const state = () => host.runtime.dispatch('document.status', { id });
    const original = await state();
    const key = async (name, code, modifiers = 0) => {
      await call('Input.dispatchKeyEvent', { type: 'keyDown', key: name, code: name, windowsVirtualKeyCode: code, modifiers });
      await call('Input.dispatchKeyEvent', { type: 'keyUp', key: name, code: name, windowsVirtualKeyCode: code, modifiers });
    };
    const pickTable = async () => {
      await hit('open the table size grid', caption('表格'));
      await hit('choose drag placement', '.office-slide-table-picker button[aria-label="绘制表格"]');
      await hit('use three rows and four columns', '.office-slide-table-choice[data-rows="3"][data-columns="4"]');
      await until(() => evaluate('Boolean(' + ui('.document-body[data-slide-draw-tool="table"]') + ')'), 'arm table placement on the current slide');
    };
    await pickTable();
    await key('Escape', 27);
    await until(() => evaluate('!' + ui('.document-body[data-slide-draw-tool]')), 'cancel table placement');
    assert.equal((await state()).revision, original.revision);
    assert.equal(await evaluate('!' + ui(table(2))), true);

    await pickTable();
    const points = await evaluate(`(() => {
      const canvas = ${ui(paper(2))}.getBoundingClientRect();
      return [[.18, .20], [.61, .54]].map(([x, y]) => ({x: canvas.left + canvas.width * x, y: canvas.top + canvas.height * y}));
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...points[0], button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...points[1], buttons: 1 });
    await until(() => evaluate('Boolean(' + ui(paper(2) + ' .office-slide-table-placement') + ')'), 'preview the table grid while dragging');
    assert.equal((await state()).revision, original.revision);
    await shot('pptx-114-table-placement');
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...points[1], button: 'left', clickCount: 1 });
    await ready(2,3,4);
    const createdPath = join(project, nativeTableCreatedFixture);
    const activeCell = (row, column) => until(() => evaluate(
      'document.activeElement.matches(' + JSON.stringify(`td[data-slide-cell$=":${row}:${column}"]${slideTextEditor}`) + ')'),
    `edit table cell ${row + 1}, ${column + 1} in place`);
    const presentation = async () => (await host.runtime.dispatch('document.preview', { id })).content.presentation;
    const nativeTable = async () => (await presentation()).slides[1].elements.find(item => item.type === 'table');
    const selected = await nativeTable();
    const size = (await presentation()).slideSize;
    assert.ok(Math.abs(selected.bounds.x / size.width - .18) < .003);
    assert.ok(Math.abs(selected.bounds.y / size.height - .20) < .003);
    assert.ok(Math.abs(selected.bounds.width / size.width - .43) < .003);
    assert.ok(Math.abs(selected.bounds.height / size.height - .34) < .003);
    await activeCell(0, 0);
    await call('Input.imeSetComposition', { text: '签收', selectionStart: 2, selectionEnd: 2 });
    await until(() => evaluate('document.activeElement.textContent === "签收"'), 'render provisional IME text in the first cell');
    await shot('pptx-114-table-first-cell-composition');
    assert.equal((await nativeTable()).rows[0].cells[0].text, '');
    await call('Input.insertText', { text: '签收' });
    await key('Tab', 9);
    await activeCell(0, 1);
    assert.equal((await nativeTable()).rows[0].cells[0].text, '签收');
    await call('Input.insertText', { text: 'Witness recorded' });
    await key('Tab', 9, 8);
    await activeCell(0, 0);
    await key('Escape', 27);
    const history = action => hit(action, '.office-quick-actions ' + caption(action) + ':not(:disabled)');
    await history('撤销');
    await until(async () => (await nativeTable())?.rows[0].cells[1].text === '', 'undo the second cell independently');
    await history('撤销');
    await until(async () => (await nativeTable())?.rows[0].cells[0].text === '', 'undo the committed composition');
    await history('撤销');
    await until(async () => !(await nativeTable()), 'undo the table insertion');
    await history('重做');
    await until(async () => (await nativeTable())?.id === selected.id, 'restore the placed table');
    await history('重做');
    await until(async () => (await nativeTable())?.rows[0].cells[0].text === '签收', 'redo the first cell');
    await history('重做');
    await until(async () => (await nativeTable())?.rows[0].cells[1].text === 'Witness recorded', 'redo the second cell');
    await saveDocument();
    const savedSlide = assertChanges(createdPath, 'ppt/slides/slide2.xml');
    assert.match(savedSlide, /<a:graphicData uri="http:\/\/schemas\.openxmlformats\.org\/drawingml\/2006\/table"><a:tbl>/u);
    assert.match(savedSlide, /<a:t>签收<\/a:t>/u);
    assert.match(savedSlide, /<a:t>Witness recorded<\/a:t>/u);
    capture(223, createdPath);
    await reopenSavedOffice(nativeTableCreatedFixture, paper(1));
    await showReaderPage(2);
    await ready(2,3,4);
    assert.equal(await evaluate(ui(table(2) + ' td') + '.textContent'), '签收');
    assert.equal(await evaluate(ui(table(2) + ' td:nth-child(2)') + '.textContent'), 'Witness recorded');
    passed('PPTX-114', 'PPTX-E223');
    await shot('checklist-pptx-28-create-table');
    await toggleMax(false);
    await openOffice(name, paper(1));
    await edit();
    await ready(1,5,5);
    const editUi = async (row, col, label) => {
      await cell(row,col);
      await ribbonTab('表格工具');
      await hit(label, caption(label) + ':not(:disabled)');
    };
    const undoTrack = (rows, cols) => hit('undo native grid change', '.office-quick-actions ' + caption('撤销') + ':not(:disabled)')
      .then(() => ready(1,rows,cols));
    const focus = (row,col) => until(() => evaluate(`document.activeElement.dataset.slideCell === "6:cell:${row}:${col}"`),
      'focus follows the new logical table track');
    const anchor = () => evaluate('Array.from(' + ui('[data-slide-cell="6:cell:1:1"]')
      + '?.querySelectorAll(".slide-table-paragraph") ?? [], paragraph => paragraph.textContent).join("\\n")');
    await editUi(1,3,'向下插入行');
    await ready(1,6,5);
    await focus(2,3);
    assert.equal(await evaluate(ui('[data-slide-cell="6:cell:1:1"]') + '.rowSpan'),3);
    await undoTrack(5,5);
    await hit('redo native row edit', '.office-quick-actions ' + caption('重做') + ':not(:disabled)');
    await ready(1,6,5);
    await saveDocument();
    assert.match(assertChanges(originalPath, 'ppt/slides/slide1.xml'), /<a:ext cx="7686675" cy="3867150"\/>/u);
    capture(224, originalPath);
    await shot('checklist-pptx-28-row-through-merge');
    await undoTrack(5,5);
    await editUi(3,1,'向右插入列');
    await ready(1,5,6);
    await focus(3,2);
    assert.equal(await evaluate(ui('[data-slide-cell="6:cell:1:1"]') + '.colSpan'),3);
    await saveDocument();
    assert.match(assertChanges(originalPath, 'ppt/slides/slide1.xml'), /<a:gridCol w="809625">/u);
    capture(225, originalPath);
    await undoTrack(5,5);
    await editUi(1,3,'删除行');
    await ready(1,4,5);
    assert.match(await anchor(), /WEST BAY\s+Pressure isolated/u);
    assert.equal(await evaluate(ui('[data-slide-cell="6:cell:1:1"]') + '.colSpan'), 2);
    await saveDocument();
    const deletedRow = assertChanges(originalPath, 'ppt/slides/slide1.xml');
    assert.match(deletedRow, /<a:ext cx="7686675" cy="2457450"\/>/u);
    assert.doesNotMatch(deletedRow, /<a:t>N\. Chen<\/a:t>/u);
    capture(226, originalPath);
    await undoTrack(5,5);
    await editUi(3,1,'删除列');
    await ready(1,5,4);
    assert.match(await anchor(), /WEST BAY\s+Pressure isolated/u);
    assert.equal(await evaluate(ui('[data-slide-cell="6:cell:1:1"]') + '.rowSpan'),2);
    await saveDocument();
    const deletedColumn = assertChanges(originalPath, 'ppt/slides/slide1.xml');
    assert.doesNotMatch(deletedColumn, /<a:t>Tag set<\/a:t>/u);
    assert.match(deletedColumn, /<a:gridCol w="3295650">/u);
    capture(227, originalPath);
    copyFileSync(originalPath, join(project,nativeTableOpenedFixture));
    await toggleMax(false);
    await openOffice(nativeTableOpenedFixture, paper(1));
    await ready(1,5,4);
    await shot('pptx-28-e227-reopened');
    await edit();
    await page(3);
    await cell(0,0,6,3);
    await ribbonTab('表格工具');
    assert.equal(await evaluate(ui(caption('删除行')) + '.disabled && ' + ui(caption('删除列')) + '.disabled'),true);
    await cell(0,0,7,3);
    assert.equal(await evaluate(ui(caption('向上插入行')) + '.disabled || ' + ui(caption('向左插入列')) + '.disabled'),false);
    await readable('edited native table deck returns to read mode');
    passed('PPTX-E227');
    await toggleMax(false);
    for (const { item, rows, columns, rowSpan, columnSpan } of [
      { item: 224, rows: 6, columns: 5, rowSpan: 3, columnSpan: 2 },
      { item: 225, rows: 5, columns: 6, rowSpan: 2, columnSpan: 3 },
      { item: 226, rows: 4, columns: 5, rowSpan: 1, columnSpan: 2 },
    ]) {
      await openOffice(savedName(item), paper(1));
      await ready(1, rows, columns);
      const merged = ui(paper(1) + ' [data-slide-cell="6:cell:1:1"]');
      assert.deepEqual(await evaluate(`[${merged}.rowSpan, ${merged}.colSpan]`), [rowSpan, columnSpan]);
      assert.match(await anchor(), /WEST BAY\s+Pressure isolated/u);
      await showReaderPage(1);
      await shot(`pptx-28-e${item}-reopened`);
      passed(`PPTX-E${item}`);
      await toggleMax(false);
    }
    await resize(1280, 900);
  }
  {
    const name = 'pptx-29-native-table-selection-and-margins.pptx';
    const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
    const cell = (page,row,col) => paper(page) + ' [data-slide-cell="6:cell:' + row + ':' + col + '"]';
    const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
    const tab = () => hit('table tools ribbon', '[role=tab][aria-label="表格工具"]');
    const page = async index => {
      const nav = '.office-nav [data-slide-number="' + index + '"]';
      await hit('select slide ' + index, nav);
      await until(() => evaluate('Boolean(' + ui(nav + '[aria-current="page"]') + ' && ' + ui(paper(index)) + ')'),
        'slide ' + index + ' is the active editor page');
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    };
    const set = async (label, fields) => {
      await hit(label, caption(label) + ':not(:disabled)');
      await evaluate(`(() => {
        const values = ${JSON.stringify(fields)};
        const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
        for (const [label,value] of Object.entries(values)) form.querySelector('[aria-label=' + JSON.stringify(label) + ']').value = value;
        form.requestSubmit();
      })()`);
    };
    const undoGrid = async predicate => {
      await hit('undo native table edit', '.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
      await until(() => evaluate(predicate), 'table returns to its authored grid');
    };
    const path = join(project,name);
    const old = unzipSync(readFileSync(path));
    const save = async (code, slide) => {
      await saveDocument();
      const bytes = readFileSync(path);
      const changed = unzipSync(bytes);
      assert.deepEqual(Object.keys(changed).sort(), Object.keys(old).sort());
      assert.deepEqual(Object.keys(old).filter(key => !Buffer.from(changed[key]).equals(Buffer.from(old[key]))),
        ['ppt/slides/slide' + slide + '.xml']);
      if (code < 232) writeFileSync(join(project, savedName(code)), bytes);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'pptx-29-ui-e' + code + '.pptx'), bytes);
    };
    await resize(1690,1050);
    await openOffice(name,paper(1));
    await hit('enter editable presentation',caption('编辑') + '.document-mode');
    await until(() => evaluate('Boolean(' + ui(paper(1) + ' [data-slide-shape="6"]') + ')'), 'native table edit surface is mounted');
    await hit('select bottom-right merge corner',cell(1,2,3));
    await tab();
    await set('合并到单元格',{'目标行 × 列':'6:cell:1:1'});
    const merged = ui(cell(1,1,1));
    await until(() => evaluate(merged + '?.rowSpan === 2 && ' + merged + '?.colSpan === 3'), 'reverse-corner merge spans two rows and three columns');
    const contents = ['Pressure stable','Seal verified','WO record','Barrier fitted','Rotor isolated','Mate confirmed'];
    const appearance = await evaluate(`(() => {
      const lines = Array.from(${merged}.querySelectorAll('.slide-table-paragraph'));
      return lines.map(line => {
        const style = getComputedStyle(line.firstElementChild);
        return { text:line.textContent, weight:style.fontWeight, color:style.color, top:line.getBoundingClientRect().top };
      });
    })()`);
    assert.deepEqual(appearance.map(line => line.text), contents);
    assert.deepEqual(appearance.map(line => line.weight), ['700','400','400','400','400','700']);
    assert.equal(appearance[5].color, 'rgb(155, 74, 50)');
    assert.ok(appearance.slice(1).every((line,index) => line.top > appearance[index].top));
    assert.deepEqual(await evaluate(`(() => {
      const cell = ${merged};
      const link = cell.querySelector('a');
      const click = new MouseEvent('click',{ bubbles:true, cancelable:true, detail:1 });
      link.dispatchEvent(click);
      return [link.href, link.target, link.rel, click.defaultPrevented, cell.getAttribute('aria-selected')];
    })()`), ['https://example.org/intake/work-order-2917','_blank','noopener noreferrer',true,'true']);
    const inline = ui(cell(1,1,1) + slideTextEditor);
    const focusedKey = async (key, windowsVirtualKeyCode) => {
      for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
    };
    await evaluate(`${merged}.focus({ preventScroll: true })`);
    await focusedKey('F2', 113);
    await until(() => evaluate(`document.activeElement === ${inline}`), 'open the rich merged cell inline');
    assert.deepEqual(await evaluate(`(() => {
      const link = ${inline}.querySelector('[data-slide-text-protected]');
      return [link.textContent, link.contentEditable, link.href];
    })()`), ['WO record', 'false', 'https://example.org/intake/work-order-2917']);
    const protectedStart = contents.slice(0, 2).reduce((offset, line) => offset + line.length + 1, 0);
    await evaluate(selectSlideText(inline, protectedStart + 1, protectedStart + 3));
    await call('Input.insertText', { text: 'forbidden' });
    assert.deepEqual(await evaluate(`Array.from(${inline}.querySelectorAll('.slide-table-paragraph'), line => line.textContent)`), contents);
    await focusedKey('Escape', 27);
    await save(228,1);
    await shot('checklist-pptx-29-merge-rich-cells');
    await undoGrid(merged + '?.rowSpan === 1');
    await page(2);
    await hit('select native two-by-three merge root',cell(2,1,1));
    await tab();
    await hit('split the native merged area',caption('拆分合并单元格') + ':not(:disabled)');
    const peer = ui(cell(2,2,3));
    await until(() => evaluate('Boolean(' + peer + ')'), 'the old covered cell becomes selectable');
    assert.equal(await evaluate(ui(cell(2,3,0)) + '.rowSpan'), 2);
    await save(229,2);
    await undoGrid('!(' + peer + ')');
    const id = await activeDocument();
    const table = async () => (await host.runtime.dispatch('document.preview',{ id,view:'workbench' })).content.presentation.slides[1].elements.find(shape => shape.type === 'table');
    await hit('select the table','' + cell(2,2,5));
    await tab();
    await set('分布行高',{'起点':'6:row:1','终点':'6:row:3'});
    await until(async () => (await table()).rows[1].height === 1003301, 'selected row heights share the exact native total');
    await save(230,2);
    await hit('undo selected row distribution','.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
    await until(async () => (await table()).rows[1].height === 1038225, 'row height roundtrip through undo');
    await hit('select the table again',cell(2,2,5));
    await tab();
    await set('分布列宽',{'起点':'6:column:3','终点':'6:column:1'});
    await until(async () => (await table()).columns[1].width === 1504951, 'selected columns share the exact native total');
    await save(231,2);
    await hit('undo selected column distribution','.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
    await until(async () => (await table()).columns[1].width === 1447800, 'column width roundtrip through undo');
    await hit('select witness cell',cell(2,2,5));
    await tab();
    await set('单元格边距',{'左（pt）':'0','右（pt）':'18.75','上（pt）':'13.5','下（pt）':'0'});
    const padding = () => evaluate(`(() => { const node = ${ui(cell(2,2,5))}; const style=getComputedStyle(node);
      return [style.paddingLeft,style.paddingBottom,parseFloat(style.paddingTop)] })()`);
    await until(async () => (await padding())[0] === '0px', 'the native zero left margin is visible on the canvas');
    assert.equal((await padding())[1],'0px');
    assert.ok((await padding())[2] > 10);
    await save(232,2);
    copyFileSync(path,join(project,tableRangeReopened));
    await toggleMax(false);
    await openOffice(tableRangeReopened,paper(1));
    await showReaderPage(2);
    await until(() => evaluate('Boolean(' + ui(cell(2,2,5)) + ')'), 'reopened canvas exposes the saved witness cell');
    assert.equal((await padding())[0],'0px');
    await shot('checklist-pptx-29-cell-margins');
    passed('PPTX-E232');
    await toggleMax(false);
    for (const item of [228, 229, 230, 231]) {
      await openOffice(savedName(item), paper(1));
      const targetPage = item === 228 ? 1 : 2;
      await showReaderPage(targetPage);
      const targetTable = ui(paper(targetPage) + ' [data-slide-shape="6"] .office-slide-table, '
        + paper(targetPage) + ' .office-slide-table');
      await until(() => evaluate(`Boolean(${targetTable})`), 'the saved native table is painted');
      if (item === 228) {
        assert.deepEqual(await evaluate(`[${merged}.rowSpan, ${merged}.colSpan]`), [2, 3]);
        assert.deepEqual(await evaluate(`Array.from(${merged}.querySelectorAll('.slide-table-paragraph'), node => node.textContent)`), contents);
      } else if (item === 229) {
        assert.equal(await evaluate(`Boolean(${peer})`), true);
      } else {
        const axis = item === 230 ? 'height' : 'width';
        const tracks = item === 230 ? 'tr' : 'col';
        const sizes = await evaluate(`Array.from(${targetTable}.querySelectorAll('${tracks}')).slice(1,4)
          .map(track => track.getBoundingClientRect().${axis})`);
        assert.equal(sizes.length, 3);
        assert.ok(sizes.every(size => size > 0), JSON.stringify(sizes));
        assert.ok(Math.max(...sizes) - Math.min(...sizes) <= 1, JSON.stringify(sizes));
      }
      await shot(`pptx-29-e${item}-reopened`);
      passed(`PPTX-E${item}`);
      await toggleMax(false);
    }
    await resize(1280,900);
  }
  {
    const name = 'pptx-30-native-table-borders-fills-and-style-presets.pptx';
    const style = '{4979EA45-A50F-4C83-9EFB-151D836DB509}';
    const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
    const cell = (page,row,col,shape = 6) => paper(page) + ' [data-slide-cell="' + shape + ':cell:' + row + ':' + col + '"]';
    const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
    const properties = (page,label) => paper(page) + ' [data-slide-shape="6"] [data-slide-table-border="' + label + '"]';
    const mode = async () => {
      await hit('enter editable presentation',caption('编辑') + '.document-mode');
      await until(() => evaluate('Boolean(' + ui('.document-body [data-slide-shape="6"]') + ')'), 'editable native table is mounted');
    };
    const tab = () => hit('table styles ribbon', '[role=tab][aria-label="表格样式"]');
    const brightness = (page,row,col,shape) => evaluate('getComputedStyle(' + ui(cell(page,row,col,shape)) + ').backgroundColor');
    const waitColor = (page,row,col,color) => until(async () => await brightness(page,row,col) === color, 'selected table displays ' + color);
    const page = async index => {
      const nav = '.office-nav [data-slide-number="' + index + '"]';
      await hit('select slide ' + index, nav);
      await until(() => evaluate('Boolean(' + ui(nav + '[aria-current="page"]') + ' && ' + ui(paper(index)) + ')'),
        'slide ' + index + ' is active');
    };
    const set = async (label, fields) => {
      await hit(label, caption(label) + ':not(:disabled)');
      await evaluate(`(() => {
        const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
        for (const [label,value] of Object.entries(${JSON.stringify(fields)})) {
          const input = form.querySelector('[aria-label=' + JSON.stringify(label) + ']');
          input.value = value;
        }
        form.requestSubmit();
      })()`);
    };
    const selectPreset = id => evaluate(`(() => {
      const choices = document.querySelector('select[aria-label="预设表格样式"]');
      choices.value = ${JSON.stringify(id)};
      choices.dispatchEvent(new Event('change',{bubbles:true}));
    })()`);
    const undo = () => hit('undo native paint edit', '.office-quick-actions ' + caption('撤销') + ':not(:disabled)');
    const path = join(project,name);
    const original = unzipSync(readFileSync(path));
    const save = async (code,pageNumber) => {
      await saveDocument();
      const bytes = readFileSync(path);
      const changed = unzipSync(bytes);
      assert.deepEqual(Object.keys(changed).sort(), Object.keys(original).sort());
      assert.deepEqual(Object.keys(original).filter(key => !Buffer.from(changed[key]).equals(Buffer.from(original[key]))),
        ['ppt/slides/slide' + pageNumber + '.xml']);
      if (/^e23[345]$/u.test(code)) writeFileSync(join(project, savedName(Number(code.slice(1)))), bytes);
      if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'pptx-30-ui-' + code + '.pptx'), bytes);
    };
    await resize(1690,1050);
    await openOffice(name,paper(1));
    await mode();
    await hit('select merged isolation record',cell(1,1,1));
    await tab();
    await waitColor(1,1,1,'rgb(221, 233, 243)');
    await set('单元格边框',{'边框位置':'outside','线型':'dash','线宽（pt）':'2.5','边框颜色':'#aa3056'});
    const outline = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(paper(1) + ' [data-slide-table-border][stroke="#AA3056"]')}), node => ({
      edge:node.dataset.slideTableBorder,dash:getComputedStyle(node).strokeDasharray,width:parseFloat(getComputedStyle(node).strokeWidth)
    }))`);
    await until(async () => (await outline()).length === 8, 'all four native merged sides show two dashed segments');
    const borderEdges = (await outline()).map(segment => segment.edge);
    assert.deepEqual(borderEdges.sort(),['h:1:1','h:1:2','h:3:1','h:3:2','v:1:1','v:1:3','v:2:1','v:2:3']);
    assert.ok((await outline()).every(segment => segment.dash !== 'none' && segment.width > 2.5));
    assert.equal(await evaluate(ui(properties(1,'h:2:1')) + ' === null'),true);
    await save('e233',1);
    await shot('checklist-pptx-30-merged-outline');
    await undo();
    await until(async () => (await outline()).length === 0, 'undo removes dashed merged border');
    await hit('select merged cell after the undo',cell(1,1,1));
    await tab();
    await set('单元格边框',{'边框位置':'outside','线型':'none'});
    await until(() => evaluate(ui(properties(1,'v:1:1')) + ' === null'), 'an explicit no-border suppresses the inherited line');
    await save('e233-none',1);
    await undo();
    await until(() => evaluate('Boolean(' + ui(properties(1,'v:1:1')) + ')'), 'undo restores the inherited border');
    await hit('select fill target',cell(1,1,1));
    await tab();
    await set('单元格填充',{'填充方式':'theme','主题色':'accent4'});
    await waitColor(1,1,1,'rgb(169, 220, 232)');
    await save('e234',1);
    await shot('checklist-pptx-30-theme-fill');
    await undo();
    await waitColor(1,1,1,'rgb(221, 233, 243)');
    await hit('select no-fill target',cell(1,1,1));
    await tab();
    await set('单元格填充',{'填充方式':'none'});
    await waitColor(1,1,1,'rgba(0, 0, 0, 0)');
    await save('e234-none',1);
    await undo();
    await waitColor(1,1,1,'rgb(221, 233, 243)');
    await hit('select a custom fill target',cell(1,1,1));
    await tab();
    await set('单元格填充',{'填充方式':'rgb','颜色':'#a9dce8'});
    await waitColor(1,1,1,'rgb(169, 220, 232)');
    await save('e234-rgb',1);
    await undo();
    await waitColor(1,1,1,'rgb(221, 233, 243)');
    await page(2);
    await hit('select the main native table',cell(2,1,1));
    await tab();
    await waitColor(2,0,0,'rgb(35, 111, 120)');
    assert.equal(await brightness(2,2,3), 'rgb(246, 220, 171)');
    assert.equal(await evaluate('Array.from(document.querySelectorAll("select[aria-label=预设表格样式] option")).find(o => o.value === ' + JSON.stringify(style) + ').textContent'), 'Outage review');
    await selectPreset(style);
    await waitColor(2,0,0,'rgb(115, 80, 155)');
    assert.equal(await brightness(2,1,1), 'rgb(215, 230, 201)');
    assert.equal(await brightness(2,2,3), 'rgb(246, 220, 171)');
    const header = await evaluate('getComputedStyle(' + ui(cell(2,0,1) + ' .slide-table-paragraph > span') + ').color');
    assert.equal(header,'rgb(255, 255, 255)');
    await save('e235',2);
    await shot('checklist-pptx-30-style-preset');
    await undo();
    await waitColor(2,0,0,'rgb(35, 111, 120)');
    await page(3);
    await hit('select the painted witness register',cell(3,1,1));
    await tab();
    await waitColor(3,1,1,'rgb(246, 220, 171)');
    assert.match(await evaluate('getComputedStyle(' + ui(cell(3,3,2)) + ').backgroundImage'), /data:image\/svg\+xml,%3Csvg/u);
    assert.equal(await evaluate('Boolean(' + ui(properties(3,'diag-down:3:3')) + ')'),true);
    const witness = ui(cell(3,3,3));
    const rich = () => evaluate(`(() => {
      const cell = ${witness};
      return [getComputedStyle(cell).paddingLeft, getComputedStyle(cell).verticalAlign, getComputedStyle(cell.querySelector('span')).fontStyle,
         ${ui(cell(3,4,1) + ' a')}.href, getComputedStyle(${ui(cell(3,1,0,8))}).backgroundColor];
    })()`);
    const controls = ['0px','bottom','italic','https://example.org/permits/382','rgb(246, 220, 171)'];
    assert.deepEqual(await rich(), controls);
    await hit('clear native table paint',caption('清除直接样式') + ':not(:disabled)');
    await waitColor(3,1,1,'rgb(221, 233, 243)');
    assert.equal(await brightness(3,2,3),'rgb(255, 255, 255)');
    assert.equal(await evaluate('getComputedStyle(' + ui(cell(3,3,2)) + ').backgroundImage'),'none');
    assert.equal(await evaluate('Boolean(' + ui(properties(3,'diag-down:3:3')) + ')'),false);
    assert.deepEqual(await rich(),controls);
    await save('e236',3);
    await shot('checklist-pptx-30-clear-paint');
    const reopened = 'pptx-30-rounded-trip.pptx';
    copyFileSync(path,join(project,reopened));
    await toggleMax(false);
    await openOffice(reopened,paper(1));
    await page(3);
    await waitColor(3,1,1,'rgb(221, 233, 243)');
    assert.deepEqual(await rich(), controls);
    passed('PPTX-E236');
    await toggleMax(false);
    await openOffice(savedName(233),paper(1));
    await until(async () => (await outline()).length === 8, 'reopened merged region preserves all eight border segments');
    assert.deepEqual((await outline()).map(item => item.edge).sort(), borderEdges);
    await shot('pptx-30-e233-reopened');
    passed('PPTX-E233');
    await toggleMax(false);
    await openOffice(savedName(234),paper(1));
    await waitColor(1,1,1,'rgb(169, 220, 232)');
    await shot('pptx-30-e234-reopened');
    passed('PPTX-E234');
    await toggleMax(false);
    await openOffice(savedName(235),paper(1));
    await showReaderPage(2);
    await waitColor(2,0,0,'rgb(115, 80, 155)');
    assert.equal(await brightness(2,2,3), 'rgb(246, 220, 171)');
    await shot('pptx-30-e235-reopened');
    passed('PPTX-E235');
    await toggleMax(false);
    await resize(1280,900);
  }
}
