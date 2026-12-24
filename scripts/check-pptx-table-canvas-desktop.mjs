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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { switchDesktopTheme } from './check-pptx-visual-theme-desktop.mjs';

const source = 'pptx-29-native-table-selection-and-margins.pptx';
export const pptxTableCanvasFixtures = [source];
const surface = '.document-body .slide-surface:not([hidden])';
const paper = page => surface + '[data-document-page="' + page + '"]';
const shape = page => paper(page) + ' [data-slide-shape="6"]';
const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
const cell = (prefix, row, column) => prefix + ' td[data-slide-cell="6:cell:' + row + ':' + column + '"]';
const tool = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const rangeSelector = '[data-slide-cell-range]';
const previewSelector = '[data-slide-cell-range-preview]';
const edgePreview = '.office-slide-table-edge-preview';
const readout = '.office-slide-gesture-readout';
const gridState = item => ({ bounds: item.bounds, rotation: item.rotation || 0,
  widths: item.columns.map(column => column.width), heights: item.rows.map(row => row.height) });
const sum = list => list.reduce((total, value) => total + value, 0);
const move = (at, vector, amount) => ({ x: at.x + vector.x * amount, y: at.y + vector.y * amount });
const gap = (p, q) => Math.hypot(p.x - q.x, p.y - q.y);
const unit = (x, y) => ({ x: x / Math.hypot(x, y), y: y / Math.hypot(x, y) });

function sourceParts(path) {
  return unzipSync(readFileSync(path));
}

function assertPackage(before, after, slideNumber) {
  assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
  assert.deepEqual(Object.keys(before).filter(name => !Buffer.from(before[name]).equals(Buffer.from(after[name]))),
    ['ppt/slides/slide' + slideNumber + '.xml']);
}

function tableDriver(context) {
  const { evaluate, ui, until, hit, call, openOffice } = context;
  const guide = pptxGuideDesktopDriver(context);
  const { deck, status, wait, nextFrame, mouse, history } = guide;
  const current = async page => (await deck()).slides[page - 1].elements.find(item => item.id === '6');
  const edit = async () => {
    if (await evaluate('Boolean(' + ui(tool('编辑') + '.document-mode') + ')'))
      await hit('enter the native table editor', tool('编辑') + '.document-mode');
    await wait(tool('只读') + '.document-mode:not([aria-busy])', 'show editable slides');
  };
  const open = async () => {
    await openOffice(source, surface);
    await edit();
    await hit('fit the current slide', '.slide-status-tools ' + tool('适应整页'));
  };
  const selectPage = async page => {
    await hit('select native table slide ' + page, '.office-nav [data-slide-number="' + page + '"]');
    await painted(page);
  };
  const painted = async page => {
    const revision = String((await status()).revision);
    await until(() => evaluate(ui(paper(page)) + '?.dataset.documentRevision === ' + JSON.stringify(revision)), 'paint native table revision ' + revision);
    await wait(shape(page) + ' .office-slide-table', 'show table on the active slide');
    await nextFrame();
  };
  const readGrid = (page, expected, label) => until(async () => {
    const actual = gridState(await current(page));
    return JSON.stringify(actual) === JSON.stringify(expected) && actual;
  }, label);
  const key = async (letter, code, modifiers = 0) => {
    for (const type of ['rawKeyDown', 'keyUp'])
      await call('Input.dispatchKeyEvent', { type, key: letter, code: letter.length === 1 ? 'Key' + letter.toUpperCase() : letter,
        windowsVirtualKeyCode: code, modifiers });
  };
  const clickAt = async target => {
    await mouse('mousePressed', target);
    await mouse('mouseReleased', target);
  };
  const cellPoint = (prefix, row, column) => until(() => evaluate('(() => { const cell = ' + ui(cell(prefix, row, column))
    + '; if (!cell) return; const r = cell.getBoundingClientRect();'
    + ' for (const [x,y] of [[.8,.83],[.72,.16],[.18,.75]]) { const p = {x:r.left+x*r.width,y:r.top+y*r.height};'
    + ' if (document.elementFromPoint(p.x,p.y)?.closest("td") === cell) return p; } })()'), 'find ordinary table cell padding');
  const outerPoint = prefix => until(() => evaluate('(() => { const edge = ' + ui(prefix + ' > .office-slide-move-border rect')
    + '; if (!edge) return; const r = edge.getBoundingClientRect();'
    + ' for (const [x,y] of [[.27,0],[.65,1],[0,.34],[1,.66]]) { const p={x:r.left+r.width*x,y:r.top+r.height*y};'
    + ' if (document.elementFromPoint(p.x,p.y) === edge) return p; } })()'), 'hit the actual table outer frame');
  const replay = async (page, before, after) => {
    await history('撤销');
    await readGrid(page, before, 'undo the entire table geometry transaction');
    await history('重做');
    await readGrid(page, after, 'redo the entire table geometry transaction');
    await painted(page);
  };
  return { ...guide, edit, open, current, selectPage, painted, readGrid, key, clickAt, cellPoint, outerPoint, replay };
}

function screenSegment(context, selector) {
  const { evaluate, ui } = context;
  return evaluate('(() => { const line = ' + ui(selector) + '; if (!line) return; const matrix = line.getScreenCTM();'
    + ' const position = (x,y) => { const p = new DOMPoint(x,y).matrixTransform(matrix); return {x:p.x,y:p.y}; };'
    + ' return [position(line.x1.baseVal.value,line.y1.baseVal.value),position(line.x2.baseVal.value,line.y2.baseVal.value)]; })()');
}

function gridLayout(context, prefix) {
  const { evaluate, ui } = context;
  return evaluate('(() => { const node = ' + ui(prefix) + '; const table = node.querySelector("table");'
    + ' return { width: node.offsetWidth, height: node.offsetHeight, gridWidth: table.offsetWidth, gridHeight: table.offsetHeight,'
    + ' rows: Array.from(table.rows,r=>r.offsetHeight), columns: Array.from(table.rows[0].cells,c=>c.offsetWidth),'
    + ' font: getComputedStyle(table.querySelector(".slide-table-paragraph span")).fontSize }; })()');
}

function assertLayout(layout, native) {
  assert.ok(Math.abs(layout.width - layout.gridWidth) <= 1);
  assert.ok(Math.abs(layout.height - layout.gridHeight) <= 1);
  for (const [axis, total, tracks] of [['rows', layout.height, native.heights], ['columns', layout.width, native.widths]]) {
    assert.equal(layout[axis].length, tracks.length);
    for (const [i, size] of layout[axis].entries())
      assert.ok(Math.abs(size - total * tracks[i] / sum(tracks)) <= 2, JSON.stringify({ axis, i, size, total, tracks, layout }));
  }
}

export async function checkPptxTableDimensionsDesktop(context) {
  const { call, evaluate, hit, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const { box, cancel, clickAt, current, edit, key, mouse, open, outerPoint, painted, present, readGrid, replay, selectPage, status, tab, wait } =
    tableDriver(context);
  const original = sourceParts(join(project, source));
  const prefix = shape(3);
  const line = id => prefix + ' [data-slide-table-border=' + JSON.stringify(id) + ']';
  const band = (axis, index) => prefix + ' [data-table-edge="' + axis + '"][data-index="' + index + '"]';
  const atEdge = async (axis, segment) => {
    const [a,b] = await screenSegment(context, line(segment));
    const point = { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 };
    const normal = axis === 'column' ? unit(b.y - a.y, a.x - b.x) : unit(a.y - b.y, b.x - a.x);
    const hitBand = point => evaluate('document.elementFromPoint(' + point.x + ',' + point.y + ')?.matches('
      + JSON.stringify(band(axis, 0)) + ') ?? false');
    const sizes = await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(band(axis, 0))
      + '), node => ({rect:node.getBoundingClientRect().toJSON(),width:getComputedStyle(node).width,height:getComputedStyle(node).height}))');
    const hits = [];
    for (const step of [-5.5, -3.4, 0, 3.4, 5.5]) hits.push(await hitBand(move(point, normal, step)));
    assert.deepEqual(hits, [false, true, true, true, false], JSON.stringify({ axis, point, normal, sizes }));
    const cursor = await evaluate('getComputedStyle(document.elementFromPoint(' + point.x + ',' + point.y + ')).cursor');
    return { point, normal, cursor, hits, sizes };
  };
  const position = async id => (await screenSegment(context, line(id)))[0];
  await resize(1690, 1030);
  await open(source);
  await selectPage(3);
  await clickAt(await outerPoint(prefix));
  await wait(prefix + '.office-active-object', 'select the whole table from its frame');
  const originalGrid = gridState(await current(3));
  assertLayout(await gridLayout(context, prefix), originalGrid);
  const start = await status();
  const edge = await atEdge('column', 'v:1:1');
  assert.equal(edge.cursor, 'col-resize');
  const origin = await position('v:1:1');
  await mouse('mousePressed', edge.point);
  await mouse('mouseMoved', move(edge.point, edge.normal, 42));
  await wait(prefix + ' ' + edgePreview, 'preview the true resized column edge');
  assert.ok(gap(origin, await position('v:1:1')) > 38);
  assert.match(await evaluate(ui(readout) + '.textContent'), /列宽.*pt/u);
  assert.equal((await status()).revision, start.revision);
  await cancel();
  await mouse('mouseReleased', move(edge.point, edge.normal, 42));
  assert.ok(gap(origin, await position('v:1:1')) <= .25);
  assert.equal(await evaluate('Boolean(' + ui(readout) + ')'), false);
  assert.equal((await status()).cursor, start.cursor);

  await mouse('mousePressed', edge.point);
  await mouse('mouseMoved', move(edge.point, edge.normal, -280));
  await wait(readout + '[data-slide-size-limited]', 'show the measured minimum width for the first column text');
  assert.match(await evaluate(ui(readout) + '.textContent'), /内容所需的最小尺寸/u);
  const constrained = await position('v:1:1');
  await shot('pptx-086-column-content-minimum');
  await mouse('mouseReleased', move(edge.point, edge.normal, -280));
  const narrowed = await until(async () => {
    const after = gridState(await current(3));
    return after.widths[0] < originalGrid.widths[0] && after;
  }, 'commit the limited leading column width');
  await painted(3);
  assert.deepEqual(narrowed.bounds, originalGrid.bounds);
  assert.ok(narrowed.widths[0] > 4 * 12_700);
  assert.equal(sum(narrowed.widths), sum(originalGrid.widths));
  assert.ok(gap(constrained, await position('v:1:1')) < 1.3);
  assert.equal((await status()).cursor, start.cursor + 1);
  await replay(3, originalGrid, narrowed);

  await tab('视图');
  await hit('open the table geometry properties', '.document-ribbon ' + tool('属性窗格'));
  const angle = '.office-slide-geometry-fields input[aria-label="角度（°）"]';
  await wait(angle, 'show the editable table rotation property');
  await evaluate(ui(angle) + '.focus();' + ui(angle) + '.select()');
  await call('Input.insertText', { text: '28' });
  await key('Enter', 13);
  const rotated = { ...narrowed, rotation: 28 };
  await readGrid(3, rotated, 'author the table rotation through the geometry control');
  await painted(3);

  const edge2 = await atEdge('row', 'h:1:1');
  assert.equal(edge2.cursor, 'nesw-resize');
  const topBefore = await position('h:0:0');
  const rowBefore = await position('h:1:1');
  const beforeRow = await status();
  await mouse('mousePressed', edge2.point);
  await mouse('mouseMoved', move(edge2.point, edge2.normal, 31));
  await wait(prefix + ' ' + edgePreview + '[data-table-edge="row"]', 'show the rotated native row resize guide');
  assert.ok(gap(topBefore, await position('h:0:0')) < 1);
  const rowPreview = await position('h:1:1');
  assert.ok(gap(rowPreview, rowBefore) > 27);
  assert.match(await evaluate(ui(readout) + '.textContent'), /行高.*pt/u);
  assert.equal((await status()).cursor, beforeRow.cursor);
  await shot('pptx-086-rotated-row-local-guide');
  await mouse('mouseReleased', move(edge2.point, edge2.normal, 31));
  const taller = await until(async () => {
    const next = gridState(await current(3));
    return next.heights[0] > rotated.heights[0] && next;
  }, 'set the first row height in the rotated local axis');
  await painted(3);
  assert.equal((await status()).cursor, beforeRow.cursor + 1);
  assert.deepEqual(taller.heights.slice(1), rotated.heights.slice(1));
  assert.ok(gap(topBefore, await position('h:0:0')) < 1);
  assert.ok(gap(rowPreview, await position('h:1:1')) < 1.3);
  await replay(3, rotated, taller);

  await wait(prefix + '.office-active-object', 'retain the single table selection following geometry history');
  const bounds = direction => prefix + ' .office-slide-resize-handle[data-direction="' + direction + '"]';
  const center = async direction => {
    const r = await box(bounds(direction));
    return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
  };
  const beforeOuter = await status();
  const localBefore = await gridLayout(context, prefix);
  const nw = await center('nw'), ne = await center('ne'), sw = await center('sw'), se = await center('se');
  const east = unit(ne.x - nw.x, ne.y - nw.y), south = unit(sw.x - nw.x, sw.y - nw.y);
  const target = move(move(se, east, 88), south, 41);
  await mouse('mousePressed', se);
  await mouse('mouseMoved', target);
  await wait(readout, 'show the whole-table size and text policy');
  assert.match(await evaluate(ui(readout) + '.textContent'), /按比例分配行列，文字保持原字号/u);
  assert.equal((await gridLayout(context, prefix)).font, localBefore.font);
  assert.equal((await status()).revision, beforeOuter.revision);
  await shot('pptx-089-proportional-table-resize');
  await mouse('mouseReleased', target);
  const scaled = await until(async () => {
    const next = gridState(await current(3));
    return next.bounds.width > taller.bounds.width && next.bounds.height > taller.bounds.height && next;
  }, 'resize both axes of the table from its corner handle');
  await painted(3);
  assert.equal((await status()).cursor, beforeOuter.cursor + 1);
  assert.equal(sum(scaled.widths), scaled.bounds.width);
  assert.equal(sum(scaled.heights), scaled.bounds.height);
  for (const key of ['widths','heights']) for (const [index, value] of scaled[key].entries()) {
    assert.ok(Math.abs(value / sum(scaled[key]) - taller[key][index] / sum(taller[key])) < .000002);
  }
  const afterLayout = await gridLayout(context, prefix);
  assertLayout(afterLayout, scaled);
  assert.equal(afterLayout.font, localBefore.font);
  await replay(3, taller, scaled);
  await saveDocument();
  assertPackage(original, sourceParts(join(project, source)), 3);
  const reopened = 'pptx-086-089-native-table-geometry-reopened.pptx';
  copyFileSync(join(project, source), join(project, reopened));
  await reopenSavedOffice(source, surface);
  await edit();
  await selectPage(3);
  await readGrid(3, scaled, 'read the original rotation, exact frame and native grid after reopening');
  assertLayout(await gridLayout(context, prefix), scaled);
  await present();
  const shown = stage + ' [data-presentation-shape="6"]';
  await wait(shown + ' .slide-table-borders', 'show the saved table on the actual audience stage');
  assertLayout(await gridLayout(context, shown), scaled);
  assert.equal(await evaluate('Boolean(' + ui(shown + ' :is(.office-slide-table-edges,.office-slide-resize-handles)') + ')'), false);
  await shot('pptx-086-089-native-table-geometry-in-show');
  if (savedChecklistSamples) {
    copyFileSync(join(project, reopened), join(savedChecklistSamples, reopened));
    writeFileSync(join(savedChecklistSamples, 'pptx-table-geometry-proof.json'), JSON.stringify({
      originalGrid, narrowed, rotated, taller, scaled, localBefore, afterLayout, hitBand: edge, rotatedHitBand: edge2,
      preview: { column: constrained, row: rowPreview }, actualShow: await gridLayout(context, shown),
    }, null, 2));
  }
  passed('PPTX-086 PPTX-089');
}

export async function checkPptxTableRangeDesktop(context) {
  const { evaluate, hit, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const { cancel, cellPoint, clickAt, current, edit, history, key, mouse, open, painted, present, selectPage, status, tab, wait } =
    tableDriver(context);
  await resize(1640, 995);
  const original = sourceParts(join(project, source));
  await open(source);
  await selectPage(1);
  const prefix = shape(1);
  const initial = await current(1);
  const before = await status();
  const ids = selector => evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(prefix + ' td' + selector)
    + '), item => item.dataset.slideCell)');
  const expected = ['0:1','0:4','1:1','1:2','1:3','1:4','2:1','2:2','2:3'].map(value => '6:cell:' + value);
  const start = await cellPoint(prefix, 0, 4);
  const end = await cellPoint(prefix, 2, 3);
  await mouse('mousePressed', start);
  await mouse('mouseMoved', end);
  await wait(prefix + ' ' + previewSelector, 'include the complete merged cells during live range selection');
  assert.deepEqual(await ids(previewSelector), expected);
  assert.equal((await status()).cursor, before.cursor);
  await cancel();
  await mouse('mouseReleased', end);
  assert.deepEqual(await ids(previewSelector), []);
  assert.deepEqual(await ids(rangeSelector), []);
  await mouse('mousePressed', start);
  await mouse('mouseMoved', end);
  await wait(prefix + ' ' + previewSelector, 'draw the selection overlay before releasing');
  await mouse('mouseReleased', end);
  await until(async () => (await ids(rangeSelector)).length === expected.length, 'finish a merged-cell range selection');
  assert.deepEqual(await ids('[aria-selected="true"]'), expected);
  assert.deepEqual(await ids(previewSelector), []);
  assert.equal(await evaluate('document.activeElement.dataset.slideCell'), '6:cell:0:4');
  const fills = [];
  for (const [caption, theme] of [['深色','dark'], ['浅色','light']]) {
    await switchDesktopTheme(context, caption, theme);
    assert.deepEqual(await ids(rangeSelector), expected);
    const color = await evaluate('getComputedStyle(' + ui(prefix + ' ' + rangeSelector) + ', "::after").backgroundColor');
    fills.push(color);
    await shot('pptx-087-' + theme + '-merged-cell-range');
  }
  assert.notEqual(fills[0], fills[1]);
  await evaluate(ui(cell(prefix, 0, 4)) + '.focus({preventScroll:true})');
  assert.equal(await evaluate('document.activeElement.dataset.slideCell'), '6:cell:0:4');
  const cellTexts = item => item.rows.map(row => row.cells.map(cell => cell.text));
  await key('c', 67, 4);
  const copied = await until(async () => {
    const value = await evaluate('navigator.clipboard.readText()');
    return value.includes('Mechanical verification') && value;
  }, 'copy the logical selected grid, including blank covered cells');
  assert.match(copied, /Mechanical verification\t\t\tScope/u);
  await key('Backspace', 8);
  const cleared = await until(async () => {
    const next = await current(1);
    return next.rows[0].cells[1].text === '' && next;
  }, 'clear selected cell text without deleting the table');
  assert.equal((await status()).cursor, before.cursor + 1);
  assert.equal(cleared.rows[0].cells[0].text, initial.rows[0].cells[0].text);
  assert.deepEqual(cleared.rows[1].cells[2].textBody, initial.rows[1].cells[2].textBody);
  assert.equal(cleared.rows[0].cells[1].columnSpan, 3);
  assert.equal(cleared.rows[1].cells[4].rowSpan, 2);
  await history('撤销');
  await painted(1);
  assert.deepEqual(cellTexts(await current(1)), cellTexts(initial));
  assert.deepEqual(await ids(rangeSelector), expected);
  await history('重做');
  await painted(1);
  assert.deepEqual(cellTexts(await current(1)), cellTexts(cleared));
  await history('撤销');
  await painted(1);
  await tab('表格工具');
  assert.equal(await evaluate(ui('.document-ribbon ' + tool('合并所选单元格')) + '.disabled'), true);
  assert.equal(await evaluate(ui('.document-ribbon input[aria-label="行高 (厘米)"]') + '.disabled'), true);
  await tab('表格样式');
  await hit('apply a contextual fill to the selected native range', '.document-ribbon ' + tool('单元格填充') + ':not(:disabled)');
  await evaluate('(() => { const form = document.querySelector("form.form-popover") || document.querySelector(".form-popover form");'
    + ' form.querySelector("[aria-label=填充方式]").value = "rgb"; form.querySelector("[aria-label=颜色]").value = "#a9dce8"; form.requestSubmit(); })()');
  const filled = await until(async () => {
    const next = await current(1);
    return next.rows[0].cells[1].fill?.color === '#A9DCE8' && next;
  }, 'apply one atomic native change across the exact selected range');
  await painted(1);
  assert.equal(filled.rows[1].cells[4].fill.color, '#A9DCE8');
  assert.equal(filled.rows[2].cells[4].fill.color, '#A9DCE8');
  assert.deepEqual(filled.rows[0].cells[0].fill, initial.rows[0].cells[0].fill);
  assert.equal((await status()).cursor, before.cursor + 1);
  await history('撤销');
  await painted(1);
  assert.deepEqual((await current(1)).rows[0].cells[1].fill, initial.rows[0].cells[1].fill);
  await history('重做');
  await painted(1);
  assert.equal((await current(1)).rows[0].cells[1].fill.color, '#A9DCE8');

  const padding = await cellPoint(prefix, 0, 4);
  await clickAt(padding);
  assert.deepEqual(await ids(rangeSelector), []);
  assert.deepEqual(await ids('[aria-selected="true"]'), ['6:cell:0:4']);
  await key('a', 65, 2);
  assert.equal((await ids(rangeSelector)).length, filled.rows.flatMap(row => row.cells.filter(cell => !cell.horizontalMerge && !cell.verticalMerge)).length);
  await key('Escape', 27);
  assert.deepEqual(await ids('[aria-selected="true"]'), []);
  assert.equal(await evaluate('document.activeElement.dataset.slideShape'), '6');
  await key('a', 65, 4);
  assert.equal(await evaluate('Array.from(' + ui(paper(1)) + '.children).filter(node => node.matches(".office-active-object[data-slide-shape]")).length'),
    await evaluate('Array.from(' + ui(paper(1)) + '.children).filter(node => node.matches("[data-slide-shape]")).length'));
  assert.deepEqual(await ids('[aria-selected="true"]'), []);
  assert.equal((await status()).cursor, before.cursor + 1);
  const lexeme = cell(prefix, 1, 3) + ' [data-slide-text-offset]';
  const glyph = await evaluate('(() => { const node = ' + ui(lexeme) + '; const r = node.getBoundingClientRect();'
    + ' return {x:r.left+r.width*.34,y:r.top+r.height*.52}; })()');
  await clickAt(glyph);
  const editor = cell(prefix, 1, 3) + '[data-slide-inline-editor]';
  await wait(editor, 'enter actual inline text from the authored glyph');
  const textEndpoints = await evaluate('(() => { const node = ' + ui(lexeme) + '.firstChild; const selection = document.createRange();'
    + ' return [1,6].map(index=>{ selection.setStart(node,index); selection.collapse(true); const r=selection.getBoundingClientRect();'
    + ' return {x:r.x,y:r.top+r.height*.53}; }); })()');
  await mouse('mousePressed', textEndpoints[0]);
  await mouse('mouseMoved', textEndpoints[1]);
  await mouse('mouseReleased', textEndpoints[1]);
  await until(() => evaluate('getSelection()?.toString().length > 2'), 'route the physical drag to a character range inside the cell');
  assert.deepEqual(await ids(rangeSelector), []);
  await shot('pptx-087-inline-drag-keeps-character-selection');

  await saveDocument();
  const sourcePath = join(project, source);
  assertPackage(original, sourceParts(sourcePath), 1);
  const reopened = 'pptx-087-native-table-range-fill-reopened.pptx';
  copyFileSync(sourcePath, join(project, reopened));
  await reopenSavedOffice(source, surface);
  await edit();
  await selectPage(1);
  const ready = await current(1);
  assert.deepEqual(cellTexts(ready), cellTexts(initial));
  for (const row of ready.rows) for (const member of row.cells) {
    const previous = filled.rows[member.row].cells[member.column];
    assert.deepEqual(member.fill, previous.fill);
    assert.equal(member.columnSpan, previous.columnSpan);
    assert.equal(member.rowSpan, previous.rowSpan);
  }
  await present();
  const screen = cell(stage + ' [data-presentation-shape="6"]', 0, 1);
  await wait(screen, 'show the authored range fill and merged header on the real stage');
  assert.equal(await evaluate('getComputedStyle(' + ui(screen) + ').backgroundColor'), 'rgb(169, 220, 232)');
  await shot('pptx-087-reopened-range-fill-in-show');
  if (savedChecklistSamples) {
    copyFileSync(join(project, reopened), join(savedChecklistSamples, reopened));
    writeFileSync(join(savedChecklistSamples, 'pptx-table-range-proof.json'), JSON.stringify({
      expected, fills, copied, before: cellTexts(initial), cleared: cellTexts(cleared), preserved: cellTexts(ready),
      savedFill: ready.rows[0].cells[1].fill, nativeMerges: [ready.rows[0].cells[1].columnSpan, ready.rows[1].cells[4].rowSpan],
    }, null, 2));
  }
  passed('PPTX-087 PPTX-UI-026 PPTX-UI-036');
}

export async function checkPptxTableToolsDesktop(context) {
  const { call, evaluate, hit, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const { cancel, cellPoint, clickAt, current, edit, history, key, mouse, open, painted, present, selectPage, status, tab, wait } =
    tableDriver(context);
  await resize(1690, 1040);
  await open(source);
  await selectPage(1);
  const original = sourceParts(join(project, source));
  const prefix = shape(1);
  const initial = await current(1);
  const firstCursor = (await status()).cursor;
  const geometry = key => prefix + ' [data-slide-table-border=' + JSON.stringify(key) + ']';
  const layer = prefix + ' .office-slide-table-tool';
  const guide = layer + ' .office-slide-table-tool-guide';
  const point = async (selector, ratio = .5) => {
    const [start, finish] = await screenSegment(context, selector);
    return { x: start.x + (finish.x - start.x) * ratio, y: start.y + (finish.y - start.y) * ratio };
  };
  const showAt = async (id, edge, invalid = false) => {
    const p = await point(geometry(id));
    await mouse('mouseMoved', p);
    await wait(layer + '[data-table-tool-edge=' + JSON.stringify(edge) + ']' + (invalid ? '[data-table-tool-invalid]' : ':not([data-table-tool-invalid])'),
      'highlight the actual table boundary ' + edge);
    if (edge.split(':').length === 3) assert.ok(gap(p, await point(guide)) < 1.2);
    return p;
  };
  const ribbonAction = label => hit(label, '.document-ribbon ' + tool(label) + ':not(:disabled)');
  const checkpoint = async (before, test, label) => {
    const after = await until(async () => {
      const item = await current(1);
      return test(item) && item;
    }, label);
    await painted(1);
    assert.equal((await status()).cursor, before + 1);
    return after;
  };
  const tableGrid = item => [item.rows.length, item.columns.length, item.rows[0].cells[1].columnSpan];
  const replayGrid = async (before, after) => {
    await history('撤销');
    await painted(1);
    assert.deepEqual(tableGrid(await current(1)), tableGrid(before));
    await history('重做');
    await painted(1);
    assert.deepEqual(tableGrid(await current(1)), tableGrid(after));
  };

  const at = await cellPoint(prefix, 0, 4);
  await clickAt(at);
  await wait(cell(prefix, 0, 4) + '[aria-selected="true"]', 'select the authored Window side of the merged header');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'right', buttons: 2, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'right', clickCount: 1 });
  await wait('[role="menuitem"][aria-label="向上插入行"]', 'offer track insertion from the selected table cell');
  assert.equal(await evaluate(ui('[role="menuitem"][aria-label="向左插入列"]') + '.getAttribute("aria-disabled")'), null);
  await key('Escape', 27);
  await tab('表格工具');
  await ribbonAction('沿表格边界插入');
  await wait(layer + '[data-table-tool="insert"]', 'enter the table boundary insertion tool');
  let invalid = await showAt('v:1:2', 'column:2', true);
  assert.match(await evaluate(ui(readout) + '.textContent'), /此边界穿过合并单元格/u);
  assert.equal(await evaluate('getComputedStyle(' + ui(layer) + ').cursor'), 'not-allowed');
  const invalidGuide = await screenSegment(context, guide);
  const explicitSegment = await screenSegment(context, geometry('v:1:2'));
  assert.ok(Math.abs(invalidGuide[0].x - explicitSegment[0].x) < 1.2);
  const stroke = () => evaluate('getComputedStyle(' + ui(guide) + ').stroke');
  const darkGuide = await stroke();
  assert.equal(darkGuide, 'rgb(156, 53, 43)');
  await shot('pptx-088-merged-boundary-insertion-rejected');
  await switchDesktopTheme(context, '浅色', 'light');
  invalid = await showAt('v:1:2', 'column:2', true);
  const lightGuide = await stroke();
  assert.equal(lightGuide, 'rgb(166, 45, 38)');
  await shot('pptx-088-light-merged-boundary-insertion-rejected');
  await clickAt(invalid);
  assert.equal((await status()).cursor, firstCursor);
  assert.deepEqual(tableGrid(await current(1)), tableGrid(initial));

  const row = await showAt('h:1:4', 'row:1');
  assert.match(await evaluate(ui(readout) + '.textContent'), /在第 2 行上方插入/u);
  assert.equal(await evaluate('getComputedStyle(' + ui(layer) + ').cursor'), 'copy');
  const rowGuide = await screenSegment(context, guide);
  const rowSegment = await screenSegment(context, geometry('h:1:4'));
  assert.ok(Math.abs(rowGuide[0].y - rowSegment[0].y) < 1.2);
  await shot('pptx-088-insert-along-native-row');
  await clickAt(row);
  const addedRow = await checkpoint(firstCursor, shape => shape.rows.length === initial.rows.length + 1, 'insert one row at the chosen boundary');
  assert.equal(addedRow.rows[1].cells[4].text, '');
  assert.equal(addedRow.rows[2].cells[4].text, initial.rows[1].cells[4].text);
  await replayGrid(initial, addedRow);
  await wait(layer + '[data-table-tool="insert"]', 'keep the insertion tool on the same native table after undo and redo');

  const column = await showAt('v:0:4', 'column:4');
  assert.match(await evaluate(ui(readout) + '.textContent'), /在第 5 列前插入/u);
  await clickAt(column);
  const addedColumn = await checkpoint(firstCursor + 1, shape => shape.columns.length === initial.columns.length + 1,
    'insert one column at the selected authored grid line');
  assert.equal(addedColumn.rows[0].cells[1].columnSpan, initial.rows[0].cells[1].columnSpan);
  assert.equal(addedColumn.rows[0].cells[4].text, '');
  assert.equal(addedColumn.rows[0].cells[5].text, initial.rows[0].cells[4].text);
  await replayGrid(addedRow, addedColumn);
  await evaluate(ui(prefix) + '.focus({preventScroll:true})');
  await key('Escape', 27);
  await until(() => evaluate('!' + ui(layer) + ' && !' + ui(readout)), 'leave the insertion tool and clear its preview');
  const defaultEdge = await point(geometry('v:1:4'));
  const defaultCursor = await evaluate('getComputedStyle(document.elementFromPoint(' + defaultEdge.x + ',' + defaultEdge.y + ')).cursor');
  assert.equal(defaultCursor, 'col-resize');

  await tab('表格工具');
  await ribbonAction('绘制边框');
  await wait(layer + '[data-table-tool="border"]', 'enter the independent table border pen');
  const first = await showAt('v:0:4', 'column:4:0');
  assert.equal(await evaluate('getComputedStyle(' + ui(layer) + ').cursor'), 'crosshair');
  const second = await point(geometry('v:1:4'));
  const pointer = prefix + ' .office-slide-table-border-draft';
  await mouse('mousePressed', first);
  await mouse('mouseMoved', second);
  await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(pointer) + ').length === 2'), 'preview two exact border segments');
  assert.equal((await status()).cursor, firstCursor + 2);
  await cancel();
  await mouse('mouseReleased', second);
  await until(() => evaluate('!' + ui(layer) + ' && !' + ui(pointer)), 'Escape cancels the draft stroke and exits the border pen');
  assert.equal((await status()).cursor, firstCursor + 2);

  await ribbonAction('绘制边框');
  await wait(layer + '[data-table-tool="border"]', 're-enter the table border pen');
  await mouse('mouseMoved', first);
  await mouse('mousePressed', first);
  await mouse('mouseMoved', second);
  await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(pointer) + ').length === 2'), 'draw along the exterior of the merged header');
  await shot('pptx-088-canvas-border-pen-preview');
  await mouse('mouseReleased', second);
  const paintedLine = item => item.rows[0].cells[3].borders?.right;
  const borders = await checkpoint(firstCursor + 2, item => JSON.stringify(paintedLine(item)) !== JSON.stringify(paintedLine(addedColumn)),
    'commit both sides of two painted visual segments in one transaction');
  const nativeLine = paintedLine(borders);
  assert.equal(nativeLine.color.toUpperCase(), '#20373B');
  assert.equal(nativeLine.width, 1);
  assert.equal(borders.rows[0].cells[4].borders.left.color.toUpperCase(), nativeLine.color.toUpperCase());
  assert.equal(borders.rows[1].cells[3].borders.right.color.toUpperCase(), nativeLine.color.toUpperCase());
  assert.deepEqual(borders.rows[2].cells[3].borders, addedColumn.rows[2].cells[3].borders);
  await history('撤销');
  await painted(1);
  assert.deepEqual(paintedLine(await current(1)), paintedLine(addedColumn));
  await history('重做');
  await painted(1);
  assert.deepEqual(paintedLine(await current(1)), nativeLine);

  await saveDocument();
  const path = join(project, source);
  assertPackage(original, sourceParts(path), 1);
  const reopened = 'pptx-088-table-tracks-and-pen-reopened.pptx';
  copyFileSync(path, join(project, reopened));
  await reopenSavedOffice(source, surface);
  await edit();
  await selectPage(1);
  const saved = await current(1);
  assert.deepEqual(tableGrid(saved), tableGrid(borders));
  assert.equal(paintedLine(saved).color.toUpperCase(), nativeLine.color.toUpperCase());
  await present();
  const stageBorders = stage + ' [data-presentation-shape="6"]';
  await wait(stageBorders + ' [data-slide-table-border="v:0:4"]', 'render the saved border on the actual audience stage');
  assert.equal(await evaluate(ui(stageBorders + ' [data-slide-table-border="v:0:4"]') + '.getAttribute("stroke").toUpperCase()'),
    nativeLine.color.toUpperCase());
  assert.equal(await evaluate('Boolean(' + ui(stageBorders + ' .office-slide-table-tool') + ')'), false);
  await shot('pptx-088-reopened-grid-pen-in-show');
  if (savedChecklistSamples) {
    copyFileSync(join(project, reopened), join(savedChecklistSamples, reopened));
    writeFileSync(join(savedChecklistSamples, 'pptx-table-tools-proof.json'), JSON.stringify({
      original: tableGrid(initial), afterRow: tableGrid(addedRow), afterColumn: tableGrid(addedColumn), reopened: tableGrid(saved),
      nativeLine, invalidGuide, explicitSegment, rowGuide, rowSegment, ordinaryCursor: defaultCursor, darkGuide, lightGuide,
    }, null, 2));
  }
  passed('PPTX-088 PPTX-UI-036');
}
