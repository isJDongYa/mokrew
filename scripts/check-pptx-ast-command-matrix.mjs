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
import { tree } from './document-check.mjs';
import './pptx-ast-guard.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readdirSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const { createPptxDocumentSession: open } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const fixture = n => open(n + '.pptx', readFileSync(join(fixtures,
  readdirSync(fixtures).find(file => file.startsWith('pptx-' + n + '-') && file.endsWith('.pptx')))));
const deck = session => session.ast().presentation;
const shape = (session, id, page = 0) => deck(session).slides[page].elements.find(e => e.id === id);
const view = (session, selector) => session.preview({ view: 'pptx-agent-ast', selector }).pptx;
function edit(d, suffix, input) {
  const revision = d.state().revision;
  const prior = d.ast();
  const cmd = { kind: 'presentation.' + suffix, ...input };
  let result;
  try { result = d.apply(cmd, { baseRevision: revision }); }
  catch (error) { throw new Error(suffix + ' failed ' + error.message, { cause: error }); }
  assert.equal(result.changed, true, suffix);
  const current = d.ast();
  assert.equal(current.source, prior.source);
  assert.notEqual(current, prior);
  assert.throws(() => d.apply(cmd, { baseRevision: revision }), /stale/u);
  assert.equal(d.ast(), current);
  d.undo();
  assert.equal(d.ast(), prior);
  d.redo();
  assert.equal(d.ast(), current);
  return result;
}
function verify(d, project) {
  const expected = project(d);
  const cold = open('compiled.pptx', d.serialize());
  assert.deepEqual(project(cold), expected);
  cold.close();
  d.close();
}
const first = { slideId: '256' };
const table = { ...first, shapeId: '5' };
const cell = { ...table, cellId: '5:cell:1:0' };
const chars = (expected, text) => [{ paragraphIndex: 0, runIndex: 0, expected, text }];
const grid = d => {
  const t = shape(d, '5');
  return [t.columns.map(c => c.width), t.rows.map(r => [r.height, ...r.cells.map(c => [c.text, c.rowSpan, c.columnSpan])])];
};

test('Table structure | resize, distribute, insert and delete in the same native grid', () => {
  const d = fixture('07');
  edit(d, 'setTableRowHeight', { ...table, rowId: '5:row:1', height: 600000 });
  edit(d, 'setTableColumnWidth', { ...table, columnId: '5:column:0', width: 2270000 });
  edit(d, 'distributeTableRows', { ...table, startId: '5:row:0', endId: '5:row:2' });
  edit(d, 'distributeTableColumns', { ...table, startId: '5:column:0', endId: '5:column:2' });
  edit(d, 'setTableTrackSizes', { ...table, widths: [2200000, 2300000, 1800000, 2400000] });
  edit(d, 'insertTableRow', { ...table, referenceRowId: '5:row:1', position: 'after' });
  edit(d, 'insertTableColumn', { ...table, referenceColumnId: '5:column:0', position: 'after' });
  assert.equal(shape(d, '5').rows[1].cells[2].text, '42');
  edit(d, 'deleteTableRow', { ...table, rowId: '5:row:2' });
  edit(d, 'deleteTableColumn', { ...table, columnId: '5:column:1' });
  assert.equal(shape(d, '5').rows[1].cells[1].text, '42');
  verify(d, grid);
});

test('Table text | range, runs, direct overrides and merged ownership', () => {
  const d = fixture('07');
  edit(d, 'setTableCellCharacters', { ...cell, replacements: chars('North Pier', 'Main Pier') });
  edit(d, 'pasteTableRange', { ...table, startCellId: '5:cell:2:1', values: [['31', '32']] });
  edit(d, 'setTableCellStyle', { ...cell, marginLeft: 114300 });
  edit(d, 'setTableCellPaint', { ...cell, fill: { color: '#447799' } });
  edit(d, 'clearTableDirectStyle', table);
  edit(d, 'setTableStyle', { ...table, bandedRows: true });
  edit(d, 'mergeTableCells', { ...table, startCellId: cell.cellId, endCellId: '5:cell:1:1' });
  const read = (s, cellId) => view(s, { scope: 'table', ...table, cellId }).cell;
  const summary = s => {
    const owner = read(s, cell.cellId), covered = read(s, '5:cell:1:1');
    assert.equal(owner.text, 'Main Pier\n42');
    assert.equal(covered.ownerCellId, owner.id);
    assert.equal(covered.text, undefined);
    assert.equal(view(s, { scope: 'text', ...cell, paragraph: 1 }).text, '42');
    return [grid(s), owner.rowId, owner.columnId, shape(s, '5').bandedRows];
  };
  verify(d, summary);
});

test('Text | use absolute AST offsets across linked runs and break tokens', () => {
  const d = fixture('13');
  const target = { ...first, shapeId: '3' };
  const selection = { scope: 'text', ...target, range: { start: 21, end: 32 } };
  const selected = view(d, selection);
  assert.equal(selected.offsets.unit, 'utf16');
  assert.equal(selected.text, 'Calibration');
  assert.equal(selected.runs.items[0].range.start, 21);
  const linked = view(d, { ...selection, range: { start: 7, end: 18 } }).runs.items;
  assert.equal(linked.length, 2);
  const link = linked[1].hyperlink.target;
  edit(d, 'replaceTextMatch', { ...target, paragraph: 0, offset: 21, length: 11, search: 'Calibration', replacement: 'Review' });
  edit(d, 'setShapeTextCharacters', { ...target, replacements: chars('Before ', 'Check ') });
  edit(d, 'clearTextFormatting', { ...target, range: { start: 6, end: 10 } });
  edit(d, 'insertTextToken', { ...target, token: { kind: 'symbol', text: '★' }, range: { start: 0, end: 0 } });
  verify(d, s => {
    const p = view(s, { scope: 'text', ...target, paragraph: 0 });
    assert.match(p.text, /^★Check Calibration \/ Review after/u);
    assert.equal(p.runs.items.find(r => r.hyperlink)?.hyperlink.target, link);
    return p.text;
  });
});

test('Successive drawing edits share only unchanged immutable write sets', () => {
  const d = fixture('02');
  const target = { ...first, shapeId: '3' };
  edit(d, 'setShapeName', { ...target, name: 'Panel A' });
  const a = d.ast();
  const written = a.dirtyNodeIds.find(id => id.endsWith(':3'));
  assert.ok(written);
  assert.ok(Object.isFrozen(a.dirtyNodeIds) && Object.isFrozen(a.dirtyFields[written]));
  edit(d, 'setShapeName', { ...target, name: 'Panel B' });
  const b = d.ast();
  assert.strictEqual(b.dirtyNodeIds, a.dirtyNodeIds);
  assert.strictEqual(b.dirtyFields, a.dirtyFields);
  edit(d, 'setShapeHidden', { ...target, hidden: true });
  const c = d.ast();
  assert.notStrictEqual(c.dirtyFields, b.dirtyFields);
  assert.strictEqual(c.dirtyNodeIds, b.dirtyNodeIds);
  assert.deepEqual(b.dirtyFields[written], ['name']);
  assert.deepEqual(c.dirtyFields[written], ['name', 'hidden']);
  edit(d, 'setSlideHidden', { ...first, hidden: true });
  assert.notStrictEqual(d.ast().dirtyNodeIds, c.dirtyNodeIds);
  assert.equal(d.ast().dirtyNodeIds.length, c.dirtyNodeIds.length + 1);
  verify(d, s => [shape(s, '3').name, shape(s, '3').hidden, deck(s).slides[0].hidden]);
});

test('Drawing properties | direct edits retain batch rollback, permissions, history and serialization', () => {
  const d = fixture('02');
  const before = d.ast();
  const target = { ...first, shapeId: '3' };
  const rename = { kind: 'presentation.setShapeName', ...target, name: 'Panel A' };
  const locked = { kind: 'presentation.setShapeLocks', ...target, locks: { noSelect: true } };
  for (const commands of [
    [rename, { kind: 'presentation.setSlideHidden', ...first, hidden: 1 }],
    [rename, { kind: 'presentation.setShapesHidden', ...first, hidden: true, shapeIds: ['4', '4'] }],
    [locked, rename],
  ]) {
    assert.throws(() => d.apply({ kind: 'document.batch', commands }, { baseRevision: 0 }));
    assert.strictEqual(d.ast(), before);
    assert.equal(d.state().revision, 0);
    assert.equal(d.state().dirty, false);
    assert.equal(d.retainedState().history, 0);
  }
  edit(d, 'setShapeName', { ...target, name: rename.name });
  const renamed = d.ast();
  assert.equal(d.apply(rename).changed, false);
  assert.strictEqual(d.ast(), renamed);
  edit(d, 'setShapeDecorative', { ...target, decorative: true });
  edit(d, 'setShapeHidden', { ...target, hidden: true });
  edit(d, 'setShapesHidden', { ...first, shapeIds: ['4', '5'], hidden: true });
  edit(d, 'setSlideMasterShapes', { ...first, showMasterShapes: false });
  edit(d, 'setSlideHidden', { ...first, hidden: true });
  edit(d, 'setShapeLocks', { ...target, locks: locked.locks });
  assert.throws(() => d.apply({ ...rename, name: 'Panel B' }));
  const project = s => [shape(s, '3').name, shape(s, '3').decorative, shape(s, '3').locks?.noSelect,
    ...['3', '4', '5'].map(id => shape(s, id).hidden), deck(s).slides[0].showMasterShapes, deck(s).slides[0].hidden];
  assert.deepEqual(project(d), ['Panel A', true, true, true, true, true, false, true]);
  verify(d, project);
});

test('Drawings | transforms, visibility and locks', () => {
  const d = fixture('02');
  const selection = { ...first, shapeIds: ['3', '4', '5'] };
  edit(d, 'nudgeShapes', { ...selection, dx: 5000, dy: -2000 });
  edit(d, 'translateShapes', { ...selection, deltaX: 12000, deltaY: 3600 });
  edit(d, 'scaleShapes', { ...selection, bounds: { x: 240000, y: 990000, width: 6700000, height: 3600000 } });
  edit(d, 'rotateShapes', { ...selection, deltaDegrees: 12 });
  edit(d, 'alignShapes', { ...selection, alignment: 'top' });
  edit(d, 'distributeShapes', { ...selection, direction: 'horizontal' });
  edit(d, 'setShapeHidden', { ...first, shapeId: '3', hidden: true });
  edit(d, 'setShapesHidden', { ...selection, hidden: true });
  edit(d, 'setShapeLocks', { ...first, shapeId: '4', locks: { noMove: true } });
  verify(d, s => selection.shapeIds.map(id => {
    const item = shape(s, id);
    return [item.bounds, item.rotation, item.hidden, item.locks?.noMove];
  }));
});

test('Show order | move slides, custom show membership and sections', () => {
  const d = fixture('07');
  edit(d, 'moveSlides', { slideIds: ['257', '258'], position: 0 });
  edit(d, 'addCustomShow', { name: 'Review', slideIds: ['256', '258'] });
  const customShowId = deck(d).customShows[0].id;
  edit(d, 'updateCustomShow', { customShowId, name: 'Main' });
  assert.equal(deck(d).customShows[0].name, 'Main');
  edit(d, 'deleteCustomShow', { customShowId });
  verify(d, s => [deck(s).customShows, deck(s).slides.map(x => x.id)]);
  const sections = fixture('15');
  edit(sections, 'deleteSection', { sectionId: deck(sections).sections.at(-1).id });
  verify(sections, s => deck(s).sections.map(({ id, slideIds }) => [id, slideIds]));
});

test('Chart | native title updates alongside the data cache', () => {
  const d = fixture('31');
  edit(d, 'setChartTitle', { slideId: '257', shapeId: '6', text: 'Native data' });
  verify(d, s => shape(s, '6', 1).title);
});

test('Comments | author edits survive saving and a new AST', () => {
  const d = fixture('52');
  edit(d, 'updateCommentAuthor', { authorId: '0', name: 'Reviewer', initials: 'RV' });
  verify(d, s => deck(s).commentAuthors.map(a => [a.id, a.name, a.initials]));
});

test('Geometry | edit an authored curve', () => {
  const d = fixture('43');
  edit(d, 'editShapePath', { ...first, shapeId: '4', action: 'move', path: 0, step: 1, point: 0, x: 2000, y: 1000 });
  verify(d, s => shape(s, '4').geometry.source.paths[0].commands[1]);
});

test('Diagram | remove one node while preserving its siblings', () => {
  const d = fixture('67');
  const nodeId = shape(d, '31').diagram.semanticOrder.at(-1);
  edit(d, 'deleteDiagramNode', { ...first, shapeId: '31', nodeId });
  verify(d, s => shape(s, '31').diagram.semanticOrder);
});

test('Media | bookmarks, picture size restoration and fill mode', () => {
  const d = fixture('55');
  edit(d, 'setMediaBookmarks', { ...first, shapeId: '90', bookmarks: [{ name: 'Start', timeMs: 800 }] });
  verify(d, s => shape(s, '90').mediaBookmarks);
  const pic = fixture('23');
  edit(pic, 'setImageFillMode', { ...first, shapeId: '5', fillMode: 'tile' });
  const locked = pic.ast();
  assert.throws(() => pic.apply({ kind: 'presentation.restoreImageSize', ...first, shapeId: '6' }), /noChangeAspect/u);
  assert.equal(pic.ast(), locked);
  edit(pic, 'setShapeLocks', { ...first, shapeId: '6', locks: { noChangeAspect: false } });
  edit(pic, 'restoreImageSize', { ...first, shapeId: '6' });
  verify(pic, s => [shape(s, '5').fillMode, shape(s, '6').bounds]);
});

test('Vector | verify source and painted hashes, then isolate one instance of a shared SVG', () => {
  const d = fixture('26');
  const icon = shape(d, '6');
  const resourceId = icon.pictureSources.vector.resourceId;
  const prior = d.readPreviewResource(resourceId).bytes;
  const sourceHash = createHash('sha256').update(prior).digest('hex');
  const source = { ...first, shapeId: '6', resourceId, sourceHash,
    paint: { channel: 'fill', color: '#224466' }, targets: [15] };
  const prepared = d.preview({ view: 'svg-paint', ...source });
  // Exercise the native SVG transaction using the fixture's compatible PNG;
  // producing a matching raster preview is the responsibility of the UI.
  const dataBase64 = d.readPreviewResource(icon.resourceId).bytes.toString('base64');
  const input = { ...source, paintedHash: prepared.hash, mimeType: 'image/png', dataBase64 };
  assert.throws(() => d.apply({ kind: 'presentation.setSvgPaint', ...input, sourceHash: 'stale' }), /changed/u);
  edit(d, 'setSvgPaint', input);
  verify(d, s => {
    const path = shape(s, '6').pictureSources.vector.resourceId;
    assert.notEqual(path, resourceId);
    assert.equal(shape(s, '9').pictureSources.vector.resourceId, resourceId);
    assert.deepEqual(s.readPreviewResource(resourceId).bytes, prior);
    assert.equal(s.readPreviewResource(path).bytes.toString('base64'), prepared.svgBase64);
    return path;
  });
});

test('55 | Authored timing, effective duration and auto-advance are independent', () => {
  const d = fixture('55');
  const timing = (s, page) => view(s, { scope: 'timing', page });
  assert.equal(timing(d, 1).transition.durationMs, undefined);
  assert.equal(timing(d, 1).effectiveDurationMs, 750);
  assert.equal(timing(d, 2).transition.advanceAfterMs, 3500);
  edit(d, 'setSlideTransition', { ...first, transition: { durationMs: 1200 }, patch: true });
  verify(d, s => {
    assert.equal(timing(s, 1).effectiveDurationMs, 1200);
    assert.equal(timing(s, 2).transition.advanceAfterMs, 3500);
    return [timing(s, 1).transition, timing(s, 2).transition];
  });
});

test('Import | re-use a donor hyperlink from the current AST before the first export', () => {
  const d = fixture('07');
  const donor = fixture('13');
  edit(d, 'importSlides', { dataBase64: donor.serialize().toString('base64'), slideNumbers: [1], theme: 'source', position: 0 });
  const page = deck(d).slides[0];
  const hyperlink = shape(d, '3').textBody.paragraphs[0].runs[2].hyperlink;
  assert.notEqual(page.partPath, deck(donor).slides[0].partPath);
  edit(d, 'setShapeText', { slideId: page.id, shapeId: '3', paragraphs: [{ runs: [{ text: 'Imported', hyperlink }] }] });
  verify(d, s => {
    const frame = shape(s, '3');
    assert.equal(frame.text, 'Imported');
    assert.equal(frame.textBody.paragraphs[0].runs[0].hyperlink.target, hyperlink.target);
    return deck(s).slides.map(p => [p.id, p.partPath]);
  });
});

test('IN-07 range links and object actions are independent in the editor and agent AST', () => {
  const d = fixture('07');
  const target = { ...first, shapeId: '2' };
  const range = { start: 9, end: 16 };
  const hyperlink = { kind: 'external', target: 'https://example.com/station' };
  const action = { kind: 'external', target: 'https://example.org/slide' };
  edit(d, 'setTextHyperlink', { ...target, range, hyperlink });
  edit(d, 'setShapeAction', { ...target, action });
  const read = s => view(s, { scope: 'text', ...target, paragraph: 0 }).runs.items;
  const project = s => [shape(s, '2').clickAction.target, read(s).map(r => [r.text, r.hyperlink?.target])];
  assert.deepEqual(project(d), [action.target, [['Editable ', undefined], ['station', hyperlink.target], [' table', undefined]]]);
  const check = open('station.pptx', d.serialize());
  assert.deepEqual(project(check), project(d));
  check.close();
  const before = d.ast();
  assert.throws(() => d.apply({ kind: 'presentation.setTextHyperlink', ...target, range,
    hyperlink: { kind: 'external', target: 'javascript:alert(1)' } }));
  assert.equal(d.ast(), before);
  edit(d, 'setTextHyperlink', { ...target, range, hyperlink: null });
  assert.ok(read(d).every(run => !run.hyperlink));
  verify(d, project);
});

test('DS-07 master graphics can be hidden on one slide independently of backgrounds and slide content', () => {
  const d = fixture('54');
  const snapshot = s => deck(s).slides.map(page => [page.showMasterShapes,
    page.inheritedElements.filter(e => e.inheritedFrom === 'master').map(e => e.id), page.background?.fill?.color,
    page.elements.map(e => e.id)]);
  const before = snapshot(d);
  assert.ok(before[0][1].length);
  edit(d, 'setSlideMasterShapes', { ...first, showMasterShapes: false });
  const after = snapshot(d);
  assert.deepEqual(after, [[false, [], ...before[0].slice(2)], ...before.slice(1)]);
  verify(d, snapshot);
});

test('DS-05 unify presentation typefaces while retaining theme role references', () => {
  const d = fixture('54');
  const names = s => [...new Set(s.ast().authoredTypefaces)].sort();
  const references = names(d).filter(name => name.startsWith('+'));
  assert.ok(names(d).length > references.length + 1);
  edit(d, 'replacePresentationFonts', { all: true, to: 'Verdana' });
  assert.deepEqual(names(d).filter(name => name.startsWith('+')), references);
  assert.ok(names(d).includes('Verdana'));
  verify(d, names);
});

test('CH-03 and CH-05 point formatting round-trips without changing the sibling series or column conversion data', async () => {
  const d = fixture('07');
  const target = { slideId: '257', shapeId: '5' };
  const chart = s => shape(s, '5', 1);
  const before = chart(d);
  const data = s => chart(s).series.map(({ name, categories, values }) => [name, categories, values]);
  const point = { ...target, seriesIndex: 1, pointIndex: 0 };
  assert.ok(before.canChangeChartType);
  edit(d, 'setChartElementFill', { ...point, color: '#ba1478' });
  assert.deepEqual(chart(d).chartAppearance.series[1].pointColors, { 0: '#BA1478' });
  const marked = open('colored.pptx', d.serialize());
  assert.deepEqual(chart(marked).chartAppearance.series, chart(d).chartAppearance.series);
  assert.equal((await marked.validateSchema({ part: before.partPath })).issueCount, 0);
  marked.close();
  edit(d, 'setChartElementFill', { ...point, color: null });
  assert.deepEqual(chart(d).chartAppearance.series, before.chartAppearance.series);
  edit(d, 'setChartType', { ...target, chartType: 'line' });
  assert.equal(chart(d).chartType, 'line');
  assert.deepEqual(chart(d).series, before.series);
  assert.deepEqual(chart(d).chartAppearance.legend, before.chartAppearance.legend);
  const validation = await d.validateSchema({ part: before.partPath });
  assert.equal(validation.issueCount, 0, JSON.stringify(validation.issues));
  verify(d, s => [chart(s).chartType, chart(s).chartAppearance.legend, data(s)]);
});
