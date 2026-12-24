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
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-objects');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const filename = 'pptx-43-native-contours-and-fills.pptx';
const textOf = bytes => new TextDecoder().decode(bytes);
const bytes = readFileSync(join(fixtures, filename));
const source = readOoxmlArchive(bytes);
const open = (name, content = readFileSync(join(fixtures, name))) => createPptxDocumentSession(join(fixtures, name), content);
const shape = (slide, id) => slide.elements.find(element => element.id === id);
const deck = open(filename, bytes);
const [drawing, text] = deck.ast().presentation.slides;
const profile = shape(drawing, '4');
const connector = shape(drawing, '8');
const group = shape(drawing, '10');
const textBox = shape(text, '5');
const [first, second] = textBox.textBody.paragraphs;

test('PPTX-P117 reads an ordinary editable shape with its own preset or freeform geometry', () => {
  assert.equal(profile.type, 'shape');
  assert.equal(profile.textBox, false);
  assert.equal(profile.name, 'Gate profile');
});
test('PPTX-P118 reads the connector and two authored connection site indices', () => {
  assert.equal(connector.type, 'connector');
  assert.deepEqual(connector.startConnection, { shapeId: '4', index: 0 });
  assert.deepEqual(connector.endConnection, { shapeId: '5', index: 1 });
});
test('PPTX-P122 recognizes explicitly declared text boxes', () => {
  assert.equal(textBox.type, 'shape');
  assert.equal(textBox.textBox, true);
});
test('PPTX-P123 resolves the shape-tree content part to its original InkML XML', () => {
  const part = text.elements.find(element => element.type === 'ink' && element.relationshipId === 'rIdGeometryInk');
  assert.ok(part);
  assert.equal(part.id, 'rIdGeometryInk');
  assert.equal(part.meta.nodeId, 'pptx:shape:257:rIdGeometryInk');
  assert.equal(part.relationshipId, 'rIdGeometryInk');
  assert.equal(part.partPath, 'ppt/ink/geometry-review.xml');
  assert.deepEqual(part.ink.traces[0].points, [{ x: 0, y: 0 }, { x: 8, y: 3 }, { x: 15, y: 9 }]);
  assert.match(textOf(source.get(part.partPath)), /<trace>0 0, 8 3, 15 9<\/trace>/u);
});
test('PPTX-P127 applies authored shape lock flags and rejects a prohibited resize', () => {
  assert.deepEqual(profile.locks, { noChangeShapeType: true, noResize: true });
  const session = open(filename, bytes);
  try {
    assert.throws(() => session.apply({ kind: 'presentation.setShapeTransform', slideId: drawing.id, shapeId: profile.id,
      bounds: { ...profile.bounds, width: profile.bounds.width + 1 } }), /noResize/u);
    assert.equal(session.state().dirty, false);
  } finally { session.close() }
});
test('PPTX-P131 preserves independent horizontal and vertical flips', () => {
  assert.equal(group.flipHorizontal, true);
  assert.equal(group.flipVertical, false);
  assert.equal(group.children[0].flipHorizontal, false);
  assert.equal(group.children[0].flipVertical, true);
  assert.equal(connector.flipVertical, true);
});
test('PPTX-P132 keeps separate group position and authored child coordinate views', () => {
  assert.deepEqual(group.bounds, { x: 960000, y: 5000000, width: 3500000, height: 800000 });
  assert.deepEqual(group.childBounds, { x: 180000, y: 210000, width: 2600000, height: 900000 });
  assert.deepEqual(group.children[0].childBounds, { x: 100000, y: 250000, width: 2600000, height: 750000 });
  assert.deepEqual(group.children[0].children[0].bounds, { x: 300000, y: 375000, width: 1900000, height: 470000 });
});
test('PPTX-P134 decodes original rounded shape and bent connector presets', () => {
  assert.equal(shape(drawing, '5').geometry.preset, 'roundRect');
  assert.equal(connector.geometry.preset, 'bentConnector3');
  assert.equal(connector.geometry.paths[0].d, 'M 0 0 L 1729000 0 L 1729000 1180000 L 2660000 1180000');
});
test('PPTX-P135 keeps custom moves, lines, Bezier segments, arcs and close instructions', () => {
  const [contour, arc] = profile.geometry.paths;
  assert.deepEqual(contour.commands.map(command => command.kind), ['moveTo','cubicBezTo','lnTo','quadBezTo','close']);
  assert.equal(contour.commands[3].points[0].x, 'bend');
  assert.deepEqual(arc.commands[1].arc, { wR: '11000', hR: '11000', stAng: '10800000', swAng: '10800000' });
  assert.match(contour.d, / C .* Q .* Z$/u);
  assert.match(arc.d, / A /u);
});
test('PPTX-P136 reads adjustment values and handle constraints', () => {
  assert.deepEqual(profile.geometry.adjustments, [{ name: 'adjX', formula: 'val 52000' }]);
  assert.deepEqual(profile.geometry.handles[0], {
    kind: 'xy', position: { x: 'adjX', y: '68000' }, limits: { gdRefX: 'adjX', minX: '20000', maxX: '80000' },
    x: 52000, y: 68000,
  });
  assert.deepEqual(connector.geometry.adjustments, [{ name: 'adj1', formula: 'val 65000' }]);
  assert.equal(connector.geometry.handles[0].x, 1729000);
});
test('PPTX-P137 reads authored connection sites and resolves their angle and position', () => {
  assert.deepEqual(profile.geometry.connections.map(site => [site.angle, site.degrees, site.x, site.y]),
    [['0',0,3430000,1020000],['10800000',180,0,1020000]]);
  assert.ok(shape(drawing, '5').geometry.connections.length >= 4);
});
test('PPTX-P138 resolves the authored text rectangle guide references', () => {
  assert.deepEqual(profile.geometry.textRectangle, { l: 'txL', t: 'txT', r: 'txR', b: 'txB' });
  assert.deepEqual(profile.geometry.textBounds, { left: 583100, top: 510000, right: 2812600, bottom: 1346400 });
});
test('PPTX-P140 reads the authored shape fill color', () => assert.equal(profile.fill.color, '#58A98C'));
test('PPTX-P141 reads independent gradient stops, direction and per-stop transparency', () => {
  const fill = shape(drawing, '5').fill;
  assert.equal(fill.kind, 'gradient');
  assert.equal(fill.angle, 45);
  assert.equal(fill.scaled, false);
  assert.deepEqual(fill.stops.map(stop => [stop.position, stop.color, stop.transparency]), [
    [0,'#1F7188',undefined],[45,'#65BCAD',35],[100,'#CCD6A6',undefined],
  ]);
});
test('PPTX-P142 reads the pattern preset and the independent foreground and background', () => {
  const fill = shape(drawing, '6').fill;
  assert.equal(fill.preset, 'diagCross');
  assert.equal(fill.foreground.color, '#A24528');
  assert.equal(fill.background.color, '#FBE5B1');
});
test('PPTX-P143 resolves an embedded picture fill independent of the shape outline', () => {
  const fill = shape(drawing, '14').fill;
  assert.equal(fill.mode, 'stretch');
  assert.equal(fill.resourceId, 'ppt/media/geometry-texture.png');
  assert.ok(deck.preview().resources[fill.resourceId]);
});
test('PPTX-P144 reads native tiling parameters separately from the shared picture bytes', () => {
  const fill = shape(drawing, '15').fill;
  assert.equal(fill.mode, 'tile');
  assert.equal(fill.resourceId, shape(drawing,'14').fill.resourceId);
  assert.equal(fill.dpi, 96);
  assert.deepEqual(fill.tile, { scaleX: 8, scaleY: 8, offsetX: 0, offsetY: 0, alignment: 'tl' });
});
test('PPTX-P145 retains explicit group fill on the nested drawing', () => {
  assert.equal(group.fill.color, '#345C69');
  assert.deepEqual(group.children[0].children[0].fill, { kind: 'group' });
});
test('PPTX-P146 reads original stroke color and point width', () => {
  assert.equal(profile.line.color, '#133C4E');
  assert.equal(profile.line.width, 3);
  assert.equal(connector.line.width, 4);
});
test('PPTX-P147 distinguishes native preset and custom dash lengths', () => {
  assert.equal(profile.line.dash, 'dashDot');
  assert.deepEqual(connector.line.dashPattern, [{ dash: 300, gap: 100 }]);
});
test('PPTX-P148 reads independent line head and tail sizes and types', () => {
  assert.deepEqual(connector.line.headEnd, { type: 'oval', width: 'sm', length: 'sm' });
  assert.deepEqual(connector.line.tailEnd, { type: 'triangle', width: 'lg', length: 'lg' });
});
test('PPTX-P149 reads the native join, cap, miter limit and alignment', () => {
  assert.equal(profile.line.join, 'bevel');
  assert.equal(profile.line.cap, 'rnd');
  assert.equal(connector.line.miterLimit, 800);
  assert.equal(connector.line.alignment, 'ctr');
});
test('PPTX-P150 reads shadow radius, distance, direction and opacity', () => {
  const [effect] = shape(drawing, "17").effects;
  assert.equal(effect.type, 'outerShdw');
  assert.ok(Math.abs(effect.radius - 66000/12700) < .001);
  assert.ok(Math.abs(effect.distance - 49000/12700) < .001);
  assert.equal(effect.direction, 45);
  assert.equal(effect.transparency, 57);
});
test('PPTX-P151 reads glow radius and color', () =>
  assert.deepEqual(shape(text, '6').effects, [{ type: 'glow', radius: 8, color: '#CFB87A' }]));
test('PPTX-P152 reads reflection endpoints, direction and signed scale', () => {
  const [effect] = shape(text, '7').effects;
  assert.equal(effect.type, 'reflection');
  assert.equal(effect.radius, 3);
  assert.equal(effect.startOpacity, 38);
  assert.equal(effect.fadeDirection, 90);
  assert.equal(effect.scaleY, -100);
});
test('PPTX-P153 reads a native soft-edge radius', () =>
  assert.deepEqual(shape(text, '8').effects, [{ type: 'softEdge', radius: 9 }]));
test('PPTX-P154 reads the general blur radius and grow flag', () =>
  assert.deepEqual(shape(text, '9').effects, [{ type: 'blur', radius: 6, grow: true }]));
test('PPTX-P155 reads shape fill alpha as transparency without applying it to text', () => {
  assert.equal(profile.fill.transparency, 24);
  assert.equal(profile.textBody.paragraphs[0].runs[0].transparency, undefined);
});
test('PPTX-P158 preserves the authored paragraph order', () => {
  assert.match(first.text, /^Field check Reference$/u);
  assert.match(second.text, /^Record date December 3, 2026 on slide 2$/u);
});
test('PPTX-P159 retains the separate original runs and their format boundaries', () => {
  assert.deepEqual(first.runs.map(run => [run.text, run.fontSize, run.bold]),
    [['Field check',21,true],[' Reference',17,undefined]]);
});
test('PPTX-P160 reads the distinct Latin, East Asian and complex-script font roles and point size', () => {
  assert.deepEqual(first.runs[0].fontRoles, { latin: 'Aptos', eastAsian: 'Yu Gothic', complexScript: 'Arial' });
  assert.equal(first.runs[0].fontSize, 21);
});
test('PPTX-P161 distinguishes character spacing and all three paragraph spacings', () => {
  assert.equal(first.runs[0].spacing, 1.2);
  assert.deepEqual(first.lineSpacing, { kind: 'percent', value: 130 });
  assert.deepEqual(first.spaceBefore, { kind: 'points', value: 9 });
  assert.deepEqual(first.spaceAfter, { kind: 'points', value: 6 });
});
test('PPTX-P162 reads explicit starting numbers and independent native bullets', () => {
  assert.equal(first.bullet.explicitStart, 3);
  assert.equal(first.bullet.type, 'arabicPeriod');
  assert.equal(second.bullet.character, '•');
});
test('PPTX-P163 reads authored tab alignment and defaults inherited from the text list style', () => {
  assert.equal(first.defaultTabSize, 30);
  assert.deepEqual(first.tabStops, [{ position: 35, alignment: 'left' },{ position: 72, alignment: 'right' }]);
  assert.deepEqual(second.tabStops, [{ position: 35, alignment: 'left' }]);
});
test('PPTX-P164 reads vertical centering', () => assert.equal(textBox.textBody.properties.anchor, 'middle'));
test('PPTX-P165 reads all four explicit, unequal text box insets', () => {
  const layout = textBox.textBody.properties;
  assert.deepEqual([layout.leftInset, layout.topInset, layout.rightInset, layout.bottomInset], [18.5,9.8,13.6,5.4]);
});
test('PPTX-P167 reads the exact normal autofit percentage and spacing reduction', () => {
  const layout = textBox.textBody.properties;
  assert.equal(layout.overflow, 'text-autofit');
  assert.equal(layout.fontScale, 90);
  assert.equal(layout.lineSpaceReduction, 5);
});
test('PPTX-P169 identifies date and slide number fields as indivisible native runs', () => {
  assert.deepEqual(second.runs.filter(run => run.fieldType).map(run => [run.fieldType, run.fieldId, run.text]), [
    ['datetime1','{EF0E7EF2-8D99-4C0E-B5FC-379DC78982DD}','December 3, 2026'],
    ['slidenum','{B9446AC5-B7C2-4F4C-9B9D-741790C87468}','2'],
  ]);
});
test('PPTX-P170 resolves text hyperlinks independently of shape actions', () => {
  assert.equal(first.runs[1].hyperlink.target, 'https://example.org/inspection-reference');
  assert.equal(first.runs[1].hyperlink.kind, 'external');
  assert.equal(textBox.clickAction, undefined);
});

test('PPTX-E176 PPTX-E177 PPTX-E179 PPTX-E180 saves shape paints and stroke through the native AST', () => {
  const session = open(filename, bytes);
  const target = (id, properties) => session.apply({
    kind: 'presentation.setShapeStyle', slideId: drawing.id, shapeId: id, ...properties,
  });
  try {
    assert.equal(target('14', { fill: { color: '#2E8490', transparency: 25 } }).changed, true);
    assert.equal(target('5', { fill: { kind: 'gradient', angle: 115, scaled: false, stops: [
      { position: 0, color: '#123456' }, { position: 45, color: '#65BCAD', transparency: 35 }, { position: 100, color: '#91E6B6' },
    ] } }).changed, true);
    assert.equal(target('6', { fill: { kind: 'pattern', preset: 'ltUpDiag', foreground: { color: '#603384' }, background: { color: '#FFF2ED' } } }).changed, true);
    assert.equal(target('4', { line: { color: '#3E5DA5', width: 5 } }).changed, true);
    const written = session.serialize();
    const saved = readOoxmlArchive(written);
    for (const [part,content] of source) {
      if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(saved.get(part), content, part);
    }
    const xml = textOf(saved.get('ppt/slides/slide1.xml'));
    assert.match(xml, /<a:lin ang="6900000" scaled="0"\s*\/>/u);
    assert.match(xml, /<a:pattFill prst="ltUpDiag">/u);
    assert.match(xml, /<a:ln w="63500" cap="rnd">.*?<a:prstDash val="dashDot"\s*\/>\s*<a:bevel\s*\/>/su);
    const reopened = open(filename, written);
    try {
      const [after, other] = reopened.ast().presentation.slides;
      assert.deepEqual(shape(after,'4').geometry, profile.geometry);
      assert.equal(shape(after,'4').line.color, '#3E5DA5');
      assert.equal(shape(after,'4').line.join, 'bevel');
      assert.equal(shape(after,'5').fill.angle, 115);
      assert.equal(shape(after,'5').fill.stops[1].transparency, 35);
      assert.equal(shape(after,'6').fill.background.color, '#FFF2ED');
      assert.deepEqual(shape(after,'14').fill, { kind: 'solid', color: '#2E8490', transparency: 25 });
      assert.equal(shape(other,'5').textBody.paragraphs[1].runs[1].fieldType, 'datetime1');
      assert.equal(reopened.state().dirty, false);
    } finally { reopened.close() }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-43-contours-and-fills-native-reopened.pptx'), written);
  } finally { session.close() }
});

const tableName = 'pptx-44-native-table-conflicting-borders.pptx';
const tableSession = open(tableName);
const tableDeck = tableSession.ast().presentation;
const tableSlide = tableDeck.slides[0];
const table = shape(tableSlide, '6');
test('PPTX-P178 reads unequal native row and column tracks in source order', () => {
  assert.deepEqual(table.columns.map(column => column.width), [1238250,2085975,1381125,1381125,1533525]);
  assert.deepEqual(table.rows.map(row => row.height), [485775,666750,638175,619125,657225]);
});
test('PPTX-P179 distinguishes the merged origin and both covered cell directions', () => {
  const origin = table.rows[1].cells[1];
  assert.deepEqual([origin.rowSpan,origin.columnSpan,origin.text], [2,2,'Pressure isolated']);
  assert.equal(table.rows[1].cells[2].horizontalMerge, true);
  assert.equal(table.rows[2].cells[1].verticalMerge, true);
  assert.equal(table.rows[2].cells[2].horizontalMerge, true);
  assert.equal(table.rows[2].cells[2].verticalMerge, true);
});
test('PPTX-P180 resolves independent default, header and banded style regions', () => {
  const style = tableDeck.tableStyles.themes.default[table.styleId];
  assert.deepEqual(Object.keys(style), ['wholeTbl','band1H','band2H','firstRow']);
  assert.equal(table.firstRow, true);
  assert.equal(table.bandedRows, true);
  assert.equal(style.firstRow.fill.scheme, 'accent1');
  assert.equal(style.band1H.fill.scheme, 'accent6');
});
test('PPTX-P181 retains both direct solid and pattern table-cell fills', () => {
  const table2 = shape(tableDeck.slides[1], '6');
  const table3 = shape(tableDeck.slides[2], '6');
  assert.deepEqual(table2.rows[2].cells[3].fill, { kind: 'solid', color: '#F6DCAB' });
  assert.equal(table3.rows[3].cells[2].fill.kind, 'pattern');
  assert.equal(table3.rows[3].cells[2].fill.preset, 'pct20');
});
test('PPTX-P182 preserves both conflicting cell edges through native save and reopen', () => {
  const before = [table.rows[3].cells[0].borders.right, table.rows[3].cells[1].borders.left];
  assert.deepEqual(before.map(line => [line.color,line.width,line.cap,line.dash]), [
    ['#C46C42',1,'flat','dash'], ['#256A91',3,'rnd','solid'],
  ]);
  const editCell = table.rows[3].cells[0];
  const change = tableSession.apply({ kind: 'presentation.setTableCellText', slideId: tableSlide.id,
    shapeId: table.id, cellId: editCell.id, paragraphs: [{ runs: [{ text: 'V-33 verified' }] }] });
  assert.equal(change.changed, true);
  const written = tableSession.serialize();
  const reopened = open(tableName, written);
  try {
    const current = shape(reopened.ast().presentation.slides[0], table.id);
    assert.equal(current.rows[3].cells[0].text, 'V-33 verified');
    assert.deepEqual([current.rows[3].cells[0].borders.right, current.rows[3].cells[1].borders.left], before);
  } finally { reopened.close() }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-44-table-borders-native-reopened.pptx'), written);
});
