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
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-diagram-style');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const name = 'pptx-67-smartart-native-layout-palette-style.pptx';
const fixture = join(fixtures, name);
const original = readFileSync(fixture);
const open = input => createPptxDocumentSession(fixture, input);
const source = session => session.ast().presentation.slides[0].elements.find(shape => shape.id === '31').diagram;
const cards = diagram => diagram.drawing.filter(shape => shape.text);
const command = (session, kind, extra) => session.apply({ kind: 'presentation.' + kind, slideId: '256', shapeId: '31', ...extra });
const xml = (parts, key) => Buffer.from(parts['ppt/diagrams/' + key + '1.xml']).toString();

test('PPTX-E217 transposes native SmartArt layout rules, geometry and arrows while preserving logical nodes', () => {
  const native = open(original);
  let bytes;
  const previous = source(native);
  const originalSource = native.ast().source;
  try {
    assert.equal(previous.appearance.layout, 'horizontal');
    assert.equal(new Set(cards(previous).map(shape => shape.bounds.y)).size, 1);
    assert.equal(command(native, 'setDiagramLayout', { layout: 'vertical' }).changed, true);
    assert.equal(command(native, 'setDiagramLayout', { layout: 'vertical' }).changed, false);
    const vertical = source(native);
    assert.deepEqual(vertical.labels, previous.labels);
    assert.deepEqual(vertical.connections, previous.connections);
    assert.equal(vertical.appearance.layout, 'vertical');
    assert.strictEqual(native.ast().source,originalSource);
    assert.deepEqual(native.preview({ view:'pptx-agent-ast',selector:{scope:'diagram',page:1,shapeId:'31',limit:1} })
      .pptx.appearance,vertical.appearance);
    assert.ok(vertical.drawing.some(shape => shape.geometry?.preset === 'downArrow'));
    assert.equal(new Set(cards(vertical).map(shape => shape.bounds.x)).size, 1);
    assert.equal(new Set(cards(vertical).map(shape => shape.bounds.y)).size, 3);
    bytes = native.serialize();
  } finally { native.close(); }
  const after = unzipSync(bytes);
  assert.match(xml(after, 'layout'), /<dgm:param type="linDir" val="fromT"/u);
  assert.match(xml(after, 'layout'), /<dgm:param type="linDir" val="fromB"/u);
  assert.match(xml(after, 'data'), /loTypeId="urn:mokrew:drawingml:layout\/vertical-process\/1"/u);
  const reopened = open(bytes);
  try {
    assert.equal(source(reopened).appearance.layout, 'vertical');
    assert.equal(command(reopened, 'setDiagramLayout', { layout: 'horizontal' }).changed, true);
    const restored = source(reopened);
    assert.deepEqual(restored.labels, previous.labels);
    assert.ok(restored.drawing.some(shape => shape.geometry?.preset === 'rightArrow'));
    for (const [index, shape] of cards(restored).entries()) {
      const before = cards(previous)[index];
      for (const key of ['x','y','width','height']) assert.ok(Math.abs(shape.bounds[key] - before.bounds[key]) <= 1);
    }
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-67-native-vertical-reopened.pptx'), bytes);
});

test('PPTX-E218 PPTX-E219 save the native theme color and reset the authored quick style, shading and outline', () => {
  const native = open(original);
  const originalSource = native.ast().source;
  let tinted;
  try {
    const before = source(native);
    assert.equal(cards(before)[0].fill.color, '#B23E35');
    assert.equal(cards(before)[0].line.width, 5);
    assert.ok(cards(before)[0].effects.some(effect => effect.type === 'outerShdw'));
    assert.equal(command(native, 'setDiagramPalette', { palette: 'accent3' }).changed, true);
    assert.equal(cards(source(native))[0].fill.color, '#9BBB59');
    assert.equal(source(native).appearance.palette, 'accent3');
    assert.strictEqual(native.ast().source,originalSource);
    tinted = native.serialize();
  } finally { native.close(); }
  const tint = unzipSync(tinted);
  assert.match(xml(tint, 'colors'), /uniqueId="[^"]+\/accent3_2"/u);
  assert.match(xml(tint, 'drawing'), /<a:schemeClr val="accent3"/u);
  assert.match(xml(tint, 'data'), /csCatId="accent3"/u);

  const reopened = open(tinted);
  let reset;
  try {
    assert.equal(cards(source(reopened))[0].fill.color, '#9BBB59');
    assert.equal(command(reopened, 'resetDiagramStyle').changed, true);
    const clean = source(reopened);
    assert.equal(clean.appearance.palette, 'accent1');
    assert.equal(clean.styleName, 'Simple');
    assert.equal(cards(clean)[0].line.width, 2);
    assert.equal(cards(clean)[0].effects.length, 0);
    assert.equal(command(reopened, 'resetDiagramStyle').changed, false);
    reset = reopened.serialize();
  } finally { reopened.close(); }
  const saved = unzipSync(reset);
  assert.match(xml(saved, 'quickStyle'), /uniqueId="[^"]+\/quickstyle\/simple1"/u);
  assert.match(xml(saved, 'data'), /qsCatId="simple"/u);
  assert.doesNotMatch(xml(saved, 'drawing'), /<a:outerShdw/u);
  const final = open(reset);
  try {
    assert.equal(source(final).appearance.palette, 'accent1');
    assert.equal(cards(source(final))[0].line.width, 2);
  } finally { final.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-67-native-palette-reset-reopened.pptx'), reset);
});

test('SmartArt galleries keep ordered scheme colors, shadows and arrows across layout changes', () => {
  const native = open(original);
  let saved;
  const colors = () => cards(source(native)).map(item=>item.fill.scheme);
  try {
    assert.throws(()=>command(native,'setDiagramPalette',{palette:'cycle17'}),/palette/u);
    assert.throws(()=>command(native,'setDiagramPalette',{quickStyle:'invalid'}),/style/u);
    assert.equal(command(native,'setDiagramPalette',{palette:'cycle135',quickStyle:'soft'}).changed,true);
    assert.equal(command(native,'setDiagramPalette',{palette:'cycle135',quickStyle:'soft'}).changed,false);
    const before = source(native);
    assert.deepEqual(colors(),['accent1','accent3','accent5']);
    assert.deepEqual(cards(before).map(item=>item.fill.color),['#B23E35','#9BBB59','#4BACC6']);
    for (const [layout,direction,arrow] of [['vertical','rtl','upArrow'],['vertical','ltr','downArrow'],
      ['horizontal','rtl','leftArrow'],['horizontal','ltr','rightArrow']]) {
      assert.equal(command(native,'setDiagramLayout',{layout,direction}).changed,true);
      assert.equal(command(native,'setDiagramLayout',{layout,direction}).changed,false);
      const after = source(native);
      assert.equal(after.appearance.layout,layout);
      assert.equal(after.appearance.quickStyle,'soft');
      assert.deepEqual(after.labels,before.labels);
      assert.ok(after.drawing.some(item=>item.geometry?.preset===arrow));
      assert.ok(cards(after).every(item=>item.effects.some(effect=>effect.type==='outerShdw')));
      assert.deepEqual(colors(),['accent1','accent3','accent5']);
      const [head,,tail] = cards(after);
      const axis = layout==='vertical' ? 'y' : 'x';
      assert.equal(head.bounds[axis] > tail.bounds[axis],direction==='rtl');
    }
    assert.equal(command(native,'setDiagramPalette',{quickStyle:'flat'}).changed,true);
    assert.ok(cards(source(native)).every(item=>!item.effects.some(effect=>effect.type==='outerShdw')));
    assert.equal(command(native,'setDiagramPalette',{quickStyle:'raised'}).changed,true);
    assert.equal(command(native,'setDiagramPalette',{palette:'cycle345612'}).changed,true);
    assert.deepEqual(colors(),['accent3','accent4','accent5']);
    saved = native.serialize();
  } finally { native.close(); }
  const parts=unzipSync(saved);
  assert.match(xml(parts,'data'),/csCatId="colorful"/u);
  assert.match(xml(parts,'quickStyle'),/quickstyle\/raised/u);
  assert.match(xml(parts,'colors'),/palette\/cycle345612/u);
  const reopened = open(saved);
  try {
    assert.equal(source(reopened).appearance.quickStyle,'raised');
    assert.deepEqual(cards(source(reopened)).map(item=>item.fill.scheme),['accent3','accent4','accent5']);
    assert.equal(command(reopened,'resetDiagramStyle').changed,true);
    assert.equal(command(reopened,'resetDiagramStyle').changed,false);
    assert.ok(cards(source(reopened)).every(item=>item.fill.scheme==='accent1' && !item.effects.length));
  } finally { reopened.close(); }
});
