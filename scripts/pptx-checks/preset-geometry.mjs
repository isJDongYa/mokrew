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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, Path2D } from '@napi-rs/canvas';
import { installed } from '../document-check.mjs';
import { decks } from './support/deck.mjs';

const { output } = decks('preset-geometry');
const { drawingShapeHandleAxes, resolveDrawingShapeGeometry } = await installed('document/dist/drawing/shape-geometry-core.js');
const { pageFrame, childDrawingFrame, shapeDrawingFrame, convertDrawingPoint } = await installed('pptx-shared/dist/drawing-frame.js');
const { pptxInsertableShapePresets } = await installed('pptx-shared/dist/pptx-drawing-presets.js');
const { drawingShapePresets } = await installed('document/dist/drawing/shapePresets.js');
const { editPptxShapeGeometry } = await installed('growth.document.pptx/dist/engine/pptxRuntime/editor/shapeAdjustment.js');
const hash = value => createHash('sha256').update(JSON.stringify(value)).digest('hex');
const context = createCanvas(1320, 780).getContext('2d');
const project = (preset, width, height, adjustments = []) =>
  resolveDrawingShapeGeometry({ kind: 'preset', preset, adjustments }, width, height);
const sample = geometry => geometry.paths.map(({ d, fill, stroke }) => ({ d, fill, stroke }));
const snapshot = geometry => ({ paths: sample(geometry), text: geometry.textBounds, sites: geometry.connections,
  handles: geometry.handles.map(({ x, y }) => [x, y]) });
const evidence = { presets: {}, hitTesting: [], extremes: 0, transformedPaths: 0 };
for (const preset of pptxInsertableShapePresets) {
  const definition = drawingShapePresets[preset];
  const dimensions = [{ width: 220, height: 130 }, { width: 130, height: 220 }];
  const result = { extremes: [], fixedGuides: [] };
  evidence.presets[preset] = result;
  for (const { width, height } of dimensions) {
    const geometry = project(preset, width, height);
    const bounds = { x: 5, y: 10, width, height };
    assert.equal(geometry.paths.length, definition.paths.length);
    const outer = childDrawingFrame(pageFrame, '1', { rotation: -31, flipVertical: true,
      bounds: { x: 27, y: 34, width: 593, height: 314 } }, { x: 24, y: 48, width: 312, height: 542 });
    const group = childDrawingFrame(outer, '2', { rotation: 74, flipHorizontal: true,
      bounds: { x: 51, y: 97, width: 344, height: 312 } }, { x: 11, y: 16, width: 285, height: 256 });
    const frame = shapeDrawingFrame(group, { bounds, rotation: 113, flipHorizontal: true, flipVertical: width < height });
    for (const [i, path] of geometry.paths.entries()) {
      const raw = definition.paths[i];
      assert.equal(path.stroke, !['false','off','0'].includes(raw.stroke));
      assert.equal(path.fill, raw.fill ?? 'norm');
      assert.doesNotMatch(path.d, /Infinity|NaN/u);
      const outline = new Path2D(path.d);
      const match = /^M ([-.\d]+) ([-.\d]+)/u.exec(path.d);
      assert.ok(match);
      const local = { x: Number(match[1]), y: Number(match[2]) };
      const page = convertDrawingPoint(local, frame, pageFrame);
      const back = convertDrawingPoint(page, pageFrame, frame);
      assert.ok(Math.hypot(local.x - back.x, local.y - back.y) < 1e-8);
      context.lineCap = 'round';
      context.lineWidth = 2;
      assert.equal(context.isPointInStroke(outline, local.x, local.y), context.isPointInStroke(outline, back.x, back.y));
      evidence.transformedPaths++;
    }
    const exposed = new Set();
    for (const [handle] of geometry.handles.entries()) {
      for (const { name, min, max, current } of drawingShapeHandleAxes(geometry, width, height, handle)) {
        exposed.add(name);
        for (const value of [min, max]) {
          const command = { kind: 'presentation.setShapeAdjustment', handle, values: { [name]: value } };
          const update = editPptxShapeGeometry({ bounds, geometry }, command);
          const changed = update?.geometry ?? geometry;
          const expected = project(preset, width, height, [{ name, formula: 'val ' + value }]);
          assert.deepEqual(snapshot(changed), snapshot(expected));
          assert.equal(Boolean(update), current !== value);
          assert.ok(changed.paths.every(path => !/NaN|Infinity/u.test(path.d)));
          assert.ok(changed.connections.every(site => [site.x, site.y, site.degrees].every(Number.isFinite)));
          assert.ok(Object.values(changed.textBounds ?? {}).every(Number.isFinite));
          result.extremes.push([width, handle, name, value, hash(snapshot(changed))]);
          evidence.extremes++;
        }
        for (const value of [min - 1, max + 1]) {
          assert.throws(() => editPptxShapeGeometry({ bounds, geometry },
            { kind: 'presentation.setShapeAdjustment', handle, values: { [name]: value } }), /outside/u);
        }
      }
    }
    result.fixedGuides = definition.adjustments.map(item => item.name).filter(name => !exposed.has(name));
  }
}
for (const scale of [.5, 1, 3]) {
  const width = 220 * scale, height = 130 * scale;
  const hit = (preset, index, x, y, stroke = false) => {
    const part = project(preset, width, height).paths[index];
    const path = new Path2D(part.d);
    return stroke ? part.stroke && context.isPointInStroke(path, x * scale, y * scale)
      : part.fill !== 'none' && context.isPointInPath(path, x * scale, y * scale);
  };
  assert.equal(hit('donut', 0, 110, 65), false);
  assert.equal(hit('donut', 0, 110, 12), true);
  assert.equal(hit('line', 0, 110, 65, true), true);
  assert.equal(hit('line', 0, 110, 85, true), false);
  assert.equal(hit('arc', 0, 110, 35, true), false);
  assert.equal(hit('arc', 1, 110, 35, true), false);
  assert.equal(hit('arc', 1, 110, 0, true), true);
  assert.equal(hit('cube', 0, 60, 70), true);
  assert.equal(hit('cube', 1, 60, 70), false);
  assert.equal(hit('cube', 1, 205, 65), true);
  assert.equal(hit('cube', 0, 205, 65), false);
  assert.equal(hit('cube', 3, 187.5, 65, true), true);
  evidence.hitTesting.push({ scale, probes: 12 });
}
const up = project('upArrow',220,130);
assert.equal(up.paths[0].d, 'M 0 65 L 110 0 L 220 65 L 165 65 L 165 130 L 55 130 L 55 65 Z');
assert.deepEqual(up.textBounds, { left: 55, top: 32.5, right: 165, bottom: 130 });
assert.deepEqual(up.connections.map(({x, y}) => [x,y]), [[110,0],[0,65],[110,130],[220,65]]);
assert.equal(new Set(['upArrow','downArrow','leftArrow','rightArrow','upDownArrow','leftRightArrow']
  .map(preset => project(preset,220,130).paths[0].d)).size, 6);
assert.equal(Object.keys(evidence.presets).length, 187);
writeFileSync(join(output, 'paths.json'), JSON.stringify(evidence) + '\n');
console.log(evidence.extremes, 'adjustments at limits,', evidence.transformedPaths, 'paths round-tripped through nested frames.');
