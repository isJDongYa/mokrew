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

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-cross-group-connectors');
const from = (name, target) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', target)));
const { createPptxDocumentSession } = await from('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { compilePptxArchive } = await from('growth.document.pptx', 'engine/pptxRuntime/compiler/package.js');
const { readOoxmlArchive, readArchiveText } = await from('document', 'opc/opc/package.js');
const fixture = 'pptx-86-cross-group-connector-frames.pptx';
const base = 'pptx-85-nested-connected-drawing-groups.pptx';
const outerName = 'Checkpoint assembly';
const targetName = 'Dispatch station group';
const copyName = 'Relocated assembly copy';
const source = name => readFileSync(join(fixtures, name));
const open = (name = fixture, bytes = source(name)) => createPptxDocumentSession(name, bytes);
const slide = session => session.ast().presentation.slides.at(-1);
const edit = (session, kind, fields) => session.apply({ kind: 'presentation.' + kind, slideId: slide(session).id, ...fields });

function find(items, predicate, groups = []) {
  for (const shape of items) {
    if (predicate(shape)) return { shape, groups };
    if (shape.children) {
      const nested = find(shape.children, predicate, [...groups, shape]);
      if (nested) return nested;
    }
  }
}

const byName = (session, name) => find(slide(session).elements, item => item.name === name).shape;
const groupLine = group => find(group.children, item => item.name === 'Connection outside assembly').shape;
const location = (session, id) => find(slide(session).elements, item => item.id === id);
const distance = (first, second) => Math.hypot(first.x - second.x, first.y - second.y);

function orient({ bounds, rotation = 0, flipHorizontal, flipVertical }, point) {
  const u = (point.x - bounds.width / 2) * (flipHorizontal ? -1 : 1);
  const v = (point.y - bounds.height / 2) * (flipVertical ? -1 : 1);
  const angle = rotation * Math.PI / 180;
  return {
    x: bounds.x + bounds.width / 2 + Math.cos(angle) * u - Math.sin(angle) * v,
    y: bounds.y + bounds.height / 2 + Math.sin(angle) * u + Math.cos(angle) * v,
  };
}

function toPage(groups, point) {
  for (const group of [...groups].reverse()) {
    const { childBounds, bounds } = group;
    point = orient(group, {
      x: (point.x - childBounds.x) * bounds.width / childBounds.width,
      y: (point.y - childBounds.y) * bounds.height / childBounds.height,
    });
  }
  return point;
}

function pointAt(session, id, point) {
  const { shape, groups } = location(session, id);
  return toPage(groups, orient(shape, point));
}

function endpointPair(session, lineId) {
  const { shape: line } = location(session, lineId);
  return [
    pointAt(session, lineId, { x: 0, y: 0 }),
    pointAt(session, lineId, { x: line.bounds.width, y: line.bounds.height }),
  ];
}

function checkBinding(session, id, tolerance = 3) {
  const { shape: line } = location(session, id);
  const endpoints = endpointPair(session, id);
  for (const [index, link] of [line.startConnection, line.endConnection].entries()) {
    if (!link) continue;
    const { shape } = location(session, link.shapeId);
    const station = pointAt(session, shape.id, shape.geometry.connections[link.index]);
    assert.ok(distance(station, endpoints[index]) < tolerance, JSON.stringify({ id, edge: index, station, endpoint: endpoints[index] }));
  }
}

function move(session, shapeId, bounds, orientation = {}) {
  const receipt = edit(session, 'setShapeTransform', { shapeId, bounds, ...orientation });
  assert.equal(receipt.changed, true);
  return receipt;
}

async function writeAndReopen(session, name, inspect) {
  const raw = source(fixture);
  const previous = readOoxmlArchive(raw);
  const bytes = session.save();
  assert.deepEqual(bytes, compilePptxArchive(session.ast(), previous).bytes);
  const saved = open(fixture, bytes);
  try {
    inspect(saved);
    assert.equal((await saved.validateSchema({})).invalidParts, 0);
    const current = saved.entries();
    for (const [part, data] of previous) {
      if (part !== slide(saved).partPath) assert.deepEqual(current.get(part), Buffer.from(data), part);
    }
    const markup = readArchiveText(current, slide(saved).partPath);
    assert.match(markup, /<a:endCxn[^>]*id="75"/u);
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, name), bytes);
  } finally { saved.close() }
}

async function generate() {
  const session = open(base);
  try {
    assert.equal(edit(session, 'addShape', { shapeId: '91', name: 'Dispatch locator',
      preset: 'ellipse', bounds: { x: 6650000, y: 2880000, width: 410000, height: 410000 } }).changed, true);
    assert.equal(edit(session, 'setShapeStyle', { shapeId: '91', fill: { color: '#9C633D' } }).changed, true);
    assert.equal(edit(session, 'groupShapes', { shapeIds: ['75', '91'], name: targetName }).changed, true);
    const bytes = session.save();
    const saved = open(fixture, bytes);
    try {
      assert.equal((await saved.validateSchema({})).invalidParts, 0);
      checkBinding(saved, groupLine(byName(saved, outerName)).id);
    } finally { saved.close() }
    writeFileSync(join(fixtures, fixture), bytes, { flag: 'wx' });
  } finally { session.close() }
}

if (process.argv.includes('--generate')) {
  await generate();
} else {
  test('keeps original and copied cross-group connectors at both stations as either group moves', async () => {
    const session = open();
    try {
      const initial = session.ast();
      const original = byName(session, outerName);
      assert.equal(edit(session, 'duplicateShape', { shapeId: original.id, name: copyName }).changed, true);
      const copy = byName(session, copyName);
      const outerLine = groupLine(original);
      const copiedLine = groupLine(copy);
      const unaffectedGroup = original;
      const moving = move(session, copy.id, {
        ...copy.bounds, x: copy.bounds.x + 2200000, y: copy.bounds.y + 1180000,
        width: Math.round(copy.bounds.width * 1.17), height: Math.round(copy.bounds.height * .79),
      }, { rotation: 28, flipHorizontal: true });
      assert.ok(moving.changedNodeIds.some(id => id.endsWith(':' + copiedLine.id)));
      assert.deepEqual(byName(session, outerName), unaffectedGroup);
      checkBinding(session, outerLine.id);
      checkBinding(session, copiedLine.id);

      const target = byName(session, targetName);
      const relocatingTarget = move(session, target.id, {
        ...target.bounds, x: target.bounds.x + 410000, y: target.bounds.y - 320000,
        width: Math.round(target.bounds.width * .72), height: Math.round(target.bounds.height * 1.24),
      }, { rotation: -31, flipVertical: true });
      for (const id of [outerLine.id, copiedLine.id]) {
        assert.ok(relocatingTarget.changedNodeIds.some(node => node.endsWith(':' + id)));
        checkBinding(session, id);
      }
      const after = session.ast();
      assert.strictEqual(after.source, initial.source);
      assert.strictEqual(after.presentation.slides[0], initial.presentation.slides[0]);
      assert.ok(session.undo());
      checkBinding(session, copiedLine.id);
      assert.ok(session.redo());
      assert.strictEqual(session.ast(), after);
      await writeAndReopen(session, 'pptx-86-two-transformed-groups-reopened.pptx', saved => {
        checkBinding(saved, outerLine.id);
        checkBinding(saved, copiedLine.id);
        assert.deepEqual(location(saved, copiedLine.id).shape.startConnection, copiedLine.startConnection);
        assert.deepEqual(location(saved, copiedLine.id).shape.endConnection, copiedLine.endConnection);
        assert.deepEqual(location(saved, copiedLine.id).shape.line, copiedLine.line);
      });
    } finally { session.close() }
  });

  test('keeps the free end carried by its group and permits direct attachment across groups', async () => {
    const session = open();
    try {
      const input = session.ast();
      const outer = byName(session, outerName);
      const cross = groupLine(outer);
      const inner = find(outer.children, shape => shape.name === 'Internal workflow').shape;
      assert.throws(() => edit(session, 'setConnectorConnections', {
        shapeId: cross.id, startConnection: null, endConnection: { shapeId: '75', index: 999 },
      }), /valid connection site/u);
      assert.strictEqual(session.ast(), input);
      assert.equal(edit(session, 'setConnectorConnections', {
        shapeId: cross.id, startConnection: null, endConnection: cross.endConnection,
      }).changed, true);
      const now = location(session, cross.id).shape;
      const free = orient(now, { x: 0, y: 0 });
      const moved = move(session, outer.id, {
        ...outer.bounds, x: outer.bounds.x + 400000, y: outer.bounds.y + 250000,
        width: Math.round(outer.bounds.width * .9), height: Math.round(outer.bounds.height * 1.07),
      }, { rotation: 17, flipVertical: true });
      assert.ok(moved.changedNodeIds.some(id => id.endsWith(':' + cross.id)));
      checkBinding(session, cross.id);
      const freeInPage = toPage(location(session, cross.id).groups, free);
      assert.ok(distance(endpointPair(session, cross.id)[0], freeInPage) < 3);

      const external = { shapeId: '75', index: 1 };
      assert.equal(edit(session, 'setConnectorConnections', {
        shapeId: inner.id, startConnection: inner.startConnection, endConnection: external,
      }).changed, true);
      checkBinding(session, inner.id);
      const target = byName(session, targetName);
      move(session, target.id, { ...target.bounds, x: target.bounds.x + 850000, y: target.bounds.y + 600000 });
      assert.ok(distance(endpointPair(session, cross.id)[0], freeInPage) < 3);
      checkBinding(session, cross.id);
      checkBinding(session, inner.id);
      assert.strictEqual(session.ast().source, input.source);
      await writeAndReopen(session, 'pptx-86-single-end-cross-group-reopened.pptx', saved => {
        assert.equal(location(saved, cross.id).shape.startConnection, undefined);
        assert.ok(distance(endpointPair(saved, cross.id)[0], freeInPage) < 3);
        assert.deepEqual(location(saved, inner.id).shape.endConnection, external);
        checkBinding(saved, cross.id);
        checkBinding(saved, inner.id);
      });
    } finally { session.close() }
  });
}
