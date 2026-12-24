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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { test } from 'node:test';
import { buildId, installed } from './document-check.mjs';
import { derive } from './pptx-derive-performance.mjs';

const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { isPptxConnectorAnchorEdit: touchesAnchor } = await installed('growth.document.pptx/dist/engine/pptxRuntime/editor/connectorAnchors.js');
const [fixtures, output] = process.argv.slice(2);
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const slides = doc => doc.ast().presentation.slides;
const shapes = elements => elements.flatMap(s => [s, ...shapes(s.children ?? [])]);

function editAndReopen(name, bytes, edit, verify) {
  const source = sha(bytes);
  const doc = open(name, bytes);
  const file = join(output, name);
  let expected;
  try {
    expected = edit(doc);
    writeFileSync(file, doc.serialize());
  } finally { doc.close() }
  assert.equal(sha(bytes), source);
  const saved = readFileSync(file);
  const copy = open(name, saved);
  try { verify(copy, expected) }
  finally { copy.close() }
  writeFileSync(file + '.json', JSON.stringify({ build: buildId(), source, saved: sha(saved), expected }, null, 2));
  return expected;
}

function checkedEdit(doc, command) {
  const ast = doc.ast(), state = doc.state();
  const options = { baseRevision:state.revision };
  const dry = doc.preflight(command, options);
  assert.ok(dry.changed);
  assert.equal(doc.ast(), ast);
  assert.deepEqual(doc.state(), state);
  const committed = doc.apply(command, options);
  assert.equal(committed.baseRevision, state.revision);
  assert.equal(committed.revision, state.revision + 1);
  assert.deepEqual(committed.affectedSlideIds, [command.slideId]);
  for (const key of ['changedNodeIds', 'changedParts', 'affectedSlideIds']) assert.deepEqual(committed[key], dry[key]);
  return committed;
}

function checkHistory(doc) {
  const final = doc.ast();
  assert.ok(doc.undo());
  assert.notEqual(doc.ast(), final);
  assert.ok(doc.redo());
  assert.equal(doc.ast(), final);
}

for (const [name, matches] of [
  ['pptx-02-shapes-groups-and-layering.pptx', s => s.id === '8'],
  ['pptx-85-nested-connected-drawing-groups.pptx', s => s.id === '71'],
  ['pptx-86-cross-group-connector-frames.pptx', s => s.name === 'Dispatch station group'],
]) test('moving an object checks only live connector anchors in ' + name, () => {
  const objects = doc => shapes(slides(doc)[2].elements);
  const geometry = doc => objects(doc).map(({id, bounds, startConnection, endConnection}) =>
    ({id, bounds, startConnection, endConnection}));
  editAndReopen(name, readFileSync(join(fixtures, name)), doc => {
    const page = slides(doc)[2];
    const target = objects(doc).find(matches);
    assert.ok(target);
    const base = { kind:'presentation.setShapeTransform', slideId:page.id, shapeId:target.id };
    const attached = touchesAnchor(doc.ast(), base);
    const clone = structuredClone(page.elements);
    const isolated = { presentation:{ slides:[{...page, elements:clone}] } };
    const connectors = shapes(clone).filter(s => s.type === 'connector');
    if (target.name === 'Dispatch station group') {
      assert.ok(connectors.some(s => s.startConnection || s.endConnection));
      assert.ok(attached);
    }
    for (const shape of shapes(clone)) {
      const operation = {...base, shapeId:shape.id};
      assert.equal(touchesAnchor(isolated, operation), touchesAnchor(doc.ast(), operation));
    }
    for (const connector of connectors) connector.locks = { noMove:true };
    const detached = () => shapes(clone).every(s => !touchesAnchor(isolated, {...base, shapeId:s.id}));
    assert.ok(detached());
    for (const connector of connectors) {
      delete connector.locks;
      delete connector.startConnection;
      delete connector.endConnection;
    }
    assert.ok(detached());
    for (const kind of ['presentation.setConnectorConnections','presentation.setShapePreset'])
      assert.ok(touchesAnchor(isolated, {...base, kind}));
    for (const step of [12700, 1270]) {
      for (let i = 1; i <= 64; i++) {
        const bounds = {...target.bounds, x:target.bounds.x + i * step};
        const edit = {...base, bounds};
        assert.equal(touchesAnchor(isolated, edit), false);
        assert.equal(touchesAnchor(doc.ast(), edit), attached);
        checkedEdit(doc, edit);
        assert.deepEqual(objects(doc).find(matches).bounds, bounds);
      }
    }
    checkHistory(doc);
    return geometry(doc);
  }, (copy, expected) => assert.deepEqual(geometry(copy), expected));
});

const pageFlags = doc => slides(doc).map(s => [s.id, s.hidden === true]);
const verifyFlags = (copy, expected) => assert.deepEqual(pageFlags(copy), expected);
const hide = (slideId, hidden = true) => ({ kind:'presentation.setSlideHidden', slideId, hidden });

test('a rejected batch leaves the whole history intact, single and grouped edits save the same flags', () => {
  const bytes = readFileSync(join(fixtures, 'pptx-01-operations-briefing.pptx'));
  const batch = commands => ({kind:'document.batch', commands});
  const run = grouped => editAndReopen(grouped ? 'grouped.pptx' : 'single.pptx', bytes, doc => {
    const ids = slides(doc).slice(0,4).map(s => s.id);
    assert.equal(new Set(ids).size, 4);
    const operations = ids.map(id => hide(id));
    const submitted = grouped ? [batch(operations)] : operations;
    for (let i = 0; i < 64; i++) {
      const initial = doc.ast(), state = doc.state();
      assert.ok(!state.dirty && !state.canUndo);
      const failed = batch([...operations, hide('987654321')]);
      assert.throws(() => doc.apply(failed, {baseRevision:state.revision}), /not found/u);
      assert.equal(doc.ast(), initial);
      assert.deepEqual(doc.state(), state);
      const results = submitted.map((command,index) => doc.apply(command, {baseRevision:state.revision+index}));
      assert.deepEqual(results.flatMap(item => item.affectedSlideIds), ids);
      assert.equal(doc.state().revision, state.revision + submitted.length);
      assert.ok(slides(doc).slice(0,4).every(s => s.hidden));
      for (const command of submitted) assert.ok(doc.undo(), command.kind);
      assert.ok(!doc.undo());
      assert.equal(doc.ast(), initial);
      assert.ok(!doc.state().dirty);
    }
    for (const command of submitted) assert.ok(doc.redo(), command.kind);
    assert.ok(!doc.redo());
    assert.ok(slides(doc).slice(0,4).every(s => s.hidden));
    return pageFlags(doc);
  }, verifyFlags);
  assert.deepEqual(run(true), run(false));
});

for (const count of [30,100,300]) test('a page edit preserves all other slides in a deck of ' + count, () => {
  const seed = readFileSync(join(fixtures, 'pptx-55-audio-video-captions.pptx'));
  const bytes = derive(count, seed, new Date(2026,11,16,10,23,14));
  editAndReopen('pages-' + count + '.pptx', bytes, doc => {
    const [first,...rest] = slides(doc);
    assert.equal(rest.length, count - 1);
    for (let i = 0; i < 64; i++) {
      const command = hide(first.id, !slides(doc)[0].hidden);
      const committed = checkedEdit(doc, command);
      assert.deepEqual(committed.changedParts, [first.partPath]);
      assert.equal(slides(doc)[0].hidden, command.hidden);
      assert.ok(rest.every((page,index) => page === slides(doc)[index + 1]));
    }
    checkHistory(doc);
    return pageFlags(doc);
  }, verifyFlags);
});
