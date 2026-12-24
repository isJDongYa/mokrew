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
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const source = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-ast-transactions');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)).href);
const engine = 'growth.document.pptx/dist/engine/pptxRuntime/';
const { createPptxDocumentSession } = await load(engine + 'session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');

const drawing = 'pptx-43-native-contours-and-fills.pptx';
const signed = 'pptx-39-signed-dispatch-register.pptx';
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const slide = ast => ast.presentation.slides[0];
const shape = (ast, id) => slide(ast).elements.find(item => item.id === id);
const open = (file, bytes = readFileSync(file)) => createPptxDocumentSession(file, bytes);
const batch = (...commands) => ({ kind: 'document.batch', commands });
const setName = (ast, id, name) => ({ kind: 'presentation.setShapeName', slideId: slide(ast).id, shapeId: id, name });

function compareParts(before, after, expected) {
  const initial = readOoxmlArchive(before), written = readOoxmlArchive(after);
  assert.deepEqual([...initial.keys()].sort(), [...written.keys()].sort());
  const dirty = [...initial].filter(([part, content]) => !Buffer.from(content).equals(Buffer.from(written.get(part))))
    .map(([part]) => part);
  assert.deepEqual(dirty, expected);
}

test('PPTX-E501 PPTX-E502 PPTX-E504 PPTX-E505 PPTX-E506 PPTX-E507 PPTX-E512 PPTX-E027 applies native AST shape changes atomically and publishes only after save', () => {
  const file = join(source, drawing);
  const original = readFileSync(file);
  const doc = open(file, original);
  try {
    const initial = doc.ast();
    const initialState = doc.state();
    const connector = shape(initial, '8');
    const target = shape(initial, '6');
    const attach = {
      kind: 'presentation.setConnectorConnections', slideId: slide(initial).id, shapeId: connector.id,
      startConnection: { shapeId: target.id, index: 1 }, endConnection: connector.endConnection,
    };
    const move = {
      kind: 'presentation.setShapeTransform', slideId: slide(initial).id, shapeId: target.id,
      bounds: { ...target.bounds, x: target.bounds.x + 380000 },
    };
    const rename = setName(initial, target.id, 'Verifiable native anchor');
    const invalid = setName(initial, 'missing-shape', 'No such shape');

    assert.throws(() => doc.apply(batch(attach, move, invalid), { baseRevision: initialState.revision }), /shape was not found/iu);
    assert.strictEqual(doc.ast(), initial);
    assert.deepEqual(doc.state(), initialState);
    assert.deepEqual(doc.serialize(), original);

    const result = doc.apply(batch(attach, move, rename), { baseRevision: initialState.revision });
    const edited = doc.ast();
    assert.equal(result.revision, initialState.revision + 1);
    assert.equal(doc.state().revision, result.revision);
    assert.ok(result.structuralChanges.some(change => change.nodeId === connector.meta.nodeId && change.property === 'connections'));
    assert.ok(result.structuralChanges.some(change => change.nodeId === connector.meta.nodeId && change.property === 'transform'));
    assert.ok(result.structuralChanges.some(change => change.nodeId === target.meta.nodeId && change.property === 'name'));
    assert.equal(shape(edited, target.id).name, rename.name);
    assert.deepEqual(shape(edited, target.id).bounds, move.bounds);
    assert.deepEqual(shape(edited, connector.id).startConnection, attach.startConnection);
    assert.notDeepEqual(shape(edited, connector.id).bounds, connector.bounds);
    assert.deepEqual([...edited.dirtyFields[connector.meta.nodeId]].sort(),
      ['connections', 'transform']);
    assert.equal(shape(initial, target.id).name, target.name);
    assert.strictEqual(shape(edited, '5'), shape(initial, '5'));
    assert.equal(digest(readFileSync(file)), digest(original));
    assert.throws(() => doc.apply(setName(edited, target.id, 'Stale name'), { baseRevision: initialState.revision }), /revision is stale/u);
    assert.strictEqual(doc.ast(), edited);

    const bytes = doc.save();
    compareParts(original, bytes, [slide(initial).partPath]);
    const reopened = open(file, bytes);
    try {
      const actual = shape(reopened.ast(), connector.id), expected = shape(edited, connector.id);
      assert.deepEqual([actual.meta.nodeId, actual.startConnection, actual.endConnection, actual.bounds],
        [expected.meta.nodeId, expected.startConnection, expected.endConnection, expected.bounds]);
      assert.equal(shape(reopened.ast(), target.id).name, rename.name);
      assert.deepEqual(shape(reopened.ast(), target.id).bounds, move.bounds);
    } finally { reopened.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-43-ast-transaction-reopened.pptx'), bytes);
    writeFileSync(join(output, 'pptx-43-ast-transaction-sha256.json'), JSON.stringify({
      sample: drawing, sourceSha256: digest(original), savedSha256: digest(bytes), changedParts: result.changedParts, revision: result.revision,
    }, null, 2) + '\n');
  } finally { doc.close(); }
});

test('PPTX-E508 PPTX-E509 PPTX-E510 PPTX-E511 undo and redo restore snapshots without reusing a discarded revision', () => {
  const file = join(source, drawing);
  const doc = open(file);
  try {
    const initial = doc.ast();
    const originalRevision = doc.state().revision;
    const firstName = setName(initial, '6', 'Accepted anchor');
    doc.apply(firstName, { baseRevision: originalRevision });
    const first = doc.ast();
    const firstRevision = doc.state().revision;
    assert.equal(doc.apply(firstName, { baseRevision: firstRevision }).changed, false);
    assert.strictEqual(doc.ast(), first);
    assert.equal(doc.state().revision, firstRevision);
    doc.save();
    assert.equal(doc.state().dirty, false);

    assert.ok(doc.undo());
    assert.strictEqual(doc.ast(), initial);
    assert.equal(doc.state().revision, firstRevision + 1);
    assert.equal(doc.state().canRedo, true);
    assert.ok(doc.redo());
    assert.strictEqual(doc.ast(), first);
    assert.equal(doc.state().revision, firstRevision + 2);
    assert.equal(doc.state().dirty, false);

    assert.ok(doc.undo());
    const branchRevision = doc.state().revision;
    assert.throws(() => doc.apply(setName(initial, '6', 'Old branch'), { baseRevision: originalRevision }), /revision is stale/u);
    doc.apply(setName(initial, '6', 'Diverged anchor'), { baseRevision: branchRevision });
    assert.equal(doc.state().revision, branchRevision + 1);
    assert.equal(doc.state().canRedo, false);
    assert.equal(doc.redo(), false);
    assert.equal(doc.state().dirty, true);
    assert.equal(shape(doc.ast(), '6').name, 'Diverged anchor');
  } finally { doc.close(); }
});

test('PPTX-E513 rejects edits to signed contents before publishing any change', () => {
  const file = join(source, signed);
  const sourceBytes = readFileSync(file);
  const doc = open(file, sourceBytes);
  try {
    const initial = doc.ast();
    const id = slide(initial).elements[0].id;
    const input = { baseRevision: doc.state().revision };
    assert.throws(() => doc.apply(batch(setName(initial, id, 'Forbidden mutation')), input), /digitally signed.*read-only/u);
    assert.strictEqual(doc.ast(), initial);
    assert.equal(doc.state().revision, input.baseRevision);
    assert.deepEqual(doc.serialize(), sourceBytes);
  } finally { doc.close(); }
});

const pictureEffectsFixture = 'pptx-35-picture-native-glow-shadow-reflection.pptx';
const shapeEffectsFixture = 'pptx-73-native-shape-picture-appearance.pptx';

for (const [fixture, capability, kind] of [
  [pictureEffectsFixture, 'canEditPictureEffects', 'setPictureEffect'],
  [shapeEffectsFixture, 'canEditShapeEffects', 'setShapeEffect'],
]) {
  test('native ' + kind + ' updates the effect on the selected AST shape before the compiler writes it', () => {
    const path = join(source, fixture);
    const original = readFileSync(path);
    const doc = open(path, original);
    try {
      const initial = doc.ast();
      const selected = slide(initial).elements.find(item => item[capability] && !item.locks?.noSelect);
      assert.ok(selected);
      const found = ast => shape(ast, selected.id).effects;
      const unmovedEffects = found(initial).filter(item => item.type !== 'outerShdw');
      const target = { kind: 'presentation.' + kind, slideId: slide(initial).id, shapeId: selected.id };
      const command = { ...target, effect: 'outerShdw', settings: {
        radius: 8.125931, distance: 14.25023, direction: 45, color: '#192B58', opacity: 81.134,
      } };
      const receipt = doc.apply(command);
      const edited = doc.ast();
      const shadow = found(edited).find(item => item.type === command.effect);
      assert.deepEqual(found(edited).filter(item => item.type !== command.effect), unmovedEffects);
      assert.deepEqual([shadow.color, shadow.transparency, shadow.direction], ['#192B58', 18.866, 45]);
      assert.strictEqual(shape(initial, selected.id), selected);
      assert.notStrictEqual(edited, initial);
      assert.equal(receipt.changed, true);
      assert.ok(receipt.structuralChanges.some(change => change.nodeId === selected.meta.nodeId && change.property === 'effects'));
      assert.equal(doc.apply(command).changed, false);
      assert.equal(doc.state().revision, receipt.revision);
      assert.deepEqual(readFileSync(path), original);

      const saved = doc.save();
      compareParts(original, saved, [slide(initial).partPath]);
      const reopened = open(path, saved);
      try {
        assert.deepEqual(found(reopened.ast()), found(edited));
        assert.equal(reopened.apply(command).changed, false);
        assert.equal(reopened.apply({ ...command, settings: null }).changed, true);
        assert.deepEqual(found(reopened.ast()), unmovedEffects);
        assert.equal(reopened.apply({ ...command, settings: null }).changed, false);
      } finally { reopened.close(); }
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output, 'native-' + kind + '-reopened.pptx'), saved);
    } finally { doc.close(); }
  });
}
