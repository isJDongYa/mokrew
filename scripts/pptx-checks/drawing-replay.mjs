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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import { changedParts, sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, archiveModes, rejectEdit, validateParts, writeCopy } from './support/native-edits.mjs';

const { read: sample, output: out, build } = decks('drawing-replay');
const { createPptxDocumentSession: open } = await runtime();
const file = 'regressions/xsd-vendor-properties/ms-pptx-change-tracking-ids.pptx';
const source = sample(file);
const part = 'ppt/slides/slide1.xml', parts = unzipSync(source), xml = Buffer.from(parts[part]).toString();
const read = (doc, shapeId = '7') => {
  const { name, modificationId, drawingCreationId, hidden } = doc.preview({
    view: 'pptx-agent-ast', selector: { scope: 'shape', page: 1, shapeId, detail: true },
  }).pptx.shape;
  return { name, modificationId, drawingCreationId, hidden: hidden === true };
};
const rename = (name, shapeId = '7') => ({ kind: 'presentation.setShapeName', slideId: '256', shapeId, name });
const report = { file, input: sha(source), build, lexical: [], edits: [], outputs: [] };

async function roundtrip(doc, label, ids) {
  const state = ids.map(id => read(doc, id));
  const revisions = state.map(item => item.modificationId).filter(id => id !== undefined);
  assert.equal(new Set(revisions).size, revisions.length);
  for (const archiveMode of archiveModes) {
    const path = join(out, label + '-' + archiveMode + '.pptx');
    const bytes = writeCopy(doc,path,archiveMode,part), cold = open(path, bytes);
    try {
      assert.deepEqual(changedParts(source,bytes), [part]);
      assert.deepEqual(ids.map(id => read(cold, id)), state);
      const schema=await validateParts(cold,part);
      report.outputs.push({ label, archiveMode, sha256: sha(bytes), state, schema });
    } finally { cold.close(); }
  }
}

const doc = open(file, source), recovery = open(file, source);
try {
  const original = report.original = read(doc);
  assert.equal(original.modificationId, 1047002641);
  assert.equal(original.drawingCreationId, '{8A5E8FBF-5837-466B-A9DF-B430E99A9FEA}');
  assert.equal(sha(doc.serialize()), sha(source));
  assert.equal(doc.apply(rename(original.name)).changed, false);
  rejectEdit(doc,{ kind: 'document.batch', commands: [rename('rejected'), rename('')] });
  assert.deepEqual(read(doc), original);
  let copy;
  for (const [label, cmd] of [
    ['neighbor', rename('new title', '2')],
    ['rename', rename('changed section')],
    ['batch', { kind: 'document.batch', commands: [rename('updated section'),
      { kind: 'presentation.setShapeHidden', slideId: '256', shapeId: '7', hidden: true }] }],
    ['duplicate', { kind: 'presentation.duplicateShape', slideId: '256', shapeId: '7' }],
  ]) {
    const prior = read(doc);
    const result = applyWithHistory(doc, cmd);
    const current = read(doc);
    assert.equal(current.drawingCreationId, original.drawingCreationId);
    if (label === 'neighbor' || label === 'duplicate') assert.deepEqual(current, prior);
    else {
      assert.notEqual(current.modificationId, prior.modificationId);
      assert.equal(result.replayCommand.modificationIds.length, label === 'batch' ? 2 : 1);
      assert.equal(result.replayCommand.modificationIds.at(-1), current.modificationId);
      for (const bad of [[], [-1], [4294967296], [prior.modificationId], [1, 2, 3]]) {
        assert.throws(() => recovery.replay({ ...result.replayCommand, modificationIds: bad }), /modification ID/);
        assert.deepEqual(read(recovery), prior);
      }
    }
    if (label === 'duplicate') {
      copy = result.changedNodeIds.find(id => id.startsWith('pptx:shape:256:')).split(':').at(-1);
      const duplicate = read(doc, copy);
      assert.ok(duplicate.drawingCreationId && duplicate.drawingCreationId !== original.drawingCreationId);
      assert.ok(Number.isInteger(duplicate.modificationId) && duplicate.modificationId !== current.modificationId);
    }
    recovery.replay(result.replayCommand ?? cmd);
    assert.deepEqual(read(recovery), current);
    if (copy) assert.equal(read(recovery, copy).modificationId, read(doc, copy).modificationId);
    report.edits.push({ label, prior, current, replayIds: result.replayCommand?.modificationIds });
    await roundtrip(doc, label, copy ? ['7', '2', copy] : ['7', '2']);
  }
} finally { doc.close(); recovery.close(); }

for (const [lexical, expected] of [['0', 0], ['+4294967295', 4294967295], ['-1'], ['4294967296'], ['7x'], ['1.0']]) {
  const input = zipSync({ ...parts, [part]: Buffer.from(xml.replace('val="1047002641"', 'val="' + lexical + '"')) });
  const temporary = open(file, input);
  try {
    assert.equal(read(temporary).modificationId, expected);
    applyWithHistory(temporary,rename('boundary'));
    const path = join(out, 'lexical-' + report.lexical.length + '.pptx');
    const saved = writeCopy(temporary,path,'incremental',part), cold = open(path, saved);
    try {
      const current = read(cold);
      if (expected === undefined) {
        assert.equal(current.modificationId, undefined);
        assert.ok(Buffer.from(unzipSync(saved)[part]).toString().includes('val="' + lexical + '"'));
      } else assert.ok(Number.isInteger(current.modificationId) && current.modificationId !== expected);
      report.lexical.push({ lexical, expected, input: sha(input), output: sha(saved), current });
    } finally { cold.close(); }
  } finally { temporary.close(); }
}
writeFileSync(join(out, 'drawing-revisions.json'), JSON.stringify(report, null, 2) + '\n');
console.log('PPTX drawing revisions, 4 commands, history, recovery, 8 dual-mode copies, 6 lexical boundaries');
