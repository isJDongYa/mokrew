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
// Copy actual drawing objects between controlled document sessions through the internal shape clipboard.
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { test } from 'node:test';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { controlled, storedFields } from './pptx-checks/support/controlled-fields.mjs';
import { open, readOoxmlArchive } from './pptx-checks/support/declaration-imports.mjs';
import { applyWithHistory, archiveModes, validateParts, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { sharedCases } from './pptx-checks/support/shared-declarations.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

const mode = process.argv[4] ?? 'append';
assert.ok(['append', 'undo'].includes(mode));
const undo = mode === 'undo';
const { directory, fixtures, output, source, read, record, checked, records } =
  sharedCases(undo ? 'shared-isolated' : 'shared-copies');
const independent = mode => verifyParts('shared-copy-parts', [mode, directory, fixtures, output]);
independent('plan');

function verifyTarget(page, oldIds, expected) {
  const original = page.elements.find(s => s.id === expected.shapeId);
  const added = page.elements.filter(s => !oldIds.includes(s.id));
  assert.equal(added.length, 1);
  assert.deepEqual(page.elements.map(s => s.id), [...oldIds, expected.copyId]);
  const [copy] = added;
  assert.equal(copy.id, expected.copyId);
  assert.equal(copy.type, original.type);
  for (const field of expected.fields) {
    if (field.part === page.partPath) {
      assert.equal(field.target, page.partPath);
      continue;
    }
    const role = Object.keys(original.diagram?.parts ?? {}).find(k => original.diagram.parts[k] === field.part);
    assert.equal(field.target, role ? copy.diagram.parts[role] : copy.partPath);
    assert.notEqual(field.target, field.part);
  }
  return copy;
}

async function paste(name, row, prior, make, destination, priorCopies) {
  const { slideId, shapeId, fields } = prior;
  const page = session => session.ast().presentation.slides.find(s => s.id === slideId);
  const oldIds = page(destination).elements.map(s => s.id);
  assert.deepEqual(oldIds.slice(oldIds.length - priorCopies.length), priorCopies);
  // The original report locates each new drawing immediately after the original
  // objects. Current pastes append after all preceding copies on that slide.
  function route(item, field) {
    if (field.part !== field.target) {
      assert.deepEqual(item.path, field.path);
      return field.path;
    }
    const changed = field.path.flatMap((v, i) => v === item.path[i] ? [] : [i]);
    assert.equal(changed.length, 1);
    const depth = changed[0];
    assert.equal(field.path[depth], oldIds.length - priorCopies.length + 2);
    return field.path.map((n, i) => n + (i === depth ? priorCopies.length : 0));
  }
  function change(field, before, copied) {
    const item = row.witnesses[field.id];
    assert.equal(item.part, field.part);
    assert.notEqual(field.value, field.before);
    return { item: copied ? { ...item, part: field.target, path: route(item, field) } : item,
      key: field.key, value: before ? field.before : field.value };
  }
  const first = fields.map(f => change(f, true, false));
  const next = fields.map(f => change(f, false, false));
  const pasted = fields.map(f => change(f, false, true));
  const donor = make(next);
  storedFields(readOoxmlArchive(donor), next);
  const sourceDoc = open(join(output, name + '-donor.pptx'), donor);
  const writes = [];
  try {
    const originalAst = sourceDoc.ast();
    const clip = sourceDoc.preview({ view: 'shape-clipboard', slideId, shapeIds: [shapeId], includeTiming: false });
    assert.equal(clip.count, 1);
    assert.equal(sourceDoc.ast(), originalAst);
    assert.equal(sourceDoc.state().dirty, false);
    assert.ok(oldIds.includes(shapeId) && !oldIds.includes(prior.copyId));
    applyWithHistory(destination, { kind: 'presentation.pasteShapes', slideId, dataBase64: clip.dataBase64 });
    const copy = verifyTarget(page(destination), oldIds, prior);
    const parts = [...new Set(fields.flatMap(f => [f.part, f.target]))];
    for (const mode of archiveModes) {
      const file = name + '-' + mode + '.pptx';
      const path = join(output, file);
      const bytes = writeCopy(destination, path, mode);
      const cold = open(path, bytes);
      try {
        assert.equal(verifyTarget(page(cold), oldIds, prior).id, copy.id);
        storedFields(readOoxmlArchive(bytes), [...first, ...pasted]);
        const validation = await validateParts(cold, ...parts);
        writes.push({ mode, file, sha256: sha256(bytes), validation });
      } finally { cold.close() }
    }
    return { slideId, shapeId, copyId: copy.id, priorCopies, paths: pasted.map(c => c.item.path), writes };
  } finally { sourceDoc.close() }
}

let completed = 0;
for (const [key, row] of Object.entries(records)) {
  const groups = row.members ?? row.transfers;
  if (!groups.length) continue;
  test('Copied shared fields ' + key, async () => {
    const name = key.replace('/', '-');
    const data = source(key);
    const make = controlled(readOoxmlArchive(data), row.family);
    const results = [];
    // Independent union tests start with one of two explicitly selected members.
    // The original sequence undoes each paste after saving. Both sequences reuse one session.
    const receiver = row.members ? undefined : open(join(output, name + '.pptx'), data);
    try {
      for (const [i, prior] of groups.entries()) {
        const label = name + '-' + i;
        const control = receiver ?? open(join(output, label + '-control.pptx'),
          make(prior.fields.map(f => ({ item: row.witnesses[f.id], key: f.key, value: f.before }))));
        const previous = receiver && !undo ? results.filter(x => x.slideId === prior.slideId).map(x => x.copyId) : [];
        const before = control.ast();
        try {
          results.push(await paste(label, row, prior, make, control, previous));
          if (receiver && undo) {
            assert.ok(receiver.undo());
            assert.equal(receiver.ast(), before);
            assert.equal(receiver.state().canUndo, false);
            assert.equal(receiver.state().dirty, false);
          }
        } finally { if (!receiver) control.close() }
      }
    } finally { receiver?.close() }
    record(name, results);
    completed++;
  });
}
test('All copied carriers and union members retain separate typed values', () => {
  assert.equal(completed, 65);
  checked();
  independent('verify');
  record('summary', { sets: completed, ...read('independent') });
});
