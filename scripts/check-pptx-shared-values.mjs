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
// Run after the shared probes. Replay legal simple-type inputs and independently inspect their closed packages.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { buildId } from './document-check.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { controlled, storedFields } from './pptx-checks/support/controlled-fields.mjs';
import { open, readOoxmlArchive } from './pptx-checks/support/declaration-imports.mjs';
import { applyWithHistory, archiveModes, editions, rejectEdit, validateParts, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { sharedCases } from './pptx-checks/support/shared-declarations.mjs';
import { preserveHosts } from './pptx-checks/support/typed-probes.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

const { directory, fixtures, output, source, read, record, checked, records } = sharedCases('shared-values');
const previous = name => read(join('..', 'pptx-shared-probes', name));
assert.equal(previous('catalogs').build, buildId());
assert.deepEqual(previous('catalogs'), read('catalogs'));
assert.deepEqual(previous('reference'), read('reference'));
const { cases, counts } = previous('iso');
assert.deepEqual(counts, previous('summary').constraints);
const independent = mode => verifyParts('shared-value-parts', [mode, directory, fixtures, output]);
independent('plan');

// A valid baseType literal can disagree with the contents of an existing array.
// A neighboring slide edit must preserve the inherited error verbatim.
async function inherited(bytes, label, expected) {
  const doc = open(join(output, label + '.pptx'), bytes);
  const issues = [];
  try {
    for (const [part, diagnostics] of expected) {
      for (const edition of editions) {
        const result = await doc.validateSchema({ part, edition, purpose: 'source' });
        assert.equal(result.checkedParts, 1);
        assert.equal(result.invalidParts, 1);
        assert.deepEqual(result.issues.map(issue => issue.detail), diagnostics);
        for (const issue of result.issues) {
          assert.equal(issue.part, part);
          assert.equal(issue.origin, 'inherited');
          assert.ok(issue.xpath.endsWith('/@baseType'));
        }
        issues.push({ part, edition, diagnostics: result.issues });
      }
    }
  } finally { doc.close() }
  return issues;
}

async function lexical(key, name, row, create, round, index) {
  const expected = new Map();
  const changes = round.values.map(([id, value]) => {
    const item = row.witnesses[id];
    const i = item.probes.findIndex(([op, k, v, ok]) => op === 'field' && k === item.attribute && v === value && ok);
    assert.ok(i >= 0);
    const issue = cases[key][id].semantic[i];
    if (issue) {
      assert.equal(issue[0], 'baseType');
      const errors = expected.get(item.part) ?? [];
      errors.push(issue[1]);
      if (issue[1] === 'Extended property vector does not match its owner') {
        errors.push('Property baseType does not match its items');
      }
      expected.set(item.part, errors);
    }
    return { item, key: item.attribute, value };
  });
  const input = create(changes);
  const label = name + '-values-' + index;
  const parts = [...new Set(changes.map(({ item }) => item.part))];
  if (round.rejectedReference) {
    assert.equal(changes.length, 1);
    assert.equal(changes[0].item.name, 'ST_ShapeID');
    assert.match(changes[0].item.tag, /}subSp$/);
    assert.match(round.rejectedReference, /p:subSp references a missing local shape/);
    await assert.rejects(preserveHosts(input, parts, output, label), error => {
      assert.equal(error.message, round.rejectedReference);
      return true;
    });
    return { values: round.values, rejectedReference: round.rejectedReference };
  }
  const before = expected.size ? await inherited(input, label, expected) : [];
  const ordinary = parts.filter(part => !expected.has(part));
  const modes = archiveModes.filter(mode => round.saved.file.endsWith('-' + mode + '.pptx'));
  assert.equal(modes.length, 1);
  const [saved] = await preserveHosts(input, ordinary, output, label, modes);
  assert.deepEqual(saved.action, round.saved.action);
  assert.deepEqual([saved.target], round.saved.changed);
  assert.equal(parts.length, round.saved.checked);
  const data = readFileSync(join(output, saved.file));
  assert.equal(sha256(data), saved.sha256);
  storedFields(readOoxmlArchive(data), changes);
  if (expected.size) assert.deepEqual(await inherited(data, saved.file, expected), before);
  return { values: round.values, saved, inherited: before };
}

async function grid(name, row, data, create) {
  const guide = Object.values(row.witnesses).find(w => w.name === 'ST_Coordinate32' && w.tag.endsWith('}guide'));
  assert.ok(guide && guide.attribute === 'pos');
  const results = [];
  for (const [pos, emu] of [['3in', 2743200], ['-1.5pt', -19050], ['1.2mm', 43200], [null, null]]) {
    const changes = [{ item: guide, key: guide.attribute, value: pos }];
    const input = pos ? create(changes) : data;
    const label = name + (pos ? '-grid-' + pos : '-view');
    const doc = open(join(output, label + '.pptx'), input);
    try {
      const before = doc.ast().presentation.viewProperties;
      const update = width => ({ kind: 'presentation.setViewProperties', gridSpacing: { width, height: 27273042316900 } });
      let action;
      if (pos) {
        assert.equal(before.guides[0].position, emu);
        for (const bad of [-1, 1.5, 27273042316901]) rejectEdit(doc, update(bad), /gridSpacing/);
        action = update(0);
      } else {
        const guides = before.guides.map((g, i) => i ? g : { ...g, position: 15875 });
        action = { kind: 'presentation.setViewProperties', guides, gridSpacing: { ...before.gridSpacing, width: 12700 } };
        assert.notEqual(guides[0].position, before.guides[0].position);
        assert.notEqual(action.gridSpacing.width, before.gridSpacing.width);
      }
      applyWithHistory(doc, action);
      for (const mode of archiveModes) {
        const prior = row.grid.find(x => (x.pos ?? null) === pos && x.file.endsWith('-' + mode + '.pptx'));
        assert.deepEqual(prior.action, action);
        const file = label + '-' + mode + '.pptx';
        const path = join(output, file);
        const bytes = writeCopy(doc, path, mode, guide.part);
        const cold = open(path, bytes);
        try {
          const view = cold.ast().presentation.viewProperties;
          assert.deepEqual(view.gridSpacing, action.gridSpacing);
          assert.deepEqual(view.guides, action.guides ?? before.guides);
          if (pos) storedFields(readOoxmlArchive(bytes), changes);
          const validation = await validateParts(cold, guide.part);
          results.push({ file, mode, action, pos, emu, part: guide.part, sha256: sha256(bytes), validation });
        } finally { cold.close() }
      }
    } finally { doc.close() }
  }
  return results;
}

let completed = 0;
for (const [key, row] of Object.entries(records)) {
  if (!row.values?.length && !row.grid) continue;
  test('Shared simple types and guide units ' + key, async () => {
    const name = key.replace('/', '-');
    const data = source(key);
    const create = controlled(readOoxmlArchive(data), row.family);
    const values = [];
    for (const [i, round] of row.values.entries()) values.push(await lexical(key, name, row, create, round, i));
    const grids = row.grid ? await grid(name, row, data, create) : [];
    record(name, { values, grids });
    completed++;
  });
}
test('All declared values survive cold independent inspection or report the expected missing reference', () => {
  assert.equal(completed, 56);
  checked();
  independent('verify');
  record('summary', { sets: completed, ...read('independent') });
});
