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
// Thirty authored examples, each with the original and the saved packages
// for both a new transition and an edit of the original page.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { buildId, documentCheck } from './document-check.mjs';
import { changedParts, sha256 } from './pptx-external-agent-roundtrip.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { applyWithHistory, archiveModes, rejectEdit, writeCopy } from './pptx-checks/support/native-edits.mjs';

assert.ok(process.argv[2], 'Pass the directory containing gallery.json and its digest-named packages');
const directory = resolve(process.argv[2]);
const { output } = documentCheck('pptx', 'transition-gallery');
const { createPptxDocumentSession: open } = await session();
const manifest = readFileSync(join(directory, 'gallery.json'));
assert.equal(sha256(manifest), '854d8434c975761cdb96f01fc2ef37960cb6de34ccfa08640b50c53078c42f61');
const gallery = JSON.parse(manifest);
const examples = new Map(gallery.map(item => [item.key, item]));
assert.equal(examples.size, 30);
assert.equal(gallery.filter(item => item.key.includes('-alt')).length, 7);
const writes = [];

function stored(hash) {
  const bytes = readFileSync(join(directory, hash + '.pptx'));
  assert.equal(sha256(bytes), hash);
  return bytes;
}

const read = doc => doc.preview({ view: 'pptx-agent-ast', selector: { scope: 'timing', page: 2, detail: true } }).pptx;
const page = doc => doc.ast().presentation.slides[1];
const change = (doc, transition, patch = false) => ({
  kind: 'presentation.setSlideTransition', slideId: page(doc).id, transition, patch,
});

for (const entry of gallery) test(entry.key + ' authored transition, patch and creation', () => {
  const original = stored(entry.sha256);
  const blank = stored(examples.get('F05').sha256);
  const source = open(entry.key + '.pptx', original);
  const target = open('target.pptx', blank);
  try {
    const current = read(source);
    assert.deepEqual(current.transition, entry.effect);
    assert.deepEqual(current.transitionFallback, entry.fallback);
    assert.equal(current.transitionPlayback.writable, true);
    assert.equal(source.lastCompilation(), undefined);
    const effect = current.transition;
    if (effect.type === 'fade') applyWithHistory(target, change(target, { type: 'wipe' }));
    applyWithHistory(target, change(target, effect));
    assert.deepEqual(read(target).transition, effect);
    assert.equal(target.lastCompilation(), undefined);
    applyWithHistory(source, change(source, { advanceAfterMs: 4321 }, true));
    for (const [role, doc, input] of [['patch', source, original], ['create', target, blank]]) {
      const expected = role === 'create' ? effect : { ...effect, advanceAfterMs: 4321 };
      assert.deepEqual(read(doc).transition, expected);
      for (const mode of archiveModes) {
        const name = entry.key + '-' + role + '-' + mode + '.pptx';
        const part = page(doc).partPath;
        const bytes = writeCopy(doc, join(output, name), mode, part);
        assert.deepEqual(changedParts(input, bytes), [part]);
        const hash = entry.outputs[role + '-' + mode];
        const historical = stored(hash);
        for (const data of [bytes, historical]) {
          const cold = open(name, data);
          try {
            const actual = read(cold);
            assert.deepEqual(actual.transition, expected);
            assert.equal(actual.transitionPlayback.writable, true);
            if (entry.fallback && role === 'patch') assert.equal(actual.transitionFallback.type, entry.fallback.type);
            assert.equal(cold.state().dirty, false);
            assert.equal(sha256(cold.serialize()), sha256(data));
          } finally { cold.close(); }
        }
        writes.push({ name, part, historical: hash, actual: sha256(bytes) });
      }
    }
    assert.deepEqual(stored(entry.sha256), original);
    assert.deepEqual(stored(examples.get('F05').sha256), blank);
  } finally {
    target.close();
    source.close();
  }
});

test('Unsupported options leave the transition and history intact', () => {
  const doc = open('guard.pptx', stored(examples.get('F20').sha256));
  try {
    for (const invalid of [
      { type: 'prism', direction: 'lu' }, { type: 'prstTrans', preset: 'unknown' },
      { type: 'doors', isInverted: true }, { type: 'prstTrans', preset: 'airplane', invX: 'yes' },
    ]) rejectEdit(doc, change(doc, invalid));
  } finally { doc.close(); }
});

test('Every gallery operation has two closed results', () => {
  assert.equal(writes.length, 120);
  assert.deepEqual(readFileSync(join(directory, 'gallery.json')), manifest);
  writeFileSync(join(output, 'report.json'), JSON.stringify({ build: buildId(), writes }, null, 2) + '\n');
});
