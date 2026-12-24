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
// Reopen the actual intermediate package before issuing the second edit.
import assert from 'node:assert/strict';
import { mkdtempSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve, sep } from 'node:path';
import { gunzipSync } from 'node:zlib';
import { buildId, documentSamples } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2], 'Pass the slide visibility manifest and optional case IDs');
const index = resolve(process.argv[2]), only = process.argv.slice(3);
const { fixtures, output: folder, sample } = documentSamples('pptx', 'visibility-roundtrip');
const output = mkdtempSync(join(folder,'run-'));
const { createPptxDocumentSession: open } = await session();
const bytes = path => readFileSync(path);
const manifest = bytes(index);
const cases = JSON.parse(manifest).records.filter(row => !only.length || only.includes(row.id));
assert.equal(cases.length, only.length || 257);
assert.equal(new Set(cases.map(row => row.id)).size, cases.length);
const rejected = new Map([['P029', 'invalid-signature'], ['P030', 'invalid-signature'],
  ['P151', 'broken-relationship'], ['P152', 'unavailable-markup-namespace'], ['P153', 'invalid-archive']]);
const readonly = new Set(['P086', 'P213', 'P214', 'P215', 'P216', 'P217']);
// Only these two original test decks have a published sample credential.
const portable = new Map([
  ['P213', 'ecffb33cf98fb84f216d8546d7feadbd68c57642af3e9ddfddc329476697ec93'],
  ['P217', 'e10fe1b923c5ffe0b16db46e7f23a0ed2574d223af87b43388fa05096780c788'],
]);
const build = buildId();
let failed = 0;
const records = [];
const write = (file, data) => writeFileSync(file, data, { flag: 'wx' });
const project = (doc, row, expected, revision) => {
  const view = doc.preview({ view: 'pptx-agent-ast', selector: { scope: 'slide', page: 1, limit: 4 } });
  assert.equal(view.revision, revision);
  assert.equal(view.snapshot, doc.state().id + '@' + revision);
  const slide = view.pptx.slide;
  assert.equal(slide.page, 1);
  assert.equal(slide.sourcePart, row.target);
  assert.equal(slide.hidden, expected);
  assert(slide.slideId);
  return slide;
};

function verify(row, result) {
  assert(/^P\d{3}$/u.test(row.id));
  const src = resolve(fixtures, row.name);
  assert(src.startsWith(resolve(fixtures) + sep));
  const dir = join(output, row.id);
  mkdirSync(dir);
  const original = join(dir, 'S0.pptx');
  write(original, sample(row.name));
  const source = bytes(original);
  assert.equal(source.length, row.bytes);
  assert.equal(sha(source), row.hash);
  result.source = row.hash;
  const name = basename(src);
  if (rejected.has(row.id)) {
    // Raw unencrypted input path only. Password handling has separate tests.
    assert.throws(() => open(name, source), error => {
      result.rejected = error.diagnostic?.code ?? error.name;
      return result.rejected === rejected.get(row.id);
    });
  } else {
    const initial = row.originalHidden;
    assert.equal(typeof initial, 'boolean');
    const guarded = readonly.has(row.id), authorized = portable.has(row.id);
    if (authorized) assert.equal(portable.get(row.id), row.hash);
    assert.equal(!!row.done, !guarded);
    const session = (file, hidden, run) => {
      const input = bytes(file);
      const doc = open(name, input);
      try {
        assert.equal(doc.state().dirty, false);
        assert.deepEqual(doc.serialize(), input);
        const slide = project(doc, row, hidden, 0);
        result.slideId ??= slide.slideId;
        assert.equal(slide.slideId, result.slideId);
        result.noopChecks++;
        const command = { kind: 'presentation.setSlideHidden', slideId: slide.slideId, hidden: !hidden };
        if (guarded) {
          const previous = doc.ast();
          const reason = row.id === 'P086' ? /digitally signed/u
            : row.id === 'P214' ? /修改密码验证方式不受支持/u : { code: 'pptx-modify-password-required' };
          assert.throws(() => doc.preflight(command), reason);
          assert.throws(() => doc.apply(command, { baseRevision: 0 }), reason);
          assert.strictEqual(previous, doc.ast());
          assert(!doc.state().dirty && !doc.state().canUndo);
          assert.deepEqual(doc.serialize(), input);
          result.protected = true;
          if (!authorized || !run) return;
          doc.assertEditable('Mokrew 口令🧪 sample');
          assert.strictEqual(doc.ast(), previous);
          assert.equal(doc.state().revision, 0);
          assert(!doc.state().dirty && !doc.state().canUndo);
          result.authorizations = (result.authorizations ?? 0) + 1;
        }
        return run?.(doc, slide, input, command);
      } finally {
        doc.close();
        assert.deepEqual(bytes(file), input);
      }
    };
    const produce = prefix => {
      const file = prefix ? join(dir, prefix + '.pptx') : original;
      const before = prefix ? !initial : initial;
      session(file, before, (doc, slide, input, command) => {
        const previous = doc.ast();
        const plan = doc.preflight(command, { baseRevision: 0 });
        assert(plan.changed && !doc.state().dirty);
        assert.strictEqual(previous, doc.ast());
        const committed = doc.apply(structuredClone(command), { baseRevision: 0 });
        const updated = doc.ast();
        assert.notStrictEqual(updated, previous);
        assert.equal(committed.revision, 1);
        assert.deepEqual(committed.affectedSlideIds, [slide.slideId]);
        assert.deepEqual(committed.changedParts, [row.target]);
        assert(doc.state().dirty);
        const live = project(doc, row, !before, 1);
        assert.equal(live.slideId, slide.slideId);
        assert(doc.undo());
        assert.strictEqual(doc.ast(), previous);
        assert(!doc.state().dirty && !doc.state().canUndo && doc.state().canRedo);
        assert.deepEqual(project(doc, row, before, 2), slide);
        assert.deepEqual(doc.serialize(), input);
        assert(doc.redo());
        assert.strictEqual(doc.ast(), updated);
        assert(doc.state().dirty && !doc.state().canRedo);
        assert.deepEqual(project(doc, row, !before, 3), live);
        const operation = { from: prefix || 'S0', before, hidden: !before, revision: committed.revision,
          retained: committed.affectedSlideIds === plan.affectedSlideIds, undo: 2, redo: 3, outputs: {} };
        result.operations.push(operation);
        for (const [suffix, archiveMode] of [['I', 'incremental'], ['F', 'full']]) {
          const target = prefix + suffix;
          const path = join(dir, target + '.pptx');
          const binary = doc.serialize({ archiveMode });
          const details = doc.lastCompilation();
          assert.equal(details.revision, 3);
          assert.equal(details.archiveMode, archiveMode);
          assert.deepEqual(details.changedParts, [row.target]);
          write(path, binary);
          assert.deepEqual(bytes(path), binary);
          operation.outputs[target] = { requested: archiveMode, ...details, sha256: sha(binary), bytes: binary.length };
        }
        doc.acceptSaved(doc.outputReceipt());
        assert.equal(doc.state().dirty, false);
      });
    };
    produce('');
    if (!guarded || authorized) {
      for (const mode of ['I', 'F']) {
        produce(mode);
        for (const second of ['I', 'F']) session(join(dir, mode + second + '.pptx'), initial);
      }
    }
    if (authorized) {
      assert.equal(result.authorizations, 3);
      assert.equal(result.noopChecks, 7);
    }
  }
  assert.equal(sha(sample(row.name)), row.hash);
  assert.deepEqual(bytes(original), source);
  result.ok = true;
}
for (const row of cases) {
  const result = { id: row.id, noopChecks: 0, operations: [] };
  records.push(result);
  try { verify(row, result) }
  catch (error) {
    result.ok = false;
    result.error = String(error.message).slice(0, 420);
    result.at = String(error.stack).split('\n').find(line => line.includes('roundtrip.mjs:'))?.trim();
    console.error(row.id, result.error, result.at);
    failed++;
  }
  if (records.length % 20 === 0) console.log('checked', records.length, 'failed', failed);
}
write(join(output, 'results.json'), JSON.stringify({ build, manifest: sha(manifest), failed, records }) + '\n');
console.log(cases.length, 'cases, failures', failed);
assert.equal(failed, 0);
assert.deepEqual(bytes(index), manifest);
const selected = join(output, 'selected.json');
write(selected, only.length ? JSON.stringify({records:cases}) : manifest);
const editable = cases.filter(row => row.done === true || portable.has(row.id)).length;
if (editable) {
  const proof = join(output, 'packages.json.gz');
  verifyParts('visibility-parts',[fixtures,selected,output,proof],{schemas:false});
  const {summary} = JSON.parse(gunzipSync(bytes(proof)));
  assert.deepEqual(summary.failedCases, []);
  assert.equal(summary.verifiedSourceCopies,editable);
  assert.equal(summary.products,editable * 6);
  assert.equal(summary.binaryChanges,0);
  assert.equal(summary.relationshipChanges,0);
  assert.equal(summary.structuralChanges,0);
  if (!only.length) {
    assert.equal(editable,248);
    assert.equal(summary.authorized,2);
    assert.equal(summary.fullScope,true);
  }
} else {
  assert.ok(only.length > 0);
  assert.ok(records.every(row => !row.operations.length && (row.rejected || row.protected)));
}
