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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from '../document-check.mjs';
import { decks, session } from './support/deck.mjs';

const { read, output: destination, build } = decks('hide-slides');
const { createPptxDocumentSession: open } = await session();
const { applyPptxTransaction: apply } = await installed('growth.document.pptx/dist/engine/pptxRuntime/editor/transaction.js');
const { freezePptxSnapshot: seal } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/immutable.js');
const sha = data => createHash('sha256').update(data).digest('hex');
const name = 'pptx-01-operations-briefing.pptx', input = read(name);
const summary = { build, source: sha(input), cases: [] };
const doc = open(name, input);
try {
  const ast = doc.ast(), state = doc.state();
  const slides = ast.presentation.slides;
  const [a,b,c,d] = slides.map(s => s.id);
  assert.equal(new Set([a,b,c,d]).size, 4);
  assert(slides.every(s => !s.hidden));
  assert.equal(slides[0].showMasterShapes, true);
  const hidden = (slideId, value = true) => ({kind: 'presentation.setSlideHidden', slideId, hidden: value});
  const batch = (...commands) => ({kind: 'document.batch', commands});
  const regular = cmd => batch(...cmd.commands,
    {kind: 'presentation.setSlideMasterShapes', slideId: a, showMasterShapes: true});
  const entries = new Map();
  const snapshot = (ast, revision = 0) => ({ast, sourceEntries: entries, revision});
  const clean = () => {
    assert.strictEqual(doc.ast(), ast);
    assert.deepEqual(doc.state(), state);
  };
  const four = batch(hidden(d), hidden(b), hidden(a), hidden(c));
  const tests = {
    four,
    repeated: batch(hidden(d, false), hidden(a), hidden(a), hidden(c), hidden(a, false), hidden(b), hidden(a)),
    reversed: batch(hidden(b), hidden(a), hidden(a, false), hidden(b, false)),
    unchanged: batch(hidden(a, false), hidden(b, false)),
    limit: batch(...Array.from({length: 1000}, (_, i) => hidden(a, !(i % 2)))),
  };
  for (const [label, commands] of Object.entries(tests)) {
    // The 1000-step boundary cannot be extended by a sentinel. A pre-sealed
    // snapshot is required for reuse, so a fresh wrapper forces full planning.
    const ordinary = label === 'limit'
      ? apply(snapshot({...ast}), commands)
      : apply(snapshot(ast), regular(commands));
    const candidate = apply(snapshot(ast), commands);
    assert.deepEqual(candidate, ordinary, label);
    assert.strictEqual(candidate.sourceEntries, entries);
    assert(Object.isFrozen(candidate.ast.presentation.slides));
    assert(Object.isFrozen(candidate.result.affectedSlideIds));
    assert.equal(candidate.result.inverse.commands.length, candidate.operations.length);
    assert.deepEqual(doc.preflight(commands), candidate.result);
    clean();
    summary.cases.push({label, ordinals: candidate.operations.map(op => op.ordinal),
      changed: candidate.result.affectedSlideIds, receipt: sha(JSON.stringify(candidate.result))});
  }
  assert.deepEqual(summary.cases[1].ordinals, [2, 4, 5, 6, 7]);
  assert.deepEqual(summary.cases[0].changed, [a,b,c,d]);
  for (const [command, error] of [
    [batch(...four.commands, hidden('987654321')), /not found/u],
    [batch(...four.commands, hidden(a, 0)), /boolean/u],
    [batch(hidden(a), {...hidden(b), expectedTarget: {}}), /重新定位/u],
    [batch(...tests.limit.commands, hidden(b)), /1,000/u],
  ]) {
    assert.throws(() => doc.apply(command, {baseRevision: 0}), error);
    clean();
  }
  for (const at of [1, 3, 5, 6]) {
    let calls = 0;
    const signal = {throwIfAborted() { if (++calls === at) throw new Error('stop batch'); }};
    assert.throws(() => doc.apply(four, {baseRevision: 0, signal}), /stop batch/u);
    assert.equal(calls, at);
    clean();
  }
  const altered = updates => seal({...ast, presentation: {...ast.presentation, ...updates}});
  for (const prop of ['id', 'partPath']) {
    const invalid = slides.slice();
    invalid[3] = {...slides[3], [prop]: slides[2][prop]};
    const malformed = altered({slides: invalid});
    assert.throws(() => apply(snapshot(malformed), batch(hidden(a, false), hidden(a), hidden(b))),
      /Duplicate PPTX slide identity or path/u);
  }
  const pkg = ast.presentation.package;
  const signed = altered({package: {...pkg, specialParts: {...pkg.specialParts, signatures: ['test-signature']}}});
  assert.throws(() => apply(snapshot(signed), four), /digitally signed/u);
  const marked = altered({package: {...pkg, properties: {...pkg.properties,
    custom: [{name: '_MarkAsFinal', value: true}]}}});
  assert.throws(() => apply(snapshot(marked), four), /定稿/u);
  const retired = seal({...ast, retiredIdentities: {slides: ['99999'], shapes: {[a]: ['100000']}}});
  const branch = apply(snapshot(retired), four);
  assert.deepEqual(branch, apply(snapshot(retired), regular(four)));
  assert.deepEqual(branch.ast.retiredIdentities, retired.retiredIdentities);
  clean();

  const retry = {baseRevision: 0, requestId: 'four-page-test'};
  const receipt = doc.apply(four, retry);
  const committed = doc.ast();
  assert.strictEqual(doc.apply(four, retry), receipt);
  assert.throws(() => doc.apply(tests.repeated, retry), /already used/u);
  assert.throws(() => doc.apply(four, {baseRevision: 0}), /stale/u);
  assert.equal(doc.state().revision, 1);
  assert.strictEqual(doc.ast(), committed);
  assert.deepEqual(receipt.changedParts, [3,1,0,2].map(i => slides[i].partPath));
  assert.deepEqual(receipt.affectedSlideIds, [a,b,c,d]);
  assert.deepEqual(receipt.inverse.commands, [c,a,b,d].map(id => hidden(id, false)));
  for (const [index, page] of committed.presentation.slides.entries()) {
    assert.equal(page.hidden, index < 4);
    assert.strictEqual(page.elements, slides[index].elements);
    if (index >= 4) assert.strictEqual(page, slides[index]);
  }
  assert(doc.undo());
  assert(!doc.undo());
  assert.strictEqual(doc.ast(), ast);
  assert(!doc.state().dirty);
  const undone = doc.state();
  assert.throws(() => doc.apply(batch(...four.commands, hidden('987654321'))), /not found/u);
  assert.deepEqual(doc.state(), undone);
  assert(doc.redo());
  assert(!doc.redo());
  assert.strictEqual(doc.ast(), committed);
  const reopenedPath = join(destination, name);
  const actual = doc.save();
  writeFileSync(reopenedPath, actual, {flag: 'wx'});
  const disk = readFileSync(reopenedPath);
  assert.equal(sha(actual), sha(disk));
  const control = open(name, input), reopened = open(name, disk);
  try {
    control.apply(regular(four));
    assert.equal(sha(control.save()), sha(disk));
    assert.deepEqual(reopened.ast().presentation.slides.map(s => [s.id,s.hidden]),
      slides.map((s,i) => [s.id, i < 4]));
    assert(!reopened.state().dirty);
  } finally {
    control.close();
    reopened.close();
  }
  assert.equal(sha(read(name)), summary.source);
  summary.saved = sha(disk);
  summary.guards = ['invalid-tail', 'invalid-value', 'locator', 'batch-limit', 'cancel-1-3-5-6',
    'duplicate-id', 'duplicate-path', 'signature-flag', 'final', 'retired', 'retries', 'undo-redo', 'disk-reopen'];
  writeFileSync(join(destination, 'receipt.json'), JSON.stringify(summary) + '\n', {flag: 'wx'});
  console.log(summary.cases.length, 'differential cases,', summary.guards.length, 'guards, output', summary.saved);
} finally {
  doc.close();
}
