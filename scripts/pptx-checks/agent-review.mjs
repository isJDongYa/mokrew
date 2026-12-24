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
import { after, test } from 'node:test';
import { join } from 'node:path';
import { writeFileSync } from 'node:fs';
import { installed } from '../document-check.mjs';
import { nativeHandoffFixtures } from '../pptx-handoff-fixtures.mjs';
import { mediaCases } from '../pptx-handoff-media.mjs';
import { textCases } from '../pptx-handoff-text.mjs';
import { decks, session } from './support/deck.mjs';

const { build, output, read } = decks('agent-review');
const { createPptxDocumentSession:open } = await session();
const { compareVersions } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/comparison.js');
const { parsePptxDocument } = await installed('growth.document.pptx/dist/engine/pptxRuntime/parser/document.js');
const report = { build, comparison:[], delivery:[] };
after(() => {
  for (const file of [nativeHandoffFixtures.P115, mediaCases.P136, textCases.P092]) read(file);
  writeFileSync(join(output, 'report.json'), JSON.stringify(report, null, 2) + '\n');
});

test('P115 | comparing either direction matches the full AST traversal before and after reordering', t => {
  const input = read(nativeHandoffFixtures.P115), {entries} = parsePptxDocument(input);
  const active = open('active.pptx', input), peer = open('peer.pptx', input);
  t.after(() => { active.close(); peer.close() });
  const query = {scope:'comparison', against:{id:'peer'}, limit:100};
  function compare(stage, reverse = false, selector = query) {
    const [left, right] = reverse ? [peer, active] : [active, peer];
    const {pptx} = left.compare(selector, false, right);
    const version = (doc, {snapshot, origin}) => ({snapshot, origin, ast:doc.ast(), entries});
    const full = compareVersions(version(left, pptx.current), version(right, pptx.baseline), selector, true);
    for (const item of pptx.differences.items) if (item.restore) {
      const {baseRevision, validated, changedNodeIds, ...change} = item.restore;
      assert.equal(validated, true);
      assert.equal(baseRevision, left.state().revision);
      assert.ok(Array.isArray(changedNodeIds));
      item.restore = change;
    }
    assert.deepEqual(pptx, full);
    report.comparison.push({stage, reverse, counts:pptx.counts, total:pptx.differences.total});
    return pptx;
  }
  const initial = compare('original');
  assert.equal(initial.differences.total, 0);
  const {slides, sections} = active.ast().presentation;
  assert.equal(slides.length, 160);
  const slideId = slides[0].id;
  active.apply({kind:'presentation.setSlideHidden', slideId, hidden:!slides[0].hidden});
  assert.equal(compare('hidden').counts.slide, 1);
  compare('hidden', true);
  assert.throws(() => active.compare({...query, snapshot:initial.current.snapshot}, false, peer), /快照/u);
  active.apply({kind:'presentation.moveSection', sectionId:sections[1].id, position:0});
  const moved = compare('reordered');
  assert.equal(moved.counts['slide-moved'], 2);
  assert.equal(moved.counts.slide, 1);
  compare('reordered', true);
  compare('one-slide', false, {...query, slideId});
  compare('next-page', false, {...query, offset:1, limit:2,
    snapshot:moved.current.snapshot, baselineSnapshot:moved.baseline.snapshot});
  assert.throws(() => active.compare(query, false, peer, AbortSignal.abort()), {name:'AbortError'});
  assert.ok(active.undo());
  compare('undo');
  assert.ok(active.redo());
  compare('redo');
});

const delivery = (doc, selector = {}, signal) => doc.preview({view:'pptx-agent-ast', selector:{scope:'delivery', ...selector}, signal});

test('P136 | the delivery cache follows image repair, old reads, cancellation, undo and redo', () => {
  const bytes = read(mediaCases.P136);
  const live = open('live.pptx', bytes), fresh = open('fresh.pptx', bytes, {pageCacheBytes:0});
  const stats = () => live.pageCacheStats();
  function compare(stage, selector) {
    const reply = delivery(live, selector);
    assert.deepEqual(reply.pptx, delivery(fresh, selector).pptx);
    report.delivery.push({stage, total:reply.pptx.issues.total, revision:reply.revision, hits:stats().deliveryHits});
    return reply;
  }
  try {
    const missing = compare('missing');
    assert.equal(missing.pptx.totals['unavailable-image'], 1);
    assert.equal(stats().count, 1);
    assert.equal(compare('missing-page', {page:2, issueKind:'unavailable-image'}).pptx.issues.total, 1);
    assert.equal(stats().deliveryHits, 0);
    compare('first-page', {page:1});
    assert.equal(stats().deliveryHits, 1);
    const image = live.ast().presentation.slides[0].elements[0].resourceId;
    const dataBase64 = Buffer.from(live.readPreviewResource(image).bytes).toString('base64');
    for (const doc of [live, fresh]) doc.apply({kind:'presentation.replaceImage', slideId:'257', shapeId:'5', mimeType:'image/png', dataBase64});
    assert.throws(() => delivery(live, {snapshot:missing.snapshot}), /快照/u);
    assert.equal(compare('repaired').pptx.totals['unavailable-image'], undefined);
    assert.equal(stats().deliveryHits, 1);
    assert.equal(compare('repaired-page', {page:2}).pptx.issues.items.length, 0);
    assert.equal(stats().deliveryHits, 2);
    compare('filtered', {issueKind:'unavailable-image'});
    const before = stats();
    assert.throws(() => delivery(live, {issueKind:'unknown'}));
    assert.throws(() => delivery(live, {page:1}, AbortSignal.abort()), {name:'AbortError'});
    assert.throws(() => delivery(live, {offset:1}));
    assert.ok(delivery(live, {page:2, compareSaved:true}).pptx.visualChanges.length);
    assert.deepEqual(stats(), before);
    for (const doc of [live, fresh]) assert.ok(doc.undo());
    compare('undo');
    for (const doc of [live, fresh]) assert.ok(doc.redo());
    compare('redo');
    assert.equal(stats().deliveryHits, before.deliveryHits);
    assert.equal(fresh.pageCacheStats().count, 0);
    live.clearPageCache({fonts:true});
    assert.equal(stats().bytes, 0);
    compare('refill');
  } finally { live.close(); fresh.close() }
  assert.equal(stats().count, 0);
});

test('P092 | mutating a delivered issue cannot change subsequent replies', t => {
  const doc = open(textCases.P092, read(textCases.P092));
  t.after(() => doc.close());
  const inspect = () => delivery(doc, {page:1}).pptx;
  const first = inspect(), second = inspect();
  assert.deepEqual(second, first);
  assert.ok(second.issues.items.length);
  second.issues.items[0].code = 'mutated';
  assert.notEqual(first.issues.items[0].code, 'mutated');
  assert.deepEqual(inspect(), first);
  assert.equal(doc.pageCacheStats().deliveryHits, 2);
  report.delivery.push({stage:'isolated', total:first.issues.total, hits:doc.pageCacheStats().deliveryHits});
});
