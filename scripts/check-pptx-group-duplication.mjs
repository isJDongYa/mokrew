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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-group-duplication');
const from = (name, target) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', target)));
const { createPptxDocumentSession } = await from('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { compilePptxArchive } = await from('growth.document.pptx', 'engine/pptxRuntime/compiler/package.js');
const { readOoxmlArchive, readArchiveText } = await from('document', 'opc/opc/package.js');
const fixture = 'pptx-85-nested-connected-drawing-groups.pptx';
const original = () => readFileSync(join(fixtures, fixture));
const open = (bytes = original()) => createPptxDocumentSession(fixture, bytes);
const witnessName = 'Nested connection witness';
const outerName = 'Checkpoint assembly';
const innerName = 'Intake and review';
const page = session => session.ast().presentation.slides.find(slide => slide.name === witnessName);
const take = (nodes, name) => {
  for (const node of nodes) {
    if (node.name === name) return node;
    const nested = node.children && take(node.children, name);
    if (nested) return nested;
  }
};
const byName = (session, name) => take(page(session).elements, name);
const action = (session, kind, fields) => session.apply({ kind: 'presentation.' + kind, slideId: page(session).id, ...fields });
const bounds = (x, y, width, height) => ({ x, y, width, height });
const changed = (session, kind, fields) => assert.equal(action(session, kind, fields).changed, true);

async function generateFixture() {
  const base = 'pptx-18-canvas-geometry-and-groups.pptx';
  const session = createPptxDocumentSession(base, readFileSync(join(fixtures, base)));
  try {
    session.apply({ kind: 'presentation.addSlide', name: witnessName });
    const shape = (id, name, text, area, color) => {
      changed(session, 'addShape', { shapeId: id, name, preset: 'rect', bounds: area });
      changed(session, 'setShapeStyle', { shapeId: id, fill: { color } });
      changed(session, 'setShapeText', { shapeId: id, paragraphs: [{ runs: [{ text, color: '#FFFFFF', bold: true, fontSize: 18 }] }] });
    };
    const connector = (id, name, area, start, end) => {
      changed(session, 'addConnector', { shapeId: id, name, preset: 'straightConnector1', bounds: area });
      changed(session, 'setConnectorConnections', { shapeId: id,
        startConnection: { shapeId: start, index: 1 }, endConnection: { shapeId: end, index: 3 } });
      changed(session, 'setShapeStyle', { shapeId: id, line: { color: '#954621', width: 4 } });
    };
    shape('71', 'Blueprint intake', 'Blueprint intake', bounds(840000, 1700000, 1800000, 968000), '#166758');
    shape('72', 'Quality review', 'Quality review', bounds(3300000, 1700000, 1750000, 968000), '#375999');
    connector('73', 'Internal workflow', bounds(2640000, 2190000, 660000, 10000), '71', '72');
    shape('75', 'External dispatch', 'Dispatch', bounds(5360000, 3320000, 1390000, 884000), '#784E33');
    shape('76', 'Assembly heading', 'CHECKPOINT ASSEMBLY', bounds(840000, 739000, 4210000, 629000), '#314C51');
    connector('77', 'Connection outside assembly', bounds(5050000, 2210000, 320000, 1550000), '72', '75');
    changed(session, 'groupShapes', { shapeIds: ['71','72','73'], name: innerName });
    const inner = byName(session, innerName);
    changed(session, 'groupShapes', { shapeIds: [inner.id, '76','77'], name: outerName });
    const bytes = session.save();
    const verified = open(bytes);
    try {
      assert.equal((await verified.validateSchema({})).invalidParts, 0);
      assert.equal(byName(verified, 'Internal workflow').endConnection.shapeId, '72');
      assert.equal(byName(verified, 'Connection outside assembly').endConnection.shapeId, '75');
    } finally { verified.close() }
    writeFileSync(join(fixtures, fixture), bytes, { flag: 'wx' });
  } finally { session.close() }
}

function flatten(shapes) {
  return shapes.flatMap(shape => [shape, ...flatten(shape.children ?? [])]);
}

function connections(group) {
  const list = flatten([group]);
  const intake = list.find(item => item.name === 'Blueprint intake');
  const review = list.find(item => item.name === 'Quality review');
  const internal = list.find(item => item.name === 'Internal workflow');
  const external = list.find(item => item.name === 'Connection outside assembly');
  assert.equal(internal.startConnection.shapeId, intake.id);
  assert.equal(internal.endConnection.shapeId, review.id);
  if (external) {
    assert.equal(external.startConnection.shapeId, review.id);
    assert.equal(external.endConnection.shapeId, '75');
  }
  return { intake, review, internal, external };
}

if (process.argv.includes('--generate')) {
  await generateFixture();
} else {
  test('PPTX-E516 copies groups and nested groups in the live AST, reserving all identities and preserving endpoints', async () => {
    const session = open();
    try {
      const initialSource = session.ast().source;
      const outer = byName(session, outerName);
      const inner = byName(session, innerName);
      const source = connections(outer);
      const retired = '90';
      changed(session, 'addShape', { shapeId: retired, name: 'Temporary allocator witness', preset: 'rect', bounds: bounds(50,50,200,200) });
      changed(session, 'deleteShape', { shapeId: retired });
      assert.ok(session.ast().retiredIdentities.shapes[page(session).id].includes(retired));
      const baseline = session.ast();
      const receipt = action(session, 'duplicateShape', { shapeId: outer.id, name: 'Copied checkpoint assembly', offsetX: 2250000, offsetY: 2600000 });
      const copy = byName(session, 'Copied checkpoint assembly');
      const ids = flatten([copy]).map(item => item.id);
      assert.ok(!ids.includes(retired));
      assert.ok(ids.every(id => !flatten([outer]).some(node => node.id === id)));
      assert.ok(ids.every(id => receipt.changedNodeIds.includes('pptx:shape:' + page(session).id + ':' + id)));
      assert.strictEqual(session.ast().source, baseline.source);
      assert.strictEqual(session.ast().presentation.slides[0], baseline.presentation.slides[0]);
      assert.strictEqual(baseline.source, initialSource, 'inserting and retiring an identity must preserve the source snapshot');
      assert.deepEqual([copy.bounds.x - outer.bounds.x, copy.bounds.y - outer.bounds.y], [2250000,2600000]);
      const duplicated = connections(copy);
      assert.notEqual(duplicated.internal.startConnection.shapeId, source.internal.startConnection.shapeId);
      const cursor = session.ast();
      assert.ok(session.undo());
      assert.strictEqual(session.ast(), baseline);
      assert.ok(session.redo());
      assert.strictEqual(session.ast(), cursor);
      changed(session, 'duplicateShape', { shapeId: inner.id, name: 'Duplicated nested workflow', offsetY: 1350000 });
      const nested = byName(session, 'Duplicated nested workflow');
      assert.equal(byName(session, outerName).children.some(item => item.id === nested.id), true);
      connections(nested);
      await roundTrip(session, 'pptx-85-copied-nested-connector-groups.pptx', current => {
        connections(byName(current, outerName));
        connections(byName(current, 'Copied checkpoint assembly'));
        connections(byName(current, 'Duplicated nested workflow'));
        assert.ok(current.ast().retiredIdentities.shapes[page(current).id].includes(retired));
        assert.deepEqual(flatten(page(current).elements).map(item => item.id),
          flatten(page(session).elements).map(item => item.id));
      }, baseline);
    } finally { session.close() }
  });

  test('PPTX-E516 captures unsaved text, shape formatting and endpoint state at the copy boundary', async () => {
    const session = open();
    try {
      const initial = session.ast();
      const originalGroup = byName(session, outerName);
      const original = connections(originalGroup);
      const label = (shapeId, text) => changed(session, 'setShapeText', { shapeId, paragraphs: [{ runs: [{ text }] }] });
      label(original.intake.id, 'Intake at the copy point');
      changed(session, 'setShapeStyle', { shapeId: original.review.id, fill: { color: '#2F7159' } });
      changed(session, 'formatTextRange', { shapeId: original.review.id, style: { italic: true } });
      changed(session, 'setConnectorConnections', { shapeId: original.internal.id,
        startConnection: { shapeId: original.intake.id, index: 2 }, endConnection: { shapeId: original.review.id, index: 3 } });
      const draft = session.ast();
      assert.throws(() => session.apply({ kind: 'document.batch', commands: [
        { kind: 'presentation.duplicateShape', slideId: page(session).id, shapeId: originalGroup.id, name: 'Rolled back group' },
        { kind: 'presentation.duplicateShape', slideId: page(session).id, shapeId: originalGroup.id, offsetX: 2.5 },
      ] }), /offsets must be safe integers/u);
      assert.strictEqual(session.ast(), draft);
      changed(session, 'duplicateShape', { shapeId: originalGroup.id, name: 'Snapshot of the edited checkpoint' });
      const copy = byName(session, 'Snapshot of the edited checkpoint');
      const next = connections(copy);
      assert.equal(next.intake.text, 'Intake at the copy point');
      label(original.intake.id, 'Source-only intake change');
      changed(session, 'formatTextRange', { shapeId: next.intake.id, style: { italic: true } });
      changed(session, 'setShapeStyle', { shapeId: original.review.id, fill: { color: '#A61F51' } });
      changed(session, 'setConnectorConnections', { shapeId: next.internal.id,
        startConnection: { shapeId: next.intake.id, index: 0 }, endConnection: { shapeId: next.review.id, index: 1 } });
      changed(session, 'duplicateSlide', { name: 'Slide copied with its unsaved group edits' });
      assert.strictEqual(session.ast().source, initial.source);
      await roundTrip(session, 'pptx-85-independent-copy-edit-and-reopen.pptx', reopened => {
        const left = connections(byName(reopened, outerName));
        const right = connections(byName(reopened, 'Snapshot of the edited checkpoint'));
        assert.equal(left.intake.text, 'Source-only intake change');
        assert.equal(right.intake.text, 'Intake at the copy point');
        assert.equal(right.intake.textBody.paragraphs[0].runs[0].italic, true);
        assert.equal(left.review.fill.color, '#A61F51');
        assert.equal(right.review.fill.color, '#2F7159');
        assert.equal(right.review.textBody.paragraphs[0].runs[0].italic, true);
        assert.deepEqual([left.internal.startConnection.index, right.internal.startConnection.index], [2, 0]);
        const copiedSlide = reopened.ast().presentation.slides.at(-1);
        assert.equal(copiedSlide.name, 'Slide copied with its unsaved group edits');
        assert.equal(connections(take(copiedSlide.elements, copy.name)).intake.text, 'Intake at the copy point');

      });
    } finally { session.close() }
  });

  test('PPTX-E516 keeps grouped media and caption bindings independent of edits before and after duplication', async () => {
    const file = 'pptx-55-audio-video-captions.pptx';
    const session = createPptxDocumentSession(file, readFileSync(join(fixtures, file)));
    const slide = current => current.ast().presentation.slides[0];
    const video = (current, name) => take(slide(current).elements, name).children.find(item => item.type === 'video');
    const act = (kind, params) => assert.equal(session.apply({ kind: 'presentation.' + kind, slideId: slide(session).id, ...params }).changed, true);
    try {
      const authored = session.readPreviewResource(slide(session).elements.find(item => item.id === '90').resourceId).bytes;
      const replacement = readFileSync(join(fixtures, 'pptx-55-replacement-local.webm'));
      const caption = readFileSync(join(fixtures, 'pptx-55-harbor-english.vtt'));
      act('addShape', { shapeId: '97', name: 'Video label', preset: 'rect', bounds: bounds(230000,250000,600000,300000) });
      act('groupShapes', { shapeIds: ['90','97'], name: 'Media source group' });
      const baseline = session.ast();
      const source = take(slide(session).elements, 'Media source group');
      act('duplicateShape', { shapeId: source.id, name: 'Original MP4 group' });
      act('replaceVideo', { shapeId: '90', mimeType: 'video/webm', dataBase64: replacement.toString('base64') });
      act('addMediaCaption', { shapeId: '90', label: 'Grouped verification caption', language: 'en', dataBase64: caption.toString('base64') });
      act('duplicateShape', { shapeId: source.id, name: 'Unsaved WebM and caption group' });
      act('replaceVideo', { shapeId: '90', mimeType: 'video/mp4', dataBase64: authored.toString('base64') });
      const saved = session.save();
      const reopened = createPptxDocumentSession(file, saved);
      try {
        assert.strictEqual(session.ast().source, baseline.source);
        const cleanCopy = video(reopened, 'Original MP4 group');
        const stagedCopy = video(reopened, 'Unsaved WebM and caption group');
        assert.deepEqual(reopened.readPreviewResource(cleanCopy.resourceId).bytes, authored);
        assert.deepEqual(reopened.readPreviewResource(stagedCopy.resourceId).bytes, replacement);
        assert.equal(stagedCopy.mediaCaptions.at(-1).label, 'Grouped verification caption');
        assert.deepEqual(reopened.readPreviewResource(stagedCopy.mediaCaptions.at(-1).resourceId).bytes, caption);
        assert.notEqual(stagedCopy.relationshipId, video(reopened, 'Media source group').relationshipId);
        assert.equal((await reopened.validateSchema({})).invalidParts, 0);
        mkdirSync(output, { recursive: true });
        writeFileSync(join(output, 'pptx-55-copied-groups-with-independent-media.pptx'), saved);
      } finally { reopened.close() }
    } finally { session.close() }
  });
}

async function roundTrip(session, filename, verify, baseline) {
  const bytes = session.save();
  if (!baseline) assert.deepEqual(compilePptxArchive(session.ast(), readOoxmlArchive(original())).bytes, bytes);
  const saved = open(bytes);
  try {
    verify(saved);
    assert.equal((await saved.validateSchema({})).invalidParts, 0);
    const markup = readArchiveText(saved.entries(), page(saved).partPath);
    assert.match(markup, /<p:grpSp\b/u);
    assert.match(markup, /<a:stCxn\b/u);
    assert.match(markup, /<a:endCxn\b/u);
  } finally { saved.close() }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, filename), bytes);
}
