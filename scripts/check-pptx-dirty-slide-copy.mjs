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
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-dirty-slide-copy');
const from = (name, target) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', target)));
const { createPptxDocumentSession } = await from('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { compilePptxArchive } = await from('growth.document.pptx', 'engine/pptxRuntime/compiler/package.js');
const { readOoxmlArchive } = await from('document', 'opc/opc/package.js');
const read = file => readFileSync(join(fixtures, file));
const open = (file, bytes = read(file)) => createPptxDocumentSession(file, bytes);
const slide = (session, id) => session.ast().presentation.slides.find(item => item.id === id);
const shape = (session, slideId, shapeId) => slide(session, slideId).elements.find(item => item.id === shapeId);
const act = (session, command) => {
  assert.equal(session.apply(command).changed, true);
};
const copy = (session, source, name) => {
  act(session, { kind: 'presentation.duplicateSlide', slideId: source, name });
  return session.ast().presentation.slides.at(-1).id;
};
const remove = (session, slideId) => act(session, { kind: 'presentation.deleteSlide', slideId });

async function reopen(session, file, output, verify) {
  const fromAst = compilePptxArchive(session.ast(), readOoxmlArchive(read(file))).bytes;
  const saved = session.save();
  assert.deepEqual(saved, fromAst, 'the AST and authored archive parts compile the complete copy without session history');
  const reopened = open(file, saved);
  try {
    await verify(reopened);
    assert.equal((await reopened.validateSchema({})).invalidParts, 0);
  } finally { reopened.close() }
  mkdirSync(artifacts, { recursive: true });
  writeFileSync(join(artifacts, output), saved);
}

test('PPTX-V010 freezes edited media and subtitle state at copy time, including in a copy of the edited copy', async () => {
  const file = 'pptx-55-audio-video-captions.pptx';
  const session = open(file);
  try {
    const original = session.ast();
    const [first, unaffected] = original.presentation.slides;
    const video = '90';
    const before = shape(session, first.id, video);
    const sourceClip = session.readPreviewResource(before.resourceId).bytes;
    const clip = read('pptx-55-replacement-local.webm');
    const poster = read('pptx-55-replacement-poster.png');
    const caption = read('pptx-55-harbor-english.vtt');
    const on = (slideId, kind, fields) => act(session, { kind: 'presentation.' + kind, slideId, shapeId: video, ...fields });
    on(first.id, 'replaceVideo', { mimeType: 'video/webm', dataBase64: clip.toString('base64') });
    on(first.id, 'setMediaPoster', { poster: { mimeType: 'image/png', dataBase64: poster.toString('base64') } });
    on(first.id, 'addMediaCaption', { label: 'Before first copy', language: 'en-US', dataBase64: caption.toString('base64') });
    act(session, { kind: 'presentation.addVideo', slideId: first.id, shapeId: '92', name: 'New on the source',
      bounds: { x: 400_000, y: 400_000, width: 3_000_000, height: 2_000_000 },
      mimeType: 'video/webm', dataBase64: clip.toString('base64') });
    const edited = session.ast();
    const one = copy(session, first.id, 'WebM at the first copy');
    const afterCopy = session.ast();
    assert.strictEqual(afterCopy.source, original.source);
    assert.strictEqual(slide(session, first.id), edited.presentation.slides[0]);
    assert.strictEqual(slide(session, unaffected.id), unaffected);
    assert.equal(shape(session, one, video).meta.nodeId, 'pptx:shape:' + one + ':90');
    assert.ok(session.undo());
    assert.strictEqual(session.ast(), edited);
    assert.ok(session.redo());
    assert.strictEqual(session.ast(), afterCopy);

    on(first.id, 'setMediaPoster', { poster: null });
    on(one, 'replaceVideo', { mimeType: 'video/mp4', dataBase64: sourceClip.toString('base64') });
    on(one, 'addMediaCaption', { label: 'Before chained copy', language: 'fr', dataBase64: caption.toString('base64') });
    const two = copy(session, one, 'MP4 at the second copy');
    on(one, 'setMediaPoster', { poster: null });
    on(two, 'addMediaCaption', { label: 'Only on the chained copy', language: 'de', dataBase64: caption.toString('base64') });
    remove(session, first.id);
    assert.strictEqual(session.ast().source, original.source);
    const left = shape(session, one, video);
    const right = shape(session, two, video);
    assert.deepEqual(session.readPreviewResource(right.posterResourceId).bytes, poster);
    await reopen(session, file, 'pptx-55-dirty-media-copied-and-reopened.pptx', reopened => {
      assert.equal(slide(reopened, first.id), undefined);
      for (const [id, expected] of [[one, left], [two, right]]) {
        const actual = shape(reopened, id, video);
        assert.deepEqual(actual.mediaCaptions, expected.mediaCaptions);
        assert.equal(actual.posterResourceId, expected.posterResourceId);
        assert.deepEqual(reopened.readPreviewResource(actual.resourceId).bytes, sourceClip);
      }
      assert.deepEqual(reopened.readPreviewResource(right.posterResourceId).bytes, poster);
      assert.deepEqual(reopened.readPreviewResource(right.mediaCaptions.at(-1).resourceId).bytes, caption);
      assert.deepEqual(reopened.readPreviewResource(shape(reopened, two, '92').resourceId).bytes, clip);
    });
    const staged = [right.posterResourceId, right.mediaCaptions.at(-1).resourceId, shape(session, two, '92').resourceId];
    const authoredSound = 'ppt/media/harbor-cue.wav';
    const authoredBytes = readOoxmlArchive(read(file)).get(authoredSound);
    assert.ok(authoredBytes);
    remove(session, one);
    remove(session, two);
    await reopen(session, file, 'pptx-55-deleted-dirty-copies-release-unused-resources.pptx', reopened => {
      const parts = reopened.entries();
      for (const part of staged) assert.equal(parts.has(part), false, part);
      assert.deepEqual(parts.get(authoredSound), Buffer.from(authoredBytes));
    });
  } finally { session.close() }
});

test('PPTX-V010 saves the original staged image paint through copy, additional formatting and source deletion', async () => {
  const file = 'pptx-76-native-character-paint.pptx';
  const session = open(file);
  try {
    const initial = session.ast();
    const first = initial.presentation.slides[2];
    const target = first.elements[0].id;
    const image = session.entries().get('ppt/media/textureWitness.png');
    const change = (slideId, style) => act(session, { kind: 'presentation.formatTextRange', slideId, shapeId: target, style });
    const run = (current, id) => shape(current, id, target).textBody.paragraphs[0].runs[0];
    change(first.id, { textPaint: { kind: 'image', mimeType: 'image/png', dataBase64: Buffer.from(image).toString('base64') } });
    const fill = run(session, first.id).textPaint;
    const one = copy(session, first.id, 'Staged image paint');
    change(first.id, { color: '#15816E' });
    change(one, { italic: true });
    const two = copy(session, one, 'Staged image with italic formatting');
    change(one, { color: '#C02561' });
    remove(session, first.id);
    assert.strictEqual(session.ast().source, initial.source);
    assert.ok(Buffer.from(session.readPreviewResource(fill.resourceId).bytes).equals(image));
    assert.equal(run(session, two).textPaint.resourceId, fill.resourceId);
    const survive = run(session, two);
    await reopen(session, file, 'pptx-76-dirty-text-image-copied-and-reopened.pptx', reopened => {
      assert.equal(slide(reopened, first.id), undefined);
      assert.equal(run(reopened, one).textPaint.kind, 'solid');
      assert.equal(run(reopened, one).color, '#C02561');
      assert.equal(run(reopened, two).textPaint.resourceId, fill.resourceId);
      assert.equal(run(reopened, two).italic, survive.italic);
      assert.ok(Buffer.from(reopened.readPreviewResource(fill.resourceId).bytes).equals(image));
    });
    remove(session, one);
    remove(session, two);
    await reopen(session, file, 'pptx-76-deleted-dirty-copies-release-unused-image.pptx', reopened => {
      const parts = reopened.entries();
      assert.equal(parts.has(fill.partPath), false);
      assert.deepEqual(parts.get('ppt/media/textureWitness.png'), image);
    });
  } finally { session.close() }
});

test('PPTX-V010 stores distinct native notes for independently edited source and copied slides', async () => {
  const file = 'pptx-05-hidden-slides-and-notes.pptx';
  const session = open(file);
  try {
    const initial = session.ast();
    const source = initial.presentation.slides[1];
    const note = (slideId, text) => act(session, { kind: 'presentation.setNotesText', slideId, paragraphs: [{ runs: [{ text }] }] });
    note(source.id, 'Notes at the first source revision');
    const one = copy(session, source.id, 'First notes copy');
    note(source.id, 'Notes at a later source revision');
    const two = copy(session, source.id, 'Second notes copy');
    const three = copy(session, one, 'Copy of the original notes');
    note(one, 'Notes independently revised on the first copy');
    assert.strictEqual(session.ast().source, initial.source);
    const retained = [source.id, one, two, three];
    const notes = ['Notes at a later source revision', 'Notes independently revised on the first copy',
      'Notes at a later source revision', 'Notes at the first source revision'];
    await reopen(session, file, 'pptx-05-dirty-notes-copied-and-reopened.pptx', reopened => {
      const reopenedSlides = retained.map(id => slide(reopened, id));
      assert.deepEqual(reopenedSlides.map(item => item.notes.text), notes);
      assert.equal(new Set(reopenedSlides.map(item => item.notes.partPath)).size, retained.length);
    });
  } finally { session.close() }
});

test('PPTX-V010 freezes legacy comment identity and current text in a copy of an unsaved edit', async () => {
  const file = 'pptx-52-native-review-anchors.pptx';
  const session = open(file);
  try {
    const initial = session.ast();
    const source = initial.presentation.slides[1];
    const drawing = '2';
    const revised = 'Copied heading before the source was removed';
    const remark = 'A draft comment recorded before the slide copy';
    act(session, { kind: 'presentation.replaceText', slideId: source.id, search: 'Picture size and selection', replacement: revised });
    act(session, { kind: 'presentation.addComment', slideId: source.id, text: remark,
      authorName: 'Cora Harbor', authorInitials: 'CH', x: 210, y: 140, createdAt: '2026-03-18T10:30:00.000Z' });
    const comment = slide(session, source.id).comments.find(item => item.text === remark);
    const one = copy(session, source.id, 'Copy with a draft legacy review');
    act(session, { kind: 'presentation.formatTextRange', slideId: one, shapeId: drawing, range: { start: 0, end: 6 }, style: { italic: true } });
    const two = copy(session, one, 'Copy before the first review note was edited');
    act(session, { kind: 'presentation.updateComment', slideId: one, authorId: comment.authorId, commentId: comment.id,
      text: 'The first copy was reviewed separately' });
    remove(session, source.id);
    assert.strictEqual(session.ast().source, initial.source);
    await reopen(session, file, 'pptx-52-dirty-text-and-legacy-review-copied-and-reopened.pptx', reopened => {
      for (const id of [one, two]) {
        const textShape = shape(reopened, id, drawing);
        assert.equal(textShape.text, revised);
        assert.equal(textShape.textBody.paragraphs[0].runs[0].italic, true);
        const actual = slide(reopened, id).comments.find(item => item.authorId === comment.authorId);
        assert.equal(actual.id, comment.id);
        assert.equal(actual.authorName, 'Cora Harbor');
        assert.equal(actual.text, id === one ? 'The first copy was reviewed separately' : remark);
      }
      assert.equal(slide(reopened, source.id), undefined);
    });
  } finally { session.close() }
});
