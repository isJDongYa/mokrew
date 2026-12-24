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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-transition-sound');
const name = join(fixtures, 'pptx-47-transition-directions-and-morph.pptx');
const bytes = readFileSync(name);
const wave = readFileSync(join(fixtures, 'pptx-53-harbor-cue.wav'));
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));

test('PPTX-E273 PPTX-P226 writes a named, looping WAV and stop action through native parts and keeps other slides', async () => {
  const session = createPptxDocumentSession(name, bytes);
  try {
    const initial = session.ast();
    const [first, source, next, stop] = initial.presentation.slides;
    const before = session.entries();
    assert.equal(first.transition.sound.name, 'harbor-cue.wav');
    assert.deepEqual(session.readPreviewResource(first.transition.sound.resourceId).bytes, before.get(first.transition.sound.resourceId));
    const start = {
      kind: 'presentation.setSlideTransitionSound', slideId: source.id,
      action: { kind: 'start', name: 'Bell sample', mimeType: 'audio/wav', dataBase64: wave.toString('base64'), loop: true },
    };
    assert.equal(session.apply(start).changed, true);
    const current = session.ast().presentation.slides[1];
    assert.equal(session.ast().source, initial.source);
    assert.equal(session.ast().presentation.slides[2], next);
    assert.equal(current.transition.type, source.transition.type);
    assert.equal(current.transition.advanceAfterMs, source.transition.advanceAfterMs);
    assert.equal(current.transition.sound.loop, true);
    assert.deepEqual(session.readPreviewResource(current.transition.sound.resourceId).bytes, wave);
    assert.deepEqual(session.preview({ view: 'pptx-agent-ast', selector: { scope: 'timing', slideId: source.id } }).pptx.transition.sound,
      current.transition.sound, 'Agent reads the current unsaved cue');
    assert.equal(session.apply({ kind: 'presentation.setSlideTransitionSound', slideId: stop.id, action: { kind: 'stop' } }).changed, true);
    const result = session.serialize();
    mkdirSync(output, { recursive: true });
    const path = join(output, 'pptx-53-transition-sound-ast-reopened.pptx');
    writeFileSync(path, result);
    const reopened = createPptxDocumentSession(path, readFileSync(path));
    try {
      const deck = reopened.ast().presentation.slides;
      assert.equal(deck[0].transition.sound.relationshipId, first.transition.sound.relationshipId);
      assert.equal(deck[1].transition.sound.name, 'Bell sample');
      assert.equal(deck[1].transition.sound.loop, true);
      assert.equal(deck[2].transition.type, next.transition.type);
      assert.equal(deck[2].transition.sound, undefined);
      assert.equal(deck[3].transition.stopSound, true);
      assert.deepEqual(reopened.readPreviewResource(deck[1].transition.sound.resourceId).bytes, wave);
      const parts = reopened.entries();
      assert.deepEqual(parts.get(first.partPath), before.get(first.partPath));
      assert.deepEqual(parts.get(next.partPath), before.get(next.partPath));
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      assert.equal(reopened.apply({ kind: start.kind, slideId: source.id, action: null }).changed, true);
      assert.equal(reopened.ast().presentation.slides[1].transition.sound, undefined);
      assert.ok(!reopened.entries().has(deck[1].transition.sound.resourceId));
      assert.ok(reopened.undo());
      assert.equal(reopened.ast().presentation.slides[1].transition.sound.name, 'Bell sample');
    } finally { reopened.close() }
  } finally { session.close() }
});

test('copies unsaved native cues with fallback branches and retains a shared WAV until its last use', async () => {
  const session = createPptxDocumentSession(name, bytes);
  try {
    const initial = session.ast();
    const [, target, source] = initial.presentation.slides;
    const changeSound = (slideId, action) => ({ kind: 'presentation.setSlideTransitionSound', slideId, action });
    const start = { kind: 'start', name: 'Looped Morph cue', mimeType: 'audio/wav', dataBase64: wave.toString('base64'), loop: true };
    assert.throws(() => session.apply({ kind: 'document.batch', commands: [
      changeSound(source.id, start), changeSound(target.id, { ...start, dataBase64: 'bad=' }),
    ] }), /RIFF and WAVE signatures/u);
    assert.equal(session.ast(), initial);
    assert.equal(session.apply(changeSound(source.id, start)).changed, true);
    const live = session.ast().presentation.slides[2];
    const { resourceId } = live.transition.sound;
    assert.equal(live.transitionFallback.sound.resourceId, resourceId);
    assert.equal(session.apply({ kind: 'presentation.applySlideTransition', sourceSlideId: source.id, targetSlideIds: [target.id] }).changed, true);
    assert.equal(session.apply({ kind: 'presentation.duplicateSlide', slideId: source.id }).changed, true);
    const duplicated = session.ast().presentation.slides.find(slide => !initial.presentation.slides.some(({ id }) => id === slide.id));
    assert.equal(duplicated.transition.sound.resourceId, resourceId);
    assert.equal(session.apply(changeSound(source.id, null)).changed, true);
    assert.ok(session.entries().has(resourceId));
    assert.equal(session.ast().source, initial.source);
    const path = join(output, 'pptx-53-transition-sound-shared-reopened.pptx');
    mkdirSync(output, { recursive: true });
    writeFileSync(path, session.serialize());
    const reopened = createPptxDocumentSession(path, readFileSync(path));
    try {
      const slides = reopened.ast().presentation.slides;
      assert.equal(slides.find(({ id }) => id === source.id).transition.sound, undefined);
      for (const id of [duplicated.id, target.id]) {
        const slide = slides.find(item => item.id === id);
        assert.equal(slide.transition.type, 'morph');
        assert.equal(slide.transitionFallback.type, 'fade');
        assert.equal(slide.transition.sound.resourceId, resourceId);
        assert.equal(slide.transitionFallback.sound.resourceId, resourceId);
        assert.deepEqual(reopened.readPreviewResource(resourceId).bytes, wave);
      }
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      assert.equal(reopened.apply(changeSound(duplicated.id, null)).changed, true);
      assert.ok(reopened.entries().has(resourceId));
      assert.equal(reopened.apply(changeSound(target.id, null)).changed, true);
      assert.ok(!reopened.entries().has(resourceId));
      assert.ok(!reopened.ast().resourcePaths.includes(resourceId));
    } finally { reopened.close() }
  } finally { session.close() }
});
