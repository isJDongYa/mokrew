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
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));

test('PPTX-E273 PPTX-P226 writes a named, looping WAV and stop action through native parts and keeps other slides', async () => {
  const session = createPptxDocumentSession(name, bytes);
  try {
    const [first, source, next, stop] = session.ast().presentation.slides;
    const before = session.entries();
    const start = {
      kind: 'presentation.setSlideTransitionSound', slideId: source.id,
      action: { kind: 'start', name: 'Bell sample', mimeType: 'audio/wav', dataBase64: wave.toString('base64'), loop: true },
    };
    assert.equal(session.apply(start).changed, true);
    const current = session.ast().presentation.slides[1];
    assert.equal(current.transition.type, source.transition.type);
    assert.equal(current.transition.advanceAfterMs, source.transition.advanceAfterMs);
    assert.equal(current.transition.sound.loop, true);
    assert.equal(session.apply({ kind: 'presentation.setSlideTransitionSound', slideId: stop.id, action: { kind: 'stop' } }).changed, true);
    assert.equal(session.state().legacyFallbackCount, 0);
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
