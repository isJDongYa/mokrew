import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-animation-edit');
const fixture = join(fixtures, 'pptx-58-native-animation-cues-and-paragraphs.pptx');
const engine = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { createPptxDocumentSession } = await import(pathToFileURL(engine));
const original = readFileSync(fixture);

test('PPTX-E278–E290 and E292 edit native timing behavior, reorder and remove while preserving unedited parts', async () => {
  const session = createPptxDocumentSession(fixture, original);
  try {
    const source = session.ast().presentation.slides[0];
    const originalEntries = session.entries();
    const edit = (action, details) => session.apply({ kind: 'presentation.' + action, slideId: source.id, ...details });
    for (const [shapeId, preset, trigger, extra] of [
      ['5', 'fade', 'onClick', { delayMs: 80, durationMs: 600 }],
      ['4', 'change-fill-color', 'withPrevious', { color: '#215faa', delayMs: 80, durationMs: 600 }],
      ['6', 'fade-out', 'afterPrevious', { delayMs: 150, durationMs: 450, repeatTimes: 2 }],
      ['6', 'motion-path', 'shapeClick', { triggerShapeId: '4', durationMs: 900 }],
      ['7', 'appear', 'onClick', { paragraphBuild: 'p' }],
    ]) edit('addAnimation', { shapeId, preset, trigger, ...extra });
    const effects = () => session.ast().presentation.slides[0].animations;
    const motion = effects().find(item => item.preset === 'motion-path');
    const path = 'M 0 0 C 0.02 0.01 0.05 0.15 0.14 0.18 L 0.06 0.24 E';
    edit('updateAnimation', { animationId: motion.id, motionPath: path, accelerate: 30, decelerate: 40 });
    assert.throws(() => edit('updateAnimation', { animationId: motion.id, accelerate: 80 }), /100 percent/u);
    assert.throws(() => edit('updateAnimation', { animationId: motion.id, trigger: 'shapeClick', triggerShapeId: '999' }), /trigger shape was not found/u);
    assert.equal(effects().find(item => item.id === motion.id).accelerate, 30);
    const paragraph = effects().find(item => item.paragraphBuild === 'p');
    edit('moveAnimation', { animationId: motion.id, position: 4 });
    assert.deepEqual(effects().map(item => item.preset), ['fade', 'change-fill-color', 'fade-out', 'appear', 'motion-path']);
    const entryPath = source.partPath;
    const nativeEntries = session.entries();
    for (const [name, bytes] of nativeEntries) {
      if (name !== entryPath) assert.deepEqual(bytes, originalEntries.get(name), name);
    }
    const timing = Buffer.from(nativeEntries.get(entryPath)).toString();
    assert.match(timing, /<p:animEffect transition="out" filter="fade">/u);
    assert.match(timing, /<a:srgbClr[^>]*val="215FAA"\/>/u);
    assert.ok(timing.includes('path="' + path + '"'));
    assert.match(timing, /<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"\/>/u);
    assert.match(timing, /<p:bldP spid="7" grpId="[0-9]+" build="p"\/>/u);
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    mkdirSync(output, { recursive: true });
    const saved = join(output, 'pptx-58-animation-native-reopened.pptx');
    writeFileSync(saved, session.serialize());
    const reopened = createPptxDocumentSession(saved, readFileSync(saved));
    try {
      const rebuilt = reopened.ast().presentation.slides[0].animations;
      assert.deepEqual(rebuilt.map(item => [item.preset, item.trigger, item.delayMs, item.durationMs]), [
        ['fade', 'onClick', 80, 600], ['change-fill-color', 'withPrevious', 80, 600], ['fade-out', 'afterPrevious', 150, 450],
        ['appear', 'onClick', 0, 500], ['motion-path', 'shapeClick', 0, 900],
      ]);
      const cue = rebuilt.at(-1);
      assert.deepEqual([cue.id, cue.triggerShapeId, cue.motionPath, cue.accelerate, cue.decelerate], [motion.id, '4', path, 30, 40]);
      assert.equal(rebuilt[1].color, '#215FAA');
      assert.equal(rebuilt[2].repeatTimes, 2);
      assert.equal(rebuilt[3].paragraphBuild, 'p');
      assert.equal(session.state().legacyFallbackCount, 0);
    } finally { reopened.close() }
    edit('removeAnimation', { animationId: paragraph.id });
    assert.doesNotMatch(Buffer.from(session.entries().get(entryPath)).toString(), /<p:bldP /u);
    assert.equal(effects().some(item => item.id === paragraph.id), false);
  } finally { session.close() }
});
