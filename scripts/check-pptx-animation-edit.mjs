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

test('PPTX-E281 PPTX-E289 PPTX-E290 PPTX-E292 edit the live timing AST, compile changed slide only, and reopen', async () => {
  const session = createPptxDocumentSession(fixture, original);
  try {
    const originalAst = session.ast();
    const source = originalAst.presentation.slides[0];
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
    const beforeTiming = session.ast();
    const motionEdit = edit('updateAnimation', { animationId: motion.id, motionPath: path, accelerate: 30, decelerate: 40 });
    assert.deepEqual(motionEdit.changedParts, [source.partPath]);
    assert.ok(motionEdit.structuralChanges.some(change => change.property === 'timing' && change.after.motionPath === path));
    assert.equal(beforeTiming.presentation.slides[0].animations.find(item => item.id === motion.id).motionPath, motion.motionPath);
    assert.equal(session.ast().presentation.slides[0].animations.find(item => item.id === motion.id).motionPath, path);
    const target = edit('updateAnimation', { animationId: motion.id, trigger: 'shapeClick', triggerShapeId: '7' });
    assert.ok(target.structuralChanges.some(change => change.after.triggerShapeId === '7'));
    assert.equal(effects().find(item => item.id === motion.id).triggerShapeId, '7');
    assert.throws(() => edit('updateAnimation', { animationId: motion.id, accelerate: 80 }), /100 percent/u);
    assert.throws(() => edit('updateAnimation', { animationId: motion.id, trigger: 'shapeClick', triggerShapeId: '999' }), /trigger shape was not found/u);
    assert.equal(effects().find(item => item.id === motion.id).accelerate, 30);
    const paragraph = effects().find(item => item.paragraphBuild === 'p');
    edit('moveAnimation', { animationId: motion.id, position: 4 });
    assert.deepEqual(effects().map(item => item.preset), ['fade', 'change-fill-color', 'fade-out', 'appear', 'motion-path']);
    const workingAst = session.ast();
    assert.strictEqual(workingAst.source, originalAst.source);
    assert.ok(Object.isFrozen(workingAst.presentation.slides[0].timing));
    for (const [index, sibling] of originalAst.presentation.slides.entries()) {
      if (index) assert.strictEqual(workingAst.presentation.slides[index], sibling);
    }
    const preview = session.preview().presentation.slides[0];
    assert.deepEqual(preview.animations, effects());
    assert.equal('timing' in preview, false);
    assert.deepEqual(readFileSync(fixture), original);
    const entryPath = source.partPath;
    const nativeEntries = session.entries();
    for (const [name, bytes] of nativeEntries) {
      if (name !== entryPath) assert.deepEqual(bytes, originalEntries.get(name), name);
    }
    const timing = Buffer.from(nativeEntries.get(entryPath)).toString();
    assert.match(timing, /<p:animEffect transition="out" filter="fade">/u);
    assert.match(timing, /<a:srgbClr[^>]*val="215FAA"\/>/u);
    assert.ok(timing.includes('path="' + path + '"'));
    assert.match(timing, /<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="7"\/>/u);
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
      assert.deepEqual([cue.id, cue.triggerShapeId, cue.motionPath, cue.accelerate, cue.decelerate], [motion.id, '7', path, 30, 40]);
      assert.equal(rebuilt[1].color, '#215FAA');
      assert.equal(rebuilt[2].repeatTimes, 2);
      assert.equal(rebuilt[3].paragraphBuild, 'p');
      assert.equal(session.state().legacyFallbackCount, 0);
    } finally { reopened.close() }
    edit('removeAnimation', { animationId: paragraph.id });
    assert.doesNotMatch(Buffer.from(session.entries().get(entryPath)).toString(), /<p:bldP /u);
    assert.equal(effects().some(item => item.id === paragraph.id), false);
    const beforeRemoval = session.ast();
    const removed = edit('removeAnimation', { animationId: motion.id });
    assert.ok(removed.structuralChanges.some(change => change.kind === 'delete' && change.position === 3));
    assert.strictEqual(beforeRemoval.source, session.ast().source);
    assert.equal(beforeRemoval.presentation.slides[0].animations.at(-1).id, motion.id);
    assert.ok(!effects().some(item => item.id === motion.id));
    const removal = join(output, 'pptx-58-animation-removal-reopened.pptx');
    writeFileSync(removal, session.serialize());
    const reopenedRemoval = createPptxDocumentSession(removal, readFileSync(removal));
    try {
      assert.deepEqual(reopenedRemoval.ast().presentation.slides[0].animations, effects());
      assert.doesNotMatch(Buffer.from(reopenedRemoval.entries().get(entryPath)).toString(), /interactiveSeq|<p:bldP /u);
    } finally { reopenedRemoval.close() }
    assert.deepEqual(readFileSync(fixture), original);
  } finally { session.close() }
});

test('PPTX AN-01/AN-05 fly-in creates editable vertical motion in the timing AST and survives recompilation', async () => {
  const path = join(fixtures, 'pptx-07-tables-and-charts.pptx');
  const session = createPptxDocumentSession(path, readFileSync(path));
  let reopened;
  try {
    const source = session.ast().presentation.slides[0];
    const slideId = source.id;
    session.apply({ kind: 'presentation.addAnimation', slideId, shapeId: '2', preset: 'fly-in', trigger: 'onClick' });
    const effect = session.ast().presentation.slides[0].animations[0];
    assert.equal(effect.preset, 'fly-in');
    assert.equal(effect.presetId, 2);
    assert.equal(effect.presetClass, 'entr');
    session.apply({ kind: 'presentation.updateAnimation', slideId, animationId: effect.id, delayMs: 200, durationMs: 750 });
    const updated = session.ast().presentation.slides[0];
    assert.equal(updated.animations.length, 1);
    assert.equal(updated.animations[0].durationMs, 750);
    assert.equal(updated.animations[0].delayMs, 200);
    const xml = Buffer.from(session.entries().get(source.partPath)).toString();
    assert.match(xml, /<p:anim [^>]*calcmode="lin"[^>]*valueType="num"/u);
    assert.match(xml, /<p:attrName>ppt_y<\/p:attrName>/u);
    assert.match(xml, /<p:strVal val="1\+#ppt_h\/2"\/>/u);
    assert.match(xml, /<p:strVal val="#ppt_y"\/>/u);
    const bytes = session.serialize();
    reopened = createPptxDocumentSession('fly-in.pptx', bytes);
    assert.deepEqual(reopened.preview().presentation.slides[0].animations, updated.animations);
    const schema = await reopened.validateSchema({ part: source.partPath });
    assert.equal(schema.checkedParts, 1);
    assert.equal(schema.issueCount, 0, JSON.stringify(schema.issues));
    session.undo();
    session.undo();
    assert.equal(session.ast().presentation.slides[0].animations.length, 0);
    session.redo();
    session.redo();
    assert.deepEqual(session.ast().presentation.slides[0].animations, updated.animations);
  } finally { reopened?.close(); session.close() }
});

test('PPTX AN-03 the gallery writes all seven additional entrances as native editable effects', async () => {
  const path = join(fixtures, 'pptx-07-tables-and-charts.pptx');
  const session = createPptxDocumentSession(path, readFileSync(path));
  const presets = ['blinds', 'wipe', 'box', 'crawl-in', 'strips', 'diamond', 'wheel'];
  let reopened;
  try {
    const { id: slideId, partPath } = session.ast().presentation.slides[0];
    for (const preset of presets) session.apply({ kind: 'presentation.addAnimation', slideId, shapeId: '2', preset });
    const source = session.ast().presentation.slides[0].animations;
    assert.deepEqual(source.map(item => item.preset), presets);
    assert.equal(source[3].durationMs, 2500);
    const xml = Buffer.from(session.entries().get(partPath)).toString();
    for (const filter of ['blinds(horizontal)', 'wipe(up)', 'box(out)', 'strips(downRight)', 'diamond(out)', 'wheel(4)']) {
      assert.ok(xml.includes('filter="' + filter + '"'), filter);
    }
    reopened = createPptxDocumentSession('entrances.pptx', session.serialize());
    assert.deepEqual(reopened.ast().presentation.slides[0].animations, source);
    const schema = await reopened.validateSchema({ part: partPath });
    assert.equal(schema.checkedParts, 1);
    assert.equal(schema.issueCount, 0, JSON.stringify(schema.issues));
  } finally { reopened?.close(); session.close() }
});
