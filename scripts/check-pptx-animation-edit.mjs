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
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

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

const grouped = join(fixtures, 'pptx-02-shapes-groups-and-layering.pptx');
const slideId = '258', part = 'ppt/slides/slide3.xml';
const edit = (doc, action, fields) => doc.apply({ kind: 'presentation.' + action, slideId, ...fields });
const appear = (doc, fields = {}) => edit(doc, 'addAnimation',
  { shapeId: '5', preset: 'appear', trigger: 'onClick', paragraphBuild: 'p', ...fields });
const lines = (doc, ...text) => edit(doc, 'setShapeText', { shapeId: '5', paragraphs: text.map(t => ({ runs: [{ text: t }] })) });
const effects = doc => doc.ast().presentation.slides[2].animations;
const steps = doc => doc.preview({ view: 'pptx-agent-ast', selector: { scope: 'timing', slideId, detail: true } }).pptx.schedule.items;
const slideXml = doc => Buffer.from(doc.entries().get(part)).toString();

const nativeRanges = doc => [...slideXml(doc).matchAll(/<p:pRg st="(\d+)" end="(\d+)"\/>/gu)]
  .map(match => match.slice(1).map(Number));

test('A grouped paragraph range has the same steps in the agent schedule as in the slideshow', () => {
  let doc = createPptxDocumentSession(grouped, readFileSync(grouped));
  const schedule = () => steps(doc).map(s => [s.paragraph, s.paragraphEnd, s.branch, s.start, s.end, s.enabled]);
  try {
    lines(doc, 'Title', 'First', 'Second', 'Footer');
    appear(doc, { paragraphStart: 1, paragraphEnd: 2, delayMs: 125, durationMs: 700 });
    const clicks = [[1, 1, 'click:1', 125, 825, true], [2, 2, 'click:2', 125, 825, true]];
    assert.deepEqual(schedule(), clicks);
    assert.deepEqual(nativeRanges(doc), [[1, 1], [2, 2]]);
    const bytes = doc.serialize();
    doc.close();
    doc = createPptxDocumentSession(grouped, bytes);
    assert.deepEqual(schedule(), clicks);
    assert.equal(effects(doc).length, 1);
    const animationId = effects(doc)[0].id;
    edit(doc, 'updateAnimation', { animationId, trigger: 'shapeClick', triggerShapeId: '6' });
    assert.deepEqual(schedule(), [[1, 1, 'trigger:6', 125, 825, true], [2, 2, 'trigger:6', 825, 1525, true]]);
    assert.deepEqual(nativeRanges(doc), [[1, 2]]);
    edit(doc, 'updateAnimation', { animationId, paragraphBuild: null });
    assert.deepEqual(schedule(), [[1, 2, 'trigger:6', 125, 825, true]]);
    assert.ok(doc.undo());
    assert.ok(doc.undo());
    assert.deepEqual(schedule(), clicks);
    assert.deepEqual(nativeRanges(doc), [[1, 1], [2, 2]]);
  } finally { doc.close() }
});

test('An explicit paragraph selection stays bounded after reopening, reflow and edits to other effects', () => {
  let doc = createPptxDocumentSession(grouped, readFileSync(grouped));
  try {
    lines(doc, 'Title', 'First', 'Second');
    appear(doc, { paragraphBuild: undefined });
    const animationId = effects(doc)[0].id;
    edit(doc, 'updateAnimation', { animationId, paragraphBuild: 'p', paragraphStart: 0, paragraphEnd: 2 });
    const bytes = doc.serialize();
    doc.close();
    doc = createPptxDocumentSession(grouped, bytes);
    assert.equal(effects(doc).length, 1);
    assert.deepEqual(nativeRanges(doc), [[0, 0], [1, 1], [2, 2]]);
    lines(doc, 'Title', 'First', 'Second', 'Footer');
    assert.deepEqual(steps(doc).map(s => s.paragraph), [0, 1, 2]);
    edit(doc, 'updateAnimation', { animationId, paragraphBuild: 'p', paragraphStart: 1, paragraphEnd: 2 });
    assert.deepEqual(nativeRanges(doc), [[1, 1], [2, 2]]);
    assert.ok(doc.undo());
    assert.deepEqual(nativeRanges(doc), [[0, 0], [1, 1], [2, 2]]);
    assert.ok(doc.redo());
    lines(doc, 'New title', 'Title', 'First', 'Second', 'Footer');
    appear(doc, { shapeId: '6', paragraphBuild: undefined });
    assert.deepEqual(nativeRanges(doc), [[2, 2], [3, 3]]);
    const edited = createPptxDocumentSession(grouped, doc.serialize());
    try {
      assert.deepEqual(effects(edited), effects(doc));
      assert.deepEqual(steps(edited), steps(doc));
    } finally { edited.close() }
  } finally { doc.close() }
});

test('An authored native interval is not split by an unrelated timing edit or a changed duration', () => {
  const session = createPptxDocumentSession(grouped, readFileSync(grouped));
  try {
    lines(session, 'Title', 'First', 'Second');
    appear(session, { paragraphBuild: undefined, paragraphStart: 1, paragraphEnd: 2, delayMs: 140 });
    const entries = unzipSync(session.serialize());
    entries[part] = Buffer.from(slideXml(session)
      .replace('nodeType="clickEffect"', 'nodeType="clickEffect" grpId="9"')
      .replace('</p:timing>', '<p:bldLst><p:bldP spid="5" grpId="9" build="p"/></p:bldLst></p:timing>'));
    const doc = createPptxDocumentSession(grouped, zipSync(entries));
    try {
      const [authored] = effects(doc);
      assert.equal(authored.paragraphBuild, 'p');
      appear(doc, { shapeId: '6', paragraphBuild: undefined });
      assert.deepEqual(nativeRanges(doc), [[1, 2]]);
      edit(doc, 'updateAnimation', { animationId: authored.id, durationMs: 775 });
      assert.equal(effects(doc)[0].delayMs, 140);
      assert.deepEqual(nativeRanges(doc), [[1, 2]]);
    } finally { doc.close() }
  } finally { session.close() }
});

test('Grouped text keeps one editable build and a real native click for each paragraph', async () => {
  let doc = createPptxDocumentSession(grouped, readFileSync(grouped));
  const current = () => doc.ast().presentation.slides[2].elements.find(item => item.id === '8');
  const neighbor = current().children[1];
  const clickSteps = count => {
    const indexes = Array.from({ length: count }, (_, i) => i);
    assert.equal(effects(doc).length, 1);
    assert.equal(effects(doc)[0].paragraphStart, undefined);
    assert.equal(effects(doc)[0].paragraphBuild, 'p');
    assert.deepEqual(steps(doc).map(s => [s.shapeId, s.paragraph, s.branch, s.enabled]),
      indexes.map(i => ['5', i, 'click:' + (i + 1), true]));
    assert.deepEqual(current().children[1], neighbor);
    const markup = slideXml(doc);
    assert.deepEqual([...markup.matchAll(/<p:spTgt spid="5"><p:txEl><p:pRg st="(\d+)" end="\1"\/>/gu)].map(m => Number(m[1])), indexes);
    assert.equal((markup.match(/nodeType="clickEffect"/gu) ?? []).length, count);
    const ids = [...markup.matchAll(/<p:cTn id="(\d+)"/gu)].map(m => m[1]);
    assert.equal(new Set(ids).size, ids.length);
  };
  const cold = count => {
    clickSteps(count);
    const before = effects(doc), bytes = doc.serialize();
    doc.close();
    doc = createPptxDocumentSession(grouped, bytes);
    assert.deepEqual(effects(doc), before);
    clickSteps(count);
  };
  try {
    edit(doc, 'setShapeTransform', { shapeId: '8', bounds: current().bounds, rotation: 90 });
    appear(doc);
    cold(1);
    lines(doc, 'Channel A', 'Second');
    cold(2);
    lines(doc, 'Channel A', 'Second', 'Third');
    clickSteps(3);
    assert.ok(doc.undo());
    clickSteps(2);
    assert.ok(doc.redo());
    cold(3);
    const animationId = effects(doc)[0].id;
    edit(doc, 'updateAnimation', { animationId, durationMs: 775, delayMs: 55 });
    cold(3);
    assert.ok(steps(doc).every(s => s.duration === 775 && s.delay === 55));
    const schema = await doc.validateSchema({ part });
    assert.equal(schema.checkedParts, 1);
    assert.equal(schema.issueCount, 0, JSON.stringify(schema.issues));
    lines(doc, 'Restored');
    cold(1);
    edit(doc, 'removeAnimation', { animationId });
    assert.deepEqual(effects(doc), []);
    assert.doesNotMatch(slideXml(doc), /<p:(?:pRg|bldP)\b/u);
    assert.ok(doc.undo());
    cold(1);
  } finally { doc.close() }
});

test('Grouped builds preserve independent ranges, foreign timing references and authored click conditions', () => {
  const session = createPptxDocumentSession(grouped, readFileSync(grouped));
  const check = (mutate, expected) => {
    const entries = unzipSync(session.serialize());
    const xml = Buffer.from(entries[part]).toString(), changed = mutate(xml);
    assert.notEqual(changed, xml);
    entries[part] = Buffer.from(changed);
    const doc = createPptxDocumentSession(grouped, zipSync(entries));
    try {
      expected(doc);
      edit(doc, 'setShapeName', { shapeId: '6', name: 'Neighbor' });
      assert.equal(slideXml(doc).split('<p:timing>')[1].split('</p:timing>')[0], changed.split('<p:timing>')[1].split('</p:timing>')[0]);
    } finally { doc.close() }
  };
  const ranges = doc => assert.deepEqual(effects(doc).map(a => [a.targetShapeId, a.paragraphStart]), [['5', 0], ['5', 1]]);
  const checkEdits = () => {
    check(xml => xml.replace(/(<p:cTn [^>]*nodeType="clickEffect"[^>]*>.*?<p:cond delay=")0"/u, (_match, prefix) => prefix + '115"'), doc => {
      ranges(doc);
      assert.equal(effects(doc)[0].delayMs, 115);
    });
    check(xml => xml.replace(/<p:cond delay="0"\/>/u, '<p:cond delay="0"/><p:cond delay="90"/>'), ranges);
    check(xml => {
      const [, firstId] = xml.match(/<p:cTn id="(\d+)"[^>]*nodeType="clickEffect"/u);
      return xml.replace('</p:nextCondLst>', '<p:cond delay="0"><p:tn val="' + firstId + '"/></p:cond></p:nextCondLst>');
    }, ranges);
    check(xml => {
      const lastId = effects(session)[0].id;
      return xml.replace('</p:nextCondLst>', '<p:cond delay="0"><p:tn val="0' + lastId + '"/></p:cond></p:nextCondLst>');
    }, ranges);
    for (const attr of ['rev="1"', 'advAuto="1300"', 'bldLvl="2"']) {
      check(xml => xml.replace(' build="p"', ' build="p" ' + attr), ranges);
    }
    check(xml => xml.replace(/<p:bldP spid="5" grpId="(\d+)"[^>]*\/>/u, '$&<p:bldP spid="5" grpId="0$1" build="whole"/>'), ranges);
    check(xml => xml.replace(/ grpId="\d+"/gu, (value, offset) => offset < xml.indexOf('<p:bldLst>') ? '' : value), doc => {
      ranges(doc);
      assert.ok(effects(doc).every(a => a.paragraphBuild === undefined));
    });
    check(xml => xml.replace(/<p:bldP [^>]*\/>/u, '$&$&'), doc => {
      ranges(doc);
      assert.ok(effects(doc).every(a => a.paragraphBuild === undefined));
    });
    check(xml => xml.replace(/(<p:cBhvr><p:cTn [^>]+)\/>/u, '$1><p:stCondLst><p:cond evt="onClick"><p:tgtEl><p:spTgt spid="6"/></p:tgtEl></p:cond></p:stCondLst></p:cTn>'), ranges);
    check(xml => xml.replace('<p:spTgt spid="5">', '<p:spTgt spid="6">'), doc => {
      assert.deepEqual(effects(doc).map(a => a.targetShapeId), ['6','5']);
      assert.equal(effects(doc)[0].paragraphBuild, undefined);
    });
  };
  try {
    lines(session, 'First', 'Second');
    for (const fields of [{}, { paragraphStart: 0, paragraphEnd: 1 }]) {
      appear(session, fields);
      checkEdits();
      edit(session, 'removeAnimation', { animationId: effects(session)[0].id });
    }
    for (const i of [0, 1]) appear(session, { paragraphStart: i, paragraphEnd: i });
    const hand = createPptxDocumentSession(grouped, session.serialize());
    try {
      ranges(hand);
      lines(hand, 'New', 'First', 'Second');
      assert.deepEqual(effects(hand).map(a => a.paragraphStart), [1, 2]);
      assert.equal(steps(hand).length, 2);
    } finally { hand.close() }
  } finally { session.close() }
});

test('Build IDs remain scoped to their shape, independently of time IDs and unrelated conditions', () => {
  const session = createPptxDocumentSession(grouped, readFileSync(grouped));
  try {
    const explicit = { paragraphStart: 0, paragraphEnd: 0 };
    appear(session, explicit);
    const patch = (transform, check) => {
      const parts = unzipSync(session.serialize());
      parts[part] = Buffer.from(transform(Buffer.from(parts[part]).toString()));
      const doc = createPptxDocumentSession(grouped, zipSync(parts));
      try { check(doc) } finally { doc.close() }
    };
    const animationId = effects(session)[0].id;
    const group = slideXml(session).match(/<p:bldP spid="5" grpId="(\d+)"/u)[1];
    patch(xml => xml.replace(' grpId="' + group + '"', ''), doc => {
      assert.equal(effects(doc)[0].paragraphBuild, undefined);
      edit(doc, 'updateAnimation', { animationId, paragraphBuild: 'allAtOnce' });
      assert.equal(effects(doc)[0].paragraphBuild, 'allAtOnce');
      assert.equal(slideXml(doc).match(/<p:bldP /gu).length, 2);
      edit(doc, 'removeAnimation', { animationId });
      assert.ok(slideXml(doc).includes('<p:bldP spid="5" grpId="' + group + '" build="p"/>'));
    });
    appear(session, { ...explicit, shapeId: '6' });
    const sameNumber = xml => xml.replace(/ grpId="\d+"/gu, ' grpId="' + group + '"');
    patch(sameNumber, doc => {
      edit(doc, 'removeAnimation', { animationId });
      assert.doesNotMatch(slideXml(doc), /<p:bldP spid="5"/u);
      assert.deepEqual(effects(doc).map(a => [a.targetShapeId, a.paragraphBuild]), [['6', 'p']]);
    });
    patch(xml => sameNumber(xml).replace(/<p:bldP spid="6" [^>]*\/>/u, '').replace('<p:spTgt spid="6"', '<p:spTgt spid="5"'), doc => {
      edit(doc, 'updateAnimation', { animationId, paragraphBuild: null });
      assert.deepEqual(effects(doc).map(a => [a.targetShapeId, a.paragraphBuild]), [['5', undefined], ['5', 'p']]);
    });
  } finally { session.close() }
});
