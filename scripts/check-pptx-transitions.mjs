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

const name = 'pptx-47-transition-directions-and-morph.pptx';
const source = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx', name);
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-transitions');
const modulePath = path => pathToFileURL(join(tree, 'node_modules/@mokrew', path));
const { createPptxDocumentSession } = await import(modulePath('growth.document.pptx/dist/engine/pptxRuntime/session.js'));
const { readOoxmlArchive, readArchiveText } = await import(modulePath('document/dist/opc/opc/package.js'));
const { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } = await import(modulePath('document/dist/opc/ooxml/namespaces.js'));
const { parseOoxmlXml, serializeOoxmlXml, findOoxmlElements } = await import(modulePath('document/dist/opc/ooxml/xmlAst.js'));
const { processMarkupCompatibility } = await import(modulePath('document/dist/opc/ooxml/mce.js'));
const original = readFileSync(source);
const archive = readOoxmlArchive(original);
const pml = OOXML_NAMESPACE.presentationml;
const mce = OOXML_NAMESPACE.markupCompatibility;
const audio = 'ppt/media/harbor-cue.wav';
const slidePart = index => 'ppt/slides/slide' + index + '.xml';

function open(path = source, bytes = original) {
  return createPptxDocumentSession(path, bytes);
}

function save(session, label) {
  const result = session.serialize();
  mkdirSync(output, { recursive: true });
  const path = join(output, label + '.pptx');
  writeFileSync(path, result);
  return { reopened: open(path, readFileSync(path)), parts: readOoxmlArchive(result) };
}

function branch(parts, key) {
  const xml = parseOoxmlXml(readArchiveText(parts, slidePart(3)), slidePart(3));
  const alternate = findOoxmlElements(xml, mce, 'AlternateContent')[0];
  assert.ok(alternate, 'the original compatibility wrapper survives');
  return findOoxmlElements(alternate, mce, key)[0];
}

test('PPTX-P200 P201 P202 P203 E270 E271 E272 E276 E277 transition attributes and embedded sound round-trip through the native AST', () => {
  const session = open();
  const [first, second] = session.ast().presentation.slides;
  assert.equal(first.transition.durationMs, 750);
  assert.equal(first.transition.direction, 'u');
  assert.equal(first.transition.advanceOnClick, false);
  assert.equal(first.transition.advanceAfterMs, undefined);
  assert.equal(second.transition.advanceOnClick, true);
  assert.equal(second.transition.advanceAfterMs, 3500);
  assert.equal(first.transition.sound.relationshipId, 'rIdHarborCue');
  assert.equal(first.transition.sound.name, 'harbor-cue.wav');
  assert.equal(first.transition.sound.loop, false);
  assert.equal(Buffer.compare(session.readPreviewResource(first.transition.sound.resourceId).bytes, archive.get(audio)), 0);
  const command = { kind: 'presentation.setSlideTransition', slideId: first.id,
    transition: { type: 'wipe', direction: 'd', speed: 'slow', durationMs: 1_250, advanceOnClick: true, advanceAfterMs: 2_600 } };
  assert.equal(session.apply(command).changed, true);
  assert.equal(session.ast().presentation.slides[0].transition.direction, 'd');
  assert.equal(session.undo(), true);
  assert.deepEqual(session.ast().presentation.slides[0].transition, first.transition);
  assert.equal(session.redo(), true);
  const { reopened, parts } = save(session, 'pptx-47-transition-timing-reopened');
  try {
    assert.deepEqual(reopened.ast().presentation.slides[0].transition, { ...command.transition, sound: first.transition.sound });
    for (const [name, bytes] of archive) if (name !== slidePart(1)) assert.deepEqual(parts.get(name), bytes, name);
    const xml = readArchiveText(parts, slidePart(1));
    assert.match(xml, /<p:wipe dir="d"\s*\/>/u);
    assert.match(xml, /advClick="1"/u);
    assert.match(xml, /advTm="2600"/u);
    assert.match(xml, /:dur="1250"/u);
  } finally { reopened.close(); session.close() }
});

test('PPTX-P205 keeps the authored Morph, option and fallback through timing edits and native save', () => {
  const session = open();
  const slide = session.ast().presentation.slides[2];
  assert.equal(slide.transition.type, 'morph');
  assert.equal(slide.transition.morphOption, 'byWord');
  assert.equal(slide.transition.durationMs, 1250);
  const fallback = branch(archive, 'Fallback');
  assert.match(serializeOoxmlXml({ kind: 'document', children: [fallback] }), /<p:fade thruBlk="1"\s*\/>/u);
  const legacyNamespaces = new Set(SUPPORTED_PPTX_NAMESPACES);
  legacyNamespaces.delete(OOXML_NAMESPACE.powerpoint2015Morph);
  const before = parseOoxmlXml(readArchiveText(archive, slidePart(3)), slidePart(3));
  assert.equal(findOoxmlElements(processMarkupCompatibility(before, legacyNamespaces), pml, 'fade').length, 1);
  const transition = { ...slide.transition, durationMs: 1050, advanceOnClick: false };
  assert.equal(session.apply({ kind: 'presentation.setSlideTransition', slideId: slide.id, transition }).changed, true);
  const { reopened, parts } = save(session, 'pptx-47-morph-fallback-reopened');
  try {
    assert.deepEqual(reopened.ast().presentation.slides[2].transition, transition);
    const editedChoice = serializeOoxmlXml({ kind: 'document', children: [branch(parts, 'Choice')] });
    const editedFallback = serializeOoxmlXml({ kind: 'document', children: [branch(parts, 'Fallback')] });
    assert.match(editedChoice, /<p159:morph option="byWord"\s*\/>/u);
    assert.match(editedChoice, /advClick="0"/u);
    assert.match(editedFallback, /<p:fade thruBlk="1"\s*\/>/u);
    assert.match(editedFallback, /advClick="0"/u);
    assert.doesNotMatch(editedFallback, /:dur=/u);
  } finally { reopened.close(); session.close() }
});

test('PPTX-E274 applies to the specified native slide and leaves every other authored slide intact', () => {
  const session = open();
  const [, second,, last] = session.ast().presentation.slides;
  assert.equal(session.apply({ kind: 'presentation.applySlideTransition', sourceSlideId: second.id, targetSlideIds: [last.id] }).changed, true);
  const { reopened, parts } = save(session, 'pptx-47-selected-slide-transition-reopened');
  try {
    assert.deepEqual(reopened.ast().presentation.slides[3].transition, second.transition);
    for (const [name, bytes] of archive) if (name !== slidePart(4)) assert.deepEqual(parts.get(name), bytes, name);
  } finally { reopened.close(); session.close() }
});

const branchFixture = 'regressions/pptx-97-transition-compatibility-branches.pptx';
const collisionId = 'R5556a794558e473b';
const relationParts = index => 'ppt/slides/_rels/slide' + index + '.xml.rels';
const durationNamespace = OOXML_NAMESPACE.powerpoint2010;
const without = (...namespaces) => new Set([...SUPPORTED_PPTX_NAMESPACES].filter(namespace => !namespaces.includes(namespace)));
const modern = OOXML_NAMESPACE.powerpoint2015Morph;
const preset = OOXML_NAMESPACE.powerpoint2012;
const durationName = ['http://schemas.microsoft.com/office/powerpoint/2010/main', 'dur'];
const attr = (node, key = []) => node.attributes.find(({ name }) => name.namespaceUri === (key[0] ?? '') && name.localName === key[1])?.value;

function inspectTransition(parts, page, supported) {
  const xml = parseOoxmlXml(readArchiveText(parts, slidePart(page)), slidePart(page));
  const tree = supported ? processMarkupCompatibility(xml, supported) : xml;
  return findOoxmlElements(tree, pml, 'transition')[0];
}

function witnessBranches(parts, page) {
  const sources = [SUPPORTED_PPTX_NAMESPACES, without(modern), without(modern, preset), without(modern, preset, durationNamespace)];
  return sources.map(supported => {
    const node = inspectTransition(parts, page, supported);
    return {
      speed: attr(node, ['', 'spd']),
      duration: attr(node, durationName),
      click: attr(node, ['', 'advClick']),
      automatic: attr(node, ['', 'advTm']),
      effect: node.children.find(child => child.kind === 'element' && child.name.localName !== 'sndAc'),
    };
  });
}

test('PPTX-P199–P205 preserves four ordered compatibility branches and legal time-offset units through native editing', async () => {
  const path = resolve(source, '..', branchFixture);
  const bytes = readFileSync(path);
  const before = readOoxmlArchive(bytes);
  const session = open(path, bytes);
  try {
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    const initial = session.ast();
    const authored = initial.presentation.slides[2];
    assert.deepEqual(authored.transition, { type:'morph', morphOption:'byWord', advanceOnClick:true, durationMs:1250, speed:'slow' });
    assert.equal(authored.transitionFallback.type, 'fade');
    assert.equal(authored.transitionFallback.throughBlack, true);
    assert.equal(authored.transitionFallback.sound.relationshipId, collisionId);
    assert.ok(Buffer.from(session.readPreviewResource(authored.transitionFallback.sound.resourceId).bytes).equals(before.get(audio)));
    const command = transition => ({ kind:'presentation.setSlideTransition', slideId:authored.id, patch:true, transition });
    assert.throws(() => session.apply(command({ morphOption:'unsupported' })), /Morph matching is invalid/u);
    assert.strictEqual(session.ast(), initial);
    const result = session.apply(command({ morphOption:'byChar', advanceOnClick:false }));
    assert.equal(result.changed, true);
    assert.equal(session.ast().presentation.slides[2].transition.morphOption, 'byChar');
    assert.equal(session.preview().presentation.slides[2].transitionFallback.throughBlack, true);
    assert.equal(Object.hasOwn(session.preview().presentation.slides[2], 'transitionMarkup'), false);
    const agent = session.preview({ view:'pptx-agent-ast', selector:{ scope:'timing', slideId:authored.id } });
    assert.equal(agent.pptx.transition.morphOption, 'byChar');
    assert.equal(agent.pptx.transitionFallback.sound.resourceId, authored.transitionFallback.sound.resourceId);
    assert.deepEqual(session.serialize(), session.serialize(), 'recompiling the native snapshot is deterministic');
    const interim = readOoxmlArchive(session.serialize());
    const variants = witnessBranches(interim, 3);
    assert.deepEqual(variants.map(branch => [branch.effect.name.localName, branch.speed, branch.duration, branch.click, branch.automatic]), [
      ['morph','slow','1.25s','0',undefined], ['prstTrans','med','0.92s','0','8000'],
      ['flip','fast','578.125ms','0','11000'], ['fade','slow',undefined,'0',undefined],
    ]);
    const untouched = witnessBranches(before, 3);
    assert.equal(attr(variants[0].effect, ['', 'option']), 'byChar');
    assert.deepEqual(variants.slice(1).map(branch => branch.effect), untouched.slice(1).map(branch => branch.effect));
    assert.equal(session.undo(), true);
    assert.equal(session.ast().presentation.slides[2].transition.morphOption, 'byWord');
    assert.equal(session.redo(), true);
    assert.equal(session.apply(command({ durationMs:975.25, advanceAfterMs:2500 })).changed, true);
    const { reopened, parts } = save(session, 'pptx-97-transition-compatible-reopened');
    try {
      const live = session.ast().presentation.slides[2];
      assert.deepEqual(reopened.ast().presentation.slides[2].transition, live.transition);
      assert.deepEqual(reopened.ast().presentation.slides[2].transitionFallback, live.transitionFallback);
      assert.equal(live.transition.durationMs, 975.25);
      const final = witnessBranches(parts, 3);
      assert.deepEqual(final.map(branch => branch.duration), ['975.25','0.92s','578.125ms',undefined]);
      assert.deepEqual(final.map(branch => branch.automatic), ['2500','2500','2500','2500']);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      const modified = [...parts.keys()].filter(part => !Buffer.from(parts.get(part)).equals(before.get(part)));
      assert.deepEqual(modified, [slidePart(3)]);
    } finally { reopened.close() }
  } finally { session.close() }
});

test('PPTX-P205 E274 copies inactive branch audio with collision-safe relationships and clears source markup', async () => {
  const path = resolve(source, '..', branchFixture);
  const session = open(path, readFileSync(path));
  try {
    const [,, authored, target] = session.ast().presentation.slides;
    const command = { kind:'presentation.applySlideTransition', sourceSlideId:authored.id, targetSlideIds:[target.id] };
    assert.equal(session.apply(command).changed, true);
    const copied = session.ast().presentation.slides[3];
    const copiedId = copied.transitionFallback.sound.relationshipId;
    assert.notEqual(copiedId, collisionId);
    assert.equal(copied.transitionFallback.sound.resourceId, authored.transitionFallback.sound.resourceId);
    assert.equal(session.apply(command).changed, false, 'same compatible transition does not allocate another relationship');
    assert.equal(session.apply({ kind:'presentation.setSlideTransition', slideId:authored.id, transition:null }).changed, true);
    const { reopened, parts } = save(session, 'pptx-97-transition-copied-and-cleared');
    try {
      assert.equal(reopened.ast().presentation.slides[2].transition, undefined);
      assert.doesNotMatch(readArchiveText(parts, slidePart(3)), /xmlns:p159=|<p:transition\b/u);
      assert.doesNotMatch(readArchiveText(parts, relationParts(3)), /legacy-harbor|harbor-cue/u);
      const cold = reopened.ast().presentation.slides[3];
      assert.deepEqual(cold.transition, copied.transition);
      assert.deepEqual(cold.transitionFallback, copied.transitionFallback);
      assert.deepEqual(witnessBranches(parts, 4).map(variant => variant.effect.name.localName), ['morph','prstTrans','flip','fade']);
      const targets = readArchiveText(parts, relationParts(4));
      assert.match(targets, new RegExp('Id="' + collisionId + '"', 'u'));
      assert.match(targets, new RegExp('Id="' + copiedId + '"[^>]*harbor-cue\\.wav', 'u'));
      assert.ok(parts.has(audio));
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close() }
  } finally { session.close() }
});
