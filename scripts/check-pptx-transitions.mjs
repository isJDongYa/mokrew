import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-47-transition-directions-and-morph.pptx';
const source = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx', name);
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-transitions');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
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
  assert.equal(session.state().legacyFallbackCount, 0);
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
