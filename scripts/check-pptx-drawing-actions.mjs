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

const [fixtures, output] = process.argv.slice(2).map(path => resolve(path));
assert.ok(fixtures && output, 'Pass the test1 PPTX fixture directory and an evidence output directory');
const moduleRoot = join(tree, 'node_modules/@mokrew');
const load = path => import(pathToFileURL(join(moduleRoot, path)).href);
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime/';
const { parseOoxmlXml } = await load('document/dist/opc/ooxml/xmlAst.js');
const { createPptxDocumentSession } = await load(runtime + 'session.js');
const { compilePptxArchive } = await load(runtime + 'compiler/package.js');
const { parsePptxDrawingAction } = await load(runtime + 'parser/drawingAction.js');
const filename = 'pptx-104-authored-click-actions.pptx';
const fixture = join(fixtures, 'regressions', filename);
const input = readFileSync(fixture);
const originalTarget = 'https://example.invalid/pptx-native-guide?q=source#part';
const editedTarget = 'https://example.invalid/pptx-native-guide?q=edited&app=Mokrew#chapter';
const slidePart = 'ppt/slides/slide1.xml';
const slideRelations = 'ppt/slides/_rels/slide1.xml.rels';
const soundPart = 'ppt/media/hyperlink-cue.wav';
const decode = bytes => new TextDecoder().decode(bytes);
const slide = handle => handle.ast().presentation.slides[0];
const shape = (handle, id) => slide(handle).elements.find(element => element.id === id);
const summary = (handle, id, scope = 'shape') => handle.preview({
  view: 'pptx-agent-ast', selector: { scope, slideId: slide(handle).id, shapeId: id },
});
const positiveShapeAction = action => ({
  kind: action.kind, target: action.target, tooltip: action.tooltip, targetFrame: action.targetFrame,
  invalidUrl: action.invalidUrl, history: action.history, highlightClick: action.highlightClick,
  endSound: action.endSound, sound: action.sound,
});

function project(handle, target, tooltip) {
  const home = slide(handle);
  const hop = shape(handle, '2').clickAction;
  assert.deepEqual([hop.kind, hop.relationshipId, hop.rawAction, hop.target],
    ['slide', 'rIdFixtureJump', 'ppaction://hlinksldjump', 'ppt/slides/slide2.xml']);
  assert.equal(hop.target, handle.ast().presentation.slides[1].partPath);
  assert.deepEqual(hop.actionSetting, { kind: 'slide' });
  assert.equal(hop.relationshipType.endsWith('/slide'), true);
  assert.equal(hop.relationshipTargetMode, 'Internal');
  const externalShape = shape(handle, '6');
  const external = externalShape.clickAction;
  const hover = externalShape.hoverAction;
  assert.deepEqual(positiveShapeAction(external), {
    kind: 'external', target, tooltip, targetFrame: '_parent', invalidUrl: 'urn:fixture:authored-invalid',
    history: false, highlightClick: true, endSound: true,
    sound: {
      relationshipId: 'rIdFixtureActionSound', name: 'Harbor action cue', builtIn: false,
      partPath: soundPart, mimeType: 'audio/wav', resourceId: soundPart,
    },
  });
  assert.deepEqual(handle.readPreviewResource(external.sound.resourceId).bytes, readFileSync(join(fixtures, 'pptx-53-harbor-cue.wav')));
  assert.deepEqual([hover.kind, hover.jump, hover.tooltip], ['relative', 'lastSlide', 'Hover navigation']);
  assert.deepEqual(hover.actionSetting, { kind: 'relative', jump: 'lastSlide' });
  const wrongType = shape(handle, '4').clickAction;
  assert.equal(wrongType.kind, 'unresolved');
  assert.equal(wrongType.target, undefined);
  assert.ok(wrongType.relationshipType.endsWith('/image'));
  assert.equal(wrongType.relationshipTargetMode, 'External');
  assert.equal(wrongType.relationshipTarget, 'https://example.invalid/pptx-image-is-not-hyperlink');
  const program = shape(handle, '7').clickAction;
  assert.equal(program.kind, 'native');
  assert.deepEqual(program.actionSetting, { kind: 'program' });
  assert.equal(program.target, undefined);
  assert.equal(program.relationshipTarget, originalTarget);
  const textLink = shape(handle, '3').textBody.paragraphs[0].runs.find(run => run.clickAction);
  assert.equal(textLink.clickAction.kind, 'external');
  assert.equal(textLink.clickAction.target, originalTarget);
  assert.equal(textLink.clickAction.history, true);
  assert.equal(textLink.clickAction.highlightClick, false);
  assert.equal(textLink.clickAction.endSound, false);
  assert.equal(textLink.hyperlink.kind, 'external');
  const agent = summary(handle, '6');
  assert.equal(agent.revision, handle.state().revision);
  assert.equal(agent.pptx.slide.slideId, home.id);
  assert.deepEqual(agent.pptx.shape.clickAction, external);
  assert.deepEqual(agent.pptx.shape.hoverAction, hover);
  assert.deepEqual(summary(handle, '4').pptx.shape.clickAction, wrongType);
  assert.deepEqual(summary(handle, '7').pptx.shape.clickAction, program);
  const agentRun = summary(handle, '3', 'text').pptx.paragraphs.items[0].runs.items.find(run => run.clickAction);
  assert.deepEqual(agentRun.clickAction, textLink.clickAction);
  return { hop, external, hover, wrongType, program, textLink };
}

test('PPTX-P228 PPTX-P231 resolves typed click edges and preserves action state through native AST editing and reopening', async () => {
  const session = createPptxDocumentSession(fixture, input);
  try {
    const beforeValidation = await session.validateSchema({});
    assert.equal(beforeValidation.invalidParts, 0, JSON.stringify(beforeValidation));
    const before = project(session, originalTarget, 'Read the inert guide');
    const initial = session.ast();
    const initialEntries = session.entries();
    const slideId = slide(session).id;
    assert.deepEqual(session.serialize(), input);
    const receipt = session.apply({ kind: 'presentation.setShapeAction', slideId, shapeId: '6',
      action: { kind: 'external', target: editedTarget, tooltip: 'Read the edited inert guide' } });
    assert.strictEqual(session.ast().source, initial.source);
    assert.deepEqual(receipt.changedNodeIds, [`pptx:shape:${slideId}:6`]);
    assert.deepEqual(session.ast().dirtyFields[`pptx:shape:${slideId}:6`], ['clickAction']);
    const live = project(session, editedTarget, 'Read the edited inert guide');
    assert.equal(live.external.relationshipId, undefined);
    assert.deepEqual(readFileSync(fixture), input);
    const compiled = compilePptxArchive(session.ast(), initialEntries);
    assert.deepEqual(compiled.changedParts, [slideRelations, slidePart].sort());
    assert.deepEqual(session.serialize(), compiled.bytes);
    mkdirSync(output, { recursive: true });
    const witness = join(output, 'pptx-104-native-actions-reopened.pptx');
    writeFileSync(witness, compiled.bytes);
    const cold = createPptxDocumentSession(witness, readFileSync(witness));
    try {
      const reopened = project(cold, editedTarget, 'Read the edited inert guide');
      const afterValidation = await cold.validateSchema({});
      assert.equal(afterValidation.invalidParts, 0, JSON.stringify(afterValidation));
      assert.deepEqual(positiveShapeAction(reopened.external), positiveShapeAction(live.external));
      assert.notEqual(reopened.external.relationshipId, before.external.relationshipId);
      assert.equal(reopened.external.relationshipTargetMode, 'External');
      assert.ok(reopened.external.relationshipType.endsWith('/hyperlink'));
      const native = decode(cold.entries().get(slidePart));
      assert.match(native, /<mk:actionWitness xmlns:mk="urn:mokrew:pptx:fixture:actions" state="retained"\/>/u);
      assert.match(native, /<a:snd r:embed="rIdFixtureActionSound" name="Harbor action cue"\/>/u);
      assert.match(native, /<a:hlinkHover[^>]+tooltip="Hover navigation"\/>/u);
      const relationships = decode(cold.entries().get(slideRelations));
      assert.ok(relationships.includes(editedTarget.replace('&', '&amp;')));
      assert.ok(relationships.includes(originalTarget));
      assert.deepEqual(cold.entries().get(soundPart), initialEntries.get(soundPart));
      writeFileSync(join(output, 'pptx-104-native-action-proof.json'), JSON.stringify({
        before, live, reopened, beforeValidation, afterValidation, changedParts: compiled.changedParts,
      }, null, 2) + '\n');
    } finally { cold.close() }
  } finally { session.close() }
});

test('DrawingML hyperlink parser distinguishes Strict relationships and non-navigation PowerPoint actions', () => {
  const drawing = 'http://purl.oclc.org/ooxml/drawingml/main';
  const namespaces = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
  const link = (body, context) => parsePptxDrawingAction(
    parseOoxmlXml(`<a:hlinkClick xmlns:a="${drawing}" xmlns:r="${namespaces}" ${body}/>`, 'strict-hlink.xml').children[0], context);
  const relationshipMap = new Map([
    ['valid', { type: namespaces + '/hyperlink', targetMode: 'External', target: originalTarget }],
    ['wrongMode', { type: namespaces + '/hyperlink', targetMode: 'Internal', target: 'slide2.xml', resolvedTarget: 'ppt/slides/slide2.xml' }],
  ]);
  assert.equal(link('r:id="valid"', { relationshipMap }).kind, 'external');
  assert.equal(link('r:id="wrongMode"', { relationshipMap }).kind, 'unresolved');
  assert.deepEqual(link('action="ppaction://customshow?id=23&amp;return=true"').actionSetting,
    { kind: 'customShow', showId: '23', returnToPresentation: true });
  assert.deepEqual(link('action="ppaction://hlinkshowjump?jump=4"').actionSetting, { kind: 'slideNumber', slideNumber: 4 });
  assert.deepEqual(link('action="ppaction://hlinkshowjump?jump=lastslideviewed"').actionSetting, { kind: 'lastViewed' });
  assert.deepEqual(link('action="ppaction://hlinkpres?slideindex=6" r:id="valid"', { relationshipMap }).actionSetting,
    { kind: 'presentation', slideNumber: 6 });
  assert.deepEqual(link('action="ppaction://ole?verb=-1"').actionSetting, { kind: 'ole', verb: -1 });
  assert.deepEqual(link('action="ppaction://macro?name=Module.Witness" r:id="valid"', { relationshipMap }).actionSetting,
    { kind: 'macro', name: 'Module.Witness' });
});
