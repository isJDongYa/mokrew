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
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-diagram-split');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const name = 'pptx-66-smartart-split-picture-relationships.pptx';
const fixture = join(fixtures, name);
const original = readFileSync(fixture);
const open = bytes => createPptxDocumentSession(fixture, bytes);
const slide = session => session.ast().presentation.slides[0];
const group = session => slide(session).elements.find(shape => shape.id === '31');
const image = 'ppt/media/diagramIntakeCard.png';

test('PPTX-E221 replaces native SmartArt with native editable shapes and remaps a drawing-local picture relationship', () => {
  const source = open(original);
  let grouped;
  try {
    const initial=source.ast();
    assert.equal(group(source).diagram.canSplit, true);
    const before = group(source).diagram.drawing.find(item => item.fill?.resourceId === image);
    assert.ok(before);
    assert.equal(before.fill.relationshipId, 'rId1');
    assert.equal(source.apply({ kind: 'presentation.splitDiagramShapes', slideId: '256', shapeId: '31' }).changed, true);
    const item = group(source);
    assert.equal(item.type, 'group');
    const picture = item.children.find(shape => shape.fill?.resourceId === image);
    assert.notEqual(picture.fill.relationshipId, 'rId1', 'slide rId1 remains the layout');
    assert.deepEqual(picture.bounds, before.bounds);
    assert.ok(item.children.some(shape => shape.text === 'Pressure log'));
    assert.ok(item.children.some(shape => shape.geometry.preset === 'rightArrow'));
    assert.strictEqual(source.ast().source,initial.source);
    assert.strictEqual(source.ast().presentation.slides[1],initial.presentation.slides[1]);
    assert.equal(source.ast().shapeStructureEdits.at(-1).kind,'splitDiagram');
    grouped = source.serialize();
  } finally { source.close(); }

  const before = unzipSync(original), after = unzipSync(grouped);
  for (const part of Object.keys(before)) {
    if (!['ppt/slides/slide1.xml','ppt/slides/_rels/slide1.xml.rels'].includes(part)) assert.deepEqual(after[part], before[part], part);
  }
  const xml = Buffer.from(after['ppt/slides/slide1.xml']).toString();
  const relations = Buffer.from(after['ppt/slides/_rels/slide1.xml.rels']).toString();
  assert.match(xml, /<p:grpSp\b[^>]*><p:nvGrpSpPr><p:cNvPr id="31"/u);
  assert.doesNotMatch(xml, /<a:graphicData/u);
  assert.match(relations, /Target="..\/media\/diagramIntakeCard.png"/u);
  const reopened = open(grouped);
  let bytes;
  try {
    assert.equal(group(reopened).type, 'group');
    assert.equal(reopened.apply({ kind: 'presentation.ungroupShape', slideId: '256', shapeId: '31' }).changed, true);
    const label = slide(reopened).elements.find(shape => shape.text === 'Pressure log');
    assert.ok(label);
    assert.equal(reopened.apply({ kind: 'presentation.setShapeText', slideId: '256', shapeId: label.id,
      paragraphs: [{ runs: [{ text: 'Pressure log confirmed' }] }] }).changed, true);
    assert.ok(slide(reopened).elements.some(shape => shape.text === 'Pressure log confirmed'));
    assert.ok(slide(reopened).elements.some(shape => shape.fill?.resourceId === image));
    bytes = reopened.serialize();
  } finally { reopened.close(); }
  const final = open(bytes);
  try {
    assert.ok(slide(final).elements.some(shape => shape.text === 'Pressure log confirmed'));
    assert.ok(slide(final).elements.some(shape => shape.fill?.resourceId === image));
  } finally { final.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-66-native-split-then-edited.pptx'), bytes);
});

test('PPTX-E221 splits an unsaved SmartArt revision and edits its ordinary shape in the same AST', async () => {
  const session = open(original);
  let saved;
  try {
    const nodeId=group(session).diagram.nodes.find(node=>node.text==='Pressure log').id;
    session.apply({ kind:'presentation.setDiagramNodeText',slideId:'256',shapeId:'31',nodeId,text:'Live diagram text' });
    session.apply({ kind:'presentation.splitDiagramShapes',slideId:'256',shapeId:'31' });
    const child=group(session).children.find(shape=>shape.text==='Live diagram text');
    assert.ok(child);
    const read=() => session.preview({ view:'pptx-agent-ast',selector:{ scope:'text',page:1,shapeId:child.id } }).pptx;
    assert.equal(read().paragraphs.items[0].text,'Live diagram text');
    assert.equal(session.apply({ kind:'presentation.setShapeText',slideId:'256',shapeId:child.id,
      paragraphs:[{ runs:[{ text:'Live ordinary DrawingML text' }] }] }).changed,true);
    assert.equal(read().paragraphs.items[0].text,'Live ordinary DrawingML text');
    saved=session.serialize();
  } finally { session.close(); }
  const cold=open(saved);
  try {
    assert.ok(group(cold).children.some(shape=>shape.text==='Live ordinary DrawingML text'));
    assert.ok(group(cold).children.some(shape=>shape.fill?.resourceId===image));
    assert.equal((await cold.validateSchema({})).invalidParts,0);
  } finally { cold.close(); }
  writeFileSync(join(output,'pptx-66-split-current-ast-reopened.pptx'),saved);
});
