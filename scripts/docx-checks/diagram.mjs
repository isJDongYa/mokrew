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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'diagram');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root = checkFiles.root;
const output = checkFiles.output;
const name = 'docx-55-canal-operation-smartart.docx';
const contents = readFileSync(join(root, '__echoink_document_fixtures__', 'docx', name));
const source = () => open(name, contents);
const object = session => session.ast().word.blocks.flatMap(
  block => (block.runs ?? []).map(run => run.image).filter(image => image?.drawingKind === 'diagram'))[0];
const diagram = session => object(session).diagram;
const labels = value => value.cachedDrawing.map(item => item.label?.text).filter(Boolean);
const dataPath = 'word/diagrams/data1.xml';
const cachePath = 'word/diagrams/drawing1.xml';
const storyRels = 'word/_rels/document.xml.rels';

function checkDraft(session, before, original, changedParts) {
  const ast = session.ast();
  assert.equal(ast.mainPart, before.mainPart);
  assert.deepEqual(ast.xmlParts.filter(part => part.modified).map(part => part.path).sort(), [...changedParts].sort());
  for (const part of ast.xmlParts) if (!part.modified) assert.equal(part, before.xmlParts.find(prior => prior.path === part.path));
  const saved = session.serialize();
  const existing = unzipSync(original);
  const resulting = unzipSync(saved);
  assert.deepEqual(Object.keys(resulting).filter(path => !Buffer.from(resulting[path]).equals(existing[path])).sort(), [...changedParts].sort());
  session.close();
  assert.deepEqual(unzipSync(compileDocxArchive(ast, new Map(Object.entries(existing)))), resulting);
  return saved;
}

function witness(filename, bytes) {
  writeFileSync(join(output, filename), bytes);
}

test('DOCX-P257 separates SmartArt semantic parent edges, ordering, and presentation associations', () => {
  const session = source();
  const value = diagram(session);
  const root = value.nodes.find(node => node.type === 'document');
  const byId = new Map(value.nodes.map(node => [node.id, node]));
  const edges = value.connections.filter(item => item.sourceId === root.id && item.type === 'parent-of')
    .sort((left, right) => left.sourceOrder - right.sourceOrder);
  assert.deepEqual(edges.map(edge => byId.get(edge.destinationId).text), ['Intake check', 'Gate review', 'Dispatch']);
  assert.ok(value.nodes.filter(node => node.type === 'presentation').length >= 4);
  assert.ok(value.connections.some(edge => edge.type === 'presentation-of' && byId.get(edge.sourceId).text === 'Gate review'));
  assert.deepEqual(session.serialize(), contents);
});

test('DOCX-P258 resolves the diagram layout, colors, quick style and explicit story-scoped last drawing', () => {
  const session = source();
  const value = diagram(session);
  assert.deepEqual(value.parts, { data: dataPath, drawing: cachePath,
    layout: 'word/diagrams/layout1.xml', quickStyle: 'word/diagrams/quickStyle1.xml', colors: 'word/diagrams/colors1.xml' });
  const shapes = value.cachedDrawing;
  for (const path of Object.values(value.parts)) {
    assert.ok(session.ast().xmlParts.some(part => part.path === path && !part.modified));
  }
  assert.deepEqual(shapes.map(shape => shape.geometry), ['rightArrow', 'roundRect', 'roundRect', 'roundRect']);
  assert.deepEqual(labels(value), ['Intake check', 'Prior review', 'Dispatch']);
  assert.ok(shapes[2].x > shapes[1].x && shapes[3].x > shapes[2].x);
  assert.ok(shapes[2].fill.startsWith('#'));
  assert.notEqual(shapes[0].fill, shapes[2].fill);
  assert.equal(shapes[2].label.color, '#FFFFFF');
});

test('DOCX-E192 refreshes stale native SmartArt label paint by association and preserves geometry', async () => {
  const session = source();
  const before = session.ast();
  const old = diagram(session);
  const command = { kind: 'word.refreshDiagramDrawing', drawingId: object(session).drawingId };
  const result = session.apply(command);
  assert.equal(result.changed, true);
  assert.deepEqual(result.changedParts, [cachePath]);
  assert.deepEqual(labels(diagram(session)), ['Intake check', 'Gate review', 'Dispatch']);
  assert.ok(session.undo());
  assert.deepEqual(session.serialize(), contents);
  assert.ok(session.redo());
  const refreshed = session.ast();
  assert.equal(session.apply(command).changed, false);
  assert.equal(session.ast(), refreshed);
  const saved = checkDraft(session, before, contents, [cachePath]);
  const reopened = open(name, saved);
  assert.deepEqual(labels(diagram(reopened)), ['Intake check', 'Gate review', 'Dispatch']);
  const positions = value => value.cachedDrawing.map(({ label, ...shape }) => [shape, label?.frame]);
  assert.deepEqual(positions(diagram(reopened)), positions(old));
  for (const part of [dataPath, 'word/_rels/document.xml.rels', 'word/diagrams/layout1.xml', 'word/diagrams/quickStyle1.xml']) {
    assert.deepEqual(reopened.readPart(part), source().readPart(part));
  }
  assert.deepEqual((await reopened.validateSchema()).issues, (await source().validateSchema()).issues);
  witness('docx-55-smartart-refreshed.docx', saved);
});

test('DOCX-E190 appends semantic, transition, presentation and drawing nodes in one native write', async () => {
  const session = source();
  const before = session.ast();
  assert.equal(diagram(session).canAppendNode, true);
  const result = session.apply({ kind: 'word.insertDiagramNode', drawingId: object(session).drawingId, text: 'Archive reading' });
  assert.equal(result.changed, true);
  assert.deepEqual(result.changedParts, [dataPath, cachePath]);
  assert.equal(diagram(session).nodes.find(node => node.text === 'Archive reading').type, 'node');
  assert.ok(session.undo());
  assert.deepEqual(session.serialize(), contents);
  assert.ok(session.redo());
  const saved = checkDraft(session, before, contents, [dataPath, cachePath]);
  const reopened = open(name, saved);
  const native = diagram(reopened);
  const added = native.nodes.find(node => node.text === 'Archive reading');
  const root = native.nodes.find(node => node.type === 'document');
  assert.equal(added.type, 'node');
  assert.ok(native.connections.some(edge => edge.type === 'parent-of' && edge.sourceId === root.id
    && edge.destinationId === added.id && edge.sourceOrder === 3));
  const relation = native.connections.find(edge => edge.type === 'presentation-of' && edge.sourceId === added.id);
  const paint = native.cachedDrawing.find(shape => shape.modelId === relation.destinationId);
  assert.equal(paint.label.text, 'Archive reading');
  assert.ok(paint.x > native.cachedDrawing.at(-2).x);
  assert.deepEqual(reopened.readPart('word/diagrams/layout1.xml'), source().readPart('word/diagrams/layout1.xml'));
  assert.equal(native.canAppendNode, true);
  assert.deepEqual((await reopened.validateSchema()).issues, (await source().validateSchema()).issues);
  witness('docx-55-smartart-node-added.docx', saved);
});

test('SmartArt edits use the latest node and cache drafts and roll back a failed group', () => {
  const session = source();
  const before = session.ast();
  const drawingId = object(session).drawingId;
  const nodeId = diagram(session).nodes.find(node => node.text === 'Gate review').id;
  const update = { kind: 'word.updateDiagram', drawingId, nodes: [{ id: nodeId, text: 'Valve review confirmed' }] };
  const batch = { kind: 'document.batch', commands: [update,
    { kind: 'word.insertDiagramNode', drawingId, text: 'Archive reading' }] };
  assert.throws(() => session.apply({ ...batch, commands: [...batch.commands,
    { ...update, nodes: [{ id: 'unknown node', text: 'late mismatch' }] }] }), /diagram node does not exist/u);
  assert.equal(session.ast(), before);
  assert.deepEqual(session.serialize(), contents);
  assert.deepEqual(session.apply(batch).changedParts, [dataPath, cachePath]);
  assert.equal(diagram(session).nodes.find(node => node.id === nodeId).text, 'Valve review confirmed');
  const wanted = ['Intake check', 'Valve review confirmed', 'Dispatch', 'Archive reading'];
  assert.deepEqual(labels(diagram(session)), wanted);
  const saved = checkDraft(session, before, contents, [dataPath, cachePath]);
  const reopened = open(name, saved);
  assert.deepEqual(labels(diagram(reopened)), wanted);
  witness('docx-55-smartart-edited-and-added.docx', saved);
});

test('SmartArt resolves a data-part-scoped fallback drawing with an OPC-equivalent target name', () => {
  const entries = unzipSync(contents);
  const story = Buffer.from(entries[storyRels]).toString();
  const relation = story.match(/<Relationship\b[^>]*\bType="[^"]+\/diagramDrawing"[^>]*\/>/u)?.[0];
  assert.ok(relation);
  entries[storyRels] = Buffer.from(story.replace(relation, ''));
  const dataRels = 'word/diagrams/_rels/data1.xml.rels';
  entries[dataRels] = Buffer.from('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + relation.replace('Target="diagrams/drawing1.xml"', 'Target="DRAWING1.XML"') + '</Relationships>');
  const variant = zipSync(entries);
  const session = open(name, variant);
  const before = session.ast();
  assert.equal(diagram(session).parts.drawing, cachePath);
  const result = session.apply({ kind: 'word.refreshDiagramDrawing', drawingId: object(session).drawingId });
  assert.deepEqual(result.changedParts, [cachePath]);
  const saved = checkDraft(session, before, variant, [cachePath]);
  assert.deepEqual(labels(diagram(open(name, saved))), ['Intake check', 'Gate review', 'Dispatch']);
});
