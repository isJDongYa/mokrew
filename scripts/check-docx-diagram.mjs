import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const root = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
const name = 'docx-55-canal-operation-smartart.docx';
const contents = readFileSync(join(root, '__echoink_document_fixtures__', 'docx', name));
const source = () => open(name, contents);
const object = session => session.ast().word.blocks.flatMap(
  block => (block.runs ?? []).map(run => run.image).filter(image => image?.drawingKind === 'diagram'))[0];
const diagram = session => object(session).diagram;
const labels = value => value.cachedDrawing.map(item => item.label?.text).filter(Boolean);
const dataPath = 'word/diagrams/data1.xml';
const cachePath = 'word/diagrams/drawing1.xml';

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
  assert.deepEqual(shapes.map(shape => shape.geometry), ['rightArrow', 'roundRect', 'roundRect', 'roundRect']);
  assert.deepEqual(labels(value), ['Intake check', 'Prior review', 'Dispatch']);
  assert.ok(shapes[2].x > shapes[1].x && shapes[3].x > shapes[2].x);
  assert.ok(shapes[2].fill.startsWith('#'));
  assert.notEqual(shapes[0].fill, shapes[2].fill);
  assert.equal(shapes[2].label.color, '#FFFFFF');
});

test('DOCX-E192 refreshes stale native SmartArt label paint by association and preserves geometry', () => {
  const session = source();
  const old = diagram(session);
  const result = session.apply({ kind: 'word.refreshDiagramDrawing', drawingId: object(session).drawingId });
  assert.equal(result.changed, true);
  assert.ok(result.changedParts.includes(cachePath));
  assert.equal(session.state().legacyFallbackCount, 0);
  assert.deepEqual(labels(diagram(session)), ['Intake check', 'Gate review', 'Dispatch']);
  const saved = session.serialize();
  assert.ok(session.undo());
  assert.deepEqual(session.serialize(), contents);
  assert.ok(session.redo());
  const reopened = open(name, saved);
  assert.deepEqual(labels(diagram(reopened)), ['Intake check', 'Gate review', 'Dispatch']);
  const positions = value => value.cachedDrawing.map(({ label, ...shape }) => [shape, label?.frame]);
  assert.deepEqual(positions(diagram(reopened)), positions(old));
  for (const part of [dataPath, 'word/_rels/document.xml.rels', 'word/diagrams/layout1.xml', 'word/diagrams/quickStyle1.xml']) {
    assert.deepEqual(reopened.readPart(part), source().readPart(part));
  }
  if (output) {
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'docx-55-smartart-refreshed.docx'), saved);
  }
});

test('DOCX-E190 appends semantic, transition, presentation and drawing nodes in one native write', () => {
  const session = source();
  assert.equal(diagram(session).canAppendNode, true);
  const result = session.apply({ kind: 'word.insertDiagramNode', drawingId: object(session).drawingId, text: 'Archive reading' });
  assert.equal(result.changed, true);
  assert.equal(session.state().legacyFallbackCount, 0);
  for (const part of [dataPath, cachePath]) assert.ok(result.changedParts.includes(part));
  const saved = session.serialize();
  assert.ok(session.undo());
  assert.deepEqual(session.serialize(), contents);
  assert.ok(session.redo());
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
  if (output) writeFileSync(join(output, 'docx-55-smartart-node-added.docx'), saved);
});
