import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const name = 'docx-94-canal-shift-smartart-hierarchy.docx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/docx');
const output = resolve(process.argv[3] ?? 'dist/test-results/docx-diagram-hierarchy');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createDocxDocumentSession: open } = await import(pathToFileURL(
  join(tree, 'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js')).href);
const { compileDocxArchive } = await import(pathToFileURL(
  join(tree, 'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js')).href);
const bytes = readFileSync(join(fixtures, name));
const dataPart = 'word/diagrams/data1.xml';
const drawingPart = 'word/diagrams/drawing1.xml';
const block = session => session.ast().word.blocks.find(item => item.drawingKind === 'diagram');
const y = (diagram, label) => diagram.cachedDrawing.find(shape => shape.label?.text === label).y;
const find = (diagram, title) => diagram.hierarchy.find(node => node.title === title);
const original = unzipSync(bytes);

test('DOCX-E191 moves a SmartArt branch up and down and keeps both native connection graphs, node identity and cached shape geometry', async () => {
  mkdirSync(output, { recursive: true });
  const session = open(name, bytes);
  const before = session.ast();
  const initial = block(session);
  const moving = find(initial.diagram, 'Gauge log'), child = find(initial.diagram, 'Gauge audit');
  const inlet = find(initial.diagram, 'Intake'), lead = find(initial.diagram, 'Shift lead');
  assert.deepEqual([moving.depth, moving.parentId, child.depth, child.parentId], [4, inlet.id, 5, moving.id]);
  assert.equal(initial.diagram.cachedDrawing.filter(shape => shape.vectorPaths?.length).length, 7);
  const command = { kind: 'word.changeDiagramLevel', drawingId: initial.drawingId, nodeId: moving.id, direction: 'promote' };
  assert.throws(() => session.apply({ ...command, nodeId: lead.id }), /cannot move/u);
  assert.equal(session.ast(), before);
  assert.deepEqual(session.apply(command).changedParts, [dataPart, drawingPart]);
  const after = session.ast();
  assert.equal(after.mainPart, before.mainPart);
  assert.deepEqual(after.xmlParts.filter(part => part.modified).map(part => part.path).sort(), [dataPart, drawingPart]);
  assert.equal(find(block(session).diagram, 'Gauge log').parentId, lead.id);
  assert.equal(session.state().legacyFallbackCount, 0);
  assert.ok(session.undo());
  assert.equal(find(block(session).diagram, 'Gauge log').parentId, inlet.id);
  assert.ok(session.redo());
  const saved = session.save();
  session.close();
  assert.deepEqual(unzipSync(compileDocxArchive(after, new Map(Object.entries(original)))), unzipSync(saved));
  const promotedPath = join(output, 'promoted-' + name);
  writeFileSync(promotedPath, saved);
  const promoted = open(promotedPath, readFileSync(promotedPath));
  const changed = block(promoted).diagram;
  assert.deepEqual([find(changed, 'Gauge log').depth, find(changed, 'Gauge log').parentId,
    find(changed, 'Gauge audit').depth, find(changed, 'Gauge audit').parentId], [3, lead.id, 4, moving.id]);
  assert.equal(y(changed, 'Gauge log'), y(changed, 'Intake'));
  assert.equal(y(changed, 'Gauge audit'), y(changed, 'Flow check'));
  assert.ok(y(changed, 'Gauge audit') > y(changed, 'Gauge log'));
  assert.deepEqual(changed.hierarchy.map(node => node.id).sort(), initial.diagram.hierarchy.map(node => node.id).sort());
  const link = changed.connections.find(edge => edge.type === 'parent-of' && edge.destinationId === moving.id);
  assert.deepEqual([link.sourceId, link.sourceOrder], [lead.id, 1]);
  const parts = unzipSync(saved);
  assert.notDeepEqual(parts[dataPart], original[dataPart]);
  assert.notDeepEqual(parts[drawingPart], original[drawingPart]);
  const data = Buffer.from(parts[dataPart]).toString();
  assert.ok(data.includes('presAssocID="' + moving.id + '" presName="hierRoot3"'));
  assert.ok(data.includes('presAssocID="' + child.id + '" presName="hierRoot4"'));
  for (const part of ['layout1.xml', 'quickStyle1.xml', 'colors1.xml']) {
    assert.deepEqual(parts['word/diagrams/' + part], original['word/diagrams/' + part]);
  }
  assert.deepEqual((await promoted.validateSchema()).issues, []);
  assert.ok(promoted.apply({ ...command, direction: 'demote' }).changed);
  const down = join(output, 'demoted-' + name);
  writeFileSync(down, promoted.save());
  const restored = open(down, readFileSync(down));
  const diagram = block(restored).diagram;
  assert.deepEqual(diagram.hierarchy, initial.diagram.hierarchy);
  assert.equal(y(diagram, 'Gauge log'), y(diagram, 'Flow check'));
  assert.ok(y(diagram, 'Gauge audit') > y(diagram, 'Gauge log'));
  assert.deepEqual((await restored.validateSchema()).issues, []);
});
