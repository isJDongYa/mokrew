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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-diagram-structure');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const name = 'pptx-65-smartart-node-placement-and-levels.pptx';
const fixture = join(fixtures, name);
const original = readFileSync(fixture);
const open = bytes => createPptxDocumentSession(fixture, bytes);
const diagram = (session, index) => session.ast().presentation.slides[index].elements.find(shape => shape.type === 'diagram').diagram;
const node = (diagram, label) => diagram.hierarchy.find(item => item.title === label);
const card = (diagram, label) => diagram.drawing.find(item => item.text === label);
const level = (diagram, label) => node(diagram, label).depth;
const agent = (session, page, selector) => session.preview({ view:'pptx-agent-ast',
  selector:{ scope:'diagram',page,shapeId:'31',...selector } }).pptx;

test('PPTX-E214 inserts beside a selected node and rewrites ordered semantic, render and geometry links', () => {
  const session = open(original);
  let saved;
  try {
    const initial = session.ast();
    const starting = diagram(session, 0);
    assert.equal(starting.canInsert, true);
    const location = starting.nodes.find(node => node.text === 'Compare sensors').id;
    const command = { kind: 'presentation.insertDiagramNode', slideId: '256', shapeId: '31', nodeId: location,
      position: 'before', text: 'Recheck pressure' };
    assert.equal(session.apply(command).changed, true);
    const outcome = diagram(session, 0);
    assert.deepEqual(outcome.labels, ['Pressure log', 'Recheck pressure', 'Compare sensors', 'Confirm intake']);
    const x = outcome.labels.map(label => card(outcome, label).bounds.x);
    assert.deepEqual(x, [...new Set(x)].sort((a, b) => a - b));
    assert.equal(outcome.canInsert, true);
    assert.strictEqual(session.ast().source,initial.source);
    assert.strictEqual(session.ast().presentation.slides[1],initial.presentation.slides[1]);
    assert.deepEqual(agent(session,1,{limit:1,snapshot: session.preview({ view: 'pptx-agent-ast' }).snapshot, offset:1}).nodes.items.map(value=>value.text),['Recheck pressure']);
    saved = session.serialize();
  } finally { session.close(); }

  const after = unzipSync(saved);
  for (const part of ['data1', 'drawing1']) assert.match(Buffer.from(after['ppt/diagrams/' + part + '.xml']).toString(), /Recheck pressure/u);
  const reopened = open(saved);
  try { assert.equal(diagram(reopened, 0).labels[1], 'Recheck pressure') }
  finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-65-native-inserted-node-reopened.pptx'), saved);
});

test('PPTX-E215 PPTX-E216 promote and demote different hierarchy nodes while retaining actual connectors', () => {
  const session = open(original);
  let saved;
  try {
    const starting = diagram(session, 1);
    const gauge = node(starting, 'Gauge audit');
    const log = node(starting, 'Gauge log');
    const begin = { gauge: card(starting, 'Gauge audit').bounds.y, log: card(starting, 'Gauge log').bounds.y };
    assert.equal(level(starting, 'Gauge audit'), 5);
    assert.equal(level(starting, 'Gauge log'), 4);
    const edit = (item, direction) => session.apply({ kind: 'presentation.changeDiagramNodeLevel', slideId: '257',
      shapeId: '31', nodeId: item.id, direction });
    assert.equal(edit(gauge, 'promote').changed, true);
    assert.equal(edit(log, 'demote').changed, true);
    const current = diagram(session, 1);
    assert.equal(node(current, 'Gauge audit').parentId, node(current, 'Intake').id);
    assert.equal(node(current, 'Gauge log').parentId, node(current, 'Flow check').id);
    assert.equal(level(current, 'Gauge audit'), 4);
    assert.equal(level(current, 'Gauge log'), 5);
    assert.deepEqual(agent(session,2,{nodeId:gauge.id}).nodes.items[0].hierarchy,
      {depth:4,parentId:node(current,'Intake').id,canPromote:true,canDemote:true});
    assert.ok(card(current, 'Gauge audit').bounds.y < begin.gauge);
    assert.ok(card(current, 'Gauge log').bounds.y > begin.log);
    assert.equal(current.drawing.length, starting.drawing.length);
    saved = session.serialize();
  } finally { session.close(); }

  const before = unzipSync(original), after = unzipSync(saved);
  for (const name of Object.keys(before)) if (!['ppt/diagrams/data2.xml', 'ppt/diagrams/drawing2.xml'].includes(name)) {
    assert.deepEqual(after[name], before[name], name);
  }
  const reopened = open(saved);
  try {
    const current = diagram(reopened, 1);
    assert.equal(node(current, 'Gauge audit').parentId, node(current, 'Intake').id);
    assert.equal(node(current, 'Gauge log').parentId, node(current, 'Flow check').id);
    assert.equal(level(current, 'Gauge audit'), 4);
    assert.equal(level(current, 'Gauge log'), 5);
  } finally { reopened.close(); }
  writeFileSync(join(output, 'pptx-65-native-hierarchy-levels-reopened.pptx'), saved);
});
