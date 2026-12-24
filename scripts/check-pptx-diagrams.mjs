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
import { unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-diagrams');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const { compilePptxArchive } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/compiler/package.js')).href);
const { readOoxmlArchive } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/document/dist/opc/opc/package.js')).href);
const fixture = join(fixtures, 'pptx-60-smartart-process-and-hierarchy.pptx');
const original = readFileSync(fixture);
const open = bytes => createPptxDocumentSession(fixture, bytes);
const diagramAt = (session, index) => session.ast().presentation.slides[index].elements.find(shape => shape.type === 'diagram');
const native = index => 'ppt/diagrams/' + index + '.xml';
const revised = 'Gate handover & review';
const readDiagram = (session, page, selector) => session.preview({ view:'pptx-agent-ast',
  selector:{ scope:'diagram', page, shapeId:diagramAt(session,page-1).id, ...selector } });

function algorithms(layout) {
  return [...layout.algorithms.map(item => item.type), ...layout.children.flatMap(algorithms)];
}

test('PPTX-P189–P191 distinguish source hierarchy, layout definition, theme style and actual fallback drawing', () => {
  const session = open(original);
  try {
    const process = diagramAt(session, 0).diagram, hierarchy = diagramAt(session, 1).diagram;
    assert.deepEqual(process.labels, ['Intake check', 'Gate review', 'Dispatch']);
    assert.ok(hierarchy.labels.includes('Shift lead') && hierarchy.labels.includes('Gauge audit'));
    const shiftLead = hierarchy.nodes.find(node => node.text === 'Shift lead');
    const intake = hierarchy.nodes.find(node => node.text === 'Intake');
    assert.ok(hierarchy.connections.some(link => link.sourceId === shiftLead.id && link.destinationId === intake.id));
    assert.match(process.layout.id, /process/iu);
    assert.notEqual(hierarchy.layout.id, process.layout.id);
    assert.ok(algorithms(process.layout.tree).includes('lin'));
    assert.ok(algorithms(hierarchy.layout.tree).includes('hierRoot'));
    assert.equal(process.parts.quickStyle, native('quickStyle1'));
    assert.equal(process.parts.colors, native('colors1'));
    assert.equal(process.parts.drawing, native('drawing1'));
    assert.equal(hierarchy.parts.drawing, native('drawing2'));
    assert.equal(process.drawing[1].text, 'Intake check');
    assert.ok(process.drawing[1].geometry.paths.length);
    assert.ok(process.drawing[1].bounds.width > 0);
    assert.ok(hierarchy.drawing.length > process.drawing.length);
  } finally { session.close(); }
});

test('PPTX-E213 edits the matched DrawingML semantic and cached label and preserves other diagram parts', () => {
  const session = open(original);
  let edited;
  try {
    const starting = session.ast();
    const slide = session.ast().presentation.slides[0];
    const shape = diagramAt(session, 0);
    const node = shape.diagram.nodes.find(node => node.text === 'Gate review');
    assert.equal(node.editable, true);
    const command = { kind: 'presentation.setDiagramNodeText', slideId: slide.id, shapeId: shape.id, nodeId: node.id, text: revised };
    assert.throws(() => session.apply({ ...command, nodeId: 'missing' }), /semantic node does not exist/u);
    const result = session.apply(command);
    assert.equal(result.changed, true);
    assert.deepEqual(result.changedParts, [native('data1'), native('drawing1')]);
    assert.strictEqual(session.ast().source,starting.source);
    assert.strictEqual(session.ast().presentation.slides[1],starting.presentation.slides[1]);
    assert.deepEqual(session.ast().dirtyFields[shape.meta.nodeId],['diagramMarkup']);
    assert.strictEqual(diagramAt(session,0).diagramMarkup.layout,shape.diagramMarkup.layout);
    assert.notStrictEqual(diagramAt(session,0).diagramMarkup.data,shape.diagramMarkup.data);
    assert.equal(shape.diagram.nodes.find(item => item.id === node.id).text,'Gate review');
    const current = readDiagram(session,1,{ limit:1,snapshot: session.preview({ view: 'pptx-agent-ast' }).snapshot, offset:1,detail:true });
    assert.equal(current.pptx.nodes.items[0].text,revised);
    assert.equal(current.pptx.nodes.nextOffset,2);
    assert.equal(current.pptx.connections.items.length,1);
    assert.deepEqual(readDiagram(session,1,{ nodeId:node.id }).pptx.nodes.items,current.pptx.nodes.items);
    assert.throws(() => readDiagram(session,1,{ nodeId:'not-present' }),/不存在/u);
    assert.equal(session.apply(command).changed, false);
    edited = session.serialize();
    assert.deepEqual(Buffer.from(compilePptxArchive(session.ast(),readOoxmlArchive(original)).bytes),Buffer.from(edited));
  } finally { session.close(); }

  const before = unzipSync(original), after = unzipSync(edited);
  for (const [part, value] of Object.entries(before)) {
    if (![native('data1'), native('drawing1')].includes(part)) assert.deepEqual(after[part], value, part);
  }
  for (const file of [native('data1'), native('drawing1')]) assert.match(Buffer.from(after[file]).toString(), /Gate handover &amp; review/u);
  const reopened = open(edited);
  try {
    const diagram = diagramAt(reopened, 0).diagram;
    assert.ok(diagram.labels.includes(revised));
    assert.ok(diagram.drawing.some(shape => shape.text === revised));
    assert.ok(diagramAt(reopened, 1).diagram.labels.includes('Gauge audit'));
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-60-smartart-text-native-reopened.pptx'), edited);
});

test('PPTX-E213 duplicate snapshots keep their diagram edits when the original changes again', () => {
  const session = open(original);
  let saved;
  try {
    const slideId = session.ast().presentation.slides[0].id;
    const shape = diagramAt(session,0);
    const nodeId = shape.diagram.nodes.find(node=>node.text==='Gate review').id;
    const update = text => session.apply({ kind:'presentation.setDiagramNodeText', slideId, shapeId:shape.id, nodeId, text });
    assert.equal(update('Captured before duplicate').changed,true);
    assert.equal(session.apply({ kind:'presentation.duplicateSlide',slideId,position:1 }).changed,true);
    assert.equal(update('Original after duplicate').changed,true);
    assert.equal(readDiagram(session,1,{nodeId}).pptx.nodes.items[0].text,'Original after duplicate');
    assert.equal(readDiagram(session,2,{nodeId}).pptx.nodes.items[0].text,'Captured before duplicate');
    saved=session.serialize();
  } finally { session.close(); }
  const cold=open(saved);
  try {
    assert.equal(readDiagram(cold,1,{}).pptx.nodes.items[1].text,'Original after duplicate');
    assert.equal(readDiagram(cold,2,{}).pptx.nodes.items[1].text,'Captured before duplicate');
    assert.notEqual(diagramAt(cold,0).diagram.parts.data,diagramAt(cold,1).diagram.parts.data);
  } finally { cold.close(); }
});

test('PPTX-E213 forks a shared native model and cache before changing only the selected SmartArt', () => {
  const archive = unzipSync(original);
  const first = 'ppt/slides/slide1.xml';
  const third = 'ppt/slides/slide3.xml';
  const firstLinks = 'ppt/slides/_rels/slide1.xml.rels';
  const thirdLinks = 'ppt/slides/_rels/slide3.xml.rels';
  const text = part => Buffer.from(archive[part]).toString('utf8');
  const encode = value => new TextEncoder().encode(value);
  const linked = Array.from(text(firstLinks).matchAll(/<Relationship\b[^>]*\/diagram(?:Data|Layout|QuickStyle|Colors|Drawing)"[^>]*\/>/gu), match => match[0]);
  assert.equal(linked.length, 5, 'copy the complete native diagram relationship set');
  const graph = text(first).match(/<p:graphicFrame\b[\s\S]*?<\/p:graphicFrame>/u)[0];
  archive[third] = encode(text(third).replace('</p:spTree>', graph + '</p:spTree>'));
  archive[thirdLinks] = encode(text(thirdLinks).replace('</Relationships>', linked.join('') + '</Relationships>'));

  let bytes;
  const shared = open(zipSync(archive));
  try {
    const slide = shared.ast().presentation.slides[0];
    const initial = diagramAt(shared, 0);
    assert.equal(diagramAt(shared, 2).diagram.parts.data, native('data1'));
    const node = initial.diagram.nodes.find(node => node.text === 'Gate review');
    const edit = shared.apply({ kind: 'presentation.setDiagramNodeText', slideId: slide.id, shapeId: initial.id,
      nodeId: node.id, text: revised });
    assert.equal(edit.changed, true);
    assert.deepEqual(edit.changedParts,['[Content_Types].xml',first,firstLinks,native('data3'),native('drawing3')].sort());
    bytes = shared.serialize();
  } finally { shared.close(); }

  const changed = unzipSync(bytes);
  for (const part of [native('data1'), native('drawing1'), third, thirdLinks]) assert.deepEqual(changed[part], archive[part], part);
  const reopened = open(bytes);
  try {
    const selected = diagramAt(reopened, 0).diagram, peer = diagramAt(reopened, 2).diagram;
    assert.notEqual(selected.parts.data, peer.parts.data);
    assert.notEqual(selected.parts.drawing, peer.parts.drawing);
    assert.deepEqual(peer.labels, ['Intake check', 'Gate review', 'Dispatch']);
    assert.ok(selected.labels.includes(revised));
    assert.ok(selected.drawing.some(shape => shape.text === revised));
    assert.ok(peer.drawing.some(shape => shape.text === 'Gate review'));
    assert.equal(peer.textConflicts[0].cachedText,'Prior review');
    assert.equal(selected.textConflicts, undefined);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-60-shared-diagram-after-native-edit.pptx'), bytes);
});

test('PPTX-E213 forks a graph whose drawing relationship belongs to the shared data part', async () => {
  const source = readFileSync(join(fixtures,'regressions/pptx-108-smartart-data-owned-cache.pptx'));
  const session = open(source);
  let saved;
  try {
    const before = session.ast();
    const shape = diagramAt(session,0);
    const peer = diagramAt(session,2);
    assert.deepEqual(shape.diagram.parts,peer.diagram.parts);
    assert.equal(shape.diagram.parts.drawing,native('drawing1'));
    const node = shape.diagram.nodes.find(node=>node.text==='Gate review');
    const change = session.apply({kind:'presentation.setDiagramNodeText',slideId:before.presentation.slides[0].id,
      shapeId:shape.id,nodeId:node.id,text:'Local drawing relationship'});
    assert.equal(change.changed,true);
    assert.strictEqual(diagramAt(session,2),peer);
    saved=session.serialize();
    const left=unzipSync(source), right=unzipSync(saved);
    const changed=Object.keys(right).filter(part=>!left[part] || !Buffer.from(left[part]).equals(Buffer.from(right[part])));
    assert.deepEqual(change.changedParts,changed.sort());
  } finally { session.close(); }
  const cold = open(saved);
  try {
    const selected=diagramAt(cold,0).diagram, peer=diagramAt(cold,2).diagram;
    assert.equal(selected.labels[1],'Local drawing relationship');
    assert.equal(peer.labels[1],'Gate review');
    assert.notEqual(selected.parts.data,peer.parts.data);
    assert.notEqual(selected.parts.drawing,peer.parts.drawing);
    const dependencies=cold.ast().source.relationshipSets.find(set=>set.sourcePart===selected.parts.data).relationships;
    assert.equal(dependencies.find(relation=>relation.id==='rId9').resolvedTarget,selected.parts.drawing);
    assert.equal((await cold.validateSchema({})).invalidParts,0);
  } finally { cold.close(); }
  writeFileSync(join(output,'pptx-108-smartart-data-owned-cache-reopened.pptx'),saved);
});
