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
import { unzipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'diagram-hierarchy');

const name = 'docx-94-canal-shift-smartart-hierarchy.docx';
const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const bytes = readFileSync(join(fixtures, name));
const dataPart = 'word/diagrams/data1.xml';
const drawingPart = 'word/diagrams/drawing1.xml';
const block = session => session.ast().word.blocks.find(item => item.drawingKind === 'diagram');
const y = (diagram, label) => diagram.cachedDrawing.find(shape => shape.label?.text === label).y;
const find = (diagram, title) => diagram.hierarchy.find(node => node.title === title);
const original = unzipSync(bytes);

test('DOCX-E191 moves a SmartArt branch up and down and keeps both native connection graphs, node identity and cached shape geometry', async () => {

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

test('DOCX tree mutations retain associations, relative order and cache connectors',async()=>{
  const s=open(name,bytes),drawingId=block(s).drawingId;
  const read=(session=s)=>session.read({scope:'drawings',id:drawingId}).word.item;
  const selected=title=>find(read().diagram,title);
  const edit=(kind,args)=>({kind:'word.'+kind,drawingId,...args});
  const state=read();
  for(const op of ['insertDiagramNode','deleteDiagramNode','changeDiagramLevel'])assert.ok(state.operations.includes('word.'+op));
  const intake=selected('Intake').id,spill=selected('Spillway').id,log=selected('Gauge log').id,child=selected('Gauge audit').id;
  const move=(nodeId,parentId,index)=>edit('changeDiagramLevel',{nodeId,direction:'move',parentId,index});
  const insert=(nodeId,text)=>edit('insertDiagramNode',{nodeId,text,position:'child'});
  const remove=nodeId=>edit('deleteDiagramNode',{nodeId});
  for(const command of [move(intake,child),move(log,log),move(log,spill,3),remove(selected('Canal dispatch').id),
      insert('unknown','Invalid'),insert(log,''),{kind:'document.batch',commands:[insert(log,'Temp'),move(log,child)]}]){
    const before=s.ast(),revision=s.state().revision;
    assert.throws(()=>s.apply(command));
    assert.equal(s.ast(),before);assert.equal(s.state().revision,revision);assert.deepEqual(read(),state);
  }
  const apply=command=>{
    const before=read();
    assert.deepEqual(s.apply(command).changedParts,[dataPart,drawingPart]);
    const after=read();
    assert.ok(s.undo());assert.deepEqual(read(),before);assert.ok(s.redo());assert.deepEqual(read(),after);
    const {hierarchy,connections,cachedDrawing,nodes}=after.diagram;
    const ids=new Set(nodes.map(n=>n.id));assert.equal(ids.size,nodes.length);
    for(const link of connections)assert.ok(ids.has(link.sourceId)&&ids.has(link.destinationId),link.type);
    assert.equal(cachedDrawing.filter(shape=>shape.vectorPaths?.length).length,hierarchy.length-1);
    for(const member of hierarchy.filter(n=>n.parentId)){
      const semantic=connections.find(e=>e.type==='parent-of'&&e.destinationId===member.id);
      assert.equal(semantic.sourceId,member.parentId);
      assert.equal(semantic.sourceOrder,hierarchy.filter(n=>n.parentId===member.parentId).indexOf(member));
    }
  };
  apply(insert(intake,'Review'));
  const review=selected('Review').id;
  assert.equal(selected('Review').parentId,intake);
  apply(edit('changeDiagramLevel',{nodeId:review,direction:'earlier'}));
  assert.deepEqual(read().diagram.hierarchy.filter(n=>n.parentId===intake).map(n=>n.id),[selected('Flow check').id,review,log]);
  apply(move(log,spill,0));
  assert.equal(selected('Gauge log').parentId,spill);
  assert.equal(selected('Gauge audit').parentId,log);
  apply(move(child,review));
  apply(remove(review));
  assert.equal(selected('Gauge audit').parentId,intake);
  const snapshot=read(),saved=s.save(),parts=unzipSync(saved);
  for(const part of ['layout1.xml','colors1.xml','quickStyle1.xml'])assert.deepEqual(parts['word/diagrams/'+part],original['word/diagrams/'+part]);
  for(const part of [dataPart,drawingPart])assert.ok(!Buffer.from(parts[part]).includes(review));
  const cold=open(name,saved);assert.deepEqual(read(cold),snapshot);
  assert.deepEqual((await cold.validateSchema()).issues,[]);
  cold.close();s.close();
});

test('cannot attach a subtree when only its top node fits the depth budget',()=>{
  const s=open(name,bytes),drawingId=block(s).drawingId;
  const diagram=()=>s.read({scope:'drawings',id:drawingId}).word.item.diagram;
  const target=title=>find(diagram(),title);
  let nodeId=target('Gauge audit').id;
  for(const text of ['L6','L7','L8']){
    s.apply({kind:'word.insertDiagramNode',drawingId,nodeId,position:'child',text});
    nodeId=target(text).id;
  }
  const before=s.ast();
  assert.throws(()=>s.apply({kind:'word.changeDiagramLevel',drawingId,nodeId:target('Spillway').id,
    direction:'move',parentId:target('L7').id}),/maximum depth/u);
  assert.throws(()=>s.apply({kind:'word.insertDiagramNode',drawingId,nodeId,position:'child',text:'L9'}));
  assert.equal(s.ast(),before);assert.equal(target('L8').depth,8);s.close();
});
