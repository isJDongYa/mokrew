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
import { createCanvas, Path2D } from '@napi-rs/canvas';
import { strFromU8, unzipSync, zipSync } from 'fflate';

const name = 'pptx-64-native-boolean-shapes.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-shape-merges');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { parsePptxDocument } = await load('growth.document.pptx/dist/engine/pptxRuntime/parser/document.js');
const { applyPptxTransaction } = await load('growth.document.pptx/dist/engine/pptxRuntime/editor/transaction.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const file = join(fixtures,name);
const original = readFileSync(file);
const archive = readOoxmlArchive(original);
const open = (bytes = original) => createPptxDocumentSession(file,bytes);
const slides = session => session.ast().presentation.slides;
const shape = (session,index,id) => slides(session)[index].elements.find(candidate => candidate.id === id);
const canvas = createCanvas(2,2).getContext('2d');
const commandFor = (slideId, shapeIds, operation = 'union') => ({ kind: 'presentation.mergeShapes', slideId, shapeIds, operation });
const mergeBatch = commands => ({ kind: 'document.batch', commands });

function stage(data, command) {
  const { ast, entries } = parsePptxDocument(data);
  const input = { ast, sourceEntries: entries, revision: 0 };
  const current = applyPptxTransaction(input, command, {}, 0);
  assert.strictEqual(current.sourceEntries, entries);
  assert.strictEqual(current.ast.source, ast.source);
  assert.deepEqual(current.sourceEntries, readOoxmlArchive(data));
  return current;
}

const verifySchema = async session => {
  const report = await session.validateSchema({});
  assert.ok(report.checkedParts > 15);
  assert.equal(report.invalidParts, 0, JSON.stringify(report.issues));
};

for (const [page,kind,checklist,ids] of [
  [0,'union','E171',['5','4']],
  [1,'intersect','E172',['4','5']],
  [2,'subtract','E173',['4','5']],
]) test('PPTX-' + checklist + ' writes ' + kind + ' as a standalone native DrawingML freeform with curves', async () => {
  const session = open();
  try {
    const command = commandFor(slides(session)[page].id, ids, kind);
    const retained = shape(session,page,ids[0]), removed = shape(session,page,ids[1]);
    const originalSlide = slides(session)[page];
    const sourceAnchor = retained.meta.sourceAnchor;
    const staged = stage(original, command);
    assert.equal(staged.ast.shapeStructureEdits.at(-2).kind, 'mergeShapeGeometry');
    assert.equal(staged.ast.shapeStructureEdits.at(-1).kind, 'presentation.deleteShape');
    if (kind === 'intersect') assert.equal(removed.rotation,30);
    const receipt = session.apply(command);
    assert.equal(receipt.changed,true);
    assert.equal(session.state().canUndo,true);
    const live = shape(session, page, ids[0]);
    assert.deepEqual(live.meta.sourceAnchor, sourceAnchor);
    assert.equal(live.meta.nodeId, retained.meta.nodeId);
    assert.equal(live.geometry.kind, 'custom');
    assert.deepEqual(live.geometry.source, staged.ast.shapeStructureEdits.at(-2).geometry);
    assert.deepEqual(slides(session)[page].elements.map(item => item.id), originalSlide.elements.filter(item => item.id !== removed.id).map(item => item.id));
    assert.deepEqual(slides(session)[page].directElements.find(item => item.id === live.id).geometry, live.geometry);
    const queried = session.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape',
      slideId: command.slideId, shapeId: live.id, pathIndex: 0, limit: 2,
    } }).pptx.shape;
    assert.equal(queried.geometry.kind, 'custom');
    assert.equal(queried.geometry.path.steps.total, live.geometry.paths[0].commands.length);
    assert.equal(queried.geometry.path.steps.nextOffset, 2);
    assert.ok(session.undo());
    assert.strictEqual(slides(session)[page], originalSlide);
    assert.ok(session.redo());
    const written = session.serialize();
    const updated = readOoxmlArchive(written);
    assert.deepEqual([...updated.keys()].sort(), [...archive.keys()].sort());
    const changedPart = 'ppt/slides/slide' + (page+1) + '.xml';
    for (const [part,data] of archive) if (part !== changedPart) assert.deepEqual(updated.get(part),data,part);
    const xml = new TextDecoder().decode(updated.get(changedPart));
    assert.match(xml,/<a:custGeom(?: xmlns:a="[^"]+")?>/u);
    assert.match(xml,/<a:(?:cubicBezTo|quadBezTo)>/u);
    const reopened = open(written);
    try {
      await verifySchema(reopened);
      assert.equal(shape(reopened,page,ids[1]),undefined);
      const combined = shape(reopened,page,ids[0]);
      assert.equal(combined.name,retained.name);
      assert.deepEqual(combined.fill,retained.fill);
      assert.deepEqual(combined.line, retained.line);
      assert.deepEqual(combined.textBody, live.textBody);
      assert.deepEqual(combined.bounds, live.bounds);
      assert.deepEqual(combined.geometry, live.geometry);
      assert.equal(combined.geometry.kind,'custom');
      const path = new Path2D(combined.geometry.paths[0].d);
      const { width,height } = combined.bounds;
      assert.ok(canvas.isPointInPath(path,width/2,height/2) === (kind !== 'subtract'));
      if (kind === 'union') {
        assert.ok(width > Math.max(retained.bounds.width,removed.bounds.width));
        assert.equal(combined.fill.color,'#C78F49');
      } else if (kind === 'intersect') {
        assert.ok(width < retained.bounds.width && height <= retained.bounds.height+4);
        assert.ok(combined.geometry.paths[0].commands.some(step => step.kind === 'quadBezTo' || step.kind === 'cubicBezTo'));
      } else {
        assert.ok(Math.abs(width-retained.bounds.width) <= 3 && Math.abs(height-retained.bounds.height) <= 3);
        assert.equal(combined.geometry.paths[0].commands.filter(step => step.kind === 'moveTo').length,2);
        assert.ok(canvas.isPointInPath(path,width*.15,height*.5));
      }
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-64-' + kind + '-native-reopened.pptx'),written);
  } finally { session.close() }
});

test('An empty intersection preserves both source shapes and the original package data', () => {
  const session = open();
  try {
    assert.throws(() => session.apply({ kind:'presentation.mergeShapes',slideId:slides(session)[3].id,
      shapeIds:['4','5'],operation:'intersect' }),/nonempty area/u);
    assert.ok(session.serialize().equals(original));
  } finally { session.close() }
});

test('PPTX-C023 compiles drawing insertion, contour replacement, consumed-node deletion and later point editing from one current tree', async () => {
  const session = open();
  try {
    const slide = slides(session)[0];
    const survivor = shape(session, 0, '5');
    const insert = { kind: 'presentation.addShape', slideId: slide.id, shapeId: '100', name: 'Staged ellipse', preset: 'ellipse',
      bounds: { ...survivor.bounds, x: survivor.bounds.x + Math.round(survivor.bounds.width / 2) }, fill: { color: '#277489' } };
    const merge = commandFor(slide.id, ['5', '100']);
    const merged = stage(original, mergeBatch([insert, merge]));
    const firstPoint = merged.ast.presentation.slides[0].elements.find(item => item.id === '5').geometry.source.paths[0].commands[0].points[0];
    const move = { kind: 'presentation.setShapePathPoint', slideId: slide.id, shapeId: '5', path: 0, step: 0, point: 0,
      x: Number(firstPoint.x) + 127 };
    const command = mergeBatch([insert, merge, move]);
    const staged = stage(original, command);
    assert.deepEqual(staged.ast.shapeStructureEdits.map(edit => edit.kind), ['insertDrawing', 'mergeShapeGeometry', 'presentation.deleteShape']);
    const live = staged.ast.presentation.slides[0];
    assert.deepEqual(live.elements.map(item => item.id), slide.elements.map(item => item.id));
    assert.deepEqual(live.directElements.map(item => item.id), slide.directElements.map(item => item.id));
    const drawing = live.elements.find(item => item.id === '5');
    assert.equal(drawing.geometry.source.paths[0].commands[0].points[0].x, String(move.x));
    assert.equal(drawing.geometry.paths[0].points[0].nativeX, move.x);
    assert.equal(drawing.meta.nodeId, survivor.meta.nodeId);
    assert.deepEqual(drawing.fill, survivor.fill);
    session.apply(command);
    const written = session.save();
    const archive = unzipSync(written), baseline = unzipSync(original);
    assert.deepEqual(Object.keys(archive).sort(), Object.keys(baseline).sort());
    assert.deepEqual(Object.keys(archive).filter(part => Buffer.compare(archive[part], baseline[part]) !== 0), [slide.partPath]);
    const markup = strFromU8(archive[slide.partPath]);
    assert.doesNotMatch(markup, /Staged ellipse/u);
    assert.match(markup, /<a:custGeom\b/u);
    assert.match(markup, new RegExp(`<a:pt x="${move.x}"`, 'u'));
    const cold = open(written);
    try {
      assert.deepEqual(slides(cold)[0].elements.map(item => item.id), live.elements.map(item => item.id));
      assert.deepEqual(shape(cold, 0, '5').geometry, drawing.geometry);
      assert.deepEqual(shape(cold, 0, '5').bounds, drawing.bounds);
      await verifySchema(cold);
    } finally { cold.close() }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-64-composed-drawing-tree-native-reopened.pptx'), written);
  } finally { session.close() }
});

test('Merge rejects a pending shape lock, connected endpoint, or timing target and rolls back each batch', () => {
  const session = open();
  const first = slides(session)[0];
  const merge = commandFor(first.id, ['5', '4']);
  const guarded = [
    [{ kind: 'presentation.setShapeLocks', slideId: first.id, shapeId: '4', locks: { noEditPoints: true } }, /noEditPoints/u],
    [{ kind: 'presentation.addConnector', slideId: first.id, shapeId: '100', preset: 'straightConnector1',
      bounds: { x: 500_000, y: 500_000, width: 1_000_000, height: 800_000 }, startConnection: { shapeId: '5', index: 0 } }, /attached connectors/u],
    [{ kind: 'presentation.addAnimation', slideId: first.id, shapeId: '4', preset: 'appear' }, /move effects/u],
  ];
  try {
    for (const [change, error] of guarded) {
      const before = session.ast();
      assert.throws(() => session.apply(mergeBatch([change, merge])), error);
      assert.strictEqual(session.ast(), before);
      assert.deepEqual(session.save(), original);
    }
  } finally { session.close() }
});

test('Contour replacement keeps the original compatibility fallback and unaffected drawing properties', async () => {
  const parts = unzipSync(original);
  const part = 'ppt/slides/slide1.xml';
  const content = strFromU8(parts[part]);
  const geometric = /(<p:sp>\s*<p:nvSpPr>\s*<p:cNvPr\s+id="5"[^]*?<p:spPr>[^]*?)(<a:prstGeom[^]*?<\/a:prstGeom>)/u;
  assert.match(content, geometric);
  const fallback = '<mc:Fallback><a:prstGeom prst="hexagon"><a:avLst /></a:prstGeom></mc:Fallback>';
  const wrapped = content.replace(geometric, `$1<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a">$2</mc:Choice>${fallback}</mc:AlternateContent>`);
  parts[part] = Buffer.from(wrapped);
  const input = zipSync(parts);
  const session = open(input);
  try {
    const source = shape(session, 0, '5');
    const before = session.ast();
    const slideId = slides(session)[0].id;
    assert.throws(() => session.apply(commandFor(slideId, ['4','5'])), /mc:Fallback/u);
    assert.throws(() => session.apply(commandFor(slideId, ['5','4'], 'fragment')), /mc:Fallback/u);
    assert.strictEqual(session.ast(), before);
    assert.deepEqual(session.save(), Buffer.from(input));
    session.apply(commandFor(slideId, ['5', '4']));
    const output = session.save();
    const xml = strFromU8(unzipSync(output)[part]);
    assert.ok(xml.includes(fallback));
    assert.match(xml, /<mc:Choice Requires="a"><a:custGeom/u);
    const cold = open(output);
    try {
      assert.equal(shape(cold, 0, '5').geometry.kind, 'custom');
      assert.deepEqual(shape(cold, 0, '5').fill, source.fill);
      await verifySchema(cold);
    } finally { cold.close() }
  } finally { session.close() }
});

test('PPTX-C023 writes a grouped merge then uses the same pending contour after translated ungroup', async () => {
  const session = open();
  try {
    const first = slides(session)[0];
    const group = { kind: 'presentation.groupShapes', slideId: first.id, shapeIds: ['4', '5'], name: 'Transient merged forms' };
    const merge = commandFor(first.id, ['5', '4']);
    const initial = stage(original, mergeBatch([group, merge]));
    const grouped = initial.ast.presentation.slides[0].elements.find(item => item.name === group.name);
    assert.equal(grouped.children.length, 1);
    const retained = grouped.children[0];
    assert.equal(retained.id, '5');
    assert.equal(initial.ast.authoredGroupShapeIdsBySlide[first.id][grouped.id].includes('4'), false);
    const dx = 635_000, dy = 317_500;
    const translate = { kind: 'presentation.setShapeTransform', slideId: first.id, shapeId: grouped.id,
      bounds: { ...grouped.bounds, x: grouped.bounds.x + dx, y: grouped.bounds.y + dy } };
    const ungroup = { kind: 'presentation.ungroupShape', slideId: first.id, shapeId: grouped.id };
    const command = mergeBatch([group, merge, translate, ungroup]);
    const staged = stage(original, command);
    assert.deepEqual(staged.ast.shapeStructureEdits.map(edit => edit.kind),
      ['groupDrawing', 'mergeShapeGeometry', 'presentation.deleteShape', 'ungroupDrawing']);
    const live = staged.ast.presentation.slides[0];
    const combined = live.elements.find(item => item.id === '5');
    assert.equal(live.elements.some(item => item.id === grouped.id), false);
    assert.deepEqual(combined.bounds, { ...retained.bounds, x: retained.bounds.x + dx, y: retained.bounds.y + dy });
    assert.deepEqual(combined.geometry, retained.geometry);
    session.apply(command);
    const written = session.save();
    const cold = open(written);
    try {
      assert.deepEqual(slides(cold)[0].elements.map(shape => shape.id), live.elements.map(shape => shape.id));
      assert.deepEqual(shape(cold, 0, '5').bounds, combined.bounds);
      assert.deepEqual(shape(cold, 0, '5').geometry, combined.geometry);
      assert.deepEqual([...readOoxmlArchive(written)].filter(([part, data]) =>
        Buffer.compare(data, archive.get(part)) !== 0).map(([part]) => part), [first.partPath]);
      await verifySchema(cold);
    } finally { cold.close() }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-64-group-merge-ungroup-native-reopened.pptx'), written);
  } finally { session.close() }
});

test('A shape merge preserves the survivor and shared actions and removes only the consumed drawing’s unique link', async () => {
  const survivorLink = 'https://example.invalid/keeper';
  const consumedLink = 'https://example.invalid/consumed';
  for (const shared of [false, true]) {
    const source = open();
    try {
      const slideId = slides(source)[0].id;
      const action = (shapeId, target) => ({ kind: 'presentation.setShapeAction', slideId, shapeId,
        event: 'click', action: { kind: 'external', target } });
      source.apply(mergeBatch([action('5', survivorLink), action('4', consumedLink), ...(shared ? [action('3', consumedLink)] : [])]));
      const input = source.save();
      const session = open(input);
      try {
        const merge = commandFor(slideId, ['5', '4']);
        stage(input, merge);
        const retained = shape(session, 0, '5').clickAction;
        assert.equal(retained.target, survivorLink);
        const result = session.apply(merge);
        const part = 'ppt/slides/_rels/slide1.xml.rels';
        const changedParts = [slides(session)[0].partPath, ...(shared ? [] : [part])].sort();
        assert.deepEqual([...result.changedParts].sort(), changedParts);
        const written = session.save();
        const xml = strFromU8(unzipSync(written)[part]);
        assert.ok(xml.includes(survivorLink));
        assert.equal(xml.includes(consumedLink), shared);
        const cold = open(written);
        try {
          assert.deepEqual(shape(cold, 0, '5').clickAction, retained);
          if (shared) assert.equal(shape(cold, 0, '3').clickAction.target, consumedLink);
          await verifySchema(cold);
        } finally { cold.close() }
      } finally { session.close() }
    } finally { source.close() }
  }
});

for (const [index,operation,expectedCount] of [[0,'union',1],[1,'intersect',1],[2,'subtract',1],[0,'combine',1],[0,'fragment',3],[1,'fragment',5],[2,'fragment',2]]) {
  test('PPTX shape '+operation+' page '+(index+1)+' preserves curves, one caption, fill and native editable pieces',async()=>{
    const session=open();
    try {
      const slide=slides(session)[index],ids=['4','5'];
      const name='First retained';
      const caption=(shapeId,text)=>({kind:'presentation.setShapeText',slideId:slide.id,shapeId,paragraphs:[{runs:[{text}]}]});
      session.apply(mergeBatch([caption('4',name),caption('5','Second source')]));
      const before=slides(session)[index],first=shape(session,index,'4');
      const otherIds=before.elements.filter(s=>!ids.includes(s.id)).map(s=>s.id);
      const command=commandFor(slide.id,ids,operation);
      const pieces=doc=>slides(doc)[index].elements.filter(s=>!otherIds.includes(s.id));
      const preview=session.preview({view:'presentation-shape-merge',...command});
      assert.equal((preview.fragments?.length??0)+1,expectedCount);
      assert.strictEqual(slides(session)[index],before);
      assert.equal(session.apply(command).changed,true);
      const fragments=pieces(session);
      assert.equal(fragments.length,expectedCount);
      assert.equal(fragments[0].id,'4');
      assert.equal(fragments[0].text,name);
      assert.equal(fragments.filter(s=>s.text).length,1);
      const summaries=list=>list.map(s=>[s.id,s.name,s.text,s.fill.color,s.bounds,s.geometry.paths.map(p=>p.d)]);
      for (const s of fragments) {
        assert.equal(s.geometry.kind,'custom');
        assert.equal(s.fill.color,first.fill.color);
        assert.ok(!s.id.endsWith(':5') && s.id!=='5');
      }
      if (index===0) {
        const coverage=x=>fragments.filter(s=>{
          const g=s.geometry;
          return canvas.isPointInPath(new Path2D(g.paths[0].d),(x-s.bounds.x)*g.view.width/s.bounds.width,
            (3670000-s.bounds.y)*g.view.height/s.bounds.height);
        }).length;
        assert.deepEqual([coverage(3400000),coverage(4820000),coverage(6760000)],[1,operation==='combine'?0:1,1]);
      }
      assert.ok(session.undo());
      assert.strictEqual(slides(session)[index],before);
      assert.ok(session.redo());
      const saved=session.serialize(), cold=open(saved);
      try {
        assert.deepEqual(summaries(pieces(cold)),summaries(fragments));
        await verifySchema(cold);
        if (operation==='fragment') {
          const selected=pieces(cold).at(-1);
          cold.apply(caption(selected.id,'Reopened piece'));
          assert.equal(pieces(cold).at(-1).text,'Reopened piece');
          assert.equal(pieces(cold)[0].text,name);
        }
      } finally {cold.close()}
      mkdirSync(output,{recursive:true});
      writeFileSync(join(output,'pptx-64-'+operation+'-'+index+'.pptx'),saved);
    } finally {session.close()}
  });
}
