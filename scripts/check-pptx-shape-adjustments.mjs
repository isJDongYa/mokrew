import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-43-native-contours-and-fills.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-shape-adjustments');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { parsePptxDocument } = await load('growth.document.pptx/dist/engine/pptxRuntime/parser/document.js');
const { applyPptxTransaction } = await load('growth.document.pptx/dist/engine/pptxRuntime/editor/transaction.js');
const { compilePptxArchive } = await load('growth.document.pptx/dist/engine/pptxRuntime/compiler/package.js');
const { readOoxmlArchive, writeOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { drawingShapeHandleAxes, solveDrawingShapeHandle } = await load('document/dist/drawing/shapeGeometry.js');
const path = join(fixtures,name);
const bytes = readFileSync(path);
const archive = readOoxmlArchive(bytes);
const open = (source = bytes) => createPptxDocumentSession(path,source);
const slide = session => session.ast().presentation.slides[0];
const element = (session,id) => slide(session).elements.find(shape => shape.id === id);
const xml = (archive,path) => new TextDecoder().decode(archive.get(path));

test('PPTX-E169 commits adjustment guides in the AST before a compiler writes any source part', () => {
  const { ast, entries } = parsePptxDocument(bytes);
  const [first, other] = ast.presentation.slides;
  const source = structuredClone(entries);
  const apply = (snapshot, shapeId, values) => applyPptxTransaction(snapshot, {
    kind: 'presentation.setShapeAdjustment', slideId: first.id, shapeId, handle: 0, values,
  });
  const adjusted = apply(apply({ ast, sourceEntries: entries }, '5', { adj: 42000 }), '4', { adjX: 75000 });
  assert.equal(adjusted.sourceEntries, entries);
  assert.deepEqual(entries, source);
  assert.equal(adjusted.ast.presentation.slides[1], other);
  assert.notEqual(adjusted.ast.presentation.slides[0], first);
  const geometry = id => adjusted.ast.presentation.slides[0].elements.find(item => item.id === id).geometry;
  assert.equal(geometry('5').adjustments.find(guide => guide.name === 'adj').formula, 'val 42000');
  assert.equal(geometry('4').source.adjustments.find(guide => guide.name === 'adjX').formula, 'val 75000');
  const saved = compilePptxArchive(adjusted.ast, adjusted.sourceEntries);
  assert.deepEqual(saved.changedParts, [first.partPath]);
  const reopened = open(saved.bytes);
  try {
    for (const id of ['4', '5']) assert.deepEqual(element(reopened, id).geometry, geometry(id));
  } finally { reopened.close(); }
});

test('PPTX-E169 edits native preset and custom adjustment formulas with source path, constraints and lock preservation', () => {
  const session = open();
  try {
    const round = element(session,'5'), custom = element(session,'4');
    const { width,height } = round.bounds;
    assert.deepEqual(drawingShapeHandleAxes(round.geometry,width,height,0), [
      { axis: 'x', name: 'adj', current: 16667, min: 0, max: 50000 },
    ]);
    const adjustment = solveDrawingShapeHandle(round.geometry,width,height,0,{ x: Math.min(width,height) * .42, y: 0 });
    assert.deepEqual(adjustment,{ adj: 42000 });
    const apply = (shape, values) => session.apply({ kind:'presentation.setShapeAdjustment', slideId:slide(session).id,
      shapeId:shape.id, handle:0, values });
    assert.throws(() => apply(round,{ unexpected:1 }),/Invalid native shape adjustment/u);
    assert.throws(() => apply(round,{ adj:50001 }),/outside the native shape adjustment range/u);
    assert.equal(apply(round,adjustment).changed,true);
    assert.equal(apply(custom,{ adjX:75000 }).changed,true);
    assert.equal(apply(round,adjustment).changed,false);
    assert.equal(session.state().legacyFallbackCount,0);
    const detail = id => session.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', detail: true, page: 1, shapeId: id, limit: 1 } });
    const preset = detail('5');
    assert.equal(preset.revision, session.state().revision);
    assert.equal(preset.pptx.shape.geometry.preset, 'roundRect');
    assert.deepEqual(preset.pptx.shape.geometry.adjustments.items, [{ name: 'adj', formula: 'val 42000' }]);
    assert.equal(preset.pptx.shape.geometry.handles.items[0].axes[0].current, 42000);
    assert.equal(detail('4').pptx.shape.geometry.handles.items[0].axes[0].current, 75000);
    const saved = session.serialize();
    const edited = readOoxmlArchive(saved);
    for (const [part, data] of archive) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(edited.get(part),data,part);
    const markup = xml(edited,'ppt/slides/slide1.xml');
    assert.match(markup,/<a:prstGeom prst="roundRect"><a:avLst><a:gd(?: xmlns:a=[^ ]+)? name="adj" fmla="val 42000"\/>/u);
    assert.match(markup,/<a:custGeom><a:avLst><a:gd name="adjX" fmla="val 75000"\/>/u);
    const reopened = open(saved);
    try {
      for (const shape of [round,custom]) {
        const restored = element(reopened,shape.id);
        assert.notEqual(restored.geometry.paths[0].d,shape.geometry.paths[0].d);
        assert.deepEqual(restored.bounds,shape.bounds);
        assert.deepEqual(restored.locks,shape.locks);
        assert.deepEqual(restored.geometry.paths[0].commands,shape.geometry.paths[0].commands);
      }
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-43-adjustments-native-reopened.pptx'),saved);
  } finally { session.close() }
});

test('A locked adjustment rejects the native edit and leaves the package untouched', () => {
  const locked = new Map(archive);
  let source = xml(locked,'ppt/slides/slide1.xml');
  const marker = /<a:spLocks [^>]*noResize="1"[^>]*\/>/u;
  assert.match(source,marker);
  source = source.replace(marker,match => match.replace('/>',' noAdjustHandles="1"/>'));
  locked.set('ppt/slides/slide1.xml',Buffer.from(source));
  const lockedArchive = writeOoxmlArchive(locked);
  const session = open(lockedArchive);
  try {
    assert.equal(element(session,'4').locks.noAdjustHandles,true);
    assert.throws(() => session.apply({ kind:'presentation.setShapeAdjustment', slideId:slide(session).id, shapeId:'4',
      handle:0, values:{ adjX:75000 } }),/noAdjustHandles/u);
    assert.ok(session.serialize().equals(lockedArchive));
  } finally { session.close() }
});
