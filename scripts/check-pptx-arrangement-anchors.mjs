// P131 has one internal connector and one spanning two top-level groups.
// Compute screen-independent stations from the saved geometry, not editor helpers.
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1',
  '__echoink_document_fixtures__', 'pptx'));
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-arrangement-anchors');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const name = 'pptx-86-cross-group-connector-frames.pptx';
const source = readFileSync(join(fixtures, name));
const open = (bytes = source) => createPptxDocumentSession(name, bytes);
const slide = doc => doc.ast().presentation.slides[2];
const pair = ['79', '92'];
const moveOne = ['79', '93'];
const triple = [...pair, '93'];
const part = 'ppt/slides/slide3.xml';

function orient({ bounds, rotation = 0, flipHorizontal, flipVertical }, { x, y }) {
  const u = (x - bounds.width / 2) * (flipHorizontal ? -1 : 1);
  const v = (y - bounds.height / 2) * (flipVertical ? -1 : 1);
  const radians = rotation * Math.PI / 180;
  return {
    x: bounds.x + bounds.width / 2 + Math.cos(radians) * u - Math.sin(radians) * v,
    y: bounds.y + bounds.height / 2 + Math.sin(radians) * u + Math.cos(radians) * v,
  };
}

function inspect(doc) {
  const shapes = new Map();
  const walk = (elements, parents = []) => {
    for (const shape of elements) {
      assert(!shapes.has(shape.id));
      shapes.set(shape.id, { shape, parents });
      if (shape.children) walk(shape.children, [shape, ...parents]);
    }
  };
  walk(slide(doc).elements);
  const project = (id, point) => {
    const { shape, parents } = shapes.get(id);
    return parents.reduce((local, group) => {
      const { bounds, childBounds: child } = group;
      return orient(group, {
        x: (local.x - child.x) * bounds.width / child.width,
        y: (local.y - child.y) * bounds.height / child.height,
      });
    }, orient(shape, point));
  };
  for (const [id, start, end] of [['73', '71', '72'], ['77', '72', '75']]) {
    const { shape } = shapes.get(id);
    assert.deepEqual(shape.startConnection, { shapeId: start, index: 1 });
    assert.deepEqual(shape.endConnection, { shapeId: end, index: 3 });
    for (const [ref, point] of [
      [shape.startConnection, { x: 0, y: 0 }],
      [shape.endConnection, { x: shape.bounds.width, y: shape.bounds.height }],
    ]) {
      const station = project(ref.shapeId, shapes.get(ref.shapeId).shape.geometry.connections[ref.index]);
      const endpoint = project(id, point);
      const error = Math.hypot(endpoint.x - station.x, endpoint.y - station.y);
      assert(error < 3, JSON.stringify({ id, ref, endpoint, station, errorEMU: error }));
    }
  }
  return Object.fromEntries([...shapes].map(([id, { shape, parents }]) => [id, {
    parents: parents.map(parent => parent.id), bounds: shape.bounds, childBounds: shape.childBounds,
    rotation: shape.rotation ?? 0, flipHorizontal: !!shape.flipHorizontal, flipVertical: !!shape.flipVertical,
  }]));
}

function apply(doc, kind, fields, expected) {
  const before = doc.ast(), state = doc.state();
  const command = { kind: 'presentation.' + kind, slideId: '258', ...fields };
  const trial = doc.preflight(command, { baseRevision: state.revision });
  assert.strictEqual(doc.ast(), before);
  assert.deepEqual(doc.state(), state);
  const { revision, transactionId, ...receipt } = doc.apply(command, { baseRevision: state.revision });
  assert.deepEqual(receipt, trial);
  assert.equal(revision, state.revision + Number(receipt.changed));
  assert.equal(receipt.changed, expected === undefined || expected.length > 0);
  assert.deepEqual(receipt.changedParts, receipt.changed ? [part] : []);
  assert.deepEqual(receipt.affectedSlideIds, receipt.changed ? ['258'] : []);
  if (expected) {
    const ids = expected.map(id => 'pptx:shape:258:' + id).sort();
    assert.deepEqual([...receipt.changedNodeIds].sort(), ids);
    assert.deepEqual(receipt.structuralChanges.map(c => c.nodeId).sort(), ids);
    for (const id of ids) assert(doc.ast().dirtyFields[id].includes('transform'));
  }
  if (!receipt.changed) {
    assert.strictEqual(doc.ast(), before);
    assert.deepEqual(doc.state(), state);
    return;
  }
  const edited = doc.ast();
  inspect(doc);
  assert(doc.undo());
  assert.strictEqual(doc.ast(), before);
  inspect(doc);
  assert(doc.redo());
  assert.strictEqual(doc.ast(), edited);
  inspect(doc);
}

const cases = [
  ['drag-top', 'alignShapes', { shapeIds: pair, alignment: 'top', relativeTo: 'selection' }, ['92', '77']],
  ['bottom', 'alignShapes', { shapeIds: pair, alignment: 'bottom' }, ['79', '77']],
  ['left', 'alignShapes', { shapeIds: pair, alignment: 'left' }, ['92', '77']],
  ['right', 'alignShapes', { shapeIds: pair, alignment: 'right' }, ['79', '77']],
  ['center', 'alignShapes', { shapeIds: pair, alignment: 'center' }, [...pair, '77']],
  ['middle', 'alignShapes', { shapeIds: pair, alignment: 'middle' }, [...pair, '77']],
  ['slide', 'alignShapes', { shapeIds: ['92'], alignment: 'top', relativeTo: 'slide' }, ['92', '77']],
  ['translate-together', 'translateShapes', { shapeIds: pair, deltaX: 341000, deltaY: 105000 }, pair],
  ['translate', 'translateShapes', { shapeIds: moveOne, deltaX: 341000, deltaY: 105000 }, [...moveOne, '77']],
  ['rotate', 'rotateShapes', { shapeIds: moveOne, deltaDegrees: 28 }, [...moveOne, '77']],
  ['scale', 'scaleShapes', { shapeIds: moveOne,
    bounds: { x: 520000, y: 210000, width: 7580000, height: 2820000 } }, [...moveOne, '77']],
  ['horizontal', 'distributeShapes', { shapeIds: triple, direction: 'horizontal' }, ['92', '77']],
  ['vertical', 'distributeShapes', { shapeIds: triple, direction: 'vertical' }, ['92', '77']],
];

for (const [label, kind, fields, expected] of cases) {
  test('P131 ' + label + ' keeps both cross-group and internal stations through history and disk', async () => {
    const doc = open();
    try {
      const original = doc.entries();
      const initial = inspect(doc);
      if (label === 'drag-top') {
        // 14 x 9 px at the recorded page size of 757.328125 x 425.9921875 CSS px.
        apply(doc, 'nudgeShapes', { shapeIds: ['79'], dx: 225382, dy: 144890 }, ['79', '77']);
      }
      if (fields.shapeIds.includes('93')) {
        // A third object lets a multi-selection move just one end of line 77.
        apply(doc, 'addShape', { shapeId: '93', name: 'Third edge', preset: 'ellipse',
          bounds: { x: 10500000, y: 5200000, width: 350000, height: 560000 } });
      }
      apply(doc, kind, fields, expected);
      const edited = inspect(doc);
      assert.deepEqual(edited['73'], initial['73']);
      if (label === 'drag-top') {
        assert.equal(edited['92'].bounds.y, 883890);
        assert.deepEqual(edited['77'].bounds, { x: 3300000, y: 1621000, width: 3224618, height: 563000 });
        assert(edited['77'].flipVertical);
      }
      if (label === 'translate-together') assert.deepEqual(edited['77'], initial['77']);
      if (kind === 'alignShapes') apply(doc, kind, fields, []);
      assert.equal(doc.state().legacyFallbackCount, 0);
      mkdirSync(output, { recursive: true });
      for (const archiveMode of ['full', 'incremental']) {
        const file = join(output, label + '-' + archiveMode + '.pptx');
        writeFileSync(file, doc.serialize({ archiveMode }));
        const reopened = open(readFileSync(file));
        try {
          assert.deepEqual(inspect(reopened), edited);
          const entries = reopened.entries();
          assert.equal(entries.size, original.size);
          for (const [path, bytes] of original) {
            if (path === part) assert.notDeepEqual(entries.get(path), bytes);
            else assert.deepEqual(entries.get(path), bytes, path);
          }
          assert.equal((await reopened.validateSchema({})).invalidParts, 0);
        } finally { reopened.close() }
      }
    } finally { doc.close() }
  });
}

test('Explicit text fit measures the candidate and commits the anchored transform and connectors together',async()=>{
  mkdirSync(output,{recursive:true});
  const results=[];
  for(const anchor of ['top','middle','bottom']){
    const doc=open(),address={slideId:'258',shapeId:'72'};
    try {
      doc.apply({kind:'presentation.setTextBoxProperties',...address,properties:{overflow:'shape-autofit',anchor,wrap:'square'}});
      const getText=d=>slide(d).elements.find(e=>e.id==='79').children.find(e=>e.id==='78').children.find(e=>e.id==='72').text;
      const initial=inspect(doc),text=getText(doc),state=doc.state(),ast=doc.ast();
      const value='North station control 417 health';
      const edit=fontFamily=>({kind:'presentation.setShapeText',...address,
        paragraphs:[{runs:[{text:value,fontSize:23,fontFamily}]}]});
      const view='presentation-text-fit';
      const temporary=doc.preview({view,command:edit('Unavailable Test Face 20261217')});
      assert.ok(temporary.proposed.temporary && !temporary.combined);
      const plan=doc.preview({view,command:edit('Arial')});
      assert.deepEqual(plan.proposed.groupPath,['79','78']);
      assert.equal(plan.proposed.anchor,anchor);
      assert.equal(plan.combined.commands.length,2);
      assert.equal(plan.verified.lineCount,plan.proposed.lineCount);
      assert.equal(plan.verified.clipped.length,0);
      assert.equal(doc.ast(),ast);
      assert.deepEqual(doc.state(),state);
      const snapshot=()=>assert.equal(getText(doc),value);
      doc.apply(plan.combined,{baseRevision:plan.revision});
      const changed=inspect(doc);
      snapshot();
      assert.deepEqual(changed['72'].bounds,plan.proposed.resize.bounds);
      const before=initial['72'].bounds,after=changed['72'].bounds;
      assert.ok(before.height<after.height);
      const factor={top:0,middle:.5,bottom:1}[anchor];
      assert.ok(Math.abs(before.y+factor*before.height-after.y-factor*after.height)<=.5);
      if(anchor!=='middle')for(const id of ['73','77'])assert.notDeepEqual(changed[id],initial[id]);
      assert.throws(()=>doc.apply(plan.combined,{baseRevision:plan.revision}),/stale/u);
      assert.ok(doc.undo());
      assert.deepEqual(inspect(doc),initial);assert.equal(getText(doc),text);
      assert.ok(doc.redo());assert.deepEqual(inspect(doc),changed);snapshot();
      const file='anchor-'+anchor+'.pptx';
      writeFileSync(join(output,file),doc.serialize());
      const cold=open(readFileSync(join(output,file)));
      try {
        assert.equal(getText(cold),value);assert.deepEqual(inspect(cold),changed);
        const verification=await cold.validateSchema({});
        assert.equal(verification.invalidParts,0);
        results.push({anchor,name,file,temporary,plan,initial,changed,invalid:verification.invalidParts});
      } finally {cold.close()}
    } finally {doc.close()}
  }
  writeFileSync(join(output,'frames.json'),JSON.stringify(results,null,2));
});
