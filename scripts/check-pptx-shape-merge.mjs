import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { createCanvas, Path2D } from '@napi-rs/canvas';

const name = 'pptx-64-native-boolean-shapes.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-shape-merges');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const file = join(fixtures,name);
const original = readFileSync(file);
const archive = readOoxmlArchive(original);
const open = (bytes = original) => createPptxDocumentSession(file,bytes);
const slides = session => session.ast().presentation.slides;
const shape = (session,index,id) => slides(session)[index].elements.find(candidate => candidate.id === id);
const canvas = createCanvas(2,2).getContext('2d');

for (const [page,kind,checklist,ids] of [
  [0,'union','E171',['5','4']],
  [1,'intersect','E172',['4','5']],
  [2,'subtract','E173',['4','5']],
]) test('PPTX-' + checklist + ' writes ' + kind + ' as a standalone native DrawingML freeform with curves', () => {
  const session = open();
  try {
    const command = { kind:'presentation.mergeShapes',slideId:slides(session)[page].id,shapeIds:ids,operation:kind };
    const retained = shape(session,page,ids[0]), removed = shape(session,page,ids[1]);
    if (kind === 'intersect') assert.equal(removed.rotation,30);
    const receipt = session.apply(command);
    assert.equal(receipt.changed,true);
    assert.equal(session.state().legacyFallbackCount,0);
    assert.equal(session.state().canUndo,true);
    const written = session.serialize();
    const updated = readOoxmlArchive(written);
    const changedPart = 'ppt/slides/slide' + (page+1) + '.xml';
    for (const [part,data] of archive) if (part !== changedPart) assert.deepEqual(updated.get(part),data,part);
    const xml = new TextDecoder().decode(updated.get(changedPart));
    assert.match(xml,/<a:custGeom(?: xmlns:a="[^"]+")?>/u);
    assert.match(xml,/<a:(?:cubicBezTo|quadBezTo)>/u);
    const reopened = open(written);
    try {
      assert.equal(shape(reopened,page,ids[1]),undefined);
      const combined = shape(reopened,page,ids[0]);
      assert.equal(combined.name,retained.name);
      assert.deepEqual(combined.fill,retained.fill);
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
