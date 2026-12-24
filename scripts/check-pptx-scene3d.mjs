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

const name = 'pptx-73-native-shape-picture-appearance.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-scene3d');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { compilePptxArchive } = await load('growth.document.pptx/dist/engine/pptxRuntime/compiler/package.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const file = join(fixtures,name);
const original = readFileSync(file);
const archive = readOoxmlArchive(original);
const open = (bytes = original) => createPptxDocumentSession(file,bytes);
const sceneSlide = session => session.ast().presentation.slides[2];
const target = (session,id) => sceneSlide(session).elements.find(item => item.id === String(id));
const compare = (image,description) => {
  assert.deepEqual(image.scene.camera,{ preset:'orthographicFront',fieldOfView:45,zoom:105,rotation:{ latitude:18,longitude:45,revolution:8 } },description);
  assert.deepEqual(image.scene.light,{ rig:'threePt',direction:'t',rotation:{ latitude:2,longitude:8,revolution:30 } },description);
  assert.deepEqual(image.format,{ depth:4,extrusion:20,contourWidth:1,material:'metal',
    bevelTop:{preset:'circle',width:5,height:4},bevelBottom:{preset:'relaxedInset',width:2,height:2},
    extrusionColor:{color:'#325A70'},contourColor:{color:'#203749'},
  },description);
};

test('PPTX-P156/P157 parse the authored camera, light rig, material, bevel, and extension values', () => {
  const session = open();
  try {
    compare(target(session,4).appearance3d,'shape');
    compare(target(session,5).appearance3d,'picture');
    assert.equal(target(session,6).appearance3d,undefined);
    assert.equal(target(session,7).appearance3d,undefined);
    assert.ok(session.serialize().equals(original));
  } finally { session.close() }
});

test('PPTX-E185/E186/E260/E261 edit and reopen native 3D markup independently for the shape and still photo', async () => {
  const session = open();
  try {
    const initial = session.ast();
    assert.equal((await session.validateSchema({})).invalidParts,0);
    const slideId = sceneSlide(session).id;
    const apply = (id,aspect,settings) => session.apply({kind:'presentation.setObject3d',slideId,shapeId:String(id),aspect,settings});
    assert.throws(() => apply(4,'format',{material:'custom'}),/3D material/u);
    assert.throws(() => apply(5,'rotation',{zoom:-1}),/zoom/u);
    assert.ok(session.serialize().equals(original));
    for (const [id,depth,extrusion,material] of [[4,8,28,'plastic'],[5,6,35,'warmMatte']]) {
      assert.equal(apply(id,'format',{depth,extrusion,material,contourWidth:3,extrusionColor:'#37546A',
        contourColor:'#183245',bevelTop:{width:7,height:6,preset:'softRound'}}).changed,true);
      assert.equal(apply(id,'rotation',{preset:'perspectiveFront',zoom:105,fieldOfView:36,latitude:-26,longitude:72,revolution:4}).changed,true);
      assert.equal(apply(id,'lighting',{rig:'harsh',direction:'br',latitude:7,longitude:4,revolution:60}).changed,true);
      const appearance = target(session,id).appearance3d;
      assert.deepEqual(appearance.scene.camera,{preset:'perspectiveFront',fieldOfView:36,zoom:105,
        rotation:{latitude:334,longitude:72,revolution:4}});
      assert.deepEqual(appearance.scene.light,{rig:'harsh',direction:'br',rotation:{latitude:7,longitude:4,revolution:60}});
      assert.deepEqual(appearance.format,{depth,extrusion,material,contourWidth:3,
        bevelTop:{width:7,height:6,preset:'softRound'},bevelBottom:{width:2,height:2,preset:'relaxedInset'},
        extrusionColor:{color:'#37546A'},contourColor:{color:'#183245'},
      });
      assert.deepEqual(session.preview({ view:'pptx-agent-ast',
        selector:{ scope:'shape',page:3,shapeId:String(id),detail:true } }).pptx.shape.appearance3d,appearance);
      const shapeNodeId = 'pptx:shape:' + slideId + ':' + id;
      assert.deepEqual(session.ast().dirtyFields[shapeNodeId], ['drawing3dMarkup']);
    }
    assert.strictEqual(session.ast().source,initial.source);
    assert.strictEqual(session.ast().presentation.slides[0],initial.presentation.slides[0]);
    assert.strictEqual(session.ast().presentation.slides[3],initial.presentation.slides[3]);
    const written = session.serialize();
    const compiled = compilePptxArchive(session.ast(),archive);
    assert.deepEqual(compiled.changedParts,['ppt/slides/slide3.xml']);
    assert.deepEqual(Buffer.from(compiled.bytes),Buffer.from(written));
    const entries = readOoxmlArchive(written);
    for (const [part,data] of archive) if (part !== 'ppt/slides/slide3.xml') {
      assert.ok(Buffer.from(data).equals(Buffer.from(entries.get(part))),part);
    }
    const xml = Buffer.from(entries.get('ppt/slides/slide3.xml')).toString('utf8');
    assert.match(xml,/<a:camera prst="perspectiveFront" fov="2160000" zoom="105000"><a:rot lat="20040000" lon="4320000" rev="240000"\/>/u);
    assert.match(xml,/<a:lightRig rig="harsh" dir="br"><a:rot lat="420000" lon="240000" rev="3600000"\/>/u);
    assert.match(xml,/<a:sp3d z="101600" extrusionH="355600" contourW="38100" prstMaterial="plastic"[^>]*>/u);
    assert.match(xml,/<a:bevelT w="88900" h="76200" prst="softRound"\/>/u);
    const reopened = open(written);
    try {
      for (const id of [4,5]) {
        assert.deepEqual(target(reopened,id).appearance3d,target(session,id).appearance3d);
      }
      assert.equal(target(reopened,5).resourceId,target(session,5).resourceId);
      assert.equal((await reopened.validateSchema({})).invalidParts,0);
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-73-native-scene3d-reopened.pptx'),written);
  } finally { session.close() }
});
