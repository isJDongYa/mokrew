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

const name = 'pptx-80-native-picture-processing.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-picture-processing');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const file = join(fixtures,name);
const original = readFileSync(file);
const archive = readOoxmlArchive(original);
const open = (bytes = original) => createPptxDocumentSession(file,bytes);
const deck = session => session.ast().presentation;
const asset = (name,mimeType) => ({ name,mimeType,dataBase64:readFileSync(join(fixtures,name)).toString('base64') });
const out = (name,bytes) => {
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,name),bytes);
};

test('PPTX-E188 imports pictures in selection order onto individual native slides without a partial commit',()=>{
  const session = open();
  try {
    const baseline = session.ast();
    const base = deck(session);
    const slideId = base.slides[2].id;
    const images = [asset('pptx-80-background-inspection.png','image/png'),asset('pptx-80-aerial-photo.jpg','image/jpeg')];
    const run = images => session.apply({kind:'presentation.importPictureSlides',slideId,images});
    assert.throws(() => run([images[0],{ ...images[1],dataBase64:'AA==' }]),/does not match a supported image/u);
    assert.strictEqual(session.ast(), baseline);
    assert.ok(session.serialize().equals(original));
    const result = run(images);
    assert.equal(result.changed,true);
    assert.equal(result.structuralChanges.length,4);
    const current = deck(session);
    assert.strictEqual(session.ast().source, baseline.source);
    assert.strictEqual(current.slides[0], base.slides[0]);
    assert.deepEqual(current.slides.slice(0,3).map(item=>item.id),base.slides.slice(0,3).map(item=>item.id));
    assert.equal(current.slides[5].id,base.slides[3].id);
    for (const [index, image] of images.entries()) {
      const slide = current.slides[index + 3];
      const [picture] = slide.elements;
      assert.ok(Object.isFrozen(picture.pictureEffectMarkup));
      assert.deepEqual(session.readPreviewResource(picture.resourceId).bytes, Buffer.from(image.dataBase64, 'base64'));
      const agent = session.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', slideId: slide.id, shapeId: picture.id } }).pptx.shape;
      assert.equal(agent.resourceId, picture.resourceId);
    }
    const saved = session.serialize();
    const entries = readOoxmlArchive(saved);
    const reopened = open(saved);
    try {
      for (const [index,image] of images.entries()){
        const slide = deck(reopened).slides[index+3];
        assert.equal(slide.name,image.name);
        assert.equal(slide.elements.length,1);
        const [picture] = slide.elements;
        assert.equal(picture.type,'image');
        assert.equal(picture.name,image.name);
        assert.equal(picture.mimeType,image.mimeType);
        const { x,y,width,height } = picture.bounds;
        assert.ok(Math.abs(x+width/2-current.slideSize.width/2)<1);
        assert.ok(Math.abs(y+height/2-current.slideSize.height/2)<1);
        assert.ok(Math.abs(width/height-picture.naturalSize.width/picture.naturalSize.height)<.00001);
        assert.ok(Buffer.from(entries.get(picture.resourceId)).equals(Buffer.from(image.dataBase64,'base64')));
        assert.match(Buffer.from(entries.get(slide.partPath)).toString(),/<p:pic[^>]*>/u);
      }
      for (const [part,bytes] of archive) {
        if (['[Content_Types].xml','ppt/presentation.xml','ppt/_rels/presentation.xml.rels'].includes(part)) continue;
        assert.ok(Buffer.from(entries.get(part)).equals(Buffer.from(bytes)),part);
      }
    } finally { reopened.close() }
    out('pptx-80-picture-slides-native-reopened.pptx',saved);
  } finally { session.close() }
});

test('PPTX-E192 sets a native exact color key with an unchanged embedded bitmap',()=>{
  const session = open();
  try {
    const slide = deck(session).slides[0], target = slide.elements.find(item => item.id === '4');
    const apply = color => session.apply({kind:'presentation.setImageTransparentColor',slideId:slide.id,shapeId:'4',color,sourceOpacity:100});
    assert.equal(apply('#E13373').changed,true);
    assert.equal(apply('#E13373').changed,false);
    const output = session.serialize();
    const entries = readOoxmlArchive(output);
    for (const [part,bytes] of archive) if (part !== slide.partPath) {
      assert.ok(Buffer.from(entries.get(part)).equals(Buffer.from(bytes)),part);
    }
    assert.match(Buffer.from(entries.get(slide.partPath)).toString(),/<a:clrChange[^>]*useA="1"[^>]*><a:clrFrom><a:srgbClr val="E13373"/u);
    const reopened = open(output);
    try {
      const image = deck(reopened).slides[0].elements.find(item=>item.id==='4');
      assert.equal(image.resourceId,target.resourceId);
      const effect = image.pictureEffects.find(effect=>effect.kind==='clrChange');
      assert.equal(effect.from.color,'#E13373');
      assert.equal(effect.from.transparency ?? 0,0);
      assert.deepEqual(effect.to,{color:'#E13373',transparency:100});
      assert.deepEqual(image.crop,target.crop);
    } finally { reopened.close() }
    assert.equal(apply(null).changed,true);
    out('pptx-80-picture-color-key-native-reopened.pptx',output);
  } finally { session.close() }
});
