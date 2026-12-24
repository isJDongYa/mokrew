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
import { unzipSync } from 'fflate';
import { pathToFileURL } from 'node:url';

const name = 'pptx-83-licensed-presentation-dependencies.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-dependency-bundle');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const file = join(fixtures,name);
const original = readFileSync(file);
const source = readOoxmlArchive(original);
const licenseNotice = readFileSync(join(fixtures,'pptx-83-geist-OFL.txt'),'utf8').trim();
const open = (bytes = original) => createPptxDocumentSession(file,bytes);
const image = 'ppt/media/authorized-beacon.png';
const audio = 'ppt/media/authorized-cue.wav';
const font = 'ppt/fonts/Geist-Regular.ttf';
const docOnly = 'ppt/fonts/document-only-EOT.fntdata';
const getAssets = session => session.preview({view:'presentation-dependencies'}).assets;
const select = (asset,notice) => ({id:asset.id,digest:asset.digest,permission:true,...(notice ? { licenseNotice:notice } : {})});

test('PPTX-E205/E352 reads native alternative text and packages only dependencies with confirmed rights',()=>{
  const session = open();
  try {
    const items = getAssets(session);
    const asset = id => items.find(item => item.id===id);
    assert.equal(asset(image)?.status,'confirm-rights');
    assert.equal(asset(audio)?.status,'confirm-rights');
    assert.equal(asset(font)?.status,'confirm-rights');
    assert.equal(asset(docOnly)?.status,'font-document-only');
    assert.ok(asset('ppt/media/unselected-draft.png'));
    assert.ok(!items.some(item => /orphan|example\.invalid/u.test(item.id)));
    const canPack = selected => session.preview({view:'presentation-dependency-bundle',selected});
    assert.throws(()=>canPack([]),/Select one or more/u);
    assert.throws(()=>canPack([select(asset(docOnly),licenseNotice)]),/confirmed redistribution rights/u);
    assert.throws(()=>canPack([select(asset(font))]),/redistribution notice/u);
    assert.throws(()=>canPack([{ ...select(asset(image)),permission:false }]),/confirmed redistribution rights/u);
    assert.throws(()=>canPack([{ ...select(asset(image)),digest:'stale-bytes' }]),/current bytes/u);
    assert.throws(()=>canPack([select(asset(image)),select(asset(image))]),/current bytes/u);
    assert.throws(()=>canPack([{ id:'ppt/media/unrelated-orphan.png',permission:true,digest:'asserted' }]),/current bytes/u);
    const request = [select(asset(image)),select(asset(audio)),select(asset(font),licenseNotice)];
    const result = canPack(request);
    assert.equal(result.mime,'application/zip');
    assert.equal(result.name,'pptx-83-licensed-presentation-dependencies-dependencies.zip');
    const bundle = Buffer.from(result.base64,'base64');
    const exported = new Map(Object.entries(unzipSync(bundle)));
    assert.deepEqual([...exported.keys()].sort(),[
      'fonts/Geist regular.ttf','licenses/fonts/Geist regular.ttf.txt','manifest.json',
      'media/authorized-beacon.png','media/authorized-cue.wav',
    ]);
    const manifest = JSON.parse(Buffer.from(exported.get('manifest.json')).toString());
    for (const metadata of manifest.assets) {
      assert.equal(metadata.permissionConfirmed,true);
      assert.equal(metadata.sha256,asset(metadata.sourcePart).digest);
      assert.ok(Buffer.from(exported.get(metadata.path)).equals(Buffer.from(source.get(metadata.sourcePart))));
    }
    const includedLicense = Buffer.from(exported.get('licenses/fonts/Geist regular.ttf.txt')).toString();
    assert.ok(includedLicense.includes(licenseNotice));
    assert.ok(session.serialize().equals(original));

    const slideId = session.ast().presentation.slides[0].id;
    assert.equal(session.apply({kind:'presentation.setShapeAltText',slideId,shapeId:'4',description:'A local navigation signal'}).changed,true);
    const changed = session.serialize();
    const native = readOoxmlArchive(changed);
    for (const [part,bytes] of source) if (part!=='ppt/slides/slide1.xml') {
      assert.ok(Buffer.from(native.get(part)).equals(Buffer.from(bytes)),part);
    }
    const reopened = open(changed);
    try {
      assert.equal(reopened.ast().presentation.slides[0].elements.find(item=>item.id==='4').description,'A local navigation signal');
      assert.deepEqual(getAssets(reopened),items);
      assert.equal(reopened.preview({view:'presentation-dependency-bundle',selected:request}).base64,result.base64);
    } finally { reopened.close() }
    session.apply({kind:'presentation.deleteShape',slideId,shapeId:'4'});
    session.apply({kind:'presentation.deleteShape',slideId,shapeId:'6'});
    assert.equal(getAssets(session).some(item=>item.id===image),false);
    assert.throws(()=>canPack([request[0]]),/current bytes/u);
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-83-authorized-dependencies-native.zip'),bundle);
    writeFileSync(join(output,'pptx-83-dependencies-native-reopened.pptx'),changed);
  } finally { session.close() }
});

test('PPTX-E206 compiles both states of the decorative marker and preserves native alternative text', async () => {
  const session = open();
  try {
    const initial = session.ast();
    const { id: slideId, partPath } = initial.presentation.slides[0];
    const description = 'A local navigation signal';
    assert.equal(session.apply({ kind: 'presentation.setShapeAltText', slideId, shapeId: '4', description }).changed, true);
    const selector = { scope: 'shape', slideId, shapeId: '4' };
    for (const decorative of [true, false]) {
      assert.equal(session.apply({ kind: 'presentation.setShapeDecorative', slideId, shapeId: '4', decorative }).changed, true);
      const current = session.preview({ view: 'pptx-agent-ast', selector });
      assert.equal(current.revision, session.state().revision);
      assert.equal(current.pptx.shape.decorative, decorative);
      assert.equal(current.pptx.shape.description, description);
      assert.equal(session.ast().source, initial.source);
      const written = session.serialize();
      const reopened = open(written);
      try {
        const rendered = reopened.preview().presentation.slides[0].elements.find(shape => shape.id === '4');
        assert.equal(rendered.decorative, decorative);
        assert.equal(rendered.description, description);
        assert.match(reopened.readPart(partPath).toString(), new RegExp('<adec:decorative[^>]+val="' + Number(decorative) + '"', 'u'));
        for (const [path, bytes] of source) if (path !== partPath) assert.deepEqual(reopened.readPart(path), Buffer.from(bytes), path);
        assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      } finally { reopened.close(); }
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output, 'pptx-83-decorative-' + decorative + '-native.pptx'), written);
    }
  } finally { session.close(); }
});
