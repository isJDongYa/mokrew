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
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-59-unsupported-media-and-poster.pptx';
const referenceName = 'pptx-55-audio-video-captions.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-media-fallback');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { parseOoxmlPackageModel } = await load('document/dist/opc/ooxml/packageModel.js');
const path = join(fixtures,name);
const bytes = readFileSync(path);
const archive = readOoxmlArchive(bytes);
const reference = readOoxmlArchive(readFileSync(join(fixtures,referenceName)));
const open = (source = bytes) => createPptxDocumentSession(path,source);
const page = session => session.ast().presentation.slides[0];
const video = (session,id) => page(session).elements.find(shape => shape.id === id);
const poster = reference.get('ppt/media/inspection-original.png');

test('PPTX-R048 and V018 retain source relationships and the authored poster for unsupported or unavailable media', () => {
  const session = open();
  try {
    const avi = video(session,'4'), mp4v = video(session,'5'), missing = video(session,'6');
    assert.equal(avi.mimeType,'video/x-msvideo');
    assert.equal(mp4v.mimeType,'video/mp4');
    assert.equal(session.readPreviewResource(avi.resourceId).mimeType,'video/x-msvideo');
    assert.equal(Buffer.from(archive.get(avi.resourceId)).toString('ascii',8,12),'AVI ');
    assert.ok(Buffer.from(archive.get(mp4v.resourceId)).includes(Buffer.from('mp4v')));
    assert.equal(missing.resourceId,undefined);
    const sourceRelationships = parseOoxmlPackageModel(archive).relationshipSets
      .find(set => set.sourcePart === page(session).partPath).relationships;
    const source = sourceRelationships.find(relationship => relationship.id === missing.relationshipId);
    assert.equal(source.targetMode, 'External');
    assert.equal(missing.externalSource, source.target);
    assert.equal(existsSync(new URL(missing.externalSource)),false);
    for (const shape of [avi,mp4v,missing]) {
      assert.equal(shape.posterResourceId,'ppt/media/inspection-original.png');
      assert.ok(session.readPreviewResource(shape.posterResourceId).bytes.equals(Buffer.from(poster)));
    }
    const bounds = { ...mp4v.bounds, y: mp4v.bounds.y+275000 };
    assert.equal(session.apply({ kind:'presentation.setShapeTransform', slideId:page(session).id, shapeId:mp4v.id, bounds }).changed,true);
    const saved = session.serialize();
    const updated = readOoxmlArchive(saved);
    for (const [part, data] of archive) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(updated.get(part),data,part);
    const reopened = open(saved);
    try {
      assert.deepEqual(video(reopened,'5').bounds,bounds);
      assert.equal(video(reopened,'5').resourceId,mp4v.resourceId);
      assert.equal(video(reopened,'6').externalSource,missing.externalSource);
      assert.ok(reopened.readPreviewResource(mp4v.posterResourceId).bytes.equals(Buffer.from(poster)));
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-59-media-fallback-native-reopened.pptx'),saved);
  } finally { session.close() }
});
