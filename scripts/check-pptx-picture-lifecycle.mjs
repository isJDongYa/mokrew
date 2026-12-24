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
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-picture-lifecycle');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));

const source = join(fixtures, 'pptx-02-shapes-groups-and-layering.pptx');
const raster = readFileSync(resolve(fixtures, '../../files/monalisa-500x500.png')).toString('base64');
const svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="40" height="30"><rect x="4" y="4" width="32" height="22" fill="#436D54"/></svg>').toString('base64');

for (const format of ['png', 'svg']) {
  test('PPTX removes staged ' + format + ' bytes after deleting an authored picture source slide and its copy', () => {
    const bytes = readFileSync(source);
    const session = createPptxDocumentSession(source, bytes);
    try {
      const slidesBefore = session.ast().presentation.slides;
      const sourceSlide = slidesBefore.at(-1);
      const name = 'Temporary copied picture';
      assert.ok(session.apply({ kind:'presentation.addImage', slideId:sourceSlide.id, name,
        bounds:{ x:200000, y:200000, width:1200000, height:900000 }, mimeType:'image/png', dataBase64:raster,
        ...(format === 'svg' ? { svgBase64:svg } : {}),
      }).changed);
      const picture = session.ast().presentation.slides.find(slide => slide.id === sourceSlide.id).elements.find(shape => shape.name === name);
      const resourcePaths = [picture.pictureSources.embedded.resourceId, picture.pictureSources.vector?.resourceId].filter(Boolean);
      assert.equal(resourcePaths.length, format === 'svg' ? 2 : 1);
      assert.ok(session.apply({ kind:'presentation.duplicateSlide', slideId:sourceSlide.id, name:'Temporary image copy' }).changed);
      const copy = session.ast().presentation.slides.find(slide => !slidesBefore.some(existing => existing.id === slide.id));
      const copiedPicture = copy.elements.find(shape => shape.name === name);
      assert.equal(copiedPicture.pictureSources.embedded.resourceId, resourcePaths[0]);
      assert.equal(copiedPicture.pictureSources.vector?.resourceId, resourcePaths[1]);
      assert.equal(session.readPreviewResource(resourcePaths[0]).bytes.toString('base64'), raster);
      if (resourcePaths[1]) assert.equal(session.readPreviewResource(resourcePaths[1]).bytes.toString('base64'), svg);

      assert.ok(session.apply({ kind:'document.batch', commands:[
        { kind:'presentation.deleteSlide', slideId:sourceSlide.id }, { kind:'presentation.deleteSlide', slideId:copy.id },
      ] }).changed);
      const written = session.serialize();
      const parts = unzipSync(written);
      for (const part of resourcePaths) {
        assert.ok(!Object.hasOwn(parts, part), 'an unreferenced staged picture is absent from the package: ' + part);
        assert.ok(!session.ast().resourcePaths.includes(part), 'an unreferenced staged picture is absent from the current AST: ' + part);
        assert.throws(() => session.readPreviewResource(part), /preview resource was not found/u);
      }
      const reopened = createPptxDocumentSession(source, written);
      try {
        assert.deepEqual(reopened.ast().presentation.slides.map(slide => slide.id), slidesBefore.slice(0,-1).map(slide => slide.id));
        assert.ok(resourcePaths.every(part => !reopened.ast().resourcePaths.includes(part)));
      } finally { reopened.close() }
      mkdirSync(output, { recursive:true });
      writeFileSync(join(output, `pptx-02-${format}-picture-copy-and-deletion-reopened.pptx`), written);
    } finally { session.close() }
  });
}
