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
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import * as files from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed, packageFile } from '../document-check.mjs';
import { canvas as rasterCanvas } from './support/raster.mjs';
import { engine, fixtures, out as output, sample, sha } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { createPdfIncrementalUpdate } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { readFileSync, writeFileSync } = files;
const { createCanvas, loadImage } = rasterCanvas;
const qpdf = process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');

test('Alternate SVG projections use a presentation ID and respect permissions and version on reopen', async t => {
  const format = create({ context: async () => rasterCanvas }, files, { spawn: undefined });
  t.after(() => format.release());
  const folder = 'arlington-alternate-presentation';
  const input = join(fixtures, folder);
  const manifest=JSON.parse(readFileSync(join(input,'alternate-presentation-source.json'),'utf8'));
  const source=join(input,manifest.filename);
  const bytes=sample(join(folder, manifest.filename));
  const target=join(output,'harbor-alternate-presentation-native-reopened.pdf');
  const currentTitle='Harbor alternate route reviewed';
  const preview={view:'alternate-presentation-preview',presentationId:'alternate-presentation:0'};
  const open=(id,raw,extra={})=>format.open({id,name:manifest.filename,path:source,bytes:raw,history:[],cursor:0,cleanCursor:0,...extra});
  const project=id=>format.project(id,{page:1});
  assert.equal(sha(bytes),manifest.sha256);
  await open('original',bytes);
  const before=await project('original');
  const previewBefore=await format.project('original',preview);
  const entries=before.catalogResources.alternatePresentations;
  assert.deepEqual(entries,[{id:preview.presentationId,ref:'7:0',name:manifest.displayName,startResource:manifest.resourceName,
    resourceNames:['beacon.png',manifest.resourceName],previewable:true}]);
  assert.match(previewBefore.svg,/<title>Alternate route \/ 航线<\/title>/u);
  format.apply('original',{operation:'setMetadata',values:{Title:currentTitle}});
  assert.equal(format.undo('original'),true);
  assert.equal(format.redo('original'),true);
  const saved=Buffer.from(await format.serialize('original',false));
  format.close('original');
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  writeFileSync(target,saved);
  execFileSync(qpdf,['--check',source]);
  execFileSync(qpdf,['--check',target]);
  const originalModel=parsePdfDocumentModel(bytes);
  const reopenedModel=parsePdfDocumentModel(saved);
  assert.equal(originalModel.header.version,manifest.version);
  assert.equal(reopenedModel.header.version,manifest.version);
  for (let number=5;number<=13;number++) assert.deepEqual(reopenedModel.objects.get(number+' 0').value,originalModel.objects.get(number+' 0').value);
  await open('reopened',saved);
  const after=await project('reopened');
  const previewAfter=await format.project('reopened',preview);
  assert.equal(after.documentInfo.Title,currentTitle);
  assert.deepEqual(after.catalogResources.alternatePresentations,entries);
  assert.deepEqual(previewAfter,previewBefore);
  await assert.rejects(format.project('reopened',{...preview,presentationId:'alternate-presentation:987'}),/SVG/u);

  const ref={kind:'ref',objectNumber:7,generationNumber:0};
  const definition=originalModel.resolve(ref);
  const wrongRoot=createPdfIncrementalUpdate(originalModel,{objects:[{ref,value:{...definition,entries:{
    ...definition.entries,StartResource:'missing.svg',
  }}}]});
  await open('invalid',wrongRoot);
  const invalid=await project('invalid');
  assert.equal(invalid.catalogResources.alternatePresentations[0].previewable,false);
  await assert.rejects(format.project('invalid',preview),/SVG/u);
  const old=Buffer.from(bytes);
  old.write('1.3',5,'ascii');
  await open('old',old);
  assert.deepEqual((await project('old')).catalogResources.alternatePresentations,[]);
  await assert.rejects(format.project('old',preview),/SVG/u);

  const limitedFile=join(output,'limited-copy.pdf');
  const owner='fixture-owner-pass', reader='fixture-reader-pass';
  execFileSync(qpdf,['--encrypt',reader,owner,'256','--extract=n','--',source,limitedFile]);
  await open('limited',readFileSync(limitedFile),{password:reader});
  assert.equal((await project('limited')).pdfAccess.copy,false);
  await assert.rejects(format.project('limited',preview),/权限/u);

  const probes=[[10,10],[40,32],[152,97],[89,151],[240,138],[290,150],[307,174]];
  const reference={};
  for(const [name,file] of [['original',source],['reopened',target]]) {
    const png=execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-r','72','-singlefile','-png',file]);
    writeFileSync(join(output,name+'-fallback-poppler.png'),png);
    const image=await loadImage(png);
    const canvas=createCanvas(image.width,image.height);
    const context=canvas.getContext('2d');
    context.drawImage(image,0,0);
    reference[name]=probes.map(([x,y])=>[...context.getImageData(x,y,1,1).data]);
  }
  assert.deepEqual(reference.original,reference.reopened);
  assert.deepEqual(reference.original,[[232,243,246,255],[24,72,104,255],[248,195,78,255],
    [63,149,172,255],[204,90,70,255],[63,149,172,255],[232,243,246,255]]);
});
