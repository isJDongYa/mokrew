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
import {execFileSync,spawn} from 'node:child_process';
import {existsSync,readFileSync,writeFileSync} from 'node:fs';
import {installed} from '../../document-check.mjs';
import {canvas} from './raster.mjs';

const {createCanvas,DOMMatrix,Image,ImageData,Path2D}=canvas;
const {create}=await installed('growth.document.pdf/dist/format.js');
const {renderPdfPageToCanvas}=await installed('document/dist/canvas/pdfCanvasDevice.js');
const {replacePdfImageUrls}=await installed('document/dist/canvas/images.js');

export function pressJob(t, size) {
  for (const [key,value] of Object.entries({DOMMatrix,ImageData,Path2D})) {
    const descriptor=Object.getOwnPropertyDescriptor(globalThis,key);
    Object.defineProperty(globalThis,key,{value,configurable:true,writable:true});
    t.after(()=>descriptor ? Object.defineProperty(globalThis,key,descriptor) : delete globalThis[key]);
  }
  const format=create({context:async()=>canvas},{existsSync,readFileSync},{spawn});
  t.after(()=>format.release());
  const browserRuntime = { window: { Image, DOMException, DOMMatrix }, document: { createElement: () => createCanvas(1, 1) } };
  const open=(id,bytes)=>format.open({id,name:id+'.pdf',bytes,history:[],cursor:0,cleanCursor:0});
  async function revise(id, bytes, values, path, savedId) {
    await open(id,bytes);
    assert.equal(format.apply(id,{operation:'setMetadata',values}).changed,true);
    assert.equal(format.undo(id),true);
    assert.equal(format.redo(id),true);
    const saved=Buffer.from(await format.serialize(id,false));
    assert.deepEqual(saved.subarray(0,bytes.length),bytes);
    writeFileSync(path,saved);
    const copy=readFileSync(path);
    assert.deepEqual(copy,saved);
    await open(id,bytes);
    await open(savedId,copy);
    return copy;
  }
  function independent(path, page) {
    return execFileSync(process.env.MOKREW_PDFTOPPM ?? 'pdftoppm', ['-r','72','-f',String(page),'-l',String(page),
      '-singlefile','-png',path], {stdio:['ignore','pipe','pipe']});
  }
  async function draw(id, page, print=false) {
    const snapshot = await format.project(id, { page, print });
    const [projected] = snapshot.pages;
    const resolved = await replacePdfImageUrls(projected, async imageId => {
      const image = await format.asset(id, imageId);
      return `data:${image.mimeType};base64,${Buffer.from(image.bytes).toString('base64')}`;
    });
    const canvas = createCanvas(1, 1);
    await renderPdfPageToCanvas({ canvas, page: resolved, renderResources: snapshot.renderResources, browserRuntime, scale: 1 });
    assert.deepEqual([canvas.width, canvas.height], size);
    return { canvas, snapshot, projected, png: canvas.toBuffer('image/png') };
  }
  return {open,revise,draw,independent};
}
