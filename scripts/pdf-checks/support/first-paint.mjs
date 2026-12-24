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
import { engine, sample, sha, read } from './runtime.mjs';
import { canvas, raster } from './raster.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {createCanvas,loadImage}=canvas;
const text=(ast,page)=>read(ast,{scope:'text',page});

async function first(name,expected) {
  const bytes=sample(name);
  const doc=open(name,bytes);
  const ast=doc.ast();
  const first=text(ast,1);
  assert.ok(first.complete && first.items.some(r=>r.text===expected));
  const line=first.items.find(r=>r.text===expected);
  assert.ok(line.editTarget?.nodeId);
  const png=await raster(name,ast,1,2);
  const image=await loadImage(png);
  assert.ok(image.width>=540&&image.height>=540);
  const ctx=createCanvas(image.width,image.height).getContext('2d');
  ctx.drawImage(image,0,0);
  const data=ctx.getImageData(0,0,image.width,image.height).data;
  let ink=0;
  for(let p=0;p<data.length;p+=4) if(data[p+3]>80 && data[p]+data[p+1]+data[p+2]<620) ink++;
  assert.ok(ink>100);
  const edited=doc.apply({operation:'replaceText',pageNumber:1,target:line.editTarget,text:expected.replace(/[A-Za-z]/,a=>a==='A'?'B':'A')});
  assert.ok(edited.changed);
  const after=await raster(name,doc.ast(),1,2);
  assert.notEqual(sha(after),sha(png));
  const decoded=await loadImage(after);
  assert.deepEqual([decoded.width,decoded.height],[image.width,image.height]);
  doc.undo();
  assert.deepEqual(text(doc.ast(),1).items.map(r=>r.text),first.items.map(r=>r.text));
  doc.close();
  return {bytes:bytes.length,objects:ast.objectNodes.size,pages:ast.pages.length,sha:sha(bytes),
    text:sha(JSON.stringify(first.items.map(r=>r.text))),image:sha(png),editedImage:sha(after),
    decodedRgbaBytes:data.byteLength,ink,pixels:[image.width,image.height]};
}

const [name,expected]=process.argv.slice(2);
const cold=await first(name,expected);
const hot=await first(name,expected);
assert.deepEqual(cold,hot);
console.log(JSON.stringify({cold,hot}));
