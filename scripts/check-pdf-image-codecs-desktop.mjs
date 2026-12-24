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
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { imageFixture,imageProbes,assertImagePixels,width,height } from './pdf-image-codec-fixture.mjs';

export const pdfImageCodecFixtures = [imageFixture];
export const pdfImageCodecIds = Array.from({length:9},(_,i)=>'PDF-P'+(156+i));

export async function checkPdfImageCodecsDesktop(context) {
  const { openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,shot,passed,
    hit,valueOf,resize,project,savedChecklistSamples,host,ui,waitForForm } = context;
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const visibleText='.pdf-stage[data-page="1"] .pdf-text';
  const coordinates=imageProbes.map(({x,y})=>[x,y]);
  const sourcePath=join(project,imageFixture);
  const original=readFileSync(sourcePath);
  async function verifyImageRaster(label) {
    let lastMismatch;
    try {
      await until(async()=> {
        const sample=await evaluate(`(() => {
          const canvas=${ui(paper)};
          if(!canvas?.width || !canvas.height) return;
          const context=canvas.getContext('2d');
          return ${JSON.stringify(coordinates)}.map(([x,y])=>
            Array.from(context.getImageData(Math.floor((x+.5)*canvas.width/${width}),Math.floor((y+.5)*canvas.height/${height}),1,1).data));
        })()`);
        if (!sample) return false;
        let pixel=0;
        try { assertImagePixels(()=>sample[pixel++],label); return true; }
        catch (error) { lastMismatch=error; return false; }
      },label);
    }
    catch (error) {
      throw lastMismatch??error;
    }
  }
  async function inspectProjection() {
    const snapshot=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0];
    const images=new Map(snapshot.images.map(image=>[image.name,image]));
    const inverted=images.get('Decode');
    assert.deepEqual([inverted.intrinsicWidth,inverted.intrinsicHeight,inverted.bitsPerComponent],[4,2,8]);
    assert.deepEqual(inverted.decode,[1,0]);
    assert.equal(inverted.interpolate,false);
    assert.equal(inverted.renderingIntent,'AbsoluteColorimetric');
    assert.equal(images.get('Jpeg2000').interpolate,true);
    assert.equal(images.get('BiLevel').jbig2Globals.ref,'10:0');
    assert.deepEqual(images.get('Explicit').mask.decode,[1,0]);
    assert.equal(snapshot.renderOps.filter(command=>command.type==='drawImageMask').length,2);
  }
  await resize(1440,1000);
  await openOffice(imageFixture,paper);
  await verifyImageRaster('chromium paints all codec and opacity witnesses');
  await inspectProjection();
  await shot('checklist-pdf-42-native-codecs-stencils-and-shared-globals');
  await hit('enter native PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('show native PDF editing tools','[role=tab][aria-label="编辑"]');
  await hit('open native PDF text insertion','.document-ribbon button[aria-label="添加文字"]');
  const field=label=>'.form-popover input[aria-label='+JSON.stringify(label)+']';
  await until(()=>evaluate('Boolean('+ui(field('文字'))+')'),'native image atlas edit form');
  const stamp='Image atlas saved';
  await valueOf(field('文字'),stamp);
  await valueOf(field('字号'),'4');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  const saved=readFileSync(sourcePath);
  assert.ok(saved.length>original.length);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-42-image-codecs-desktop-reopened.pdf'),saved);
  }
  await reopenSavedOffice(imageFixture,paper);
  await until(()=>evaluate(ui(visibleText)+'?.textContent.includes('+JSON.stringify(stamp)+')'),'saved native edit reopens');
  await verifyImageRaster('chromium retains intrinsic image pixels after reopening');
  await inspectProjection();
  await shot('checklist-pdf-42-native-image-codecs-reopened');
  passed(...pdfImageCodecIds);
}
