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
import { cidFixture,cidProbes,assertCidPixels,width,height } from './pdf-cid-font-fixture.mjs';

export const pdfCidFontFixtures = [cidFixture];
export const pdfCidFontIds = ['PDF-P203',...Array.from({length:10},(_,i)=>'PDF-P'+(207+i)),'PDF-P218','PDF-R045','PDF-R046','PDF-R412'];

export async function checkPdfCidFontsDesktop(context) {
  const { openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,shot,passed,
    hit,valueOf,resize,project,savedChecklistSamples,host,ui,waitForForm } = context;
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const visibleText='.pdf-stage[data-page="1"] .pdf-text';
  const coordinates=cidProbes.map(({x,y})=>[x,y]);
  const sourcePath=join(project,cidFixture);
  const original=readFileSync(sourcePath);
  async function verifyCidRaster(label) {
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
        try { assertCidPixels(()=>sample[pixel++],label); return true; }
        catch (error) { lastMismatch=error; return false; }
      },label);
    }
    catch (error) {
      throw lastMismatch??error;
    }
  }
  async function inspectProjection() {
    const snapshot=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0];
    const embedded=snapshot.textItems.filter(item=>item.fontSource==='embedded' && item.sourceCodes);
    const witness='Ω字🚀�';
    const mixed=embedded.find(item=>item.text===witness);
    assert.deepEqual(mixed?.sourceCodes.map(item=>[item.hex,item.cid,item.unicodeMapped]),[
      ['41',100,true],['8101',101,true],['8102',102,true],['8200',103,false],
    ]);
    await until(() => evaluate(`${ui(visibleText)}?.textContent.includes(${JSON.stringify(witness)})`),
      'paint a real text layer using the mixed-width source codes and their ToUnicode results');
    assert.deepEqual(embedded.filter(item=>item.writingMode===1).map(item=>[item.x,item.y]),[[276,268],[276,159],[276,102]]);
    assert.ok(snapshot.textItems.some(item=>item.text==='BA' && item.fontSource==='embedded'));
  }
  await resize(1440,1000);
  await openOffice(cidFixture,paper);
  await verifyCidRaster('chromium paints native horizontal and vertical CID and CFF glyphs');
  await inspectProjection();
  await shot('checklist-pdf-60-native-cid-fonts');
  await hit('enter native PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('show native PDF editing tools','[role=tab][aria-label="编辑"]');
  await hit('open native PDF text insertion','.document-ribbon button[aria-label="添加文字"]');
  const field=label=>'.form-popover input[aria-label='+JSON.stringify(label)+']';
  await until(()=>evaluate('Boolean('+ui(field('文字'))+')'),'native font atlas edit form');
  const stamp='CID font atlas saved';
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
    writeFileSync(join(savedChecklistSamples,'pdf-60-cid-fonts-desktop-reopened.pdf'),saved);
  }
  await reopenSavedOffice(cidFixture,paper);
  await until(()=>evaluate(ui(visibleText)+'?.textContent.includes('+JSON.stringify(stamp)+')'),'saved native edit reopens');
  await verifyCidRaster('chromium preserves native font shapes and positions after reopening');
  await inspectProjection();
  await shot('checklist-pdf-60-native-cid-fonts-reopened');
  passed(...pdfCidFontIds);
}
