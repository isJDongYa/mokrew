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
import { iccFixture,iccProbes,assertIccPixels,width,height } from './pdf-icc-intent-fixture.mjs';

export const pdfIccIntentFixtures = [iccFixture];
export const pdfIccIntentIds = ['PDF-R054','PDF-V052'];

export async function checkPdfIccIntentsDesktop(context) {
  const { openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,shot,passed,
    hit,valueOf,resize,project,savedChecklistSamples,host,ui,waitForForm } = context;
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const visibleText='.pdf-stage[data-page="1"] .pdf-text';
  const coordinates=iccProbes.map(({x,y})=>[x,y]);
  const sourcePath=join(project,iccFixture);
  const original=readFileSync(sourcePath);
  async function verifyIccRaster(label) {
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
        try { assertIccPixels(()=>sample[pixel++],label); return true; }
        catch (error) { lastMismatch=error; return false; }
      },label);
    }
    catch (error) {
      throw lastMismatch??error;
    }
  }
  async function inspectProjection() {
    const snapshot=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0];
    const states=snapshot.renderOps.filter(command=>command.type==='setRenderingIntent').map(command=>command.intent);
    assert.deepEqual(new Set(states),new Set(['Perceptual','Saturation','RelativeColorimetric','AbsoluteColorimetric']));
    assert.equal(snapshot.images.find(image=>image.name==='Patch').renderingIntent,'Saturation');
  }
  await resize(1440,1000);
  await openOffice(iccFixture,paper);
  await verifyIccRaster('chromium paints all ICC profile swatches and uses distinct rendering intents');
  await inspectProjection();
  await shot('checklist-pdf-58-native-icc-intents');
  await hit('enter native PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('show native PDF editing tools','[role=tab][aria-label="编辑"]');
  await hit('open native PDF text insertion','.document-ribbon button[aria-label="添加文字"]');
  const field=label=>'.form-popover input[aria-label='+JSON.stringify(label)+']';
  await until(()=>evaluate('Boolean('+ui(field('文字'))+')'),'native ICC atlas edit form');
  const stamp='ICC atlas saved';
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
    writeFileSync(join(savedChecklistSamples,'pdf-58-icc-intents-desktop-reopened.pdf'),saved);
  }
  await reopenSavedOffice(iccFixture,paper);
  await until(()=>evaluate(ui(visibleText)+'?.textContent.includes('+JSON.stringify(stamp)+')'),'saved native edit reopens');
  await verifyIccRaster('chromium preserves ICC profile conversions after reopening');
  await inspectProjection();
  await shot('checklist-pdf-58-native-icc-intents-reopened');
  passed(...pdfIccIntentIds);
}

export async function checkSourceProfiles(ctx){
  const {editReady,action}=await import('./check-pdf-core-metrics-desktop.mjs');
  const {host,hit,valueOf,shot,ui,evaluate,until,savedChecklistSamples,project}=ctx;
  const original=readFileSync(join(project,iccFixture));
  const id=await editReady(ctx,iccFixture,1);
  const status=()=>host.runtime.dispatch('document.status',{id});
  const before=await status();
  const dialog='.pdf-profile-inspection[open] ',report=dialog+'.pdf-profile-inspection-results[aria-busy=false]';
  await hit('inspect the current document profile','.document-ribbon '+action('检查 PDF 配置')+':enabled');
  await until(()=>evaluate('Boolean('+ui(dialog+'select[aria-label="配置"]')+')'),'show available PDF profiles');
  await valueOf(dialog+'select[aria-label="配置"]','source-icc');
  const rows=await until(()=>evaluate(ui(report)+'?.textContent.includes("ICC 6:0")&&Array.from('+ui(report)+'.children,item=>item.innerText)'),'paint-level source ICC inspection');
  console.log('Source ICC',rows);
  const {content:reply}=await host.runtime.dispatch('document.preview',{id,view:'profile-inspection',profile:'source-icc'});
  assert.equal(rows.length,reply.sources.length);
  assert.deepEqual(reply.incomplete,[]);
  const objects=reply.sources;
  assert.ok(objects.every(r=>r.nodeId&&r.stream==='4:0'&&r.page===1&&r.declaredChannels===3));
  const match=(key,object,ref)=>objects.find(r=>r.resource===key&&r.object===object&&r.profile.ref===ref);
  for(const r of [match('Patch','9:0','6:0'),match('Ramp','10:0','6:0'),match('IntentProfile',undefined,'6:0'),match('MatrixProfile',undefined,'7:0')]){
    assert.ok(r?.profile.valid&&r.profile.color==='RGB'&&r.profile.components===3);
  }
  const invalid=match('Broken',undefined,'8:0');
  assert.equal(invalid.profile.valid,false);
  assert.equal(invalid.index,42);
  assert.equal(invalid.alternate,'DeviceRGB');
  assert.ok(rows.some(row=>row.includes('/Broken')&&row.includes('无效或缺失')&&row.includes('DeviceRGB')));
  await shot('pdf-58-source-icc-bindings');
  await hit('close the report',dialog+action('关闭'));
  assert.deepEqual(await status(),before);
  assert.deepEqual(readFileSync(join(project,iccFixture)),original);
  writeFileSync(join(savedChecklistSamples,'pdf-58-icc.json'),JSON.stringify({rows,reply}));
}
