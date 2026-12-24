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
import { basename } from 'node:path';

export const pdfEmbeddedNavigationFixtures=['arlington-authored-embedded-navigation/pdf17-nested-survey-navigation.pdf'];
export const pdfLayoutAttributeFixtures=['arlington-authored-layout-attributes/pdf20-observatory-layout-attributes.pdf',
  'arlington-authored-layout-attributes/pdf17-observatory-print-checkbox.pdf'];
export const pdfPrintOverlayFixtures=['arlington-print-overlays/pdf20-registered-print-overlays.pdf'];

export async function checkPdfPrintOverlayDesktop({openOffice,evaluate,until,ui,shot,passed,activeDocument,host}) {
  const paper='.pdf-stage[data-page="1"] canvas.pdf-page';
  await openOffice(basename(pdfPrintOverlayFixtures[0]),paper);
  await until(()=>evaluate(`(() => {
    const canvas=${ui(paper)};
    if (!canvas?.width) return false;
    const context=canvas.getContext('2d');
    return [[75,219,[37,69,112]],[224,181,[28,158,173]]].every(([x,y,rgb])=>{
      const pixel=context.getImageData(Math.round(x*canvas.width/360),Math.round((260-y)*canvas.height/260),1,1).data;
      return rgb.every((value,index)=>Math.abs(value-pixel[index])<=3);
    });
  })()`),'render normal mark and fixed-print watermark across the original page clip');
  const result=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'annotation-appearances'});
  const watermark=result.content.entries.find(item=>item.subtype==='Watermark' && item.page===1);
  assert.deepEqual(watermark.rect.map(Math.round),[244,213,312,235]);
  await shot('pdf-fixed-print-overlay');
  passed('PDF fixed-print watermark and normal printer-mark appearance after page crop and clip');
}

export async function checkPdfEmbeddedNavigationDesktop({openOffice, evaluate, ui, hit, until, shot, passed}) {
  const page = '.pdf-stage[data-page="1"]';
  const dialog = '.pdf-embedded-link-preview[open]';
  await openOffice(basename(pdfEmbeddedNavigationFixtures[0]), page+' canvas.pdf-page');
  const routes=[['Survey volume / page pointer','calibration.pdf',[18,75,146]],
    ['Survey volume / named pointer','calibration.pdf',[18,75,146]],
    ['Return from survey volume','PDF',[26,111,82]]];
  for (const [label,name,rgb] of routes) {
    const link=page+' button[aria-label$='+JSON.stringify(label)+']';
    await hit(label,link);
    await until(()=>evaluate(`(() => {
      const image=${ui(dialog+' img')};
      if (!image?.complete || !image.naturalWidth || image.alt!==${JSON.stringify(name+' · 2 / 2')}) return false;
      const canvas=document.createElement('canvas');
      canvas.width=image.naturalWidth; canvas.height=image.naturalHeight;
      const context=canvas.getContext('2d');
      context.drawImage(image,0,0);
      const sample=context.getImageData(Math.round(canvas.width*.92),Math.round(canvas.height*.09),1,1).data;
      return ${JSON.stringify(rgb)}.every((channel,index)=>Math.abs(channel-sample[index])<=1);
    })()`),'render actual embedded target for '+label);
    if (label===routes[0][0]) await shot('pdf-embedded-link-target');
    await hit('close embedded PDF preview',dialog+' button[aria-label="关闭"]');
    await until(()=>evaluate('!'+ui(dialog)),'embedded preview closes');
  }
  passed('PDF GoToE numeric and named embedded destinations, parent return, and rendered page 2');
}

export async function checkPdfLayoutAttributeDesktop({openOffice, evaluate, ui, hit, until, shot, passed, call, toggleMax}) {
  const panel='.pdf-accessible-reading[open]';
  const checkbox=panel+' [role="checkbox"][aria-label="Inspection complete"]';
  async function check(file,modern) {
    await openOffice(basename(file),'canvas.pdf-page');
    await hit('open PDF accessible reading','button[aria-label="辅助阅读"]');
    await until(()=>evaluate(`Boolean(${ui(checkbox)}?.getAttribute('aria-checked')==='true')`),'read authored PDF print checkbox state');
    const {nodes}=await call('Accessibility.getFullAXTree');
    const control=nodes.find(node=>!node.ignored && node.role?.value==='checkbox' && node.name?.value==='Inspection complete');
    assert.equal(control?.properties.find(property=>property.name==='checked')?.value.value,'true');
    if (modern) {
      assert.deepEqual(await evaluate(`(() => {
        const subtree=${ui(panel)};
        return [subtree.querySelector('sup')?.textContent,subtree.querySelector('ruby rt')?.textContent,
          subtree.querySelector('table')?.getAttribute('aria-description'),subtree.querySelector('th')?.abbr];
      })()`),['2','soh-nay','Calibrations recorded this evening.','Rig']);
      await shot('pdf-structure-layout-attributes');
    }
    await hit('close PDF accessible reading',panel+' button[aria-label="关闭"]');
    await until(()=>evaluate('!'+ui(panel)),'accessible reading closes');
  }
  await check(pdfLayoutAttributeFixtures[0],true);
  await toggleMax(false);
  await check(pdfLayoutAttributeFixtures[1],false);
  passed('PDF 1.7 and 2.0 print-checkbox AX state, superscript, ruby, and authored table description');
}
