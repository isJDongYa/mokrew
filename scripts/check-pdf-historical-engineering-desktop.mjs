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
import {copyFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';

const fixture='comparison-92-historical-2008-pdf-e-ashtray.pdf';
export const pdfHistoricalEngineeringFixtures=[fixture];

export async function checkPdfHistoricalEngineeringDesktop({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,
  until,evaluate,ui,project,hit,valueOf,waitForForm,shot,toggleMax,resize,passed,savedChecklistSamples}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const catalog='.pdf-catalog-details[open]';
  const media='.pdf-special-annotations[open]';
  const read=async()=>until(()=>evaluate(`(() => {
    const canvas=${ui(paper)};
    if(!canvas?.width || !canvas?.height) return false;
    const ctx=canvas.getContext('2d');
    const sample=[[.42,.30],[.45,.43],[.50,.56],[.62,.60],[.76,.64],[.56,.70]]
      .map(([x,y])=>Array.from(ctx.getImageData(Math.floor(x*canvas.width),Math.floor(y*canvas.height),1,1).data));
    return sample.every((pixel,index)=>pixel[3]===255 && pixel[0]===(index>=1&&index<=3?0:255)) && sample;
  })()`),'paint the historical embedded 3D annotation appearance in its own page');
  const part=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  await resize(1500,950);
  await openOffice(fixture,paper);
  const appearance=await read();
  assert.deepEqual((await part()).profileDeclarations,[{family:'PDF/E',label:'PDF/E-1',source:'xmp'}]);
  const annotation=(await part()).pages[0].annotations[0];
  assert.equal(annotation.specialized.asset.format,'U3D');
  assert.equal(annotation.specialized.views.find(view=>view.name==='Filaire').renderingMode,'Wireframe');
  await shot('historical-2008-pdf-e-original-u3d-poster');
  await hit('enter native edit','button.document-mode[aria-label="编辑"]');
  await hit('open the edit ribbon',ribbon+'[role=tab][aria-label="编辑"]');
  await hit('inspect the original ISO PDF/E declaration',ribbon+'button[aria-label="格式声明与输出意图"]');
  await until(()=>evaluate(`${ui(catalog)}?.textContent.includes('PDF/E-1')`),'show the authentic PDF/E-1 identifier');
  await shot('historical-2008-pdf-e-catalog-declaration');
  await hit('close the profile details',catalog+' button[aria-label="关闭"]');
  await hit('edit document language natively',ribbon+'button[aria-label="文档语言"]');
  await valueOf('.form-popover input[aria-label="语言标记"]','fr-FR');
  await hit('save Catalog language to native AST','.form-popover button[type=submit]');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(fixture,paper);
  assert.deepEqual(await read(),appearance);
  const reopened=await part();
  assert.equal(reopened.documentLanguage,'fr-FR');
  assert.deepEqual(reopened.pages[0].annotations[0].specialized,annotation.specialized);
  await shot('historical-2008-pdf-e-native-reopened-u3d-poster');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,fixture),join(savedChecklistSamples,'comparison-92-historical-pdf-e-desktop-reopened.pdf'));
  }
  await toggleMax(false);
  passed('PDF-V039');
}
