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
import {copyFileSync,mkdirSync,readFileSync} from 'node:fs';
import {join} from 'node:path';

const fixture='pdf-81-initial-gltf-and-step-geometry.pdf';
export const pdfModelPreviewFixtures=[fixture];

export async function checkPdfModelPreviewDesktop({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,evaluate,until,
  shot,passed,hit,valueOf,waitForForm,toggleMax,resize,project,savedChecklistSamples,ui}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const reader='.document-reading-controls:not([hidden]) ';
  const ribbon='.document-ribbon:not([hidden]) ';
  const modal='.pdf-special-annotations[open]';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const show=()=>hit('open read-only PDF model inspection',reader+button('媒体与印刷批注'));
  const close=()=>hit('close the 3D geometry inspector',modal+' '+button('关闭'));
  const model=async(index,format,label)=>{
    const control=modal+' fieldset:nth-of-type('+index+') button[data-pdf-model-format='+JSON.stringify(format)+']';
    await hit('render the PDF-authored '+label,control);
    return until(()=>evaluate(`(() => {
      const img=${ui(modal+' img.pdf-geometry-preview[data-pdf-model-format='+JSON.stringify(format)+']')};
      if(!img?.complete || img.naturalWidth!==538 || img.naturalHeight!==430 || !img.alt.includes(${JSON.stringify(label)})) return false;
      const canvas=document.createElement('canvas'); canvas.width=538; canvas.height=430;
      const ctx=canvas.getContext('2d'); ctx.drawImage(img,0,0);
      const data=ctx.getImageData(0,0,538,430).data;
      let red=0,blue=0,wire=0,hash=2166136261;
      for(let i=0;i<data.length;i+=4) {
        if(data[i]>130 && data[i]>data[i+1]+70 && data[i]>data[i+2]+60) red++;
        if(data[i+2]>160 && data[i+2]>data[i]+85 && data[i+2]>data[i+1]+40) blue++;
        if(data[i]<50 && data[i+1]>65 && data[i+1]<120 && data[i+2]>115 && data[i+2]<170) wire++;
        hash=Math.imul(hash^(data[i]|data[i+1]<<8|data[i+2]<<16),16777619)>>>0;
      }
      return {red,blue,wire,hash};
    })()`),'paint actual native 3D geometry in '+label);
  };
  const snapshot=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  await resize(1500,950);
  await openOffice(fixture,paper);
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const prior=await state(),nodes=(await snapshot()).annotationIndex;
  const source=readFileSync(join(project,fixture));
  await show();
  assert.equal(await evaluate(`${ui(modal)}.querySelectorAll('figure.pdf-geometry-preview').length`),0);
  const front=await model(1,'glTF','Harbor front perspective');
  assert.ok(front.red>7_000 && front.blue>15_000);
  await shot('pdf-81-gltf-authored-front-view');
  const side=await model(2,'glTF','Harbor side perspective');
  assert.ok(side.red>2_000 && side.blue<8);
  assert.notEqual(front.hash,side.hash);
  await shot('pdf-81-gltf-authored-side-view');
  const wire=await model(3,'STEP','Harbor orthographic wireframe');
  assert.ok(wire.wire>1_000 && wire.blue===0);
  await shot('pdf-81-step-authored-orthographic-view');
  await close();
  await until(()=>evaluate('!'+ui(modal)),'release temporary model view');
  assert.deepEqual((await snapshot()).annotationIndex,nodes);
  assert.deepEqual(await state(),prior);
  assert.deepEqual(readFileSync(join(project,fixture)),source);
  await shot('pdf-81-close-without-model-changes');
  await hit('switch to PDF native editing',button('编辑'));
  await hit('show the native edit ribbon',ribbon+'[role=tab][aria-label="编辑"]');
  await hit('edit native language before reopening',ribbon+button('文档语言'));
  await valueOf('.form-popover input[aria-label="语言标记"]','en-GB');
  await hit('commit PDF Catalog language','.form-popover button[type=submit]');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(fixture,paper);
  assert.equal((await snapshot()).documentLanguage,'en-GB');
  await show();
  assert.deepEqual(await model(1,'glTF','Harbor front perspective'),front);
  assert.deepEqual(await model(2,'glTF','Harbor side perspective'),side);
  assert.deepEqual(await model(3,'STEP','Harbor orthographic wireframe'),wire);
  await shot('pdf-81-native-model-preview-reopened');
  await close();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-81-models-desktop-native-reopened.pdf'));
  }
  await toggleMax(false);
  passed('PDF-R078');
}
