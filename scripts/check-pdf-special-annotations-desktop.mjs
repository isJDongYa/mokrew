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

const file='pdf-68-passive-media-and-print-annotations.pdf';
export const pdfSpecialAnnotationFixtures=[file];
const cases=['P273','P274','P275','P276','P277','P278','P279','P280','P281','P299','P300','P302','P303','P304','P305','P306','P308','P309','P311','R077'];

export async function checkPdfSpecialAnnotationsDesktop({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,
  evaluate,until,shot,passed,hit,valueOf,waitForForm,toggleMax,resize,project,savedChecklistSamples,ui}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const dialog='.pdf-special-annotations[open]';
  const command=label=>ribbon+'button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const tab=label=>ribbon+'[role=tab][aria-label='+JSON.stringify(label)+']';
  const points=[[70,328,28,129,191],[205,328,51,110,110],[344,328,41,120,71],
    [70,252,115,82,176],[205,252,115,82,176],[344,252,115,82,176],
    [70,176,219,108,45],[205,176,51,130,69],[58,60,171,122,31],
    [70,100,143,59,105],[205,100,130,71,56]];
  const rendered=()=>until(()=>evaluate(`(() => {
    const canvas=${ui(paper)};
    if(!canvas?.width || !canvas.height) return false;
    const ctx=canvas.getContext('2d');
    const samples=${JSON.stringify(points)}.map(([x,y,...expected])=>{
      const rgba=Array.from(ctx.getImageData(Math.round(x*canvas.width/480),Math.round((420-y)*canvas.height/420),1,1).data);
      return rgba[3]===255 && expected.every((channel,i)=>Math.abs(rgba[i]-channel)<=4) && rgba;
    });
    return samples.every(Boolean) && samples;
  })()`),'paint embedded fallback images and all authored annotation appearances');
  const snapshot=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const edit=()=>hit('edit native PDF','button.document-mode[aria-label="编辑"]');
  const show=async ()=>{
    await hit('open comment tab',tab('批注'));
    await hit('inspect media and print annotation dictionaries',command('媒体与印刷批注'));
    const terms={Movie:['archive-loop.nut','video/x-nut','封面','2 × 2'],Sound:['8000 Hz','8 bit'],
      Screen:['green-loop.mp4','MP4','tone.wav','WAV'],RichMedia:['triangle.gltf','glTF','封面'],
      '3D':['U3D','PRC','STEP','Harbor oblique'],PrinterMark:['RegistrationTarget'],Projection:['LD3'],
      Watermark:['水印'],TrapNet:['D:20261203000000Z']};
    await until(()=>evaluate(`(() => {
      const modal=${ui(dialog)};
      if(!modal) return false;
      const rows=[...modal.querySelectorAll('[data-pdf-special-annotation]')];
      return rows.length===11 && Object.entries(${JSON.stringify(terms)}).every(([kind,names])=>{
        const text=rows.filter(row=>row.dataset.pdfSpecialAnnotation===kind).map(row=>row.textContent).join(' ');
        return names.every(name=>text.includes(name));
      }) && !modal.querySelector('audio,video,iframe,object,embed');
    })()`),'show passive resource details without instantiating playback or 3D content');
  };
  const close=()=>hit('close annotation inspector',dialog+' button[aria-label="关闭"]');

  await resize(1500,950);
  await openOffice(file,paper);
  const before=await rendered();
  const initial=await snapshot();
  assert.equal(initial.annotationIndex.length,11);
  await shot('pdf-68-rendered-static-media-posters');
  await edit();
  await show();
  await shot('pdf-68-passive-media-and-print-inspector');
  await close();
  await hit('open PDF editing tab',tab('编辑'));
  await hit('edit native Catalog language',command('文档语言'));
  await valueOf('.form-popover input[aria-label="语言标记"]','en-GB');
  await hit('commit native Catalog language','.form-popover button[type=submit]');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(file,paper);
  const reopened=await snapshot();
  assert.equal(reopened.documentLanguage,'en-GB');
  assert.deepEqual(reopened.annotationIndex,initial.annotationIndex);
  assert.deepEqual(await rendered(),before);
  await edit();
  await show();
  await shot('pdf-68-native-reopened-media-and-print-annotations');
  await close();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,'pdf-68-special-annotations-desktop-native-reopened.pdf'));
  }
  await toggleMax(false);
  passed(...cases.map(id=>'PDF-'+id));
}
