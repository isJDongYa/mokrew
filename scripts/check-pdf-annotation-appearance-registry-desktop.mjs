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
import {mkdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const file='pdf-74-standard-annotation-appearance-atlas.pdf';
const media='pdf-68-passive-media-and-print-annotations.pdf';
export const pdfAnnotationAppearanceRegistryFixtures=[file,media];

export async function checkPdfAnnotationAppearanceRegistryDesktop(context) {
  const {openOffice,activeDocument,host,tree,until,evaluate,ui,shot,passed,toggleMax,savedChecklistSamples}=context;
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  await openOffice(file,canvas);
  await until(()=>evaluate(`(() => {
    const page=${ui(canvas)};
    if(!page?.width) return false;
    const color=page.getContext('2d').getImageData(Math.floor(page.width*118/612),Math.floor(page.height*(792-622)/792),1,1).data;
    return color[0]>=44 && color[0]<=48 && color[1]>=108 && color[1]<=112 && color[2]>=182 && color[2]<=186;
  })()`),'paint a native authored appearance in the PDF viewer');
  await shot('checklist-pdf-standard-annotation-census');
  const id=await activeDocument();
  const {content:census}=await host.runtime.dispatch('document.preview',{id,view:'annotation-appearances'});
  const selected=census.entries.find(row=>row.name==='Widget');
  assert.ok(selected);
  const {renderPdfPageToCanvas}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')).href);
  if(savedChecklistSamples) mkdirSync(savedChecklistSamples,{recursive:true});
  for(const [phase,color] of [['N',[46,110,184]],['R',[48,171,94]],['D',[168,59,140]]]) {
    const {content}=await host.runtime.dispatch('document.preview',{id,page:2,annotationAppearance:{id:selected.id,phase}});
    const paper=createCanvas(612,792);
    await renderPdfPageToCanvas({canvas:paper,page:content.pages[0],renderResources:content.pages[0].renderResources ?? content.renderResources,scale:1,
      browserRuntime:{window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}}});
    const [x,y]=selected.rect;
    const actual=[...paper.getContext('2d').getImageData(x+73,792-y-17,1,1).data];
    assert.ok(color.every((component,index)=>Math.abs(actual[index]-component)<=2),phase+' '+actual);
    if(savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'annotation-phase-'+phase+'.png'),paper.toBuffer('image/png'));
  }
  await toggleMax(false);
  await openOffice(media,canvas);
  const {content:rare}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'annotation-appearances'});
  const types=new Set([...census.entries,...rare.entries].filter(row=>row.standard).map(row=>row.subtype));
  assert.equal(types.size,28);
  assert.equal(rare.entries.filter(row=>row.use==='embedded-poster').length,2);
  await shot('checklist-pdf-special-annotation-census');
  await toggleMax(false);
  passed('PDF-P257','PDF-V004');
}
