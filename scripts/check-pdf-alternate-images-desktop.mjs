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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pdf20-alternate-image-selection.pdf';
export const pdfAlternateImageFixtures=['arlington-alternate-image-selection/'+fixture];

export async function checkPdfAlternateImagesDesktop({
  openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,resize,project,ui,
}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const reader='.document-reading-controls:not([hidden]) ';
  const ribbon='.document-ribbon:not([hidden]) ';
  const preview='dialog.pdf-print-preview[open]';
  const printImage=preview+' [data-pdf-print-page="1"] img';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']';
  const color=(selector,index)=>evaluate(`(() => {
    let canvas=${ui(selector)};
    if (!canvas) return null;
    if (canvas instanceof HTMLImageElement) {
      if (!canvas.complete || !canvas.naturalWidth) return null;
      const picture=canvas;
      canvas=document.createElement('canvas');
      canvas.width=picture.naturalWidth; canvas.height=picture.naturalHeight;
      canvas.getContext('2d').drawImage(picture,0,0);
    }
    if (!canvas.width || !canvas.height) return null;
    const x=Math.floor(canvas.width*${[36,99,161,225][index]/262});
    const y=Math.floor(canvas.height*${38/82});
    return [...canvas.getContext('2d').getImageData(x,y,1,1).data];
  })()`);
  const at=(selector,index,expected,label)=>until(async()=>{
    const pixel=await color(selector,index);
    return pixel && pixel[3]===255 && expected.every((value,channel)=>Math.abs(value-pixel[channel])<=2);
  },label);
  const file=join(project,fixture);
  const original=readFileSync(file);

  await resize(1500,950);
  await openOffice(fixture,paper);
  await at(paper,0,[17,141,84],'read the first eligible alternate on the PDF page');
  await at(paper,2,[28,89,144],'read the visible original image under its base OC gate');
  await shot('pdf-alternate-images-view');
  await hit('open the native PDF print preview',reader+button('打印预览'));
  await at(printImage,0,[194,39,66],'print the designated alternate before other candidates');
  await at(printImage,2,[28,89,144],'keep the visible base image before any print alternate');
  await shot('pdf-alternate-images-print');
  await hit('close the actual print preview',preview+' .panel-toolbar '+button('关闭'));

  await hit('enter native PDF editing','button.document-mode[aria-label="编辑"]');
  await hit('select PDF display tools',ribbon+'[role=tab][aria-label="工具"]');
  await hit('open the layer list in edit mode',ribbon+button('图层'));
  await hit('switch the first alternate layer off','.pdf-layers:not([hidden]) input[aria-label="Green survey overlay"]');
  await at(paper,0,[231,162,21],'show the next visible alternate after changing native layer state');
  await saveDocument();
  assert.deepEqual(readFileSync(file).subarray(0,original.length),original);
  await reopenSavedOffice(fixture,paper);
  await at(paper,0,[231,162,21],'reopen the document with the native alternate layer change');
  await shot('pdf-alternate-images-view-reopened');
  await hit('open print preview after native reopen',reader+button('打印预览'));
  await at(printImage,0,[194,39,66],'retain the designated print alternate after native reopen');
  await hit('close the saved print preview',preview+' .panel-toolbar '+button('关闭'));
}
