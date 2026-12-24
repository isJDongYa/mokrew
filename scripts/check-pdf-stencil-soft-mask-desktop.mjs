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
const fixture='pdf20-stencil-soft-mask.pdf';
export const pdfStencilSoftMaskFixtures=['arlington-stencil-soft-mask/'+fixture];

export async function checkPdfStencilSoftMaskDesktop({openOffice,evaluate,until,shot,hit,resize,ui}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const reader='.document-reading-controls:not([hidden]) ';
  const preview='dialog.pdf-print-preview[open]';
  const printImage=preview+' [data-pdf-print-page="1"] img';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']';
  const observed=selector=>evaluate(`(() => {
    let canvas=${ui(selector)};
    if (!canvas || !canvas.width || !canvas.height) return [];
    if (canvas instanceof HTMLImageElement) {
      if (!canvas.complete || !canvas.naturalWidth) return [];
      const picture=canvas;
      canvas=document.createElement('canvas');
      canvas.width=picture.naturalWidth; canvas.height=picture.naturalHeight;
      canvas.getContext('2d').drawImage(picture,0,0);
    }
    return [[30,33],[30,78],[110,33],[193,33],[193,78]].map(([x,y])=>[...canvas.getContext('2d').getImageData(
      Math.floor(canvas.width*x/263),Math.floor(canvas.height*y/112),1,1).data]);
  })()`);
  const expected=[[215,168,155],[201,106,81],[130,178,210],[230,230,230],[32,128,191]];
  const correct=selector=>until(async()=>{
    const actual=await observed(selector);
    return actual.length===expected.length && actual.every((pixel,index)=>
      pixel[3]===255 && expected[index].every((value,channel)=>Math.abs(pixel[channel]-value)<=2));
  },'paint image-specific stencil alpha and the following graphics-state mask');

  await resize(1500,950);
  await openOffice(fixture,paper);
  await correct(paper);
  await shot('pdf-stencil-soft-mask-view');
  await hit('open actual PDF print preview',reader+button('打印预览'));
  await correct(printImage);
  await shot('pdf-stencil-soft-mask-print');
  await hit('close actual PDF print preview',preview+' .panel-toolbar '+button('关闭'));
}
