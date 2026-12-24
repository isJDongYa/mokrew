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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { assertColorPixels, colorFixture, colorProbes, width, height } from './pdf-color-shading-fixture.mjs';

export const pdfColorShadingFixtures = [colorFixture];
export const pdfColorShadingIds = [
  ...Array.from({length:8},(_,i)=>'PDF-P'+(168+i)), 'PDF-P177',
  ...Array.from({length:14},(_,i)=>'PDF-P'+(179+i)), 'PDF-R053','PDF-R055',
];

export async function checkPdfColorShadingsDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, valueOf, resize, project, savedChecklistSamples, host, ui, waitForForm } = context;
  const paper = number => `.pdf-stage[data-page="${number}"]:not([hidden]) canvas.pdf-page`;
  const pageField = '.document-reading-controls:not([hidden]) input[type=number]';
  const caption = 'Color atlas saved';
  const sourcePath = join(project,colorFixture);
  const original = readFileSync(sourcePath);
  const go = async number => {
    await valueOf(pageField,String(number));
    await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.trim().startsWith('+JSON.stringify(number+' / 2')+')'),'switch to PDF page '+number);
  };
  async function verifyPixels(number,label) {
    const coordinates = colorProbes[number-1].map(({x,y})=>[x,y]);
    const sample = await until(()=>evaluate(`(() => {
      const canvas = ${ui(paper(number))};
      if (!canvas?.width || !canvas.height) return;
      const context = canvas.getContext('2d');
      const pixel = (x,y) => [...context.getImageData(Math.floor((x+.5)*canvas.width/${width}),Math.floor((y+.5)*canvas.height/${height}),1,1).data];
      const data = ${JSON.stringify(coordinates)}.map(([x,y])=>pixel(x,y));
      return data.some(pixel=>pixel[0] < 245 && pixel[3] === 255) ? data : undefined;
    })()`), 'render actual color atlas on PDF page '+number);
    let index = 0;
    assertColorPixels(()=>sample[index++],number,label);
  }
  await resize(1440,1000);
  await openOffice(colorFixture,paper(1));
  await verifyPixels(1,'native canvas calibrated colors');
  await shot('checklist-pdf-41-native-calibrated-colors');
  await go(2);
  await verifyPixels(2,'native canvas function and mesh shadings');
  const page = (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:2})).content.pages[0];
  assert.equal(page.renderOps.filter(command=>command.type==='paintShading' && command.shading.kind==='mesh').length,4);
  await shot('checklist-pdf-41-native-function-and-mesh-shadings');
  await go(1);

  await hit('enter native PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('show native PDF editing tools','[role=tab][aria-label="编辑"]');
  await hit('open native PDF text insertion','.document-ribbon button[aria-label="添加文字"]');
  const field = label => '.form-popover input[aria-label=' + JSON.stringify(label) + ']';
  await until(()=>evaluate('Boolean(' + ui(field('文字')) + ')'),'PDF text insertion form');
  await valueOf(field('文字'),caption);
  await valueOf(field('字号'),'4');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  const saved = readFileSync(sourcePath);
  assert.ok(saved.length>original.length);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-41-color-and-shadings-desktop-reopened.pdf'),saved);
  }
  await reopenSavedOffice(colorFixture,paper(1));
  const visibleText='.pdf-stage[data-page="1"] .pdf-text';
  await until(()=>evaluate(ui(visibleText)+'?.textContent.includes('+JSON.stringify(caption)+')'),'native text remains after reopening');
  await verifyPixels(1,'reopened canvas calibrated colors');
  await go(2);
  await verifyPixels(2,'reopened canvas function and mesh shadings');
  await shot('checklist-pdf-41-native-color-atlas-reopened');
  passed(...pdfColorShadingIds);
}
