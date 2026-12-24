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
import { assertTextAtlasPixels, textFixture, textProbes, width, height } from './pdf-text-operator-fixture.mjs';

export const pdfTextOperatorFixtures = [textFixture];
export const pdfTextOperatorIds = [
  'PDF-P206', ...Array.from({length:8},(_,i)=>'PDF-P'+(219+i)), 'PDF-R043','PDF-R047',
  ...Array.from({length:19},(_,i)=>'PDF-V'+String(74+i).padStart(3,'0')),
];

export async function checkPdfTextOperatorsDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, valueOf, resize, project, savedChecklistSamples, host, ui, waitForForm } = context;
  const paper = number => `.pdf-stage[data-page="${number}"]:not([hidden]) canvas.pdf-page`;
  const pageField = '.document-reading-controls:not([hidden]) input[type=number]';
  const caption = 'Text atlas saved';
  const sourcePath = join(project,textFixture);
  const original = readFileSync(sourcePath);
  const go = async number => {
    await valueOf(pageField,String(number));
    await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.trim().startsWith('+JSON.stringify(number+' / 2')+')'),'switch to PDF page '+number);
  };
  async function verifyPixels(number,label) {
    const coordinates = textProbes[number-1].map(({x,y})=>[x,y]);
    const sample = await until(()=>evaluate(`(() => {
      const canvas = ${ui(paper(number))};
      if (!canvas?.width || !canvas.height) return;
      const context = canvas.getContext('2d');
      const pixel = (x,y) => [...context.getImageData(Math.floor((x+.5)*canvas.width/${width}),Math.floor((y+.5)*canvas.height/${height}),1,1).data];
      const data = ${JSON.stringify(coordinates)}.map(([x,y])=>pixel(x,y));
      return data.some(pixel=>pixel[0] < 245 && pixel[3] === 255) ? data : undefined;
    })()`), 'render actual text atlas on PDF page '+number);
    let index = 0;
    assertTextAtlasPixels(()=>sample[index++],number-1,label);
  }
  await resize(1440,1000);
  await openOffice(textFixture,paper(1));
  await verifyPixels(1,'native canvas text paint modes');
  await shot('checklist-pdf-40-native-text-paint-modes');
  if(process.env.MOKREW_PDF_CORE_WITNESS==='1'){
    const {createHash}=await import('node:crypto');
    const hash=async()=>createHash('sha256').update(await evaluate(ui(paper(1))+'.toDataURL()')).digest('hex');
    const before=await hash();
    const find='.document-reading-controls:not([hidden]) input[type=search]';
    const mark='.pdf-stage[data-page="1"] .pdf-active-search > i';
    await evaluate(ui(find)+'.focus();'+ui(find)+'.select()');
    await context.call('Input.insertText',{text:'Tr 7'});
    for(const type of ['keyDown','keyUp'])await context.call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
    await until(()=>evaluate('Boolean('+ui(mark)+') && getSelection().toString()==="Tr 7"'),'selected text on the clipping atlas');
    const selected=await hash();
    assert.equal(selected,before);
    await verifyPixels(1,'selected atlas retains all eight text rendering modes');
    await shot('pdf-k072-selected-clipping');
    await hit('remove text selection','.pdf-find-navigation button[aria-label="清除 PDF 查找"]');
    await until(()=>evaluate('!'+ui(mark)),'clear the active highlight');
    const cleared=await hash();
    assert.equal(cleared,before);
    await verifyPixels(1,'cleared atlas retains clipping and hidden mode');
    writeFileSync(join(savedChecklistSamples??project,'paper.json'),JSON.stringify({before,selected,cleared}));
  }
  await go(2);
  await verifyPixels(2,'native canvas Type 3 and text geometry');
  const page = (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:2})).content.pages[0];
  assert.ok(page.textItems.some(item=>item.contentSource?.streamReference?.[0]===6));
  await shot('checklist-pdf-40-native-type3-and-text-geometry');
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
    writeFileSync(join(savedChecklistSamples,'pdf-40-text-atlas-desktop-reopened.pdf'),saved);
  }
  await reopenSavedOffice(textFixture,paper(1));
  const visibleText='.pdf-stage[data-page="1"] .pdf-text';
  await until(()=>evaluate(ui(visibleText)+'?.textContent.includes('+JSON.stringify(caption)+')'),'native text remains after reopening');
  await verifyPixels(1,'reopened canvas text paint modes');
  await go(2);
  await verifyPixels(2,'reopened canvas Type 3 and text geometry');
  await shot('checklist-pdf-40-native-text-atlas-reopened');
  passed(...pdfTextOperatorIds);
}
