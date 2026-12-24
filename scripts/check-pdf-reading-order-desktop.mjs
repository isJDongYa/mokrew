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
import { readingFixture,evidenceProbes,assertReadingPixels,taggedText,width,height } from './pdf-reading-order-fixture.mjs';

export const pdfReadingOrderFixtures = [readingFixture];
export const pdfReadingOrderIds = ['PDF-P217','PDF-P227','PDF-R059','PDF-R060','PDF-R061','PDF-V131'];

export async function checkPdfReadingOrderDesktop(context) {
  const {openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,shot,passed,
    hit,valueOf,resize,project,savedChecklistSamples,host,ui,waitForForm}=context;
  const paper=page=>`.pdf-stage[data-page="${page}"]:not([hidden]) canvas.pdf-page`;
  const layer=page=>`.pdf-stage[data-page="${page}"]:not([hidden]) .pdf-text`;
  const pageField='.document-reading-controls:not([hidden]) input[type=number]';
  const source=join(project,readingFixture);
  const original=readFileSync(source);
  async function go(page) {
    await valueOf(pageField,String(page));
    await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.trim().startsWith('+JSON.stringify(page+' / 4')+')'),'load page '+page);
    await until(()=>evaluate(ui(layer(page))+'?.querySelectorAll("span").length > 0'),'selectable PDF text on page '+page);
  }
  async function verifyPixels(page) {
    const pageWidth=page===3 ? height : width;
    const pageHeight=page===3 ? width : height;
    const coordinates=evidenceProbes[page-1].map(([x,y])=>[x,pageHeight-y]);
    let lastMismatch;
    try {
      await until(async()=>{
        const rgba=await evaluate(`(() => {
          const canvas=${ui(paper(page))};
          if(!canvas?.width || !canvas.height) return;
          const context=canvas.getContext('2d');
          return ${JSON.stringify(coordinates)}.map(([x,y])=>
            Array.from(context.getImageData(Math.floor((x+.5)*canvas.width/${pageWidth}),Math.floor((y+.5)*canvas.height/${pageHeight}),1,1).data));
        })()`);
        if (!rgba) return false;
        let index=0;
        try { assertReadingPixels(()=>rgba[index++],page,'chromium page '+page); return true; }
        catch(error) { lastMismatch=error; return false; }
      },'chromium paints page '+page);
    }
    catch(error) { throw lastMismatch??error; }
  }
  async function copiedText(page,firstOnly=false) {
    return evaluate(`(() => {
      const layer=${ui(layer(page))};
      const spans=[...layer.querySelectorAll('span')];
      const first=spans[0].firstChild;
      const last=spans.at(-1).firstChild;
      const range=document.createRange();
      if (${firstOnly}) {
        range.setStart(first,1);
        range.setEnd(first,2);
      } else {
        range.setStart(first,0);
        range.setEnd(last,last.textContent.length);
      }
      const cursor=window.getSelection();
      cursor.removeAllRanges();
      cursor.addRange(range);
      const clipboardData=new DataTransfer();
      const event=new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData});
      layer.dispatchEvent(event);
      cursor.removeAllRanges();
      return {text:clipboardData.getData('text/plain'),custom:event.defaultPrevented};
    })()`);
  }
  async function verifyReading(firstOpen) {
    await go(1);
    assert.deepEqual(await copiedText(1),{text:taggedText.join('\n'),custom:true});
    assert.deepEqual(await copiedText(1,true),{text:taggedText[0],custom:true});
    await verifyPixels(1);
    if(firstOpen) await shot('checklist-pdf-61-marked-content-actualtext');
    await go(2);
    assert.deepEqual(await copiedText(2),{text:'AB\nAA\nBA',custom:true});
    await verifyPixels(2);
    await go(3);
    const copied=await copiedText(3);
    assert.equal(copied.custom,true);
    assert.equal(copied.text.split('\n').filter(line=>!line.includes('Rotated reading order saved')).join('\n'),'AA\nBA');
    await verifyPixels(3);
    if(!firstOpen) await shot('checklist-pdf-61-reopened-rotated-reading-order');
    if(firstOpen){
      await go(4);
      const pages=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:4});
      assert.deepEqual(pages.content.pages[0].readingOrder,{source:'geometry',confidence:'low'});
      await verifyPixels(4);
    }
  }
  await resize(1440,1000);
  await openOffice(readingFixture,paper(1));
  await verifyReading(true);
  await go(3);
  await hit('enter native PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('choose the physical third page','.office-nav [data-office-pdf-page="3"]');
  await hit('show native PDF editing tools','[role=tab][aria-label="编辑"]');
  await hit('open native PDF text insertion','.document-ribbon button[aria-label="添加文字"]');
  const field=label=>'.form-popover input[aria-label='+JSON.stringify(label)+']';
  await until(()=>evaluate('Boolean('+ui(field('文字'))+')'),'native PDF edit form');
  const witness='Rotated reading order saved';
  await valueOf(field('文字'),witness);
  await valueOf(field('字号'),'4');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  const saved=readFileSync(source);
  assert.ok(saved.length>original.length);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-61-reading-order-desktop-reopened.pdf'),saved);
  }
  await reopenSavedOffice(readingFixture,paper(1));
  await go(3);
  await until(()=>evaluate(ui(layer(3))+'?.textContent.includes('+JSON.stringify(witness)+')'),'saved PDF text reloads on the rotated page');
  await verifyReading(false);
  passed(...pdfReadingOrderIds);
}
