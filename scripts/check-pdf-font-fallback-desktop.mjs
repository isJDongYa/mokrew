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
import { fallbackFixture, fallbackText, requestedFamily, width, height, fallbackInk } from './pdf-font-fallback-fixture.mjs';

export const pdfFontFallbackFixtures = [fallbackFixture];
export const pdfFontFallbackIds = ['PDF-R048','PDF-R410'];

export async function checkPdfFontFallbackDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, mouseClick,
    valueOf, resize, project, savedChecklistSamples, host, ui, waitForForm, pressEnter } = context;
  const canvas = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const substituted = '.pdf-stage[data-page="1"] .pdf-text [data-pdf-font-substitute]';
  const source = join(project,fallbackFixture);
  const original = readFileSync(source);
  const replacement = 'MISSING TOOT';

  async function locate(expected) {
    await until(() => evaluate(`${ui(substituted)}?.textContent === ${JSON.stringify(expected)}`), 'opens a selectable substitute font run');
    const mark = await evaluate(`${ui(substituted)}.title`);
    assert.ok(mark.includes(requestedFamily) && mark.includes('Arial Bold Italic'));
    const result = (await host.runtime.dispatch('document.preview', {id:await activeDocument(),page:1})).content;
    assert.equal(result.pages[0].textItems.find(item=>item.text===expected).fontSource,'system-substitute');
    assert.ok(result.conformance.diagnostics.some(item=>item.code==='pdf-font.system-substitution' && item.pageNumber===1));
    await pressEnter('.document-reading-controls:not([hidden]) input[type=search]',expected);
    await until(() => evaluate(`(() => {
      const selection=window.getSelection();
      return selection.toString() === ${JSON.stringify(expected)} && selection.anchorNode.parentElement === ${ui(substituted)};
    })()`),'real PDF search highlights the substituted run');
    const [left,bottom,right,top]=fallbackInk;
    await until(() => evaluate(`(() => {
      const canvas=${ui(canvas)};
      const scale=canvas.width/${width};
      const samples=canvas.getContext('2d').getImageData(Math.round(${left}*scale),Math.round(${height-top}*scale),
        Math.round(${right-left}*scale),Math.round(${top-bottom}*scale)).data;
      let ink=0;
      for(let i=0;i<samples.length;i+=4) if(samples[i]<100 && samples[i+1]<100 && samples[i+2]<100 && samples[i+3]===255) ink++;
      return ink/(scale*scale)>400;
    })()`),'Chromium canvas paints actual glyph outlines');
  }

  await resize(1440,1000);
  await openOffice(fallbackFixture,canvas);
  await locate(fallbackText);
  await shot('checklist-pdf-62-missing-font-located');
  await hit('enter native PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('show native PDF editing tools','[role=tab][aria-label="编辑"]');
  await until(() => evaluate(`Boolean(${ui(substituted+'[data-office-pdf-text]')})`),'the read surface is replaced by the editor');
  await mouseClick(substituted+'[data-office-pdf-text]');
  await hit('edit the located substitute font run','button[aria-label="编辑选中文字"]:not(:disabled)');
  const field = '.form-popover input[aria-label="文字"]';
  await until(() => evaluate(`${ui(field)}?.value === ${JSON.stringify(fallbackText)}`),'source text is editable');
  await valueOf(field,replacement);
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  const saved = readFileSync(source);
  assert.ok(saved.length>original.length);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-62-font-fallback-desktop-saved-reopened.pdf'),saved);
  }
  await reopenSavedOffice(fallbackFixture,canvas);
  await locate(replacement);
  await shot('checklist-pdf-62-font-fallback-reopened');
  passed(...pdfFontFallbackIds);
}
