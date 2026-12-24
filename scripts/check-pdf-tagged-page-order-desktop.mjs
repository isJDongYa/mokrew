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
import { copyFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';

const source='pdf-53-harbor-tagged-page-duplication.pdf';
export const  pdfTaggedPageOrderFixtures=[source];

export async function checkPdfTaggedPageOrderDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, valueOf, waitForForm }=context;
  const canvas=page=>`.pdf-stage[data-page="${page}"]:not([hidden]) canvas.pdf-page`;
  const button=label=>`button[aria-label=${JSON.stringify(label)}]:not(:disabled)`;
  const native=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const reading='.document-reading-controls:not([hidden]) ';
  const ribbon='.document-ribbon:not([hidden]) ';
  const modal='dialog.pdf-accessible-reading[open]';
  const article=modal+' .pdf-accessible-reading-content';
  const orderedText=async()=>until(()=>evaluate(`(() => {
    const text = ${ui(article)}?.textContent;
    return Boolean(text && text.includes('Pier inventory') && text.indexOf('Pier inventory') < text.indexOf('North landing total')
      && ${ui(article+' h1')}?.textContent.includes('Pier inventory'));
  })()`),'the semantic heading precedes the following paragraph');
  const blue=page=>until(()=>evaluate(`(() => {
    const canvas = ${ui(canvas(page))};
    if (!canvas?.width) return false;
    const p = [...canvas.getContext('2d').getImageData(Math.round(canvas.width*.16),Math.round(canvas.height*.43),1,1).data];
    return p[3]===255 && p[2]>p[1] && p[1]>p[0] && p;
  })()`),'paint the original blue inventory region on page '+page);
  await resize(1500,950);
  await openOffice(source,canvas(1));
  const before=await native(1);
  const color=await blue(1);
  await hit('choose single-page reading',reading+button('单页查看'));
  await hit('open accessible reading before moving',reading+button('辅助阅读'));
  await orderedText();
  await hit('close accessible reading',modal+' '+button('关闭'));
  await hit('enable the native editor',button('编辑')+'.document-mode');
  await hit('open the page ribbon',ribbon+'[role=tab][aria-label="页面"]');
  await hit('move the annotated inventory page',ribbon+button('移动页'));
  await valueOf('.form-popover input[aria-label="移到页码"]','2');
  await hit('save the new native page order','.form-popover button[type=submit]');
  await waitForForm();
  await until(async()=> (await native(2)).pages[0].markedContent.length===2,'the moved page retains both of its marked sections');
  await saveDocument();
  await reopenSavedOffice(source,canvas(1));
  const after=await native(2);
  assert.deepEqual(after.logicalStructure,before.logicalStructure);
  assert.deepEqual(after.pages[0].markedContent,before.pages[0].markedContent);
  await valueOf(reading+'input[type=number]','2');
  assert.deepEqual(await blue(2),color);
  await hit('open the moved page’s accessible reading sequence',reading+button('辅助阅读'));
  await orderedText();
  assert.equal(await evaluate(`${ui(modal+' output')}?.value`),'2 / 2');
  await shot('checklist-pdf-53-moved-page-accessible-order');
  await hit('close accessible reading',modal+' '+button('关闭'));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,source),join(savedChecklistSamples,'pdf-53-ui-tagged-page-order-reopened.pdf'));
  }
  passed('PDF-E120');
}
