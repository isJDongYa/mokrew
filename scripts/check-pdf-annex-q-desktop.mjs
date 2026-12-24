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
import { annexQFixture,width,height,expectations } from './pdf-annex-q-fixture.mjs';

export const pdfAnnexQFixtures=[annexQFixture];
export const pdfAnnexQIds=['PDF-V036'];

export async function checkPdfAnnexQDesktop(context) {
  const {openOffice, activeDocument, reopenSavedOffice, saveDocument, resize, evaluate, until, shot, passed, hit,
    valueOf, project, savedChecklistSamples, host, ui, waitForForm}=context;
  const canvas=page=>`.pdf-stage[data-page="${page}"]:not([hidden]) canvas.pdf-page`;
  const pageField='.document-reading-controls:not([hidden]) input[type=number]';
  const profile='.pdf-profile-inspection[open]';
  const source=join(project,annexQFixture);
  const original=readFileSync(source);

  async function go(page) {
    await valueOf(pageField,String(page));
    await until(()=>evaluate(`${ui('.pdf-page-status')}?.textContent.startsWith(${JSON.stringify(page+' / 12')})`),'navigate to Annex Q page '+page);
    const expected=expectations[page-1][2];
    let actual;
    try {
      await until(async()=>{
        actual=await evaluate(`(() => {
          const canvas=${ui(canvas(page))};
          if(!canvas?.width || !canvas.height) return;
          return [...canvas.getContext('2d').getImageData(Math.round(canvas.width*109/${width}),Math.round(canvas.height*80/${height}),1,1).data];
        })()`);
        return actual?.[3]===255 && expected.every((value,index)=>Math.abs(value-actual[index])<=12);
      },'paint real Annex Q page '+page);
    } catch (error) { throw new Error(`${error.message} expected ${expected} got ${actual}`,{cause:error}); }
  }
  async function editor() {
    await hit('enter native PDF edit mode','button.document-mode[aria-label="编辑"]');
    await hit('open native edit ribbon','[role=tab][aria-label="编辑"]');
  }
  async function inspect() {
    await hit('inspect selected PDF conformance profile','button[aria-label="检查 PDF 配置"]:not(:disabled)');
    await valueOf(profile+' select[aria-label="配置"]','PDF/A-4');
    await until(()=>evaluate(`${ui(profile+' .pdf-profile-inspection-results[aria-busy=false]')}?.textContent.includes('透明页混合色彩空间 · 需修复')`),
      'show actual PDF/A-4 transparency result');
    const report=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'profile-inspection',profile:'PDF/A-4'})).content;
    assert.deepEqual(report.transparencyPages.map(({containsTransparency,reasons})=>[containsTransparency,reasons]),
      expectations.map(([active,reasons])=>[active,reasons]));
    const issues=report.checks.find(item=>item.code==='pdfa4-transparency-blending-space');
    assert.deepEqual(issues.objects,['2','4','5','6','7','8','9','10']);
  }
  async function pages() {
    for(const page of [1,2,3,4,5,6,7,8,9,10,11,12]) await go(page);
  }
  await resize(1440,1000);
  await openOffice(annexQFixture,canvas(1));
  await pages();
  await go(8);
  await shot('checklist-pdf-75-native-annotation-blend');
  await go(1);
  await editor();
  await inspect();
  await shot('checklist-pdf-75-annex-q-profile');
  await hit('close profile inspection',profile+' button[aria-label="关闭"]');
  await hit('open native text editing','button[aria-label="添加文字"]:not(:disabled)');
  await valueOf('.form-popover input[aria-label="文字"]','Annex Q real desktop stamp');
  await valueOf('.form-popover input[aria-label="字号"]','4');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  const saved=readFileSync(source);
  assert.ok(saved.length>original.length);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-75-native-annex-q-desktop-saved-reopened.pdf'),saved);
  }
  await reopenSavedOffice(annexQFixture,canvas(1));
  await go(8);
  await go(12);
  await editor();
  await inspect();
  await shot('checklist-pdf-75-annex-q-reopened');
  await hit('close profile inspection',profile+' button[aria-label="关闭"]');
  passed(...pdfAnnexQIds);
}
