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

const fonts = ['comparison-53-verapdf-a4-font-embedded.pdf','comparison-53-verapdf-a4-font-missing.pdf',
  'comparison-53-verapdf-a4-font-invisible.pdf'];
const tagged='comparison-53-verapdf-ua2-heading-fail.pdf';
export const pdfProfileInspectionFixtures = [...fonts,tagged];

export async function checkPdfProfileInspectionDesktop({openOffice, activeDocument, reopenSavedOffice, saveDocument,
  evaluate, until, shot, passed, hit, valueOf, waitForForm, toggleMax, resize, project, savedChecklistSamples, host, ui}) {
  const canvas = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const dialog = '.pdf-profile-inspection[open]';
  const results = dialog + ' .pdf-profile-inspection-results[aria-busy=false]';
  const action = title => ribbon + 'button[aria-label=' + JSON.stringify(title) + ']:not(:disabled)';
  const choice = dialog + ' select[aria-label="配置"]';
  const get = async profile => (await host.runtime.dispatch('document.preview',{
    id:await activeDocument(),view:'profile-inspection',profile,
  })).content;
  const edit = async () => {
    await evaluate(ui('button.document-mode[aria-label="编辑"]')+'?.click()');
    await hit('open the Edit ribbon',ribbon+'[role=tab][aria-label="编辑"]');
  };
  const inspect = () => hit('open selective PDF profile inspection',action('检查 PDF 配置'));
  const see = args => until(() => evaluate(`(() => {
    const current = ${ui(results)};
    return current && ${JSON.stringify(args)}.every(caption=>current.textContent.includes(caption));
  })()`),'show selected checks ' + args.join(' · '));
  const close = () => hit('close selective profile inspection',dialog+' button[aria-label="关闭"]');
  const set = (label,val) => valueOf('.form-popover input[aria-label=' + JSON.stringify(label) + ']',val);
  const submit = async () => {
    await hit('commit native PDF edit','.form-popover button[type=submit]');
    await waitForForm();
  };
  await resize(1500,950);
  for (const [index,file] of fonts.entries()) {
    await openOffice(file,canvas);
    await until(() => evaluate(`Boolean(${ui(canvas)}?.nextElementSibling?.matches('.pdf-text'))`),'paint the authored archive test page');
    await edit();
    await inspect();
    await see([index === 1 ? '字体程序嵌入 · 需修复' : '字体程序嵌入 · 通过']);
    const report = await get('PDF/A-4');
    assert.equal(report.fonts.length,[2,1,0][index]);
    assert.equal(report.checks[0].passed,index !== 1);
    if (index === 1) {
      await valueOf(choice,'PDF/A-2u');
      await see(['字体程序嵌入 · 需修复','未嵌入','页 1']);
    }
    await shot('checklist-pdf-selected-font-embedding-'+index);
    await close();
    await toggleMax(false);
  }
  passed('PDF-E265');

  await openOffice(tagged,canvas);
  await until(() => evaluate(`Boolean(${ui(canvas)}?.nextElementSibling?.textContent.includes('Rolemap'))`),'show the tagged heading on paper');
  await edit();
  await inspect();
  await see(['标签结构树 · 通过','编号标题 · 需修复']);
  await valueOf(choice,'PDF/UA-1');
  await see(['标题编号方式 · 通过','标准结构角色 · 需修复']);
  await close();
  await hit('edit the offending structure tag',action('编辑结构标签'));
  await hit('choose the unnumbered heading','[role=menuitem][aria-label="H · #17:0"]');
  await set('角色','H1');
  await submit();
  await until(async () => (await get('PDF/UA-2')).checks.every(item=>item.passed), 'repair the unsatisfied heading rule');
  await saveDocument();
  await reopenSavedOffice(tagged,canvas);
  await edit();
  await inspect();
  await see(['编号标题 · 通过','结构标签链接 · 通过']);
  await shot('checklist-pdf-selected-ua2-repaired-reopened');
  await close();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{ recursive:true });
    copyFileSync(join(project,tagged),join(savedChecklistSamples,'comparison-53-verapdf-ua2-heading-repaired-desktop.pdf'));
  }
  await toggleMax(false);
  passed('PDF-E266');
}
