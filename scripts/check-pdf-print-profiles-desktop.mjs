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

const embedded='comparison-53-pdfx4-embedded-output-intent.pdf';
const external='comparison-43-external-press-identifiers.pdf';
const mixed='comparison-53-pdfx6n-page-output-intents.pdf';
export const pdfPrintProfileFixtures=[embedded, external, mixed];

export async function checkPdfPrintProfilesDesktop({openOffice, activeDocument, reopenSavedOffice, saveDocument,
  evaluate, until, shot, passed, hit, valueOf, waitForForm, toggleMax, resize, project, savedChecklistSamples, host, ui}) {
  const canvas = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const dialog = '.pdf-profile-inspection[open]';
  const results = dialog + ' .pdf-profile-inspection-results[aria-busy=false]';
  const action = title => ribbon + 'button[aria-label=' + JSON.stringify(title) + ']:not(:disabled)';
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
  })()`),'show print requirements ' + args.join(' · '));
  const close = () => hit('close selective profile inspection',dialog+' button[aria-label="关闭"]');
  const choose = label => valueOf(dialog+' select[aria-label="配置"]',label);
  await resize(1500,950);
  for (const [file,requirements,comparison,comparisonResult] of [
    [embedded,['ICC 配置来源 · 通过','嵌入 ICC · RGB · 页 1, 2'],'PDF/X-4p','ICC 配置来源 · 需修复'],
    [external,['ICC 配置来源 · 通过','外部 ICC · RGB · 页 1, 2','外部配置文件核对 · 待核对'],'PDF/X-4','ICC 配置来源 · 需修复'],
    [mixed,['印刷输出意图范围 · 通过','ICC 色彩通道 · 通过','嵌入 ICC · RGB · 页 1','外部 ICC · 6CLR · 页 2'],'PDF/X-6p','ICC 色彩通道 · 需修复'],
  ]) {
    await openOffice(file,canvas);
    await until(() => evaluate(`(() => {
      const page=${ui(canvas)};
      if (!page?.width) return false;
      const [r,g,b,a]=page.getContext('2d').getImageData(Math.round(page.width*.16),Math.round(page.height*.43),1,1).data;
      return a===255 && b>g && g>r;
    })()`),'paint the original print proof on the actual reader canvas');
    await edit();
    await inspect();
    await see(requirements);
    await shot('checklist-pdf-output-intent-'+comparison.replace(/[^0-9A-Za-z]+/g,'-'));
    await choose(comparison);
    await see([comparisonResult]);
    await close();
    if (file === mixed) {
      const before=await get('PDF/X-6n');
      await hit('open the Catalog language edit',action('文档语言'));
      await valueOf('.form-popover input[aria-label="语言标记"]','en-US');
      await hit('commit native Catalog language','.form-popover button[type=submit]');
      await waitForForm();
      await saveDocument();
      await reopenSavedOffice(file,canvas);
      assert.deepEqual(await get('PDF/X-6n'),before);
      await edit();
      await inspect();
      await see(requirements);
      await shot('checklist-pdf-x6n-native-reopened');
      await close();
      if (savedChecklistSamples) {
        mkdirSync(savedChecklistSamples,{ recursive:true });
        copyFileSync(join(project,file),join(savedChecklistSamples,'pdf-x6n-output-intent-native-reopened.pdf'));
      }
    }
    await toggleMax(false);
  }
  passed('PDF-E267','PDF-V042');
}
