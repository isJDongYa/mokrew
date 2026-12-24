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

const spot = 'comparison-53-pdfx4-spot-ink-output-intent.pdf';
const legacy = 'comparison-43-legacy-pdfx-info.pdf';
export const pdfXDeclarationFixtures = [spot, legacy];

export async function checkPdfXDeclarationsDesktop({openOffice, activeDocument, reopenSavedOffice, saveDocument,
  evaluate, until, shot, passed, hit, valueOf, waitForForm, toggleMax, resize, project, savedChecklistSamples, host, ui}) {
  const canvas = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const catalog = '.pdf-catalog-details[open]';
  const inspect = '.pdf-profile-inspection[open]';
  const button = name=>ribbon+'button[aria-label='+JSON.stringify(name)+']:not(:disabled)';
  const enterEditor = async () => {
    await hit('open the PDF editor proper','button.document-mode[aria-label="编辑"]');
    await hit('open the Edit ribbon',ribbon+'[role=tab][aria-label="编辑"]');
  };
  const see = (selector,words) => until(() => evaluate(`(() => {
    const report = ${ui(selector)};
    return report && ${JSON.stringify(words)}.every(text => report.textContent.includes(text));
  })()`),'show on-screen PDF declaration '+words.join(' · '));
  const close = selector => hit('close report',selector+' button[aria-label="关闭"]');
  const seeCatalog = async (label,example) => {
    await hit('show catalog declarations',button('格式声明与输出意图'));
    await see(catalog,example===spot?[label,'Harbor Blue spot proof','嵌入 ICC 配置']:[label]);
  };
  const sampleColors = async () => {
    const colors = await until(() => evaluate(`(() => {
      const page = ${ui(canvas)};
      if (!page?.width) return false;
      const ctx = page.getContext('2d');
      const values = [81,205,334].map(x=>Array.from(ctx.getImageData(Math.round(x/420*page.width),Math.round(160/300*page.height),1,1).data));
      return values[0][2]>values[0][1] && values[0][1]>values[0][0] ? values : false;
    })()`),'paint native spot color using the tinted ICC alternate');
    assert.deepEqual(colors,[[31,107,166,255],[143,181,210,255],[255,255,255,255]]);
  };
  await resize(1500,950);
  for (const [example,label] of [[legacy,'PDF/X-1a:2003'],[spot,'PDF/X-4']]) {
    await openOffice(example,canvas);
    if (example===spot) await sampleColors();
    await enterEditor();
    await seeCatalog(label,example);
    await shot(example===spot?'pdf-spot-proof-declaration':'pdf-legacy-print-declaration');
    await close(catalog);
    await hit('edit the native Catalog language',button('文档语言'));
    await valueOf('.form-popover input[aria-label="语言标记"]','en-AU');
    await hit('apply native Catalog edit','.form-popover button[type=submit]');
    await waitForForm();
    await saveDocument();
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{ recursive:true });
      copyFileSync(join(project,example),join(savedChecklistSamples,example.replace('.pdf','-native-desktop.pdf')));
    }
    await reopenSavedOffice(example,canvas);
    if (example===spot) await sampleColors();
    await enterEditor();
    await seeCatalog(label,example);
    await close(catalog);
    if (example===spot) {
      await hit('inspect the rendered spot proof ICC intent',button('检查 PDF 配置'));
      await see(inspect+' .pdf-profile-inspection-results[aria-busy=false]',[
        '印刷输出意图范围 · 通过','ICC 色彩通道 · 通过','嵌入 ICC · RGB · 页 1',
      ]);
      const profile=(await host.runtime.dispatch('document.preview',{
        id:await activeDocument(),view:'profile-inspection',profile:'PDF/X-4',
      })).content;
      assert.deepEqual(profile.checks.map(check=>check.passed),[true,true,true]);
      await shot('pdf-spot-output-intent-native-reopened');
      await close(inspect);
    }
    await toggleMax(false);
  }
  passed('PDF-V019','PDF-V133');
}
