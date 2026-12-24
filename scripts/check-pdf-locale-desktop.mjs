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

const fixture='pdf-09-page-organization.pdf';
export const pdfLocaleFixtures=[fixture];

export async function checkPdfLocaleDesktop({evaluate,hit,openOffice,resize,shot,ui,until,valueOf}) {
  const nav='.document-reading-controls';
  const status='.pdf-page-status';
  async function useLanguage(from,language) {
    await hit('open the actual workbench settings','#activity [data-rail-view="account"]');
    await hit('open the appearance preferences','.management-home button[aria-label='+JSON.stringify(from==='zh-CN'?'设置':'Settings')+']');
    await hit('show general preferences','.settings-tabs button[aria-label='+JSON.stringify(from==='zh-CN'?'常规':'General')+']');
    await valueOf('label.setting-row select[aria-label='+JSON.stringify(from==='zh-CN'?'语言':'Language')+']',language);
    await hit('apply the PDF workbench language','.management-footer .primary-button:enabled');
    await until(()=>evaluate(`document.documentElement.lang===${JSON.stringify(language)}`),'load the selected UI language');
    await hit('return to the document','.management-header button[aria-label='+JSON.stringify(language==='zh-CN'?'关闭管理中心':'Close management center')+']');
  }
  await resize(1280,885);
  await openOffice(fixture,'canvas.pdf-page');
  await valueOf(nav+' input[aria-label="页码"]','3');
  await until(()=>evaluate(ui(status)+'?.textContent.includes("3 / 6 · DIVIDER")'),'show the file-authored logical page label');
  const chinese=await evaluate(ui(nav)+'?.getBoundingClientRect().height');
  await useLanguage('zh-CN','en-US');
  await until(()=>evaluate(`${ui(status)}?.textContent.includes("3 / 6 · DIVIDER") && Boolean(${ui(nav+' button[aria-label="Fit width"]')})`),
    'preserve page anchor and authored page labels in English').catch(async error=>{
      await shot('pdf-locale-after-language-change');
      const visible=await evaluate(`({label:${ui(status)}?.textContent, navigation:Array.from(document.querySelectorAll('.document-reading-controls button'),node=>node.getAttribute('aria-label'))})`);
      throw new Error(error.message+' '+JSON.stringify(visible),{cause:error});
    });
  const english=await evaluate(ui(nav)+'?.getBoundingClientRect().height');
  assert.ok(Math.abs(english-chinese)<=30,JSON.stringify({chinese,english}));
  await shot('pdf-reader-english-logical-label');
  await hit('enter the native English PDF tools','button.document-mode[aria-label="Edit"]');
  await hit('show the English page controls','.document-ribbon [role=tab][aria-label="Pages"]');
  const commands=await evaluate(`Array.from(document.querySelectorAll('.document-ribbon .office-action-label'),span=>({
    text:span.textContent, width:span.getBoundingClientRect().width, title:span.parentElement.getAttribute('aria-label')
  })).filter(entry=>entry.width>0)`);
  assert.ok(commands.some(item=>item.title==='Insert blank page'));
  assert.ok(commands.every(item=>item.text && item.title));
  await shot('pdf-english-ribbon-actions');
  await evaluate('document.documentElement.dir="rtl"');
  try {
    const layout=await until(()=>evaluate(`(() => {
      const ribbon=${ui('.document-ribbon')};
      if (!ribbon || getComputedStyle(ribbon).direction!=='rtl') return;
      const items=[...ribbon.querySelectorAll('.office-action-label')].filter(item=>item.getBoundingClientRect().width>0);
      return items.map(item=>({text:item.textContent,width:item.getBoundingClientRect().width,button:item.closest('button')?.getBoundingClientRect().width,
        icon:item.parentElement.querySelector('svg')?.getBoundingClientRect().width,title:item.closest('button')?.getAttribute('aria-label')}));
    })()`),'render the complete narrow English toolbar in the right-to-left direction');
    assert.ok(layout.some(item=>item.title?.length>=18 && item.width>0));
    assert.ok(layout.every(item=>item.title && item.width<=item.button+1 && (!item.icon || item.icon>=10)));
    assert.ok((await evaluate(ui(status)+'?.textContent')).includes('3 / 6 · DIVIDER'));
    await shot('pdf-narrow-long-labels-with-rtl-layout');
  } finally { await evaluate('document.documentElement.removeAttribute("dir")'); }
  await useLanguage('en-US','zh-CN');
  await until(()=>evaluate(`Boolean(${ui('.document-ribbon [role=tab][aria-label="页面"]')}) && ${ui(status)}?.textContent.includes("3 / 6 · DIVIDER")`),
    'return to Chinese without losing the logical PDF page');
  await shot('pdf-chinese-ribbon-actions');
  console.log('Verified actual narrow desktop Chinese and English PDF controls with a retained native logical page label.');
}
