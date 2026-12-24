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

const file = 'comparison-53-verapdf-ua2-structures-pass.pdf';
export const pdfHierarchyFixtures = [file];

export async function checkPdfHierarchyDesktop({openOffice, activeDocument, reopenSavedOffice, saveDocument,
  evaluate, until, shot, passed, hit, valueOf, waitForForm, toggleMax, resize, project, savedChecklistSamples, host, ui}) {
  const canvas = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const dialog = '.pdf-profile-inspection[open]';
  const results = dialog + ' .pdf-profile-inspection-results[aria-busy=false]';
  const action = title => ribbon + 'button[aria-label=' + JSON.stringify(title) + ']:not(:disabled)';
  const enterEditor = async () => {
    await hit('switch to the PDF editor','button.document-mode[aria-label="编辑"]');
    await hit('open the Edit ribbon',ribbon+'[role=tab][aria-label="编辑"]');
  };
  const inspect = () => hit('inspect the PDF/UA-2 structure hierarchy',action('检查 PDF 配置'));
  const close = () => hit('close profile inspection',dialog+' button[aria-label="关闭"]');
  const see = wanted => until(() => evaluate(`(() => {
    const report = ${ui(results)};
    return report && ${JSON.stringify(wanted)}.every(text => report.textContent.includes(text));
  })()`),'render hierarchy report ' + wanted.join(' · '));
  const setRole = async (before,after) => {
    await hit('edit a native structure tag',action('编辑结构标签'));
    await hit('select the first list item','[role=menuitem][aria-label="'+before+' · #48:0"]');
    await valueOf('.form-popover input[aria-label="角色"]',after);
    await hit('apply the tag change','.form-popover button[type=submit]');
    await waitForForm();
  };
  const get = async () => (await host.runtime.dispatch('document.preview',{
    id:await activeDocument(),view:'profile-inspection',profile:'PDF/UA-2',
  })).content.hierarchy;
  const capture = suffix => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples,{ recursive:true });
    copyFileSync(join(project,file),join(savedChecklistSamples,file.replace('.pdf',suffix+'.pdf')));
  };

  await resize(1500,950);
  await openOffice(file,canvas);
  await until(() => evaluate(`Boolean(${ui(canvas)}?.nextElementSibling?.textContent.includes('Tagged PDF'))`), 'render the authentic tagged page');
  await enterEditor();
  await inspect();
  await see(['标准结构父子关系 · 通过']);
  assert.deepEqual(await get(),{ passed:true, issues:[], manual:[] });
  await close();
  await setRole('LI','P');
  await saveDocument();
  capture('-invalid-child-desktop');
  await reopenSavedOffice(file,canvas);
  await enterEditor();
  await inspect();
  await see(['标准结构父子关系 · 需修复','L → P · 不允许的子标签','struct:48:0']);
  assert.ok((await get()).issues.some(issue=>issue.parent==='L' && issue.childId==='struct:48:0'));
  await shot('checklist-pdf-annex-l-disallowed-list-child');
  await close();
  await setRole('P','LI');
  await saveDocument();
  capture('-repaired-child-desktop');
  await reopenSavedOffice(file,canvas);
  await enterEditor();
  await inspect();
  await see(['标准结构父子关系 · 通过']);
  assert.deepEqual(await get(),{ passed:true, issues:[], manual:[] });
  await shot('checklist-pdf-annex-l-repaired-list-child');
  await close();
  await toggleMax(false);
  passed('PDF-V035');
}
