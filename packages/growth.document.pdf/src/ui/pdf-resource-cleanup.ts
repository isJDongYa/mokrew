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
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Cleanup={removals:{category:string;name:string;pages:number[]}[];skipped:number};

export function showPdfResourceCleanup(app:Workbench,plan:Cleanup,signal:AbortSignal,download:(cancel:AbortSignal)=>Promise<void>,filename:string) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog=element('dialog','pdf-scan-preview pdf-clean-copy');
  dialog.dataset.pdfResourceCleanup='';
  const title=local('清理未使用的资源','Clean unused resources');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>dialog.close(),'x'));
  const body=element('div','pdf-clean-copy-options');
  body.append(element('p','pdf-output-purpose',local('只清理未使用的资源，完整重写文件结构并复核引用。保留使用中的图片、附件和表单，不降低图片分辨率，不保证压缩比例。原件保留。',
    'Rewrite the structure and check references after removing unused resources. Keep active images, attachments and forms. No downsampling or guaranteed size reduction. The original is retained.')+' · '+filename));
  if (plan.removals.length) {
    const table=element('table','pdf-resource-cleanup-entries');
    const headings=element('tr');
    for (const name of [local('类型','Type'),local('资源名称','Resource name'),local('涉及页','Affected pages')])
      headings.append(element('th','',name));
    const head=element('thead');
    head.append(headings);
    table.append(head);
    const rows=element('tbody');
    for (const {category,name,pages} of plan.removals.slice(0,500)) {
      const row=element('tr');
      row.dataset.pdfUnusedResource=name;
      row.append(element('td','',category),element('td','',name),element('td','',pages.join(', ')));
      rows.append(row);
    }
    table.append(rows);
    body.append(table);
  } else body.append(element('p','muted',local('当前 PDF 没有可清理的未使用资源。','The current PDF has no removable unused resources.')));
  if (plan.skipped) body.append(element('p','muted',local('存在 '+plan.skipped+' 个需要保留的资源范围。',
    plan.skipped+' resource scope(s) require preservation.')));
  const footer=element('footer','pdf-clean-copy-footer');
  footer.append(element('span','muted',local('拟清理 '+plan.removals.length+' 项',plan.removals.length+' entries to remove')));
  const cancellation=new AbortController();
  const cancel=AbortSignal.any([signal,cancellation.signal]);
  const downloadLabel=local('下载清理后的 PDF','Download cleaned PDF');
  const save=button(downloadLabel,()=>app.act(async()=>{
    save.disabled=true;
    try {
      await download(cancel);
      if (!cancel.aborted) dialog.close();
    } finally { save.disabled=false }
  }),'download','primary-button');
  save.disabled=!plan.removals.length;
  save.append(element('span','',downloadLabel));
  footer.append(save);
  dialog.append(header,body,footer);
  const close=()=>{
    cancellation.abort();
    signal.removeEventListener('abort',close);
    dialog.remove();
  };
  dialog.addEventListener('close',close,{once:true});
  signal.addEventListener('abort',close,{once:true});
  document.body.append(dialog);
  dialog.showModal();
}
