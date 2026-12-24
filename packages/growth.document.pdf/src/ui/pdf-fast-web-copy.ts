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

type Options={name:string;revision:number;available:boolean;checkVersion?:string};

export function showPdfFastWebCopy(app:Workbench,options:Options,signal:AbortSignal,download:(cancel:AbortSignal)=>Promise<void>) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=local('快速 Web 查看','Fast Web View');
  const dialog=element('dialog','pdf-scan-preview pdf-clean-copy');
  dialog.setAttribute('aria-label',title);
  dialog.dataset.pdfFastWeb='';
  const header=element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>dialog.close(),'x'));
  const body=element('div','pdf-clean-copy-options');
  body.append(element('p','pdf-conversion-source',options.name+' · '+local('修订 ','Revision ')+options.revision));
  body.append(element('p','muted',options.available ? local(
    '按当前修订另存副本，优先加载首页。保留页面内容、字体、标签和交互，重新编号对象，不保留旧修订。',
    'Save a copy for page-by-page loading. Page content, fonts, tags and interactions are preserved. Objects are renumbered and earlier revisions are omitted.',
  ) : local(
    '当前文档不能生成快速 Web 副本。',
    'Fast Web View is unavailable for this document.',
  )));
  const message=element('p','muted');
  message.setAttribute('role','status');
  message.hidden=true;
  body.append(message);
  const footer=element('footer','pdf-clean-copy-footer');
  footer.append(element('span','muted',options.checkVersion
    ? local('重新打开副本并用 QPDF '+options.checkVersion+' 独立复核','Reopen and check independently with QPDF '+options.checkVersion)
    : local('导出前重新打开并校验副本','Reopen and check before exporting')));
  const cancellation=new AbortController();
  const cancel=AbortSignal.any([signal,cancellation.signal]);
  const exportLabel=local('下载优化的 PDF','Download optimized PDF');
  const save=button(exportLabel,()=>app.act(async()=>{
    save.disabled=true;
    message.hidden=true;
    try {
      await download(cancel);
      if (!cancel.aborted) dialog.close();
    } catch(error) {
      if(cancel.aborted)return;
      message.textContent=error instanceof Error?error.message:String(error);
      message.hidden=false;
    } finally { save.disabled=!options.available }
  }),'download','primary-button');
  save.disabled=!options.available;
  save.append(element('span','',exportLabel));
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
