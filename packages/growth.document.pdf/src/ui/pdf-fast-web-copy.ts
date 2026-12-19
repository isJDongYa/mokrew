import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Options={available:boolean; version?:string; source?:'bundled'|'managed'};

export function showPdfFastWebCopy(app:Workbench,options:Options,signal:AbortSignal,download:(cancel:AbortSignal)=>Promise<void>) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=local('快速 Web 查看','Fast Web View');
  const dialog=element('dialog','pdf-scan-preview pdf-clean-copy');
  dialog.setAttribute('aria-label',title);
  dialog.dataset.pdfFastWeb='';
  const header=element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>dialog.close(),'x'));
  const body=element('div','pdf-clean-copy-options');
  body.append(element('p','muted',options.available ? local(
    '当前 PDF 和编辑内容将保存为针对逐页加载优化的副本。',
    'Save the current PDF and edits as a copy optimized for loading one page at a time.',
  ) : local(
    '请在管理中心的环境页选择 QPDF 12.4.2 或更高版本。',
    'Choose QPDF 12.4.2 or later in Management Center under Environment.',
  )));
  const footer=element('footer','pdf-clean-copy-footer');
  footer.append(element('span','muted',options.available ? 'QPDF '+(options.version ?? '') : ''));
  const cancellation=new AbortController();
  const cancel=AbortSignal.any([signal,cancellation.signal]);
  const exportLabel=local('下载优化的 PDF','Download optimized PDF');
  const save=button(exportLabel,()=>app.act(async()=>{
    save.disabled=true;
    try {
      await download(cancel);
      if (!cancel.aborted) dialog.close();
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
