import { button, element } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Workbench } from './web.js';

export type PdfCleanCopyOptions = {
  metadataKeys: string[];
  xmp: boolean;
  revisions: number;
  signatureImpact?: 'invalidated';
  attachments: { id: string; names: string[]; streams: number }[];
};

export type PdfCleanCopySelection = { metadataKeys: string[]; xmp: boolean; attachmentIds: string[] };

export function showPdfCleanCopy(app: Workbench, options: PdfCleanCopyOptions, signal: AbortSignal,
  download: (selection: PdfCleanCopySelection, signal:AbortSignal) => Promise<void>): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const dialog = element('dialog', 'pdf-scan-preview pdf-clean-copy');
  const title = local('生成清理副本', 'Create a clean copy');
  dialog.setAttribute('aria-label', title);
  const controller=new AbortController();
  const operation=AbortSignal.any([signal,controller.signal]);
  const header = element('header');
  header.append(element('strong', '', title), button(local('关闭', 'Close'), () => {
    controller.abort();
    dialog.close();
  }, 'x'));
  const content = element('div', 'pdf-clean-copy-options');
  if (options.signatureImpact === 'invalidated') {
    const impact = element('p', 'pdf-clean-copy-signature-impact', local('完整重写会使现有签名失效。此文件可继续阅读。',
      'A full rewrite would invalidate the existing signatures. The file remains available to read.'));
    impact.setAttribute('role', 'status');
    content.append(impact);
  } else content.append(element('p', 'muted', local('副本会完整重写为一个修订。页面正文以及源文件保留。',
    'The copy is rewritten as one revision. Page content and the source file are preserved.')));
  const option = (label: string, name: string, value: string) => {
    const row = element('label', 'pdf-clean-copy-option');
    const checkbox = element('input');
    checkbox.type = 'checkbox';
    checkbox.name = name;
    checkbox.value = value;
    row.append(checkbox, element('span', '', label));
    return row;
  };
  const metadata = options.metadataKeys.map(key => option('/' + key, 'metadata', key));
  if (options.xmp) metadata.push(option(local('文档 XMP', 'Document XMP'), 'xmp', 'true'));
  if (metadata.length) {
    const fields = element('fieldset');
    fields.append(element('legend', '', local('要清除的元数据', 'Metadata to remove')), ...metadata);
    content.append(fields);
  }
  if (options.attachments.length) {
    const fields = element('fieldset');
    fields.append(element('legend', '', local('要清除的嵌入文件', 'Embedded files to remove')));
    for (const item of options.attachments) fields.append(option(item.names.join(' · ') || local('未命名嵌入数据', 'Unnamed embedded data'),
      'attachment', item.id));
    content.append(fields);
  }
  const footer = element('footer', 'pdf-clean-copy-footer');
  const counters = element('span', 'muted', local('源文件修订数', 'Source revisions') + ' · ' + options.revisions);
  const save = button(local('下载 PDF 副本', 'Download PDF copy'), () => app.act(async () => {
    save.disabled = true;
    const checked = (name: string) => [...dialog.querySelectorAll<HTMLInputElement>('input[name="' + name + '"]:checked')].map(input => input.value);
    try {
      await download({ metadataKeys: checked('metadata'), xmp: checked('xmp').length > 0, attachmentIds: checked('attachment') },operation);
      if (!operation.aborted) dialog.close();
    } catch (error) {
      if (!operation.aborted) throw error;
    } finally { save.disabled = false; }
  }), 'download', 'primary-button');
  save.append(element('span', '', local('下载 PDF 副本', 'Download PDF copy')));
  save.disabled = options.signatureImpact === 'invalidated';
  footer.append(counters, save);
  dialog.append(header, content, footer);
  const close = () => { controller.abort(); dialog.remove() };
  dialog.addEventListener('cancel',()=>controller.abort(),{once:true});
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', close); close() }, { once: true });
  signal.addEventListener('abort', close, { once: true });
  document.body.append(dialog);
  dialog.showModal();
}
