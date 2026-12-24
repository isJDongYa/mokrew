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
import { finite, isList, isObject, strings } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type PdfCleanCopyOptions = {
  metadataKeys: string[];
  xmp: boolean;
  revisions: number;
  scopes?: Record<string,number>;
  signatureImpact?: 'invalidated';
  attachments: { id: string; names: string[]; streams: number }[];
};

export function isPdfCleanCopyOptions(value:unknown):value is PdfCleanCopyOptions {
  if(!isObject(value)||!strings(value.metadataKeys)||typeof value.xmp!=='boolean'||!finite(value.revisions)
      ||(value.signatureImpact!==undefined&&value.signatureImpact!=='invalidated'))return false;
  if(value.scopes!==undefined&&(!isObject(value.scopes)||!Object.values(value.scopes).every(finite)))return false;
  if(!isList(value.attachments))return false;
  for(const file of value.attachments){
    if(!isObject(file)||typeof file.id!=='string'||!strings(file.names)||!finite(file.streams))return false;
  }
  return true;
}

export type PdfCleanCopySelection = { metadataKeys: string[]; xmp: boolean; attachmentIds: string[]; scopes:string[] };

export function showPdfCleanCopy(app: Workbench, options: PdfCleanCopyOptions, signal: AbortSignal,
  download: (selection: PdfCleanCopySelection, signal:AbortSignal) => Promise<void>,filename:string): void {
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
  content.append(element('p','pdf-output-purpose',local('仅清除选定的元数据、附件等附带信息。正文脱敏请先标记范围并导出脱敏副本。','Remove selected metadata, attachments and other extra data. Use marked redaction for page content.')+' · '+filename));
  if (options.signatureImpact === 'invalidated') {
    const impact = element('p', 'pdf-clean-copy-signature-impact', local('完整重写会使现有签名失效。此文件可继续阅读。',
      'A full rewrite would invalidate the existing signatures. The file remains available to read.'));
    impact.setAttribute('role', 'status');
    content.append(impact);
  } else content.append(element('p', 'muted', local('副本完整重写为一个修订。仅清除勾选的项目，源文件保留。',
    'The copy keeps one revision. Only checked items are removed. The original stays unchanged.')));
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
  const scopes = ([
    ['hiddenLayers',local('默认隐藏的图层及其中内容','Layers hidden by default and their content')],
    ['discussion',local('审阅批注、回复和弹窗','Review annotations, replies and popups')],
    ['javascript',local('文档和交互动作中的 JavaScript','JavaScript in the document and actions')],
    ['formValues',local('表单填写值、默认值及控件外观','Entered and default field values and appearances')],
  ] as const).filter(([key])=>options.scopes?.[key]);
  if (scopes.length) {
    const fields=element('fieldset');
    fields.append(element('legend','',local('整份文档的清理范围','Document-wide cleanup')),
      ...scopes.map(([key,label])=>option(label+' · '+options.scopes?.[key],'scope',key)));
    content.append(fields);
  }
  if (!options.signatureImpact) content.append(element('p','muted',local(
    '清理不覆盖可见正文、OCR 文字、选项列表、外部文件、其他动作或自定义数据。清除页面中的敏感内容请使用区域脱敏。',
    'Visible text, OCR, option lists, external files, other actions and private data are outside this cleanup. Use redaction for sensitive page content.')));
  const footer = element('footer', 'pdf-clean-copy-footer');
  const counters = element('span', 'muted', local('源文件修订数', 'Source revisions') + ' · ' + options.revisions);
  const save = button(local('下载 PDF 副本', 'Download PDF copy'), () => app.act(async () => {
    save.disabled = true;
    const checked = (name: string) => [...dialog.querySelectorAll<HTMLInputElement>('input[name="' + name + '"]:checked')].map(input => input.value);
    try {
      await download({ metadataKeys: checked('metadata'), xmp: checked('xmp').length > 0, attachmentIds: checked('attachment'), scopes:checked('scope') },operation);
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
