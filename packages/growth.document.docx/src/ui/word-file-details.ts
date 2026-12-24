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
import { wordVersionPreview } from './word-version-preview.js';
import { openOfficeFileVersions } from '@mokrew/document/ui/office-file-versions';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import { optionalField, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { invoke } from '@mokrew/workbench/ui/panel-tools';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Info = {
  name: string;
  path?: string;
  dirty: boolean;
};

export function openWordFileDetails(app: Workbench, source: Info, content: Fields, signal: AbortSignal,
  page: 'protection' | 'properties', encryptCopy: (() => void) | undefined, review?: () => void,
  actions?: { workspace?:string; rename?:(value:string)=>Promise<void> }): HTMLDialogElement | undefined {
  if (signal.aborted || document.querySelector('.word-file-details[open]')) return;
  const t = (label: Caption) => officeLabel(app, label);
  const pkg = object(content.wordPackage);
  const properties = object(pkg.properties);
  const core = object(properties.core);
  const protection = object(object(object(content.word).settings).documentProtection);
  const restricted = protection.enforcement === true;
  const limits: Record<string, Caption> = {
    forms: ['仅填写窗体', 'Filling in forms'], comments: ['仅批注', 'Comments only'],
    trackedChanges: ['仅修订', 'Tracked changes only'], readOnly: ['只读', 'Read-only'],
  };
  const limitation = restricted ? t(limits[stringValue(protection.edit)] ?? ['已限制编辑', 'Restricted']) : t(['未限制', 'Unrestricted']);
  const dialog = element('dialog', 'word-file-details');
  const title = t(page === 'properties' ? ['属性', 'Properties'] : ['文档加密', 'Document encryption']);
  dialog.setAttribute('aria-label', title);
  dialog.dataset.wordFileDetails = page;
  const header = element('header');
  header.append(element('strong', '', title), button(t(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('div', 'word-file-details-body');
  const section = (label: Caption, rows: [Caption, unknown][]) => {
    const group = element('section');
    const list = element('dl', 'word-versions-details');
    for (const [name,value] of rows) list.append(element('dt', 'muted', t(name)), element('dd', '', stringValue(value) || '—'));
    group.append(element('h3', '', t(label)), list);
    body.append(group);
    return list;
  };
  const general=section(['常规','General'],[
    [['文件名','File name'], source.name],
    [['位置','Location'], source.path ?? t(['本地工作区', 'Local workspace'])],
    [['保存状态','Save status'], t(source.dirty ? ['有未保存的修改','Unsaved changes'] : ['已保存','Saved'])],
  ]);
  const footer = element('footer');
  if (page === 'properties') {
    general.append(element('dt','muted',t(['格式','Format'])),
      element('dd','',stringValue(pkg.expectedExtension).slice(1).toUpperCase() || '—'));
    const size=element('dd','','—');
    size.dataset.wordFileBytes='';
    general.append(element('dt','muted',t(['磁盘大小','Size on disk'])),size);
    if (source.path) void invoke(app,'file_inspect',{path:source.path},actions?.workspace,signal).then(result=>{
      const value=object(result.value).size;
      if (!signal.aborted && size.isConnected && typeof value==='number' && Number.isSafeInteger(value) && value>=0) {
        size.dataset.wordFileBytes=String(value);
        size.textContent=value.toLocaleString()+' '+t(['字节','bytes']);
      }
    }).catch(()=>{/* No on-disk size for an unavailable path. */});
    const summary=section(['摘要','Summary'],[
      [['标题','Title'], core.title], [['主题','Subject'], core.subject], [['作者','Author'], core.creator],
      [['关键字','Keywords'], core.keywords], [['备注','Comments'], core.description],
    ]);
    if (actions?.rename && !restricted) {
      const rename=actions.rename;
      const original=stringValue(core.title);
      const field=input(t(['标题','Title']),original);
      field.maxLength=32767;
      summary.querySelector('dd')?.replaceChildren(field);
      const confirm=button(t(['确定','OK']),()=>{
        if (signal.aborted || !dialog.open || field.value===original || confirm.disabled) return;
        const value=field.value;
        confirm.disabled=field.disabled=true;
        app.act(async()=>{
          try {
            await rename(value);
            if(dialog.open)dialog.close();
          } finally {
            confirm.disabled=field.disabled=false;
          }
        });
      },undefined,'primary-button');
      confirm.disabled=true;
      field.addEventListener('input',()=>{confirm.disabled=field.value===original});
      field.addEventListener('keydown',event=>{
        if(event.key==='Enter'&&!event.isComposing){event.preventDefault();confirm.click()}
      });
      footer.append(confirm);
    }
    section(['统计','Statistics'],[
      [['创建时间','Created'], core.created], [['上次修改时间','Last modified'], core.modified],
      [['最后保存者','Last saved by'], core.lastModifiedBy], [['修订号','Revision number'], core.revision],
    ]);
  }
  section(['保护状态','Protection'],[
    [['打开密码','Open password'], t(pkg.encryptedSource === true ? ['已设置','Set'] : ['未设置','Not set'])],
    [['限制编辑','Restrict editing'], limitation],
    [['原始签名','Original signatures'], records(pkg.signatures).length],
  ]);
  if (page === 'protection') {
    body.append(element('p', 'muted', t(['设置打开密码会另存一份加密副本，当前文件保持原样。','An open password is applied to a separate copy. The current file stays intact.'])));
    if (review) footer.append(textButton(t(['前往审阅','Go to Review']), () => { dialog.close(); review() }, 'file-pen-line'));
    if (encryptCopy) footer.append(textButton(t(['密码加密','Encrypt with password']), () => { dialog.close(); encryptCopy() }, 'lock'));
  }
  footer.append(button(t(['取消','Cancel']), () => dialog.close(), undefined, 'flat-button'));
  dialog.append(header, body, footer);
  const remove = () => dialog.remove();
  signal.addEventListener('abort', remove, {once:true});
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', remove); remove() }, {once:true});
  document.body.append(dialog);
  dialog.showModal();
  return dialog;
}

export function inspectBackgroundWord(app: Workbench, scope: Fields & {workspace?: string}, source: Info & {revision: number},
  content: Fields, signal: AbortSignal, page: 'properties' | 'history', open: (path: string) => Promise<void>) {
  return page === 'properties'
    ? openWordFileDetails(app, source, content, signal, page, undefined, undefined, {...optionalField('workspace', scope.workspace)})
    : openOfficeFileVersions(app, scope, source, signal, open, {format:'docx', preview:wordVersionPreview, page});
}
