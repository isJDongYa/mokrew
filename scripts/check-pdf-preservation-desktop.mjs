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
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const signed = 'comparison-30-certified-no-changes.pdf';
const source = 'pdf-47-viewport-physical-scale.pdf';
export const pdfPreservationFixtures = [signed,source];
const canvas = page=>`.pdf-stage[data-page="${page}"] canvas.pdf-page`;
const button = label=>`button[aria-label=${JSON.stringify(label)}]`;
const field = label=>`input[aria-label=${JSON.stringify(label)}]`;

export async function checkPdfPreservationDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project, resize, savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForForm } = context;
  const originalSigned = readFileSync(join(project,signed));
  const projection = async(view,page=1)=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view,page})).content;
  await resize(1560,960);
  await openOffice(signed,canvas(1));
  const editing = button('编辑')+'.document-mode';
  await until(()=>evaluate(`${ui(editing)}?.disabled===true`),'certification-restricted file stays readable and shows the edit restriction');
  const report=await projection('signatures');
  assert.ok(report.entries.some(entry=>entry.permission===1 && entry.integrity==='valid'));
  await hit('show the signature impact before optimization',button('检查清理影响'));
  const clean = '.pdf-clean-copy[open]';
  await until(()=>evaluate(`${ui(clean+' .pdf-clean-copy-signature-impact')}?.textContent.includes('完整重写会使现有签名失效')`),
    'clearly describe the original signature loss before a rewrite');
  assert.equal(await evaluate(`${ui(clean+' '+button('下载 PDF 副本'))}?.disabled`),true);
  await shot('checklist-pdf-signed-cleanup-impact');
  await hit('return to the unchanged signed PDF',clean+' '+button('关闭'));
  await valueOf('.document-reading-controls input[aria-label="页码"]','2');
  await until(()=>evaluate(`${ui(canvas(2))}?.width > 200 && Boolean(${ui('.document-reading-controls:not([hidden])')})`),
    'another page still renders in the ordinary reader');
  assert.deepEqual(readFileSync(join(project,signed)),originalSigned);
  await shot('checklist-pdf-certification-keeps-readable-canvas');
  await toggleMax(false);

  const name = 'desktop-checked-aes256-policy.pdf';
  const readerPassword = 'Synthetic-Policy-Reader';
  const ownerPassword = 'Synthetic-Policy-Owner';
  const sourceBytes = readFileSync(join(project,source));
  const authored = 'Checked encryption policy native text';
  await openOffice(source,canvas(1));
  await hit('edit native page text before protecting the copy',editing);
  await hit('show native PDF edit tools','.document-ribbon:not([hidden]) [role=tab][aria-label="编辑"]');
  await hit('add native text to the work copy','.document-ribbon '+button('添加文字'));
  await valueOf('.form-popover '+field('文字'),authored);
  await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
  await waitForForm();
  await hit('open the protection ribbon','.document-ribbon:not([hidden]) [role=tab][aria-label="保护"]');
  await hit('show the PDF protection choices',button('PDF 保护设置'));
  const settings = '.pdf-protection-dialog[open]';
  await until(()=>evaluate('Boolean('+ui(settings)+')'),'show the encryption form for the current native PDF');
  await valueOf(settings+' '+field('新打开密码（可选）'),readerPassword);
  await valueOf(settings+' '+field('新所有者密码'),ownerPassword);
  const selected = ['复制文本和图形','填写表单'];
  await evaluate(`(() => {
    const options=${ui(settings+' fieldset')}.querySelectorAll('input[type=checkbox]');
    for (const option of options) option.checked = ${JSON.stringify(selected)}.includes(option.getAttribute('aria-label'));
    ${ui(settings+' '+field('加密文档元数据'))}.checked=false;
    options[0].dispatchEvent(new Event('change',{bubbles:true}));
  })()`);
  const policy=await evaluate(`${ui(settings+' .pdf-protection-policy')}?.textContent`);
  for (const text of ['AES-256','打开需密码','元数据可读取',...selected]) assert.ok(policy.includes(text));
  assert.ok(!policy.includes('打印') && !policy.includes(readerPassword) && !policy.includes(ownerPassword));
  await shot('checklist-pdf-save-encryption-policy');
  const save = button('保存受保护副本');
  await hit('accept the reviewed encryption settings',settings+' '+save);
  const picker = '.path-picker[open]';
  await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-details input')+')'),'the independent save path can be entered');
  await valueOf(picker+' .path-picker-details input',name);
  await hit('write the protected native AST copy',picker+' '+save+':not(:disabled)');
  const unlock = '.pdf-unlock-dialog[open]';
  await until(()=>existsSync(join(project,name)) && evaluate('Boolean('+ui(unlock)+')'),'the saved PDF requests the selected user password');
  await valueOf(unlock+' '+field('打开密码'),readerPassword);
  await hit('unlock the protected copy from disk',unlock+' '+button('解锁'));
  const active = '.tab[data-active=true] .title[aria-label='+JSON.stringify(name)+']';
  await until(()=>evaluate(`Boolean(${ui(active)} && ${ui(canvas(1))})`),'the encrypted file reopens with its canvas');
  const security=await projection('security');
  assert.deepEqual([security.access.method,security.access.keyLengthBits,security.access.encryptMetadata,security.access.print,security.access.copy,security.access.form],
    ['AESV3',256,false,false,true,true]);
  assert.ok((await projection(undefined)).pages[0].textItems.some(item=>item.text===authored));
  assert.match(execFileSync('pdfinfo',['-upw',readerPassword,join(project,name)],{encoding:'utf8'}),/^Pages:\s+3$/m);
  assert.deepEqual(readFileSync(join(project,source)),sourceBytes);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,signed),join(savedChecklistSamples,signed));
    copyFileSync(join(project,name),join(savedChecklistSamples,name));
  }
  await shot('checklist-pdf-reviewed-aes256-reopened');
  passed('PDF-E274','PDF-E275','PDF-E276');
}
