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
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const source = 'pdf-59-canal-print-range-and-paper.pdf';
const output = 'pdf-85-two-recipients-edited.pdf';
const sentence = 'Native certificate protection witness';
const passphrase = 'synthetic-only-85';
export const pdfCertificateFixtures = [source];

export async function checkPdfCertificateDesktop(context) {
  const { activeDocument, evaluate, hit, host, mediaFixture, openOffice, passed, project, resize,
    savedChecklistSamples, shot, ui, until, valueOf, waitForForm } = context;
  const materials = join(mediaFixture, '__echoink_document_fixtures__', 'pdf', 'certificate-85');
  for (const name of ['alina.crt','bruno.crt','alina.p12','bruno.p12','unrelated.p12']) copyFileSync(join(materials,name),join(project,name));
  const original = readFileSync(join(project,source));
  const button = label => `button[aria-label=${JSON.stringify(label)}]`;
  const picker = '.path-picker[open]';
  const settings = '.pdf-protection-dialog[open]';
  const unlock = '.pdf-certificate-unlock-dialog[open]';
  const pick = name => picker + ' .path-picker-row[data-path=' + JSON.stringify(join(project,name)) + ']';
  const canvas = '.pdf-stage[data-page="1"] canvas.pdf-page';
  const expected = '.tab[data-active=true] .title[aria-label=' + JSON.stringify(output) + ']';
  const chooseFile = '选择收件人身份（.p12 或 .pfx）';
  const choose = async name => {
    await hit('select the suite certificate file '+name, pick(name));
    await hit('confirm the chosen file', picker + ' ' + button('确认') + ':not(:disabled)');
  };
  const submitIdentity = async name => {
    await hit('open the recipient identity picker', unlock + ' ' + button(chooseFile));
    await choose(name);
    await valueOf(unlock+' input[aria-label="PKCS #12 密码"]', passphrase);
    await hit('attempt to open with the selected recipient identity', unlock + ' ' + button('解锁') + ':not(:disabled)');
  };
  await resize(1480,950);
  await openOffice(source,canvas);
  await hit('edit the native PDF source', 'button.document-mode[aria-label="编辑"]');
  await hit('open the native PDF editing ribbon', '.document-ribbon [role=tab][aria-label="编辑"]');
  await hit('add a native text witness', '.document-ribbon ' + button('添加文字'));
  await valueOf('.form-popover input[aria-label="文字"]',sentence);
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await hit('open the PDF protection ribbon', '.document-ribbon [role=tab][aria-label="保护"]');
  await hit('open encryption choices',button('PDF 保护设置'));
  const method = settings+' select[aria-label="保护方式"]';
  await until(()=>evaluate('Boolean('+ui(method)+')'),'the protection-method chooser loads');
  await valueOf(method,'certificate');
  await hit('choose multiple public recipient certificates',settings+' '+button('选择收件人证书…'));
  for (const name of ['alina.crt','bruno.crt']) {
    await until(()=>evaluate('Boolean('+ui(pick(name))+')'),'list the real public certificate '+name);
    await evaluate(`${ui(pick(name))}.dispatchEvent(new MouseEvent('click',{bubbles:true,ctrlKey:true}))`);
  }
  await hit('confirm both public certificates',picker+' '+button('确认')+':not(:disabled)');
  await until(()=>evaluate(`${ui(settings+' .pdf-recipient-certificate-field .muted')}?.textContent.includes('bruno.crt')`),'show both selected certificates');
  assert.match(await evaluate(`${ui(settings+' .pdf-protection-policy')}?.textContent`), /AES-256.*打开需收件人证书和私钥/u);
  await shot('checklist-pdf-certificate-protection-method');
  const save = button('保存受保护副本');
  await hit('show the encrypted copy file picker', settings+' '+save);
  await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-details input')+')'),'name the output PDF');
  await valueOf(picker+' .path-picker-details input',output);
  await hit('save the real CMS certificate-encrypted PDF', picker+' '+save+':not(:disabled)');
  await until(async()=>existsSync(join(project,output)) && await evaluate('Boolean('+ui(unlock)+')'),'saved PDF prompts for a recipient identity');
  const protectedBytes = readFileSync(join(project,output));
  assert.ok(protectedBytes.includes(Buffer.from('/Adobe.PubSec')) && protectedBytes.includes(Buffer.from('/adbe.pkcs7.s5')));
  assert.equal(protectedBytes.includes(Buffer.from(sentence)), false);
  await hit('cancel the recipient dialog before choosing an identity',unlock+' '+button('关闭'));
  await until(()=>evaluate('!'+ui(unlock)+' && !'+ui(expected)),'cancelled identity keeps the protected document closed');
  assert.deepEqual(readFileSync(join(project,output)),protectedBytes);
  await shot('pdf-open-cancel-certificate');
  await context.toggleMax(false);
  await hit('open the real encrypted copy from the file tree','.file-row[aria-label='+JSON.stringify(output)+']');
  await until(()=>evaluate('!!'+ui(unlock)),'request a fresh recipient identity after cancelling');
  await submitIdentity('unrelated.p12');
  await until(()=>evaluate(`${ui(unlock+' [role=status]')}?.textContent.includes('无法用此身份解锁')`),'wrong certificate leaves protected content closed');
  await submitIdentity('bruno.p12');
  await until(()=>evaluate(`Boolean(${ui(expected)} && ${ui(canvas)}) && !${ui(unlock)}`),'a selected recipient opens and renders the protected file');
  const id = await activeDocument();
  const security = (await host.runtime.dispatch('document.preview',{id,view:'security'})).content;
  assert.deepEqual([security.certificateEncrypted,security.access.method,security.access.keyLengthBits], [true,'AESV3',256]);
  const page = (await host.runtime.dispatch('document.preview',{id,page:1})).content.pages[0];
  assert.ok(page.textItems.some(item=>item.text===sentence));
  await shot('checklist-pdf-certificate-decrypted-native-preview');
  assert.deepEqual(readFileSync(join(project,source)),original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,output),join(savedChecklistSamples,output));
  }
  passed('PDF-E245');
}
