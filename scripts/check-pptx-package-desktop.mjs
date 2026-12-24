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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const plain = 'pptx-36-dispatch-package.pptx';
const strict = 'pptx-37-strict-channel-survey.pptx';
const pieces = 'pptx-38-interleaved-dispatch.pptx';
const legacy = 'comparison-38-legacy-labelled.ppt';
const badSchema = 'comparison-38-schema-invalid.pptx';
const signed = 'pptx-39-signed-dispatch-register.pptx';
const standard = 'comparison-39-standard-dispatch-vault.pptx';
const agile = 'comparison-39-agile-dispatch-vault.pptx';
const variants = ['potx', 'potm', 'ppsx', 'ppsm', 'pptm'];
const main = 'package/dispatch.xml';
const source = 'package/hall/inspection.xml';
const image = 'ppt/media/DECK%20detail.png';
const firstTitle = 'Dock transfer inspection';
const revisedTitle = 'Dock transfer inspection verified';
const strictTitle = 'Strict channel survey';
const unlock = '.presentation-unlock-dialog[open]';
const panel = '.presentation-package-dialog[open]';
const records = panel + ' .workbook-package-records';
const schema = '.presentation-schema-dialog[open]';
const surface = '.slide-surface[data-document-page="1"]';
const password = 'Fictitious-Dispatch-39';
const scopedEdit = '.document-ribbon:not([hidden])';

export const pptxPackageFixtures = [plain, strict, pieces, legacy, badSchema, signed, standard, agile,
  ...variants.map(extension => 'comparison-38-identity.' + extension)];

export async function checkPptxPackageDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
    click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, ui, waitForForm, readable } = context;
  const row = name => '.file-row[aria-label=' + JSON.stringify(name) + ']';
  const text = (selector, phrase) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(phrase) + ')'),
    'render ' + phrase);
  const photo = () => until(() => evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(surface + ' img')
    + ')).some(image => image.naturalWidth > 0 && image.getBoundingClientRect().width > 0)'), 'draw the original PNG in the slide');
  const edit = async () => {
    if (!(await evaluate('Boolean(' + ui(scopedEdit) + ')'))) await hit('open the presentation editing tools', '.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui(scopedEdit + ' .office-file-menu') + ')'), 'render the presentation file menu');
  };
  const fileMenu = () => hit('open the presentation File menu', scopedEdit + ' .office-file-menu');
  const closePanel = () => hit('close the presentation package inspector', panel + ' button[aria-label="关闭"]');
  const viewPackage = async section => {
    await fileMenu();
    await hit('open the presentation package inspector', '[role=menuitem][aria-label="检查演示文稿封装"]');
    await hit('open the package ' + section + ' tab', panel + ' [data-presentation-package-section=' + JSON.stringify(section) + ']');
  };
  const filter = async query => {
    await valueOf(panel + ' input[type=search]', query);
    await hit('filter package records by ' + query, panel + ' button[aria-label="查找"]');
  };
  const choosePart = async path => {
    await until(() => evaluate(ui(panel + ' select[aria-label="XML 部件"]') + '?.options.length > 0'), 'list presentation XML parts');
    await valueOf(panel + ' select[aria-label="XML 部件"]', path);
  };
  const inspectSchema = async (family, invalid = 0) => {
    await fileMenu();
    await hit('run the presentation XML schema validator', '[role=menuitem][aria-label="验证 XML 模式"]');
    await text(schema + ' [role=status]', family + ' · 已检查 19 个 XML 部件');
    await text(schema + ' [role=status]', invalid ? invalid + ' 个部件有错误' : '模式验证通过');
  };
  const closeSchema = () => hit('close the presentation schema dialog', schema + ' button[aria-label="关闭"]');
  const replaceText = async (from, to) => {
    await edit();
    await hit('select the presentation Home tools', scopedEdit + ' [role=tab][aria-label="开始"]');
    await hit('open native text replacement', scopedEdit + ' button[aria-label="替换文字"]');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      const [search, replacement] = form.querySelectorAll('input');
      search.value = ${JSON.stringify(from)};
      replacement.value = ${JSON.stringify(to)};
      form.requestSubmit();
    })()`);
    await waitForForm();
    await text(surface, to);
  };
  const saved = (name, evidence = name) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, evidence));
  };
  const closeDocument = async name => {
    const id = await activeDocument();
    await toggleMax(false);
    const title = '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
    await hit('close the saved presentation', title + ' ~ .tab-close');
    await until(() => evaluate('!' + ui(title)), 'remove the saved presentation tab');
    await host.runtime.dispatch('document.discard', { id });
  };
  const openPassword = async (secret, wrong = false) => {
    const entry = unlock + ' input[aria-label="打开密码"]';
    const submit = unlock + ' button[aria-label="解锁"]:not(:disabled)';
    await until(() => evaluate('Boolean(' + ui(entry) + ')'), 'show the presentation unlock dialog');
    if (wrong) {
      await valueOf(entry, 'wrong local test password');
      await hit('submit an incorrect sample password', submit);
      await text(unlock + ' [role=status]', '密码不正确，请重试。');
      await shot('checklist-pptx-39-password-retry');
    }
    await valueOf(entry, secret);
    await hit('unlock the sample presentation', submit);
    await until(() => evaluate('!' + ui(unlock)), 'unlock the presentation without a password error');
  };
  const openEncrypted = async (name, retry = false) => {
    await hit('open encrypted presentation ' + name, row(name));
    await openPassword(password, retry);
    await until(() => evaluate('Boolean(' + ui('.tab[data-active=true] button[aria-label=' + JSON.stringify(name) + ']')
      + ' && ' + ui(surface) + ')'), 'render the unlocked presentation');
    await toggleMax(true);
  };
  const isOfficeContainer = name => assert.equal(readFileSync(join(project, name)).subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1');

  await resize(1540, 960);
  await openOffice(plain, surface);
  await text(surface, firstTitle);
  await text(surface, 'Readings reviewed at the east dispatch desk.');
  await photo();
  assert.ok(!(await evaluate(ui(surface) + '.textContent.includes("FUTURE DECK LABEL")')));
  assert.ok(!(await evaluate(ui(surface) + '.textContent.includes("LATER SUPPORTED OPTION")')));
  assert.ok(!(await evaluate(ui(surface) + '.textContent.includes("INACTIVE FALLBACK")')));
  await valueOf('.slide-picker', '2');
  await text('.slide-surface[data-document-page="2"]', 'Dispatch receipt ready');
  await shot('checklist-pptx-36-mce-fallback');
  await valueOf('.slide-picker', '1');
  await edit();
  await viewPackage('overview');
  for (const value of [main, 'pptx', 'transitional', 'docProps/transfer-thumbnail.png', firstTitle]) await text(records, value);
  for (const [field,value] of Object.entries({ thumbnailCount:'1', thumbnailType:'image/png', thumbnailProblems:'0',
    thumbnailPolicy:'保留原图，可能与当前封面不同', thumbnailRefreshed:'否', coverReplaced:'否' })) {
    await text(records+' [data-package-field='+field+']',value);
  }
  await shot('checklist-pptx-36-thumbnail-policy');
  await hit('open package parts', panel + ' [data-presentation-package-section="parts"]');
  await filter(image);
  await text(records, 'image/png');
  await hit('open package relationships', panel + ' [data-presentation-package-section="relationships"]');
  await filter('invalidExampleUri');
  await text(records, '外部关系的 URI 无效');
  await text(records, 'https://example.com/a%Q0');
  await filter('../../ppt/media/Deck%20detail.png');
  await text(records, image);
  await hit('open markup compatibility', panel + ' [data-presentation-package-section="compatibility"]');
  await choosePart(source);
  for (const value of ['mc:Ignorable', 'mc:ProcessContent', 'mc:PreserveElements', 'mc:PreserveAttributes',
    'q:receipt', 'q:ignore', 'q:retired', 'choice 2', 'x:unknown', 'x:stamp']) await text(records, value);
  await shot('checklist-pptx-36-package-compatibility');
  await closePanel();
  await inspectSchema('Transitional', 1);
  await text(schema + ' .word-schema-issues', 'invalidExampleUri');
  await text(schema + ' .word-schema-issues', 'https://example.com/a%Q0');
  await shot('checklist-pptx-36-transitional-xsd');
  await closeSchema();
  const prior = unzipSync(readFileSync(join(project, plain)));
  await replaceText(firstTitle, revisedTitle);
  await saveDocument();
  await reopenSavedOffice(plain, surface);
  await text(surface, revisedTitle);
  await photo();
  await shot('checklist-pptx-36-native-mce-save');
  const written = unzipSync(readFileSync(join(project, plain)));
  assert.deepEqual(Object.keys(written).sort(), Object.keys(prior).sort());
  assert.ok(prior['docProps/transfer-thumbnail.png']);
  assert.deepEqual(written['docProps/transfer-thumbnail.png'],prior['docProps/transfer-thumbnail.png']);
  assert.deepEqual(Object.keys(prior).filter(path => !Buffer.from(written[path]).equals(Buffer.from(prior[path]))), [source]);
  assert.match(Buffer.from(written[source]).toString(), /FUTURE DECK LABEL/u);
  assert.match(Buffer.from(written[source]).toString(), /INACTIVE FALLBACK/u);
  assert.match(Buffer.from(written[source]).toString(), /<q:payload[^>]*><q:value>FR-91<\/q:value>/u);
  saved(plain, 'pptx-36-desktop-reopened.pptx');
  await toggleMax(false);
  passed('PPTX-P002','PPTX-P005','PPTX-P006','PPTX-P007','PPTX-P008','PPTX-P009','PPTX-P013','PPTX-P015','PPTX-P016',
    'PPTX-P017','PPTX-P019','PPTX-P020','PPTX-P021','PPTX-P022','PPTX-P023','PPTX-P024','PPTX-P025','PPTX-P027','PPTX-P034',
    'PPTX-P036','PPTX-P037','PPTX-P038','PPTX-P045','PPTX-P053','PPTX-P054','PPTX-P055','PPTX-P057','PPTX-P058',
    'PPTX-P060','PPTX-P061','PPTX-P063','PPTX-P064','PPTX-P065','PPTX-V006');

  await openOffice(strict, surface);
  await text(surface, strictTitle);
  await photo();
  await replaceText(strictTitle, strictTitle + ' verified');
  await saveDocument();
  await reopenSavedOffice(strict, surface);
  await text(surface, strictTitle + ' verified');
  await photo();
  await edit();
  await inspectSchema('Strict');
  await shot('checklist-pptx-37-strict-reopened-xsd');
  await closeSchema();
  saved(strict, 'pptx-37-desktop-reopened.pptx');
  await toggleMax(false);
  await openOffice(badSchema, surface);
  await text(surface, firstTitle);
  await edit();
  await inspectSchema('Transitional', 2);
  await text(schema + ' .word-schema-issues', source);
  await text(schema + ' .word-schema-issues', 'not-a-native-preset');
  await shot('checklist-pptx-38-schema-invalid-native-source');
  await closeSchema();
  await readable('return to the presentation reader');
  await toggleMax(false);
  passed('PPTX-P014','PPTX-V005');

  await openOffice(pieces, surface);
  await text(surface, firstTitle);
  await photo();
  await edit();
  await viewPackage('zip');
  await filter('.piece');
  await text(records, source + '/[0].piece');
  await text(records, source + '/[1].last.piece');
  await shot('checklist-pptx-38-zip-source-pieces');
  await closePanel();
  await replaceText(firstTitle, revisedTitle);
  await saveDocument();
  await reopenSavedOffice(pieces, surface);
  await text(surface, revisedTitle);
  await photo();
  const physical = unzipSync(readFileSync(join(project, pieces)));
  assert.ok(physical[source] && !Object.keys(physical).some(path => path.endsWith('.piece')));
  saved(pieces, 'pptx-38-desktop-reopened.pptx');
  await toggleMax(false);
  passed('PPTX-P039','PPTX-P041','PPTX-P042','PPTX-P056');

  for (const extension of variants) {
    const filename = 'comparison-38-identity.' + extension;
    await openOffice(filename, surface);
    await text(surface, 'Embedded artwork and links');
    await photo();
    await replaceText('Embedded artwork and links', 'PowerPoint package identity verified');
    await saveDocument();
    await reopenSavedOffice(filename, surface);
    await text(surface, 'PowerPoint package identity verified');
    await edit();
    await viewPackage('overview');
    await until(() => evaluate(ui(records + ' [data-package-field=identity]') + '?.textContent === ' + JSON.stringify(extension)),
      'read the actual ' + extension + ' container identity');
    if (extension === 'potx') await shot('checklist-pptx-38-powerpoint-template');
    await closePanel();
    await toggleMax(false);
  }
  await hit('diagnose an actual legacy PPT package', row(legacy));
  await text('#notice', '旧版 PowerPoint 二进制格式');
  passed('PPTX-P003','PPTX-P004');

  await openOffice(signed, surface);
  await text(surface, firstTitle);
  await photo();
  const original = readFileSync(join(project, signed));
  await edit();
  await viewPackage('signatures');
  for (const label of ['完整性通过，证书未验证', '_xmlsignatures/origin.sigs', '2026-03-18T09:43:21+08:00',
    source, 'RelationshipTransform', 'Re29f6fb19e4d431a', '/relationships/theme', '摘要一致', 'Fictitious Test Transfer Desk'])
    await text(records, label);
  await shot('checklist-pptx-39-signature-coverage');
  await closePanel();
  await click('.office-quick-actions button[aria-label="保存"]');
  await reopenSavedOffice(signed, surface);
  await text(surface, firstTitle);
  await photo();
  assert.deepEqual(readFileSync(join(project, signed)), original);
  saved(signed, 'pptx-39-desktop-unchanged.pptx');
  await toggleMax(false);
  passed('PPTX-P028','PPTX-P046','PPTX-P047','PPTX-P048','PPTX-P049','PPTX-P050','PPTX-P051','PPTX-P052','PPTX-P059','PPTX-V008');

  for (const name of [standard, agile]) {
    const beforeUnlock = readFileSync(join(project, name));
    await hit('open encrypted test copy', row(name));
    const cancel = unlock + ' button[aria-label="关闭"]';
    await until(() => evaluate('Boolean(' + ui(cancel) + ')'), 'allow cancelling encrypted open');
    await hit('cancel the open-password prompt', cancel);
    await until(() => evaluate('!' + ui(unlock)), 'dismiss encrypted open');
    assert.deepEqual(readFileSync(join(project, name)), beforeUnlock);
    await openEncrypted(name, true);
    await text(surface, firstTitle);
    await photo();
    await replaceText(firstTitle, revisedTitle);
    await saveDocument();
    isOfficeContainer(name);
    await closeDocument(name);
    await openEncrypted(name);
    await text(surface, revisedTitle);
    await photo();
    await shot('checklist-pptx-39-' + (name === standard ? 'standard' : 'agile') + '-reopened');
    saved(name, name.replace('.pptx', '-desktop-reopened.pptx'));
    await toggleMax(false);
  }
  passed('PPTX-P029', 'PPTX-V020');

  await openOffice(plain, surface);
  await edit();
  const beforeProtection = readFileSync(join(project, plain));
  await fileMenu();
  await hit('create a protected presentation copy', '[role=menuitem][aria-label="保护演示文稿副本"]');
  const protect = '.presentation-protection-dialog[open]';
  const newPassword = 'Fictitious-Dispatch-Copy-39';
  for(const [password,repeat,focus] of [['','','新打开密码'],[newPassword,'different','重复打开密码']]){
    await valueOf(protect+' input[aria-label="新打开密码"]',password);
    await valueOf(protect+' input[aria-label="重复打开密码"]',repeat);
    await hit('reject empty and mismatched credentials',protect+' button[aria-label="保存受保护副本"]');
    await text(protect,'请填写相同的两次密码');
    assert.equal(await evaluate('document.activeElement.getAttribute("aria-label")'),focus);
    assert.equal(await evaluate('!!document.querySelector("dialog.path-picker[open]")'),false);
    assert.deepEqual(readFileSync(join(project,plain)),beforeProtection);
  }
  await valueOf(protect + ' input[aria-label="新打开密码"]', newPassword);
  await valueOf(protect + ' input[aria-label="重复打开密码"]', newPassword);
  await hit('set the native copy opening password', protect + ' button[aria-label="保存受保护副本"]');
  await hit('choose the protected presentation path', 'dialog.path-picker[open] .path-picker-accept:not(:disabled)');
  await openPassword(newPassword);
  await text(surface, revisedTitle);
  await photo();
  const copy = plain.replace('.pptx', '-protected.pptx');
  isOfficeContainer(copy);
  assert.deepEqual(readFileSync(join(project, plain)), beforeProtection);
  await shot('checklist-pptx-39-new-protected-copy');
  saved(copy, 'pptx-39-new-protected-copy.pptx');
  await toggleMax(false);
  passed('PPTX-E335');
}
