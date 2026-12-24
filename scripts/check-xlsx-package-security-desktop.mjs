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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';

const standard = 'xlsx-37-standard-intake-vault.xlsx';
const agile = 'xlsx-37-agile-intake-vault.xlsx';
const signed = 'xlsx-37-signed-intake-custody.xlsx';
const plain = 'xlsx-36-canal-intake-ledger.xlsx';
const secret = 'Canal-Intake-37-Only';
const createdSecret = 'New-Survey-Copy-37-Only';
const grid = '.worksheet-grid';
const unlockDialog = '.workbook-unlock-dialog[open]';
const protectDialog = '.workbook-protection-dialog[open]';
const workbookPackage = '.workbook-package-dialog[open]';
const packageRecords = workbookPackage + ' .workbook-package-records';
export const xlsxPackageSecurityFixtures = [standard, agile, signed, plain];

export async function checkXlsxPackageSecurity(context) {
  const { openOffice, saveDocument, evaluate, until, shot, hit, click, valueOf, toggleMax, project, savedChecklistSamples,
    ui, pressEnter, passed, gridValue, activeDocument, host } = context;
  const text = (selector,value) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(value) + ')'), 'show ' + value);
  const fileRow = name => '.file-row[aria-label=' + JSON.stringify(name) + ']';
  const edit = async () => {
    await hit('open workbook editor', '.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden]) .office-file-menu') + ')'),'editor ribbon loaded');
  };
  const fileMenu = () => hit('open workbook File menu', '.document-ribbon:not([hidden]) .office-file-menu');
  const officeMagic = filename => assert.equal(readFileSync(join(project,filename)).subarray(0,8).toString('hex'),'d0cf11e0a1b11ae1');

  async function unlock(password, failFirst = false) {
    const field = unlockDialog + ' input[aria-label="打开密码"]';
    const accept = unlockDialog + ' button[aria-label="解锁"]:not(:disabled)';
    await until(() => evaluate('Boolean(' + ui(field) + ')'),'display workbook password prompt');
    if (failFirst) {
      await valueOf(field,'incorrect-archive-password');
      await hit('submit the wrong example password and hold the dialog open',accept);
      await text(unlockDialog + ' [role=status]','密码不正确，请重试。');
      await shot('checklist-xlsx-37-workbook-password-retry');
    }
    await valueOf(field,password);
    await hit('unlock the Excel workbook',accept);
    await until(() => evaluate('!' + ui(unlockDialog)),'the workbook unlock prompt closes');
  }
  async function openProtected(filename, retry = false) {
    await hit('open password-protected workbook ' + filename,fileRow(filename));
    await unlock(secret,retry);
    await until(() => evaluate('Boolean(' + ui('.tab[data-active=true] button[aria-label=' + JSON.stringify(filename) + ']') + ' && ' + ui(grid) + ')'), 'real worksheet opens after unlocking');
    await toggleMax(true);
  }
  async function setB5(value) {
    await pressEnter('.worksheet-formula > input:first-child','B5');
    await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === "B5"'),'select the B5 input reading');
    await until(() => evaluate('Boolean(' + ui('.worksheet-formula-input:not([readonly]):not(:disabled)') + ')'),'worksheet formula entry is writable');
    await pressEnter('.worksheet-formula-input',String(value));
  }
  async function closeActive(filename) {
    const id = await activeDocument();
    const title = '.tab button.title[aria-label=' + JSON.stringify(filename) + ']';
    await toggleMax(false);
    await hit('close finished workbook tab',title + ' ~ .tab-close');
    await until(() => evaluate('!' + ui(title)),'close persisted workbook tab');
    await host.runtime.dispatch('document.discard',{ id });
  }
  async function inspectSignatures(expected) {
    await fileMenu();
    await hit('open workbook package metadata','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('show package signatures',workbookPackage + ' [data-workbook-package-section="signatures"]');
    await text(packageRecords + ' .workbook-signature-status',expected);
  }
  const closeInspector = () => hit('close the workbook package inspector',workbookPackage + ' button[aria-label="关闭"]');

  for (const [filename,label] of [[standard,'standard'],[agile,'agile']]) {
    await openProtected(filename,label === 'standard');
    await gridValue('Intake Ledger','A1','CANAL INTAKE INSPECTION');
    await gridValue('Intake Ledger','B5','14');
    await edit();
    await setB5(39);
    try { await gridValue('Intake Ledger','B5','39'); }
    catch (error) {
      console.log('formula edit state', await evaluate(`({ notice:${ui('#notice')}?.textContent, cell:${ui('td[data-cell="B5"]')}?.textContent, formula:${ui('.worksheet-formula-input')}?.value })`));
      throw error;
    }
    await gridValue('Intake Ledger','D9','119');
    await saveDocument();
    officeMagic(filename);
    await closeActive(filename);
    await openProtected(filename);
    await gridValue('Intake Ledger','B5','39');
    await gridValue('Intake Ledger','D9','119');
    await shot('checklist-xlsx-37-' + label + '-protected-reopened');
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(join(project,filename),join(savedChecklistSamples,'xlsx-37-' + label + '-protected-reopened.xlsx'));
    }
    await toggleMax(false);
  }
  await openOffice(plain,grid);
  await gridValue('Intake Ledger','B5','14');
  const original = readFileSync(join(project,plain));
  await edit();
  await fileMenu();
  await hit('protect a copy of the active spreadsheet','[role=menuitem][aria-label="保护工作簿副本"]');
  const newPassword = protectDialog + ' input[aria-label="新打开密码"]';
  await until(() => evaluate('Boolean(' + ui(newPassword) + ')'),'show the new workbook open password controls');
  await valueOf(newPassword,createdSecret);
  await valueOf(protectDialog + ' input[aria-label="重复打开密码"]',createdSecret);
  await hit('set the workbook copy opening password',protectDialog + ' button[aria-label="保存受保护副本"]');
  await hit('select the protected copy location','dialog.path-picker[open] .path-picker-accept:not(:disabled)');
  await unlock(createdSecret);
  await gridValue('Intake Ledger','A1','CANAL INTAKE INSPECTION');
  const protectedCopy = plain.replace(/\.xlsx$/u,'-protected.xlsx');
  officeMagic(protectedCopy);
  assert.deepEqual(readFileSync(join(project,plain)),original);
  await shot('checklist-xlsx-37-protected-copy');
  if (savedChecklistSamples) copyFileSync(join(project,protectedCopy),join(savedChecklistSamples,'xlsx-37-new-protected-copy.xlsx'));
  await toggleMax(false);
  passed('XLSX-P027','XLSX-E293','XLSX-V023');

  await openOffice(signed,grid);
  await gridValue('Intake Ledger','B5','14');
  const signedBytes = readFileSync(join(project,signed));
  await edit();
  await inspectSignatures('签名完整性通过');
  for (const target of ['_xmlsignatures/origin.sigs','2026-02-03T17:42:19-08:00','xl/worksheets/sheet1.xml',
    'xl/_rels/workbook.xml.rels','RelationshipTransform','R0030759c45384faa','/relationships/styles',
    '摘要匹配','证书信任未验证','证书无法解析，已保留源数据']) await text(packageRecords,target);
  await shot('checklist-xlsx-37-signature-valid');
  await closeInspector();
  await setB5(99);
  await text('#notice','digitally signed');
  await gridValue('Intake Ledger','B5','14');
  assert.deepEqual(readFileSync(join(project,signed)),signedBytes);
  await shot('checklist-xlsx-37-signed-read-only');
  await toggleMax(false);

  const tampered = 'xlsx-37-ui-tampered-relation.xlsx';
  const archive = unzipSync(signedBytes);
  const relationships = 'xl/_rels/workbook.xml.rels';
  archive[relationships] = Buffer.from(Buffer.from(archive[relationships]).toString().replace('Target="/xl/styles.xml"','Target="styles.xml"'));
  writeFileSync(join(project,tampered),zipSync(archive));
  await evaluate(`(() => ${ui('.file-list')}.dispatchEvent(new KeyboardEvent('keydown',{key:'F10',shiftKey:true,bubbles:true})))()`);
  await hit('refresh tree to load the changed signature specimen','[role=menuitem][aria-label="刷新"]');
  await openOffice(tampered,grid);
  await gridValue('Intake Ledger','B5','14');
  await edit();
  await inspectSignatures('签名完整性失败');
  await text(packageRecords,'摘要不匹配');
  await shot('checklist-xlsx-37-signature-relation-mismatch');
  await closeInspector();
  await toggleMax(false);
  passed('XLSX-P026','XLSX-P045','XLSX-P046','XLSX-P047','XLSX-P048','XLSX-P049','XLSX-P050','XLSX-P051','XLSX-P058');
}
