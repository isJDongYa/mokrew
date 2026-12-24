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
import { editWorkbook } from './xlsx-edit-mode.mjs';
import { downloadedZip } from './document-check.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const original = 'xlsx-36-canal-intake-ledger.xlsx';
const strict = 'xlsx-36-strict-gate-ledger.xlsx';
const template = 'xlsx-36-survey-register.xltx';
const macro = 'xlsx-36-survey-register.xlsm';
const macroTemplate = 'xlsx-36-survey-register.xltm';
const negatives = 'xlsx-36-negative-opc.zip';
const zoom = '.worksheet-grid';
const modal = '.workbook-package-dialog[open]';
const body = modal + ' .workbook-package-records';
export const xlsxPackageFixtures = [original, strict, template, macro, macroTemplate, negatives];

export async function checkXlsxPackage(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, hit, click, valueOf, toggleMax,
    project, savedChecklistSamples, ui, pressEnter, passed, gridValue } = context;
  const source = join(project, original);
  const bytes = readFileSync(source);
  const includes = (selector, value) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(value) + ')'),
    'display ' + value);
  const fileMenu = () => hit('open workbook File ribbon', '.document-ribbon:not([hidden]) .office-file-menu');
  const edit = () => editWorkbook(context);
  const inspect = async kind => {
    await fileMenu();
    await hit('show workbook package inspector', '[role=menuitem][aria-label="检查工作簿封装"]');
    await includes(modal + ' .workbook-package-identity', kind);
  };
  const close = () => hit('close workbook package inspector', modal + ' button[aria-label="关闭"]');
  const switchTo = section => hit('workbook package view ' + section, modal + ' [data-workbook-package-section="' + section + '"]');
  const filter = async query => {
    await valueOf(modal + ' input[type=search]', query);
    await hit('filter package records', modal + ' button[aria-label="查找"]');
    await until(() => evaluate(ui(modal + ' [role=status]') + '?.textContent === ""'), 'loaded workbook package record');
  };

  await openOffice(original, zoom);
  await gridValue('Intake Ledger', 'A1', 'CANAL INTAKE INSPECTION');
  await gridValue('Intake Ledger', 'D9', '94');
  await shot('checklist-xlsx-36-intake-grid');
  await edit();
  await inspect('XLSX');
  await includes(modal + ' .workbook-package-main', 'records/workbook.xml');
  await includes(modal + ' .workbook-package-family', 'Transitional');
  await includes(body, 'Canal Intake Survey');
  await includes(body, 'docProps/thumbnail.png');
  await shot('checklist-xlsx-36-package-overview');
  await switchTo('parts');
  await filter('survey/archive-note.xml');
  await includes(body, 'survey/archive-note.xml');
  await includes(body, 'Default');
  await filter('xl/worksheets/sheet1.xml');
  await includes(body, 'Override');
  await shot('checklist-xlsx-36-part-override');
  await switchTo('relationships');
  await filter('../XL/Worksheets/%73HEET1.xml');
  await includes(body, 'records/workbook.xml');
  await includes(body, '../XL/Worksheets/%73HEET1.xml');
  await includes(body, 'xl/worksheets/sheet1.xml');
  await includes(body, 'Internal');
  await filter('rSurveyRemote');
  await includes(body, 'External');
  await includes(body, 'https://example.invalid/gauges/%41?station=NR%2D061#record-4');
  await filter('rSurveyUriDiagnostic');
  await includes(body, '外部 URI 无效');
  await filter('rSurveyThumbnail');
  await includes(body, '/metadata/thumbnail');
  await includes(body, 'docProps/thumbnail.png');
  await shot('checklist-xlsx-36-package-relationship');
  await switchTo('zip');
  await filter('xl/worksheets/sheet1.xml');
  for (const value of ['Deflate (8)', 'Stored (0)', '[0].piece', '[1].last.piece', '最后一段']) await includes(body, value);
  await shot('checklist-xlsx-36-physical-zip');
  await close();

  await gridValue('Intake Ledger', 'B5', '14');
  await pressEnter('.worksheet-formula > input:first-child', 'B5');
  await until(() => evaluate(ui('td.worksheet-active-cell') + '?.dataset.cell === "B5"'), 'select the real survey cell');
  await pressEnter('.worksheet-formula-input', '21');
  await gridValue('Intake Ledger', 'B5', '21');
  await gridValue('Intake Ledger', 'D9', '101');
  await saveDocument();
  const saved = unzipSync(readFileSync(source));
  const raw = unzipSync(bytes);
  for (const part of ['survey/archive-note.xml', 'survey/calibration.rpt', 'docProps/thumbnail.png', 'xl/worksheets/sheet2.xml']) {
    assert.deepEqual(saved[part], raw[part]);
  }
  assert.ok(saved['xl/worksheets/sheet1.xml']);
  await reopenSavedOffice(original, zoom);
  await gridValue('Intake Ledger', 'B5', '21');
  await gridValue('Intake Ledger', 'D9', '101');
  await shot('checklist-xlsx-36-reopened-grid');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(source, join(savedChecklistSamples, 'xlsx-36-edited-and-reopened.xlsx'));
  }
  await toggleMax(false);

  for (const [file, kind, family] of [[strict, 'XLSX', 'Strict'], [template, 'XLTX', 'Transitional'],
    [macro, 'XLSM', 'Transitional'], [macroTemplate, 'XLTM', 'Transitional']]) {
    await openOffice(file, zoom);
    await gridValue('Intake Ledger', 'A1', 'CANAL INTAKE INSPECTION');
    await edit();
    await inspect(kind);
    await includes(modal + ' .workbook-package-family', family);
    await shot('checklist-xlsx-36-' + (family === 'Strict' ? 'strict' : kind.toLowerCase()) + '-identity');
    await close();
    if (file === strict) {
      await fileMenu();
      await hit('save an unchanged workbook copy', '[role=menuitem][aria-label="另存为"]');
      const picker = 'dialog.path-picker[open]';
      const destination = 'xlsx-36-unchanged-desktop-copy.xlsx';
      const path = join(project, destination);
      await until(() => evaluate('Boolean(' + ui(picker + ' .path-picker-details input') + ')'), 'show save path and filename');
      await evaluate(`(() => {
        const target = ${ui(picker + ' .path-picker-details input')};
        target.value = ${JSON.stringify(destination)};
        target.dispatchEvent(new Event('input',{bubbles:true}));
      })()`);
      await hit('confirm the worksheet copy name', picker + ' .path-picker-accept:not(:disabled)');
      const copy = await until(() => downloadedZip(path), 'unchanged workbook copy reaches disk');
      assert.deepEqual(copy, readFileSync(join(project, strict)));
      if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, destination));
    }
    await toggleMax(false);
  }

  const errors = unzipSync(readFileSync(join(project, negatives)));
  const problems = [
    ['renamed-xls', '旧版 XLS 二进制'], ['renamed-xlsb', 'XLSB 二进制'],
    ['crc', 'OOXML ZIP checksum or length does not match for part xl/worksheets/sheet1.xml'],
    ['case-alias', 'Duplicate OPC part after URI normalization'], ['bad-percent', 'invalid percent encoding'],
    ['dot-path', 'Unsafe OPC part name'], ['missing-sheet', 'relationship target is missing'],
    ['part-size', 'OOXML part size limit exceeded'], ['reserved-rels-path', 'Invalid OPC relationship part name'],
    ['duplicate-relationship-id', 'Duplicate relationship Id rSurveyCore'], ['duplicate-default', 'Duplicate OPC Default'],
    ['duplicate-override', 'Duplicate OPC Override'],
  ];
  for (const [file] of problems) writeFileSync(join(project, 'xlsx-36-ui-' + file + '.xlsx'), errors[file + '.xlsx']);
  await evaluate(`(() => {
    const tree = ${ui('.file-list')};
    tree.dispatchEvent(new KeyboardEvent('keydown',{key:'F10',shiftKey:true,bubbles:true}));
  })()`);
  await hit('reload the workspace file tree', '[role=menuitem][aria-label="刷新"]');
  for (const [file, expected] of problems) {
    const rejected = 'xlsx-36-ui-' + file + '.xlsx';
    await hit('open damaged specimen ' + rejected, '.file-row[aria-label="' + rejected + '"]');
    await includes('#notice', expected);
    await shot('checklist-xlsx-36-diagnostic-' + file);
  }
  passed('XLSX-P001', 'XLSX-P002', 'XLSX-P003', 'XLSX-P004', 'XLSX-P005', 'XLSX-P006', 'XLSX-P007', 'XLSX-P008', 'XLSX-P009',
    'XLSX-P010', 'XLSX-P011', 'XLSX-P012', 'XLSX-P013', 'XLSX-P014', 'XLSX-P029', 'XLSX-P030', 'XLSX-P031', 'XLSX-P032', 'XLSX-P033', 'XLSX-P034', 'XLSX-P035', 'XLSX-P036', 'XLSX-P037', 'XLSX-P038', 'XLSX-P039', 'XLSX-P040',
    'XLSX-P041', 'XLSX-P042', 'XLSX-P043', 'XLSX-P044', 'XLSX-P054', 'XLSX-P055', 'XLSX-P056', 'XLSX-P057', 'XLSX-E031', 'XLSX-E319', 'XLSX-E322', 'XLSX-E324', 'XLSX-V008');
}
