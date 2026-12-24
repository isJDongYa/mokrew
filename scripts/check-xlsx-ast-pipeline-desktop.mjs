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
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const cases = [
  { name: 'xlsx-05-formula-references-and-errors.xlsx', family: 'transitional', workbook: 'xl/workbook.xml',
    input: ['Inputs', 'workbook:sheet:2', 'B4', 12, 32], output: ['Calculations', 'workbook:sheet:1', 'C4', 55, 75, 'SUM(Inputs!B4:B6)'] },
  { name: 'xlsx-36-strict-gate-ledger.xlsx', family: 'strict', workbook: 'records/workbook.xml',
    input: ['Intake Ledger', 'workbook:sheet:1', 'B5', 14, 19], output: ['Intake Ledger', 'workbook:sheet:1', 'D5', 32, 37, 'SUM(B5:C5)'],
    unchanged: 'xl/worksheets/sheet2.xml' },
];
export const xlsxAstPipelineFixtures = cases.map(item => item.name);
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const grid = '.worksheet-grid:not([hidden])';

export async function checkXlsxAstPipeline({ openOffice, activeDocument, reopenSavedOffice, saveDocument,
  gridValue, evaluate, until, hit, shot, toggleMax, resize, project, savedChecklistSamples, host, tree, passed }) {
  const module = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime', path)).href);
  const [{ openXlsxPackage }, { parseXlsxWorkbookAst }] = await Promise.all([module('parser/package.js'), module('parser/workbook.js')]);
  const report = {
    build: {
      commit: execFileSync('git', ['rev-parse', 'HEAD'], { encoding: 'utf8' }).trim(),
      treeLockSha256: hash(readFileSync(join(tree, 'tree-lock.json'))),
      argv: [process.execPath, ...process.argv.slice(1)],
      scenario: process.env.MOKREW_XLSX_SCENARIO,
    },
    cases: [],
  };
  const parse = (name, bytes) => parseXlsxWorkbookAst(openXlsxPackage(bytes).entries, name);
  const rawCell = (ast, sheetId, address) => ast.worksheets.get(sheetId).cells.find(cell => cell.reference === address);
  const dispatch = (method, parameters) => host.runtime.dispatch(method, parameters);
  async function snapshot(id, [ , sheetId, address ]) {
    const projection = await dispatch('document.preview', { id, view: 'xlsx-agent-ast',
      selector: { scope: 'cell', sheetId, cell: address } });
    assert.equal(projection.content.kind, 'xlsx.ast-selection');
    return projection.content.xlsx.cell;
  }
  async function verifyPaint([sheet, , address], expected) {
    await gridValue(sheet, address, String(expected));
    const selector = grid + ' td[data-cell=' + JSON.stringify(address) + ']';
    const bounds = await evaluate(`(() => {
      const cell = document.querySelector(${JSON.stringify(selector)});
      const rect = cell.getBoundingClientRect();
      return { text: cell.textContent.trim(), width: rect.width, height: rect.height };
    })()`);
    assert.equal(bounds.text, String(expected));
    assert.ok(bounds.width > 0 && bounds.height > 0);
    return bounds;
  }
  await resize(1660, 980);
  for (const item of cases) {
    const path = join(project, item.name);
    const originalBytes = readFileSync(path);
    const original = parse(item.name, originalBytes);
    const [, inputSheet, inputCell, oldValue, newValue] = item.input;
    const [, outputSheet, outputCell, oldTotal, newTotal, formula] = item.output;
    const initialInput = rawCell(original, inputSheet, inputCell);
    const initialOutput = rawCell(original, outputSheet, outputCell);
    assert.equal(original.source.family, item.family);
    assert.equal(original.source.workbookPart, item.workbook);
    assert.deepEqual([initialInput.content.value, initialOutput.content.value, initialOutput.formula.text], [oldValue, oldTotal, formula]);

    await openOffice(item.name, grid);
    const id = await activeDocument();
    await verifyPaint(item.input, oldValue);
    await verifyPaint(item.output, oldTotal);
    const before = { input: await snapshot(id, item.input), output: await snapshot(id, item.output) };
    assert.deepEqual([before.input.id, before.input.value, before.output.id, before.output.value],
      [initialInput.id, oldValue, initialOutput.id, oldTotal]);
    await hit('edit the native XLSX workbook', 'button.document-mode[aria-label="编辑"]');
    await until(async () => (await dispatch('document.status', { id })).mode === 'edit', 'XLSX edit mode');
    const { revision } = await dispatch('document.status', { id });
    const receipt = await dispatch('document.command', { id, revision, command: {
      kind: 'sheet.setTypedCell', sheetId: inputSheet, cell: inputCell, content: { kind: 'number', value: newValue },
    } });
    const edited = { input: await snapshot(id, item.input), output: await snapshot(id, item.output) };
    assert.deepEqual([edited.input.id, edited.input.value, edited.output.id, edited.output.value, edited.output.formula.text],
      [initialInput.id, newValue, initialOutput.id, newTotal, formula]);
    assert.deepEqual(readFileSync(path), originalBytes);
    const paint = { input: await verifyPaint(item.input, newValue), dependent: await verifyPaint(item.output, newTotal) };
    const tag = item.name.slice(0, 7);
    await shot(tag + '-ast-pipeline-edited');

    await saveDocument();
    const savedBytes = readFileSync(path);
    const saved = parse(item.name, savedBytes);
    const savedInput = rawCell(saved, inputSheet, inputCell);
    const savedOutput = rawCell(saved, outputSheet, outputCell);
    assert.deepEqual([savedInput.id, savedInput.content.value, savedOutput.id, savedOutput.content.value, savedOutput.formula.text],
      [edited.input.id, edited.input.value, edited.output.id, edited.output.value, edited.output.formula.text]);
    assert.equal(saved.source.family, item.family);
    assert.equal(saved.source.workbookPart, item.workbook);
    const entries = openXlsxPackage(savedBytes).entries;
    const oldEntries = openXlsxPackage(originalBytes).entries;
    const partPaths = [...new Set([...entries.keys(), ...oldEntries.keys()])];
    const changedParts = partPaths.filter(part => !entries.has(part) || !oldEntries.has(part)
      || !Buffer.from(entries.get(part)).equals(oldEntries.get(part)));
    assert.ok(changedParts.includes(original.worksheets.get(inputSheet).partPath));
    if (item.unchanged) assert.deepEqual(entries.get(item.unchanged), oldEntries.get(item.unchanged));

    await reopenSavedOffice(item.name, grid);
    const reopenedId = await activeDocument();
    assert.notEqual(reopenedId, id);
    const reopened = { input: await snapshot(reopenedId, item.input), output: await snapshot(reopenedId, item.output) };
    assert.deepEqual([reopened.input.id, reopened.input.value, reopened.output.id, reopened.output.value, reopened.output.formula.text],
      [edited.input.id, edited.input.value, edited.output.id, edited.output.value, edited.output.formula.text]);
    await verifyPaint(item.input, newValue);
    await verifyPaint(item.output, newTotal);
    await shot(tag + '-ast-pipeline-reopened');
    report.cases.push({
      fixture: '__echoink_document_fixtures__/xlsx/' + item.name, family: item.family, workbook: item.workbook,
      inputSha256: hash(originalBytes), parsed: { input: initialInput, dependent: initialOutput },
      editor: { before, after: edited, receipt }, renderer: { paint, screenshots: [tag + '-ast-pipeline-edited', tag + '-ast-pipeline-reopened'] },
      compiler: { changedParts, savedSha256: hash(savedBytes), unchangedWorksheet: item.unchanged },
      reopen: { initialSession: id, newSession: reopenedId, parser: { input: savedInput, dependent: savedOutput }, agentSelection: reopened },
    });
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, item.name), savedBytes);
    await toggleMax(false);
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'verification-stages.json'), JSON.stringify(report, null, 2) + '\n');
  }
  passed('XLSX-E501', 'XLSX-E502', 'XLSX-R401', 'XLSX-R402', 'XLSX-R403', 'XLSX-R408', 'XLSX-C022',
    'XLSX-C024', 'XLSX-C028', 'XLSX-V503', 'XLSX-V504', 'XLSX-V505', 'XLSX-V506', 'XLSX-V507');
}
