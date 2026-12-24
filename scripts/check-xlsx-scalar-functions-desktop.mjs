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
import { activationCell, caseId, expectedCaseFormula, matchScalarValue, scalarCell, scalarFormulaCases,
  scalarFormulaFixtures as xlsxFormulaFixtures } from './xlsx-scalar-standard-cases.mjs';

export { xlsxFormulaFixtures };

export async function checkXlsxFormulas({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, hit,
  resize, toggleMax, pressEnter, project, savedChecklistSamples, passed, ui }, suite = {}) {
  const [name] = suite.fixtures ?? xlsxFormulaFixtures;
  const cases = suite.cases ?? scalarFormulaCases;
  const firstDisplay = String(cases[0][2]);
  const code = name.split('-').slice(0, 2).join('-');
  const grid = '.worksheet-grid';
  const nameBox = '.worksheet-formula > input:first-child';
  const formulaBar = '.worksheet-formula-input';
  const td = reference => grid + ' td[data-cell=' + JSON.stringify(reference) + ']';
  const nativeSource = join(project, name);

  async function select(reference) {
    await pressEnter(nameBox, reference);
    await until(() => evaluate('Boolean(' + ui(td(reference) + '.worksheet-active-cell') + ')'), 'spreadsheet selects ' + reference);
  }

  async function verifyFirstFormula() {
    await select(scalarCell(0));
    const expected = '=' + expectedCaseFormula(cases[0][1]);
    await until(() => evaluate(ui(formulaBar) + '?.value === ' + JSON.stringify(expected)),
      'display the selected cell’s saved formula in the formula bar');
  }

  async function verifyRendered() {
    let index = 0;
    while (index < cases.length) {
      const reference = scalarCell(index);
      await select(reference);
      const rendered = new Map(await evaluate('Array.from(document.querySelectorAll('
        + JSON.stringify(grid + ' td[data-cell^="D"]') + '), cell => [cell.dataset.cell, cell.innerText.trim()])'));
      assert.ok(rendered.has(reference), 'virtual grid renders selected data');
      while (index < cases.length && rendered.has(scalarCell(index))) {
        const [, formula, expected] = cases[index];
        const displayed = rendered.get(scalarCell(index));
        const value = typeof expected === 'number' || typeof expected === 'object' ? Number(displayed)
          : typeof expected === 'boolean' ? displayed === 'TRUE' ? true : displayed === 'FALSE' ? false : displayed : displayed;
        assert.ok(displayed !== '' && matchScalarValue(value, expected),
          scalarCell(index) + ' ' + formula + ' rendered ' + JSON.stringify(displayed) + ' expected ' + JSON.stringify(expected));
        index++;
      }
    }
  }

  await resize(1760, 1050);
  await openOffice(name, grid);
  await until(() => evaluate(ui(td(scalarCell(0))) + '?.innerText.trim() === "Pending"'), 'read the authored formula caches');
  await hit('edit the workbook inputs', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'display the editable spreadsheet formula bar');
  await select(activationCell);
  await pressEnter(formulaBar, '1');
  await until(() => evaluate(ui(td(activationCell)) + '?.innerText.trim() === "1"'), 'apply the native input before recalculation');
  if (!suite.explicitRecalc) {
    await until(() => evaluate(ui(td(scalarCell(0))) + '?.innerText.trim() === ' + JSON.stringify(firstDisplay)), 'automatic native recalculation updates the result grid');
  }
  await hit('open the formula ribbon', '.document-ribbon [role=tab][aria-label="公式"]');
  await hit('recalculate the workbook natively', '.document-ribbon button[aria-label="计算工作簿"]');
  try {
    await until(() => evaluate(ui(td(scalarCell(0))) + '?.innerText.trim() === ' + JSON.stringify(firstDisplay)), 'render recalculated cells in edit mode');
  } catch (error) {
    const diagnostics = await evaluate('({ notice: document.querySelector("#notice")?.innerText,'
      + ' values: Array.from(document.querySelectorAll("td[data-cell]")).filter(cell => ["D5","E2","J5","J6","J7"].includes(cell.dataset.cell))'
      + '.map(cell => [cell.dataset.cell, cell.innerText.trim()]) })');
    throw new Error('Spreadsheet recalculation did not paint expected results ' + JSON.stringify(diagnostics), { cause: error });
  }
  await verifyFirstFormula();
  await shot(code + '-standard-formula-recalculation');
  await verifyRendered();
  await suite.verifyArrayCells?.({ select, evaluate, ui, td, shot });
  await saveDocument();
  const bytes = readFileSync(nativeSource);
  const worksheet = Buffer.from(unzipSync(bytes)['xl/worksheets/sheet1.xml']).toString();
  assert.ok((worksheet.match(/<x:f(?:[ >])/gu) ?? []).length >= cases.length);
  assert.doesNotMatch(worksheet, /<x:v>Pending<\/x:v>/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(nativeSource, join(savedChecklistSamples, name));
  }
  await reopenSavedOffice(name, grid);
  await verifyRendered();
  await suite.verifyArrayCells?.({ select, evaluate, ui, td, shot });
  await verifyFirstFormula();
  await shot(code + '-standard-formulas-reopened');
  await toggleMax(false);
  await resize(1280, 900);
  passed(...new Set(cases.map(([clause]) => caseId(clause))));
}
