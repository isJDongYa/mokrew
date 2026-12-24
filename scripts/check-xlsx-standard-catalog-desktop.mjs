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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { standardFormulaRows, xlsxCoordinateExampleFixture, xlsxCoordinateExamples,
  xlsxStandardExampleFixture } from './xlsx-standard-example-workbook.mjs';
import { engineeringRows, xlsxEngineeringSheets } from './xlsx-engineering-cases.mjs';
import { probabilityRows, xlsxProbabilitySheets } from './xlsx-probability-cases.mjs';
import { financeRows, xlsxFinanceSheets } from './xlsx-finance-cases.mjs';
import { securitiesFixture, securityRows, xlsxSecuritiesSheets } from './xlsx-securities-cases.mjs';
import { databaseRows, xlsxDatabaseSheets } from './xlsx-database-cases.mjs';
import { lookupRows, xlsxLookupSheets } from './xlsx-lookup-cases.mjs';

const examples = [
  { name: 'Inputs', column: 'K', groups: [...standardFormulaRows].map(([clause, cases]) =>
    ['V' + String(clause + 28).padStart(3, '0'), cases]) },
];
const families = [
  ['xlsx-16-engineering-conversions.xlsx', xlsxEngineeringSheets, engineeringRows],
  ['xlsx-17-probability-distributions.xlsx', xlsxProbabilitySheets, probabilityRows],
  ['xlsx-18-financial-schedules.xlsx', xlsxFinanceSheets, financeRows],
  [securitiesFixture, xlsxSecuritiesSheets, securityRows],
  ['xlsx-20-database-functions.xlsx', xlsxDatabaseSheets, databaseRows],
  ['xlsx-21-lookup-and-reference.xlsx', xlsxLookupSheets, lookupRows],
];
const statistics = [
  ['xlsx-12-criteria-and-products.xlsx', [
    groupedRows('Averages', 'G', [['V048', 2, 2]]),
    groupedRows('Thresholds', 'G', [['V335', 8, 4]]),
    groupedRows('Quotas', 'G', [['V084', 2, 4]]),
    groupedRows('Range checks', 'G', [['V335', 2, 1], ['V084', 4, 1], ['V048', 5, 1], ['V337', 8, 4],
      ['V335', 12, 2], ['V337', 15, 5]]),
  ]],
  ['xlsx-13-typed-statistics-and-pairs.xlsx', [
    groupedRows('Statistics', 'D', [['V047', 2, 5], ['V117', 7, 2], ['V163', 9, 2],
      ['V328', 17, 1], ['V330', 18, 1], ['V367', 19, 1], ['V369', 20, 1],
      ['V328', 21, 1], ['V330', 22, 1], ['V367', 23, 1], ['V369', 24, 1], ['V163', 25, 1]]),
    groupedRows('Pairs', 'D', [['V340', 4, 2], ['V341', 6, 5]]),
  ]],
  ['xlsx-14-order-statistics.xlsx', [groupedRows('Distribution review', 'C', [
    ['V217', 5, 2], ['V323', 7, 2], ['V276', 9, 2], ['V277', 11, 2], ['V292', 13, 1], ['V297', 14, 4],
  ])]],
  ['xlsx-15-distribution-and-regression.xlsx', [groupedRows('Statistics', 'D', [
    ['V045', 5, 2], ['V077', 7, 1], ['V091', 8, 1], ['V150', 9, 2], ['V154', 13, 1],
    ['V198', 14, 1], ['V216', 15, 2], ['V247', 17, 3], ['V275', 20, 1], ['V311', 21, 1],
    ['V320', 22, 1], ['V322', 23, 1], ['V326', 24, 1], ['V331', 25, 1], ['V358', 26, 2],
  ])]],
];
const coordinates = [{ name: 'Q1 data', column: 'D', groups: xlsxCoordinateExamples.map(([id, address, formula]) =>
  [id, [{ row: Number(address.slice(1)), formula }]]) }];
export const xlsxStandardExampleFixtures = [xlsxStandardExampleFixture];
export const xlsxStandardFamilyFixtures = families.map(([filename]) => filename);
export const xlsxStandardStatisticsFixtures = statistics.map(([filename]) => filename);
export const xlsxCoordinateFormulaFixtures = [xlsxCoordinateExampleFixture];

const grid = '.worksheet-grid';
const nameBox = '.worksheet-formula > input:first-child';
const formulaBar = '.worksheet-formula-input';
const cellSelector = address => `${grid} td[data-cell="${address}"]`;

export async function checkXlsxStandardExamples(context) {
  await checkWorkbook(context, xlsxStandardExampleFixture, examples);
}

export async function checkXlsxStandardFamilies(context) {
  for (const [filename, sheets, rowEntries] of families) {
    await checkWorkbook(context, filename, sheets.map(([name, groups]) => ({
      name, column: 'C', groups: rowEntries(groups),
    })));
  }
}

export async function checkXlsxStandardStatistics(context) {
  for (const [filename, sheets] of statistics) await checkWorkbook(context, filename, sheets);
}

export async function checkXlsxCoordinateFormulas(context) {
  await checkWorkbook(context, xlsxCoordinateExampleFixture, coordinates);
}

function groupedRows(name, column, groups) {
  return { name, column, groups: groups.map(([id, first, count]) =>
    [id, Array.from({ length: count }, (_, offset) => ({ row: first + offset }))]) };
}

async function checkWorkbook(context, filename, sheets) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, hit, resize,
    toggleMax, project, savedChecklistSamples, passed, ui, tree, host } = context;
  const engine = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const { createXlsxDocumentSession } = await import(pathToFileURL(engine).href);
  const path = join(project, filename);
  const original = readFileSync(path);
  const reference = createXlsxDocumentSession(filename, original);
  const initial = sheets.map(({ name, column, groups }) => {
    const sheetId = reference.ast().workbook.sheets.find(sheet => sheet.name === name).id;
    const cells = new Map(reference.ast().worksheets.get(sheetId).cells.map(cell => [cell.reference, cell]));
    const cases = groups.flatMap(([id, rows]) => rows.map(({ row, formula }) => {
      const address = column + row;
      const cell = cells.get(address);
      assert.ok(cell?.formula);
      if (formula !== undefined) {
        assert.equal(cell.formula.text.replaceAll('_xlfn.', ''), formula, name + '!' + address);
        assert.equal(cell.content, undefined, 'source must be uncached at ' + name + '!' + address);
      }
      return { id, row, address, formula: cell.formula.text };
    }));
    return { name, sheetId, column, cases };
  });
  // The checklist's native tests independently compare these cases with the standard's
  // expected results. This check also ties each rendered row to its typed, freshly parsed cache.
  reference.apply({ kind: 'workbook.recalculate' });
  const expected = initial.map(({ name, sheetId, column, cases }) => {
    const first = cases[0].row;
    const rendered = reference.readWorkbookView({
      view: 'grid', sheet: sheetId, rowStart: first, rowCount: cases.at(-1).row - first + 1,
      columnStart: column.charCodeAt(0) - 64, columnCount: 1,
    });
    const projected = new Map(rendered.rows.flatMap(row => row.cells.map(cell => [cell.ref, cell])));
    const typed = new Map(reference.ast().worksheets.get(sheetId).cells.map(cell => [cell.reference, cell.content]));
    return { name, sheetId, column, cases: cases.map(item => {
      assert.ok(projected.has(item.address), name + '!' + item.address);
      return { ...item, presentation: projected.get(item.address), content: scalarCache(typed.get(item.address)) };
    }) };
  });

  async function selectSheet(name) {
    const tab = '.worksheet-tab[aria-label=' + JSON.stringify(name) + ']';
    await hit('activate formula sheet ' + name, tab);
    await until(() => evaluate(ui(tab) + '?.getAttribute("aria-selected") === "true"'), 'selected ' + name);
  }
  async function select(address) {
    const selected = 'Boolean(' + ui(cellSelector(address) + '.worksheet-active-cell') + ')';
    try {
      await until(async () => {
        if (await evaluate(selected)) return true;
        return evaluate(`(async () => {
          const input = ${ui(nameBox)};
          if (!input?.isConnected) return false;
          input.focus();
          input.value = ${JSON.stringify(address)};
          input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
          await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
          return ${selected};
        })()`);
      }, 'select ' + address);
    } catch (error) {
      const state = await evaluate(`({
        address: ${ui(nameBox)}?.value,
        sheet: ${ui('.worksheet-tab[aria-selected=true]')}?.getAttribute('aria-label'),
        scrollers: Array.from(document.querySelectorAll('.worksheet-scroll'), node =>
          [node.scrollTop, node.scrollHeight, node.clientHeight, node.scrollLeft, node.scrollWidth, node.clientWidth]),
        active: ${ui('.worksheet-active-cell')}?.dataset.cell,
        viewport: Array.from(document.querySelectorAll(${JSON.stringify(grid + ' td[data-cell]')}),
          node => node.dataset.cell).filter((_, i, all) => i === 0 || i === all.length - 1),
      })`);
      await shot(filename.slice(0, 8) + '-selection-failed-' + address);
      throw new Error('Could not select ' + address + ' in ' + filename + ' ' + JSON.stringify(state), { cause: error });
    }
  }
  async function inspect(stage) {
    const proof = [];
    for (const { name, column, cases } of expected) {
      await selectSheet(name);
      let next = 0;
      while (next < cases.length) {
        const start = cases[next];
        await select(start.address);
        await until(async () => displayMatches(start.presentation, await evaluate(
          ui(cellSelector(start.address)) + '?.innerText.trim()')), stage + ' rendered ' + name + '!' + start.address);
        const entries = await evaluate('Array.from(document.querySelectorAll('
          + JSON.stringify(`${grid} td[data-cell^="${column}"]`) + '), cell => [cell.dataset.cell, cell.innerText.trim()])');
        const visible = new Map(entries);
        assert.ok(visible.has(start.address), name + '!' + start.address);
        while (next < cases.length && visible.has(cases[next].address)) {
          const { address, formula, id, presentation } = cases[next++];
          const value = visible.get(address);
          assert.ok(displayMatches(presentation, value),
            `${stage} ${name}!${address} ${formula} displayed ${JSON.stringify(value)}, expected ${JSON.stringify(presentation.value)}`);
          if (/^V\d{3}$/u.test(id)) proof.push({ id: 'XLSX-' + id, sheet: name, address, value });
        }
      }
      await select(cases[0].address);
      // The formula bar displays the callable spelling. Check the exact disk prefix separately below.
      const readable = cases[0].formula.replace(/^_xlfn\.(?:_xlws\.)?(?=[A-Z][A-Z.]*\()/u, '');
      await until(() => evaluate(ui(formulaBar) + '?.value === ' + JSON.stringify('=' + readable)),
        'formula bar still contains the authored formula in ' + name);
      await shot(filename.slice(0, 8) + '-' + stage + '-' + name.toLowerCase().replaceAll(' ', '-'));
    }
    return proof;
  }

  await resize(1760, 1050);
  await openOffice(filename, grid);
  await hit('open the native edit ribbon', 'button.document-mode[aria-label="编辑"]');
  await hit('open the formula ribbon', '.document-ribbon [role=tab][aria-label="公式"]');
  const document = await activeDocument();
  const status = () => host.runtime.dispatch('document.status', { id: document });
  const first = expected[0].cases[0];
  const access = async (scope, cell) => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'xlsx-agent-ast', selector: { scope, sheetId: expected[0].sheetId, cell },
  })).content.xlsx;
  const trace = () => access('calculation', first.address);
  const initialStatus = await status();
  const initialEpoch = (await trace()).evaluationEpoch;
  await hit('recalculate the workbook', '.document-ribbon button[aria-label="计算工作簿"]:not(:disabled)');
  await until(async () => (await trace()).evaluationEpoch > initialEpoch, 'explicit calculation executed');
  const receipt = await trace();
  assert.equal(receipt.reason, 'explicit');
  const calculated = await status();
  const companion = 'W128';
  const mirror = async () => (await access('cell', companion)).cell;
  if (!calculated.dirty) {
    // Equal caches must leave history clean. Exercise an actual dependency edit before saving.
    assert.equal(calculated.revision, initialStatus.revision);
    assert.equal(calculated.cursor, initialStatus.cursor);
    assert.deepEqual(readFileSync(path), original);
    await selectSheet(expected[0].name);
    assert.equal((await mirror()).present, false);
    await select(companion);
    await context.pressEnter(formulaBar, '=' + first.address);
    const edited = async () => (await mirror()).formula?.text === first.address;
    await until(edited, 'mirror formula applied');
    const history = label => hit(label, '.office-quick-actions button[aria-label="' + label + '"]:not(:disabled)');
    await history('撤销');
    await until(async () => !(await mirror()).present, 'mirror formula undone');
    await history('重做');
    await until(edited, 'mirror formula redone');
    assert.equal((await status()).dirty, true);
  } else {
    assert.ok(calculated.revision > initialStatus.revision);
  }
  const beforeSave = await inspect('recalculated');
  await saveDocument();

  const written = readFileSync(path);
  assert.notDeepEqual(written, original);
  const reopened = createXlsxDocumentSession(filename, written);
  for (const { name, sheetId, cases } of expected) {
    const cells = new Map(reopened.ast().worksheets.get(sheetId).cells.map(item => [item.reference, item]));
    for (const { address, formula, content } of cases) {
      assert.equal(cells.get(address)?.formula.text, formula, name + '!' + address);
      assert.deepEqual(scalarCache(cells.get(address)?.content), content, name + '!' + address);
    }
  }

  await reopenSavedOffice(filename, grid);
  const afterReopen = await inspect('reopened');
  assert.deepEqual(afterReopen, beforeSave);
  if (!calculated.dirty) {
    const cell = await mirror();
    assert.equal(cell.formula.text, first.address);
    assert.equal(cell.value, (await access('cell', first.address)).cell.value);
  }
  reference.close();
  reopened.close();
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, filename));
    writeFileSync(join(savedChecklistSamples, filename.replace(/\.xlsx$/u, '.json')),
      JSON.stringify({ filename, beforeSave, afterReopen, initialEpoch, receipt, changedCache: calculated.dirty }, null, 2) + '\n');
  }
  await toggleMax(false);
  await resize(1280, 900);
  passed(...new Set(afterReopen.map(row => row.id)));
}

function scalarCache(content) {
  assert.ok(content, 'the formula must have a typed native cache after recalculation');
  return { kind: content.kind, value: content.value ?? content.code };
}

function displayMatches(cell, shown) {
  const expected = String(cell.value ?? '').trim();
  if (expected === shown) return true;
  const value = Number(cell.rawValue);
  if (cell.textKind !== 'number' || cell.style?.numberFormat?.toLowerCase() !== 'general'
      || !shown || !Number.isFinite(value) || !Number.isFinite(Number(shown))) return false;
  // The visible grid may compact a General-format value to fit a fixed column.
  return [6, 7, 8, 9, 10, 11, 12, 13, 14, 15].some(digits => Number(value.toPrecision(digits)) === Number(shown));
}
