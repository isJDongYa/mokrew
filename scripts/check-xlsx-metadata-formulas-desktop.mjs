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
import { checkXlsxFormulas } from './check-xlsx-scalar-functions-desktop.mjs';
import { metadataCaseAddress, metadataFormulaCases, metadataFormulaFixtures } from './xlsx-metadata-formula-cases.mjs';

export { metadataFormulaFixtures };

export async function checkXlsxMetadataFormulas(context) {
  const { click, evaluate, ui, until, hit, shot, passed, pressEnter, saveDocument, reopenSavedOffice, toggleMax } = context;
  const [source, local] = metadataFormulaFixtures;
  const verified = new Set();
  const marker = ' button.worksheet-link';
  const sourceTab = '[data-view=document] .tab button[aria-label="' + source + '"]';
  const openTab = '.worksheet-tab[aria-label="Formula checks"]';
  const grid = '.worksheet-grid';
  let pass = 0;
  await checkXlsxFormulas({ ...context, passed: (...ids) => ids.forEach(id => verified.add(id)) }, {
    cases: metadataFormulaCases,
    fixtures: metadataFormulaFixtures,
    async verifyArrayCells({ select, td }) {
      const address = metadataCaseAddress('HYPERLINK("#Destination!C6","Jump to destination")');
      const remote = metadataCaseAddress('HYPERLINK(H22,H23)');
      const rejected = metadataCaseAddress('HYPERLINK("javascript:alert(1)","Blocked URL")');
      const localAddress = metadataCaseAddress('HYPERLINK("./' + local + '","Open local workbook")');
      await select(address);
      const navigate = td(address) + marker + '[data-hyperlink-kind=internal]';
      await until(() => evaluate(ui(navigate) + '?.dataset.hyperlinkTarget === "Destination!C6"'), 'workbook formula paints the destination link');
      assert.equal(await evaluate(ui(td(remote) + marker) + '?.dataset.hyperlinkTarget'), 'https://example.com/report');
      assert.equal(await evaluate(ui(td(rejected) + marker) + '?.disabled'), true);
      await shot('xlsx-52-formula-links-' + ++pass);
      await hit('follow the computed in-workbook reference', navigate);
      await until(() => evaluate(ui(td('C6') + '.worksheet-active-cell') + '?.innerText.trim() === "Local destination"'),
        'follow the formula hyperlink to the destination worksheet cell');
      await hit('return to the formula sheet', openTab);
      await select(localAddress);
      await hit('show approval for the local workbook formula link', td(localAddress) + marker);
      const localPending = await until(() => evaluate('Boolean(Array.from(document.querySelectorAll("[role=menuitem]")).find(control => control.textContent.includes('
        + JSON.stringify(local) + ')))'), 'local formula link waits for explicit activation');
      assert.notEqual(localPending, false);
      assert.equal(await evaluate(ui('[data-view=document] .tab[data-active=true] button[aria-label="' + source + '"]') + '?.getAttribute("aria-label")'), source);
      await evaluate('Array.from(document.querySelectorAll("[role=menuitem]")).find(control => control.textContent.includes(' + JSON.stringify(local) + ')).click()');
      await until(() => evaluate(ui('[data-view=document] .tab[data-active=true] button[aria-label="' + local + '"]') + '?.getAttribute("aria-label") === '
        + JSON.stringify(local) + ' && ' + ui(td('A1')) + '?.innerText.trim() === "Approved local workbook"'),
        'approved local link opens the actual second workbook in the workbench');
      await shot('xlsx-52-approved-local-workbook-' + pass);
      await click(sourceTab);
      await until(() => evaluate(ui('[data-view=document] .tab[data-active=true] button[aria-label="' + source + '"]') + '?.getAttribute("aria-label") === '
        + JSON.stringify(source) + ' && Boolean(' + ui(grid) + ')'), 'return to the formula workbook');
    },
  });
  await toggleMax(true);
  await hit('re-enable native editing to check live scroll state', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'formula editor can recalculate the visible location');
  const field = '.worksheet-formula > input:first-child';
  await pressEnter(field, 'X5');
  await until(() => evaluate('Boolean(' + ui(grid + ' td[data-cell="X5"].worksheet-active-cell') + ')'),
    'scroll the real grid horizontally before calculating INFO origin');
  await hit('switch back to the formulas ribbon', '.document-ribbon [role=tab][aria-label="公式"]');
  await hit('recalculate from the actual current viewport', '.document-ribbon button[aria-label="计算工作簿"]');
  const readOrigin = async () => {
    const origin = metadataCaseAddress('INFO("origin")');
    await pressEnter(field, origin);
    return until(() => evaluate('(() => { const node = ' + ui(grid + ' td[data-cell=' + JSON.stringify(origin) + '].worksheet-active-cell')
      + '; const value = node?.innerText.trim(); return value && value !== "$A:$A$1" && /^\\$A:\\$[A-Z]+\\$1$/u.test(value) ? value : false })()'),
      'INFO origin displays the scaled grid scroll column');
  };
  const savedOrigin = await readOrigin();
  await shot('xlsx-52-scroll-environment');
  await saveDocument();
  await reopenSavedOffice(source, grid);
  assert.equal(await readOrigin(), savedOrigin);
  await toggleMax(false);
  passed(...verified);
}
