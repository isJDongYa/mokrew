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
import { unzipSync, zipSync } from 'fflate';

const wrappedRowName = 'word-table-wrapped-row.docx';
const wrappedReference = 'Reading 01: Upstream valve position verified.';
const wrappedText = wrappedReference + ' Review the hydraulic reading with the receiving operator.'.repeat(26);
export function makeWrappedRowSample(project) {
  const sample = unzipSync(readFileSync(join(project, 'docx-21-valve-handover-table-layout.docx')));
  const xml = Buffer.from(sample['word/document.xml']).toString();
  const anchor = '<w:t>' + wrappedReference + '</w:t>';
  assert.ok(xml.includes(anchor));
  sample['word/document.xml'] = Buffer.from(xml.replace(anchor, '<w:t>' + wrappedText + '</w:t>'));
  writeFileSync(join(project, wrappedRowName), zipSync(sample));
}

export const tableLayoutFixtures = ['docx-21-valve-handover-table-layout.docx'];

export async function checkDocxTableLayout({
  resize, openOffice, reopenSavedOffice, evaluate, until, shot, passed, hit, click, ui, project, savedChecklistSamples,
  waitForForm, saveDocument, toggleMax
}) {
  const [name] = tableLayoutFixtures;
  await resize(1536, 960);
  const surface = '.office-page[data-document-page="3"]';
  await openOffice(name, surface);
  const p = prefix => `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)})))`;
  const row = prefix => `${p(prefix)}?.closest('[data-word-row]')`;
  const table = prefix => `${p(prefix)}?.closest('[data-word-table]')`;
  const pageOf = prefix => `Number(${p(prefix)}?.closest('.office-page')?.dataset.documentPage)`;
  const work = table('Task name');
  await until(() => evaluate(`(() => {
    const first = ${row('Reading 01')};
    const last = ${row('Reading 12')};
    const begin = ${pageOf('Reading 01')};
    const end = ${pageOf('Reading 12')};
    return first?.dataset.wordRow === last?.dataset.wordRow && first !== last && begin < end
      && first.dataset.wordRowFragment === 'start' && last.dataset.wordRowFragment === 'continuation'
      && last.closest('table').rows[0].textContent.includes('Recorded observations')
      && [...document.querySelectorAll('.office-page p[data-paragraph]')].filter(node => /^Reading [0-9]{2}:/u.test(node.textContent)).length === 12;
  })()`), 'a breakable native row continues across papers without losing paragraphs or its repeated table header');
  const competingBorders = await evaluate(`(() => {
    const own = getComputedStyle(${p('Primary seal check')}.closest('td'));
    const neighbor = getComputedStyle(${p('Inspect the longest')}.closest('td'));
    return [own.borderRightWidth, own.borderRightStyle, neighbor.borderLeftWidth, neighbor.borderLeftStyle];
  })()`);
  assert.deepEqual(competingBorders, ['0px', 'hidden', '0px', 'hidden'], 'a native nil side suppresses the shared edge');
  const beforePage = await evaluate(pageOf('Reading 01'));
  await click('button.document-mode[aria-label="编辑"]');
  const select = async prefix => {
    await until(() => evaluate(`(() => {
      window.getSelection().removeAllRanges();
      const point = ${p(prefix)};
      if (!point) return false;
      point.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
      return point.classList.contains('office-active-object');
    })()`), 'select ' + prefix);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  };
  const rectangle = async (first, last) => {
    await evaluate(`(() => {
      window.getSelection().removeAllRanges();
      ${p(first)}.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, button: 0 }));
      ${p(last)}.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0 }));
    })()`);
    await until(() => evaluate(`${work}.querySelectorAll('[data-word-cell-selected]').length === 2`), 'the actual two-cell selection is painted');
  };
  const tool = name => hit(name, 'button[aria-label="' + name + '"]:not(:disabled)');
  const tableTab = () => hit('open the Word table options', '[role=tab][aria-label="表格工具"]');
  await select('Reading 01');
  await tableTab();
  await tool('允许行跨页');
  await until(() => evaluate(`${pageOf('Reading 01')} > ${beforePage} && ${pageOf('Reading 01')} === ${pageOf('Reading 12')}
    && ${row('Reading 01')}.dataset.wordCanSplit === 'false' && !${row('Reading 01')}.hasAttribute('data-word-row-fragment')`),
    'turning off split moves the entire row onto the following paper');
  passed('DOCX-E162');

  await rectangle('Primary seal check', 'Deferred valve check');
  await tableTab();
  await tool('平均分布行');
  await until(() => evaluate(`${row('Primary seal check')}.style.height === '52pt'
    && ${row('Deferred valve check')}.style.height === '52pt'
    && ${row('Task name')}.style.height === '26pt'
    && Math.abs(${row('Primary seal check')}.getBoundingClientRect().height - ${row('Deferred valve check')}.getBoundingClientRect().height) < 1`),
    'selected native rows have equal visible height with their outer neighbors left alone');
  passed('DOCX-E158');

  await rectangle('Task name', 'Observation');
  await tool('平均分布列');
  await until(() => evaluate(`(() => {
    const sizes = [...${work}.querySelectorAll(':scope > colgroup > col')].map(col => col.style.width);
    return sizes.join(',') === '120pt,120pt,80pt,95pt';
  })()`), 'only the two selected logical columns become equal widths');
  passed('DOCX-E159');

  const fit = async option => {
    await tool('自动调整');
    await hit(option, '[role=menuitemradio][aria-label="' + option + '"]');
  };
  await select('Task name');
  await fit('根据内容调整');
  await until(() => evaluate(`! ${work}.style.width && ${work}.style.tableLayout === 'auto'
    && [...${work}.querySelectorAll(':scope > colgroup > col')].every(col => !col.style.width)`),
    'AutoFit contents releases fixed width preferences');
  const fitted = await evaluate(`${work}.getBoundingClientRect().width`);
  await fit('根据窗口调整');
  await until(() => evaluate(`${work}.style.width === '100%' && ${work}.getBoundingClientRect().width > ${fitted} + 2`),
    'AutoFit window fills the page content area');
  passed('DOCX-E161');

  await tool('表格外边框');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    form.querySelector('[aria-label="线型"]').value = 'double';
    form.querySelector('[aria-label="线宽（pt）"]').value = '1.5';
    form.querySelector('[aria-label="边框颜色"]').value = '#445588';
    form.requestSubmit();
  })()`);
  await waitForForm();
  await until(() => evaluate(`${work}.style.borderTopStyle === 'double' && ${work}.style.borderLeftWidth === '1.5pt'
    && ${work}.style.borderRightColor === 'rgb(68, 85, 136)'`), 'all perimeter sides render the authored border edit');
  passed('DOCX-E163');

  await select('Deferred valve check');
  await tool('拆分表格');
  const lower = table('Deferred valve check');
  await until(() => evaluate(`${work}.rows.length === 2 && ${lower}.rows.length === 2 && ${work} !== ${lower}
    && ${work}.nextElementSibling?.tagName === 'P' && ${work}.nextElementSibling?.nextElementSibling === ${lower}`),
    'the selected row starts a new independently editable table below a separate paragraph');
  await saveDocument();
  const xml = Buffer.from(unzipSync(readFileSync(join(project, name)))['word/document.xml']).toString();
  assert.match(xml, /<w:cantSplit\s*\/>[\s\S]*?<w:t>Qualified reading row</u);
  assert.match(xml, /<w:insideH\b[^>]*w:val="dotted"/u);
  assert.match(xml, /<w:tblW w:w="5000" w:type="pct"\s*\/>|<w:tblW w:type="pct" w:w="5000"\s*\/>/u);
  await reopenSavedOffice(name, surface);
  await until(() => evaluate(`${work}?.rows.length === 2 && ${lower}?.rows.length === 2 && ${work} !== ${lower}
    && ${work}.style.borderTopStyle === 'double' && ${lower}.style.width === '100%'
    && ${row('Primary seal check')}.style.height === '52pt' && ${row('Deferred valve check')}.style.height === '52pt'
    && ${row('Reading 01')}.dataset.wordCanSplit === 'false' && ${pageOf('Reading 01')} === ${pageOf('Reading 12')}`),
  'independent tables, their geometry and pagination state reopen from disk');
  passed('DOCX-E156', 'DOCX-P152');
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-21-table-layout-edited.docx'));
  await evaluate(`${p('Task name')}?.scrollIntoView({ block: 'center' })`);
  await shot('checklist-docx-table-layout');
  await toggleMax(false);
  await openOffice(wrappedRowName, '.office-page[data-document-page="2"]');
  await until(() => evaluate(`(() => {
    const original = ${p('Reading 01')};
    if (!original) return false;
    const paragraphs = [...document.querySelectorAll('.office-page p[data-paragraph]')]
      .filter(node => node.dataset.paragraph === original.dataset.paragraph);
    const [prefix, continuation] = paragraphs;
    return paragraphs.length > 1 && prefix.closest('.office-page') !== continuation.closest('.office-page')
      && paragraphs.map(node => node.textContent).join('') === ${JSON.stringify(wrappedText)}
      && Number(continuation.dataset.wordFragmentStart) === prefix.textContent.length;
  })()`), 'one wrapped paragraph is divided at a line with its original text and source offset intact');
  await toggleMax(false);
  await resize(1280, 900);
}

export const sparseTableFixtures = ['docx-20-reservoir-table-register.docx'];

export async function checkDocxSparseTable({
  resize, openOffice, reopenSavedOffice, evaluate, until, shot, passed, hit, click, ui, valueOf, project,
  savedChecklistSamples, waitForForm, saveDocument, toggleMax
}) {
  const [name] = sparseTableFixtures;
  await resize(1536, 960);
  const surface = '.office-page[data-document-page="2"]';
  await openOffice(name, surface);
  const p = prefix => `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)})))`;
  const cell = prefix => `${p(prefix)}?.closest('[data-word-cell]')`;
  const row = prefix => `${p(prefix)}?.closest('[data-word-row]')`;
  const table = prefix => `${p(prefix)}?.closest('[data-word-table]')`;
  const workTable = table('Work order');
  const fixedTable = table('Equipment');
  const countRows = (source, count) => until(() => evaluate(`${source}?.rows.length === ${count}`), 'table shows ' + count + ' rows');
  const countTracks = (source, count) => until(() => evaluate(`${source}?.querySelectorAll(':scope > colgroup > col').length === ${count}`), 'table shows ' + count + ' grid columns');
  await until(() => evaluate(`(() => {
    const sparse = ${row('Inlet result')};
    const current = ${cell('Inlet result')};
    return sparse?.cells.length === 4 && sparse.firstElementChild.hasAttribute('data-word-grid-gap')
      && sparse.lastElementChild.hasAttribute('data-word-grid-gap') && current.dataset.wordColumn === '1'
      && Math.abs(current.getBoundingClientRect().left - ${row('Equipment')}.cells[1].getBoundingClientRect().left) < 1;
  })()`), 'sparse rows preserve the geometry of both missing outer grid positions');
  passed('DOCX-P143');
  assert.ok(await evaluate(`${p('3 mm')}?.closest('table')?.parentElement === ${cell('Drain component')}`));
  passed('DOCX-P146');
  assert.ok(await evaluate(`${cell('Inlet result')}.style.paddingLeft === '16pt'
    && ${cell('Inlet result')}.style.paddingBottom === '13pt' && ${cell('Inlet clearance')}.style.paddingLeft === '11pt'`));
  passed('DOCX-P147');
  assert.ok(await evaluate(`${fixedTable}.style.tableLayout === 'fixed' && ${workTable}.style.tableLayout === 'auto'`));
  passed('DOCX-P148');
  assert.ok(await evaluate(`${row('Equipment')}.dataset.wordCanSplit === 'false' && ${row('Inlet result')}.dataset.wordCanSplit === 'true'`));
  passed('DOCX-P149');
  assert.ok(await evaluate(`${row('Equipment')}.hasAttribute('data-word-repeat-header') && !${row('Inlet result')}.hasAttribute('data-word-repeat-header')`));
  passed('DOCX-P150');
  assert.ok(await evaluate(`${cell('Intake')}.querySelector('.word-vertical-cell').style.writingMode === 'vertical-rl'`));
  passed('DOCX-P153');

  await click('button.document-mode[aria-label="编辑"]');
  const select = async (source, label) => {
    await until(() => evaluate(`(() => {
      window.getSelection().removeAllRanges();
      const node = ${source};
      if (!node) return false;
      node.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
      return node.classList.contains('office-active-object');
    })()`), 'select ' + label);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  };
  const target = prefix => select(p(prefix), prefix);
  const hitButton = caption => hit(caption, 'button[aria-label="' + caption + '"]:not(:disabled)');
  const tableTab = () => hit('open the contextual table tab', '[role=tab][aria-label="表格工具"]');
  const submit = async (caption, values) => {
    await hitButton(caption);
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      for (const [label, value] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label="' + label + '"]').value = value;
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  await target('Insert a follow-up');
  await hit('open Insert', '[role=tab][aria-label="插入"]');
  await hitButton('表格');
  await hit('insert two rows by four columns', '.word-table-picker [aria-label="2 行 × 4 列"]');
  const newTable = `${p('Insert a follow-up')}?.nextElementSibling`;
  await countTracks(newTable, 4);
  await countRows(newTable, 2);
  passed('DOCX-E149');

  await target('Work order');
  await tableTab();
  await hitButton('下方插入行');
  await countRows(workTable, 5);
  assert.ok(await evaluate(`${workTable}.rows[1].cells.length === 3 && !${workTable}.rows[1].textContent.trim()`));
  passed('DOCX-E150');
  await select(`${workTable}.rows[1]?.cells[0]?.querySelector('p')`, 'the inserted empty table row');
  await hitButton('删除行');
  await countRows(workTable, 4);
  passed('DOCX-E152');

  await target('Equipment');
  await tableTab();
  await hitButton('左侧插入列');
  await countTracks(fixedTable, 5);
  assert.ok(await evaluate(`${row('Inlet result')}.cells[0].colSpan === 2 && ${cell('Inlet result')}.dataset.wordColumn === '2'`));
  passed('DOCX-E151');
  await select(`${row('Equipment')}.cells[0]?.querySelector('p')`, 'the inserted empty grid column');
  await hitButton('删除列');
  await countTracks(fixedTable, 4);
  assert.ok(await evaluate(`${cell('Inlet result')}.dataset.wordColumn === '1'`));
  passed('DOCX-E153');

  await target('Work order');
  await tableTab();
  await hitButton('重复标题行');
  await until(() => evaluate(`${row('Work order')}.hasAttribute('data-word-repeat-header')`), 'the selected leading row becomes a repeating header');
  passed('DOCX-E157');
  await target('Inlet result');
  await submit('单元格边距', { '左边距（pt）': '20', '右边距（pt）': '14', '上边距（pt）': '8', '下边距（pt）': '13' });
  await until(() => evaluate(`${cell('Inlet result')}.style.paddingLeft === '20pt' && ${cell('Inlet clearance')}.style.paddingLeft === '11pt'`),
    'cell margins update the selected physical grid cell only');
  passed('DOCX-E160');
  await target('Work order');
  await submit('单元格底纹', { '底纹颜色': '#d6e4c7' });
  await until(() => evaluate(`${cell('Work order')}.style.backgroundColor === 'rgb(214, 228, 199)'`), 'cell shading is repainted from its authored fill');
  passed('DOCX-E164');
  await target('Intake');
  await valueOf('select[aria-label="单元格文字方向"]', 'tbRlV');
  await until(() => evaluate(`${cell('Intake')}.querySelector('.word-vertical-cell').style.textOrientation === 'upright'`), 'native cell writing mode lays out upright glyphs');
  passed('DOCX-E165');

  await evaluate(`(() => {
    window.getSelection().removeAllRanges();
    ${p('North inlet task')}.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, button: 0 }));
    ${p('Seal clearance')}.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0 }));
  })()`);
  await until(() => evaluate(`${workTable}.querySelectorAll('[data-word-cell-selected]').length === 4`), 'dragging between two cells paints the selected rectangle');
  await hitButton('合并单元格');
  await until(() => evaluate(`(() => {
    const anchor = ${cell('North inlet task')};
    return anchor?.colSpan === 2 && anchor.rowSpan === 2 && anchor.textContent.includes('Gauge reading') && anchor.textContent.includes('Seal clearance');
  })()`), 'rectangular merge preserves all original paragraphs and both spans');
  passed('DOCX-E154');
  await target('North inlet task');
  await submit('拆分单元格', { '拆分为几行': '2', '拆分为几列': '2' });
  await until(() => evaluate(`${cell('North inlet task')}.rowSpan === 1 && ${cell('North inlet task')}.colSpan === 1`), 'unmerging restores the original native grid');
  await target('Field team');
  await submit('拆分单元格', { '拆分为几行': '2', '拆分为几列': '2' });
  await countTracks(workTable, 4);
  await countRows(workTable, 5);
  assert.ok(await evaluate(`${workTable}.rows[1].cells[0].rowSpan === 2 && ${cell('Field team')}.rowSpan === 1`));
  await saveDocument();
  const bytes = unzipSync(readFileSync(join(project, name)));
  const xml = Buffer.from(bytes['word/document.xml']).toString();
  assert.match(xml, /<w:textDirection w:val="tbRlV"/u);
  assert.match(xml, /<w:shd\b[^>]*w:fill="D6E4C7"/u);
  assert.match(xml, /<w:vMerge(?:\s[^>]*)?\s*\/>/u);
  assert.match(xml, /<w:tcMar>[\s\S]*?<w:left w:w="400"/u);
  await reopenSavedOffice(name, surface);
  await countTracks(workTable, 4);
  await countRows(workTable, 5);
  await until(() => evaluate(`${workTable}.rows[1].cells[0].rowSpan === 2 && ${cell('Field team')}.rowSpan === 1
    && ${cell('Intake')}.querySelector('.word-vertical-cell').style.textOrientation === 'upright'
    && ${cell('Inlet result')}.style.paddingLeft === '20pt'
    && ${cell('Work order')}.style.backgroundColor === 'rgb(214, 228, 199)'
    && ${row('Work order')}.hasAttribute('data-word-repeat-header')`), 'reopened sample paints saved sparse grid and cell properties');
  passed('DOCX-E155');
  await evaluate(`${p('Work order')}?.scrollIntoView({ block: 'center' })`);
  await shot('checklist-docx-native-table-grid');
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-20-sparse-table-edited.docx'));
  await toggleMax(false);
  await resize(1280, 900);
}

export const repeatedHeaderFixtures = ['docx-03-repeated-table-headers.docx'];

export async function checkDocxRepeatedHeaders({
  resize, openOffice, reopenSavedOffice, evaluate, until, shot, passed, hit, click, ui, project, savedChecklistSamples, saveDocument, toggleMax
}) {
  const [name] = repeatedHeaderFixtures;
  const surface = '.office-page table';
  await resize(1536, 960);
  await openOffice(name, surface);
  const describeTables = () => evaluate(`Array.from(document.querySelectorAll('.office-page > table'), table => ({
    rows: table.rows.length, header: table.rows[0].textContent, widths: table.querySelectorAll('col').length,
    horizontal: Boolean(table.querySelector('td[colspan="2"]')), vertical: Boolean(table.querySelector('td[rowspan="2"]')),
  }))`);
  const tables = await describeTables();
  assert.ok(tables.length > 1);
  assert.equal(tables.reduce((rows, table) => rows + table.rows - 1, 1), 119);
  assert.ok(tables.every(table => table.header === tables[0].header && table.widths === 4));
  assert.ok(tables.some(table => table.horizontal));
  assert.ok(tables.some(table => table.vertical));
  assert.match(await evaluate(ui('.document-body') + '.textContent'), /NB-118/u);
  await shot('checklist-docx-table');
  await click('button.document-mode[aria-label="编辑"]');
  const postedTableHeader = JSON.stringify(tables[0].header);
  const headerCopies = () => evaluate(`Array.from(document.querySelectorAll('.office-page > table')).filter(table =>
    table.rows[0]?.textContent === ${postedTableHeader}).length`);
  const toggleTableHeader = async () => {
    await until(() => evaluate(`(() => {
      const table = document.querySelector('.office-page > table');
      const paragraph = table?.rows[0]?.querySelector('p[data-paragraph]');
      if (!paragraph) return false;
      paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
      return paragraph.classList.contains('office-active-object');
    })()`), 'select the first row of the long native table');
    await hit('activate the contextual table ribbon', '[role=tab][aria-label="表格工具"]');
    await hit('toggle whether the selected first row repeats', 'button[aria-label="重复标题行"]:not(:disabled)');
  };
  await toggleTableHeader();
  await until(async () => await headerCopies() === 1, 'the repetition flag removes duplicate headers on following pages');
  await saveDocument();
  await reopenSavedOffice(name, surface);
  assert.equal(await headerCopies(), 1);
  await shot('docx-03-reopened-without-repeated-headers');
  await click('button.document-mode[aria-label="编辑"]');
  await toggleTableHeader();
  await until(async () => await headerCopies() > 1, 'the restored header flag duplicates the first row on following pages');
  await saveDocument();
  await reopenSavedOffice(name, surface);
  await until(async () => JSON.stringify(await describeTables()) === JSON.stringify(tables), 'same pages, grid and merges after reopening');
  const xml = Buffer.from(unzipSync(readFileSync(join(project, name)))['word/document.xml']).toString();
  assert.match(xml, /<w:tblHeader(?:\s[^>]*)?\/>/u);
  await shot('docx-03-reopened-with-repeated-headers');
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-03-reopened-with-repeated-headers.docx'));
  passed('DOCX-P142', 'DOCX-P144', 'DOCX-P145', 'DOCX-R048', 'DOCX-R049', 'DOCX-R050', 'DOCX-V518');
  await toggleMax(false);
  await resize(1280, 900);
}
