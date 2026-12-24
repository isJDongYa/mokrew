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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const fixture = 'docx-10-section-columns-and-breaks.docx';
export const structureFixtures = [fixture];

export function wordStructureEdits(word) {
  const paragraph = prefix => {
    const block = word.blocks.find(block => block.type === 'paragraph' && block.text.startsWith(prefix));
    assert.ok(block, prefix);
    return block;
  };
  const page = paragraph('Intro remains above both columns');
  const column = paragraph('Column A · calibration checks');
  const blank = paragraph('The empty page preceding');
  const sections = [
    ['Calibration notebook', 'continuous', page.id],
    ['The inspection starts immediately', 'nextPage', word.blocks[16].id],
    ['Odd page · field record', 'oddPage', blank.id],
    ['Even page · archive', 'evenPage', word.blocks[19].id],
  ].map(([prefix, sectionStart, following]) => ({
    command: { kind: 'word.insertSectionBreak', afterParagraphId: paragraph(prefix).id, sectionStart },
    following,
  }));
  const breaks = [
    [page, 'Intro remains', ' above both columns', 'page', 1],
    [blank, 'The empty page', ' preceding', 'blank', 2],
    [column, 'Column A', ' · calibration checks', 'column', 1],
  ].map(([block, head, tail, breakType, count]) => ({
    command: { kind: 'word.insertHardBreak', paragraphId: block.id, offset: head.length, breakType },
    head, tail, count,
  }));
  return { breaks, sections };
}

export function assertWordStructureEdits(word, { breaks, sections }) {
  for (const { command, count, head, tail } of breaks) {
    const block = word.blocks.find(block => block.id === command.paragraphId);
    assert.ok(block.text.startsWith(head + '\n'.repeat(count) + tail));
    const type = command.breakType === 'blank' ? 'page' : command.breakType;
    assert.equal(block.runs.filter(run => run.break?.kind === type).length, count);
  }
  for (const { command, following } of sections) {
    const index = word.blocks.findIndex(block => block.id === following);
    const section = word.sections.find(section => section.startBlockIndex === index);
    assert.equal(section?.pageLayout.sectionStart, command.sectionStart, following);
  }
}

export async function checkDocxStructure({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, activeDocument, toggleMax, resize, project, savedChecklistSamples, host, mouseClick }) {
  const q = JSON.stringify;
  const body = '.document-body';
  const paper = '.office-page[data-document-page]';
  const mode = 'button.document-mode[aria-label="编辑"]:not(:disabled)';
  const word = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word;
  const edit = async command => {
    await host.runtime.dispatch('document.command', { id: await activeDocument(), command });
  };
  const pages = () => evaluate(`[...document.querySelectorAll(${q(body + ' ' + paper)})].map(page => ({
    page: Number(page.dataset.documentPage),
    section: page.dataset.section,
    blank: page.hasAttribute('data-blank-section-page'),
    header: page.querySelector(':scope > header')?.textContent,
    footer: page.querySelector(':scope > footer')?.textContent,
  }))`);
  const fragments = id => evaluate(`[...document.querySelectorAll(${q(body + ' p[data-paragraph=' + q(id) + ']')})]
    .filter(node => node.getBoundingClientRect().height > 0)
    .map(node => ({
      page: Number(node.closest(${q(paper)}).dataset.documentPage),
      column: node.closest('.word-column')?.getBoundingClientRect().left ?? 0,
      text: node.textContent,
    }))`);
  async function positions({ command, count, head, tail }) {
    const visible = await fragments(command.paragraphId);
    const before = visible.find(node => node.text.startsWith(head));
    const after = visible.find(node => node.text.startsWith(tail) || node.text.trimStart().startsWith(tail.trimStart()));
    if (!before || !after || before === after) return false;
    return command.breakType === 'column'
      ? after.page === before.page && after.column > before.column
      : after.page === before.page + count;
  }
  const editTab = () => hit('Open the editable layout ribbon', '[role=tab][data-office-tab=layout]');
  const chooseColumns = async (count, gap) => {
    await mouseClick('.document-ribbon:not([hidden]) button[data-office-command-id="Columns"]:not(:disabled)');
    await hit('Open detailed columns', '[role=menuitem][aria-label="更多分栏"]');
    await evaluate(`(() => {
      const form = document.querySelector('dialog.word-settings[open] form');
      for (const [name,value] of [['count',${q(String(count))}],['spacing',${q(String(gap))}]]) {
        const field=form.elements.namedItem(name);
        field.value=value;
        field.dispatchEvent(new Event('input',{bubbles:true}));
      }
      form.requestSubmit();
    })()`);
    await until(() => evaluate('!document.querySelector("dialog.word-settings[open]")'), 'The settings are committed to the section');
  };
  const selectParagraph = async id => {
    const selector = body + ' p[data-paragraph=' + q(id) + ']';
    await until(() => evaluate(`(async () => {
      const paragraph = document.querySelector(${q(selector)});
      const node = paragraph && document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT).nextNode();
      if (!node) return false;
      getSelection().setBaseAndExtent(node, 0, node, 0);
      paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0 }));
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      return paragraph.classList.contains('office-active-object');
    })()`), 'The active caret identifies the native section');
  };
  const saveCopy = async suffix => {
    await saveDocument();
    if (savedChecklistSamples) copyFileSync(join(project, fixture), join(savedChecklistSamples, 'docx-10-' + suffix + '.docx'));
    await reopenSavedOffice(fixture, paper);
  };

  await resize(1680, 1020);
  await openOffice(fixture, '.word-section-flow[data-columns="2"]');
  const initial = await word();
  const initialPages = await pages();
  assert.deepEqual(initial.sections.map(section => [section.startBlockIndex, section.endBlockIndex, section.pageLayout.sectionStart]),
    [[0, 4, 'nextPage'], [4, 10, 'continuous'], [10, 14, 'oddPage'], [14, 18, 'evenPage'], [18, 22, 'evenPage']]);
  assert.deepEqual(initialPages.filter(page => page.blank).map(page => page.page), [2, 5]);
  assert.deepEqual([1, 3, 4].map(n => initialPages.find(page => page.page === n)?.header),
    ['FIELD NOTES · FIRST PAGE', 'FIELD NOTES · ODD PAGE', 'FIELD NOTES · EVEN PAGE']);
  assert.deepEqual([1, 3, 4].map(n => initialPages.find(page => page.page === n)?.footer),
    ['Technical record · cover', 'Technical record', 'Technical record · even']);
  assert.equal(await evaluate(`(() => {
    const band = document.querySelector('.office-page[data-document-page="1"] .word-section-flow[data-columns="2"]');
    const intro = [...band.parentElement.querySelectorAll(':scope > p')].find(p => p.textContent.startsWith('Intro remains above'));
    const [a, b] = [...band.children].map(column => column.getBoundingClientRect());
    const zoom = Number(band.closest('.office-page').style.zoom || 1);
    return intro.getBoundingClientRect().bottom <= band.getBoundingClientRect().top
      && Math.abs(a.width / zoom - 190 * 4 / 3) < 0.2
      && Math.abs(b.width / zoom - 260 * 4 / 3) < 0.2
      && Math.abs((b.left - a.right) / zoom - 34 * 4 / 3) < 0.2;
  })()`), true);
  await shot('docx-10-original-parity-columns-and-stories');
  const plan = wordStructureEdits(initial);
  const original = readFileSync(join(project, fixture));
  const originalParts = unzipSync(original);
  await hit('Enter Word editing', mode);
  await edit({ kind: 'document.batch', commands: [...plan.sections, ...plan.breaks].map(step => step.command) });
  const staged = await word();
  assertWordStructureEdits(staged, plan);
  for (const step of plan.breaks) {
    await until(() => positions(step), 'Native ' + step.command.breakType + ' break reflows the live page');
  }
  const startOf = id => fragments(id).then(visible => visible[0]?.page);
  const [continuous, next, odd, even] = plan.sections;
  const assertSectionPositions = async () => {
    assert.equal(await startOf(continuous.command.afterParagraphId), await startOf(continuous.following));
    assert.equal(await startOf(next.following), (await startOf(next.command.afterParagraphId)) + 1);
    const rendered = await pages();
    for (const [step, parity] of [[odd, 1], [even, 0]]) {
      const boundaryPage = await startOf(step.command.afterParagraphId);
      const followingPage = await startOf(step.following);
      const closest = boundaryPage + 1;
      assert.equal(followingPage, closest % 2 === parity ? closest : closest + 1);
      if (followingPage > closest) assert.equal(rendered.find(page => page.page === closest)?.blank, true);
    }
  };
  await assertSectionPositions();
  assert.deepEqual(readFileSync(join(project, fixture)), original);
  const rendered = await pages();
  await shot('docx-10-native-breaks-before-save');
  await saveCopy('ast-breaks');
  assertWordStructureEdits(await word(), plan);
  for (const step of plan.breaks) {
    await until(() => positions(step), 'Reopened ' + step.command.breakType + ' break reflows the same way');
  }
  await assertSectionPositions();
  assert.deepEqual(await pages(), rendered);
  const savedParts = unzipSync(readFileSync(join(project, fixture)));
  assert.deepEqual(Object.keys(savedParts).sort(), Object.keys(originalParts).sort());
  assert.notDeepEqual(savedParts['word/document.xml'], originalParts['word/document.xml']);
  for (const [key, value] of Object.entries(originalParts)) {
    if (key !== 'word/document.xml') assert.deepEqual(savedParts[key], value, key);
  }
  await shot('docx-10-native-breaks-reopened');
  passed('DOCX-E116', 'DOCX-E117', 'DOCX-E118', 'DOCX-E119', 'DOCX-E120', 'DOCX-E121', 'DOCX-E122',
    'DOCX-C025', 'DOCX-P155', 'DOCX-R039', 'DOCX-R040', 'DOCX-R041', 'DOCX-R042', 'DOCX-R043');

  await hit('Edit the reopened section', mode);
  await editTab();
  const columnId = plan.breaks.find(step => step.command.breakType === 'column').command.paragraphId;
  await selectParagraph(columnId);
  await chooseColumns(2, 43);
  const gap = () => evaluate(`[...document.querySelectorAll('.word-section-flow[data-columns="2"] .word-column')]
    .some(col => Math.abs(parseFloat(col.style.marginInlineEnd) - 43 * 4 / 3) < 0.2)`);
  await until(gap, '43 point column spacing is visible on paper');
  await saveCopy('ast-column-gap');
  await until(gap, 'Reopening preserves the combined column layout');

  await hit('Edit the saved layout', mode);
  await editTab();
  await selectParagraph(columnId);
  await chooseColumns(3, 25);
  const threeColumns = '.word-section-flow[data-columns="3"]';
  await until(() => evaluate(`Boolean(document.querySelector(${q(threeColumns)}))`), 'Three columns are rendered from the section');
  const beforeMerge = await word();
  const anchor = beforeMerge.blocks.find(block => block.text === 'Section boundary anchor');
  const anchorIndex = beforeMerge.blocks.indexOf(anchor);
  const beforeIndex = beforeMerge.sections.findIndex(section => anchorIndex >= section.startBlockIndex && anchorIndex < section.endBlockIndex);
  const nextLayout = beforeMerge.sections[beforeIndex + 1].pageLayout;
  assert.equal(nextLayout.columns.count, 3);
  await selectParagraph(anchor.id);
  await hit('Show the merged section layout', 'button[aria-label="删除分节符"]:not(:disabled)');
  const mergeLabel = '合并后的纸张 · ' + nextLayout.width + ' × ' + nextLayout.height + ' pt · 3 栏';
  await hit('Inspect the retained three-column layout',
    '[role=menuitem][aria-label=' + q(mergeLabel) + ']:disabled');
  await hit('Merge the two sections', '[role=menuitem][aria-label="合并并保留后节版式"]');
  await until(async () => (await word()).sections.length === beforeMerge.sections.length - 1, 'The terminating section AST is removed');
  const verifyMerge = async () => {
    const merged = await word();
    const anchorIndex = merged.blocks.findIndex(block => block.id === anchor.id);
    const columnIndex = merged.blocks.findIndex(block => block.id === columnId);
    const section = merged.sections.find(section => anchorIndex >= section.startBlockIndex && anchorIndex < section.endBlockIndex);
    assert.ok(columnIndex < section.endBlockIndex);
    assert.equal(section.pageLayout.columns.count, 3);
  };
  await verifyMerge();
  await saveCopy('ast-merged-section');
  await verifyMerge();
  await until(() => evaluate(`Boolean(document.querySelector(${q(threeColumns)}))`), 'The merged section still displays three columns after reopening');
  await shot('docx-10-native-merged-section-reopened');
  await toggleMax(false);
  passed('DOCX-E123', 'DOCX-E128', 'DOCX-E129');
}
