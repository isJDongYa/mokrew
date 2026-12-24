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
import { strFromU8, unzipSync } from 'fflate';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

const source = 'docx-84-basin-noncontinuous-copy-source.docx';
const target = 'docx-84-basin-selection-register.docx';
export const selectionFixtures = [source, target];
const ribbon = '.document-ribbon:not([hidden])';
const selectionMenu = ribbon + ' button[data-office-command-id="Copy selection"]';
const paper = '.office-page[data-document-page="1"]';
const paragraph = suffix => paper + ' [data-paragraph="word:para:000084' + suffix + '"]';
const menuItem = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const tab = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
const first = 'Brass ledger';
const last = 'West route map';
const unneeded = 'Omitted stock codes were verified by the second team.';
const draft = 'Discard this temporary correction.';
const closeDialog = '.editor-close-dialog[open]';

export async function checkDocxSelection(context) {
  const clipboard = await installMemoryClipboard(context);
  try { await checkSelection(context); }
  finally { await clipboard.dispose(); }
}

async function checkSelection({ openOffice, activeDocument, evaluate, until, shot, passed, hit, mouseClick,
  click, toggleMax, resize, project, savedChecklistSamples, host, ui, waitForForm, valueOf }) {
  const edit = async () => {
    const reader = 'button.document-mode[aria-label="编辑"]';
    if (await evaluate('Boolean(' + ui(reader) + ')')) await hit('open the native Word editor', reader);
  };
  const review = () => hit('open the Word Review tab', '[role=tab][aria-label="审阅"]');
  const activeTab = name => ui('.tab[data-active=true] button.title[aria-label=' + JSON.stringify(name) + ']');
  const currentWord = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.word;

  async function select(suffix, start, end, endSuffix = suffix) {
    await evaluate(`(() => {
      const p = ${ui(paragraph(suffix))};
      p.focus({ preventScroll: true });
      const at = (paragraph, offset) => {
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT, {
          acceptNode: node => node.parentElement.closest('.word-run') ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT,
        });
        while (walker.nextNode()) {
          if (offset <= walker.currentNode.length) return [walker.currentNode, offset];
          offset -= walker.currentNode.length;
        }
        throw new Error('The Word selection is outside the rendered source paragraph.');
      };
      getSelection().setBaseAndExtent(...at(p, ${start}), ...at(${ui(paragraph(endSuffix))}, ${end}));
      const bounds = p.getBoundingClientRect();
      p.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0, clientX: bounds.x+2, clientY: bounds.y+2 }));
    })()`);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  }
  async function copyAction(label) {
    await mouseClick(selectionMenu);
    await hit(label, menuItem(label));
  }
  async function readClipboard() {
    return evaluate(`(async () => {
      const first = (await navigator.clipboard.read())[0];
      return { plain: await (await first.getType('text/plain')).text(), html: await (await first.getType('text/html')).text() };
    })()`);
  }
  async function collectedText() {
    return evaluate(`Array.from(CSS.highlights.get('word-copy-selection') || [], range => range.toString())`);
  }
  async function closeTarget(option) {
    await hit('open the unsaved Word tab close dialog', tab(target) + ' ~ .tab-close');
    await until(() => evaluate('Boolean(' + ui(closeDialog) + ')'), 'the dirty Word tab offers its close options');
    const list = await evaluate(ui(closeDialog + ' ul') + '.innerText');
    assert.equal(list.trim(), target);
    const buttons = await evaluate('Array.from(' + ui(closeDialog) + '.querySelectorAll("button"), button => button.getAttribute("aria-label"))');
    assert.deepEqual(buttons, ['关闭','不保存','取消','保存']);
    await hit('choose ' + option, closeDialog + ' button[aria-label=' + JSON.stringify(option) + ']');
    await until(() => evaluate('!' + ui(closeDialog)), 'the close confirmation resolves');
  }
  async function assertRenderedSelection() {
    const actual = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(paper + ' .word-run[data-echo-word-style]')}), run => {
      const css = getComputedStyle(run);
      return [run.textContent, JSON.parse(run.dataset.echoWordStyle).name, css.color, css.fontWeight,css.fontStyle,run.parentElement.dataset.paragraph];
    })`);
    assert.deepEqual(actual.map(run => run.slice(0,5)), [
      [first, 'Basin Label (2)', 'rgb(58, 81, 111)', '700', 'normal'],
      [last, 'Route Code', 'rgb(35, 118, 76)', '400', 'italic'],
    ]);
    assert.notEqual(actual[0][5], actual[1][5], 'the two selected ranges paste as independent native paragraphs');
    const body = await evaluate(ui(paper) + '.innerText');
    for (const absent of [unneeded, 'Cold gates', 'spare parts', 'Back finish', 'due time', 'Blank register checkpoint.']) assert.ok(!body.includes(absent));
  }

  await resize(1560, 960);
  await openOffice(source, paper);
  await edit();
  await review();
  await select('02', 'Cold gates | '.length, 'Cold gates | '.length + first.length);
  await copyAction('复制当前正文选区');
  await until(() => evaluate('navigator.clipboard.readText().then(value => value === ' + JSON.stringify(first) + ')'),
    'Copy current body selection writes only the chosen source text');
  const one = await readClipboard();
  assert.equal(one.plain, first);
  assert.match(one.html, /Basin Label/u);
  assert.doesNotMatch(one.html, /spare parts|West route map/u);
  await select('02', 'Cold gates | '.length + first.length, 'Omitted stock'.length, '03');
  await copyAction('复制当前正文选区');
  await until(() => evaluate('navigator.clipboard.readText().then(value => value === " | spare parts\\nOmitted stock")'),
    'the partial range copies across exactly one native paragraph boundary');

  await select('04', 'Back finish | '.length, 'Back finish | '.length + last.length);
  await copyAction('收集当前选区');
  await select('02', 'Cold gates | '.length, 'Cold gates | '.length + first.length);
  await copyAction('收集当前选区');
  assert.deepEqual(await collectedText(), [first, last]);
  await select('02', 'Cold gates | B'.length, 'Cold gates | Brass'.length);
  await copyAction('收集当前选区');
  assert.deepEqual(await collectedText(), [first, last], 'overlapping recollection does not duplicate text');
  await evaluate('getSelection().removeAllRanges()');
  await shot('docx-84-nonadjacent-selection-source');
  await copyAction('复制已收集选区');
  await until(() => evaluate('navigator.clipboard.readText().then(value => value === ' + JSON.stringify(first + '\n' + last) + ')'),
    'Copy collected selections writes only the two source ranges, in document order');
  const collected = await readClipboard();
  assert.match(collected.html, /Basin Label[\s\S]*Brass ledger[\s\S]*Route Code[\s\S]*West route map/u);
  assert.doesNotMatch(collected.html, /Omitted stock codes|due time|spare parts/u);
  await until(async () => (await collectedText()).length === 0, 'copy clears the painted collection');

  await toggleMax(false);
  await openOffice(target, paper);
  await edit();
  await hit('activate the document clipboard toolbar', '[role=tab][aria-label="开始"]');
  const original = await currentWord();
  const history = async () => (await host.runtime.dispatch('document.status', { id:await activeDocument() })).cursor;
  const initial = await history();
  await select('12', 0, 'Blank register checkpoint.'.length);
  await hit('reveal the Word paste formats', ribbon + ' button[aria-label="粘贴选项"]');
  await hit('paste collected source ranges as native rich text', menuItem('保留源格式'));
  await until(() => evaluate(ui(paper) + '.innerText.includes(' + JSON.stringify(last) + ')'), 'both collected spans are painted in the native target');
  await assertRenderedSelection();
  await shot('docx-84-native-selected-content');
  assert.equal(await history(),initial+1);
  await mouseClick(ribbon + ' button[aria-label="撤销"]:enabled');
  await until(async()=>await history()===initial,'undo both pasted spans together');
  const undone = await currentWord();
  assert.deepEqual(undone.blocks, original.blocks);
  assert.deepEqual(undone.styleSheet.styles, original.styleSheet.styles);
  await shot('docx-84-undo');
  await mouseClick(ribbon + ' button[aria-label="重做"]:enabled');
  await until(() => evaluate(ui(paper) + '.innerText.includes(' + JSON.stringify(last) + ')'), 'restore both spans');
  assert.equal(await history(),initial+1);
  await assertRenderedSelection();
  const editId = await activeDocument();
  await closeTarget('取消');
  assert.ok(await evaluate('Boolean(' + activeTab(target) + ')'));
  assert.equal((await host.runtime.dispatch('document.status', { id:editId })).dirty, true);
  await assertRenderedSelection();
  await hit('reopen the close prompt with an unsaved change', tab(target) + ' ~ .tab-close');
  await until(() => evaluate('Boolean(' + ui(closeDialog) + ')'), 'close options are offered for the dirty Word tab');
  await shot('docx-84-dirty-tab-close-options');
  await hit('save the draft and close the Word tab', closeDialog + ' .actions button[aria-label="保存"]');
  await until(() => evaluate('!' + ui(tab(target))), 'Save and close removes the original tab after committing the native copy');
  const savedPath = join(project, target);
  const saved = readFileSync(savedPath);
  const archive = unzipSync(saved);
  const main = strFromU8(archive['word/document.xml']);
  const styles = strFromU8(archive['word/styles.xml']);
  assert.match(main, /<w:rStyle w:val="BasinLabel2"\/>[\s\S]*>Brass ledger<[\s\S]*?<\/w:p><w:p[^>]*>[\s\S]*?<w:rStyle w:val="RouteCode"\/>[\s\S]*>West route map</u);
  assert.match(styles, /<w:style [^>]*w:styleId="BasinLabel2"[^>]*>[\s\S]*?<w:name w:val="Basin Label \(2\)"/u);
  assert.match(styles, /<w:style [^>]*w:styleId="RouteCode"[^>]*>[\s\S]*?<w:name w:val="Route Code"/u);
  assert.doesNotMatch(main, /Omitted stock codes|spare parts|due time|Blank register checkpoint/u);

  await host.runtime.dispatch('document.discard', { id:editId });
  await toggleMax(false);
  await openOffice(target, paper);
  assert.notEqual(await activeDocument(), editId);
  await assertRenderedSelection();
  await shot('docx-84-reopened-native-copy');
  if (savedChecklistSamples) copyFileSync(savedPath, join(savedChecklistSamples, 'docx-selection-source-format-saved.docx'));
  passed('DOCX-E272', 'DOCX-V112', 'UI-E051');

  await edit();
  await hit('open the insert ribbon for the disposable draft', '[role=tab][aria-label="插入"]');
  await hit('add a paragraph to the saved Word document', ribbon + ' button[aria-label="插入段落"]');
  await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'), 'the insert paragraph field appears');
  await valueOf('.form-popover textarea', draft);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  assert.ok((await currentWord()).blocks.some(block => block.text === draft));
  await closeTarget('不保存');
  await until(() => evaluate('!' + ui(tab(target))), 'Discard removes the dirty Word tab');
  assert.deepEqual(readFileSync(savedPath), saved);
  await toggleMax(false);
  await openOffice(target, paper);
  await assertRenderedSelection();
  assert.ok(!(await currentWord()).blocks.some(block => block.text === draft));
  passed('DOCX-E023');
  await toggleMax(false);
  await resize(1280, 900);
}
