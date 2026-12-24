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
import { copyFileSync } from 'node:fs';
import { join } from 'node:path';

export const commentThreadFixtures = ['docx-27-spillway-relay-comment-threads.docx'];

export async function checkDocxCommentThreads({ openOffice, reopenSavedOffice, saveDocument, activeDocument, host,
  evaluate, until, shot, passed, hit, toggleMax, resize, project, savedChecklistSamples, ui, waitForForm }) {
  const [name] = commentThreadFixtures;
  const pane = '.word-comments';
  const paper = page => `.office-page[data-document-page="${page}"]`;
  const action = label => `button[aria-label="${label}"]:not(:disabled)`;
  const card = id => `[data-word-comment-thread="${id}"]`;
  const marker = id => `[data-word-comment-marker="${id}"]:not([hidden])`;
  const select = id => hit('locate comment ' + id, `[data-word-comment-locate="${id}"]`);
  const active = id => card(id) + '[data-word-comment-active="true"]';
  const assertActive = id => until(() => evaluate(`Boolean(${ui(active(id))})`), 'active Word comment ' + id);
  const next = () => hit('locate next source comment', pane + ' ' + action('下一条批注'));
  const previous = () => hit('locate previous source comment', pane + ' ' + action('上一条批注'));
  const filter = label => hit('show comments filter ' + label, pane + ' ' + action(label));
  const highlightText = () => evaluate(`Array.from(CSS.highlights.get('word-comment-selected') || [], mark => {
    const range = document.createRange();
    range.setStart(mark.startContainer, mark.startOffset);
    range.setEnd(mark.endContainer, mark.endOffset);
    return range.toString();
  })`);
  await resize(1536, 960);
  await openOffice(name, paper(2));
  await hit('show one Word page at a time', '.page-mode-controls button:nth-child(2)');
  await hit('open read-only comments', '.document-reading-controls ' + action('批注窗格'));
  const cardIds = () => evaluate(`Array.from(document.querySelectorAll('[data-word-comment-thread]'), card => card.dataset.wordCommentThread)`);
  assert.deepEqual(await cardIds(), ['42', '90']);
  await filter('全部');
  assert.deepEqual(await cardIds(), ['42', '14', '90', '7']);
  await next();
  await assertActive('42');
  assert.deepEqual(await highlightText(), ['blue relay card and read back the signed waybill']);
  await next();
  await assertActive('14');
  assert.deepEqual(await highlightText(), ['the signed waybill at the service desk']);
  await next();
  await assertActive('90');
  await until(() => evaluate(`!${ui(paper(2))}.hidden && ${ui(paper(1))}.hidden`), 'navigation jumps from page one to page two');
  await next();
  await assertActive('7');
  assert.deepEqual(await highlightText(), ['confirm the guard lock', 'before applying power']);
  await previous();
  await assertActive('90');
  passed('DOCX-E249');
  await select('42');
  await until(() => evaluate(`!${ui(paper(1))}.hidden && ${ui(paper(2))}.hidden && ${ui(marker('42'))}.getAttribute('aria-pressed') === 'true'`),
    'comment card scrolls to its visible range on page one');
  await hit('show continuous Word pages', '.page-mode-controls button:first-child');
  await select('90');
  await until(() => evaluate(`!${ui(paper(1))}.hidden && !${ui(paper(2))}.hidden && ${ui(marker('90'))}.getAttribute('aria-pressed') === 'true'`),
    'comment card keeps the correct anchor in continuous preview');
  assert.deepEqual(await highlightText(), ['the sealed bypass switch']);
  await hit('use the original margin marker', marker('42'));
  await assertActive('42');
  passed('DOCX-R064');
  await shot('checklist-docx-27-read-comments');

  await hit('edit the DOCX while the thread pane is open', '.document-mode[aria-label="编辑"]');
  await hit('open the Word review ribbon', '[role=tab][aria-label="审阅"]');
  const comments = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word.comments;
  const selected = '[data-paragraph="word:para:27000105"]';
  await evaluate(`(() => {
    const paragraph = ${ui(selected)};
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    const at = target => {
      walker.currentNode = paragraph;
      while (walker.nextNode()) {
        const node = walker.currentNode;
        if (target <= node.length) return [node, target];
        target -= node.length;
      }
      throw new Error('Word comment selection is outside its source paragraph');
    };
    const range = window.getSelection();
    range.setBaseAndExtent(...at(65), ...at(30));
    const bounds = paragraph.getBoundingClientRect();
    paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0, clientX: bounds.x + 1, clientY: bounds.y + 1 }));
  })()`);
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  await hit('annotate the selected text across Word runs', action('新建批注'));
  const note = 'Check the spoken relay and waybill wording.';
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const field = form.querySelector('textarea');
    field.value = ${JSON.stringify(note)};
    field.dispatchEvent(new Event('input', { bubbles: true }));
    form.requestSubmit();
  })()`);
  await waitForForm();
  await assertActive('91');
  const root = (await comments()).find(comment => comment.id === '91');
  assert.deepEqual([root.startOffset, root.endOffset, root.text], [30, 65, note]);
  assert.deepEqual(await highlightText(), ['relay card and read back the signed']);
  assert.deepEqual([root.startParagraphId, root.endParagraphId], ['word:para:27000105', 'word:para:27000105']);

  await select('42');
  const input = card('42') + ' textarea';
  const reply = 'I checked the release sheet identifier against the register.';
  await evaluate(`${ui(input)}.value = ${JSON.stringify(reply)}; ${ui(input)}.dispatchEvent(new Event('input', { bubbles: true }));`);
  await hit('send a reply inside the selected thread', card('42') + ' ' + action('发送回复'));
  await until(async () => (await comments()).some(comment => comment.replyToCommentId === '42' && comment.text === reply)
    && await evaluate(`Boolean(${ui('[data-word-comment-reply="92"]')})`), 'native reply appears under its parent');
  await hit('resolve just the selected thread', '[data-word-comment-resolve="42"]');
  await until(async () => (await comments()).find(comment => comment.id === '42').resolved
    && await evaluate(`${ui(card('42'))}.textContent.includes('已解决')`), 'the selected thread becomes resolved');
  await filter('未解决');
  assert.deepEqual(await cardIds(), ['91', '90']);
  await filter('全部');
  await select('14');
  await hit('reopen the other resolved thread', '[data-word-comment-resolve="14"]');
  await until(async () => !(await comments()).find(comment => comment.id === '14').resolved
    && await evaluate(`Boolean(${ui(card('14') + ' textarea')})`), 'the reopened thread accepts replies again');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-27-thread-states-reopened.docx'));
  await reopenSavedOffice(name, paper(1));
  await hit('open the saved comment pane', '.document-reading-controls ' + action('批注窗格'));
  await filter('全部');
  await select('91');
  assert.deepEqual(await highlightText(), ['relay card and read back the signed']);
  const reopened = await comments();
  const savedRoot = reopened.find(comment => comment.id === '91');
  assert.deepEqual([savedRoot.startParagraphId, savedRoot.startOffset, savedRoot.endParagraphId, savedRoot.endOffset, savedRoot.text],
    [root.startParagraphId, root.startOffset, root.endParagraphId, root.endOffset, note]);
  assert.equal(reopened.find(comment => comment.id === '92')?.replyToCommentId, '42');
  assert.equal(reopened.find(comment => comment.id === '92')?.text, reply);
  assert.equal(reopened.find(comment => comment.id === '42')?.resolved, true);
  assert.equal(Boolean(reopened.find(comment => comment.id === '14')?.resolved), false);
  await shot('docx-27-thread-states-reopened');
  passed('DOCX-P234', 'DOCX-A023', 'DOCX-E244', 'DOCX-E245', 'DOCX-E246', 'DOCX-E247', 'DOCX-V111');

  await hit('edit the saved DOCX for deletion', '.document-mode[aria-label="编辑"]');
  await hit('return to the Word review ribbon', '[role=tab][aria-label="审阅"]');
  await select('42');
  await hit('open the individual reply deletion action', '[data-word-comment-reply="43"] ' + action('删除回复'));
  await hit('confirm deleting that reply', '[role=menuitem][aria-label="删除回复"]');
  await until(async () => {
    const current = await comments();
    return !current.some(comment => comment.id === '43') && current.find(comment => comment.id === '44')?.replyToCommentId === '42';
  }, 'deleting one reply keeps the root and its sibling');
  await hit('undo deleting the individual reply', '.office-quick-actions ' + action('撤销'));
  await until(async () => (await comments()).some(comment => comment.id === '43'), 'native undo restores the single reply');
  await select('42');
  await assertActive('42');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  await hit('open the thread deletion action', card('42') + ' ' + action('更多批注操作'));
  await hit('confirm deleting that thread', '[role=menuitem][aria-label="删除批注线程"]');
  const remaining = c => !['42', '43', '44', '92'].some(removed => c.some(comment => comment.id === removed))
    && c.find(comment => comment.id === '18')?.replyToCommentId === '14'
    && c.find(comment => comment.id === '90')?.durableId === '7D27005A';
  try {
    await until(async () => remaining(await comments()) && !(await evaluate(`Boolean(${ui(card('42'))})`)), 'only the selected thread and its replies are removed');
  } catch (error) {
    console.log('Comment removal evidence', (await comments()).map(comment => [comment.id, comment.replyToCommentId, comment.durableId]),
      await evaluate(`Array.from(document.querySelectorAll('[role="alert"], .toast'), node => node.textContent)`));
    throw error;
  }
  await hit('undo deleting the thread in a single native step', '.office-quick-actions ' + action('撤销'));
  await until(async () => (await comments()).some(comment => comment.id === '92'), 'native undo restores the reply and the whole thread');
  await hit('redo deleting the thread in a single native step', '.office-quick-actions ' + action('重做'));
  await until(async () => remaining(await comments()), 'native redo removes the same thread');
  await saveDocument();
  await reopenSavedOffice(name, paper(1));
  assert.ok(remaining(await comments()));
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-27-desktop-saved.docx'));
  await hit('open the reopened comment pane', '.document-reading-controls ' + action('批注窗格'));
  await select('14');
  await shot('checklist-docx-27-edit-comments');
  passed('DOCX-E248');
  await toggleMax(false);
  await resize(1280, 900);
}
