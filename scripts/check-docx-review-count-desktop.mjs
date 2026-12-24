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

const name = 'docx-81-spillway-review-count-and-anchors.docx';
export const reviewCountFixtures = [name];
const paper = page => '.office-page[data-document-page="' + page + '"]';
const paragraphId = number => 'word:para:0000810' + number;
const paragraph = number => '[data-paragraph="' + paragraphId(number) + '"]';
const button = label => 'button[aria-label="' + label + '"]:not(:disabled)';
const countPanel = '[data-word-count-scope]';
const countButton = '.document-ribbon ' + button('字数统计');
const countFields = ['words', 'characters', 'characters-with-spaces'];
const starts = 'Open blue '.length;
const ends = 'Log the verified'.length;
const firstPass = 'relay latch before shift.';
const secondPass = 'Log the verified';
const note = 'Recheck the relay position on this handoff before forwarding.';

export async function checkDocxReviewCount({ openOffice, reopenSavedOffice, saveDocument, activeDocument, evaluate, until,
  shot, passed, hit, mouseClick, call, toggleMax, resize, project, savedChecklistSamples, host, ui, waitForForm }) {
  const edit = async () => {
    await hit('open the native Word editor', 'button.document-mode[aria-label="编辑"]');
    await hit('open the Review ribbon', '[role=tab][aria-label="审阅"]');
  };
  async function key(key, modifiers = 0) {
    const codes = { Escape: 27, F2: 113 };
    for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key, code: key, modifiers, windowsVirtualKeyCode: codes[key] });
    }
  }
  async function select(first, from, last, to) {
    await evaluate(`(() => {
      const node = ${ui(paragraph(first))};
      node.closest('.document-body').focus({preventScroll:true});
      function endpoint(paragraph, offset) {
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT, {
          acceptNode: node => node.parentElement.closest('.word-run') ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT,
        });
        while (walker.nextNode()) {
          const node = walker.currentNode;
          if (offset <= node.length) return [node, offset];
          offset -= node.length;
        }
        throw new Error('Review anchor is outside the rendered source paragraph');
      }
      getSelection().setBaseAndExtent(...endpoint(${ui(paragraph(last))}, ${to}), ...endpoint(node, ${from}));
      const bounds = node.getBoundingClientRect();
      node.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0, clientX: bounds.x+2, clientY: bounds.y+2 }));
    })()`);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  }
  async function count(scope, expected, screenshot) {
    await until(() => evaluate('Boolean(' + ui(countButton) + ')'), 'the Review word count is available');
    await mouseClick(countButton);
    await until(() => evaluate(ui(countPanel) + '?.dataset.wordCountScope === ' + JSON.stringify(scope)),
      scope + ' count is identified in the Review toolbar');
    const values = await evaluate(JSON.stringify(countFields) + '.map(kind => Number(document.querySelector("[data-word-count="+kind+"]").textContent))');
    assert.deepEqual(values, expected);
    if (screenshot) {
      await until(() => evaluate(`(() => {
        const panel = ${ui(countPanel)};
        if (!panel || Number(getComputedStyle(panel).opacity) < .95) return false;
        const bounds = panel.getBoundingClientRect();
        return panel.contains(document.elementFromPoint(bounds.x + 10, bounds.y + 10));
      })()`), 'the Review count panel is visibly painted above the ribbon');
      await shot(screenshot);
    }
    await key('Escape');
    await until(() => evaluate('!' + ui(countPanel)), 'the count popup closes without changing document content');
  }
  async function highlights() {
    return evaluate(`Array.from(CSS.highlights.get('word-comment-selected') || [], item => {
      const range = document.createRange();
      range.setStart(item.startContainer, item.startOffset);
      range.setEnd(item.endContainer, item.endOffset);
      const owner = item.startContainer.parentElement.closest('[data-paragraph]');
      return [owner?.dataset.paragraph, owner?.closest('[data-document-page]')?.dataset.documentPage, range.toString()];
    })`);
  }
  const assertHighlights = async () => assert.deepEqual(await highlights(), [
    [paragraphId(2), '1', firstPass], [paragraphId(3), '1', secondPass],
  ]);
  const currentWord = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.word;

  await resize(1560, 960);
  await openOffice(name, paper(2));
  await edit();
  await select(2, starts, 2, starts + 'relay latch'.length);
  assert.equal(await evaluate('getSelection().toString()'), 'relay latch');
  await count('selection', [2, 10, 11], 'docx-81-review-count-selection');
  await select(2, starts, 3, ends);
  await count('selection', [7, 36, 41]);
  await select(2, starts, 2, starts);
  await count('document', [33, 175, 199]);

  await hit('enter the page editor', paragraph(3));
  await select(3,8,3,22);
  assert.ok(await evaluate('document.activeElement.matches(".document-body[data-word-paper-editor]")'));
  assert.equal(await evaluate('getSelection().toString()'), 'verified latch');
  await count('selection', [2, 13, 14]);

  await select(2, starts, 3, ends);
  await hit('create the comment across the selected native paragraphs', button('新建批注'));
  await evaluate(`(() => {
    const field = ${ui('.form-popover textarea')};
    field.value = ${JSON.stringify(note)};
    field.dispatchEvent(new Event('input', {bubbles:true}));
    field.form.requestSubmit();
  })()`);
  await waitForForm();
  const before = (await currentWord()).comments.find(item => item.text === note);
  assert.ok(before);
  assert.deepEqual([before.startParagraphId, before.startOffset, before.endParagraphId, before.endOffset],
    [paragraphId(2), starts, paragraphId(3), ends]);
  await assertHighlights();
  await saveDocument();

  const archive = unzipSync(readFileSync(join(project, name)));
  const content = strFromU8(archive['word/document.xml']);
  const comments = strFromU8(archive['word/comments.xml']);
  const nativeParagraph = number => content.match(new RegExp('<w:p [^>]*w14:paraId="0000810' + number + '"[^>]*>[\\s\\S]*?<\\/w:p>', 'u'))?.[0];
  assert.ok(nativeParagraph(2)?.includes('<w:commentRangeStart w:id="' + before.id + '"/>'));
  assert.ok(nativeParagraph(3)?.includes('<w:commentRangeEnd w:id="' + before.id + '"/>'));
  assert.ok(nativeParagraph(3)?.includes('<w:commentReference w:id="' + before.id + '"/>'));
  assert.ok(nativeParagraph(2)?.includes('<w:color w:val="225787"'));
  assert.doesNotMatch(nativeParagraph(5), /<w:comment/u);
  assert.ok(comments.includes(note));
  await reopenSavedOffice(name, paper(2));
  await hit('open the reopened Word comment pane', '.document-reading-controls ' + button('批注窗格'));
  await hit('locate the saved paragraph anchor from the review card', '[data-word-comment-locate="' + before.id + '"]');
  await assertHighlights();
  assert.match(await evaluate(ui('[data-word-comment-thread="' + before.id + '"] .word-comment-text') + '.textContent'), /Recheck the relay position/u);
  await shot('docx-81-reopened-paragraph-comment');
  await edit();
  await select(2, starts, 2, starts + 'relay latch'.length);
  await until(() => evaluate('!document.querySelector("button.document-mode[aria-busy=true]")'), 'edit transition settled');
  assert.equal(await evaluate('getSelection().toString()'), 'relay latch');
  await count('selection', [2, 10, 11]);
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-review-count-and-anchors-saved.docx'));
  passed('DOCX-E274', 'DOCX-V111');
  await toggleMax(false);
  await resize(1280, 900);
}
