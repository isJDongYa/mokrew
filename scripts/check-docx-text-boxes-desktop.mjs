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

export const textBoxFixtures = ['docx-71-spillway-textbox-dispatch.docx'];

export async function checkDocxTextBoxes({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, mouseClick, valueOf, toggleMax, resize, waitForForm, project, savedChecklistSamples, ui, call }) {
  const [name] = textBoxFixtures;
  const paper = '.document-body .office-page';
  const created = new Map();
  const frame = label => created.get(label) ?? paper + ' .word-text-box[aria-label=' + JSON.stringify(label) + ']';
  const tab = label => '[role=tab][aria-label=' + JSON.stringify(label) + ']';
  const menu = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const field = label => '.form-popover [aria-label=' + JSON.stringify(label) + ']';
  const heading = 'Dispatch handover';
  const end = 'Handover continuation';
  const before = 'Valve clearance logged at intake.';
  const later = 'Record the approval date.';
  const rows = 'Valve opening checked.\nMeter seal accepted.\nApproval transferred.';
  const source = join(project, name);
  const selected = el => until(() => evaluate('Boolean(' + ui(el + '[data-selected]') + ')'), 'select the intended editable box');

  async function story(label, expected) {
    await until(() => evaluate(`(() => {
      const node = ${ui(frame(label))};
      return node?.getBoundingClientRect().width > 100
        && node.querySelector('.word-text-box-story')?.innerText.includes(${JSON.stringify(expected)});
    })()`), 'show the actual text-box content ' + expected);
  }
  async function addBox(title, value) {
    await mouseClick(paper + ' p[data-paragraph="word:para:E0000001"]');
    await until(() => evaluate('Boolean(' + ui('.document-ribbon [data-office-tab=insert]') + ')'), 'show Insert on the ribbon');
    await mouseClick('.document-ribbon [data-office-tab=insert]');
    await until(() => evaluate('Boolean(' + ui(menu('插入文本框')) + ')'), 'show the text box placement command');
    await mouseClick(menu('插入文本框'));
    const boxes = () => evaluate(`Array.from(document.querySelectorAll('.office-page [data-word-text-box]'), el => el.dataset.wordTextBox)`);
    const previous = await boxes();
    await until(() => evaluate("Boolean(document.querySelector('[data-word-place-text-box]'))"), 'arm placement on paper');
    const rect = await evaluate(`(() => {
      const page = document.querySelector('.document-body .office-page');
      const r = page.getBoundingClientRect();
      const unit = r.width / page.offsetWidth / .75;
      return { x:r.left + .59 * r.width, y:r.top + r.height * ${created.size ? .45 : .35},
        w:172 * unit, h:34 * unit };
    })()`);
    const send = (type,x,y) => call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    await send('mousePressed',rect.x,rect.y);
    await send('mouseMoved',rect.x+rect.w,rect.y+rect.h);
    await send('mouseReleased',rect.x+rect.w,rect.y+rect.h);
    await until(async () => (await boxes()).some(id => !previous.includes(id)), 'insert a new floating text box');
    const id = (await boxes()).find(id => !previous.includes(id));
    created.set(title, paper + ' .word-text-box[data-word-text-box=' + JSON.stringify(id) + ']');
    await until(() => evaluate('Boolean(' + ui(frame(title) + '[data-word-text-edit]') + ')'), 'place the caret in the new box');
    if (value) {
      await call('Input.insertText', {text:value});
      await story(title, value);
    }
  }

  await resize(1760, 1002);
  await openOffice(name, paper);
  await story('Text box Start of flow', before);
  await story('Text box Continuation', later);
  assert.equal(await evaluate(ui(frame('Text box Start of flow')) + '.dataset.textBoxStory'), '7');
  assert.equal(await evaluate(ui(frame('Text box Continuation')) + '.dataset.textBoxSequence'), '1');
  assert.equal(await evaluate(ui(frame('Text box Start of flow')) + '.innerText.includes(' + JSON.stringify(later) + ')'), false);
  await story('Text box Shift tag', 'Watcher');
  assert.equal(await evaluate(ui(frame('Text box Shift tag')) + '.querySelector(".word-text-box-story").style.writingMode'), 'vertical-lr');
  assert.equal(await evaluate('getComputedStyle(' + ui(frame('Text box Start of flow')) + ').paddingLeft'), '20px');
  await shot('docx-41-source-linked-boxes');

  await hit('edit text boxes in the native Word editor', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.document-ribbon [data-office-tab=insert]') + ')'), 'load Word editing tools');
  await addBox(heading, 'Awaiting clearance');
  const primary = frame(heading);
  const press = async (key, code, windowsVirtualKeyCode) => {
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent', {type,key,code,windowsVirtualKeyCode});
  };
  await press('Escape','Escape',27);
  await selected(primary);
  await evaluate(ui(primary) + '.focus({ preventScroll: true })');
  await press('F2','F2',113);
  await until(() => evaluate('Boolean(' + ui(primary + '[data-word-text-edit]') + ')'), 'open direct text editing inside the shape');
  await evaluate(`(() => {
    const p = ${ui(primary + ' [data-word-paper-text]')};
    const range = document.createRange();
    range.selectNodeContents(p);
    const selection = window.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
  })()`);
  for (const [i,text] of rows.split('\n').entries()) {
    if (i) {
      await press('Enter','Enter',13);
      await until(() => evaluate(`(${ui(primary)})?.querySelectorAll('[data-word-paper-text]').length === ${i+1}`), 'insert a new paragraph in the box');
    }
    await call('Input.insertText',{text});
    await story(heading,text);
  }
  await press('Escape','Escape',27);
  await addBox(end, '');
  await press('Escape','Escape',27);
  await evaluate(ui(primary) + '.scrollIntoView({ block: "center" })');
  // The interior owns the text caret. Escape promotes it to the frame.
  await mouseClick(primary);
  if (await evaluate('Boolean(' + ui(primary + '[data-word-text-edit]') + ')')) await press('Escape','Escape',27);
  await selected(primary);
  await hit('display the native link controls', tab('文本框'));
  await hit('link to the newly added empty text box', menu('链接到空文本框'));
  await until(() => evaluate('Boolean(' + ui(field('目标文本框')) + ')'), 'show the real text box choice');
  const otherId = await evaluate(ui(frame(end)) + '.dataset.wordTextBox');
  await valueOf(field('目标文本框'), otherId);
  await click('.form-popover form button[type=submit]');
  await waitForForm();
  await story(end, 'Approval transferred.');
  assert.equal(await evaluate(ui(primary) + '.innerText.includes("Approval transferred.")'), false);
  await saveDocument();
  const saved = unzipSync(readFileSync(source));
  const xml = Buffer.from(saved['word/document.xml']).toString();
  assert.match(xml, /<[\w.-]+:linkedTxbx[^>]*id="[^"]+"[^>]*seq="1"/u);
  assert.equal((xml.match(/Approval transferred\./gu) ?? []).length, 1);
  const storyId = await evaluate(ui(primary) + '.dataset.textBoxStory');
  assert.ok(storyId && storyId !== '7');
  await reopenSavedOffice(name, paper);
  // Read mode exposes native story and sequence, not editing-only handles.
  for (const [sequence,label] of [heading,end].entries()) {
    created.set(label, paper + ' [data-text-box-story="' + storyId + '"][data-text-box-sequence="' + sequence + '"]');
  }
  await story(heading, 'Valve opening checked.');
  await story(end, 'Approval transferred.');
  await story('Text box Continuation', later);
  await shot('docx-41-native-text-boxes-reopened');
  if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, 'docx-71-textboxes-edited.docx'));
  passed('DOCX-P248', 'DOCX-P249', 'DOCX-E178', 'DOCX-E179');
  await toggleMax(false);
  await resize(1280, 900);
}
