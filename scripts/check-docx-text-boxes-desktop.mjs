import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const textBoxFixtures = ['docx-71-spillway-textbox-dispatch.docx'];

export async function checkDocxTextBoxes({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, mouseClick, valueOf, toggleMax, resize, waitForForm, project, savedChecklistSamples, ui, call }) {
  const [name] = textBoxFixtures;
  const paper = '.document-body .office-page';
  const frame = label => paper + ' .word-text-box[aria-label=' + JSON.stringify(label) + ']';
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
    await hit('open Word Insert tools for text boxes', tab('插入'));
    await hit('insert a native Word text box', menu('插入文本框'));
    await until(() => evaluate('Boolean(' + ui(field('名称')) + ')'), 'show the native text box form');
    for (const [label, setting] of [['名称', title], ['文本', value], ['宽（pt）', '172'], ['高（pt）', '34']]) {
      await valueOf(field(label), setting);
    }
    await click('.form-popover form button[type=submit]');
    await waitForForm();
    await until(() => evaluate('Boolean(' + ui(frame(title)) + ')'), 'new native text box appears');
    await evaluate(ui(frame(title)) + '.scrollIntoView({ block: "center" })');
  }

  await resize(1600, 1000);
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
  await addBox(heading, 'Awaiting clearance');
  const primary = frame(heading);
  await mouseClick(primary);
  await selected(primary);
  await evaluate(ui(primary) + '.focus({ preventScroll: true })');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'F2', code: 'F2', windowsVirtualKeyCode: 113 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'F2', code: 'F2', windowsVirtualKeyCode: 113 });
  const editor = primary + ' .document-inline-input';
  await until(() => evaluate('Boolean(' + ui(editor) + ')'), 'open direct text editing inside the shape');
  await evaluate(`(() => {
    const editor = ${ui(editor)};
    editor.value = ${JSON.stringify(rows)};
    editor.blur();
  })()`);
  await story(heading, 'Valve opening checked.');
  await addBox(end, '');
  await evaluate(ui(primary) + '.scrollIntoView({ block: "center" })');
  await mouseClick(primary);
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
  await reopenSavedOffice(name, paper);
  await story(heading, 'Valve opening checked.');
  await story(end, 'Approval transferred.');
  await story('Text box Continuation', later);
  await shot('docx-41-native-text-boxes-reopened');
  if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, 'docx-71-textboxes-edited.docx'));
  passed('DOCX-P248', 'DOCX-P249', 'DOCX-E178', 'DOCX-E179');
  await toggleMax(false);
  await resize(1280, 900);
}
