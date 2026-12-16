import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { recipientRuleFixtures } from './docx-recipient-rules-cases.mjs';

export { recipientRuleFixtures };

export async function checkDocxRecipientRules(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, toggleMax,
    resize, project, savedChecklistSamples, ui, call } = context;
  const [standard, legacy, csv] = recipientRuleFixtures;
  const pane = '.office-page';
  const body = '.document-body ' + pane;
  const panel = '.word-merge-recipient-panel';
  const control = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const row = index => panel + ' [data-word-merge-recipient="' + index + '"] input[type="checkbox"]';
  const chooseMailings = async () => {
    const edit='button.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean('+ui(edit)+')')) await hit('Open editable Word template',edit);
    await hit('Open command tab','[data-office-tab="reference"]');
    await clickWordRibbon(context,'button[aria-label="打开邮件合并"]');
  };
  const openRecipients = async () => {
    await hit('Open the embedded recipient list', control('收件人表'));
    await until(() => evaluate(`(() => {
      const listing = ${ui(panel)};
      return listing && getComputedStyle(listing).visibility === 'visible'
        && Number(getComputedStyle(listing).opacity) > .98 && /\\d+\\s*\\/\\s*4/u.test(listing.innerText);
    })()`), 'The recipient table is visible and has four explicit source records');
  };
  const close = async () => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    await until(() => evaluate('!' + ui(panel)), 'The recipient table closes');
  };
  const included = () => evaluate(`[...document.querySelectorAll('.word-merge-recipient-panel tbody input')]
    .map(input => input.checked)`);
  const expectRecipient = (name, sourceOrdinal) => until(() => evaluate(`(() => {
    const content = ${ui(body)}?.innerText;
    return content?.includes(${JSON.stringify('Recipient: ' + name)})
      && content.includes(${JSON.stringify('Source number: ' + sourceOrdinal)});
  })()`), 'Page preview follows the native included recipients');
  const toggle = async (index, checked) => {
    await hit('Change native recipient selection', row(index) + ':not(:disabled)');
    await until(() => evaluate(`${ui(row(index) + ':not(:disabled)')}?.checked === ${checked}`), 'Native recipient selection commits into the draft');
  };

  await resize(1750, 1000);
  await openOffice(legacy, pane);
  await chooseMailings();
  await openRecipients();
  assert.deepEqual(await included(), [true, true, false, true]);
  await shot('docx-78-legacy-recipient-rules');
  await close();
  await toggleMax(false);

  await openOffice(standard, pane);
  await chooseMailings();
  await openRecipients();
  assert.deepEqual(await included(), [true, false, true, true]);
  await shot('docx-78-imported-keyed-recipient-selection');
  await close();
  await hit('Preview included recipients', control('预览合并结果'));
  await expectRecipient('Asha Lane', 1);
  await hit('Go to the next included recipient', control('下一收件人'));
  await expectRecipient('Cleo Ford', 3);
  await hit('Return to native template content', control('预览合并结果'));

  await openRecipients();
  await toggle(1, true);
  await toggle(2, false);
  assert.deepEqual(await included(), [true, true, false, true]);
  await close();
  await saveDocument();
  const saved = readFileSync(join(project, standard));
  const archive = unzipSync(saved);
  const rules = Buffer.from(archive['word/recipientData.xml']).toString();
  assert.match(rules, /<w:active w:val="0"\/>/u);
  assert.match(rules, /<w:uniqueTag w:val="RC0zQw=="\/>/u);
  assert.deepEqual(Buffer.from(archive['word/mailMerge/' + csv]), readFileSync(join(project, csv)));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-78-saved-recipient-selection.docx'), saved);
  }
  await reopenSavedOffice(standard, pane);
  await chooseMailings();
  await openRecipients();
  assert.deepEqual(await included(), [true, true, false, true]);
  await shot('docx-78-reopened-recipient-selection');
  await close();
  await hit('Preview after reopening native file', control('预览合并结果'));
  await expectRecipient('Asha Lane', 1);
  await hit('Select the newly enabled second record', control('下一收件人'));
  await expectRecipient('Bo Chen', 2);
  await hit('Skip the newly excluded third record', control('下一收件人'));
  await expectRecipient('Denu Ali', 4);
  await shot('docx-78-reopened-selected-letter');
  await toggleMax(false);
  passed('DOCX-P225');
}

export const mergeDetachFixtures = [recipientRuleFixtures[0]];
export async function checkDocxMergeDetach(context) {
  const {setup} = await import('./check-docx-region-transfer-desktop.mjs');
  const {resize, mouseClick, evaluate, until, shot, passed} = context;
  const d = await setup(context,mergeDetachFixtures[0],'merge-detach');
  await resize(1840,1050);
  const ribbon = '.document-ribbon:not([hidden]) ';
  const button = name => 'button[aria-label='+JSON.stringify(name)+']';
  const paper = '.document-body .office-page';
  const visible = text => until(() => evaluate('document.querySelector('+JSON.stringify(paper)+')?.innerText.includes('+JSON.stringify(text)+')'),text);
  const disconnect = button('断开收件人数据源');
  const disconnected = async () => {
    await visible('Recipient: Template name');
    assert.equal((await d.word()).mailMergeSource,undefined);
    assert.equal(await evaluate('Boolean(document.querySelector("[data-word-merge-position]"))'),false);
    for(const name of ['收件人表','预览合并结果','生成一个文档','生成独立文档','断开收件人数据源'])
      await d.observe(ribbon + button(name) + ':disabled');
    await d.observe(ribbon + button('选择收件人数据源') + ':enabled');
  };
  await mouseClick('[data-office-tab="reference"]');
  await clickWordRibbon(context,button('打开邮件合并'));
  await clickWordRibbon(context,button('预览合并结果'));
  await visible('Recipient: Asha Lane');
  await clickWordRibbon(context,button('下一收件人'));
  await visible('Recipient: Cleo Ford');
  await d.count(0);
  await d.step('preview',{selected:3});
  // An independent AST edit while the mailings tab is previewing a row.
  const id = await context.activeDocument();
  await context.host.runtime.dispatch('document.command', { id, revision:(await d.status()).revision,
    command:{kind:'word.setMailMergeRecipientIncluded',ordinal:2,include:false} });
  await d.count(1);
  await visible('Recipient: Template name');
  await until(() => evaluate('!document.querySelector("[data-word-merge-position]")'),'old preview closes on concurrent change');
  assert.deepEqual((await d.word()).mailMergeSource.excludedRecords,[1,2]);
  await d.step('stale selection cleared');
  await d.back('撤销',0);
  assert.deepEqual((await d.word()).mailMergeSource,d.original.mailMergeSource);
  await clickWordRibbon(context,button('预览合并结果'));
  await visible('Recipient: Asha Lane');
  await clickWordRibbon(context,button('下一收件人'));
  await visible('Recipient: Cleo Ford');
  await shot('merge-detach-before');
  await clickWordRibbon(context,disconnect);
  await d.count(1);
  await disconnected();
  await d.step('detached');
  await shot('merge-detach-after');
  await d.back('撤销',0);
  await d.observe(ribbon + disconnect + ':enabled');
  assert.deepEqual((await d.word()).mailMergeSource,d.original.mailMergeSource);
  await visible('Recipient: Template name');
  await d.back('重做',1);
  await disconnected();
  const saved=await d.save(/^(?:word\/(?:settings\.xml|_rels\/settings\.xml\.rels|mailMerge\/.*|recipientData\.xml)|\[Content_Types\]\.xml)$/u);
  assert.deepEqual(saved['word/document.xml'],d.before['word/document.xml']);
  assert.doesNotMatch(Object.values(saved).map(bytes=>Buffer.from(bytes).toString()).join(''),/mailMergeSource|recipientData|Asha Lane|Cleo Ford|dispatch-list\.csv/iu);
  assert.equal((await d.word()).mailMergeSource,undefined);
  await visible('Recipient: Template name');
  passed('FD-15');
}
