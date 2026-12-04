import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { fieldCases, fieldsFixtures } from './docx-field-cases.mjs';

export { fieldsFixtures };

export async function checkDocxFields({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, toggleMax,
  resize, project, savedChecklistSamples, waitForForm, ui, call }) {
  const [name] = fieldsFixtures;
  const surface = '.office-page[data-document-page="1"]';
  await resize(1600, 1000);
  await openOffice(name, surface);
  const lineExpression = label => `Array.from(document.querySelectorAll('.document-body .office-page p[data-paragraph]'))
    .find(paragraph => paragraph.textContent.startsWith(${JSON.stringify(label + ':')}))`;
  const line = label => evaluate(`${lineExpression(label)}?.innerText.trim()`);
  const waitForValue = async (label, result) => {
    const expected = (label + ': ' + result).trim();
    await until(async () => await line(label) === expected, 'visible Word field ' + expected);
  };
  const command = (label, selector = 'button') => selector + '[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const enter = async () => {
    await hit('Word native field editor', command('编辑', 'button.document-mode'));
    await hit('references ribbon', '[role=tab][aria-label="引用"]');
  };
  const selectFieldForm = async (label, instruction, args = {}) => {
    await hit(label, command(label));
    const form = ui('.form-popover form');
    await until(() => evaluate('Boolean(' + form + ')'), 'field form ' + label);
    await evaluate(`(() => {
      const form = ${form};
      const select = form.querySelector('select[aria-label="域"]');
      const option = Array.from(select.options).find(item => item.text === ${JSON.stringify(instruction)});
      if (!option) throw new Error('Missing field option ' + ${JSON.stringify(instruction)});
      select.value = option.value;
      for (const [name, value] of Object.entries(${JSON.stringify(args)})) {
        form.querySelector('[aria-label=' + JSON.stringify(name) + ']').value = value;
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  await waitForValue('Author', 'Pending');
  await waitForValue('Printed page', '8');
  await waitForValue('Reserve page', '7');
  await enter();
  await hit('show field instructions in the paper', command('显示域代码'));
  await until(() => evaluate(`${lineExpression('Author')}?.querySelector('[data-word-field-code]')?.textContent === '{ AUTHOR }'`),
    'simple field renders its instruction');
  await until(() => evaluate(`${/\{ IF .+ \}/u}.test(${lineExpression('Conditional')}?.querySelector('[data-word-field-code]')?.textContent ?? '')`),
    'a native complex field also renders its instruction');
  await shot('docx-37-field-codes');
  await hit('show field results in the paper', command('显示域代码'));
  await waitForValue('Author', 'Pending');
  passed('DOCX-E216');
  await selectFieldForm('更新选定域', 'AUTHOR');
  await waitForValue('Author', 'Rina Patel');
  await waitForValue('Created', 'Pending');
  passed('DOCX-E218');
  await hit('recalculate the actual fields on all physical pages', command('更新所有正文域'));

  const fixedValues = fieldCases.filter(([,label]) => label !== 'Live date' && label !== 'Live time');
  await until(() => evaluate(`(() => {
    const nodes = [...document.querySelectorAll('.document-body .office-page [data-paragraph]')];
    return ${JSON.stringify(fixedValues.map(([,label,,value]) => (label + ': ' + value).trim()))}
      .every(value => nodes.some(node => node.innerText.trim() === value));
  })()`), 'all canonical field results paint in the actual document');
  await until(() => evaluate(`${/Live date: \d{4}-\d{2}-\d{2}$/u}.test(${lineExpression('Live date')}?.innerText.trim() ?? '')
    && ${/Live time: \d{2}:\d{2}:\d{2}$/u}.test(${lineExpression('Live time')}?.innerText.trim() ?? '')`), 'dynamic date and time paint with the authored formats');
  await waitForValue('Locked author', 'Locked witness');
  await waitForValue('Missing variable', 'Historic value');
  const linkExpression = `${lineExpression('Calibration link')}?.querySelector('.office-word-link')`;
  assert.equal(await evaluate(`${linkExpression}?.getAttribute('href')`), 'https://example.org/calibration');
  passed('DOCX-V045');

  await selectFieldForm('修改超链接域目标', 'HYPERLINK "https://example.org/calibration"', { '目标地址或书签': '#ReserveRecord' });
  await until(() => evaluate(`${linkExpression}?.dataset.wordBookmarkRef === 'ReserveRecord'`), 'the new bookmark route paints as a native link');
  passed('DOCX-E201');
  await selectFieldForm('锁定或解锁域', 'REVNUM', { 状态: 'lock' });
  await hit('the locked revision no longer appears in the update selection', command('更新选定域'));
  assert.equal(await evaluate(`Array.from(${ui('.form-popover select[aria-label="域"]')}.options).some(option => option.text === 'REVNUM')`), false);
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await until(() => evaluate('!' + ui('.form-popover')), 'close the update form');

  const signoff = '.document-body .office-page[data-document-page="3"] p[data-paragraph]';
  await until(() => evaluate(`(() => {
    const line = [...document.querySelectorAll(${JSON.stringify(signoff)})].find(p => p.textContent.startsWith('Inspected by'));
    if (!line) return false;
    line.scrollIntoView({ block: 'center' });
    const selection = getSelection();
    const range = document.createRange();
    range.selectNodeContents(line);
    range.collapse(false);
    selection.removeAllRanges();
    selection.addRange(range);
    line.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
    return line.classList.contains('office-active-object');
  })()`), 'place the Word insertion point at the end of the signoff');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  await hit('insert a native dynamic date at the signoff', command('动态日期'));
  await until(() => evaluate(`[...document.querySelectorAll(${JSON.stringify(signoff)})].some(p =>
    p.textContent.startsWith('Inspected by') && ${/\d{4}-\d{2}-\d{2}/u}.test(p.textContent))`), 'rendered native dynamic date in the edited signoff');
  await saveDocument();
  await reopenSavedOffice(name, surface);
  await waitForValue('Author', 'Rina Patel');
  await waitForValue('Conditional', 'Ready');
  await waitForValue('Reserve page', '7');
  assert.equal(await evaluate(`${linkExpression}?.dataset.wordBookmarkRef`), 'ReserveRecord');
  const file = join(project, name);
  const parts = unzipSync(readFileSync(file));
  const xml = Buffer.from(parts['word/document.xml']).toString();
  assert.match(xml, /w:instr="REVNUM"[^>]*w:fldLock="1"/u);
  assert.match(xml, /Inspected by[^<]*<\/w:t>[\s\S]{0,220}w:instr="DATE \\@ &quot;yyyy-MM-dd&quot;"/u);
  await shot('docx-37-field-results-on-reopen');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-40-fields-edited.docx'));
  passed(...fieldCases.map(([id]) => 'DOCX-' + id), 'DOCX-E202', 'DOCX-E217');
  await toggleMax(false);
  await resize(1280, 900);
}
