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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { clock, fieldFormatCopy, formatFixtures, formats } from './docx-field-format-cases.mjs';
import { assertTestCopy } from './check-docx-t021-desktop.mjs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { addedBookmark, bookmarkLink, fieldCases, fieldsFixtures } from './docx-field-cases.mjs';

const { createDocxDocumentSession } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

export { fieldsFixtures };

function savedTimestamp(path, earliest) {
  const session=createDocxDocumentSession(path,readFileSync(path));
  try {
    const timestamp=session.read({scope:'package',id:'docProps/core.xml'}).word.part.coreProperties.modified;
    assert.ok(Date.parse(timestamp)>=earliest && Date.parse(timestamp)<=Date.now(),timestamp);
    return timestamp;
  } finally {session.close()}
}

export async function checkDocxFields(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, toggleMax,
  resize, project, savedChecklistSamples, waitForForm, ui, call } = context;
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
  // Narrow ribbons collapse the Fields group. A synthetic click on its
  // hidden original button has no live anchor for the popover.
  const { command:fieldCommand }=localDocxDriver(context);
  const selectFieldForm = async (label, instruction, args = {}) => {
    await fieldCommand(label);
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
  await fieldCommand('更新所有正文域');

  const fixedValues = fieldCases.filter(([,label]) => label !== 'Live date' && label !== 'Live time');
  const waitForFixedValues = modified => until(() => evaluate(`(() => {
    const nodes = [...document.querySelectorAll('.document-body .office-page [data-paragraph]')];
    return ${JSON.stringify(fixedValues.map(([,label,code,value]) => (label + ': ' + (modified && code==='SAVEDATE' ? modified : value)).trim()))}
      .every(value => nodes.some(node => node.innerText.trim() === value));
  })()`), 'all canonical field results paint in the actual document');
  await waitForFixedValues();
  await until(() => evaluate(`${/Live date: \d{4}-\d{2}-\d{2}$/u}.test(${lineExpression('Live date')}?.innerText.trim() ?? '')
    && ${/Live time: \d{2}:\d{2}:\d{2}$/u}.test(${lineExpression('Live time')}?.innerText.trim() ?? '')`), 'dynamic date and time paint with the authored formats');
  const savedDate = await line('Live date');
  const savedTime = await line('Live time');
  await waitForValue('Locked author', 'Locked witness');
  await waitForValue('Missing variable', 'Historic value');
  const linkExpression = `${lineExpression('Calibration link')}?.querySelector('.office-word-link')`;
  assert.equal(await evaluate(`${linkExpression}?.getAttribute('href')`), 'https://example.org/calibration');
  passed('DOCX-V045');

  await selectFieldForm('修改超链接域目标', 'HYPERLINK "https://example.org/calibration"', { '目标地址或书签': '#ReserveRecord' });
  await until(() => evaluate(`${linkExpression}?.dataset.wordBookmarkRef === 'ReserveRecord'`), 'the new bookmark route paints as a native link');
  passed('DOCX-E201');
  await selectFieldForm('锁定或解锁域', 'REVNUM', { 状态: 'lock' });
  await fieldCommand('更新选定域');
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
  await fieldCommand('动态日期');
  await until(() => evaluate(`[...document.querySelectorAll(${JSON.stringify(signoff)})].some(p =>
    p.textContent.startsWith('Inspected by') && ${/\d{4}-\d{2}-\d{2}/u}.test(p.textContent))`), 'rendered native dynamic date in the edited signoff');
  const earliest = Date.now();
  await saveDocument();
  const modified = savedTimestamp(join(project,name),earliest);
  await reopenSavedOffice(name, surface);
  await waitForFixedValues(modified.slice(0,16).replace('T',' '));
  assert.equal(await line('Live date'), savedDate);
  assert.equal(await line('Live time'), savedTime);
  await waitForValue('Missing variable', 'Historic value');
  assert.equal(await evaluate(`${linkExpression}?.dataset.wordBookmarkRef`), 'ReserveRecord');
  const file = join(project, name);
  const parts = unzipSync(readFileSync(file));
  const xml = Buffer.from(parts['word/document.xml']).toString();
  assert.match(xml, /w:instr="REVNUM"[^>]*w:fldLock="1"/u);
  assert.match(xml, /Inspected by[^<]*<\/w:t>[\s\S]{0,220}w:instr="DATE \\@ &quot;yyyy-MM-dd&quot;"/u);
  await shot('docx-37-field-results-on-reopen');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-40-fields-edited.docx'));
  passed(...fieldCases.map(([id]) => 'DOCX-' + id), 'DOCX-E202', 'DOCX-E217', 'DOCX-R060');
  await toggleMax(false);
  await checkDocxBookmarkLinks(context, surface);
  await resize(1280, 900);
}

async function checkDocxBookmarkLinks({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, toggleMax,
  project, savedChecklistSamples, waitForForm, ui, call }, surface) {
  const command = (label, selector = 'button') => selector + '[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const nameWithBookmark = fieldsFixtures[1];
  const internalLink = 'a[data-word-bookmark-ref="CalibrationProcedure"]';
  const externalLink = 'a.office-word-link[href=' + JSON.stringify(bookmarkLink) + ']';
  await openOffice(nameWithBookmark, surface);
  await hit('follow the existing internal document hyperlink', internalLink);
  await until(() => evaluate('getSelection()?.toString() === "Gauge observation"'), 'the document link selects its bookmark');
  await hit('edit bookmarks and links', command('编辑', 'button.document-mode'));
  await hit('activate the insert ribbon', '[role=tab][aria-label="插入"]');
  const select = (prefix, end) => evaluate(`new Promise(resolve => {
    const paragraph = [...document.querySelectorAll('.document-body .office-page p[data-paragraph]')]
      .find(item => item.textContent.startsWith(${JSON.stringify(prefix)}));
    const node = paragraph.firstElementChild.firstChild;
    const range = document.createRange();
    range.setStart(node, 0);
    range.setEnd(node, ${end});
    const selection = getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
    paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
    requestAnimationFrame(() => requestAnimationFrame(() => resolve(paragraph.classList.contains('office-active-object'))));
  })`).then(active => assert.equal(active, true, 'the proper Word paragraph must own the selection'));
  async function setInsertField(label, field, value) {
    const selector = command(label);
    await until(() => evaluate('Boolean(' + ui(selector) + ')'), label);
    const group = await evaluate(ui(selector) + '?.closest("[data-office-group]")?.dataset.officeGroup');
    if (group === 'hidden') {
      await hit('open the ribbon overflow', '.office-group-overflow:not([hidden])');
      await hit('open illustrations and links', '[role=menuitem][aria-label="插图与链接"]');
    } else if (group === 'compact') {
      await hit('open the compact illustrations and links group', '.office-group-trigger[aria-label="插图与链接"]:not([inert])');
    }
    await hit('open ' + label, (group === 'inline' ? '' : '.office-group-popup ') + selector);
    if (label === '链接') {
      const dialog = 'dialog.word-link-dialog[open]';
      const address = dialog + ' input[aria-label=' + JSON.stringify(field) + ']';
      await until(() => evaluate('Boolean(' + ui(address) + ')'), 'hyperlink address');
      await hit('enter the external link address', address);
      await call('Input.insertText', { text: value });
      await hit('apply the hyperlink', dialog + ' button[type=submit]:enabled');
      await until(() => evaluate('!' + ui(dialog)), 'hyperlink dialog closes');
      return;
    }
    const form = '.form-popover form';
    const name = form + ' input[aria-label=' + JSON.stringify(field) + ']';
    const submit = form + ' button[type=submit]';
    await until(() => evaluate('Boolean(' + ui(name) + ')'), label + ' form');
    assert.equal(await evaluate(ui(submit) + '.disabled'), true, 'a blank bookmark must not be accepted');
    await hit('focus the bookmark name', name);
    await call('Input.insertText', { text: value });
    await until(() => evaluate('!' + ui(submit) + '.disabled'), 'a valid bookmark enables Add');
    await hit('add the bookmark to the selected paragraph', submit);
    await waitForForm();
  }
  await select('Review the record', 0);
  await setInsertField('书签', '书签名', addedBookmark);
  await select('Record the transferred', 'Record'.length);
  await setInsertField('链接', '网址', bookmarkLink);
  await until(() => evaluate(ui(externalLink) + '?.textContent === "Record"'), 'external link paints over selected text');
  await saveDocument();
  await reopenSavedOffice(nameWithBookmark, surface);
  await until(() => evaluate(ui(externalLink) + '?.textContent === "Record"'), 'the external link reopens at the selected text');
  await hit('follow the internal link after reopening', internalLink);
  await until(() => evaluate('getSelection()?.toString() === "Gauge observation"'), 'the original internal link still navigates');
  await hit('open document navigation', 'button[aria-label="文档导航"][aria-pressed="false"]');
  const bookmarkNavigation = '[data-word-bookmark=' + JSON.stringify(addedBookmark) + ']';
  await hit('navigate to the newly saved bookmark', bookmarkNavigation);
  if (savedChecklistSamples) copyFileSync(join(project, nameWithBookmark), join(savedChecklistSamples, 'docx-16-links-and-bookmark-edited.docx'));
  await until(() => evaluate(`(() => {
    const selection = getSelection();
    const containing = selection.anchorNode instanceof Element ? selection.anchorNode : selection.anchorNode?.parentElement;
    const paragraph = containing?.closest('p[data-paragraph]');
    if (!selection.isCollapsed || !paragraph?.textContent.startsWith('Review the record')) return false;
    const before = document.createRange();
    before.selectNodeContents(paragraph);
    before.setEnd(selection.anchorNode, selection.anchorOffset);
    return before.toString() === '';
  })()`), 'the bookmark reopens at the original caret');
  await shot('docx-16-links-and-bookmark-reopened');
  passed('DOCX-P197', 'DOCX-P198', 'DOCX-E200');
  await toggleMax(false);
}

export { formatFixtures };
export async function checkFieldFormats(context) {
  const {project,resize,evaluate,shot,until,saveDocument,reopenSavedOffice,activeDocument,host,passed}=context;
  const {scenario,status,history,record,word}=localDocxDriver(context);
  const name=formatFixtures[0];
  const source=assertTestCopy(project,name);
  const path=join(project,name);
  writeFileSync(path,fieldFormatCopy(readFileSync(path),true));
  await resize(1700,1090);
  await scenario(name);
  const expected=formats.map(row=>row[2]);
  const original=expected.map(()=>'OLD');
  const reports=[];
  const verify=async (step,values)=>{
    const observed=await until(async()=>{
      const list=await evaluate('('+function(){
        return [...document.querySelectorAll('.document-body .office-page [data-word-field-id]')].map(span=>{
          const style=getComputedStyle(span);
          return {id:span.dataset.wordFieldId,shown:span.innerText,weight:style.fontWeight,style:style.fontStyle,color:style.color,
            page:span.closest('[data-document-page]').dataset.documentPage};
        });
      }+')()');
      return JSON.stringify(list.map(r=>r.shown))===JSON.stringify(values)&&list;
    },'all formatted values on the paper after '+step);
    const snapshot=(await word()).fields;
    assert.deepEqual(snapshot.map(f=>f.result),values);
    assert.deepEqual(snapshot.map(f=>f.id),observed.map(r=>r.id));
    assert.deepEqual(snapshot.map(f=>f.instruction),formats.map(row=>row[1]));
    if(values===expected) {
      assert.ok(Number(observed[18].weight)>=600);
      assert.equal(observed[18].color,'rgb(23, 92, 145)');
      assert.equal(observed[19].color,'rgb(155, 50, 83)');
      assert.equal(observed[19].style,'italic');
      assert.equal(snapshot.at(-1).dirty,true);
    }
    const {revision,cursor,dirty}=await status();
    reports.push({step,revision,cursor,dirty,observed});
    record('field-formats',null,reports);
  };
  await verify('template',original);
  // Fixed clock and locale are supplied to the actual document command.
  const id=await activeDocument();
  const before=await status();
  await host.runtime.dispatch('document.command',{id,revision:before.revision,command:clock});
  await verify('refreshed',expected);
  await shot('field-formats-updated');
  await history('撤销');
  await verify('undo',original);
  await history('重做');
  await verify('redo',expected);
  const earliest=Date.now();
  await saveDocument();
  const modified=savedTimestamp(path,earliest);
  expected[formats.findIndex(([,code])=>code.startsWith('SAVEDATE'))]=modified.slice(0,4)+" O'clock "+modified.slice(5,10);
  const xml=Buffer.from(unzipSync(readFileSync(path))['word/document.xml']).toString();
  assert.equal((xml.match(/<w:fldChar\b/gu)??[]).length,3*formats.length);
  assert.equal((xml.match(/<w:instrText\b/gu)??[]).length,formats.length);
  await reopenSavedOffice(name,'.office-page');
  await verify('reopened',expected);
  await shot('field-formats-reopened');
  record('field-formats',name,{original:source.hash,saved:source.check(),clock,reports});
  passed('FD-08');
}
