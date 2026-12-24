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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { controlDesignFixtures, boundStoreId, boundPath, namedStation, enteredOperator, editableOrderSample } from './docx-control-design-cases.mjs';

export { controlDesignFixtures };

export async function checkDocxControlDesign(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click,
    valueOf, toggleMax, resize, project, savedChecklistSamples, ui, waitForForm, activeDocument, host, mouseClick, mousePoint, call } = context;
  const [mapping, protectedForm] = controlDesignFixtures;
  const q = JSON.stringify;
  const pane = '.office-page';
  const root = '.document-body ' + pane;
  const controls = '[role=tab][aria-label="开发工具"]';
  const mode = '.document-ribbon button[aria-label="控件设计模式"]';
  const target = '.word-xml-mapping';
  const control = (name, scope = target) => scope + ' [aria-label=' + q(name) + ']';
  const expectText = (wanted, reason) => until(() => evaluate(`[...document.querySelectorAll(${q(root)})]
      .some(page => page.innerText.includes(${q(wanted)}))`), reason);
  const openDesign = async () => {
    const edit = 'button.document-mode[aria-label="编辑"]';
    if (await evaluate('Boolean(' + ui(edit) + ')')) await hit('Edit Word contents', edit);
    await hit('Open Developer ribbon', controls);
  };
  const openMapping = async () => {
    await hit('Open XML mapping pane', '.document-ribbon button[aria-label="XML 映射窗格"]:not(:disabled)');
    await until(() => evaluate(`(() => {
      const p = ${ui(target)};
      return p && getComputedStyle(p).visibility === 'visible' && Number(getComputedStyle(p).opacity) > .98;
    })()`), 'The actual XML mapping pane is displayed');
  };
  const copy = (name, native) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, name), native);
  };

  await resize(1750, 1000);
  await openOffice(mapping, pane);
  await openDesign();
  assert.equal(await evaluate(`document.querySelectorAll(${q(root + ' [data-word-control-design]')}).length`), 0);
  await hit('Enable control design mode', mode);
  await until(() => evaluate(`(() => {
    const node = ${ui(root + ' [data-word-control-design="Inspection station"]')};
    return node && getComputedStyle(node).outlineStyle === 'dashed'
      && getComputedStyle(node, '::before').content.includes('Inspection station')
      && ${ui(mode)}?.getAttribute('aria-pressed') === 'true';
  })()`), 'Authoring mode visibly marks the true content control and displays its label');
  await shot('docx-76-control-design');
  await hit('Disable control design mode', mode);
  await until(() => evaluate(`!${ui(root + ' [data-word-control-design]')} && ${ui(mode)}?.getAttribute('aria-pressed') === 'false'`),
    'Leaving design mode removes its visual tags');

  await openMapping();
  const controlsList = control('内容控件');
  const ids = await evaluate(`Object.fromEntries([...${ui(controlsList)}.options].map(option => [option.text, option.value]))`);
  await valueOf(controlsList, ids['Dispatch reference']);
  assert.equal(await evaluate(`${ui('[data-word-xml-bound-path]')}.textContent`), '/fac:inspection[1]/fac:dispatch[1]/fac:reference[1]');
  await valueOf(controlsList, ids['Inspection station']);
  await valueOf(control('XML 部件'), boundStoreId);
  const targets = await evaluate(`[...${ui(control('绑定目标'))}.options].map(option => option.value)`);
  assert.ok(targets.includes(boundPath) && targets.includes(boundPath + '/@zone'));
  await valueOf(control('绑定目标'), boundPath);
  assert.equal(await evaluate(`${ui('[data-word-xml-target-preview]')}.textContent`), namedStation);
  await shot('docx-76-xml-mapping-targets');
  const original=await host.runtime.dispatch('document.status',{id:await activeDocument()});
  const mapped=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:original.id});
    return content.word.contentControls.find(c=>c.title==='Inspection station');
  };
  await click(target + ' [aria-label="关闭"]');
  await until(()=>evaluate('!'+ui(target)),'cancel pending XML mapping');
  assert.equal((await mapped()).dataBinding,undefined);
  assert.equal((await host.runtime.dispatch('document.status',{id:original.id})).revision,original.revision);
  await openMapping();
  await valueOf(controlsList,ids['Inspection station']);
  await valueOf(control('XML 部件'),boundStoreId);
  await valueOf(control('绑定目标'),boundPath);
  await hit('Bind native XML target to the selected content control', target + ' button[aria-label="绑定到控件"]:not(:disabled)');
  await expectText('Inspection station: ' + namedStation, 'The actual paper paints the newly bound store value');
  await mouseClick('.office-quick-actions button[aria-label="撤销"]');
  await until(async()=>!(await mapped()).dataBinding,'undo binding');
  await expectText('Inspection station: Choose station','show the original cache');
  await mouseClick('.office-quick-actions button[aria-label="重做"]');
  await until(async()=>(await mapped()).dataBinding?.xpath===boundPath,'redo binding');
  await expectText('Inspection station: '+namedStation,'restore the linked value');
  await saveDocument();
  const mappedNative = readFileSync(join(project, mapping));
  const mappedArchive = unzipSync(mappedNative);
  const mappedXml = Buffer.from(mappedArchive['word/document.xml']).toString();
  assert.ok(mappedXml.includes('w:storeItemID="' + boundStoreId + '"'));
  assert.ok(mappedXml.includes('w:xpath="' + boundPath + '"'));
  assert.match(Buffer.from(mappedArchive['customXml/item76.xml']).toString(), /Dry dock console West/u);
  copy('docx-76-saved-xml-mapping.docx', mappedNative);
  await reopenSavedOffice(mapping, pane);
  await expectText('Inspection station: ' + namedStation, 'Reopened native control reads the new underlying XML mapping');
  await openDesign();
  await openMapping();
  await valueOf(controlsList, ids['Inspection station']);
  assert.equal(await evaluate(`${ui('[data-word-xml-bound-path]')}.textContent`), boundPath);
  await shot('docx-76-reopened-xml-mapping');
  await click(target + ' [aria-label="关闭"]');
  await toggleMax(false);

  await openOffice(protectedForm, pane);
  await openDesign();
  const allowed = name => root + ' [data-word-fill-control][aria-label=' + q(name) + ']';
  const operator = allowed('Shift operator');
  const complete = allowed('Handover complete');
  const locked = root + ' .word-paper-control[title="此内容控件已锁定"]';
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const focus = selector => evaluate('document.activeElement === ' + ui(selector));
  const key = async (key, windowsVirtualKeyCode, modifiers = 0) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode, modifiers });
  };
  assert.equal(await evaluate(`Boolean(${ui(allowed('Supervisory approval'))} || ${ui('.document-body[data-word-paper-editor]')})`), false);
  assert.ok(await evaluate(ui(operator) + '.isContentEditable'));
  await mouseClick(operator);
  await key('Tab', 9);
  await until(() => focus(complete), 'Tab reaches the next permitted control in paper order');
  await key('Tab', 9, 8);
  await until(() => focus(operator), 'Shift+Tab returns to the first permitted control');
  const beforeLocked = await state();
  const originalLine = await evaluate(ui(operator)+'.closest("p").textContent');
  const blocked=[];
  for(const attempt of ['delete','replace','paste']){
    await mouseClick(operator);
    const selected=await evaluate(`(()=>{
      const node=${ui(operator)}, p=node.closest('p');
      const range=new Range();
      if(${q(attempt)}==='delete')range.selectNode(node);
      else if(${q(attempt)}==='replace'){
        const prefix=document.createTreeWalker(p,NodeFilter.SHOW_TEXT).nextNode();
        const value=document.createTreeWalker(node,NodeFilter.SHOW_TEXT).nextNode();
        range.setStart(prefix,Math.max(0,prefix.length-1));range.setEnd(value,2);
      }else range.selectNodeContents(p);
      const selection=getSelection();
      selection.removeAllRanges();selection.addRange(range);
      return {requested:range.toString(),visible:selection.toString()};
    })()`);
    assert.ok(selected.visible.length>0);
    if(attempt==='replace')assert.equal(selected.requested,' In');
    else assert.ok(selected.requested.includes('Initial operator'));
    if(attempt==='delete')await key('Delete',46);
    else if(attempt==='replace')await call('Input.insertText',{text:'跨边界'});
    else await evaluate(`(()=>{
      const data=new DataTransfer();
      data.setData('text/plain','整段粘贴\\n第二段');
      const target=${ui(operator)}.closest('p');
      target.dispatchEvent(new ClipboardEvent('paste',{clipboardData:data,bubbles:true,cancelable:true}));
      target.dispatchEvent(new InputEvent('beforeinput',{inputType:'insertFromPaste',dataTransfer:data,bubbles:true,cancelable:true}));
    })()`);
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
    const now=await state();
    assert.equal(now.cursor,beforeLocked.cursor,attempt);
    assert.equal(now.revision,beforeLocked.revision,attempt);
    assert.equal(await evaluate(ui(operator)+'.closest("p").textContent'),originalLine,attempt);
    blocked.push({attempt,selected,revision:now.revision});
  }
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'k211-form-boundaries.json'),JSON.stringify(blocked,null,2));
  await shot('docx-76-cross-control-rejections');
  assert.ok(await evaluate(ui(locked) + '.title.includes("锁定")'));
  await mouseClick(locked);
  assert.equal(await evaluate(ui(locked) + '.isContentEditable'), false);
  await call('Input.insertText', { text: 'SCOPE CHECK' });
  assert.equal((await state()).cursor, beforeLocked.cursor);
  const ordinary = await evaluate(`(() => {
    const node = [...document.querySelectorAll(${q(root + ' p')})]
      .find(paragraph => paragraph.textContent.trim() && !paragraph.querySelector('.word-paper-control'));
    node.scrollIntoView({ block: 'center' });
    const run = document.createTreeWalker(node, NodeFilter.SHOW_TEXT).nextNode();
    const range = new Range();
    range.setStart(run, 0);
    range.setEnd(run, 1);
    const box = range.getBoundingClientRect();
    return { x: box.left + box.width / 2, y: box.top + box.height / 2 };
  })()`);
  for (const type of ['mousePressed', 'mouseReleased']) await call('Input.dispatchMouseEvent', {
    type, ...ordinary, button: 'left', buttons: type === 'mousePressed' ? 1 : 0, clickCount: 1,
  });
  await call('Input.insertText', { text: 'BODY PROTECTION CHECK' });
  assert.equal((await state()).cursor, beforeLocked.cursor);
  assert.equal(await evaluate('document.querySelector(".document-body").textContent.includes("BODY PROTECTION CHECK")'), false);
  const protection = 'button.document-mode[aria-label="只读"]';
  await mouseClick(operator);
  await mouseClick(protection);
  await until(() => evaluate('Boolean(' + ui('.document-reading-controls:not([hidden])') + ')'), 'protected document enters reading mode');
  assert.equal(await evaluate('Boolean(' + ui(operator) + ')'), false);
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await until(() => evaluate(ui(operator) + '?.isContentEditable'), 'the latest form permissions restore the editable field');
  assert.equal(await evaluate('Boolean(' + ui('.document-body[data-word-paper-editor]') + ')'), false);
  assert.equal((await state()).cursor, beforeLocked.cursor);
  await shot('docx-76-protected-paper-mode-restored');
  await mouseClick(operator);
  const primary = process.platform === 'darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65,
    modifiers: primary, commands: ['selectAll'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers: primary });
  assert.equal(await evaluate('getSelection().toString()'), await evaluate(ui(operator) + '.textContent'));
  await call('Input.insertText', { text: enteredOperator });
  await expectText('Shift operator: ' + enteredOperator, 'The permitted text field paints the new value');
  await mouseClick(complete);
  await expectText('☒', 'The permitted checkbox paints the checked state');
  await mouseClick('.office-quick-actions button[aria-label="撤销"]');
  await until(() => evaluate(ui(complete) + '.getAttribute("aria-checked") === "false"'), 'Undo restores unchecked state');
  await mouseClick('.office-quick-actions button[aria-label="重做"]');
  await until(() => evaluate(ui(complete) + '.getAttribute("aria-checked") === "true"'), 'Redo restores checked state');
  await expectText('Fixed review record', 'Protected supervisory content remains present');
  assert.equal(await evaluate('document.querySelector(".document-body").textContent.includes("SCOPE CHECK")'), false);
  await shot('docx-76-filled-protected-form');
  await saveDocument();
  const filled = readFileSync(join(project, protectedForm));
  const entries = unzipSync(filled);
  assert.match(Buffer.from(entries['word/settings.xml']).toString(), /w:documentProtection w:edit="forms" w:enforcement="1"/u);
  assert.match(Buffer.from(entries['word/document.xml']).toString(), /w14:checked w14:val="1"/u);
  assert.match(Buffer.from(entries['customXml/item76.xml']).toString(), /<fac:operator>Elena Mercer<\/fac:operator>/u);
  copy('docx-76-saved-protected-form.docx', filled);
  await reopenSavedOffice(protectedForm, pane);
  await expectText('Shift operator: ' + enteredOperator, 'The native reopened protected control retains the stored text');
  await expectText('☒', 'The native reopened checkbox retains its checked state');
  await expectText('Fixed review record', 'The native locked supervisory control is preserved');
  await shot('docx-76-reopened-protected-form');
  await openDesign();
  const stopped = '.document-ribbon:not([hidden]) button[aria-label="停止保护"]:not(:disabled)';
  await until(() => mousePoint(stopped).catch(() => undefined), 'the stop-protection command is visible after the ribbon updates');
  await mouseClick(stopped);
  await until(() => evaluate('Boolean(' + ui('.document-body[data-word-paper-editor]') + ')'), 'disabling document protection immediately enables body editing');
  assert.equal(await evaluate(ui(locked) + '.isContentEditable'), false, 'the inline content lock still applies');
  await hit('undo removal of form protection', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(() => evaluate('!' + ui('.document-body[data-word-paper-editor]')), 'undo returns to only the editable form controls');
  await hit('redo removal of form protection', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await until(() => evaluate('Boolean(' + ui('.document-body[data-word-paper-editor]') + ')'), 'redo recomputes the latest permissions');
  await saveDocument();
  const unrestricted = unzipSync(readFileSync(join(project, protectedForm)));
  assert.doesNotMatch(Buffer.from(unrestricted['word/settings.xml']).toString(), /w:documentProtection\b/u);
  assert.deepEqual(unrestricted['word/document.xml'], entries['word/document.xml']);
  assert.deepEqual(unrestricted['customXml/item76.xml'], entries['customXml/item76.xml']);
  await reopenSavedOffice(protectedForm, pane);
  await openDesign();
  await until(() => evaluate('Boolean(' + ui('.document-body[data-word-paper-editor]') + ')'), 'the reopened unprotected document allows body editing');
  await expectText('Fixed review record', 'the content lock and source text survive removal of document protection');
  await shot('docx-76-permissions-recalculated-reopened');
  copy('docx-76-saved-without-document-protection.docx', readFileSync(join(project, protectedForm)));
  passed('DOCX-093-protected-tab-order-lock-and-permission-changes', 'DOCX-UI-037-protected-form-read-and-edit');
  await toggleMax(false);

  const linkedRepeat = 'sample1-content-controls-e2e.docx';
  const localFile = join(project, linkedRepeat);
  const derived = editableOrderSample(readFileSync(localFile));
  writeFileSync(localFile, derived);
  copy('sample1-content-controls-repeat-input.docx', derived);
  await openOffice(linkedRepeat, pane);
  await expectText('Book', 'Original linked order title appears on the page');
  await expectText('Pen', 'The other linked order title appears on the page');
  await openDesign();
  const id = await activeDocument();
  const controlsForFile = async () => (await host.runtime.dispatch('document.preview', { id })).content.word.contentControls;
  const group = (await controlsForFile()).find(control => control.id === '8200');
  assert.deepEqual(group.repeatingSection, { title: '订单', allowInsertDelete: true, itemCount: 2 });
  await hit('Insert a repeat item with the actual Developer ribbon', 'button[aria-label="添加重复记录"]:not(:disabled)');
  const position = '.form-popover [aria-label="在第几条记录后"]';
  await until(() => evaluate('Boolean(' + ui(position) + ')'), 'The add-record dialog opens');
  await valueOf(position, '1');
  await evaluate(ui('.form-popover form') + '.requestSubmit()');
  await waitForForm();
  const inserted = (await controlsForFile()).find(control => control.title === '订单标题' && control.repeatingSectionItemIndex === 1);
  assert.equal(inserted.dataBinding.value, '');
  await host.runtime.dispatch('document.command', { id, command: { kind: 'word.updateContentControl',
    contentControlId: inserted.contentControlId, value: 'Sensor clip' } });
  await expectText('Sensor clip', 'The inserted record displays the current bound value');
  await host.runtime.dispatch('document.command', { id, command: { kind: 'word.deleteRepeatingSectionItem',
    contentControlId: group.contentControlId, itemIndex: 0 } });
  const verifyRepeat = () => until(() => evaluate(`(() => {
    const titles = [...document.querySelectorAll(${q(root + ' p[data-paragraph]')})]
      .filter(p => ['Book', 'Pen', 'Sensor clip'].includes(p.innerText) && p.getBoundingClientRect().height > 0)
      .map(p => p.innerText);
    return titles.join('|') === 'Sensor clip|Pen';
  })()`), 'The render shows exactly the two current bound records in source order');
  await verifyRepeat();
  await saveDocument();
  const repeated = readFileSync(join(project, linkedRepeat));
  const repeatEntries = unzipSync(repeated);
  const data = Buffer.from(repeatEntries['customXml/item1.xml']).toString();
  const repeatXml = Buffer.from(repeatEntries['word/document.xml']).toString();
  assert.match(data, /<c:title>Sensor clip<\/c:title>/u);
  assert.doesNotMatch(data, /<c:title>Book<\/c:title>/u);
  assert.equal(repeatXml.match(/<w15:repeatingSectionItem\s*\/>/gu).length, 2);
  copy('sample1-content-controls-saved-repeat.docx', repeated);
  await reopenSavedOffice(linkedRepeat, pane);
  await verifyRepeat();
  await evaluate(`[...document.querySelectorAll(${q(root + ' p[data-paragraph]')})]
    .find(p => p.innerText === 'Sensor clip').scrollIntoView({ block: 'center', behavior: 'instant' })`);
  await shot('sample1-content-controls-reopened-repeat');
  await toggleMax(false);
  passed('DOCX-E219', 'DOCX-E220', 'DOCX-E221', 'DOCX-E231');
  passed('DOCX-E230', 'DOCX-P218');
}
