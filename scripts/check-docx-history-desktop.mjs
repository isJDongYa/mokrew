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
import { readFileSync, copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'docx-58-cedar-well-keyboard-history.docx';
export const historyFixtures = [name];
const paper = '.document-body .office-page[data-document-page="1"]';
const paragraph = paper + ' [data-paragraph="word:para:00005802"]';
const row = '.file-row[aria-label="' + name + '"]';
const mode = name => 'button.document-mode[aria-label="' + name + '"]';
const field = '.document-body[data-word-paper-editor]';
const q = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';

export async function checkDocxHistory({ reopenSavedOffice, evaluate, until, shot, passed, resize, toggleMax, call, project,
  savedChecklistSamples, activeDocument, host }) {
  const mac = await evaluate('navigator.platform.startsWith("Mac")');
  const primary = mac ? 4 : 2;
  const isFocused = selector => evaluate('document.activeElement.matches(' + JSON.stringify(selector) + ')');
  async function key(key, modifiers = 0) {
    const codes = { Enter:13, Tab:9, F2:113, Home:36, ArrowLeft:37, ArrowRight:39 };
    const windowsVirtualKeyCode = codes[key] ?? key.toUpperCase().charCodeAt(0);
    const code = key.length === 1 ? 'Key' + key.toUpperCase() : key;
    await call('Input.dispatchKeyEvent', {type:'keyDown',key,code,modifiers,windowsVirtualKeyCode,
      ...(key === 'Enter' ? {text:'\r',unmodifiedText:'\r'} : {})});
    await call('Input.dispatchKeyEvent', {type:'keyUp',key,code,modifiers,windowsVirtualKeyCode});
  }
  async function tabTo(selector) {
    for (let index=0;index<160;index++) {
      if (await isFocused(selector)) return;
      await key('Tab');
    }
    assert.fail('Keyboard focus did not reach ' + selector);
  }
  async function textIs(value) {
    await until(() => evaluate(q(paragraph) + '?.innerText === ' + JSON.stringify(value)), value + ' in paginated Word');
  }
  async function commandAvailability(selector, label, enabled) {
    const button = selector + ' button[aria-label=' + JSON.stringify(label) + ']';
    await until(() => evaluate(q(button) + '?.disabled === ' + !enabled), label + (enabled ? ' is available' : ' is disabled'));
  }
  async function historyAvailability(id, canUndo, canRedo) {
    await commandAvailability('.office-quick-actions', '撤销', canUndo);
    await commandAvailability('.office-quick-actions', '重做', canRedo);
    const status = await host.runtime.dispatch('document.status', { id });
    assert.deepEqual([status.canUndo, status.canRedo], [canUndo, canRedo]);
  }
  const currentRange = () => evaluate(`(()=>{
    const selected=getSelection(), para=${q(paragraph)};
    const offset=(node,n)=>{
      if(!para.contains(node))return -1;
      const r=new Range();
      r.selectNodeContents(para);
      r.setEnd(node,n);
      return r.toString().length;
    };
    return [para.dataset.paragraph,offset(selected.anchorNode,selected.anchorOffset),
      offset(selected.focusNode,selected.focusOffset),selected.toString()];
  })()`);

  await resize(1560,960);
  await until(() => evaluate('Boolean(' + q(row) + ')'), 'the fixture is present in the Word file tree');
  await evaluate(q(row)+'.focus({preventScroll:true})');
  assert.equal(await isFocused(row),true);
  await key('Enter');
  await until(() => evaluate('Boolean(' + q(mode('编辑')) + ' && ' + q(paper) + ' && ' +
    q('.tab[data-active=true] button[aria-label="' + name + '"]') + ')'),'keyboard opens the highlighted DOCX in the reader');

  await tabTo(mode('编辑'));
  await key('Enter');
  await until(() => evaluate('Boolean(' + q('.document-ribbon:not([hidden])') + ')'),'keyboard activates the native Word editor');
  const id = await activeDocument();
  await historyAvailability(id, false, false);
  const first=await evaluate(`(()=>{
    const p=${q(paragraph)};
    p.scrollIntoView({block:'center'});
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    while(walker.nextNode()){
      if(!walker.currentNode.data.startsWith('Replace'))continue;
      const r=new Range();
      r.setStart(walker.currentNode,0);
      r.setEnd(walker.currentNode,1);
      const b=r.getBoundingClientRect();
      return {x:b.left+b.width*.15,y:b.top+b.height*.5};
    }
  })()`);
  for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',
    {type,...first,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  assert.equal(await isFocused(field),true);
  assert.deepEqual(await currentRange(),['word:para:00005802',0,0,'']);
  for (let index=0;index<'Replace'.length;index++) await key('ArrowRight',8);
  assert.deepEqual(await currentRange(),['word:para:00005802',0,'Replace'.length,'Replace']);

  const changed='Verified correction';
  await call('Input.insertText',{text:changed});
  await textIs(changed+' witness paragraph');
  await historyAvailability(id, true, false);
  assert.equal(await isFocused(field),true);
  await key('z',primary);
  await textIs('Replace witness paragraph');
  assert.deepEqual(await currentRange(),['word:para:00005802',0,'Replace'.length,'Replace']);
  await historyAvailability(id, false, true);
  passed('DOCX-E017');

  assert.equal(await isFocused(field),true);
  await key('z',primary | 8);
  await textIs(changed+' witness paragraph');
  assert.deepEqual(await currentRange(),['word:para:00005802',changed.length,changed.length,'']);
  await historyAvailability(id, true, false);
  passed('DOCX-E018');

  await key('s',primary);
  await until(async () => !(await host.runtime.dispatch('document.status',{id})).dirty,'keyboard Save durably commits the native Word edit');
  const archive=unzipSync(readFileSync(join(project,name)));
  const xml=Buffer.from(archive['word/document.xml']).toString();
  const native=xml.match(/<w:p\b[^>]*>[^]*?<\/w:p>/gu).find(p=>p.includes('w14:paraId="00005802"'));
  assert.equal([...native.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)].map(m=>m[1]).join(''),changed+' witness paragraph');
  await shot('docx-58-keyboard-history-saved');

  await toggleMax(true);
  await until(() => evaluate('document.querySelectorAll(".dock").length === 1'),'expand editor to reopen the saved keyboard fixture');
  await reopenSavedOffice(name,paper);
  await textIs(changed+' witness paragraph');
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'docx-history-saved.docx'));
  passed('DOCX-U010', 'DOCX-V097');
  await toggleMax(false);
  await resize(1280,900);
}
