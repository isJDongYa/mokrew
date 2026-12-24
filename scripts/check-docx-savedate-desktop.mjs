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
import {copyFileSync,existsSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {open,sha} from './check-docx-story-paper-desktop.mjs';
import {fieldsFixtures} from './docx-field-cases.mjs';
const { createDocxDocumentSession: parse } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

export const samples=fieldsFixtures;
export const saveClock=c=>check(c,false);
export const saveClockLocked=c=>check(c,true);
const [name,external]=samples;
const result=items=>items.find(f=>f.instruction.startsWith('SAVEDATE'));
const readClock=async read=>{
  const field=result((await read({scope:'fields',limit:100})).items);
  const stamp=(await read({scope:'package',id:'docProps/core.xml'})).part.coreProperties.modified;
  return {stamp,value:field.result,locked:!!field.locked};
};
const diskClock=async file=>{
  const session=parse(name,readFileSync(file));
  try{return await readClock(input=>session.read(input).word)}finally{session.close()}
};
const fileHash=file=>sha(readFileSync(file));
const paper='.document-body .office-page';
const saveControl='.office-quick-actions button[aria-label="保存"]';
const conflict='.word-compare-dialog[aria-label="磁盘版本冲突"][open]';
async function check(c,locked){
  const key=locked?'save-clock-locked':'save-clock';
  const {d,word,test,edit,round,click,idle,log}=await open(c,name,key,xml=>locked?
    xml.replace('<w:fldSimple w:instr="SAVEDATE','<w:fldSimple w:fldLock="1" w:instr="SAVEDATE'):xml);
  const [title]=word.blocks;
  const original=join(c.project,name);
  const read=()=>readClock(test.read);
  const capture=async(stage,file,earliest)=>{
    const clock=await read(),disk=await diskClock(file);
    assert.deepEqual(clock,disk);
    assert.ok(Date.parse(clock.stamp)>=earliest && Date.parse(clock.stamp)<=Date.now(),clock.stamp);
    assert.equal(clock.value,locked?'Pending':clock.stamp.slice(0,16).replace('T',' '));
    assert.equal(clock.locked,locked);
    log(stage,{clock,disk,file:sha(readFileSync(file)),earliest});
    return clock;
  };
  const line=paper+' p[data-paragraph="'+title.id+'"]';
  const readTitle=async()=> (await test.read({scope:'paragraph',id:title.id})).text;
  const type=async (text,agent=false)=>{
    const before=await readTitle();
    if (agent) await edit(()=>test.edit({kind:'word.editTextSelection',paragraphId:title.id,startOffset:1,endOffset:1,text}));
    else {await d.clickGlyph(line,1);await edit(()=>d.typing(text))}
    log(agent?'document_edit':'paper typing',{text,cursor:(await d.status()).cursor});
    const expected=before.slice(0,1)+text+before.slice(1);
    assert.equal(await readTitle(),expected);
    await round(async stage=>assert.equal(await readTitle(),stage==='undo'?before:expected));
    return expected;
  };
  const initial=await read();assert.equal(initial.stamp,'2026-11-28T16:05:00Z');
  assert.equal(initial.value,'Pending');assert.equal(initial.locked,locked);
  await type('X');assert.deepEqual(await read(),initial);
  const now=Date.now();
  await c.saveDocument();
  const first=await capture('saved',original,now);
  copyFileSync(original,join(c.savedChecklistSamples,'first-'+name));
  await c.reopenSavedOffice(name,paper);await idle();assert.deepEqual(await read(),first);
  const editButton='button.document-mode[aria-label="编辑"]';
  if(await c.evaluate('Boolean(document.querySelector('+JSON.stringify(editButton)+'))'))await click(editButton);
  await d.observe('.document-ribbon:not([hidden])');
  const expected=await type('Y',true);
  const status=await d.status();
  assert.equal(status.path,original);assert.ok(status.dirty);
  copyFileSync(join(c.project,external),original);
  const peer=fileHash(original);
  await click(saveControl);await d.observe(conflict+' .word-compare-columns');
  assert.deepEqual(await read(),first);assert.equal(fileHash(original),peer);
  assert.ok((await d.status()).dirty);assert.equal(await readTitle(),expected);
  await c.shot(key+'-conflict');log('save denied by disk conflict',{clock:await read(),peer});
  await click(conflict+' button[aria-label="关闭比对"]');
  const copy=key+'-copy.docx',destination=join(c.project,copy);
  assert.ok(!existsSync(destination));
  await click('.document-ribbon:not([hidden]) .office-file-menu');
  await click('[role=menuitem][aria-label="另存为"]');await c.waitForFolder(c.project);
  await c.evaluate('document.querySelector('+JSON.stringify(d.picker+' .path-picker-details input')+').select()');
  await d.typing(copy);
  const second=Date.now();await click(d.picker+' .path-picker-accept:enabled');
  await c.until(async()=> (await d.status()).path===destination,'new path after save as');
  const next=await capture('save as',destination,second);
  assert.ok(Date.parse(first.stamp)<Date.parse(next.stamp));
  assert.equal(fileHash(original),peer);assert.ok(!(await d.status()).dirty);
  copyFileSync(destination,join(c.savedChecklistSamples,copy));
  await c.reopenSavedOffice(copy,paper);await idle();
  assert.deepEqual(await read(),next);assert.equal(await readTitle(),expected);
  await c.shot(key+'-reopened');log('cold',{clock:next,reopened:expected});
  c.passed(locked?'WF-053-locked':'WF-053');
}
