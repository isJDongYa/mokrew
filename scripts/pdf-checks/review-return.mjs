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
import test from 'node:test';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setup, save, sample, sha, out } from './support/runtime.mjs';

const fixture='pdf-returned-clock-reply-cf4d7f204d2468.pdf';
const stamp="D:20261215170325+08'00'";
const epoch=Date.parse('2026-12-15T09:03:25Z');
const select=({items})=>items.map(({annotation:n})=>Object.fromEntries([
  'id','ref','subtype','contents','inReplyToRef','replyType','parentRef','popupRef',
  'createdAt','modifiedAt','reviewDate','intent','quadPoints',
].filter(key=>n[key]!==undefined).map(key=>[key,n[key]])));

test('returning a replacement with a reply preserves the time and exact dependency scope',()=>setup(async({send,open,query,tool})=>{
  let {id,path}=await open(fixture);
  const status=()=>send('document.status',{id});
  const notes=async()=>select(await query(id,'annotations',{page:1}));
  const body=async()=>(await query(id,'text',{page:1})).items.map(item=>item.text);
  const other=await query(id,'annotations',{page:2});
  const texts=await body(),initial=await status(),before=await notes();
  assert.equal(before.length,6);
  const caret=before.find(n=>n.contents==='dock');
  const strike=before.find(n=>n.subtype==='StrikeOut');
  const reply=before.filter(n=>n.contents==='VERIFY237');
  const popup=before.find(n=>n.subtype==='Popup');
  assert.equal(reply.length,1);
  assert.deepEqual([strike.inReplyToRef,strike.replyType],[caret.ref,'Group']);
  assert.deepEqual([reply[0].inReplyToRef,reply[0].replyType],[caret.ref,'R']);
  assert.deepEqual([reply[0].popupRef,popup.parentRef],[popup.ref,reply[0].ref]);
  assert.deepEqual([caret.intent,strike.intent],['Replace','StrikeOutTextEdit']);
  assert.ok(texts.includes('Record the gate identifier'));
  for(const n of [caret,strike]) {
    assert.equal(n.reviewDate.epochMs,epoch);
    assert.equal(n.reviewDate.zone,"+08'00'");
    assert.equal(n.createdAt,stamp);
    assert.equal(n.modifiedAt,stamp);
  }
  const rest=before.filter(n=>![caret,strike,reply[0],popup].includes(n));
  assert.ok(rest.every(n=>n.reviewDate.state==='missing'));
  const remove=n=>({operation:'deleteAnnotation',pageNumber:1,annotationId:n.id});
  const blocked=[];
  for(const member of [caret,strike]) {
    await assert.rejects(send('document.pdfEdit',{id,revision:initial.revision,edit:remove(member)}),error=>{
      blocked.push({member:member.ref,message:error.message});
      return /references/u.test(error.message);
    });
    assert.deepEqual(await status(),initial);
    assert.deepEqual(await notes(),before);
    assert.deepEqual(readFileSync(path),sample(fixture));
  }
  const persisted=[];
  async function cycle(target,expected,label) {
    const start=await notes(),state=await status();
    await tool('document_edit',{id,revision:state.revision,edit:remove(target)});
    assert.deepEqual(await notes(),expected);
    await send('document.command',{id,direction:'undo'});
    assert.deepEqual(await notes(),start);
    await send('document.command',{id,direction:'redo'});
    assert.deepEqual(await notes(),expected);
    await tool('document_save',{id,revision:(await status()).revision});
    const bytes=readFileSync(path);
    writeFileSync(join(out,label+'.pdf'),bytes);
    await send('document.discard',{id});
    ({id}=await send('document.open',{path,editor:true}));
    await send('document.mode',{id,edit:true});
    assert.deepEqual(await notes(),expected);
    assert.deepEqual(await body(),texts);
    assert.deepEqual(select(await query(id,'annotations',{page:2})),select(other));
    persisted.push({label,digest:sha(bytes),refs:expected.map(n=>n.ref),cursor:(await status()).cursor});
  }
  await cycle(reply[0],before.filter(n=>n!==reply[0] && n!==popup),'reply-removed');
  await cycle(strike,rest,'group-removed');
  save('return-review',{fixture,digest:sha(sample(fixture)),before,blocked,persisted});
}));
