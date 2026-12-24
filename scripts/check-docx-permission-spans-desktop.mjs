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
import {open} from './check-docx-story-paper-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {mainName,peerName,permissionFixture,protect,id} from './docx-permission-fixture.mjs';

export const sources=[mainName,peerName];

export async function checkPermissions(c){
  const peer=probe(c,peerName);
  peer.prepare(xml=>permissionFixture(xml,true));await peer.open();
  const referenceId=await c.activeDocument();
  assert.equal((await peer.read({scope:'paragraph',id:id(1)})).text,'Station flow 47 sealed');
  await c.toggleMax(false);
  const life=await open(c,mainName,'permission-spans',xml=>permissionFixture(xml));
  const {d,edit,test,round,save,idle,log}=life;
  const sourceId=await c.activeDocument();
  assert.notEqual(sourceId,referenceId);
  const compare=()=>c.host.runtime.dispatch('document.preview',{workspace:c.workspace.id,id:sourceId,
    referenceId,view:'compare-docx',granularity:'word'});
  const read=async()=>{
    const overview=await test.read({scope:'overview'});
    return {
      lines:await Promise.all([1,2].map(async n=>(await test.read({scope:'paragraph',id:id(n)})).text)),
      fields:(await test.read({scope:'fields'})).items.map(f=>f.result),
      spans:overview.editableRanges
    };
  };
  const reject=async (key,command,pattern)=>{
    const before=await read(),state=await d.status();
    let error;
    try{await test.edit(command)}catch(e){error=e.message}
    assert.match(error??'',pattern);
    assert.deepEqual(await read(),before);
    const current=await d.status();
    for(const k of ['cursor','revision','dirty'])assert.equal(current[k],state[k]);
    log(key,{error,cursor:current.cursor,revision:current.revision,after:before});
  };
  const apply=async(key,command)=>{
    const before=await read();
    await edit(()=>test.edit(command));
    const after=await read();
    assert.notDeepEqual(after,before);
    await c.until(()=>c.evaluate('('+((lines)=>lines.every((text,i)=>document.querySelector(
      '.document-body p[data-paragraph="word:para:54B0000'+(i+1)+'"]').textContent===text))+')('+JSON.stringify(after.lines)+')'),'paper shows the accepted edit');
    await idle();
    await c.shot('after-'+key.replaceAll(' ','-'));
    await round(async stage=>{
      const value=await read();
      assert.deepEqual(value,stage==='undo'?before:after);log(key+'-'+stage,value);
    });
    return after;
  };
  const original=await read();
  const search=async()=>(await test.read({scope:'search',query:'flow'})).items;
  const stale=await search();
  assert.ok(stale.every(h=>h.replacementCandidate));
  await edit(()=>test.edit(protect));
  const current=await search();
  assert.deepEqual(current.map(h=>h.replacementCandidate),[false,true]);
  const denied=/允许编辑|只读|受保护|保护/u;
  log('guard',{original,current});
  const write=n=>({kind:'word.editTextSelection',paragraphId:id(n),startOffset:8,endOffset:12,text:'line'});
  await reject('agent private',write(1),denied);
  await reject('pre-protection preview',{kind:'word.replaceFoundRanges',ranges:stale,replacement:'line'},denied);
  await reject('mixed batch',{kind:'document.batch',commands:[write(2),write(1)]},denied);
  const line=n=>'.document-body p[data-paragraph="'+id(n)+'"]';
  const depth=(await d.status()).cursor;
  await d.clickGlyph(line(1),9);await d.typing('X');await idle();
  assert.equal((await d.status()).cursor,depth);
  assert.deepEqual(await read(),original);
  await c.shot('protected-private');
  const plan=await compare();
  log('compare',{changes:plan.content.changes});
  const numeric=plan.content.changes.filter(ch=>ch.kind==='text');
  assert.deepEqual(numeric.map(ch=>[ch.before,ch.mergeable]),[['19',false],['28',true]]);
  const merge=changes=>({kind:'word.mergeComparison',referenceId,originalRevision:plan.document.revision,
    referenceRevision:plan.reference.revision,ids:changes.map(ch=>ch.id),granularity:'word'});
  await reject('mixed comparison',merge(numeric),/可.*合并|合并.*差异/u);
  const merged=await apply('allowed comparison',merge([numeric[1]]));
  assert.equal(merged.lines[0],original.lines[0]);assert.equal(merged.lines[1],'Station flow 33 open');
  const fields=(await test.read({scope:'fields'})).items;
  const refresh={kind:'word.refreshFields'};
  await reject('automatic mixed field refresh',refresh,denied);
  await reject('mixed field results',{...refresh,fieldIds:fields.map(f=>f.id)},denied);
  const updated=await apply('allowed field',{...refresh,fieldIds:[fields[1].id]});
  assert.deepEqual(updated.fields,['OLD','15']);
  const result=await apply('allowed agent',write(2));
  assert.deepEqual(result.lines,['Station flow 19 sealed','Station line 33 open']);
  await d.clickGlyph(line(2),10);
  await edit(()=>d.typing('Y'));
  const committed=await read();assert.equal(committed.lines[1],'Station liYne 33 open');
  await round(async stage=>assert.deepEqual(await read(),stage==='undo'?result:committed));
  await c.shot('protected-edits');
  await save();assert.deepEqual(await read(),committed);
  await c.shot('protected-cold');
  log('reopened',committed);c.passed('TX-11');
}
