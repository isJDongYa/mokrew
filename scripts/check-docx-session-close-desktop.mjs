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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { nativePictureFixtures, floatingPictureFixtures } from './check-docx-drawing-roundtrip-desktop.mjs';
import { assertTestCopy } from './check-docx-t021-desktop.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { setup } from './check-docx-region-transfer-desktop.mjs';
import { sha } from './docx-edition-inputs.mjs';

const [first]=nativePictureFixtures,[second]=floatingPictureFixtures;
export const files=[first,second];
const title=leaf=>'.tab button.title[aria-label="'+leaf+'"]';
const dialog='.editor-close-dialog[data-word-close][open]';
const paper='.document-body .office-page[data-document-page]';

// Keep at most one calculation outstanding. Its only work is a read-only
// field layout. The real close prompt ends the session and cancels the job.
async function duringLayout(native,discard){
  const before=native.layoutStatus();
  let done=false,attempts=0,failure;
  const run=async()=>{
    while(!done){
      attempts++;
      try{await native.scheduleWordFieldLayout({kind:'word.refreshFields'},undefined,undefined,'closing-tab')}
      catch(error){failure=error;return}
    }
  };
  const job=run();
  try{
    assert.ok(native.layoutStatus().pending>0);
    await discard();
  }finally{done=true;await job}
  const after=native.layoutStatus();
  assert.equal(failure?.code,'docx-closed',failure?.message);
  assert.equal(after.pending,0);
  assert.ok(after.cancelled>before.cancelled);
  assert.throws(()=>native.state(),{code:'docx-closed'});
  return {before,attempts,after,code:failure.code};
}

export async function closeSession(c){
  const {project,activeDocument,toggleMax,until,ui,evaluate,mouseClick,host,shot}=c;
  const [a,b]=files.map(file=>assertTestCopy(project,file));
  const verify=()=>{assert.equal(a.check(),a.hash);assert.equal(b.check(),b.hash)};
  const call=(action,fields)=>host.runtime.dispatch(action,{workspace:c.workspace.id,...fields});
  const read=async(id,selector)=>(await call('document.preview',{id,view:'word-agent-ast',selector})).content.word;
  const image=async(id,node)=>sha(Buffer.from((await call('document.resource',{id,resource:node.path,nodeRef:node.nodeRef})).base64,'base64'));
  const native=id=>host.runtime.tree.startById('mokrew.document.docx').get(id).native;
  const input=async(id,file)=>{
    const body=await read(id,{scope:'body',limit:1}),paragraph=body.items[0].id;
    const {nodeRef,text}=await read(id,{scope:'paragraph',id:paragraph});
    const asset=(await read(id,{scope:'resources'})).items.find(item=>item.path==='word/media/image1.png');
    assert.ok(asset?.nodeRef&&nodeRef&&body.nextCursor);
    const media=await image(id,asset);
    assert.equal(media,sha(unzipSync(readFileSync(join(project,file)))[asset.path]));
    const {revision,dirty,cursor}=await call('document.status',{id});
    return {id,paragraph,text,nodeRef,next:body.nextCursor,asset,media,revision,dirty,cursor};
  };
  const deny=async(id,old)=>{
    const before=await call('document.status',{id});
    await assert.rejects(read(id,{scope:'paragraph',id:old.paragraph,nodeRef:old.nodeRef}),/nodeRef/u);
    await assert.rejects(read(id,{scope:'body',cursor:old.next}),/续读/u);
    await assert.rejects(image(id,old.asset),/nodeRef/u);
    const current=await call('document.status',{id});
    for(const key of ['revision','dirty','cursor'])assert.equal(current[key],before[key]);
  };
  const peerDriver=localDocxDriver(c);
  await peerDriver.scenario(second);
  const peer=await input(await activeDocument(),second);
  const independent=native(peer.id);
  await toggleMax(false);
  const d=await setup(c,first,'session-close');
  const id=await activeDocument(),original=await input(id,first),session=native(id);
  assert.notEqual(id,peer.id);
  assert.equal(original.paragraph,peer.paragraph);
  assert.equal(original.asset.path,peer.asset.path);
  assert.notEqual(original.media,peer.media);
  assert.notEqual(original.text,peer.text);
  await deny(peer.id,original);
  const token='未存标记';
  await d.clickGlyph(paper+' p[data-paragraph="'+original.paragraph+'"]',2);
  await d.typing(token);
  await d.count(1);
  const changed=await input(id,first);
  assert.ok(changed.dirty&&changed.text.includes(token));
  const start={paragraphId:changed.paragraph,offset:changed.text.indexOf(token)};
  const anchor={format:'docx',start,end:{...start,offset:start.offset+token.length}};
  const references=await call('reference.validate',{references:[{kind:'document',documentId:id,revision:changed.revision,anchor}]});
  assert.equal(references[0].revision,changed.revision);
  const selected=await call('document.preview',{id,view:'word-reference-selection',materialize:true,anchor});
  assert.equal(selected.content.text,token);
  await shot('session-close-selection');
  await mouseClick(title(first)+' ~ .tab-close');
  await d.observe(dialog);
  await shot('session-close-discard');
  const layout=await duringLayout(session,async()=>{
    await mouseClick(dialog+' .actions button[aria-label="不保存"]');
    await until(()=>evaluate('!'+ui(title(first))),'Discarded tab removed');
  });
  await until(async()=>await activeDocument()===peer.id,'The independent tab is active');
  assert.strictEqual(native(peer.id),independent);
  assert.deepEqual(await input(peer.id,second),peer);
  await assert.rejects(call('reference.validate',{references}));
  await assert.rejects(call('document.status',{id}),/关闭/u);
  await assert.rejects(image(id,changed.asset));
  verify();
  await shot('session-close-peer');
  await toggleMax(false);
  await c.openOffice(first,'.office-page');
  const reopened=await input(await activeDocument(),first);
  assert.notEqual(reopened.id,id);
  assert.equal(reopened.text,original.text);
  assert.equal(reopened.media,original.media);
  assert.equal(reopened.dirty,false);
  await deny(reopened.id,original);
  await deny(reopened.id,changed);
  await assert.rejects(call('reference.validate',{references}));
  assert.deepEqual(await input(peer.id,second),peer);
  await shot('session-close-cold');
  verify();
  d.record('session-close',null,{layout,original,peer,changed,reopened,staleSelectionRejected:true,paths:[a.hash,b.hash]});
  c.passed('SV-14');
}
