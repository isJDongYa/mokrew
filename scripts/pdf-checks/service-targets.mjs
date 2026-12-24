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
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {out, parse, read, sample, save, setup, sha} from './support/runtime.mjs';

const images='pdf-57-canal-shared-image-occurrences.pdf';
const mixed='pdf-ui-visual-native-backgrounds-20261210.pdf';
const tagged='pdf-08-tagged-incremental.pdf';
const sheets='pdf-09-page-organization.pdf';
const facts=(name,before,bytes)=>({name,origin:sha(before),saved:sha(bytes),lengths:[before.length,bytes.length]});

test('PDF-KD-006 own and foreign editor requests for one actual page resource URL',()=>setup(async ctx=>{
  const {send,project}=ctx;
  const a=(await send('session.new',{name:'Editor A'})).id;
  const b=(await send('session.new',{name:'Editor B'})).id;
  const before=sample(images),path=join(project,images);
  writeFileSync(path,before);
  const {id}=await send('document.open',{session:a,path,editor:true});
  const invoke=(name,params={})=>send('document.'+name,{id,session:a,...params});
  await invoke('mode',{edit:true});
  const url=async()=>{
    const content=(await invoke('preview',{page:1})).content;
    const matches=JSON.stringify(content).match(/echo-resource:pdf-revision:[^"\s]+/gu);
    const chosen=matches?.find(m=>m.includes('pdf-image:7:0:'));
    assert.ok(chosen,'first real render resource '+JSON.stringify(matches));
    return chosen.slice('echo-resource:'.length);
  };
  const resource=await url();
  const initial=await invoke('status');
  const request=(session,resource,revision)=>invoke('resource',{session,resource,revision});
  const asset=await request(a,resource,initial.revision);
  const digest=sha(Buffer.from(asset.base64,'base64'));
  assert.ok(asset.base64.length>128);
  await assert.rejects(request(b,resource,initial.revision),/会话|引用/u);
  assert.deepEqual(await invoke('status'),initial);
  const command={operation:'appendText',pageNumber:1,text:'Version',x:20,y:18};
  await invoke('pdfEdit',{revision:initial.revision,edit:command});
  const current=await invoke('status'),second=await url();
  assert.notEqual(second,resource);
  await assert.rejects(request(a,resource,initial.revision),/版本/u);
  await assert.rejects(request(a,resource,current.revision),/过期|引用/u);
  await assert.rejects(request(b,second,current.revision),/会话|引用/u);
  assert.deepEqual(await request(a,second,current.revision),asset);
  await invoke('command',{direction:'undo'});
  assert.equal((await invoke('status')).dirty,false);
  await invoke('command',{direction:'redo'});
  assert.equal((await invoke('status')).cursor,1);
  assert.deepEqual(readFileSync(path),before);
  await invoke('save');
  await invoke('discard');
  const bytes=readFileSync(path),fresh=parse(bytes);
  assert.ok(read(fresh,{scope:'text',page:1}).items.some(item=>item.text==='Version'));
  writeFileSync(join(out,'image.pdf'),bytes);
  save('resource',{...facts(images,before,bytes),asset:digest,mime:asset.mime,first:sha(resource),second:sha(second)});
}));

for(const name of [sheets,mixed,tagged])test('PDF-KD-007/008/009 dispatch, undo, redo, save and reopen '+name,()=>setup(async ctx=>{
  const {send,open,query}=ctx;
  const {id,path}=await open(name);
  const before=sample(name);
  const inspect=async ref=>{
    const {revision,version,cursor,dirty}=await send('document.status',{id:ref});
    const pages=(await query(ref,'overview')).pages.map(p=>({id:p.pageId,label:p.label}));
    const words=[];
    for(let page=1;page<=pages.length;page++) words.push((await query(ref,'text',{page})).items.map(i=>i.text));
    return {revision,version,cursor,dirty,pages,words};
  };
  const initial=await inspect(id);
  const expected=structuredClone(initial.words);
  let rejected;
  if(name===sheets) {
    await send('document.pdfEdit',{id,revision:initial.revision,edit:{operation:'movePage',pageNumber:6,position:1}});
    expected.unshift(expected.pop());
  } else if(name===mixed) {
    const target=(await query(id,'text',{page:1})).items.find(i=>i.text==='White native text').editTarget;
    const change=text=>send('document.pdfEdit',{id,revision:initial.revision,edit:{operation:'replaceText',target,pageNumber:1,text}});
    const result=await Promise.allSettled([change('While native text'),change('White native test')]);
    const winner=result.findIndex(row=>row.status==='fulfilled');
    assert.ok(winner>=0 && result[1-winner].status==='rejected');
    rejected=result[1-winner].reason.message;
    assert.match(rejected,/revision|版本|修改/u);
    const index=expected[0].indexOf('White native text');
    assert.ok(index>=0);
    expected[0][index]=['While native text','White native test'][winner];
  } else {
    await send('document.pdfEdit',{id,revision:initial.revision,edit:{operation:'appendText',pageNumber:1,text:'NEW NOTE',x:20,y:12}});
    expected[0].push('NEW NOTE');
  }
  const edited=await inspect(id);
  assert.equal(edited.cursor,1);
  assert.equal(edited.revision,initial.revision+1);
  assert.deepEqual(edited.words,expected);
  if(name===sheets)assert.deepEqual(edited.pages,[initial.pages.at(-1),...initial.pages.slice(0,-1)]);
  await send('document.command',{id,direction:'undo'});
  const back=await inspect(id);
  assert.equal(back.dirty,false);
  assert.deepEqual(back.pages,initial.pages);
  assert.deepEqual(back.words,initial.words);
  await send('document.command',{id,direction:'redo'});
  const again=await inspect(id);
  assert.deepEqual(again.words,edited.words);
  assert.deepEqual(again.pages,edited.pages);
  assert.deepEqual(readFileSync(path),before);
  await send('document.save',{id,revision:again.revision});
  await send('document.discard',{id});
  const bytes=readFileSync(path),a=parse(before),b=parse(bytes);
  assert.deepEqual(bytes.subarray(0,before.length),before);
  const revisions=ast=>ast.model.xref.revisions;
  assert.equal(revisions(b).length,revisions(a).length+1);
  assert.equal(revisions(b)[0].previousOffset,revisions(a)[0].startOffset);
  const reopened=await inspect((await send('document.open',{path,editor:true})).id);
  assert.deepEqual(reopened.words,edited.words);
  assert.equal(reopened.dirty,false);
  const key=name===sheets?'move':name===mixed?'race':'save';
  writeFileSync(join(out,key+'.pdf'),bytes);
  save(key,{...facts(name,before,bytes),initial,edited,rejected,back,again,reopened,
    revisions:revisions(b).map(r=>[r.startOffset,r.previousOffset])});
}));
