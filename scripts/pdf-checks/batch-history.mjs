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
import {out, parse, save, sample, setup, sha} from './support/runtime.mjs';

const words='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const pictures='pdf-57-canal-shared-image-occurrences.pdf';
const at=(operation,pageNumber,position)=>({operation,pageNumber,...position!==undefined&&{position}});
const blue='UPPER BLUE TIDE LOWER';

for (const name of [words,pictures]) test('PDF-K-D-007 resolves every batch target after moving or copying a page in '+name,()=>setup(async env=>{
  const {open,send,query,tool}=env;
  let {id,path}=await open(name);
  const text=name===words;
  const info=()=>send('document.status',{id});
  const source=sample(name);
  const read=async page=>(await query(id,text?'text':'objects',{page})).items;
  const fields=async page=>(await read(page)).flatMap(i=>text?[i.text]:i.type==='image'?[i.item.opacity??1]:[]);
  const pages=async()=> (await query(id,'overview')).pages;
  const capture=async()=>{
    const results=[];
    for(const {page} of await pages())results.push(await fields(page));
    return results;
  };
  const edit=async edits=>tool('document_edit',{id,revision:(await info()).revision,edit:{operation:'batch',edits}});
  const pageList=await pages();
  const target=(await read(1))[1];
  const update=text ? {...at('replaceText',1),target:target.editTarget,text:blue} :
    {...at('setImageOpacity',1),imageName:target.item.name,target:target.item.editTarget,opacity:.35};
  const old=await capture(),start=await info();
  const move=text?at('movePage',1,pageList.length):at('duplicatePage',1,1);
  const errors=[];
  const reject=async(edits,n)=>{
    await assert.rejects(edit(edits),error=>{
      assert.match(error.message,new RegExp('第 '+n+' 项失败'));
      errors.push(error.message);
      return true;
    });
    assert.deepEqual(await info(),start);
    assert.deepEqual(await capture(),old);
    assert.deepEqual(readFileSync(path),source);
  };
  await reject([move,{...update,target:{...update.target,nodeId:'bad'}}],2);
  if(text) {
    await reject([at('deletePage',pageList.length+1),update],1);
    // Page 1 can be removed. Its original text target then fails on the next edit.
    await reject([at('deletePage',1),update],2);
    assert.match(errors.at(-1),/target page no longer exists/u);
    const {text:replacement,...partial}=update;
    await reject([move,{...partial,replacements:[{start:6,end:9,text:'A'},{start:7,end:10,text:'B'}]}],2);
    await reject([move,{...update,target:{...update.target,streamIndex:99}}],2);
  } else await reject([move,at('deletePage',2),update],3);
  const change=await edit([move,update]);
  const changed=await capture();
  const after=await pages();
  const expected=structuredClone(old);
  if(text) {
    assert.ok(old.length>1);
    const first=expected.shift();
    first[1]=blue;
    expected.push(first);
    assert.equal(after.at(-1).pageId,pageList[0].pageId);
  } else {
    expected.unshift([...old[0]]);
    expected[1][1]=.35;
    assert.notEqual(after[0].pageId,pageList[0].pageId);
    assert.equal(after[1].pageId,pageList[0].pageId);
  }
  assert.deepEqual(changed,expected);
  assert.deepEqual(readFileSync(path),source);
  assert.equal((await info()).cursor,1);
  await send('document.command',{id,direction:'undo'});
  assert.deepEqual(await capture(),old);
  assert.equal((await info()).cursor,0);
  await send('document.command',{id,direction:'redo'});
  assert.deepEqual(await capture(),expected);
  assert.equal((await info()).cursor,1);
  await send('document.save',{id});
  await send('document.discard',{id});
  const bytes=readFileSync(path);
  assert.equal(parse(bytes).model.objectReferences.unresolved.length,0);
  id=(await send('document.open',{path,editor:true})).id;
  const reopened=await capture();
  assert.deepEqual(reopened,expected);
  writeFileSync(join(out,move.operation+'.pdf'),bytes);
  save(move.operation,{name,source:sha(source),result:sha(bytes),pageList,after,old,changed,reopened,change:change.pdfChange,errors});
}));
