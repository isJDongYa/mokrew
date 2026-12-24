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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {setup, out, save, parse, read, compile, sha} from './support/runtime.mjs';

test('PDF-U08-016 bookmark titles retain mixed scripts during edit, rename and rewrite',()=>setup(async({open,query,send,tool})=>{
  const file='pdf-50-canal-native-links-bookmarks-and-text.pdf';
  const {id,path}=await open(file),source=readFileSync(path);
  const bookmarks=async id=>(await query(id,'outline')).items;
  const title='VIP · 会员服务协议';
  const renamed='Premium 与 𠮷 “où” (€) 🧰';
  const history=[];
  const check=async(id,title)=>{
    const items=await bookmarks(id);
    assert.deepEqual(items.map(b=>b.title),title?[title]:[]);
    if(title)assert.equal(items[0].pageNumber,1);
    const revision=(await send('document.status',{id})).revision;
    history.push({id,revision,items});
    return items[0];
  };
  const edit=async(edit,before,after)=>{
    const revision=(await send('document.status',{id})).revision;
    await tool('document_edit',{id,revision,edit});
    await check(id,after);
    await send('document.command',{id,direction:'undo'});
    await check(id,before);
    await send('document.command',{id,direction:'redo'});
    return check(id,after);
  };
  await check(id);
  const added=await edit({operation:'addOutlineItem',title,pageNumber:1,parentOutlineId:null},undefined,title);
  const outlineId='outline:'+added.ref;
  await edit({operation:'updateOutlineItem',outlineId,title:renamed},title,renamed);
  assert.deepEqual(readFileSync(path),source);
  await send('document.save',{id});
  await send('document.discard',{id});
  const bytes=readFileSync(path);
  assert.deepEqual(bytes.subarray(0,source.length),source);
  const reopened=(await send('document.open',{path,editor:true})).id;
  await check(reopened,renamed);
  const rewritten=compile(parse(bytes),{mode:'full'});
  assert.deepEqual(read(parse(rewritten),{scope:'outline'}).items.map(b=>b.title),[renamed]);
  writeFileSync(join(out,'incremental.pdf'),bytes);
  writeFileSync(join(out,'rewritten.pdf'),rewritten);
  save('outline-unicode',{file,source:sha(source),incremental:sha(bytes),rewritten:sha(rewritten),history});
}));
