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
import {registerHooks} from 'node:module';
import assert from 'node:assert/strict';
import test from 'node:test';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {out, parse, read, sample, save, setup, sha} from './support/runtime.mjs';

const name='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const observe=async({send,query},id)=>{
  const a=await send('document.status',{id});
  const pages=(await query(id,'overview')).pages.map(p=>p.pageId);
  const texts=[];
  for(let page=1;page<=pages.length;page++) texts.push((await query(id,'text',{page})).items.map(i=>i.text));
  const b=await send('document.status',{id});
  assert.deepEqual(a,b);
  return {id,version:a.version,revision:a.revision,cursor:a.cursor,historyNode:a.historyNode,
    savedNode:a.savedNode,dirty:a.dirty,pages,texts};
};
// Pause the installed writer after it produced real bytes and before publication.
const hooks=registerHooks({load(url,context,next){
  const result=next(url,context);
  if (!url.endsWith('/growth.documents/dist/documents.js')) return result;
  const source=Buffer.from(result.source).toString();
  const line='const bytes = Buffer.from(await provider.serialize(entry.id, this.historyLength(entry) === 0));';
  assert.equal(source.split(line).length,2);
  return {...result,source:source.replace(line,line+
    'await globalThis[Symbol.for("mokrew.test.pdf.afterDownloadSerialization")]?.(entry.id);')};
}});
test.after(()=>hooks.deregister());

test('PDF-KD-001/002/004/007 a second open sees the active page order and cannot discard a newer edit',()=>setup(async ctx=>{
  const {send,open}=ctx;
  const {id,path}=await open(name);
  const original=sample(name);
  const initial=await observe(ctx,id);
  const move={operation:'movePage',pageNumber:1,position:initial.pages.length};
  await send('document.pdfEdit',{id,revision:initial.revision,edit:move});
  const edited=await observe(ctx,id);
  const shifted=items=>items.slice(1).concat(items.slice(0,1));
  assert.deepEqual(edited.pages,shifted(initial.pages));
  assert.deepEqual(edited.texts,shifted(initial.texts));
  assert.equal(edited.cursor,1);
  assert.equal(edited.revision,initial.revision+1);
  assert.equal(edited.dirty,true);
  assert.equal(edited.version,initial.version);
  const twin=await send('document.open',{path,editor:true});
  assert.equal(twin.id,id);
  assert.deepEqual(await observe(ctx,twin.id),edited);
  await assert.rejects(send('document.discard',{id,revision:initial.revision}),/修改|版本/u);
  assert.deepEqual(await observe(ctx,id),edited);
  await send('document.command',{id:twin.id,revision:edited.revision,direction:'undo'});
  const restored=await observe(ctx,id);
  assert.equal(restored.dirty,false);
  assert.equal(restored.cursor,0);
  assert.deepEqual(restored.pages,initial.pages);
  assert.deepEqual(restored.texts,initial.texts);
  await send('document.command',{id,revision:restored.revision,direction:'redo'});
  const redone=await observe(ctx,twin.id);
  assert.equal(redone.historyNode,edited.historyNode);
  assert.deepEqual(redone.pages,edited.pages);
  assert.deepEqual(redone.texts,edited.texts);
  assert.deepEqual(readFileSync(path),original);
  await send('document.save',{id,revision:redone.revision});
  const published=await observe(ctx,id);
  assert.equal(published.dirty,false);
  assert.equal(published.savedNode,published.historyNode);
  assert.notEqual(published.version,initial.version);
  const output=readFileSync(path);
  assert.deepEqual(output.subarray(0,original.length),original);
  await send('document.discard',{id,revision:published.revision});
  const fresh=await send('document.open',{path,editor:true});
  const reopened=await observe(ctx,fresh.id);
  assert.notEqual(reopened.id,id);
  assert.deepEqual(reopened.texts,edited.texts);
  assert.equal(reopened.dirty,false);
  writeFileSync(join(out,'moved.pdf'),output);
  save('active',{name,original:sha(original),saved:sha(output),initial,edited,twin:twin.id,restored,redone,published,reopened});
}));

test('PDF-KD-010 discard stale downloads before registering an asset, keep an approved download separate from a save',()=>setup(async ctx=>{
  const {send,open,runtime,query}=ctx;
  const {id,path}=await open(name);
  const initial=await observe(ctx,id);
  const original=sample(name);
  const snapshots=()=>runtime.store.read().resources.map(item=>item.id);
  const edit=async(state,word)=>{
    const target=(await query(id,'text',{page:1})).items[1].editTarget;
    await send('document.pdfEdit',{id,revision:state.revision,edit:{operation:'replaceText',pageNumber:1,target,text:'UPPER '+word+' TIDE LOWER'}});
    return observe(ctx,id);
  };
  const download=revision=>send('document.download',{id,revision});
  const blue=await edit(initial,'BLUE');
  const before=snapshots();
  await assert.rejects(download(initial.revision),/版本|修改|变更/u);
  assert.deepEqual(snapshots(),before);
  const key = Symbol.for('mokrew.test.pdf.afterDownloadSerialization');
  const wait=Promise.withResolvers(),release=Promise.withResolvers();
  let green;
  try {
    globalThis[key]=async target=>{
      if (target===id) {wait.resolve();await release.promise;}
    };
    const pending=download(blue.revision);
    await Promise.race([wait.promise,pending.then(()=>assert.fail('expected suspended PDF serialization'))]);
    green=await edit(blue,'GREEN');
    release.resolve();
    await assert.rejects(pending,/版本|修改|变更/u);
  } finally { release.resolve();delete globalThis[key]; }
  assert.deepEqual(snapshots(),before);
  assert.deepEqual(await observe(ctx,id),green);
  const copy=await download(green.revision);
  const bytes=runtime.resources.bytes(copy.id);
  const text=read(parse(bytes),{scope:'text',page:1}).items.map(r=>r.text);
  assert.deepEqual(text,green.texts[0]);
  assert.ok(text.includes('UPPER GREEN TIDE LOWER'));
  assert.deepEqual(readFileSync(path),original);
  assert.equal(green.dirty,true);
  assert.deepEqual(await observe(ctx,id),green);
  for (const [direction,stage] of [['undo',blue],['redo',green]]) {
    await send('document.command',{id,direction});
    assert.deepEqual((await observe(ctx,id)).texts,stage.texts);
  }
  await send('document.save',{id});
  await send('document.discard',{id});
  const fresh=await send('document.open',{path,editor:true});
  assert.deepEqual((await observe(ctx,fresh.id)).texts,green.texts);
  assert.deepEqual(readFileSync(path),bytes);
  writeFileSync(join(out,'download.pdf'),bytes);
  save('download',{initial,blue,green,original:sha(original),copy:sha(bytes),text});
}));

test('PDF-KD-006 a document resource requires the active editor owner and a current revision',()=>setup(async ctx=>{
  const {send,project}=ctx;
  const a=(await send('session.new',{name:'PDF A'})).id;
  const b=(await send('session.new',{name:'PDF B'})).id;
  const file='pdf-44-harbor-multiscope-associated-files.pdf';
  const source=sample(file),path=join(project,file);
  writeFileSync(path,source);
  const {id}=await send('document.open',{path,editor:true,session:a});
  await send('document.mode',{id,session:a,edit:true});
  const state=()=>send('document.status',{id,session:a});
  const first=await state();
  const readFile=async(session,resource,revision)=>Buffer.from((await send('document.resource',{id,session,resource,revision})).base64,'base64');
  const find=async()=>{
    const {content}=await send('document.preview',{id,session:a,page:1});
    const item=content.attachments.find(r=>r.filename==='manifest.csv');
    assert.ok(item?.resourceId);
    return item;
  };
  const attachment=await find();
  const original=await readFile(a,attachment.resourceId,first.revision);
  await assert.rejects(readFile(b,attachment.resourceId,first.revision),/会话|引用/u);
  await assert.rejects(send('document.download',{id,session:b,revision:first.revision}),/会话|引用/u);
  assert.deepEqual(await state(),first);
  const data=Buffer.from('item,weight\ncargo,57\n');
  await send('document.pdfEdit',{id,session:a,revision:first.revision,edit:{operation:'updateAttachment',
    attachmentId:attachment.id,contentType:'text/csv',dataBase64:data.toString('base64')}});
  const changed=await state();
  const next=await find();
  await assert.rejects(readFile(a,next.resourceId,first.revision),/版本/u);
  await assert.rejects(readFile(a,attachment.resourceId,changed.revision),/引用/u);
  await assert.rejects(readFile(b,next.resourceId,changed.revision),/会话|引用/u);
  assert.deepEqual(await readFile(a,next.resourceId,changed.revision),data);
  for (const [direction,expected] of [['undo',original],['redo',data]]) {
    await send('document.command',{id,session:a,direction});
    assert.deepEqual(await readFile(a,(await find()).resourceId,(await state()).revision),expected);
  }
  assert.deepEqual(readFileSync(path),source);
  await send('document.save',{id,session:a});
  await send('document.discard',{id,session:a});
  const fresh=await send('document.open',{path,editor:true,session:a});
  const preview=await send('document.preview',{id:fresh.id,session:a,page:1});
  const token=preview.content.attachments.find(r=>r.filename==='manifest.csv').resourceId;
  const resource=await send('document.resource',{id:fresh.id,session:a,revision:fresh.revision,resource:token});
  assert.deepEqual(Buffer.from(resource.base64,'base64'),data);
  const bytes=readFileSync(path);
  writeFileSync(join(out,'attachment.pdf'),bytes);
  save('binding',{file,source:sha(source),published:sha(bytes),first:first.revision,changed:changed.revision,
    input:sha(original),output:sha(data),tokenChange:attachment.resourceId!==next.resourceId});
}));
