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
import {test, after} from 'node:test';
import assert from 'node:assert/strict';
import {registerHooks} from 'node:module';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';

const key=Symbol.for('mokrew.test.pdf.resource-registration');
const hooks=registerHooks({load(url,context,next){
  const result=next(url,context);
  if(!url.endsWith('/growth.documents/dist/documents.js'))return result;
  const source=Buffer.from(result.source).toString();
  const needle="resources.push({ operation, field, sha256: createHash('sha256').update(value, 'base64').digest('hex') });";
  assert.equal(source.split(needle).length,2);
  return {...result,source:source.replace(needle,needle+'globalThis[Symbol.for("mokrew.test.pdf.resource-registration")]?.(resources);')};
}});
after(()=>{delete globalThis[key];hooks.deregister()});
const {out,save,setup,sha}=await import('./support/runtime.mjs');

test('PDF-K-D-006 fail the second resource registration after a successful staged batch',()=>setup(async ctx=>{
  const name='pdf-50-canal-native-links-bookmarks-and-text.pdf';
  const source=await ctx.open(name);
  const {path}=source;
  let {id}=source;
  const digest=()=>sha(readFileSync(path));
  const initial=digest();
  const status=()=>ctx.send('document.status',{id});
  const capture=async()=>{
    const surface=(await ctx.send('document.preview',{id,page:1})).content;
    return {
      history:await status(),revision:surface.astRevision,
      agent:(await ctx.query(id,'text',{page:1})).items[1].text,
      screen:surface.pages[0].textItems.map(r=>r.text),
      files:(await ctx.query(id,'attachments')).items.map(a=>a.filename),
    };
  };
  const before=await capture();
  const {editTarget}= (await ctx.query(id,'text',{page:1})).items[1];
  const attachments=['alpha','bravo'].map(value=>({operation:'addAttachment',filename:value+'.txt',
    contentType:'text/plain',dataBase64:Buffer.from(value).toString('base64')}));
  const next='UPPER SEA TIDE LOWER';
  const request={id,revision:before.history.revision,edit:{operation:'batch',edits:[
    {operation:'replaceText',pageNumber:1,target:editTarget,text:next},...attachments]}};
  const failures=[];
  globalThis[key]=resources=>{
    if(resources.length===2) {
      failures.push(structuredClone(resources));
      throw new Error('Simulated second resource registration failure');
    }
  };
  try {
    for(const submit of [()=>ctx.send('document.pdfEdit',request),()=>ctx.tool('document_edit',request)]) {
      await assert.rejects(submit(),/second resource registration/);
      assert.deepEqual(await capture(),before);
      assert.equal(digest(),initial);
    }
  } finally {delete globalThis[key]}
  assert.equal(failures.length,2);
  const verify=async()=>{
    const current=await capture();
    assert.equal(current.agent,next);assert.ok(current.screen.includes(next));
    assert.deepEqual(current.files.slice().sort(),['alpha.txt','bravo.txt']);
    return current;
  };
  await ctx.send('document.pdfEdit',request);
  const accepted=await verify();
  assert.equal(accepted.history.cursor,before.history.cursor+1);
  await ctx.send('document.command',{id,direction:'undo'});
  const old=await capture();
  assert.deepEqual([old.screen,old.agent,old.files],[before.screen,before.agent,before.files]);
  await ctx.send('document.command',{id,direction:'redo'});
  await verify();
  await ctx.send('document.save',{id,revision:(await status()).revision});
  await ctx.send('document.discard',{id});
  id=(await ctx.send('document.open',{path,editor:true})).id;
  const reopened=await verify();
  writeFileSync(join(out,'K-D-006.pdf'),readFileSync(path));
  save('K-D-006',{name,initial,failures,before:before.agent,previous:before.files,new:accepted.agent,files:reopened.files,reopened:digest()});
}));
