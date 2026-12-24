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
import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync, writeFileSync, copyFileSync, existsSync, renameSync, statSync, unlinkSync} from 'node:fs';
import {join} from 'node:path';
import {save, sha, setup, out, sample} from './support/runtime.mjs';
import {fixture} from './support/commands.mjs';

test('PDF-K-E-008 keep uncommitted source changes distinct from removal or same-path replacement',()=>setup(async ctx=>{
  const name=fixture(50),other=fixture(9);
  let {id,path}=await ctx.open(name);
  const selected=join(ctx.project,'selected.pdf');
  const status=()=>ctx.send('document.status',{id,checkSource:true,keepDraft:true});
  const rows=async()=> (await ctx.query(id,'text',{page:1})).items;
  const target=(await rows())[1];
  const initial=statSync(path).ino;
  const text='UPPER SEA TIDE LOWER';
  await ctx.send('document.pdfEdit',{id,revision:(await status()).revision,edit:{
    operation:'replaceText',target:target.editTarget,pageNumber:1,text}});
  const dirty=await status();
  const findings=[];
  const check=async(state,reason)=>{
    const value=await status();
    assert.deepEqual([value.sourceState,value.pdfSourceChange],[state,reason]);
    assert.deepEqual([value.dirty,value.cursor,value.revision],[true,dirty.cursor,dirty.revision]);
    assert.equal((await rows())[1].text,text);
    await assert.rejects(ctx.send('document.save',{id,revision:value.revision}),/磁盘文件已外部修改/);
    assert.equal((await rows())[1].text,text);
    assert.equal((await status()).dirty,true);
    findings.push({state,reason,agent:text});
  };
  const external=sample(other);
  writeFileSync(path,external);
  assert.equal(statSync(path).ino,initial);
  await check('changed','modified');
  assert.deepEqual(readFileSync(path),external);
  const incoming=join(ctx.project,'incoming.pdf');
  writeFileSync(incoming,external);
  renameSync(incoming,path);
  assert.notEqual(statSync(path).ino,initial);
  await check('changed','replaced');
  assert.deepEqual(readFileSync(path),external);
  unlinkSync(path);await check('missing',undefined);assert.ok(!existsSync(path));
  writeFileSync(path,external);
  for(const [direction,expected] of [['undo',target.text],['redo',text]]){
    await ctx.send('document.command',{id,direction});
    assert.equal((await rows())[1].text,expected);
  }
  await ctx.send('document.save',{id,path:selected,revision:(await status()).revision});
  await ctx.send('document.discard',{id});
  assert.deepEqual(readFileSync(path),external);
  id=(await ctx.send('document.open',{path:selected,editor:true})).id;
  assert.equal((await rows())[1].text,text);
  const rescued=sha(readFileSync(selected));
  copyFileSync(selected,join(out,'K-E-008.pdf'));
  await ctx.send('document.discard',{id});
  id=(await ctx.send('document.open',{path,editor:true})).id;
  assert.equal((await ctx.query(id,'overview')).pageCount,6);
  assert.equal((await status()).dirty,false);
  save('K-E-008',{name,source:sha(sample(name)),other,replacement:sha(external),rescued,findings,reloadedPages:6});
}));

test('PDF-K-E-008 preserve the approved external cross-reference bytes until the companion is restored',()=>setup(async ctx=>{
  const base='arlington-v002-external-xref/pdf-1.7/';
  const source=sample(base+'reference-external.pdf');
  const path=join(ctx.project,'historical.pdf');
  const required=join(ctx.project,'offset-table.bin');
  const companion=sample(base+'offset-table.bin');
  writeFileSync(path,source);writeFileSync(required,companion);
  const authorized={pdfExternalXrefPaths:[required],editor:true};
  let {id}=await ctx.send('document.open',{path,...authorized});
  await ctx.send('document.mode',{id,edit:true});
  const status=()=>ctx.send('document.status',{id,checkSource:true,keepDraft:true});
  await ctx.send('document.pdfEdit',{id,revision:(await status()).revision,edit:{operation:'setMetadata',values:{Title:'Recovered companion'}}});
  const overview=()=>ctx.query(id,'overview');
  const before=await overview(),initial=await status();
  const reasons=[];
  for(const op of ['companion-missing','companion-changed']){
    if(op==='companion-missing')unlinkSync(required);
    else writeFileSync(required,Buffer.alloc(companion.length));
    const state=await status();
    assert.deepEqual([state.sourceState,state.pdfSourceChange,state.revision],['changed',op,initial.revision]);
    assert.ok(!('pdfXrefCompanions' in state));
    await assert.rejects(ctx.send('document.save',{id,revision:state.revision}),/交叉引用/);
    assert.deepEqual(readFileSync(path),source);
    assert.deepEqual(await overview(),before);
    reasons.push({kind:op,pages:before.pageCount,dirty:state.dirty});
  }
  writeFileSync(required,companion);
  assert.equal((await status()).sourceState,undefined);
  for(const direction of ['undo','redo'])await ctx.send('document.command',{id,direction});
  await ctx.send('document.save',{id,revision:(await status()).revision});
  await ctx.send('document.discard',{id});
  id=(await ctx.send('document.open',{path,...authorized})).id;
  assert.equal((await overview()).pageCount,1);
  assert.equal((await status()).dirty,false);
  copyFileSync(path,join(out,'companion.pdf'));
  copyFileSync(required,join(out,'offset-table.bin'));
  save('K-E-008-companion',{base,source:sha(source),companion:sha(companion),reasons,saved:sha(readFileSync(path))});
}));
