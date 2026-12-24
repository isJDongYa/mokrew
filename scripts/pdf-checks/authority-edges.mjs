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
import {invokeInTurn} from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import {registerHooks} from 'node:module';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {out, setup, save, sample, sha} from './support/runtime.mjs';

const protectedFile='pdf-34-calibration-packet-protection.pdf';
const pictures='pdf-57-canal-shared-image-occurrences.pdf';
const words='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const context=async({workspace,send,runtime},id,signal)=>{
  const owner=runtime.tree.startById('mokrew.documents');
  const {id:session}=await send('session.new',{name:'PDF projection'});
  const base=owner.context({workspace,session},signal);
  const ctx={...base,callId:'authority',turnId:'projection',session:{...base.session,
    turns:[{input:{references:[{kind:'document',documentId:id}]},steps:[]}]}};
  return {owner,ctx,invoke:(name,args)=>invokeInTurn(runtime,ctx,name,args)};
};

test('PDF-KT-013 signed-in reader may see a page without obtaining its text, references or image',()=>setup(async env=>{
  const {send,runtime,query,tool,project}=env;
  const source=sample(protectedFile),path=join(project,'restricted.pdf');
  writeFileSync(path,source);
  const {id}=await send('document.open',{path,editor:true,password:'synthetic-reader-34'});
  const info=await send('document.status',{id});
  const page=(await send('document.preview',{id,page:1})).content.pages[0];
  assert.ok(page.renderOps.length>0);
  assert.equal(page.textItems.length,0);
  const {owner,ctx}=await context(env,id,new AbortController().signal);
  const blocked=[];
  const reject=async(name,fn)=>{
    await assert.rejects(fn(),error=>{
      assert.match(error.message,/权限|不允许|禁止复制/);
      blocked.push([name,error.message]);
      return true;
    });
  };
  const index=await query(id,'capabilities');
  assert.equal(index.policyOnly,true);
  assert.ok(index.items.length>0&&index.items.every(i=>i.query==='denied'));
  const baseline=runtime.store.read().resources.map(r=>r.id);
  await reject('overview',()=>query(id,'overview'));
  await reject('search',()=>query(id,'search',{query:'a'}));
  await reject('selection',()=>query(id,'selection',{page:1,point:[10,100],intent:'read'}));
  for(const materialize of [false,true]) await reject('reference/'+materialize,()=>
    owner.readReferenceSelection({kind:'document',documentId:id,revision:info.revision,
      anchor:{format:'pdf',page:1,targets:[]}},ctx,materialize,true));
  await reject('render',()=>tool('document_render',{id,page:1}));
  await reject('region',()=>tool('document_render',{id,page:1,snapshot:index.snapshot,
    imageMode:'page',rect:[0,0,100,100],dpi:72}));
  assert.deepEqual(runtime.store.read().resources.map(r=>r.id),baseline);
  assert.deepEqual(await send('document.status',{id}),info);
  assert.deepEqual(readFileSync(path),source);
  save('no-copy',{file:protectedFile,sha256:sha(source),blocked,renderOps:page.renderOps.length,
    textItems:page.textItems.length,policyItems:index.items.length,published:0});
}));

test('PDF-KT-015 cancel between actual image decoding and publication then render a small region',()=>setup(async env=>{
  const {open,runtime,send}=env;
  const {id,path}=await open(pictures);
  const control=new AbortController();
  const {ctx,invoke}=await context(env,id,control.signal);
  const request=async(scope,extra={})=>{
    const result=await invoke('document_read',{id,pdf:{scope,page:1,...extra}});
    assert.ok(result.ok,result.text);
    return JSON.parse(result.text).content;
  };
  const read=await request('objects');
  const target=read.items.find(item=>item.type==='image').item;
  const source=target.resourceId;
  const stage=Symbol.for('mokrew.check.pdf.afterImageDecode');
  let decoded=0;
  globalThis[stage]=size=>{decoded=size;control.abort()};
  const hooks=registerHooks({load(url,options,next){
    const result=next(url,options);
    if (!url.endsWith('/growth.document.pdf/dist/image-extraction.js'))return result;
    const code=Buffer.from(result.source).toString('utf8');
    const line='const decoded = await reader.readImageResourceBuffer(resource);';
    assert.equal(code.split(line).length,2);
    return {...result,source:code.replace(line,line+
      'globalThis[Symbol.for("mokrew.check.pdf.afterImageDecode")](decoded.buffer.length);')};
  }});
  const resources=()=>runtime.store.read().resources.map(r=>r.id);
  const before=resources(),state=await send('document.status',{id});
  try {
    await assert.rejects(invoke('document_render',{id,page:1,snapshot:read.snapshot,
      imageMode:'decoded',resource:source}),/abort|取消|中止/iu);
    assert.ok(decoded>0);
  } finally {hooks.deregister();delete globalThis[stage]}
  await new Promise(resolve=>setImmediate(resolve));
  assert.deepEqual(resources(),before);
  assert.deepEqual(await send('document.status',{id}),state);
  ctx.signal=new AbortController().signal;
  const small=await invoke('document_render',{id,page:1,snapshot:read.snapshot,imageMode:'page',
    rect:[50,180,82,212],dpi:72});
  const bytes=runtime.resources.bytes(small.resources[0]);
  assert.deepEqual([bytes.readUInt32BE(16),bytes.readUInt32BE(20)],[32,32]);
  assert.equal(small.summary.snapshot,read.snapshot);
  assert.equal(small.summary.pdfImage.sha256,sha(bytes));
  writeFileSync(join(out,'retry.png'),bytes);
  assert.equal((await request('objects',{limit:1})).snapshot,read.snapshot);
  await new Promise(resolve=>setTimeout(resolve,100));
  assert.deepEqual(resources(),[...before,small.resources[0]]);
  assert.deepEqual(readFileSync(path),sample(pictures));
  save('cancel',{file:pictures,sha256:sha(sample(pictures)),source,decoded,afterAbort:0,retry:small.summary});
}));
