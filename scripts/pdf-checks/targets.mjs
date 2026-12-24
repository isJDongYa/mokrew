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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { out, parse, read, save, sample, setup, sha } from './support/runtime.mjs';

const ledger='pdf-core-mokrew-k108-flow-20261214-6c4f.pdf';
const forms='pdf-core-mokrew-k155-cid-widgets-20261214-8caf.pdf';
const objects='pdf-core-mokrew-k132-nested-shared-20261214-4b9f.pdf';
const locked='pdf-ui-locked-annotations-20261211.pdf';
const input='pdf-87-native-replacement-font.pdf';
const action=(item,name,args={})=>{
  const chosen=item.editing.actions.find(a=>a.edit.operation===name);
  assert.ok(chosen,name+' '+JSON.stringify(item.editing));
  assert.deepEqual(Object.keys(args).sort(),chosen.required.toSorted());
  return {...chosen.edit,...args};
};
const legacy=({operation,...attributes})=>({...attributes,kind:'pdf.'+operation});

test('PDF-K-029 Agent builds native transactions using only the returned operation template and required values',()=>setup(async ctx=>{
  const facts=[];
  for (const [name,scope,op,select,payload,project] of [
    [input,'text','replaceText',list=>list[0],{text:'LEFT LOW TIDE RIGHT'},list=>list[0].text],
    [ledger,'objects','deleteVectorPath',list=>list.find(i=>i.type==='path'),{},list=>list.filter(i=>i.type==='path').length],
    [objects,'objects','deleteFormInstance',list=>list.find(i=>i.type==='form'),{},list=>list.filter(i=>i.type==='form').length],
    ['pdf-57-canal-shared-image-occurrences.pdf','objects','setImageOpacity',list=>list[1],{opacity:.35},list=>list[1].item.opacity],
    [forms,'fields','setFormFieldValue',list=>list[1],{value:'汉'},list=>list[1].value],
    [locked,'annotations','moveAnnotation',list=>list[1],{x:52,y:125},list=>list[1].annotation.rect],
  ]){
    const {id,path}=await ctx.open(name);
    const active=()=>ctx.query(id,scope,{page:1,editHints:true});
    const status=()=>ctx.send('document.status',{id});
    const disk=(await ctx.tool('document_read',{path,pdf:{scope,page:1,editHints:true}})).content;
    assert.ok(disk.items.length);
    for(const item of disk.items) {
      assert.deepEqual(item.editing.actions,[]);
      assert.equal(item.editing.reason,'read-only');
    }
    const initial=await active();
    const target=select(initial.items);
    const edit=action(target,op,payload);
    const apply=async value=>ctx.tool('document_edit',{id,revision:(await status()).revision,edit:value});
    assert.equal(edit.documentId,initial.documentId);
    assert.equal(edit.revision,initial.revision);
    if (scope==='fields') {
      assert.equal(initial.items[0].editing.reason,'field-group');
      assert.equal(target.editing.constraints.maxLength,3);
      await assert.rejects(apply({...edit,objectHandle:initial.items[0].handle}),/查询目标/);
    }
    if (scope==='annotations') {
      assert.equal(initial.items[0].editing.reason,'annotation-locked');
      assert.equal(target.editing.constraints.contentsLocked,true);
      await assert.rejects(apply({...edit,annotationId:initial.items[2].annotation.id}),/查询目标/);
    }
    if (scope==='objects'&&name===objects) {
      assert.deepEqual(initial.items[0].editing.actions.map(a=>a.edit.operation),['replaceImageOccurrence']);
      assert.equal(initial.items[1].editing.actions[0].edit.target.nested.calls.length,2);
    }
    if (scope==='text') assert.deepEqual(target.editing.constraints.legalOffsets,target.legalOffsets);
    await assert.rejects(apply({...edit,documentId:'foreign'}),/document/);
    assert.equal((await status()).cursor,0);
    const applied=await apply(edit);
    assert.equal(applied.pdfChange.changed,true);
    const before=project(initial.items),after=project((await active()).items);
    assert.notDeepEqual(after,before);
    await assert.rejects(apply(edit),/stale/);
    assert.equal((await status()).cursor,1);
    for (const [direction,expected] of [['undo',before],['redo',after]]) {
      await ctx.send('document.command',{id,direction});
      assert.deepEqual(project((await active()).items),expected);
    }
    assert.deepEqual(readFileSync(path),sample(name));
    await ctx.send('document.save',{id});
    await ctx.send('document.discard',{id});
    const bytes=readFileSync(path);
    const tree=parse(bytes);
    assert.equal(tree.model.objectReferences.unresolved.length,0);
    assert.deepEqual(project(read(tree,{scope,page:1}).items),after);
    const next=await ctx.send('document.open',{path,editor:true});
    assert.deepEqual(project((await ctx.query(next.id,scope,{page:1})).items),after);
    writeFileSync(join(out,op+'.pdf'),bytes);
    facts.push({name,op,scope,before,after,hash:sha(bytes),hint:target.editing});
  }
  save('targets',facts);
}));

test('PDF-K-033 late locked annotation or lock installed by the batch stops every entry path',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(locked);
  const start=await ctx.send('document.status',{id});
  const readAll=()=>ctx.query(id,'annotations',{page:1,editHints:true});
  const initial=await readAll();
  const list=initial.items;
  const safe=action(list[2],'moveAnnotation',{x:60,y:90});
  const set=action(list[2],'setAnnotationFlags',{flags:128});
  const move={operation:'moveAnnotation',annotationId:list[0].annotation.id,pageNumber:1,x:35,y:190};
  const overwrite={operation:'updateFreeTextAnnotation',pageNumber:1,annotationId:list[1].annotation.id,text:'hidden overwrite'};
  const receipt=[];
  for (const [kind,run] of [
    ['manual',args=>ctx.send('document.pdfEdit',args)],
    ['agent',args=>ctx.tool('document_edit',args)],
    ['legacy',args=>ctx.send('document.command',args)],
    ['legacy-agent',args=>ctx.tool('document_edit',args)],
  ]) {
    for(const edits of [[move],[safe,move],[safe,overwrite],[set,safe]]) {
      const change=kind.startsWith('legacy') ?
        {command:edits.length===1?legacy(edits[0]):{kind:'document.batch',commands:edits.map(legacy)}} :
        {edit:edits.length===1?edits[0]:{operation:'batch',edits}};
      let reason;
      await assert.rejects(run({id,revision:start.revision,...change}),error=>{
        reason=error.message;
        return /锁定/.test(reason);
      });
      assert.deepEqual(await readAll(),initial);
      assert.deepEqual((await ctx.send('document.status',{id})).revision,start.revision);
      assert.deepEqual(readFileSync(path),sample(locked));
      receipt.push({kind,ops:edits.map(e=>e.operation),reason});
    }
  }
  save('protected-actions',receipt);
}));
