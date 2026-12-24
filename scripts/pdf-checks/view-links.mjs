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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {compile,engine,out,parse,sample,save,setup,sha} from './support/runtime.mjs';
import {fixture} from './support/commands.mjs';
import {ready,png} from './support/views.mjs';

const {applyPdfDocumentAstMutation:patch}=await engine('document/pdfDocumentAst');
const {pdfDict:d,pdfName:n,pdfRef:r,maxPdfObjectNumber:max}=await installed('document/dist/pdf/syntax/pdfObjectValues.js');

test('PDF-KV1-011 embedded navigation accepts only the declared child, never a relative file',()=>setup(async ctx=>{
  const base=fixture(44),child=fixture(50),copy='pdf-core-design2-20261218-b635c4-gotoe.pdf';
  const path=join(ctx.root,'folio-child.pdf');
  writeFileSync(path,sample(child));
  await ready(ctx,44,async({q,status,view})=>{
    const initial=await status();
    const rows=(await q('annotations',{page:1})).items;
    assert.deepEqual(rows.map(a=>a.annotation.subtype),['FileAttachment']);
    await assert.rejects(view('embedded-link',{page:1,annotationId:rows[0].annotation.id}),/内嵌 PDF/);
    assert.deepEqual(await status(),initial);
  });
  await ready(ctx,copy,async({q,view,status,name,source,path:file})=>{
    const initial=await status();
    const rows=(await q('annotations',{page:1})).items.map(n=>n.annotation);
    const refs=Object.fromEntries(rows.filter(a=>a.subtype==='Link').map(a=>[a.contents,a.id]));
    const open=(title,page=1)=>view('embedded-link',{page,annotationId:refs[title]});
    assert.deepEqual(Object.keys(refs),['Local child','Relative target','Missing child']);
    await assert.rejects(open('Local child',2),/内嵌 PDF/);
    await assert.rejects(open('Relative target'),/内嵌 PDF/);
    await assert.rejects(open('Missing child'),/内嵌 PDF/);
    const {image,...selection}=await open('Local child');
    assert.deepEqual(selection,{name:'folio-child.pdf',page:2,total:3});
    assert.deepEqual(await status(),initial);
    assert.equal(sha(readFileSync(file)),source);
    assert.equal(sha(readFileSync(path)),sha(sample(child)));
    save('KV1-011',{name,source,base,baseHash:sha(sample(base)),child,childHash:sha(sample(child)),refs,selection,image:png('KV1-011',image)});
  });
}));

test('PDF-KV1-015 field declaration read respects a cyclic Next and the action graph budget',()=>setup(async ctx=>{
  const sampleName=fixture(64);
  const seed=sample(sampleName);
  const tree=parse(seed);
  const ref=r(max(tree.model)+1);
  const root=tree.model.trailer.entries.Root;
  const entries=tree.model.catalog.entries;
  const operation=d({S:n('Named'),N:n('NextPage')});
  const chain=Array.from({length:4102},()=>d({...operation.entries}));
  const bytes=compile(patch(tree,{objects:[
    {ref:root,value:d({...entries,OpenAction:ref})},
    {ref,value:d({...entries.OpenAction.entries,Next:[ref,...chain]})},
  ]}));
  const path=join(ctx.project,'actions-limit.pdf');
  writeFileSync(path,bytes);
  writeFileSync(join(out,'KV1-015.pdf'),bytes);
  const {id}=await ctx.send('document.open',{path,editor:true});
  const status=()=>ctx.send('document.status',{id});
  const original=await status();
  const fields=await ctx.query(id,'fields',{page:1});
  const registry=(await ctx.send('document.preview',{id,revision:original.revision,view:'actions'})).content;
  const first=registry.actions.find(a=>a.trigger.key==='OpenAction');
  assert.equal(registry.limited,true);
  assert.equal(first.action.limited,true);
  const {id:node,linkedActions,next}=first.action;
  const visited=[node,...linkedActions.map(n=>n.id)];
  assert.equal(visited.length,4096);
  assert.equal(new Set(visited).size,4096);
  assert.deepEqual(next,visited);
  assert.equal(first.continuations.length,4096);
  assert.deepEqual(await ctx.query(id,'fields',{page:1}),fields);
  assert.deepEqual(await status(),original);
  assert.equal(sha(readFileSync(path)),sha(bytes));
  save('KV1-015',{sampleName,seed:sha(seed),derived:sha(bytes),node,edges:chain.length+1,visited:visited.length,
    cycle:next[0],limited:registry.limited,continuations:first.continuations.length,field:fields.items[0].name});
}));
