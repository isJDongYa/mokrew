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
import { testQpdf } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {execFileSync} from 'node:child_process';
import {editReady,tool,stateOf,stage,page,doubleClick} from './check-pdf-core-metrics-desktop.mjs';
import {fixture,standardFixture} from './pdf-core-standard-input.mjs';

const cohort=JSON.parse(readFileSync(new URL('pdf-core-baseline.json',import.meta.url)));
const tasks=[{name:fixture,fromText:'ill',toText:'lil'},
  ...cohort.sampled.filter(t=>/^pdf-(67|84)-/.test(t.name))];
export const pdfCoreStandardFixtures=tasks.map(t=>t.name);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

async function typeInPlace(ctx){
  const {until,evaluate,ui,call}=ctx;
  const selector=stage(1)+' [data-pdf-inline-text-target]';
  const point=await until(()=>evaluate(`(()=>{
    const span=[...document.querySelectorAll(${JSON.stringify(selector)})].find(s=>s.textContent==='ill');
    if(!span)return;
    const r=span.getBoundingClientRect();
    return {x:r.left+r.width*.48,y:r.top+r.height*.5};
  })()`),'find the three narrow glyphs');
  await doubleClick(ctx,point);
  const input=stage(1)+' .pdf-inline-text-input';
  await until(()=>evaluate(ui(input)+'?.value==="ill"'),'open native text input');
  await evaluate(ui(input)+'.select()');
  await call('Input.insertText',{text:'lil'});
  await until(()=>evaluate(ui(input)+'?.value==="lil"'),'stage the replacement');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',
    {type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,modifiers:process.platform==='darwin'?4:2});
  await until(()=>evaluate('!'+ui(input)),'commit the inline edit');
}

export async function checkPdfCoreStandardDesktop(ctx){
  const {project,savedChecklistSamples,host,workspace,firstChat,shot,saveDocument,reopenSavedOffice,until}=ctx;
  const dest=savedChecklistSamples??project;
  const results=[];
  assert.equal(tasks.length,3);
  for(const {name,fromText,toText} of tasks){
    const file=join(project,name),original=readFileSync(file);
    if(name===fixture)assert.deepEqual(original,standardFixture());
    else assert.equal(sha(original),cohort.cases.find(t=>t.name===name).sha256);
    if(results.length)await ctx.toggleMax(false);
    const id=await editReady(ctx,name,1);
    const initial=await stateOf(ctx,1);
    const target=initial.findIndex(i=>i[0]===fromText);
    assert.ok(target>=0);
    const status=()=>host.runtime.dispatch('document.status',{id});
    const before=await status();
    await shot('k223-before-'+results.length);
    if(name===fixture)await typeInPlace(ctx);
    else {
      const rows=(await tool(ctx,'document_read',{id,pdf:{scope:'text',page:1,order:'drawing'}})).content.items;
      await tool(ctx,'document_edit',{id,revision:before.revision,edit:{operation:'replaceText',
        pageNumber:1,target:rows[target].editTarget,text:toText}});
    }
    await until(async()=>(await status()).dirty,'expect a pending AST edit');
    const changed=await stateOf(ctx,1);
    assert.equal(changed[target][0],toText);
    assert.deepEqual(changed.filter((_,i)=>i!==target),initial.filter((_,i)=>i!==target));
    for(const direction of ['undo','redo']){
      await host.runtime.dispatch('document.command',{id,workspace:workspace.id,session:firstChat.id,direction});
      assert.deepEqual(await stateOf(ctx,1),direction==='undo'?initial:changed);
    }
    assert.deepEqual(readFileSync(file),original);
    await saveDocument();
    const saved=readFileSync(file);
    assert.ok(saved.length>original.length && saved.subarray(0,original.length).equals(original));
    execFileSync(testQpdf,['--check',file]);
    writeFileSync(join(dest,'checked-'+name),saved);
    await reopenSavedOffice(name,page(1));
    assert.deepEqual(await stateOf(ctx,1),changed);
    await shot('k223-reopened-'+results.length);
    results.push({name,fromText,toText,edit:name===fixture?'inline':'document_edit',
      before:sha(original),after:sha(saved),glyphRuns:changed.length,undo:true,redo:true,qpdf:0,reopen:true});
    writeFileSync(join(dest,'standard.json'),JSON.stringify(results,null,2));
    console.log('PDF-K-223/230 verified native AST, undo, redo, save and reopen',name);
  }
}
