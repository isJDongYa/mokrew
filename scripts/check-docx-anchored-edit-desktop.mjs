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
import { readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { strFromU8,strToU8,unzipSync } from 'fflate';
import { capture,independent } from './check-docx-compile-inputs.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

const main='word/document.xml',styles='word/styles.xml';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const first='word:para:45110001',other='word:para:45110002';
const a='One Twin / ',b='Two Twin',reference='Twin remains';
const l='西😀e\u0301',r='AB  ';
const run=(text,size)=>'<w:r><w:rPr><w:sz w:val="'+size+'"/><w:szCs w:val="'+size+'"/></w:rPr><w:t xml:space="preserve">'+text+'</w:t></w:r>';
const para=(id,inner,style='')=>'<w:p w14:paraId="4511000'+id+'">'+style+inner+'</w:p>';
const property=direct=>'<w:pPr><w:pStyle w:val="Measure"/>'+(direct?'<w:spacing w:after="240"/>':'')+'</w:pPr>';
function fixture(xml,parts,scenario) {
  const style='<w:style w:type="paragraph" w:styleId="Measure"><w:name w:val="Measure"/>'+
    '<w:pPr><w:spacing w:after="240"/></w:pPr></w:style>';
  parts[styles]=strToU8(strFromU8(parts[styles]).replace('</w:styles>',style+'</w:styles>'));
  const body=scenario==='inheritance'?
    para(1,run(reference,24),property(false))+para(2,run(reference,24),property(true)):
    para(1,scenario==='cluster'?run(l,24)+run(r,40):run(a+b,24))+para(2,run(reference,24));
  const field=para(3,'<w:fldSimple w:instr="=2+3">'+run('88',24)+'</w:fldSimple>');
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+field+'<w:sectPr/></w:body>');
}

export async function anchoredEdit(ctx,test,{name,scenario,focusParagraph,targets}) {
  const {project,savedChecklistSamples:out,activeDocument,host,until,evaluate,shot}=ctx;
  test.prepare((xml,parts)=>fixture(xml,parts,scenario));
  const file=join(project,name),initial=readFileSync(file),d=localDocxDriver(ctx);
  const evidence={source:hash(initial),events:[]};
  const report=()=>test.report('selection',evidence);
  await test.open();
  const focus=(id,at)=>focusParagraph(ctx,id,at);
  const paragraph=id=>test.read({scope:'paragraph',id,explainFormat:true});
  const body=async()=>(await test.read({scope:'body'})).items;
  const observe=async(label)=>{
    const status=await d.status(),id=await activeDocument();
    const documents=host.runtime.tree.startById('mokrew.documents');
    const session=documents.store.read().documents.find(row=>row.id===id);
    const entry=session.history[session.cursor-1];
    const items=await body(),paragraphs=[];
    for(const item of items)paragraphs.push(await paragraph(item.id));
    const fields=await test.read({scope:'fields'});
    const state={label,digest:hash(readFileSync(file)),revision:status.revision,cursor:status.cursor,dirty:status.dirty,
      mode:status.mode,caret:await d.cursor(),entry,paragraphs,fields:fields.items};
    evidence.events.push(state);report();
    assert.equal(paragraphs.find(p=>p.id===other).text,reference);
    assert.equal(fields.items.length,1);
    return state;
  };
  const change=async(label,command,steps=1)=>{
    const old=await d.status();
    await command();
    await until(async()=>(await d.status()).cursor===old.cursor+steps,label+' cursor');
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
    return observe(label);
  };
  const undo=label=>change(label,()=>d.history('撤销'),-1);
  const redo=label=>change(label,()=>d.history('重做'));
  const enter=()=>d.press('Enter','Enter',13);
  const save=async verify=>{
    const native=host.runtime.tree.startById('mokrew.document.docx').get(await activeDocument()).native;
    const frozen=capture(native),{bytes,...compile}=independent(frozen);
    assert.equal(frozen.ast,native.ast());
    writeFileSync(join(out,'compiled.docx'),bytes.incremental);
    const xml=bytes=>strFromU8(unzipSync(bytes)[main]);
    const actual=xml(bytes.incremental);
    verify?.(actual);
    assert.equal(hash(readFileSync(file)),hash(initial));
    evidence.compile=compile;report();
    await test.reopen();
    const saved=readFileSync(file);
    assert.equal(xml(saved),actual);
    const cold=await observe('cold');
    await shot(scenario+'-cold');
    const selector='button.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean('+ctx.ui(selector)+')'))await ctx.hit('Edit reopened page',selector);
    return cold;
  };
  const original=await observe('initial');
  const common={d,report,change,undo,redo,focus,save,original,observe,paragraph,evidence,targets};
  if(scenario==='cluster')return cluster(ctx,test,common);
  if(scenario==='inheritance')return inheritance(ctx,test,common);
  const [opening]=original.paragraphs;
  assert.equal(opening.text,a+b);
  await focus(first,a.length);
  const split=await change('split',enter);
  const [left,right]=split.paragraphs;
  assert.equal(left.text,a);assert.equal(right.text,b);
  assert.equal(split.entry.kind,'word.splitAtSelection');
  assert.equal(split.entry.newParagraphId,right.id);
  assert.deepEqual([split.caret.id,split.caret.offset],[right.id,0]);
  if(scenario==='attribute') {
    const styled=await change('new-style',()=>test.edit({kind:'word.setParagraphFormat',paragraphId:right.id,paragraphFormat:{styleId:'Measure'}}));
    assert.equal(styled.paragraphs[1].styleId,'Measure');
    assert.equal(styled.paragraphs[0].styleId,left.styleId);
    assert.equal(styled.paragraphs[1].text,b);
    await focus(first,3);
    const changed=await change('original-word',()=>d.typing('!'));
    assert.equal(changed.entry.kind,'word.editTextSelection');
    assert.equal(changed.paragraphs[0].text,'One! Twin / ');
    assert.equal(changed.paragraphs[1].text,b);
    assert.equal(changed.fields[0].result,'88');
    const refreshed=await change('refresh',()=>test.edit({kind:'word.refreshFields',fieldIds:[changed.fields[0].id],report:true}));
    assert.equal(refreshed.fields[0].result,'5');
    assert.equal((await undo('undo-field')).fields[0].result,'88');
    assert.equal((await redo('redo-field')).fields[0].result,'5');
    const cold=await save();
    assert.equal(cold.paragraphs[1].styleId,'Measure');
    assert.equal(cold.paragraphs[0].text,'One! Twin / ');
    assert.equal(cold.fields[0].result,'5');
    await focus(right.id,3);
    assert.equal((await change('continue',()=>d.typing('?'))).paragraphs[1].text,'Two? Twin');
    await undo('undo-continue');
    ctx.passed('DOCX-07-DQ-02');
    return;
  }
  const stale={kind:'word.editTextSelection',paragraphId:first,nodeRef:opening.nodeRef,
    startOffset:opening.text.lastIndexOf('Twin'),endOffset:opening.text.length,text:'replaced'};
  const deny=async(label)=>{
    const before=await d.status();
    await assert.rejects(test.edit(stale),error=>{
      (evidence.rejections??=[]).push({label,reason:error.message});report();
      return true;
    });
    assert.deepEqual(await d.status(),before);
  };
  await deny('after-split');
  const correct=await change('fresh-selection',()=>test.edit({...stale,nodeRef:right.nodeRef,
    paragraphId:right.id,startOffset:b.lastIndexOf('Twin'),endOffset:b.length}));
  assert.deepEqual(correct.paragraphs.slice(0,2).map(p=>p.text),[a,'Two replaced']);
  await undo('undo-replace');
  await redo('redo-replace');
  await undo('return-to-split');
  await focus(right.id,0);
  const joined=await change('join',()=>test.edit({kind:'word.joinParagraphs',paragraphId:first,nextParagraphId:right.id}));
  assert.equal(joined.paragraphs[0].text,a+b);
  await deny('old-ref-same-text');
  const pages=await test.pages('joined');
  assert.equal(pages[0].items[0].paragraphId,first);
  await focus(first,joined.paragraphs[0].text.lastIndexOf('Twin'));
  const end=await change('type-after-join',()=>d.typing('!'));
  assert.equal(end.paragraphs[0].text,a+'Two !Twin');
  const cold=await save();
  assert.equal(cold.paragraphs[0].text,end.paragraphs[0].text);
  await deny('closed-session');
  await focus(first,a.length);
  const again=await change('split-again',enter);
  assert.deepEqual(again.paragraphs.slice(0,2).map(p=>p.text),[a,'Two !Twin']);
  await undo('undo-split');
  ctx.passed('DOCX-07-CM-06');
}
