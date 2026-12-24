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
import { copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver, paperHeadingTreeFixtures } from './check-docx-visual-desktop.mjs';

export const t086Fixtures = paperHeadingTreeFixtures;
const ribbon = '.document-ribbon:not([hidden])';
const action = label => ribbon+' button[aria-label='+JSON.stringify(label)+']';
const tab = id => ribbon+' [data-office-tab="'+id+'"]';
const item = label => '[role=menuitemradio][aria-label='+JSON.stringify(label)+']';
const heading = id => '.word-heading-tree [data-word-heading="'+id+'"]';
const paragraph = id => '.document-body .office-page p[data-paragraph="'+id+'"]';

export async function checkDocxT086(context) {
  const {resize,mouseClick,evaluate,shot,until,ui,saveDocument,reopenSavedOffice,passed} = context;
  const {scenario,observe,word,clickGlyph,press,record,roundtrip,select,fill,submit,status,modal} = localDocxDriver(context);
  const [name] = t086Fixtures;
  await resize(1760,1002);
  await scenario(name);
  const original=await word();
  const [chapter,body,list,other] = [8,9,11,14].map(i=>original.blocks[i].id);
  const get=(w,id)=>w.blocks.find(p=>p.id===id);
  const level=(w,id)=>get(w,id).outlineLevel ?? 9;
  const align=(w,id)=>get(w,id).paragraphFormat?.alignment ?? 'left';
  const field=key=>evaluate(ui(modal+' [name="'+key+'"]')+'.value');
  const escape=async selector=>{
    await press('Escape','Escape',27);
    await until(()=>evaluate('!'+ui(selector)),'Close '+selector);
  };
  const home=async id=>{
    await clickGlyph(paragraph(id),2);
    await mouseClick(tab('home'));
  };
  const nav=async()=>{
    await mouseClick(tab('layout'));
    if (!await evaluate('!!document.querySelector("[data-word-nav-tab=outline]")?.offsetWidth')) await mouseClick(action('章节导航'));
    await mouseClick('[data-word-nav-tab=outline]');
    await observe(heading(chapter)+'[aria-level="1"]');
  };
  const steps=[];
  const verify=async (id,expected,label)=>{
    const w=await word(), block=get(w,id);
    const cursor=(await status()).cursor;
    assert.equal(level(w,id),expected);
    assert.equal(block.styleId,get(original,id).styleId,'Direct outline level preserves the style');
    if (expected<9) await observe(heading(id)+'[aria-level="'+(expected+1)+'"]');
    else await until(()=>evaluate('!'+ui(heading(id))),'Not in outline');
    await home(id);
    const style=block.styleId || 'Normal';
    await observe('.word-quick-styles [data-word-style-tile="'+style+'"][aria-pressed=true]');
    await mouseClick(action('段落设置'));
    assert.equal(await field('outlineLevel'),String(expected));
    assert.equal(await field('alignment'),align(w,id));
    await shot('docx-t086-'+label+'-dialog');
    await escape(modal);
    await mouseClick(tab('reference'));
    await mouseClick(action('目录级别'));
    const menu=item(expected===9?'不收录':'第 '+(expected+1)+' 级');
    await observe(menu+'[aria-checked=true]');
    await escape(menu);
    await mouseClick(action('目录设置'));
    const entries=()=>evaluate('Array.from(document.querySelectorAll("dialog .word-contents-preview > div"),el=>[el.firstElementChild.textContent,el.style.paddingInlineStart])');
    for (const depth of [1,2]) {
      await fill('depth',depth);
      const visible=await entries();
      assert.ok(visible.some(([text])=>text===get(original,chapter).text));
      assert.deepEqual(visible.filter(([text])=>text===block.text.trim()),expected<depth?[[block.text.trim(),'14pt']]:[],label);
    }
    await shot('docx-t086-'+label+'-contents');
    steps.push({id,label,style,outline:expected,alignment:align(w,id),list:block.listType,entries:await entries()});
    await escape(modal);
    assert.equal((await status()).cursor,cursor,'Preview leaves document history untouched');
  };
  const change=async (id,expected,alignment,label)=>{
    const prior=await word(), before=level(prior,id), old=align(prior,id);
    await home(id);
    await mouseClick(action('段落设置'));
    assert.equal(await field('outlineLevel'),String(before));
    await fill('outlineLevel',expected);
    await fill('alignment',alignment);
    await submit();
    const matches=(w,value,direction)=>level(w,id)===value && align(w,id)===direction;
    assert.ok(matches(await word(),expected,alignment));
    await roundtrip(w=>matches(w,before,old),w=>matches(w,expected,alignment));
    const after=await word();
    assert.deepEqual(get(after,id).listMarker,get(prior,id).listMarker);
    assert.equal(get(after,id).listType,get(prior,id).listType);
    await verify(id,expected,label);
  };
  const outline=w=>w.blocks.map(b=>[b.id,b.text,b.styleId,b.outlineLevel??9,b.listType,b.listMarker?.text,b.paragraphFormat?.alignment??'left']);
  const reopen=async label=>{
    const before=outline(await word());
    await saveDocument();
    await reopenSavedOffice(name,paragraph(body));
    assert.deepEqual(outline(await word()),before);
    await shot('docx-t086-'+label+'-reopened');
    await mouseClick('button.document-mode[aria-label="编辑"]');
    await observe(ribbon);
    await nav();
  };
  await nav();
  await verify(body,9,'before');
  await change(body,1,'center','body-level-2');
  // List formatting is created on this copy. Fixture 51 ships with unnumbered paragraphs only.
  await home(list);
  await mouseClick(action('项目符号'));
  const bullet=w=>get(w,list).listType==='bullet';
  await until(async()=>bullet(await word()),'Create a list item on the test copy');
  await roundtrip(w=>!bullet(w),bullet);
  await change(list,1,'right','list-level-2');
  await reopen('headings');
  if (context.savedChecklistSamples) copyFileSync(join(context.project,name),join(context.savedChecklistSamples,'docx-t086-level-two.docx'));
  await verify(body,1,'saved-body');
  await verify(list,1,'saved-list');
  // Change only paragraph spacing in an inverted selection containing two different levels and alignments.
  await home(body);
  await select(paragraph(chapter),paragraph(body),2,5,true);
  await mouseClick(action('段落设置'));
  assert.equal(await field('outlineLevel'),'');
  assert.equal(await field('alignment'),'');
  const before=await word();
  await fill('spaceBefore',23);
  await shot('docx-t086-mixed');
  await submit();
  const changed=w=>[chapter,body].every(id=>get(w,id).paragraphFormat.spaceBefore===23);
  await roundtrip(w=>!changed(w),changed);
  assert.deepEqual(outline(await word()),outline(before));

  await change(body,9,'left','body-removed');
  await change(list,9,'left','list-removed');
  await reopen('restored');
  await verify(body,9,'saved-restored-body');
  await verify(list,9,'saved-restored-list');
  const final=await word();
  assert.ok(bullet(final));
  assert.ok(changed(final));
  assert.deepEqual(final.blocks.map(b=>b.text),original.blocks.map(b=>b.text));
  assert.deepEqual(get(final,other),get(original,other));
  record('docx-t086-outline',name,{chapter,body,list,steps});
  passed('DOCX-T-086');
}
