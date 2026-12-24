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
import {book,open,q,ribbon} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export {book};

const tab=ribbon+' [data-office-tab="insert"]';
const form='.form-popover form',field=form+' textarea[aria-label="段落"]',ok=form+' button[type=submit]';
const inspect=(c,fn,...args)=>c.evaluate('('+fn+')(...'+q(args)+')');
const para=id=>'.document-body .office-page p[data-paragraph='+q(id)+']';
const bodyText='设备交接复核。',cellText='复核编号';

export async function insertParagraph(c){
  const key='insert-paragraph',t=await open(c,book[0],key),{d}=t;
  const source=t.word.blocks,heading=source[3],table=source.findIndex(b=>b.type==='table');
  const first=source[table].rows[0].cells[0].blocks[0];
  assert.equal(heading.text,'设备交接');assert.equal(heading.styleId,'Heading1');
  assert.equal(t.word.styleSheet.styles.find(s=>s.id===heading.styleId).nextStyle,'Normal');
  assert.equal(first.text,'记录编号');
  const target=async(block,offset)=>{
    const selector=para(block.id);
    const count=await c.evaluate('document.querySelectorAll(".document-body .office-page[data-document-page]").length');
    for(let page=1;page<=count&&!await inspect(c,s=>!!document.querySelector(s),selector);page++){
      await inspect(c,n=>{document.querySelector('.document-body .office-page[data-document-page="'+n+'"]')?.scrollIntoView({block:'center',behavior:'instant'});return true},page);
      await t.idle();
    }
    await d.observe(selector);await d.clickGlyph(selector,1);
    await d.select(selector,selector,offset,offset);await t.idle();
    const caret=await d.cursor();
    assert.equal(caret.id,block.id);assert.equal(caret.offset,offset);
  };
  const launch=async block=>{
    await target(block,block.text.length);
    await t.click(tab);await clickWordRibbon(c,'button[aria-label="插入段落"]:enabled');
    await d.observe(ok+':disabled');await t.idle();await t.click(field);
    assert.equal(await inspect(c,s=>document.querySelector(s).value,field),'');
  };
  const cancel=async(block,label)=>{
    const old=await d.status(),before=(await d.word()).blocks;
    await launch(block);
    await d.typing('  ');await t.idle();
    assert.equal(await inspect(c,s=>document.querySelector(s).value,field),'  ');await d.observe(ok+':disabled');
    await c.shot(key+'-cancel-'+label);
    await d.press('Escape','Escape',27);
    await c.until(()=>inspect(c,s=>!document.querySelector(s),field),'cancel empty paragraph');
    const now=await d.status();
    assert.deepEqual([now.revision,now.cursor,now.dirty],[old.revision,old.cursor,old.dirty]);
    assert.deepEqual((await d.word()).blocks,before);t.log('cancel '+label,{cursor:now.cursor,dirty:now.dirty});
  };
  const submit=async(block,text)=>{
    await launch(block);await d.typing(text);
    await d.observe(ok+':enabled');await t.edit(()=>t.click(ok+':enabled'));
    await c.until(()=>inspect(c,s=>!document.querySelector(s),field),'close paragraph form');
  };
  const spacing=p=>[p.styleId,p.paragraphFormat.spaceBefore??0,p.paragraphFormat.spaceAfter??0];
  const check=async(stage,body,cell=false)=>{
    const blocks=structuredClone((await d.word()).blocks);
    const added=body===undefined?undefined:blocks.splice(4,1)[0];
    const inside=blocks[table].rows[0].cells[0].blocks;
    const nested=cell?inside.splice(1,1)[0]:undefined;
    assert.deepEqual(blocks,source,stage);
    if(added){
      assert.equal(added.text,body);
      assert.deepEqual(spacing(added),['Normal',0,7]);
      assert.deepEqual(spacing(blocks[3]),['Heading1',24,0]);
      assert.deepEqual(spacing(blocks[4]),[undefined,0,7]);
    }
    if(nested){
      assert.equal(nested.text,cellText);assert.deepEqual(nested.paragraphFormat,first.paragraphFormat);
    }
    t.log(stage,{cursor:(await d.status()).cursor,body:added&&{id:added.id,text:added.text,spacing:spacing(added)},
      cell:nested&&{id:nested.id,text:nested.text,spacing:spacing(nested)}});
    return {added,nested};
  };
  await cancel(heading,'body');
  await target(heading,heading.text.length);
  await t.edit(()=>d.press('Enter','Enter',13));
  const {added:split}=await check('Enter','');
  await d.observe(para(split.id));await c.shot(key+'-enter');
  await t.round((label,active)=>check('Enter '+label,active?'':undefined));
  await d.history('撤销');await t.wait(0);await check('reset');
  await submit(heading,bodyText);
  const {added}=await check('insert after heading',bodyText);
  assert.deepEqual(added.paragraphFormat,split.paragraphFormat);
  assert.deepEqual(added.directParagraphFormat,split.directParagraphFormat);
  await d.expect(para(added.id),bodyText);await c.shot(key+'-heading');
  await t.round((label,active)=>check('heading '+label,active?bodyText:undefined));
  await cancel(first,'cell');await submit(first,cellText);
  const {nested}=await check('insert in table',bodyText,true);
  const verifyCell=async item=>{
    await d.observe(para(item.id));
    const state=await inspect(c,(a,b)=>{
      const origin=document.querySelector(a).closest('td,th');
      const p=document.querySelector(b);
      p.scrollIntoView({block:'center',behavior:'instant'});
      return {sameCell:!!origin&&origin===p.closest('td,th'),value:p.textContent};
    },para(first.id),para(item.id));
    assert.deepEqual(state,{sameCell:true,value:cellText});
  };
  await verifyCell(nested);await c.shot(key+'-cell');
  await t.round((label,active)=>check('cell '+label,bodyText,!!active));
  const {changed}=await t.save();assert.deepEqual(changed,['word/document.xml']);
  const cold=await check('reopened',bodyText,true);
  assert.equal(cold.nested.id,nested.id);assert.equal(cold.added.id,added.id);
  assert.deepEqual(cold.added.paragraphFormat,split.paragraphFormat);
  d.record(key,book[0],t.report);await c.shot(key+'-cold');c.passed('UI-T154');
}
