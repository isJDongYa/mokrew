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
import {selectionFixtures} from './check-docx-selection-desktop.mjs';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {action,book,open,q,sha} from './check-docx-story-paper-desktop.mjs';
import {dragWordParagraphText} from './check-docx-visual-desktop.mjs';

export {book,selectionFixtures};
const primary=process.platform==='darwin'?4:2;
const probe=(c,fn,...args)=>c.evaluate('('+fn+')(...'+q(args)+')');
const chars=p=>p.runs.flatMap(r=>Array.from(r.text,c=>[c,!!r.bold,!!r.italic,r.underlineStyle??'none',r.fontSize,r.color]));
const active=c=>probe(c,()=>{
  const s=getSelection();
  return {text:s.toString(),id:s.focusNode?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph};
});

export async function dropThenBold(c){
  const key='move-then-bold',t=await open(c,book[0],key),{d}=t;
  const [a,b]=t.word.blocks.slice(4,6),from=d.line('E0000004'),to=d.line('E0000005');
  const phrase='接班后先核对站点',start=a.text.indexOf(phrase),dest=b.text.indexOf('同一测点');
  assert.deepEqual([a.text.slice(0,start),b.text.slice(0,dest)],['设备交接  ','数据核对  ']);
  const expected=[chars(a),chars(b)],unchanged=blocks=>blocks.filter(row=>![a.id,b.id].includes(row.id));
  const check=async(stage,depth,reader=false)=>{
    const {blocks}=await d.word(),[source,target]=structuredClone(expected);
    if(depth){
      const span=source.splice(start,phrase.length);
      if(depth===2)for(const glyph of span)glyph[1]=true;
      target.splice(dest,0,...span);
    }
    const state={cursor:(await d.status()).cursor,target:blocks[5].text,selection:await active(c),
      pressed:await probe(c,s=>document.querySelector(s)?.ariaPressed,action('加粗'))};
    t.log(stage,state);
    assert.equal(state.cursor,reader?0:depth);
    assert.deepEqual(unchanged(blocks),unchanged(t.word.blocks));
    for(const [i,glyphs] of [source,target].entries()){
      const p=blocks[i+4],original=t.word.blocks[i+4];
      assert.equal(p.id,original.id);assert.deepEqual(p.paragraphFormat,original.paragraphFormat);
      assert.equal(p.text,glyphs.map(g=>g[0]).join(''));assert.deepEqual(chars(p),glyphs);
    }
    if(!reader){
      const selected={text:phrase,id:depth?b.id:a.id};
      await c.until(async()=>q(await active(c))===q(selected),'selection after '+stage);
      await d.observe(action('加粗')+'[aria-pressed="'+String(depth===2)+'"]');
      t.log(stage+' ribbon',{selection:await active(c),bold:depth===2});
    }
  };
  await dragWordParagraphText(c,from,a.text,start,start+phrase.length);await t.idle();
  await check('selected',0);
  const mouse=(type,point,buttons)=>c.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons,clickCount:1});
  const origin=await d.clickGlyph(from,start+3,[]);
  await mouse('mouseMoved',origin,0);await mouse('mousePressed',origin,1);
  await mouse('mouseMoved',{x:origin.x,y:origin.y+10},1);
  const at=await d.clickGlyph(to,dest,[]);
  await mouse('mouseMoved',at,1);
  await d.observe('.word-text-drop-caret[data-word-drop-effect="move"]');
  await c.shot(key+'-target');
  await t.edit(()=>mouse('mouseReleased',at,0));await check('moved',1);
  await c.shot(key+'-moved');
  await t.edit(()=>d.press('b','KeyB',66,primary));await check('bold',2);
  await c.shot(key+'-bold');
  for(const [command,depth] of [['撤销',1],['撤销',0],['重做',1],['重做',2]]){
    await d.history(command);await t.wait(depth);await check(command+' '+depth,depth);
  }
  const {changed}=await t.save();assert.deepEqual(changed,['word/document.xml']);
  await check('reopened',2,true);d.record(key,book[0],t.report);
  c.passed('DOCX drag and format selection after drop');
}

export async function additiveUnderline(c){
  const key='additive-underline',[file,other]=selectionFixtures;
  const t=await open(c,file,key),{d}=t;
  assert.ok(t.report.source.startsWith('54c56b269531'));
  const first='Brass ledger',second='West route map';
  const ranges=[[1,first],[3,second]].map(([index,term])=>{
    const p=t.word.blocks[index],start=p.text.indexOf(term);assert.ok(start>0);
    return {index,term,start,end:start+term.length,p,selector:d.line(p.id.slice(-8))};
  });
  const [a,b]=ranges;
  const highlights=()=>probe(c,()=>[...CSS.highlights.get('word-copy-selection')??[]].map(r=>r.toString()));
  const inspect=async stage=>{
    const selection=await active(c),collected=await highlights();
    const ribbon=await probe(c,s=>s.map(css=>document.querySelector(css)?.ariaPressed),['加粗','斜体','下划线'].map(action));
    const summary=await d.text('.word-collected-status:not([hidden])');
    t.log(stage,{selection,collected,ribbon,summary,cursor:(await d.status()).cursor});
    return {selection,collected,ribbon,summary};
  };
  const check=async(stage,changed,reader=false)=>{
    const w=await d.word();
    assert.equal((await d.status()).cursor,changed&&!reader?1:0);
    assert.deepEqual(w.blocks.map(p=>p.text),t.word.blocks.map(p=>p.text));
    for(const [i,row] of w.blocks.entries()){
      const target=ranges.find(r=>r.index===i),original=t.word.blocks[i];
      if(!changed||!target){assert.deepEqual(row,original);continue}
      const glyphs=chars(original);
      for(const item of glyphs.slice(target.start,target.end))item[3]='single';
      assert.deepEqual(chars(row),glyphs);assert.equal(row.id,original.id);
      assert.deepEqual(row.paragraphFormat,original.paragraphFormat);
    }
    if(reader)return;
    const state=await inspect(stage);
    assert.deepEqual(state.selection,{id:b.p.id,text:second});
    assert.deepEqual(state.collected,[first,second]);assert.match(state.summary,/已收集选区 · 2 ·/u);
    assert.deepEqual(state.ribbon,['mixed','mixed',String(!!changed)]);
  };
  await dragWordParagraphText(c,a.selector,a.p.text,a.start,a.end);await t.idle();
  assert.deepEqual(await active(c),{id:a.p.id,text:first});
  assert.deepEqual((await inspect('first')).ribbon,['true','false','false']);
  const from=await d.clickGlyph(b.selector,b.start,[]),to=await d.clickGlyph(b.selector,b.end,[]);
  const input=(type,point,buttons)=>c.call('Input.dispatchMouseEvent',{type,...point,buttons,
    button:'left',clickCount:1,modifiers:primary});
  await input('mouseMoved',from,0);await input('mousePressed',from,1);
  await input('mouseMoved',{x:from.x+6,y:from.y},1);await input('mouseMoved',to,1);
  await input('mouseReleased',to,0);await t.idle();
  await c.shot(key+'-ranges');await check('modifier drag',false);
  await t.edit(()=>d.press('u','KeyU',85,primary));await check('underlined',true);
  await c.shot(key+'-applied');await t.round(check);
  await d.clickGlyph(d.line('00008403'),3);await t.idle();
  assert.deepEqual(await highlights(),[]);
  assert.deepEqual((await inspect('ordinary caret')).ribbon,['false','false','false']);
  const {changed}=await t.save();assert.deepEqual(changed,['word/document.xml']);
  await check('reopened',true,true);await c.shot(key+'-reopened');
  d.record(key,file,t.report);
  await c.toggleMax(false);
  const otherKey='register-caret',u=await open(c,other,otherKey);
  assert.ok(u.report.source.startsWith('8129b1bedcfb'));
  const p=u.d.line('00008412');
  assert.equal(await u.d.select(p,p,0,5),'Blank');await u.idle();
  assert.deepEqual(await highlights(),[]);await u.d.observe(action('下划线')+'[aria-pressed=false]');
  assert.deepEqual((await u.d.word()).blocks,u.word.blocks);
  const {dirty,cursor}=await u.d.status();assert.deepEqual([cursor,dirty],[0,false]);
  assert.equal(sha(readFileSync(join(c.project,other))),u.report.source);
  u.log('independent document',{cursor,dirty,selection:await active(c)});
  await c.shot(otherKey);c.passed('DOCX additive selection and keyboard underline');
}
