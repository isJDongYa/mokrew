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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {open,sha} from './check-docx-story-paper-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export const fixtures=['docx-46-cedar-well-clipboard-source.docx','docx-46-cedar-well-input-clipboard.docx'];
const para=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
const item=name=>'[role=menuitem][aria-label="'+name+'"]';
const empty='暂无复制内容',clear='清空历史记录',title='剪贴板历史';
async function show(c,t,expected,label){
  await t.button(title);await t.d.observe(item(clear));
  const entries=await c.evaluate('Array.from(document.querySelectorAll(\'[role=menuitem]\'),n=>[n.getAttribute("aria-label"),n.disabled])');
  t.log(label,{entries});await c.shot('history-'+label);
  const list=expected.length?expected.map(name=>[name,false]):[[empty,true]];
  assert.deepEqual(entries,[...list,[clear,!expected.length]]);
}
async function focus(c,t,label){
  const state=await c.until(()=>c.evaluate('(()=>{const n=document.activeElement,s=getSelection();if(!n?.closest(".document-body") || !s?.anchorNode)return;return {tag:n.tagName,selection:s.toString(),id:s.anchorNode.parentElement.closest("[data-paragraph]")?.dataset.paragraph}})()'),'paper focus restored');
  t.log(label,{state});return state;
}
export async function copyHistory(c){
  const s=await open(c,fixtures[0],'history-source');
  const board=await installMemoryClipboard(c);
  const source=join(c.project,fixtures[0]),initial=sha(readFileSync(source));
  const [heading,example]=s.word.blocks;
  const copy=async(p,end)=>{
    const target=para(p.id),expected=p.text.slice(0,end);
    await s.d.clickGlyph(target,1);
    assert.equal(await s.d.select(target,target,0,end),expected);
    await s.button('复制');
    await c.until(async()=>(await board.read())['text/plain']===expected,'copy '+expected);
    return expected;
  };
  try{
    await s.d.clickGlyph(para(example.id),2);
    await show(c,s,[],'empty');
    await s.d.press('Escape','Escape',27);
    assert.equal((await focus(c,s,'escape')).id,example.id);
    const original=await copy(example,example.text.length),latest=await copy(heading,5);
    await show(c,s,[latest,original],'ordered');
    await s.d.press('Escape','Escape',27);
    assert.equal((await focus(c,s,'keep range')).selection,latest);
    assert.equal((await s.d.status()).cursor,0);
    await c.toggleMax(false);
    const t=await open(c,fixtures[1],'history-target');
    const p=t.word.blocks[1],target=para(p.id);
    const read=async stage=>{
      const {text}=await t.test.read({scope:'paragraph',id:p.id,limit:256});
      const rich=(await t.d.word()).blocks.find(b=>b.id===p.id).runs;
      if (text!==p.text) {
        const label=rich.find(run=>run.text===original);
        assert.ok(label);
        assert.deepEqual([label.color,label.fontSize,label.bold],['#873D74',16,true]);
        assert.equal(label.styleId,'IntakeLabel2');
      }
      t.log(stage,{text,rich});return text;
    };
    await t.d.clickGlyph(target,1);
    assert.equal(await t.d.select(target,target,6,11,true),'bravo');
    await show(c,t,[latest,original],'destination');
    await t.edit(()=>t.click(item(original)));
    const expected=p.text.slice(0,6)+original+p.text.slice(11);
    assert.equal(await read('after paste'),expected);
    await t.round(async(stage,n)=>assert.equal(await read(stage),n?expected:p.text));
    assert.equal((await board.read())['text/plain'],latest);
    await t.d.clickGlyph(target,2);
    await show(c,t,[latest,original],'before-clear');
    await t.click(item(clear));
    assert.equal((await focus(c,t,'clear')).id,p.id);
    await show(c,t,[],'cleared');
    await t.d.press('Escape','Escape',27);await focus(c,t,'dismiss');
    assert.equal((await t.d.status()).cursor,1);
    assert.equal((await board.read())['text/plain'],latest);
    const saved=await t.save();
    assert.deepEqual(saved.changed.slice().sort(),['word/document.xml','word/styles.xml','word/stylesWithEffects.xml']);
    assert.equal(await read('cold'),expected);assert.equal(sha(readFileSync(source)),initial);
    await c.shot('history-reopen');c.passed('UI-T027');
  }finally{await board.dispose()}
}
