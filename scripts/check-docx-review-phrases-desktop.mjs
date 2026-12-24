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
// A Chinese term crosses the bold/italic boundary, and changes length.
// All edits, including the range comment, come from the live ribbon.
import assert from 'node:assert/strict';
import {controlDriver} from './check-docx-oc-controls-desktop.mjs';
export const sample=['docx-04-multilingual-formatting.docx'];
const prefix='留后 [',suffix='] 以后',simple='头发与发展 Internet 互联网，皇后以后',traditional='頭髮與發展 Internet 網際網路，皇后以後';
const note='核验词组转换范围';
function sampleText(xml){
  return xml.replace('普通文字 Normal  ',prefix+'头发与发').replace('加粗 Bold  ','展 Internet 互')
    .replace('斜体 Italic  ','联网，皇后以后').replace('下划线 Underline',suffix);
}
function snapshot(w){
  const p=w.blocks[3];
  return {text:p.text,style:p.styleId,
    runs:p.runs.filter(r=>r.text).map(r=>({text:r.text,bold:!!r.bold,italic:!!r.italic,line:r.underlineStyle,font:r.fontFamily,size:r.fontSize})),
    notes:(w.comments??[]).map(({id,text,startParagraphId,endParagraphId,startOffset,endOffset})=>
      ({id,text,startParagraphId,endParagraphId,startOffset,endOffset})),
    others:w.blocks.filter(b=>b.id!==p.id).map(b=>b.text)};
}
export async function checkPhrases(c){
  const t=await controlDriver(c,sample[0],'review-phrases',sampleText),{d}=t;
  const base=snapshot(t.word),first=t.word.blocks[3];
  const node='.document-body .office-page p[data-paragraph="'+first.id+'"]';
  assert.equal(base.text,prefix+simple+suffix);assert.equal(base.runs.length,4);
  const select=async value=>{
    assert.equal(await d.select(node,node,prefix.length,prefix.length+value.length),value);
    await t.idle();
  };
  await t.to('review');await select(simple);await t.press('新建批注','review');
  const form='.form-popover form';
  await t.click(form+' textarea');await c.call('Input.insertText',{text:note});
  const anchored=snapshot(await t.step('add range comment',()=>t.click(form+' button[type=submit]'),snapshot));
  assert.equal(anchored.notes.length,1);
  const expected={id:anchored.notes[0].id,text:note,startParagraphId:first.id,endParagraphId:first.id,
    startOffset:prefix.length,endOffset:prefix.length+simple.length};
  assert.deepEqual(anchored.notes,[expected]);
  if(await c.evaluate('!!document.querySelector(".word-comments:not([hidden])")'))await t.click('.word-comments button[aria-label=关闭批注]');
  const run=async (name,source,target)=>{
    await select(source);
    const result=snapshot(await t.step(name,()=>t.press(name,'review'),snapshot));
    const ranges=[prefix,'頭髮與發','展 Internet 網','際網路，皇后以後',suffix];
    const wanted=target===traditional?{...anchored,text:prefix+traditional+suffix,
      runs:anchored.runs.map((run,i)=>({...run,text:ranges[i]})),
      notes:[{...expected,endOffset:prefix.length+traditional.length}]}:anchored;
    assert.deepEqual(result,wanted);
    await t.shot(name);
  };
  await run('简转繁',simple,traditional);
  await run('繁转简',traditional,simple);
  await t.cold('converted',snapshot);
  c.passed('UI-T260','UI-T261');
}
