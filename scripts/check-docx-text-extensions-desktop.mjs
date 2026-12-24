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
import {strFromU8} from 'fflate';
import {sourceName,main,settings} from './docx-edition-inputs.mjs';
import {extensionText,numbering} from './docx-extension-text.mjs';
import {open} from './check-docx-story-paper-desktop.mjs';

export const fixtures=[sourceName];
export async function textExtensions(c){
  const key='text-extensions',t=await open(c,sourceName,key,(_,parts)=>extensionText(parts,'transitional',true));
  const {d}=t,paragraph=d.line('20000001');
  assert.ok(t.report.source.startsWith('a4bedf390d7d'));
  const inspect=async (stage,bold)=>{
    const word=await d.word();
    const read=await t.test.read({scope:'paragraph',id:'word:para:20000001',explainFormat:true});
    const state=await d.status(),run=read.runs[0];
    const details={stage,labels:word.blocks.map(p=>p.listMarker?.text),columns:word.sections.map(s=>s.pageLayout.footnoteColumns),
      content:word.blocks.map(p=>p.text),bold:!!run.bold,glow:run.glyphGlow,cursor:state.cursor,dirty:state.dirty};
    t.log(stage,details);
    assert.deepEqual(details.labels,['1.','2.','1.']);
    assert.deepEqual(details.columns,[2,2]);
    assert.deepEqual(details.content,['Signal','Station','Resume']);
    assert.equal(details.bold,bold);
    assert.deepEqual(details.glow,{color:'#2366AA',radius:5,alpha:1});
    await c.shot(key+'-'+stage);
  };
  await inspect('open',false);
  await d.clickGlyph(paragraph,1);
  assert.equal(await d.select(paragraph,paragraph,0,6),'Signal');
  await t.edit(()=>t.button('加粗'));
  await inspect('edit',true);
  await t.round((stage,i)=>inspect(stage,i===1));
  const {a,b,changed}=await t.save();
  assert.deepEqual(changed,[main]);
  for(const part of [numbering,settings])assert.deepEqual(b[part],a[part]);
  const text=strFromU8(b[main]);
  for(const piece of ['mc:Ignorable="ink sect w14 mkid"','ink:glow ink:rad="63500"','ink:srgbClr ink:val="2366AA"'])assert.ok(text.includes(piece));
  for(const n of [1,2,3])for(const [key,digit]of [['paraId',2],['textId',3]])assert.ok(text.includes('ink:'+key+'="'+digit+'000000'+n+'"'));
  await inspect('reopen',true);
  c.passed('EX-03');
}
