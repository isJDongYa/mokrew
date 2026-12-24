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
import {open} from './check-docx-story-paper-desktop.mjs';
import {samples,equations,transform} from './docx-equation-field-cases.mjs';

export {samples};
export const simple=c=>run(c,'simple');
export const complex=c=>run(c,'complex');
const values=equations.map(([,text])=>text);
const codes=equations.map(([code])=>'EQ '+code);
const selector='.document-body .office-page[data-document-page]:not(.word-measure):not([hidden]) p[data-paragraph] [data-word-field-id]';

async function run(c,mode){
  const name=samples[0],key='equation-'+mode;
  const {d,edit,round,word,log,test,idle,save}=await open(c,name,key,transform(mode));
  const title=word.blocks[0].id;
  const original='Equation field register',edited='Update '+original;
  const inspect=async(stage,updated,heading=original)=>{
    const rows=(await test.read({scope:'fields',limit:100})).items;
    const expected=values.map(value=>!updated || !value?'OLD':mode==='simple'?value:'');
    assert.deepEqual(rows.map(f=>f.instruction),codes);
    assert.deepEqual(rows.map(f=>f.representation),codes.map(()=>mode));
    assert.deepEqual(rows.map(f=>f.intrinsic?.text),values);
    assert.deepEqual(rows.map(f=>f.result),expected);
    assert.equal((await test.read({scope:'paragraph',id:title})).text,heading);
    const field=(await test.read({scope:'fields',id:rows[2].id})).field;
    assert.equal(field.equation.children[0].name,'rad');
    const view=await c.until(()=>c.evaluate(`(()=>{
      const nodes=[...document.querySelectorAll(${JSON.stringify(selector)})];
      if(nodes.length!==9||nodes.some((n,i)=>Number(n.dataset.wordInlineLength)!==${JSON.stringify(expected.map(v=>v.length))}[i]))return;
      return nodes.map(n=>{
        const m=n.querySelector('math'),r=(m??n).getBoundingClientRect();
        return {id:n.dataset.wordFieldId,label:m?.getAttribute('aria-label'),desc:n.getAttribute('aria-description'),text:n.textContent,
          width:r.width,height:r.height,fractions:n.querySelectorAll('mfrac').length,roots:n.querySelectorAll('mroot,msqrt').length,
          fractionInRoot:!!n.querySelector('mroot mfrac'),rootInFraction:!!n.querySelector('mfrac msqrt')};
      });
    })()`),'field text lengths '+stage);
    assert.deepEqual(view.map(f=>f.id),rows.map(f=>f.id));
    assert.deepEqual(view.map(f=>f.label??undefined),values);
    assert.deepEqual(view.map(f=>f.fractions),[1,2,1,1,1,1,1,0,0]);
    assert.deepEqual(view.map(f=>f.roots),[0,0,1,1,0,0,1,0,0]);
    assert.ok(view[2].fractionInRoot && view[3].rootInFraction);
    assert.ok(view.every(f=>f.width>1 && f.height>1));
    assert.match(view[7].desc,/保留/u);assert.equal(view[7].text,'OLD');
    assert.equal(view[8].text,'OLD');assert.equal(rows[8].locked,true);
    log(stage,{view,expected,heading});
  };
  await inspect('open',false);
  await c.shot(key+'-before');
  await d.command('显示域代码');await idle();
  const shown=await c.until(()=>c.evaluate(`(()=>{
    const fields=[...document.querySelectorAll(${JSON.stringify(selector+'[data-word-field-code]')})];
    return fields.length===9&&fields.every(f=>!f.querySelector('math'))&&fields.map(f=>f.textContent);
  })()`),'show the retained instructions');
  for(const [i,code]of codes.entries())assert.ok(shown[i].includes(code));
  log('codes',{shown});await c.shot(key+'-codes');
  await d.command('显示域代码');await idle();
  await edit(()=>d.command('更新所有正文域'));
  await inspect('updated',true);
  await round(stage=>inspect('refresh '+stage,stage==='redo'));
  await edit(()=>test.edit({kind:'word.editTextSelection',paragraphId:title,startOffset:0,endOffset:0,text:'Update '}));
  await inspect('edited',true,edited);
  await round(stage=>inspect('title '+stage,true,stage==='redo'?edited:original));
  await save();await inspect('cold',true,edited);
  await c.shot(key+'-reopened');c.passed('WF-078-'+mode);
}
