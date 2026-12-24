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
import {tableSession} from './check-docx-pen-choices-desktop.mjs';
export {book} from './check-docx-pen-choices-desktop.mjs';

const para=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
const tab='.document-ribbon:not([hidden]) [data-office-tab=table]';
const item=label=>'[role^="menuitem"][aria-label="'+label+'"]';
const cases={
  SUM:{name:'求和',values:['21.78','21.91'],result:'43.69',id:'UI-B065'},
  AVERAGE:{name:'平均值',values:['2','4','6'],result:'4',id:'UI-B066'},
  MAX:{name:'最大值',values:['9','12','3'],result:'12',id:'UI-B067'},
  MIN:{name:'最小值',values:['-3','0','7'],result:'-3',id:'UI-B068'},
};
async function calculate(c,op){
  const key='calc-'+op;
  const {d,t,note,original,choose,pointer,wait,history,table}=await tableSession(c,key);
  const {name,values,result,id}=cases[op],sum=op==='SUM';
  const range=sum?'C8:C9':'A10:C10',dest=sum?'C10':'D10';
  const [r0,c0,r1,c1]=sum?[7,2,8,2]:[9,0,9,2];
  const label=name+' ('+range+')';
  const action=item(label);
  const depth=(await d.status()).cursor;
  const cell=(g,r,c)=>g.items[r].cells[c].firstBlock;
  const cancel=async()=>{await d.press('Escape','Escape',27);await d.idle()};
  const scenario=async (step,writable)=>{
    const g=await table();
    const first=para(cell(g,r0,c0).id),last=para(cell(g,r1,c1).id);
    await d.node(first,'n.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
    const position=q=>d.node(q,'({x:n.getBoundingClientRect().left+5,y:n.getBoundingClientRect().top+n.getBoundingClientRect().height/2})');
    const a=await position(first),b=await position(last);
    await pointer('mousePressed',a);await pointer('mouseMoved',b);await pointer('mouseReleased',b);
    const selected=await c.evaluate('Array.from(document.querySelectorAll(".document-body [data-word-cell-selected]"),n=>n.textContent)');
    note(step+'-selection',{a,b,selected});assert.deepEqual(selected,values);
    await d.click(tab);await d.tool('快速计算');await d.observe(action);
    const preview=await d.node(action,'({text:n.textContent,disabled:n.disabled,reason:n.title})');
    note(step+'-menu',{label,preview});assert.equal(preview.disabled,!writable);
    assert.ok(preview.text.includes(result+' · '+(writable?'→ '+dest:'仅预览')));
    await c.shot(key+'-'+step);
  };
  note('original',{original});
  if(sum){
    await scenario('without-destination',false);await cancel();
    assert.deepEqual(await table(),original);await wait(depth);
  }
  await choose(8,0,'table');await d.tool('下方插入行');await wait(depth+1);
  const grid=await table();
  assert.equal(grid.items.length,10);assert.deepEqual(grid.items.slice(0,9),original.items);
  if(!sum){
    for(const [i,n] of values.entries()){
      const target=para(cell(grid,9,i).id);
      await d.observe(target);
      await d.node(target,'n.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
      await d.click(target);
      await c.until(async()=>(await d.cursor())?.id===cell(grid,9,i).id,'caret at the active cell');
      await d.typing(n);await wait(depth+2+i);await d.expect(target,n);await d.idle();
    }
  }
  const before=await table(),at=(await d.status()).cursor;
  note('before',{before});assert.equal(cell(before,9,sum?2:3).preview,'');
  await scenario('preview',true);await cancel();
  await wait(at);assert.deepEqual(await table(),before);
  await scenario('insert',true);await d.click(action);await wait(at+1);
  async function verify(step){
    const after=await table(),target=cell(after,9,sum?2:3);
    const fields=(await t.read({scope:'fields',limit:100})).items;
    note(step+'-result',{after,fields});
    assert.equal(target.preview,result);
    for(let i=0;i<after.items.length;i++)for(let j=0;j<4;j++)
      if(i!==9||j!==(sum?2:3))assert.deepEqual(after.items[i].cells[j],before.items[i].cells[j]);
    const row=fields.find(f=>f.paragraphId===target.id||f.instruction==='='+op+'('+range+')');
    assert.ok(row);
    const field=(await t.read({scope:'fields',id:row.id})).field;
    assert.equal(field.result,result);
    assert.equal(field.instruction,'='+op+'('+range+')');
    note(step+'-field',{field});
    return after;
  }
  const inserted=await verify('inserted');
  await history('撤销',at);assert.deepEqual(await table(),before);note('undo',{restored:true});
  await history('重做',at+1);assert.deepEqual(await verify('redo'),inserted);
  await scenario('occupied',false);await cancel();assert.deepEqual(await table(),inserted);
  await t.reopen();assert.deepEqual(await verify('reopened'),inserted);
  const value=para(cell(inserted,9,sum?2:3).id);
  await d.node(value,'n.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
  await c.shot(key+'-reopened');c.passed(id);
}
export const calcSum=c=>calculate(c,'SUM');
export const calcAverage=c=>calculate(c,'AVERAGE');
export const calcMax=c=>calculate(c,'MAX');
export const calcMin=c=>calculate(c,'MIN');
