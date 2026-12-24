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
import {open,q} from './check-docx-story-paper-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export const register=['docx-20-reservoir-table-register.docx'];
export const input=['docx-46-cedar-well-input-clipboard.docx'];
const para=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
const text='Bay\tLevel\t\r\nGate\t5\t\r\n';
const matrix=[['Bay','Level',''],['Gate','5','']];
const at=(t,r,c)=>t.items[r].cells[c].firstBlock.id;
async function setup(c,name,key) {
  const t=await open(c,name,key);
  const board=await installMemoryClipboard(c);
  const body=async()=> (await t.test.read({scope:'body',limit:40})).items;
  const grids=async()=>Promise.all((await body()).filter(b=>b.type==='table').map(b=>t.test.read({scope:'table',id:b.id})));
  const read=async(label,skip=0)=>{
    const data=[];
    for(const grid of (await grids()).slice(skip)){
      const result=[];
      assert.equal(grid.gridIssues,undefined);
      for(const row of grid.items){
        const values=[];
        for(const cell of row.cells)values.push((await t.test.read({scope:'paragraph',id:cell.firstBlock.id})).text);
        result.push(values);
      }
      data.push(result);
    }
    t.log(label,{data});return data;
  };
  const put=async value=>{
    await board.write({'text/plain':value});
    await t.idle();
    t.log('paste as table',{clipboard:await board.read(),cursor:(await t.d.status()).cursor});
    await t.d.command('粘贴为表格');
  };
  const cycle=async(label,value,before,after,skip=0)=>{
    await t.edit(()=>put(value));
    assert.deepEqual(await read(label,skip),after);
    await c.shot(key+'-'+label);
    await t.round(async(stage,n)=>assert.deepEqual(await read(label+' '+stage,skip),n?after:before));
  };
  return {...t,grids,read,body,put,cycle,board};
}

export async function pasteBody(c){
  const t=await setup(c,input[0],'paste-body');
  try{
    const first=(await t.body())[0];
    await t.edit(()=>t.test.edit({kind:'word.insertParagraph',afterParagraphId:first.id,text:''}));
    const empty=(await t.body())[1];
    assert.equal((await t.test.read({scope:'paragraph',id:empty.id})).text,'');
    await t.click(para(empty.id));await c.shot('paste-body-origin');
    await t.cycle('empty',text,[],[matrix]);
    const [grid]=await t.grids();
    await t.d.clickGlyph(para(at(grid,1,1)),0);
    const result=[matrix[0],['Gate','West','8'],['','East','9']];
    await t.cycle('grow','West\t8\r\nEast\t9\r\n',[matrix],[result]);
    const [grown]=await t.grids();
    await t.d.clickGlyph(para(at(grown,2,1)),0);
    await t.edit(()=>t.d.command('拆分表格'));
    const halves=[result.slice(0,2),result.slice(2)];
    assert.deepEqual(await t.read('split'),halves);
    await t.round(async(stage,n)=>assert.deepEqual(await t.read('split '+stage),n?halves:[result]));
    await t.save();assert.deepEqual(await t.read('cold'),halves);await c.shot('paste-body-split-reopen');
    c.passed('UI-T024 body','TB-04 grow split');
  } finally {await t.board.dispose()}
}

export async function pasteCells(c){
  const t=await setup(c,register[0],'paste-cells');
  try{
    const [,grid]=await t.grids();
    const [before]=await t.read('before',1);
    const start=para(at(grid,2,2)),last=para(at(grid,1,0));
    await c.evaluate('document.querySelector('+q(start)+').scrollIntoView({block:"center",behavior:"instant"});true');
    await t.idle();
    const point=selector=>c.evaluate('(()=>{const r=document.querySelector('+q(selector)+').getBoundingClientRect();return {x:r.left+4,y:r.top+r.height/2}})()');
    const a=await point(start),b=await point(last);
    for(const type of ['mousePressed','mouseMoved','mouseReleased'])
      await c.call('Input.dispatchMouseEvent',{type,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1,...(type==='mousePressed'?a:b)});
    const selected=await c.until(()=>c.evaluate('(()=>{const ids=Array.from(document.querySelectorAll(".document-body [data-word-cell-selected]"),n=>n.dataset.wordCell);return ids.length===6&&ids})()'),'six selected cells');
    t.log('reverse selection',{a,b,selected});await c.shot('paste-cells-selected');
    const result=[before[0],...matrix,before[3]];
    await t.cycle('rectangle',text,[before],[result],1);
    const [,edited]=await t.grids();
    await t.d.clickGlyph(para(at(edited,3,2)),0);
    const snapshot=await t.d.status();
    await t.put(text);
    const notice=await c.until(()=>c.evaluate('document.querySelector("#notice")?.textContent.includes("右边界") && document.querySelector("#notice").textContent'),'right boundary warning');
    assert.deepEqual(await t.read('refusal',1),[result]);
    assert.equal((await t.d.status()).cursor,snapshot.cursor);
    t.log('refusal',{notice,cursor:snapshot.cursor});await c.shot('paste-cells-refusal');
    await t.save();assert.deepEqual(await t.read('cold',1),[result]);await c.shot('paste-cells-reopen');
    c.passed('UI-T024 cells','TB-04 rectangle');
  } finally {await t.board.dispose()}
}
