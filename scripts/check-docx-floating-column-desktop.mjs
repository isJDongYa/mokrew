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
import {files,floatingBreakInput} from './docx-floating-break-sample.mjs';
export {files};
const grip='.word-table-handles:not([hidden]) [data-word-table-handle="move"]:not([hidden])';
const tableSelector='.document-body .office-page table[data-word-floating-table]';
async function exercise(c,nextPage) {
  const lead=nextPage?35:17;
  const key=nextPage?'float-to-page':'float-to-column';
  const t=await open(c,files[0],key,floatingBreakInput(false,lead));
  const table=t.word.blocks[lead],cell=table.rows[1].cells[0].blocks[0].id;
  const inspect=async(stage,proposal)=>{
    const word=await t.d.word();
    const body=word.blocks;
    const grid=await t.test.read({scope:'table',id:table.id,limit:3});
    const target=await t.test.read({scope:'paragraph',id:cell});
    const position=body[lead].floatingPosition;
    const geometry=await c.evaluate('('+function(){
      const table=document.querySelector('.document-body .office-page table[data-word-floating-table]');
      const pages=[...document.querySelectorAll('.document-body .office-page[data-document-page]')];
      const box=n=>{
        const page=n.closest('[data-document-page]'),sheet=page.getBoundingClientRect();
        const column=n.closest('.word-column');
        const bounds=n.getBoundingClientRect(),scale=sheet.width/parseFloat(getComputedStyle(page).width);
        return {page:pages.indexOf(page),column:[...page.querySelectorAll('.word-column')].indexOf(column),
          x:(bounds.left-sheet.left)/scale*.75,y:(bounds.top-sheet.top)/scale*.75,
          left:(bounds.left-column.getBoundingClientRect().left)/scale*.75,top:(bounds.top-column.getBoundingClientRect().top)/scale*.75,
          bottom:(bounds.bottom-sheet.top)/scale*.75};
      };
      const paragraphs=Array.from(document.querySelectorAll('.document-body .office-page .word-column>p[data-paragraph]'));
      const before=paragraphs.filter(p=>p.textContent.startsWith('Before')).at(-1);
      const after=paragraphs.find(p=>p.textContent.startsWith('After'));
      const first=after.querySelector('.word-wrap-interval');
      return {table:box(table),previous:box(before),next:box(after),ref:table.dataset.wordFloatingAnchor,
        gap:first?(first.getBoundingClientRect().left-table.getBoundingClientRect().right)*.75:undefined,
        order:paragraphs.map(p=>p.textContent),selected:!!table.querySelector('[data-word-cell-selected]')};
    }.toString()+')()');
    t.log(stage,{position,geometry,table:table.id,cell,proposal});
    assert.equal(target.text,'S-1');assert.equal(grid.items[1].cells[0].firstBlock.id,cell);
    assert.equal(geometry.ref,table.id);
    assert.equal(body[lead].id,table.id);
    assert.deepEqual(body.map(b=>b.text),t.word.blocks.map(b=>b.text));
    assert.deepEqual(geometry.order,body.filter(b=>b.type==='paragraph').map(b=>b.text));
    assert.deepEqual(position.distances,{left:4,right:5,top:0,bottom:5});
    const {previous,table:box,next}=geometry;
    assert.equal(previous.page,0);
    assert.equal(previous.column,Number(nextPage));
    assert.ok(previous.top>290);
    assert.equal(box.page,Number(nextPage));
    assert.equal(box.column,Number(!nextPage));
    if(!proposal){
      assert.ok(Math.abs(box.left-6)<.6&&Math.abs(box.top)<.6);
      assert.equal(next.page,box.page);
      assert.equal(next.column,box.column);
      assert.ok(Math.abs(next.y-box.y)<.6);
      assert.ok(Math.abs(geometry.gap-5)<.6);
      assert.deepEqual([position.horizontal.anchor,position.vertical.anchor],['text','text']);
    }else{
      assert.deepEqual([position.horizontal.anchor,position.vertical.anchor],['page','page']);
      for(const [key,axis]of [['x','horizontal'],['y','vertical']]){
        assert.ok(Math.abs(box[key]-proposal[key])<.8);
        assert.ok(Math.abs(position[axis].offset-proposal[key])<.8);
      }
    }
    return geometry;
  };
  await inspect('before');
  const inner=tableSelector+' td p[data-paragraph]';
  await c.evaluate('document.querySelector('+JSON.stringify(inner)+').scrollIntoView({block:"center"});true');
  const mouse=(type,point,buttons)=>c.call('Input.dispatchMouseEvent',{type,...point,buttons,
    button:buttons||type!=='mouseMoved'?'left':'none',...(type==='mouseMoved'?{}:{clickCount:1})});
  await t.idle();
  const at=await c.mousePoint(inner);
  await mouse('mouseMoved',at,0);
  const hit=await c.evaluate('document.elementsFromPoint('+at.x+','+at.y+').slice(0,9).map(n=>n.tagName+"."+n.className)');
  t.log('hover',{at,hit});
  const from=await c.until(()=>c.mousePoint(grip).catch(()=>undefined),'floating grip');
  const to={x:from.x+21,y:from.y+26};
  await mouse('mousePressed',from,1);await mouse('mouseMoved',to,1);
  await t.d.observe('.word-table-drag-preview[data-word-floating-table-drop]:not([data-invalid])');
  const proposal=await c.evaluate('('+function(){
    const page=document.querySelector('.document-body .office-page table[data-word-floating-table]').closest('[data-document-page]');
    const sheet=page.getBoundingClientRect(),scale=sheet.width/parseFloat(getComputedStyle(page).width);
    const box=document.querySelector('.word-table-drag-preview').getBoundingClientRect();
    return {x:(box.left-sheet.left)/scale*.75,y:(box.top-sheet.top)/scale*.75};
  }.toString()+')()');
  await c.shot(key+'-move');await t.edit(()=>mouse('mouseReleased',to,0));
  assert.ok((await inspect('moved',proposal)).selected);
  await t.round((stage,n)=>inspect(stage,n===1?proposal:undefined));
  const saved=await t.save();assert.deepEqual(saved.changed,['word/document.xml']);
  await inspect('reopened',proposal);await t.d.clickGlyph('.document-body table p[data-paragraph="'+cell+'"]',1);
  await c.shot(key+'-reopened');c.passed('FL-31');
}
export const floatToPage=c=>exercise(c,true);
export const floatToColumn=c=>exercise(c,false);
