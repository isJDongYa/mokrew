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
import {strFromU8,unzipSync} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {sources,launch,appearance,cell} from './check-docx-table-ribbon-desktop.mjs';
import {buttons,ribbon,tab,para} from './check-docx-table-surface-desktop.mjs';

export const files=[sources[107][0]];
const rowIds=t=>t.rows.map(r=>[r.id,...r.cells.map(c=>[c.id,c.blocks[0].id])]);
const mark='GateDepth',code='REF '+mark;
const tableSelector='.document-body table[data-word-floating-table]';
const cut=ribbon+buttons('剪切'),paste=ribbon+buttons('粘贴');
const active=tableSelector+'[data-word-moving-table]';

export async function tableAnchorMove(c){
  const d=await launch(c,107),test=probe(c,files[0]);
  try{
    const original=d.original,t=original.blocks[1],anchor=original.blocks[8],tail=original.blocks.at(-1);
    assert.equal(t.floatingPosition.vertical.anchor,'text');
    const target=t.rows[1].cells[0].blocks[0],ids=rowIds(t);
    assert.equal(target.text,'4.7 m');
    await test.edit({kind:'document.batch',commands:[
      {kind:'word.insertBookmark',name:mark,startParagraphId:target.id,startOffset:0,endParagraphId:target.id,endOffset:5},
      {kind:'word.insertField',paragraphId:tail.id,offset:tail.text.length,representation:'simple',instruction:code,result:'old'}
    ]});
    await d.observe(cell(t,0,0));
    const geometry=()=>c.evaluate('('+function(selector){
      const table=document.querySelector(selector),page=table?.closest('[data-document-page]');
      if(!page)return;
      const r=table.getBoundingClientRect(),box=page.getBoundingClientRect();
      const scale=page.offsetWidth*.75/box.width;
      return {page:Number(page.dataset.documentPage),x:(r.left-box.left)*scale,y:(r.top-box.top)*scale,
        anchor:table.dataset.wordFloatingAnchor,wrap:table.dataset.wordWrap};
    }.toString()+')('+JSON.stringify(tableSelector)+')');
    const verify=async(label,moved,expected)=>{
      const current=await d.word(),tables=current.blocks.filter(b=>b.type==='table');
      assert.equal(tables.length,1);const copy=tables[0];
      assert.equal(copy.id,t.id);assert.deepEqual(rowIds(copy),ids);assert.deepEqual(appearance(copy),appearance(t));
      const position=current.blocks.indexOf(copy);
      assert.equal(position,moved?7:1);
      assert.equal(current.blocks[position+1].id,moved?anchor.id:original.blocks[2].id);
      const bookmark=current.bookmarks.find(b=>b.name===mark);
      assert.deepEqual([bookmark.startParagraphId,bookmark.startOffset,bookmark.endParagraphId,bookmark.endOffset],
        [target.id,0,target.id,5]);
      assert.equal(current.fields.find(f=>f.instruction===code).result,expected);
      const view=await c.until(async()=>{
        const v=await geometry();return v&&v.page===(moved?2:1)&&v;
      },label+' anchor page');
      d.note(label,{view,position,ids,bookmark,result:expected});
      assert.equal(view.wrap,'square');assert.equal(view.anchor,t.id);
      return view;
    };
    await verify('source',false,'old');
    const choose=async last=>{
      await d.drag(0,0,last,0,last+1);
      await d.click(tab('home'));
      assert.equal(await c.evaluate('document.querySelector('+JSON.stringify(cut)+').disabled'),last!==2);
    };
    await choose(1);
    await d.choose(1,0);await choose(2);
    const stage=async label=>{
      const before=await d.status();await d.click(cut+':enabled');await d.observe(active);
      const copy=await d.clip.read();
      assert.ok(copy['text/html'].includes('data-mokrew-word-move='));
      assert.ok(!copy['text/html'].includes(t.id));
      assert.equal(copy['text/plain'],'Gate A\n4.7 m\n10:24');
      assert.equal((await d.status()).cursor,before.cursor);
      await c.shot('table-anchor-'+label);
    };
    await stage('cut-cancel');
    await d.press('Escape','Escape',27);
    await c.until(()=>c.evaluate('!document.querySelector('+JSON.stringify(active)+')'),'cancel a pending table move');
    await verify('cancelled',false,'old');
    await d.choose(1,0);await choose(2);await stage('cut');
    await d.clickGlyph(para(anchor),0);
    await d.idle();
    const cursor=await d.cursor();d.note('target',{cursor});assert.equal(cursor.id,anchor.id);assert.equal(cursor.offset,0);
    await d.click(tab('home'));
    const before=(await d.status()).cursor;
    await d.click(paste+':enabled');
    await c.until(async()=>(await d.status()).cursor===before+1,'one table move, no delete-and-reinsert');
    const moved=await verify('paste',true,'old');await d.show(cell(t,1,0),'table-anchor-moved');
    await d.history('撤销');await c.until(async()=>(await d.status()).cursor===before,'undo table');await verify('undo',false,'old');
    await d.history('重做');await c.until(async()=>(await d.status()).cursor===before+1,'redo table');assert.deepEqual(await verify('redo',true,'old'),moved);
    await test.edit({kind:'word.refreshFields'});await verify('refresh',true,target.text);
    await d.save('table-anchor',1);assert.deepEqual(await verify('cold',true,target.text),moved);
    const xml=strFromU8(unzipSync(readFileSync(join(c.project,files[0])))['word/document.xml']);
    assert.equal(xml.match(/<w:tbl\b[^>]*>/gu)?.length,1);
    assert.ok(xml.includes('mkid:id="'+t.id.split(':').at(-1)+'"'));
    assert.match(xml,/<w:tblpPr\b/u);
    const cells=xml.match(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/gu);
    assert.equal(cells.length,3);
    assert.ok(cells[1].includes('mkid:id="'+t.rows[1].cells[0].id.split(':').at(-1)+'"'));
    assert.match(cells[1],/<w:bookmarkStart [^>]*w:name="GateDepth"[^>]*\/>[\s\S]*?4\.7 m[\s\S]*?<w:bookmarkEnd [^>]*\/>/u);
    c.passed('TB-09');
  }finally{await d.clip.dispose()}
}
