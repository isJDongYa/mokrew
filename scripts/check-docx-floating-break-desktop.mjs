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
import {files,floatingBreakInput,count,setting} from './docx-floating-break-sample.mjs';
export {files};
async function check(c,enabled){
  const key=enabled?'float-break-on':'float-break-off';
  const t=await open(c,files[0],key,floatingBreakInput(enabled));
  const table=t.word.blocks[1],after=t.word.blocks[2];
  const id=table.rows.at(-1).cells[0].blocks[0].id;
  const read=async(stage,changed=false)=>{
    const ast=await t.test.read({scope:'table',id:table.id,limit:count});
    const last=await t.test.read({scope:'paragraph',id});
    const word=await t.d.word();
    const pages=await c.evaluate('('+function(id){
      return Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),page=>{
        const sheet=getComputedStyle(page),paper=page.getBoundingClientRect(),scale=paper.width/parseFloat(sheet.width);
        const box=r=>({x:(r.left-paper.left)/scale-parseFloat(sheet.paddingLeft),y:(r.top-paper.top)/scale-parseFloat(sheet.paddingTop),
          right:(r.right-paper.left)/scale-parseFloat(sheet.paddingLeft),bottom:(r.bottom-paper.top)/scale-parseFloat(sheet.paddingTop)});
        const table=page.querySelector('table[data-word-floating-table]');
        const rows=table&&Array.from(table.rows,row=>row.textContent);
        const after=page.querySelector('[data-paragraph="'+id+'"]');
        let start;
        if(after){
          const range=document.createRange(),text=document.createTreeWalker(after,NodeFilter.SHOW_TEXT);
          let node=text.nextNode();
          while(node&&!node.textContent.trim())node=text.nextNode();
          range.selectNodeContents(node);
          start=box(Array.from(range.getClientRects()).find(r=>r.width>.1));
        }
        return {rows,start,frame:table&&box(table.getBoundingClientRect()),anchor:table?.dataset.wordFloatingAnchor,
          capacity:(paper.height/scale-parseFloat(sheet.paddingTop)-parseFloat(sheet.paddingBottom))};
      });
    }.toString()+')('+JSON.stringify(after.id)+')');
    const text=(changed?'M ':'')+'S-13';
    t.log(stage,{pages,flag:word.settings?.officeSettings?.[setting],last:last.text,source:table.id});
    assert.equal(word.settings.officeSettings[setting],enabled);
    assert.equal(ast.total,count);assert.equal(last.text,text);
    const parts=pages.filter(p=>p.frame);
    assert.equal(parts.length,2);
    assert.deepEqual(parts.flatMap(p=>p.rows.slice(1)),Array.from({length:count-1},(_,i)=>i===count-2?text:'S-'+(i+1)));
    for(const part of parts){
      assert.equal(part.rows[0],'Gauge');
      assert.equal(part.anchor,table.id);
      assert.ok(Math.abs(part.frame.x-8)<1);
      assert.ok(part.frame.bottom<=part.capacity+2);
    }
    const page=pages.find(p=>p.start);
    if(enabled){
      assert.equal(page,parts[0]);
      assert.ok(page.start.x>=page.frame.right+5);
      assert.ok(page.start.y<page.frame.bottom);
    }else{
      assert.ok(pages.indexOf(page)>=pages.indexOf(parts.at(-1)));
      assert.ok(!page.frame||page.start.y>=page.frame.bottom+6);
      assert.ok(Math.abs(page.start.x)<1);
    }
  };
  await read('before');await c.shot(key+'-start');
  await t.edit(async()=>{await t.d.clickGlyph('.document-body table [data-paragraph="'+id+'"]',0);await t.d.typing('M ')});
  await read('edit continuation',true);
  await t.round((stage,i)=>read(stage,i===1));
  const saved=await t.save();assert.deepEqual(saved.changed,['word/document.xml']);
  await read('reopen',true);await c.shot(key+'-reopened');c.passed('HX-24');
}
export const floatBreakOn=c=>check(c,true);
export const floatBreakOff=c=>check(c,false);
