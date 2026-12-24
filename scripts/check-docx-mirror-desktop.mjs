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
import {open,ribbon} from './check-docx-story-paper-desktop.mjs';
import {files,mirrorInput} from './docx-mirror-sample.mjs';
export {files};
const left='.word-ruler-x:not([hidden]) [data-word-indent="left"]';
const paragraph=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
async function verify(c,enabled){
  const key=enabled?'mirror-on':'mirror-off';
  const t=await open(c,files[0],key,mirrorInput(enabled));
  const target=t.word.blocks[1];
  assert.equal(t.word.sections[0].pageLayout.pageNumberStart,8);
  const old=enabled?54:18;
  const state=async(stage,changed=false)=>{
    const model=await t.test.read({scope:'paragraph',id:target.id,explainFormat:true});
    const pages=await c.evaluate('('+function(){
      return Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),page=>{
        const sheet=getComputedStyle(page);
        const paper=page.getBoundingClientRect();
        const scale=paper.width/parseFloat(sheet.width);
        const rows=Array.from(page.querySelectorAll('p[data-paragraph]'),p=>{
          const style=getComputedStyle(p),box=p.getBoundingClientRect();
          return {text:p.textContent,left:parseFloat(style.marginLeft)*.75,right:parseFloat(style.marginRight)*.75,
            x:((box.left-paper.left)/scale-parseFloat(sheet.paddingLeft))*.75,
            end:((paper.right-box.right)/scale-parseFloat(sheet.paddingRight))*.75};
        });
        return {side:page.dataset.gutterSide,rows};
      });
    }.toString()+')()');
    t.log(stage,{pages,format:model.paragraphFormat,sources:model.formatSources});
    assert.equal(model.paragraphFormat.mirrorIndents,true);
    assert.equal(model.formatSources.mirrorIndents,'direct');
    assert.deepEqual([model.paragraphFormat.startIndent,model.paragraphFormat.endIndent],
      [54+Number(enabled&&changed),18+Number(!enabled&&changed)]);
    assert.deepEqual(pages.map(p=>p.side),['left','right']);
    for(const [page,{rows}] of pages.entries()){
      assert.equal(rows.length,4);
      for(const [i,row] of rows.entries()){
        const swap=i!==3 && (page===0)!==enabled;
        const a=(swap?18:54)+Number(!page&&i===1&&changed),b=swap?54:18;
        assert.ok(Math.abs(row.left-a)<.03 && Math.abs(row.right-b)<.03,JSON.stringify({row,page,a,b}));
        assert.ok(Math.abs(row.x-a)<1 && Math.abs(row.end-b)<1,JSON.stringify({row,page,a,b}));
      }
    }
  };
  await state('before');
  await t.click(ribbon+' [data-office-tab=view]');
  if(!await c.evaluate('!!document.querySelector(".word-ruler-x:not([hidden])")'))await t.button('标尺');
  await t.click(ribbon+' [data-office-tab=home]');
  const mark=async(index,wanted)=>{
    await t.d.clickGlyph(paragraph(t.word.blocks[index].id),1);
    const value=await c.until(()=>c.evaluate('(()=>{const n=document.querySelector('+JSON.stringify(left)+');return n&&!n.hidden&&Number(n.ariaValueNow)==='+wanted+'&&n.ariaValueNow})()'),'ruler '+wanted);
    t.log('ruler',{index,value});await c.shot(key+'-'+index);
  };
  await mark(5,72-old);await mark(1,old);
  await t.edit(async()=>{
    await c.evaluate('document.querySelector('+JSON.stringify(left)+').focus();true');
    await t.d.press('ArrowRight','ArrowRight',39);
  });
  await state('adjust visible left indent',true);
  await t.round((stage,n)=>state(stage,n===1));
  const saved=await t.save();assert.deepEqual(saved.changed,['word/document.xml']);
  await state('reopened',true);await c.shot(key+'-cold');c.passed('HX-20');
}
export const mirrorOn=c=>verify(c,true);
export const mirrorOff=c=>verify(c,false);
