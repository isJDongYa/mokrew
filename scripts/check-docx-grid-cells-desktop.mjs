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
import {book,open,page,q,ribbon,values} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export {book};
const close=(actual,expected,tolerance)=>assert.ok(Math.abs(actual-expected)<tolerance,actual+' vs '+expected);
const paper='.document-body .office-page[data-document-page]';
const sheet='svg[data-word-manuscript-grid]';
const popover='.form-popover form';
const field=label=>popover+' [aria-label='+q(label)+']';

// Use the painted text ranges and the vector grid in the same coordinate system.
// The grid is scaled for print preview and for the current editor zoom.
function punctuation(selector,id){
  const p=document.querySelector(selector+' p[data-paragraph="'+id+'"]');
  const page=p.closest('.office-page');
  const grid=page.querySelector('svg[data-word-manuscript-grid]');
  const rect=grid.querySelector('path').getBoundingClientRect();
  const [columns,rows]=grid.dataset.wordManuscriptGrid.split('x').map(Number);
  const dx=rect.width/columns,dy=rect.height/rows;
  const range=new Range(),walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
  const characters=[];
  for(let t=walk.nextNode();t;t=walk.nextNode()){
    for(let i=0;i<t.length;i++){
      range.setStart(t,i);range.setEnd(t,i+1);
      const r=range.getBoundingClientRect();
      characters.push({text:t.data[i],x:(r.left-rect.left)/dx,y:(r.top+r.height/2-rect.top)/dy,
        width:r.width/dx});
    }
  }
  return {columns,rows,dx,dy,characters,letterSpacing:getComputedStyle(p.querySelector('.word-run')).letterSpacing};
}

async function sheetState(c,t,stage,selector,id){
  const expected=stage==='original'||stage==='cancelled'||stage==='undo'?null:'32x15';
  await c.until(()=>c.evaluate('('+function(selector,id,expected){
    const pages=[...document.querySelectorAll(selector)];
    return pages.length>1 && pages[0].querySelector('p[data-paragraph="'+id+'"]')!==null &&
      pages.every(page=>(page.querySelector('svg[data-word-manuscript-grid]')?.dataset.wordManuscriptGrid??null)===expected);
  }+')('+[selector,id,expected].map(q).join(',')+')'),'settle the manuscript pages for '+stage);
  const pages=await c.evaluate('('+function(selector){
    return [...document.querySelectorAll(selector)].map(page=>{
      const grid=page.querySelector('svg[data-word-manuscript-grid]'),path=grid?.querySelector('path');
      return {width:parseFloat(page.style.inlineSize),height:parseFloat(page.style.minBlockSize),
        grid:grid?.dataset.wordManuscriptGrid,segments:path?.getAttribute('d').split('M').length-1,
        color:path?.getAttribute('stroke'),margins:['top','right','bottom','left'].map(k=>parseFloat(page.style.getPropertyValue('--page-'+k)))};
    });
  }+')('+q(selector)+')');
  const ink=pages[0].grid?await c.evaluate('('+punctuation+')('+q(selector)+','+q(id)+')'):undefined;
  t.log(stage,{pages,ink});
  return {pages,ink};
}

function verifyPunctuation({ink},text){
  assert.ok(ink.dx>0 && ink.dy>0);
  assert.equal(ink.characters.map(ch=>ch.text).join(''),text);
  const marks=ink.characters.flatMap(({text},i)=>i<30&&/[。、]/u.test(text)?[i]:[]);
  assert.deepEqual(marks.map(i=>text[i]),['。','、','、']);
  for(const i of marks){
    const [left,mark,right]=ink.characters.slice(i-1,i+2);
    assert.equal(Math.floor(mark.y),Math.floor(left.y));
    assert.equal(Math.floor(mark.y),Math.floor(right.y));
    close(mark.x-left.x,1,.035);close(right.x-mark.x,1,.035);
    assert.equal(Math.floor(mark.x+mark.width/2),Math.floor(ink.characters[0].x+ink.characters[0].width/2)+i);
  }
}

export async function manuscript(c){
  const t=await open(c,book[0],'n095'),{d}=t;
  const paragraph=t.word.blocks[1],id=paragraph.id;
  const read=()=>d.word().then(w=>w.sections[0].pageLayout);
  const source=await read(),status=await d.status();
  const before=await sheetState(c,t,'original',paper,id);
  assert.ok(before.pages.every(p=>!p.grid));
  assert.equal(source.orientation,'portrait');
  const draft=async stage=>{
    await d.clickGlyph(page(1)+' p[data-paragraph='+q(id)+']',2);
    await t.click(ribbon+' [data-office-tab=layout]');
    await clickWordRibbon(c,'button[aria-label="稿纸与网格"]:enabled');
    await d.observe(field('网格类型'));
    const spec={'网格类型':'manuscript','稿纸行数':'15','稿纸列数':'32','稿纸颜色':'#26785a','稿纸文字方向':'lrTb','稿纸页面方向':'landscape'};
    for(const [label,value] of Object.entries(spec)){
      const control=field(label);
      await d.observe(control+':enabled');
      await c.valueOf(control,value);
      assert.equal(await c.evaluate('document.querySelector('+q(control)+').value'),value);
    }
    t.log(stage,{spec});await c.shot('n095-'+stage);
  };
  await draft('cancel');
  await d.press('Escape','Escape',27);
  await c.until(()=>c.evaluate('!document.querySelector(".form-popover")'),'cancel manuscript settings');
  assert.equal((await d.status()).cursor,status.cursor);assert.deepEqual(await read(),source);
  assert.deepEqual((await sheetState(c,t,'cancelled',paper,id)).pages,before.pages);
  await draft('apply');await t.edit(()=>t.click(popover+' button[type=submit]'));
  const inspect=async(stage,selector=paper)=>{
    const layout=await read(),g=layout.grid;
    assert.equal(layout.orientation,'landscape');assert.equal(layout.textDirection,'lrTb');
    assert.deepEqual([layout.width,layout.height,layout.margins],[source.height,source.width,source.margins]);
    assert.equal(g.type,'linesAndChars');
    assert.deepEqual([g.manuscript.columns,g.manuscript.rows,g.manuscript.color],[32,15,'26785A']);
    assert.equal(g.linePitch,Math.round((layout.height-layout.margins.top-layout.margins.bottom)*20/15)/20);
    assert.deepEqual(values(await d.word()),values(t.word));
    await d.observe(selector+' '+sheet);
    const state=await sheetState(c,t,stage,selector,id);
    assert.notEqual(state.pages.length,before.pages.length);
    for(const p of state.pages){
      assert.ok(p.width>p.height);
      assert.equal(p.grid,'32x15');assert.equal(p.segments,49);assert.equal(p.color.toUpperCase(),'#26785A');
    }
    await c.shot('n095-'+stage);
    return state;
  };
  const applied=await inspect('applied');
  await t.round(async stage=>{
    if(stage==='undo'){
      assert.deepEqual(await read(),source);
      assert.deepEqual((await sheetState(c,t,stage,paper,id)).pages,before.pages);
      await c.shot('n095-undo');
    }else assert.deepEqual((await inspect(stage)).pages,applied.pages);
  });
  await t.click('.office-file-menu');
  await t.click('[role=menuitem][aria-label="打印预览"]');
  const printed=await inspect('preview','.word-print-preview[open] .word-print-sheets .word-print-paper > .office-page');
  assert.deepEqual(printed.pages,applied.pages);
  await d.press('Escape','Escape',27);
  await c.until(()=>c.evaluate('!document.querySelector(".word-print-preview[open]")'),'close manuscript preview');
  const {b}=await t.save();
  const grid=strFromU8(b['word/document.xml']).match(/<w:docGrid\b[^>]*>/u)[0];
  t.log('saved grid',{grid});
  assert.match(grid,/w:type="linesAndChars"/u);
  assert.match(grid,/w:linePitch="\d+"/u);
  const reopened=await inspect('reopened');
  assert.deepEqual(reopened.pages,applied.pages);
  for(const sample of [applied,printed,reopened])verifyPunctuation(sample,paragraph.text);
  c.passed('UI-N095');
}
