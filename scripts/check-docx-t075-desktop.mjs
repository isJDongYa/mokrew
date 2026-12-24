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
import {createHash} from 'node:crypto';
import {readFileSync,statSync} from 'node:fs';
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const t075Fixtures=['docx-17-paragraph-surfaces-and-tabs.docx','docx-20-reservoir-table-register.docx',
  'docx-66-cedar-well-trilingual-wrapping.docx','docx-53-cedar-well-east-asian-typography.docx'];
const ribbon='.document-ribbon:not([hidden])';
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const action=label=>ribbon+' button[aria-label="'+label+'"]:enabled';
const labels={left:'左对齐',center:'居中',right:'右对齐',justify:'两端对齐',distribute:'分散对齐'};
const hash=file=>createHash('sha256').update(readFileSync(file)).digest('hex');
const paragraph=(w,at)=>at==='cell'?w.blocks[4].rows[1].cells[0].blocks[0]:w.blocks[at];
const align=p=>p.paragraphFormat?.alignment??'left';
const appearance=p=>({
  text:p.text,runs:p.runs.map(r=>[r.text,r.fontFamily,r.fontSize,r.color,r.spacing,r.letterSpacing,r.bold,r.italic]),
  margins:['bidi','leftIndent','rightIndent','firstLineIndent','hangingIndent','tabStops'].map(k=>p.paragraphFormat?.[k]),
});

export async function checkDocxT075(context) {
  const {evaluate,mouseClick,passed,project,mediaFixture,shot,until,resize,toggleMax,ui,saveDocument,reopenSavedOffice}=context;
  const {scenario,word,clickGlyph,line,record,status,observe,history}=localDocxDriver(context);
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async sel=>{await observe(sel);await mouseClick(sel);await idle()};
  const measure=async p=>evaluate(`(()=>{
    const node=${ui(p)},box=node.getBoundingClientRect(),style=getComputedStyle(node);
    const walker=document.createTreeWalker(node,NodeFilter.SHOW_TEXT), lines=[];
    let offset=0;
    while(walker.nextNode()){
      const text=walker.currentNode;
      if(text.parentElement.closest('[aria-hidden=true],[contenteditable=false]'))continue;
      for(let j=0;j<text.length;j++,offset++){
        const r=new Range();r.setStart(text,j);r.setEnd(text,j+1);
        const b=r.getBoundingClientRect();
        if(!b.width || !b.height || !text.data[j].trim())continue;
        const mid=b.y+b.height/2;
        let l=lines.find(t=>Math.abs(t.mid-mid)<6);
        if(!l){l={mid,first:offset,left:box.width,right:box.width};lines.push(l)}
        l.left=Math.min(l.left,b.left-box.left);
        l.right=Math.min(l.right,box.right-b.right);
        l.last=offset;
      }
    }
    return {align:style.textAlign,last:style.textAlignLast,dir:style.direction,indent:style.textIndent,width:box.width,lines,
      cellWidth:node.closest('td')?.getBoundingClientRect().width,tabCount:node.querySelectorAll('[data-word-tab]').length};
  })()`);
  await resize(1760,980);
  for(const [idx,name] of t075Fixtures.entries()){
    const code=name.slice(5,7), source=join(mediaFixture,'__echoink_document_fixtures__','docx',name),copy=join(project,name);
    const original=hash(source);
    assert.notEqual(statSync(source).ino,statSync(copy).ino);
    assert.equal(original,hash(copy));
    if(idx)await toggleMax(false);
    await scenario(name);
    const base=await word(), start=await status(), steps=[];
    const sel=at=>line(paragraph(base,at).id.split(':').at(-1));
    const step=async(at,key)=>{
      const p=sel(at), old=paragraph(await word(),at);
      console.log('start',code,at,key,old.text.slice(0,16));
      await clickGlyph(p,2);await click(tab('home'));
      const before=await measure(p), pos=(await status()).cursor;
      assert.notEqual(align(old),key);
      await click(action(labels[key]));
      const check=async (desired,cursor)=>{
        await until(async()=>(await status()).cursor===cursor,'single alignment command '+key);
        const current=paragraph(await word(),at);
        assert.equal(align(current),desired);
        assert.deepEqual(appearance(current),appearance(old));
        await idle();
      };
      await check(key,pos+1);
      const buttons=await evaluate(`Object.fromEntries(Object.entries(${JSON.stringify(labels)}).map(([key,label])=>
        [key,document.querySelector('.document-ribbon button[aria-label="'+label+'"]')?.ariaPressed]))`);
      assert.deepEqual(Object.keys(labels).filter(k=>buttons[k]==='true'),[key]);
      const after=await measure(p);
      console.log('measure',code,at,key,JSON.stringify(after));
      assert.ok(after.lines.length);
      assert.equal(after.dir,before.dir);
      assert.equal(after.indent,before.indent);
      assert.equal(after.align,key==='distribute'?'justify':key);
      if(key==='center')assert.ok(Math.abs(after.lines[0].left-after.lines[0].right)<3);
      if(key==='left')assert.ok(after.lines[0].left<2 && before.lines[0].left>after.lines[0].left+5);
      if(key==='right')assert.equal(after.tabCount,before.tabCount);
      if(key==='distribute')assert.equal(after.last,'justify');
      await shot('t075-'+code+'-'+at+'-'+key);
      await history('撤销');await check(align(old),pos);
      await history('重做');await check(key,pos+1);
      steps.push({at,key,before,after,buttons});
      return after;
    };
    if(code==='17'){
      await step(3,'center');
      await step(3,'left');
      await step(4,'right');
    }else if(code==='20'){
      const plain=await step(2,'center'), cell=await step('cell','center');
      assert.ok(cell.width<plain.width && cell.width<=cell.cellWidth);
    }else if(code==='66'){
      const plain=await step(1,'justify'), p=sel(1), count=(await status()).cursor;
      await clickGlyph(p,2);
      await click(tab('layout'));
      await click(action('分栏'));
      await click('.overlay-layer [role=menu] [role^=menuitem][aria-label="两栏"]');
      await until(async()=>(await status()).cursor===count+1,'narrow columns');
      const narrow=await measure(p);
      assert.ok(narrow.width<plain.width && narrow.lines.length>plain.lines.length);
      assert.equal(narrow.align,'justify');
      assert.notEqual(narrow.last,'justify');
      assert.equal(align(paragraph(await word(),1)),'justify');
      await shot('t075-66-narrow');
      await history('撤销');
      await until(async()=>(await status()).cursor===count,'wide restored');
      await history('重做');
      await until(async()=>(await status()).cursor===count+1,'narrow restored');
      steps.at(-1).narrow=narrow;
    }else{
      for(const at of [5,4]){
        const justified=await step(at,'justify'), distributed=await step(at,'distribute');
        assert.ok(distributed.lines.at(-1).right+8<justified.lines.at(-1).right);
      }
    }
    assert.equal((await status()).cursor,start.cursor+steps.length+Number(code==='66'));
    assert.equal(hash(copy),original);
    await saveDocument();
    await reopenSavedOffice(name,sel(steps.at(-1).at));
    const saved=await word();
    for(const at of new Set(steps.map(s=>s.at))){
      const current=paragraph(saved,at),last=steps.findLast(s=>s.at===at);
      assert.equal(align(current),last.key);
      assert.deepEqual(appearance(current),appearance(paragraph(base,at)));
    }
    assert.deepEqual(saved.blocks.map(b=>b.text),base.blocks.map(b=>b.text));
    assert.equal(hash(source),original);
    await shot('t075-'+code+'-opened');
    record('t075-'+code,name,{original,compiled:hash(copy),steps});
  }
  passed('DOCX-T-075','DOCX-T-076','DOCX-T-077','DOCX-T-078','DOCX-T-079');
}
