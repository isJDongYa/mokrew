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
import {buttons,para,q,properties} from './check-docx-table-surface-desktop.mjs';
import {launch,cell,member,sources} from './check-docx-table-ribbon-desktop.mjs';
export const optionFiles=[sources[8][0],sources[107][0]];
const dialog=name=>'dialog.word-settings[open][aria-label="'+name+'"]';
const main=dialog('表格属性'),position=dialog('表格定位'),options=dialog('表格选项'),border=dialog('边框和底纹');
const cmToPt=n=>Math.round(n*72/2.54*20)/20;
async function setup(c,id){
  const d=await launch(c,id);
  const open=async(r=0,col=0)=>{await d.choose(r,col);await d.selectTable();await d.tool('表格属性');await d.observe(main)};
  const child=async(name,sel)=>{await d.click(main+' '+buttons(name)+':not([hidden])');await d.observe(sel)};
  const accept=async(sel,keep=true)=>{
    const prev=await d.status();
    await d.click(sel+(keep?' button[type=submit]':' button[aria-label="取消"]'));
    await d.observe(main);await c.until(()=>c.evaluate('!'+q(sel)),'child closed');await d.idle();
    assert.deepEqual(await d.status(),prev);
  };
  const {page,value}=properties(c,d);
  return {...d,child,accept,page,value,openTable:open};
}
export async function tableOptionWrap(c){
  const d=await setup(c,107),start=await d.table(),p=cell(start,0,0);
  const anchor=para(d.original.blocks.find(p=>p.text?.startsWith('Take the new reading')));
  const place=async tag=>{
    await d.show(p,tag);
    const result=await c.evaluate('('+function(p,anchor){
      const t=p.closest('table'),r=t.getBoundingClientRect(),s=t.closest('.office-page');
      const parts=Array.from(s.querySelectorAll('p[data-paragraph]')).filter(x=>!x.closest('table'));
      const lines=parts.flatMap(paragraph=>{
        // A line box extends underneath the float. Measure only its visible glyphs.
        const rg=document.createRange(),walker=document.createTreeWalker(paragraph,NodeFilter.SHOW_TEXT),ink=[];
        while(walker.nextNode()){
          if(!walker.currentNode.textContent.trim())continue;
          rg.selectNodeContents(walker.currentNode);
          for(const x of rg.getClientRects())if(x.width&&x.height)ink.push([x.left,x.top,x.right,x.bottom]);
        }
        return ink;
      });
      const side=lines.filter(([,top,,bottom])=>bottom>r.top+1&&top<r.bottom-1);
      const overlaps=side.filter(([left,,right])=>right>r.left+1&&left<r.right-1);
      return {width:r.width,table:r.toJSON(),gap:anchor.getBoundingClientRect().top-r.bottom,same:anchor.closest('.office-page')===s,
        floating:t.hasAttribute('data-word-floating-table'),wrap:t.dataset.wordWrap,side,overlaps};
    }+')('+q(p)+','+q(anchor)+')');
    d.note(tag,result);return result;
  };
  const original=await place('b040-original');
  await d.openTable();await d.child('表格定位',position);
  const settings=await c.evaluate('Object.fromEntries(Array.from('+q(position)+'.querySelectorAll("[name]"),n=>[n.name,n.value]))');
  d.note('b040-settings',{settings});assert.equal(settings.xBase,'text');assert.equal(settings.yBase,'text');
  for(const key of ['gapleft','gapright','gaptop','gapbottom'])assert.ok(Object.hasOwn(settings,key));
  await d.fill('x',1.6);await c.shot('b040-changed');await d.accept(position,false);
  await d.child('表格定位',position);assert.equal(await d.value('x'),settings.x);
  await c.shot('b040-cancelled');await d.accept(position,false);await d.cancel();
  assert.deepEqual((await d.table()).floatingPosition,start.floatingPosition);
  const restored=await place('b040-restored');assert.deepEqual(restored.table,original.table);
  await d.openTable();await d.fill('floating',false);await d.observe(main+' '+buttons('表格定位')+':disabled');
  await d.page('列');await d.fill('column',2);
  await c.shot('b038-no-wrap');const inline=await d.run('b038-inline',()=>d.submit());
  assert.ok(!inline.floatingPosition);assert.equal(inline.columnWidths[0],cmToPt(2));
  const flow=await place('b038-after');assert.ok(!flow.floating&&flow.same&&flow.gap>=-.5);
  await d.save('b038');await d.edit();await d.openTable();assert.equal(await d.value('floating','checked'),false);
  await d.fill('floating',true);await d.child('表格定位',position);
  for(const [k,v] of Object.entries({xBase:'text',yBase:'text',x:0,y:0,gapright:.24,gapbottom:.1}))await d.fill(k,v);
  await c.shot('b039-wrap');await d.accept(position);
  const changed=await d.run('b039-apply',()=>d.submit());
  assert.equal(changed.floatingPosition.distances.right,cmToPt(.24));
  const positioned=await place('b039-after');
  assert.ok(positioned.floating&&positioned.wrap==='square'&&positioned.same);
  assert.ok(positioned.side.length&&!positioned.overlaps.length);assert.ok(positioned.width<original.width);
  const saved=await d.save('b039');assert.deepEqual(saved.floatingPosition,changed.floatingPosition);
  await d.edit();await d.openTable();await d.fill('floating',false);
  await d.observe(main+' '+buttons('表格定位')+':disabled');
  const final=await d.run('b038-reset',()=>d.submit());assert.ok(!final.floatingPosition);
  const again=await place('b038-restored');assert.ok(!again.floating&&again.gap>=-.5);
  await d.save('b038-final');c.passed('UI-B038','UI-B039','UI-B040');
}
export async function tableOptionBorder(c){
  const d=await setup(c,8),base=await d.table();
  const open=()=>d.child('边框和底纹…',border);
  const inspect=async tag=>{
    const state=await c.evaluate('('+function(dialog){
      const sample=dialog.querySelector('.word-border-sample'),input=name=>dialog.querySelector('[name='+name+']').value;
      return {top:sample.style.borderTop,style:input('tablestyle'),color:input('tablecolor'),width:input('tablewidth'),mode:input('tablemode')};
    }+')('+q(border)+')');
    d.note(tag,state);await c.shot(tag);return state;
  };
  const draft=async()=>{
    for(const [k,v] of Object.entries({tablemode:'box',tablestyle:'double',tablecolor:'#20588a',tablewidth:'1.5'}))await d.fill(k,v);
  };
  const status=await d.status();
  await d.openTable(8,1);await open();const original=await inspect('b041-original');
  await draft();const edited=await inspect('b041-draft');assert.match(edited.top,/double.*rgb\(32, 88, 138\)/);
  await d.accept(border);await open();assert.deepEqual(await inspect('b041-parent-draft'),edited);
  await d.accept(border,false);await d.cancel();assert.deepEqual(await d.status(),status);
  assert.deepEqual(await d.table(),base);
  await d.openTable(8,1);await open();assert.deepEqual(await inspect('b041-restored'),original);
  await draft();await d.accept(border);
  const result=await d.run('b041-apply',()=>d.submit());
  for(const side of ['top','bottom','left','right']){
    const stroke=result.borders[side];assert.equal(stroke.color.toUpperCase(),'#20588A');assert.equal(stroke.size,1.5);assert.equal(stroke.style,'double');
  }
  assert.deepEqual(result.borders.insideHorizontal,base.borders?.insideHorizontal);
  d.note('b041-committed',{borders:result.borders});
  const saved=await d.save('b041',8,1);assert.deepEqual(saved.borders,result.borders);
  await d.edit();await d.openTable(8,1);await open();assert.deepEqual(await inspect('b041-saved'),edited);
  await d.accept(border,false);await d.cancel();c.passed('UI-B041');
}
export async function tableOptionMargins(c){
  const d=await setup(c,8),base=await d.table(),p=cell(base,8,1);
  const measure=async tag=>{
    await d.show(p,tag);
    const layout=await c.evaluate('('+function(p){
      const td=p.closest('td'),r=td.getBoundingClientRect(),glyph=p.querySelector('.word-run').getBoundingClientRect();
      return {width:r.width,indent:glyph.left-r.left,padding:getComputedStyle(td).paddingLeft};
    }+')('+q(p)+')');
    d.note(tag,layout);return layout;
  };
  const original=await measure('b042-original');
  await d.openTable(8,1);await d.child('表格选项',options);
  assert.equal(await d.value('cellSpacing','disabled'),true);
  await d.fill('allowSpacing',true);assert.equal(await d.value('cellSpacing','disabled'),false);
  await d.fill('cellSpacing',.18);await c.shot('b042-spacing');await d.accept(options,false);
  await d.child('表格选项',options);assert.equal(await d.value('cellSpacing','disabled'),true);
  assert.equal(await d.value('allowSpacing','checked'),false);assert.equal(await d.value('cellSpacing'),'0');
  await d.fill('default-left',.48);await c.shot('b042-draft');await d.accept(options);
  const dimensions=t=>[t.cellMargins.left,member(t,8,1).margins.left,t.cellSpacing??0];
  const result=await d.run('b042-margin',()=>d.submit());const after=await measure('b042-painted');
  d.note('b042-dimensions',{original:dimensions(base),after:dimensions(result)});
  const expected=cmToPt(.48);assert.deepEqual(dimensions(result),[expected,expected,0]);
  const shift=(expected-base.cellMargins.left)/.75;assert.ok(Math.abs(after.indent-original.indent-shift)<.5);
  const saved=await d.save('b042',8,1);assert.deepEqual(dimensions(saved),dimensions(result));
  assert.deepEqual(await measure('b042-read'),after);c.passed('UI-B042');
}
