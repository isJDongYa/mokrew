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
import {copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {tableSurfaceDriver,surfaceFiles,tab,item,para,tables,texts,grid,q,web,properties,hover} from './check-docx-table-surface-desktop.mjs';
import {launch} from './check-docx-table-ribbon-desktop.mjs';
export {surfaceFiles}

const reveal=async(c,d,sel)=>{
  await d.observe(sel);await c.evaluate(q(sel)+'.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
};
const menu='.menu[role="menu"] button[aria-label]';
async function branch(c,d,p,name,commands,label){
  await d.right(p);await reveal(c,d,item(name));await d.click(item(name));await d.observe(item(Object.keys(commands)[0]));
  const entries=await c.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(menu)+'),b=>[b.ariaLabel,!b.disabled])');
  d.note(label+'-menu',{entries});await c.shot(label+'-menu');
  for(const [command,enabled] of Object.entries(commands))assert.equal(new Map(entries).get(command),enabled,command);
}
export async function popupSplit(c){
  const d=await tableSurfaceDriver(c),before=grid(d.original);
  const p=await d.choose(8,3);
  await branch(c,d,p,'拆分表格',{'按行拆分':true,'按列拆分':false},'b013');
  const w=await d.run('b013-split',()=>d.click(item('按行拆分')));
  const [first,last]=tables(w);
  assert.deepEqual(texts(first),before.slice(0,8));
  assert.deepEqual(texts(last),[before[8]]);
  const sep=w=>w.blocks[w.blocks.indexOf(tables(w)[0])+1];
  assert.equal(sep(w).type,'paragraph');assert.equal(sep(w).text,'');
  await d.show(para(sep(w)),'b013-split');await d.click(para(sep(w)));
  const cursor=(await d.status()).cursor,text='以下为最后一项';
  await d.typing(text);await c.until(async()=>(await d.status()).cursor===cursor+1,'edit between tables');
  await d.roundtrip(w=>sep(w).text==='',w=>sep(w).text===text);
  const saved=await d.save('b013');
  assert.equal(sep(saved).text,text);d.note('b013-between',{value:sep(saved).text});
  c.passed('UI-B013');
}
export async function popupFit(c){
  const d=await tableSurfaceDriver(c),extra='沿岸水质巡检及连续测量数据记录'.repeat(3);
  const p=await d.choose(8,3,4);
  const edited=await d.run('b012-input',()=>d.typing(extra));
  assert.equal(grid(edited)[8][3],'巡检路线'+extra);
  const measure=async label=>{
    await d.show(p,label);
    const info=await c.evaluate('('+function(last,tail){
      const t=last.closest('table'),range=document.createRange();range.selectNodeContents(last);
      return {widths:Array.from(t.rows[8].cells,v=>v.getBoundingClientRect().width),
        overflow:Array.from(t.rows[8].cells,v=>v.scrollWidth-v.clientWidth),
        gap:tail.getBoundingClientRect().top-t.getBoundingClientRect().bottom,
        lines:new Set(Array.from(range.getClientRects(),r=>r.top)).size};
    }+')('+q(p)+','+q(para(d.tail))+')');
    d.note(label,info);assert.ok(info.overflow.every(v=>v<=1));assert.ok(info.gap>=-1);
    return info;
  };
  const original=await measure('b012-before');
  await d.choose(8,3,2);
  await branch(c,d,p,'自动调整',{'根据窗口调整表格':true,'根据内容调整表格':true,'行列互换':false,'平均分布各行':false,'平均分布各列':false},'b012');
  const fit=await d.run('b012-fit',()=>d.click(item('根据内容调整表格')));
  assert.equal(tables(fit)[0].width.type,'auto');assert.deepEqual(grid(fit),grid(edited));
  const after=await measure('b012-fit');
  assert.ok(after.widths[3]>original.widths[3]+15&&after.lines<original.lines);
  await d.save('b012');
  const reopened=await measure('b012-saved-layout');
  assert.equal(reopened.lines,after.lines);assert.deepEqual(reopened.widths,after.widths);
  c.passed('UI-B012');
}
export async function popupAlt(c){
  const d=await launch(c,8),{page,value}=properties(c,d),description='站点读数表';
  const open=async()=>{await d.right(await d.choose(8,3));await reveal(c,d,item('表格属性'));await d.click(item('表格属性'));await page('替代文字')};
  await open();await d.fill('description',description);await c.shot('b046-entry');
  const contents=w=>w.blocks.map(b=>b.type==='table'?texts(b):b.text);
  const result=await d.run('b046-alt',()=>d.submit());
  assert.equal(result.description,description);assert.deepEqual(contents(await d.word()),contents(d.original));
  const saved=await d.save('b046',8,3);await d.edit();await open();
  assert.equal(await value('description'),description);assert.equal(saved.description,description);
  assert.deepEqual(contents(await d.word()),contents(d.original));await c.shot('b046-read');
  d.note('b046-read',{description:saved.description,contents:contents(await d.word())});
  await d.cancel();c.passed('UI-B046');
}
export async function popupHandle(c){
  const d=await tableSurfaceDriver(c);await web(d);
  const p=await d.choose(8,3),append='[data-word-table-append]:not([hidden])';
  const grip='.word-table-handles:not([hidden]) [data-word-table-handle=resize]:not([hidden])';
  const box=()=>c.evaluate('('+q(p)+').closest("table").getBoundingClientRect().toJSON()');
  await reveal(c,d,p);await hover(c,d,p);await d.observe(append);
  const before=await box();await hover(c,d,append);await c.shot('b003-add');
  await d.observe(grip);const start=await c.mousePoint(grip);await hover(c,d,grip);
  const end={x:start.x-45,y:start.y+28};
  await d.pointer('mousePressed',start,'left',1);await d.pointer('mouseMoved',end,'left',1);
  const ghost='.word-table-drag-preview .word-table-resize-value';await d.observe(ghost);
  const hint=await c.evaluate(q(ghost)+'.textContent');await c.shot('b003-resize');
  const proposed=hint.match(/([\d.]+) × ([\d.]+) pt/);assert.ok(proposed);
  const w=await d.run('b003-release',()=>d.pointer('mouseReleased',end));
  assert.deepEqual(grid(w),grid(d.original));await reveal(c,d,p);await hover(c,d,p);await d.observe(grip);
  const result=await box(),placed=await c.mousePoint(grip);
  d.note('b003-bounds',{before,start,end,hint,result,placed});await c.shot('b003-released');
  assert.ok(result.width<before.width&&result.height>before.height);
  assert.ok(Math.abs(result.width*.75-Number(proposed[1]))<1&&Math.abs(result.height*.75-Number(proposed[2]))<1);
  assert.ok(Math.abs(placed.x-result.right)<15&&Math.abs(placed.y-result.bottom)<15);
  await d.save('b003');c.passed('UI-B003');
}
async function popupEntry(c,d,p,name,enabled=true){
  const sel=item(name);await d.right(p);await reveal(c,d,sel);
  assert.equal(await c.evaluate(q(sel)+'.disabled'),!enabled);
  if(enabled)await d.click(sel);
}
export async function popupDirection(c){
  const d=await launch(c,8);
  const title='文字方向…',orig=await d.table(),label=orig.rows[8].cells[1].blocks[0].id;
  const baseline=(await d.status()).cursor;
  for(const paper of [false,true]){
    if(!paper)await web(d);
    else {await d.click(tab('view'));await d.tool('页面视图');await d.observe('.office-page[data-document-page="3"]')}
    for(const row of [true,false]){
      const p=await d.choose(8,1);
      if(row){await d.selectTable();await d.tool('选择');await d.click(item('行'));await d.idle()}
      const tag='b017-'+(paper?'paper':'web')+(row?'-row':'-single');
      const selected=await d.selected();assert.equal(selected.length,row?4:0);
      await popupEntry(c,d,p,title,paper);
      d.note(tag,{selected,enabled:paper});await c.shot(tag);
      if(paper){
        await d.observe(d.modal);await d.fill('direction','tbRlV');
        if(row)await d.cancel();
        else {
          const result=await d.run(tag+'-apply',()=>d.submit());
          assert.equal(result.rows[8].cells[1].textDirection,'tbRlV');
          assert.deepEqual(result.rows[8].cells.map(x=>x.textDirection),orig.rows[8].cells.map((x,i)=>i===1?'tbRlV':x.textDirection));
          assert.equal(await c.evaluate('getComputedStyle('+q(p)+').writingMode'),'vertical-rl');
          const saved=await d.save('b017',8,1);
          assert.equal(saved.rows[8].cells[1].textDirection,'tbRlV');
          d.note('b017-saved',{label,directions:saved.rows[8].cells.map(x=>x.textDirection)});
        }
      }else{
        await c.evaluate(q(item(title))+'.focus()');assert.ok(await c.evaluate('document.activeElement!=='+q(item(title))));
        await d.press('Escape','Escape',27);await d.idle();
        assert.equal(await c.evaluate(q(d.modal)),null);
      }
      assert.equal((await d.status()).cursor,paper&&!row?0:baseline);
    }
  }
  c.passed('UI-B017');
}
export async function popupList(c){
  const d=await tableSurfaceDriver(c);
  const last=w=>tables(w)[0].rows[8].cells[3].blocks;
  const p=await d.choose(8,3,4);
  const split=await d.run('b018-enter',()=>d.press('Enter','Enter',13));
  assert.equal(last(split).length,2);const next=para(last(split)[1]);
  await d.click(next);const ready=await d.run('b018-type',()=>d.typing('复核说明'));
  const marker=p=>[p.text,p.numberingId,p.listMarker?.text];
  const state=w=>({items:last(w).map(marker),other:tables(w)[0].rows.flatMap(r=>r.cells.flatMap(v=>v.blocks.filter(b=>!last(w).includes(b)).map(marker))),
    tail:marker(w.blocks.find(v=>v.text==='巡检路线'))});
  const original=state(ready);assert.deepEqual(original.items.map(v=>v[0]),['巡检路线','复核说明']);
  await d.choose(8,3,2);await popupEntry(c,d,p,'项目符号和编号…');
  await d.fill('list','bullet');await c.shot('b018-cancel');await d.cancel();
  const cursor=await d.cursor();d.note('b018-cancel',{cursor});assert.equal(cursor?.id,last(ready)[0].id);
  assert.deepEqual(state(await d.word()),original);
  const selected=await d.select(p,next,0,4);assert.match(selected,/巡检路线\s+复核说明/);
  await c.shot('b018-selected');await popupEntry(c,d,next,'项目符号和编号…');await d.fill('list','decimal');
  await c.shot('b018-number');await d.submit();
  const numbered=state(await d.word());d.note('b018-numbered',{original,numbered});
  assert.deepEqual(numbered.items.map(v=>v[2]),['1.','2.']);assert.equal(numbered.items[0][1],numbered.items[1][1]);
  assert.deepEqual(numbered.other,original.other);assert.deepEqual(numbered.tail,original.tail);
  const matches=expected=>w=>JSON.stringify(state(w))===JSON.stringify(expected);
  await d.roundtrip(matches(original),matches(numbered));await d.show(p,'b018-redo');
  await c.saveDocument();if(c.savedChecklistSamples)copyFileSync(join(c.project,surfaceFiles[0]),join(c.savedChecklistSamples,'saved-b018.docx'));
  await c.reopenSavedOffice(surfaceFiles[0],'.document-body .office-page');
  const saved=state(await d.word());assert.deepEqual(saved,numbered);
  await d.show(p,'b018-reopened');d.note('b018-reopened',saved);c.passed('UI-B018');
}
export async function popupStyle(c){
  const d=await launch(c,8),orig=d.get(d.original),p=await d.choose(8,1);
  const preview=async(sel,tag)=>{
    await reveal(c,d,sel);await hover(c,d,sel);await d.observe('[data-word-table-style-preview]');
    const cells=await c.evaluate('Array.from(document.querySelectorAll("[data-word-table-style-preview]"),td=>[td.closest("table").dataset.wordTable,td.textContent,td.style.backgroundColor])');
    d.note(tag,{cells});await c.shot(tag);
    assert.equal(cells.length,34);assert.ok(cells.every(([id])=>id===orig.id));
    return cells.map(v=>v[2]);
  };
  let initial=await d.status();
  const restore=async(style=orig.styleId)=>{
    await d.press('Escape','Escape',27);await d.idle();
    assert.equal(await c.evaluate('document.querySelectorAll("[data-word-table-style-preview]").length'),0);
    assert.deepEqual(await d.status(),initial);
    assert.deepEqual((await d.table()).look,orig.look);assert.equal((await d.table()).styleId,style);
  };
  await d.selectTable();await d.tool('选择');await d.click(item('行'));
  const selected=await d.selected();assert.equal(selected.length,4);
  await popupEntry(c,d,p,'更多表格样式');
  const palette='.word-table-presets ',accent=palette+'[data-word-table-accent="1"]',tile=palette+'[data-word-table-preset="1"]';
  const mark=async(key,on)=>{
    const sel=palette+'[data-word-table-look="'+key+'"]';
    if(await c.evaluate(q(sel)+'.checked')!==on)await d.click(sel);
    assert.equal(await c.evaluate(q(sel)+'.checked'),on);
  };
  await d.click(accent);await mark('firstRow',true);await mark('horizontalBanding',true);
  const base=await preview(tile,'b021-both');
  await mark('firstRow',false);const unheaded=await preview(tile,'b021-no-header');
  await mark('horizontalBanding',false);const plain=await preview(tile,'b021-plain');
  assert.notDeepEqual(base,unheaded);assert.notDeepEqual(plain,unheaded);
  await restore();
  d.note('b021-cancel',{selected,restored:await d.selected(),style:orig.styleId,look:orig.look});
  assert.deepEqual(await d.selected(),selected);await c.shot('b021-cancel');
  await c.resize(2432,1020);await d.choose(8,1);await d.click(tab('table-style'));
  const neutral='.word-table-gallery button[data-word-table-style="TableGrid"]';
  await d.run('b075-grid',()=>d.click(neutral));
  await d.choose(8,1);await d.click(tab('table-style'));initial=await d.status();
  const strip='.word-table-gallery button[data-word-table-style]';
  const cards=await c.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(strip)+'),b=>[b.dataset.wordTableStyle,b.getBoundingClientRect().y,b.getBoundingClientRect().width])');
  d.note('b075-wide',{cards});assert.equal(cards.length,12);
  assert.equal(new Set(cards.map(a=>a[1])).size,1);assert.ok(cards.every(([id,,width])=>width>0&&!/-Accent/.test(id)));
  await c.shot('b075-wide');
  const key=cards.at(-1)[0],full='.word-style-gallery-tiles [data-word-table-style="'+key+'"]';
  await c.resize(960,970);await d.idle();await d.tool('全部表格样式');
  await preview(full,'b075-narrow');await restore('TableGrid');await c.shot('b075-restore');
  await d.choose(8,1);await d.click(tab('table-style'));await d.tool('全部表格样式');
  await reveal(c,d,full);const result=await d.run('b075-style',()=>d.click(full));
  assert.equal(result.styleId,key);assert.deepEqual(texts(result),texts(orig));
  const saved=await d.save('b075',8,1);assert.equal(saved.styleId,key);await d.edit();
  await c.resize(1728,995);await popupEntry(c,d,await d.choose(8,1),'更多表格样式');
  await d.click(accent);await mark('firstRow',false);await mark('horizontalBanding',true);
  const applied=await d.run('b021-style',()=>d.click(tile));
  assert.equal(applied.styleId,'LightShading-Accent1');assert.equal(applied.look.firstRow,false);assert.equal(applied.look.horizontalBanding,true);
  const read=await d.save('b021',8,1);assert.deepEqual(read.look,applied.look);assert.equal(read.styleId,applied.styleId);
  d.note('b021-read',{look:read.look,id:read.styleId});c.passed('UI-B021','UI-B075');
}
