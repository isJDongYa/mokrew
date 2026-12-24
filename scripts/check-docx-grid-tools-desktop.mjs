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
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {launch,cell,member,pages} from './check-docx-table-ribbon-desktop.mjs';
import {para,q,item,properties,texts,surfaceFiles} from './check-docx-table-surface-desktop.mjs';
import {tableDraw} from './check-docx-insert-designs-desktop.mjs';
import {viewTableGrid} from './check-docx-view-ribbon-desktop.mjs';
export {surfaceFiles};
const root='表格工具',rectangle='虚框选择表格';
async function cellBox(c,d,press){
  const t=await d.table(),first=cell(t,7,1),end=cell(t,8,2);
  const title=para(d.original.blocks.find(b=>b.type==='paragraph'&&b.text));
  if(press)await c.call('Emulation.clearDeviceMetricsOverride');
  const toolbar=async()=>{
    await d.selectTable();await d.tool('选择');
    assert.equal(await c.evaluate(q(item(rectangle))+'.parentElement.querySelector("button:last-of-type").ariaLabel'),rectangle);
    await d.click(item(rectangle));
  };
  for(const mode of ['abort','forward','backward']){
    if(press&&mode==='forward')await d.clickGlyph(title,1);else await d.choose(8,1);
    if(press)await press(root,rectangle);else await toolbar();
    await d.observe('[data-word-object-box="cells"]');await d.show(first);
    const pt=sel=>c.evaluate('(()=>{const r='+q(sel)+'.closest("td").getBoundingClientRect();return {x:r.left+r.width*.5,y:r.top+r.height*.5}})()');
    const [a,b]=await Promise.all((mode==='backward'?[end,first]:[first,end]).map(pt));
    const move=(type,point,state)=>d.pointer(type,point,'left',state);
    await move('mouseMoved',a,0);await move('mousePressed',a,1);
    for(let i=1;i<=4;i++)await move('mouseMoved',{x:a.x+(b.x-a.x)*i/4,y:a.y+(b.y-a.y)*i/4},1);
    await d.observe('.word-group-box-preview');await c.shot('cells-'+mode);
    if(mode==='abort')await d.press('Escape','Escape',27);
    await move('mouseReleased',b,0);await d.idle();
    const result=await d.selected(),cursor=await c.evaluate('getComputedStyle('+q(first)+').cursor');
    d.note('cells-'+mode,{a,b,result,cursor});
    assert.deepEqual(result,mode==='abort'?[]:['北岸','21.78','浮标','21.91']);
    assert.equal(await c.evaluate('!!document.querySelector("[data-word-object-box],.word-group-box-preview")'),false);
    assert.notEqual(cursor,'crosshair');await c.shot('released-'+mode);
    if(mode!=='backward')await d.clickGlyph(title,1);
  }
  await d.right(end);
  const enabled=await d.run('apply-selection',async()=>{await d.click('.word-table-selection-toolbar button[aria-label="底纹"]')});
  const read=t=>t.rows.flatMap(r=>r.cells.filter(v=>v.directCellProperties?.shading?.fill==='#FFFF00').map(v=>v.blocks[0].text));
  const chosen=['北岸','21.78','浮标','21.91'];assert.deepEqual(read(enabled),chosen);
  const saved=await d.save('cell-box',8,1);assert.deepEqual(read(saved),chosen);
  c.passed(press?'UI-N110':'UI-B073');
}
export async function ribbonCellBox(c){await cellBox(c,await launch(c,8))}
export async function gridTools(c,mode){
  const key='nativeGrid'+mode;
  if(mode==='Draw'||mode==='Guides')return runNativeMenu(c,key,async press=>{
    if(mode==='Draw')await tableDraw({...c,tableDrawMenu:()=>press(root,'绘制表格'),passed:()=>c.passed('UI-N106')});
    else await viewTableGrid({...c,tableGridMenu:checked=>press(root,'显示虚框',{'显示虚框':checked}),passed:()=>c.passed('UI-N119')});
  });
  const d=await launch(c,mode==='Headers'?10:8),orig=await d.table();
  await runNativeMenu(c,key,async(press,rows)=>{
    const title=para(d.original.blocks.find(b=>b.type==='paragraph'&&b.text));
    await d.clickGlyph(title,1);await d.idle();
    const initial=await c.until(()=>rows(root).length&&rows(root),'initial table commands');
    d.note('title',{initial});
    for(const label of ['标题行重复','斜线表头…','表格属性…'])assert.equal(initial.find(i=>i.route.at(-1)===label)?.enabled,false,label);
    if(mode==='Rectangle')return cellBox(c,d,press);
    if(mode==='Headers'){
      const act=async tag=>{
        await d.choose(0,0);return d.run(tag,()=>press(root,'标题行重复'));
      };
      const before=await pages(c,d,'header-before',1);assert.ok(before.length>=2);
      const plain=await act('n117-off');assert.ok(!plain.rows[0].repeatHeader);await pages(c,d,'n117-plain',0);
      const repeated=await act('n117-on');assert.equal(repeated.rows[0].repeatHeader,true);
      const after=await pages(c,d,'n117-repeated',1);
      const label=after[1].rows[1].key,index=texts(repeated).findIndex(r=>r[0]===label);
      await d.show(cell(repeated,index,0),'n117-copy');
      await d.choose(0,0,1);const entered=await d.run('n117-edit',()=>d.typing('核'));
      assert.equal(entered.rows.filter(r=>r.repeatHeader).length,1);
      await pages(c,d,'n117-one-source',1);
      const saved=await d.save('n117',index,0);assert.deepEqual(texts(saved),texts(entered));
      await pages(c,d,'n117-reopen',1);c.passed('UI-N117');return;
    }
    if(mode==='Properties'){
      const {page,value}=properties(c,d);
      const layout=async()=>c.evaluate('('+function(p){
        return {page:p.closest('[data-document-page]').dataset.documentPage,
          count:document.querySelectorAll('.document-body .office-page[data-document-page]').length,
          widths:Array.from(p.closest('tr').cells,v=>v.getBoundingClientRect().width)};
      }+')('+q(cell(orig,8,1))+')');
      await d.choose(8,1);const start=await layout();await press(root,'表格属性…');await d.observe(d.modal);
      const original={alignment:await value('alignment')};
      await page('行');original.height=await value('height');
      await page('列');original.column=await value('column');
      await page('单元格');original.cell=await value('cellWidth');original.direction=await value('direction');
      assert.equal(original.cell,original.column);await page('列');await d.fill('column',3.75);
      await c.shot('n121-width');d.note('n121-before',{original,columns:orig.columnWidths});
      const result=await d.run('n121-size',()=>d.submit());assert.deepEqual(texts(result),texts(orig));
      assert.ok(Math.abs(result.columnWidths[1]-3.75*72/2.54)<.1);
      assert.equal(result.columnWidths[2],orig.columnWidths[2]);
      const after=await layout();assert.equal(after.page,start.page);assert.equal(after.count,start.count);
      assert.ok(Math.abs(after.widths[2]-start.widths[2])<1);assert.ok(after.widths[1]<start.widths[1]-5);
      const saved=await d.save('n121',8,1);assert.deepEqual(saved.columnWidths,result.columnWidths);
      const read=await layout();d.note('n121-result',{start,after,read});assert.deepEqual(read,after);
      c.passed('UI-N121');return;
    }
    assert.equal(mode,'Diagonal');
    await d.choose(0,0);await press(root,'斜线表头…');await d.observe('.word-diagonal-header-preview');
    assert.equal(await c.evaluate(q(d.modal+' select[name=direction]')+'.options.length'),2);
    for(const [k,v]of Object.entries({direction:'diagonalUp',top:'季度',bottom:'设备',height:2.6,width:5.7}))await d.fill(k,v);
    await c.shot('n118-draft');const selected=await d.run('n118-header',()=>d.submit());
    const heading=member(selected,0,0);assert.ok(heading.borders.diagonalUp&&!heading.borders.diagonalDown);
    assert.deepEqual(heading.blocks.map(p=>p.text),['季度','设备']);await d.show(cell(selected,0,0),'n118-cell');
    const geometry=await c.evaluate('('+function(p){
      const td=p.closest('th,td'),r=td.getBoundingClientRect();
      return {image:getComputedStyle(td).backgroundImage,offset:[...td.querySelectorAll("p .word-run")].map(s=>{
        const z=s.getBoundingClientRect();return [(z.left-r.left)/r.width+(z.top-r.top)/r.height,(z.right-r.left)/r.width+(z.bottom-r.top)/r.height];
      })};
    }+')('+q(cell(selected,0,0))+')');
    d.note('n118-geometry',{geometry});assert.match(geometry.image,/gradient/);
    assert.ok(geometry.offset[0][1]<1&&geometry.offset[1][0]>1);
    const saved=await d.save('n118');assert.deepEqual(texts(saved),texts(selected));c.passed('UI-N118');
  });
}
