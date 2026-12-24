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
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';

export const book=['docx-01-operations-handbook.docx'];
const panel='.word-table-picker ',gallery=panel+'.word-insert-table-gallery ';
const styles=gallery+'.word-insert-table-styles';
const custom=gallery+'.word-insert-table-custom ';
const action=label=>'button[aria-label="'+label+'"]';
const para=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
const rgb=color=>'rgb('+color.slice(1).match(/../g).map(n=>parseInt(n,16)).join(', ')+')';

async function sample(c,mode){
  const name=book[0],t=probe(c,name),events=[];
  const evaluate=expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ?'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr);
  const d=pictures({...c,evaluate});
  copyFileSync(join(c.project,name),join(c.savedChecklistSamples,'input-'+name));
  const note=(label,data)=>{
    console.log(label,JSON.stringify(data).slice(0,150));
    events.push({label,...data});t.report('table-designs',{events,mode,name});
  };
  await t.open();
  const get=async label=>{
    const blocks=(await t.read({scope:'body',limit:100})).items;
    const tables=await Promise.all(blocks.filter(b=>b.type==='table').map(({id})=>t.read({scope:'table',id,limit:50,explainFormat:true})));
    const {cursor,revision,dirty}=await d.status();
    note(label,{cursor,revision,dirty,blocks,tables});
    // nodeRef is revision scoped. Compare persistent IDs, formatting and content.
    return {blocks,tables:tables.map(({nodeRef,...table})=>table),cursor};
  };
  const before=await get('original');
  assert.ok(before.tables.length>0);
  const first=before.blocks[0];
  const wait=n=>c.until(async()=>(await d.status()).cursor===n,'single insert history depth '+n);
  const show=async()=>{
    await d.clickGlyph(para(first.id),2);await d.idle();
    await d.click('.document-ribbon:not([hidden]) [data-office-tab="insert"]');
    await d.tool('表格');await d.observe(styles);
  };
  const close=async()=>{
    await d.press('Escape','Escape',27);await d.idle();
    await c.until(()=>d.node(styles,'!n'),'close table picker');
    assert.deepEqual((await get('cancel')).tables,before.tables);
    await wait(before.cursor);
  };
  const tiles=async()=>d.node(styles,`Array.from(n.children,b=>({
    pattern:b.dataset.tablePattern,edge:b.firstElementChild.style.borderColor,
    cells:Array.from(b.firstElementChild.children,cell=>cell.style.backgroundColor)
  }))`);
  const themes=async()=>{
    const colors=await d.node(gallery.trim(),'Array.from(n.querySelectorAll("[data-table-accent]"),b=>b.dataset.tableAccent)');
    assert.equal(colors.length,7);
    for(const [i,color] of colors.entries()){
      const swatch=gallery+'[data-table-accent="'+color+'"]';
      await d.click(swatch);
      const rows=await tiles();
      note('theme-'+i,{color,rows});
      assert.equal(await d.node(swatch,'n.ariaPressed'),'true');
      assert.equal(rows.length,12);assert.ok(rows.every(r=>r.edge===rgb(color)));
      assert.equal(rows[5].cells[0],rgb(color));
      await c.shot('insert-table-theme-'+i);
    }
  };
  const customColor=async apply=>{
    await d.click(gallery+action('自定义颜色'));
    const hex=custom+'input[type=text]';
    await d.node(hex,'(n.focus(),n.select())');
    await d.typing('#852A65');await d.idle();
    assert.equal(await d.node(custom+'input[type=color]','n.value'),'#852a65');
    await c.shot('insert-table-custom-'+(apply?'apply':'cancel'));
    await d.click(custom+action(apply?'确定':'取消'));
    note('custom-'+apply,{rows:await tiles()});
  };
  await show();
  const initial=await tiles();note('preset',{initial});
  assert.equal(new Set(initial.map(item=>item.edge)).size,3);
  if(mode==='content'){
    const launch=async()=>{
      await d.click(gallery+action('插入内容型表格'));
      await d.observe(gallery+'[data-table-template]');
    };
    await launch();
    const tabs=gallery+'.word-insert-template-tabs ';
    const names=await d.node(tabs.trim(),'Array.from(n.children,b=>b.ariaLabel)');
    assert.deepEqual(names,['推荐','活动策划','营销策划','计划总结','财务管理','创业计划书','其他']);
    for(const [i,name] of names.entries()){
      await d.click(tabs+action(name));
      const choices=await d.node(gallery.trim(),'Array.from(n.querySelectorAll("[data-table-template]"),b=>[b.ariaLabel,b.innerText])');
      note('template-'+i,{name,choices});assert.equal(choices.length,i?1:6);
      await c.shot('table-templates-'+i);
    }
    await close();await show();await launch();
    await d.click(tabs+action('活动策划'));
    await d.click(gallery+'[data-table-template=schedule]');
  }else{
    if(mode==='design'){
      await themes();await close();await show();
      await customColor(false);assert.deepEqual(await tiles(),initial);
      await customColor(true);
      assert.ok((await tiles()).every(i=>i.edge===rgb('#852A65')));
    }
    const point=await c.mousePoint(styles);
    await c.call('Input.dispatchMouseEvent',{type:'mouseWheel',...point,deltaX:0,deltaY:230});
    await c.until(()=>d.node(styles,'n.scrollTop>0'),'scroll table designs');
    await c.shot('insert-table-scrolled');
    await d.click(styles+' [data-table-pattern=bands]');
  }
  await wait(before.cursor+1);
  const inserted=await get('inserted');
  assert.deepEqual(inserted.tables.slice(1),before.tables);
  const [grid]=inserted.tables;
  assert.equal(inserted.blocks[1].id,grid.table.id);
  assert.equal(inserted.blocks[0].preview,first.preview.slice(0,2));
  assert.equal(inserted.blocks[2].preview,first.preview.slice(2));
  const colors=grid.items.map(r=>r.cells.map(c=>c.shading.fill));
  const expected=mode==='content'?'#387F9D':mode==='design'?'#852A65':initial[5].edge;
  assert.equal(rgb(colors[0][0]),mode==='theme'?expected:rgb(expected));
  assert.notEqual(colors[1][0],colors[2][0]);assert.deepEqual(colors[1],colors[3]);
  const loc=para(grid.items[0].cells[0].firstBlock.id);
  await d.observe(loc);
  const paper=await d.node(loc,`Array.from(n.closest('table').rows,row=>Array.from(row.cells,cell=>{
    const s=getComputedStyle(cell);
    return {fill:s.backgroundColor,text:cell.textContent,edge:s.borderTop};
  }))`);
  const outer=await d.node(loc,"getComputedStyle(n.closest('table')).borderTop");
  note('paint',{colors,paper,outer});
  assert.deepEqual(paper.map(row=>row.map(c=>c.fill)),colors.map(row=>row.map(rgb)));
  assert.equal(grid.table.borders.top.color,colors[0][0]);
  assert.ok([paper[0][0].edge,outer].some(v=>v.includes('solid')&&v.includes(rgb(colors[0][0]))),outer);
  assert.match(paper[1][0].edge,/solid/);
  assert.ok(paper[1][0].edge.includes(rgb(grid.table.borders.insideHorizontal.color)));
  if(mode==='content')assert.equal(paper[1][1].text,'签到');
  await c.shot('insert-table-painted');
  await d.history('撤销');await wait(before.cursor);
  assert.deepEqual((await get('undo')).tables,before.tables);
  await d.history('重做');await wait(inserted.cursor);
  assert.deepEqual((await get('redo')).tables,inserted.tables);
  const cell=grid.items[1].cells[2].firstBlock;
  await d.click(para(cell.id));
  await d.typing('周舟');await wait(inserted.cursor+1);
  const changed=await get('edited');
  assert.equal(changed.tables[0].items[1].cells[2].firstBlock.preview,'周舟');
  await c.shot('insert-table-edited');
  await t.reopen();
  const cold=await get('reopened');
  assert.deepEqual(cold.tables,changed.tables);
  assert.deepEqual(cold.tables.slice(1),before.tables);
  await c.shot('insert-table-reopened');
  if(mode==='content')c.passed('UI-I019');
  else if(mode==='design')c.passed('UI-I016','UI-I017');
  else c.passed('UI-I018');
}
export const tableDesign=c=>sample(c,'design');
export const tableTheme=c=>sample(c,'theme');
export const tableContent=c=>sample(c,'content');

export async function tableDraw(c){
  const name=book[0],t=probe(c,name),events=[];
  const evaluate=expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ?'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr);
  const d=pictures({...c,evaluate});
  copyFileSync(join(c.project,name),join(c.savedChecklistSamples,'input-'+name));
  const note=(label,data)=>{
    console.log(label,JSON.stringify(data).slice(0,200));
    events.push({label,...data});t.report('table-draw',{events,name});
  };
  const pointer=async(type,p)=>{
    await c.call('Input.dispatchMouseEvent',{type,...p,button:'left',clickCount:1,buttons:type==='mouseReleased'?0:1});
    await d.idle();
  };
  const wait=n=>c.until(async()=>(await d.status()).cursor===n,'table draw history depth '+n);
  const body=async()=>(await t.read({scope:'body',limit:100})).items;
  const esc=async()=>{await d.press('Escape','Escape',27);await d.idle()};
  await t.open();
  if(c.tableDrawMenu){
    await c.call('Emulation.clearDeviceMetricsOverride');
    await d.clickGlyph(para((await body())[0].id),0);
    const count=(await d.status()).cursor;await d.press('Enter','Enter',13);await wait(count+1);await d.idle();
  }
  const initial=await body(),p=initial[0],startDepth=(await d.status()).cursor;
  const show=async()=>{
    if(c.tableDrawMenu){
      assert.ok(!p.preview);await d.click(para(p.id));await c.tableDrawMenu();
      await d.observe('[data-word-place-text-box="word.insertTable"]');return;
    }
    await d.clickGlyph(para(p.id),2);await d.idle();
    await d.click('.document-ribbon:not([hidden]) [data-office-tab="insert"]');
    await d.tool('表格');await d.observe(panel+action('绘制表格'));
    await d.click(panel+action('绘制表格'));
    await d.observe('[data-word-place-text-box="word.insertTable"]');
  };
  const point=await d.node(para(p.id),'({x:n.getBoundingClientRect().x+14,y:n.getBoundingClientRect().y+5})');
  const end={x:point.x+420,y:point.y+100};
  await show();
  await pointer('mousePressed',point);await pointer('mouseMoved',end);
  await d.observe('.word-text-box-placement');
  await c.shot('draw-table-cancel');
  await esc();await pointer('mouseReleased',end);
  await wait(startDepth);assert.deepEqual(await body(),initial);
  await show();await pointer('mousePressed',point);await pointer('mouseMoved',end);
  await d.observe('.word-text-box-placement');await c.shot('draw-table-outer');
  await pointer('mouseReleased',end);await wait(startDepth+1);
  const at=await body();note('placed',{point,end,at});
  const inserted=at[1];assert.equal(inserted.type,'table');
  const grid=async label=>{
    const {nodeRef,...view}=await t.read({scope:'table',id:inserted.id,limit:10});
    note(label,{table:view.table,items:view.items});
    return view;
  };
  const state=await grid('single');
  assert.equal(state.items.length,1);assert.equal(state.items[0].cells.length,1);
  assert.deepEqual(state.table.columnWidths,[315]);
  const cell=state.items[0].cells[0];
  const frame=para(cell.firstBlock.id);
  await d.observe('[data-word-table-border-tool="draw"]');
  await d.observe(frame);
  const box=await d.node(frame,'n.closest("td,th").getBoundingClientRect().toJSON()');
  note('single-bounds',{box});assert.ok(Math.abs(box.width-420)<3&&Math.abs(box.height-100)<3);
  const top={x:box.left+.4*box.width,y:box.top+1},bottom={x:top.x,y:box.bottom-1};
  await pointer('mousePressed',top);await pointer('mouseMoved',{x:top.x,y:top.y+33});
  await d.observe('[data-word-table-border-preview="split"]');
  await pointer('mouseReleased',{x:top.x,y:top.y+33});
  await wait(startDepth+1);assert.deepEqual(await grid('short'),state);
  await pointer('mousePressed',top);await pointer('mouseMoved',bottom);
  await d.observe('[data-word-table-border-preview="split"]');
  await c.shot('draw-table-divider');
  await pointer('mouseReleased',bottom);await wait(startDepth+2);
  await esc();assert.equal(await d.node('[data-word-table-border-tool]','!!n'),false);
  const divided=await grid('divided');
  const widths=divided.table.columnWidths;
  assert.equal(widths.length,2);assert.ok(Math.abs(widths[0]-126)<1&&Math.abs(widths[1]-189)<1);
  await d.history('撤销');await wait(startDepth+1);assert.deepEqual(await grid('undo-divider'),state);
  await d.history('重做');await wait(startDepth+2);assert.deepEqual(await grid('redo-divider'),divided);
  for(const [i,name] of ['西岸','东岸'].entries()){
    await d.click(para(divided.items[0].cells[i].firstBlock.id));
    await d.typing(name);await wait(startDepth+3+i);
  }
  const edited=await grid('typed');
  assert.deepEqual(edited.items[0].cells.map(c=>c.firstBlock.preview),['西岸','东岸']);
  await c.shot('draw-table-typed');
  const title=initial.find(b=>b.preview?.length>=4);
  const start=await d.clickGlyph(para(title.id),0),stop=await d.clickGlyph(para(title.id),4);
  await pointer('mousePressed',start);await pointer('mouseMoved',stop);await pointer('mouseReleased',stop);
  const selection=await c.evaluate('getSelection().toString()');
  note('exit-selection',{selection});assert.equal(selection,title.preview.slice(0,4));
  await c.shot('draw-table-exit');
  await t.reopen();
  assert.deepEqual(await grid('reopened'),edited);
  await c.shot('draw-table-reopened');
  c.passed('UI-I020');
}
