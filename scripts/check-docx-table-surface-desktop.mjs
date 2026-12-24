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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

const name='docx-01-operations-handbook.docx';
export const surfaceFiles=[name];
const buttons=label=>'button[aria-label='+JSON.stringify(label)+']';
const ribbon='.document-ribbon:not([hidden]) ';
const tab=id=>ribbon+'[data-office-tab="'+id+'"]';
const menu='.menu[role="menu"] ';
const item=label=>menu+buttons(label);
const para=p=>'.document-body p[data-paragraph='+JSON.stringify(p.id)+']';
const tables=w=>w.blocks.filter(block=>block.type==='table');
const main=w=>tables(w)[0];
const rows=w=>main(w).rows;
const member=(w,r,c)=>rows(w)[r].cells[c];
const cell=(w,r,c)=>para(member(w,r,c).blocks[0]);
const texts=t=>t.rows.map(row=>row.cells.map(c=>c.blocks.map(p=>p.text).join('\n')));
const grid=w=>texts(main(w));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const last=['NB-008','浮标','21.91','巡检路线'];
const stable=w=>tables(w).map(t=>({style:t.styleId,alignment:t.alignment,width:t.width,columns:t.columnWidths,
  rows:t.rows.map(row=>({height:row.height,cells:row.cells.map(c=>[c.colSpan,c.verticalMerge,c.verticalAlign,c.shading?.fill,c.width,
    c.blocks.map(p=>[p.text,p.paragraphFormat?.alignment,p.runs?.filter(r=>r.text).map(r=>[r.bold,r.italic,r.underline,r.fontSize])])])}))}));
const q=s=>'document.querySelector('+JSON.stringify(s)+')';
const equal=(a,b)=>JSON.stringify(stable(a))===JSON.stringify(stable(b));
async function start(context){
  const {project,until,resize,call,evaluate,mouseClick,shot,saveDocument,reopenSavedOffice,savedChecklistSamples:out}=context;
  const d=localDocxDriver(context);
  const file=join(project,name),source=readFileSync(file),initialHash=sha(source);
  assert.match(initialHash,/^07aca519153f/);
  const entries=unzipSync(source);
  const clip=await installMemoryClipboard(context);
  await resize(1728,995);
  await d.scenario(name);
  const original=await d.word();
  assert.deepEqual(grid(original)[8],last);
  const tail=original.blocks.slice(original.blocks.indexOf(main(original))+1).find(p=>p.text==='巡检路线');
  assert.ok(tail);
  const records=[];
  const note=(step,extra)=>{records.push({step,...extra});d.record('table-surface',null,{name,initialHash,records})};
  const idle=async()=>{await evaluate('document.body.offsetWidth');await new Promise(done=>setTimeout(done,42))};
  const click=async selector=>{
    await d.observe(selector);
    if(selector.startsWith('.menu['))await evaluate(q(selector)+'.scrollIntoView({block:"nearest",behavior:"instant"})');
    await idle();await mouseClick(selector);await idle();
  };
  const selectTable=async()=>{await click(tab('table'));await idle()};
  const tool=async label=>{await clickWordRibbon(context,buttons(label)+'.office-action:enabled');await idle()};
  const choose=async(r,c,offset=1)=>{
    const selector=cell(await d.word(),r,c);
    await d.observe(selector);
    if(await evaluate(q(selector)+'.textContent.length>0'))await d.clickGlyph(selector,offset);
    else {await evaluate(q(selector)+'.scrollIntoView({block:"center",behavior:"instant"})');await click(selector)}
    await idle();
    await d.observe(tab('table'));
    return selector;
  };
  const pointer=async(type,p,button='left',buttons=0)=>call('Input.dispatchMouseEvent',{type,...p,button,buttons,clickCount:1});
  const right=async selector=>{
    const p=await evaluate('(()=>{const r='+q(selector)+'.getBoundingClientRect();return {x:r.x+6,y:r.y+r.height/2}})()');
    await pointer('mousePressed',p,'right',2);await pointer('mouseReleased',p,'right');
    await d.observe(item('表格属性'));await idle();
  };
  const read=async label=>{
    const {cursor,dirty,revision}=await d.status();
    const w=await d.word();note(label,{cursor,dirty,revision,tables:tables(w).map(texts)});
    return w;
  };
  const run=async(label,work)=>{
    const before=await d.word(),index=(await d.status()).cursor;
    await work();
    await until(async()=>(await d.status()).cursor===index+1,label+' edits once');
    await idle();const changed=await read(label);
    assert.ok(!equal(before,changed),label+' changes table');
    await d.roundtrip(w=>equal(w,before),w=>equal(w,changed));
    note(label+'-history',{before:index,undo:index,redo:index+1});
    return changed;
  };
  const show=async(selector,label)=>{
    await d.observe(selector);
    await evaluate(q(selector)+'.scrollIntoView({block:"center",behavior:"instant"})');
    await idle();await shot(label);
  };
  const save=async label=>{
    const expected=await read(label+'-saved');
    await saveDocument();
    const bytes=readFileSync(file),saved=unzipSync(bytes);
    for(const path of Object.keys(entries).filter(k=>k.startsWith('word/media/')||['word/styles.xml','word/numbering.xml'].includes(k)))
      assert.deepEqual(saved[path],entries[path]);
    if(out)writeFileSync(join(out,'saved-'+label+'.docx'),bytes);
    await reopenSavedOffice(name,'.document-body .office-page');
    await idle();const actual=await read(label+'-reopened');
    assert.deepEqual(stable(actual),stable(expected));
    note(label+'-roundtrip',{savedHash:sha(bytes),styles:sha(saved['word/styles.xml']),content:stable(actual)});
    const anchor=main(actual)?tables(actual).at(-1).rows.at(-1).cells[0].blocks[0]:actual.blocks.find(p=>p.text==='巡检路线');
    await show(para(anchor),label+'-reopen');
    return actual;
  };
  const edit=async()=>{
    if(await evaluate('Boolean('+q('button.document-mode[aria-label="编辑"]')+')'))await click('button.document-mode[aria-label="编辑"]');
    await d.observe('.document-body[data-word-paper-editor]');
  };
  const cancel=async()=>{await click(d.modal+' button[type=button][aria-label="取消"]');await idle()};
  const reset=async expected=>{
    await d.history('撤销');await until(async()=>equal(await d.word(),expected),'restore table');await idle();
  };
  note('open',{theme:await evaluate('document.documentElement.dataset.theme'),paper:await evaluate('document.querySelector(".office-page").getBoundingClientRect().width'),
    scale:await evaluate('devicePixelRatio'),head:main(original).id,columns:main(original).columnWidths});
  return {...d,edit,clip,original,tail,idle,click,selectTable,tool,choose,pointer,right,read,run,save,show,note,cancel,reset};
}
export async function checkSurface(context){
  const {evaluate,until,shot,passed}=context;
  const d=await start(context);
  const present=()=>evaluate('[...document.querySelectorAll(".document-ribbon:not([hidden]) [data-office-tab]")].filter(n=>n.getClientRects().length).map(n=>n.dataset.officeTab)');
  const pair=async visible=>until(async()=>{const ids=await present();return ids.includes('table')===visible&&ids.includes('table-style')===visible},'paired table tabs '+visible);
  await d.choose(8,0,6);await pair(true);
  await shot('b001-table');
  await d.clickGlyph(para(d.tail),1);await pair(false);
  await shot('b001-body');
  const selector=await d.choose(8,2,5);await pair(true);
  const changed=await d.run('b001-type',()=>d.typing('7'));
  assert.deepEqual(grid(changed)[8],['NB-008','浮标','21.917','巡检路线']);
  await d.show(selector,'b001-type');
  await d.reset(d.original);
  await web(d);
  const c=await d.choose(8,0);
  const before=await dimensions(context,d,'b002-before');
  const p=await evaluate('(()=>{const r='+q(c)+'.getBoundingClientRect();return {x:r.x+16,y:r.y+r.height/2}})()');
  await d.pointer('mouseMoved',p,'none');
  const append='[data-word-table-append]:not([hidden])';
  await d.observe(append);
  const offset=await evaluate('(()=>{const t='+q(c)+'.closest("table").getBoundingClientRect(),b='+q(append)+'.getBoundingClientRect();return [b.x+b.width/2-t.x-t.width/2,b.top-t.bottom]})()');
  assert.ok(Math.abs(offset[0])<1&&offset[1]>=0&&offset[1]<12);
  await shot('b002-hover');
  const result=await d.run('b002-click',()=>d.click(append));
  assert.deepEqual(grid(result),[...grid(d.original),['','','','']]);
  const after=await dimensions(context,d,'b002-after');
  assert.deepEqual(after.rows[8].map(c=>c.slice(0,2)),after.rows[9].map(c=>c.slice(0,2)));
  assert.ok(after.tail>before.tail&&Math.abs(after.tail-before.tail-after.bottom+before.bottom)<1);
  await shot('b002-after');
  await d.choose(8,2,5);
  const edited=await d.run('b001-reapply',()=>d.typing('7'));
  assert.equal(grid(edited)[8][2],'21.917');
  await d.save('b001-002');
  passed('UI-B001','UI-B002');
}
export async function checkSelection(context){
  const d=await start(context);
  const {evaluate,until,shot,passed}=context;
  const list=()=>evaluate('Array.from(document.querySelectorAll(".document-body [data-word-cell-selected]"),c=>c.textContent)');
  const choose=async(label,r,c)=>{
    await d.choose(r,c,label==='单元格'?6:1);await d.selectTable();await d.tool('选择');await d.click(item(label));
    await until(async()=>(await list()).length>0,label+' highlighted');
    const cells=await list();d.note('select-'+label,{cells});
    return cells;
  };
  const expected=grid(d.original).flat().filter(Boolean);
  const selector=await d.choose(8,3);
  await d.right(selector);await shot('b011-menu');
  await d.click(item('全选表格'));
  await d.show(cell(d.original,0,0),'b011-first');
  const all=await list();
  assert.deepEqual(all,expected);
  d.note('right-select',{all});
  await d.clickGlyph(para(d.tail),2);await d.idle();
  assert.deepEqual(await list(),[]);
  assert.deepEqual(await choose('表格',8,2),expected);
  const lastCell=cell(d.original,8,1);
  await d.show(lastCell,'b072-all');
  await hover(context,d,lastCell);
  for(const handle of ['move','resize'])await d.observe('.word-table-handles:not([hidden]) [data-word-table-handle="'+handle+'"]:not([hidden])');
  await shot('b072-handles');
  await d.clickGlyph(para(d.tail),2);await d.idle();
  assert.deepEqual(await list(),[]);
  const column=await choose('列',8,2);
  await d.show(cell(d.original,0,2),'b070-col');
  assert.deepEqual(column,grid(d.original).map(r=>r[2]));
  assert.deepEqual(await choose('行',8,0),last);
  await shot('b071-row');
  assert.deepEqual(await choose('单元格',8,0),['NB-008']);
  await shot('b069-cell');
  assert.equal((await d.status()).dirty,false);
  passed('UI-B011','UI-B070','UI-B072');
  await d.click(tab('table-style'));await d.tool('单元格底纹');
  const color='.form-popover input[type=color]';
  await d.observe(color);
  await evaluate('(()=>{const f='+q(color)+';f.value="#aaf5ee";f.dispatchEvent(new Event("change",{bubbles:true}))})()');
  const shaded=await d.run('b069-fill',()=>d.click('.form-popover button[type=submit]'));
  for(const [r,row] of rows(shaded).entries())for(const [i,c] of row.cells.entries()){
    if(r===8&&i===0)assert.equal(c.shading.fill.toLowerCase(),'#aaf5ee');
    else assert.deepEqual(c.shading,member(d.original,r,i).shading);
  }
  await d.save('b069');passed('UI-B069');
}
export async function checkSplit(context){
  const d=await start(context);
  const {evaluate,shot,passed}=context;
  const before=grid(d.original);
  await d.choose(8,0);await d.selectTable();
  const w=await d.run('b057-split',()=>d.tool('拆分表格'));
  const [top,bottom]=tables(w);
  assert.deepEqual(texts(top),before.slice(0,-1));
  assert.deepEqual(texts(bottom),[last]);
  const p=w.blocks[w.blocks.indexOf(top)+1];
  assert.equal(p.type,'paragraph');assert.equal(p.text,'');
  const sep=para(p);
  await d.show(sep,'b057-split');
  await d.clickGlyph(para(top.rows[7].cells[0].blocks[0]),1);await d.observe(tab('table'));
  const lower=para(bottom.rows[0].cells[1].blocks[0]);
  await d.clickGlyph(lower,1);await d.observe(tab('table'));
  await context.mouseClick(sep);await d.idle();
  const cursor=(await d.status()).cursor;
  await d.typing('两表之间');
  await context.until(async()=>(await d.status()).cursor===cursor+1,'separator edit');
  const typed=await d.read('b057-type');
  const separatorText=w=>w.blocks[w.blocks.indexOf(main(w))+1].text;
  assert.equal(separatorText(typed),'两表之间');
  await d.roundtrip(w=>separatorText(w)==='',w=>separatorText(w)==='两表之间');
  await d.clickGlyph(lower,1);
  const open=async()=>{
    await d.right(lower);await d.click(item('拆分单元格…'));await d.observe(d.modal);
    assert.equal(await evaluate(q(d.modal+' [name=columns]')+'.value'),'2');
    assert.equal(await evaluate(q(d.modal+' [name=rows]')+'.value'),'1');
  };
  await open();await shot('b009-split');
  const original=await d.status();await d.cancel();
  assert.deepEqual(await d.status(),original);
  await open();
  const edited=await d.run('b009-submit',()=>d.submit());
  assert.deepEqual(texts(tables(edited)[1]),[['NB-008','浮标','','21.91','巡检路线']]);
  assert.deepEqual(texts(main(edited)),before.slice(0,-1));
  const saved=await d.save('b009-057');
  assert.equal(separatorText(saved),'两表之间');
  passed('UI-B009','UI-B057');
}
function shape(tableId,tailId){
  const tables=[...document.querySelectorAll('table[data-word-table]')].filter(t=>t.dataset.wordTable===tableId);
  const round=n=>Math.round(n*10)/10;
  const top=tables[0].getBoundingClientRect().top;
  const tail=[...document.querySelectorAll('p[data-paragraph]')].find(p=>p.dataset.paragraph===tailId);
  const rows=tables.flatMap(t=>[...t.rows].map(row=>[...row.cells].map(cell=>{
    const r=cell.getBoundingClientRect();return [round(r.x),round(r.width),round(r.height)];
  })));
  return {rows,tail:round(tail.getBoundingClientRect().top-top),bottom:round(tables.at(-1).getBoundingClientRect().bottom-top)};
}
const dimensions=async(context,d,label)=>{
  const w=await d.word();
  const tail=w.blocks.slice(w.blocks.indexOf(main(w))+1).find(p=>p.text==='巡检路线');
  const result=await context.evaluate('('+shape.toString()+')('+JSON.stringify(main(w).id)+','+JSON.stringify(tail.id)+')');
  d.note(label,{dimensions:result});
  return result;
};
const web=async d=>{
  await d.click(tab('view'));await d.tool('网页布局');await d.observe('.word-flow[data-word-layout="web"]');
};
const box='.word-table-insert-menu ';
export async function checkInsert(context){
  const {evaluate,until,passed,shot,call}=context;
  const d=await start(context);
  await web(d);
  const widths=async label=>dimensions(context,d,label);
  const insert=async(label,index,y,x,n,step=false)=>{
    await d.choose(y,x);await d.selectTable();await d.tool('插入');
    const field=box+'input[aria-label="'+label+'数量"]';
    await d.observe(field);
    const val=()=>evaluate(q(field)+'.value');
    assert.equal(await val(),'1');
    const start=await d.status();
    await d.click(field);
    if(step){
      const arrow=await evaluate('(()=>{const r='+q(field)+'.getBoundingClientRect();return {x:r.right-17,y:r.top+r.height/2-4}})()');
      await d.pointer('mouseMoved',arrow,'none');
      for(let i=1;i<n;i++){
        await d.pointer('mousePressed',arrow,'left',1);await d.pointer('mouseReleased',arrow);
        assert.equal(await val(),String(i+1));assert.equal((await d.status()).cursor,start.cursor);
      }
      d.note(index+'-native-step',{arrow,history:start.cursor,count:n});
    }
    else await evaluate('(()=>{const f='+q(field)+';f.select()})()').then(()=>call('Input.insertText',{text:String(n)}));
    assert.equal(await val(),String(n));
    assert.equal((await d.status()).cursor,start.cursor);
    await shot(index+'-count');
    const result=await d.run(index,()=>d.click(box+buttons(label)));
    await d.show(cell(result,Math.min(y+1,rows(result).length-1),0),index+'-done');
    return result;
  };
  const blank=['','','',''];
  const before=await widths('b052-before');
  const above=await insert('上方插入行','b052',8,0,2);
  assert.deepEqual(grid(above),[...grid(d.original).slice(0,-1),blank,blank,last]);
  const a=await widths('b052-after');
  assert.ok(a.bottom>before.bottom&&a.tail>before.tail);
  const below=await insert('下方插入行','b053',10,0,3,true);
  assert.deepEqual(grid(below),[...grid(above),blank,blank,blank]);
  const b=await widths('b053-after');
  assert.ok(b.bottom>a.bottom&&Math.abs(b.tail-a.tail-b.bottom+a.bottom)<1);
  const left=await insert('左侧插入列','b054',10,0,2);
  assert.deepEqual(grid(left)[10],['','',...last]);
  const right=await insert('右侧插入列','b055',10,3,2);
  assert.deepEqual(grid(right)[10],['','','NB-008','浮标','','','21.91','巡检路线']);
  const merged=w=>rows(w)[4].cells.find(c=>c.blocks[0].text==='同批数据联合复核');
  assert.equal(merged(right).colSpan,2);
  assert.equal(merged(right).gridColumnIndex,6);
  d.note('b055-merge',{before:merged(d.original).gridColumnIndex,after:merged(right).gridColumnIndex});
  await d.save('b052-055');
  passed('UI-B052','UI-B053','UI-B054','UI-B055');
}
export async function checkDelete(context){
  const {evaluate,shot,passed}=context;
  const d=await start(context);
  const original=grid(d.original),merged=original.slice(0,7);
  const unchanged=async()=>assert.deepEqual(grid(await d.word()).slice(0,7),merged);
  const shift=async(r,c)=>{
    await d.choose(r,c);await d.selectTable();await d.tool('删除');
    await d.click(item('单元格…'));await d.observe(d.modal);
    await d.fill('direction','deleteUp');
  };
  await shift(3,2);
  assert.ok(await evaluate(q(d.modal+' button[type=submit]')+'.disabled'));
  await shot('b048-crossing-merge');
  await d.cancel();assert.equal((await d.status()).dirty,false);
  await shift(7,2);
  await shot('b048-up');
  const shifted=await d.run('b048',()=>d.submit());
  assert.deepEqual(grid(shifted).slice(7),[['NB-007','北岸','21.91','数据核对'],['NB-008','浮标','','巡检路线']]);
  await unchanged();await d.reset(d.original);
  await web(d);
  const before=await dimensions(context,d,'b010-initial');
  const open=async()=>{
    await d.right(await d.choose(8,1));await d.click(item('删除单元格…'));await d.observe(d.modal);
    assert.equal(await evaluate(q(d.modal+' [name=direction]')+'.value'),'deleteLeft');
  };
  await open();
  const originalState=await d.status();
  await d.cancel();assert.deepEqual(await d.status(),originalState);
  await open();
  const left=await d.run('b010-left',()=>d.submit());
  assert.deepEqual(grid(left),[...original.slice(0,8),['NB-008','21.91','巡检路线','']]);
  const after=await dimensions(context,d,'b010-left');
  assert.ok(Math.abs(after.bottom-before.bottom)<1);
  await shot('b010-left');
  await d.reset(d.original);
  await open();await d.fill('direction','removeRow');
  const row=await d.run('b010-remove',()=>d.submit());
  assert.deepEqual(grid(row),original.slice(0,8));
  assert.ok((await dimensions(context,d,'b010-row')).bottom<before.bottom);
  await d.reset(d.original);
  await d.choose(8,1);await d.selectTable();await d.tool('插入');
  await d.click(box+buttons('插入单元格…'));await d.observe(d.modal);
  assert.equal(await evaluate(q(d.modal+' [name=direction]')+'.value'),'insertRight');
  const right=await d.run('b056',()=>d.submit());
  assert.deepEqual(grid(right)[8],['NB-008','','浮标','21.91','巡检路线']);
  const shape=await dimensions(context,d,'b056-after');
  assert.equal(shape.rows.at(-1).length,5);
  assert.deepEqual(shape.rows.at(-1).map(c=>c.slice(0,2)),shape.rows.at(-2).map(c=>c.slice(0,2)));
  await shot('b056-insert');
  await d.save('b056-048-010');
  passed('UI-B056');
}
export async function checkShift(context){
  const {shot,evaluate,passed}=context;
  const d=await start(context);
  const before=grid(d.original);
  const open=async()=>{
    await d.right(await d.choose(8,1));await d.click(item('删除单元格…'));await d.observe(d.modal);
    assert.equal(await evaluate(q(d.modal+' [name=direction]')+'.value'),'deleteLeft');
  };
  await d.choose(7,2);await d.selectTable();await d.tool('删除');await d.click(item('单元格…'));
  await d.fill('direction','deleteUp');
  const changed=await d.run('b048',()=>d.submit());
  const shifted=[...before.slice(0,7),['NB-007','北岸','21.91','数据核对'],['NB-008','浮标','','巡检路线']];
  assert.deepEqual(grid(changed),shifted);
  await d.save('b048');passed('UI-B048');
  await d.edit();
  const a=await dimensions(context,d,'b010-before');
  await open();const untouched=await d.status();await d.cancel();
  assert.deepEqual(await d.status(),untouched);
  await open();await shot('b010-delete');
  const left=await d.run('b010-left',()=>d.submit());
  assert.deepEqual(grid(left),[...shifted.slice(0,8),['NB-008','','巡检路线','']]);
  const b=await dimensions(context,d,'b010-left');
  assert.ok(Math.abs(b.bottom-a.bottom)<1);
  await d.save('b010-left');
  await d.edit();
  await open();await d.fill('direction','removeRow');
  const removed=await d.run('b010-row',()=>d.submit());
  assert.deepEqual(grid(removed),shifted.slice(0,8));
  assert.ok((await dimensions(context,d,'b010-row')).bottom<a.bottom);
  await d.save('b010-row');
  passed('UI-B010');
}
export async function checkBands(context){
  const {evaluate,until,shot,passed}=context;
  const d=await start(context);
  const original=grid(d.original);
  const remove=async(label,id)=>{
    await d.selectTable();await d.tool('删除');await shot(id+'-delete');
    return d.run(id,()=>d.click(item(label)));
  };
  await d.choose(8,1);await d.selectTable();await d.tool('选择');await d.click(item('列'));
  const column=await remove('删除列','b049');
  assert.deepEqual(grid(column),original.map(row=>row.filter((_,i)=>i!==1)));
  assert.equal(member(column,4,1).gridColumnIndex,1);
  assert.equal(member(column,4,1).colSpan,2);
  await d.save('b049');passed('UI-B049');
  await d.edit();
  const [from,to]=await evaluate('(()=>{const a='+q(cell(column,7,0))+',b='+q(cell(column,8,2))+
    ';b.scrollIntoView({block:"center",behavior:"instant"});return [a,b].map(p=>{const r=p.getBoundingClientRect();return {x:r.left+6,y:r.top+r.height/2}})})()');
  await d.pointer('mousePressed',from,'left',1);await d.pointer('mouseMoved',to,'left',1);await d.pointer('mouseReleased',to);
  await until(()=>evaluate('document.querySelectorAll("[data-word-cell-selected]").length===6'),'six cells in final two rows');
  const removed=await remove('删除行','b050');
  assert.deepEqual(grid(removed),grid(column).slice(0,7));
  const prose=w=>w.blocks.filter(p=>p.type==='paragraph').map(p=>p.text);
  assert.deepEqual(prose(removed),prose(d.original));
  await d.save('b050');passed('UI-B050');
  await d.edit();
  await d.choose(6,2);
  const all=await remove('表格','b051');
  assert.equal(tables(all).length,0);
  assert.deepEqual(prose(all),prose(d.original));
  const opened=await d.save('b051');
  assert.deepEqual(prose(opened),prose(d.original));
  passed('UI-B051');
}
function properties(context,d){
  const {evaluate}=context;
  const field=key=>d.modal+' [name='+key+']';
  const value=(key,get='value')=>evaluate(q(field(key))+'.'+get);
  const page=title=>d.click(d.modal+' [role=tab][aria-label="'+title+'"]');
  const open=async(c=1,contextMenu=false)=>{
    const selector=await d.choose(8,c);
    await d.selectTable();
    const sizes=await evaluate('[...document.querySelectorAll(".document-ribbon:not([hidden]) .word-centimeters input")].map(n=>[n.ariaLabel,n.value])');
    if(contextMenu){await d.right(selector);await d.click(item('表格属性'))}
    else await d.tool('表格属性');
    await d.observe(d.modal);
    assert.ok(await evaluate('Boolean('+q(d.modal+' [role=tab][aria-label=表格][aria-selected=true]')+')'));
    return Object.fromEntries(sizes);
  };
  return {value,page,open,field};
}
export async function checkProperties(context){
  const d=await start(context);
  const {evaluate,shot,passed}=context;
  const {open,page,value}=properties(context,d);
  const sizes=await open(1,true);
  await page('行');
  const height=await value('height');
  assert.equal(height,sizes['行高（厘米）']);
  await page('列');
  const width=await value('column');
  assert.equal(width,sizes['列宽（厘米）']);
  d.note('b019-values',{height,width,sizes});
  await shot('b019-column');
  const clean=await d.status();
  await d.cancel();
  assert.deepEqual(await d.status(),clean);
  await context.until(()=>evaluate('!document.querySelector("dialog.word-settings")'),'table settings restore focus');
  d.note('b019-restored',{caret:await d.cursor(),active:await evaluate('document.activeElement.className')});
  const word=await d.run('b019-type',()=>d.typing('验'));
  const edited=grid(word)[8][1];
  assert.ok(edited.includes('验')&&edited.replace('验','')==='浮标');
  const drafts=async(suffix='')=>{
    await d.choose(8,1);await d.selectTable();await d.tool('选择');await d.click(item('行'));
    assert.equal(await evaluate('document.querySelectorAll("[data-word-cell-selected]").length'),4);
    await d.selectTable();await d.tool('表格属性');await d.observe(d.modal);
    await page('行');
    assert.ok(await evaluate('document.querySelector("dialog.word-settings [role=tabpanel]:not([hidden]) output").textContent.includes("9 / 9")'));
    assert.equal(rows(word).at(-1).cantSplit,true);assert.equal(await value('split','checked'),false);
    assert.equal(await value('rule'),'at-least');
    await d.fill('specified',true);await d.fill('height','1.8');
    await shot('b043-row'+suffix);
    await page('列');
    assert.equal(await value('columnUnit'),'cm');
    await d.fill('columnUnit','percent');
    assert.ok(Number(await value('column'))>0);
    await d.fill('columnUnit','cm');await d.fill('column','3.5');
    await page('行');assert.equal(await value('height'),'1.8');
    await page('列');assert.equal(await value('column'),'3.5');
    await shot('b047-both'+suffix);
  };
  await drafts('-cancel');
  const first=await d.status();
  await d.cancel();assert.deepEqual(await d.status(),first);assert.deepEqual(stable(await d.word()),stable(word));
  await drafts();
  const changed=await d.run('b047-size',()=>d.submit());
  assert.ok(Math.abs(rows(changed).at(-1).height-1.8*72/2.54)<.05);
  assert.ok(Math.abs(main(changed).columnWidths[1]-3.5*72/2.54)<.05);
  const restored=await d.cursor();
  d.note('b047-focus',{restored,active:await evaluate('document.activeElement.className')});
  assert.ok(rows(changed).at(-1).cells.some(cell=>cell.blocks.some(p=>p.id===restored?.id)));
  const next=await open(2);
  await page('单元格');
  const info={width:await value('cellWidth'),vertical:await value('verticalAlign'),sizes:next};
  d.note('b045-cell',info);
  assert.equal(info.width,next['列宽（厘米）']);
  await d.click(d.modal+' button[aria-label="单元格选项"]');
  assert.ok(await value('inherit','checked'));
  await shot('b045-options');await d.press('Escape','Escape',27);await d.idle();
  await d.fill('verticalAlign','bottom');
  const result=await d.run('b045-align',()=>d.submit());
  for(const [i,row] of rows(result).entries())for(const [j,c] of row.cells.entries()){
    assert.equal(c.verticalAlign,i===8&&j===2?'bottom':member(changed,i,j).verticalAlign);
  }
  await d.save('b019-047');
  passed('UI-B019','UI-B043','UI-B045','UI-B047');
}
export async function checkGeometry(context){
  const {evaluate,shot,passed}=context;
  const d=await start(context);
  const {open,value}=properties(context,d);
  const read=async(label,alignment)=>{
    const state=await d.word();
    const measured=await evaluate('('+function(){
      const t=document.querySelector('.document-body table[data-word-table]'),r=t.getBoundingClientRect();
      const p=t.closest('.office-page').querySelector('p[data-paragraph]'),b=p.getBoundingClientRect();
      return {x:r.left-b.left,right:b.right-r.right,width:r.width,container:b.width,alignment:getComputedStyle(t.rows[8].cells[1].querySelector('p')).textAlign};
    }+')()');
    d.note(label+'-physical',{measured,width:main(state).width,indent:main(state).indent});
    assert.ok(Math.abs(measured.width-12*96/2.54)<1.5,JSON.stringify(measured));
    const pos=alignment==='left'?measured.x-96/2.54:alignment==='right'?measured.right:measured.x-measured.right;
    assert.ok(Math.abs(pos)<1.5,JSON.stringify(measured));
    assert.notEqual(measured.alignment,'right');
    assert.deepEqual(grid(state),grid(d.original));
    await d.show(cell(state,8,1),label+'-paper');
  };
  await open();
  assert.equal(await value('specifiedWidth','checked'),false);
  assert.equal(await value('tableWidth','disabled'),true);
  assert.equal(await value('indent','disabled'),true);
  await d.fill('specifiedWidth',true);await d.fill('tableWidth',12);
  await d.fill('widthType','percent');assert.ok(Number(await value('tableWidth'))>0);
  await d.fill('widthType','point');assert.ok(Math.abs(Number(await value('tableWidth'))-12)<.02);
  await shot('b034-narrow');
  await d.run('b034-width',()=>d.submit());
  await read('b036-center','center');
  await d.save('b036');await d.edit();
  await open();await d.fill('specifiedWidth',false);assert.equal(await value('tableWidth','disabled'),true);
  const auto=await d.run('b034-auto',()=>d.submit());
  assert.equal(main(auto).width.type,'auto');
  await d.save('b034');await d.edit();
  await open();await d.fill('specifiedWidth',true);await d.fill('tableWidth',12);await d.fill('alignment','left');await d.fill('indent',1);
  await d.run('b035-indent',()=>d.submit());await read('b035-left','left');
  await d.save('b035');await d.edit();
  await open();assert.equal(await value('indent'),'1');assert.equal(await value('widthType'),'point');
  await d.fill('alignment','right');assert.equal(await value('indent','disabled'),true);await shot('b037-right');
  await d.run('b037-align',()=>d.submit());await read('b037-right','right');
  await d.save('b037');
  passed('UI-B034','UI-B035','UI-B036','UI-B037');
}
export async function checkClip(context){
  const {evaluate,until,shot,passed}=context;
  const d=await start(context);
  const {clip}=d;
  const open=async(label)=>{
    const pt=await evaluate('('+function(){
      if(!window.__docxMemoryClipboard)throw Error('Isolated clipboard required');
      const range=getSelection().getRangeAt(0);
      const rect=range.getBoundingClientRect(),r=rect.height?rect:(range.startContainer.nodeType===1?range.startContainer:range.startContainer.parentElement).closest('p').getBoundingClientRect();
      return {x:r.left+Math.min(4,r.width/2),y:r.top+r.height/2};
    }+')()');
    await d.pointer('mousePressed',pt,'right',2);await d.pointer('mouseReleased',pt,'right');
    await d.observe(item(label)+':enabled');await d.idle();
  };
  const copy=async(r,c,length=2)=>{
    const p=await d.choose(r,c);
    const expected=await d.select(p,p,0,length);
    const before=await d.status();
    await open('复制');
    await d.click(item('复制'));
    await until(async()=>(await clip.read())['text/plain']===expected,'copied '+expected);
    assert.deepEqual(await d.status(),before);
    d.note('copy',{r,c,expected});
  };
  const paste=async(label,r,c,offset)=>{
    await d.choose(r,c,offset);await open('粘贴');await shot(label+'-paste');
    return d.run(label,()=>d.click(item('粘贴')));
  };
  try{
    await web(d);
    await copy(7,1);
    const before=await dimensions(context,d,'b006-before');
    const local=await paste('b006',8,3,2);
    assert.deepEqual(grid(local)[8],['NB-008','浮标','21.91','巡检北岸路线']);
    const after=await dimensions(context,d,'b006-after');
    assert.deepEqual(after,before);
    await d.choose(8,0);await d.selectTable();
    const added=await d.run('add-row',()=>d.tool('下方插入行'));
    assert.deepEqual(grid(added).at(-1),['','','','']);
    await copy(8,1);
    const dest=await paste('b004',9,1,0);
    assert.deepEqual(grid(dest).slice(0,9),grid(local));
    assert.deepEqual(grid(dest).at(-1),['','浮标','','']);
    const p=await d.choose(8,2);
    assert.equal(await d.select(p,p,0,5),'21.91');
    await open('剪切');await shot('b005-cut');
    const cut=await d.run('b005-cut',()=>d.click(item('剪切')));
    assert.equal((await clip.read())['text/plain'],'21.91');
    assert.deepEqual(grid(cut)[8],['NB-008','浮标','','巡检北岸路线']);
    const moved=await paste('b005',9,2,0);
    assert.deepEqual(grid(moved)[9],['','浮标','21.91','']);
    assert.deepEqual(grid(moved)[8],grid(cut)[8]);
    await d.save('b004-006');
    passed('UI-B004','UI-B005','UI-B006');
  }finally{await clip.dispose()}
}
async function hover(context,d,selector){
  const point=await context.evaluate('(()=>{const r='+q(selector)+'.getBoundingClientRect();return {x:r.x+r.width/2,y:r.y+r.height/2}})()');
  await d.pointer('mouseMoved',point,'none');await d.idle();
}
export async function checkAlignment(context){
  const d=await start(context);
  const {evaluate,shot,passed}=context;
  const {open,page}=properties(context,d);
  await open(3);await page('行');await d.fill('specified',true);await d.fill('height','2.8');
  const tall=await d.run('b016-tall',()=>d.submit());
  const p=await d.choose(8,3);
  const metrics=()=>evaluate('('+function(selector){
    const p=document.querySelector(selector),c=p.closest('td, th'),b=c.getBoundingClientRect();
    const range=document.createRange();range.selectNodeContents(p);const r=range.getBoundingClientRect();
    return {height:b.height,top:r.top-b.top,bottom:b.bottom-r.bottom,left:r.left-b.left,right:b.right-r.right};
  }+')('+JSON.stringify(p)+')');
  const before=await metrics();
  await d.right(p);
  const alignment=item('单元格对齐方式');
  await hover(context,d,alignment);
  const hint=await evaluate(q(alignment)+'.textContent');
  await d.click(alignment);
  const option=label=>item(label)+'[role=menuitemradio]';
  await d.observe(option('顶端左对齐')+'[aria-checked=true]');
  await shot('b016-current');
  const result=await d.run('b016-right-bottom',()=>d.click(option('底端右对齐')));
  const current=member(result,8,3);
  assert.equal(current.verticalAlign,'bottom');
  assert.equal(current.blocks[0].paragraphFormat.alignment,'right');
  assert.equal(member(result,8,2).verticalAlign,member(tall,8,2).verticalAlign);
  const after=await metrics();
  d.note('b016-metrics',{before,after,hint});
  assert.ok(after.top>before.top+25&&after.left>before.left+20&&after.bottom<after.top&&after.right<after.left);
  await d.choose(8,3);await d.selectTable();await d.observe(ribbon+buttons('底端右对齐')+'[aria-pressed=true]');
  await shot('b016-ribbon');
  await d.save('b016');
  passed('UI-B016');
}
export async function checkQuick(context){
  const d=await start(context);
  const {evaluate,shot,passed}=context;
  const quick=label=>'.menu-with-toolbar .word-table-selection-toolbar '+buttons(label)+':enabled';
  const blank=['','','',''];
  const labels=['上方插入行','下方插入行','左侧插入列','右侧插入列'];
  const read=async(label,expected)=>{
    await d.observe(item(expected[0])+':enabled');
    const actions=await evaluate('Array.from([...document.querySelectorAll(".menu[role=menu]")].at(-1).querySelectorAll("button:enabled"),b=>b.ariaLabel)');
    assert.deepEqual(actions,expected);
    d.note(label,{actions});await shot(label);
  };
  const open=async r=>{
    const selected=await d.choose(r,0);
    await d.right(selected);await d.observe(quick('插入'));await d.observe(quick('删除'));
    assert.equal((await d.word()).blocks.find(b=>b.type==='table').rows[r].cells[0].blocks[0].text,'NB-00'+r);
  };
  for(const r of [7,8]){
    await open(r);
    await d.click(item('插入'));
    await read('b008-right-'+r,labels);
    const inserted=await d.run('b008-below-'+r,()=>d.click(item('下方插入行')));
    const wanted=grid(d.original);wanted.splice(r+1,0,blank);
    assert.deepEqual(grid(inserted),wanted);
    await d.reset(d.original);
    await open(r);
    await d.click(quick('插入'));
    await read('b008-quick-'+r,labels);
    const active=await d.run('b029-below-'+r,()=>d.click(item('下方插入行')));
    assert.deepEqual(grid(active),wanted);
    if(r===7)await d.reset(d.original);
  }
  await d.save('b008-029-insert');await d.edit();
  await d.right(await d.choose(9,0));await d.click(quick('删除'));
  await read('b029-remove',['删除行','删除列']);
  const deleted=await d.run('b029-delete',()=>d.click(item('删除行')));
  assert.deepEqual(grid(deleted),grid(d.original));
  await d.save('b008-029-delete');
  passed('UI-B008','UI-B029');
}
export async function checkRowCopy(context){
  const d=await start(context);
  const {evaluate,shot,passed,until}=context;
  const {clip}=d;
  const guard=async()=>assert.equal(await evaluate('!!window.__docxMemoryClipboard'),true);
  const home=()=>d.click(tab('home'));
  const paste=()=>d.click(ribbon+'.word-paste-split button[aria-label="粘贴"]:enabled');
  try{
    // Create a blank in the test copy. The original blank after the table
    // contains an authored page break and is not an ordinary empty paragraph.
    await d.clickGlyph(para(d.tail),d.tail.text.length);
    const count=d.original.blocks.length;
    await d.press('Enter','Enter',13);
    const blank=await until(async()=>{
      const w=await d.word();
      const i=w.blocks.findIndex(p=>p.id===d.tail.id);
      const b=w.blocks[i+1];
      return w.blocks.length===count+1 && b.type==='paragraph' && !b.text && b;
    },'blank below post-table heading');
    await d.idle();
    const before=await d.status();
    const body=w=>w.blocks.filter(b=>b.type==='paragraph').map(p=>p.text);
    const paragraphs=body(await d.word());
    await d.choose(8,0,6);await d.selectTable();await d.tool('选择');await d.click(item('行'));
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("[data-word-cell-selected]"),c=>c.textContent)'),last);
    await shot('b071-selected');
    await guard();
    const transfer=await evaluate('('+function(){
      const data=new DataTransfer();
      document.querySelector('.document-body').dispatchEvent(new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true}));
      return data.getData('text/plain');
    }+')()');
    assert.equal(transfer,last.join('\t'));
    await home();await guard();
    const copy=ribbon+buttons('复制');
    assert.equal(await evaluate(q(copy)+'.disabled'),false);
    await d.click(copy+':enabled');
    const copied=await until(async()=>{const data=await clip.read();return data['text/html']&&data},'row clipboard');
    assert.equal(copied['text/plain'],last.join('\t'));
    const html=await evaluate('('+function(markup){
      const t=document.createElement('template');t.innerHTML=markup;
      return Array.from(t.content.querySelectorAll('tr'),r=>Array.from(r.cells,td=>td.textContent));
    }+')('+JSON.stringify(copied['text/html'])+')');
    assert.deepEqual(html,[last]);
    d.note('b071-copy',{transfer,plain:copied['text/plain'],html,target:blank.id});
    assert.deepEqual(await d.status(),before);
    await d.show(para(blank),'b071-destination');await d.click(para(blank));
    await until(async()=>(await d.cursor())?.id===blank.id,'blank activated');
    await guard();
    const result=await d.run('b071-paste',paste);
    const check=w=>{
      assert.deepEqual(tables(w).map(texts),[grid(d.original),[last]]);
      const anchor=w.blocks.findIndex(p=>p.id===blank.id);
      assert.ok(anchor>=0);
      assert.equal(w.blocks[anchor+1],tables(w)[1]);
      assert.deepEqual(body(w),paragraphs);
    };
    check(result);
    check(await d.save('b071'));
    passed('UI-B071');
  }finally{await clip.dispose()}
}
async function fitTable(d,label,mode,native){
  if(native){
    await d.choose(8,1);
    return d.run(label,()=>native('自动调整',mode+'表格'));
  }
  await d.choose(8,1);await d.selectTable();await d.tool('自动调整');
  return d.run(label,()=>d.click(item(mode)));
}
export async function checkAuto(context){
  const d=await start(context);
  const {evaluate,resize,passed}=context;
  const sizes=async label=>{
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
    await d.idle();
    const result=await evaluate('('+function(){
      const t=document.querySelector('.document-body [data-word-table]');
      const paper=t.closest('.office-page,.word-flow');
      const prose=Array.from(paper.querySelectorAll('p[data-paragraph]')).find(p=>!p.closest('table'));
      const rect=t.getBoundingClientRect(),content=prose.getBoundingClientRect();
      const tail=Array.from(document.querySelectorAll('.document-body p[data-paragraph]')).find(p=>!p.closest('table')&&p.textContent==='巡检路线');
      const cells=Array.from(t.rows[8].cells,c=>c.getBoundingClientRect().width);
      return {width:rect.width,area:content.width,css:t.style.width,cells,
        x:rect.left-content.left,tail:tail.getBoundingClientRect().top-rect.bottom,web:!!t.closest('.word-flow'),
        overflow:Array.from(t.rows[8].cells,c=>c.scrollWidth-c.clientWidth)};
    }+')()');
    d.note(label,result);
    await d.show(cell(await d.word(),8,1),label);
    return result;
  };
  const page=async()=>{await d.click(tab('view'));await d.tool('页面视图');await d.observe('.office-page[data-document-page="3"]')};
  const wide=async label=>{
    const snap=await sizes(label);
    assert.ok(Math.abs(snap.width-snap.area)<2&&Math.abs(snap.x)<2,JSON.stringify(snap));
    assert.ok(snap.tail>=-1&&snap.cells.every(v=>Math.abs(v/snap.width-.25)<.015),JSON.stringify(snap));
    return snap;
  };
  if(context.tableMenu)await context.tableMenu.title(d);
  const windowed=await fitTable(d,'b060-fit','根据窗口调整',context.tableMenu?.press);
  assert.equal(main(windowed).width.type,'percent');assert.equal(main(windowed).width.value,100);
  assert.deepEqual(grid(windowed),grid(d.original));
  const print=await wide('b060-paper');
  await resize(1150,995);const smaller=await wide('b060-narrow-paper');
  assert.ok(!smaller.web&&Math.abs(smaller.width-print.width)<1&&Math.abs(smaller.tail-print.tail)<1);
  await web(d);
  const compact=await wide('b060-narrow-web');
  await resize(1728,995);const larger=await wide('b060-wide-web');
  assert.ok(compact.web&&larger.web&&larger.width>compact.width+30&&Math.abs(larger.tail-compact.tail)<1);
  await page();
  assert.ok(Math.abs((await wide('b060-back')).width-print.width)<1);
  await d.save('b060');passed('UI-B060');
  await d.edit();
  await d.choose(8,1,2);
  const extra='沿岸水质巡检及连续测量数据记录'.repeat(3);
  const long=await d.run('b061-text',()=>d.typing(extra));
  assert.equal(grid(long)[8][1],'浮标'+extra);
  const fixed=await sizes('b061-before');
  const natural=await fitTable(d,'b061-contents','根据内容调整',context.tableMenu?.press);
  assert.equal(main(natural).width.type,'auto');assert.deepEqual(grid(natural),grid(long));
  const check=s=>{
    assert.ok(s.width<=s.area+2&&s.x>=-1&&s.x+s.width<=s.area+2,JSON.stringify(s));
    assert.ok(s.cells[1]>s.cells[2]+20&&s.cells[1]>fixed.cells[1]+15&&s.overflow.every(v=>v<=1),JSON.stringify(s));
  };
  check(await sizes('b061-auto'));
  await d.save('b061');
  check(await sizes('b061-reflow'));
  passed('UI-B061');
}
export async function checkDistribute(context){
  const d=await start(context);
  const {evaluate,until,passed,shot}=context;
  const {page}=properties(context,d);
  const select=async(r0,c0,r1,c1,n)=>{
    const w=await d.word();
    const [from,to]=await evaluate('(()=>{const a='+q(cell(w,r0,c0))+',b='+q(cell(w,r1,c1))+
      ';b.scrollIntoView({block:"center",behavior:"instant"});return [a,b].map(p=>{const r=p.getBoundingClientRect();return {x:r.left+6,y:r.top+r.height/2}})})()');
    await d.pointer('mousePressed',from,'left',1);await d.pointer('mouseMoved',to,'left',1);await d.pointer('mouseReleased',to);
    await until(()=>evaluate('document.querySelectorAll("[data-word-cell-selected]").length==='+n),'rectangular cell selection '+n);
    await d.selectTable();
  };
  if(context.tableMenu)await context.tableMenu.title(d);
  for(const [r,height] of [[6,1.1],[7,1.5],[8,2]]){
    await d.choose(r,0);await d.selectTable();await d.tool('表格属性');await page('行');
    await d.fill('specified',true);await d.fill('height',height);
    const sized=await d.run('b063-row-'+r,()=>d.submit());
    assert.ok(Math.abs(rows(sized)[r].height-height*72/2.54)<.05);
  }
  const before=await dimensions(context,d,'b063-original');
  const heights=shape=>shape.rows.map(r=>r[0][2]);
  const unequal=heights(before).slice(-3);
  assert.equal(new Set(unequal).size,3);
  await select(6,0,8,3,12);await shot('b063-selected');
  const native=context.tableMenu?.press;
  const even=await d.run('b063-distribute',()=>native?native('自动调整','平均分布各行'):d.tool('平均分布行'));
  assert.deepEqual(grid(even),grid(d.original));
  const checkRows=async label=>{
    const dims=await dimensions(context,d,label);
    assert.deepEqual(heights(dims).slice(0,6),heights(before).slice(0,6));
    const equalized=heights(dims).slice(-3);
    assert.ok(Math.max(...equalized)-Math.min(...equalized)<.5&&Math.abs(dims.bottom-before.bottom)<1);
    const visible=await evaluate('Array.from(document.querySelector("table[data-word-table]").rows).slice(-3).flatMap(r=>Array.from(r.cells,c=>c.scrollHeight<=c.clientHeight+1&&c.textContent.length>0))');
    assert.equal(visible.length,12);assert.ok(visible.every(Boolean));
  };
  await checkRows('b063-after');
  await d.save('b063');await checkRows('b063-saved');passed('UI-B063');
  await d.edit();
  await d.choose(8,0);
  const orig=await dimensions(context,d,'b064-before');
  const from=await evaluate('(()=>{const b='+q(cell(await d.word(),8,0))+'.closest("td,th").getBoundingClientRect();return {x:b.right-1,y:b.top+b.height/2}})()');
  const to={...from,x:from.x-48};
  const reduced=await d.run('b064-drag',async()=>{
    await d.pointer('mouseMoved',from,'none');await d.pointer('mousePressed',from,'left',1);
    await d.pointer('mouseMoved',to,'left',1);await d.idle();await d.pointer('mouseReleased',to);
  });
  assert.deepEqual(grid(reduced),grid(d.original));
  const widths=m=>m.rows.at(-1).map(col=>col[1]);
  const narrow=await dimensions(context,d,'b064-narrow');
  assert.ok(widths(narrow)[0]<widths(orig)[0]-30);
  const count=native?3:2;
  await select(8,0,8,count-1,count);await shot('b064-selected');
  const changed=await d.run('b064-distribute',()=>native?native('自动调整','平均分布各列'):d.tool('平均分布列'));
  assert.deepEqual(grid(changed),grid(d.original));
  const checkColumns=async label=>{
    const result=await dimensions(context,d,label);
    const before=widths(narrow).slice(0,count),after=widths(result).slice(0,count);
    const total=row=>row.reduce((a,b)=>a+b,0);
    assert.equal(new Set(before).size,count);
    assert.ok(Math.max(...after)-Math.min(...after)<.5&&after[0]>before[0]+20&&Math.abs(total(before)-total(after))<.5,JSON.stringify({before,after}));
    assert.deepEqual(result.rows.at(-1).slice(count),narrow.rows.at(-1).slice(count));
  };
  await checkColumns('b064-after');
  await d.save('b064');await checkColumns('b064-saved');passed('UI-B064');
}

// D008 driver and selectors shared by the table ribbon and style scenarios.
export { start as tableSurfaceDriver, buttons, ribbon, tab, item, para, tables, cell, texts, grid, q, web, properties, hover };
