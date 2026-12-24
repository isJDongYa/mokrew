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
import { buttons,ribbon,tab,item,para,tables,texts,q,properties } from './check-docx-table-surface-desktop.mjs';
import { launch,sources,member,cell,appearance,signature,number,action,splitSubmit,cmSelector,pages,prose } from './check-docx-table-ribbon-desktop.mjs';

const files={...sources,9:['docx-02-mixed-sections.docx','65aa9f687c30'],33:['docx-22-relay-cabinet-stories.docx','a87c042b7a22'],
  45:['docx-32-river-gate-asset-register.docx','92c675b63567'],133:['docx-86-empty-paper.docx','a4bedf390d7d']};
export const gridFixtures=Object.entries(files).filter(([i])=>i!=='47').map(([,v])=>v[0]);
const bar='.word-table-selection-toolbar';
const quick=label=>'.menu-with-toolbar '+bar+' '+buttons(label)+':enabled';
const sheet='.document-body';
const input=(t,r,c)=>member(t,r,c).blocks[0];
const keyCodes={Tab:9,Enter:13,Escape:27,Backspace:8,Delete:46,ArrowLeft:37,ArrowUp:38,ArrowRight:39,ArrowDown:40};
const selectFor=(t,r,c)=>'[data-word-cell="'+member(t,r,c).id+'"]';
const tableFor=t=>'table[data-word-table="'+t.id+'"]';
const state=(context,selector,fn,...args)=>context.evaluate('('+fn+')('+q(selector)+(args.length?','+args.map(arg=>JSON.stringify(arg)).join(','):'')+')');
async function open(context,id,index=0){
  const d=await launch(context,id,index,files);
  const {evaluate,until,shot}=context;
  const orig=await d.table();
  const key=async(k,modifiers=0)=>{await d.press(k,k,keyCodes[k],modifiers);await d.idle()};
  const point=(selector,x=.5,y=.5)=>state(context,selector,(node,x,y)=>{
    const r=node.getBoundingClientRect();
    return {x:r.left+(x<=1?r.width*x:x),y:r.top+(y<=1?r.height*y:y)};
  },x,y);
  const down=pos=>d.pointer('mousePressed',pos,'left',1);
  const motion=async(pos,pressed=1)=>{await d.pointer('mouseMoved',pos,pressed?'left':'none',pressed);await d.idle()};
  const release=async pos=>{await d.pointer('mouseReleased',pos);await d.idle()};
  const at=async pos=>{await motion(pos,0);await down(pos);await release(pos)};
  const edge=async(t,r,c,dx=7)=>{
    const selector=selectFor(t,r,c);
    await d.show(selector);await at(await point(selector,dx));
  };
  const select=async(t,r,c,y,x,n)=>{
    const first=cell(t,r,c),last=cell(t,y,x);await d.show(first);
    const a=await point(first,7),b=await point(last,10);await down(a);await motion(b);await release(b);
    const result=await d.selected();d.note('range',{r,c,y,x,a,b,result});
    if(n!==undefined)assert.equal(result.length,n);
    return result;
  };
  const read=async(name,screen=true)=>{
    const result=await evaluate('('+function(){
      const selection=getSelection();
      return {chars:selection.toString().slice(0,100),count:selection.rangeCount,
        selected:Array.from(document.querySelectorAll('[data-word-cell-selected]'),c=>c.dataset.wordCell),
        bars:Array.from(document.querySelectorAll('.word-selection-toolbar'),c=>c.ariaLabel)};
    }+')()');
    const caret=await d.cursor();d.note(name,{...result,caret});
    if(screen)await shot(name);
    return {...result,caret};
  };
  const landed=async(t,r,c,offset)=>{
    const p=input(t,r,c);
    return until(async()=>{const a=await d.cursor();return a?.id===p.id&&(offset===undefined||a.offset===offset)&&a},'caret '+p.text+' '+r+' '+c);
  };
  const check=async(name,before,after,checkUndo,checkRedo)=>{
    const a=signature(before),b=signature(after);
    assert.notEqual(a,b);
    await d.history('撤销');await until(async()=>signature(await d.word())===a,name+' undo');await d.idle();
    const back=await d.cursor();if(checkUndo)await checkUndo(back);
    await d.history('重做');await until(async()=>signature(await d.word())===b,name+' redo');await d.idle();
    const forward=await d.cursor();if(checkRedo)await checkRedo(forward);
    d.note(name+'-check',{a,b,back,forward});
  };
  const type=async(label,text,r,c,result)=>{
    const prev=await d.word(),cursor=await d.cursor(),n=(await d.status()).cursor;
    await d.typing(text);await until(async()=>texts(await d.table())[r][c]===result,label+' typed');await d.idle();
    const after=await d.word();assert.equal((await d.status()).cursor,n+1);
    d.note(label,{r,c,text,result,cursor,inserted:await d.cursor()});await shot(label);
    await check(label,prev,after);
    return d.get(after);
  };
  return {...d,orig,key,point,at,down,motion,release,edge,selectCells:select,read,landed,check,type};
}
export async function checkInput(context){
  const d=await open(context,8),{orig:t}=d;
  await d.choose(1,1,1);const start=await d.read('j001-char');
  assert.equal(start.caret.offset,1);assert.equal(start.selected.length,0);
  const changed=await d.type('j001-type','内',1,1,'北内岸');
  await d.edge(changed,1,1);const mark=await d.read('j001-mark');
  assert.deepEqual(mark.selected,[member(changed,1,1).id]);
  await d.type('j001-replace','岸',1,1,'岸');
  const after=await d.save('j001',1,1);
  const expected=texts(t);expected[1][1]='岸';
  assert.deepEqual(texts(after),expected);context.passed('UI-J001');
}
export async function checkKeys(context){
  const d=await open(context,32,1),{orig:t}=d;
  await d.selectCells(t,0,2,0,3,2);
  for(const [k,n] of [['ArrowDown',4],['ArrowUp',2]]){
    await d.key(k,8);const mark=await d.read('j005-'+k);
    assert.equal(mark.selected.length,n);assert.ok(mark.selected.includes(member(t,0,2).id));
    assert.ok(mark.bars.includes('表格快捷工具'));
  }
  await d.key('Enter');const entered=await d.read('j005-enter');
  assert.equal(entered.selected.length,0);assert.equal(entered.bars.length,0);await d.landed(t,0,2,0);
  await d.type('j005-input','格',0,2,'格Priority');await d.save('j005');context.passed('UI-J005');await d.edit();
  const p=await d.choose(1,2);
  const before=await d.table(),old=member(before,1,2);
  assert.equal(await d.select(p,p,0,4),'High');
  const blank=await d.run('j002-erase',()=>d.key('Backspace'));
  assert.equal(texts(blank)[1][2],'');
  await d.choose(1,2);await d.landed(blank,1,2,0);
  const fresh=await d.type('j002-insert','新',1,2,'新'),next=member(fresh,1,2);
  const get=c=>({margins:c.margins,vertical:c.verticalAlign,alignment:c.blocks[0].paragraphFormat?.alignment,shading:c.shading,
    face:c.blocks[0].runs.find(r=>r.text)?.fontFamily,size:c.blocks[0].runs.find(r=>r.text)?.fontSize});
  assert.deepEqual(get(next),get(old));assert.deepEqual(member(fresh,1,3),member(before,1,3));
  d.note('j002-style',{old:get(old),next:get(next)});await d.save('j002',1,2);context.passed('UI-J002');
}
export async function checkMerge(context){
  const d=await open(context,10),{orig:t}=d;
  const same=await d.status();
  const expected=[member(t,2,1),member(t,2,2),member(t,2,3),member(t,3,2),member(t,3,3),member(t,4,1),member(t,4,2)].map(c=>c.id);
  const first=selectFor(t,4,2),last=selectFor(t,2,1);
  await d.show(first);
  for(const rev of [false,true]){
    const a=await d.point(first,.65,.45),b=await d.point(last,.47,.76);
    const [from,to]=rev?[b,a]:[a,b];await d.motion(from,0);await d.down(from);await d.motion(to);await d.release(to);
    const marked=await d.read('j004-'+rev);
    assert.deepEqual(marked.selected,expected);assert.equal(marked.chars,'');
    assert.deepEqual(marked.bars,['表格快捷工具']);
    assert.equal(await state(context,first,e=>e.colSpan),2);assert.equal(await state(context,last,e=>e.rowSpan),2);
    await d.choose(1,0);
  }
  context.passed('UI-J004');
  await d.choose(2,2);const dest=[[2,1],[2,2],[2,3],[3,0],[3,2],[3,3],[4,0],[4,1],[4,2],[5,0]],path=[];
  for(const [i,[r,c]] of dest.entries()){
    await d.key('Tab',i?0:8);const p=await d.landed(t,r,c);
    path.push([r,c,p]);if(!i||i===8)await context.shot('j006-tab-'+i);
  }
  d.note('j006-path',{path});await d.show(selectFor(t,2,1));await d.at(await d.point(selectFor(t,2,1),7,.25));await d.read('j006-v');await d.key('ArrowDown');await d.read('j006-down');await d.landed(t,4,1,0);
  await d.edge(t,4,1);await d.key('ArrowUp');await d.landed(t,2,1,0);
  await d.read('j006-up');assert.deepEqual(await d.status(),same);context.passed('UI-J006');
}
export async function checkDrag(context){
  const d=await open(context,8),{orig:t}=d;
  const p=cell(t,1,3);await d.show(p);
  const [a,b]=await state(context,p,p=>[3,0].map(i=>{
    const walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),n=walk.nextNode(),r=new Range();
    r.setStart(n,i);r.setEnd(n,i+1);const x=r.getBoundingClientRect();return {x:x.left+.3,y:x.top+x.height/2};
  }));
  const c=await d.point(cell(t,1,2),9);
  await d.down(a);await d.motion(b);
  const text=await d.read('j003-text');assert.ok(text.chars&&text.selected.length===0);
  await d.motion(c);const both=await d.read('j003-cross');
  assert.equal(await state(context,p,n=>getComputedStyle(n,'::selection').backgroundColor),'rgba(0, 0, 0, 0)');
  await d.motion(b);await d.release(b);
  const back=await d.read('j003-back');assert.equal(back.selected.length,0);assert.equal(back.chars,text.chars);
  assert.equal(back.bars.length,1);
  await d.choose(1,0);
  await d.down(a);await d.motion(c);await d.release(c);
  const grid=await d.read('j003-grid');assert.equal(grid.chars,'');assert.equal(grid.selected.length,2);assert.deepEqual(grid.bars,['表格快捷工具']);
  assert.equal(both.selected.length,2);assert.equal(await context.evaluate('!!document.querySelector("[data-word-cell-drag]")'),false);
  context.passed('UI-J003');
}
export async function checkClear(context){
  const d=await open(context,33),{orig:t}=d;
  const before=d.original;
  await d.selectCells(t,1,1,1,2,2);await d.read('j009-selected');
  const clean=await d.run('j009-clear',()=>d.key('Delete'));
  const expected=texts(t);expected[1][1]='';expected[1][2]='';
  assert.deepEqual(texts(clean),expected);
  for(const [i,r] of t.rows.entries())for(const [j,c] of r.cells.entries()){
    const after=member(clean,i,j);assert.deepEqual(after.shading,c.shading);assert.deepEqual(after.borders,c.borders);
  }
  assert.deepEqual(tables(await d.word()).slice(1).map(appearance),tables(before).slice(1).map(appearance));
  await d.reset(before);await d.choose(1,1);await d.right(cell(t,1,1));await d.click(quick('删除'));await context.shot('j009-menu');
  const del=await d.run('j009-delete',()=>d.click(item('删除行')),async after=>{
    assert.deepEqual(texts(after),texts(t).filter((_,i)=>i!==1));const focus=await d.read('j009-focus');assert.equal(focus.caret.id,input(after,1,1).id);
  });
  assert.deepEqual(tables(await d.word()).slice(1).map(appearance),tables(before).slice(1).map(appearance));
  await d.save('j009');context.passed('UI-J009');
}
export async function checkProtected(context){
  const d=await open(context,32,1),{orig:t}=d;
  const before=await d.word(),first=(await d.status()).cursor;
  await d.choose(3,3,4);await d.key('Tab');
  const appended=await context.until(async()=>{const a=await d.table();return a.rows.length===5&&a},'Desk tab');
  await d.landed(appended,4,0,0);
  await d.typing('新增');await context.until(async()=>texts(await d.table())[4][0]==='新增','direct');
  const last=await d.word();
  assert.deepEqual(texts(d.get(last)),[...texts(t),['新增','','','']]);assert.equal((await d.status()).cursor,first+2);
  await d.read('j007-new');await d.history('撤销');await d.history('撤销');
  await context.until(async()=>signature(await d.word())===signature(before),'restore original');
  await d.choose(3,3,4);await d.key('Tab',8);await d.landed(t,3,2);await d.read('j007-back');
  await d.history('重做');await d.history('重做');await context.until(async()=>signature(await d.word())===signature(last),'redo pair');
  await d.save('j007',4,0);context.passed('UI-J007');await d.edit();
  const change=async on=>{
    await d.choose(1,2);await d.click(tab('review'));await d.tool('修订');
    await context.until(async()=>!!(await d.word()).trackChanges===on,'track changes '+on);
  };
  await change(true);await d.selectCells(t,1,2,1,3,2);const status=await d.status();
  await d.key('Delete');await d.idle();const alert=await context.evaluate('document.body.innerText.includes("无法清空所选单元格")');
  await d.read('j010-blocked');assert.ok(alert);
  assert.deepEqual(await d.status(),status);assert.deepEqual(texts(await d.table()),texts(d.get(last)));
  await d.key('Escape');await change(false);
  await d.selectCells(t,1,2,1,3,2);
  const result=await d.run('j010-clear',()=>d.key('Delete'));
  const expected=texts(d.get(last));expected[1].splice(2,2,'','');assert.deepEqual(texts(result),expected);
  await d.save('j010',1,2);context.passed('UI-J010');
}
export async function checkScroll(context){
  const d=await open(context,10),{orig:t}=d;
  const base=await pages(context,d,'j013-initial',1);
  const row=base[0].rows.length-2,p=selectFor(t,row,0);
  await d.show(p);const start=await d.point(p,7,.55);
  const view=await state(context,sheet,e=>{const r=e.getBoundingClientRect();return {top:r.top+7,bottom:r.bottom-7,scroll:e.scrollTop}});
  const flow=()=>state(context,sheet,e=>{
    const nodes=[...e.querySelectorAll('[data-word-cell-selected]')];
    return {scroll:e.scrollTop,pages:[...new Set(nodes.map(c=>c.closest('[data-document-page]').dataset.documentPage))],
      ids:nodes.filter(c=>!c.closest('[data-word-repeated-header]')).map(c=>c.dataset.wordCell),tables:[...new Set(nodes.map(c=>c.closest('table').dataset.wordTable))]};
  });
  await d.down(start);
  const low={...start,y:view.bottom},high={...start,y:view.top};
  await d.motion(low);
  const seen=await context.until(async()=>{const f=await flow();return f.scroll>view.scroll+230 && f.pages.length>=2&&f},'cross-page scroll');
  await context.shot('j013-down');const peak=await flow();await d.motion(high);d.note('j013-peak',{seen,peak,view,high,after:await flow()});
  const reverse=await context.until(async()=>{const f=await flow();return f.scroll<peak.scroll-50&&f},'reverse scroll');
  await d.release(high);const stopped=await flow();await context.shot('j013-up');
  assert.equal((await flow()).scroll,stopped.scroll);d.note('j013-scroll',{start,view,seen,reverse,stopped});
  for(const f of [seen,reverse,stopped]){
    assert.deepEqual(f.tables,[t.id]);assert.ok(f.ids.includes(member(t,row,0).id));
    const rows=t.rows.map(r=>r.cells[0].id),i=rows.indexOf(f.ids[0]);assert.deepEqual(f.ids,rows.slice(i,i+f.ids.length));
  }
  context.passed('UI-J013');
}
export async function checkBands(context){
  const d=await open(context,10),{orig:t}=d;
  const second='[data-document-page="2"] '+tableFor(t);
  const p=second+' tr[data-word-repeated-header] [data-word-column="2"]';
  await d.show(p);const hit=await d.point(p);
  await d.motion(hit,0);await d.observe('.word-table-column-band:not([hidden])');
  const position=await d.point('.word-table-column-band:not([hidden])');
  await d.at({x:hit.x,y:position.y});
  const target=t.rows.map(r=>r.cells.find(c=>c.gridColumnIndex<=2&&c.gridColumnIndex+(c.colSpan||1)>2)?.id);
  for(const row of [1,118]){
    await d.show(cell(t,row,2));const mark=await d.read('j016-page-'+row);
    assert.deepEqual([...new Set(mark.selected)],target);assert.equal(mark.chars,'');
    const check=await context.evaluate('Array.from(document.querySelectorAll("[data-word-repeated-header]"),tr=>tr.querySelectorAll("[data-word-cell-selected]").length)');
    assert.ok(check.length>=1&&check.every(v=>v===1));d.note('j016-repeats',{check});
  }
  const body=d.original.blocks.find(p=>p.type==='paragraph'&&p.text);
  await d.clickGlyph(para(body),1);await d.idle();assert.deepEqual(await d.selected(),[]);context.passed('UI-J016');
}
export async function checkRepeat(context){
  const d=await open(context,10),{orig:t}=d;
  const p=cell(t,0,2).replace('.document-body ','.document-body [data-document-page="2"] ');
  await d.show(p);await d.clickGlyph(p,1);const selected=await d.read('j014-copy');
  assert.equal(selected.caret.id,input(t,0,2).id);
  assert.equal(await d.select(p,p,0,3),'测量值');
  await d.type('j014-write','校准值',0,2,'校准值');
  const view=async()=>{
    const a=await context.until(async()=>{
      const items=await context.evaluate('Array.from(document.querySelectorAll("table[data-word-table]"),t=>({value:t.rows[0].cells[2].textContent,first:t.rows[1].cells[0].textContent}))');
      return items.length>=3&&items.every(c=>c.value==='校准值')&&items;
    },'all repeated copies updated');
    d.note('j014-pages',{a});assert.ok(a.length>=3&&a.every(c=>c.value==='校准值'));assert.equal(a[0].first,'NB-001');
    assert.deepEqual(texts(await d.table()).slice(1),texts(t).slice(1));
  };
  await view();await d.save('j014');await view();context.passed('UI-J014');
}
export async function checkContext(context){
  const d=await open(context,32,1),{orig:t}=d;
  await d.selectCells(t,1,2,2,3,4);
  const first=await d.selected();await d.right(cell(t,2,3));
  await d.click(quick('插入'));await d.observe(item('右侧插入列'));
  await d.read('j008-menu');await d.key('Escape');assert.deepEqual(await d.selected(),first);
  await d.right(cell(t,3,0));await d.click(quick('插入'));
  const result=await d.run('j008',()=>d.click(item('右侧插入列')),async after=>{
    assert.deepEqual(texts(after),texts(t).map(([head,...rest])=>[head,'',...rest]));
    const state=await d.read('j008-focus');
    assert.equal(state.caret?.id,input(after,3,1).id);
  });
  await d.save('j008',3,1);context.passed('UI-J008');await d.edit();
  await d.selectCells(result,2,4,1,3,4);await d.observe(bar+' '+buttons('合并单元格'));
  await context.shot('j020-reverse');
  const merged=await d.run('j020-merge',()=>d.click(bar+' '+buttons('合并单元格')),async m=>{
    assert.equal(member(m,1,3).colSpan,2);assert.equal(member(m,1,3).verticalMerge,'restart');
    assert.equal(texts(m)[1][3],'High\nControls\nMedium\nField');
    const s=await d.read('j020-anchor');assert.ok(s.selected.includes(member(m,1,3).id)||s.caret?.id===input(m,1,3).id);
  });
  await d.choose(1,3);await d.selectTable();await d.tool('拆分单元格');await d.observe(splitSubmit);
  const split=await d.run('j020-split',()=>d.click(splitSubmit),async s=>{
    const now=await d.read('j020-split');assert.deepEqual(s.columnWidths,result.columnWidths);
    assert.equal(now.caret.id,input(s,1,3).id);assert.equal(now.caret.offset,0);
    assert.deepEqual(texts(s).slice(1,3).map(r=>r.slice(3)),[[texts(merged)[1][3],''],['','']]);
  });
  for(const [action,t]of [['撤销',merged],['撤销',result],['重做',merged],['重做',split]]){
    await d.history(action);await context.until(async()=>JSON.stringify(appearance(await d.table()))===JSON.stringify(appearance(t)),action+' structural');
  }
  await d.save('j020',1,3);context.passed('UI-J020');
}
export async function checkSparse(context){
  const d=await open(context,31),{orig:t}=d;
  const nested=member(t,3,1).blocks.find(p=>p.type==='table');
  await d.selectCells(t,0,0,1,1);await d.observe(bar+' '+buttons('合并单元格')+':disabled');
  assert.match(await context.evaluate(q(bar+' '+buttons('合并单元格'))+'.getAttribute("aria-description")'),/完整|缺/);
  await d.right(cell(t,1,1));const message=await context.evaluate(q('.menu-with-toolbar '+bar+' '+buttons('合并单元格')+':disabled')+'.getAttribute("aria-description")');
  d.note('j021-message',{message});assert.match(message,/缺失|完整/);await context.shot('j021-disabled');await d.key('Escape');
  await d.selectCells(t,0,1,1,1,4);await d.observe(bar+' '+buttons('合并单元格')+':enabled');
  await context.shot('j021-valid');assert.deepEqual(appearance(await d.table()),appearance(t));
  context.passed('UI-J021');await d.choose(1,0);
  const row=selectFor(t,1,0);
  const points=await state(context,row,td=>Array.from(td.closest('tr').cells,c=>{
    const r=c.getBoundingClientRect();return {x:r.x+r.width/2,y:r.y+r.height/2,cell:c.dataset.wordCell};
  }));
  d.note('j019-row',{points});assert.equal(points.length,4);
  for(const [i,{x,y,cell}] of points.entries()){
    await d.motion({x,y},0);const hit=await context.evaluate('document.elementFromPoint('+x+','+y+').closest("[data-word-cell]")?.dataset.wordCell');
    assert.equal(hit,i===0||i===3?undefined:cell);
  }
  await context.shot('j019-empty');
  const after=await d.command('j019','左侧插入列',1,0);
  assert.equal(after.columnWidths.length,5);assert.deepEqual(texts(after)[0],['Equipment','','Measured result','Clearance','Follow-up']);
  assert.equal(after.rows[1].gridBefore,1);assert.equal(after.rows[1].gridAfter,1);
  assert.deepEqual(appearance(after.rows[3].cells.flatMap(c=>c.blocks).find(p=>p.type==='table')),appearance(nested));
  await d.save('j019',1,0);context.passed('UI-J019');
}
async function resizeEdge(context,d,t,r,c,axis,delta,name,modifiers=0){
  const column=axis==='column',p=cell(t,r,c);
  await d.show(p);
  await d.motion(await d.point(p),0);
  const locate=()=>state(context,p,(node,column)=>{
    const b=node.closest('td,th').getBoundingClientRect();return {x:b.right-(column?1:3),y:b.bottom-(column?3:1)};
  },column);
  const point=await context.until(async()=>{
    await d.show(p);const a=await locate();await d.idle();const b=await locate();
    if(a.x!==b.x||a.y!==b.y)return;
    return await state(context,p,(node,pt)=>node.closest('td,th')?.contains(document.elementFromPoint(pt.x,pt.y)),b)&&b;
  },'settled cell intersection');
  const start={...point,modifiers},end={...start,x:start.x+(column?delta:8),y:start.y+(column?8:delta)};
  await d.motion(start,0);
  const edge=await state(context,sheet,e=>e.dataset.wordTableEdge);
  if(edge!==axis){
    const under=await context.evaluate('document.elementFromPoint('+start.x+','+start.y+')?.outerHTML.slice(0,500)');
    d.note('intersection-miss',{edge,start,under,actual:await locate()});await context.shot(name+'-miss');
  }
  assert.equal(edge,axis);
  await d.down(start);await d.motion(end);await d.observe('.word-column-guide');
  const tip=await state(context,'.word-column-guide',g=>({w:g.style.width,h:g.style.height,text:g.textContent}));
  assert.equal(column?tip.w:tip.h,'1px');assert.match(tip.text,/pt/);await context.shot(name+'-guide');
  const after=await d.run(name,()=>d.release(end));
  const expected=column?after.columnWidths[c]:after.rows[r].height;
  d.note(name+'-tip',{start,end,edge,tip,expected});assert.ok(number(expected,.13)(parseFloat(tip.text)));
  if(column)assert.deepEqual(after.rows.map(r=>r.height),t.rows.map(r=>r.height));
  else assert.deepEqual(after.columnWidths,t.columnWidths);
  return after;
}
export async function checkResize(context){
  const d=await open(context,32,1),{orig:t}=d;
  const col=await resizeEdge(context,d,t,1,2,'column',24,'j028-col');
  assert.ok(number(98)(col.columnWidths[2]));assert.ok(number(77)(col.columnWidths[3]));
  await d.reset(d.original);
  const row=await resizeEdge(context,d,t,1,2,'row',24,'j028-row');
  assert.ok(number(60)(row.rows[1].height));await d.save('j028',1,2);context.passed('UI-J028');await d.edit();
  const initial=await d.word();
  const width=()=>state(context,tableFor(row),t=>t.getBoundingClientRect().width);
  const before=await width(),inner=await resizeEdge(context,d,row,1,2,'column',24,'j029-inner');
  const regular=await width();assert.ok(number(before,1)(regular));
  assert.deepEqual(inner.columnWidths,col.columnWidths);await d.reset(initial);
  const wider=await resizeEdge(context,d,row,1,2,'column',24,'j029-grow',8),grown=await width();
  assert.ok(number(before+24,1)(grown));assert.deepEqual(wider.columnWidths.slice(0,2),row.columnWidths.slice(0,2));
  assert.equal(wider.columnWidths[2],inner.columnWidths[2]);assert.equal(wider.columnWidths[3],row.columnWidths[3]);
  d.note('j029-total',{before,regular,grown});await d.save('j029',1,2);context.passed('UI-J029');
}
const grip=kind=>'.word-table-handles:not([hidden]) [data-word-table-handle='+kind+']:not([hidden])';
const ghost='.word-table-drag-preview';
const bounds=(context,selector)=>state(context,selector,e=>{const r=e.getBoundingClientRect();return {w:r.width,h:r.height,x:r.x,y:r.y,hint:e.querySelector('.word-table-resize-value')?.textContent}});
async function handle(context,d,selector,kind='move'){
  await d.show(selector);await d.motion(await d.point(selector),0);
  await d.observe(grip(kind));return context.mousePoint(grip(kind));
}
export async function checkMinimum(context){
  const d=await open(context,32,1),{orig:t}=d;
  const p=cell(t,3,3),table=tableFor(t);
  for(const [tag,dx,dy]of [['small',-145,-145],['large',58,35]]){
    const start=await handle(context,d,p,'resize'),end={x:start.x+dx,y:start.y+dy};
    const before=await bounds(context,table);
    await d.down(start);await d.motion(end);await d.observe(ghost);
    const proposed=await bounds(context,ghost);await context.shot('j031-'+tag);
    if(tag==='small')assert.match(proposed.hint,/已达限值/);
    const changed=await d.run('j031-'+tag,()=>d.release(end));
    assert.ok(changed.columnWidths.every(w=>w>0));
    const actual=await bounds(context,table),placed=await handle(context,d,p,'resize');
    const hint=proposed.hint.match(/([\d.]+) × ([\d.]+) pt/);
    d.note('j031-'+tag+'-bounds',{before,proposed,actual,placed});
    assert.ok(number(actual.w,1.5)(proposed.w)&&number(actual.h,1.5)(proposed.h));
    assert.ok(number(actual.w*.75,1)(Number(hint[1]))&&number(actual.h*.75,1)(Number(hint[2])));
    assert.equal(actual.w>before.w,tag==='large');assert.ok(number(actual.x+actual.w,18)(placed.x));
  }
  await d.save('j031',3,3);context.passed('UI-J031');
}
export async function checkNested(context){
  const d=await open(context,31),{orig:t}=d;
  const owner=member(t,3,1),inner=owner.blocks.find(p=>p.type==='table');
  const p=cell(inner,1,1),external=cell(t,3,1);
  await d.clickGlyph(p,1);assert.equal((await d.cursor()).id,input(inner,1,1).id);
  const changed=await d.run('j018-type',()=>d.typing('点'));
  const child=member(changed,3,1).blocks.find(b=>b.type==='table');
  assert.equal(texts(child)[1][1],'3点 mm');
  const pos=await handle(context,d,p);await d.at(pos);
  const mark=await d.read('j018-inside');assert.deepEqual(mark.selected,child.rows.flatMap(r=>r.cells.map(c=>c.id)));
  await d.key('Escape');await d.read('j018-escape');
  if((await d.selected()).length>1)await d.key('Escape');
  if(!(await d.selected()).length)await d.key('Escape');
  const outer=await d.read('j018-outer');assert.deepEqual(outer.selected,[owner.id]);
  await d.clickGlyph(external,4);const outside=await handle(context,d,external);
  const next=await d.read('j018-return');assert.equal(next.selected.length,0);assert.equal(next.caret.id,owner.blocks[0].id);
  assert.ok(Math.abs(pos.x-outside.x)>30);
  await d.save('j018',3,1);context.passed('UI-J018');await d.edit();
  const start=await handle(context,d,p),dest=await d.point(external,15,.22);
  await d.down(start);await d.motion(dest);await d.observe('[data-word-table-drop=before]');
  await context.shot('j024-valid');const moved=await d.run('j024-move',()=>d.release(dest));
  assert.deepEqual(member(moved,3,1).blocks.map(b=>b.type),['table','paragraph','paragraph']);
  const before=await d.status(),again=await handle(context,d,p),invalid=await d.point(cell(t,3,2),25,.32);
  await d.down(again);await d.motion(dest);await d.motion(invalid);
  await d.observe(ghost+'[data-invalid]');assert.equal(await context.evaluate('!!document.querySelector("[data-word-table-drop]")'),false);
  await context.shot('j024-blocked');await d.key('Escape');await d.release(invalid);
  assert.deepEqual(await d.status(),before);assert.deepEqual(appearance(await d.table()),appearance(moved));
  await d.save('j024',3,0);context.passed('UI-J024');
}
export async function checkMove(context){
  const d=await open(context,32,1),{orig:t}=d;
  const start=await handle(context,d,cell(t,1,0)),baseline=await d.status();
  await d.at(start);const mark=await d.read('j025-whole');
  assert.equal(mark.selected.length,16);assert.deepEqual(await d.status(),baseline);
  const paragraph=d.original.blocks.find(p=>p.text?.startsWith('Maintenance schedule'));
  assert.ok(paragraph);
  const anchor=para(paragraph);
  const drag=async()=>{
    await d.choose(1,0);const from=await handle(context,d,cell(t,1,0));const to=await d.point(anchor,24,.21);
    d.note('j025-pointer',{from,to});await d.down(from);await d.motion(to);
    await d.observe(anchor+'[data-word-table-drop=before]');
    assert.equal(await context.evaluate('document.querySelectorAll("[data-word-table-drop]").length'),1);
    return to;
  };
  const cancel=await drag();await context.shot('j025-cancel');await d.key('Escape');await d.release(cancel);
  assert.deepEqual(await d.status(),baseline);
  const to=await drag();
  await d.run('j025-move',()=>d.release(to));
  const w=await d.word(),i=w.blocks.findIndex(p=>p.id===paragraph.id);
  assert.equal(w.blocks[i-1].id,t.id);assert.deepEqual(prose(w),prose(d.original));
  await d.save('j025');context.passed('UI-J025');
}

export async function checkPaint(context){
  const d=await open(context,113),t=d.orig;
  const edges=t=>[member(t,1,0).borders?.right,member(t,1,1).borders?.left];
  const off=()=>context.until(()=>context.evaluate('!document.querySelector("[data-word-table-border-hit],[data-word-table-border-tool],.word-table-border-preview,.word-table-border-format-preview")'),'clean pen');
  const tool=async name=>{await d.choose(1,0);await d.selectTable();await d.tool(name)};
  const stroke=async mode=>{
    const [a,b,c]=await state(context,cell(t,1,0),e=>{
      const r=e.closest('td').getBoundingClientRect();return [.14,.5,.8].map(f=>({x:r.right-1,y:r.top+r.height*f}));
    });
    await d.motion(a,0);await d.observe('.word-table-border-preview[data-word-table-border-preview="'+mode+'"] > span');
    await d.down(a);await d.motion(b);await d.motion(c);await context.shot('j035-'+mode+'-preview');
    const result=await d.run('j035-'+mode,async()=>{await d.release(c);await d.key('Escape');await off()});
    const values=edges(result);d.note('j035-edge',{a,b,c,values,old:edges(t)});
    assert.deepEqual(values[0],values[1]);assert.notDeepEqual(values,edges(t));
    assert.equal(values[0].style==='nil',mode==='erase');assert.deepEqual(texts(result),texts(t));
    assert.deepEqual(appearance(tables(await d.word())[2]),appearance(tables(d.original)[2]));
    await context.shot('j035-'+mode+'-after');
  };
  await tool('绘制边框');await stroke('draw');await tool('擦除边框');await stroke('erase');
  await d.save('j035',1,0);context.passed('UI-J035');await d.edit();
  await tool('绘制边框');const p=await d.point(selectFor(t,1,0),.999,.5);
  await d.motion(p,0);await d.observe('.word-table-border-preview');await d.tool('擦除边框');
  assert.equal(await context.evaluate('!!document.querySelector(".word-table-border-preview")'),false);
  await d.motion(p,0);await d.observe('.word-table-border-preview');await d.key('Escape');await off();
  await d.choose(1,0,2);await d.landed(t,1,0,2);await d.read('j036-caret');
  const result=await d.type('j036-text','a',1,0,'Opaen supply');
  const wider=await resizeEdge(context,d,result,1,0,'column',18,'j036-resize');
  assert.ok(wider.columnWidths[0]>result.columnWidths[0]);assert.deepEqual(edges(result),edges(wider));
  await d.save('j036',1,0);context.passed('UI-J036');
}

async function plusPoint(context,d,t,axis,r=0,c=0){
  const target=selectFor(t,r,c);await d.show(target);
  const positions=await state(context,target,e=>{
    const a=e.getBoundingClientRect(),b=e.closest('table').getBoundingClientRect();
    return {center:{x:a.left+a.width/2,y:a.top+a.height/2},row:{x:b.left-8,y:a.bottom-1},column:{x:a.right-1,y:b.top-8}};
  });
  await d.motion(positions.center,0);await d.motion(positions[axis],0);
  const selector='[data-word-table-insert="'+axis+'"]:not([hidden])';await d.observe(selector);
  await d.motion(await d.point(selector),0);
  const line=await d.point('.word-table-insert-guide:not([hidden])'),dir=axis==='row'?'y':'x';
  d.note('plus',{axis,positions,line});assert.ok(Math.abs(positions[axis][dir]-line[dir])<4);
  return selector;
}
export async function checkPlus(context){
  const d=await open(context,32,1);
  const off=()=>context.until(()=>context.evaluate('!document.querySelector("[data-word-table-insert]:not([hidden]),.word-table-insert-guide:not([hidden])")'),'no stale plus');
  let t=d.orig;
  for(const [axis,r,c,txt] of [['row',1,0,'行'],['column',0,1,'列']]){
    await plusPoint(context,d,t,axis);await d.key('Escape');await off();
    const sel=await plusPoint(context,d,t,axis);
    await context.shot('j026-'+axis+'-guide');
    const added=await d.run('j026-'+axis,()=>d.click(sel),async after=>{
      await off();const values=texts(after);assert.equal(values[r][c],'');
      if(r)values.splice(1,1);else values.forEach(row=>row.splice(1,1));assert.deepEqual(values,texts(t));
    });
    await d.choose(r,c,0);t=await d.type('j026-input-'+axis,txt,r,c,txt);
    assert.equal(added.rows.length,5);
  }
  await d.save('j026');context.passed('UI-J026');
}

export async function checkSplit(context){
  const d=await open(context,32),t=d.orig;
  const parts=async(tag)=>{
    const curr=await d.table();
    const blocks=member(curr,1,1).blocks;
    const view=()=>context.evaluate('Array.from(document.querySelectorAll('+JSON.stringify('.document-body '+selectFor(curr,1,1))+'),e=>({part:e.closest("tr").dataset.wordRowFragment,page:e.closest("[data-document-page]").dataset.documentPage,paras:Array.from(e.querySelectorAll("p[data-paragraph]"),p=>({id:p.dataset.paragraph,text:p.textContent}))}))');
    const cells=await context.until(async()=>{const v=await view();return v.flatMap(c=>c.paras).map(p=>p.text).join('')===blocks.map(p=>p.text).join('')&&v},'page text reflects redo');
    d.note(tag,{cells});assert.ok(cells.length>=2);assert.equal(cells[0].part,'start');assert.equal(cells[1].part,'continuation');
    assert.notEqual(cells[0].page,cells[1].page);
    assert.deepEqual(cells.flatMap(c=>c.paras).filter(p=>p.text).map(p=>p.text),blocks.map(p=>p.text));
    return cells;
  };
  const p=cell(t,1,1);
  for(const [i,tag] of ['上段甲','上段乙'].entries()){
    await d.clickGlyph(p,0);
    await d.run('j015-enter-'+i,()=>d.key('Enter'));
    const curr=await d.table();await d.choose(1,1,0);
    const result=await d.run('j015-text-'+i,()=>d.typing(tag));
    assert.equal(input(result,1,1).text,tag);assert.equal(member(curr,1,1).blocks.length,13+i);
  }
  for(const [index,tag] of ['前','后'].entries()){
    const cells=await parts('j015-boundary-'+index),target=cells[index].paras.at(index?0:-1);
    const offset=index?0:target.text.length;
    const chosen=para(target);await d.clickGlyph(chosen,offset);
    const caret=await d.read('j015-at-'+index);assert.equal(caret.caret.id,target.id);assert.equal(caret.caret.offset,offset);
    const after=await d.run('j015-insert-'+index,()=>d.typing(tag));
    assert.equal(member(after,1,1).blocks.find(p=>p.id===target.id).text,target.text.slice(0,offset)+tag+target.text.slice(offset));
    await d.history('撤销');await d.idle();await d.clickGlyph(chosen,offset);assert.equal((await d.cursor()).id,target.id);
    await d.history('重做');await d.idle();
  }
  await parts('j015-complete');await d.save('j015',1,1);
  await parts('j015-reopened');context.passed('UI-J015');
}

export async function checkMany(context){
  const d=await open(context,45,122),t=d.orig,first=tables(d.original)[0];
  assert.match(texts(first)[1][0],/^RG-001/);assert.match(texts(t)[1][0],/^RG-123/);
  const pics=()=>context.evaluate('Array.from(document.querySelectorAll(".document-body [data-word-picture]"),p=>[p.dataset.wordPicture,p.closest("[data-paragraph]")?.dataset.paragraph,p.closest("[data-document-page]")?.dataset.documentPage])');
  const go=async(t,name)=>{
    const target=cell(t,1,1);await d.show(target);await d.idle();await d.clickGlyph(target,3);await d.read(name+'-click');await d.landed(t,1,1,3);
    await d.read(name);return pics();
  };
  await d.click(tab('view'));await d.click(ribbon+buttons('导航窗格'));await d.observe('.word-heading-tree');await go(first,'j017-first');const images=await go(t,'j017-last');assert.ok(images.length);
  const changed=await d.run('j017-write',()=>d.typing('A'));
  assert.equal(texts(changed)[1][1],'RecAeiving witness');
  await d.click(tab('view'));await d.click(ribbon+buttons('导航窗格'));await context.until(()=>context.evaluate('!document.querySelector(".word-heading-tree")?.offsetWidth'),'navigation collapsed');await go(first,'j017-collapsed');
  const back=await go(t,'j017-back');
  d.note('j017-images',{images,back});assert.deepEqual(images,back);
  const unchanged=w=>assert.deepEqual(tables(w).slice(0,122).map(appearance),tables(d.original).slice(0,122).map(appearance));
  await d.history('撤销');await d.idle();assert.deepEqual(texts(await d.table()),texts(t));unchanged(await d.word());
  await d.history('重做');await d.idle();assert.deepEqual(texts(await d.table()),texts(changed));unchanged(await d.word());
  await d.save('j017',1,1);assert.deepEqual(await pics(),images);context.passed('UI-J017');
}

export async function checkSole(context){
  const d=await open(context,133);
  const choose=async(i,offset)=>d.clickGlyph(para((await d.word()).blocks[i]),offset);
  await d.click(para(d.original.blocks[0]));await d.run('j022-before',()=>d.typing('首段'));
  await choose(0,2);await d.run('j022-split',()=>d.key('Enter'));
  await d.click(para((await d.word()).blocks[1]));await d.run('j022-after',()=>d.typing('尾段'));
  const paragraphs=['首段','尾段'];assert.deepEqual(prose(await d.word()),paragraphs);
  for(const [direction,label,n] of [['ArrowRight','行',1],['ArrowDown','列',2]]){
    const id='j022-'+n;
    await choose(0,2);await d.click(tab('insert'));await d.tool('表格');await d.observe('.word-table-picker');
    await d.key(direction);await context.shot(id+'-picker');
    const table=await d.run(id+'-insert',()=>d.key('Enter'));
    assert.equal(table.rows.length,n);assert.equal(table.columnWidths.length,3-n);
    assert.equal((await d.word()).blocks[1].id,table.id);
    await d.choose(0,0,0);const t=await d.run(id+'-enter',()=>d.typing(label));
    assert.equal(texts(t)[0][0],label);
    await d.choose(0,0);await d.right(cell(t,0,0));await d.click(quick('删除'));await context.shot(id+'-delete');
    await d.run(id+'-delete',()=>d.click(item('删除'+label)),async(table,result,w)=>{
      assert.equal(table,undefined);assert.deepEqual(prose(w),paragraphs);assert.ok(w.blocks.some(p=>p.id===result.cursor?.id));
      await d.read(id+'-removed');
    });
    const before=await d.word(),cursor=await d.cursor();assert.ok(before.blocks.some(p=>p.id===cursor?.id));
    await d.run(id+'-type',()=>d.typing('字'));assert.ok(prose(await d.word()).some(p=>p.includes('字')));
    await d.reset(before);await d.save(id);if(n===1)await d.edit();
  }
  context.passed('UI-J022');
}

export async function checkMergedPlus(context){
  const d=await open(context,10),t=d.orig;
  const row=await plusPoint(context,d,t,'row',1,0);await context.shot('j027-ok');await d.key('Escape');
  const spot=await state(context,selectFor(t,2,0),n=>({x:n.closest('table').getBoundingClientRect().left-8,y:n.getBoundingClientRect().bottom-1}));
  await d.motion(await d.point(selectFor(t,2,0)),0);await d.motion(spot,0);
  assert.equal(await context.evaluate('!!'+q(row)),false);await context.shot('j027-merged');
  const p=await d.choose(4,2);await d.right(p);await d.click(quick('插入'));await context.shot('j027-right');
  const after=await d.run('j027-insert',()=>d.click(item('右侧插入列')));
  assert.equal(member(after,4,2).colSpan,2);assert.equal(member(after,4,3).gridColumnIndex,4);
  assert.ok(texts(after).every((row,i)=>row.at(-1)===''&&row.slice(0,-1).join()===texts(t)[i].join()));
  await d.save('j027',4,2);context.passed('UI-J027');
}

export async function checkDimensions(context){
  const d=await open(context,8),t=d.orig;
  const {page,value}=properties(context,d);
  const sizes=async name=>{
    const state=await context.evaluate('({height:'+q(cmSelector('行高'))+'.value,width:'+q(cmSelector('列宽'))+'.value,merge:'+q(action('合并单元格'))+'?.disabled,direction:'+q(ribbon+'[aria-label="单元格文字方向"]')+'?.disabled,repeat:'+q(action('重复标题行'))+'?.disabled})');
    d.note(name,state);await d.read(name);return state;
  };
  await d.choose(8,0,6);await d.selectTable();const a=await sizes('b033-last');
  await d.drag(8,0,8,1,2);const b=await sizes('b033-two');
  await d.choose(8,0,6);await d.selectTable();const c=await sizes('b033-back');
  assert.deepEqual(a,c);assert.equal(b.merge,false);
  if(a.merge&&a.repeat&&a.direction&&a.width==='4.32'&&a.height==='1.04')context.passed('UI-B033');
  await d.choose(8,1,1);await d.selectTable();const base=await sizes('b044-single');
  await d.right(cell(t,8,1));await d.click(item('表格属性'));await page('列');
  assert.equal(await value('columnUnit'),'cm');assert.equal(await value('column'),base.width);
  await context.shot('b044-column');await d.cancel();
  await d.selectCells(t,8,1,8,2,2);await d.right(cell(t,8,1));await d.click(item('表格属性'));await page('列');
  const scope=await context.evaluate(q(d.modal)+'.innerText');d.note('b044-scope',{scope});
  assert.match(scope,/选区第 2–3 列/);await d.fill('column','3.6');await context.shot('b044-range');
  const after=await d.run('b044-width',()=>d.submit());
  const idx=after.columnWidths.findIndex(v=>Math.abs(v*2.54/72-3.6)<.01);
  assert.ok(idx===1||idx===2);assert.deepEqual(texts(after),texts(t));
  await d.choose(8,idx);await d.selectTable();assert.equal((await sizes('b044-updated')).width,'3.6');
  await d.save('b044',8,idx);context.passed('UI-B044');
}

export async function checkFormat(context){
  const d=await open(context,8),t=d.orig;
  const root='.menu-with-toolbar .word-selection-toolbar[aria-label="选区格式栏"] ';
  const select=async(c,tag)=>{
    const p=cell(t,8,c),value=input(t,8,c).text;
    await d.choose(8,c,1);await d.click(tab('home'));await d.show(p);
    assert.equal(await d.select(p,p,0,value.length),value);
    await d.show(p);const mid=await context.evaluate('(()=>{const r=getSelection().getRangeAt(0).getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2}})()');
    await d.pointer('mousePressed',mid,'right',2);await d.pointer('mouseReleased',mid,'right');await d.idle();
    await d.read(tag);await d.observe(root+'input[aria-label=字体]');
    const read=()=>context.evaluate('['+JSON.stringify(root)+','+JSON.stringify(ribbon)+'].map(base=>({family:document.querySelector(base+"input[aria-label=字体]")?.value,size:document.querySelector(base+"input[aria-label=字号]")?.title,marks:["加粗","斜体","下划线"].map(k=>document.querySelector(base+"button[aria-label="+k+"]")?.getAttribute("aria-pressed")==="true")}))');
    const pair=await read();d.note(tag+'-formats',{pair});return pair;
  };
  let f=await select(0,'b022-start');
  for(const [cmd,query,value] of [['字体','筛选字体','Georgia'],['字号','输入字号','14']]){
    await d.click(root+'input[aria-label="'+cmd+'"]');
    const field='input[aria-label="'+query+'"]';await d.observe(field);await context.evaluate(q(field)+'.select()');await d.typing(value);
    await d.idle();await context.shot('b022-'+value);
    const updated=await d.run('b022-'+value,()=>d.key('Enter'));
    const run=input(updated,8,0).runs.find(r=>r.text);d.note('b022-run',{run});
    if(cmd==='字体')assert.equal(run.fontFamily,'Georgia');else assert.equal(run.fontSize,14);
    assert.deepEqual(updated.rows[8].cells.slice(1).map(c=>appearance(c.blocks[0])),t.rows[8].cells.slice(1).map(c=>appearance(c.blocks[0])));
    f=await select(0,'b022-check-'+value);assert.deepEqual(f[0],f[1]);assert.equal(f[0].family,'Georgia');
  }
  assert.match(f[0].size,/14/);await d.key('Escape');await d.save('b022',8,0);context.passed('UI-B022');await d.edit();
  const expected=[false,false,false];await select(1,'b025-start');
  for(const [i,n] of [0,1,2,1].entries()){
    const label=['加粗','斜体','下划线'][n];expected[n]=!expected[n];
    const after=await d.run('b025-action-'+i,()=>d.click(root+buttons(label)));
    const run=input(after,8,1).runs.find(r=>r.text);d.note('b025-run',{run});
    assert.deepEqual([!!run.bold,!!run.italic,!!run.underline],expected);
    for(const pair of await select(1,'b025-check-'+i))assert.deepEqual(pair.marks,expected);
  }
  await d.key('Escape');await d.save('b025',8,1);context.passed('UI-B025');
}

export async function checkTall(context){
  const d=await open(context,31,1),t=d.orig;
  const measure=async(t,r)=>{await d.show(cell(t,r,0));return state(context,cell(t,r,0),p=>{
    const row=p.closest('tr'),cell=p.closest('td'),box=p.closest('.word-exact-cell')||cell,style=getComputedStyle(box);
    return {h:row.getBoundingClientRect().height,text:p.getBoundingClientRect().height,overflow:style.overflow,clip:box.scrollHeight,box:box.clientHeight};
  })};
  const fixed=await resizeEdge(context,d,t,1,0,'row',18,'j030-fixed');
  const min=await resizeEdge(context,d,fixed,2,0,'row',16,'j030-min');
  const check=t=>assert.deepEqual(t.rows.slice(1,3).map(r=>r.heightRule),['exact','at-least']);
  check(min);
  const text='长行内容和测量过程。'.repeat(8);
  for(const r of [1,2]){
    const before=await measure(min,r);await d.choose(r,0);
    const result=await d.run('j030-extend-'+r,()=>d.typing(text));check(result);
    const after=await measure(result,r);d.note('j030-geometry-'+r,{before,after});await context.shot('j030-extended-'+r);
    if(r===1){assert.ok(Math.abs(before.h-after.h)<1);assert.equal(after.overflow,'clip');assert.ok(after.clip>after.box)}
    else assert.ok(after.h>before.h+8);
  }
  const re=await d.save('j030',1,0);check(re);
  for(const r of [1,2])assert.equal(texts(re)[r][0],texts(t)[r][0].slice(0,1)+text+texts(t)[r][0].slice(1));
  context.passed('UI-J030');
}

export async function checkCopy(context){
  const d=await open(context,32,1),t=d.orig;
  const band=axis=>'.word-table-handles:not([hidden]) .word-table-'+axis+'-band:not([hidden])';
  const step=async(axis,mode,source,dest)=>{
    const row=axis==='row',selector=cell(t,row?source:0,0);
    await d.show(selector);await d.motion(await d.point(selector),0);await d.observe(band(axis));
    const anchor=await d.point(band(axis));
    const edge=async(i,k)=>{const p=await d.point(selectFor(t,row?i:0,row?0:i),k,k);return row?{x:anchor.x,y:p.y}:{x:p.x,y:anchor.y}};
    const a=await edge(source,.25),b=await edge(dest,.75);
    await d.at(a);assert.equal((await d.selected()).length,4);
    const modifiers=row?0:(process.platform==='darwin'?1:2);
    await d.down({...a,modifiers});await d.motion({...b,modifiers});
    const target='.word-table-band-drop';await d.observe(target);
    const preview=await state(context,target,n=>({mode:n.dataset.wordBandAction,text:n.textContent}));
    d.note('j034-'+axis+'-preview',{a,b,modifiers,preview});assert.equal(preview.mode,mode);
    await context.shot('j034-'+mode);return d.run('j034-'+mode,()=>d.release({...b,modifiers}));
  };
  const row=await step('row','move',1,3);assert.deepEqual(texts(row),[0,2,3,1].map(i=>texts(t)[i]));
  await d.reset(d.original);await d.idle();
  const col=await step('column','copy',1,2);
  assert.deepEqual(texts(col),texts(t).map(r=>[r[0],r[1],r[2],r[1],r[3]]));
  await d.save('j034',1,3);context.passed('UI-J034');
}

export async function checkRuler(context){
  const d=await open(context,32,1);
  const marker='.word-ruler [data-word-ruler-table-edge=column][data-word-ruler-table-index="0"]';
  const point=async()=>{await d.choose(1,0);await d.observe(marker);await d.idle();return context.mousePoint(marker)};
  await d.click(tab('view'));await d.click(ribbon+buttons('标尺'));
  for(const percent of [80,150]){
    let original=await d.table();const z=percent/100;
    await context.valueOf('.word-zoom-controls input[data-zoom]',percent+'%');
    await context.until(()=>state(context,cell(original,1,0),(p,z)=>+p.closest('.office-page').style.getPropertyValue('--word-page-zoom')===z,z),'actual scale');
    const from=await point(),to={...from,x:from.x+24*z};
    await d.down(from);await d.motion(to);await d.observe('.word-column-guide .word-table-resize-value');
    const size=await context.evaluate(q('.word-column-guide .word-table-resize-value')+'.textContent');
    await context.shot('j032-drag-'+percent);
    const first=await d.run('j032-ruler-'+percent,()=>d.release(to));
    d.note('j032-zoom',{percent,size,from,to,original:original.columnWidths,next:first.columnWidths});
    assert.ok(number(first.columnWidths[0],.2)(parseFloat(size)));assert.ok(number(18,.25)(first.columnWidths[0]-original.columnWidths[0]));
    await point();await context.evaluate(q(marker)+'.focus()');
    const fine=await d.run('j032-key-'+percent,()=>d.key('ArrowRight'));
    assert.ok(number(1)(fine.columnWidths[0]-first.columnWidths[0]));
    await point();const rendered=await state(context,cell(fine,1,0),p=>{
      const b=p.closest('td').getBoundingClientRect(),page=p.closest('.office-page');
      return {x:b.right,width:b.width*page.offsetWidth*.75/page.getBoundingClientRect().width};
    });
    const mark=await context.mousePoint(marker);d.note('j032-render',{percent,rendered,mark});
    assert.ok(number(fine.columnWidths[0],1)(rendered.width));assert.ok(Math.abs(mark.x-rendered.x)<3);
    await context.shot('j032-key-'+percent);
  }
  await d.clickGlyph(para(d.original.blocks.find(p=>p.type==='paragraph'&&p.text)),1);await d.idle();
  assert.equal(await context.evaluate('!!'+q(marker)+'?.offsetWidth'),false);
  await d.save('j032',1,0);context.passed('UI-J032');
}

export async function checkFloat(context){
  const d=await open(context,107),t=d.orig;
  const geometry=async(selector)=>state(context,selector,(e,id)=>{
    const table=document.querySelector(id),page=table.closest('.office-page'),b=page.getBoundingClientRect(),r=e.getBoundingClientRect();
    const s=.75*page.offsetWidth/b.width;
    const prose=Array.from(page.querySelectorAll('p[data-paragraph]')).filter(p=>!p.closest('table'));
    const overlap=prose.flatMap(p=>{
      const range=new Range(),walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),rects=[];
      while(walker.nextNode()){range.selectNodeContents(walker.currentNode);rects.push(...range.getClientRects())}
      return rects.filter(c=>Math.min(r.right,c.right)-Math.max(r.left,c.left)>2&&Math.min(r.bottom,c.bottom)-Math.max(r.top,c.top)>2)
        .map(c=>[p.dataset.paragraph,c.x,c.y]);
    });
    return {x:(r.left-b.left)*s,y:(r.top-b.top)*s,page:page.dataset.documentPage,anchor:table.dataset.wordFloatingAnchor,wrap:table.dataset.wordWrap,prose:prose.map(p=>p.dataset.paragraph),overlap};
  },tableFor(t));
  const a=await handle(context,d,cell(t,0,0)),b={x:a.x+38,y:a.y+34},base=await geometry(tableFor(t));
  await d.down(a);await d.motion(b);await d.observe(ghost+'[data-word-floating-table-drop]:not([data-invalid])');
  const preview=await geometry(ghost);await context.shot('j037-ghost');
  const after=await d.run('j037-move',()=>d.release(b));assert.ok(after.floatingPosition);
  const validate=async name=>{
    const curr=await geometry(tableFor(t));d.note(name,{a,b,base,preview,curr});
    assert.equal(curr.anchor,base.anchor);assert.equal(curr.page,base.page);assert.equal(curr.wrap,'square');
    assert.ok(number(preview.x,.8)(curr.x)&&number(preview.y,.8)(curr.y));
    assert.deepEqual(curr.prose,base.prose);assert.deepEqual(curr.overlap,[]);assert.deepEqual(prose(await d.word()),prose(d.original));
  };
  await context.shot('j037-wrap');await validate('j037-placed');
  await d.choose(1,0,3);const changed=await d.type('j037-type','2',1,0,'4.72 m');
  assert.deepEqual(changed.floatingPosition,after.floatingPosition);
  await validate('j037-edit');await d.save('j037',1,0);await validate('j037-reopen-check');context.passed('UI-J037');
}

export async function checkGuides(context){
  const d=await open(context,10),t=d.orig;
  await context.valueOf('.word-zoom-controls input[data-zoom]','48%');
  await context.until(()=>context.evaluate('document.querySelector(".word-zoom-controls input[data-zoom]").value==="48%"'),'48%');
  await context.evaluate(q(sheet)+'.scrollTop=0');await d.idle();
  const cells=async()=>context.evaluate('Array.from(document.querySelectorAll('+JSON.stringify('.document-body '+tableFor(t))+'),t=>t.rows[1].cells[0].getBoundingClientRect().width)');
  const base=await cells();
  const lines='.word-column-guide[data-word-table-guide-page]:not([hidden])';
  for(const cancel of [true,false]){
    const a=await state(context,selectFor(t,2,0),n=>{const b=n.getBoundingClientRect();return {x:b.right-.5,y:b.top+b.height/2}});
    const b={x:a.x+13,y:a.y+4};
    await d.motion(a,0);await d.down(a);await d.motion(b);
    const seen=await context.until(async()=>{
      const list=await context.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(lines)+'),n=>{const page=n.dataset.wordTableGuidePage,r=n.getBoundingClientRect(),t=document.querySelector("[data-document-page=\\\""+page+"\\\"] table[data-word-table]").getBoundingClientRect();return {page,x:r.x,start:r.top,end:r.bottom,top:t.top,bottom:t.bottom}})');
      return list.length>=2&&list;
    },'two simultaneous references');
    d.note('j033-ref',{cancel,seen});await context.shot('j033-guides-'+cancel);
    assert.ok(seen.every(l=>Math.abs(seen[0].x-l.x)<1&&l.start>=l.top-1&&l.end<=l.bottom+1));
    if(cancel){
      await d.key('Escape');await d.release(b);
      assert.equal(await context.evaluate('!!'+q(lines)),false);
      assert.deepEqual(await cells(),base);assert.deepEqual((await d.table()).columnWidths,t.columnWidths);
    }else{
      const after=await d.run('j033-resize',()=>d.release(b));assert.ok(after.columnWidths[0]>t.columnWidths[0]);
      const widths=await cells();d.note('j033-widths',{base,widths});assert.ok(widths.length>=2&&widths.every(v=>Math.abs(v-widths[0])<1&&v>base[0]+5));
    }
  }
  await d.save('j033');context.passed('UI-J033');
}

export async function checkPopover(context){
  const d=await open(context,10),t=d.orig;
  await context.resize(1060,760);
  await context.valueOf('.word-zoom-controls input[data-zoom]','132%');
  const last=selectFor(t,118,3);
  await d.show(last);
  await state(context,last,n=>{
    const pane=n.closest('.document-body');
    pane.scrollLeft=0;
    // Place the actual pointer 45 px from the viewport edge, independent of row height.
    const cell=n.getBoundingClientRect();
    pane.scrollTop+=cell.top+.6*cell.height-pane.getBoundingClientRect().bottom+45;
  });
  await d.idle();
  const a=await d.point(selectFor(t,117,3),.92,.6),b=await d.point(last,.92,.6);
  const margin=await state(context,last,(n,p)=>{
    const box=n.closest('.document-body').getBoundingClientRect();return {right:box.right-p.x,bottom:box.bottom-p.y};
  },b);
  d.note('j011-distance',{a,b,margin});
  assert.ok(margin.right>=0&&margin.right<120&&margin.bottom>=0&&margin.bottom<65);
  await d.down(a);await d.motion(b);await d.release(b);await d.read('j011-selected');assert.equal((await d.selected()).length,2);await d.observe(bar);
  const view=selector=>state(context,selector,e=>{const r=e.getBoundingClientRect();return {x:r.x,y:r.y,right:r.right,bottom:r.bottom,w:innerWidth,h:innerHeight}});
  const floating=await view(bar);
  await d.click(bar+' '+buttons('表格边框'));const frame='.word-table-border-panel';
  await d.observe(frame);const panel=await view(frame);
  await d.motion(await d.point(frame+' '+buttons('右边框')),0);await d.observe('.word-table-border-format-preview');
  d.note('j011-popover',{floating,panel});await context.shot('j011-preview');
  for(const r of [floating,panel])assert.ok(r.x>=0&&r.y>=0&&r.right<=r.w+1&&r.bottom<=r.h+1);
  await d.key('Escape');assert.equal(await context.evaluate('!!document.querySelector(".word-table-border-panel,.word-table-border-format-preview")'),false);
  await d.read('j011-closed');await d.key('Escape');await d.choose(118,3,2);await d.landed(t,118,3,2);
  assert.equal((await d.selected()).length,0);assert.equal(await context.evaluate('!!'+q(bar)),false);
  assert.deepEqual(appearance(t),appearance(await d.table()));await context.shot('j011-return');context.passed('UI-J011');
}


export async function checkPaste(context){
  const d=await open(context,31),t=d.orig;
  const [a,b]=d.original.blocks,tail=a.text.slice(-8),head=b.text.slice(0,13);
  const styles=p=>p.runs.flatMap(r=>r.text.split('').map(()=>[r.fontFamily,r.fontSize,!!r.bold,!!r.italic]));
  const left=styles(a).slice(-8),right=styles(b).slice(0,13);assert.notDeepEqual(left[0],right[0]);
  await d.clickGlyph(para(a),a.text.length-8);await d.click(tab('home'));
  await d.select(para(a),para(b),a.text.length-8,13);await d.read('j012-source');
  await d.click(ribbon+buttons('复制'));const data=await context.until(async()=>{
    const x=await d.clip.read();return x['text/html']&&x;
  },'in-memory rich clipboard');
  assert.equal(data['text/plain'].replaceAll('\r\n','\n'),tail+'\n'+head);
  await d.choose(3,0,5);await d.click(tab('home'));await d.click(ribbon+'.word-paste-split '+buttons('粘贴选项'));
  const target='.overlay-layer [role=menuitem][aria-label="保留源格式"]:enabled';
  await d.observe(target);await context.shot('j012-paste');
  const check=(table)=>{
    const [one,two]=member(table,3,0).blocks;
    d.note('j012-style',{left,right,actual:[styles(one),styles(two)]});
    assert.deepEqual([one.text,two.text],['Drain'+tail,head+' assembly']);
    assert.deepEqual(styles(one).slice(-8),left);assert.deepEqual(styles(two).slice(0,13),right);
    assert.deepEqual(appearance(member(table,3,1).blocks[1]),appearance(member(t,3,1).blocks[1]));
  };
  await d.run('j012-commit',()=>d.click(target),async(table,result)=>{
    check(table);const p=member(table,3,0).blocks[1];assert.equal(result.cursor?.id,p.id);assert.equal(result.cursor.offset,13);
    await d.read('j012-caret');
  });
  check(await d.save('j012',3,0));context.passed('UI-J012');
}

export async function checkScope(context){
  const d=await open(context,10),t=d.orig,anchor=para(d.original.blocks[0]);
  const selector='[data-document-page="2"] '+tableFor(t)+' tr:first-child [data-word-cell]';
  const start=await handle(context,d,selector);
  await d.down(start);await d.show(anchor);const to=await d.point(anchor,.5,.23);await d.motion(to);
  await d.observe(anchor+'[data-word-table-drop=before]');await context.shot('j023-valid');
  const result=await d.run('j023-move',()=>d.release(to));
  assert.deepEqual(appearance(result),appearance(t));assert.equal((await d.word()).blocks[0].id,t.id);
  d.note('j023-moved',{selector,start,to,rows:result.rows.length});
  await d.save('j023');context.passed('UI-J023');
}

export async function checkScopeBlocked(context){
  const d=await open(context,9),body=d.original.blocks.find(p=>p.text==='横向设备台账');
  const same=para(body),other=para(d.original.blocks[0]);
  await d.clickGlyph(same,body.text.length);await d.click(tab('insert'));await d.tool('表格');
  await d.observe('.word-table-picker');await d.key('ArrowRight');
  const inserted=await d.run('j023-insert',()=>d.key('Enter'));
  assert.equal(inserted.columnWidths.length,2);
  const before=await d.word(),baseline=await d.status();
  const start=await handle(context,d,cell(inserted,0,0));await d.down(start);await d.show(same);
  await d.motion(await d.point(same,.5,.18));await d.observe(same+'[data-word-table-drop]');
  await d.show(other);const target=await d.point(other,.5,.7);await d.motion(target);await d.observe(ghost+'[data-invalid]');
  assert.equal(await context.evaluate('!!document.querySelector("[data-word-table-drop]")'),false);
  await context.shot('j023-invalid');await d.release(target);assert.deepEqual(await d.status(),baseline);
  assert.equal(signature(await d.word()),signature(before));await d.save('j023-blocked');context.passed('UI-J023');
}
