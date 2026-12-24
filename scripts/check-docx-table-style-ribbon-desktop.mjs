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
import { buildId } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,statSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {tableSurfaceDriver,hover,buttons,ribbon,tab,item,tables,cell,grid,q} from './check-docx-table-surface-desktop.mjs';
import {chooseWorkbenchTheme} from './check-docx-visual-desktop.mjs';
export const fixtures=['docx-01-operations-handbook.docx'];
const name=fixtures[0],table=w=>tables(w)[0],at=(w,r,c)=>table(w).rows[r].cells[c];
const direct=(w,r,c)=>at(w,r,c).directCellProperties??{};
const build=buildId;
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const digest=v=>sha(JSON.stringify(v));
const clean=v=>JSON.parse(JSON.stringify(v));
const modal='dialog.word-settings[open] ';
const btn=label=>ribbon+buttons(label)+':enabled';
const pal='.word-font-palette[role=dialog] ';
const list='.word-table-presets ';
const snapshot=w=>{
  const t=table(w);
  return clean({id:t.styleId,look:t.look,borders:t.borders,columns:t.columnWidths,grid:grid(w),
    rows:t.rows.map(row=>row.cells.map(c=>[c.gridColumnIndex,c.colSpan,c.verticalMerge,c.shading,c.borders,c.directCellProperties,
      c.blocks.map(p=>p.runs.map(r=>[r.text,r.color,r.bold,r.highlight]))]))});
};
const geom=w=>table(w).rows.map(r=>r.cells.map(c=>[c.colSpan,c.verticalMerge,c.gridColumnIndex]));
async function fixture(context,key){
  const file=join(context.project,name),source=join(context.mediaFixture,'__echoink_document_fixtures__','docx',name);
  const originalHash=sha(readFileSync(source));
  assert.notEqual(statSync(file).ino,statSync(source).ino);assert.equal(sha(readFileSync(file)),originalHash);
  const report={name,source:originalHash,build:build(),steps:[]};
  const d=await tableSurfaceDriver(context);
  const {until,evaluate,shot,reopenSavedOffice,activeDocument,saveDocument,passed}=context;
  const {click,idle,pointer,choose,word,status}=d;
  const note=(step,data={})=>{
    console.log(step,JSON.stringify(data).slice(0,210));
    report.steps.push({step,...data});d.record(key,null,report);
  };
  const chooseStyle=async(r,c)=>{await choose(r,c);await click(tab('table-style'));await idle()};
  const active=(r,c)=>cell(d.original,r,c);
  const selected=()=>evaluate('Array.from(document.querySelectorAll("[data-word-cell-selected]"),td=>td.textContent)');
  const drag=async(r,c,y,x,count)=>{
    const w=await word(),a=cell(w,r,c),b=cell(w,y,x);
    await evaluate(q(a)+'.scrollIntoView({block:"center",behavior:"instant"})');await idle();
    const [first,last]=await evaluate('['+q(a)+','+q(b)+'].map((p,i)=>{const r=p.closest("td,th").getBoundingClientRect();return {x:r.x+(i?r.width*.68:7),y:r.y+Math.min(11,r.height/2)}})');
    await pointer('mousePressed',first,'left',1);await pointer('mouseMoved',last,'left',1);await pointer('mouseReleased',last);await idle();
    const marks=await selected();note('select',{r,c,y,x,first,last,marks});
    assert.equal(marks.length,count);await click(tab('table-style'));assert.deepEqual(await selected(),marks);
  };
  const display=async(r,c)=>evaluate('('+function(p){
    const td=p.closest('td,th'),s=getComputedStyle(td),b=td.getBoundingClientRect();
    return {x:b.x,y:b.y,w:b.width,h:b.height,text:td.textContent,colSpan:td.colSpan,rowSpan:td.rowSpan,
      fill:s.backgroundColor,collapse:getComputedStyle(td.closest('table')).borderCollapse,
      sides:Object.fromEntries(['Top','Right','Bottom','Left'].map(k=>[k.toLowerCase(),s['border'+k]])),
      guides:td.getAttribute('data-word-grid-edges'),overlays:td.querySelectorAll('[data-word-table-shared-border]').length};
  }+')('+q(cell(await word(),r,c))+')');
  const edit=async(step,work,structural=false)=>{
    const before=await word(),a=snapshot(before),depth=(await status()).cursor;
    await work();await until(async()=>(await status()).cursor===depth+1,'one transaction '+step);await idle();
    const after=await word(),b=snapshot(after);
    assert.notDeepEqual(a,b,step);
    if(!structural){assert.deepEqual(grid(before),grid(after));assert.deepEqual(geom(before),geom(after))}
    for(const [title,n,v] of [['撤销',depth,a],['重做',depth+1,b]]){
      await d.observe(btn(title));await d.history(title);await until(async()=>(await status()).cursor===n,title+step);await idle();
      assert.deepEqual(snapshot(await word()),v,title+step);
    }
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
    note(step,{depth,before:digest(a),after:digest(b),undo:true,redo:true});
    return {before,after};
  };
  const cold=async(step,more=false)=>{
    const prior=await activeDocument(),expected=snapshot(await word());
    await saveDocument();await reopenSavedOffice(name,'.document-body .office-page');
    assert.notEqual(await activeDocument(),prior);const actual=await word();
    assert.deepEqual(snapshot(actual),expected);assert.equal(sha(readFileSync(source)),originalHash);
    const bytes=readFileSync(file),xml=strFromU8(unzipSync(bytes)['word/document.xml']);
    note(step,{saved:sha(bytes),reopened:true,expected,sourceIntact:true});
    await evaluate(q(cell(actual,8,0))+'.scrollIntoView({block:"center",behavior:"instant"})');await idle();
    await shot(key+'-'+step);
    if(more){await d.edit();await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))')}
    return {actual,xml};
  };
  const finish=(...ids)=>{
    report.finishBuild=build();d.record(key,name,report);
    passed(...ids.map(id=>'UI-B'+String(id).padStart(3,'0')));
  };
  const edge=async label=>{await click(btn('边框选项'));await click(item(label)+':enabled')};
  const pen=async(label,value)=>{await click(btn(label));await click(item(value))};
  const color=async value=>{await click(btn('框线颜色'));await click(pal+buttons(value))};
  const fill=async selector=>{await click(btn('表格底纹选项'));await click(pal+selector)};
  const menu=()=>click(btn('表格样式选项'));
  const preset=async(i,keys,accent,suffix='')=>{
    await menu();
    if(accent!=null)await click(list+'[data-word-table-accent="'+accent+'"]');
    for(const id of ['firstRow','firstColumn','horizontalBanding','verticalBanding','lastRow','lastColumn']){
      const check=list+'input[data-word-table-look="'+id+'"]';
      if((await evaluate(q(check)+'.checked'))!==keys.includes(id))await click(check);
    }
    await shot(key+'-preset-'+i+'-'+keys.join('-')+suffix);await click(list+'[data-word-table-preset="'+i+'"]');
  };
  return {...d,note,edit,cold,finish,chooseStyle,active,selected,drag,display,edge,pen,color,fillShade:fill,menu,preset};
}


export async function tsContext(context){
  const d=await fixture(context,'ts-context'),{shot,evaluate}=context;
  const p=await d.choose(8,3);await d.right(p);await evaluate(q(item('边框和底纹…'))+'.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();await shot('ts-context-menu');
  await d.click(item('边框和底纹…'));
  const form=k=>q(modal+'[name="'+k+'"]');
  const state=await evaluate('Array.from('+form('surface')+'.options,n=>n.value)');
  assert.deepEqual(state,['cell','table']);
  await d.fill('surface','cell');await d.fill('cellbottom',true);
  await d.fill('cellstyle','double');await d.fill('cellcolor','#20588a');await d.fill('cellwidth','2.25');
  const preview=q(modal+'.word-border-sample');
  const edge=await evaluate(preview+'.style.borderBottom');
  assert.match(edge,/double rgb\(32, 88, 138\)/);
  await shot('ts-context-line');await d.click(modal+buttons('底纹'));
  await d.fill('cellfill','#e0f7dd');
  const fill=await evaluate(preview+'.style.backgroundColor');
  assert.equal(fill,'rgb(224, 247, 221)');await shot('ts-context-shade');
  const {before,after}=await d.edit('B015',d.submit);
  const target=direct(after,8,3);
  assert.equal(target.borders.bottom.color,'#20588A');
  assert.equal(target.borders.bottom.style,'double');
  assert.equal(target.shading.fill.toUpperCase(),'#E0F7DD');
  assert.deepEqual(at(before,8,2).shading,at(after,8,2).shading);
  const actual=await d.display(8,3);assert.equal(actual.fill,fill);assert.match(actual.sides.bottom,/double/);
  d.note('B015-preview',{state,edge,fill,target,actual,neighbor:await d.display(8,2)});
  await d.cold('B015-cold',true);
  await d.drag(8,2,8,3,2);await d.pen("框线宽度","1.5 磅");await d.color("#FF0000");
  await d.edit("B103-current",()=>d.edge("上框线"));await d.cold("B103-cold",true);
  await d.drag(8,2,8,3,2);const selected=await d.selected(),cursor=(await d.status()).cursor;
  await d.edge('边框和底纹…');
  const draft=await evaluate('['+['surface','cellstyle','cellcolor','cellwidth'].map(key=>form(key)+'.value').join(',')+']');
  const shown=await evaluate(preview+'.style.borderTop');d.note('B103-preview',{draft,shown});
  assert.deepEqual(draft,['cell','single','#ff0000','1.5']);assert.match(shown,/solid rgb\(255, 0, 0\)/);
  await shot('ts-context-current');await d.fill('cellmode','box');await d.fill('cellstyle','dashed');
  assert.equal(await evaluate(preview+'.style.borderTopStyle'),'dashed');
  await shot('ts-context-cancel');await d.cancel();
  assert.equal((await d.status()).cursor,cursor);assert.deepEqual(await d.selected(),selected);
  d.note('B103',{selected,draft,cursor,restored:await d.selected()});d.finish(15,103);
}

export async function tsStyle(context){
  const d=await fixture(context,'ts-style');
  await d.chooseStyle(0,0);
  const {after}=await d.edit('B080',()=>d.preset(6,['firstRow'],1));
  assert.deepEqual(table(after).look,{firstRow:true,firstColumn:false,lastRow:false,lastColumn:false,horizontalBanding:false,verticalBanding:false});
  assert.equal(at(after,0,0).blocks[0].text,'记录编号');
  for(let i=0;i<9;i++)assert.equal(at(after,i,0).shading?.fill,i?undefined:'#4F81BD');
  const top=await d.display(0,0),next=await d.display(1,0);
  assert.equal(top.fill,'rgb(79, 129, 189)');assert.equal(next.fill,'rgba(0, 0, 0, 0)');d.note('B080-boundary',{top,next});
  await context.shot('ts-style-heading');
  await d.chooseStyle(1,1);
  const own=await d.edit('B078-override',()=>d.fillShade(buttons('#FFFF00')));
  assert.equal(direct(own.after,1,1).shading.fill,'#FFFF00');
  await d.cold('B080-cold',true);
  await d.chooseStyle(1,1);const off=await d.edit('B078-clear',()=>d.tool('清除表格样式'));
  assert.notEqual(table(off.before).styleId,table(off.after).styleId);
  assert.equal(direct(off.after,1,1).shading.fill,'#FFFF00');
  assert.equal((await d.display(1,1)).fill,'rgb(255, 255, 0)');
  d.note('B078-visual',{cell:at(off.after,0,0).shading,visual:await d.display(0,0)});
  await context.until(async()=>(await d.display(0,0)).fill!==top.fill,'removed inherited header fill');
  d.note('B078-state',{style:table(off.after).styleId??null,header:await d.display(0,0),cell:await d.display(1,1)});
  await d.cold('B078-cold');d.finish(78,80);
}


export async function tsFill(context){
  const d=await fixture(context,'ts-fill');
  const {shot,evaluate,call}=context;
  await d.chooseStyle(1,1);const inherited=await d.display(1,1);
  assert.equal(inherited.fill,'rgb(211, 223, 238)');
  await d.edit('B089-fixed',()=>d.fillShade(buttons('#FFC000')));
  await d.chooseStyle(1,1);await d.click(btn('表格底纹选项'));
  const counts=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(pal+'fieldset')+'),s=>[s.querySelectorAll("button").length,new Set(Array.from(s.querySelectorAll("button"),b=>b.offsetLeft)).size])');
  assert.deepEqual(counts.slice(0,2),[[60,10],[10,10]]);await shot('ts-fill-options');
  const off=await d.edit('B089-clear',()=>d.click(pal+buttons('无填充颜色')));
  assert.deepEqual(at(off.after,1,1).shading,at(d.original,1,1).shading);assert.ok(!direct(off.after,1,1).shading);
  assert.equal((await d.display(1,1)).fill,inherited.fill);
  for(const i of [0,1,2])assert.deepEqual(snapshot(d.original).rows[1][i],snapshot(off.after).rows[1][i]);
  d.note('B089-color',{inherited,counts,now:await d.display(1,1)});
  await d.drag(8,1,8,2,2);
  const tint='[data-word-theme-color="accent1"][data-word-tint="99"]';
  const tinted=await d.edit('B090-tint',()=>d.fillShade(tint));
  for(const i of [1,2]){
    const chosen=direct(tinted.after,8,i).shading;
    assert.equal(chosen.themeFill,'accent1');assert.equal(chosen.themeFillTint,'99');
  }
  const themes=[];
  for(const theme of ['light','dark']){
    await chooseWorkbenchTheme(context,theme);await d.idle();const paper=[];
    for(let i=0;i<4;i++)paper.push(await d.display(8,i));
    assert.equal(paper[1].fill,paper[2].fill);assert.notEqual(paper[0].fill,paper[1].fill);
    assert.equal(paper[3].fill,paper[0].fill);themes.push(paper.map(c=>c.fill));
    await shot('ts-fill-'+theme);d.note('B090-'+theme,{paper});
  }
  assert.deepEqual(themes[0],themes[1]);
  await d.chooseStyle(7,1);
  await d.edit('B091-yellow',()=>d.fillShade(buttons('#FFFF00')));
  await d.chooseStyle(7,2);const pair=await d.edit('B091-reuse',()=>d.click(btn('底纹')));
  for(const c of [1,2]){
    assert.equal(direct(pair.after,7,c).shading.fill,'#FFFF00');
    assert.ok(!at(pair.after,7,c).blocks[0].runs[0].highlight);
  }
  await d.chooseStyle(8,3);
  const custom=async attempt=>{
    await d.fillShade(buttons('其他填充颜色…'));await call('Input.insertText',{text:'#E0F3BE'});await d.idle();
    await shot('ts-fill-custom-'+attempt);
  };
  const n=(await d.status()).cursor;await custom('cancel');await d.click(pal+buttons('取消'));
  assert.equal((await d.status()).cursor,n);
  await d.chooseStyle(8,3);await custom('confirm');
  const fixed=await d.edit('B092-custom',()=>d.click(pal+buttons('确定')));
  assert.equal(direct(fixed.after,8,3).shading.fill.toUpperCase(),'#E0F3BE');
  assert.deepEqual(direct(fixed.before,8,2),direct(fixed.after,8,2));
  d.note('B092-state',{canceled:n,custom:await d.display(8,3)});
  const saved=await d.cold('B089-B092-cold');
  assert.ok(saved.xml.includes('w:themeFillTint="99"'));d.finish(89,90,91,92);
}


const sides=['top','right','bottom','left'];
const ink=(w,r,c,side)=>direct(w,r,c).borders?.[side];
function delta(before,after){
  const changed=[];
  for(const [r,row] of table(after).rows.entries())for(const [c] of row.cells.entries())for(const side of sides)
    if(JSON.stringify(ink(before,r,c,side))!==JSON.stringify(ink(after,r,c,side)))changed.push([r,c,side]);
  return changed;
}
const rows=async(d,r,c,y,x)=>{
  const cells=[];
  for(let i=r;i<=y;i++)for(let j=c;j<=x;j++)cells.push(await d.display(i,j));
  return cells;
};
function same(a,b,first,second){
  assert.equal(a.sides[first],b.sides[second]);assert.equal(a.collapse,'collapse');
  assert.ok(Math.abs(first==='right'?a.x+a.w-b.x:a.y+a.h-b.y)<.25);
}
export async function tsBorders(context){
  const d=await fixture(context,'ts-borders');
  await d.drag(8,1,8,2,2);await d.color('#FF0000');await d.pen('框线宽度','1.5 磅');
  await d.click(btn('边框选项'));await context.shot('ts-border-menu');
  const bottom=await d.edit('B093',()=>d.click(item('下框线')));
  assert.deepEqual(delta(bottom.before,bottom.after),[[8,1,'bottom'],[8,2,'bottom']]);
  for(const c of [1,2])assert.equal(ink(bottom.after,8,c,'bottom').color,'#FF0000');
  assert.equal(table(bottom.after).borders.bottom.color,'#4F81BD');
  const lower=await rows(d,8,0,8,3);
  assert.match(lower[1].sides.bottom,/rgb\(255, 0, 0\)/);assert.equal(lower[1].sides.bottom,lower[2].sides.bottom);
  assert.notEqual(lower[0].sides.bottom,lower[1].sides.bottom);assert.equal(lower[0].sides.bottom,lower[3].sides.bottom);
  d.note('B093-base',{lower,table:table(bottom.after).borders});await context.shot('ts-border-bottom');
  await d.chooseStyle(8,0);const top=await d.edit('B094',()=>d.edge('上框线'));
  assert.deepEqual(delta(top.before,top.after),[[7,0,'bottom'],[8,0,'top']]);
  for(const zoom of ['standard','plus']){
    if(zoom==='plus')await d.click('.word-zoom-controls '+buttons('放大'));
    const lines=await rows(d,7,0,8,0);
    same(...lines,'bottom','top');assert.equal(lines[0].x,lines[1].x);assert.equal(lines[0].w,lines[1].w);
    d.note('B094-'+zoom,{lines});await context.shot('ts-border-top-'+zoom);
  }
  await d.click('.word-zoom-controls '+buttons('缩小'));
  await d.drag(7,0,8,0,2);const left=await d.edit('B095',()=>d.edge('左框线'));
  assert.deepEqual(delta(left.before,left.after),[[7,0,'left'],[8,0,'left']]);
  const edge=await rows(d,7,0,8,0);assert.equal(edge[0].sides.left,edge[1].sides.left);
  assert.match(edge[0].sides.left,/rgb\(255, 0, 0\)/);same(...edge,'bottom','top');d.note('B095-visible',{edge});
  await d.chooseStyle(8,1);await d.pen('框线宽度','3 磅');
  const right=await d.edit('B096',()=>d.edge('右框线'));
  assert.deepEqual(delta(right.before,right.after),[[8,1,'right'],[8,2,'left']]);
  const shared=await rows(d,8,1,8,2);same(...shared,'right','left');
  assert.equal(ink(right.after,8,1,'right').size,3);assert.match(shared[0].sides.right,/4px solid/);
  d.note('B096-adjacent',{shared});await d.cold('B093-B096-cold',true);
  await d.chooseStyle(8,1);await d.click(btn('框线颜色'));await context.shot('ts-border-auto');await d.click(pal+buttons('自动'));
  const automatic=await d.edit('B108',()=>d.edge('右框线'));
  const literal=ink(automatic.after,8,1,'right');assert.notEqual(literal.color,'#FF0000');
  for(const theme of ['light','dark']){
    await chooseWorkbenchTheme(context,theme);await d.idle();
    const paint=await rows(d,8,1,8,2);same(...paint,'right','left');assert.match(paint[0].sides.right,/rgb\(0, 0, 0\)/);
    d.note('B108-'+theme,{literal,paint});await context.shot('ts-border-auto-'+theme);
  }
  const {xml}=await d.cold('B108-cold');
  assert.match(xml,/<w:right [^>]*w:color="auto"/);d.finish(93,94,95,96,108);
}
export async function tsShared(context){
  const d=await fixture(context,'ts-shared');
  const region=()=>d.drag(7,1,8,2,4);
  await region();await d.color('#FF0000');await d.pen('框线宽度','3 磅');
  const outside=await d.edit('B099',()=>d.edge('外侧框线'));
  const perimeter=['top left','top right','bottom left','right bottom'];
  const core=['right bottom','bottom left','top right','top left'];
  const check=async(id,{before,after},expected)=>{
    const paper=await rows(d,7,1,8,2),changes=delta(before,after);
    for(const [i,pos] of [[0,[7,1]],[1,[7,2]],[2,[8,1]],[3,[8,2]]]){
      assert.equal(changes.filter(([r,c])=>r===pos[0]&&c===pos[1]).map(a=>a[2]).join(' '),expected[i]);
      for(const side of expected[i].split(' '))assert.match(paper[i].sides[side],/solid/);
    }
    same(paper[0],paper[1],'right','left');same(paper[0],paper[2],'bottom','top');
    d.note(id+'-matrix',{paper,changes});await context.shot('ts-shared-'+id);
  };
  await check('B099',outside,perimeter);
  await region();await d.pen('框线宽度','1 磅');await d.color('#0070C0');
  const inner=await d.edit('B100',()=>d.edge('内部框线'));
  await check('B100',inner,core);
  await d.cold('B099-B100-cold',true);
  await d.drag(6,0,8,3,12);await d.color('#00B050');
  const h=await d.edit('B101',()=>d.edge('内部横框线'));
  const horizontal=delta(h.before,h.after);
  assert.equal(horizontal.length,16);assert.ok(horizontal.every(([r,,s])=>s==='top'?r!==6:s==='bottom'&&r!==8));
  d.note('B101-lines',{horizontal,paper:await rows(d,6,0,8,3)});await context.shot('ts-shared-B101');
  await d.drag(8,0,8,3,4);const v=await d.edit('B102',()=>d.edge('内部竖框线'));
  const vertical=delta(v.before,v.after);
  assert.equal(vertical.length,6);assert.ok(vertical.every(([r,c,s])=>r===8&&(s==='right'?c!==3:s==='left'&&c!==0)));
  d.note('B102-lines',{vertical,paper:await rows(d,8,0,8,3)});
  await d.drag(2,0,4,2,10);await d.color('#C00000');
  const all=await d.edit('B098',()=>d.edge('所有框线'));
  const merged=[];
  for(const r of [2,3,4])for(const [c,node] of table(all.after).rows[r].cells.entries()){
    if(node.verticalMerge==='continue')continue;
    const rect=await d.display(r,c);merged.push(rect);
    for(const side of sides){
      assert.equal(ink(all.after,r,c,side).color,'#C00000');
      assert.match(rect.sides[side],/solid/);
    }
  }
  assert.equal(merged.length,10);assert.equal(merged.filter(c=>c.rowSpan===2).length,1);assert.equal(merged.filter(c=>c.colSpan===2).length,1);
  d.note('B098-grids',{merged,changes:delta(all.before,all.after)});
  await context.shot('ts-shared-B098');await d.cold('B098-B102-cold');d.finish(98,99,100,101,102);
}


const colors=w=>table(w).rows.map(row=>row.cells.map(c=>c.shading?.fill??null));
const insert=async(d,label,r,c)=>{
  await d.choose(r,c);await d.selectTable();await d.tool('插入');
  await d.click('.word-table-insert-menu '+buttons(label));
};
export async function tsRows(context){
  const d=await fixture(context,'ts-rows');
  await d.chooseStyle(8,1);
  const band=await d.edit('B082-style',()=>d.preset(1,['horizontalBanding'],1));
  const palette=colors(band.after);
  assert.notDeepEqual(palette[7],palette[8]);
  const grow=await d.edit('B082-before',()=>insert(d,'上方插入行',8,0),true);
  const next=colors(grow.after);
  assert.equal(next.length,10);assert.deepEqual(grid(grow.after)[8],['','','','']);
  assert.equal(grid(grow.after)[9][0],'NB-008');
  assert.deepEqual(next[9],palette[7]);assert.deepEqual(next[8],palette[8]);
  const tall=await d.display(2,1),wide=await d.display(4,2);
  assert.equal(tall.rowSpan,2);assert.equal(wide.colSpan,2);assert.match(tall.fill,/rgb\(211, 223, 238\)/);
  d.note('B082-reflow',{palette,next,tall,wide});await d.cold('B082-cold',true);
  await d.chooseStyle(9,1);const end=await d.edit('B084-style',()=>d.preset(11,['lastRow'],1));
  assert.equal(colors(end.after)[9][1],'#4F81BD');
  const p=await d.choose(9,1);
  const point=await context.evaluate('(()=>{const r='+q(p)+'.closest("table").getBoundingClientRect();return {x:r.x+r.width/2,y:r.bottom-7}})()');
  await d.pointer('mouseMoved',point,'none');await d.idle();
  const plus='button[data-word-table-append]:not([hidden])';await d.observe(plus);await context.shot('ts-rows-plus');
  const added=await d.edit('B084-plus',()=>d.click(plus),true);
  const fills=colors(added.after);assert.equal(fills.length,11);
  assert.deepEqual(fills[10],colors(end.after)[9]);assert.deepEqual(fills[9],colors(end.after)[8]);
  assert.equal(grid(added.after)[9][0],'NB-008');assert.deepEqual(grid(added.after)[10],['','','','']);
  d.note('B084-transfer',{before:colors(end.after),fills,after:await rows(d,9,0,10,3)});
  await d.cold('B084-cold');d.finish(82,84);
}
export async function tsColumns(context){
  const d=await fixture(context,'ts-columns');
  await d.chooseStyle(8,1);
  const first=await d.edit('B081-style',()=>d.preset(14,['firstColumn'],1));
  const palette=colors(first.after);
  for(const [i,row] of palette.entries()){
    assert.equal(row[0],'#4F81BD');assert.equal(row[1],null);
    if(i)assert.equal(grid(first.after)[i][0],'NB-'+String(i).padStart(3,'0'));
  }
  const merged=await d.display(2,1);assert.equal(merged.rowSpan,2);
  d.note('B081-column',{palette,merged});await d.cold('B081-cold',true);
  await d.chooseStyle(8,1);
  const band=await d.edit('B083-band',()=>d.preset(11,['verticalBanding'],1));
  const original=colors(band.after);assert.notEqual(original[8][1],original[8][2]);
  const grown=await d.edit('B083-add',()=>insert(d,'左侧插入列',8,1),true);
  const next=colors(grown.after);assert.deepEqual(grid(grown.after)[8],['NB-008','','浮标','21.91','巡检路线']);
  assert.deepEqual(next[8],[...original[8],original[8][0]]);
  const cross=await d.display(4,3);assert.equal(cross.colSpan,2);
  assert.ok(Math.abs(cross.w-(await d.display(8,3)).w-(await d.display(8,4)).w)<1);
  d.note('B083-reflow',{original,next,cross});await d.cold('B083-cold',true);
  await d.chooseStyle(8,4);
  const both=await d.edit('B085-style',()=>d.preset(9,['firstRow','lastColumn'],1));
  const two=colors(both.after);assert.equal(two[0][4],'#EDF2F8');assert.equal(two[8][4],'#DBE5F1');
  const final=await d.edit('B085-right',()=>insert(d,'右侧插入列',8,4),true);
  const last=colors(final.after);assert.equal(last[0][5],two[0][4]);assert.equal(last[8][5],two[8][4]);
  assert.equal(last[8][4],two[8][3]);assert.equal(grid(final.after)[8][5],'');
  d.note('B085-transfer',{two,last,corner:await d.display(0,5)});await d.cold('B085-cold');d.finish(81,83,85);
}


const sheet='.document-body .office-page[data-document-page="3"] table[data-word-table]';
const printed='dialog.word-print-preview[open] .word-print-sheets .word-print-paper[data-word-print-page="3"] table';
async function toPrint(context,d,step,measure){
  await d.click('.office-file-menu');await d.click('[role=menuitem][aria-label="打印预览"]');await d.observe(printed);
  await context.evaluate(q(printed)+'.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
  const actual=await measure(printed);await context.shot('ts-print-'+step);
  if(step.startsWith('B104-'))await checkRulePdf(context,d,step);
  await d.press('Escape','Escape',27);
  await context.until(()=>context.evaluate('!document.querySelector(".word-print-preview[open]")'),'preview closes');
  return actual;
}
export async function tsPrint(context){
  const d=await fixture(context,'ts-print');
  await d.drag(8,1,8,2,2);
  const clear=await d.edit('B097-clear',()=>d.edge('无框线'));
  for(const c of [1,2])for(const k of sides)assert.equal(ink(clear.after,8,c,k).style,'nil');
  const inspect=selector=>context.evaluate('('+function(table){
    return [...table.rows[8].cells].map(td=>{
      const line=getComputedStyle(td),guide=getComputedStyle(td,'::after');
      return {text:td.textContent,marked:td.hasAttribute('data-word-grid-edges'),
        guided:['Top','Right','Bottom','Left'].filter(k=>guide.content!=='none'&&guide['border'+k+'Style']==='dashed'&&parseFloat(guide['border'+k+'Width'])>0),
        borders:['Top','Right','Bottom','Left'].map(k=>[line['border'+k+'Style'],line['border'+k+'Width']])};
    });
  }+')('+q(selector)+')');
  await d.click(tab('view'));await d.tool('表格网格线');await d.idle();
  const before=await inspect(sheet),history=(await d.status()).cursor;
  await d.tool('表格网格线');await d.idle();
  const grid=await inspect(sheet);await context.shot('ts-print-guides');
  const preview=await toPrint(context,d,'B097',inspect);
  d.note('B097-output',{before,grid,preview});
  for(const i of [1,2]){
    assert.ok(grid[i].guided.length);assert.deepEqual(preview[i].guided,[]);
    assert.equal(preview[i].marked,false);
    assert.deepEqual(preview[i].borders[2],['hidden','0px']);
    assert.ok(grid[i].guided.includes('Bottom'));
    assert.ok(preview[i].borders.every(([style,width])=>width==='0px'&&['none','hidden'].includes(style)));
  }
  assert.equal((await d.status()).cursor,history);
  await d.tool('表格网格线');await d.cold('B097-cold');d.finish(97);
}


export async function tsCatalog(context){
  const d=await fixture(context,'ts-catalog'),{shot,evaluate}=context;
  const pick=i=>list+'[data-word-table-preset="'+i+'"]';
  await d.drag(0,0,0,3,4);await d.color('#FFC000');await d.pen('框线宽度','1.5 磅');
  await d.edit('B087-top',()=>d.edge('上框线'));
  await d.drag(8,0,8,3,4);await d.edit('B087-bottom',()=>d.edge('下框线'));
  for(const i of [1,2]){
    await d.chooseStyle(0,0);const step='B087-'+i;
    const res=await d.edit(step,()=>d.preset(16,['firstRow','horizontalBanding'],i,'-'+i));
    const head=at(res.after,0,0).blocks[0].runs[0],bands=colors(res.after);
    const paint=await rows(d,0,0,2,0),bottom=await d.display(8,0);
    d.note(step+'-visible',{head,paint,bottom,bands,borders:table(res.after).borders});
    assert.equal(head.color,'#FFFFFF');assert.notEqual(bands[1][1],bands[2][1]);
    assert.match(paint[0].sides.top,/solid rgb\(255, 192, 0\)/);assert.match(bottom.sides.bottom,/solid rgb\(255, 192, 0\)/);
    assert.equal(paint[0].fill,'rgb(0, 0, 0)');
    assert.equal(bands[2][1],i===1?'#4F81BD':'#C0504D');
    await d.cold(step+'-cold',true);
  }
  await d.chooseStyle(8,0);await d.menu();
  const palette=[];
  for(let i=0;i<7;i++){
    await d.click(list+'[data-word-table-accent="'+i+'"]');
    const state=await evaluate('('+function(p){
      const choices=[...p.querySelectorAll('button[data-word-table-accent][aria-pressed="true"]')];
      const tile=p.querySelector('[data-word-table-preset="6"]');
      return {active:choices.map(n=>n.dataset.wordTableAccent),check:choices[0].textContent,ink:choices[0].style.backgroundColor,
        mark:tile.querySelector('span span').style.backgroundColor,id:tile.dataset.wordStyleId};
    }+')('+q(list)+')');
    palette.push(state);assert.deepEqual(state.active,[String(i)]);assert.equal(state.check,'✓');assert.equal(state.mark,state.ink);
    assert.equal(state.id,'MediumShading1'+(i?'-Accent'+i:''));
  }
  d.note('B079-options',{palette});assert.equal(new Set(palette.map(x=>x.ink)).size,7);
  await shot('ts-catalog-orange');
  const {after}=await d.edit('B079',()=>d.click(pick(6)));
  const visual=await d.display(0,0);d.note('B079-color',{visual,colors:colors(after)});
  assert.equal(visual.fill,palette.at(-1).ink);await d.cold('B079-cold',true);
  await d.chooseStyle(8,0);await d.menu();
  const grids=await evaluate('('+function(p){
    return [...p.querySelectorAll('[data-word-table-templates]')].map(g=>{
      const controls=[...g.children];
      return {columns:new Set(controls.map(c=>c.offsetLeft)).size,rows:new Set(controls.map(c=>c.offsetTop)).size,
        items:controls.map(n=>({style:n.dataset.wordStyleId,lines:n.children.length,bottom:n.firstChild.style.borderBottomStyle,
          side:n.firstChild.style.borderRightStyle,diagonal:n.firstChild.style.backgroundImage}))};
    });
  }+')('+q(list)+')');
  d.note('B086-cards',{grids});assert.deepEqual(grids.map(g=>[g.columns,g.rows,g.items.length]),[[4,3,12],[4,2,8]]);
  const tiles=grids[0].items;
  assert.equal(tiles[1].bottom,'solid');assert.equal(tiles[1].side,'');
  assert.match(tiles[5].diagonal,/linear-gradient/);assert.equal(tiles[7].side,'solid');assert.equal(tiles[7].bottom,'solid');
  for(const i of [1,5,7]){await hover(context,d,pick(i));await shot('ts-catalog-tile-'+i)}
  const applied=await d.edit('B086',()=>d.click(pick(7)));
  assert.equal(table(applied.after).styleId,'TableGrid');
  const outlines=await evaluate('('+function(t){
    return [t,...t.querySelectorAll('[data-word-cell]')].map(td=>{
      const s=getComputedStyle(td);return {w:td.colSpan,h:td.rowSpan,borders:['Top','Right','Bottom','Left'].map(k=>s['border'+k])};
    });
  }+')('+q(sheet)+')');
  d.note('B086-outline',{outlines,borders:table(applied.after).borders});
  assert.equal(outlines.length,35);assert.equal(outlines.filter(t=>t.w===2).length,1);assert.equal(outlines.filter(t=>t.h===2).length,1);
  assert.ok(outlines[0].borders.every(s=>s.includes('solid')));
  for(const td of outlines.slice(1))assert.ok(td.borders.filter(s=>s.includes('solid')).length>=2);
  assert.ok(outlines.filter(t=>t.w===2||t.h===2).every(t=>t.borders.filter(s=>s.includes('solid')).length>=3));
  await d.cold('B086-cold',true);
  await d.chooseStyle(8,2);const cursor=(await d.status()).cursor;
  await d.menu();await d.click(list+buttons('更多表格样式'));
  const cards='.word-style-gallery-tiles button[data-word-table-style]';
  await d.observe(cards);
  const library=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(cards)+'),n=>n.dataset.wordTableStyle)');
  d.note('B088-library',{library});
  assert.equal(library[0],'TableNormal');assert.equal(library.at(-1),'ColorfulGrid-Accent6');
  for(const pos of ['first','last']){
    if(pos==='first')await d.press('ArrowDown','ArrowDown',40);
    else await d.press('End','End',35);
    await d.idle();await shot('ts-catalog-'+pos);
    const focused=await evaluate('document.activeElement?.dataset.wordTableStyle');
    d.note('B088-focus-'+pos,{focused});assert.equal(focused,pos==='first'?library[0]:library.at(-1));
    const marks=await evaluate('Array.from(document.querySelectorAll("[data-word-table-style-preview]"),c=>[c.closest("table").dataset.wordTable,c.style.backgroundColor])');
    d.note('B088-'+pos,{marks});assert.equal(marks.length,34);assert.ok(marks.every(([t])=>t===table(applied.after).id));
  }
  await d.press('Escape','Escape',27);await d.idle();
  assert.equal(await evaluate('!!document.querySelector("[data-word-table-style-preview],.word-style-gallery-tiles")'),false);
  assert.equal((await d.status()).cursor,cursor);assert.deepEqual(snapshot(await d.word()),snapshot(applied.after));
  await d.observe(btn('表格样式选项'));d.note('B088-cancel',{cursor});
  d.finish(79,86,87,88);
}


async function penTools(context,key){
  const d=await fixture(context,key),{evaluate,shot}=context;
  const width=btn('框线宽度'),style=btn('框线线型');
  const zoom=async n=>{
    await evaluate('('+function(s,n){s.value=String(n);s.dispatchEvent(new Event('input',{bubbles:true}))}+')('+q('.word-zoom-slider')+','+n+')');
    await d.idle();
    await evaluate(q(sheet)+'.rows[8].cells[0].scrollIntoView({block:"center",inline:"center",behavior:"instant"})');await d.idle();
  };
  const measure=selector=>evaluate('('+function(t){
    const td=t.rows[8].cells[0],up=t.rows[7].cells[0],page=t.closest('.office-page,.word-print-paper');
    const spans=[...up.querySelectorAll('[data-word-table-line],[data-word-fine-stroke]')];
    const line=spans.find(n=>n.dataset.wordTableSide==='bottom'||n.dataset.wordFineStroke==='bottom');
    const dim=t.getBoundingClientRect(),scale=dim.width/t.offsetWidth;
    return {text:td.textContent,table:[t.offsetWidth,t.offsetHeight],wrap:[...t.rows].map(r=>[...r.cells].map(c=>c.offsetHeight)),
      scale,zoom:page?.style.getPropertyValue('--word-page-zoom'),top:td.style.borderTop,prior:up.style.borderBottom,
      css:getComputedStyle(td).borderTopStyle,color:getComputedStyle(td).borderTopColor,
      active:!!line?.getClientRects().length,image:line?.style.backgroundImage,
      weight:line?.getClientRects().length?line.getBoundingClientRect().height:parseFloat(getComputedStyle(td).borderTopWidth)*scale};
  }+')('+q(selector)+')');
  return {d,evaluate,shot,zoom,measure,style,width};
}
export async function tsWeight(context){
  const {d,evaluate,shot,zoom,measure,width}=await penTools(context,'ts-weight');
  await d.chooseStyle(8,0);await d.click(width);
  const options=await evaluate('Array.from('+q(item('0.5 磅'))+'.closest(".menu").querySelectorAll("button"),b=>({name:b.getAttribute("aria-label"),active:b.getAttribute("aria-checked"),width:b.querySelector("span[aria-hidden=true]").style.borderTopWidth}))');
  d.note('B106-B107-menu',{options});await shot('ts-pen-weights');await d.press('Escape','Escape',27);
  assert.deepEqual(options.filter(o=>o.active==='true').map(o=>o.name),['0.5 磅']);
  assert.deepEqual(options.slice(4).map(o=>parseFloat(o.width)),[2,3,4,6,8]);
  let last=0;
  for(const pt of [.25,.5,.75,1]){
    await d.chooseStyle(8,0);await d.pen('框线宽度',pt+' 磅');
    const shown=await evaluate('['+q(width)+'.dataset.wordPenWidth,'+q(width)+'.textContent]');
    assert.equal(shown[0],String(pt));assert.ok(shown[1].startsWith(pt+' 磅'));
    const step='B106-'+pt,res=await d.edit(step,()=>d.edge('上框线'));
    assert.equal(ink(res.after,8,0,'top').size,pt);
    const normal=await measure(sheet);await zoom(400);
    const large=await measure(sheet);
    d.note(step+'-zoom',{shown,normal,large});await shot('ts-pen-zoom-'+pt);
    assert.equal(large.zoom,'4');assert.ok(large.weight>last);last=large.weight;
    assert.ok(Math.abs(large.weight/large.scale-pt*4/3)<.05);
    assert.deepEqual(large.table,normal.table);assert.deepEqual(large.wrap,normal.wrap);
    await d.click(tab('view'));const print=await toPrint(context,d,step,measure);
    d.note(step+'-preview',{print});assert.equal(print.top,normal.top);assert.equal(print.active,false);
    await zoom(100);await d.cold(step+'-cold',true);
  }
  await d.drag(7,1,8,2,4);await d.pen('框线宽度','6 磅');
  const thick=await d.edit('B107-frame',()=>d.edge('外侧框线'));
  const frame=await rows(d,7,1,8,2);
  const check=await evaluate('('+function(t){
    return [7,8].flatMap(y=>[1,2].map(x=>{
      const td=t.rows[y].cells[x],range=document.createRange();range.selectNodeContents(td.querySelector('p'));
      const outer=td.getBoundingClientRect(),inner=range.getBoundingClientRect();
      return {text:td.textContent,padding:[inner.y-outer.y,outer.right-inner.right,outer.bottom-inner.bottom,inner.x-outer.x]};
    }));
  }+')('+q(sheet)+')');
  const {createCanvas,loadImage}=await import('@napi-rs/canvas');
  const capture=await context.call('Page.captureScreenshot',{format:'png'});
  const image=await loadImage(Buffer.from(capture.data,'base64')),canvas=createCanvas(image.width,image.height);
  const ctx=canvas.getContext('2d');ctx.drawImage(image,0,0);
  for(const [i,c] of frame.entries()){
    const ratio=image.width/1728,x=Math.round(c.x*ratio),y=Math.round(c.y*ratio);
    const w=Math.round(c.w*ratio),h=Math.round(c.h*ratio),pixels=ctx.getImageData(x,y,w,h).data;
    const glyphs=[];
    // The default table's ink is blue. Count actual painted pixels rather
    // than font line boxes, whose ascent extends outside the visible glyph.
    for(let k=0;k<w*h;k++)if(pixels[k*4]<140&&pixels[k*4+2]-pixels[k*4]>35){
      glyphs.push([k%w,Math.floor(k/w)]);
    }
    assert.ok(glyphs.length>20);
    const xs=glyphs.map(a=>a[0]),ys=glyphs.map(a=>a[1]);
    check[i].pixels=glyphs.length;
    check[i].inkPadding=[Math.min(...ys),w-1-Math.max(...xs),h-1-Math.max(...ys),Math.min(...xs)].map(n=>n/ratio);
  }
  d.note('B107-visible',{frame,check});await shot('ts-pen-frame');
  for(const [i,{inkPadding:padding}] of check.entries()){
    const vertical=i>=2?2:0,horizontal=i%2?1:3;
    for(const side of [vertical,horizontal]){
      assert.ok(padding[side]>=3.5);assert.match(frame[i].sides[sides[side]],/8px solid/);
      assert.equal(ink(thick.after,7+(i>=2?1:0),1+i%2,sides[side]).size,6);
    }
  }
  same(frame[0],frame[1],'right','left');same(frame[0],frame[2],'bottom','top');
  await d.cold('B107-cold');d.finish(106,107);
}
export async function tsPen(context){
  const {d,evaluate,shot,measure,style}=await penTools(context,'ts-pen');
  for(const [label,id,css] of [['实线','single','solid'],['点线','dotted','dotted'],['虚线','dashed','dashed'],['点划线','dotDash','dashed']]){
    await d.chooseStyle(8,0);await d.pen('框线宽度','1.5 磅');await d.pen('框线线型',label);
    const pen=await evaluate('('+function(b){
      const s=b.firstElementChild.style;return {id:b.dataset.wordPenStyle,css:s.borderTopStyle,image:s.backgroundImage};
    }+')('+q(style)+')');
    assert.equal(pen.id,id);
    const step='B104-'+id,res=await d.edit(step,()=>d.edge('上框线'));
    assert.equal(ink(res.after,8,0,'top').style,id);
    const page=await measure(sheet);await shot('ts-pen-'+id);
    await d.click(tab('view'));const print=await toPrint(context,d,step,measure);
    d.note(step+'-lines',{pen,page,print});assert.equal(page.prior,page.top);assert.equal(print.top,page.top);assert.equal(print.css,css);
    if(id==='dotDash'){
      assert.ok(page.active&&print.active);assert.match(pen.image,/repeating-linear-gradient/);
      assert.equal(print.image,page.image);assert.equal(pen.image,page.image);
    }else assert.equal(pen.css,css);
    await d.cold(step+'-cold',true);
  }
  d.finish(104);
}
export async function tsCompound(context){
  const {d,evaluate,shot,style}=await penTools(context,'ts-compound');
  await d.drag(7,1,8,2,4);await d.pen('框线宽度','3 磅');await d.click(style);
  const composite=item('细粗线（大间距）');
  await evaluate(q(composite)+'.scrollIntoView({block:"end",behavior:"instant"})');await d.idle();
  const sample=await evaluate('('+function(b){
    const p=b.closest('.menu'),c=b.querySelector('[data-word-pen-sample]');
    return {scroll:p.scrollTop,menu:[p.clientHeight,p.scrollHeight],gap:c.style.gap,widths:[...c.children].map(l=>l.style.height)};
  }+')('+q(composite)+')');
  d.note('B105-options',{sample});assert.ok(sample.scroll>0);await shot('ts-pen-compound-menu');
  await d.click(composite);
  const both=await d.edit('B105',()=>d.edge('外侧框线'));
  for(const side of ['top','left'])assert.equal(ink(both.after,7,1,side).style,'thinThickLargeGap');
  const strokes=selector=>evaluate('('+function(t){
    return [...t.querySelectorAll('[data-word-table-line=thinThickLargeGap]')].map(n=>{
      const r=n.getBoundingClientRect();
      return {side:n.dataset.wordTableSide,direction:n.style.flexDirection,gap:n.style.gap,
        layers:[...n.children].map(x=>x.style.flexGrow),x:r.x,y:r.y,w:r.width,h:r.height,
        limits:[...n.children].map(c=>{const b=c.getBoundingClientRect();return [b.x,b.y,b.right,b.bottom]})};
    });
  }+')('+q(selector)+')');
  const page=await strokes(sheet);await shot('ts-pen-compound');await d.click(tab('view'));
  const print=await toPrint(context,d,'B105',strokes);
  d.note('B105-corners',{page,print});
  for(const marks of [page,print]){
    assert.equal(marks.length,8);
    for(const n of marks){assert.equal(n.gap,'3px');assert.deepEqual(n.layers,['1','2'])}
    assert.ok(marks.some(t=>t.direction==='column')&&marks.some(t=>t.direction==='column-reverse'));
    for(const axis of [0,1])for(const layer of [0,1]){
      const across=marks.filter(s=>s.direction.startsWith('column')).map(x=>x.limits[layer]);
      const down=marks.filter(s=>s.direction.startsWith('row')).map(x=>x.limits[layer]);
      // Preview scaling rounds the two axes independently. Check both
      // subpixel endpoint agreement and positive overlap at every corner.
      assert.ok(Math.abs(Math.min(...across.map(a=>a[axis]))-Math.min(...down.map(a=>a[axis])))<1);
      assert.ok(Math.abs(Math.max(...across.map(a=>a[2+axis]))-Math.max(...down.map(a=>a[2+axis])))<1);
      for(const a of across)assert.equal(down.filter(b=>Math.min(a[2],b[2])>Math.max(a[0],b[0])&&Math.min(a[3],b[3])>Math.max(a[1],b[1])).length,1);
    }
  }
  await d.cold('B105-cold');d.finish(105);
}


async function checkRulePdf(context,d,label){
  const {evaluate,mouseClick,until,savedChecklistSamples}=context;
  const {collectDownloads}=await import('./check-docx-theme-print-desktop.mjs');
  const {createCanvas}=await import('@napi-rs/canvas');
  const {getDocument}=await import('pdfjs-dist/legacy/build/pdf.mjs');
  const {writeFileSync}=await import('node:fs');
  const geometry=await evaluate('('+function(t){
    const paper=t.closest('.word-print-paper').getBoundingClientRect(),c=t.rows[8].cells[0].getBoundingClientRect();
    return [(c.left-paper.left+c.width*.4)/paper.width,(c.right-paper.left-c.width*.08)/paper.width,(c.y-paper.y)/paper.height];
  }+')('+q(printed)+')');
  await evaluate('('+collectDownloads+')()');
  let bytes;
  try{
    await mouseClick('dialog.word-print-preview[open] [data-word-print-export-pdf]:enabled');
    await until(()=>evaluate('typeof window.docxThemePdf==="string"'),'offline PDF ready '+label);
    bytes=Buffer.from(await evaluate('window.docxThemePdf'),'base64');
    assert.equal(bytes.subarray(0,5).toString(),'%PDF-');
  }finally{await evaluate('window.docxFinishTheme()')}
  const task=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
  try{
    const pdf=await task.promise,page=await pdf.getPage(3),viewport=page.getViewport({scale:4});
    const canvas=createCanvas(viewport.width,viewport.height),ctx=canvas.getContext('2d');
    await page.render({canvas,canvasContext:ctx,viewport}).promise;
    const left=Math.round(canvas.width*geometry[0]),right=Math.round(canvas.width*geometry[1]),height=60;
    const top=Math.round(canvas.height*geometry[2])-height/2;
    const clipped=createCanvas(right-left,height),clip=clipped.getContext('2d');
    clip.drawImage(canvas,left,top,right-left,height,0,0,right-left,height);
    const file=label.toLowerCase()+'-pdf.png',data=clipped.toBuffer('image/png');
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,file),data);
    const rows=[];
    for(let y=0;y<height;y++){
      const pixels=clip.getImageData(0,y,right-left,1).data;
      const chars=Array.from({length:right-left},(_,x)=>pixels[x*4]+pixels[x*4+1]+pixels[x*4+2]<300?'1':'0').join('');
      rows.push({y,black:chars.replaceAll('0','').length,runs:chars.match(/1+|0+/g).map(run=>run.length*(run[0]==='1'?1:-1))});
    }
    const band=rows.sort((a,b)=>b.black-a.black)[0];
    d.note(label+'-pdf',{source:sha(bytes),page:3,geometry,clip:[left,top,right-left,height],file,sha:sha(data),band});
    assert.ok(band.black>15);
    if(label==='B104-single')assert.equal(band.runs.length,1);
    else assert.ok(band.runs.length>8);
    page.cleanup();
  }finally{await task.destroy()}
}
