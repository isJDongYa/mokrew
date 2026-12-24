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
import {buttons,tab,item,para,q,hover,texts,surfaceFiles} from './check-docx-table-surface-desktop.mjs';
import {launch,cell,member} from './check-docx-table-ribbon-desktop.mjs';
export {surfaceFiles};
const mini='.menu-with-toolbar .word-selection-toolbar[aria-label="选区格式栏"] ';
const action=label=>mini+buttons(label);
const tools=label=>'.menu-with-toolbar .word-table-selection-toolbar '+buttons(label);
const run=(t,c=1)=>member(t,8,c).blocks[0].runs.find(r=>r.text);
const escape=async d=>{await d.press('Escape','Escape',27);await d.idle()};
async function select(c,d,col,tag){
  const t=await d.table(),blocks=member(t,8,col).blocks,p=para(blocks[0]),last=para(blocks.at(-1));
  await d.choose(8,col);await d.click(tab('home'));await d.show(p);
  const value=await d.select(p,last,0,blocks.at(-1).text.length);
  assert.equal(value.replace(/\s+/gu,' '),blocks.map(p=>p.text).join(' '));
  const pt=await c.evaluate('(()=>{const r=Array.from(getSelection().getRangeAt(0).getClientRects()).filter(r=>r.width>2).at(-1);return {x:r.left+4,y:r.top+r.height/2}})()');
  await d.pointer('mousePressed',pt,'right',2);await d.pointer('mouseReleased',pt,'right');await d.idle();
  await d.observe(action('增大字号'));await c.shot(tag);d.note(tag,{selected:value,pt});
  return p;
}
async function edit(c,d,label,work,project){
  const cursor=(await d.status()).cursor,read=async()=>project(await d.table());
  const before=await read();await work();await c.until(async()=>(await d.status()).cursor===cursor+1,label+' one action');
  await d.idle();
  const after=await read(),selected=await c.evaluate('getSelection().toString()');
  d.note(label,{cursor,before,after,selected});assert.notDeepEqual(after,before);
  const check=v=>w=>JSON.stringify(project(d.get(w)))===JSON.stringify(v);
  await d.roundtrip(check(before),check(after));d.note(label+'-history',{undo:cursor,redo:cursor+1});
  return {after,selected};
}
export async function miniSize(c){
  const d=await launch(c,8),orig=await d.table();
  const size=t=>run(t,1).fontSize;
  const measure=async()=>{
    const p=cell(orig,8,1);
    return c.evaluate(q(p)+'.closest("tr").getBoundingClientRect().height');
  };
  const before=await measure();
  for(const [index,title] of ['增大字号','减小字号','增大字号'].entries()){
    const tag='b023-'+index;
    await select(c,d,1,tag);
    const {after,selected}=await edit(c,d,tag,()=>d.click(action(title)),size);
    const rowHeight=await measure();
    d.note(tag+'-geometry',{before,rowHeight});assert.equal(selected,'浮标');
    assert.equal(after,index===1?size(orig):12);
    if(index===1)assert.equal(rowHeight,before);else assert.ok(rowHeight>=before);
    assert.deepEqual(member(await d.table(),8,2),member(orig,8,2));
  }
  const saved=await d.save('b023',8,1);
  assert.equal(size(saved),12);c.passed('UI-B023');
}
export async function miniPaint(c){
  const d=await launch(c,8),orig=await d.table(),p=cell(orig,8,1);
  const paint=t=>({mark:run(t).highlight,code:run(t).highlightName,ink:run(t).color});
  const measure=()=>c.evaluate('('+function(p){
    const td=p.closest('td'),span=p.querySelector('.word-run'),s=getComputedStyle(span);
    return {shade:getComputedStyle(td).backgroundColor,ink:s.color,inline:s.backgroundColor,range:span.textContent,
      width:span.getBoundingClientRect().width,cell:td.getBoundingClientRect().width};
  }+')('+q(p)+')');
  await d.choose(8,1);const before=await measure();
  await select(c,d,1,'b026-range');await edit(c,d,'b026-mark',()=>d.click(action('文字高亮')),paint);
  await select(c,d,1,'b026-ink');
  await edit(c,d,'b026-blue',async()=>{
    await d.click(action('字体颜色选项'));await d.click('.word-font-palette '+buttons('#0070C0'));
  },paint);
  const result=await d.table(),after=await measure();d.note('b026-geometry',{before,after});
  assert.equal(after.shade,before.shade);assert.equal(after.range,'浮标');assert.ok(after.width<after.cell);
  assert.equal(after.inline,'rgb(255, 255, 0)');assert.equal(after.ink,'rgb(0, 112, 192)');
  assert.deepEqual(member(result,8,2),member(orig,8,2));
  await select(c,d,1,'b028-start');
  const brush=action('格式刷');
  await hover(c,d,brush);assert.equal(await c.evaluate(q(brush)+'.title'),'格式刷');
  const old=await d.status();await d.click(brush);await d.observe('.document-body[data-word-format-brush=once]');
  const cursor=()=>c.evaluate('getComputedStyle('+q(cell(orig,8,2)+' .word-run')+').cursor');
  const armed=await cursor();await c.shot('b028-armed');await escape(d);await hover(c,d,cell(orig,8,2));
  const reset=await cursor();d.note('b028-cancel',{armed:armed.slice(0,42),reset});assert.notEqual(armed,reset);
  assert.equal(await c.evaluate('!!document.querySelector("[data-word-format-brush]")'),false);
  assert.deepEqual(await d.status(),old);assert.deepEqual(await d.table(),result);await c.shot('b028-cancel');
  const saved=await d.save('b026-028',8,1);assert.deepEqual(paint(saved),paint(result));
  c.passed('UI-B026','UI-B028');
}
export async function miniEdges(c){
  const d=await launch(c,8),orig=await d.table();
  const open=async()=>{await d.right(await d.choose(8,1));await d.observe(tools('底纹'))};
  await open();await c.shot('b027-tools');const filled=await d.run('b027-shade',()=>d.click(tools('底纹')));
  assert.equal(member(filled,8,1).shading.fill.toUpperCase(),'#FFFF00');
  await open();await d.click(tools('边框选项'));await c.shot('b027-top');
  const painted=await d.run('b027-top',()=>d.click(item('上框线')));
  const render=async()=>c.evaluate('('+function(p){
    const td=p.closest('td'),up=td.parentElement.previousElementSibling.cells[1];
    return {fill:getComputedStyle(td).backgroundColor,top:getComputedStyle(td).borderTop,bottom:getComputedStyle(up).borderBottom,
      collapse:getComputedStyle(td.closest('table')).borderCollapse,gap:td.getBoundingClientRect().top-up.getBoundingClientRect().bottom,
      overlays:td.querySelectorAll('[data-word-table-shared-border]').length};
  }+')('+q(cell(orig,8,1))+')');
  const layout=await render();
  d.note('b027-result',{layout,borders:member(painted,8,1).borders,upper:member(painted,7,1).borders});
  assert.equal(layout.fill,'rgb(255, 255, 0)');assert.equal(layout.collapse,'collapse');
  assert.equal(layout.gap,0);assert.match(layout.top,/solid/);assert.equal(layout.overlays,0);
  assert.deepEqual(member(painted,8,2).shading,member(orig,8,2).shading);
  const saved=await d.save('b027',8,1);assert.deepEqual(texts(saved),texts(orig));
  assert.deepEqual(await render(),layout);c.passed('UI-B027');
}
export async function miniRich(c){
  const d=await launch(c,8),orig=await d.table();
  const state=async(tag,normal,rich)=>{
    await select(c,d,2,tag);
    const inspect=kind=>'.menu[role="menu"] button:has([data-word-quick-clipboard="'+kind+'"])';
    const icons=async()=>c.evaluate('Array.from(document.querySelectorAll(".menu[role=menu] button:has([data-word-quick-clipboard])"),b=>[b.ariaLabel,b.disabled,b.title,b.getBoundingClientRect().y])');
    await d.observe(inspect('rich')+(rich?':enabled':':disabled'));
    await hover(c,d,inspect('rich'));await c.shot(tag+'-hover');
    const observed=await icons();d.note(tag+'-icons',{observed});assert.equal(observed.length,4);
    const title=rich?'保留源格式粘贴':'带格式粘贴';
    assert.deepEqual(observed.map(e=>e[0]),['复制','剪切','粘贴',title]);
    assert.equal(observed[3][2],title);assert.equal(observed[2][1],!normal);
    assert.equal(new Set(observed.map(v=>v[3])).size,1);await escape(d);
  };
  await d.clip.clear();await state('b007-empty',false,false);
  await d.clip.write({'text/plain':'本地文本'});await state('b007-plain',true,false);
  await select(c,d,1,'b007-format');const edited=await d.run('b007-bold',()=>d.click(action('加粗')));
  assert.notEqual(!!run(edited).bold,!!run(orig).bold);
  await select(c,d,1,'b007-copy');await d.click(item('复制'));
  const data=await c.until(async()=>{const x=await d.clip.read();return x['text/plain']==='浮标'&&x['text/html']&&x},'formatted clipboard');
  d.note('b007-data',{types:Object.keys(data),text:data['text/plain'],html:data['text/html'].slice(0,650)});
  const old=await d.status();await state('b007-rich',true,true);
  assert.deepEqual(await d.status(),old);assert.deepEqual(await d.table(),edited);
  const saved=await d.save('b007',8,1);assert.deepEqual(texts(saved),texts(orig));assert.equal(run(saved).bold,run(edited).bold);
  c.passed('UI-B007');
}
export async function miniSpace(c){
  const d=await launch(c,8),orig=await d.table();
  await d.choose(8,3,4);
  const split=await d.run('b024-enter',()=>d.press('Enter','Enter',13));assert.equal(member(split,8,3).blocks.length,2);
  await d.click(para(member(split,8,3).blocks[1]));
  await d.run('b024-input',()=>d.typing('现场复测'));
  const fmt=t=>member(t,8,3).blocks.map(p=>[p.text,p.paragraphFormat?.alignment,p.paragraphFormat?.lineSpacing]);
  const geometry=()=>c.evaluate('('+function(p){
    const td=p.closest('td'),r=td.getBoundingClientRect();
    return {height:r.height,paragraphs:Array.from(td.querySelectorAll('p'),p=>{
      const glyph=p.querySelector('.word-run').getBoundingClientRect();
      return {delta:(r.left+r.right-glyph.left-glyph.right)/2,alignment:getComputedStyle(p).textAlign};
    })};
  }+')('+q(cell(orig,8,3))+')');
  const before=await geometry();
  for(const [title,op,tag] of [['行距','2.0','double'],['对齐方式','居中','center']]){
    await select(c,d,3,'b024-'+tag);
    await d.click(action(title));await c.shot('b024-'+tag+'-menu');
    await edit(c,d,'b024-'+tag,()=>d.click(item(op)),fmt);
  }
  const final=await d.table(),after=await geometry();
  d.note('b024-result',{before,after,format:fmt(final)});
  assert.deepEqual(fmt(final),[['巡检路线','center',2],['现场复测','center',2]]);
  assert.deepEqual(member(final,8,2),member(orig,8,2));assert.ok(after.height>before.height);
  assert.ok(after.paragraphs.every(p=>Math.abs(p.delta)<2&&p.alignment==='center'));
  const saved=await d.save('b024',8,3);assert.deepEqual(fmt(saved),fmt(final));
  assert.deepEqual(member(saved,8,2).blocks[0].paragraphFormat,member(orig,8,2).blocks[0].paragraphFormat);c.passed('UI-B024');
}
