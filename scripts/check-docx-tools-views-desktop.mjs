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
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {book,session} from './check-docx-shape-drawing-desktop.mjs';

export {book};
export const mixed=['docx-04-multilingual-formatting.docx','docx-53-cedar-well-east-asian-typography.docx'];
const toggles=['导航窗格','属性窗格','显示格式标记','显示域底纹'];
const ribbon='.document-ribbon:not([hidden]) ';
const tool=name=>ribbon+'button[aria-label="'+name+'"]:enabled';
const tab=id=>ribbon+'[data-office-tab="'+id+'"]';
const field='.document-body .office-page [data-word-field-id]';
// Both source documents lack fields. Add one independent witness outside the edited paragraph.
const pageField=xml=>xml.replace('</w:p>','</w:p><w:p w14:paraId="D2000241"><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>');

export async function toolsView(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,name=mixed[key==='toolsEast'?1:0];
  probe(c,name).prepare(pageField);
  const {d,t,note,history,wait}=await session(c,key,name);
  await c.resize(1980,990);await d.idle();
  const id=(await t.read({scope:'body',limit:3})).items[2].id;
  const paragraph='.document-body .office-page p[data-paragraph="'+id+'"]';
  const read=async()=>{
    const {text,runs}=await t.read({scope:'paragraph',id});
    return {text,runs:runs.map(r=>[r.text,r.fontFamily,r.bold,r.italic,r.color])};
  };
  await d.clickGlyph(paragraph,2);await d.idle();
  const before=await read(),depth=(await d.status()).cursor,at=await d.cursor();
  note('original',{id,before,at});assert.equal(at.id,id);assert.equal(at.offset,2);
  const show=async(i,value)=>{
    if(i===0||i===1)return d.node(i===0?'.office-workspace > .office-nav':'.office-workspace > .office-properties',
      '!!n && !n.hidden==='+value);
    if(i===2)return d.node('.word-format-marks','!!n==='+value);
    return d.node(field,'!!n && getComputedStyle(n).backgroundImage.startsWith("linear-gradient")==='+value);
  };
  const verify=async(i,page,visible)=>{
    const label=page+'-'+i+'-'+visible;
    await c.until(()=>show(i,visible),label+' paper state');
    const pressed=await d.node(tool(toggles[i]),'n?.ariaPressed');
    const cursor=await d.cursor();
    const focus=await c.evaluate('document.activeElement?.className');
    note(label,{cursor,focus,pressed});assert.equal(pressed,String(visible));assert.deepEqual(cursor,at);
  };
  for(const [i,name] of toggles.entries()){
    await d.click(tab('tools'));await verify(i,'tools',false);
    await d.tool(name);await verify(i,'tools',true);await c.shot('on-'+i);
    if(i===2){await d.click(tab('home'));await verify(i,'home',true)}
    await d.click(tab('view'));await verify(i,'view',true);
    await d.tool(name);await verify(i,'view',false);
    if(i===2){
      await d.click(tab('home'));await verify(i,'home',false);
      await d.tool(name);await verify(i,'home',true);
      await d.click(tab('tools'));await verify(i,'tools',true);await d.tool(name);
    } else await d.click(tab('tools'));
    await verify(i,'tools',false);await c.shot('off-'+i);
    assert.equal((await d.status()).cursor,depth);assert.deepEqual(await read(),before);
  }
  await d.typing('XY');await wait(depth+1);await d.idle();
  const after=await read();note('changed',{after});assert.equal(after.text,before.text.slice(0,2)+'XY'+before.text.slice(2));
  await history('撤销',depth);assert.deepEqual(await read(),before);
  await history('重做',depth+1);assert.deepEqual(await read(),after);
  await t.pages('live');await t.reopen();await t.pages('reopened');assert.deepEqual(await read(),after);
  await c.shot('reopened');c.passed('UI-T303',key);
}

export async function webNavigation(c){
  const name=book[0],pane='.office-workspace > .office-nav',center='.office-center';
  probe(c,name).prepare(xml=>xml.replace('<w:tblStyle w:val="LightShading-Accent1"/>',''));
  const {d,t,history,wait,note}=await session(c,'webNavigation',name);
  const target='word:para:E0000003',first='word:para:E0000001';
  const row=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
  const read=async()=>{
    const body=await t.read({scope:'body',limit:100});
    return body.items.map(p=>[p.id,p.type,p.preview]);
  };
  const depth=(await d.status()).cursor,before=await read();
  await c.resize(1610,895);await d.clickGlyph(row(first),2);await d.idle();
  await d.click(tab('view'));await d.tool('网页布局');await d.observe('.office-page[data-word-layout="web"]');
  await d.tool('显示格式标记');await d.observe('[data-word-table-gridlines]');await d.observe('.word-format-mark');
  const menu=async(expected,next)=>{
    await d.tool('导航窗格选项');await d.observe('.menu [aria-label="靠左"]');
    const rows=await c.evaluate('Array.from(document.querySelectorAll(".menu [aria-checked]"),n=>[n.ariaLabel,n.ariaChecked])');
    note('menu',{expected,next,rows});
    assert.deepEqual(rows,['靠左','靠右','隐藏'].map(label=>[label,String(label===expected)]));
    if(next)await d.click('.menu [aria-label="'+next+'"]');
    else await d.press('Escape','Escape',27);
    await d.idle();
  };
  const inspect=async label=>{
    const info=await d.node(pane,`(()=>{
      const body=document.querySelector("${center}"),rect=node=>node.getBoundingClientRect().toJSON();
      const cells=Array.from(document.querySelectorAll(".office-page [data-word-cell]"));
      return {count:document.querySelectorAll("${pane}").length,hidden:n.hidden,nav:rect(n),center:rect(body),
        active:n.querySelector('[data-word-heading][aria-current=location]')?.dataset.wordHeading,
        target:rect(document.querySelector('${row(target)}')),focus:document.activeElement?.className,
        search:n.querySelector(".word-navigation-find input")?.value,markers:document.querySelectorAll(".word-format-mark").length,
        grids:cells.filter(td=>getComputedStyle(td).outlineStyle==='dashed'||getComputedStyle(td,'::after').borderTopStyle==='dashed').length};
    })()`);
    note(label,{info});assert.equal(info.count,1);assert.ok(info.markers>0&&info.grids>0);
    await c.shot(label);return info;
  };
  const initial=await inspect('hidden');assert.equal(initial.hidden,true);
  assert.equal(initial.active,await d.node(pane,'n.querySelector("[data-word-heading]").dataset.wordHeading'));
  await menu('隐藏','靠左');await d.click('[data-word-nav-tab=outline]');
  await d.click('[data-word-heading="'+target+'"]');await d.idle();
  const left=await inspect('left');
  assert.ok(left.nav.right<=left.center.left+1&&left.center.width<initial.center.width);
  assert.equal(left.active,target);assert.ok(left.target.y>0&&left.target.y<895);
  await d.clickGlyph(row(first),2);await d.idle();
  assert.equal((await d.cursor()).id,first);
  await d.click('[data-word-heading="'+target+'"]');
  await d.click('[data-word-nav-tab=find]');await d.click('.word-navigation-find input');
  await d.typing('交接');await d.idle();await d.click('[data-word-nav-tab=outline]');
  await menu('靠左','靠右');const right=await inspect('right');
  assert.ok(right.nav.left+1>=right.center.right);assert.equal(right.active,target);
  assert.equal(right.center.width,left.center.width);
  await d.click('[data-word-nav-tab=find]');assert.equal((await inspect('search')).search,'交接');
  await d.click('[data-word-nav-tab=outline]');await menu('靠右','隐藏');
  const end=await inspect('restored');
  assert.equal(end.hidden,true);assert.equal(end.nav.width,0);assert.equal(end.center.width,initial.center.width);
  assert.equal(initial.markers,end.markers);assert.equal(initial.grids,end.grids);
  await menu('隐藏');assert.equal((await d.status()).cursor,depth);assert.deepEqual(await read(),before);
  await d.clickGlyph(row(first),2);await d.idle();await d.typing('XY');await wait(depth+1);await d.idle();
  const after=await read();note('after',{before,after});assert.notDeepEqual(after,before);
  await history('撤销',depth);assert.deepEqual(await read(),before);
  await history('重做',depth+1);assert.deepEqual(await read(),after);
  await d.click(tab('view'));await d.tool('页面视图');await d.observe('.office-page[data-word-section]');
  await t.pages('live');await t.reopen();await t.pages('reopened');assert.deepEqual(await read(),after);
  await c.shot('reopened');c.passed('UI-L127 L128 L129');
}
