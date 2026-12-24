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
import {strFromU8} from 'fflate';
import {open,q,action,ribbon} from './check-docx-story-paper-desktop.mjs';
import {stylePrioritySample,styleParts,checkStyleParts,linkedStyles} from './docx-style-priority-sample.mjs';

export const named=['docx-18-named-style-inheritance.docx'];
export const vendor=['docx-98-wps-vendor-text-box.docx'];
const menu='.menu[role=menu]';
const field='.form-popover input[aria-label="显示优先级"]';
const styleUpdate=(styleId,priority)=>({kind:'word.updateStyle',styleId,priority});
const snapshot=async(t,ids)=>Promise.all(ids.map(async id=>(await t.test.read({scope:'styles',id})).style));

async function modify(c,t,caption,old,value){
  await t.d.command('修改样式');await t.d.observe(menu);
  const titles=await c.evaluate('Array.from(document.querySelectorAll('+q(menu+' button')+'),b=>b.ariaLabel)');
  assert.ok(titles.includes(caption),caption);
  t.log('modify',{caption,old,value,menu:titles.slice(0,6)});
  const item=menu+' button[aria-label='+q(caption)+']';
  await c.evaluate('document.querySelector('+q(item)+').scrollIntoView({block:"center",behavior:"instant"})');
  await t.click(item);await t.d.observe(field);
  assert.equal(await c.evaluate('document.querySelector('+q(field)+').value'),String(old));
  await c.valueOf(field,String(value));
  assert.equal(await c.evaluate('(()=>{const form=document.querySelector(".form-popover");return form.scrollHeight<=form.clientHeight&&form.scrollWidth<=form.clientWidth})()'),true);
  await t.idle();await c.shot('priority-'+caption.split(' ')[0]);
  await t.edit(()=>t.click('.form-popover form button[type=submit]'));
}
export const priority=c=>checkShared(c,'priority');
export const digit=c=>checkShared(c,'0001');
async function checkShared(c,method){
  const key='style-'+method;
  const t=await open(c,named[0],key,(body,parts)=>{stylePrioritySample(parts,method);return body});
  const original=await snapshot(t,linkedStyles);
  assert.equal(original[0].priority,46);assert.equal(original[0].link,linkedStyles[1]);assert.equal(original[1].link,linkedStyles[0]);
  const table=t.word.blocks.find(b=>b.type==='table');
  assert.equal(table.styleId??table.tableFormat?.styleId,linkedStyles[2]);
  const paragraphs=w=>w.blocks.filter(b=>b.type==='paragraph').map(b=>[b.styleId,b.text,b.runs.map(r=>r.styleId)]);
  const verify=async(stage,expected)=>{
    const state=await snapshot(t,linkedStyles),word=await t.d.word();
    assert.deepEqual(state,expected);
    assert.deepEqual(paragraphs(word),paragraphs(t.word));
    assert.equal(word.settings.values.stylePaneSortMethod,method);
    const links=word.numbering.abstracts.filter(r=>r.styleLink||r.numberingStyleLink);
    assert.ok(links.some(r=>r.styleLink===linkedStyles[3]));
    assert.ok(links.some(r=>r.numberingStyleLink===linkedStyles[3]));
    const latent=word.latentStyles.exceptions.find(s=>s.name===linkedStyles[0]);
    assert.equal(latent.priority,46);
    t.log(stage,{priorities:state.map(o=>o.priority),links:links.map(r=>[r.id,r.styleLink,r.numberingStyleLink]),latent,table:table.id});
  };
  await verify('baseline',original);
  const priorities=method==='priority'?[-4,-2,-3,-1]:[2,4,3,5];
  await modify(c,t,'TransferNote · 段落',46,priorities[0]);
  const first=original.map((style,i)=>i===0?{...style,priority:priorities[0]}:style);
  await verify('ui',first);await t.round(phase=>verify('ui '+phase,phase==='undo'?original:first));
  await t.edit(()=>t.test.edit({kind:'document.batch',commands:linkedStyles.slice(1).map((id,i)=>styleUpdate(id,priorities[i+1]))}));
  const final=original.map((style,i)=>({...style,priority:priorities[i]}));
  await verify('agent',final);await t.round(phase=>verify('agent '+phase,phase==='undo'?first:final));
  const order=async stage=>{
    await t.d.observe(action('查找命令')+':enabled');
    await t.d.command('修改样式');await t.d.observe(menu);
    const rows=await c.evaluate('Array.from(document.querySelectorAll('+q(menu+' button')+'),b=>b.ariaLabel)');
    const expected=['TransferNote · 段落','StationTable · 表格','ReadingEmphasis · 字符','StationSequence · 编号'];
    assert.deepEqual(rows.filter(label=>expected.includes(label)),expected);
    const indexes=expected.map(label=>rows.indexOf(label)),normal=rows.indexOf('Normal · 段落');
    if(method==='priority')assert.deepEqual(indexes,[0,1,2,3]);
    else assert.ok(normal>=0 && normal<indexes[0]);
    t.log(stage,{first:rows.slice(0,5),last:rows.slice(-5),indexes,normal});
    await c.shot(key+'-'+stage);await t.d.press('Escape','Escape',27);await t.idle();
  };
  await order('sorted');
  const {changed,b}=await t.save();
  assert.deepEqual(changed,styleParts);checkStyleParts(b,priorities);
  await verify('reopened',final);
  const edit='button.document-mode[aria-label="编辑"]';
  if(await c.evaluate('Boolean(document.querySelector('+q(edit)+'))'))await t.click(edit);
  await order('cold');
  await t.click(ribbon+' [data-office-tab="home"]');
  const quick=ribbon+' .word-quick-styles';
  await t.click(quick+' button[aria-label="样式图库"]:enabled');
  await t.d.observe('.word-paragraph-gallery');
  const tiles=await c.evaluate('Array.from(document.querySelectorAll('+q(quick+' [data-word-style-tile]')+'),b=>b.dataset.wordStyleTile)');
  const gallery=await c.evaluate('Array.from(document.querySelectorAll(".word-paragraph-gallery [data-word-paragraph-style]"),b=>b.dataset.wordParagraphStyle).filter(Boolean)');
  const definitions=(await t.d.word()).styleSheet.styles;
  const levels=ids=>ids.map(id=>definitions.find(s=>s.id===id)?.priority??Infinity);
  t.log('gallery',{tiles,priorities:levels(tiles),first:gallery.slice(0,6),count:gallery.length});
  assert.ok(tiles.length>=2 && gallery.includes('TransferNote') && gallery.includes('Normal'));
  for(const ids of [tiles,gallery]){
    const values=levels(ids);
    assert.ok(values.every((n,i)=>!i||values[i-1]<=n),JSON.stringify(ids));
  }
  assert.equal(gallery.indexOf('TransferNote')<gallery.indexOf('Normal'),method==='priority');
  await c.shot(key+'-gallery');
  c.passed('WM-17 '+method);
}
export async function fixOrder(c){
  const t=await open(c,vendor[0],'priority-order');
  const ids=['1','3','2'],start=await snapshot(t,ids);
  assert.deepEqual(start.map(x=>x.priority),[0,0,0]);
  const check=async(step,values)=>{
    const styles=await snapshot(t,ids);
    assert.deepEqual(styles,start.map((s,i)=>({...s,priority:values[i]})));
    t.log(step,{values,ids});
  };
  await modify(c,t,'Normal · 段落',0,7);
  await t.round(phase=>check('first '+phase,[phase==='undo'?0:7,0,0]));
  await t.edit(()=>t.test.edit({kind:'document.batch',commands:[styleUpdate('3',8),styleUpdate('2',9)]}));
  await t.round(phase=>check('last '+phase,phase==='undo'?[7,0,0]:[7,8,9]));
  const {changed,a,b}=await t.save();
  for(const name of changed.filter(n=>n.endsWith('/')))assert.equal((a[name]??b[name]).length,0);
  assert.deepEqual(changed.filter(n=>!n.endsWith('/')),['word/styles.xml']);
  const match=(e,pattern)=>strFromU8(e['word/styles.xml']).match(pattern)?.length??0;
  assert.equal(match(a,/<w:(?:qFormat|semiHidden)\b[^>]*\/>\s*<w:uiPriority/gu),3);
  assert.equal(match(b,/<w:uiPriority\b[^>]*\/>\s*<w:(?:qFormat|semiHidden)/gu),3);
  await check('reopened',[7,8,9]);await c.shot('style-order-cold');
  c.passed('WM-17 vendor');
}
