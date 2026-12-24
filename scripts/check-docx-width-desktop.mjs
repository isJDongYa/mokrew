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
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const rightFiles = ['docx-01-operations-handbook.docx'];
export const sectionFiles = [...rightFiles, 'docx-11-section-caret.docx'];
const ribbon = '.document-ribbon:not([hidden]) ';
const input = side => '.word-centimeters input[aria-label="' + side + '（厘米）"]';
const cm = value => Number((value * 2.54 / 72).toFixed(2));
const margins = (w, index) => ['top','bottom','left','right'].map(key => cm(w.sections[index].pageLayout.margins[key]));

async function prepare(context, name, ruler = false) {
  const { evaluate, call, until } = context;
  const driver = await setupWordRibbon(context, name);
  const { click, idle, word, line, observe, press, status, roundtrip } = driver;
  const original = await word();
  const block = i => line(original.blocks[i].id.split(':').at(-1));
  const values = () => evaluate('Array.from(document.querySelectorAll(".word-centimeters input"), i=>[i.valueAsNumber,i.disabled])');
  const view = async (section, disabled = false) => {
    const expect = margins(await word(), section);
    await until(async () => {
      const all = await values();
      return all.length===4 && all.every(([value, muted],i) => muted===disabled && (disabled || expect[i] === value));
    }, 'selection and all four controls in section ' + section).catch(async error => {
      console.error(JSON.stringify({section, expect, disabled, values:await values(), cursor:await driver.cursor()}));
      await context.shot('margin-fields-failure');
      throw error;
    });
    return values();
  };
  const type = async (side, value, key = 'Enter') => {
    await click(input(side)+':enabled');
    await evaluate('document.querySelector('+JSON.stringify(input(side))+').select()');
    await call('Input.insertText', {text:String(value)});
    await press(key,key,key==='Enter'?13:27);
  };
  const apply = async (section, side, value) => {
    const before = await word(), start = await status();
    const change = ['上','下','左','右'].indexOf(side);
    const target = before.sections.map((_,index) => margins(before,index));
    target[section][change] = value;
    const matches = w => target.every((expected,index) => margins(w,index).every((cell,i) => cell===expected[i]));
    await type(side,value);
    await until(async()=>matches(await word()),'commit '+side+' to '+value);
    assert.equal((await status()).cursor,start.cursor+1);
    await roundtrip(w=>w.sections.every((_,index)=>margins(w,index).every((cell,i)=>cell===margins(before,index)[i])),matches);
    await idle();
  };
  if (ruler) {
    await click(ribbon+'[data-office-tab="view"]');
    if (!await evaluate('!!document.querySelector(".word-ruler-x:not([hidden]) [data-word-ruler-margin=left]:not([hidden])")'))
      await click(ribbon+'button[aria-label="标尺"]');
    await observe('.word-ruler-x:not([hidden]) [data-word-ruler-margin=left]:not([hidden])');
  }
  await click(ribbon+'[data-office-tab="layout"]');
  return {...driver, original, block, view, values, type, apply};
}

function geometry({evaluate}, p) {
  return evaluate('(' + (selector => {
    const para = document.querySelector(selector), paper = para.closest('.office-page');
    const style = getComputedStyle(paper);
    const left = parseFloat(style.paddingLeft), right = parseFloat(style.paddingRight);
    const ruler = document.querySelector('.word-ruler-x:not([hidden]) [data-word-ruler-margin=left]:not([hidden])');
    const iter = document.createTreeWalker(para, NodeFilter.SHOW_TEXT);
    const lines = [];
    for (let t=iter.nextNode(); t; t=iter.nextNode()) for (let i=0;i<t.length;i++) {
      const range = new Range(); range.setStart(t,i); range.setEnd(t,i+1);
      const r = range.getBoundingClientRect();
      if (!lines.length || Math.abs(lines.at(-1).top-r.top)>6) lines.push({top:r.top,text:''});
      lines.at(-1).text += t.data[i];
    }
    return {left,right,width:paper.offsetWidth-left-right,
      ruler:ruler ? {pt:Number(ruler.ariaValueNow),x:parseFloat(ruler.style.left)} : null,
      lines:lines.map(l=>l.text)};
  }).toString()+')('+JSON.stringify(p)+')');
}

export async function checkDocxT158(context) {
  const {shot,saveDocument,reopenSavedOffice,toggleMax,passed} = context;
  for(const [i,name] of sectionFiles.entries()) {
    if(i) await toggleMax(false);
    const {original,block,view,apply,clickGlyph,word,record,idle} = await prepare(context,name,true);
    const p=block(i?1:4);
    await clickGlyph(p,2); await view(0);
    const before=await geometry(context,p);
    if(!i) assert.equal(margins(original,0)[2],2.16);
    await apply(0,'左',2.50);
    await clickGlyph(p,2);await view(0);await idle();
    const after=await geometry(context,p);
    assert.ok(after.left>before.left && after.width<before.width);
    assert.ok(after.ruler.x>before.ruler.x);
    assert.equal(cm(after.ruler.pt),2.50);
    assert.ok(Math.abs(after.ruler.pt*4/3-after.left)<.2);
    await shot('t158-'+i+'-ruler');
    let other;
    if(i) {
      const q=block(6);
      await clickGlyph(q,2);await view(1);await idle();
      other=await geometry(context,q);
      assert.equal(cm(other.ruler.pt),margins(original,1)[2]);
      await shot('t158-section-two');
      await clickGlyph(p,2);await view(0);
    }
    await saveDocument();await reopenSavedOffice(name,p);
    const result=await word();
    assert.equal(margins(result,0)[2],2.50);
    if(i)assert.deepEqual(margins(result,1),margins(original,1));
    assert.deepEqual(result.blocks.map(b=>b.text),original.blocks.map(b=>b.text));
    const reopened=await geometry(context,p);
    assert.ok(Math.abs(reopened.left-after.left)<.2);
    await shot('t158-'+i+'-reopen');
    record('t158-'+i,name,{before,after,other,reopened});
  }
  passed('DOCX-T-158 left origin, body, per-section ruler and fields, history and reopen');
}

export async function checkDocxT159(context) {
  const {shot,saveDocument,reopenSavedOffice,passed,evaluate} = context;
  const [name]=rightFiles;
  const {original,p,view,apply,type,clickGlyph,word,record,idle,status}=await prepare(context,name);
  await clickGlyph(p,2);await view(0);
  const before=await geometry(context,p);
  await apply(0,'右',2.32);
  await clickGlyph(p,2);await view(0);
  const decimal=await geometry(context,p);
  assert.ok(decimal.right>before.right && decimal.width<before.width);
  await shot('t159-decimal');
  const cursor=(await status()).cursor, bad=[];
  for(const value of [-1,20.87]) {
    await type('右',value);await idle();
    const notice=await evaluate('document.querySelector("#notice")?.textContent');
    await view(0);
    assert.equal((await status()).cursor,cursor);
    assert.equal(margins(await word(),0)[3],2.32);
    const now=await geometry(context,p);
    assert.equal(now.width,decimal.width);
    assert.deepEqual(now.lines,decimal.lines);
    assert.match(notice,value<0 ? /不能为负数/ : /边距/);
    bad.push({value,notice,now});
    await shot('t159-invalid-'+Math.abs(value));
  }
  await type('右',4,'Escape');await view(0);
  assert.equal((await status()).cursor,cursor);
  await apply(0,'右',12.25);
  const narrow=await geometry(context,p);
  assert.ok(narrow.lines.length>decimal.lines.length,JSON.stringify({narrow,decimal}));
  assert.notEqual(narrow.lines.at(-1),decimal.lines.at(-1));
  assert.equal(narrow.lines.join(''),original.blocks[4].text);
  await shot('t159-last-line');
  await saveDocument();await reopenSavedOffice(name,p);
  const reopened=await geometry(context,p);
  assert.deepEqual(reopened.lines,narrow.lines);
  assert.equal(margins(await word(),0)[3],12.25);
  await shot('t159-reopened');
  record('t159-right',name,{before,decimal,bad,narrow,reopened});
  passed('DOCX-T-159 decimal, negative, excessive total, line wrapping and reopen');
}

export async function checkDocxT160(context) {
  const {shot,toggleMax,saveDocument,reopenSavedOffice,passed}=context;
  for (const [i,name] of sectionFiles.entries()) {
    if(i)await toggleMax(false);
    const {original,view,apply,clickGlyph,block,word,record,select,status}=await prepare(context,name);
    const first=block(i?1:4), second=i?block(6):first;
    if(i) {
      await clickGlyph(second,2);
      await apply(1,'左',2.60);
      await view(1);
    }
    const prepared=await word(), cursor=(await status()).cursor;
    const checks=[];
    for(const reverse of [true,false]) {
      await clickGlyph(first,1);await view(0);
      const selection=await select(first,second,0,14,reverse);
      if(!i)assert.equal(selection.length,14);
      else assert.ok(selection.length>14);
      const disabled=await view(0,true);
      await shot('t160-'+i+'-'+reverse+'-selected');
      const back=[];
      for(const index of i ? (reverse?[0,1]:[1,0]) : [0]) {
        await clickGlyph(index?second:first,2);
        back.push(await view(index));
      }
      checks.push({reverse,selection,disabled,back});
      await shot('t160-'+i+'-'+reverse+'-collapsed');
    }
    assert.deepEqual(await word(),prepared);
    assert.equal((await status()).cursor,cursor);
    if(i) {
      await saveDocument();await reopenSavedOffice(name,first);
      const reopened=await word();
      assert.deepEqual(margins(reopened,0),margins(original,0));
      assert.equal(margins(reopened,1)[2],2.60);
    }
    record('t160-'+i,name,{checks,cursor});
  }
  passed('DOCX-T-160 14 characters and cross-section selection in both directions, restore all four values');
}
