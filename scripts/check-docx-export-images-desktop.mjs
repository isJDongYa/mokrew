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
import {copyFileSync,readFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {open,book,sha,q,ribbon} from './check-docx-story-paper-desktop.mjs';
export {book};
export const review=['docx-25-relief-valve-review.docx'];
const pane='.word-print-preview[data-word-image-export][open] ';
const papers=pane+'.word-print-sheets .word-print-paper';
const scope=pane+'[data-word-print-scope]',range=pane+'[data-word-print-range]';
const layout=pane+'[data-word-image-layout]',quality=pane+'[data-word-image-quality]',mark=pane+'[data-word-image-watermark]';
const submit=pane+'[data-word-print-export-images]:enabled';
const file='.word-file-menu',item=(root,label)=>root+' button[aria-label='+q(label)+']';
const command=item(file+' .word-file-commands','导出页面图片');
const sub=item(file+' .word-file-submenu:not([hidden])','原文输出图片');
const imageName=(name,suffix)=>name.replace(/\.docx$/u,'-'+suffix+'.png');
const pixels=async path=>{
  const bytes=readFileSync(path),picture=await loadImage(bytes),{width,height}=picture;
  const ctx=createCanvas(width,height).getContext('2d');
  ctx.drawImage(picture,0,0);
  const rgba=ctx.getImageData(0,0,width,height).data;
  const rows=Array.from({length:height},()=>0);
  let ink=0;
  for(let p=0;p<rgba.length;p+=4)if(rgba[p]<155&&rgba[p+3]>200){ink++;rows[Math.floor(p/4/width)]++}
  const first=rows.findIndex(x=>x>2),last=rows.findLastIndex(x=>x>2);
  assert.ok(ink>100&&first>=0&&last>first);
  return {width,height,first,last,ink,sha:sha(bytes),rgba};
};
const difference=(a,b,y=0)=>{
  const start=y*b.width*4;
  assert.equal(a.width,b.width);assert.ok(start+a.rgba.length<=b.rgba.length);
  let changed=0;
  for(let x=0;x<a.rgba.length;x+=4)if(Math.abs(a.rgba[x]-b.rgba[start+x])>18)changed++;
  return changed;
};

async function run(c,key,name){
  const t=await open(c,name,key),{idle,d,click,log}=t;
  const revised=name===review[0];
  const block=t.word.blocks[revised?1:4],para='.document-body .office-page p[data-paragraph='+q(block.id)+']';
  const note=revised?'Image proof ':'输出复核',text=note+block.text;
  const visible=s=>c.evaluate('!!'+c.ui(s)+'?.offsetWidth');
  const read=s=>c.evaluate(c.ui(s)+'.value');
  const change=(selector,value)=>c.evaluate('(()=>{const field='+c.ui(selector)+';field.value='+q(value)+';field.dispatchEvent(new Event("input",{bubbles:true}))})()');
  const shot=tag=>c.shot(key+'-'+tag);
  const pngs=()=>readdirSync(c.project).filter(x=>x.endsWith('.png')).sort();
  const generated=pngs();
  const state=async()=>{
    const w=await d.word(),s=await d.status();
    return {revision:s.revision,dirty:s.dirty,cursor:s.cursor,source:sha(readFileSync(join(c.project,name))),
      text:w.blocks.find(b=>b.id===block.id)?.text,changes:w.revisions,comments:w.comments};
  };
  await d.clickGlyph(para,0);await t.edit(()=>d.typing(note));
  await t.round(async(_stage,index)=>assert.equal((await state()).text,index?text:block.text));
  const edited=await state();assert.ok(edited.dirty);
  if(revised){assert.equal(edited.changes.length,8);assert.equal(edited.comments.length,1)}
  log('draft',{edited});
  const hover=async()=>{
    await click(ribbon+' .office-file-menu');await d.observe(command);
    await c.evaluate(c.ui(command)+'.scrollIntoView({block:"nearest"})');await idle();
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await c.mousePoint(command)});
    await d.observe(sub);await idle();
  };
  const ready=async count=>{
    await d.observe(submit);
    await c.until(()=>c.evaluate('document.querySelectorAll('+q(papers)+').length'+(count?'==='+count:'>0')),'preview page count');
    await idle();
    const sides=await c.evaluate('Array.from(document.querySelectorAll('+q(papers)+'),n=>({label:n.dataset.wordPrintLabel,page:n.dataset.wordPrintPage,footer:n.querySelector("footer")?.innerText,text:n.querySelector(".office-page")?.innerText,stamp:n.querySelector(".word-print-watermark")?.textContent}))');
    const prefs={scope:await read(scope),range:await read(range),quality:await read(quality),layout:await read(layout),watermark:await read(mark)};
    const directory=await c.evaluate(c.ui(pane+'.word-image-path')+'.textContent');
    log('preview',{sides,prefs,directory});
    return {sides,prefs,directory};
  };
  const close=async()=>{await click(item(pane,'关闭'));await idle();assert.deepEqual(await state(),edited)};
  const choose=async cancel=>{
    await click(item(pane,'选择输出目录…'));await c.waitForFolder(c.project);
    await shot(cancel?'cancel':'choose');
    await click(cancel?item(d.picker,'取消'):d.picker+' .path-picker-accept:enabled');
    await c.until(async()=>!await visible(d.picker),'folder accepted or dismissed');
    await idle();
  };
  const exportPngs=async(tag,n)=>{
    const before=pngs();
    await click(submit);
    await c.until(async()=>await visible(submit)&&!!await c.evaluate(c.ui(pane+'.word-image-result')+'.textContent.match(/已保存|失败|[。]/u)?.[0]'),'image export result '+tag);
    const result=await c.evaluate(c.ui(pane+'.word-image-result')+'.textContent');
    const files=pngs().filter(x=>!before.includes(x));log(tag,{files,result});
    assert.equal(files.length,n,result);await shot(tag);
    const images=[];
    for(const file of files){
      const path=join(c.project,file);
      copyFileSync(path,join(c.savedChecklistSamples,file));
      const {rgba,...stats}=await pixels(path);
      log('PNG',{tag,file,stats});images.push({...stats,rgba});
    }
    assert.deepEqual(await state(),edited);
    return images;
  };
  if(!revised){
    await hover();await shot('hover');
    const save=item(file+' .word-file-commands','保存');
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await c.mousePoint(save)});
    await c.until(async()=>!await visible(sub),'leaving image submenu');
    await c.evaluate(c.ui(command)+'.focus()');await d.press('ArrowRight','ArrowRight',39);await d.observe(sub);
    await d.press('Escape','Escape',27);await idle();assert.ok(await visible(file));assert.ok(!await visible(sub));
    await d.press('Escape','Escape',27);await idle();assert.ok(!await visible(file));
    assert.deepEqual(pngs(),generated);assert.deepEqual(await state(),edited);log('hover and exit',{generated});
  }
  await hover();await click(sub);
  const all=await ready(revised?undefined:6);
  assert.ok(!await visible(pane+'[data-word-print-device]'));
  assert.deepEqual(all.prefs,{scope:'all',range:'',layout:'pages',quality:'1',watermark:''});
  assert.match(all.directory,/下载/u);await shot('defaults');
  await c.valueOf(scope,'range');await change(range,'0-2');await idle();
  assert.ok(!await visible(submit));assert.deepEqual(pngs(),generated);
  const query=revised?'1':'2,1';
  await change(range,query);
  const selected=await ready(revised?1:2);
  assert.deepEqual(selected.sides,all.sides.slice(0,selected.sides.length));
  if(!revised){
    assert.ok(selected.sides[1].text.includes(text));
    assert.match(selected.sides[1].text,/设备交接[\s\S]+写入交接备注[\s\S]+Echo Ink QA/u);
    assert.equal(selected.sides[1].page,'2');assert.ok(selected.sides[1].footer.includes('2'));
  }
  await choose(true);assert.match((await ready(selected.sides.length)).directory,/下载/u);
  await choose(false);assert.equal((await ready(selected.sides.length)).directory,c.project);
  await shot('range');await close();
  assert.deepEqual(pngs(),generated);
  await hover();await click(command);
  const reopened=await ready(selected.sides.length);
  assert.deepEqual(reopened,{...selected,directory:c.project});await shot('restored');
  const originals=await exportPngs('pages',selected.sides.length);
  if(!revised){
    const [a,b]=originals;
    assert.ok(a.width>1000&&a.height>1200&&a.height===b.height&&a.width===b.width);
    assert.ok(b.first<b.height*.18&&b.last>b.height*.9);
    await c.valueOf(layout,'long');
    const [long]=await exportPngs('long',1);
    assert.equal(long.width,a.width);assert.equal(long.height,a.height+b.height);
    const diff=[difference(a,long),difference(b,long,a.height)];
    log('page seams',{diff});assert.ok(diff.every(n=>n<a.width*a.height*.005));
    await change(mark,'内部复核');
    const watermarked=await ready(2);assert.ok(watermarked.sides.every(x=>x.stamp==='内部复核'));
    const [stamped]=await exportPngs('stamped',1);
    const stampPixels=difference(long,stamped);log('watermark',{stampPixels});assert.ok(stampPixels>1000);
    assert.equal(sha(readFileSync(join(c.project,imageName(name,'long')))),long.sha);
    await c.valueOf(quality,'0.5');await c.valueOf(layout,'pages');await change(mark,'');
    const compact=await exportPngs('compact',2);
    for(const [i,png] of compact.entries()){
      assert.equal(png.width,Math.round(originals[i].width/2));assert.equal(png.height,Math.round(originals[i].height/2));
      assert.ok(Math.abs(png.last*2-originals[i].last)<=4);
    }
    await c.valueOf(scope,'current');await c.valueOf(quality,'0.75');
    const current=await ready(1);
    assert.equal(current.sides[0].page,'2');assert.deepEqual(current.sides[0],selected.sides[1]);
    const [standard]=await exportPngs('current',1);
    assert.equal(standard.width,Math.round(b.width*.75));assert.equal(standard.height,Math.round(b.height*.75));
    assert.ok(Math.abs(standard.first-b.first*.75)<3);assert.ok(Math.abs(standard.last-b.last*.75)<3);
  }
  await close();await t.save();
  const saved=await d.word();assert.equal(saved.blocks.find(b=>b.id===block.id)?.text,text);
  assert.deepEqual(saved.revisions,edited.changes);assert.equal(saved.comments.length,edited.comments.length);
  log('saved',{digest:sha(readFileSync(join(c.project,name))),changes:saved.revisions.length});
  await shot('reopened');
  if(revised)c.passed('UI-V006');else c.passed('UI-F043','UI-F044','UI-V007','UI-V056');
}
export const checkImagePages=c=>run(c,'image-pages',book[0]);
export const checkImageReview=c=>run(c,'image-review',review[0]);

// Both documents have the same file name, but distinct paths, unsaved
// paragraph markers and export settings. Compare pixels, not just file names.
export function tabImages(c,{d,click,log,idle,selection,right,visible,marks,ids,folders,files}){
  const parent=item('.menu[role=menu]','输出转换'),child=item('.menu[role=menu]','转换为图片');
  const dir=i=>join(c.project,folders[i]);
  const outputs=i=>readdirSync(dir(i)).filter(n=>n.endsWith('.png')).sort();
  const read=selector=>c.evaluate(c.ui(selector)+'.value');
  const shot=label=>c.shot('tab-images-'+label);
  const close=async()=>{await click(item(pane,'关闭'));await idle()};
  const ready=async i=>{
    await d.observe(submit);await idle();
    const path=await c.evaluate(c.ui(pane+'.word-image-source')+'.title');
    const text=await c.evaluate('Array.from(document.querySelectorAll('+q(papers)+'),n=>n.innerText)');
    const state={path,scope:await read(scope),range:await read(range),layout:await read(layout),quality:await read(quality),
      folder:await c.evaluate(c.ui(pane+'.word-image-path')+'.textContent')};
    log('image source',{i,...state,pages:text.map(s=>s.slice(0,120))});
    assert.equal(path,files[i]);assert.ok(text[0].includes(marks[i]));assert.ok(!text.join('').includes(marks[1-i]));
    return state;
  };
  const select=async(i,mode='range')=>{
    await c.valueOf(scope,mode);
    if(mode==='range')await c.evaluate('(()=>{const entry='+c.ui(range)+';entry.value="1-2";entry.dispatchEvent(new Event("input",{bubbles:true}))})()');
    await d.observe(submit);
    await click(item(pane,'选择输出目录…'));await c.waitForFolder(dir(i));
    await click(d.picker+' .path-picker-accept:enabled');
    const state=await ready(i);
    assert.equal(state.scope,mode);assert.equal(state.folder,dir(i));
    return state;
  };
  const take=async(i,stage,n)=>{
    const old=outputs(i),other=outputs(1-i);
    await click(submit);
    await c.until(async()=>await visible(submit)&&outputs(i).length>=old.length+n,'output '+stage);
    const entries=outputs(i).filter(x=>!old.includes(x));assert.equal(entries.length,n);
    assert.deepEqual(outputs(1-i),other);await shot(stage);
    const images=[];
    for(const file of entries){
      const path=join(dir(i),file),image=await pixels(path);
      copyFileSync(path,join(c.savedChecklistSamples,stage+'-'+file));
      const {rgba,...stats}=image;
      log('image output',{i,stage,path,stats});images.push(image);
    }
    return images;
  };
  const hover=async i=>{
    await right(i);
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await c.mousePoint(parent)});
    await d.observe(child);
    const labels=await c.evaluate('Array.from('+c.ui(child)+'.closest("[role=menu]").querySelectorAll("button"),b=>b.ariaLabel)');
    assert.deepEqual(labels,['转换为图片']);log('tab submenu',{i,labels});
  };
  let reference,preferences;
  return {
    async activeFile(){
      await click(ribbon+' .office-file-menu');await click(command);
      assert.equal((await ready(0)).scope,'all');
      preferences=await select(0);
      reference=await take(0,'file',2);await close();
    },
    async tabs(para){
      const chosen=async()=>{
        await d.clickGlyph(para,1);await d.select(para,para,0,4,true);
        const value=await selection();assert.equal(value.direction,'backward');return value;
      };
      const expected=await chosen(),previous=[outputs(0),outputs(1)];
      await hover(0);await shot('nested');
      await d.press('Escape','Escape',27);await idle();
      assert.ok(await visible(parent));assert.ok(!await visible(child));await shot('parent');
      await d.press('Escape','Escape',27);await idle();assert.ok(!await visible(parent));
      assert.deepEqual([outputs(0),outputs(1)],previous);assert.deepEqual(await selection(),expected);
      await hover(0);await click(child);assert.deepEqual(await ready(0),preferences);
      const pair=await take(0,'background',2);
      const diff=pair.map((p,i)=>difference(reference[i],p));log('same source',{diff});
      assert.ok(diff.every(n=>n<reference[0].width*reference[0].height*.005));
      await c.valueOf(quality,'0.5');await c.valueOf(layout,'long');
      const [long]=await take(0,'background-long',1);
      assert.equal(long.width,Math.round(pair[0].width/2));assert.equal(long.height,Math.round((pair[0].height+pair[1].height)/2));
      await close();
      assert.equal(await c.activeDocument(),ids[1]);assert.deepEqual(await selection(),expected);
      const active=await chosen();await hover(1);await click(child);
      const defaults=await ready(1);assert.equal(defaults.scope,'all');assert.equal(defaults.quality,'1');assert.match(defaults.folder,/下载/u);
      await select(1,'current');
      const [second]=await take(1,'active',1);
      const changed=difference(pair[0],second);log('different source',{changed});assert.ok(changed>80);
      await close();assert.deepEqual(await selection(),active);assert.equal(await c.activeDocument(),ids[1]);
      await shot('return');
    },
  };
}
