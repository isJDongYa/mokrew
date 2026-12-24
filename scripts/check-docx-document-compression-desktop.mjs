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
import {copyFileSync,mkdtempSync,readFileSync,readdirSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {unzipSync} from 'fflate';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

export const fixtures=['docx-01-operations-handbook.docx'];
const [name]=fixtures;
const png='word/media/image1.png';
const pane='dialog.word-picture-batch[open][aria-label="文件压缩"]';
const field=text=>pane+' [aria-label='+JSON.stringify(text)+']';
const picker='.path-picker[open]',filename=picker+' .path-picker-details input';
const accept=picker+' .path-picker-accept:enabled';
const ribbon='.document-ribbon:not([hidden]) ';
const menu=ribbon+'.office-file-menu';
const apply=field('另存压缩副本…')+':enabled';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const picture=w=>w.blocks.find(b=>b.type==='image'&&b.drawingId==='1');
const geometry=p=>Object.fromEntries(['drawingId','anchor','anchorParagraphId','placement','width','height','crop',
  'rotation','verticalOffset','horizontalOffset'].map(k=>[k,p[k]]));
async function compareRaster(before,after,percent){
  const image=await loadImage(Buffer.from(before)),result=await loadImage(Buffer.from(after));
  assert.deepEqual([image.width,image.height],[920,380]);
  const w=result.width,h=result.height;
  assert.deepEqual([w,h],[Math.round(920*percent/100),Math.round(380*percent/100)]);
  const rgba=source=>{
    const canvas=createCanvas(w,h),g=canvas.getContext('2d');
    g.imageSmoothingQuality='high';g.drawImage(source,0,0,w,h);
    return g.getImageData(0,0,w,h).data;
  };
  const a=rgba(image),b=rgba(result);
  let delta=0,ink=0;
  for(let i=0;i<b.length;i++){
    delta+=Math.abs(a[i]-b[i]);
    if(i%4===0&&b[i+3]>200&&Math.min(...b.slice(i,i+3))<150)ink++;
  }
  const error=delta/b.length;
  assert.ok(error<8&&ink>100,JSON.stringify({error,ink}));
  return {w,h,ink,error,bytes:after.length,sha256:hash(after)};
}

async function compress(c,tools){
  const key=tools?'tool-compression':'file-compression';
  const d=await layoutRibbonScenario(c,key,name),guard=assertTestCopy(c.project,name);
  const original=await d.status(),before=readFileSync(join(c.project,name)),parts=unzipSync(before);
  const anchor=geometry(picture(d.original));
  const project=tools?mkdtempSync(join(c.project,'compression-')):c.project;
  const initial=readdirSync(project).sort();
  const read=(s,k='textContent')=>c.evaluate(c.ui(s)+'?.'+k);
  const has=s=>c.evaluate('!!'+c.ui(s));
  let visits=0;
  const shot=step=>c.shot(key+'-'+step);
  const outputPath=async()=>{
    await d.click(apply);
    await c.waitForFolder(c.project);
    assert.equal(await read(filename,'value'),name.slice(0,-5)+'-压缩.docx');
    if(project!==c.project){
      const path=picker+' .path-picker-toolbar input';
      await c.evaluate('(()=>{const e='+c.ui(path)+';e.value='+JSON.stringify(project)+';e.form.requestSubmit()})()');
      await c.waitForFolder(project);
    }
  };
  const ready=async()=>{
    await d.observe(pane+' .word-batch-list[aria-busy=false]');await d.idle();
    const message=await read(pane+' .word-settings-error');
    assert.equal(message,'');
    await d.observe(apply);
    const summary=await read(pane+' .word-batch-summary'),details=await read(pane+' .word-batch-item span');
    const sizes=summary.match(/原文件 (\d+) B · 预计副本 (\d+) B/u);
    assert.ok(sizes,summary);assert.equal(+sizes[1],before.length);
    const result={summary,details,size:+sizes[2],method:await read(field('压缩方式'),'value'),percent:+await read(field('像素尺寸（%）'),'value')};
    d.note('estimate',result);return result;
  };
  const show=async()=>{
    if(tools){await d.tab('tools');await d.button('文件压缩')}
    else{
      await d.click(menu);
      const items=await c.evaluate('Array.from(document.querySelectorAll(".word-file-commands [role=menuitem]"),n=>n.ariaLabel)');
      assert.ok(items.indexOf('备份与恢复')>=0);assert.equal(items.indexOf('文件压缩'),items.indexOf('备份与恢复')+1);
      await shot('entry-'+(++visits));await d.click('.word-file-commands [aria-label="文件压缩"]');
    }
    const state=await ready();
    assert.equal(state.method,'pictures');assert.equal(state.percent,50);
    assert.equal(await read(field('范围'),'value'),'all');
    assert.match(state.details,/920 × 380 → 460 × 190 px/u);
    return state;
  };
  const change=async(label,value)=>{await c.valueOf(field(label),value);return ready()};
  const intact=async()=>{
    assert.equal(guard.check(),guard.hash);
    const info=await c.host.runtime.dispatch('document.status',{id:original.id});
    assert.equal(info.revision,original.revision);assert.equal(info.dirty,original.dirty);
  };
  await show();await shot('defaults');
  await change('压缩方式','all');await outputPath();
  await d.click(picker+' [aria-label="取消"]');await d.observe(pane);
  await d.press('Escape','Escape',27);
  await c.until(async()=>!await has(pane),'cancel compression');
  await intact();assert.deepEqual(readdirSync(project).sort(),initial);
  const reports=[];
  for(const method of tools?['pictures','all']:['pictures']){
    let plan=await show();
    if(method==='all')plan=await change('压缩方式','all');
    // Use the same pixel dimensions in both modes. If the first encoding
    // grows this input, keep the warning and choose a smaller scale.
    if(reports.length)plan=await change('像素尺寸（%）',reports[0].percent);
    else if(plan.size>=before.length){
      assert.match(plan.summary,/体积未减小/u);
      plan=await change('像素尺寸（%）',25);
    }
    assert.equal(plan.method,method);assert.ok(plan.size<before.length);
    await shot(method+'-estimate');await outputPath();
    const leaf=method+'-compressed.docx',path=join(project,leaf);
    const setName=async value=>{
      await c.evaluate(c.ui(filename)+'.select()');await d.typing(value);
      assert.equal(await read(filename,'value'),value);await d.click(accept);
    };
    if(!tools){
      await setName(name);
      const message=await c.until(()=>read(picker+' .path-picker-error:not([hidden])'),'source replacement blocked');
      assert.match(message,/保留原稿/u);await intact();
    }
    await setName(leaf);
    await c.until(async()=>!await has(picker)&&(await d.status()).path===path,'open new compressed copy');
    await d.observe('.document-body .office-page');await d.idle();
    const saved=readFileSync(path),data=unzipSync(saved);
    const media=Object.keys(data).filter(k=>k.startsWith('word/media/'));assert.equal(media.length,1);
    const raster=await compareRaster(parts[png],data[media[0]],plan.percent);
    assert.equal(saved.length,plan.size);
    const files=Object.keys(data).sort();
    for(const part of Object.keys(parts)){
      if(![png,'word/document.xml','word/_rels/document.xml.rels','[Content_Types].xml'].includes(part))
        assert.deepEqual(data[part],parts[part],part);
    }
    const model=await d.word();
    assert.deepEqual(geometry(picture(model)),anchor);
    assert.deepEqual(model.blocks.map(b=>b.text),d.original.blocks.map(b=>b.text));
    const paper=await d.pageState();
    assert.deepEqual(paper.map(p=>[p.width,p.height,p.sample]),d.initial.map(p=>[p.width,p.height,p.sample]));
    const report={...plan,leaf,path,raster,files,anchor,paper,sha256:hash(saved)};
    d.note(method+'-output',report);reports.push(report);
    if(c.savedChecklistSamples)copyFileSync(path,join(c.savedChecklistSamples,leaf));
    await shot(method+'-opened');await intact();
    const edit='button.document-mode[aria-label="编辑"]';
    if(await has(edit))await d.click(edit);
    const token='〔可编辑副本〕',title=model.blocks[0].text;
    await d.choose(0);await d.typing(token);
    await d.roundtrip(w=>w.blocks[0].text===title,w=>w.blocks[0].text===title+token);
    await c.saveDocument();await intact();
    const {id}=await d.status();
    const tab='.tab[data-document-id='+JSON.stringify(id)+']';
    await d.click(tab+' .tab-close');
    await c.until(async()=>!await has(tab),'closed edited compressed copy');
    // In a multi-copy run the adjacent tab can be the preceding copy.
    if(await c.activeDocument()!==original.id)
      await d.click('.tab[data-document-id='+JSON.stringify(original.id)+'] button.title');
    await c.until(async()=>await c.activeDocument()===original.id,'return to intact input');
    await c.host.runtime.dispatch('document.discard',{id});
    await d.click(menu);await d.click('.word-file-recent button[aria-label='+JSON.stringify(leaf)+']');
    await c.until(async()=>(await d.status()).path===path,'cold open compressed file');
    await d.observe('.document-body .office-page');await d.idle();
    const cold=await d.word();assert.notEqual(await c.activeDocument(),id);
    assert.equal(cold.blocks[0].text,title+token);
    assert.deepEqual(geometry(picture(cold)),anchor);
    assert.equal(hash(unzipSync(readFileSync(path))[media[0]]),raster.sha256);
    d.note(method+'-cold',{path,id:await c.activeDocument(),text:cold.blocks[0].text});
    await shot(method+'-cold');
    await d.click('.tab[data-document-id='+JSON.stringify(original.id)+'] button.title');
    await c.until(async()=>await c.activeDocument()===original.id,'return to source');
    await d.observe('.document-body .office-page');await d.idle();await intact();
  }
  assert.deepEqual(readdirSync(project).sort(),[...initial,...reports.map(r=>r.leaf)].sort());
  if(tools){
    const [pictures,whole]=reports;
    assert.deepEqual(whole.raster,pictures.raster);assert.deepEqual(whole.files,pictures.files);
    assert.ok(whole.size<pictures.size);
  }
  d.finish(tools?'V045':'F061');
}
export const fileCompression=c=>compress(c,false);
export const toolCompression=c=>compress(c,true);
