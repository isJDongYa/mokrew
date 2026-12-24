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
import {mkdtempSync,readFileSync,readdirSync,writeFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {loadImage,createCanvas} from '@napi-rs/canvas';
import {unzipSync} from 'fflate';
import {session,book} from './check-docx-shape-drawing-desktop.mjs';
import {mixedPictures} from './check-docx-picture-batch-desktop.mjs';

export {book};
export const register=['docx-32-river-gate-asset-register.docx'];
const title={picturesAll:'导出文档内图片',picturesUnique:'导出文档内图片',picturesList:'导出图片',
  picturesPng:'导出并改格式',picturesJpeg:'导出并改格式',picturesRename:'导出并重命名',picturesVisible:'PNG',
  picturesLetter:'加文字',picturesWatermark:'加水印',picturesProof:'图片批量加水印'};
const dialog='dialog.word-picture-batch[open]',picker='.path-picker[open]';
const field=label=>dialog+' [aria-label="'+label+'"]';
const menu=label=>'.menu [role^=menuitem][aria-label="'+label+'"]';
const hash=data=>createHash('sha256').update(data).digest('hex');
const images=parts=>Object.entries(parts).filter(([name])=>name.startsWith('word/media/')).map(([name,bytes])=>[name,hash(bytes)]).sort();
const dimensions=async bytes=>{
  const image=await loadImage(bytes);
  const canvas=createCanvas(image.width,image.height),g=canvas.getContext('2d');
  g.drawImage(image,0,0);
  const samples=g.getImageData(0,0,image.width,image.height).data;
  return {width:image.width,height:image.height,pixel:hash(samples),corner:[...samples.slice(0,4)],samples};
};

export async function checkPictureOutput(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,all=key==='picturesAll',unique=key==='picturesUnique';
  const single=key==='picturesVisible',rename=key==='picturesRename',jpeg=key==='picturesJpeg';
  const mark=key==='picturesWatermark'||key==='picturesProof',letter=key==='picturesLetter';
  const tools=all||unique||key==='picturesProof',convert=jpeg||key==='picturesPng';
  const name=all?register[0]:book[0],path=join(c.project,name);
  const folder=mkdtempSync(join(c.project,'pictures-'));
  const file=name=>join(folder,name),listFiles=()=>readdirSync(folder).sort();
  const existing=rename||mark?'North-07.png':'unchanged.png';
  const guard=Buffer.from('unchanged test file');writeFileSync(file(existing),guard);
  if(!all)await mixedPictures(c,name,key);
  const initial=readFileSync(path),parts=unzipSync(initial),original=images(parts);
  const {d,t,note,wait,history,draw}=await session(c,key,name);
  const read=async()=>{
    const items=[];
    let offset=0;
    do{
      const page=await t.read({scope:'drawings',offset,limit:60});
      items.push(...page.items);offset=page.nextOffset;
    }while(offset);
    return items;
  };
  const first=await read(),depth=(await d.status()).cursor;
  assert.equal(first.length,all?123:3);
  const current=await draw('1');
  note('initial',{name,first,resources:original,current});
  const open=async tag=>{
    if(tools){
      await d.click('.document-ribbon:not([hidden]) [data-office-tab=tools]');
      await d.tool('图片批量处理');
    }else{
      await d.selected();
      if(single){
        const point=await c.mousePoint('.document-body .office-page [data-word-picture="1"] .word-picture-surface');
        for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
          {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
        await d.observe(menu('另存为图片'));
        await d.click(menu('另存为图片'));
      }else await d.tool('批量处理图片');
    }
    await d.observe(menu(title[key]));await c.shot(key+'-entry-'+tag);
    await d.click(menu(title[key]));await d.observe(dialog);
    if(unique)await d.click(field('按源文件去重'));
    if(key==='picturesList')await d.click(dialog+' [data-source="2"] input[type=checkbox]');
    if(jpeg)await d.change(field('导出格式'),'image/jpeg');
    if(mark||letter){
      await d.change(field('文字'),letter?'F24':'QA 2026');
      await d.change(field('位置'),letter?'north-west':'south-east');
      await d.change(field('字号（像素）'),letter?'36':'26');
      await d.change(field('不透明度（%）'),letter?'100':'45');
    }
    if(mark||rename){
      await d.change(field('命名规则'),'numbered');await d.change(field('文件名前缀'),'North');
      await d.change(field('起始序号'),'7');await d.change(field('序号间隔'),'3');
    }
    await d.observe(field('导出…')+':enabled');
    await d.observe(dialog+' .word-batch-list[aria-busy=false]');
    const info=await d.node(dialog,`({summary:n.querySelector('output').textContent,
      details:[...n.querySelectorAll('[data-checked] span')].map(i=>i.textContent)})`);
    note('preview-'+tag,info);
    if(all)assert.match(info.summary,/123 \/ 123 · 123 个源文件 · 123 个文件/u);
    if(unique)assert.match(info.summary,/3 \/ 3 · 2 个源文件 · 2 个文件/u);
    if(mark||rename)assert.deepEqual(info.details.map(t=>t.split(' · ')[0]),['North-07.png','North-10.png','North-13.png']);
    if(single)assert.match(info.details[0],/736 × 304 px/u);
    await c.shot(key+'-preview-'+tag);
    await d.click(field('导出…'));
    const address=picker+' .path-picker-toolbar input';
    await d.observe(picker+' .path-picker-list[aria-busy=false]');
    await d.node(address,'(n.value='+JSON.stringify(folder)+',n.form.requestSubmit())');
    await c.waitForFolder(folder);
    if(single)await d.change(picker+' .path-picker-details input','cropped.png');
    await c.shot(key+'-picker-'+tag);
  };
  const unchanged=async()=>{
    assert.deepEqual(readFileSync(path),initial);assert.deepEqual(await read(),first);
    await wait(depth);assert.deepEqual(readFileSync(file(existing)),guard);
  };
  await open('cancel');await d.press('Escape','Escape',27);
  await c.until(()=>d.node(picker,'!n'),'cancel destination');
  assert.deepEqual(listFiles(),[existing]);await unchanged();
  await open('write');await d.click(picker+' .path-picker-accept:enabled');
  await c.until(()=>d.node(picker,'!n'),'write picture copies');
  await unchanged();
  const names=listFiles().filter(f=>f!==existing),results=[];
  assert.equal(names.length,all?123:unique||key==='picturesList'?2:single?1:3);
  if(mark||rename)assert.deepEqual(names,['North-07-2.png','North-10.png','North-13.png']);
  for(const [i,name]of names.entries()){
    const data=readFileSync(file(name)),id=unique||key==='picturesList'?(i===0?1:3):i+1;
    const source=id===3?'word/media/upright.png':'word/media/image1.png';
    const {samples,...measure}=await dimensions(data);
    const row={name,sha256:hash(data),...measure};
    if(single){
      assert.equal(name,'cropped.png');assert.deepEqual([measure.width,measure.height],[736,304]);
      const complete=await dimensions(parts[source]);
      for(let y=0;y<304;y++)assert.deepEqual(samples.slice(y*736*4,(y+1)*736*4),complete.samples.slice(((38+y)*920+92)*4,((38+y)*920+92+736)*4));
    }else if(all)assert.deepEqual([measure.width,measure.height],[420,224]);
    else if(mark||letter){
      const complete=await dimensions(parts[source]);
      const {width,height}=measure;
      assert.deepEqual([width,height],[complete.width,complete.height]);
      const bounds=[width,height,0,0];let difference=0;
      for(let offset=0;offset<samples.length;offset+=4){
        if(![0,1,2,3].some(c=>samples[offset+c]!==complete.samples[offset+c]))continue;
        const x=offset/4%width,y=Math.floor(offset/4/width);
        ++difference;bounds[0]=Math.min(bounds[0],x);bounds[1]=Math.min(bounds[1],y);bounds[2]=Math.max(bounds[2],x);bounds[3]=Math.max(bounds[3],y);
      }
      assert.ok(difference>100);
      if(letter)assert.ok(bounds[3]<height/2);else assert.ok(bounds[1]>height/2);
      Object.assign(row,{bounds,difference});
    }else if(convert){
      assert.equal(name.endsWith(jpeg?'.jpg':'.png'),true);
      if(jpeg)assert.equal(data.subarray(0,3).toString('hex'),'ffd8ff');
      else assert.equal(data.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
      if(id===3)assert.deepEqual(measure.corner,jpeg?[255,255,255,255]:[0,0,0,0]);
    }else assert.equal(row.sha256,hash(parts[source]));
    results.push(row);
    if(!all||i===0||i===names.length-1)copyFileSync(file(name),join(c.savedChecklistSamples,name));
  }
  if(all)assert.deepEqual(results.map(row=>row.sha256).sort(),original.map(row=>row[1]).sort());
  note('exports',{results,bytesUnchanged:true,cursor:depth});
  // The export made no edit. Exercise an independent, explicit edit and save.
  await d.selected();await d.tool('替代文本');
  await d.observe('.form-popover form');
  const alt='Image review '+key;
  await d.node('.form-popover form','(n.querySelector(\'[aria-label="图片说明"]\').value='+JSON.stringify(alt)+',n.requestSubmit())');
  await wait(depth+1);const changed=await draw('1');assert.equal(changed.alt,alt);
  await history('撤销',depth);assert.deepEqual(await draw('1'),current);
  await history('重做',depth+1);assert.deepEqual(await draw('1'),changed);
  await t.reopen();assert.deepEqual(await draw('1'),changed);
  assert.deepEqual(images(unzipSync(readFileSync(path))),original);
  note('reopened',{changed,resources:original});
  await c.shot(key+'-reopened');c.passed(key);
}
