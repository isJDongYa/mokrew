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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strToU8,strFromU8} from 'fflate';
import {session,book} from './check-docx-shape-drawing-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {arrangePictures} from './docx-picture-arrangement-fixture.mjs';

export const samples=[...book,'docx-72-berth-route.png'];
const source='word/media/image1.png',portrait='word/media/upright.png',origin='word/media/before.png';
const rels='word/_rels/document.xml.rels',settings='word/settings.xml';
const dialog='dialog.word-picture-batch[open]';
const field=name=>dialog+' [aria-label="'+name+'"]';
const row=id=>dialog+' [data-source="'+id+'"]';
const menu=label=>'.menu [role=menuitem][aria-label="'+label+'"]';
const toolsMenu={batchSizeTools:'图片批量改尺寸',batchSelectTools:'图片批量压缩',batchCropTools:'图片批量裁剪'};
const tasks={batchCrop:'裁剪',batchTurn:'旋转',batchSize:'修改尺寸',batchSelect:'压缩体积'};
const storedBytes=file=>unzipSync(readFileSync(file));
const near=(a,b,t=.015)=>assert.ok(Math.abs(a-b)<t,a+' / '+b);

export async function mixedPictures(c,name,mode){
  const bitmap=await c.evaluate(`(()=>{
    const canvas=document.createElement('canvas');canvas.width=320;canvas.height=640;
    const g=canvas.getContext('2d');
    const gradient=g.createLinearGradient(32,32,290,560);
    gradient.addColorStop(0,'#2465bb');gradient.addColorStop(.7,'#28df76');gradient.addColorStop(1,'#fa6020');
    g.fillStyle=gradient;g.fillRect(32,32,256,576);
    return canvas.toDataURL().split(',')[1];
  })()`);
  const rel=(id,name)=>'<Relationship Id="'+id+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/'+name+'"/>';
  probe(c,name).prepare((xml,parts)=>{
    parts[portrait]=Buffer.from(bitmap,'base64');
    let add=rel('rPresentation','upright.png');
    const edit=mode==='batchDiscard'||mode==='batchKeep';
    if(edit){
      parts[origin]=readFileSync(join(c.project,samples[1]));add+=rel('rPhoto','before.png');
      parts[settings]=strToU8(strFromU8(parts[settings]).replace('</w:settings>',
        '<w14:discardImageEditingData w14:val="'+Number(mode==='batchDiscard')+'"/></w:settings>'));
    }
    parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',add+'</Relationships>'));
    let i=0;
    return arrangePictures(xml)
      .replaceAll('cx="1651000" cy="762000"','cx="762000" cy="1524000"')
      .replaceAll('<a:blip r:embed="rId10"/>',blip=>{
        ++i;if(i===3)return '<a:blip r:embed="rPresentation"/>';
        if(i!==1)return blip;
        const content=edit?'<a:blip r:embed="rId10"><a:extLst><a:ext uri="BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B">'+
          '<a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a14:imgLayer r:embed="rPhoto">'+
          '<a14:imgEffect><a14:brightnessContrast bright="25000" contrast="0"/></a14:imgEffect></a14:imgLayer>'+
          '</a14:imgProps></a:ext></a:extLst></a:blip>':blip;
        return content+'<a:srcRect l="10000" r="10000" t="10000" b="10000"/>';
      });
  });
}

export async function checkPictureBatch(c){
  const route=process.env.MOKREW_DOCX_SCENARIO,key=route.replace(/Tools$/u,''),name=book[0];
  const file=join(c.project,name);
  const single=key==='batchSingle';
  if(!single)await mixedPictures(c,name,key);
  const initial=readFileSync(file),before=unzipSync(initial);
  const {d,t,note,wait,history,draw,list}=await session(c,route);
  const state=async()=>Promise.all((await list()).map(draw));
  const first=await state(),depth=(await d.status()).cursor;
  note('initial',{first,bytes:initial.length});
  const inspect=async label=>{
    const done=dialog+' .word-batch-list[aria-busy="false"]';
    await d.observe(done);
    const details=await d.node(dialog,`({range:n.querySelector('select').value,description:n.querySelector('output').textContent,
      rows:[...n.querySelectorAll('.word-batch-item')].map(row=>({id:row.dataset.source,checked:row.hasAttribute('data-checked'),
        detail:row.querySelector('span').textContent,visible:!!row.querySelector('img').naturalWidth}))})`);
    note(label,{details});await c.shot(key+'-'+label);return details;
  };
  const show=async tag=>{
    if(toolsMenu[route]){
      await d.click('.document-ribbon:not([hidden]) [data-office-tab=tools]');
      await d.tool('图片批量处理');await d.click(menu(toolsMenu[route]));
    }else await d.selected();
    if(key==='batchRight'){
      const point=await c.mousePoint('.document-body .office-page [data-word-picture="1"] .word-picture-surface');
      for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
        {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
      await d.observe(menu('图片压缩'));await c.shot(key+'-context-'+tag);await d.click(menu('图片压缩'));
    }else if(key==='batchRotateAll'){
      await d.tool('旋转');await d.click(menu('旋转所有图片'));
    }else if(!toolsMenu[route]&&tasks[key]){
      await d.tool('批量处理图片');await d.click(menu(tasks[key]));
    }else if(!toolsMenu[route])await d.tool('图片压缩');
    await d.observe(dialog);
    const original=await inspect('open-'+tag);
    assert.equal(original.rows.length,single?1:3);
    assert.equal(original.range,(toolsMenu[route]||['batchCrop','batchSize','batchTurn','batchRotateAll'].includes(key))?'all':'current');
    await d.observe(field('应用')+':enabled');
    if(key==='batchAll')await d.change(field('范围'),'all');
    if(['batchSelect','batchCrop','batchSize','batchTurn'].includes(key)){
      await d.change(field('范围'),'all');
      await d.click(row(2)+' input[type=checkbox]');
    }
    if(key==='batchSize')await d.change(field('宽度（厘米）'),'3.6');
    if(key==='batchCrop')await d.change(row(1)+' input[type=number]','25');
    if(key==='batchTurn')await d.change(field('旋转方向'),tag==='cancel'?'90':'-90');
    if(key==='batchKeep'||key==='batchDiscard'){
      const keep=key==='batchKeep';
      assert.deepEqual(await d.node(field('丢弃裁剪区和原始编辑数据'),'[n.checked,n.disabled]'),[!keep,!keep]);
    }
    const data=await inspect('preview-'+tag);
    if(key==='batchSelect'){
      assert.deepEqual(data.rows.map(r=>r.checked),[true,false,true]);
      assert.match(data.rows[2].detail,/320 × 640 → 160 × 320 px/u);
    }
    return data;
  };
  await show('cancel');await d.press('Escape','Escape',27);
  await c.until(()=>d.node(dialog,'!n'),'cancel without mutation');
  await wait(depth);assert.deepEqual(await state(),first);assert.deepEqual(readFileSync(file),initial);
  const preview=await show('confirm');await d.click(field('应用')+':enabled');await wait(depth+1);
  await d.idle();const current=await state();note('changed',{current});
  assert.notDeepEqual(current,first);
  const selected=preview.rows.filter(r=>r.checked).map(r=>r.id);
  for(const [i,item] of current.entries()){
    const old=first[i];
    if(!selected.includes(item.id)){assert.deepEqual(item,old);continue}
    assert.equal(item.anchorParagraphId,old.anchorParagraphId);assert.equal(item.placement,old.placement);
    if(key==='batchSize'){
      near(item.width,3.6*72/2.54,.06);near(item.width/item.height,old.width/old.height);assert.equal(item.lockAspect,true);
    }else if(key==='batchCrop'){
      near(item.width,item.height);
      if(i===0)near(item.crop.left,25*(1-380/920));
      if(i===2)near(item.crop.top,25);
    }else if(key==='batchTurn'||key==='batchRotateAll')assert.equal(item.rotation,key==='batchTurn'?270:90);
    else{
      const {width,height}=item.pictureSources.preview;
      const scale=key==='batchDiscard'?.4:.5;
      assert.deepEqual([width,height],i===2?[160,320]:[920*scale,380*scale]);
      if(key==='batchDiscard'){
        assert.equal(item.pictureSources.original,undefined);
        assert.ok(Object.values(item.crop??{}).every(value=>value===0));
      }else{
        assert.deepEqual(item.crop,old.crop);
        assert.deepEqual(item.pictureSources.original,old.pictureSources.original);
      }
      assert.deepEqual(item.anchor,old.anchor);
      assert.equal(item.horizontalOffset,old.horizontalOffset);assert.equal(item.verticalOffset,old.verticalOffset);
      assert.equal(item.width,old.width);assert.equal(item.height,old.height);
    }
  }
  await c.shot(key+'-applied');
  await history('撤销',depth);assert.deepEqual(await state(),first);
  await history('重做',depth+1);assert.deepEqual(await state(),current);
  assert.deepEqual(readFileSync(file),initial);
  await t.reopen();const restored=await state();assert.deepEqual(restored,current);
  const saved=storedBytes(file);
  if(key==='batchKeep'||key==='batchDiscard'){
    assert.deepEqual(saved[settings],before[settings]);
    assert.deepEqual(saved[origin],key==='batchKeep'?before[origin]:undefined);
  }
  if(!single&&key!=='batchAll')assert.deepEqual(saved[source],before[source]);
  if(key==='batchAll'){
    assert.equal(current[0].resourceId,current[1].resourceId);
    assert.equal(saved[source],undefined);
  }
  if(key==='batchSelect'||key==='batchAll'){
    const bytes=saved[current[2].resourceId];
    const alpha=await c.evaluate(`(async()=>{
      const image=new Image();image.src="data:image/png;base64,${Buffer.from(bytes).toString('base64')}";await image.decode();
      const g=document.createElement("canvas").getContext("2d");g.drawImage(image,0,0);
      return [g.getImageData(1,1,1,1).data[3],g.getImageData(55,66,1,1).data[3]];
    })()`);
    assert.deepEqual(alpha,[0,255]);note('transparent',{alpha});
  }
  note('reopened',{restored,bytes:readFileSync(file).length,media:Object.entries(saved).filter(([k])=>k.startsWith('word/media/')).map(([k,b])=>[k,b.length])});
  await c.shot(key+'-reopened');c.passed(route);
}
