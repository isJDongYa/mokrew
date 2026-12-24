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
// MOKREW_XLSX_SCENARIO=retainedPictures MOKREW_XLSX_SCENARIO_ONLY=1
// Use the workbook and image from the XLSX fixture directory under MOKREW_TEST1_DIR.
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {sha} from './xlsx-function-roundtrip.mjs';

const file='xlsx-04-tables-validation-review.xlsx';
const picture='AZinc.png';
export const retainedPictureFixtures=[file,picture];

// Fail closed. Never invoke display capture, the system clipboard or the
// host download picker. Real image data and worksheet operations stay intact.
export async function blockWorksheetCapture(evaluate){
  const info=await evaluate(`(()=>{
    const media=navigator.mediaDevices;
    const stats=window.__sheetDisplayTest={calls:0,bridged:'sheetCapture' in window.mokrew};
    if(media){
      const old=Object.getOwnPropertyDescriptor(media,'getDisplayMedia');
      Object.defineProperty(media,'getDisplayMedia',{configurable:true,value:async()=>{
        stats.calls++;throw new Error('Worksheet attempted display capture');
      }});
      stats.restore=()=>{if(old)Object.defineProperty(media,'getDisplayMedia',old);else delete media.getDisplayMedia};
    }
    return {calls:stats.calls,bridged:stats.bridged};
  })()`);
  assert.deepEqual(info,{calls:0,bridged:false});
}
export async function checkWorksheetCapture(evaluate){
  const info=await evaluate(`(()=>{
    const stats=window.__sheetDisplayTest;
    stats.restore?.();delete window.__sheetDisplayTest;
    return {calls:stats.calls,bridged:stats.bridged||'sheetCapture' in window.mokrew};
  })()`);
  assert.deepEqual(info,{calls:0,bridged:false});
  console.log('Worksheet screen capture guard',JSON.stringify(info));
  return info;
}

export async function checkRetainedPictures(context){
  const {openOffice,gridValue,saveDocument,reopenSavedOffice,evaluate,ui,until,hit,activeDocument,host,pressEnter,resize,
    shot,savedChecklistSamples,project,call}=context;
  const sample=join(project,picture);
  const source=join(project,file);
  const image=readFileSync(sample);
  const grid='.worksheet-grid:not([hidden])';
  const names='.worksheet-formula-editing > input:first-child';
  const cell=ref=>grid+' td[data-cell="'+ref+'"]';
  const popup='dialog[open]';
  const control=name=>popup+' [aria-label="'+name+'"]';
  const command=name=>'.document-ribbon button[aria-label="'+name+'"]:not(:disabled)';
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),'visible '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{await hit(s,s);await frames()};
  const field=label=>evaluate(ui(control(label))+'.value');
  const tab=id=>tap('.document-ribbon [data-office-tab="'+id+'"]');
  const close=async label=>{
    await tap(control(label));
    await until(async()=>!await visible(popup),'dismiss '+label);
  };
  const status=async()=>{
    const {cursor,dirty,revision}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {revision,cursor,dirty,sha256:sha(readFileSync(source))};
  };
  const trace={source:sha(readFileSync(source)),azinc:sha(image),steps:[]};
  const record=async(name,details={})=>{
    await frames();await shot('retained-'+name);
    const state=await status();
    const entry={name,...state,...details};trace.steps.push(entry);
    console.log('retained '+JSON.stringify(entry));
    return state;
  };
  const writeTrace=()=>{
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'retained.json'),JSON.stringify(trace,null,2)+'\n');
  };
  const fill=async(label,text)=>evaluate('(()=>{const f='+ui(control(label))+';f.value='+JSON.stringify(text)+';f.dispatchEvent(new Event("input",{bubbles:true}))})()');
  const launch=async(menu,action)=>{
    await tab('tools');await tap(command(menu));
    await tap('[role=menu] button[aria-label="'+action+'"]:not(:disabled)');
    await wait(popup);
  };
  const recognize=async table=>{
    await launch('图片识别',table?'图片转为表格':'图片提取文字');
    const selector=control('添加本机图片');
    await wait(selector);
    const {root}=await call('DOM.getDocument',{depth:0});
    const {nodeId}=await call('DOM.querySelector',{nodeId:root.nodeId,selector});
    assert.ok(nodeId);
    await call('DOM.setFileInputFiles',{nodeId,files:[sample]});
    await until(()=>evaluate(ui(selector)+'?.files?.[0]?.name==="AZinc.png"'),'local input is AZinc');
    await tap(control('开始本机识别'));
    await until(()=>evaluate('!'+ui(control('开始本机识别'))+'?.disabled'),'Vision completed',90_000);
    assert.equal(await evaluate(ui(selector)+'.files.length'),0);
    const target=control(table?'A1':'校对文字');
    assert.ok(await visible(target),await evaluate(ui(popup+' output')+'?.textContent'));
    assert.equal(await evaluate(ui(popup)+'.scrollWidth<='+ui(popup)+'.clientWidth+1'),true);
  };
  const png=async(key,data)=>{
    assert.equal(data.type,'image/png');
    const bytes=Buffer.from(data.base64,'base64');
    const raster=await loadImage(bytes);
    const {width,height}=raster;
    const ctx=createCanvas(width,height).getContext('2d');
    ctx.drawImage(raster,0,0);
    const {data:pixels}=ctx.getImageData(0,0,width,height);
    assert.ok(width>10&&height>10&&pixels.some((v,i)=>i%4!==3&&v<90)&&pixels.some((v,i)=>i%4!==3&&v>190));
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,key+'.png'),bytes);
    return {mime:data.type,width,height,sha256:sha(bytes),filename:data.filename};
  };
  const value='Zinc1 · A · 3\nZinc2 · A · 8';
  const checkH24=async()=>{
    // Multiline cell text can be clipped by the original row height.
    // Read the complete value through the same Agent projection on reopen.
    const id=await activeDocument();
    const {content}=await host.runtime.dispatch('document.preview',{id,view:'xlsx-agent-ast',
      selector:{scope:'cell',sheetId:'workbook:sheet:1',cell:'H24'}});
    assert.equal(content.xlsx.cell.value,value);
    const display=await gridValue('Review','H24');
    assert.match(display,/Zinc/iu);
    return {astValue:content.xlsx.cell.value,display};
  };
  try{
    await resize(1810,980);await openOffice(file,grid);
    await blockWorksheetCapture(evaluate);
    if(!await visible(names))await tap('.document-mode[aria-label="编辑"]');
    await wait(names);await pressEnter(names,'C5');await wait(cell('C5')+'.worksheet-active-cell');
    await evaluate(`(()=>{
      const local=window.__retainedImages={copies:0,exports:0};
      const clip=navigator.clipboard;
      const create=URL.createObjectURL,blobs=new Map();
      URL.createObjectURL=function(blob){
        const url=create.call(URL,blob);
        if(blob.type==='image/png')blobs.set(url,blob);
        return url;
      };
      const prior=Object.getOwnPropertyDescriptor(clip,'write'),click=HTMLAnchorElement.prototype.click;
      const collect=async(blob,filename)=>{
        const reader=new FileReader();
        const base64=await new Promise((resolve,reject)=>{
          reader.onload=()=>resolve(reader.result.split(',')[1]);reader.onerror=reject;reader.readAsDataURL(blob)
        });
        return {type:blob.type,base64,filename};
      };
      Object.defineProperty(clip,'write',{configurable:true,value:async items=>{
        local.copies++;
        local.clip=await collect(await items[0].getType('image/png'));
      }});
      HTMLAnchorElement.prototype.click=function(){
        if(!this.download||!this.href.startsWith('blob:'))return click.call(this);
        local.exports++;
        local.download=collect(blobs.get(this.href),this.download);
      };
      local.restore=()=>{
        if(prior)Object.defineProperty(clip,'write',prior);else delete clip.write;
        URL.createObjectURL=create;
        HTMLAnchorElement.prototype.click=click;
        delete window.__retainedImages;
      };
    })()`);
    const before=trace.initial=await status();
    await recognize(false);
    const recognized=await field('校对文字');
    assert.match(recognized,/Zinc|Key|Batch|Score/iu);
    await record('recognition',{recognized});
    await fill('校对文字','Discard this uncommitted correction');await fill('插入位置','H24');
    await close('取消');
    assert.deepEqual(await record('text-cancel'),before);
    await recognize(true);
    const table=await evaluate('Array.from('+ui(popup+' table.sheet-range-preview')+'.rows,r=>Array.from(r.cells,t=>t.querySelector("input")?.value))');
    await record('table-preview',{table});
    assert.ok(table.length>=2&&table[0].length>=2&&table.every(r=>r.length===table[0].length),JSON.stringify(table));
    await close('取消');
    assert.deepEqual(await record('table-cancel'),before);

    await pressEnter(names,'A5:F5');
    // The name box anchors the range at its first cell.
    await wait(cell('A5')+'.worksheet-active-cell');
    const selected=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(grid+' td[aria-selected=true]')+'), t=>t.dataset.cell)');
    assert.deepEqual(selected,['A5','B5','C5','D5','E5','F5']);
    trace.selection=selected;
    await tab('home');await tap(command('复制选项'));await tap('[role=menuitem][aria-label="复制为图片"]');
    await close('确定');
    await until(()=>evaluate('Boolean(window.__retainedImages.clip)'),'the clipboard receives a PNG');
    const clipboard=await png('copy',await evaluate('window.__retainedImages.clip'));
    assert.deepEqual(await record('copy',{clipboard}),before);

    const output=async()=>{
      await launch('批量插图','输出单元格为图片');
      await wait(control('保存图片')+':not(:disabled)');
      const range=await field('选区');
      const format=await field('输出格式'),quality=await field('输出品质');
      assert.deepEqual([range,format,quality],['A5:F5','png','2']);
      const size=await evaluate('(()=>{const c='+ui(popup+' canvas')+';return [c.width,c.height]})()');
      return {range,format,quality,size};
    };
    const preview=await output();
    await record('range-preview',{preview});
    await close('取消');
    assert.equal(await evaluate('window.__retainedImages.exports'),0);
    assert.deepEqual(await record('range-cancel'),before);
    assert.deepEqual(await output(),preview);
    await close('保存图片');
    const exported=await png('range',await evaluate('window.__retainedImages.download'));
    assert.deepEqual([exported.width,exported.height],preview.size);
    assert.match(exported.filename,/A5-F5\.png$/u);
    assert.deepEqual(await evaluate('[window.__retainedImages.copies,window.__retainedImages.exports]'),[1,1]);
    assert.deepEqual(await record('range-export',{exported}),before);

    await recognize(false);await fill('校对文字',value);await fill('插入位置','H24');
    assert.deepEqual(await record('corrected',{destination:'H24',value}),before);
    await close('确认插入');
    await until(async()=>(await status()).cursor===before.cursor+1,'one transaction for the reviewed text');
    await pressEnter(names,'H24');await wait(cell('H24')+'.worksheet-active-cell');
    const committed=await record('inserted',await checkH24());assert.ok(committed.dirty);
    await saveDocument();await record('saved');
    if(savedChecklistSamples)copyFileSync(source,join(savedChecklistSamples,'reviewed.xlsx'));
    await reopenSavedOffice(file,grid);
    await record('reopened',await checkH24());
    trace.capture=await checkWorksheetCapture(evaluate);
    await evaluate('window.__retainedImages.restore()');
    writeTrace();
    console.log('Retained image tools passed');
  }catch(error){
    await shot('retained-failure').catch(()=>{});
    console.log('retained failed',await evaluate('document.querySelector("dialog[open] output")?.textContent'));
    writeTrace();throw error;
  }
}
