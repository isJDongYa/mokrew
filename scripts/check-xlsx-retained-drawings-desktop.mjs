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
import {copyFileSync,existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {sha} from './xlsx-function-roundtrip.mjs';

const review='xlsx-04-tables-validation-review.xlsx',photo='xlsx-97-native-worksheet-images.xlsx';
export const retainedDrawingFixtures=[review,photo];
const grid='.worksheet-grid:not([hidden])',field='.worksheet-formula-editing > input:first-child';
const command=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
const tab=label=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(label)+']';
const drawing=label=>'.worksheet-drawing[data-drawing-name='+JSON.stringify(label)+']';
const rounded=drawing('圆角矩形'),curve=drawing('自由曲线'),target=drawing('Survey photo to replace');
const originalText='Review 5 · 17.6';

export async function checkRetainedDrawings({openOffice,reopenSavedOffice,activeDocument,host,ui,shot,until,evaluate,
  project,savedChecklistSamples,saveDocument,resize,toggleMax,mouseClick,mousePoint,call,passed}){
  const pause=async(ms=140)=>evaluate('new Promise(resolve=>setTimeout(resolve,'+ms+'))');
  const shown=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>shown(s),'visible '+s);
  const gone=s=>until(async()=>!await shown(s),'closed '+s);
  const tap=async s=>{await wait(s);await pause();await mouseClick(s);await pause()};
  const key=async(key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
    await pause();
  };
  const escape=()=>key('Escape',27);
  const state=async()=>{
    const {revision,cursor,dirty}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {revision,cursor,dirty};
  };
  const changed=async before=>{
    await until(async()=> (await state()).cursor===before.cursor+1,'one new edit after '+before.cursor);
    await pause();
    return state();
  };
  const source=name=>join(project,name);
  const trace={steps:[],sources:Object.fromEntries(retainedDrawingFixtures.map(file=>[file,sha(readFileSync(source(file)))]))};
  const record=async(id,data={})=>{
    await pause();
    await shot('retained-'+id);
    trace.steps.push({id,...await state(),...data});
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'retained.json'),JSON.stringify(trace,null,2)+'\n');
  };
  const history=async (id,cursor,undo,redo)=>{
    for(const [label,check,postfix,expected] of [['撤销',undo,'undo',cursor-1],['重做',redo,'redo',cursor]]){
      await tap('.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
      await until(async()=> (await state()).cursor===expected,id+' '+postfix);
      await pause();
      await check();
      await record(id+'-'+postfix);
    }
  };
  const keep=(file,name)=>{if(savedChecklistSamples)copyFileSync(file,join(savedChecklistSamples,name))};
  const mouse=(type,point,button='left')=>call('Input.dispatchMouseEvent',
    {type,...point,button,buttons:type==='mouseReleased'?0:button==='right'?2:1,clickCount:type==='mouseMoved'?0:1});
  const draw=async(selector,points,cancel=false)=>{
    await wait(selector);
    const start=await mousePoint(selector);
    await mouse('mousePressed',start);
    const offset=([x,y])=>({x:start.x+x,y:start.y+y});
    for(const p of points)await mouse('mouseMoved',offset(p));
    if(cancel){
      await wait('.sheet-shape-placement');
      await record('curve-draft');
      await escape();
      await gone('.sheet-shape-placement');
    }
    await mouse('mouseReleased',offset(points.at(-1)));
    await pause();
  };
  async function edit(file){
    await openOffice(file,grid);
    if(!await shown(field))await tap('.document-mode[aria-label="编辑"]');
    await wait(field);
  }
  async function rowImage(){
    const before=await state();
    const row=grid+' [data-axis="row"][data-index="5"]';
    await tap(row);
    const point=await mousePoint(row);
    await mouse('mousePressed',point,'right');
    await mouse('mouseReleased',point,'right');
    const menu='[role=menu] [aria-label="输出单元格为图片"]';
    await wait(menu);
    await record('row-menu');
    await tap(menu);
    const dialog='.sheet-picture-import[open]',save=dialog+' button[aria-label="保存图片"]:not(:disabled)';
    await wait(save);
    const info=await evaluate('('+((el)=>{
      const canvas=el.querySelector('canvas');
      return {area:el.querySelector('[aria-label="选区"]').value,label:el.querySelector('strong').innerText,
        width:canvas.width,height:canvas.height,preview:canvas.toDataURL().split(',')[1]};
    })+')('+ui(dialog)+')');
    const {preview,...details}=info;
    assert.equal(details.area,'5:5');
    assert.match(details.label,/A5:F5/u);
    assert.ok(details.width>500&&details.height>10);
    await record('row-preview',details);
    const directory=join(project,'row-output');mkdirSync(directory);
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:directory});
    try{
      await tap(save);
      await gone(dialog);
      const file=join(directory,'Review-A5-F5.png');
      await until(()=>existsSync(file),'exported Review row 5');
      const bytes=readFileSync(file);
      assert.equal(bytes.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
      assert.equal(bytes.readUInt32BE(16),details.width);
      assert.equal(bytes.readUInt32BE(20),details.height);
      assert.equal(sha(bytes),sha(Buffer.from(preview,'base64')));
      keep(file,'Review-A5-F5.png');
      await record('row-export',{image:sha(bytes)});
    }finally{await call('Page.setDownloadBehavior',{behavior:'default'})}
    assert.deepEqual(await state(),before);
    assert.equal(sha(readFileSync(source(review))),trace.sources[review]);
  }
  async function place(preset){
    await tap(tab('插入'));
    await tap(command('形状'));
    const tile='.sheet-shape-gallery [data-preset="'+preset+'"]';
    await wait(tile);
    await evaluate(ui(tile)+'.scrollIntoView({block:"nearest"})');
    await record(preset+'-gallery');
    await tap(tile);
    await wait(grid+'.is-placing-shape');
  }
  async function geometry(){
    await wait(rounded+' .sheet-drawing-shape[data-preset="roundRect"]');
    const shape=await evaluate('('+((node)=>{
      const rect=node.getBoundingClientRect(),style=getComputedStyle(node);
      const path=node.querySelector('svg path');
      return {text:node.textContent,fill:path.getAttribute('fill'),outline:path.getAttribute('stroke'),
        path:path.getAttribute('d'),radius:style.borderTopLeftRadius,
        width:Math.round(rect.width),height:Math.round(rect.height)};
    })+')('+ui(rounded+' .sheet-drawing-shape')+')');
    assert.equal(shape.text,originalText);
    assert.equal(shape.fill.toLowerCase(),'#bfdbec');
    assert.ok(parseFloat(shape.radius)>0&&shape.width>100&&shape.height>40,JSON.stringify(shape));
    return shape;
  }
  async function stroke(){
    const path=curve+' .sheet-drawing-shape svg path';
    await wait(path);
    const d=await evaluate(ui(path)+'.getAttribute("d")');
    assert.ok(d.split('L').length>=5,d);
    return d;
  }
  async function shapes(){
    const cell=ref=>grid+' td[data-cell="'+ref+'"]';
    await tap(cell('C5'));
    const before=await state();
    await place('roundRect');
    await draw(cell('H5'),[[62,24],[168,74]]);
    const created=await changed(before);
    await record('shape-insert');
    await history('shape',created.cursor,()=>gone(rounded),()=>wait(rounded));
    const editor=rounded+' textarea.sheet-shape-edit';
    await tap(rounded);
    await key('F2',113);
    await wait(editor);
    await call('Input.insertText',{text:originalText});
    await record('shape-text');
    await key('Enter',13);
    await gone(editor);
    const edited=await changed(created);
    const shape=await geometry();
    await tap(rounded);
    await key('F2',113);
    await wait(editor);
    await call('Input.insertText',{text:'discard'});
    await escape();
    await gone(editor);
    await wait(rounded+'.office-active-object');
    assert.deepEqual(await geometry(),shape);
    assert.deepEqual(await state(),edited);
    await record('text-escape',{shape});
    await history('text',edited.cursor,async()=>{
      await wait(rounded);
      assert.equal(await evaluate(ui(rounded+' .sheet-drawing-shape')+'.textContent'),'');
    },async()=>assert.deepEqual(await geometry(),shape));
    const restored=await state();
    await place('scribble');
    const points=[[27,18],[56,63],[77,21],[112,58],[145,25],[178,84]];
    await draw(cell('H11'),points,true);
    await gone(grid+'.is-placing-shape');
    assert.ok(!await shown(curve));
    assert.deepEqual(await state(),restored);
    await record('curve-escape',{shape:await geometry()});
    await tap(command('形状'));
    await tap('.sheet-shape-gallery [data-preset="scribble"]');
    await wait(grid+'.is-placing-shape');
    await draw(cell('H11'),points);
    const added=await changed(restored);
    const d=await stroke();
    await record('curve-applied',{path:d});
    await history('curve',added.cursor,async()=>{
      await gone(curve);assert.deepEqual(await geometry(),shape);
    },async()=>assert.equal(await stroke(),d));
    await saveDocument();
    keep(source(review),'shapes.xlsx');
    await reopenSavedOffice(review,grid);
    assert.deepEqual(await geometry(),shape);
    assert.equal(await stroke(),d);
    await record('shapes-reopen',{shape,path:d});
  }
  async function crop(){
    await toggleMax(false);await edit(photo);
    const read=async()=>{
      const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
      const {anchor,crop={}}=content.workbook.sheets[0].drawings.find(item=>item.name==='Survey photo to replace');
      return {anchor,crop};
    };
    const frame=target+' .worksheet-crop-frame';
    const drag=async()=>{
      await tap(command('裁剪图片'));
      await draw(frame+' [data-x="left"][data-y="center"]',[[9,0],[22,0]]);
    };
    await tap(target);
    await tap(tab('图片工具'));
    const before=await state(),sourceImage=await read();
    await drag();
    await record('crop-draft',{sourceImage});
    await escape();
    await gone(frame);
    await wait(target+'.office-active-object .worksheet-drawing-handle');
    assert.deepEqual(await state(),before);
    assert.deepEqual(await read(),sourceImage);
    await record('crop-escape',{sourceImage});
    await drag();
    await tap('.worksheet-crop-actions button[aria-label="应用裁剪"]');
    const cropped=await changed(before);
    const image=await read();
    assert.ok(image.crop.left>0&&image.anchor.width<sourceImage.anchor.width);
    await record('crop-applied',{image});
    await history('crop',cropped.cursor,async()=>assert.deepEqual(await read(),sourceImage),
      async()=>assert.deepEqual(await read(),image));
    await saveDocument();
    keep(source(photo),'cropped.xlsx');
    await reopenSavedOffice(photo,grid);
    const restored=await read();
    assert.deepEqual(restored,image);
    await wait(target+' img');
    await record('crop-reopen',{image:restored});
  }
  try{
    await resize(1728,1080);
    await edit(review);
    await rowImage();
    await shapes();
    await crop();
    passed('06 X02 X03 retained local row image, shapes, freehand drawing, crop and Escape');
  }catch(error){
    console.error('Retained drawing status',await state().catch(()=>null),await evaluate('[...document.querySelectorAll("dialog[open],.menu,[data-drawing-name],.worksheet-grid")].map(e=>[e.className,e.dataset.drawingName,e.innerText?.slice(0,160)])'));
    await shot('retained-failure');
    throw error;
  }
}
