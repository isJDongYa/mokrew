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
import { hash } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {existsSync,readFileSync,renameSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

const file='pdf-ui-visual-native-backgrounds-20261210.pdf';
export const pdfPageCaptureFixtures=[file];
const rounded='pdf-25-release-review-redaction-marks.pdf';
export const roundedArtFixtures=[rounded];
export const checkRoundedArt=ctx=>capture(ctx,rounded);
const stage='.pdf-stage[data-page="1"]';
const dialog='dialog.pdf-page-capture[open]';
const button=label=>'button[aria-label="'+label+'"]';
const reader='.document-reading-controls:not([hidden]) ';

export const checkPdfPageCaptureDesktop=ctx=>capture(ctx,file);
async function capture(ctx,file) {
  const {activeDocument,call,evaluate,hit,host,openOffice,project,resize,savedChecklistSamples:dir,shot,ui,until}=ctx;
  const path=join(project,file),original=readFileSync(path);
  await resize(1460,980);
  await openOffice(file,stage+' canvas.pdf-page');
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const initial=await status();
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:dir});
  const drag=(type,x,y)=>call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mouseReleased'?0:1,
    clickCount:type==='mouseMoved'?0:1});
  const key=async()=>{for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',
    {type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27})};
  const begin=async()=>{
    await hit('capture only PDF paper',reader+button('页面截图'));
    await until(()=>evaluate('!!'+ui('[data-pdf-drawing="capture-area"]')),'enter page capture');
    return evaluate(ui(stage)+'.getBoundingClientRect().toJSON()');
  };
  const points=async()=>until(()=>evaluate(`(()=>{
    const shape=${ui(stage+' .pdf-annotation-sketch polyline')};
    if(shape?.points.length===5)return Array.from(shape.points,p=>[p.x,p.y]);
  })()`),'measure the clipped rectangle');
  await hit('fit the source page',reader+button('适应整页'));
  const text=await until(()=>evaluate(`(()=>{
    const node=${ui(stage+' .pdf-text span')};
    if(!node?.textContent)return;
    const range=document.createRange();range.selectNodeContents(node);
    getSelection().removeAllRanges();getSelection().addRange(range);
    return getSelection().toString();
  })()`),'select the original native text');
  const box=await begin();
  const previousFocus=await evaluate('document.activeElement.getAttribute("aria-label")');
  await drag('mousePressed',box.x+box.width*.3,box.y+box.height*.2);
  await drag('mouseMoved',box.x+box.width*.6,box.y+box.height*.7);
  await points();
  await drag('mouseMoved',box.right+35,box.y+box.height*.8);
  const clamped=await points();
  assert.equal(Math.max(...clamped.map(p=>p[0])),1000);
  await shot('pdf-capture-crossing-paper-edge');
  await key();
  await drag('mouseReleased',box.right+35,box.y+box.height*.8);
  await until(()=>evaluate('!document.querySelector(".pdf-annotation-sketch,[data-pdf-drawing],.pdf-page-capture")'),
    'cancel the capture without leaving an overlay');
  assert.equal(await evaluate('getSelection().toString()'),text);
  assert.equal(await evaluate('document.activeElement.getAttribute("aria-label")'),previousFocus);
  await shot('pdf-capture-escape-restores-selection');
  const report=[];
  // Isolate the OS pasteboard. Capture the actual ClipboardItem passed to
  // write() and compare its PNG byte for byte with the downloaded file.
  await evaluate(`Object.defineProperty(navigator.clipboard,'write',{configurable:true,value:async items=>{
    if(items.length!==1||!(items[0] instanceof ClipboardItem))throw new Error('expected one PNG');
    const blob=await items[0].getType('image/png');
    window.pdfCapturePng=await new Promise(resolve=>{const r=new FileReader();
      r.onload=()=>resolve(r.result);r.readAsDataURL(blob)});
  }})`);
  try {
    for(const turn of [0,90]){
      if(turn){
        await hit('turn the viewing surface',reader+button('顺时针旋转视图'));
        await hit('fit the rotated paper',reader+button('适应整页'));
        await until(()=>evaluate('!!'+ui('[data-pdf-view-rotation="90"]')),'apply the quarter turn');
      }
      const page=await begin();
      const source={x:page.x+page.width*.12,y:page.y+page.height*.14};
      const to={x:turn?page.x+page.width*.84:page.right+35,y:page.y+page.height*.77};
      await drag('mousePressed',source.x,source.y);
      await drag('mouseMoved',page.x+page.width*.63,page.y+page.height*.47);
      await points();
      await drag('mouseMoved',to.x,to.y);
      const rect=await points();
      if(!turn)assert.equal(Math.max(...rect.map(p=>p[0])),1000);
      await drag('mouseReleased',to.x,to.y);
      const img=dialog+' img';
      const png=await until(()=>evaluate(ui(img)+'?.naturalWidth && '+ui(img)+'.src'),'render the selected PDF area');
      await shot('pdf-page-capture-'+turn);
      await hit('copy the selected region',dialog+' '+button('复制图片')+':enabled');
      await until(()=>evaluate('window.pdfCapturePng==='+JSON.stringify(png)),'copy only the preview PNG');
      const name=file.slice(0,-4)+'-1-region.png',dest=join(dir,name);
      await hit('save the same PNG',dialog+' '+button('保存图片')+':enabled');
      await until(()=>existsSync(dest)&&readFileSync(dest).length>0,'finish the cropped PNG download');
      const bytes=readFileSync(dest);
      assert.deepEqual(bytes,Buffer.from(png.split(',')[1],'base64'));
      const width=bytes.readUInt32BE(16),height=bytes.readUInt32BE(20);
      const {content}=await host.runtime.dispatch('document.preview',{id,page:1});
      const paper=content.pages[0];
      const w=turn?paper.height:paper.width,h=turn?paper.width:paper.height;
      const span=i=>Math.max(...rect.map(p=>p[i]))-Math.min(...rect.map(p=>p[i]));
      assert.ok(Math.abs(width-w*2*span(0)/1000)<2,JSON.stringify({width,w,rect}));
      assert.ok(Math.abs(height-h*2*span(1)/1000)<2,JSON.stringify({height,h,rect}));
      renameSync(dest,join(dir,'page-region-'+turn+'.png'));
      // Independently decode both files and compare each saved pixel with the
      // same displayed coordinate of a full, unmarked AST render.
      const originalPage=await host.runtime.dispatch('document.preview',{id,view:'scan-export',mode:'page',
        template:'{name}-{page}',pageNumbers:[1],dpi:144,turn,imageFormat:'png',printComments:true,printForms:true});
      const left=Math.round(Math.min(...rect.map(p=>p[0]))*w*2/1000);
      const top=Math.round(Math.min(...rect.map(p=>p[1]))*h*2/1000);
      const comparison=await evaluate(`(async()=>{
        const canvas=document.createElement('canvas');
        canvas.width=${width};canvas.height=${height};
        const c=canvas.getContext('2d',{willReadFrequently:true});
        const read=async(data,x,y)=>{
          const i=new Image();i.src='data:image/png;base64,'+data;
          await i.decode();
          c.clearRect(0,0,canvas.width,canvas.height);
          c.drawImage(i,-x,-y);
          return c.getImageData(0,0,canvas.width,canvas.height).data;
        };
        const expected=await read(${JSON.stringify(originalPage.content.base64)},${left},${top});
        const actual=await read(${JSON.stringify(bytes.toString('base64'))},0,0);
        let different=0,ink=0;
        for(let i=0;i<actual.length;i++){
          if(actual[i]!==expected[i])different++;
          if(actual[i]<240)ink++;
        }
        return {different,ink};
      })()`);
      assert.ok(comparison.ink>1000);
      assert.equal(comparison.different,0);
      report.push({turn,rect,left,top,width,height,comparison,sha256:hash(bytes)});
      assert.equal(await evaluate('!!document.querySelector(".pdf-annotation-sketch,.pdf-page-capture")'),false);
    }
  }finally{
    await evaluate('delete navigator.clipboard.write;delete window.pdfCapturePng');
  }
  assert.equal((await status()).revision,initial.revision);
  assert.equal((await status()).dirty,false);
  assert.deepEqual(readFileSync(path),original);
  writeFileSync(join(dir,'page-region.json'),JSON.stringify({file,source:hash(original),clamped,report},null,2));
}
