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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {rotate,withLine,shapes,verify} from './docx-vml-resize.mjs';

export const files=['docx-82-vml-anchor-survey.docx'];
export async function checkVmlResize(c){
  const name=files[0],copy=assertTestCopy(c.project,name),file=join(c.project,name);
  assert.ok(copy.hash.startsWith('db76e0e6e9f1'));
  const seed=open(name,withLine(readFileSync(file)));
  try{
    assert.equal(seed.apply(rotate).changed,true);
    writeFileSync(file,seed.serialize());
  }finally{seed.close()}
  const d=localDocxDriver(c),records=[];
  const paper='.document-body .office-page[data-document-page="1"]:not(.word-measure):not([hidden])';
  const box=paper+' [data-word-vml-shape="square-marker"]';
  const line=paper+' [data-word-vml-shape="adjacent"] line';
  const page=JSON.stringify(paper);
  const measure=()=>c.evaluate(`(()=>{
    const page=document.querySelector(${page}),paper=page.getBoundingClientRect();
    const bounds=selector=>{
      const elem=document.querySelector(selector),r=elem.getBoundingClientRect(),factor=816/paper.width;
      return {x:(r.x+r.width/2-paper.x)*factor,y:(r.y+r.height/2-paper.y)*factor,
        width:r.width*factor,height:r.height*factor,client:{x:r.x+r.width/2,y:r.y+r.height/2}};
    };
    const edge=document.querySelector(${JSON.stringify(line)});
    return {rect:bounds(${JSON.stringify(box)}),line:bounds(${JSON.stringify(line)}),
      slope:['x1','y1','x2','y2'].map(k=>edge.getAttribute(k))};
  })()`);
  const check=async(step,resized)=>{
    await d.observe(line);await d.observe(box);
    const ast=shapes(await d.word());verify(ast,resized);
    const size=resized?108:84;
    await c.until(()=>c.evaluate('parseFloat(document.querySelector('+JSON.stringify(box)+').style.width)==='+size),step+' paint');
    const current=await measure();
    records.push({step,ast,current});d.record('vml-resize',null,{hash:copy.hash,records});
    assert.deepEqual(current.slope,['0','0','100%','100%']);
    const near=(value,expected)=>assert.ok(Math.abs(value-expected)<1,'expected '+expected+', received '+value);
    near(current.rect.x,264);near(current.rect.y,140);
    near(current.rect.width,(Math.sqrt(3)/2+0.25)*size*4/3);
    near(current.rect.height,(0.5+Math.sqrt(3)/4)*size*4/3);
    near(current.line.width,56*4/3);near(current.line.height,42*4/3);
    near(current.line.x,144+208*4/3);near(current.line.y,140);
    await c.shot('legacy-'+step);
    return current.rect.client;
  };
  await c.resize(1630,1000);await d.scenario(name);
  const pos=await check('initial',false);
  for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{
    type,...pos,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
  await c.hit('edit historical shape dimensions','[role=menuitem][aria-label="图形大小与旋转…"]');
  await d.fill('width','108');await d.fill('height','54');
  assert.ok(await c.evaluate('document.querySelector("dialog.word-settings input[name=center]").checked'));
  await c.shot('legacy-dialog');await d.submit();await check('edited',true);
  await d.history('撤销');await check('undo',false);
  await d.history('重做');await check('redo',true);
  await c.saveDocument();copyFileSync(file,join(c.savedChecklistSamples,'legacy-resized.docx'));
  await c.reopenSavedOffice(name,'.document-body .office-page');await check('cold',true);
  copy.check();c.passed('WC-078');
}
