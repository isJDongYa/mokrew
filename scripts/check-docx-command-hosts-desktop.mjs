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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {files,fixture,inspect,ownerState,targets,owner,landing} from './docx-command-list-fixture.mjs';

export {files};
export async function checkDrawingHosts(c){
  const name=files[0],file=join(c.project,name),copy=assertTestCopy(c.project,name);
  assert.ok(copy.hash.startsWith('bd0262fa9ac9'));
  const seed=fixture(readFileSync(file));writeFileSync(file,seed);
  const d=localDocxDriver(c),report={source:copy.hash,steps:[]};
  const image='.office-page:not(.word-measure) [data-word-picture="2"]';
  const red=image.replace('"2"','"3"'),handle=image+' .word-picture-anchor-handle';
  const destination='.office-page:not(.word-measure) p[data-paragraph="'+landing+'"]';
  const query=s=>'document.querySelector('+JSON.stringify(s)+')';
  const stage=async(step,expected)=>{
    await c.until(()=>c.evaluate(query(image)+'?.dataset.wordFloatingAnchor==='+JSON.stringify(expected)),step+' anchor');
    const w=await d.word(),data=ownerState(w);
    assert.equal(data.paragraph,expected);
    assert.equal(await c.evaluate(query(red)+'.dataset.wordFloatingAnchor'),owner);
    await c.evaluate(query(image)+".scrollIntoView({block:'center'})");
    report.steps.push({step,...data,cursor:(await d.status()).cursor});
    d.record('drawing-hosts',name,report);await c.shot('hosts-'+step);
  };
  const pointer=(type,p)=>c.call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  await c.resize(1540,1000);await d.scenario(name);
  await stage('source',owner);
  const start=await c.until(()=>c.evaluate(`(()=>{
    const box=${query(image)},b=box.getBoundingClientRect();
    for(let x=b.left+8;x<b.right-8;x+=5)for(let y=b.top+8;y<b.bottom-8;y+=5){
      const hit=document.elementFromPoint(x,y);
      if(box.contains(hit)&&!hit.closest('button'))return {x,y};
    }
  })()`),'visible blue image');
  await pointer('mousePressed',start);await pointer('mouseReleased',start);
  await d.observe(handle);
  const marker=await c.mousePoint(handle);
  const end=await c.evaluate('(()=>{const r='+query(destination)+'.getBoundingClientRect();return {x:r.left+20,y:r.top+8}})()');
  await pointer('mousePressed',marker);await pointer('mouseMoved',end);
  await d.observe(destination+'[data-word-anchor-target]');await c.shot('hosts-landing');
  await pointer('mouseReleased',end);
  await stage('moved',landing);await d.history('撤销');await stage('undo',owner);
  await d.history('重做');await stage('redo',landing);
  await c.saveDocument();
  const saved=readFileSync(file);report.archive=inspect(saved,seed);
  writeFileSync(join(c.savedChecklistSamples,'drawing-lists.docx'),saved);
  await c.reopenSavedOffice(name,'.office-page');await stage('cold',landing);
  copy.check();c.passed(...targets.map(t=>t.key));
}
