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
import { benchTab, hash, pageFixtures, prepare, press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {action,stage} from './check-pdf-core-metrics-desktop.mjs';
import {historyStep,exposePdfRibbonCommand as expose,key} from './check-pdf-local-desktop.mjs';

export {pageFixtures};
async function check(ctx,compact){
  const {ui,evaluate,until,project,activeDocument,host,savedChecklistSamples:dir,valueOf}=ctx;
  const {record,query,status,persist,source,path}=await prepare(ctx,compact,pageFixtures[0]);
  const read=async view=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view})).content;
  const sheets=[1,3,6];
  const original=readdirSync(project).sort();
  const contents=async()=>Promise.all(sheets.map(async page=>(await query('text',{page})).items.map(row=>row.text).join('')));
  const before=await contents();
  assert.ok(before.every(Boolean));
  const current=async()=>(await read('text-redaction-options')).marks;
  const positions=async()=>(await current()).map(m=>[m.page,m.rect]);
  const expected=sheets.map((n,i)=>[n,undefined]);
  const sizes=(await read('workbench')).pageSizes;
  expected.forEach(([n],i)=>{expected[i][1]=sizes[n-1].mediaBox});
  const pop='.form-popover ',input=label=>pop+'[aria-label="'+label+'"]';
  const menuClose=async()=>{if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27)};
  const command=async name=>{
    await menuClose();
    await benchTab(ctx,'保护');
    await press(ctx,await expose(ctx,name));
  };
  const confirm=async cursor=>{
    await press(ctx,pop+'button[type=submit]');
    await until(async()=>(await status()).cursor===cursor,'save pending redaction edit '+cursor).catch(async error=>{
      console.log(await evaluate('['+ui(pop.trim())+'?.innerText,'+ui('#notice')+'?.innerText,document.activeElement?.outerHTML?.slice(0,220)]'));
      throw error;
    });
    await menuClose();
  };
  assert.deepEqual(await positions(),[]);
  await record('no-pending-marks',undefined,{source,before});
  await command('标记整页待遮盖');
  await valueOf(input('待标记页码范围'),'1,3,6');
  await record('full-page-range');
  await confirm(1);
  assert.deepEqual(await positions(),expected);
  assert.deepEqual(await contents(),before);
  await historyStep(ctx,'撤销',0);
  assert.deepEqual(await positions(),[]);
  await historyStep(ctx,'重做',1);
  assert.deepEqual(await positions(),expected);
  await command('导出脱敏副本');
  const list='dialog.pdf-text-redaction[open] ',row=list+'label.pdf-clean-copy-option';
  await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(row)+').length===3'),'three separate pending marks');
  const labels=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(row)+'),e=>e.textContent)');
  assert.deepEqual(labels.map(label=>Number(label.match(/\d+/u)[0])),sheets);
  await record('pending-list',undefined,{labels,expected});
  await press(ctx,list+action('关闭'));
  await until(()=>evaluate('!'+ui(list.trim())),'dismiss without applying');
  await menuClose();
  assert.deepEqual(readdirSync(project).sort(),original);
  assert.equal(hash(readFileSync(path)),source);
  await persist('pending');
  assert.deepEqual(await positions(),expected);
  assert.deepEqual(await contents(),before);
  await record('pending-reopened');
  const enter=async()=>{
    await ctx.hit('edit the stored mark','button.document-mode[aria-label="编辑"]');
    await benchTab(ctx,'保护');
  };
  const select=async()=>{
    await menuClose();
    // Commit acknowledgement precedes the page paint and contextual ribbon rebuild.
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true)))))');
    const polygon=stage(1)+' .pdf-redaction-mark polygon';
    const point=await until(()=>evaluate(`(()=>{
      const mark=${ui(polygon)};
      if(!mark)return;
      const b=mark.getBoundingClientRect(),x=b.left+b.width*.52,y=b.top+b.height*.57;
      if(!document.elementFromPoint(x,y)?.closest('.pdf-stage')){mark.scrollIntoView({block:'center'});return}
      return {x,y};
    })()`),'hit the saved full-page mark');
    for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await until(()=>evaluate('!!'+ui('.document-ribbon '+action('设置遮盖外观')+':enabled')),'activate appearance tools');
    return point;
  };
  const label='REVIEW';
  const inspect=async tag=>{
    await select();
    const prior=await status();
    await command('预览遮盖外观');
    const panel='dialog.pdf-redaction-preview[open] ';
    const original=panel+'img[data-side=before]',image=panel+'img[data-side=preview]';
    await until(()=>evaluate('!!'+ui(original)+'?.naturalWidth && !!'+ui(image)+'?.naturalWidth'),'before and preview frames');
    assert.match(await evaluate(ui(panel+'footer')+'.textContent'),/仍可读取/u);
    const capture=async(start,selector)=>{
      const data=Buffer.from((await evaluate(ui(selector)+'.src')).split(',')[1],'base64');
      writeFileSync(join(dir,tag+'-'+start+'.png'),data);
      return hash(data);
    };
    const pair=[await capture('pending',original),await capture('preview',image)];
    assert.notEqual(pair[0],pair[1]);
    await record(tag+'-temporary-frame',undefined,{pair});
    await press(ctx,panel+action('关闭预览'));
    await until(()=>evaluate('!'+ui(panel.trim())),'dismiss appearance preview');
    await menuClose();
    assert.equal((await status()).revision,prior.revision);
    assert.deepEqual(await contents(),before);
    await record(tag+'-after-close');
    return pair;
  };
  const set=async(count,repeat)=>{
    const point=await select();
    await command('设置遮盖外观');
    await valueOf(input('遮盖填充'),'#224466');
    await valueOf(input('遮盖说明（可选）'),label);
    await valueOf(input('说明排布'),repeat?'repeat':'once');
    await record('caption-'+count,point);
    await confirm(count);
    assert.deepEqual(await positions(),expected);
  };
  await enter();
  await set(1,false);
  const first=await inspect('once');
  await set(2,true);
  const second=await inspect('repeat');
  assert.notEqual(first[1],second[1]);
  await historyStep(ctx,'撤销',1);
  assert.deepEqual(await inspect('undo'),first);
  await historyStep(ctx,'重做',2);
  assert.deepEqual(await inspect('redo'),second);
  await persist('styled');
  assert.deepEqual(await positions(),expected);
  assert.deepEqual(await contents(),before);
  await enter();
  assert.deepEqual(await inspect('reopened'),second);
  console.log('original text and pending marks',JSON.stringify({source,before,expected,first,second}));
}
export const wide=ctx=>check(ctx,false);
export const compact=ctx=>check(ctx,true);
