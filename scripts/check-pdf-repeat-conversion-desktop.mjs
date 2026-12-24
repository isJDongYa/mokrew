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
import { benchTab, hash, prepare, press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,existsSync,mkdirSync,readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {action} from './check-pdf-core-metrics-desktop.mjs';
import {exposePdfRibbonCommand as expose,key,historyStep} from './check-pdf-local-desktop.mjs';

const A='pdf-ui-visual-native-backgrounds-20261210.pdf';
const E='pdf-09-page-organization.pdf';
const lease='pdf-core-mokrew-k222-public-lease-f65522485d4f.pdf';
export const files=[A,E,lease];
export const single=[A];
const root='.pdf-office-batch[open] ',picker='.path-picker[open] ';
const field=(n,label)=>root+'li:nth-child('+n+') [aria-label='+JSON.stringify(label)+']';
const button=label=>root+action(label);

async function open(ctx,compact,file,output){
  const {hit,project,until,evaluate,ui,valueOf}=ctx;
  const {record,status,source,path}=await prepare(ctx,compact,file);
  const before=await status();
  await record('conversion-before',undefined,{file});
  await benchTab(ctx,'转换');
  await press(ctx,await expose(ctx,'批量转换'));
  const wait=()=>until(()=>evaluate(ui(button('检查输出'))+'?.disabled===false'),'batch conversion idle',90000);
  await wait();
  await valueOf(root+'input[aria-label="输出目录"]',output);
  await valueOf(root+'select[aria-label="转换格式"]','pptx');
  const list=()=>evaluate(`Array.from(document.querySelectorAll('.pdf-office-batch-files li'),n=>({
    name:n.querySelector('strong').textContent,status:n.querySelector('.pdf-office-batch-state').textContent,
    pages:n.querySelector('.pdf-office-batch-pages').textContent,range:n.querySelector('input').value,
    stem:n.querySelector('[aria-label="输出文件名"]').value
  }))`);
  const add=async name=>{
    await press(ctx,button('添加 PDF'));
    await hit('select '+name,picker+'.path-picker-row[data-path='+JSON.stringify(join(project,name))+']');
    await hit('append file',picker+'.path-picker-accept:enabled');
    await until(()=>evaluate('!'+ui(picker.trim())),'return from picker');
    await wait();
  };
  const run=async confirm=>{
    await press(ctx,button(confirm?'开始转换':'检查输出')+':enabled');
    await wait();
    const result=await list();
    console.log(confirm?'written':'reviewed',result);
    return result;
  };
  const close=async()=>{
    await press(ctx,button('关闭'));
    await until(()=>evaluate('!'+ui(root.trim())),'close batch conversion');
    if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
    assert.equal(hash(readFileSync(path)),source);
    assert.deepEqual(await status(),before);
    await record('conversion-closed',undefined,{file});
  };
  return {add,close,list,record,run};
}

function slides(path,count) {
  const parts=unzipSync(readFileSync(path));
  const ids=Object.keys(parts).filter(key=>/^ppt\/slides\/slide[0-9]+\.xml$/u.test(key));
  assert.equal(ids.length,count,path);
  const dimensions=Buffer.from(parts['ppt/presentation.xml']).toString().match(/<p:sldSz\b[^>]*>/u)?.[0];
  assert.ok(dimensions);
  const images=Object.entries(parts).filter(([key])=>key.startsWith('ppt/media/')).map(([key,bytes])=>[key,hash(bytes)]);
  assert.ok(images.length>0);
  return {dimensions,slides:ids.length,images};
}

async function queue(ctx,compact) {
  const {project,valueOf,savedChecklistSamples,ui,evaluate}=ctx;
  const out=join(project,'converted-files');
  mkdirSync(out);
  const original=files.map(name=>hash(readFileSync(join(project,name))));
  const {add,close,list,record,run}=await open(ctx,compact,A,out);
  await add(E);
  await add(lease);
  assert.deepEqual((await list()).map(n=>n.name),files);
  for(const [i,pages] of ['1','1,3,6','1-21'].entries()){
    await valueOf(field(i+1,'页码范围'),pages);
    await valueOf(field(i+1,'输出文件名'),'source');
  }
  const reviewed=await run(false);
  assert.match(reviewed[2].status,/source \(3\)\.pptx/u);
  assert.equal(readdirSync(out).length,0);
  await record('queue-reviewed',undefined,{reviewed});
  await press(ctx,field(3,'前移 · '+lease));
  assert.equal(await evaluate(ui(button('开始转换'))+'.disabled'),true);
  assert.ok((await list()).every(n=>!n.status));
  await press(ctx,field(1,'后移 · '+A));
  await press(ctx,field(2,'后移 · '+A));
  const reordered=await list();
  assert.deepEqual(reordered.map(n=>[n.name,n.range]),[[lease,'1-21'],[E,'1,3,6'],[A,'1']]);
  await record('queue-changed',undefined,{reordered});
  const expected=['source.pptx','source (2).pptx','source (3).pptx'];
  for(const [i,row] of (await run(false)).entries())assert.ok(row.status.endsWith(expected[i]));
  const written=await run(true);
  assert.equal(readdirSync(out).filter(f=>f.endsWith('.pptx')).length,3);
  const products=expected.map((name,i)=>{
    const path=join(out,name);
    assert.ok(written[i].status.includes('已保存')&&written[i].status.includes(name),written[i].status);
    copyFileSync(path,join(savedChecklistSamples,name));
    return {source:written[i].name,name,hash:hash(readFileSync(path)),...slides(path,[21,3,1][i])};
  });
  await record('queue-written',undefined,{written,products});
  writeFileSync(join(savedChecklistSamples,'products.json'),JSON.stringify(products,null,2));
  await close();
  assert.deepEqual(files.map(name=>hash(readFileSync(join(project,name)))),original);
}
export const queueWide=ctx=>queue(ctx,false);
export const queueCompact=ctx=>queue(ctx,true);

async function repeat(ctx,compact){
  const {hit,project,ui,evaluate,savedChecklistSamples,until}=ctx;
  const out=join(project,'repeat-exports');
  mkdirSync(out);
  const source=join(project,A),original=hash(readFileSync(source));
  const products=[];
  const runOne=async(driver,n,previous)=>{
    const name='fresh-'+n+'.pdf',path=join(project,name);
    assert.ok(!existsSync(path));
    copyFileSync(source,path);
    await driver.add(name);
    assert.deepEqual((await driver.list()).map(row=>row.name),[previous,name]);
    await press(ctx,field(1,'移除'));
    assert.deepEqual((await driver.list()).map(row=>row.name),[name]);
    const [checked]=await driver.run(false);
    const target=name.replace(/\.pdf$/u,'.pptx');
    assert.ok(checked.status.endsWith(target),checked.status);
    const [saved]=await driver.run(true);
    assert.ok(saved.status.includes('已保存')&&saved.status.includes(target),saved.status);
    const product=join(out,target);
    assert.equal(hash(readFileSync(path)),original);
    copyFileSync(product,join(savedChecklistSamples,target));
    const spec=slides(product,1);
    if(products.length)assert.deepEqual(spec,products[0].spec);
    products.push({n,source:name,target,status:saved.status,sourceHash:original,hash:hash(readFileSync(product)),spec});
    await driver.record('repeat-'+n,undefined,products.at(-1));
    return name;
  };
  const first=await open(ctx,compact,A,out);
  let prior=A;
  for(let n=1;n<=12;n++)prior=await runOne(first,n,prior);
  await first.close();
  copyFileSync(join(savedChecklistSamples,'trace.json'),join(savedChecklistSamples,'trace-prior.json'));
  await hit('leave the source in reading mode','button.document-mode[aria-label="只读"]');
  await until(()=>evaluate('!!'+ui('.document-reading-controls:not([hidden])')),'reader active');
  await ctx.toggleMax(false);
  const tab='.tab button.title[aria-label='+JSON.stringify(A)+']';
  await hit('close the source before restart',tab+' ~ .tab-close');
  await until(()=>evaluate('!'+ui(tab)),'source closed');
  const restart=await ctx.restartPdfWindow();
  assert.ok(restart.currentPid>0&&restart.priorPid!==restart.currentPid);
  const next=await open(ctx,compact,A,out);
  await runOne(next,13,A);
  await next.close();
  assert.equal(readdirSync(out).filter(f=>f.endsWith('.pptx')).length,13);
  writeFileSync(join(savedChecklistSamples,'repeat.json'),JSON.stringify({restart,products},null,2));
}
export const repeatWide=ctx=>repeat(ctx,false);
export const repeatCompact=ctx=>repeat(ctx,true);

export const organization=[E];
async function splitAfterMerge(ctx,compact){
  const {hit,project,savedChecklistSamples,waitForForm,ui,evaluate,call,valueOf,until,host,activeDocument}=ctx;
  const second=join(project,'second-book.pdf'),out=join(project,'split-exports');
  mkdirSync(out);
  copyFileSync(join(project,E),second);
  const {record,persist,source,status}=await prepare(ctx,compact,E);
  const pages=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pageCount;
  await benchTab(ctx,'页面');
  await record('split-before',undefined,{source});
  await press(ctx,await expose(ctx,'合并 PDF 文件'));
  await hit('choose second six-page document',picker+'.path-picker-row[data-path='+JSON.stringify(second)+']');
  await hit('preview merge',picker+'.path-picker-accept:enabled');
  const preview='dialog.pdf-page-import-preview[open] ';
  const confirm=preview+action('确认页面变更')+':enabled';
  await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(preview+'.pdf-page-import-thumb img')+').length===6 && !!'+ui(confirm)),
    'preview 6 pages before appending').catch(async error=>{
    await ctx.shot('split-failed');console.log(await evaluate(ui(preview.trim())+'?.innerText'));throw error;
  });
  await record('merge-preview');
  assert.equal(await pages(),6);
  await press(ctx,confirm);
  await until(async()=>await pages()===12,'append all six pages');
  if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  assert.equal((await status()).cursor,1);
  await historyStep(ctx,'撤销',0);
  assert.equal(await pages(),6);
  await historyStep(ctx,'重做',1);
  assert.equal(await pages(),12);
  const merged=await persist('merged');
  assert.equal(await pages(),12);
  await record('merged-reopened',undefined,{merged});
  await hit('edit the merged book','button.document-mode[aria-label="编辑"]');
  await benchTab(ctx,'页面');
  await press(ctx,await expose(ctx,'多列组织页面'));
  await until(()=>evaluate('document.querySelectorAll("[data-pdf-grid] [data-office-pdf-page]").length===12'),'twelve pages in the grid');
  if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:out});
  const before=await status();
  await press(ctx,'.pdf-organize-tools '+action('按范围拆分'));
  await valueOf('.form-popover input[aria-label="拆分范围（用分号分组）"]','1–6；7–12');
  await valueOf('.form-popover select[aria-label="指向未选页的书签"]','omit');
  await record('split-twelve');
  await press(ctx,'.form-popover button[type=submit]:enabled');
  await waitForForm();
  const archive=await until(()=>readdirSync(out).find(name=>name.endsWith('.zip')),'split files downloaded');
  const path=join(out,archive);
  copyFileSync(path,join(savedChecklistSamples,archive));
  const entries=Object.entries(unzipSync(readFileSync(path)));
  assert.equal(entries.length,2);
  for(const [index,[name,bytes]] of entries.entries()){
    assert.match(name,/\.pdf$/iu);
    writeFileSync(join(savedChecklistSamples,'part-'+(index+1)+'.pdf'),bytes);
  }
  assert.deepEqual(await status(),before);
  assert.equal(hash(readFileSync(join(project,E))),merged);
  assert.equal(hash(readFileSync(second)),source);
  await record('split-after',undefined,{entries:entries.map(([name,bytes])=>[name,hash(bytes)])});
}
export const splitWide=ctx=>splitAfterMerge(ctx,false);
export const splitCompact=ctx=>splitAfterMerge(ctx,true);
