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
import {execFileSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {copyFileSync,existsSync,mkdirSync,readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {action} from './check-pdf-core-metrics-desktop.mjs';
import {exposePdfRibbonCommand as expose,key} from './check-pdf-local-desktop.mjs';

export const organization=['pdf-09-page-organization.pdf'];
export const mixed=['pdf-59-canal-print-range-and-paper.pdf'];
const dialog='dialog.pdf-print-preview[open] ',sheets=dialog+'[data-pdf-print-job-page]';
const group=dialog+'.pdf-imposition ';
const field=label=>dialog+'[aria-label="'+label+'"]';
const publish=field('导出打印版 PDF')+':enabled';
const readyFile=file=>existsSync(file)&&readFileSync(file).subarray(-128).toString('latin1').trim().endsWith('%%EOF');

async function open(ctx,compact,file,suffix=''){
  const {ui,evaluate,until,call,project,savedChecklistSamples,valueOf}=ctx;
  const {record,path,source,status}=await prepare(ctx,compact,file);
  const prior=await status();
  const downloads=join(project,'imposed-output');mkdirSync(downloads,{recursive:true});
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  await benchTab(ctx,'工具');
  await record('imposition-before'+suffix,undefined,{source});
  await press(ctx,await expose(ctx,'页面拼版'));
  await until(()=>evaluate(ui(field('页面拼版'))+'?.value==="two"'),'open an actual two-up print preview');
  assert.match(await evaluate(ui(group+'p')+'.textContent'),/导航.*表单.*签名/u);
  const live=()=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(sheets)}),n=>({
    file:n.dataset.pdfPrintSourceName,sheet:Number(n.dataset.pdfPrintJobPage),
    w:parseFloat(n.style.width),h:parseFloat(n.style.height),
    slots:Array.from(n.querySelectorAll('.pdf-print-artwork'),item=>{
      const image=item.querySelector('img');
      const [left,top,width,height]=['left','top','width','height'].map(k=>parseFloat(item.style[k]));
      return {page:+item.dataset.pdfCellPage,position:item.dataset.pdfCellPosition,left,top,width,height,
        image:[parseFloat(image.style.width),parseFloat(image.style.height)],source:[image.naturalWidth,image.naturalHeight]};
    })
  }))`);
  const ready=async expected=>{
    const pages=await until(async()=>{
      const plan=await live();
      if(plan.length!==expected.length || !plan.every((p,i)=>p.slots.length===expected[i].length&&p.slots.every(slot=>slot.source[0]>0)))return;
      if(await evaluate('!!'+ui(publish)))return plan;
    },'complete imposition '+JSON.stringify(expected),30000).catch(async error=>{
      console.log('print status',await evaluate(ui(dialog+'.panel-toolbar')+'?.innerText'),await live());
      await ctx.shot('pdf-imposition-error');throw error;
    });
    assert.deepEqual(pages.map(p=>p.slots.map(s=>s.page)),expected);
    for(const sheet of pages)for(const slot of sheet.slots) {
      const [w,h]=slot.image,[sw,sh]=slot.source;
      assert.ok(w>0&&h>0&&w<=slot.width+.01&&h<=slot.height+.01);
      assert.ok(Math.abs(w/h-sw/sh)<.01);
      assert.ok(slot.left>=0&&slot.top>=0&&slot.left+slot.width<=sheet.w+.01&&slot.top+slot.height<=sheet.h+.01);
    }
    return pages;
  };
  const exportPlan=async(label,plan)=>{
    await record(label,undefined,{plan});
    const folder=join(downloads,label);mkdirSync(folder);
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
    await press(ctx,publish);
    const exported=await until(()=>{
      const name=readdirSync(folder).find(f=>f.endsWith('.pdf')&&readyFile(join(folder,f)));
      return name && join(folder,name);
    },'download '+label,30000);
    const saved=join(savedChecklistSamples,label+'.pdf');
    copyFileSync(exported,saved);
    const digest=hash(readFileSync(saved));
    writeFileSync(join(savedChecklistSamples,label+'.json'),JSON.stringify({plan,source,digest},null,2));
    await until(()=>evaluate('!!'+ui(publish)),'unlock print settings after output');
    assert.equal(hash(readFileSync(path)),source);
  };
  const set=async(name,value)=>valueOf(field(name),String(value));
  const close=async()=>{
    await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(dialog.trim())),'dismiss print layout');
    assert.deepEqual(await status(),prior);
    assert.equal(hash(readFileSync(path)),source);
    await record('imposition-closed'+suffix);
  };
  return {ready,record,exportPlan,set,close};
}

const verifier=fileURLToPath(new URL('./pdf-checks/support/imposition.py',import.meta.url));
function verify(ctx,file){
  execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON||'python3',[verifier,ctx.savedChecklistSamples,join(ctx.project,file)]);
}

async function book(ctx,compact){
  const {hit,host,activeDocument,project,savedChecklistSamples}=ctx;
  const file=organization[0];
  const {ready,exportPlan,set,close}=await open(ctx,compact,file);
  await ready([[1,2],[3,4],[5,6]]);
  const range=async text=>{
    await set('打印页码范围',text);
    await press(ctx,field('应用打印范围和设置'));
  };
  await range('1-3');
  await exportPlan('two-first',await ready([[1,2],[3]]));
  await range('1-6');
  await set('页面拼版','four');
  const four=[[1,2,3,4],[5,6]];
  const across=await ready(four);
  assert.deepEqual(across[0].slots.map(s=>s.position),['1,1','1,2','2,1','2,2']);
  await exportPlan('four-across',across);
  await set('拼版顺序','column');
  const down=await ready(four);
  assert.deepEqual(down[0].slots.map(s=>s.position),['1,1','2,1','1,2','2,2']);
  await exportPlan('four-down',down);
  await set('页面拼版','two');
  await ready([[1,2],[3,4],[5,6]]);
  await set('页面拼版','custom');
  await set('行',3);
  await set('边距（pt）',18);
  await set('间距（pt）',6);
  const six=await ready([[1,2,3,4,5,6]]);
  assert.deepEqual(six[0].slots.map(s=>s.position),['1,1','2,1','3,1','1,2','2,2','3,2']);
  await exportPlan('six-up',six);
  await set('边距（pt）',0);
  await set('间距（pt）',0);
  await set('页面拼版','two');
  await ready([[1,2],[3,4],[5,6]]);
  const names=['first-part.pdf','second-part.pdf'];
  for(const [index,name] of names.entries()){
    // Keep the page 2 link to page 4 in the same extraction.
    const pageNumbers=index?[3,5,6]:[1,2,4];
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'page-copy',pageNumbers,omitUnselectedBookmarks:true});
    const path=join(project,name);
    writeFileSync(path,Buffer.from(content.base64,'base64'),{flag:'wx'});
    copyFileSync(path,join(savedChecklistSamples,name));
    await press(ctx,field('添加打印文件…'));
    const picker='dialog.path-picker[open] ';
    await hit('select separate print input',picker+'.path-picker-row[data-path='+JSON.stringify(path)+']');
    await hit('add selected file',picker+action('确认')+':enabled');
    await ready([[1,2],[3,4],[5,6],[1,2],[3],...(index?[[1,2],[3]]:[])]);
  }
  await press(ctx,field('移除 · '+file));
  const split=await ready([[1,2],[3],[1,2],[3]]);
  assert.deepEqual(split.map(p=>p.file),[names[0],names[0],names[1],names[1]]);
  await exportPlan('two-files',split);
  await close();
  verify(ctx,file);
}
export const bookWide=ctx=>book(ctx,false);
export const bookCompact=ctx=>book(ctx,true);

async function custom(ctx,compact) {
  const {ui,until,evaluate}=ctx,file=mixed[0];
  const settings={
    页面拼版:'custom',行:'2',列:'3','间距（pt）':'9',打印方向:'portrait',输出纸张:'letter','边距（pt）':'24',拼版顺序:'column',
  };
  const name='Letter · 3×2',renamed='Letter · 已改名';
  const first=await open(ctx,compact,file);
  await first.ready([[1,2],[3]]);
  for(const [key,value] of Object.entries(settings))await first.set(key,value);
  const expected=[[1,2,3]];
  const plan=await first.ready(expected);
  assert.deepEqual(plan[0].slots.map(s=>s.position),['1,1','2,1','1,2']);
  assert.deepEqual([plan[0].w,plan[0].h],[816,1056]);
  assert.deepEqual([plan[0].slots[0].left,plan[0].slots[0].top],[32,32]);
  assert.ok(Math.abs(plan[0].slots[2].left-32-plan[0].slots[0].width-12)<.01);
  await first.set('缩放（%）','400');
  const message=await until(async()=>{
    const text=await evaluate(ui(dialog.trim())+'.innerText');
    if(/第 1 页，行 1 列 1.*超出拼版单元/u.test(text))return text;
  },'identify sheet overflow and permit adjustment');
  assert.equal(await evaluate('!!'+ui(publish)),false);
  await first.record('imposition-too-large',undefined,{message});
  await first.set('缩放（%）','');
  assert.deepEqual(await first.ready(expected),plan);
  await first.set('方案名称',name);
  await press(ctx,field('保存拼版方案'));
  const preset=()=>evaluate(ui(field('拼版方案'))+'.value');
  assert.equal(await preset(),name);
  await first.record('imposition-saved',undefined,{name});
  await first.close();
  await ctx.hit('leave editor before restart','button.document-mode[aria-label="只读"]');
  await until(()=>evaluate('!!'+ui('.document-reading-controls:not([hidden])')),'reader active');
  await ctx.toggleMax(false);
  const tab='.tab button.title[aria-label='+JSON.stringify(file)+']';
  await ctx.hit('close source before restart',tab+' ~ .tab-close');
  await until(()=>evaluate('!'+ui(tab)),'source closed');
  const restart=await ctx.restartPdfWindow();
  assert.ok(restart.currentPid>0&&restart.priorPid!==restart.currentPid);
  const again=await open(ctx,compact,file,'-restored');
  await again.ready([[1,2],[3]]);
  await again.set('拼版方案',name);
  for(const [key,value] of Object.entries(settings))
    assert.equal(await evaluate(ui(field(key))+'.value'),value,key);
  const restored=await again.ready(expected);
  assert.deepEqual(restored,plan);
  await again.exportPlan('custom',restored);
  await again.set('方案名称',renamed);
  await press(ctx,field('重命名拼版方案'));
  assert.equal(await preset(),renamed);
  await again.record('imposition-renamed',undefined,{name,renamed,restart,settings});
  await press(ctx,field('删除拼版方案'));
  assert.equal(await preset(),'');
  assert.equal(await evaluate(ui(field('拼版方案'))+'.options.length'),1);
  await again.record('imposition-deleted',undefined,{name,renamed,restart});
  await again.close();
  verify(ctx,file);
}
export const mixWide=ctx=>custom(ctx,false);
export const mixCompact=ctx=>custom(ctx,true);

export const reordered=[mixed[0],'pdf-ui-visual-native-backgrounds-20261210.pdf'];
async function batch(ctx,compact){
  const {hit,project,ui,evaluate,savedChecklistSamples}=ctx;
  const [first,second]=reordered;
  const {ready,exportPlan,set,close}=await open(ctx,compact,first);
  const path=join(project,second),prior=hash(readFileSync(path));
  await ready([[1,2],[3]]);
  await set('打印页码范围','2-3');
  await press(ctx,field('应用打印范围和设置'));
  await ready([[2,3]]);
  await press(ctx,field('添加打印文件…'));
  const picker='dialog.path-picker[open] ';
  await hit('add one-page source',picker+'.path-picker-row[data-path='+JSON.stringify(path)+']');
  await hit('confirm second print input',picker+action('确认')+':enabled');
  await ready([[2,3],[1]]);
  await press(ctx,field('前移 · '+second));
  await ready([[1],[2,3]]);
  await set('输出纸张','letter');
  await set('打印方向','landscape');
  await set('页面拼版','two');
  await set('边距（pt）','18');
  const plan=await ready([[1],[2,3]]);
  assert.deepEqual(plan.map(sheet=>sheet.file),[second,first]);
  assert.deepEqual(plan.map(sheet=>[sheet.w,sheet.h]),[[1056,816],[1056,816]]);
  const states=await evaluate('Array.from(document.querySelectorAll(".pdf-print-queue-row"),r=>[r.dataset.pdfPrintInput,r.dataset.pdfPrintState])');
  assert.deepEqual(states,[[second,'ready'],[first,'ready']]);
  assert.equal(await evaluate(ui(field('打印方向'))+'.value'),'landscape');
  await exportPlan('ordered-two',plan);
  await close();
  execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON||'python3',[verifier,savedChecklistSamples,join(project,first),path]);
  assert.equal(hash(readFileSync(path)),prior);
}
export const batchWide=ctx=>batch(ctx,false);
export const batchCompact=ctx=>batch(ctx,true);
