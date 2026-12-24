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
import { copyFileSync, existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { unzipSync } from 'fflate';
import { selectSlideText } from './check-pptx-text-input.mjs';
import { dualChart, dualTable, dualReopen, dualValues, readDualHandoff, inspectDualFiles, dualSource } from './pptx-external-dual-chart.mjs';

import { phase as hiddenPhase, source as hiddenSource } from './pptx-external-hidden-handoff.mjs';
import { checkHiddenHandoff } from './check-pptx-external-hidden-desktop.mjs';
import { timedSource,timingCase } from './pptx-external-timed-handoff.mjs';
import { checkPptxTimedHandoff } from './check-pptx-external-show-desktop.mjs';

import { axisPhase, axisFile } from './pptx-external-axis-handoff.mjs';
import { checkAxisHandoff } from './check-pptx-external-axis-desktop.mjs';

import { olePhase, oleFile } from './pptx-external-ole-handoff.mjs';
import { checkOleHandoff } from './check-pptx-external-ole-desktop.mjs';

import { sharedPhase, sharedFile, sharedFixture } from './pptx-external-shared-handoff.mjs';
import { checkSharedHandoff } from './check-pptx-external-shared-desktop.mjs';

import { tablePhase, tableFile } from './pptx-external-tables-handoff.mjs';
import { checkTableHandoff } from './check-pptx-external-tables-desktop.mjs';

// Only copy an externally prepared External handoff into the disposable desktop project.
const route = [
  [tablePhase, tableFile, '075', checkTableHandoff],
  [sharedPhase, sharedFile, sharedPhase?.slice(0,3), checkSharedHandoff],
  [olePhase, oleFile, '098', checkOleHandoff],
  [axisPhase, axisFile, '080', checkAxisHandoff],
  [hiddenPhase, hiddenSource, '050', checkHiddenHandoff],
  [timingCase, timedSource, '095', checkPptxTimedHandoff],
  [dualChart, dualSource, '052', checkPptxDualChartHandoff],
  [true, 'pptx-01-operations-briefing.pptx', '046'],
].find(([enabled]) => enabled);
const [, file, number, handler] = route;
export const externalHandoffFixtures = [sharedPhase ? sharedFixture : file];
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const page = n => '.document-body .slide-surface[data-document-page="' + n + '"]:not([hidden])';
const xml = bytes => Buffer.from(bytes).toString('utf8');
function inspect(source, expected, cell) {
  const parts = unzipSync(source);
  const chart = Object.keys(parts).find(path => path.endsWith('/chart1.xml'));
  const embedded = Object.keys(parts).find(path => path.endsWith('.xlsx'));
  const book = unzipSync(parts[embedded]);
  const sheet = xml(book['xl/worksheets/sheet1.xml']);
  const values = [...sheet.matchAll(/<(?:\w+:)?c\b[^>]* r="([BC][2-4])"[^>]*>\s*<(?:\w+:)?v>(\d+)</gu)];
  assert.deepEqual(Object.fromEntries(values.map(([,key,value]) => [key, Number(value)])),
    { B2:42, B3:expected, B4:50, C2:40, C3:35, C4:46 });
  const cached = [...xml(parts[chart]).matchAll(/<c:v>(\d+)<\/c:v>/gu)].map(([,v]) => Number(v));
  assert.deepEqual(cached, [42,expected,50,40,35,46]);
  for (const [n, value] of [[3,cell],[7,42]]) {
    const content = xml(parts['ppt/slides/slide' + n + '.xml']);
    assert.ok(content.includes('North Pier') && content.includes('>' + value + '</a:t>'));
  }
  return { sha256: hash(source), chart, embedded, cached, cell };
}

export async function checkPptxExternalHandoff(ctx) {
  const { openOffice, host, activeDocument, resize, hit, until, mouseClick, evaluate, ui, call, waitForForm,
    saveDocument, reopenSavedOffice, project, savedChecklistSamples, passed } = ctx;
  const saveAs = process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS === '1';
  let path = join(project, file);
  const source = process.env.MOKREW_PPTX_EXTERNAL_SOURCE;
  const validateOnly = process.env.MOKREW_PPTX_EXTERNAL_REOPEN === '1';
  if (source) copyFileSync(source, path);
  const tableFirst = process.env.MOKREW_PPTX_EXTERNAL_TABLE === '1';
  const cell = source ? 43 : 42;
  const saveAndReopen = async state => {
    if (!saveAs) {
      await saveDocument();
      await reopenSavedOffice(file, page(1));
      return;
    }
    const copy = 'P'+number+' local copy.pptx';
    const output = join(project, copy);
    assert.equal(existsSync(output),false);
    const prior = await activeDocument();
    await hit('open file menu','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('choose native Save As','[role=menuitem][aria-label="另存为"]');
    const target = '.path-picker[open] .path-picker-details input';
    await until(()=>evaluate('Boolean('+ui(target)+')'),'select the copy path');
    await ctx.valueOf(target,copy);
    await hit('write the native copy','.path-picker[open] .path-picker-accept:not(:disabled)');
    await until(()=>existsSync(output),'write the selected file');
    await until(()=>evaluate('Boolean('+ui('.tab[data-active=true] button[aria-label="'+copy+'"]')+')'),'activate the native copy');
    assert.equal(hash(readFileSync(path)),state.sha256);
    path = output;
    await reopenSavedOffice(copy,page(1));
    assert.notEqual(await activeDocument(),prior);
  };
  if (handler) return handler(ctx,()=>path,saveAndReopen);
  const before = inspect(readFileSync(path), validateOnly ? 39 : 38, cell);
  await resize(1700, 1050);
  await openOffice(file, page(1));
  const data = async () => {
    const id = await activeDocument();
    const result = await host.runtime.dispatch('document.preview', { id, view:'pptx-agent-ast',
      selector:{ scope:'chart', page:4, shapeId:'5' } });
    return result.content.pptx.chart.series.points.items.map(point => point.value);
  };
  const verify = async value => assert.deepEqual(await data(), [42,value,50]);
  await verify(validateOnly ? 39 : 38);
  const pages = (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view:'workbench' })).content.presentation.slides;
  assert.equal(pages.length, 12);
  const tables = pages.flatMap(page => page.elements.filter(item => item.type === 'table'));
  assert.equal(tables.length, 2);
  const firstReading = tables[0].rows[1].cells[1];
  assert.equal(firstReading.text, String(cell));
  if (validateOnly && !tableFirst) assert.equal(firstReading.textBody.paragraphs[0].runs[0].bold, true);
  assert.equal(tables[1].rows[1].cells[1].text, '42');
  if (tableFirst) {
    const wanted = validateOnly ? '44' : '43';
    const selector = page(3)+' td[data-slide-cell="5:cell:1:1"]';
    const value = async () => {
      const reading = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
        selector:{scope:'table',page:3,shapeId:'5',cellId:'5:cell:1:1'}});
      return reading.content.pptx.cell.text;
    };
    const change = async () => {
      await hit('open table on slide 3', '.office-nav [data-slide-number="3"]');
      const glyph = selector + ' [data-slide-text-offset]';
      await until(()=>evaluate(ui(glyph)+'?.textContent === "'+cell+'"'), 'read the original table cell');
      await mouseClick(glyph);
      await until(()=>evaluate('Boolean('+ui(selector+'[data-slide-inline-editor]')+')'), 'enter the inline table editor');
      await evaluate(`(() => {
        const node=${ui(glyph)};
        const selection = getSelection();
        const range = document.createRange();
        range.selectNodeContents(node);
        selection.removeAllRanges();selection.addRange(range);
        return selection.toString();
      })()`).then(text=>assert.equal(text,String(cell)));
      await call('Input.insertText',{text:wanted});
      await mouseClick(page(3)+' td[data-slide-cell="5:cell:0:0"]');
      await until(async()=>await value()===wanted,'see the new reading in the live AST');
      for(const [label,expected] of [['撤销',String(cell)],['重做',wanted]]) {
        await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
        await until(async()=>await value()===expected,'check the table history '+label);
      }
    };
    await hit('edit original table', '.document-mode[aria-label="编辑"]');
    await change();
    await saveAndReopen(before);
    await verify(validateOnly?39:38);
    assert.equal(await value(),wanted);
    const after=inspect(readFileSync(path),validateOnly?39:38,Number(wanted));
    if(source)assert.equal(hash(readFileSync(source)),before.sha256);
    if(savedChecklistSamples){
      copyFileSync(path,join(savedChecklistSamples,'handoff.pptx'));
      writeFileSync(join(savedChecklistSamples,'handoff.json'), JSON.stringify({before,after,tableFirst,saveAs},null,2)+'\n');
    }
    passed('PPTX MW-P046 live table edit, undo, redo and reopened cell, chart and peer table');
    return;
  }
  const enter = async () => {
    const edit = '.document-mode[aria-label="编辑"]';
    if (await evaluate('Boolean(' + ui(edit) + ')')) await hit('edit handoff', edit);
    for (const n of [3,7,4]) {
      await hit('open slide ' + n, '.office-nav [data-slide-number="' + n + '"]');
      await until(() => evaluate('Boolean(' + ui(page(n)) + ')'), 'display slide ' + n);
      if (n !== 4) await until(() => evaluate(ui(page(n)) + '.innerText.includes("' + (n === 3 ? cell : 42) + '")'), 'read saved table');
    }
    const target = page(4) + ' [data-slide-shape="5"]';
    await until(() => evaluate('Boolean(' + ui(target + ' .office-chart') + ')'), 'paint the data chart');
    await mouseClick(target);
    await hit('select chart tools', '[role=tab][aria-label="图表工具"]');
    const button = '.document-ribbon button[aria-label="编辑图表数据"]:not(:disabled)';
    await hit('open original chart data', button);
    return '.form-popover form input[aria-label="系列 1 · 数值 · 2"]';
  };
  const field = await enter();
  const visible = async n => until(() => evaluate(ui(field) + '?.value === "' + n + '"'), 'read original series value ' + n);
  if (!validateOnly) {
    await visible(38);
    await evaluate(ui(field) + '.focus();' + ui(field) + '.select()');
    await call('Input.insertText', { text:'39' });
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
    const changed = async n => until(async () => (await data())[1] === n, 'read AST point ' + n);
    await changed(39);
    for (const [name, n] of [['撤销',38],['重做',39]]) {
      await hit(name, '.office-quick-actions button[aria-label="' + name + '"]:not(:disabled)');
      await changed(n);
    }
    await saveAndReopen(before);
    await verify(39);
    await enter();
  }
  await visible(39);
  const after = inspect(readFileSync(path), 39, cell);
  if (validateOnly) assert.equal(after.sha256, before.sha256);
  if (source) assert.equal(hash(readFileSync(source)), before.sha256);
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'handoff.pptx'));
    writeFileSync(join(savedChecklistSamples, 'handoff.json'), JSON.stringify({ before, after, validateOnly, saveAs }, null, 2) + '\n');
  }
  passed('PPTX P046 chart cache, embedded XLSX, independent tables and live AST');
}

async function checkPptxDualChartHandoff(ctx,getPath,saveAndReopen) {
  const {activeDocument,host,resize,openOffice,hit,until,evaluate,ui,mouseClick,call,waitForForm,savedChecklistSamples,passed}=ctx;
  await resize(1700,1050);
  await openOffice(file,page(1));
  const read=async selector=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',selector})).content.pptx;
  const proof=changed=>readDualHandoff(read,dualValues(changed));
  const input=await proof(false);
  const before=inspectDualFiles(readFileSync(getPath()),input);
  const {tableTarget}=input;
  const field='.form-popover form input[aria-label="系列 1 · 数值 · 1"]';
  const edit=async()=>{
    const button='.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean('+ui(button)+')'))await hit('enter edit mode',button);
    await until(()=>evaluate('Boolean('+ui('.document-mode[aria-label="只读"]:not([aria-busy])')+')'),'enter edit mode');
  };
  const openChart=async n=>{
    await hit('navigate to chart '+n,'.office-nav [data-slide-number="'+n+'"]');
    const selector=page(n)+' [data-slide-shape="'+input.charts[n-2].target.shapeId+'"]';
    await until(()=>evaluate('Boolean('+ui(selector+' .office-chart')+')'),'paint chart '+n);
    await mouseClick(selector);
    await hit('activate chart tools','[role=tab][aria-label="图表工具"]');
    await hit('open data','.document-ribbon button[aria-label="编辑图表数据"]:not(:disabled)');
    await until(()=>evaluate('Boolean('+ui(field)+')'),'open chart editor');
  };
  const tracked=async()=>{
    if(dualTable){
      const {paragraphs}=await read({scope:'text',...tableTarget,detail:true});
      const run=paragraphs.items[0].runs.items[0];
      return dualReopen?Boolean(run.bold):run.text;
    }
    return (await read({scope:'chart',...input.charts[0].target,seriesIndex:0,pointIndex:0})).chart.series.selectedPoint.value;
  };
  const prior=dualTable?dualReopen?false:'42':42;
  const next=dualTable?dualReopen?true:'44':45;
  const stage=async(changed,name)=>{
    await until(async()=>await tracked()===(changed?next:prior),'read '+name);
    return proof(changed);
  };
  await edit();
  const stages=[];
  if(dualTable||!dualReopen){
    assert.equal(await tracked(),prior);
    if(dualTable){
      await hit('open the table','.office-nav [data-slide-number="1"]');
      await hit('activate Home tab','.document-ribbon [role=tab][aria-label="开始"]');
      const selector=page(1)+' td[data-slide-cell="'+tableTarget.cellId+'"]';
      const glyph=selector+' [data-slide-text-offset="0"]';
      await until(()=>evaluate('Boolean('+ui(glyph)+')'),'show North Pier reading');
      await mouseClick(glyph);
      const editor=selector+'[data-slide-inline-editor]';
      await until(()=>evaluate('document.activeElement==='+ui(editor)),'focus original cell');
      await evaluate(selectSlideText(ui(editor),0,2));
      assert.equal(await evaluate('getSelection().toString()'),String(dualValues(false).cell));
      if(dualReopen)await hit('bold the same two digits','.document-ribbon button[aria-label="加粗"]:not(:disabled)');
      else await call('Input.insertText',{text:'44'});
      await mouseClick(page(1)+' td[data-slide-cell="'+tableTarget.shapeId+':cell:0:0"]');
    }else{
      await openChart(2);
      assert.equal(await evaluate(ui(field)+'.value'),'42');
      await evaluate(ui(field)+'.focus();'+ui(field)+'.select()');
      await call('Input.insertText',{text:'45'});
      await evaluate(ui('.form-popover form')+'.requestSubmit()');
      await waitForForm();
    }
    stages.push(await stage(true,'live edit'));
    for(const [button,changed] of [['撤销',false],['重做',true]]){
      await hit(button,'.office-quick-actions button[aria-label="'+button+'"]:not(:disabled)');
      stages.push(await stage(changed,button));
    }
    await saveAndReopen(before);
    await edit();
  }
  const result=await proof(true);
  for(const n of [2,3]){
    await openChart(n);
    const values=n===2?dualValues(true).point:42;
    assert.equal(await evaluate(ui(field)+'.value'),String(values));
    await hit('close chart editor','.form-popover form button[aria-label="取消"]');
    await waitForForm();
  }
  const after=inspectDualFiles(readFileSync(getPath()),result,before);
  if(process.env.MOKREW_PPTX_EXTERNAL_SOURCE)assert.equal(hash(readFileSync(process.env.MOKREW_PPTX_EXTERNAL_SOURCE)),before.sha256);
  if(savedChecklistSamples){
    copyFileSync(getPath(),join(savedChecklistSamples,'handoff.pptx'));
    writeFileSync(join(savedChecklistSamples,'handoff.json'),JSON.stringify({before,stages,after,dualTable,dualReopen,
      saveAs:process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS==='1'},null,2)+'\n');
  }
  passed('PPTX P052 table, dual chart editors, caches, embedded workbooks and live AST');
}
