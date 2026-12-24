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
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { exposePdfRibbonCommand } from './check-pdf-local-desktop.mjs';

const file = 'pdf-47-viewport-physical-scale.pdf';
export const pdfPageCopyFixtures = [file];
const paper = page => `.pdf-stage[data-page="${page}"] canvas.pdf-page`;
const controls = 'button[aria-label=';
const extracted = file.replace('.pdf','-pages.pdf');
const archive = file.replace('.pdf','-parts.zip');
const size = name => execFileSync('pdfinfo',['-box',name],{encoding:'utf8'});

export async function checkPdfPageCopiesDesktop(context) {
  const { host, activeDocument, openOffice, saveDocument, reopenSavedOffice, evaluate, until, shot, passed, hit,
    valueOf, resize, project, savedChecklistSamples, ui, call, waitForForm } = context;
  const source = join(project,file);
  const original = readFileSync(source);
  const read = async page => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const exports = join(project,'native-pdf-parts');
  mkdirSync(exports,{recursive:true});
  await resize(1500,965);
  await openOffice(file,paper(1));
  await hit('enter the native editor',controls+'"编辑"].document-mode');
  await hit('organize original pages','.pdf-organize-tools '+controls+'"组织页面"]');
  await hit('select the original page named SHEET-8','.office-nav [data-office-pdf-page="2"]');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:exports});
  await hit('open selected page extraction','.pdf-organize-tools '+controls+'"抽取选中页"]');
  assert.equal(await evaluate(ui('.form-popover input[aria-label="抽取页码范围"]')+'.value'),'2');
  await evaluate(ui('.form-popover form') + '.requestSubmit()');
  await waitForForm();
  const extractedFile=join(exports,extracted);
  await until(()=>existsSync(extractedFile),'receive the independent one-page native PDF');
  const info = size(extractedFile);
  assert.match(info,/^Pages:\s+1$/m);
  assert.match(info,/^Page rot:\s+90$/m);
  assert.deepEqual(readFileSync(source),original);
  await hit('open the split ranges dialog','.pdf-organize-tools '+controls+'"按范围拆分"]');
  await valueOf('.form-popover input[aria-label="拆分范围（用分号分组）"]','1；2–3');
  await evaluate(ui('.form-popover form') + '.requestSubmit()');
  await waitForForm();
  await until(()=>existsSync(join(exports,archive)),'receive both requested separate PDF files in one ZIP');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  const contents = unzipSync(readFileSync(join(exports,archive)));
  const parts = Object.entries(contents).map(([name,bytes])=>{
    const target=join(exports,name); writeFileSync(target,bytes); return target;
  });
  assert.equal(parts.length,2);
  assert.match(size(parts[0]),/^Pages:\s+1$/m);
  assert.match(size(parts[1]),/^Pages:\s+2$/m);
  for (const [output,page] of [[extractedFile,1],[parts[1],2]]) {
    const independent = join(exports,'poppler-'+page);
    execFileSync('pdftoppm',['-f',String(page),'-l',String(page),'-cropbox','-r','72','-png','-singlefile',output,independent]);
    assert.ok(readFileSync(independent+'.png').length>1000);
  }
  assert.deepEqual(readFileSync(source),original);
  const available = (await read(2)).pages[0].textItems.map(item=>item.text).join(' ');
  assert.match(available,/Source Rotate 90/u);
  await shot('checklist-pdf-47-part-exports-source-unchanged');
  await context.toggleMax(false);
  await evaluate(`${ui('.file-list')}.dispatchEvent(new KeyboardEvent('keydown',{key:'F10',shiftKey:true,bubbles:true}))`);
  await hit('refresh the file tree after the native downloads','[role=menuitem][aria-label="刷新"]');
  await hit('expand the export folder in the regular file tree','.file-row[aria-label="native-pdf-parts"]');
  await openOffice(extracted,paper(1));
  assert.equal((await read(1)).pageCount,1);
  assert.match((await read(1)).pages[0].textItems.map(item=>item.text).join(' '),/Source Rotate 90/u);
  await evaluate(`${ui(controls+'"编辑"].document-mode')}?.click()`);
  await hit('open native editing tools','.document-ribbon [role=tab][aria-label="编辑"]');
  await hit('make a native revision after exports','.document-ribbon '+controls+'"添加文字"]');
  await valueOf('.form-popover input[aria-label="文字"]','Native page separation proof');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(extracted,paper(1));
  assert.equal((await read(1)).pageCount,1);
  assert.ok((await read(1)).pages[0].textItems.some(item=>item.text==='Native page separation proof'));
  const readonlyRaster=join(exports,'poppler-extract-edited');
  execFileSync('pdftoppm',['-cropbox','-r','72','-png','-singlefile',extractedFile,readonlyRaster]);
  assert.notDeepEqual(readFileSync(readonlyRaster+'.png'),readFileSync(join(exports,'poppler-1.png')));
  assert.deepEqual(readFileSync(source),original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    for (const output of [extractedFile,...parts,source]) copyFileSync(output,join(savedChecklistSamples,output.split('/').at(-1)));
  }
  passed('PDF-E112','PDF-E113');
}

const atlas='pdf-core-mokrew-k151-private-reviews-20261214-998b.pdf';
export const pdfCoreFlattenFixtures=[atlas];
export async function checkPdfCoreFlattenDesktop(ctx) {
  const {host,activeDocument,openOffice,evaluate,until,shot,hit,resize,project,savedChecklistSamples,ui,call,waitForForm,toggleMax}=ctx;
  await resize(1690,990);
  await openOffice(atlas,paper(1));
  const source=join(project,atlas),untouched=readFileSync(source);
  const current=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const items=async()=>(await current()).pages[0].annotations;
  const initial=await items();
  assert.equal(initial.length,12);
  await hit('edit the original','button.document-mode[aria-label="编辑"]');
  await hit('open annotation tools','.document-ribbon [role=tab][aria-label="批注"]');
  const status=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const cursor=await status();
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  const flatten = await exposePdfRibbonCommand(ctx, '导出批注扁平化副本');
  const exportCopy = flatten + ':enabled';
  await until(() => evaluate('Boolean(' + ui(exportCopy) + ')'), 'flattened annotation export is available');
  await evaluate(ui(exportCopy) + ".scrollIntoView({block:'nearest',inline:'center',behavior:'instant'})");
  await hit('open flattened annotations export', exportCopy);
  for (const type of ['Line', 'Square', 'Link']) {
    const matching = initial.filter(item => item.subtype === type);
    assert.equal(matching.length, 1, type);
    const target = matching[0].id;
    assert.ok(target);
    const input = '.form-popover .office-flatten-option input[value=' + JSON.stringify(target) + ']';
    await hit('include ' + type, input);
    assert.equal(await evaluate(ui(input) + '.checked'), true);
  }
  await hit('include the separate Link border','.form-popover .office-flatten-option:not([data-flatten-target]) input');
  await shot('pdf-core-flatten-before');
  await hit('download the native copy','.form-popover button[type=submit]:enabled');
  await waitForForm();
  const output=atlas.replace('.pdf','-flattened.pdf'),dest=join(project,output);
  await until(()=>existsSync(dest),'finish saving flattened PDF to the real project');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  assert.deepEqual(readFileSync(source),untouched);
  assert.equal(await status(),cursor);assert.deepEqual(await items(),initial);
  if(savedChecklistSamples)copyFileSync(dest,join(savedChecklistSamples,'flattened.pdf'));
  await toggleMax(false);
  await evaluate(`${ui('.file-list')}.dispatchEvent(new KeyboardEvent('keydown',{key:'F10',shiftKey:true,bubbles:true}))`);
  await hit('refresh export in the file tree','[role=menuitem][aria-label="刷新"]');
  await openOffice(output,paper(1));
  const result=await items();
  assert.deepEqual(result.map(a=>a.subtype),initial.filter(a=>!['Line','Square','Link'].includes(a.subtype)).map(a=>a.subtype));
  assert.equal((await current()).pageCount,3);
  await shot('pdf-core-flatten-reopened');
  console.log('Verified new active copy without selected Link, Square and Line targets, retaining all nine other targets.');
}
