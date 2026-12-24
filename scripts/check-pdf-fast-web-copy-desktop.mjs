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
import { testQpdf } from './document-check.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {copyFileSync,existsSync,mkdirSync,readFileSync} from 'node:fs';
import {join} from 'node:path';

const file='pdf-64-passive-action-trigger-atlas.pdf';
const generated=file.replace('.pdf','-web.pdf');
export const pdfFastWebFixtures=[file];

// The next PDF inherits the mode chosen in this session. Reopen exports in the reader.
async function restoreReader({hit,until,evaluate,ui}) {
  await hit('switch back to PDF reading mode','button.document-mode[aria-label="只读"]:not([aria-busy])');
  await until(()=>evaluate('Boolean('+ui('.document-reading-controls:not([hidden]) button[aria-label="适应整页"]')+')'),
    'show the PDF reading controls before opening the exported file');
}

export async function checkPdfFastWebDesktop(context) {
  const {openOffice,activeDocument,host,until,evaluate,ui,project,call,hit,valueOf,waitForForm,shot,toggleMax,resize,passed,savedChecklistSamples}=context;
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const dialog='dialog[data-pdf-fast-web][open]';
  const source=join(project,file);
  const original=readFileSync(source);
  const exports=project;
  const environment=await host.runtime.dispatch('environment.list',{});
  assert.ok(!environment.groups.some(group=>group.kind==='qpdf'));
  await resize(1540,950);
  await openOffice(file,canvas);
  await hit('edit native source','button.document-mode[aria-label="编辑"]');
  await hit('open PDF editing tab',ribbon+'[role=tab][aria-label="编辑"]');
  await hit('append an unsaved native text operation',ribbon+'button[aria-label="添加文字"]');
  await valueOf('.form-popover input[aria-label="文字"]','WEB COPY RETAINS PENDING NATIVE EDIT');
  await hit('submit native edit','.form-popover button[type=submit]');
  await waitForForm();
  const doc=await activeDocument();
  const {content:options}=await host.runtime.dispatch('document.preview',{id:doc,view:'fast-web-options'});
  assert.equal(options.available,true);
  assert.equal(options.source,'native');
  assert.ok(!Object.hasOwn(options, 'checkVersion'));
  console.log('native compilation options',options);
  await hit('open PDF conversion tab',ribbon+'[role=tab][aria-label="转换"]');
  await hit('show fast web settings',ribbon+'button[aria-label="快速 Web 查看"]');
  const download=dialog+' button[aria-label="下载优化的 PDF"]';
  await until(()=>evaluate('Boolean('+ui(download+':not(:disabled)')+')'),
    'the native compiler is available in the conversion dialog');
  const revision=(await host.runtime.dispatch('document.status',{id:doc})).revision;
  assert.equal(await evaluate(ui(dialog+' .pdf-conversion-source')+'.textContent'),file+' · 修订 '+revision);
  await shot('checklist-pdf-fast-web-copy');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:exports});
  const saved=join(exports,generated);
  await hit('download the optimized native AST copy',download);
  await until(()=>existsSync(saved),'receive the generated local PDF');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  assert.deepEqual(readFileSync(source),original);
  assert.match(execFileSync('pdfinfo',[saved],{encoding:'utf8'}),/Pages:\s+2[\s\S]*Optimized:\s+yes/u);
  execFileSync(testQpdf,['--check-linearization',saved]);
  await restoreReader(context);
  await toggleMax(false);
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await hit('refresh the export directory','[role=menuitem][aria-label="刷新"]');
  await openOffice(generated,canvas);
  const reopened={id:await activeDocument()};
  const {content}=await host.runtime.dispatch('document.preview',{id:reopened.id,view:'search',query:'WEB COPY RETAINS PENDING NATIVE EDIT'});
  assert.equal(content.matches.length,1);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(saved,join(savedChecklistSamples,generated));
  }
  await toggleMax(false);
  passed('PDF-E219');
}

export const pdfWebOutputFixtures=['pdf-38-linearized-first-window-and-hints.pdf'];
export async function checkWebOutput(ctx) {
  const {editReady,action}=await import('./check-pdf-core-metrics-desktop.mjs');
  const {hit,ui,evaluate,until,call,shot,project,host,activeDocument,savedChecklistSamples}=ctx;
  const file=pdfWebOutputFixtures[0],dest=file.replace('.pdf','-web.pdf');
  await editReady(ctx,file,1);
  const get=async(view,extra={})=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view,...extra})).content;
  const source=readFileSync(join(project,file)),path=join(project,dest);
  const input=await get('fast-web-options');
  assert.equal(input.source,'native');
  console.log('Native AST compilation, linearization and reopen',input);
  await hit('open conversion ribbon','.document-ribbon [role=tab][aria-label="转换"]');
  await hit('open fast Web dialog','.document-ribbon '+action('快速 Web 查看'));
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await hit('write optimized PDF','dialog[data-pdf-fast-web][open] '+action('下载优化的 PDF')+':enabled');
  await until(()=>existsSync(path),'receive the optimized copy');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  assert.deepEqual(readFileSync(join(project,file)),source);
  const out=readFileSync(path);
  const region=out.subarray(0,1024).toString('latin1');
  assert.match(region,/\/Linearized\s+1/u);
  const field=k=>Number(region.match(new RegExp('/'+k+'\\s+(\\d+)'))?.[1]);
  const hints=region.match(/\/H\s*\[\s*(\d+)\s+(\d+)/u);
  assert.equal(field('L'),out.length);
  assert.ok(+hints[1]>0 && +hints[1]+ +hints[2]<out.length);
  assert.ok(field('E')>0 && field('E')<out.length && field('T')>0 && field('T')<out.length);
  console.log('linearization header',region.slice(0,200));
  console.log(execFileSync(testQpdf,['--check-linearization',path],{encoding:'utf8'}));
  copyFileSync(path,join(savedChecklistSamples,dest));
  await restoreReader(ctx);
  await ctx.toggleMax(false);
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await hit('refresh file tree','[role=menuitem][aria-label="刷新"]');
  await ctx.openOffice(dest,'canvas.pdf-page');
  const reopened=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
  assert.equal(reopened.content.pageCount,field('N'));
  await shot('pdf-web-copy-reopened');
}
