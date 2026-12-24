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
import {copyFileSync,existsSync,mkdirSync,readFileSync} from 'node:fs';
import {join} from 'node:path';

const name='pdf-72-unused-resource-witness.pdf';
export const pdfResourceCleanupFixtures=[name];

export async function checkPdfResourceCleanupDesktop(context) {
  const {openOffice,host,activeDocument,hit,until,evaluate,ui,call,resize,shot,passed,toggleMax,project,savedChecklistSamples}=context;
  const paper='.pdf-stage[data-page="1"] canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const dialog='dialog[data-pdf-resource-cleanup][open]';
  const initial=readFileSync(join(project,name));
  const outputs=join(project,'cleanup-export');
  mkdirSync(outputs,{recursive:true});
  await resize(1540,950);
  await openOffice(name,paper);
  await until(()=>evaluate(`(() => {
    const node=${ui(paper)}; if(!node?.width) return false;
    const [r,g,b]=node.getContext('2d').getImageData(Math.floor(node.width*0.90),Math.floor(node.height*0.12),1,1).data;
    return r<35 && g>48 && g<65 && b>80 && b<103;
  })()`),'render the shared native-resource source');
  await hit('use the native PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('show PDF conversion and exports',ribbon+'[role=tab][aria-label="转换"]');
  await hit('preview cleanup of unused resources',ribbon+'button[aria-label="清理未使用的资源"]');
  const row=dialog+' tr[data-pdf-unused-resource="DeadForm"]';
  await until(()=>evaluate('Boolean('+ui(row)+')'),'show the unused Form and its proposed affected pages');
  const detail=await evaluate('Array.from('+ui(row)+'.cells,cell=>cell.textContent)');
  assert.deepEqual(detail,['XObject','DeadForm','1, 2']);
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(dialog+' [data-pdf-unused-resource]')+').length'),9);
  assert.match(await evaluate(ui(dialog)+'.textContent'),/1 个需要保留/u);
  await shot('checklist-pdf-unused-resource-impact');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:outputs});
  await hit('download the analyzed native copy',dialog+' button[aria-label="下载清理后的 PDF"]');
  const reopenedName=name.replace('.pdf','-resource-clean.pdf');
  const copy=join(outputs,reopenedName);
  await until(()=>existsSync(copy),'receive the structurally cleaned PDF from desktop');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  const reopened=await host.runtime.dispatch('document.open',{workspace:context.workspace.id,path:copy});
  const {content:plan}=await host.runtime.dispatch('document.preview',{id:reopened.id,view:'resource-cleanup-options'});
  assert.equal(plan.skipped,1);
  assert.deepEqual(plan.removals,[]);
  const {content:page}=await host.runtime.dispatch('document.preview',{id:reopened.id,page:2});
  assert.equal(page.pageCount,3);
  assert.match(JSON.stringify(page.pages[0]),/Retained form type/u);
  assert.deepEqual(readFileSync(join(project,name)),initial);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(copy,join(savedChecklistSamples,reopenedName));
  }
  await toggleMax(false);
  passed('PDF-E218');
}
