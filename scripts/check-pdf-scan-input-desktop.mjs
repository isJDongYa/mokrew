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
import {copyFileSync,existsSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import { installed } from './document-check.mjs';

const source='pdf-21-scan-adjustments-and-export.pdf';
const files=['01-intake-gray.jpg','02-route-overlay.png'];
export const scanInputFixtures=[source,...files.map(file=>['scan-23-images/'+file,file])];

export async function checkScanInput(ctx) {
  const {project,workspace,host,openOffice,activeDocument,reopenSavedOffice,evaluate,ui,hit,until,
    resize,valueOf,shot,savedChecklistSamples:out}=ctx;
  const send=(method,args)=>host.runtime.dispatch('document.'+method,{workspace:workspace.id,...args});
  const canvas='canvas.pdf-page';
  const original=[source,...files].map(file=>readFileSync(join(project,file)));
  await resize(1460,980);
  await openOffice(source,canvas);
  const active=await activeDocument();
  const beforeMode=await send('status',{id:active});
  const paths=files.map(name=>join(project,name));
  const images=await send('scanSources',{paths});
  assert.deepEqual(images.map(s=>s.path),paths);
  assert.deepEqual(images.map(s=>[s.width,s.height]),[[720,960],[960,620]]);
  assert.ok(images.every(s=>s.version&&s.thumbnail));
  const sources=images.map(({path,version})=>({path,version}));
  await assert.rejects(send('scanCreate',{name:'stale.pdf',sources:[sources[0],{...sources[1],version:'stale'}]}),/变化/);
  assert.ok(!existsSync(join(project,'stale.pdf')));
  await hit('enter editor','button.document-mode[aria-label="编辑"]');
  await hit('conversion commands','.document-ribbon [role=tab][aria-label="转换"]');
  const initial=await send('status',{id:active});
  assert.equal(initial.dirty,false);
  assert.equal(initial.cursor,beforeMode.cursor);
  await hit('images to PDF','.document-ribbon button[aria-label="图像转 PDF"]');
  const picker='.path-picker[open] ';
  const choose=path=>picker+'.path-picker-row[data-path='+JSON.stringify(path)+']';
  await hit('pick portrait source',choose(paths[0]));
  await evaluate(ui(choose(paths[1]))+'.dispatchEvent(new MouseEvent("click",{bubbles:true,metaKey:true}))');
  await hit('add exactly two images',picker+'button[aria-label="确认"]:enabled');
  const dialog='.pdf-compose-dialog[open] ';
  const order=()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(dialog+'.pdf-compose-page')+'),p=>p.dataset.source)');
  await until(async()=>(await order()).length===2,'compose both authorized files');
  assert.deepEqual(await order(),files);
  await hit('move the landscape page before portrait',dialog+'button[aria-label="上移 · '+files[1]+'"]');
  assert.deepEqual(await order(),files.toReversed());
  const result='scan-order.pdf';
  await valueOf(dialog+'input[aria-label="文件名"]',result);
  await valueOf(dialog+'input[aria-label="图像 DPI"]','144');
  await valueOf(dialog+'input[aria-label="边距（pt）"]','12');
  await shot('scan-input-order');
  await hit('compose the chosen source order',dialog+'button[aria-label="生成并打开 PDF"]:enabled');
  await until(async()=>await activeDocument()!==active && await evaluate('!!'+ui(canvas)+' && !'+ui(dialog.trim())),'open composed document').catch(async error=>{
    console.log('composition',await evaluate('[...document.querySelectorAll(".tab[data-active=true] button.title,.pdf-compose-status,#notice")].map(el=>el.innerText)'));
    await shot('scan-input-diagnostic');
    throw error;
  });
  const id=await activeDocument();
  assert.notEqual(id,active);
  const path=join(project,result);
  assert.equal((await send('save',{id,path})).dirty,false);
  const {parsePdfDocumentAst}=await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentAst.js');
  const ast=parsePdfDocumentAst(readFileSync(path),{repairPageTree:false});
  assert.deepEqual(ast.model.objectReferences.unresolved,[]);
  const pages=ast.model.getPages();
  assert.deepEqual(pages.map(p=>p.mediaBox),[[0,0,504,334],[0,0,384,504]]);
  const streams=pages.map(p=>{
    assert.match(p.contents[0].data.toString('ascii'),/ 12 12 cm\n\/ScanImage Do/u);
    return ast.model.resolve(ast.model.resolve(p.resources.entries.XObject).entries.ScanImage);
  });
  assert.deepEqual(streams.map(s=>[s.dict.entries.Width,s.dict.entries.Height]),[[960,620],[720,960]]);
  assert.deepEqual(streams[1].data,original[1]);
  assert.equal(ast.model.resolve(streams[0].dict.entries.SMask).dict.entries.Width,960);
  copyFileSync(path,join(out,result));
  await reopenSavedOffice(result,canvas);
  const next=await activeDocument();
  for(const page of [1,2]){
    const {content}=await send('preview',{id:next,page});
    assert.equal(content.pageCount,2);
    assert.equal(content.pages[0].images.length,1);
    assert.equal(content.pages[0].textItems.length,0);
  }
  const unchanged=await send('status',{id:active});
  for(const key of ['revision','cursor','dirty'])assert.equal(unchanged[key],initial[key]);
  for(const [i,file] of [source,...files].entries())assert.deepEqual(readFileSync(join(project,file)),original[i]);
  await shot('scan-input-landscape-reopened');
  console.log('Verified two selected scan sources, stale revision rejection, reversed page order, original image bytes and 12 pt margins.');
}
