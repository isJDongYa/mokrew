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
import { hash, pageFixtures as sourcePageFixtures, press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {basename,join} from 'node:path';
import {editReady,tool,action} from './check-pdf-core-metrics-desktop.mjs';
import {historyStep} from './check-pdf-local-desktop.mjs';

const [E]=sourcePageFixtures;
const landscape='picture-57-emerald-plum.png';
const portrait='cross-page-06.png';
const text='xlsx-111-校准记录.txt',missing='pdf-design2-utf8-absent-glyph-10fffd.txt';
const docs='__echoink_document_fixtures__/';
export { sourcePageFixtures };
export function includeSources(ctx,paths) {
  const root=process.env.MOKREW_TEST1_DIR;
  return paths.map(path=>{
    const file=join(ctx.project,basename(path));
    copyFileSync(join(root,path),file);
    const data=readFileSync(file);
    console.log('source',path,data.length,hash(data));
    return ()=>assert.deepEqual(readFileSync(file),data);
  });
}
export async function chooseSources(ctx,files,batch=false) {
  const {hit,project,until,ui,evaluate,shot}=ctx;
  const label=batch?'批量转为 PDF':'从文件插入页面';
  await hit('source tab','.document-ribbon [role=tab][aria-label="'+(batch?'转换':'页面')+'"]');
  await hit('select sources','.document-ribbon '+action(label)+':enabled');
  const picker='.path-picker[open] ';
  for(const [index,name] of files.entries()){
    const row=picker+'.path-picker-row[data-path='+JSON.stringify(join(project,name))+']';
    await until(()=>evaluate('!!'+ui(row)),'list source '+name);
    await press(ctx,row,index?4:0);
  }
  await hit('open local input files',picker+'.path-picker-accept:enabled');
  await until(()=>evaluate('!!'+ui('.pdf-page-sources[open]')),'show source queue',30000).catch(async e=>{
    await shot('sources-not-opened');
    throw e;
  });
}
export const dialog='.pdf-page-sources[open] ',output='.pdf-page-import-preview[open] ';
export async function insertPrepared(ctx,after,count){
  const {hit,ui,until,evaluate,shot,valueOf}=ctx;
  const confirm=output+action('确认页面变更')+':enabled';
  const next=dialog+action('预览插入结果')+':enabled';
  await until(()=>evaluate('!!'+ui(next)),'ready to project selected pages',60000).catch(async e=>{
    console.log('sources before timeout',await evaluate(ui(dialog)+'?.innerText'));
    await shot('sources-incomplete');
    throw e;
  });
  await valueOf(dialog+'input[type=number]',String(after));
  console.log('prepared inputs',await evaluate(ui(dialog)+'.innerText'));
  await shot('sources-ready-'+after);
  await hit('preview in target PDF',next);
  await until(()=>evaluate('!!'+ui(confirm)),'verify proposed positions',60000).catch(async e=>{
    console.log('preview failure',await evaluate(ui(output)+'?.innerText'));
    throw e;
  });
  const plan=await evaluate(ui(output)+'.innerText');
  console.log('preview',plan);
  await until(()=>evaluate('document.querySelectorAll(".pdf-page-import-grid img").length==='+count),'one thumbnail per requested page');
  await shot('sources-preview-'+after);
  await hit('insert as one command',confirm);
  await until(()=>evaluate('!'+ui(output.trim())),'complete insertion',60000);
}
export async function checkSourcePages(ctx) {
  const {host,activeDocument,hit,project,ui,until,evaluate,shot,saveDocument,reopenSavedOffice,savedChecklistSamples:dir}=ctx;
  const verify=includeSources(ctx,[docs+'pdf/'+landscape,'__echoink_docx_e2e__/sample1-notes-wrap-rendered/pages/'+portrait,docs+'xlsx/'+text,docs+'pdf/'+missing]);
  const source=readFileSync(join(project,E));
  await editReady(ctx,E,2);
  const preview=async(page=1)=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const base=await preview(),before=await inventory(ctx);
  assert.equal(base.pageCount,6);
  await chooseSources(ctx,[landscape,portrait]);
  const ready=dialog+action('预览插入结果')+':enabled';
  await until(()=>evaluate('!!'+ui(ready)),'prepare both images',30000).catch(async e=>{
    console.log('image status',await evaluate(ui(dialog)+'.innerText'));throw e;
  });
  const order=()=>evaluate('Array.from(document.querySelectorAll(".pdf-page-sources li strong"),n=>n.textContent)');
  const names=await order();
  assert.deepEqual([...names].sort(),[landscape,portrait].sort());
  await hit('swap image order',dialog+action('上移 · '+names[1]));
  assert.deepEqual(await order(),names.reverse());
  await insertPrepared(ctx,2,2);
  const checkPictures=async n=>{
    await until(async()=>(await preview()).pageCount===n,'expected '+n+' pages');
    for(const [i,name] of names.entries()){
      const p=(await preview(i+3)).pages[0],box=p.mediaBox;
      assert.equal(box[2]>box[3],name===landscape);
      assert.equal(p.images.length,1);
      console.log('ordered image',i+3,name,box);
    }
  };
  await checkPictures(8);
  await historyStep(ctx,'撤销',0);
  assert.deepEqual((await preview()).outline,base.outline);
  assert.equal((await preview()).pageCount,6);
  assert.deepEqual(await inventory(ctx),before);
  await historyStep(ctx,'重做',1);await checkPictures(8);
  const afterImages=await inventory(ctx);
  await chooseSources(ctx,[text,missing]);
  await until(()=>evaluate(ui(dialog)+'.innerText.includes("字体")&&'+ui(dialog)+'.innerText.includes("10FFFD")'),'missing local glyph explanation',30000)
    .catch(async e=>{console.log('text queue',await evaluate(ui(dialog)+'.innerText'));throw e});
  assert.equal(await evaluate('!!'+ui(ready)),false);
  console.log('missing glyph',await evaluate(ui(dialog)+'.innerText'));
  await shot('sources-missing-font');
  await hit('remove failed source only',dialog+action('移除 · '+missing));
  await insertPrepared(ctx,8,1);
  const readable=async()=>{
    await checkPictures(9);
    const rows=(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:9}})).content.items.map(row=>row.text);
    console.log('agent searchable body',rows);
    assert.deepEqual(rows,readFileSync(join(project,text),'utf8').trim().split(/\r?\n/u));
  };
  await readable();await historyStep(ctx,'撤销',1);await checkPictures(8);
  assert.deepEqual(await inventory(ctx),afterImages);
  await historyStep(ctx,'重做',2);await readable();
  assert.deepEqual(readFileSync(join(project,E)),source);
  await saveDocument();await reopenSavedOffice(E,'canvas.pdf-page');
  await readable();await shot('sources-reopened');
  const saved=join(dir,'reopened.pdf');
  copyFileSync(join(project,E),saved);
  for(const check of verify)check();
  console.log(execFileSync(process.env.MOKREW_PDF_PYTHON,['-c',`
import sys,pikepdf,pymupdf
with pikepdf.open(sys.argv[1]) as doc:
 assert len(doc.pages)==9 and not doc.check_pdf_syntax()
for i,p in enumerate(pymupdf.open(sys.argv[1])):
 if i in (2,3):assert p.get_images()
 if i==8:
  text=p.get_text()
  print(text)
  assert '校准复核结果' in text
`,saved],{encoding:'utf8'}));
}

export async function inventory(ctx) {
  const id=await ctx.activeDocument(),get=fields=>ctx.host.runtime.dispatch('document.preview',{id,...fields});
  const {content:tree}=await get({view:'pdf-agent-ast',selector:{scope:'overview'}});
  const {content:cleanup}=await get({view:'resource-cleanup-options'});
  const {pageCount,objectCount,diagnosticCount}=tree;
  assert.ok(objectCount>0&&pageCount>0&&Number.isSafeInteger(diagnosticCount));
  const result={pageCount,objectCount,diagnosticCount,cleanup};
  console.log('active AST and unused resources',result);
  return result;
}
