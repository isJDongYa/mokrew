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
import {strict as assert} from 'node:assert';
import {readFileSync,renameSync,writeFileSync,existsSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';

const marked='pdf-76-print-marks-and-tagged-destinations.pdf';
const stacked='pdf-ui-overlap-routing-20261210.pdf';
export const pdfCoreBoxesFixtures=[marked,stacked];
const sha=b=>createHash('sha256').update(b).digest('hex');
const dialog='dialog.pdf-print-preview[open]';
const reader='.document-reading-controls:not([hidden])';
const toolbar=name=>dialog+' .panel-toolbar button[aria-label='+JSON.stringify(name)+']:enabled';
const canvas='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
const sheet=dialog+' [data-pdf-print-page="1"]';
const dimensions={cropBox:[464,364],mediaBox:[480,380],bleedBox:[429,323],trimBox:[410,300],artBox:[379,264]};

export async function checkPdfCoreBoxesDesktop(ctx) {
  const {project,resize,openOffice,hit,call,evaluate,ui,until,valueOf,savedChecklistSamples,shot,activeDocument,
    host,firstChat,workspace,selectChat,rail}=ctx;
  const downloads=join(project,'print-windows'),dest=savedChecklistSamples??downloads;
  mkdirSync(downloads,{recursive:true});
  const artifacts={};
  await resize(1690,1020);
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if(!await evaluate('Boolean('+ui(chat)+')'))await rail('sessions');
  await selectChat(firstChat.id);
  if(!await evaluate('Boolean('+ui('.file-list')+')'))await rail('files');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  const stable=async count=>until(()=>evaluate(`Boolean(${ui(toolbar('导出打印版 PDF'))}) &&
    document.querySelectorAll(${JSON.stringify(dialog+' [data-pdf-print-page]')}).length===${count} &&
    !!${ui(sheet+' img')}?.naturalWidth`),'wait for all chosen source pages');
  const print=async count=>{
    await hit('open native PDF print dialog',reader+' button[aria-label="打印预览"]');
    await stable(count);
    await valueOf(dialog+' input[aria-label="打印页码范围"]','1');
    await hit('limit to the first page',toolbar('应用打印范围和设置'));
    await stable(1);
  };
  const capture=async (name,source)=>{
    await stable(1);
    const dimensions=await evaluate(`(()=>{const sheet=${ui(sheet)},img=sheet.querySelector("img");
      return [parseFloat(sheet.style.width),parseFloat(sheet.style.height),img.naturalWidth,img.naturalHeight]})()`);
    await hit('save an actual print copy '+name,toolbar('导出打印版 PDF'));
    const temp=join(downloads,source.replace('.pdf','-print.pdf'));
    await until(()=>existsSync(temp)&&readFileSync(temp).subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF'),'complete '+name,30000);
    const path=join(dest,name+'.pdf');
    renameSync(temp,path);
    artifacts[name]={dimensions,sha:sha(readFileSync(path))};
    await stable(1);
  };
  const close=()=>hit('return to unchanged reader',toolbar('关闭'));
  const before=sha(readFileSync(join(project,marked)));
  await openOffice(marked,canvas);
  const bitmap=()=>evaluate(ui(canvas)+'.toDataURL()');
  const original=await bitmap();
  await print(3);
  for(const [key,[w,h]] of Object.entries(dimensions)){
    if(key!=='cropBox')await valueOf(dialog+' select[aria-label="打印页面框"]',key);
    await stable(1);
    await capture(key,marked);
    const [width,height]=artifacts[key].dimensions;
    assert.ok(Math.abs(width*0.75-w)<0.1 && Math.abs(height*0.75-h)<0.1,key+' paper size');
  }
  await shot('pdf-native-art-box');
  await close();
  assert.equal(await bitmap(),original);
  assert.equal(sha(readFileSync(join(project,marked))),before);

  const src=sha(readFileSync(join(project,stacked)));
  await ctx.toggleMax(false);
  await openOffice(stacked,canvas);
  const id=await activeDocument();
  const candidates=[];
  for(const intent of ['read','text','annotate','fill','design']) {
    let r=await host.runtime.dispatch('tool.invoke',{name:'document_read',workspace:workspace.id,session:firstChat.id,
      input:{id,pdf:{scope:'page',page:1,point:[94,235],intent}}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource).toString());
    assert.ok(r.ok,r.text);
    const hit=JSON.parse(r.text).content.hit;
    assert.deepEqual(hit.candidates.map(c=>c.kind),['annotation','link','field','text']);
    candidates.push(hit);
  }
  writeFileSync(join(dest,'point.json'),JSON.stringify(candidates,null,2));
  await print(2);
  await capture('both',stacked);
  await close();
  const search=reader+' input[type="search"]';
  await evaluate(ui(search)+'.focus()');
  await call('Input.insertText',{text:'Same place'});
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await until(()=>evaluate('Boolean('+ui('.pdf-stage[data-page="1"] .pdf-active-search i')+')'),'paint temporary search selection');
  await shot('pdf-overlap-selection-before-print');
  await print(2);
  await capture('selected',stacked);
  await hit('suppress printable annotations',dialog+' input[aria-label="打印批注"]');
  await capture('forms',stacked);
  await hit('also suppress widgets',dialog+' input[aria-label="打印表单外观"]');
  await capture('none',stacked);
  await hit('print annotations without widgets',dialog+' input[aria-label="打印批注"]');
  await capture('comments',stacked);
  await close();
  assert.equal(sha(readFileSync(join(project,stacked))),src);
  writeFileSync(join(dest,'prints.json'),JSON.stringify({before,src,artifacts},null,2));
  execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['scripts/check-pdf-core-printed-boxes.py',dest],{stdio:'inherit'});
  console.log('Verified five paper boxes, AST hit candidates, four independent print combinations and selection exclusion');
}
