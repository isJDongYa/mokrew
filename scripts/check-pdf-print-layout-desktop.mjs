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
import { finishedOutput } from './print-download.mjs';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'pdf-59-canal-print-range-and-paper.pdf';
export const pdfPrintLayoutFixtures = [fixture];
const preview = 'dialog.pdf-print-preview[open]';
const sheet = page => preview + ` [data-pdf-print-page="${page}"]`;
const btn = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const rendered = '.pdf-stage[data-page="1"] canvas.pdf-page';
const pageSizes = file => [...execFileSync('pdfinfo',['-f','1','-l','3','-box',file],{encoding:'utf8'}).matchAll(/^Page\s+\d+ size:\s+([\d.]+) x ([\d.]+) pts/gm)].map(result => result.slice(1,3).map(Number));

const formSource='pdf-14-form-tree-and-validation.pdf';
export const pdfOutputFormsFixtures=[formSource];
export async function checkPdfOutputFormsDesktop({openOffice,resize,project,call,hit,until,evaluate,ui,shot,savedChecklistSamples,valueOf}) {
  const downloads=join(project,'print-and-image-output');
  mkdirSync(downloads,{recursive:true});
  const original=readFileSync(join(project,formSource));
  const {unlinkSync}=await import('node:fs');
  const capture=async (name,label)=>{
    const file=join(downloads,formSource.replace('.pdf',name));
    await until(()=>finishedOutput(file),'write physical output '+label,30000);
    const output=join(savedChecklistSamples ?? downloads,label);
    copyFileSync(file,output);unlinkSync(file);
    return output;
  };
  await resize(1570,990);
  await openOffice(formSource,rendered);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  await hit('open print settings for a real filled form','.document-reading-controls:not([hidden]) '+btn('打印预览'));
  const toolbar=label=>hit(label,preview+' .panel-toolbar '+btn(label)+':enabled');
  const ready=()=>until(()=>evaluate('Boolean('+ui(preview+' '+btn('导出打印版 PDF')+':enabled')+') && Boolean('+ui(sheet(1)+' img')+'?.naturalWidth)'),'render the actual form appearance');
  await ready();
  const save=async label=>{
    await ready();await toolbar('导出打印版 PDF');
    const output=await capture('-print.pdf',label+'.pdf');
    assert.equal(pageSizes(output).length,2);
    return execFileSync('pdftoppm',['-r','72','-f','1','-l','1','-png',output]);
  };
  const shown=await save('print-form-on');
  await hit('exclude only comments',preview+' input[aria-label="打印批注"]');
  assert.deepEqual(await save('print-form-only'),shown);
  await hit('hide the print widget appearances',preview+' input[aria-label="打印表单外观"]');
  const hidden=await save('print-form-off');
  assert.notDeepEqual(hidden,shown);
  await shot('pdf-print-without-comments-or-forms');
  await hit('include comments with fields off',preview+' input[aria-label="打印批注"]');
  assert.deepEqual(await save('print-comments-only'),hidden);
  await hit('restore the field appearances',preview+' input[aria-label="打印表单外观"]');
  assert.deepEqual(await save('print-form-restored'),shown);
  await toolbar('关闭');
  await hit('open the conversion ribbon from the editable file','button.document-mode[aria-label="编辑"]');
  const image=async (label,forms)=>{
    await hit('select PDF conversion','[role=tab][aria-label="转换"]');
    await hit('open the PNG settings',btn('当前页转图片')+':enabled');
    const dialog='dialog.pdf-image-output[open]';
    await until(()=>evaluate('Boolean('+ui(dialog+' img[src]')+'?.naturalWidth)'),'render PNG preview');
    await valueOf(dialog+' input[aria-label="分辨率 (dpi)"]','96');
    await valueOf(dialog+' select[aria-label="顺时针旋转"]','90');
    if(!forms) await hit('omit field appearances',dialog+' input[aria-label="表单外观"]');
    const button=dialog+' '+btn('导出 PNG')+':enabled';
    await until(()=>evaluate('Boolean('+ui(button)+')'),'receive the configured PNG preview');
    const url=await evaluate(ui(dialog+' img')+'.src');
    await shot('pdf-image-output-'+label);
    await hit('write the PNG',button);
    const file=await capture('-1.png',label+'.png');
    const bytes=readFileSync(file);
    const previewBytes=Buffer.from(url.split(',')[1],'base64');
    assert.ok(bytes.equals(previewBytes),'PNG differs from the preview '+bytes.length+' / '+previewBytes.length);
    assert.equal(bytes.readUInt32BE(bytes.indexOf(Buffer.from('pHYs'))+4),Math.round(96/.0254));
    return bytes;
  };
  const originalTheme=await evaluate('document.documentElement.dataset.theme');
  const first=await image('forms-'+originalTheme,true);
  assert.notDeepEqual(await image('forms-omitted',false),first);
  const theme=originalTheme==='light'?'dark':'light';
  await hit('open the isolated app appearance preferences','#activity [data-rail-view="account"]');
  await hit('open the workbench settings','.management-home '+btn('设置'));
  await hit('show general settings','.settings-tabs '+btn('常规'));
  await hit('switch the theme','.theme-options '+btn(theme==='light'?'浅色':'深色'));
  await hit('apply the selected theme','.management-footer .primary-button');
  await until(()=>evaluate('document.documentElement.dataset.theme==='+JSON.stringify(theme)),'switch the workbench theme');
  await hit('return to the same PDF','.management-header '+btn('关闭管理中心'));
  assert.ok((await image('forms-'+theme,true)).equals(first),'same PNG content under both workbench themes');
  await hit('open print from the persistent PDF context','.pdf-context:not([hidden]) '+btn('打印预览'));
  await ready();
  assert.deepEqual(await save('print-forms-'+theme),shown,'print result does not inherit workbench colors');
  await toolbar('关闭');
  assert.deepEqual(readFileSync(join(project,formSource)),original);
  await call('Page.setDownloadBehavior',{behavior:'default'});
}

export async function checkPdfPrintLayoutDesktop(context) {
  const { host, activeDocument, openOffice, saveDocument, reopenSavedOffice, evaluate, until, shot, passed, hit,
    valueOf, resize, project, savedChecklistSamples, ui, call, waitForForm } = context;
  const original = readFileSync(join(project,fixture));
  const openPrint = () => hit('open actual PDF print preview','.document-reading-controls:not([hidden]) '+btn('打印预览')+':enabled');
  const toolbar = caption => hit(caption,preview+' .panel-toolbar '+btn(caption)+':not(:disabled)');
  const current = page => evaluate(ui(sheet(page))+'?.getBoundingClientRect().toJSON()');
  const ready = count => until(() => evaluate(`document.querySelectorAll(${JSON.stringify(preview+' [data-pdf-print-page]')}).length === ${count}
    && !${ui(preview+' '+btn('打印'))}?.disabled`),'preview settles at the actual chosen page count');
  const measure = (actual, expected) => assert.ok(Math.abs(actual-expected)<1.1,actual+' differs from '+expected);
  const annotation = () => evaluate(`(() => {
    const image = ${ui(sheet(2)+' img')};
    if (!image?.complete || !image.naturalWidth) return null;
    const canvas = document.createElement('canvas'); canvas.width=image.naturalWidth; canvas.height=image.naturalHeight;
    const ctx = canvas.getContext('2d'); ctx.drawImage(image,0,0);
    return [...ctx.getImageData(Math.floor(canvas.width * ${(385+27)/540}),Math.floor(canvas.height * ${1-(62+27)/320}),1,1).data];
  })()`);
  const expectedSizes = {
    actual: [[540,320],[800,1000]],
    letter: [[792,612],[612,792]],
  };
  const downloads = join(project,'print-output'); mkdirSync(downloads,{recursive:true});
  const filename = fixture.replace(/\.pdf$/u,'-print.pdf');
  // The browser hands an iframe to its system print dialog. Preserve the actual
  // beforeprint document, including its blob URLs, and print it in the same profile.
  async function printWeb(output,count) {
    assert.equal(await evaluate('!window.mokrew && '+ui(preview+' '+btn('导出打印版 PDF'))+'?.disabled'),true);
    await evaluate(`(() => {
      const observer=new MutationObserver(records=>{
        const frame=records.flatMap(record=>[...record.addedNodes]).find(node=>node.matches?.('iframe.office-print-frame'));
        if (!frame) return;
        observer.disconnect();
        frame.contentWindow.addEventListener('beforeprint',()=>{
          const page=frame.contentDocument;
          window.pdfPrintWitness=URL.createObjectURL(new Blob(['<!doctype html>',page.documentElement.outerHTML],{type:'text/html;charset=utf-8'}));
        },{once:true});
      });
      observer.observe(document.body,{childList:true});
    })()`);
    await toolbar('打印');
    const url=await until(()=>evaluate('window.pdfPrintWitness'),'receive the native beforeprint document in Chrome');
    const {targetId}=await call('Target.createTarget',{url,background:true});
    try {
      const {sessionId}=await call('Target.attachToTarget',{targetId,flatten:true});
      await until(async()=> (await call('Runtime.evaluate',{expression:
        'document.readyState==="complete" && document.querySelectorAll(".print-page").length==='+count+
        ' && document.images.length==='+count+' && Array.from(document.images).every(im=>im.complete && im.naturalWidth)'},sessionId)).result.value,
        'load each original PDF artwork in the Chrome print document');
      const {data}=await call('Page.printToPDF',{preferCSSPageSize:true,printBackground:true,displayHeaderFooter:false},sessionId);
      writeFileSync(output,Buffer.from(data,'base64'));
      console.log('Chrome beforeprint output',pageSizes(output));
      if (pageSizes(output).length!==count && savedChecklistSamples) copyFileSync(output,join(savedChecklistSamples,'browser-print-diagnostics.pdf'));
    } finally {
      await call('Target.closeTarget',{targetId});
      await evaluate('URL.revokeObjectURL(window.pdfPrintWitness); delete window.pdfPrintWitness');
    }
  }
  async function download(name, sizes) {
    const output = join(downloads,filename);
    if (process.env.MOKREW_PDF_WEB_EXECUTABLE) await printWeb(output,sizes.length);
    else await toolbar('导出打印版 PDF');
    await until(() => finishedOutput(output), 'download Chromium print-ready PDF for '+name,30000);
    const found = pageSizes(output);
    assert.equal(found.length,sizes.length);
    found.forEach((box,index) => { measure(box[0],sizes[index][0]); measure(box[1],sizes[index][1]) });
    const saved = join(downloads,name+'.pdf');
    copyFileSync(output,saved);
    const { unlinkSync } = await import('node:fs');
    unlinkSync(output);
    return saved;
  }
  async function selectTheme(theme) {
    const label=theme==='light'?'浅色':'深色';
    await hit('open the isolated app appearance preferences','#activity [data-rail-view="account"]');
    await hit('open the current workbench settings','.management-home button[aria-label="设置"]');
    await hit('show general settings','.settings-tabs button[aria-label="常规"]');
    await hit('select workbench theme '+theme,'.theme-options '+btn(label));
    await hit('apply the local acceptance preferences','.management-footer .primary-button');
    await until(()=>evaluate('document.documentElement.dataset.theme==='+JSON.stringify(theme)),'switch the workbench theme');
    await hit('return to the original print source','.management-header '+btn('关闭管理中心'));
  }
  await resize(1470,930);
  await openOffice(fixture,rendered);
  const originalTheme=await evaluate('document.documentElement.dataset.theme');
  const id=await activeDocument();
  const failure='Controlled preview failure on the current PDF';
  await evaluate(`(() => {
    const original=window.fetch;
    window.pdfRestorePrintFetch=()=>{window.fetch=original};
    window.fetch=(url,options)=>{
      if (url==='/api/action' && typeof options?.body==='string') {
        const {action,args}=JSON.parse(options.body);
        if (action==='document.preview' && args.id===${JSON.stringify(id)} && args.print===true) return Promise.reject(new Error(${JSON.stringify(failure)}));
      }
      return original(url,options);
    };
  })()`);
  await openPrint();
  await until(()=>evaluate(`${ui(preview+' [role=status]')}?.textContent.includes(${JSON.stringify(failure)})
    && ${ui(preview+' '+btn('打印'))}?.disabled`),'report an actual failed print-page request with output unavailable');
  await shot('checklist-pdf-59-print-page-error');
  await toolbar('关闭');
  assert.equal(existsSync(join(downloads,filename)),false);
  await evaluate('window.pdfRestorePrintFetch()');
  await openPrint();
  await ready(3);
  measure((await current(1)).width,240 * 4/3);
  measure((await current(2)).width,540 * 4/3);
  measure((await current(3)).height,1000 * 4/3);
  const range = preview+' input[aria-label="打印页码范围"]';
  const rangeMode=preview+' select[aria-label="打印页范围预设"]';
  const sourceScroll=()=>evaluate(`[${ui('.document-body.pdf-document')}.scrollLeft,${ui('.document-body.pdf-document')}.scrollTop]`);
  const beforeModalWheel=await sourceScroll();
  const printSheets=preview+' .office-print-sheets';
  const printPoint=await evaluate(`(() => {
    const sheets=${ui(printSheets)};
    const box=sheets.getBoundingClientRect();
    return {x:box.left+box.width*.5,y:box.top+box.height*.6};
  })()`);
  await evaluate(ui(range)+'.focus()');
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...printPoint,deltaX:0,deltaY:160});
  await until(()=>evaluate(`${ui(printSheets)}.scrollTop>60 && document.activeElement===${ui(range)}`),
    'scroll and keep focus inside the real modal PDF print dialog');
  assert.deepEqual(await sourceScroll(),beforeModalWheel);
  await shot('pdf-print-dialog-scroll-does-not-move-the-source-page');
  await valueOf(rangeMode,'odd');
  await ready(2);
  assert.equal(await current(2),undefined);
  await valueOf(rangeMode,'even');
  await ready(1);
  assert.ok(await current(2));
  await valueOf(rangeMode,'selected');
  await ready(1);
  assert.ok(await current(1));
  await valueOf(range,'3–2');
  await toolbar('应用打印范围和设置');
  await until(() => evaluate(ui(preview+' [role=status]')+'?.textContent === "页码范围无效"'),'reject a reversed print range');
  await valueOf(range,'2–3');
  await toolbar('应用打印范围和设置');
  await ready(2);
  assert.equal(await current(1),undefined);
  await until(async () => { const pixel=await annotation(); return pixel?.[0]>248 && pixel[1]<5 && pixel[2]>248 && pixel[3]===255 },'actual print layer paints the printable annotation');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  const actual = await download('actual-size',expectedSizes.actual);
  const comment = preview+' input[aria-label="打印批注"]';
  await hit('disable printable review comments',comment);
  await ready(2);
  await until(async () => { const pixel = await annotation(); return pixel && (pixel[3]===0 || pixel[1] > 250) },'print comments are omitted by the native projection');
  await valueOf(preview+' select[aria-label="输出纸张"]','letter');
  await ready(2);
  const landscape = await current(2), portrait = await current(3);
  measure(landscape.width,11*96); measure(landscape.height,8.5*96);
  measure(portrait.width,8.5*96); measure(portrait.height,11*96);
  const artwork = await evaluate(ui(sheet(2)+' img')+'.getBoundingClientRect().toJSON()');
  measure(artwork.width,landscape.width); measure(artwork.width/artwork.height,540/320);
  await shot('checklist-pdf-59-selected-letter-print-layout');
  const letter = await download('letter-no-comments',expectedSizes.letter);
  await toolbar('关闭');
  const otherTheme=originalTheme==='light'?'dark':'light';
  await selectTheme(otherTheme);
  await openPrint();
  await ready(3);
  await valueOf(range,'2–3');
  await toolbar('应用打印范围和设置');
  await ready(2);
  await until(async()=>{const pixel=await annotation();return pixel?.[0]>248 && pixel[1]<5 && pixel[2]>248 && pixel[3]===255},
    'render the document-defined annotation color in the other theme');
  const secondTheme=await download('actual-size-'+otherTheme,expectedSizes.actual);
  const rasterPage=(file,page)=>execFileSync('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-png',file]);
  for (const page of [1,2]) assert.deepEqual(rasterPage(actual,page),rasterPage(secondTheme,page),'same actual print pixels in both themes');
  await shot('checklist-pdf-59-actual-print-'+otherTheme);
  await valueOf(range,'SHEET-8');
  await toolbar('应用打印范围和设置');
  await ready(1);
  assert.ok(await current(2));
  await until(()=>evaluate(`${ui(sheet(2)+' img')}?.alt.includes('SHEET-8')`),'the logical label resolves to physical page two');
  await valueOf(preview+' select[aria-label="输出纸张"]','letter');
  await valueOf(preview+' select[aria-label="打印方向"]','portrait');
  await valueOf(preview+' input[aria-label="边距（pt）"]','36');
  await valueOf(preview+' input[aria-label="缩放（%）"]','75');
  await ready(1);
  const forced=await current(2);
  measure(forced.width,8.5*96); measure(forced.height,11*96);
  const printArea=await evaluate(ui(sheet(2)+' .pdf-print-artwork')+'.getBoundingClientRect().toJSON()');
  measure(printArea.left-forced.left,48); measure(printArea.top-forced.top,48);
  measure((await evaluate(ui(sheet(2)+' img')+'.getBoundingClientRect().toJSON()')).width,540);
  await shot('checklist-pdf-59-explicit-print-orientation-margin-and-scale');
  const custom=await download('label-portrait-75-percent-36-pt-margins',[[612,792]]);
  await toolbar('关闭');
  await hit('turn only the source reading viewport clockwise',btn('顺时针旋转视图'));
  await until(()=>evaluate(`${ui('.pdf-stage[data-page="1"] .pdf-surface')}?.style.transform.includes('90deg')`),
    'rotate the actual screen viewport before exporting print output');
  await openPrint();
  await ready(3);
  await valueOf(range,'2–3');
  await toolbar('应用打印范围和设置');
  await ready(2);
  const afterViewRotation=await download('actual-size-rotated-view',expectedSizes.actual);
  for (const page of [1,2]) assert.deepEqual(rasterPage(actual,page),rasterPage(afterViewRotation,page));
  await toolbar('关闭');
  await hit('return the view to the source orientation',btn('逆时针旋转视图'));
  await call('Page.setDownloadBehavior',{behavior:'default'});
  if (originalTheme==='light' || originalTheme==='dark') await selectTheme(originalTheme);
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  await hit('enter the original native editor','button.document-mode[aria-label="编辑"]');
  await hit('show edit tools','.document-ribbon [role=tab][aria-label="编辑"]');
  await hit('write a native source text witness','.document-ribbon button[aria-label="添加文字"]');
  await valueOf('.form-popover input[aria-label="文字"]','Print flow native proof');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(fixture,'canvas.pdf-page');
  const saved = await host.runtime.dispatch('document.preview',{ id:await activeDocument(),page:1 });
  assert.ok(saved.content.pages[0].textItems.some(item => item.text==='Print flow native proof'));
  assert.equal(saved.content.pages[0].width,240);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    for (const [source,name] of [[actual,'pdf-59-actual-print-pages.pdf'],[letter,'pdf-59-letter-print-no-comments.pdf'],
      [secondTheme,'pdf-59-actual-print-'+otherTheme+'.pdf'],
      [custom,'pdf-59-label-portrait-75-percent-36-pt-margins.pdf'],
      [afterViewRotation,'pdf-59-rotated-view-same-native-print.pdf'],
      [join(project,fixture),'pdf-59-native-source-reopened.pdf']]) copyFileSync(source,join(savedChecklistSamples,name));
  }
  passed('PDF-R081','PDF-R084','PDF-E258','PDF-E259','PDF-E260','PDF-E261','PDF-V139');
}

const corePrint='pdf-84-tagged-and-ruled-table-conversion.pdf';
export const pdfCorePrintFixtures=[corePrint];
export async function checkPdfCorePrintDesktop({openOffice,resize,project,call,hit,until,evaluate,ui,shot,savedChecklistSamples,
  valueOf,activeDocument,host}) {
  const original=readFileSync(join(project,corePrint));
  const downloads=join(project,'dirty-print');
  const destination=savedChecklistSamples??downloads;
  mkdirSync(downloads,{recursive:true});
  const {unlinkSync}=await import('node:fs');
  await resize(1570,990);
  await openOffice(corePrint,rendered);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const visible=text=>evaluate(`[...document.querySelectorAll('.pdf-stage[data-page="1"] .pdf-text span')]
    .some(node=>node.textContent===${JSON.stringify(text)})`);
  const printMeasurements=[];
  const {readdirSync}=await import('node:fs');
  const {holdSecondPage,releaseSecondPage,profileStage}=await import('./pdf-core-print-probe.mjs');
  await call('Performance.enable');
  const toolbar=caption=>hit(caption,preview+' .panel-toolbar '+btn(caption)+':enabled');
  const openPreview=()=>hit('preview the current document without saving','.document-reading-controls:not([hidden]) '+btn('打印预览'));
  await holdSecondPage(evaluate);
  await openPreview();
  await until(()=>evaluate('window.printProbe.held'),'hold the second rendered sheet');
  await toolbar('关闭');
  const cancelled=await releaseSecondPage(evaluate,until);
  assert.deepEqual(readdirSync(downloads),[]);
  const capture=async label=>{
    const preparation=await profileStage(call,downloads,async()=>{
      await openPreview();
      await until(()=>evaluate('Boolean('+ui(preview+' '+btn('导出打印版 PDF')+':enabled')+') && Boolean('+ui(sheet(1)+' img')+'?.naturalWidth)'),
        'render the whole book for print');
    });
    await shot('pdf-k201-print-'+label);
    const file=join(downloads,corePrint.replace('.pdf','-print.pdf'));
    const delivery=await profileStage(call,downloads,async()=>{
      await toolbar('导出打印版 PDF');
      await until(()=>finishedOutput(file),'wait for the actual print-ready file',30000);
    });
    const phases=await evaluate(`performance.getEntriesByType('measure').filter(e=>e.name.startsWith('mokrew.pdf.print.'))
      .map(e=>({name:e.name.split('.').pop(),ms:e.duration,...e.detail}))`);
    assert.deepEqual(phases.map(e=>e.name).sort(),['encode','mount','plan','preview','publish']);
    assert.equal(phases.find(e=>e.name==='preview').pages,2);
    assert.equal(phases.find(e=>e.name==='preview').failed,0);
    const output=join(destination,label+'.pdf');
    let properties;
    const verification=await profileStage(call,downloads,async()=>{
      copyFileSync(file,output);unlinkSync(file);
      assert.equal(pageSizes(output).length,2);
      properties=JSON.parse(execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',`import pikepdf as p,sys,json
with p.open(sys.argv[1]) as a,p.open(sys.argv[2]) as b:
    assert len(a.pages)==len(b.pages)==2
    assert not b.check_pdf_syntax()
    print(json.dumps(dict(sourceObjects=len(a.objects),outputObjects=len(b.objects))))`,join(project,corePrint),output],{encoding:'utf8'}));
    });
    assert.deepEqual(readdirSync(downloads),[]);
    const outputBytes=readFileSync(output).length;
    assert.equal(phases.find(e=>e.name==='encode').bytes,outputBytes);
    printMeasurements.push({label,source:corePrint,pages:2,...properties,sourceBytes:original.length,outputBytes,
      previewMs:preparation.wallMs,clickToDownloadMs:delivery.wallMs,copyAndVerifyMs:verification.wallMs,
      phases,preparation,delivery,verification,cancelled});
    await toolbar('关闭');
  };
  await until(()=>visible('Harbor manifest'),'locate the tagged title');
  await capture('saved-print');
  await hit('enter editing on the same page',btn('编辑')+'.document-mode');
  const ribbon='.document-ribbon:not([hidden])';
  const dialog='.pdf-find-replace[open]';
  await hit('open native text editing',ribbon+' [role=tab][aria-label="开始"]');
  await hit('replace only the title',ribbon+' '+btn('查找替换'));
  await valueOf(dialog+' input[aria-label="查找文字"]','Harbor manifest');
  await valueOf(dialog+' input[aria-label="替换为"]','Harbor bulletin');
  await hit('preview the affected region',dialog+' '+btn('预览替换范围'));
  await hit('accept the first title only',dialog+' input[aria-label="确认第 1 项"]');
  await hit('commit to the active AST',dialog+' '+btn('替换已确认项目'));
  await until(()=>visible('Harbor bulletin'),'read the changed title from the native text layer');
  assert.equal((await status()).dirty,true);
  await hit('read the changed AST without saving',btn('只读')+'.document-mode');
  await until(()=>visible('Harbor bulletin'),'retain the active revision while printing');
  await capture('active-print');
  const after=await status();
  assert.equal(after.cursor,1);
  assert.equal(after.dirty,true);
  assert.deepEqual(readFileSync(join(project,corePrint)),original);
  for(const origin of ['active','saved']) {
    const result=await host.runtime.dispatch('document.preview',{id,view:'page-copy',pdfSource:origin,pageNumbers:[1,2]});
    assert.equal(result.pdfOutput.origin.kind,origin);
    writeFileSync(join(destination,origin+'-pages.pdf'),Buffer.from(result.content.base64,'base64'));
  }
  const proof=execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',String.raw`import pymupdf,sys,json,hashlib
from PIL import Image,ImageChops
from pathlib import Path
base=Path(sys.argv[1])
images={}
for origin,title in [('saved','Harbor manifest'),('active','Harbor bulletin')]:
    with pymupdf.open(base/(origin+'-pages.pdf')) as d:
        assert title in d[0].get_text()
    with pymupdf.open(base/(origin+'-print.pdf')) as d:
        pages=[]
        for page in d:
            px=page.get_pixmap(matrix=pymupdf.Matrix(2,2))
            pages.append(Image.frombytes('RGB',(px.width,px.height),px.samples))
        images[origin]=pages
a,b=images.values()
assert len(a)==len(b)==2 and a[0].size==b[0].size
assert ImageChops.difference(a[1],b[1]).getbbox() is None
box=ImageChops.difference(a[0],b[0]).getbbox()
width,height=a[0].size
assert box and box[0]>width*.08 and box[2]<width*.39 and box[1]>height*.10 and box[3]<height*.20,(box,width,height)
print(json.dumps(dict(bbox=box,width=width,height=height,unchangedPage=hashlib.sha256(a[1].tobytes()).hexdigest())))`,destination],{encoding:'utf8'});
  console.log('Measured PDF-K-201',proof);
  writeFileSync(join(destination,'printed.json'),proof);
  writeFileSync(join(destination,'print-times.json'),JSON.stringify(printMeasurements,null,2));
}
