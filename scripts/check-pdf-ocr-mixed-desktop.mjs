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
import {createHash} from 'node:crypto';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const mixed='pdf-ui-mixed-native-ocr-line-20261211.pdf';
const batch='pdf-21-scan-adjustments-and-export.pdf';
export const pdfMixedOcrFixtures=[mixed,batch];

export async function checkPdfMixedOcrDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,valueOf}) {
  assert.equal(process.platform,'darwin');
  const panel='.pdf-ocr-panel';
  const language=panel+' select[aria-label="识别语言"]';
  const button=label=>panel+' button[aria-label='+JSON.stringify(label)+']:not([disabled],[hidden])';
  const card=(page,state='')=>`${panel} [data-ocr-page="${page}"]${state ? `[data-ocr-status="${state}"]` : ''}`;
  const first=page=>card(page)+' [data-ocr-line="1"]';
  const canvas='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const find='.document-reading-controls input[type=search]';
  const api=async query=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),...query})).content;
  const expectCard=(page,state)=>until(()=>evaluate('Boolean('+ui(card(page,state))+')'),`display OCR page ${page} as ${state}`,60000);
  const lines=page=>evaluate(`Array.from(${ui(card(page))}?.querySelectorAll('textarea') ?? [],line=>line.value)`);
  const key=async(name,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:name,code:name,windowsVirtualKeyCode});
  };
  const search=async value=>{
    await evaluate(ui(find)+'.focus(); '+ui(find)+'.select()');
    await call('Input.insertText',{text:value});
    await key('Enter',13);
  };
  const correct=async (selector,value)=>{
    await evaluate(ui(selector)+'.focus(); '+ui(selector)+'.select()');
    await call('Input.insertText',{text:value});
    assert.equal(await evaluate(ui(selector)+'.value'),value);
  };
  async function showRecognition(file) {
    await openOffice(file,canvas);
    if (await evaluate('Boolean('+ui('button.document-mode[aria-label="编辑"]')+')')) {
      await hit('open the selected PDF in edit mode','button.document-mode[aria-label="编辑"]');
    }
    await hit('switch to PDF tools','[role=tab][aria-label="工具"]');
    await hit('open the local recognition panel','button[aria-label="扫描识别"]');
    await until(()=>evaluate('Boolean('+ui(language+' option[value="en-US"]')+')'),'load installed Vision languages');
    await valueOf(language,'en-US');
  }

  await resize(1510,930);
  const source=join(project,mixed);
  const original=readFileSync(source);
  // An unconfirmed recognition result must never enter a content stream,
  // including when a completed page precedes an aborted page in a batch.
  const snapshots=[];
  async function checkpoint(label,input){
    const id=await activeDocument();
    const {revision,cursor,dirty}=await host.runtime.dispatch('document.status',{id});
    const session=host.runtime.tree.startById('mokrew.document.pdf').get(id).native;
    const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
    const compiled=digest(session.serialize());
    assert.equal(compiled,digest(input));
    assert.equal(dirty,false);
    const state={revision,cursor,dirty,compiled};
    snapshots.push({label,...state});
    return state;
  }
  await showRecognition(mixed);
  const beforeVision=await checkpoint('mixed-open',original);
  await hit('run Vision on the same line of native and scanned text',button('识别当前页'));
  await expectCard(1,'done');
  assert.deepEqual(await checkpoint('candidate',original),beforeVision);
  const recognized=await lines(1);
  assert.deepEqual(recognized,['SCANNED BRAVO','NATIVE ALPHA']);
  const coverage=await evaluate(ui(card(1)+' .pdf-ocr-page-source')+'?.textContent');
  assert.match(coverage,/原生文字.*扫描图像.*已略过原生文字重叠 [2-9]/u);
  const corrected='SCANNED ACCEPTED';
  await correct(first(1),corrected);
  await until(()=>evaluate('Boolean('+ui('.pdf-ocr-region')+')'),'draw the actual corrected OCR range');
  await shot('pdf-ocr-mixed-native-page-with-exact-overlap-excluded');
  await hit('write corrected image text as a searchable layer',button('写入可搜索文字层'));
  await until(async()=> (await api({view:'search',query:corrected})).matches[0]?.source==='ocr','read corrected text from the actual PDF layer');
  let result=(await api({page:1,textHitGeometry:true})).pages[0];
  const texts=page=>page.textItems.map(item=>[item.text,item.source ?? 'native']);
  const expected=[['NATIVE ALPHA','native'],[corrected,'ocr'],['NATIVE ALPHA','ocr'],['NATIVE END','native']];
  assert.deepEqual(texts(result),expected);
  const scan=result.textItems.find(item=>item.text===corrected);
  assert.ok(scan.x>185 && scan.x<220 && scan.y>200 && scan.y<221 && scan.width>180,JSON.stringify(scan));
  assert.equal(scan.glyphOutlineStatus,'not-painted');
  assert.deepEqual(readFileSync(source),original);
  await hit('undo the native OCR layer write','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> !(await api({view:'search',query:corrected})).matches.length,'remove only the OCR edit via undo');
  await hit('redo the native OCR layer write','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> (await api({view:'search',query:corrected})).matches[0]?.source==='ocr','restore only the OCR edit via redo');
  await saveDocument();
  if (savedChecklistSamples) {
    const unedited=join(savedChecklistSamples,'mixed-page-original.pdf'), saved=join(savedChecklistSamples,'mixed-page-reopened.pdf');
    writeFileSync(unedited,original);
    copyFileSync(source,saved);
    const pixels=path=>execFileSync('pdftoppm',['-r','144','-singlefile','-png',path]);
    assert.deepEqual(pixels(saved),pixels(unedited));
  }
  await reopenSavedOffice(mixed,canvas);
  result=(await api({page:1,textHitGeometry:true})).pages[0];
  assert.deepEqual(texts(result),expected);
  const extracted=(await api({view:'text',pageNumbers:[1]})).pages[0].text;
  assert.equal(extracted.trim(),'NATIVE ALPHA '+corrected+'\nNATIVE ALPHA\nNATIVE END');
  await search(corrected);
  await until(()=>evaluate('Boolean('+ui('.document-search-source[data-text-source="ocr"]:not([hidden])')+')'),
    'show that the exact located result came from the recognition layer');
  await until(()=>evaluate('getSelection().toString()==='+JSON.stringify(corrected)),'select the settled OCR match on the canvas');
  const copied=await evaluate(`(() => { const data=new DataTransfer();
    document.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));
    return data.getData('text/plain'); })()`);
  assert.equal(copied,corrected);
  await search('ALPHA '+corrected);
  await until(()=>evaluate('Boolean('+ui('.document-search-source[data-text-source="mixed"]:not([hidden])')+')'),
    'find a phrase that crosses from native glyphs to recognized words');
  await until(()=>evaluate('getSelection().toString().includes('+JSON.stringify(corrected)+') && getSelection().toString().startsWith("ALPHA")'),
    'wait for the mixed-source search range to settle');
  const mixedCopy=await evaluate(`(() => { const data=new DataTransfer();
    document.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));
    return data.getData('text/plain'); })()`);
  assert.equal(mixedCopy,'ALPHA '+corrected);
  await search('NATIVE ALPHA');
  await until(()=>evaluate(ui('.pdf-find-count')+'?.textContent==="1 / 2"'),'find the native line and the distinct scanned repeat only');
  assert.equal(await evaluate('Boolean('+ui('.document-search-source[data-text-source="native"]:not([hidden])')+')'),true);
  await hit('locate the separately scanned repetition','button[aria-label="下一处匹配"]');
  await until(()=>evaluate('Boolean('+ui('.document-search-source[data-text-source="ocr"]:not([hidden])')+')'),
    'keep the separate scanned line searchable and identifiable');
  await shot('pdf-reopened-hybrid-page-recognition-source');

  const replace='.pdf-find-replace[open]';
  await hit('enter editing on the saved hybrid PDF','button.document-mode[aria-label="编辑"]');
  await hit('open home search tools','.document-ribbon [role=tab][aria-label="开始"]');
  await hit('inspect replacement eligibility of the native and reconstructed matches','.document-ribbon button[aria-label="查找替换"]:enabled');
  await valueOf(replace+' input[aria-label="查找文字"]','NATIVE ALPHA');
  await valueOf(replace+' input[aria-label="替换为"]','TEST NATIVE');
  await hit('preview the two actual distinct text sources',replace+' button[aria-label="预览替换范围"]');
  await until(()=>evaluate(`Boolean(${ui(replace+' .pdf-find-replace-match input:enabled')})
    && Boolean(${ui(replace+' .pdf-find-replace-match input:disabled')})
    && ${ui(replace+' .pdf-find-replace-detail:not([data-pdf-replacement-value])')}?.textContent.includes('识别文字')`),
    'allow only the original native range and direct the OCR match to recognition tools');
  await shot('pdf-replace-native-and-recognized-matches');
  await hit('close OCR replacement review without editing',replace+' button[aria-label="关闭"]');

  const batchPath=join(project,batch), originalBatch=readFileSync(batchPath);
  await toggleMax(false);
  await showRecognition(batch);
  const beforeBatch=await checkpoint('batch-open',originalBatch);
  const id=await activeDocument();
  await evaluate(`(() => {
    const original=window.fetch;
    const transport=window.mixedOcrTransport={pages:[],ready:false,aborted:false};
    window.fetch=(url,options)=>{
      if (url!=='/api/action' || typeof options?.body!=='string') return original(url,options);
      const payload=JSON.parse(options.body), args=payload.args;
      if (payload.action!=='document.preview' || args?.id!==${JSON.stringify(id)} || args.view!=='ocr') return original(url,options);
      transport.pages.push(args.page);
      const count=transport.pages.filter(page=>page===args.page).length;
      if (args.page===3 && count===1) return original(url,{...options,body:JSON.stringify({...payload,args:{...args,languages:['zz-ZZ']}})});
      if (args.page!==2 || count!==1) return original(url,options);
      return new Promise((resolve,reject)=>{
        options.signal?.addEventListener('abort',()=>{transport.aborted=true;reject(options.signal.reason);},{once:true});
        original(url,options).then(async response=>{
          const body=await response.clone().text();
          transport.ready=body.includes('coverage') && body.includes('runs');
          if (!transport.ready) resolve(response);
        },reject);
      });
    };
    transport.restore=()=>{window.fetch=original};
  })()`);
  await valueOf(panel+' input[aria-label="页码范围"]','1-3');
  await hit('recognize the selection of three mixed source pages',button('识别指定页'));
  await expectCard(1,'done');
  await expectCard(2,'reading');
  await until(()=>evaluate('window.mixedOcrTransport.ready'),'wait until actual Vision has processed the held second page',60000);
  await hit('stop delivering the current recognition batch',button('停止识别'));
  await expectCard(2,'cancelled');
  await expectCard(3,'cancelled');
  assert.equal(await evaluate('window.mixedOcrTransport.aborted'),true);
  assert.deepEqual(await checkpoint('batch-stopped',originalBatch),beforeBatch);
  assert.deepEqual(readFileSync(batchPath),originalBatch);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'candidate-snapshots.json'),JSON.stringify(snapshots,null,2));
  const retained='OCR BATCH CORRECTION RETAINED';
  await correct(first(1),retained);
  await hit('retry only the unfinished pages',button('重试未完成页'));
  await expectCard(2,'done');
  await expectCard(3,'error');
  assert.match(await evaluate(ui(card(3))+'?.textContent'),/Unsupported recognition language/i);
  assert.match(await evaluate(ui(panel+' [role=status]')+'?.textContent'),/pdf-21.*2 \/ 3/u);
  assert.equal(await evaluate(ui(first(1))+'.value'),retained);
  assert.deepEqual(readFileSync(batchPath),originalBatch);
  await shot('pdf-ocr-queue-partial-vision-language-failure');
  await hit('retry the page that actually failed in Vision',button('重试未完成页'));
  await expectCard(3,'done');
  assert.deepEqual(await evaluate('window.mixedOcrTransport.pages'),[1,2,2,3,3]);
  await evaluate('window.mixedOcrTransport.restore()');
  assert.equal(await evaluate(ui(first(1))+'.value'),retained);
  await verifyNumbers({ui,evaluate,hit},[1,2]);
  await hit('write the retained correction and recovered page layers',button('写入可搜索文字层'));
  await until(async()=> (await api({view:'search',query:retained})).matches[0]?.source==='ocr','write the successfully retained correction');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(batchPath,join(savedChecklistSamples,'pdf-21-retried-ocr-layer.pdf'));
  await reopenSavedOffice(batch,canvas);
  for (const page of [1,2,3]) {
    const saved=(await api({page})).pages[0];
    assert.ok(saved.textItems.some(item=>item.source==='ocr') && saved.textItems.some(item=>item.source!=='ocr'));
  }
  assert.equal((await api({view:'search',query:retained})).matches[0].page,1);
  await shot('pdf-ocr-retried-batch-reopened');
}

async function verifyNumbers({ui,evaluate,hit},pages){
  for(const page of pages){
    const card='.pdf-ocr-panel [data-ocr-page="'+page+'"]';
    const query=card+' input[aria-label="已核对金额或编号"]';
    const warnings=await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(query)}),x=>x.parentElement.nextElementSibling.querySelector('textarea').value)`);
    assert.deepEqual(warnings,['03 Signed intake retained on file']);
    await hit('compare the disputed register line number 03 with the paper source',query);
  }
}
export const pdfCoreOcrRangeFixtures=[batch];
export async function checkPdfCoreOcrRangeDesktop(ctx){
  const {activeDocument,evaluate,hit,host,openOffice,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,
    shot,ui,until,valueOf}=ctx;
  await resize(1510,930);
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page',panel='.pdf-ocr-panel ';
  const button=label=>panel+'button[aria-label="'+label+'"]';
  const read=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content.pages[0];
  const counts=async()=>Promise.all([1,2,3].map(async page=>(await read(page)).textItems.filter(item=>item.source==='ocr').length));
  const check=(target,label)=>until(async()=>String(await counts())===String(target),label);
  await openOffice(batch,canvas);
  await hit('begin OCR in the active PDF','button.document-mode[aria-label="编辑"]');
  await hit('show native PDF tools','[role=tab][aria-label="工具"]');
  await hit('show OCR panel','button[aria-label="扫描识别"]');
  const lang=panel+'select[aria-label="识别语言"]';
  await until(()=>evaluate('Boolean('+ui(lang+' option[value="en-US"]')+')'),'confirm the installed language');
  await valueOf(lang,'en-US');
  await valueOf(panel+'input[aria-label="页码范围"]','1-3');
  await hit('request all three pages',button('识别指定页'));
  await until(()=>evaluate('document.querySelectorAll(".pdf-ocr-page[data-ocr-status=done]").length===3'),'finish three pages',60000);
  const save=button('写入可搜索文字层');
  assert.equal(await evaluate(ui(save)+'.disabled'),true);
  await hit('exclude the second OCR result',panel+'input[aria-label="写入第 2 页"]');
  await verifyNumbers(ctx,[1]);
  await shot('pdf-core-ocr-confirm-1-3');
  await hit('commit only selected accepted pages',save+':enabled');
  const expected=[6,0,6];
  await check(expected,'only first and last pages were committed');
  for(const [name,target] of [['撤销',[0,0,0]],['重做',expected]]){
    await hit(name,'.office-quick-actions button[aria-label="'+name+'"]:enabled');
    await check(target,'check range after '+name);
  }
  await saveDocument();
  await reopenSavedOffice(batch,canvas);
  assert.deepEqual(await counts(),expected);
  const confirmed=(await read(1)).textItems.find(i=>i.source==='ocr'&&i.text==='03 Signed intake retained on file');
  assert.equal(confirmed.ocrRecognition.channel,'editor');
  assert.ok(confirmed.ocrRecognition.confirmed);
  if(savedChecklistSamples){
    copyFileSync(join(project,batch),join(savedChecklistSamples,'pages-1-and-3.pdf'));
    writeFileSync(join(savedChecklistSamples,'confirmation.json'),JSON.stringify({counts:expected,details:confirmed.ocrRecognition}));
  }
  await shot('pdf-core-ocr-1-3-reopened');
  console.log('Verified OCR confirmation, one undo and one redo, reopened counts 6/0/6 and editor provenance.');
}
