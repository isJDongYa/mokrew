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
  await showRecognition(mixed);
  await hit('run Vision on the same line of native and scanned text',button('识别当前页'));
  await expectCard(1,'done');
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
