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
import { copyFileSync, mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pdf-47-viewport-physical-scale.pdf';
const other='pdf-49-canal-map-background-and-image-watermark.pdf';
const scan='pdf-20-scanned-registration-and-ocr.pdf';
const signed='comparison-30-certified-and-approved.pdf';
export const pdfEditorSafetyFixtures=[fixture,other,scan,signed];
const canvas=page=>`.pdf-stage[data-page="${page}"]:not([hidden]) canvas.pdf-page`;
const button=caption=>`button[aria-label=${JSON.stringify(caption)}]`;
const editing='button.document-mode[aria-label="编辑"]';
const ribbon='.document-ribbon:not([hidden])';
const readPage='.document-reading-controls:not([hidden]) input[aria-label="页码"]';

export async function checkPdfKeyboardDesktop(context) {
  const {activeDocument,call,evaluate,host,passed,project,reopenSavedOffice,resize,savedChecklistSamples,shot,toggleMax,ui,until}=context;
  const author='Keyboard-only PDF native edit';
  const activate=async selector=>{
    await until(()=>evaluate(`(() => {
      const control=${ui(selector)};
      if (!control || control.disabled || control.closest('[hidden],[inert]')) return false;
      control.focus({preventScroll:true}); return document.activeElement===control;
    })()`),'a keyboard-focusable control '+selector);
    await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13,nativeVirtualKeyCode:13,text:'\r',unmodifiedText:'\r'});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  };
  await resize(1560,980);
  await activate('.file-row[aria-label='+JSON.stringify(fixture)+']');
  await until(()=>evaluate(`Boolean(${ui(canvas(1))} && ${ui('.tab[data-active=true] .title[aria-label='+JSON.stringify(fixture)+']')})`),'Enter opens and draws the PDF');
  await activate('[data-window=editor] .dock-nav-menu');
  await activate('[role=menuitem][aria-label="最大化"]');
  await activate(editing);
  await activate(ribbon+' [role=tab][aria-label="编辑"]');
  await activate(ribbon+' '+button('添加文字'));
  const input='.form-popover input[aria-label="文字"]';
  await until(()=>evaluate(`document.activeElement===${ui(input)}`),'native edit form focuses the text entry from keyboard');
  await call('Input.insertText',{text:author});
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13,nativeVirtualKeyCode:13,text:'\r',unmodifiedText:'\r'});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  const id=await activeDocument();
  await until(async()=>((await host.runtime.dispatch('document.status',{id})).dirty),'the native revision is pending after a keyboard edit');
  await activate(ribbon+' .office-quick-actions '+button('保存'));
  await until(async()=>!(await host.runtime.dispatch('document.status',{id})).dirty,'save the native PDF through an actual focused key action');
  await shot('checklist-pdf-keyboard-open-edit-save');
  await reopenSavedOffice(fixture,canvas(1));
  const saved=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  assert.ok(saved.pages[0].textItems.some(item=>item.text===author));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-47-keyboard-native-reopened.pdf'));
  }
  passed('PDF-V121');
}

export async function checkPdfIsolationDesktop(context) {
  const {activeDocument,call,evaluate,hit,host,openOffice,passed,project,resize,savedChecklistSamples,saveDocument,shot,toggleMax,ui,until,valueOf,waitForForm}=context;
  const name='same.pdf';
  const a=join(project,'harbor-a',name), b=join(project,'harbor-b',name);
  for (const [dir,path,source] of [['harbor-a',a,fixture],['harbor-b',b,other]]) {
    mkdirSync(join(project,dir),{recursive:true});
    copyFileSync(join(project,source),path);
  }
  const beforeB=readFileSync(b);
  const title=selector=>`.tab .title[title=${JSON.stringify(selector)}]`;
  const row=selector=>`.file-row[data-path=${JSON.stringify(selector)}]`;
  const read=async(id,page=1)=>(await host.runtime.dispatch('document.preview',{id,page})).content;
  const visible=needle=>evaluate(`${ui('.pdf-stage[data-page="1"] .pdf-text')}?.textContent.includes(${JSON.stringify(needle)})`);
  const zoom='.document-pane input[data-zoom]';
  const openFiles=async path=>{
    await hit('choose same named PDF from '+path,row(path));
    return until(async()=>await evaluate(`Boolean(${ui('.tab[data-active="true"] '+title(path).slice(5))} && ${ui(canvas(1))})`) && await activeDocument(),
      'open the selected alias in its own tab');
  };
  const holdResult=(id,view,witness)=>evaluate(`(() => {
    const original=window.fetch;
    const state={ready:false,returned:false,aborted:false};
    window.pdfLateResult=state;
    window.fetch=(url,options)=>{
      if(url!=='/api/action'||typeof options?.body!=='string') return original(url,options);
      const {action,args}=JSON.parse(options.body);
      if(action!=='document.preview'||args.id!==${JSON.stringify(id)}||args.view!==${JSON.stringify(view)}) return original(url,options);
      options.signal?.addEventListener('abort',()=>{state.aborted=true},{once:true});
      const response=original(url,{...options,signal:undefined});
      void response.then(async packet=>{state.ready=(await packet.clone().text()).includes(${JSON.stringify(witness)})});
      return new Promise((resolve,reject)=>{state.release=()=>response.then(packet=>{state.returned=true;resolve(packet)},reject)});
    };
    state.restore=()=>{window.fetch=original};
  })()`);
  const releaseResult=async()=>{
    await evaluate('window.pdfLateResult.release(); window.pdfLateResult.restore()');
    await until(()=>evaluate('window.pdfLateResult.returned'),'deliver the delayed host response after the view change');
  };
  await resize(1560,970);
  await evaluate(`${ui('.file-list')}.dispatchEvent(new KeyboardEvent('keydown',{key:'F10',shiftKey:true,bubbles:true}))`);
  await hit('load the two nested PDF test folders','[role=menuitem][aria-label="刷新"]');
  for (const dir of ['harbor-a','harbor-b']) await hit('expand '+dir,`.file-row[aria-label=${JSON.stringify(dir)}]`);
  const first=await openFiles(a);
  await toggleMax(true);
  await valueOf(zoom,'150');
  await until(()=>evaluate(ui('.pdf-zoom-status')+'?.textContent.includes("150")'),'set a distinct zoom for the first file');
  await hit('edit the first PDF only',editing);
  await hit('show native editing tools',ribbon+' [role=tab][aria-label="编辑"]');
  await hit('append a native edit for the first PDF only',ribbon+' '+button('添加文字'));
  const draft='Only in harbor A native draft';
  await valueOf('.form-popover input[aria-label="文字"]',draft);
  await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
  await waitForForm();
  await until(()=>visible(draft),'the first file actually renders its native draft');
  const displayed='.pdf-stage[data-page="1"] [data-office-pdf-text]';
  await evaluate(`(() => {
    const text=[...document.querySelectorAll(${JSON.stringify(displayed)})].find(node=>node.textContent===${JSON.stringify(draft)});
    const r=text.getBoundingClientRect();
    text.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:r.left+2,clientY:r.top+r.height/2}));
  })()`);
  await until(()=>evaluate(`${ui('.pdf-selection-status')}?.textContent==='原生文字'`),'select a native text item in the first PDF');
  await hit('use the first PDF reader for a suspended page render','button.document-mode[aria-label="只读"]');
  await until(()=>evaluate('Boolean('+ui(readPage)+')'),'return to the PDF reader');
  await hit('show saved page geometry at 150 percent',button('单页查看'));
  await evaluate(`(() => {
    const original=window.fetch;
    const state={sent:false,aborted:false,finished:false};
    window.pdfDelayedPreview=state;
    window.fetch=(url,options)=>{
      if(url!=='/api/action'||typeof options?.body!=='string') return original(url,options);
      const {action,args}=JSON.parse(options.body);
      if(action!=='document.preview'||args.id!==${JSON.stringify(first)}||args.page!==2||args.view==='workbench') return original(url,options);
      state.sent=true;
      options.signal?.addEventListener('abort',()=>{state.aborted=true},{once:true});
      const issued=original(url,{...options,signal:undefined});
      return new Promise((resolve,reject)=>{state.release=()=>issued.then(response=>{state.finished=true;resolve(response)},reject)});
    };
    state.restore=()=>{window.fetch=original};
  })()`);
  await valueOf(readPage,'2');
  await until(()=>evaluate('window.pdfDelayedPreview.sent'),'issue a real page projection on the first tab');
  await toggleMax(false);
  const second=await openFiles(b);
  assert.notEqual(first,second);
  await until(()=>evaluate('window.pdfDelayedPreview.aborted'),'switching tabs cancels the old raster request');
  await until(()=>visible('Canal map: authors'),'the second same-name file renders its own native content');
  const independentZoom=await evaluate(ui('.pdf-zoom-status')+'?.textContent');
  assert.ok(!independentZoom.includes('150'));
  assert.equal(await evaluate(ui('.pdf-selection-status')+'?.hidden'),true);
  assert.ok(!(await read(second)).pages[0].textItems.some(item=>item.text===draft));
  const currentPage=await evaluate(ui('.pdf-page-status')+'?.textContent');
  await evaluate('window.pdfDelayedPreview.release(); window.pdfDelayedPreview.restore()');
  await until(()=>evaluate('window.pdfDelayedPreview.finished'),'receive the deliberately late first PDF page response');
  assert.equal(await activeDocument(),second);
  assert.ok(await visible('Canal map: authors'));
  assert.equal(await evaluate(ui('.pdf-page-status')+'?.textContent'),currentPage);
  assert.ok(!await evaluate(`${ui('.pdf-stage[data-page="2"] .pdf-text')}?.textContent.includes('Source Rotate 90')`));
  await shot('checklist-pdf-same-name-tab-old-render-discarded');
  await hit('go back to the first same-name tab',title(a));
  await toggleMax(true);
  await until(()=>evaluate(ui('.pdf-zoom-status')+'?.textContent.includes("150")'),'returning to the first tab restores its own zoom');
  await valueOf(readPage,'1');
  await editAndSave();
  async function editAndSave() {
    await hit('return to the first PDF native draft',editing);
    await until(async()=>(await host.runtime.dispatch('document.status',{id:first})).dirty,'the first PDF draft remained live independently');
    assert.ok((await read(first)).pages[0].textItems.some(item=>item.text===draft));
    await saveDocument();
  }
  assert.deepEqual(readFileSync(b),beforeB);
  await toggleMax(false);
  await hit('close the first tab after its native file is saved',title(a)+' ~ .tab-close');
  await until(()=>evaluate('!'+ui(title(a))),'close the saved alias before reopening');
  await host.runtime.dispatch('document.discard',{id:first});
  const reopened=await openFiles(a);
  assert.notEqual(reopened,first);
  assert.ok((await read(reopened)).pages[0].textItems.some(item=>item.text===draft));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(a,join(savedChecklistSamples,'pdf-47-same-name-first-native-reopened.pdf'));
    copyFileSync(b,join(savedChecklistSamples,'pdf-49-same-name-second-original.pdf'));
  }
  if (process.platform==='darwin') {
    const scanBytes=readFileSync(join(project,scan));
    await openOffice(scan,canvas(1));
    const scanId=await activeDocument();
    const scanPanel='.pdf-ocr-panel';
    const current=scanPanel+' button[aria-label="识别当前页"]:enabled';
    if (await evaluate('Boolean('+ui(editing)+')')) await hit('edit the scanned PDF',editing);
    await hit('show document tools',ribbon+' [role=tab][aria-label="工具"]');
    await hit('open local recognition on the scan',button('扫描识别'));
    await until(()=>evaluate('Boolean('+ui(current)+')'),'local recognition is ready');
    await holdResult(scanId,'ocr','OCR-DELTA-20');
    await valueOf(scanPanel+' select[aria-label="识别语言"]','en-US');
    await hit('recognize the scanned page with the actual host service',current);
    await until(()=>evaluate('window.pdfLateResult.ready'),'receive real Vision text while holding its delivery to the scan view',60000);
    assert.equal(await evaluate(`${ui(scanPanel+' [data-ocr-page="1"]')}?.dataset.ocrStatus`),'reading');
    await toggleMax(false);
    await hit('select the other same-name tab while recognition is pending',title(b));
    await until(async()=>await activeDocument()===second && await visible('Canal map: authors'),'the other tab owns the rendered document');
    await releaseResult();
    assert.equal(await activeDocument(),second);
    assert.ok(await visible('Canal map: authors'));
    assert.equal(await evaluate('Boolean('+ui(scanPanel)+')'),false);
    assert.equal(await evaluate(`${ui('.document-pane')}?.innerText.includes('OCR-DELTA-20')`),false);
    assert.deepEqual(readFileSync(join(project,scan)),scanBytes);
    assert.deepEqual(readFileSync(b),beforeB);
    await shot('checklist-pdf-late-ocr-result-stays-out-of-other-document');
  }
  await hit('return to the second same-name PDF for its own search',title(b));
  if (await evaluate('Boolean('+ui('button.document-mode[aria-label="只读"]')+')')) {
    await hit('use the second PDF reader for a pending search','button.document-mode[aria-label="只读"]');
  }
  const find='.document-reading-controls:not([hidden]) input[type="search"]';
  await until(()=>evaluate('Boolean('+ui(find)+')'),'the second reader has its own search field');
  const surface='.pdf-document';
  await evaluate(`${ui(surface)}.focus({preventScroll:true})`);
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:' ',code:'Space',windowsVirtualKeyCode:32});
  await until(()=>evaluate(`Boolean(${ui(surface+'[data-pdf-pan]')})`),'temporarily pan only the second same-name PDF');
  await hit('switch same-name tabs while Space is held',title(a));
  await until(async()=>await activeDocument()===reopened && await visible(draft),'the first native paper replaces the temporary pan view');
  assert.equal(await evaluate(`Boolean(${ui(surface+'[data-pdf-pan]')})`),false);
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:' ',code:'Space',windowsVirtualKeyCode:32});
  await hit('resume the second reader before searching',title(b));
  await until(async()=>await activeDocument()===second && await visible('Canal map: authors'),'retain both source tabs after releasing Space');
  assert.equal(await evaluate(`Boolean(${ui(surface+'[data-pdf-pan]')})`),false);
  await holdResult(second,'search-matches','Canal map');
  await evaluate(`${ui(find)}.focus(); ${ui(find)}.select()`);
  await call('Input.insertText',{text:'Canal map'});
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await until(()=>evaluate('window.pdfLateResult.ready'),'hold real native search matches from the other same-name file');
  await hit('return to the first saved PDF before the search response',title(a));
  await until(async()=>await activeDocument()===reopened && await visible(draft),'confirm the first document owns the reading view');
  await releaseResult();
  assert.equal(await evaluate('Boolean('+ui('.pdf-active-search')+')'),false);
  assert.ok(await visible(draft));
  await shot('checklist-pdf-late-search-keeps-originating-document');

  const importDialog='dialog.pdf-page-import-preview[open]';
  const beforeA=readFileSync(a);
  if ((await host.runtime.dispatch('document.status',{id:reopened})).mode!=='edit')
    await hit('edit the first same-name PDF when planning an import',editing);
  await hit('show page import tools',ribbon+' [role=tab][aria-label="页面"]');
  const revisions=async()=>Promise.all([reopened,second].map(async id=>{
    const {revision,cursor,version,dirty}=await host.runtime.dispatch('document.status',{id});
    return {id,revision,cursor,version,dirty};
  }));
  const unchanged=await revisions();
  await holdResult(reopened,'page-import-preview','"thumbnails"');
  await hit('import a page from a real local PDF',ribbon+' '+button('从 PDF 插入页面'));
  const picker='.path-picker[open]';
  await hit('choose the physical source of the other file',picker+' .path-picker-row[data-path='+JSON.stringify(join(project,other))+']');
  await hit('confirm the import source',picker+' '+button('确认')+':enabled');
  const range='.form-popover input[aria-label="来源页码范围，留空导入全部"]';
  await until(()=>evaluate('Boolean('+ui(range)+')'),'finish loading the PDF source and show import settings');
  await valueOf(range,'1');
  await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
  await waitForForm();
  await until(()=>evaluate('window.pdfLateResult.ready'),'hold real imported page thumbnails');
  assert.ok(await evaluate(ui(importDialog+' '+button('确认页面变更'))+'?.disabled'));
  await hit('cancel while real thumbnails are in flight',importDialog+' '+button('取消'));
  await until(()=>evaluate('window.pdfLateResult.aborted'),'import cancellation reaches the preview transport');
  await hit('switch to a same-name document before the cancelled response',title(b));
  await until(async()=>await activeDocument()===second && await visible('Canal map: authors'),'only the target file owns this tab');
  await releaseResult();
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  assert.equal(await evaluate('Boolean('+ui(importDialog)+')'),false);
  assert.deepEqual(await revisions(),unchanged);
  assert.deepEqual(readFileSync(a),beforeA);
  assert.deepEqual(readFileSync(b),beforeB);
  await shot('pdf-core-late-import-keeps-both-same-named-documents');
  console.log('Verified PDF-K-045 late native page import after cancellation preserves both PDF revisions, histories and files.');
  await openOffice(signed,canvas(1));
  const signedId=await activeDocument();
  const signedPath=join(project,signed);
  const signedBytes=readFileSync(signedPath);
  await holdResult(signedId,'signatures','"integrity":"valid"');
  await hit('request verification for the actual native signed revision',button('数字签名'));
  await until(()=>evaluate('window.pdfLateResult.ready'),'hold the real valid signature report');
  await toggleMax(false);
  const signatureTab='.tab .title[aria-label='+JSON.stringify(signed)+']';
  await hit('close the signed document before verification is delivered',signatureTab+' ~ .tab-close');
  await until(()=>evaluate('!'+ui(signatureTab)),'the native signature view has been closed');
  await hit('reveal the second same-name document after closing the signed file',title(b));
  await until(async()=>await activeDocument()===second && await visible('Canal map: authors'),'the second file owns the active workbench');
  await releaseResult();
  assert.equal(await evaluate('Boolean('+ui('.pdf-signatures-dialog[open]')+')'),false);
  assert.deepEqual(readFileSync(signedPath),signedBytes);
  assert.deepEqual(readFileSync(b),beforeB);
  await shot('checklist-pdf-late-signature-report-after-source-close');
  console.log('Verified late page rendering, Vision, native search and valid signature data remain scoped to their PDF views.');
  const unchangedCopy=join(project,'same-after-zoom.pdf');
  await valueOf(zoom,'175');
  await until(()=>evaluate(ui('.pdf-zoom-status')+'?.textContent.includes("175")'),'zoom the second unmodified PDF');
  assert.ok((await read(second)).pages[0].textItems.some(item=>item.text.includes('Canal map: authors')));
  const saved=await host.runtime.dispatch('document.save',{id:second,path:unchangedCopy});
  assert.equal(saved.path,unchangedCopy);
  assert.equal(saved.dirty,false);
  assert.deepEqual(readFileSync(unchangedCopy),beforeB);
  assert.deepEqual(readFileSync(b),beforeB);
  if(savedChecklistSamples) copyFileSync(unchangedCopy,join(savedChecklistSamples,'pdf-49-after-zoom-unchanged.pdf'));
  console.log('Verified PDF-K-173 save as after reading, searching and 175% zoom is byte-identical to the source.');
  passed('PDF-V122','PDF-V123');
}
