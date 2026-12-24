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
import { once } from 'node:events';
import { createServer } from 'node:http';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const clipboardFixture = 'pdf-50-clipboard-input.pdf';
const findReplaceFixture = 'pdf-50-find-replace-input.pdf';
const restrictedReplaceFixture='pdf-40-native-text-clipping-and-type3-atlas.pdf';
export const pdfTranslationFixtures = [fixture];
export const pdfClipboardFixtures = [[fixture, clipboardFixture]];
export const pdfFindReplaceFixtures = [[fixture,findReplaceFixture],restrictedReplaceFixture];
const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
const original='UPPER RED TIDE LOWER';
const selection='RED TIDE';
const translated='MAREE ROUGE';
const result=original.replace(selection,translated);
const model='pdf-test1-native-translation';
const dialog='.office-selection-review[open]';
const button=label=>`button[aria-label=${JSON.stringify(label)}]`;

export async function checkPdfTranslationDesktop(context) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf}=context;
  const origin=join(project,fixture);
  const before=readFileSync(origin);
  const requests=[];
  const server=createServer(async(request,response)=>{
    if (request.url==='/v1/models') {
      response.writeHead(200,{'content-type':'application/json'});
      response.end(JSON.stringify({data:[{id:model}]})); return;
    }
    if (request.url!=='/v1/responses') { response.writeHead(404); response.end(); return; }
    const received=[];
    for await (const part of request) received.push(part);
    requests.push(JSON.parse(Buffer.concat(received)));
    const delta=JSON.stringify({suggestions:[{text:translated,reason:'Synthetic French translation of the selected words'}]});
    response.writeHead(200,{'content-type':'text/event-stream'});
    response.end('data: '+JSON.stringify({type:'response.output_text.delta',delta})+'\n\ndata: {"type":"response.completed"}\n\n');
  });
  server.listen(0,'127.0.0.1');
  await once(server,'listening');
  try {
    await host.runtime.dispatch('provider.set',{id:model,protocol:'openai-responses',url:'http://127.0.0.1:'+server.address().port+'/v1'});
    await host.runtime.dispatch('model.use',{provider:model,modelId:model});
    await resize(1530,960);
    await openOffice(fixture,canvas);
    await hit('show the PDF editor','button.document-mode[aria-label="编辑"]');
    await hit('show the editable text ribbon','.document-ribbon [role=tab][aria-label="编辑"]');
    await until(()=>evaluate(`Array.from(document.querySelectorAll('.pdf-stage[data-page="1"] [data-office-pdf-text]'))
      .some(node=>node.textContent===${JSON.stringify(original)})`),'mount the exact PDF native text operand');
    await evaluate(`(() => {
      const node=[...document.querySelectorAll('.pdf-stage[data-page="1"] [data-office-pdf-text]')].find(node=>node.textContent===${JSON.stringify(original)});
      const range=document.createRange(); range.setStart(node.firstChild,${original.indexOf(selection)}); range.setEnd(node.firstChild,${original.indexOf(selection)+selection.length});
      getSelection().removeAllRanges(); getSelection().addRange(range);
      const r=range.getBoundingClientRect();
      node.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:r.left+3,clientY:r.top+r.height/2}));
    })()`);
    const available='.document-ribbon '+button('翻译选中文字')+':not(:disabled)';
    await hit('translate only the selected native PDF text',available);
    await until(()=>evaluate(`${ui(dialog+' .office-assistance-source')}?.textContent===${JSON.stringify(selection)}`),'review the exact selected source before requesting');
    await valueOf(dialog+' select[aria-label="目标语言"]','fr');
    const id=await activeDocument();
    const status = () => host.runtime.dispatch('document.status',{id});
    const start=await status();
    await hit('request the suggestion from the configured loopback model',dialog+' '+button('请求建议')+':not(:disabled)');
    await until(()=>evaluate(`${ui(dialog+' .office-assistance-results')}?.textContent.includes(${JSON.stringify(translated)})`),'show the actual translation suggestion');
    assert.equal(requests.length,1);
    assert.ok(requests[0].instructions.startsWith('Translate'));
    assert.ok(JSON.stringify(requests[0].input).includes(selection));
    assert.ok(!JSON.stringify(requests[0].input).includes('UPPER') && !JSON.stringify(requests[0].input).includes('LOWER'));
    assert.equal((await status()).revision,start.revision);
    assert.equal((await status()).dirty,false);
    await shot('checklist-pdf-translate-exact-native-selection');
    await hit('explicitly apply the translation to the selected native characters',dialog+' '+button('替换所选文字')+':not(:disabled)');
    await until(()=>evaluate(`${ui(dialog+' .office-assistance-status')}?.textContent==='已替换所选文字'`),'confirm the native text write has completed');
    await hit('return to the translated PDF',dialog+' '+button('关闭建议'));
    await saveDocument();
    assert.deepEqual(readFileSync(origin).subarray(0,before.length),before);
    await reopenSavedOffice(fixture,canvas);
    const saved=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
    assert.ok(saved.pages[0].textItems.some(item=>item.text===result));
    await until(()=>evaluate(`${ui('.pdf-stage[data-page="1"] .pdf-text')}?.textContent.includes(${JSON.stringify(result)})`),'render the translated native operand again');
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(origin,join(savedChecklistSamples,'pdf-50-translated-selection-native-reopened.pdf'));
    }
    await shot('checklist-pdf-translation-native-reopened');
    passed('PDF-E079','PDF-E080');
  } finally { server.close(); server.closeAllConnections(); }
}

export async function checkPdfClipboardDesktop(context) {
  const {activeDocument,call,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}=context;
  const preview = async ()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0];
  const pick = async (source,start,end)=> {
    const target='.pdf-stage[data-page="1"] [data-office-pdf-text]';
    await until(()=>evaluate(`Boolean([...document.querySelectorAll(${JSON.stringify(target)})].find(span=>span.textContent===${JSON.stringify(source)}))`),
      'render the native operand before changing selection');
    await evaluate(`(() => {
      const span=[...document.querySelectorAll(${JSON.stringify(target)})].find(span=>span.textContent===${JSON.stringify(source)});
      span.scrollIntoView({block:'center',inline:'nearest'});
      const range=document.createRange(); range.setStart(span.firstChild,${start}); range.setEnd(span.firstChild,${end});
      getSelection().removeAllRanges(); getSelection().addRange(range);
      const rect=range.getBoundingClientRect();
      span.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:rect.left+1,clientY:rect.top+rect.height/2}));
    })()`);
  };
  const event = (type,plain,markup)=>evaluate(`(() => {
    const data=new DataTransfer();
    if(${JSON.stringify(Boolean(plain))}) data.setData('text/plain',${JSON.stringify(plain??'')});
    if(${JSON.stringify(Boolean(markup))}) data.setData('text/html',${JSON.stringify(markup??'')});
    const event=new ClipboardEvent(${JSON.stringify(type)},{clipboardData:data,bubbles:true,cancelable:true});
    ${ui('.pdf-stage[data-page="1"] .pdf-text')}.dispatchEvent(event);
    return {text:data.getData('text/plain'),handled:event.defaultPrevented};
  })()`);
  const source=join(project,clipboardFixture);
  const before=readFileSync(source);
  await resize(1540,960);
  await openOffice(clipboardFixture,canvas);
  await hit('edit the actual PDF native text','button.document-mode[aria-label="编辑"]');
  const start=original.indexOf(selection), end=start+selection.length;
  await pick(original,start,end);
  assert.deepEqual(await event('copy'),{text:selection,handled:true});
  assert.deepEqual(await event('cut'),{text:selection,handled:true});
  const cut=original.slice(0,start)+original.slice(end);
  await until(async()=>(await preview()).textItems.some(item=>item.text===cut),'remove only the cut substring from the native content stream');
  const afterStart=cut.indexOf('LOWER');
  await pick(cut,afterStart,afterStart+'LOWER'.length);
  const paste='MAREE';
  assert.equal((await event('paste',paste,'<b>HTML formatting is ignored</b>')).handled,true);
  const appended=cut.slice(0,afterStart)+paste+cut.slice(afterStart+'LOWER'.length);
  await until(async()=>(await preview()).textItems.some(item=>item.text===appended),'paste the encoding-supported plain text into the same native Tj');
  const mini='.pdf-quick-text-format';
  const menu=label=>'[role=menuitem][aria-label='+JSON.stringify(label)+']';
  async function openContext() {
    await pick(appended,afterStart,afterStart+paste.length);
    const contextPoint=await evaluate(`(() => {
      const range=window.getSelection().getRangeAt(0); const box=range.getBoundingClientRect();
      return {x:box.left+box.width/2,y:box.top+box.height/2};
    })()`);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...contextPoint,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...contextPoint,button:'right',clickCount:1});
    await until(()=>evaluate(`Boolean(${ui(mini)} && ${ui(menu('粘贴纯文本'))})`),'show the native range right-click commands and quick text properties')
      .catch(async error=>{
        await shot('pdf-text-context-diagnostic');
        const live=await evaluate(`({selection:window.getSelection().toString(),tool:${ui('.pdf-document')}?.dataset.pdfTool,
          hit:document.elementFromPoint(${contextPoint.x},${contextPoint.y})?.outerHTML.slice(0,240),
          menu:Array.from(document.querySelectorAll('[role=menuitem]'),item=>item.getAttribute('aria-label'))})`);
        throw new Error(error.message+' '+JSON.stringify(live),{cause:error});
      });
  }
  await openContext();
  assert.equal(await evaluate('window.getSelection().toString()'),paste);
  await shot('pdf-native-text-context-selection-toolbar');
  await hit('format only the captured native selection',mini+' '+button('切换粗体'));
  await until(async()=> (await preview()).textItems.some(item=>item.text===paste && item.editorAppearance?.bold===true),
    'set bold on the selected glyphs and preserve the surrounding native text');
  await hit('undo the range formatting','.office-quick-actions '+button('撤销')+':enabled');
  await until(async()=> (await preview()).textItems.some(item=>item.text===appended),'undo the font change without moving the insertion target');

  await evaluate(`window.pdfNativeTestClipboard=''; navigator.clipboard.writeText=async value=>{window.pdfNativeTestClipboard=value};
    navigator.clipboard.readText=async ()=>window.pdfNativeTestClipboard`);
  await openContext();
  await hit('copy through the native PDF context menu',menu('复制'));
  await until(()=>evaluate('window.pdfNativeTestClipboard==='+JSON.stringify(paste)),'copy only the selected range');
  for (const label of ['剪切原生文字','删除所选文字']) {
    await openContext();
    await hit('run '+label+' for the native range',menu(label));
    await until(async()=> (await preview()).textItems.some(item=>item.text===appended.slice(0,afterStart)+appended.slice(afterStart+paste.length)),
      'remove exactly the selected native glyphs');
    await hit('restore the selected native range','.office-quick-actions '+button('撤销')+':enabled');
    await until(async()=> (await preview()).textItems.some(item=>item.text===appended),'restore the original range in the same text object');
  }
  await evaluate('window.pdfNativeTestClipboard='+JSON.stringify('MA\nREE'));
  await openContext();
  const sourceStream=(await preview()).textItems.find(item=>item.text===appended).editTarget.streamObjectNumber;
  await hit('paste two clipboard lines from the context menu',menu('粘贴纯文本'));
  const multiline=await until(async()=>{
    const values=(await preview()).textItems;
    const first=values.find(item=>item.text===appended.slice(0,afterStart)+'MA');
    const second=values.find(item=>item.text==='REE');
    return first && second && [first,second];
  },'paste two lines into the current native text block');
  assert.ok(multiline.every(item=>item.editTarget.streamObjectNumber===sourceStream));
  assert.ok(multiline[1].y<multiline[0].y);
  await shot('pdf-native-multiline-paste-same-block');
  await hit('undo multiline paste in one operation','.office-quick-actions '+button('撤销')+':enabled');
  await until(async()=> (await preview()).textItems.some(item=>item.text===appended),'restore the original single-line block before saving');
  await hit('redo the native multiline paste','.office-quick-actions '+button('重做')+':enabled');
  await until(async()=> (await preview()).textItems.some(item=>item.text==='REE' && item.editTarget.streamObjectNumber===sourceStream),
    'redo both lines inside the original native stream');
  await hit('restore the single line for saved-file comparison','.office-quick-actions '+button('撤销')+':enabled');
  await until(async()=> (await preview()).textItems.some(item=>item.text===appended),'retain the prior independent paste before saving');
  await saveDocument();
  assert.deepEqual(readFileSync(source).subarray(0,before.length),before);
  await reopenSavedOffice(clipboardFixture,canvas);
  const render=await preview();
  assert.ok(render.textItems.some(item=>item.text===appended));
  assert.ok(!render.textItems.some(item=>item.text.includes('HTML formatting')));
  await until(()=>evaluate(`${ui('.pdf-stage[data-page="1"] .pdf-text')}?.textContent.includes(${JSON.stringify(appended)})`),'paint the plain inserted glyphs after saving');
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(source,join(savedChecklistSamples,'pdf-50-native-clipboard-reopened.pdf'));
  }
  await shot('checklist-pdf-native-clipboard-reopened');
  passed('PDF-E074','PDF-E075','PDF-E076');
}

export async function checkPdfFindReplaceDesktop(context) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,valueOf,waitForForm}=context;
  const dialog='.pdf-find-replace[open]';
  const toolbar='.document-ribbon:not([hidden])';
  const originalSource=join(project,findReplaceFixture);
  const initial=readFileSync(originalSource);
  const measure=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1}));
  const seed='RED TIDE, RED TIDE, RED TIDE';
  await resize(1530,970);
  await openOffice(findReplaceFixture,canvas);
  await hit('enter the native PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('open the editing tools',toolbar+' [role=tab][aria-label="编辑"]');
  await hit('author an additional native text operand',toolbar+' '+button('添加文字'));
  await valueOf('.form-popover input[aria-label="文字"]',seed);
  await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
  await waitForForm();
  await until(async()=>(await measure()).content.pages[0].textItems.some(item=>item.text===seed),'paint the original strings before the replace preview');
  const revision=(await measure()).document.revision;
  await hit('show the search controls',toolbar+' [role=tab][aria-label="开始"]');
  await hit('open the individual PDF replacement preview',toolbar+' '+button('查找替换'));
  await valueOf(dialog+' input[aria-label="查找文字"]','RED TIDE');
  await valueOf(dialog+' input[aria-label="替换为"]','ACCEPTED');
  await hit('preview four native text ranges',dialog+' '+button('预览替换范围'));
  await until(()=>evaluate(`document.querySelectorAll(${JSON.stringify(dialog+' .pdf-find-replace-match')}).length===4`),'show each native occurrence in its own row');
  assert.equal((await measure()).document.revision,revision);
  assert.equal(await evaluate(`${ui(dialog+' '+button('替换已确认项目'))}?.disabled`),true);
  assert.deepEqual(await evaluate(`[...document.querySelectorAll(${JSON.stringify(dialog+' [data-pdf-replacement-value]')})]
    .map(node=>node.textContent)`),Array(4).fill('替换为 · ACCEPTED'));
  const matchRows=await evaluate(`[...document.querySelectorAll(${JSON.stringify(dialog+' .pdf-find-replace-match')})]
    .map(row=>({label:row.querySelector('input').getAttribute('aria-label'),before:row.querySelector('mark').previousSibling?.textContent,after:row.querySelector('mark').nextSibling?.textContent}))`);
  const beforeOriginal='UPPER RED TIDE LOWER';
  const order=matchRows.map(row=>row.before+'RED TIDE'+row.after);
  assert.deepEqual([...order].sort(),[beforeOriginal,seed,seed,seed].sort());
  const selected=[1,3];
  const expected=text=>{
    let i=0;
    const occurrences=order.flatMap((t,index)=>t===text?[index]:[]);
    return text.replaceAll('RED TIDE',()=>selected.includes(occurrences[i++])?'ACCEPTED':'RED TIDE');
  };
  const checkTexts=async changed=>{
    const values=(await measure()).content.pages[0].textItems.map(item=>item.text);
    return [seed,beforeOriginal].every(text=>values.includes(changed?expected(text):text));
  };
  assert.deepEqual(matchRows.filter((_,i)=>selected.includes(i)).map(r=>r.label),['确认第 2 项','确认第 4 项']);
  for(const index of selected) await hit('confirm occurrence '+(index+1),dialog+' input[aria-label='+JSON.stringify(matchRows[index].label)+']');
  assert.equal(await evaluate(`${ui(dialog+' [role=status]')}?.textContent`),'2 / 4 项已确认');
  console.log('PDF-K-128',JSON.stringify({order,selected:[2,4],expected:[expected(beforeOriginal),expected(seed)]}));
  await shot('checklist-pdf-review-each-native-find-replacement');
  await valueOf(dialog+' input[aria-label="替换为"]',String.fromCodePoint(0x10fffd));
  await hit('exercise the native font encoding failure',dialog+' '+button('替换已确认项目'));
  await until(()=>evaluate(`${ui(dialog+' [role=status]')}?.textContent && !${ui(dialog+' [role=status]')}?.textContent.includes('项已确认')`),
    'retain the selected results and show the real unsupported character error');
  assert.equal((await measure()).document.revision,revision);
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(dialog+' input:checked')}).length`),2);
  await valueOf(dialog+' input[aria-label="替换为"]','ACCEPTED');
  await hit('apply only the confirmed PDF matches',dialog+' '+button('替换已确认项目'));
  try {
    await until(async()=>!await evaluate('Boolean('+ui(dialog)+')') && await checkTexts(true),
      'preserve the unchecked occurrence while applying the two selected matches');
  } catch (error) {
    console.log('PDF replacement evidence',JSON.stringify({matchRows,texts:(await measure()).content.pages[0].textItems.map(item=>item.text),
      tail:await evaluate('document.body.innerText.slice(-850)')}));
    throw error;
  }
  await hit('undo the whole replacement batch','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(()=>checkTexts(false),'restore both confirmed native ranges in one undo');
  await hit('redo the whole replacement batch','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(()=>checkTexts(true),
    'restore just the checked changes together');
  await saveDocument();
  assert.deepEqual(readFileSync(originalSource).subarray(0,initial.length),initial);
  await reopenSavedOffice(findReplaceFixture,canvas);
  const texts=(await measure()).content.pages[0].textItems.map(item=>item.text);
  assert.ok(texts.includes(expected(beforeOriginal)) && texts.includes(expected(seed)));
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(originalSource,join(savedChecklistSamples,'pdf-50-confirmed-replacements-reopened.pdf'));
  }
  await shot('checklist-pdf-confirmed-replacements-native-reopened');
  await toggleMax(false);
  await openOffice(restrictedReplaceFixture,canvas);
  await hit('inspect a PDF with a real protected text run','button.document-mode[aria-label="编辑"]');
  await hit('show search tools for the read-only original glyph',toolbar+' [role=tab][aria-label="开始"]');
  const rejected=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:2})).content.pages[0].textItems
    .find(item=>item.nativeEditRestriction==='type3');
  assert.ok(rejected?.text);
  await hit('preview matching text in a Type 3 font',toolbar+' '+button('查找替换'));
  await valueOf(dialog+' input[aria-label="查找文字"]',rejected.text);
  await hit('inspect the protected matching range',dialog+' '+button('预览替换范围'));
  await until(()=>evaluate(`${ui(dialog+' .pdf-find-replace-match[data-page="2"] input:disabled')}?.checked===false
    && ${ui(dialog+' .pdf-find-replace-match[data-page="2"] .pdf-find-replace-detail')}?.textContent.includes('Type 3')`),
    'explain why the actual Type 3 match requires a different entry point');
  assert.equal((await measure()).document.cursor,0);
  await shot('pdf-replacement-preview-read-only-font-match');
  await hit('close the protected text preview',dialog+' '+button('关闭'));
  passed('PDF-E078');
}
