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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const northSource = 'docx-60-north-aqueduct-paired-view.docx';
const southSource = 'docx-60-south-aqueduct-paired-view.docx';
const filename = 'Aqueduct inspection.docx';
export const pairedFixtures = [northSource,southSource];

const primary = '.office-center > .document-body:not([data-word-secondary])';
const auxiliary = '.word-paired-view .word-paired-body';
const primaryReading = '.document-reading-controls:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const editorZoom = '.word-status-tools';
const paper = (viewport,index) => viewport+' .office-page[data-document-page="'+index+'"]';
const nav = toolbar => toolbar + ' .page-controls input[type=number]';
const zoom = toolbar => toolbar + ' input[data-zoom]';
const secondToolbar = '.word-paired-controls';
const testParagraph = primary+' p[data-paragraph="word:para:00006002"]';
const inline = testParagraph+' .document-inline-input';
const readMode = 'button.document-mode[aria-label="只读"]';
const editMode = 'button.document-mode[aria-label="编辑"]';
const q = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';

export async function checkDocxPaired({ activeDocument, saveDocument, evaluate, until, shot, passed, hit, click, valueOf, resize,
  toggleMax, project, savedChecklistSamples, host, call }) {
  const exists = selector => evaluate('Boolean(' + q(selector) + ')');
  const wait = (selector,label = selector) => until(() => exists(selector),label);
  const textAt = selector => evaluate(q(selector)+'?.textContent');
  const afterFrames = () => evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  const checkValue = (selector,value) => until(() => evaluate(q(selector)+'?.value === '+JSON.stringify(value)),selector+' shows '+value);
  const viewportPosition = viewport => evaluate(q(viewport)+'.scrollTop');
  const sideMenu = kind => '[role=menuitem][aria-label="'+kind+'"]';
  const pathFor = region => join(project,region,filename);
  const rowFor = region => '.file-row[data-path='+JSON.stringify(pathFor(region))+']';
  const rowName = region => '.file-row[aria-label='+JSON.stringify(region)+']';
  const views = primaryReading+' button[aria-label="文档视图"]';
  const editorView = ribbon+' [role=tab][aria-label="视图"]';
  let northId;
  let southId;
  let northKey;
  let southKey;

  for (const [region, source] of [['Northern basin',northSource],['Southern basin',southSource]]) {
    mkdirSync(join(project,region),{recursive:true});
    copyFileSync(join(project,source),pathFor(region));
  }
  const showFiles = async () => {
    if (!await exists('.file-list')) await click('#activity [data-rail-view=files]');
    await evaluate('document.querySelector("[aria-label=文件工作区]").dispatchEvent(new Event("change",{bubbles:true}))');
  };
  const openFile = async (region,marker) => {
    await showFiles();
    if (!await exists(rowFor(region))) await hit(region,rowName(region));
    await hit(filename+' in '+region,rowFor(region));
    await until(() => evaluate(q(paper(primary,1))+'?.textContent.includes('+JSON.stringify(marker)+')'),marker+' file selected in the editor');
  };
  const tabKey = () => evaluate(q('[data-view=document] .tab[data-active=true] .title') + '.closest(".tab").dataset.tabKey');
  const tabTitle = key => '.tab[data-tab-key='+JSON.stringify(key)+'] .title';
  const show = async (key, marker) => {
    await click(tabTitle(key));
    await until(() => evaluate(q(paper(primary,1))+'?.textContent.includes('+JSON.stringify(marker)+')'),marker+' tab resumes its own model');
  };
  const pair = async mode => {
    await hit('Word document view commands',views);
    await hit(mode,sideMenu(mode));
    await afterFrames();
  };
  const wheel = async (viewport,deltaY) => {
    const p=await evaluate('(() => {const r='+q(viewport)+'.getBoundingClientRect();return {x:r.left+r.width/2, y:r.top+r.height/2}})()');
    await call('Input.dispatchMouseEvent',{type:'mouseWheel',...p,deltaX:0,deltaY});
    await afterFrames();
  };
  async function select(start,end=start) {
    await evaluate('(() => {const p='+q(testParagraph)+';const t=p.firstElementChild.firstChild;p.focus({preventScroll:true});'+
      'getSelection().setBaseAndExtent(t,'+start+',t,'+end+');p.dispatchEvent(new PointerEvent("pointerup",{bubbles:true,button:0}));})()');
    await afterFrames();
  }
  async function draft(prefix,replacement,commit=true) {
    await select(0,prefix.length);
    await call('Input.dispatchKeyEvent',{type:'keyDown',key:'F2',code:'F2',windowsVirtualKeyCode:113});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key:'F2',code:'F2',windowsVirtualKeyCode:113});
    await wait(inline,'native input retains the document selection');
    await call('Input.insertText',{text:replacement});
    assert.match(await evaluate(q(inline)+'.value'),new RegExp('^'+replacement,'u'));
    if (commit) {
      await evaluate(q(inline)+'.blur()');
      await until(() => evaluate(q(testParagraph)+'?.textContent.startsWith('+JSON.stringify(replacement)+')'),replacement+' in the unsaved native canvas');
    }
  }

  await resize(1560,960);
  await openFile('Northern basin','North aqueduct Inspection ledger');
  northId=await activeDocument(); northKey=await tabKey();
  await toggleMax(true);
  await wait(paper(primary,4),'all four native papers are accessible in the primary view');
  await valueOf(zoom(primaryReading),'115%');
  await valueOf(nav(primaryReading),'2');
  await checkValue(nav(primaryReading),'2');
  await pair('打开第二视图');
  await wait(paper(auxiliary,4),'the second view displays the same complete native document');
  assert.equal(await evaluate(q(primary)+'.hidden'),true);
  await valueOf(zoom(secondToolbar),'75%');
  await valueOf(nav(secondToolbar),'3');
  await checkValue(nav(secondToolbar),'3');
  assert.match(await textAt(paper(auxiliary,3)),/North paper 3 unique handover line/u);
  await pair('原视图');
  await checkValue(nav(primaryReading),'2');
  await checkValue(zoom(primaryReading),'115%');
  assert.equal(await evaluate(q(primary)+'.hidden'),false);
  await pair('第二视图');
  await checkValue(nav(secondToolbar),'3');
  await checkValue(zoom(secondToolbar),'75%');
  passed('DOCX-E035');

  await pair('并排查看');
  assert.equal(await evaluate(q(primary)+'.hidden'),false);
  assert.ok(await evaluate(q(primary)+'.getBoundingClientRect().right <= '+q(auxiliary)+'.getBoundingClientRect().left'));
  await valueOf(nav(primaryReading),'2');
  await valueOf(nav(secondToolbar),'3');
  await afterFrames();
  const initialPrimary=await viewportPosition(primary);
  const initialSecondary=await viewportPosition(auxiliary);
  await wheel(auxiliary,190);
  await until(async () => await viewportPosition(auxiliary)>initialSecondary+130,'a real wheel event scrolls the second reading viewport');
  assert.equal(await viewportPosition(primary),initialPrimary);
  const nextSecondary=await viewportPosition(auxiliary);
  await wheel(primary,155);
  await until(async () => await viewportPosition(primary)>initialPrimary+100,'a real wheel event scrolls only the original reading viewport');
  assert.equal(await viewportPosition(auxiliary),nextSecondary);
  await valueOf(nav(primaryReading),'2');
  await valueOf(nav(secondToolbar),'3');
  await afterFrames();
  await shot('docx-60-independent-reading-views');
  passed('DOCX-E036');
  await pair('关闭第二视图');

  await toggleMax(false);
  await openFile('Southern basin','South aqueduct Inspection ledger');
  southId=await activeDocument();southKey=await tabKey();
  assert.notEqual(northId,southId);
  assert.equal((await host.runtime.dispatch('document.status',{id:northId})).name,filename);
  assert.equal((await host.runtime.dispatch('document.status',{id:southId})).name,filename);
  await toggleMax(true);
  await valueOf(zoom(primaryReading),'85%');
  await click(editMode);
  await wait(ribbon,'South has the native edit ribbon');
  await draft('South','South revised',false);
  await evaluate('(() => {const original=fetch.bind(window);const target='+JSON.stringify(southId)+';' +
    'window.__southDraft={writes:0,previews:[],restore(){window.fetch=original}};' +
    'window.fetch=(url,init)=>{const request=typeof init?.body==="string"&&init.body.startsWith("{")?JSON.parse(init.body):undefined;' +
    'if(request?.args?.id!==target)return original(url,init);' +
    'if(request.action==="document.preview")window.__southDraft.previews.push([request.args.view,request.args.close,request.args.pages?.length]);' +
    'if(request.action!=="document.command")return original(url,init);' +
    'window.__southDraft.writes++;return new Promise(resolve=>{window.__southDraft.release=async()=>{' +
    'const response=await original(url,init);resolve(response)}}) };})()');
  await click(tabTitle(northKey));
  await until(()=>evaluate('window.__southDraft.writes === 1'),'switching tabs commits the pending South native edit');
  await afterFrames();
  assert.equal(await tabKey(),southKey,'keep the active tab while committing its native draft');
  assert.equal(await activeDocument(),southId);
  assert.deepEqual(await evaluate('window.__southDraft.previews'),[['word-paper-positions',true,0]],
    'only the old view can retire its fragment addresses before the native edit completes');
  await evaluate('window.__southDraft.release()');
  await until(async()=>await tabKey()===northKey && await activeDocument()===northId,
    'activate the requested North tab after the write has settled');
  await click(tabTitle(southKey));
  await until(() => evaluate(q(testParagraph)+'?.textContent === "South revised gate draft witness"'),'the committed native draft renders on rapid return');
  assert.equal(await evaluate('window.__southDraft.writes'),1,'a switch commits the native draft exactly once');
  await evaluate('window.__southDraft.restore();delete window.__southDraft');
  await show(northKey,'North aqueduct Inspection ledger');
  await checkValue(zoom(primaryReading),'115%');
  await valueOf(nav(primaryReading),'1');
  await click(editMode);
  await wait(ribbon,'North has the native edit ribbon');
  await draft('North','North revised');
  await select(0,'North'.length);
  assert.equal(await evaluate('getSelection().toString()'),'North');

  await show(southKey,'South aqueduct Inspection ledger');
  await until(() => evaluate(q(testParagraph)+'?.textContent === "South revised gate draft witness"'),'switching tabs preserves the in-progress South edit');
  await click(editorView);
  await checkValue(zoom(editorZoom),'85%');
  await show(northKey,'North aqueduct Inspection ledger');
  assert.equal(await textAt(testParagraph),'North revised gate draft witness');
  await until(() => evaluate('getSelection().toString() === "North"'),'switching back restores the other file’s native range');
  await click(editorView);
  await checkValue(zoom(editorZoom),'115%');
  assert.equal((await host.runtime.dispatch('document.status',{id:northId})).dirty,true);
  assert.equal((await host.runtime.dispatch('document.status',{id:southId})).dirty,true);
  passed('DOCX-V098');

  await show(southKey,'South aqueduct Inspection ledger');
  await evaluate('(() => {const original=fetch.bind(window);const target='+JSON.stringify(northId)+';' +
    'window.__docxOld={pending:0,aborted:0,released:0,restore(){window.fetch=original}};' +
    'window.fetch=(url,init)=>{const request=typeof init?.body==="string"&&init.body.startsWith("{")?JSON.parse(init.body):undefined;' +
    'if(request?.action!=="document.preview"||request.args?.id!==target)return original(url,init);' +
    'window.__docxOld.pending++;init.signal?.addEventListener("abort",()=>window.__docxOld.aborted++,{once:true});' +
    'return new Promise(resolve=>{window.__docxOld.release=async()=>{const response=await original(url,{...init,signal:undefined});' +
    'window.__docxOld.released++;resolve(response)}}) };})()');
  await click(tabTitle(northKey));
  await until(() => evaluate('window.__docxOld.pending === 1'),'the native North projection is actually in flight');
  await show(southKey,'South aqueduct Inspection ledger');
  await until(() => evaluate('window.__docxOld.aborted === 1'),'tab switch aborts the obsolete Word projection');
  await evaluate('window.__docxOld.release()');
  await afterFrames();
  assert.equal(await evaluate('window.__docxOld.released'),1);
  assert.equal(await activeDocument(),southId);
  assert.match(await textAt(paper(primary,1)),/South aqueduct Inspection ledger/u);
  assert.doesNotMatch(await textAt(paper(primary,1)),/North aqueduct/u);
  await evaluate('window.__docxOld.restore();delete window.__docxOld');
  passed('DOCX-V099');

  await saveDocument();
  const source=unzipSync(readFileSync(pathFor('Southern basin')));
  const nativeText = bytes => {
    const xml = Buffer.from(bytes).toString();
    const p = /<w:p(?=[^>]*w14:paraId="00006002")[^>]*>([\s\S]*?)<\/w:p>/u.exec(xml)?.[1] ?? '';
    return [...p.matchAll(/<w:t(?=[\s>])[^>]*>([^<]*)<\/w:t>/gu)].map(match=>match[1]).join('');
  };
  assert.equal(nativeText(source['word/document.xml']),'South revised gate draft witness');
  assert.equal(nativeText(unzipSync(readFileSync(pathFor('Northern basin')))['word/document.xml']),'North gate draft witness');
  if (savedChecklistSamples) copyFileSync(pathFor('Southern basin'),join(savedChecklistSamples,'docx-paired-south-saved.docx'));
  await toggleMax(false);
  await hit('close the exact South file tab',tabTitle(southKey)+' ~ .tab-close');
  await until(() => evaluate('!' + q(tabTitle(southKey))), 'the saved South tab has closed');
  await host.runtime.dispatch('document.discard',{id:southId});
  await openFile('Southern basin','South revised gate draft witness');
  assert.notEqual(await activeDocument(),southId);
  await until(async () => await textAt(testParagraph) === 'South revised gate draft witness',
    'the saved South text renders from the reopened native source');
  await openFile('Northern basin','North revised gate draft witness');
  await click(readMode);
  await until(() => exists(primaryReading),'close the scenario in the ordinary reader');
  await resize(1280,900);
}
