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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

export const pptxTextSearchFixtures = ['pptx-12-native-text-search.pptx', 'pptx-13-native-text-replacement.pptx'];
export const pptxSingleReplacementFixtures = [pptxTextSearchFixtures[1]];

export async function checkPptxSingleReplacementDesktop(context) {
  const { evaluate, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, ui, until, waitForForm } = context;
  const g = pptxGuideDesktopDriver(context);
  const file = pptxSingleReplacementFixtures[0];
  const paper = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
  const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
  const ribbon = '.document-ribbon:not([hidden])';
  const form = '.form-popover form';
  const query = 'calibration';
  const label = name => '[aria-label=' + JSON.stringify(name) + ']';
  const status = async () => {
    const {cursor,revision} = await g.status();
    return {cursor,revision};
  };
  const source = unzipSync(readFileSync(join(project,file)));

  await resize(1630,950);
  await g.open(file);
  const original = await g.deck();
  const originalText = original.slides[0].elements.find(item => item.text?.includes('Before Calibration / Calibration after'));
  assert.ok(originalText);
  const originalTable = original.slides[2].elements.find(item=>item.type==='table');
  const tableCell = originalTable.rows[1].cells[1];
  const current = async () => (await g.deck()).slides[0].elements.find(item=>item.id===originalText.id);
  const cell = async () => (await g.deck()).slides[2].elements.find(item=>item.id===originalTable.id).rows[1].cells[1];
  const initial = await status();
  const textIs = (model,value) => until(async () => (await model()).text === value,'project the exact native text ' + value);
  const formatting = model => model.textBody.paragraphs[0].runs.map(({text,...style})=>style);
  const checkReplacement = model => {
    const linked = item => item.textBody.paragraphs[0].runs.find(run=>run.hyperlink);
    assert.equal(linked(originalText).text,'bration / ');
    assert.deepEqual(linked(model),{...linked(originalText),text:'tion / '});
  };
  async function command(name) {
    await g.tab('开始');
    await mouseClick(ribbon + ' button[aria-label="查找命令"]');
    const input = '.office-command-search input[type=search]';
    await g.wait(input,'open the command finder');
    await evaluate(`(() => {
      const field = ${ui(input)};
      field.value=${JSON.stringify(name)};
      field.dispatchEvent(new Event('input',{bubbles:true}));
    })()`);
    await mouseClick('.office-command-result' + label(name) + ':not(:disabled)');
    await g.wait(form,'open the requested native document form');
  }
  async function find(name, index, page, mode='all') {
    const {revision} = await status();
    await until(() => evaluate(ui('.document-body') + '?.dataset.currentDocumentRevision === ' + JSON.stringify(String(revision))),
      'allow the latest editor projection to settle before searching again');
    await command('查找');
    await evaluate(`(() => {
      const form = ${ui(form)};
      form.querySelector('input').value=${JSON.stringify(query)};
      form.querySelector('select').value=${JSON.stringify(mode)};
      form.requestSubmit();
    })()`);
    const result = '#overlays [role=menuitem]' + label(name);
    const at = await until(() => evaluate(`(() => {
      const candidate = document.querySelectorAll(${JSON.stringify(result)})[${index}];
      if (!candidate) return;
      candidate.scrollIntoView({block:'nearest'});
      const box = candidate.getBoundingClientRect();
      const x=box.left+box.width/2,y=box.top+box.height/2;
      if (candidate.contains(document.elementFromPoint(x,y))) return {x,y};
    })()`),'select the intended instance of the same result label').catch(async error => {
      const visible = await evaluate('Array.from(document.querySelectorAll("#overlays [role=menuitem]"),node => node.getAttribute("aria-label"))');
      const notice = await evaluate('document.querySelector("#notice")?.textContent');
      throw new Error(error.message + ' · ' + JSON.stringify({name,index,mode,page,visible,notice}),{cause:error});
    });
    await g.mouse('mousePressed',at);
    await g.mouse('mouseReleased',at);
    return until(() => evaluate(`(() => {
      const active=document.activeElement, selection=window.getSelection();
      if (!active.closest(${JSON.stringify(paper(page))}) || selection.toString().toLowerCase()!==${JSON.stringify(query)}) return;
      return {id:active.dataset.slideShape,cell:active.dataset.slideCell,
        start:selection.anchorNode.textContent,end:selection.focusNode.textContent};
    })()`),'focus the current revision and exact text range for the result').catch(async error => {
      const focus = await evaluate(`(() => {
        const node = document.activeElement;
        const selection=window.getSelection();
        return {active:node?.outerHTML.slice(0,250),content:node?.textContent.slice(0,160),text:selection.toString(),
          ranges:selection.rangeCount,userSelect:node && getComputedStyle(node).userSelect,
          pages:Array.from(document.querySelectorAll('.slide-surface[data-document-page]:not([hidden])'),item=>item.dataset.documentPage)};
      })()`);
      throw new Error(error.message + ' · ' + JSON.stringify({name,index,page,focus}),{cause:error});
    });
  }
  async function replace(value) {
    await command('替换文字');
    const scope = form + ' select' + label('替换范围');
    await g.wait(scope,'show both current-match and all-matches choices');
    const mode = await evaluate(ui(scope) + '.value');
    assert.equal(mode,'current');
    await evaluate(`(() => {
      const form = ${ui(form)}, [query,replacement]=form.querySelectorAll('input');
      if (query.value !== ${JSON.stringify(query)}) throw new Error('The current query was lost');
      replacement.value = ${JSON.stringify(value)};
      form.requestSubmit();
    })()`);
    await waitForForm();
  }

  const second = await find(originalText.name,1,1);
  assert.equal(second.id,originalText.id);
  assert.match(second.start,/^Calibration after/u);
  await shot('pptx-121-second-match-in-same-line');
  const secondText = originalText.text.replace('Calibration after','Spectral after');
  await replace('Spectral');
  await textIs(current,secondText);
  assert.equal((await status()).cursor,initial.cursor+1);
  assert.equal((await cell()).text,tableCell.text);
  assert.deepEqual((await g.deck()).slides[1].elements,original.slides[1].elements);
  assert.deepEqual(formatting(await current()),formatting(originalText));

  await g.history('撤销');
  await textIs(current,originalText.text);
  const relocated = await find(originalText.name,0,1,'slide');
  assert.deepEqual([relocated.start,relocated.end],['Cali','bration / ']);
  assert.ok((await status()).revision>initial.revision);
  await shot('pptx-121-relocated-after-undo');
  await g.history('重做');
  await textIs(current,secondText);
  const first = await find(originalText.name,0,1,'slide');
  assert.deepEqual([first.start,first.end],['Cali','bration / ']);
  await replace('Inspection');
  const combined = secondText.replace('Before Calibration','Before Inspection');
  await textIs(current,combined);
  assert.deepEqual(formatting(await current()),formatting(originalText));
  checkReplacement(await current());
  await g.history('撤销');
  await textIs(current,secondText);
  await g.history('重做');
  await textIs(current,combined);

  const locatedCell = await find(originalTable.name,0,3);
  assert.equal(locatedCell.cell,tableCell.id);
  await replace('Acceptance');
  await textIs(cell,'Acceptance accepted');
  assert.deepEqual(formatting(await cell()),formatting(tableCell));
  assert.equal((await status()).cursor,initial.cursor+3);
  await g.history('撤销');
  await textIs(cell,tableCell.text);
  await g.history('重做');
  await textIs(cell,'Acceptance accepted');

  await saveDocument();
  const path = join(project,file);
  const edited = unzipSync(readFileSync(path));
  const changed = Object.keys(source).filter(part=>!edited[part] || !Buffer.from(edited[part]).equals(source[part]));
  assert.deepEqual(changed.sort(),[original.slides[0].partPath,original.slides[2].partPath].sort());
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'pptx-121-exact-replacement-reopened.pptx'));
  await reopenSavedOffice(file,paper(1));
  await g.edit();
  assert.equal((await current()).text,combined);
  assert.equal((await cell()).text,'Acceptance accepted');
  assert.deepEqual(formatting(await current()),formatting(originalText));
  checkReplacement(await current());
  await g.present();
  await until(() => evaluate(ui(stage) + '?.textContent.includes("Inspection / Spectral after")'),'show the saved exact replacements in actual playback');
  await shot('pptx-121-reopened-replacement-in-show');
  await g.cancel();
  await g.wait(paper(1),'return to the first edited slide');
  await mouseClick('.office-nav [data-slide-number="3"]');
  await g.wait(paper(3),'activate the saved table slide');
  await g.present();
  await until(() => evaluate(ui(stage) + '?.textContent.includes("Acceptance accepted")'),'show the saved single-cell replacement in actual playback');
  await shot('pptx-121-reopened-cell-replacement-in-show');
  await g.cancel();
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-121-exact-replace-proof.json'),JSON.stringify({
    query,second,relocated,first,locatedCell,original:originalText.text,firstSlide:combined,table:'Acceptance accepted',changed,
  },null,2)+'\n');
  passed('PPTX-121 choose one repeated match, cross-run and cell replacements, undo re-location and actual playback');
}

export async function checkPptxTextSearchDesktop({ activeDocument, call, click, evaluate, hit, host, mouseClick, openOffice,
  passed, project, readable, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForForm }) {
  const searchDeck = 'pptx-12-native-text-search.pptx';
  const source = readFileSync(join(project, searchDeck));
  await call('Accessibility.enable');
  const mounted = () => evaluate(`Array.from(document.querySelectorAll('.office-center > .document-body .document-pages .slide-surface[data-document-page]'),
    surface => Number(surface.dataset.documentPage))`);
  await resize(1530, 930);
  await openOffice(searchDeck, '[data-document-page="1"] [data-slide-text-object]');
  await hit('enter single-slide reading before global native search', '.document-reading-controls button[aria-label="单页查看"]');
  assert.deepEqual(await mounted(), [1]);
  const slideFindText = '.document-reading-controls input[type=search]';
  const slideFindButton = 'button[aria-label="全稿查找"]';
  const groupResult = '[role=menuitem][aria-label="Grouped calibration note"]';
  const tableResult = '[role=menuitem][aria-label="Hidden appendix results"]';
  const slideSearchQuery = 'calibration Ω-17';
  await valueOf(slideFindText, slideSearchQuery);
  assert.equal(await evaluate(`document.querySelectorAll('.document-pages :is([data-document-page="16"],[data-document-page="18"]) [data-slide-text-object]').length`), 0);
  await click(slideFindButton);
  await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(groupResult)}).length === 2 && Boolean(${ui(tableResult)})`),
    'results include both occurrences on unloaded slide 16 and the unloaded hidden appendix');
  assert.equal(await evaluate(`document.querySelectorAll('.document-pages [data-document-page="16"] [data-slide-text-object]').length`), 0);
  passed('PPTX-R016');
  const focusedSlideMatch = () => evaluate(`(() => {
    const selection = getSelection();
    const node = document.activeElement;
    return { page: node.closest('[data-document-page]')?.dataset.documentPage, cell: node.dataset.slideCell,
      text: selection.toString(), start: selection.anchorNode?.textContent, end: selection.focusNode?.textContent };
  })()`);
  async function focusedAccessibleObject(selector, role, label) {
    const { root } = await call('DOM.getDocument');
    const { nodeId } = await call('DOM.querySelector', { nodeId: root.nodeId, selector });
    const { nodes } = await call('Accessibility.getPartialAXTree', { nodeId, fetchRelatives: false });
    const focused = nodes.find(node => !node.ignored && node.properties?.some(property => property.name === 'focused' && property.value?.value === true));
    assert.deepEqual({ role: focused?.role?.value, label: focused?.name?.value }, { role, label });
  }
  await mouseClick(groupResult);
  const located = await focusedSlideMatch();
  assert.deepEqual(located, { page: '16', text: 'Calibration Ω-17', start: 'Cali', end: 'bration Ω-17' });
  assert.deepEqual(await mounted(), [16]);
  await focusedAccessibleObject('.office-center .slide-surface[data-document-page="16"] [data-slide-text-object="slide:5"]',
    'group', 'Checkpoint: Calibration Ω-17 / Calibration Ω-17');
  await evaluate('window.pptxSearchRestoration = { object: document.activeElement, group: document.activeElement.parentElement }');
  await click(slideFindButton);
  await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(groupResult)}).length === 2`), 'show the presentation results again');
  await evaluate(`document.querySelectorAll(${JSON.stringify(groupResult)})[1].click()`);
  assert.deepEqual(await focusedSlideMatch(), { page: '16', text: 'Calibration Ω-17', start: ' / Calibration Ω-17', end: ' / Calibration Ω-17' });
  await click(slideFindButton);
  await until(() => evaluate('Boolean(' + ui(tableResult) + ')'), 'show the hidden slide table result');
  await mouseClick(tableResult);
  const locatedCell = await focusedSlideMatch();
  assert.equal(locatedCell.page, '18');
  assert.match(locatedCell.cell, /:cell:1:1$/u);
  assert.equal(locatedCell.text, 'CALIBRATION Ω-17');
  assert.ok(await evaluate('document.activeElement.closest(".slide-surface").hasAttribute("data-hidden-slide")'));
  assert.deepEqual(await mounted(), [18]);
  await focusedAccessibleObject(`.office-center .slide-surface[data-document-page="18"] [data-slide-cell=${JSON.stringify(locatedCell.cell)}]`,
    'cell', 'CALIBRATION Ω-17 / secondary check');
  assert.deepEqual(await evaluate(`(() => {
    const { object, group } = window.pptxSearchRestoration;
    delete window.pptxSearchRestoration;
    return [object.isConnected, object.getAttribute('aria-hidden'), group.getAttribute('role')];
  })()`), [false, 'true', 'img']);
  passed('PPTX-R017', 'PPTX-R020');
  await shot('checklist-pptx-native-search');
  await click('button.document-mode[aria-label="编辑"]');
  await hit('show editing find controls', '[role=tab][aria-label="开始"]');
  await hit('search from the selected slide in edit mode', 'button[aria-label="查找"]');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    form.querySelector('input').value = ${JSON.stringify(slideSearchQuery)};
    form.requestSubmit();
  })()`);
  await until(() => evaluate(`Boolean(${ui(tableResult)}) && !${ui(groupResult)}`), 'current slide scope excludes other slides');
  await click(tableResult);
  assert.equal((await focusedSlideMatch()).page, '18');
  assert.ok(await evaluate('document.activeElement.getAttribute("aria-selected") === "true"'));
  assert.ok(await evaluate('document.activeElement.classList.contains("slide-search-target")'));
  const beforeEscape = await host.runtime.dispatch('document.status', { id: await activeDocument() });
  for (const type of ['keyDown', 'keyUp']) {
    await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  }
  const afterEscape = await focusedSlideMatch();
  assert.equal(afterEscape.cell, locatedCell.cell, 'ending search retains the native table cell');
  assert.equal(afterEscape.text, '', 'ending search clears the temporary text selection');
  assert.ok(await evaluate('!document.querySelector(".slide-search-target") && document.activeElement.getAttribute("aria-selected") === "true"'));
  assert.equal((await host.runtime.dispatch('document.status', { id: await activeDocument() })).revision, beforeEscape.revision);
  await shot('pptx-ui-030-search-dismissed');
  passed('PPTX-E132');
  passed('PPTX-UI-030 dismiss the temporary native search selection');
  assert.deepEqual(await mounted(), [18]);
  assert.deepEqual(readFileSync(join(project, searchDeck)), source);
  await readable('return from native slide search editing');
  await toggleMax(false);

  const replacementDeck = 'pptx-13-native-text-replacement.pptx';
  await openOffice(replacementDeck, '[data-document-page="1"] [data-slide-text-object]');
  const untouchedReplacements = unzipSync(readFileSync(join(project, replacementDeck)));
  await click('button.document-mode[aria-label="编辑"]');
  await until(() => evaluate(`Boolean(${ui('button.document-mode[aria-label="只读"]:not([aria-busy])')})`),
    'finish entering the replacement document editor');
  await hit('show slide text editing', '[role=tab][aria-label="开始"]');
  await hit('open the visible command search', '.document-ribbon button[aria-label="查找命令"]');
  const commands = '.office-command-search input[type=search]';
  await until(() => evaluate(`Boolean(${ui(commands)})`), 'display the visible command search');
  await evaluate(`(() => {
    const input = ${ui(commands)};
    input.value = '替换文字';
    input.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await hit('open the real replacement command from search', '.office-command-result[aria-label="替换文字"]:not(:disabled)');
  await until(() => evaluate(`Boolean(${ui('.form-popover form')})`), 'display the replacement form before filling it');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const [search, replacement] = form.querySelectorAll('input');
    search.value = 'calibration';
    replacement.value = 'Verification';
    form.requestSubmit();
  })()`);
  await waitForForm();
  const replaceDoc = await activeDocument();
  const replacedContent = async () => (await host.runtime.dispatch('document.preview', { id: replaceDoc })).content.presentation.slides;
  await until(async () => (await replacedContent())[2].elements.find(shape => shape.type === 'table').rows[1].cells[1].text === 'Verification accepted',
    'the edit covers both slides and table content');
  const editedSlides = await replacedContent();
  const textSummary=slides=>slides.flatMap(slide=>slide.elements.map(e=>e.text??e.children?.map(c=>c.text)
    ??e.rows?.flatMap(row=>row.cells.map(cell=>cell.text))));
  await hit('undo the single deck-wide replacement','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async()=>{
    const restored=await replacedContent();
    return restored[1].elements.find(s=>s.type==='group').children[0].text==='CALIBRATION worksheet'&&
      restored[2].elements.find(s=>s.type==='table').rows[1].cells[1].text.toLowerCase()==='calibration accepted';
  },'restore grouped text and table together');
  await hit('redo across text and tables','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await until(async()=>JSON.stringify(textSummary(await replacedContent()))===JSON.stringify(textSummary(editedSlides)),
    'restore all replacement text in one step');

  assert.equal(editedSlides[1].elements.find(shape => shape.type === 'group').children[0].text, 'Verification worksheet');
  assert.equal(editedSlides[0].elements.find(shape => shape.name === 'Reference label with text lock').text, 'Calibration controlled label');
  await saveDocument();
  const replacedPackage = unzipSync(readFileSync(join(project, replacementDeck)));
  const slide1Part = 'ppt/slides/slide1.xml';
  const slide1Rels = 'ppt/slides/_rels/slide1.xml.rels';
  const properties = bytes => Buffer.from(bytes).toString().match(/<a:rPr\b[^>]*(?:\/>|>[\s\S]*?<\/a:rPr>)/gu);
  assert.deepEqual(properties(replacedPackage[slide1Part]), properties(untouchedReplacements[slide1Part]));
  assert.equal(Buffer.from(replacedPackage[slide1Rels]).toString(), Buffer.from(untouchedReplacements[slide1Rels]).toString());
  passed('PPTX-E133', 'PPTX-E134');
  await shot('checklist-pptx-replace-text');
  await reopenSavedOffice(replacementDeck, '[data-document-page="1"] [data-slide-text-object]');
  await until(() => evaluate(ui('[data-document-page="1"] [data-slide-text-object]') + ' !== null'), 'reopen a fresh native slide editor session');
  await valueOf('.slide-picker', '3');
  await until(() => evaluate(ui('.slide-surface[data-document-page="3"] .office-slide-table') + '?.textContent.includes("Verification accepted")'),
    'the written table replacement renders');
  await valueOf('.slide-picker', '2');
  await until(() => evaluate(ui('.slide-surface[data-document-page="2"]') +
    '?.textContent.includes("Verification worksheet")'), 'the written hidden slide object renders');
  await shot('checklist-pptx-replace-text-cold');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, replacementDeck), join(savedChecklistSamples, 'pptx-13-native-text-replacement-desktop-reopened.pptx'));
  }
  await toggleMax(false);
  await resize(1280, 900);
}
