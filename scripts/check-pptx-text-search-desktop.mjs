import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const pptxTextSearchFixtures = ['pptx-12-native-text-search.pptx', 'pptx-13-native-text-replacement.pptx'];

export async function checkPptxTextSearchDesktop({ activeDocument, call, click, evaluate, hit, host, mouseClick, openOffice,
  passed, project, readable, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForForm }) {
  const searchDeck = 'pptx-12-native-text-search.pptx';
  const source = readFileSync(join(project, searchDeck));
  await call('Accessibility.enable');
  const mounted = () => evaluate(`Array.from(document.querySelectorAll('.office-center > .document-body .document-pages > .slide-surface'),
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
  passed('PPTX-E132');
  assert.deepEqual(await mounted(), [18]);
  assert.deepEqual(readFileSync(join(project, searchDeck)), source);
  await readable('return from native slide search editing');
  await toggleMax(false);

  const replacementDeck = 'pptx-13-native-text-replacement.pptx';
  await openOffice(replacementDeck, '[data-document-page="1"] [data-slide-text-object]');
  const untouchedReplacements = unzipSync(readFileSync(join(project, replacementDeck)));
  await click('button.document-mode[aria-label="编辑"]');
  await hit('show slide text editing', '[role=tab][aria-label="开始"]');
  await hit('open the replace command', 'button[aria-label="替换文字"]');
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
