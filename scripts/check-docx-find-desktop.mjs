import assert from 'node:assert/strict';
import { readFileSync, copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'docx-50-cedar-well-find-replace.docx';
export const findFixtures = [name];
const paper = '.document-body .office-page[data-document-page="1"]';
const paragraph = index => paper + ' p[data-paragraph="word:para:' + String(5000 + index).padStart(8,'0') + '"]';
const activeRibbon = '.document-ribbon:not([hidden])';
const ribbonButton = label => activeRibbon + ' button[aria-label="' + label + '"]';
const panel = '.word-advanced-find[open]';
const button = label => panel + ' button[aria-label="' + label + '"]';
const control = label => panel + ' [aria-label="' + label + '"]';
const excerpt = panel + ' [data-word-find-result]';
const query = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';

export async function checkDocxFind({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click,
  resize, project, savedChecklistSamples, mouseClick, toggleMax }) {
  const exists = selector => evaluate('Boolean(' + query(selector) + ')');
  const body = index => evaluate(query(paragraph(index)) + '?.innerText');
  const equals = (index, value) => until(() => evaluate(query(paragraph(index)) + '?.innerText === ' + JSON.stringify(value)), value);
  const readMarks = () => evaluate('[...document.querySelectorAll(' + JSON.stringify(excerpt) + ')].map(row=>row.dataset.wordFindResult)');
  const clickOpen = async label => {
    await until(() => exists(ribbonButton(label)), label);
    const state = await evaluate(query(ribbonButton(label)) + '.closest("[data-office-group]")?.dataset.officeGroup');
    if (state === 'overflow') {
      await click(activeRibbon + ' .office-group-overflow:not([hidden])');
      await hit('Word Editing group in overflow','[role=menuitem][aria-label="编辑"]');
      await click('.office-group-popup button[aria-label="' + label + '"]');
    } else if (state === 'collapsed') {
      await click(activeRibbon + ' .office-group-trigger[aria-label="编辑"]');
      await click('.office-group-popup button[aria-label="' + label + '"]');
    } else await click(ribbonButton(label));
    await until(() => exists(panel), label + ' dialog opens');
  };
  const set = (label, value) => evaluate('(() => {' +
    ' const node=' + query(control(label)) + '; node.value=' + JSON.stringify(value) +
    '; node.dispatchEvent(new Event("input",{bubbles:true})); })()');
  const selectText = (selector, first, start, last, end) => evaluate('(() => {' +
    'const node=' + query(selector) + '; const a=node.children[' + first + '].firstChild;' +
    'const b=node.children[' + last + '].firstChild; node.focus({preventScroll:true});' +
    'getSelection().setBaseAndExtent(a,' + start + ',b,' + end + ');' +
    'node.dispatchEvent(new PointerEvent("pointerup",{bubbles:true,button:0})); })()');
  async function run(queryText, count, replace = false) {
    await set('查找内容', queryText);
    await click(button(replace ? '预览替换范围' : '查找'));
    await until(() => evaluate(query(panel + ' .word-find-status') + '?.dataset.wordFindCount === ' + JSON.stringify(String(count))),
      'Word search returns '+count+' visible native matches for '+queryText);
  }

  await resize(1580,960);
  await openOffice(name,paper);
  await click('button.document-mode[aria-label="编辑"]');
  await until(() => exists(activeRibbon), 'Word editor is shown');
  await clickOpen('高级查找');
  await run('Valve',7);
  await click(control('区分大小写'));
  await run('Valve',3);
  assert.deepEqual(await readMarks(), ['Valve','Valve','Valve']);
  passed('DOCX-E058');
  await click(control('区分大小写'));
  await click(control('全字匹配'));
  await run('Valve',6);
  assert.ok(!(await readMarks()).includes('Valves'));
  passed('DOCX-E059');
  await click(button('关闭'));

  await selectText(paragraph(4),0,0,0,5);
  await clickOpen('高级查找');
  assert.equal(await evaluate(query(control('所选格式')) + '.disabled'), false);
  await click(control('所选格式'));
  await run('Valve',1);
  await click(excerpt);
  await until(() => evaluate('getSelection().anchorNode?.parentElement.closest(' +
    JSON.stringify(paragraph(4)) + ') !== null && getSelection().toString() === "Valve"'), 'format filter highlights the selected-format result on paper');
  passed('DOCX-E060');
  await click(control('所选格式'));
  await run('Soft seam^twitness^lfrom',1);
  assert.deepEqual(await readMarks(), ['Soft seam ⇥ witness ↵ from']);
  await run('first narrative^pStart',1);
  await click(excerpt);
  assert.deepEqual(await evaluate('(() => { const current=getSelection(); const para=node => node.parentElement.closest("[data-paragraph]").dataset.paragraph; return [para(current.anchorNode),para(current.focusNode)] })()'),
    ['word:para:00005006','word:para:00005007']);
  assert.deepEqual(await readMarks(), ['first narrative ¶ Start']);
  passed('DOCX-E061');
  await click(button('关闭'));

  const header = paper + ' [data-word-story=header] p';
  await mouseClick(header);
  await clickOpen('高级查找');
  await run('Signal',1);
  assert.match(await evaluate(query(excerpt) + '.innerText'),/handover from the body/u);
  await set('查找范围','current');
  await run('Signal',1);
  assert.match(await evaluate(query(excerpt) + '.innerText'),/Cedar archive Signal above the inlet/u);
  await click(excerpt);
  assert.equal(await evaluate('getSelection().anchorNode?.parentElement.closest("[data-word-story=header]")?.tagName'), 'HEADER');
  passed('DOCX-E062');
  await click(button('关闭'));

  await selectText(paragraph(9),0,0,1,'distinct accent'.length);
  await until(() => evaluate(query(ribbonButton('加粗')) + '?.getAttribute("aria-pressed") === "mixed"'), 'Word bold button shows mixed character properties');
  assert.equal(await evaluate(query(activeRibbon + ' select[aria-label="字体"]') + '.value'),'混合');
  assert.equal(await evaluate(query(activeRibbon + ' select[aria-label="字号"]') + '.value'),'混合');
  assert.equal(await evaluate(query(activeRibbon + ' [data-word-mixed-color] input') + '.getAttribute("aria-description")'),'混合');
  passed('DOCX-E066');

  await clickOpen('替换文字');
  await click(control('区分大小写'));
  await click(control('全字匹配'));
  await set('替换为','gate');
  await run('valve',4,true);
  await click(excerpt + ':nth-child(3)');
  await click(button('替换所选'));
  await equals(3,'Cross left: valve // gate // valve.');
  assert.equal(await body(2),'Valve valve Valves');
  passed('DOCX-E063');

  await set('替换为','vent');
  await run('valve',3,true);
  assert.equal(await evaluate(query(panel + ' .word-find-status') + '.dataset.wordReplaceableCount'),'3');
  assert.equal(await body(2),'Valve valve Valves');
  assert.equal(await body(3),'Cross left: valve // gate // valve.');
  assert.equal(await evaluate(query(button('全部替换')) + '.disabled'),false);
  assert.equal(await evaluate('getComputedStyle(' + query(panel) + ').backgroundColor === "rgba(0, 0, 0, 0)"'), false);
  assert.ok(await evaluate(query(panel) + '.getBoundingClientRect().top >= document.querySelector(".document-body").getBoundingClientRect().top'));
  await shot('docx-50-native-replace-preview');
  passed('DOCX-E064');

  await click(button('全部替换'));
  await equals(3,'Cross left: vent // gate // vent.');
  await equals(2,'Valve vent Valves');
  await click(button('关闭'));
  await hit('single undo for native bulk replacement','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await equals(3,'Cross left: valve // gate // valve.');
  await equals(2,'Valve valve Valves');
  await hit('single redo for native bulk replacement','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await equals(3,'Cross left: vent // gate // vent.');
  await equals(2,'Valve vent Valves');
  await saveDocument();
  await reopenSavedOffice(name,paper);
  assert.equal(await body(2),'Valve vent Valves');
  assert.equal(await body(3),'Cross left: vent // gate // vent.');
  const zipped = unzipSync(readFileSync(join(project,name)));
  const xml = Buffer.from(zipped['word/document.xml']).toString();
  assert.match(xml,/00005002"[^>]*>[\s\S]*?Valve [\s\S]*?>vent<[\s\S]*? Valves/u);
  assert.match(xml,/00005003"[^>]*>[\s\S]*?>vent<[\s\S]*?>gate<[\s\S]*?>vent</u);
  assert.match(xml,/<w:tab[\s\S]*?<w:br/u);
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'docx-find-saved.docx'));
  passed('DOCX-E065');
  await toggleMax(false);
  await resize(1280,900);
}
