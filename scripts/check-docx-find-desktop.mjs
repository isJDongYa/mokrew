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
import { clickWordRibbon } from './docx-ribbon-controls.mjs';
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
    await clickWordRibbon({evaluate,until,mouseClick}, 'button[aria-label='+JSON.stringify(label)+']:enabled');
    await until(() => exists(panel), label + ' dialog opens');
  };
  const set = (label, value) => evaluate('(() => {' +
    ' const node=' + query(control(label)) + '; node.value=' + JSON.stringify(value) +
    '; node.dispatchEvent(new Event("input",{bubbles:true})); })()');
  const selectText = async (selector, first, start, last, end) => {
    await evaluate(`(() => {
      const node = ${query(selector)};
      node.scrollIntoView({ block: 'center', inline: 'nearest' });
      node.closest('.document-body').focus({ preventScroll: true });
      getSelection().setBaseAndExtent(node.children[${first}].firstChild,${start},node.children[${last}].firstChild,${end});
      node.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0 }));
    })()`);
  };
  async function run(queryText, count, replace = false) {
    await set('查找内容', queryText);
    await click(button(replace ? '预览替换范围' : '查找'));
    await until(() => evaluate(query(panel + ' .word-find-status') + '?.dataset.wordFindCount === ' + JSON.stringify(String(count))),
      'Word search returns '+count+' visible native matches for '+queryText);
  }
  async function special(left,token,right,expected,start,end) {
    await set('查找内容',left+right);
    const full=await evaluate(`(()=>{
      const field=${query(control('查找内容'))}, item=${query(control('特殊格式'))};
      field.setSelectionRange(${left.length},${left.length});
      item.value=${JSON.stringify(token)};
      item.dispatchEvent(new Event('change',{bubbles:true}));
      return field.value;
    })()`);
    assert.equal(full,left+token+right);
    await click(button('查找'));
    await until(()=>evaluate(query(panel+' .word-find-status')+'.dataset.wordFindCount==="1"'),'one special match');
    assert.deepEqual(await readMarks(),[expected]);
    await click(excerpt);
    await until(()=>evaluate(`(()=>{
      const s=getSelection();
      return ${query(paragraph(start))}.contains(s.anchorNode)&&${query(paragraph(end))}.contains(s.focusNode);
    })()`),'special match selected in its original paragraphs');
  }

  await resize(1580,960);
  await openOffice(name,paper);
  await click('button.document-mode[aria-label="编辑"]');
  await until(() => exists(activeRibbon), 'Word editor is shown');
  await clickOpen('高级查找');
  await run('Valve',7);
  await until(() => evaluate('CSS.highlights.get("echo-word-find-all")?.size === 7'), 'all seven matches have paper backgrounds');
  await mouseClick(button('下一处匹配'));
  await until(() => evaluate('Boolean(document.querySelector(".word-find-outline span"))'), 'selecting the next result paints the paper outline');
  await mouseClick(button('下一处匹配'));
  assert.equal(await evaluate(query(excerpt + ':nth-child(2)') + '.getAttribute("aria-selected")'),'true');
  await mouseClick(button('上一处匹配'));
  assert.equal(await evaluate(query(excerpt + ':nth-child(1)') + '.getAttribute("aria-selected")'),'true');
  await until(()=>evaluate('getSelection().toString()==="Valve" && '+query(paragraph(2))+'.contains(getSelection().focusNode)'),'returned to the first word');
  await shot('docx-50-all-find-hits-and-active-outline');
  await click(control('区分大小写'));
  await run('Valve',3);
  assert.deepEqual(await readMarks(), ['Valve','Valve','Valve']);
  passed('DOCX-E058');
  await click(control('区分大小写'));
  await click(control('全字匹配'));
  await run('Valve',6);
  await until(()=>evaluate('CSS.highlights.get("echo-word-find-all")?.size===6'),'only whole-word results stay highlighted');
  assert.ok(!(await readMarks()).includes('Valves'));
  await click(control('全字匹配'));
  await run('Valve',7);
  await until(()=>evaluate('CSS.highlights.get("echo-word-find-all")?.size===7'),'all results return after clearing whole-word mode');
  passed('DOCX-E059');
  await click(button('关闭'));
  await until(() => evaluate('!document.querySelector("dialog.word-advanced-find") && !CSS.highlights.has("echo-word-find-all")'),
    'the old search fully exits before choosing a new paper range');

  await selectText(paragraph(4),0,0,0,5);
  await until(() => evaluate('getSelection().toString() === "Valve"'), 'the paper selection contains one authored run').catch(async error => {
    console.error(await evaluate(`({ selection: getSelection().toString(), active: document.activeElement?.outerHTML.slice(0, 160),
      paragraph: ${query(paragraph(4))}?.outerHTML.slice(0, 450) })`));
    await shot('docx-find-paper-format-selection-diagnostic');
    throw error;
  });
  await clickOpen('高级查找');
  assert.equal(await evaluate(query(control('所选格式')) + '.disabled'), false);
  await click(control('所选格式'));
  await run('Valve',1);
  await click(excerpt);
  await until(() => evaluate('getSelection().anchorNode?.parentElement.closest(' +
    JSON.stringify(paragraph(4)) + ') !== null && getSelection().toString() === "Valve"'), 'format filter highlights the selected-format result on paper');
  passed('DOCX-E060');
  await click(control('所选格式'));
  await run('Valve',7);
  await click(panel+' summary');
  await special('Soft seam','^t','witness','Soft seam ⇥ witness',5,5);
  await special('witness','^l','from','witness ↵ from',5,5);
  await special('first narrative','^p','Start','first narrative ¶ Start',6,7);
  await click(panel+' summary');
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
  assert.equal(await evaluate(query(control('查找范围')) + '.value'),'current');
  await run('Signal',1);
  assert.match(await evaluate(query(excerpt) + '.innerText'),/Cedar archive Signal above the inlet/u);
  await set('查找范围','main');
  await run('Signal',1);
  assert.match(await evaluate(query(excerpt) + '.innerText'),/handover from the body/u);
  await set('查找范围','current');
  await run('Signal',1);
  assert.match(await evaluate(query(excerpt) + '.innerText'),/Cedar archive Signal above the inlet/u);
  await click(excerpt);
  assert.equal(await evaluate('getSelection().anchorNode?.parentElement.closest("[data-word-story=header]")?.tagName'), 'HEADER');
  assert.equal(await evaluate('CSS.highlights.has("echo-word-find")'), true);
  passed('DOCX-E062');
  await click(button('关闭'));
  await until(() => evaluate('!CSS.highlights.has("echo-word-find") && !CSS.highlights.has("echo-word-find-all")'
    + ' && !document.querySelector(".word-find-outline")'), 'closing the search clears both paper highlight layers');

  await selectText(paragraph(9),0,0,1,'distinct accent'.length);
  await until(() => evaluate(query(ribbonButton('加粗')) + '?.getAttribute("aria-pressed") === "mixed"'), 'Word bold button shows mixed character properties');
  assert.equal(await evaluate(query(activeRibbon + ' input[aria-label="字体"]') + '.value'),'混合');
  assert.equal(await evaluate(query(activeRibbon + ' input[aria-label="字号"]') + '.value'),'混合');
  const mixedColors = activeRibbon + ' [data-word-mixed-color]';
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(mixedColors) +
    '), button => button.getAttribute("aria-description"))'), ['混合', '混合']);
  passed('DOCX-E066');

  await clickOpen('替换文字');
  assert.equal(await evaluate(query(control('查找范围'))+'.value'),'main');
  await click(control('区分大小写'));
  await click(control('全字匹配'));
  await set('替换为','gate');
  await run('valve',4,true);
  await click(excerpt + ':nth-child(3)');
  await click(button('替换所选'));
  await equals(3,'Cross left: valve // gate // valve.');
  await until(() => evaluate(`(()=>{
    const s=getSelection(),p=${query(paragraph(3))};
    if(CSS.highlights.get("echo-word-find-all")?.size!==3 || s.toString()!=="valve" ||
      !p.contains(s.anchorNode)||!document.querySelector(".word-find-outline span"))return false;
    const prefix=new Range();
    prefix.selectNodeContents(p);
    prefix.setEnd(s.getRangeAt(0).startContainer,s.getRangeAt(0).startOffset);
    return prefix.toString()==="Cross left: valve // gate // ";
  })()`), 'replacement clears the old outline and locates the next shifted match');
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
  const nativeText=id=>{
    const para=xml.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/gu).find(p=>p.includes('w14:paraId="'+id+'"'));
    assert.ok(para,id);
    return [...para.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)].map(m=>m[1]).join('');
  };
  assert.equal(nativeText('00005002'),'Valve vent Valves');
  assert.equal(nativeText('00005003'),'Cross left: vent // gate // vent.');
  assert.match(xml,/<w:tab[\s\S]*?<w:br/u);
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'docx-find-saved.docx'));
  passed('DOCX-E065');
  await toggleMax(false);
  await resize(1280,900);
}

// Reader and ribbon share a file, but the reader advances directly on Enter.
export async function checkReaderFind({ resize, openOffice, mouseClick, call, evaluate, until, shot, passed }) {
  await resize(1580,960);
  await openOffice(name,paper);
  const field = '.document-reading-controls .document-find input';
  const focus = async () => {
    await mouseClick(field);
    await until(() => evaluate('document.activeElement === ' + query(field)), 'reader search focus');
  };
  const press = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown','keyUp'])
      await call('Input.dispatchKeyEvent', { type, key, code:key, windowsVirtualKeyCode });
  };
  await focus();
  await call('Input.insertText', { text:'Valve' });
  const position = () => evaluate(`(() => {
    const mark = CSS.highlights.get('echo-word-find')?.values().next().value;
    const p = ${query(paragraph(2))};
    if (!mark || !p?.contains(mark.startContainer)) return null;
    const prefix = document.createRange();
    prefix.selectNodeContents(p);
    prefix.setEnd(mark.startContainer,mark.startOffset);
    return [mark.toString(),prefix.toString().length];
  })()`);
  for (const [word,offset] of [['Valve',0],['valve',6],['Valve',12]]) {
    if (offset) await focus();
    await press('Enter',13);
    await until(async () => (await position())?.[1] === offset,'one Enter advances to offset '+offset);
    await until(() => evaluate('Boolean(document.querySelector(".word-find-outline span"))'), 'visible match contour');
    assert.deepEqual(await position(), [word,offset]);
    await shot('docx-reader-single-enter-'+offset);
  }
  await focus();
  await press('Escape',27);
  await until(() => evaluate('!CSS.highlights.has("echo-word-find") && !document.querySelector(".word-find-outline")'),
    'Escape closes the reader highlight');
  passed('DOCX-reader-single-enter');
}
