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
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const sourceWitnesses = {
  blocks: 'docx-03-repeated-table-headers.docx',
  styles: 'docx-18-named-style-inheritance.docx',
  headers: 'docx-10-section-columns-and-breaks.docx',
  defaults: 'comparison-layout-defaults-and-note-numbering.docx',
};
const footnoteScopes = 'comparison-footnote-numbering-scopes.docx';
export const layoutFixtures = [
  'docx-14-embedded-font-and-paragraph-flow.docx',
  'docx-16-character-formatting.docx',
  'docx-17-paragraph-surfaces-and-tabs.docx',
  'docx-15-paragraph-pagination.docx',
  'docx-09-section-paper-settings.docx',
  'docx-11-section-caret.docx',
  ...Object.values(sourceWitnesses),
  footnoteScopes,
];

const contents = (project, name) => unzipSync(readFileSync(join(project, name)));
const xmlText = (parts, path = 'word/document.xml') => Buffer.from(parts[path]).toString();
const copySample = (project, name, saved, output = name) => {
  if (saved) copyFileSync(join(project, name), join(saved, output));
};
const currentWord = async (host, activeDocument) => (await host.runtime.dispatch('document.preview', {
  id: await activeDocument(), view: 'workbench',
})).content.word;

async function checkDocxFootnoteNumbering(context) {
  const { openOffice, reopenSavedOffice, saveDocument, activeDocument, host, evaluate, until, shot, passed, hit, click, call,
    valueOf, resize, project, savedChecklistSamples, toggleMax, ui } = context;
  const pane = '.document-body .office-page';
  const firstReference = pane + ' a[data-word-note-ref="footnote:1"]';
  const preview = '.document-reading-controls:not([hidden])';
  const controls = preview + ' .page-controls input[type=number]';
  const state = () => evaluate(`(() => {
    const page = node => Number(node.closest('.office-page').dataset.documentPage);
    const refs = [...document.querySelectorAll(${JSON.stringify(pane + ' a[data-word-note-ref]')})].map(ref => {
      const target = document.getElementById(ref.hash.slice(1));
      const back = target?.querySelector('[data-word-note-back]');
      const box = ref.getBoundingClientRect();
      return { key: ref.dataset.wordNoteRef, label: ref.textContent, page: page(ref),
        section: ref.closest('[data-word-section]').dataset.wordSection,
        accessible: ref.getAttribute('aria-label'), returnMatch: back?.hash === '#' + ref.id,
        notePage: target && page(target), noteLabel: back?.textContent, drawn: box.width>0 && box.height>0 };
    });
    const long = [...document.querySelectorAll(${JSON.stringify(pane + ' [data-word-note-key="footnote:2"]')})];
    const content = long.map(part => part.querySelector('.word-note-content').textContent).join('');
    const overlaps = [...document.querySelectorAll(${JSON.stringify(pane + ' > .word-page-notes')})]
      .filter(region => {
        const top = region.getBoundingClientRect().top;
        return [...region.parentElement.children].some(node =>
          !node.matches('.word-page-story, .word-page-notes') && node.getBoundingClientRect().bottom > top + 1);
      }).map(page);
    return { refs, parts: long.map(part => {
      const label = part.firstElementChild;
      return { label:label.textContent, hidden:getComputedStyle(label).visibility==='hidden',
        page:page(part), continued:part.hasAttribute('data-word-footnote-continuation') };
    }), overlaps, full:content.includes('START-OF-LONG-NOTE.') && content.includes('END-OF-LONG-NOTE.'),
    numbers:[...content.matchAll(/calibration-(\\d{3})/gu)].map(match=>Number(match[1])) };
  })()`);
  const check = async expected => {
    const current = await state();
    assert.deepEqual(current.refs.map(({key,label})=>[key,label]),expected.map(([id,label])=>['footnote:'+id,label]));
    assert.ok(current.refs.every(ref => ref.label===ref.noteLabel && ref.page===ref.notePage && ref.returnMatch
      && ref.accessible.endsWith(' '+ref.label) && ref.drawn),JSON.stringify(current.refs));
    assert.deepEqual(current.overlaps,[],'no footnotes overlap actual painted body text');
    assert.ok(current.full);
    assert.deepEqual(current.numbers,Array.from({length:108},(_,index)=>index+1));
    assert.ok(current.parts.length>1,JSON.stringify(current.parts));
    const owner = current.refs.find(ref=>ref.key==='footnote:2');
    assert.deepEqual(current.parts[0],{label:owner.label,hidden:false,page:owner.page,continued:false});
    assert.ok(current.parts.slice(1).every(part=>part.label===owner.label && part.hidden && part.continued && part.page>owner.page),
      JSON.stringify(current.parts));
    return current;
  };
  const editSaveReopen = async name => {
    const before = await currentWord(host,activeDocument);
    const first = before.blocks[0];
    const settings = contents(project,name);
    await hit('open the native editor for the footnote sample', 'button.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')'), 'the native footnote editor is visible');
    const target = pane + ' [data-paragraph=' + JSON.stringify(first.id) + '] .word-run';
    const char = first.text[0];
    const start = await evaluate(`(() => {
      const span = document.querySelector(${JSON.stringify(target)});
      span.scrollIntoView({ block: 'center', inline: 'nearest' });
      const rect = span.getBoundingClientRect();
      return { x: rect.left + .1, y: rect.top + rect.height / 2 };
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...start, button: 'left', clickCount: 1 });
    for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key: 'ArrowRight', code: 'ArrowRight', windowsVirtualKeyCode: 39, modifiers: 8 });
    }
    await until(() => evaluate('getSelection().toString() === ' + JSON.stringify(char)), 'one paper character is selected');
    const modifiers = process.platform === 'darwin' ? 4 : 2;
    const originalStyle = await evaluate(`getComputedStyle(document.querySelector(${JSON.stringify(target)})).fontStyle`);
    for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key: 'i', code: 'KeyI', windowsVirtualKeyCode: 73, modifiers });
    }
    await saveDocument();
    await reopenSavedOffice(name,firstReference);
    const edited = contents(project,name);
    assert.deepEqual(edited['word/settings.xml'],settings['word/settings.xml']);
    assert.deepEqual(edited['word/footnotes.xml'],settings['word/footnotes.xml']);
    const after = await currentWord(host,activeDocument);
    assert.deepEqual(after.noteNumbering,before.noteNumbering);
    assert.deepEqual(after.sections.map(section=>section.noteNumbering),before.sections.map(section=>section.noteNumbering));
    await until(() => evaluate(`[...document.querySelectorAll(${JSON.stringify(target)})].some(run =>
      run.textContent===${JSON.stringify(char)} && getComputedStyle(run).fontStyle === ${JSON.stringify(originalStyle === 'italic' ? 'normal' : 'italic')})`),
    'Word paints the new native formatting after the footnote package is reopened');
    copySample(project,name,savedChecklistSamples);
  };

  await resize(1536,960);
  const original = sourceWitnesses.defaults;
  await openOffice(original,firstReference);
  const overriding = [[1,'iv'],[2,'v']];
  const initial = await check(overriding);
  assert.equal(initial.refs[1].section,initial.refs[0].section,'the original sample inherits the document start and format within its section');
  await editSaveReopen(original);
  await check(overriding);
  await toggleMax(false);

  await openOffice(footnoteScopes,firstReference);
  const labels = [[1,'iv'],[3,'v'],[4,'iv'],[2,'v'],[5,'G'],[6,'H'],[7,'10'],[8,'11'],[9,'12']];
  const verifyScopes = async () => {
    const result = await check(labels);
    const [a,b,c,d,e,f,g,h,i] = result.refs;
    assert.equal(a.page,b.page);
    assert.equal(c.page,d.page);
    assert.ok(c.page>b.page);
    assert.ok(e.page>d.page && f.page>e.page && i.page>h.page);
    assert.equal(e.section,f.section);
    assert.notEqual(f.section,g.section);
    assert.equal(f.page,g.page,'a continuous section restart shares the preceding physical paper');
    return result;
  };
  await verifyScopes();
  await hit('enter the native footnote editor','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')'), 'the editable paper paints its notes');
  await verifyScopes();
  await hit('return to the numbered Word reading view','button.document-mode[aria-label="只读"]');
  await until(() => evaluate('Boolean(' + ui(preview) + ')'), 'the Word reader is visible again');
  await editSaveReopen(footnoteScopes);
  const saved = await verifyScopes();
  await valueOf(controls,String(saved.refs[2].page));
  await shot('docx-footnote-numbering-reopened');
  await valueOf(controls,String(saved.refs[6].page));
  await shot('docx-footnote-same-paper-section-restart');
  await valueOf(controls,String(saved.parts[1].page));
  await shot('docx-footnote-continuation-retains-number');
  await hit('open the print preview with the saved footnote settings',preview + ' button[aria-label="打印预览"]');
  const print = '.word-print-preview[open] .word-print-sheets';
  await until(() => evaluate('Boolean(' + ui(print + ' a[data-word-note-ref="footnote:9"]') + ')'),'print uses the same numbered paper sequence');
  const printed = await evaluate(`[...${ui(print)}.querySelectorAll('a[data-word-note-ref]')]
    .map(ref=>[ref.dataset.wordNoteRef,ref.textContent])`);
  assert.deepEqual(printed,labels.map(([id,label])=>['footnote:'+id,label]));
  await click('.word-print-preview[open] button[aria-label="关闭"]');
  await toggleMax(false);
  await resize(1280,900);
  passed('DOCX-P172');
}

async function checkDocxLayoutSources(context) {
  const { openOffice, reopenSavedOffice, saveDocument, activeDocument, host, evaluate, until, shot, passed, hit,
    project, savedChecklistSamples, toggleMax, ui } = context;

  async function verifyRoundTrip(name, surface, check) {
    await openOffice(name,surface);
    const firstWord = await currentWord(host,activeDocument);
    await check(firstWord);
    const parts = contents(project,name);
    const first = firstWord.blocks.find(block => block.type==='paragraph' && /^[\p{L}\p{N}]/u.test(block.text));
    assert.ok(first,'the document has a body paragraph on its first page');
    await hit('edit a visible Word text range','button.document-mode[aria-label="编辑"]');
    const id = await activeDocument();
    await host.runtime.dispatch('document.command', { id, command: {
      kind:'word.setRunFormat',paragraphId:first.id,startOffset:0,endOffset:1,format:{color:'#2357a1'},
    } });
    await saveDocument();
    await reopenSavedOffice(name,surface);
    const saved = contents(project,name);
    assert.deepEqual(saved['word/settings.xml'],parts['word/settings.xml']);
    await check(await currentWord(host,activeDocument));
    const target = '.office-page[data-document-page="1"] [data-paragraph=' + JSON.stringify(first.id) + '] .word-run';
    await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(target)})).some(run =>
      run.textContent === ${JSON.stringify(first.text[0])} && getComputedStyle(run).color === 'rgb(35, 87, 161)')`),
    'the reused source settings coexist with the newly saved native text color');
    await shot(name.replace(/\.docx$/u,'-reopened'));
    copySample(project,name,savedChecklistSamples);
    await toggleMax(false);
  }

  await verifyRoundTrip(sourceWitnesses.blocks,'.office-page[data-document-page="2"]',async word => {
    assert.deepEqual(word.blocks.map(block => block.type),['paragraph','paragraph','table','paragraph']);
    assert.equal(word.blocks[0].text,'跨页巡检记录');
    assert.equal(word.blocks[3].text,'TABLE END / NB-118');
    const order = await evaluate(`(() => {
      const nodes = [...document.querySelectorAll('.document-body .office-page p[data-paragraph], .document-body .office-page table[data-word-table]')];
      return [nodes.findIndex(node => node.textContent === '跨页巡检记录'),
        nodes.findIndex(node => node.textContent.startsWith('核验跨页表格')),
        nodes.findIndex(node => node.matches('table[data-word-table]')),
        nodes.findIndex(node => node.textContent === 'TABLE END / NB-118')];
    })()`);
    assert.equal(order[0],0);
    assert.ok(order.slice(1).every((index,position) => index>order[position]),JSON.stringify(order));
  });
  passed('DOCX-P084');

  await verifyRoundTrip(sourceWitnesses.styles,'.office-page [data-word-table]',async word => {
    for (const [id,type] of Object.entries({ TransferNote:'paragraph', ReadingEmphasis:'character', StationTable:'table', StationSequence:'numbering' })) {
      assert.equal(word.styles.find(style => style.id===id)?.type,type);
    }
    assert.equal(word.blocks.find(block => block.type==='table')?.styleId,'StationTable');
    const transfer = word.blocks.find(block => block.text?.startsWith('Transfer entry'));
    assert.equal(transfer.styleId,'TransferNote');
    const text = '.office-page [data-paragraph=' + JSON.stringify(transfer.id) + ']';
    const styles = await evaluate(`(() => {
      const paragraph = ${ui(text)};
      return [paragraph.style.marginLeft,[...paragraph.querySelectorAll('.word-run')].map(run => getComputedStyle(run).fontStyle)];
    })()`);
    assert.equal(styles[0],'8pt');
    assert.ok(styles[1].includes('italic'));
  });
  passed('DOCX-P128');

  await verifyRoundTrip(sourceWitnesses.headers,'.office-page[data-document-page="4"]',async word => {
    assert.equal(word.settings.flags.evenAndOddHeaders,true);
    const labels = await evaluate(`[1,3,4].map(number =>
      document.querySelector('.office-page[data-document-page="' + number + '"] > header').textContent)`);
    assert.deepEqual(labels,['FIELD NOTES · FIRST PAGE','FIELD NOTES · ODD PAGE','FIELD NOTES · EVEN PAGE']);
  });
  passed('DOCX-P173');

  await verifyRoundTrip(sourceWitnesses.defaults,'.office-page [data-word-tab]',async word => {
    assert.equal(word.settings.values.defaultTabStop,540);
    assert.equal(word.defaultTabStop,27);
    assert.deepEqual(word.settings.compatibility.find(item => item.name==='compatibilityMode'),
      {name:'compatibilityMode',uri:'http://schemas.microsoft.com/office/word',value:'14'});
    assert.deepEqual([word.settings.flags.autoHyphenation,word.settings.flags.doNotHyphenateCaps,
      word.settings.values.hyphenationZone,word.settings.values.consecutiveHyphenLimit],[true,false,156,2]);
    assert.deepEqual(word.noteNumbering.footnote,{format:'lowerRoman',start:4,restart:'eachPage'});
    assert.deepEqual(word.sections[0].noteNumbering.footnote,{restart:'eachSect'});
    const row = word.blocks.find(block => block.text==='Meter\tReading');
    assert.ok(row);
    const rowSelector = '.office-page [data-paragraph=' + JSON.stringify(row.id) + ']';
    const actual = await evaluate(`(() => {
      const paragraph = ${ui(rowSelector)};
      const marker = paragraph.querySelector('[data-word-tab]');
      const from = paragraph.getBoundingClientRect().left;
      const tab = marker.getBoundingClientRect();
      const paper = paragraph.closest('.office-page');
      const zoom = paper.getBoundingClientRect().width / paper.offsetWidth;
      return { hyphens: getComputedStyle(paragraph).hyphens, left:(tab.left-from)/zoom,
        right:(tab.right-from)/zoom, distance:JSON.parse(paragraph.dataset.wordTabLayout).distance };
    })()`);
    assert.equal(actual.distance,27);
    assert.equal(actual.hyphens,'auto');
    assert.ok(Math.abs(actual.right-Math.ceil((actual.left+.05)/36)*36)<1,JSON.stringify(actual));
  });
  passed('DOCX-P175','DOCX-P177','DOCX-P178');
}

export async function checkDocxEmbeddedFlow(context) {
  const { openOffice, reopenSavedOffice, saveDocument, activeDocument, host, evaluate, until, shot, passed, hit, click,
    waitForForm, project, savedChecklistSamples, toggleMax, ui } = context;
  const [name] = layoutFixtures;
  const lastPage = '.office-page[data-document-page="3"]';
  await openOffice(name, lastPage);
  await hit('measure the original Word paper', '.word-zoom-controls button[aria-label="原始大小"]');
  await until(() => evaluate('parseInt('+ui('.word-zoom-controls input[data-zoom]')+'?.value,10)===100'), 'Word uses the physical paper width');
  const fontMetrics = () => evaluate(`(() => {
    const paper = ${ui('.office-page')};
    const runs = Array.from(paper.querySelectorAll('.word-run')).filter(run => run.textContent.startsWith('iiiiiiii'));
    const canvas = document.createElement('canvas').getContext('2d');
    return { size: [paper.offsetWidth, paper.offsetHeight],
      faces: Array.from(document.fonts).filter(face => face.loaded && face.status === 'loaded' && face.family.includes('mokrew Word Font')).length,
      runs: runs.map(run => {
        const range = document.createRange();
        range.selectNodeContents(run);
        const style = getComputedStyle(run);
        canvas.font = style.fontSize + ' ' + style.fontFamily;
        return { family: style.fontFamily, size: parseFloat(style.fontSize), length: run.textContent.length,
          advance: canvas.measureText(run.textContent).width,
          lines: new Set(Array.from(range.getClientRects(), rect => Math.round(rect.top))).size };
      }) };
  })()`);
  const font = await fontMetrics();
  assert.deepEqual(font.size, [504, 600]);
  assert.equal(font.faces, 4);
  assert.ok(Math.abs(font.runs[0].size - 18) < .01, JSON.stringify(font));
  assert.match(font.runs[0].family, /mokrew Word Font/u);
  assert.ok(Math.abs(font.runs[0].advance - (font.runs[0].size * .6 * font.runs[0].length)) < 2);
  assert.deepEqual(font.runs.map(run => run.lines), [2, 1]);
  const paragraph = label => `(Array.from(document.querySelectorAll('.office-page p')).find(node => node.textContent.startsWith(${JSON.stringify(label)})))`;
  const onPage = label => evaluate(paragraph(label) + '?.closest(".office-page")?.dataset.documentPage');
  const select = async label => {
    await until(() => evaluate(`(() => {
      const p = ${paragraph(label)};
      if (!p?.hasAttribute('data-inline-editable')) return false;
      p.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
      return p.classList.contains('office-active-object');
    })()`), 'select the editable Word paragraph ' + label);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  };
  assert.equal(await onPage('BAY CHECK 16'), '2');
  for (const suffix of ['A', 'B', 'C']) assert.equal(await onPage('HANDOFF CHAIN ' + suffix), '3');
  const chain = async () => (await currentWord(host, activeDocument)).blocks.filter(block => block.text?.startsWith('HANDOFF CHAIN'));
  const authored = await chain();
  for (const flag of ['widowControl', 'keepWithNext', 'keepLines']) {
    assert.deepEqual(authored.map(block => block.paragraphFormat[flag]), [true, true, false]);
    assert.deepEqual(authored.map(block => block.directParagraphFormat[flag]), [undefined, undefined, false]);
  }
  const original = contents(project,name);
  await click('button.document-mode[aria-label="编辑"]');
  await hit('native Word layout ribbon', '[role=tab][data-office-tab=layout]');
  await select('HANDOFF CHAIN A');
  await hit('disable the first paragraph’s keep-with-next flag', 'button[aria-label="与下段同页"][aria-pressed=true]:not(:disabled)');
  await until(async () => await onPage('HANDOFF CHAIN A') === '2' && await onPage('HANDOFF CHAIN B') === '3', 'turning off the native flag reflows the paragraph independently');
  await hit('native paragraph controls', '[role=tab][aria-label="开始"]');
  await select('HANDOFF CHAIN B');
  await hit('Word allows editing spacing on the selected paragraph', 'button[aria-label="缩进与段距"]:not(:disabled)');
  await evaluate(`(() => {
    const before = ${ui('.form-popover input[aria-label="段前（pt）"]')};
    const after = ${ui('.form-popover input[aria-label="段后（pt）"]')};
    before.value = '7.5'; after.value = '16.25'; before.form.requestSubmit();
  })()`);
  await waitForForm();
  await until(() => evaluate(`(() => { const p = ${paragraph('HANDOFF CHAIN B')};
    return p?.style.marginTop === '7.5pt' && p.style.marginBottom === '16.25pt' })()`), 'authored before and after spacing appears in the paper view');
  await saveDocument();
  const edited = contents(project,name);
  assert.match(xmlText(edited), /w:before="150"[^>]*w:after="325"|w:after="325"[^>]*w:before="150"/u);
  for (const path of Object.keys(original).filter(path => path.startsWith('word/fonts/'))) assert.deepEqual(edited[path], original[path]);
  await reopenSavedOffice(name, lastPage);
  await until(async () => (await fontMetrics()).faces === 4, 'reopened native package restores the four embedded font faces');
  const savedFont = await fontMetrics();
  assert.match(savedFont.runs[0].family,/mokrew Word Font/u);
  const measured = ({ size, faces, runs }) => ({ size, faces, runs: runs.map(({ size, length, advance, lines }) => [size,length,advance,lines]) });
  assert.deepEqual(measured(savedFont),measured(font));
  await until(async () => await onPage('HANDOFF CHAIN A') === '2' && await onPage('HANDOFF CHAIN B') === '3',
    'the saved keep-with-next override keeps the independently paginated paragraph on page two');
  const reopened = await chain();
  assert.deepEqual(reopened.map(block => block.paragraphFormat.keepWithNext), [false, true, false]);
  assert.deepEqual(reopened.map(block => block.directParagraphFormat.keepWithNext), [false, undefined, false]);
  const spacing = await evaluate(`(() => { const paragraph = ${paragraph('HANDOFF CHAIN B')};
    return [paragraph.style.marginTop, paragraph.style.marginBottom]; })()`);
  assert.deepEqual(spacing, ['7.5pt', '16.25pt']);
  copySample(project,name,savedChecklistSamples);
  passed('DOCX-P120', 'DOCX-P121', 'DOCX-P122', 'DOCX-R029', 'DOCX-R030', 'DOCX-R037', 'DOCX-E085', 'DOCX-E086');
  await shot('checklist-docx-embedded-font-and-paragraph-flow');
  await toggleMax(false);
}

export async function checkDocxCharacterFormat(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click, valueOf,
    waitForForm, project, savedChecklistSamples, toggleMax, ui } = context;
  const name = 'docx-16-character-formatting.docx';
  const paper = '.office-page[data-document-page="1"]';
  const paragraph = `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent === 'START  alpha gauge omega  END'))`;
  const editRange = async () => {
    await click('button.document-mode[aria-label="编辑"]');
    await hit('Word character formatting controls', '[role=tab][aria-label="开始"]');
    await until(() => evaluate(`(() => {
    const p = ${paragraph};
    if (!p) return false;
    const point = (offset, end = false) => {
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (offset < node.length || end && offset === node.length) return [node, offset];
        offset -= node.length;
      }
      throw new Error('The selected character range is outside the test paragraph');
    };
    const range = document.createRange();
    range.setStart(...point(7));
    range.setEnd(...point(24,true));
    const selection = window.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
    p.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
    return selection.toString() === 'alpha gauge omega' && p.classList.contains('office-active-object');
    })()`), 'select a real partial range across the styled and linked runs');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  };
  await openOffice(name, paper);
  await editRange();
  const fontFamily = 'input[aria-label="字体"]';
  const fontSize = 'input[aria-label="字号"]';
  await until(() => evaluate(`${ui(fontFamily)}?.value === '混合' && ${ui(fontSize)}?.value === '混合'`), 'font controls report mixed native values');

  const expectRunStyle = (property, check) => until(() => evaluate(`(() => {
    const p = ${paragraph};
    const runs = Array.from(p?.querySelectorAll('.word-run') ?? []);
    if (runs.map(run => run.textContent).join('|') !== 'START  |alpha| gauge |omega|  END') return false;
    const appearances = runs.map(run => getComputedStyle(run)[${JSON.stringify(property)}]);
    return appearances.slice(1,4).every(value => ${check}) && appearances.filter((_, index) => index === 0 || index === 4).every(value => !(${check}));
  })()`), 'selected Word characters render changed ' + property + ' while both adjacent labels retain their values');
  const menu = async (selector, label) => {
    await hit('open ' + selector, 'button[aria-label="' + selector + '"]:not(:disabled)');
    await hit('choose ' + label, '[role=menuitem][aria-label="' + label + '"]:not([aria-disabled=true])');
  };
  const form = async (label, values) => {
    await hit('open ' + label, 'button[aria-label="' + label + '"]:not(:disabled)');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      for (const [name, value] of Object.entries(${JSON.stringify(values)})) {
        form.querySelector('[aria-label="' + name + '"]').value = value;
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
  };

  await valueOf(fontFamily, 'Georgia');
  await expectRunStyle('fontFamily', 'value.includes("Georgia")');
  passed('DOCX-E067');
  await valueOf(fontSize, '24');
  await expectRunStyle('fontSize', 'value === "32px"');
  passed('DOCX-E068');
  const toggle = async (label, property, value) => {
    await hit('toggle ' + label, 'button[aria-label="' + label + '"]:not(:disabled)');
    await until(() => evaluate(`(() => {
      const runs = Array.from(${paragraph}?.querySelectorAll('.word-run') ?? []);
      return runs.length === 5 && runs.slice(1,4).every(run => getComputedStyle(run)[${JSON.stringify(property)}].includes(${JSON.stringify(value)}));
    })()`), 'all three chosen segments render ' + label);
  };
  // The first selected word ('alpha') is bold. The editor first clears the
  // mixed range, then applies bold to all three runs on the next click.
  await toggle('加粗', 'fontWeight', '400');
  await toggle('加粗', 'fontWeight', '700');
  passed('DOCX-E069');
  await toggle('斜体', 'fontStyle', 'italic');
  passed('DOCX-E070');
  await hit('open underline styles','button[aria-label="下划线样式"]:not(:disabled)');
  await hit('choose double underline','[role=menuitemradio][aria-label="双线"]:enabled');
  await expectRunStyle('textDecorationStyle', 'value === "double"');
  passed('DOCX-E071');
  await toggle('删除线', 'textDecorationLine', 'line-through');
  const decorated = () => evaluate(`(() => {
    const runs = Array.from(${paragraph}.querySelectorAll('.word-run'));
    return runs.slice(1, 4).every(run => getComputedStyle(run).textDecorationStyle === 'solid'
      && getComputedStyle(run.firstElementChild).textDecorationStyle === 'double');
  })()`);
  assert.ok(await decorated(), 'a solid strikethrough preserves the independent double underline');
  passed('DOCX-E072');
  await menu('文字效果', '上标');
  await expectRunStyle('verticalAlign', 'value === "super"');
  await saveDocument();
  assert.match(xmlText(contents(project,name)), /<w:vertAlign w:val="superscript"/u);
  copySample(project,name,savedChecklistSamples,'docx-16-superscript.docx');
  await reopenSavedOffice(name, paper);
  await expectRunStyle('verticalAlign', 'value === "super"');
  passed('DOCX-E073');
  await editRange();
  await menu('文字效果', '下标');
  try {
    await expectRunStyle('verticalAlign', 'value === "sub"');
  } catch (error) {
    const runs = await evaluate(`Array.from(${paragraph}.querySelectorAll('.word-run'),node=>[node.textContent,getComputedStyle(node).verticalAlign])`);
    throw new Error('Word subscript styling: ' + JSON.stringify(runs),{cause:error});
  }
  passed('DOCX-E074');
  await form('字符间距', { '字距（pt）': '-1.25' });
  await expectRunStyle('letterSpacing', 'Math.abs(parseFloat(value) + 5/3) < .02');
  passed('DOCX-E075');
  await hit('open the Word color palette', 'button[aria-label="字体颜色选项"]:not(:disabled)');
  await hit('set the custom hexadecimal Word color', '.word-font-palette input[aria-label="十六进制颜色"]');
  await valueOf('.word-font-palette input[aria-label="自定义字体颜色"]', '#136ba3');
  await expectRunStyle('color', 'value === "rgb(19, 107, 163)"');
  passed('DOCX-E076');
  await menu('文字高亮选项', '黄色');
  await expectRunStyle('backgroundColor', 'value === "rgb(255, 255, 0)"');
  passed('DOCX-E077');
  await form('字形填充', { '填充颜色': '#7246ba' });
  await expectRunStyle('webkitTextFillColor', 'value === "rgb(114, 70, 186)"');
  passed('DOCX-E078');
  await form('字形描边', { '描边颜色': '#172351', '描边宽度（pt）': '.75' });
  await expectRunStyle('webkitTextStrokeWidth', 'value === "1px"');
  passed('DOCX-E079');
  await hit('align the original paragraph in its paper area', 'button[aria-label="居中"]:not(:disabled)');
  await until(() => evaluate(`${paragraph}?.style.textAlign === 'center'`), 'center paragraph alignment renders after native edit');
  passed('DOCX-E080');
  await form('缩进与段距', { '特殊缩进': 'first', '特殊缩进（pt）': '19.5', '左缩进（pt）': '30', '右缩进（pt）': '15' });
  await until(() => evaluate(`(() => {
    const p = ${paragraph};
    return p?.style.textIndent === '19.5pt' && p.style.marginLeft === '30pt' && p.style.marginRight === '15pt';
  })()`), 'paper shows the native first-line, left and right indentation');
  await saveDocument();
  assert.match(xmlText(contents(project,name)), /<w:ind\b[^>]+w:firstLine="390"/u);
  copySample(project,name,savedChecklistSamples,'docx-16-first-line-indent.docx');
  await reopenSavedOffice(name, paper);
  assert.equal(await evaluate(`${paragraph}.style.textIndent`),'19.5pt');
  passed('DOCX-E081', 'DOCX-E083', 'DOCX-E084');
  await editRange();
  await form('缩进与段距', { '特殊缩进': 'hanging', '特殊缩进（pt）': '22' });
  await until(() => evaluate(`${paragraph}?.style.textIndent === '-22pt'`), 'hanging indentation replaces the first-line value');
  await saveDocument();
  const doc = xmlText(contents(project,name));
  assert.match(doc, /<w:ind\b[^>]+w:hanging="440"/u);
  assert.doesNotMatch(doc, /<w:ind\b[^>]+w:firstLine="390"/u);
  assert.match(doc, /<w:hyperlink w:anchor="CalibrationProcedure">[\s\S]*<w14:textOutline\b[\s\S]*<w14:textFill>/u);
  assert.match(doc, /<w:sz w:val="48"\/>[^]*?<w:vertAlign w:val="subscript"/u);
  await reopenSavedOffice(name, paper);
  for (const [property, value] of [
    ['fontSize', '24px'], ['verticalAlign', 'sub'], ['color', 'rgb(19, 107, 163)'],
    ['backgroundColor', 'rgb(255, 255, 0)'], ['webkitTextFillColor', 'rgb(114, 70, 186)'],
    ['webkitTextStrokeWidth', '1px'],
  ]) await expectRunStyle(property, 'value === ' + JSON.stringify(value));
  await expectRunStyle('fontFamily', 'value.includes("Georgia")');
  await expectRunStyle('letterSpacing', 'Math.abs(parseFloat(value) + 5/3) < .02');
  assert.ok(await decorated(), 'both text decorations persist on the selected runs after re-opening');
  assert.deepEqual(await evaluate(`(() => {
    const style = ${paragraph}.style;
    return [style.textAlign, style.textIndent, style.marginLeft, style.marginRight];
  })()`), ['center', '-22pt', '30pt', '15pt']);
  copySample(project,name,savedChecklistSamples);
  passed('DOCX-E082');
  await shot('checklist-docx-character-formatting');
  await toggleMax(false);
}

export async function checkDocxParagraphSurfaces(context) {
  const { openOffice, reopenSavedOffice, saveDocument, activeDocument, host, evaluate, until, shot, passed, hit, click,
    waitForForm, project, savedChecklistSamples, toggleMax, ui, call } = context;
  const name = 'docx-17-paragraph-surfaces-and-tabs.docx';
  const lastPage = '.office-page[data-document-page="2"]';
  await openOffice(name, lastPage);
  await hit('use the physical ruler scale', '.word-zoom-controls button[aria-label="原始大小"]');
  await until(() => evaluate('parseInt('+ui('.word-zoom-controls input[data-zoom]')+'?.value,10)===100'), 'the original paper is unscaled');
  const p = prefix => `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)})))`;
  const decimal = (prefix, position) => evaluate(`(() => {
    const paragraph = ${p(prefix)};
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    for (let part = walker.nextNode(); part; part = walker.nextNode()) {
      const sign = part.data.indexOf(',');
      if (sign < 0) continue;
      const range = document.createRange();
      range.setStart(part, sign); range.setEnd(part, sign + 1);
      const paper = paragraph.closest('.office-page');
      const zoom = paper.getBoundingClientRect().width / paper.offsetWidth;
      return Math.abs((range.getBoundingClientRect().left - paragraph.getBoundingClientRect().left) / zoom - ${position * 4 / 3}) < 2;
    }
    return false;
  })()`);
  await until(async () => await decimal('Intake A', 156.25) && await decimal('Reference B', 156.25), 'different-width numbers align at the native comma radix');
  assert.ok(await evaluate(`(() => {
    const paragraph = ${p('Intake A')};
    const bar = paragraph.querySelector('[data-word-tab-bar]');
    const marker = paragraph.querySelector('[data-word-tab]');
    return marker.dataset.wordTabLeader === 'dot' && marker.getBoundingClientRect().width > 60
      && Math.abs(bar.getBoundingClientRect().left - paragraph.getBoundingClientRect().left - 308*4/3) < 2;
  })()`), 'the native leading and bar rule have a visible rendered extent');
  passed('DOCX-R035');
  const between = '[data-word-border-edge="between"]';
  const top = '[data-word-border-edge="top"]';
  const ast = await currentWord(host,activeDocument);
  const sourceParagraph = (word, prefix) => word.blocks.find(block => block.text?.startsWith(prefix)).paragraphFormat;
  assert.deepEqual(sourceParagraph(ast,'Intake A').tabStops, [
    { position: 156.25, alignment: 'decimal', leader: 'dot' },
    { position: 284, alignment: 'right', leader: 'underscore' },
    { position: 308, alignment: 'bar', leader: 'none' },
  ]);
  assert.deepEqual(sourceParagraph(ast,'Observed pressure').shading, { pattern: 'thinDiagStripe', color: '#C5E4EA', fill: '#E8F7F9' });
  assert.deepEqual(sourceParagraph(ast,'Repeat the reading').shading, { pattern: 'clear', color: '#C5E4EA', fill: '#E8F7F9' });
  assert.ok(await evaluate(`Boolean(${p('Observed pressure')}.querySelector(${JSON.stringify(between)}))
    && !${p('Repeat the reading')}.querySelector(${JSON.stringify(top)})`), 'equal adjacent native borders share their authored between stroke');
  const select = async prefix => {
    const point = await until(() => evaluate(`(() => {
      const paragraph = ${p(prefix)};
      if (!paragraph) return false;
      paragraph.scrollIntoView({ block: 'center' });
      const text = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT).nextNode();
      if (!text?.length) return false;
      const first = new Range();
      first.setStart(text, 0);
      first.setEnd(text, 1);
      const box = first.getBoundingClientRect();
      return { x: box.left + box.width / 2, y: box.top + box.height / 2 };
    })()`), 'locate the visible Word paragraph ' + prefix);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
    await until(() => evaluate(`${p(prefix)}?.classList.contains('office-active-object')`), 'select Word paragraph ' + prefix);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  };
  const surface = async (label, values) => {
    await clickWordRibbon(context, 'button[aria-label="' + label + '"]:enabled');
    const form = '.form-popover form';
    for (const [name, value] of Object.entries(values)) {
      const selector = form + ' [aria-label="' + name + '"]';
      await until(() => evaluate('Boolean(' + ui(selector) + ')'), label + ' · ' + name);
      await context.valueOf(selector, value);
    }
    const submit = form + ' [type=submit]';
    await evaluate(ui(submit)+'.scrollIntoView({block:"nearest"})');
    await until(() => context.mousePoint(submit).catch(() => undefined), label + ' submit is visible above the backdrop');
    await context.mouseClick(submit);
    await waitForForm();
  };
  await click('button.document-mode[aria-label="编辑"]');
  await hit('open paragraph formatting ribbon', '[role=tab][aria-label="开始"]');
  await select('Editable row');
  await surface('制表位', { '制表位位置（pt）': '144', '制表位对齐': 'decimal', '前导符': 'middleDot' });
  await until(() => decimal('Editable row', 144), 'changing the native tab stop changes the actual type position');
  assert.ok(await evaluate(`${p('Editable row')}.querySelector('[data-word-tab]').dataset.wordTabLeader === 'middleDot'`));
  passed('DOCX-E089');
  await select('Observed pressure');
  await surface('段落边框', { '边框位置': 'top', '边框样式': 'double', '边框宽度（pt）': '2.25', '距正文（pt）': '1', '边框颜色': '#197351' });
  await until(() => evaluate(`(() => {
    const first = ${p('Observed pressure')};
    const second = ${p('Repeat the reading')};
    return first.querySelector(${JSON.stringify(top)})?.style.borderTopStyle === 'double'
      && Boolean(second.querySelector(${JSON.stringify(top)})) && !first.querySelector(${JSON.stringify(between)});
  })()`), 'editing one neighboring border breaks the group and paints both outer sides');
  passed('DOCX-E090');
  await select('Observed pressure');
  await surface('段落底纹', { '底纹图案': 'pct25', '底纹背景色': '#fcf2d5', '底纹图案色': '#226e5e' });
  await until(() => evaluate(`${p('Observed pressure')}?.style.backgroundColor === 'rgb(252, 242, 213)'
    && ${p('Observed pressure')}.style.backgroundImage.startsWith('radial-gradient(')`), 'the paper shows both authored shading colors and the chosen pattern');
  passed('DOCX-E091');
  await select('درجة الحرارة');
  const directions = () => evaluate(`(() => {
    const paragraph = ${p('درجة الحرارة')};
    const runs = Array.from(paragraph.querySelectorAll('.word-run'));
    return { dir: paragraph.dir, mark: runs.map(run => run.dir), x: runs.map(run => run.getBoundingClientRect().x), text: paragraph.textContent };
  })()`);
  const ltr = await directions();
  assert.equal(ltr.dir, 'ltr');
  assert.deepEqual(ltr.mark, ['rtl', '', 'rtl']);
  assert.ok(ltr.x[0] < ltr.x[2]);
  await hit('change paragraph to right to left', 'button[aria-label="从右向左"]:not(:disabled)');
  await until(async () => (await directions()).dir === 'rtl', 'right to left paragraph direction takes effect');
  const rtl = await directions();
  assert.equal(rtl.text, ltr.text);
  assert.ok(rtl.x[0] > rtl.x[2]);
  await saveDocument();
  await reopenSavedOffice(name,lastPage);
  const styled = await currentWord(host,activeDocument);
  assert.deepEqual(sourceParagraph(styled,'Intake A').tabStops,sourceParagraph(ast,'Intake A').tabStops);
  assert.deepEqual(sourceParagraph(styled,'Repeat the reading').shading,sourceParagraph(ast,'Repeat the reading').shading);
  assert.deepEqual(sourceParagraph(styled,'Repeat the reading').borders,sourceParagraph(ast,'Repeat the reading').borders);
  assert.deepEqual(sourceParagraph(styled,'Observed pressure').shading, { pattern: 'pct25', color: '#226E5E', fill: '#FCF2D5' });
  assert.deepEqual(sourceParagraph(styled,'Editable row').tabStops.map(({ alignment, leader }) => [alignment, leader]),
    [['decimal', 'middleDot'], ['right', 'underscore']]);
  await until(async () => await decimal('Editable row',144) && await decimal('Intake A',156.25) && await decimal('Reference B',156.25),
    'the saved Word preview paints the three native decimal tab anchors');
  assert.equal((await directions()).dir,'rtl');
  assert.equal(await evaluate(`${p('Observed pressure')}.querySelector(${JSON.stringify(top)}).style.borderTopStyle`),'double');
  assert.equal(await evaluate(`${p('Observed pressure')}.style.backgroundColor`),'rgb(252, 242, 213)');
  copySample(project,name,savedChecklistSamples,'docx-17-paragraph-appearance.docx');
  passed('DOCX-P116','DOCX-P117','DOCX-P124','DOCX-P125','DOCX-E093','DOCX-R033');
  await shot('checklist-docx-paragraph-surfaces-and-tabs');

  await click('button.document-mode[aria-label="编辑"]');
  await evaluate(`${p('Pressure gate')}.scrollIntoView({ block: 'center' })`);
  await select('Pressure gate');
  await hit('open column boundary controls', '[role=tab][data-office-tab=layout]');
  const columnOf = prefix => evaluate(`(() => {
    const col = ${p(prefix)}?.closest('.word-column');
    return col ? Array.from(col.parentElement.children).indexOf(col) : -1;
  })()`);
  assert.equal(await columnOf('Pressure gate'), 0);
  await hit('set column break before selected paragraph', 'button[aria-label="段前分栏"]:not(:disabled)');
  await until(async () => await columnOf('Pressure gate') === 1 && await columnOf('Column tail record') === 1, 'the break moves the selected native paragraph to the next column');
  await select('Pressure gate');
  const after = '.document-ribbon:not([hidden]) button[aria-label="段后分栏"]';
  try {
    await hit('set column break after selected paragraph', after + ':not(:disabled)');
  } catch (error) {
    const target = await evaluate(`(() => {
      const paragraph = ${p('Pressure gate')};
      const button = ${ui(after)};
      return { section: paragraph.closest('[data-word-section]')?.dataset.wordSection,
        page: paragraph.closest('.office-page').dataset.documentPage,
        active: document.querySelector('.office-active-object')?.textContent, disabled: button?.disabled };
    })()`);
    throw new Error('Word column control lost its target ' + JSON.stringify(target),{ cause: error });
  }
  await until(async () => await columnOf('Pressure gate') === 1 && await columnOf('Column tail record') === 2, 'the next paragraph moves across the trailing boundary');
  await select('Pressure gate');
  await hit('remove the first native boundary', 'button[aria-label="段前分栏"][aria-pressed=true]');
  await until(async () => await columnOf('Pressure gate') === 0 && await columnOf('Column tail record') === 1, 'the trailing edge stays after clearing the leading edge');
  await select('Pressure gate');
  await hit('restore the leading boundary', 'button[aria-label="段前分栏"][aria-pressed=false]');
  await until(async () => await columnOf('Column tail record') === 2, 'both authored column breaks take effect in the original paper');
  await saveDocument();
  const source = xmlText(contents(project,name));
  assert.equal([...source.matchAll(/<w:br w:type="column"/gu)].length, 2);
  assert.match(source, /<w:tab w:val="decimal" w:pos="2880" w:leader="middleDot"/u);
  assert.match(source, /<w:shd w:val="pct25" w:color="226E5E" w:fill="FCF2D5"/u);
  await reopenSavedOffice(name, lastPage);
  assert.equal(await columnOf('Pressure gate'),1);
  assert.equal(await columnOf('Column tail record'),2);
  copySample(project,name,savedChecklistSamples);
  passed('DOCX-E092');
  await evaluate(`${p('Pressure gate')}.scrollIntoView({ block: 'center' })`);
  await shot('checklist-docx-column-boundaries');
  await toggleMax(false);
}

export async function checkDocxParagraphPagination(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click, waitForForm,
    project, savedChecklistSamples, toggleMax, ui } = context;
  const name = 'docx-15-paragraph-pagination.docx';
  const pageNine = '.office-page[data-document-page="9"]';
  await openOffice(name, pageNine);
  await hit('show original Word paper dimensions', '.word-zoom-controls button[aria-label="原始大小"]');
  await until(() => evaluate('parseInt('+ui('.word-zoom-controls input[data-zoom]')+'?.value,10)===100'), 'paragraph pagination uses original paper dimensions');
  const paragraphs = label => `Array.from(document.querySelectorAll('.office-page p')).filter(p => p.textContent.includes(${JSON.stringify(label)}))`;
  const groups = label => evaluate(`${paragraphs(label)}.map(p => [Number(p.closest('.office-page').dataset.documentPage),
    Array.from(p.textContent.matchAll(new RegExp(${JSON.stringify(label + ' (?:LINE )?([0-9]+)')}, 'gu')), match => Number(match[1]))])`);
  await until(async () => JSON.stringify(await groups('ORPHAN DEFAULT')) === '[[3,[1,2,3,4]]]', 'default Word widow control keeps a line off the previous page');
  assert.deepEqual(await groups('ORPHAN DISABLED'), [[4, [1]], [5, [2, 3, 4]]]);
  assert.deepEqual(await groups('WIDOW TAIL'), [[6, [1, 2]], [7, [3, 4]]]);
  passed('DOCX-R036');
  assert.deepEqual(await groups('STAY TOGETHER'), [[9, [1, 2, 3, 4]]]);
  const oversized = await groups('OVERSIZE PARAGRAPH');
  assert.ok(oversized.length > 1);
  assert.deepEqual(oversized.flatMap(([, lines]) => lines), Array.from({ length: 30 }, (_, index) => index + 1));
  await click('button.document-mode[aria-label="编辑"]');
  await hit('open paragraph pagination controls', '[role=tab][data-office-tab=layout]');
  const { localDocxDriver } = await import('./check-docx-visual-desktop.mjs');
  const paper = localDocxDriver(context);
  const select = async (label, continuation = false) => {
    const target = await until(() => evaluate(`(() => {
      const node = ${paragraphs(label)}.find(p => !${continuation} || Number(p.dataset.wordFragmentStart) > 0);
      return node && { id: node.dataset.paragraph, start: Number(node.dataset.wordFragmentStart ?? 0) };
    })()`), 'locate the Word fragment for ' + label);
    const selector = '.document-body[data-word-paper-editor] p[data-paragraph=' + JSON.stringify(target.id) + ']'
      + (continuation ? '[data-word-fragment-start="' + target.start + '"]' : '');
    // A synthetic pointerup alone can leave the insertion point in the preceding paragraph.
    await paper.observe(selector);
    await paper.clickGlyph(selector, continuation ? 0 : 2);
    await until(async () => {
      const cursor = await paper.cursor();
      return cursor?.id === target.id && (!continuation || cursor.offset === target.start);
    }, 'place the native caret in ' + label);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    return target;
  };
  await select('STAY TOGETHER');
  await hit('disable Keep lines together on the selected paragraph', 'button[aria-label="段中不分页"][aria-pressed=true]');
  await until(async () => (await groups('STAY TOGETHER')).length === 2, 'native keep-lines changes are visible on two physical pages');
  assert.deepEqual((await groups('STAY TOGETHER')).map(([, lines]) => lines), [[1, 2], [3, 4]]);
  passed('DOCX-R038');
  await select('PAGE FLOW END');
  const setHeight = async (rule, points) => {
    await hit('open the authored paragraph line-height form', 'button[aria-label="设置行高"]:not(:disabled)');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      form.querySelector('select[aria-label="规则"]').value = ${JSON.stringify(rule)};
      form.querySelector('input[aria-label="行高（pt）"]').value = ${JSON.stringify(points)};
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  const height = () => evaluate(`${paragraphs('PAGE FLOW END')}[0]?.getBoundingClientRect().height`);
  await setHeight('exact', '22.5');
  await until(() => evaluate(`(() => {
    const paragraph = ${paragraphs('PAGE FLOW END')}[0];
    return getComputedStyle(paragraph).lineHeight === '30px' && Math.abs(paragraph.getBoundingClientRect().height - 60) < 1;
  })()`), 'both lines of 22.5-point fixed spacing stay 30 CSS pixels even with taller characters');
  const fixedHeight = await height();
  await saveDocument();
  const savedXml = () => xmlText(contents(project,name));
  assert.match(savedXml(), /<w:spacing[^>]*w:line="450"[^>]*w:lineRule="exact"/u);
  copySample(project,name,savedChecklistSamples,'docx-15-exact-line-height.docx');
  await reopenSavedOffice(name, pageNine);
  assert.ok(Math.abs(await height()-fixedHeight)<1);
  assert.deepEqual(await groups('ORPHAN DEFAULT'), [[3, [1, 2, 3, 4]]]);
  assert.deepEqual(await groups('ORPHAN DISABLED'), [[4, [1]], [5, [2, 3, 4]]]);
  assert.deepEqual(await groups('WIDOW TAIL'), [[6, [1, 2]], [7, [3, 4]]]);
  assert.deepEqual((await groups('STAY TOGETHER')).map(([, lines]) => lines), [[1, 2], [3, 4]]);
  passed('DOCX-E087');
  await click('button.document-mode[aria-label="编辑"]');
  await hit('show the saved paragraph pagination controls', '[role=tab][data-office-tab=layout]');
  await select('PAGE FLOW END');
  await setHeight('atLeast', '14.25');
  await until(async () => await height() > fixedHeight, 'minimum spacing grows to fit the original 30-point text');
  const { id, start } = await select('Measurement-', true);
  assert.ok(start > 0, 'automatic line wrapping creates a continuation in a later page');
  const paragraphText = word => word.blocks.find(block => block.id === id)?.text;
  const source = paragraphText(await paper.word());
  assert.match(source, /Measurement-001[\s\S]+Measurement-060/u);
  const changed = source.slice(0, start) + 'Verified ' + source.slice(start);
  await paper.typing('Verified ');
  await until(async () => paragraphText(await paper.word()) === changed, 'continuation edits the original AST paragraph at the fragment start');
  await paper.roundtrip(word => paragraphText(word) === source, word => paragraphText(word) === changed);
  await until(() => evaluate(`${paragraphs('Measurement-')}.some(p => p.textContent.includes('Verified'))`), 'changing a continuation reflows the same source paragraph');
  await saveDocument();
  assert.match(savedXml(), /<w:spacing[^>]*w:line="285"[^>]*w:lineRule="atLeast"/u);
  assert.match(savedXml(), /Measurement-001[\s\S]+Verified [\s\S]+Measurement-060/u);
  await reopenSavedOffice(name, pageNine);
  assert.equal(paragraphText(await paper.word()), changed);
  assert.ok(await height() > fixedHeight);
  assert.ok(await evaluate(`${paragraphs('Measurement-')}.some(p => p.textContent.includes('Verified'))`));
  copySample(project,name,savedChecklistSamples);
  passed('DOCX-E088');
  await shot('checklist-docx-paragraph-pagination');
  await toggleMax(false);
}

export async function checkDocxSectionPaper(context) {
  const { openOffice, reopenSavedOffice, saveDocument, activeDocument, host, evaluate, until, shot, passed, hit, click,
    valueOf, waitForForm, project, savedChecklistSamples, toggleMax, ui } = context;
  const wordPaper = 'docx-09-section-paper-settings.docx';
  const paper = '.office-page[data-section="word:section:1"]';
  await openOffice(wordPaper, paper);
  const initial = await currentWord(host,activeDocument);
  assert.equal(initial.settings.flags.mirrorMargins,true);
  const firstPaper = '.office-page[data-section="word:section:0"][data-document-page="1"]';
  await until(() => evaluate(ui(firstPaper) + '?.dataset.gutterSide === "left"'), 'odd Word page places the gutter on the binding edge');
  assert.ok(Math.abs(await evaluate('parseFloat(' + ui(firstPaper) + '.style.getPropertyValue("--page-left"))') - (47 + 18) * 4 / 3) < .001);
  const secondPaper = '.office-page[data-section="word:section:1"][data-document-page="2"]';
  assert.equal(await evaluate(ui(secondPaper) + '?.dataset.gutterSide'), 'left');
  assert.ok(Math.abs(await evaluate('parseFloat(' + ui(secondPaper) + '.style.getPropertyValue("--page-left"))') - (46 + 24) * 4 / 3) < .001);
  await valueOf('.document-reading-controls input[type=number]', '2');
  await click('button.document-mode[aria-label="编辑"]');
  await hit('Word paper layout tab', '[role=tab][data-office-tab=layout]');
  await clickWordRibbon(context, 'button[aria-label="装订线"]');
  const wordGutter = '.form-popover input[aria-label="装订线宽度（pt）"]';
  assert.equal(await evaluate(ui(wordGutter) + '.value'), '24');
  await evaluate(`(() => { const input = ${ui(wordGutter)}; input.value = '36'; input.form.requestSubmit(); })()`);
  await until(() => evaluate(`Math.abs(parseFloat(${ui(secondPaper)}?.style.getPropertyValue('--page-left')) - (46+36)*4/3) < .001`), 'gutter updates the current section on paper');
  await hit('give only section two portrait paper', 'button[aria-label="纵向纸张"]:not(:disabled)');
  const geometry = () => evaluate(`(() => {
    const style = ${ui(secondPaper)}.style;
    return [parseFloat(style.inlineSize), parseFloat(style.minBlockSize)];
  })()`);
  await until(async () => { const [width,height] = await geometry(); return width < height }, 'the selected native section changes its physical orientation');
  const line=secondPaper+' p[data-paragraph] .word-run';
  await evaluate(ui(line)+'.scrollIntoView({block:"center"})');
  await context.mouseClick(line);
  await hit('edit margins only in the selected native section', 'button[aria-label="页边距"]:not(:disabled)');
  await evaluate(`(() => {
    const edit = ${ui('.form-popover form')};
    for (const [side, width] of Object.entries({上: 66.5, 右: 52, 下: 60, 左: 66})) {
      edit.querySelector('[aria-label="' + side + '（pt）"]').value = String(width);
    }
    edit.requestSubmit();
  })()`);
  await waitForForm();
  const margins = () => evaluate(`(() => {
    const style = ${ui(secondPaper)}.style;
    return ['top','right','bottom','left'].map(side => parseFloat(style.getPropertyValue('--page-' + side)));
  })()`);
  const expected = [66.5,66,60,52+36].map(points => points * 4/3);
  const applied = values => values.every((n,i) => Math.abs(n-expected[i])<.001);
  try {
    await until(async () => applied(await margins()),'Word reflects the edited margins and gutter on the even paper');
  } catch (error) {
    const snapshot = await currentWord(host,activeDocument);
    throw new Error('Section margins in the paper and AST: ' + JSON.stringify({
      actual:await margins(),expected,layouts:snapshot.sections.map(section => [section.pageLayout.margins,section.pageLayout.gutter]),
    }),{cause:error});
  }
  await saveDocument();
  assert.match(xmlText(contents(project,wordPaper)), /w:gutter="720"/u);
  await reopenSavedOffice(wordPaper,paper);
  const reopened = await currentWord(host,activeDocument);
  assert.deepEqual(reopened.sections.filter((_,index) => index!==1).map(item => item.pageLayout),
    initial.sections.filter((_,index) => index!==1).map(item => item.pageLayout));
  const { pageLayout } = reopened.sections[1];
  assert.equal(pageLayout.width,612);
  assert.equal(pageLayout.height,792);
  assert.equal(pageLayout.orientation,'portrait');
  assert.equal(pageLayout.gutter,36);
  assert.deepEqual(pageLayout.margins,{ top:66.5,right:52,bottom:60,left:66 });
  assert.equal(reopened.settings.flags.mirrorMargins,true);
  assert.ok(applied(await margins()));
  await valueOf('.document-reading-controls input[type=number]','2');
  await shot('docx-09-portrait-mirror-margin-and-gutter');
  copySample(project,wordPaper,savedChecklistSamples);
  passed('DOCX-P174','DOCX-E125','DOCX-E126','DOCX-E127');
  await toggleMax(false);
}

export async function checkDocxExplicitBreaks(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click, project,
    savedChecklistSamples, toggleMax, ui } = context;
  const caretIn = async (needle, offset) => evaluate(`(async () => {
    const paragraph = [...document.querySelectorAll('.office-page p[data-paragraph]')].find(p => p.textContent === ${JSON.stringify(needle)});
    if (!paragraph) throw new Error('Missing body paragraph ' + ${JSON.stringify(needle)});
    const text = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    let offset = ${offset}, node;
    while (node = text.nextNode()) { if (offset <= node.length) break; offset -= node.length }
    const range = document.createRange();
    range.setStart(node, offset); range.collapse(true);
    getSelection().removeAllRanges(); getSelection().addRange(range);
    paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
    await new Promise(resolve => requestAnimationFrame(resolve));
  })()`);

  const splitWord = 'docx-11-section-caret.docx';
  await openOffice(splitWord, '.office-page');
  const order = () => evaluate(`(() => {
    const nodes = [...document.querySelectorAll('.office-page > p, .office-page .word-column > p')];
    const page = text => nodes.find(p => p.textContent.includes(text)).closest('.office-page').dataset.documentPage;
    return ['Earlier soft boundary stays', 'Text before the author break.', 'Explicit author break begins'].map(page);
  })()`);
  assert.deepEqual(await order(), ['2', '2', '3']);
  await click('button.document-mode[aria-label="编辑"]');
  await hit('Word layout for a break inside a formatted run', '[role=tab][data-office-tab=layout]');
  const caretText = 'Start check. Crossing gate crew logged evidence. Handoff checklist';
  await caretIn(caretText, caretText.indexOf('gate'));
  await clickWordRibbon(context, 'button[aria-label="分节符"]:not(:disabled)');
  await hit('add a continuous break at the live caret', '[role=menuitem][aria-label="连续"]');
  await until(() => evaluate(`(() => {
    const paragraphs = [...document.querySelectorAll('.office-page p[data-paragraph]')];
    const prefix = paragraphs.find(p => p.textContent === 'Start check. Crossing ');
    const suffix = paragraphs.find(p => p.textContent.startsWith('gate crew logged evidence.'));
    return Boolean(prefix && suffix && prefix.closest('.office-page') === suffix.closest('.office-page') && suffix.querySelector('a[href="https://example.org/handoff"]'));
  })()`), 'the caret splits the bold run without moving continuous text off the page');
  await saveDocument();
  const splitPart = xmlText(contents(project,splitWord));
  assert.match(splitPart, /<w:t xml:space="preserve">Crossing <\/w:t>/u);
  assert.match(splitPart, /<w:bookmarkStart\b[^>]+HandoffGate[\s\S]+<w:t>gate crew<\/w:t>[\s\S]+<w:bookmarkEnd\b/u);
  await reopenSavedOffice(splitWord,'.office-page[data-document-page="3"]');
  assert.deepEqual(await order(), ['2', '2', '3']);
  await shot('checklist-word-section-caret');
  copySample(project,splitWord,savedChecklistSamples);
  passed('DOCX-R047');
  await toggleMax(false);
}

export async function checkDocxLayout(context) {
  const cases = {
    embedded: checkDocxEmbeddedFlow,
    characters: checkDocxCharacterFormat,
    surfaces: checkDocxParagraphSurfaces,
    pagination: checkDocxParagraphPagination,
    paper: checkDocxSectionPaper,
    breaks: checkDocxExplicitBreaks,
    sources: checkDocxLayoutSources,
    footnotes: checkDocxFootnoteNumbering,
  };
  for (const name of process.env.MOKREW_DOCX_LAYOUT_CASES?.split(',') ?? Object.keys(cases)) {
    assert.ok(Object.hasOwn(cases,name),'unknown Word layout test ' + name);
    await cases[name](context);
  }
}
