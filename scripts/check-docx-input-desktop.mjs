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
import { readFileSync, copyFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const source = 'docx-46-cedar-well-input-clipboard.docx';
const styleSource = 'docx-46-cedar-well-clipboard-source.docx';
const tableSource = 'docx-21-valve-handover-table-layout.docx';
export const inputFixtures = [source, styleSource, tableSource];
const paper = index => '.document-body .office-page[data-document-page="' + index + '"]';
const paragraph = index => '.document-body p[data-paragraph="word:para:' + String(4600 + index).padStart(8, '0') + '"]';
const editing = '.document-ribbon:not([hidden])';
const editingInput = '.document-body .document-inline-input';
const q = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';
const mode = label => 'button.document-mode[aria-label="' + label + '"]';

export async function checkDocxInput({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click,
  resize, call, toggleMax, project, savedChecklistSamples, activeDocument, host }) {
  const observe = (selector, name = selector) => until(() => evaluate('Boolean(' + q(selector) + ')'), name);
  const textAt = selector => evaluate(q(selector) + '?.innerText');
  const waitText = (selector, expected) => until(() => evaluate(q(selector) + '?.innerText === ' + JSON.stringify(expected)), expected);
  async function key(key, modifiers = 0, text) {
    const codes = { ArrowRight: 39, ArrowLeft: 37, Backspace: 8, Delete: 46, Enter: 13, Escape: 27, F2: 113 };
    const code = key.length === 1 ? key.toUpperCase().charCodeAt(0) : codes[key];
    const physical = key.length === 1 ? 'Key' + key.toUpperCase() : key;
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key, code: physical, modifiers, windowsVirtualKeyCode: code, text });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, code: physical, modifiers, windowsVirtualKeyCode: code });
  }
  const select = (selector, start, end = start) => evaluate(`(() => {
    const node = ${q(selector)};
    const text = node.firstElementChild.firstChild;
    node.closest('[data-word-paper-editor]').focus({preventScroll:true});
    getSelection().setBaseAndExtent(text,${start},text,${end});
    node.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0}));
  })()`);
  const start = async (selector, index) => {
    await select(selector, index);
    await until(()=>evaluate(q(selector)+'.contains(getSelection().focusNode) && '+q(selector)+'.isContentEditable'),'live paper caret');
  };

  await resize(1536,960);
  await openOffice(source, paper(2));
  await click(mode('编辑'));
  await observe(editing);
  // The initial read-only paper can be replaced once embedded fonts settle.
  // Take real drag coordinates from the editable paper on a stable frame.
  await evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
  await start(paragraph(2),0);
  const mac = await evaluate('navigator.platform.startsWith("Mac")');
  await key('ArrowRight',mac ? 1 : 2);
  const position = await evaluate(`(()=>{
    const span=new Range(),selection=getSelection();
    span.selectNodeContents(${q(paragraph(2))});
    span.setEnd(selection.focusNode,selection.focusOffset);
    return span.toString().length;
  })()`);
  assert.ok(position === 5 || position === 6, 'word navigation reaches the adjacent native word boundary');
  await key('Escape');

  const before = paragraph(12), after = paragraph(13);
  const startPoint = (selector, offset) => evaluate(`(() => {
    const node = ${q(selector)}.firstElementChild.firstChild;
    const range = document.createRange(); range.setStart(node,${offset}); range.collapse(true);
    const rect = range.getBoundingClientRect();
    return {x:rect.left,y:rect.top+rect.height/2};
  })()`);
  const selectOnPaper = async (selector, start, end = start) => {
    await evaluate(q(selector) + '.scrollIntoView({block:"center"})');
    const from = await startPoint(selector, start);
    const to = await startPoint(selector, end);
    await call('Input.dispatchMouseEvent',{type:'mousePressed', ...from, button:'left', buttons:1, clickCount:1});
    if (start !== end) await call('Input.dispatchMouseEvent',{type:'mouseMoved', ...to, button:'left', buttons:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased', ...to, button:'left', clickCount:1});
    assert.equal(await evaluate('document.activeElement.matches(".document-body[data-word-paper-editor]")'), true);
  };
  const history = async (command, verify) => {
    await hit(command, editing + ' button[aria-label=' + JSON.stringify(command) + ']:not(:disabled)');
    await verify();
  };
  const from = await startPoint(before, 6);
  const to = await startPoint(after, 10);
  assert.ok(to.y < 950 && to.y > from.y);
  const drag = async (origin, destination) => {
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...origin, button:'left', buttons:1, clickCount:1 });
    for (let step=1;step<=9;step++) await call('Input.dispatchMouseEvent', {type:'mouseMoved', x:origin.x+(destination.x-origin.x)*step/9,
      y:origin.y+(destination.y-origin.y)*step/9, button:'left', buttons:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased', ...destination, button:'left', clickCount:1});
  };
  const selectedOnPaper = () => evaluate(`(() => {
    const selected=getSelection();
    const range=selected.getRangeAt(0);
    const forward=selected.anchorNode===range.startContainer && selected.anchorOffset===range.startOffset;
    return [selected.anchorNode.parentElement.closest('[data-document-page]').dataset.documentPage,
      selected.focusNode.parentElement.closest('[data-document-page]').dataset.documentPage,
      selected.toString(), forward ? 'forward' : 'backward', selected.anchorOffset, selected.focusOffset];
  })()`);
  await drag(from, to);
  const dragged = await selectedOnPaper();
  assert.deepEqual(dragged.slice(0,2), ['1','2']);
  assert.match(dragged[2], /before the paper boundary\.\s+First note/u);
  assert.equal(dragged[3], 'forward');
  await drag(to, to);
  await drag(to, from);
  const backward = await selectedOnPaper();
  assert.deepEqual(backward.slice(0,4), ['2', '1', dragged[2], 'backward']);
  await shot('docx-input-cross-page-backward-selection');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'paper-cross-page-mouse-selection.json'),
    JSON.stringify({ fixture: source, from, to, dragged, backward }, null, 2) + '\n');
  await key('ArrowRight', 8);
  const shortened = await selectedOnPaper();
  assert.deepEqual(shortened.slice(0,2), ['2', '1']);
  assert.equal(shortened[4], backward[4]);
  assert.equal(shortened[5], backward[5] + 1);
  await key('ArrowLeft', 8);
  assert.deepEqual(await selectedOnPaper(), backward);
  const shift = async (destination, context = 0) => {
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...destination, button:'left', buttons:1, clickCount:1, modifiers: context });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...destination, button:'left', clickCount:1, modifiers: context });
  };
  await shift(from);
  await shift(to, 8);
  const shiftClick = await selectedOnPaper();
  assert.deepEqual(shiftClick, dragged);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'paper-cross-page-selection.json'),
    JSON.stringify({ fixture: source, from, to, dragged, backward, shortened, shiftClick }, null, 2) + '\n');
  passed('DOCX-E044', 'DOCX-017-reverse-mouse-selection', 'DOCX-019-shift-click-and-keys-agree');

  const left = await textAt(before), right = await textAt(after);
  const rangeStart = 6, rangeEnd = 10;
  const positionAfterJoin = () => evaluate(`(() => {
    const selection = getSelection(), paragraph = ${q(before)};
    if (!selection.isCollapsed || !paragraph?.contains(selection.focusNode)) return;
    const prefix = new Range();
    prefix.selectNodeContents(paragraph);
    prefix.setEnd(selection.focusNode, selection.focusOffset);
    return prefix.toString().length;
  })()`);
  const clipboardModifier = mac ? 4 : 2;
  const journal = [];
  const id = await activeDocument();
  const status = () => host.runtime.dispatch('document.status', { id });
  const crossPageChange = async (label, added, perform, retained = false) => {
    await evaluate(q(before) + '.scrollIntoView({block:"center"})');
    const first = await startPoint(before, rangeStart);
    const last = await startPoint(after, rangeEnd);
    await shift(first);
    await shift(last, 8);
    const range = await selectedOnPaper();
    assert.deepEqual(range.slice(0, 4), dragged.slice(0, 4));
    const initial = (await status()).cursor;
    const expected = left.slice(0, rangeStart) + added + right.slice(rangeEnd);
    const verify = async () => {
      await waitText(before, expected);
      await until(() => evaluate('!' + q(after)), 'the two selected paragraphs are joined once');
      assert.equal((await status()).cursor, initial + 1);
      await until(async () => await positionAfterJoin() === rangeStart + added.length, 'the paper caret is at the joined seam');
    };
    const original = async () => {
      await waitText(before, left);
      await waitText(after, right);
      assert.equal((await status()).cursor, initial);
    };
    await perform();
    await verify();
    await shot('docx-cross-page-replace-' + label);
    await history('撤销', original);
    await history('重做', verify);
    if (!retained) await history('撤销', original);
    journal.push({ label, range, added, expected, caret: rangeStart + added.length, initial, retained });
    return expected;
  };
  await crossPageChange('backspace', '', () => key('Backspace'));
  await crossPageChange('delete', '', () => key('Delete'));
  await crossPageChange('typed', 'NOTE ', () => call('Input.insertText', { text: 'NOTE ' }));
  const pastedAcrossPages = await crossPageChange('paste', 'PASTED ', async () => {
    await evaluate('navigator.clipboard.writeText("PASTED ")');
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'v', code: 'KeyV', windowsVirtualKeyCode: 86,
      modifiers: clipboardModifier, commands: ['paste'] });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'v', code: 'KeyV', windowsVirtualKeyCode: 86,
      modifiers: clipboardModifier });
  }, true);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'paper-cross-page-replacement.json'),
    JSON.stringify({ fixture: source, left, right, journal }, null, 2) + '\n');
  await saveDocument();
  await reopenSavedOffice(source, before);
  assert.equal(await textAt(before), pastedAcrossPages);
  assert.equal(await textAt(after), undefined);
  if (await evaluate('Boolean(' + q(mode('编辑')) + ')')) await hit('resume the saved document in editing', mode('编辑'));
  await observe(editing);

  await selectOnPaper(paragraph(2),6,11);
  assert.equal(await evaluate('getSelection().toString()'), 'bravo');
  await key('Z',0,'Z');
  await waitText(paragraph(2),'Alpha Z charlie delta');
  await history('撤销', () => waitText(paragraph(2),'Alpha bravo charlie delta'));
  await history('重做', () => waitText(paragraph(2),'Alpha Z charlie delta'));

  await selectOnPaper(paragraph(3),12);
  await evaluate(`(() => {
    window.docxInputTrace = [];
    const paper = document.querySelector('.document-body');
    for (const name of ['keydown', 'beforeinput']) paper.addEventListener(name, event => {
      const selection = getSelection();
      docxInputTrace.push([name, event.key, event.inputType, selection.focusNode?.textContent, selection.focusOffset]);
    }, true);
  })()`);
  await key('Enter',0,'\r');
  const splitSelection = `(() => {
    const selection = getSelection();
    const owner = selection.focusNode?.parentElement?.closest('p[data-paragraph]');
    return { offset: selection.focusOffset, text: owner?.innerText, id: owner?.dataset.paragraph, collapsed: selection.isCollapsed };
  })()`;
  let secondId;
  try {
    secondId = await until(async () => {
      const point = await evaluate(splitSelection);
      return point.collapsed && point.offset === 0 && point.text === 'keep the bold witness' && point.id;
    }, 'split places the caret at the start of the new paragraph');
  } catch (error) {
    console.error(await evaluate(`({ events: window.docxInputTrace, selection: ${splitSelection},
      paragraph: ${q(paragraph(3))}?.outerHTML, next: ${q(paragraph(3))}?.nextElementSibling?.outerHTML,
      notice: document.querySelector('#notice')?.innerText })`));
    throw error;
  }
  const second = '.document-body p[data-paragraph="' + secondId + '"]';
  assert.equal(await textAt(paragraph(3)), 'Break here: ');
  assert.equal(await evaluate(q(second) + '.firstElementChild.style.fontWeight'), 'bold');
  await history('撤销', () => waitText(paragraph(3),'Break here: keep the bold witness'));
  await history('重做', () => waitText(second,'keep the bold witness'));

  await selectOnPaper(paragraph(4),4);
  await key('Enter',8,'\r');
  await observe(paragraph(4) + ' [data-word-soft-break]', 'soft Word break survives the native edit');
  await history('撤销', () => waitText(paragraph(4),'Soft break witness'));
  await history('重做', () => observe(paragraph(4) + ' [data-word-soft-break]'));

  await selectOnPaper(paragraph(6),0);
  await key('Backspace');
  await waitText(paragraph(5), 'Upper transferLower transfer');
  const caret = await evaluate(`(() => {
    const p = ${q(paragraph(5))}; const selection = getSelection(); const range = new Range();
    range.selectNodeContents(p); range.setEnd(selection.focusNode, selection.focusOffset);
    return range.toString().length;
  })()`);
  assert.equal(caret, 'Upper transfer'.length);
  await history('撤销', () => waitText(paragraph(6),'Lower transfer'));
  await history('重做', () => waitText(paragraph(5),'Upper transferLower transfer'));
  await history('撤销', () => waitText(paragraph(6),'Lower transfer'));
  await selectOnPaper(paragraph(5), 'Upper transfer'.length);
  await key('Delete');
  await waitText(paragraph(5), 'Upper transferLower transfer');
  assert.equal(await evaluate(`(() => {
    const range = new Range();
    const selection = getSelection();
    range.selectNodeContents(${q(paragraph(5))});
    range.setEnd(selection.focusNode, selection.focusOffset);
    return range.toString().length;
  })()`), caret);
  await history('撤销', () => waitText(paragraph(6),'Lower transfer'));
  await history('重做', () => waitText(paragraph(5),'Upper transferLower transfer'));
  assert.equal(await evaluate('Boolean(' + q(editingInput) + ')'), false);

  const ribbonButton = label => editing + ' button[aria-label="' + label + '"]';
  const tunePaste = async label => {
    await hit('Word clipboard paste options', ribbonButton('粘贴选项') + ':not(:disabled)');
    await hit(label, '[role=menuitem][aria-label="' + label + '"]');
  };
  const clip = (plain, html) => evaluate(`navigator.clipboard.write([new ClipboardItem({
    'text/plain':new Blob([${JSON.stringify(plain)}],{type:'text/plain'}),
    'text/html':new Blob([${JSON.stringify(html)}],{type:'text/html'})
  })]).then(()=>true)`);

  await selectOnPaper(paragraph(7),8,21);
  assert.equal(await evaluate('getSelection().toString()'), 'obsolete tag ');
  await hit('cut selected Word text', ribbonButton('剪切') + ':not(:disabled)');
  await waitText(paragraph(7), 'Discard from the log');
  assert.equal(await evaluate('navigator.clipboard.readText()'), 'obsolete tag ');

  const style = 'font-family: Georgia; font-size: 18pt; color: #8B1266';
  await clip('Formatted source ', '<span style="' + style + '"><b>Formatted source </b></span>');
  await selectOnPaper(paragraph(8),0);
  await tunePaste('保留源格式');
  await waitText(paragraph(8),'Formatted source Source style insertion anchor.');
  const sourceRun = paragraph(8) + ' span:first-child';
  assert.equal(await evaluate(q(sourceRun) + '.style.fontWeight'),'bold');
  assert.equal(await evaluate(q(sourceRun) + '.style.color'),'rgb(139, 18, 102)');
  assert.equal(await evaluate(q(sourceRun) + '.style.getPropertyValue("--run-size")'),'18pt');

  await clip('Match destination ', '<span style="' + style + '"><i>Match destination </i></span>');
  await selectOnPaper(paragraph(9),0);
  await tunePaste('匹配目标格式');
  await waitText(paragraph(9),'Match destination Destination style insertion anchor.');
  const destinationRun = paragraph(9) + ' span:first-child';
  assert.equal(await evaluate(q(destinationRun) + '.style.color'),'rgb(35, 68, 31)');
  assert.equal(await evaluate(q(destinationRun) + '.style.getPropertyValue("--run-size")'),'15pt');
  assert.equal(await evaluate(q(destinationRun) + '.style.fontStyle'),'italic');

  await clip('Paste text ', '<b style="' + style + '">Paste text </b>');
  await selectOnPaper(paragraph(10),0);
  await tunePaste('仅保留文本');
  await waitText(paragraph(10),'Paste text Plain text insertion anchor.');
  const plainRun = paragraph(10) + ' span:first-child';
  assert.notEqual(await evaluate(q(plainRun) + '.style.fontWeight'),'bold');
  assert.notEqual(await evaluate(q(plainRun) + '.style.color'),'rgb(139, 18, 102)');

  await evaluate(`(async () => {
    const icon=document.createElement('canvas');
    icon.width=68; icon.height=40;
    const paint=icon.getContext('2d');
    paint.fillStyle='#277147'; paint.fillRect(0,0,68,40);
    paint.fillStyle='#e3c784'; paint.fillRect(20,9,28,22);
    const image=await new Promise(resolve=>icon.toBlob(resolve,'image/png'));
    await navigator.clipboard.write([new ClipboardItem({'image/png':image})]);
  })()`);
  await selectOnPaper(paragraph(11),6);
  await tunePaste('保留源格式');
  await until(() => evaluate(q(paragraph(11) + ' img[src]') + '?.naturalWidth > 0'), 'pasted PNG is painted on the actual Word page');

  await toggleMax(false);
  await openOffice(styleSource,paper(1));
  if (await evaluate('Boolean(' + q(mode('编辑')) + ')')) await click(mode('编辑'));
  await observe(editing);
  await selectOnPaper(paragraph(21),0);
  for (let char = 0; char < 'Cross-document label'.length; char++) await key('ArrowRight',8);
  assert.equal(await evaluate('getSelection().toString()'), 'Cross-document label');
  const copyModifiers = mac ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'c', code: 'KeyC', windowsVirtualKeyCode: 67,
    modifiers: copyModifiers, commands: ['copy'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'c', code: 'KeyC', windowsVirtualKeyCode: 67,
    modifiers: copyModifiers });
  const copiedMarkup = await evaluate(`(async () => {
    const items = await navigator.clipboard.read();
    const html = items.find(item => item.types.includes('text/html'));
    return html && (await html.getType('text/html')).text();
  })()`);
  assert.match(copiedMarkup, /data-echo-word-style/u);
  await toggleMax(false);
  await openOffice(source,before);
  await observe(editing);
  await selectOnPaper(paragraph(8),0);
  await tunePaste('保留源格式');
  const namedRun = paragraph(8) + ' span[data-echo-word-style]';
  try {
    await until(() => evaluate(q(namedRun) + '?.textContent === "Cross-document label"'), 'pasted native named style retains a real run binding');
  } catch (error) {
    console.error({ copiedMarkup, paper: await evaluate(q(paragraph(8)) + '?.outerHTML'),
      notice: await evaluate('document.querySelector("#notice")?.innerText') });
    throw error;
  }
  assert.match(await evaluate(q(paragraph(8) + ' span[data-echo-word-style]') + '.dataset.echoWordStyle'), /Intake Label \(2\)/u);
  await shot('docx-46-input-ast');

  await saveDocument();
  await reopenSavedOffice(source, before);
  assert.equal(await textAt(paragraph(2)), 'Alpha Z charlie delta');
  assert.equal(await textAt(second), 'keep the bold witness');
  assert.equal(await textAt(paragraph(5)), 'Upper transferLower transfer');
  assert.equal(await textAt(paragraph(7)), 'Discard from the log');
  await observe(paragraph(4) + ' [data-word-soft-break]', 'soft Word break renders after the saved file reopens');
  const reopenedRun = (selector, prefix) => evaluate(`(() => {
    const run = [...${q(selector)}.querySelectorAll('span')].find(node => node.textContent.startsWith(${JSON.stringify(prefix)}));
    return run && {
      color: run.style.color,
      bold: run.style.fontWeight,
      italic: run.style.fontStyle,
      size: run.style.getPropertyValue('--run-size'),
    };
  })()`);
  const formatted = await reopenedRun(paragraph(8), 'Formatted source');
  assert.equal(formatted.color, 'rgb(139, 18, 102)');
  assert.equal(formatted.bold, 'bold');
  const destination = await reopenedRun(paragraph(9), 'Match destination');
  assert.equal(destination.color, 'rgb(35, 68, 31)');
  assert.equal(destination.italic, 'italic');
  assert.equal(destination.size, '15pt');
  const plain = await reopenedRun(paragraph(10), 'Paste text');
  assert.notEqual(plain.bold, 'bold');
  assert.notEqual(plain.color, 'rgb(139, 18, 102)');
  const archive = unzipSync(readFileSync(join(project, source)));
  const xml = Buffer.from(archive['word/document.xml']).toString();
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples, 'split-result.json'), JSON.stringify({
      secondId, paragraphs: [...xml.matchAll(/<w:p(?=[\s>])[^>]*>/gu)].map(match => match[0]),
    }, null, 2));
    copyFileSync(join(project, source), join(savedChecklistSamples, 'docx-input-saved.docx'));
  }
  const wordParagraph = id => [...xml.matchAll(/<w:p(?=[\s>])[^>]*>[\s\S]*?<\/w:p>/gu)].map(match=>match[0]).find(tag=>tag.startsWith('<w:p w14:paraId="'+id+'"'));
  assert.match(wordParagraph(secondId.split(':').at(-1)),/<w:b\b[\s\S]*<w:color w:val="963551"/u);
  assert.match(wordParagraph('00004604'),/<w:br\s*\/>/u);
  assert.match(wordParagraph('00004605'),/<w:i\b[\s\S]*<w:b\b/u);
  assert.equal(wordParagraph('00004606'), undefined);
  assert.doesNotMatch(wordParagraph('00004607'),/obsolete tag/u);
  assert.match(wordParagraph('00004608'),/<w:rStyle w:val="IntakeLabel2"[\s\S]*Cross-document label/u);
  assert.match(wordParagraph('00004608'),/w:val="8B1266"[\s\S]*Formatted source/u);
  assert.match(wordParagraph('00004609'),/w:val="23441F"[\s\S]*Match destination/u);
  assert.doesNotMatch(wordParagraph('00004610'),/8B1266/u);
  assert.match(wordParagraph('00004611'),/<w:drawing[\s>][\s\S]*r:embed="rId\d+"/u);
  assert.match(wordParagraph('00004612'), /PASTED/u);
  assert.equal(wordParagraph('00004613'), undefined);
  const nativeStyles = Buffer.from(archive['word/styles.xml']).toString();
  assert.match(nativeStyles,/w:styleId="IntakeLabel"[^>]*>[\s\S]*?w:val="316551"/u);
  assert.match(nativeStyles,/w:styleId="IntakeLabel2"[^>]*>[\s\S]*?w:val="Intake Label \(2\)"[\s\S]*?w:val="873D74"/u);
  assert.ok(Object.entries(archive).some(([name,value])=>name.startsWith('word/media/') && value[0]===137 && value[1]===80));
  assert.match(Buffer.from(archive['word/_rels/document.xml.rels']).toString(),/relationships\/image" Target="media\//u);
  await until(() => evaluate(q(paragraph(11) + ' img[src]') + '?.naturalWidth === 68'), 'pasted PNG displays again from saved bytes');

  await shot('docx-46-input-reopened');
  await toggleMax(false);
  await openOffice(tableSource, 'table[data-word-table]');
  if (await evaluate('Boolean(' + q(mode('编辑')) + ')')) await hit('enter the same table document in editing', mode('编辑'));
  await observe(editing);
  const table = await evaluate(`(() => {
    const node = [...document.querySelectorAll('table[data-word-table]')].find(node => node.textContent.includes('Primary seal check'));
    const page = node.closest('.office-page');
    const cell = node.querySelector('td p[data-paragraph], th p[data-paragraph]');
    const body = [...page.querySelectorAll('p[data-paragraph]')].find(line => line.textContent.startsWith('The grid records task priority'));
    body.scrollIntoView({ block: 'center' });
    return { table: node.dataset.wordTable, body: body.dataset.paragraph, cell: cell.dataset.paragraph };
  })()`);
  const selector = id => '.document-body p[data-paragraph=' + JSON.stringify(id) + ']';
  const tableBefore = await host.runtime.dispatch('document.status', { id: await activeDocument() });
  const tableBytes = readFileSync(join(project, tableSource));
  await shift(await startPoint(selector(table.cell), 2));
  await shift(await startPoint(selector(table.body), 3), 8);
  const crossesTable = await evaluate(`(() => {
    const range = getSelection().getRangeAt(0);
    const owner = node => (node instanceof Element ? node : node.parentElement).closest('[data-paragraph]').dataset.paragraph;
    return { text: getSelection().toString(), start: owner(range.startContainer), end: owner(range.endContainer) };
  })()`);
  assert.deepEqual([crossesTable.start, crossesTable.end], [table.body, table.cell]);
  assert.ok(crossesTable.text.length > 0);
  await key('Delete');
  await until(() => evaluate('document.querySelector("#notice").textContent.includes("无法合并的文档结构")'),
    'the paper explains why body text and a table cell cannot be joined');
  assert.equal((await host.runtime.dispatch('document.status', { id: await activeDocument() })).cursor, tableBefore.cursor);
  assert.equal(await evaluate('getSelection().toString()'), crossesTable.text);
  assert.deepEqual(readFileSync(join(project, tableSource)), tableBytes);
  await shot('docx-cross-table-delete-rejected');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'paper-cross-table-rejected.json'),
    JSON.stringify({ fixture: tableSource, table, crossesTable, cursor: tableBefore.cursor }, null, 2) + '\n');
  await toggleMax(false);
  passed('DOCX-E043','DOCX-E047','DOCX-E048','DOCX-E049','DOCX-E050','DOCX-E051','DOCX-E052','DOCX-E053','DOCX-E054','DOCX-E056','DOCX-E057',
    'DOCX-025-cross-page-backspace-delete-typing-paste-and-structural-protection');
}
