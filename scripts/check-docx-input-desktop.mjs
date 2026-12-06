import assert from 'node:assert/strict';
import { readFileSync, copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const source = 'docx-46-cedar-well-input-clipboard.docx';
const styleSource = 'docx-46-cedar-well-clipboard-source.docx';
export const inputFixtures = [source, styleSource];
const paper = index => '.document-body .office-page[data-document-page="' + index + '"]';
const paragraph = index => '.document-body p[data-paragraph="word:para:' + String(4600 + index).padStart(8, '0') + '"]';
const editing = '.document-ribbon:not([hidden])';
const editingInput = '.document-body .document-inline-input';
const q = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';
const mode = label => 'button.document-mode[aria-label="' + label + '"]';

export async function checkDocxInput({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click,
  resize, call, toggleMax, project, savedChecklistSamples }) {
  const observe = (selector, name = selector) => until(() => evaluate('Boolean(' + q(selector) + ')'), name);
  const textAt = selector => evaluate(q(selector) + '?.innerText');
  const waitText = (selector, expected) => until(() => evaluate(q(selector) + '?.innerText === ' + JSON.stringify(expected)), expected);
  async function key(key, modifiers = 0, text) {
    const codes = { ArrowRight: 39, ArrowLeft: 37, Backspace: 8, Enter: 13, Escape: 27, F2: 113 };
    const code = key.length === 1 ? key.toUpperCase().charCodeAt(0) : codes[key];
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key, modifiers, windowsVirtualKeyCode: code, text });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, modifiers, windowsVirtualKeyCode: code });
  }
  const select = (selector, start, end = start) => evaluate(`(() => {
    const node = ${q(selector)};
    const text = node.firstElementChild.firstChild;
    node.focus({preventScroll:true});
    getSelection().setBaseAndExtent(text,${start},text,${end});
    node.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0}));
  })()`);
  const start = async (selector, index) => {
    await select(selector, index);
    await key('F2');
    await observe(selector + ' .document-inline-input');
  };
  const blur = () => evaluate(q(editingInput) + '.blur()');

  await resize(1536,960);
  await openOffice(source, paper(2));
  await click(mode('编辑'));
  await observe(editing);
  await start(paragraph(2),0);
  const mac = await evaluate('navigator.platform.startsWith("Mac")');
  await key('ArrowRight',mac ? 1 : 2);
  const position = await evaluate(q(editingInput) + '.selectionStart');
  assert.ok(position === 5 || position === 6, 'word navigation reaches the adjacent native word boundary');
  await key('Escape');

  const before = paragraph(12), after = paragraph(13);
  const startPoint = (selector, offset) => evaluate(`(() => {
    const node = ${q(selector)}.firstElementChild.firstChild;
    const range = document.createRange(); range.setStart(node,${offset}); range.collapse(true);
    const rect = range.getBoundingClientRect();
    return {x:rect.left,y:rect.top+rect.height/2};
  })()`);
  const from = await startPoint(before, 6);
  const to = await startPoint(after, 10);
  assert.ok(to.y < 950 && to.y > from.y);
  await call('Input.dispatchMouseEvent', { type:'mousePressed', ...from, button:'left', buttons:1, clickCount:1 });
  for (let step=1;step<=9;step++) await call('Input.dispatchMouseEvent', {type:'mouseMoved', x:from.x+(to.x-from.x)*step/9,
    y:from.y+(to.y-from.y)*step/9, button:'left', buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased', ...to, button:'left', clickCount:1});
  const dragged = await evaluate(`(() => {
    const selected=getSelection();
    return [selected.anchorNode.parentElement.closest('[data-document-page]').dataset.documentPage,
      selected.focusNode.parentElement.closest('[data-document-page]').dataset.documentPage,
      selected.toString()];
  })()`);
  assert.deepEqual(dragged.slice(0,2), ['1','2']);
  assert.match(dragged[2], /before the paper boundary\.\s+First note/u);
  passed('DOCX-E044');

  await select(paragraph(2),6,11);
  await key('Z',0,'Z');
  await observe(paragraph(2) + ' .document-inline-input');
  assert.equal(await evaluate(q(editingInput) + '.value'), 'Alpha Z charlie delta');
  await blur();
  await waitText(paragraph(2),'Alpha Z charlie delta');

  await start(paragraph(3),12);
  await key('Enter');
  await until(() => evaluate(q(editingInput) + '?.value === "keep the bold witness"'), 'split opens the second native paragraph at its new caret');
  const secondId = await evaluate(q(editingInput) + '.closest("[data-paragraph]").dataset.paragraph');
  const second = '.document-body p[data-paragraph="' + secondId + '"]';
  assert.equal(await textAt(paragraph(3)), 'Break here: ');
  await key('Escape');
  assert.equal(await evaluate(q(second) + '.firstElementChild.style.fontWeight'), 'bold');

  await start(paragraph(4),4);
  await key('Enter',8,'\n');
  assert.equal(await evaluate(q(editingInput) + '.value'), 'Soft\n break witness');
  await blur();
  await observe(paragraph(4) + ' [data-word-soft-break]', 'soft Word break survives the native edit');

  await start(paragraph(6),0);
  await key('Backspace');
  await until(() => evaluate(q(editingInput) + '?.value === "Upper transferLower transfer"'), 'Backspace merges adjacent native paragraphs');
  const caret = await evaluate(q(editingInput) + '.selectionStart');
  assert.equal(caret, 'Upper transfer'.length);
  await key('Escape');

  const ribbonButton = label => editing + ' button[aria-label="' + label + '"]';
  const tunePaste = async label => {
    await hit('Word clipboard paste options', ribbonButton('粘贴选项') + ':not(:disabled)');
    await hit(label, '[role=menuitem][aria-label="' + label + '"]');
  };
  const clip = (plain, html) => evaluate(`navigator.clipboard.write([new ClipboardItem({
    'text/plain':new Blob([${JSON.stringify(plain)}],{type:'text/plain'}),
    'text/html':new Blob([${JSON.stringify(html)}],{type:'text/html'})
  })]).then(()=>true)`);

  await select(paragraph(7),8,21);
  await hit('cut selected Word text', ribbonButton('剪切'));
  await waitText(paragraph(7), 'Discard from the log');
  assert.equal(await evaluate('navigator.clipboard.readText()'), 'obsolete tag ');

  const style = 'font-family: Georgia; font-size: 18pt; color: #8B1266';
  await clip('Formatted source ', '<span style="' + style + '"><b>Formatted source </b></span>');
  await select(paragraph(8),0);
  await tunePaste('保留源格式');
  await waitText(paragraph(8),'Formatted source Source style insertion anchor.');
  const sourceRun = paragraph(8) + ' span:first-child';
  assert.equal(await evaluate(q(sourceRun) + '.style.fontWeight'),'bold');
  assert.equal(await evaluate(q(sourceRun) + '.style.color'),'rgb(139, 18, 102)');
  assert.equal(await evaluate(q(sourceRun) + '.style.getPropertyValue("--run-size")'),'18pt');

  await clip('Match destination ', '<span style="' + style + '"><i>Match destination </i></span>');
  await select(paragraph(9),0);
  await tunePaste('匹配目标格式');
  await waitText(paragraph(9),'Match destination Destination style insertion anchor.');
  const destinationRun = paragraph(9) + ' span:first-child';
  assert.equal(await evaluate(q(destinationRun) + '.style.color'),'rgb(35, 68, 31)');
  assert.equal(await evaluate(q(destinationRun) + '.style.getPropertyValue("--run-size")'),'15pt');
  assert.equal(await evaluate(q(destinationRun) + '.style.fontStyle'),'italic');

  await clip('Paste text ', '<b style="' + style + '">Paste text </b>');
  await select(paragraph(10),0);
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
  await select(paragraph(11),6,6);
  await tunePaste('保留源格式');
  await until(() => evaluate(q(paragraph(11) + ' img[src]') + '?.naturalWidth > 0'), 'pasted PNG is painted on the actual Word page');

  await toggleMax(false);
  await openOffice(styleSource,paper(1));
  assert.equal(await evaluate(`(() => {
    const paragraph = ${q(paragraph(21))};
    const text = paragraph.firstElementChild.firstChild;
    paragraph.focus({ preventScroll: true });
    getSelection().setBaseAndExtent(text, 0, text, 'Cross-document label'.length);
    let copied;
    function capture(event) {copied=[event.isTrusted,event.clipboardData.getData('text/html')]}
    document.addEventListener('copy',capture,{once:true});
    document.execCommand('copy');
    return copied?.[0] && copied[1].includes('data-echo-word-style');
  })()`),true);
  await toggleMax(false);
  await openOffice(source,paper(2));
  await observe(editing);
  await select(paragraph(8),0);
  await tunePaste('保留源格式');
  await until(() => evaluate(q(paragraph(8) + ' span[data-echo-word-style]') + '?.textContent === "Cross-document label"'),
    'pasted native named style retains a real run binding');
  assert.match(await evaluate(q(paragraph(8) + ' span[data-echo-word-style]') + '.dataset.echoWordStyle'), /Intake Label \(2\)/u);
  await shot('docx-46-input-ast');

  await saveDocument();
  await reopenSavedOffice(source, paper(2));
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
  const nativeStyles = Buffer.from(archive['word/styles.xml']).toString();
  assert.match(nativeStyles,/w:styleId="IntakeLabel"[^>]*>[\s\S]*?w:val="316551"/u);
  assert.match(nativeStyles,/w:styleId="IntakeLabel2"[^>]*>[\s\S]*?w:val="Intake Label \(2\)"[\s\S]*?w:val="873D74"/u);
  assert.ok(Object.entries(archive).some(([name,value])=>name.startsWith('word/media/') && value[0]===137 && value[1]===80));
  assert.match(Buffer.from(archive['word/_rels/document.xml.rels']).toString(),/relationships\/image" Target="media\//u);
  await until(() => evaluate(q(paragraph(11) + ' img[src]') + '?.naturalWidth === 68'), 'pasted PNG displays again from saved bytes');

  if (savedChecklistSamples) copyFileSync(join(project, source), join(savedChecklistSamples, 'docx-input-saved.docx'));
  await shot('docx-46-input-reopened');
  await toggleMax(false);
  passed('DOCX-E043','DOCX-E047','DOCX-E048','DOCX-E049','DOCX-E050','DOCX-E051','DOCX-E052','DOCX-E053','DOCX-E054','DOCX-E056','DOCX-E057');
}
