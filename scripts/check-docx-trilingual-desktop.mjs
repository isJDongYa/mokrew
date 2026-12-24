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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'docx-66-cedar-well-trilingual-wrapping.docx';
export const trilingualFixtures = [name];

const paper = '.document-body .office-page[data-document-page="1"]';
const paragraph = number => paper + ' [data-paragraph="word:para:0000660' + number + '"]';
const q = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';

function lineMetrics(p) {
  if (!p) return undefined;
  const paragraph = p.getBoundingClientRect();
  const style = getComputedStyle(p);
  const zoom = paragraph.width / p.offsetWidth;
  const lineHeight = parseFloat(style.lineHeight);
  const lines = [];
  const runs = [];
  const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  const segmenter = new Intl.Segmenter('und',{granularity:'grapheme'});
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const owner = node.parentElement;
    const appearance = getComputedStyle(owner);
    runs.push([owner.dataset.wordFontRole ?? '',appearance.fontFamily,owner.lang,node.data,appearance.fontSize]);
    for (const { index, segment } of segmenter.segment(node.data)) {
      const range = new Range();
      range.setStart(node,index);
      range.setEnd(node,index + segment.length);
      const rect = Array.from(range.getClientRects()).find(item => item.width > 0.1);
      if (!rect) continue;
      const line = Math.floor(((rect.top+rect.bottom)/2-paragraph.top)/(lineHeight*zoom));
      (lines[line] ??= []).push({segment,x:Math.round((rect.left - paragraph.left)/zoom *10)/10});
    }
  }
  return {direction:style.direction, width:p.offsetWidth, lineHeight, lines, runs};
}

const expectedLines = {
  2: ['Read gauge A17 and inspect 入水口压力', '表，随后فحص ضغط المياه is repeated at the', 'west gate and logged as 正常读数。'],
  3: ['تم تسجيل قراءة ضغط المياه  Gate W42 （西侧排', '水阀）校验后记录， ثم أعيد فحص المقياس.'],
};

export async function checkDocxTrilingual({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot,
  passed, hit, call, toggleMax, resize, project, savedChecklistSamples, host }) {
  const read = number => evaluate('('+lineMetrics.toString()+')('+q(paragraph(number))+')');
  const phrase = (number, value) => until(() =>
    evaluate(q(paragraph(number))+'?.textContent === '+JSON.stringify(value)),value+' rendered in the saved DOCX');
  async function checkPaper() {
    await evaluate('document.fonts.ready');
    const [left,right,hint] = await Promise.all([2,3,5].map(read));
    for (const [index,info] of [[2,left],[3,right]]) {
      assert.deepEqual(info.lines.filter(Boolean).map(line => line.map(item => item.segment).join('').trim()),expectedLines[index]);
      assert.equal(info.direction,index===2?'ltr':'rtl');
      assert.ok(Math.abs(info.lineHeight-80/3)<.1,'the original exact 20pt line height is applied on paper');
      assert.ok(info.lines.flat().filter(Boolean).every(item=>item.x>=-1&&item.x<info.width+1),'all glyphs remain inside the paragraph');
    }
    const position = (line,segment) => line.find(item=>item.segment===segment).x;
    assert.ok(position(left.lines[1],'表') < position(left.lines[1],'ه'));
    assert.ok(position(left.lines[1],'ف') < position(left.lines[1],'i'));
    assert.ok(position(left.lines[1],'ف') > position(left.lines[1],'ه'),'Arabic within a Latin paragraph is drawn right-to-left');
    assert.ok(position(right.lines[0],'G') < position(right.lines[0],'西'));
    assert.ok(position(right.lines[0],'西') < position(right.lines[0],'ت'),'uninterrupted Latin and Han remain together before the RTL run on paper');
    assert.ok(position(right.lines[1],'.') < position(right.lines[1],'ث') && position(right.lines[1],'，') < position(right.lines[1],'水'));
    const [latin,han,arabic] = left.runs;
    assert.deepEqual([latin[0],latin[2],han[0],han[2],arabic[2]],['ascii','en-US','eastAsia','zh-CN','ar-SA']);
    assert.deepEqual([latin[4],han[4],arabic[4]],['16px','16px','16px'], '24 half-points produce 16 CSS pixels per em');
    assert.match(latin[1],/Arial/u);
    assert.match(han[1],/Hiragino Sans GB/u);
    assert.match(arabic[1],/Geeza Pro/u);
    assert.deepEqual(hint.runs.find(run=>run[3]==='é').slice(0,3),['highAnsi','Georgia','en-US']);
    const middleDot = hint.runs.find(run=>run[3]==='·');
    assert.equal(middleDot[0],'eastAsia');
    assert.match(middleDot[1],/Hiragino Sans GB/u);
    assert.equal(middleDot[2],'zh-CN');
    const dimensions = await evaluate(`(() => {
      const page = ${q(paper)}, style = getComputedStyle(page);
      return [page.style.inlineSize, page.style.minBlockSize, ...['top', 'right', 'bottom', 'left']
        .map(side => style.getPropertyValue('--page-' + side))].map(parseFloat);
    })()`);
    for (const [index, twips] of [6768, 9360, 1008, 1080, 1008, 1080].entries()) {
      assert.ok(Math.abs(dimensions[index] - twips / 15) < .01, 'the paper and its margins use the exact physical sizes from the section');
    }
  }
  const xmlFor = archive => Buffer.from(archive['word/document.xml']).toString();
  const xmlParagraph = (xml,id) => xml.match(new RegExp('<w:p[^>]*w14:paraId="0000660'+id+'"[^>]*>([\\s\\S]*?)</w:p>','u'))?.[1];

  await resize(1560,960);
  await openOffice(name,paper);
  await until(() => evaluate('Boolean('+q(paragraph(2))+' && '+q(paragraph(3))+')'),'the mixed native paragraphs render');
  await checkPaper();
  const archiveBefore = unzipSync(readFileSync(join(project,name)));
  const id = await activeDocument();
  const ast = (await host.runtime.dispatch('document.preview', {id,view:'workbench'})).content.word;
  const firstRun = ast.blocks.find(block=>block.id==='word:para:00006602').runs[0];
  assert.deepEqual([firstRun.asciiFont,firstRun.highAnsiFont,firstRun.eastAsiaFont,firstRun.complexScriptFont,firstRun.fontHint],
    ['Arial','Georgia','Hiragino Sans GB','Geeza Pro','eastAsia']);
  assert.equal(ast.blocks.find(block=>block.id==='word:para:00006603').paragraphFormat.bidi,true);
  await shot('docx-66-trilingual-initial');

  await hit('edit mixed-script inspection handover','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean('+q('.document-ribbon:not([hidden])')+')'),'native edit mode activated');
  const pending = 'Release record pending';
  const accepted = 'Release record verified';
  await phrase(4,pending);
  await evaluate(q(paragraph(4)) + '.scrollIntoView({block:"center"})');
  const points = await evaluate(`(() => {
    const line = ${q(paragraph(4))};
    const node = line.querySelector('span').firstChild;
    const point = offset => {
      const range = new Range();
      range.setStart(node, offset); range.collapse(true);
      const rect = range.getBoundingClientRect();
      return { x: rect.left + .1, y: rect.top + rect.height / 2 };
    };
    return [point(0), point(node.length)];
  })()`);
  await call('Input.dispatchMouseEvent', { type:'mousePressed', ...points[0], button:'left', buttons:1, clickCount:1 });
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...points[1], button:'left', buttons:1 });
  await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...points[1], button:'left', clickCount:1 });
  assert.equal(await evaluate('getSelection().toString()'), pending);
  await call('Input.insertText',{text:accepted});
  await phrase(4,accepted);
  await hit('undo the trilingual paper edit', '.office-quick-actions button[aria-label="撤销"]');
  await phrase(4,pending);
  await hit('redo the trilingual paper edit', '.office-quick-actions button[aria-label="重做"]');
  await phrase(4,accepted);
  await saveDocument();

  const archiveAfter = unzipSync(readFileSync(join(project,name)));
  for (const number of [2,3,5]) assert.equal(xmlParagraph(xmlFor(archiveBefore),number),xmlParagraph(xmlFor(archiveAfter),number));
  const updated = [...xmlParagraph(xmlFor(archiveAfter),4).matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)]
    .map(match=>match[1]).join('');
  assert.equal(updated,accepted);
  await reopenSavedOffice(name,paper);
  await phrase(4,accepted);
  await checkPaper();
  await shot('docx-66-trilingual-saved');
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'docx-trilingual-saved.docx'));
  passed('DOCX-P137','DOCX-R029','DOCX-R033','DOCX-R411','DOCX-V106');
  await toggleMax(false);
  await resize(1280,900);
}
