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
import { strFromU8, unzipSync } from 'fflate';

const name = 'docx-90-spillway-separate-stories.docx';
export const wordStoryFixtures = [name];
const papers = '.document-body .office-page[data-document-page]:not([hidden])';
const first = '.document-body .office-page[data-document-page="1"]';
const paragraph = id => first + ' [data-paragraph="word:para:000090' + id + '"]';
const noteText = 'Inspect the grease seal before use.';
const endNoteText = 'See the dated closing record.';
const commentText = 'File this comment separately.';
const boxText = 'Independent radio dispatch.';
const appended = 'New native filing mark.';
const bodyId = 'word:story:body';
const footPart = 'word/annotations/field-notes.xml';
const endPart = 'word/notes/closing-record.xml';

export async function checkDocxStories({ openOffice, reopenSavedOffice, saveDocument, activeDocument, evaluate, until, shot,
  passed, hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, ui, waitForForm }) {
  const fixture = join(project, name);
  const initial = unzipSync(readFileSync(fixture));
  const word = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view:'workbench' })).content.word;
  const shown = (selector, text) => until(() => evaluate(ui(selector) + '?.innerText.includes(' + JSON.stringify(text) + ')'),
    text + ' is visible in ' + selector);
  const byKind = (sheet, kind) => sheet.stories.filter(story => story.kind === kind);

  function verifyStories(sheet) {
    const body = byKind(sheet, 'body')[0];
    const header = byKind(sheet, 'header')[0];
    const footer = byKind(sheet, 'footer')[0];
    const footnote = byKind(sheet, 'footnote')[0];
    const endnote = byKind(sheet, 'endnote')[0];
    const comment = byKind(sheet, 'comment')[0];
    const box = byKind(sheet, 'text-box')[0];
    assert.equal(body.id, bodyId);
    assert.equal(body.partPath, 'word/document.xml');
    assert.ok(body.blockIds.includes('word:para:00009001') && body.blockIds.includes('word:para:00009009'));
    assert.equal(header.partPath, 'word/header1.xml');
    assert.deepEqual(header.blockIds, ['word:para:00009020']);
    assert.equal(footer.partPath, 'word/footer1.xml');
    assert.deepEqual(footer.blockIds, ['word:para:00009021']);
    for (const story of [header,footer]) {
      assert.deepEqual(story.references.map(item => [item.slot,item.inherited]), [['default',false],['default',true]]);
      assert.notEqual(story.references[0].sectionId, story.references[1].sectionId);
    }
    assert.equal(footnote.partPath, footPart);
    assert.equal(footnote.anchorParagraphId, 'word:para:00009007');
    assert.deepEqual(footnote.blockIds, ['word:para:00009031']);
    assert.equal(endnote.partPath, endPart);
    assert.equal(endnote.anchorParagraphId,'word:para:00009007');
    assert.deepEqual(endnote.blockIds, ['word:para:00009032']);
    assert.equal(comment.partPath,'word/comments.xml');
    assert.equal(comment.anchorParagraphId,'word:para:00009006');
    assert.ok(comment.blockIds[0].startsWith('word:para:'));
    assert.equal(box.id,'word:story:body:text-box:900');
    assert.equal(box.ownerStoryId,bodyId);
    assert.equal(box.partPath,body.partPath);
    assert.deepEqual(box.blockIds,[box.id + ':paragraph:00009030']);
    assert.deepEqual(box.frames.map(frame=>[frame.drawingId,frame.paragraphId,frame.sequence]),[
      ['900','word:para:00009009',undefined],
    ]);
    assert.deepEqual(byKind(sheet,'note-separator').map(story=>story.partPath),[footPart,endPart]);
    assert.equal(new Set(sheet.stories.map(story=>story.id)).size,sheet.stories.length);
    for (const story of [header,footer,footnote,endnote,comment,box]) {
      assert.ok(story.blockIds.every(id=>!body.blockIds.includes(id)));
    }
  }

  async function verifyDirection() {
    const result = await evaluate(`(() => {
      const horizontal = ${ui(paragraph('02'))};
      const column = ${ui(paragraph('03'))};
      const rotated = ${ui(paragraph('04'))};
      const inLine = horizontal.querySelector('[data-word-east-vertical]');
      const inColumn = column.querySelector('[data-word-east-vertical]');
      const box = element => {
        const {width,height} = element.getBoundingClientRect();
        return {width,height};
      };
      const first = column.querySelector('.word-run').firstChild;
      const at = Array.from(first.data,(glyph,i)=>{
        const range = document.createRange(); range.setStart(first,i); range.setEnd(first,i+1);
        return range.getBoundingClientRect().top;
      });
      return {
        horizontal:getComputedStyle(horizontal).writingMode, column:getComputedStyle(column).writingMode,
        run:getComputedStyle(inLine).writingMode, inColumn:getComputedStyle(inColumn).writingMode,
        turned:[...rotated.querySelectorAll('.word-east-turned-glyph')].map(node=>[node.textContent,getComputedStyle(node).transform]),
        turnedLine:getComputedStyle(rotated).writingMode, text:rotated.textContent, inLineRect:box(inLine), inColumnRect:box(inColumn), at,
      };
    })()`);
    assert.deepEqual([result.horizontal,result.column,result.run,result.inColumn,result.turnedLine],
      ['horizontal-tb','vertical-rl','sideways-lr','horizontal-tb','horizontal-tb']);
    assert.ok(result.inLineRect.height > result.inLineRect.width * 2);
    assert.ok(result.inColumnRect.width > result.inColumnRect.height * 1.3);
    assert.ok(result.at[1] > result.at[0] + 5, 'body glyphs advance down the vertical paragraph');
    assert.deepEqual(result.turned,[['弁','matrix(0, -1, 1, 0, 0, 0)'],['室','matrix(0, -1, 1, 0, 0, 0)']]);
    assert.equal(result.text,'弁室 AB');
    const native = await word();
    const layouts = native.blocks.filter(block=>['word:para:00009002','word:para:00009003','word:para:00009004'].includes(block.id));
    assert.deepEqual(layouts.map(block=>block.paragraphFormat.textDirection),['tb','rl','lrTbV']);
    assert.deepEqual(layouts.map(block=>block.runs.filter(run=>run.eastAsianLayout?.vertical).map(run=>run.text)),[['INLINE'],['B17'],[]]);
  }

  await resize(1560,960);
  await openOffice(name,first);
  await shown(first + ' header.word-page-story','Spillway filing header');
  await shown(first + ' footer.word-page-story','South basin filing footer');
  await shown(first + ' .word-page-notes',noteText);
  await shown(first + ' .word-text-box-story',boxText);
  await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(papers)})).some(page=>page.innerText.includes(${JSON.stringify(endNoteText)}))`),
    'the independent endnote is visible on its rendered page');
  await verifyDirection();
  const original = await word();
  verifyStories(original);
  await shot('docx-90-vertical-paragraph-and-run');
  await hit('show comments in the reading pane', '.document-reading-controls button[aria-label="批注窗格"]');
  await shown('.word-comments:not([hidden])',commentText);
  await hit('close the separate comment pane','.word-comments button[aria-label="关闭批注"]');
  await hit('open native Word editing','button.document-mode[aria-label="编辑"]');
  await hit('open Word Insert ribbon','[role=tab][aria-label="插入"]');
  await hit('create a new body paragraph','.document-ribbon button[aria-label="插入段落"]');
  await until(()=>evaluate('Boolean('+ui('.form-popover textarea')+')'),'the insert form is open');
  await valueOf('.form-popover textarea',appended);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  const edited = await word();
  const added = edited.blocks.find(block=>block.text===appended);
  assert.ok(added && byKind(edited,'body')[0].blockIds.includes(added.id));
  verifyStories(edited);
  await saveDocument();

  const archive = unzipSync(readFileSync(fixture));
  for (const part of ['word/header1.xml','word/footer1.xml',footPart,endPart,'word/comments.xml']) {
    assert.deepEqual(Buffer.from(archive[part]),Buffer.from(initial[part]),part + ' survives an independent body edit unchanged');
  }
  const xml = strFromU8(archive['word/document.xml']);
  assert.match(xml, /<w:textDirection w:val="tb"\/><\/w:pPr>[\s\S]*?<w:eastAsianLayout [^>]*w:vert="on"/u);
  assert.match(xml, /<w:textDirection w:val="rl"\/><\/w:pPr>[\s\S]*?<w:eastAsianLayout [^>]*w:vert="on"/u);
  assert.match(xml, /<w:textDirection w:val="lrTbV"/u);
  assert.equal(xml.match(/<w:txbxContent>[\s\S]+?<\/w:txbxContent>/u)?.[0],
    strFromU8(initial['word/document.xml']).match(/<w:txbxContent>[\s\S]+?<\/w:txbxContent>/u)?.[0]);
  await reopenSavedOffice(name,first);
  const reopened = await word();
  assert.ok(reopened.blocks.some(block=>block.text===appended));
  verifyStories(reopened);
  await verifyDirection();
  await shown(first + ' .word-page-notes',noteText);
  await shown(first + ' .word-text-box-story',boxText);
  await shot('docx-90-separate-stories-native-reopened');
  if (savedChecklistSamples) copyFileSync(fixture,join(savedChecklistSamples,'docx-separate-stories-saved.docx'));
  passed('DOCX-P085','DOCX-P112');
  await toggleMax(false);
  await resize(1280,900);
}
