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

const name = 'pptx-45-native-text-flow-and-fit.pptx';
const expectedVerticalColumns = [
  ['北岸観測記録', '南側連絡経路', '東岸設備庫', '西門仮通路'],
  ['地下点検室', '観測区画甲', '遮断器室乙', '作業受付窓'],
];
export const pptxTextFlowFixtures = [name];

export async function checkPptxTextFlowDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf, toggleMax,
    resize, project, savedChecklistSamples, ui, waitForForm } = context;
  const surface = '.document-body .slide-surface';
  const page = index => surface + '[data-document-page="' + index + '"]:not([hidden])';
  const shape = (index, id) => page(index) + ' [data-slide-text-object="slide:' + id + '"]';
  const box = (index, id) => shape(index,id) + ' > .slide-text-box';
  const clip = id => shape(2,id) + ' > .slide-text-overflow:not([hidden])';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const editor = '.document-ribbon:not([hidden]) ';
  const filePath = join(project,name);
  const original = unzipSync(readFileSync(filePath));
  const textFlowObservations = {};
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const ready = () => evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true)))))');
  async function jump(index) {
    await exists('.slide-picker','slide selector');
    await valueOf('.slide-picker',String(index));
    await exists(page(index),'native slide ' + index);
    await ready();
  }
  async function single() {
    await hit('single slide reader','.document-reading-controls:not([hidden]) .page-mode-controls button:nth-of-type(2)');
    await hit('fit entire source slide','.document-reading-controls:not([hidden]) button[aria-label="适应整页"]');
  }
  async function choose(label, value, shapeId) {
    await hit('select text box ' + shapeId,shape(2,shapeId) + '[data-slide-shape]');
    const selector = editor + 'select[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
    await exists(selector,label);
    await valueOf(selector,value);
  }
  const characterRect = `(node,index) => {
    const range = document.createRange();
    range.setStart(node,index);
    range.setEnd(node,index+1);
    return range.getBoundingClientRect();
  }`;

  async function verifyNativeTextFlow() {
    const cjk = await evaluate(`Array.from(${ui(box(1,4))}.querySelectorAll('.slide-text-paragraph'), paragraph => {
      const text = paragraph.querySelector('span').firstChild;
      const lines = new Map();
      for (let i=0; i<text.length; i++) {
        const rect = (${characterRect})(text,i);
        const y = Math.round(rect.y);
        lines.set(y,(lines.get(y) || '') + text.data[i]);
      }
      return { language: paragraph.lang, mode: getComputedStyle(paragraph).lineBreak, lines: [...lines.values()] };
    })`);
    assert.deepEqual(cjk.map(item => item.language),['ja-JP','zh-CN','ko-KR']);
    for (const paragraph of cjk) {
      assert.equal(paragraph.mode,'strict');
      assert.ok(paragraph.lines.length > 1,JSON.stringify(paragraph));
      assert.ok(paragraph.lines.every(line => !/^[、。，；！？）」』】〉》]/u.test(line.trim()) && !/[（「『【〈《]$/u.test(line.trim())),
        JSON.stringify(paragraph.lines));
    }
    const directions = await evaluate(`Array.from(${ui(box(1,5))}.querySelectorAll('.slide-text-paragraph'), paragraph => {
      const tokens = [...paragraph.querySelectorAll('span')];
      const rect = ${characterRect};
      const inline = tokens.map(token => {
        const value = token.firstChild;
        return [token.textContent, token.dir, rect(value,0).x, rect(value,value.data.trimEnd().length-1).x];
      });
      return [paragraph.dir, inline];
    })`);
    for (const [direction,tokens] of directions) {
      assert.equal(direction,'rtl');
      assert.deepEqual(tokens.map(token => token[1]),['rtl','ltr','rtl']);
      assert.ok(tokens[0][2] > tokens[0][3],JSON.stringify(tokens));
      assert.ok(tokens[1][2] < tokens[1][3],JSON.stringify(tokens));
    }
    assert.deepEqual(directions.map(([,tokens]) => tokens[1][0]),['A12-34','Gate B7']);
    const coordinates = await evaluate(`(() => {
      const body = ${ui(box(1,6))};
      const [first,next] = body.querySelectorAll('.slide-text-paragraph span');
      const char = ${characterRect};
      return [getComputedStyle(body).writingMode, char(first.firstChild,0).toJSON(), char(first.firstChild,1).toJSON(), next.getBoundingClientRect().toJSON()];
    })()`);
    assert.equal(coordinates[0],'vertical-rl');
    assert.ok(coordinates[2].y > coordinates[1].y + 8 && Math.abs(coordinates[2].x - coordinates[1].x) < 3);
    assert.ok(coordinates[1].x > coordinates[3].x);
    assert.equal(await evaluate(ui(shape(1,3) + ' .slide-text-overflow') + ' === null'),true);
  }

  async function verifyVerticalColumns(stage) {
    await exists(box(1,7) + ' .slide-text-column:nth-of-type(2) .slide-text-paragraph', 'vertical text reaches its second physical column');
    const columnLayout = await evaluate(`(() => {
      const body = ${ui(box(1,7))};
      const columns = [...body.querySelectorAll('.slide-text-column')];
      const char = ${characterRect};
      return {
        order: getComputedStyle(body).direction, clipped: body.hasAttribute('data-slide-text-clipped'),
        box: body.getBoundingClientRect().toJSON(),
        columns: columns.map(column => ({
          rect: column.getBoundingClientRect().toJSON(), mode: getComputedStyle(column).writingMode,
          scrollWidth: column.scrollWidth, clientWidth: column.clientWidth,
          paragraphs: Array.from(column.querySelectorAll('.slide-text-paragraph'), paragraph => {
            const span = paragraph.querySelector('span');
            const source = span.firstChild;
            return {
              text: source.data, size: getComputedStyle(span).fontSize,
              rect: paragraph.getBoundingClientRect().toJSON(),
              glyphs: Array.from({ length: source.length }, (_, index) => char(source, index).toJSON()),
            };
          }),
        })),
      };
    })()`);
    textFlowObservations[stage] = columnLayout;
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      writeFileSync(join(savedChecklistSamples, 'pptx-45-vertical-column-geometry.json'), JSON.stringify(textFlowObservations, null, 2) + '\n');
    }
    assert.equal(columnLayout.order,'rtl');
    const [right,left] = columnLayout.columns;
    assert.ok(right.rect.x > left.rect.right + 20,JSON.stringify(columnLayout));
    assert.ok(right.rect.height > 150 && Math.abs(right.rect.height - left.rect.height) < 1);
    assert.deepEqual(columnLayout.columns.map(column => column.paragraphs.map(paragraph => paragraph.text)), expectedVerticalColumns, stage);
    assert.equal(columnLayout.clipped, false, stage);
    for (const column of columnLayout.columns) {
      assert.equal(column.mode, 'vertical-rl');
      for (const [index, paragraph] of column.paragraphs.entries()) {
        const prior = column.paragraphs[index - 1];
        if (prior) assert.ok(prior.glyphs[0].x > paragraph.glyphs[0].x, paragraph.text);
        assert.ok(paragraph.glyphs.every((glyph, position) => glyph.left >= column.rect.left - 1 && glyph.right <= column.rect.right + 1
          && glyph.top >= column.rect.top - 1 && glyph.bottom <= column.rect.bottom + 1
          && (position === 0 || glyph.y > paragraph.glyphs[position - 1].y + 8)), paragraph.text);
      }
    }
  }

  await resize(1536,950);
  await openOffice(name,surface);
  await single();
  await jump(1);
  await verifyNativeTextFlow();
  await verifyVerticalColumns('open');
  await shot('checklist-pptx-45-cjk-bidi-and-vertical');

  await jump(2);
  await exists(clip(4) + '[aria-label="文本被裁切"]','clipped overflow marker');
  await until(() => evaluate(`(() => {
    const shrink = ${ui(box(2,5))}, grow = ${ui(box(2,6))}, fixed = ${ui(box(2,4))};
    return !shrink.hasAttribute('data-slide-text-clipped')
      && parseFloat(getComputedStyle(shrink).getPropertyValue('--slide-text-scale')) < .8
      && grow.clientHeight > fixed.clientHeight * 1.3
      && !grow.hasAttribute('data-slide-text-clipped');
  })()`),'font-shrink and shape-grow each fit all text');
  await shot('checklist-pptx-45-autofit-and-overflow');

  await hit('open editable layout',caption('编辑') + '.document-mode');
  // The reader picker is removed when editing. Wait for the actual
  // thumbnail navigation so a late reader click cannot count as an edit.
  const second='.office-nav:not([hidden]) [data-slide-number="2"]';
  await exists(editor + 'button','editing ribbon');
  await hit('navigate to editable page two',second);
  await exists(second+'[aria-current="page"]','page two selected in the navigator');
  await exists(page(2),'native slide 2 in edit mode');
  await ready();
  await hit('select existing column text',shape(2,7) + '[data-slide-shape]');
  await hit('edit column layout', editor + caption('文本分栏') + ':not(:disabled)');
  await evaluate(`(() => {
    const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
    for (const [label,value] of Object.entries({'栏数': 2, '栏距（pt）': 14.5, '栏顺序':'rtl'})) {
      form.querySelector('[aria-label=' + JSON.stringify(label) + ']').value=value;
    }
    form.requestSubmit();
  })()`);
  await waitForForm();
  await until(() => evaluate(`getComputedStyle(${ui(box(2,7))}).columnCount === '2'`),'actual two-column layout');
  const locations = await evaluate(`(() => {
    const body = ${ui(box(2,7))}, lines = body.querySelectorAll('.slide-text-paragraph');
    return [body.dir,lines[0].getBoundingClientRect().x,lines[7].getBoundingClientRect().x];
  })()`);
  assert.equal(locations[0],'rtl');
  assert.ok(locations[1] > locations[2] + 100,JSON.stringify(locations));
  await choose('文字自适应','text-autofit',4);
  await exists(box(2,4) + '[data-slide-text-fit="text-autofit"]','edited native font-fit mode painted');
  await until(() => evaluate('!' + ui(clip(4))),'cropped status cleared by fit');
  await choose('文字自适应','none',5);
  await exists(clip(5),'clipping returns when fit is disabled');
  await choose('文字方向','east-asian-vertical',8);
  await exists(box(2,8) + '[data-slide-text-direction="east-asian-vertical"]','edited text direction painted');
  await saveDocument();
  const saved = unzipSync(readFileSync(filePath));
  for (const [part,bytes] of Object.entries(original)) {
    if (part !== 'ppt/slides/slide2.xml') assert.deepEqual(saved[part],bytes,part);
  }
  const xml = new TextDecoder().decode(saved['ppt/slides/slide2.xml']);
  assert.match(xml,/\bnumCol="2"\s+spcCol="184150"\s+rtlCol="1"/u);
  assert.match(xml,/\bvert="eaVert"/u);
  assert.match(xml,/<a:normAutofit\b[^>]*\/>/u);
  assert.match(xml,/<a:noAutofit\b[^>]*\/>/u);
  await reopenSavedOffice(name,surface);
  await single();
  await jump(2);
  await exists(clip(5),'clipping remains visible after reopen');
  await exists(box(2,4) + '[data-slide-text-fit="text-autofit"]','font fit mode reopens');
  await exists(box(2,8) + '[data-slide-text-direction="east-asian-vertical"]','native vertical writing reopens');
  assert.equal(await evaluate(`getComputedStyle(${ui(box(2,7))}).columnCount`),'2');
  await until(() => evaluate('!' + ui(clip(4))),'reopened font-fit text remains visible');
  assert.equal(await evaluate(ui(clip(7)) + ' === null'),true);
  await shot('checklist-pptx-45-native-text-flow-reopened');
  await jump(1);
  await verifyNativeTextFlow();
  await shot('checklist-pptx-45-cjk-bidi-and-vertical-reopened');
  await verifyVerticalColumns('reopen-and-navigate');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-45-text-flow-desktop-reopened.pptx'));
  }
  passed('PPTX-R037','PPTX-R038','PPTX-R039','PPTX-R040','PPTX-R041','PPTX-E161','PPTX-E163','PPTX-E164');
  await toggleMax(false);
}
