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

const directory = 'regressions/text-layout';
const tabsFile = 'p163-inline-tab-alignment.pptx';
const gridFile = 'p163-table-tab-alignment.pptx';
const anchorsFile = 'p164-text-body-anchors.pptx';
export const pptxSlideTabFixtures = [tabsFile, gridFile, anchorsFile].map(file => directory + '/' + file);
const stage = '.document-body .slide-surface';
const page = index => stage + '[data-document-page="' + index + '"]:not([hidden])';
const reader = '.document-reading-controls:not([hidden])';

export async function checkPptxSlideTabsDesktop({ activeDocument, evaluate, hit, host, mediaFixture, openOffice, passed,
  project, referenceDraft, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf }) {
  const manifest = JSON.parse(readFileSync(join(mediaFixture,'__echoink_document_fixtures__','pptx', directory,'text-layout-fixtures.json')));
  const read = async () => host.runtime.dispatch('document.preview', { id: await activeDocument() });
  const source = async title => (await read()).content.presentation.slides.find(slide => slide.id === title);
  const result = {};
  const present = (selector, label) => until(() => evaluate('Boolean(' + ui(selector) + ')'), label);
  const ready = () => evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true)))))');
  const edit = () => hit('edit the presentation', 'button.document-mode[aria-label="编辑"]');
  async function goTo(index, editing = false) {
    if (editing) await hit('select the source slide', '.office-nav [data-slide-number="' + index + '"]');
    else await valueOf('.slide-picker', String(index));
    await present(page(index), 'show slide ' + index);
    await ready();
  }
  async function single() {
    await hit('show single slide', reader + ' button[aria-label="单页查看"]');
    await hit('fit entire slide', reader + ' button[aria-label="适应整页"]');
  }
  const copy = file => {
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      copyFileSync(join(project, file), join(savedChecklistSamples, file));
    }
  };
  async function command(value) {
    const snap = await read();
    const updated = await host.runtime.dispatch('document.command', { id: snap.document.id, revision: snap.document.revision, command: value });
    assert.equal(updated.revision, snap.document.revision + 1);
  }
  function equalParts(file, before, changed) {
    const after = unzipSync(readFileSync(join(project, file)));
    assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
    assert.deepEqual(Object.keys(after).filter(name => !Buffer.from(after[name]).equals(before[name])), changed);
    return after;
  }
  const rangeFor = String.raw`(line, start, end) => {
    const walker = document.createTreeWalker(line, NodeFilter.SHOW_TEXT);
    const range = document.createRange();
    let offset = 0;
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (start >= offset && start < offset + node.length) range.setStart(node, start - offset);
      if (end > offset && end <= offset + node.length) {
        range.setEnd(node, end - offset);
        return range;
      }
      offset += node.length;
    }
    throw new Error('Range escapes text offsets ' + start + ',' + end);
  }`;
  const checkNear = (actual, expected, label, tolerance = 1.25) => assert.ok(Math.abs(actual - expected) < tolerance,
    label + ' has ' + actual + ' pt at target ' + expected + ' pt');
  async function geometry(index, selector, specimens) {
    await present(selector, 'native paragraph text is visible');
    await ready();
    return evaluate(`(() => {
      const paper = ${ui(page(index))}.getBoundingClientRect();
      const scale = paper.width * 12700 / ${manifest.unit.deckSizeEmu.width};
      const source = ${rangeFor};
      return Array.from(document.querySelectorAll(${JSON.stringify(selector)}), (line, index) => {
        const left = line.getBoundingClientRect().left;
        const text = line.textContent;
        const tokens = ${JSON.stringify(specimens)}[index].map(value => {
          const start = text.indexOf(value);
          if (start < 0) throw new Error('Missing expected rendered token ' + value);
          const r = source(line, start, start + value.length).getBoundingClientRect();
          return { value, left:(r.left-left)/scale, middle:((r.left+r.right)/2-left)/scale, right:(r.right-left)/scale,
            pageX:(r.left-paper.left)/scale, y:r.y };
        });
        return { text, tokens, origin:(left-paper.left)/scale, count:line.querySelectorAll('[data-slide-tab]').length,
          tabSize:parseFloat(getComputedStyle(line).tabSize)/scale, scale };
      });
    })()`);
  }
  async function checkShapeLayout(label) {
    const model = manifest.samples[tabsFile];
    const lines = page(2) + ' [data-slide-text-object="slide:5"] > .slide-text-box > .slide-text-paragraph';
    const values = [['L1','MID','RIGHT','.'],['ABC','XYZ'],['A','B','C'],['Direct','L1','MID'],['ONE','TWO']];
    const actual = await geometry(2, lines, values);
    const expectedText = model.paragraphs.map(row => row.sourceRuns.map(({text}, index) => text + (index === row.breakAfterRun ? '\n' : '')).join(''));
    assert.deepEqual(actual.map(line => line.text), expectedText);
    assert.deepEqual(actual.map(line => line.count), [4,2,0,0,2]);
    for (const line of actual) checkNear(line.origin, model.tabOriginPagePt, 'original text box margin');
    for (const [token, key, target] of [[0,'left',60],[1,'middle',126],[2,'right',190],[3,'left',250]]) {
      checkNear(actual[0].tokens[token][key], target, 'direct ' + key + ' stop');
    }
    checkNear(actual[1].tokens[0].left, 40, 'inherited left stop');
    checkNear(actual[1].tokens[1].right, 112, 'inherited right stop');
    for (const [index, token] of actual[2].tokens.entries()) checkNear(token.left, (index + 1) * 35, 'default stop');
    checkNear(actual[2].tabSize, 35, 'authored interval');
    assert.ok(actual[3].tokens[1].left < 60 && actual[3].tokens[1].left > actual[3].tokens[0].right + 8,
      'ordinary spaces exhibit regular glyph advance instead of the authored tab gap');
    for (const token of actual[4].tokens) checkNear(token.left, 78, 'hard break restores the original tab origin');
    assert.ok(actual[4].tokens[1].y > actual[4].tokens[0].y + 10);
    result[label] = actual;
    return { line:lines + ':first-of-type', actual };
  }

  await resize(1540, 950);
  await openOffice(tabsFile, stage);
  const before = unzipSync(readFileSync(join(project, tabsFile)));
  await single();
  await goTo(2);
  const pictured = await checkShapeLayout('shapeReader');
  await shot('pptx-p163-native-tab-reader');
  await resize(1280, 825);
  const smaller = await checkShapeLayout('shapeResized');
  assert.ok(smaller.actual[0].scale < pictured.actual[0].scale);
  await resize(1540, 950);
  await edit();
  await goTo(2, true);
  const editable = await checkShapeLayout('shapeEditor');
  const shape = (await source('257')).elements.find(({ id }) => id === '5');
  const start = shape.text.indexOf('MID') + 1, end = shape.text.indexOf('RIGHT') + 2;
  const text = shape.text.slice(start, end);
  assert.equal(text, 'ID\tRI');
  const selection = await evaluate(`(() => {
    const line = ${ui(editable.line)};
    const range = (${rangeFor})(line, ${start}, ${end});
    const selection = window.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
    const rect = range.getBoundingClientRect();
    line.dispatchEvent(new MouseEvent('contextmenu', { bubbles:true, cancelable:true, button:2, clientX:rect.left+7, clientY:rect.top+7 }));
    return selection.toString();
  })()`);
  assert.equal(selection, text);
  const docId = await activeDocument();
  await hit('add the native selection to the draft', '[role="menuitem"][aria-label="添加到会话"]');
  const reference = await until(async () => (await referenceDraft()).find(ref =>
    ref.documentId === docId && ref.anchor?.slideId === '257' && ref.anchor?.shapes?.includes('5')),
  'the rendered native reference captures the tab-spanning selection');
  assert.deepEqual(reference.anchor.range, { shapeId:'5', start, end });
  await command({ kind:'presentation.formatTextRange', slideId:'257', shapeId:'5', range:{start,end}, style:{italic:true} });
  await until(async () => (await source('257')).elements.find(({ id }) => id === '5').textBody.paragraphs[0].runs
    .filter(run => run.italic).map(run => run.text).join('') === text, 'the direct edit preserves text selection offsets');
  await saveDocument();
  equalParts(tabsFile, before, ['ppt/slides/slide2.xml']);
  await reopenSavedOffice(tabsFile, stage);
  await single();
  await goTo(2);
  await checkShapeLayout('shapeReopened');
  await shot('pptx-p163-native-tab-reopened');
  copy(tabsFile);
  await toggleMax(false);

  await openOffice(gridFile, stage);
  await single();
  await goTo(1);
  const cells = page(1) + ' td[data-slide-cell="6:cell:1:1"] .slide-table-paragraph';
  const checkTable = async label => {
    const actual = await geometry(1, cells, [['LEFT','RIGHT'],['B','C'],['LEFT','RIGHT']]);
    assert.deepEqual(actual.map(line => line.text), manifest.tableCrossCheck.paragraphs.map(row => row.text));
    assert.deepEqual(actual.map(line => line.count), [2,0,0]);
    const [left, right] = manifest.tableCrossCheck.paragraphs[0].stopTargetsPt;
    checkNear(actual[0].tokens[0].left, left, 'native merged-cell left stop');
    checkNear(actual[0].tokens[1].right, right, 'native merged-cell right stop');
    checkNear(actual[1].tokens[0].left, 36, 'merged-cell default first tab');
    checkNear(actual[1].tokens[1].left, 72, 'merged-cell default second tab');
    assert.ok(actual[2].tokens[0].left < 45, JSON.stringify(actual[2]));
    result[label] = actual;
  };
  await checkTable('tableRead');
  const originalTable = unzipSync(readFileSync(join(project, gridFile)));
  await edit();
  await goTo(1, true);
  const native = (await source('256')).elements.find(item => item.id === '6');
  await command({ kind:'presentation.setTableCellText', slideId:'256', shapeId:'6',
    cellId:native.rows[2].cells[0].id, paragraphs:[{runs:[{text:'V-32 checked'}]}] });
  await saveDocument();
  equalParts(gridFile, originalTable, ['ppt/slides/slide1.xml']);
  await reopenSavedOffice(gridFile, stage);
  await single();
  await goTo(1);
  await checkTable('tableReopened');
  await shot('pptx-p163-native-table-tab-reopened');
  copy(gridFile);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-text-layout-glyph-geometry.json'), JSON.stringify(result, null, 2) + '\n');
  passed('PPTX-P163');
  await toggleMax(false);

  await openOffice(anchorsFile, stage);
  await single();
  const checkAnchors = async (label, updated) => {
    const observations = [];
    for (const [index, specification] of manifest.samples[anchorsFile].pages.entries()) {
      await goTo(index + 1);
      const selectors = specification.shapes.map(({ id }) => page(index + 1) + ' [data-slide-text-object="slide:' + id + '"]');
      for (const selector of selectors) await present(selector, 'the text box is mounted');
      const vertical = specification.writingMode === 'eaVert';
      const actual = await evaluate(`(() => {
        const slide = ${ui(page(index + 1))}.getBoundingClientRect();
        const scale = slide.width * ${manifest.unit.emuPerPoint / manifest.unit.deckSizeEmu.width};
        const vertical = ${vertical};
        return ${JSON.stringify(selectors)}.map(selector => {
          const shape = document.querySelector(selector);
          const box = shape.querySelector('.slide-text-box');
          const children = vertical ? [...box.querySelectorAll('.slide-text-column')] : [box];
          return children.map(column => {
            const frame = column.getBoundingClientRect();
            const lines = [...column.querySelectorAll('.slide-text-paragraph')];
            const bounds = lines.map(line => line.getBoundingClientRect());
            const first = bounds[0], last = bounds.at(-1);
            return { texts:lines.map(line => line.textContent), laneWidth:frame.width/scale,
              lineSizes:bounds.map(bounds => (vertical ? bounds.width : bounds.height)/scale),
              styledLineHeights:lines.map(line => parseFloat(getComputedStyle(line).lineHeight)/scale),
              visible:vertical ? first.right <= frame.right + 0.1 && last.left >= frame.left - 0.1
                : first.top >= frame.top - 0.1 && last.bottom <= frame.bottom + 0.1,
              offset:(vertical ? frame.right-first.right : first.top-frame.top)/scale };
          });
        });
      })()`);
      for (const [position, authored] of specification.shapes.entries()) {
        for (const [column, actualColumn] of actual[position].entries()) {
          assert.deepEqual(actualColumn.texts, vertical ? specification.expectedColumnTextOrder[column] : specification.texts);
          assert.ok(actualColumn.visible, 'the first and last paragraph boxes fit inside the text lane');
          const emuPerPoint = manifest.unit.emuPerPoint;
          for (const height of actualColumn.styledLineHeights) checkNear(height, specification.lineHeightEmu / emuPerPoint, 'authored line height', .25);
          let expected = authored.expectedFirstLineTopFromShapeEmu / emuPerPoint;
          if (!vertical) for (const height of actualColumn.lineSizes) {
            checkNear(height, specification.lineHeightEmu / emuPerPoint, 'rendered paragraph with fixed line height', .25);
          }
          if (vertical) {
            checkNear(actualColumn.laneWidth, specification.laneWidthEmu / emuPerPoint, 'authored text lane width', .25);
            // Chromium's vertical line box can be wider than the computed line-height.
            const freeSpace = actualColumn.laneWidth - actualColumn.lineSizes.reduce((used, width) => used + width, 0);
            assert.ok(freeSpace > 0);
            const fraction = updated && position === 0 ? 1 : { t:0, ctr:.5, b:1 }[authored.sourceAnchor];
            expected = fraction * freeSpace;
          }
          checkNear(actualColumn.offset, expected, 'native text anchor ' + authored.sourceAnchor + ', column ' + column, .25);
        }
      }
      observations.push(actual);
      await shot('pptx-p164-anchors-' + label + '-' + (index + 1));
    }
    result['anchors-' + label] = observations;
  };
  await checkAnchors('original', false);
  const originalAnchors = unzipSync(readFileSync(join(project, anchorsFile)));
  await edit();
  await goTo(1, true);
  await command({ kind:'presentation.setTextBoxProperties', slideId:'256', shapeId:'6', properties:{ anchor:'bottom' } });
  await saveDocument();
  equalParts(anchorsFile, originalAnchors, ['ppt/slides/slide1.xml']);
  await reopenSavedOffice(anchorsFile, stage);
  await single();
  await checkAnchors('reopened', true);
  copy(anchorsFile);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-text-layout-glyph-geometry.json'), JSON.stringify(result, null, 2) + '\n');
  passed('PPTX-P164');
  await toggleMax(false);
}
