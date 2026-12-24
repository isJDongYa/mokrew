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
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t010Fixtures = ['docx-02-mixed-sections.docx', 'docx-30-actuator-release-print-layout.docx'];

const ribbon = '.document-ribbon:not([hidden])';
const action = label => ribbon + ' button[aria-label="' + label + '"]';
const paper = '.document-body .office-page';
const dialog = 'dialog.word-print-preview[open]';
const sheets = dialog + ' .word-print-sheets';
const preview = sheets + ' > .word-print-sheet > .word-print-paper';
const nav = dialog + ' .word-print-navigation';
const field = nav + ' [data-word-print-zoom]';
const pageNumber = nav + ' input[type="number"]';
const thumb = dialog + ' [data-word-print-thumbnail]';
const card = page => thumb + '[data-word-print-thumbnail="' + (page - 1) + '"]';
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');

export async function checkDocxT010(context) {
  const { resize, mouseClick, evaluate, ui, shot, until, project, mediaFixture, toggleMax, passed } = context;
  const { scenario, word, observe, clickGlyph, status, cursor, press, typing, record } = localDocxDriver(context);
  const settled = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const click = async selector => {
    await observe(selector);
    await mouseClick(selector);
  };
  const enterValue = async (selector, value) => {
    await click(selector);
    await evaluate(ui(selector) + '.select()');
    await typing(value);
    await press('Enter', 'Enter', 13);
  };
  const position = async () => ({
    cursor: await cursor(),
    view: await evaluate(`(() => {
      const body = document.querySelector('.document-body');
      return [body.scrollTop, body.scrollLeft, document.querySelector('.word-zoom-controls input[data-zoom]').value];
    })()`),
  });
  const pages = selector => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(selector)}), page => {
    const content = page.querySelector('.office-page') ?? page;
    return { page: Number(page.dataset.documentPage ?? page.dataset.wordPrintPage),
      label: page.dataset.pageLabel ?? page.dataset.wordPrintLabel, section: content.dataset.section,
      size: [page.style.inlineSize, page.style.blockSize || page.style.minBlockSize].map(s => Math.round(parseFloat(s) * .75)),
      firstParagraph: content.querySelector('.word-section-flow p[data-paragraph]')?.dataset.paragraph };
  })`);
  const active = () => evaluate(`Number(${ui(thumb+'[aria-current="page"]')}?.dataset.wordPrintThumbnail) + 1`);
  const verifyPage = async page => {
    await until(async () => await active() === page && await evaluate(`(() => {
      const root = ${ui(sheets)}.getBoundingClientRect();
      const frame = ${ui(preview + '[data-word-print-page="' + page + '"]')}.getBoundingClientRect();
      return frame.top < root.bottom && frame.bottom > root.top && frame.left < root.right && frame.right > root.left;
    })()`), 'show physical page ' + page + ' and select its thumbnail');
    assert.equal(await evaluate(ui(pageNumber) + '.valueAsNumber'), page);
  };

  await resize(1760, 1002);
  for (const name of t010Fixtures) {
    const id = 't010-' + name.slice(5, 7);
    const source = join(mediaFixture, '__echoink_document_fixtures__', 'docx', name);
    const digest = hash(source);
    const copy = join(project, name);
    assert.equal(hash(copy), digest);
    await scenario(name);
    const start = await status();
    assert.equal(start.path, copy);
    const doc = await word();
    const section = doc.sections[1];
    assert.equal(section.pageLayout.orientation, 'landscape');
    const target = doc.blocks[section.startBlockIndex].id;
    await click(ribbon + ' [data-office-tab=view]');
    // Both originals use the default page grid, so only table and editing guides are available.
    assert.ok(doc.sections.every(s => s.pageLayout.grid.type === 'default'));
    await observe(action('页面网格线') + ':disabled');
    const guides = ['表格网格线','标尺','显示格式标记'];
    for (const label of guides) {
      const button = action(label);
      if (await evaluate(ui(button) + '.ariaPressed !== "true"')) await click(button);
      await observe(button + '[aria-pressed="true"]');
    }
    await observe('.document-body .word-format-mark');
    await observe('.word-ruler-x:not([hidden])');
    await clickGlyph(paper + ' p[data-paragraph="' + target + '"]', 2);
    await settled();
    const before = await position();
    assert.equal(before.cursor?.id, target);
    const current = before.cursor.page;
    const reading = await pages(paper);
    assert.ok(current > 1 && current < reading.length);
    assert.equal(reading[current - 1].section, section.id);
    assert.ok(reading[current - 1].size[0] > reading[current - 1].size[1]);
    await shot(id + '-editing');
    await click(action('打印预览'));
    await observe(dialog + '[aria-label="打印预览"] [data-word-print]:enabled');
    const printed = await pages(preview);
    const opened = await active();
    record(id, name, {name, digest, before, reading, printed, opened});
    await shot(id + '-preview');
    assert.deepEqual(printed, reading);
    const labels = name === t010Fixtures[0] ? ['1','2','3'] : ['iii','iv','21','22','105'];
    assert.deepEqual(printed.map(p => p.label), labels);
    assert.deepEqual(printed.map(p => p.size), printed.map(p => {
      const layout = doc.sections.find(s => s.id === p.section).pageLayout;
      return [layout.width, layout.height];
    }));
    assert.equal(opened, current);
    await verifyPage(current);
    assert.equal(await evaluate(ui(dialog + ' .word-print-status') + '.textContent'), printed.length + ' / ' + reading.length);
    assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(thumb) + ').length'), printed.length);
    const controls = nav + ' .page-controls';
    const previous = controls + ':has(input[type=number]) button:first-child';
    const next = controls + ':has(input[type=number]) button:last-child';
    await click(previous + ':enabled');
    await verifyPage(current - 1);
    await click(next + ':enabled');
    await verifyPage(current);
    const scale = async () => {
      const info = await evaluate(`(() => {
        const node = ${ui(preview + '[data-word-print-page="' + current + '"]')};
        return { percent: ${ui(field)}.value, width: node.getBoundingClientRect().width,
          scale: node.getBoundingClientRect().width / parseFloat(node.style.inlineSize),
          overflow: ${ui(sheets)}.scrollWidth - ${ui(sheets)}.clientWidth };
      })()`);
      assert.equal(info.percent, Math.round(info.scale * 100) + '%');
      await verifyPage(current);
      return info;
    };
    const initialScale = await scale();
    await enterValue(field, '125%');
    const enlarged = await scale();
    assert.ok(enlarged.width > initialScale.width && enlarged.overflow > 0);
    assert.equal(enlarged.percent, '125%');
    await shot(id + '-zoom');
    const zoom = controls + ':has([data-word-print-zoom])';
    await click(zoom + ' button:first-child');
    assert.equal((await scale()).percent, '115%');
    await click(zoom + ' input[type=range] + button');
    assert.equal((await scale()).percent, '125%');
    const slider = zoom + ' input[type=range]';
    await click(slider);
    await press('Home', 'Home', 36);
    const minimum = await scale();
    assert.equal(minimum.percent, '10%');
    await observe(zoom + ' button:first-child:disabled');
    await press('End', 'End', 35);
    const maximum = await scale();
    assert.equal(maximum.percent, '400%');
    await observe(slider + ' + button:disabled');
    await click(field + ' + button');
    assert.equal((await scale()).percent, '100%');
    await click(field + ' + button + button');
    const widthFit = await scale();
    assert.ok(widthFit.overflow <= 1 && widthFit.width > initialScale.width);
    await click(zoom + ' button:last-child');
    const restored = await scale();
    assert.deepEqual(restored, initialScale);
    assert.deepEqual(await pages(preview), printed);
    const zoomLevels = {initialScale, enlarged, minimum, maximum, widthFit, restored};
    const visited = [];
    for (const page of printed) {
      const control = card(page.page);
      await evaluate(ui(control) + '.scrollIntoView({block:"nearest", inline:"nearest"})');
      await observe(control + ' .word-print-thumbnail-paper .office-page');
      assert.equal(await evaluate(ui(control + ' .word-print-thumbnail-label') + '.textContent'), page.label);
      await click(control);
      await verifyPage(page.page);
      assert.equal(await evaluate(ui(nav + ' .word-print-orientation') + '.textContent'),
        page.size[0] > page.size[1] ? '横向' : '纵向');
      assert.equal(await evaluate(ui(previous) + '.disabled'), page.page === 1);
      assert.equal(await evaluate(ui(next) + '.disabled'), page.page === printed.length);
      visited.push(await active());
    }
    const artifacts = await evaluate(`(() => {
      const dialog = ${ui(dialog)};
      return {
        controls: dialog.querySelectorAll('.word-format-mark,.word-ruler-x,.word-ruler-y,[data-word-borderless],.word-story-editor-controls,[data-word-child-selected],[contenteditable=true],.word-picture-handles,.word-paragraph-overlay').length,
        grid: [...dialog.querySelectorAll('[data-word-grid-pitch]')].some(n => getComputedStyle(n).backgroundImage.includes('repeating-linear-gradient')),
      };
    })()`);
    assert.deepEqual(artifacts, {controls:0, grid:false});
    await shot(id + '-last');
    await enterValue(pageNumber, '1');
    await verifyPage(1);
    if (name === t010Fixtures[0]) await press('Escape', 'Escape', 27);
    else await click(dialog + ' button[aria-label="关闭"]');
    await until(() => evaluate('!' + ui(dialog)), 'close print preview');
    await settled();
    const after = await position();
    record(id, name, {name, digest, before, reading, printed, opened, visited, zoomLevels, artifacts, after});
    await shot(id + '-return');
    assert.deepEqual(after, before);
    for (const label of guides) await observe(action(label) + '[aria-pressed="true"]');
    const end = await status();
    for (const key of ['revision','path','cursor','dirty']) assert.equal(end[key], start[key]);
    assert.equal(hash(source), digest);
    assert.equal(hash(copy), digest);
    await toggleMax(false);
  }
  passed('DOCX-T-010');
}
