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
import { copyFileSync, mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const booklet = 'docx-31-yard-switchgear-booklet.docx';
const reversedBooklet = 'comparison-31-native-book-fold-reverse.docx';
const longRegister = 'docx-32-river-gate-asset-register.docx';
const navSource = 'docx-07-fields-drawing-math.docx';
export const navContentsFixture = 'sample1-note-special-stories-e2e.docx';

export const impositionFixtures = [booklet, reversedBooklet];
export const pageAssetFixtures = [longRegister];
export const paperNavFixtures = [navSource];

async function savePaperSample(context, name, surface) {
  const { activeDocument, host, hit, saveDocument, reopenSavedOffice, until, evaluate, ui, project, savedChecklistSamples } = context;
  await hit('edit the Word paper to check native save and reopen', 'button.document-mode[aria-label="编辑"]');
  const id = await activeDocument();
  const { content } = await host.runtime.dispatch('document.preview', { id });
  const protectedRuns = ['revision', 'field', 'drawing', 'math', 'ruby', 'noteReference', 'dynamicBlock', 'resourceId', 'image'];
  const source = content.word.blocks.find(block => block.type === 'paragraph' && /^\p{L}/u.test(block.text)
    && block.runs.every(run => protectedRuns.every(key => !run[key])));
  assert.ok(source);
  await host.runtime.dispatch('document.command', { id, command: {
    kind: 'word.setRunFormat', paragraphId: source.id, startOffset: 0, endOffset: 1, format: { color: '#3f751a' },
  } });
  await saveDocument();
  await reopenSavedOffice(name, surface);
  const paragraph = ui('.office-page [data-paragraph=' + JSON.stringify(source.id) + ']');
  await until(() => evaluate(`[...${paragraph}?.querySelectorAll('span') ?? []].some(span =>
    span.textContent === ${JSON.stringify(source.text[0])} && getComputedStyle(span).color === 'rgb(63, 117, 26)')`),
  'native compilation reopens and paints the saved first-character color');
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, name));
}

// Paper imposition preserves the source page identities at each thumbnail scale.
export async function checkDocxImposition(context) {
  const { openOffice, evaluate, until, shot, passed, hit, click, valueOf, toggleMax, resize, call, ui, tree } = context;
  const name = booklet;
  const reverse = reversedBooklet;
  const preview = '.word-print-preview[open]';
  const sheet = preview + ' .word-print-sheet > .word-print-paper';
  const thumb = preview + ' .word-print-thumbnail';
  const paperMode = preview + ' [data-word-print-layout]';
  const bookBinding = preview + ' [data-word-print-binding]';
  const thumbSize = preview + ' [data-word-print-thumb-size]';
  const finish = preview + ' [data-word-print-export-pdf]';
  const ready = () => evaluate(`Boolean(${ui(finish)}) && !${ui(finish)}.disabled`);
  const markers = ['CEDAR', 'SPRUCE', 'POPLAR', 'WILLOW', 'BIRCH', 'MAPLE'];
  const folios = ['vii', 'viii', 'ix', '31', '32', '33'];
  const plan = () => evaluate(`[...document.querySelectorAll(${JSON.stringify(sheet)})].map(side => ({
    label: side.dataset.wordPrintLabel,
    dimensions: [parseFloat(side.style.inlineSize) * .75, parseFloat(side.style.blockSize) * .75].map(Math.round),
    face: side.dataset.wordPrintFace || '',
    sources: side.dataset.wordPrintOutputSide
      ? [...side.querySelectorAll(':scope > [data-word-print-source]')].map(slot => Number(slot.dataset.wordPrintSource) || null)
      : [Number(side.dataset.wordPrintPage)],
    slots: [...side.querySelectorAll('.office-page')].map(page => [
      [...page.querySelectorAll('p')].find(paragraph => paragraph.textContent.startsWith('PANEL '))?.textContent.slice(6),
      page.querySelector('[data-word-page-field="PAGE"]')?.textContent,
    ]),
  }))`);
  const expectSides = async (sources, labels, dimensions, face = false) => {
    await until(async () => await ready() && JSON.stringify((await plan()).map(side => side.sources)) === JSON.stringify(sources),
      'Word print plan arranges the selected logical pages on the expected physical surfaces');
    assert.deepEqual(await plan(), sources.map((pages, index) => ({
      label: labels[index], dimensions, face: face ? index % 2 ? 'back' : 'front' : '',
      sources: pages, slots: pages.filter(Boolean).map(page => [markers[page - 1], folios[page - 1]]),
    })));
  };
  const thumbWidth = () => evaluate(`${ui(thumb + ' .word-print-thumbnail-frame')}.getBoundingClientRect().width`);
  const clickPrintPreview = () => hit('open Word print preview from the reading toolbar',
    '.document-reading-controls [aria-label="打印预览"]');
  const setRange = async value => {
    await valueOf(preview + ' [data-word-print-scope]', 'range');
    await evaluate(`(() => {
      const range = ${ui(preview + ' [data-word-print-range]')};
      range.value = ${JSON.stringify(value)};
      range.dispatchEvent(new Event('input'));
    })()`);
  };
  const capture = async (mode, labels, dimension) => {
    await evaluate(`(() => {
      window.__wordImpositionPdf = undefined;
      const original = URL.createObjectURL;
      const click = HTMLAnchorElement.prototype.click;
      const files = new Map();
      URL.createObjectURL = function(blob) {
        const url = original.call(this, blob);
        if (blob.type === 'application/pdf') files.set(url, blob);
        return url;
      };
      HTMLAnchorElement.prototype.click = function() {
        const blob = files.get(this.href);
        if (!blob || !this.download.endsWith('.pdf')) return click.call(this);
        URL.createObjectURL = original;
        HTMLAnchorElement.prototype.click = click;
        const data = new FileReader();
        data.addEventListener('load', () => { window.__wordImpositionPdf = data.result.split(',')[1] });
        data.readAsDataURL(blob);
      };
    })()`);
    await click(finish);
    await until(() => evaluate('Boolean(window.__wordImpositionPdf)'), 'Word paper export generates native PDF bytes');
    const bytes = Buffer.from(await evaluate('window.__wordImpositionPdf'), 'base64');
    assert.ok(bytes.subarray(0, 5).equals(Buffer.from('%PDF-')));
    const { parsePdfDocumentModel } = await import(pathToFileURL(join(tree,
      'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentModel.js')).href);
    const { extractPdfPageLabels } = await import(pathToFileURL(join(tree,
      'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfPageLabelStructure.js')).href);
    const pdf = parsePdfDocumentModel(bytes);
    const pages = pdf.getPages();
    assert.equal(pages.length, labels.length);
    assert.deepEqual((extractPdfPageLabels(pdf).pageLabels.length ? extractPdfPageLabels(pdf).pageLabels.map(page => page.label)
      : pages.map((_, index) => String(index + 1))), labels);
    assert.deepEqual(pages.map(({ mediaBox }) => {
      const [left, bottom, right, top] = mediaBox;
      return [right - left, top - bottom].map(Math.round);
    }), labels.map(() => dimension));
    const directory = process.env.MOKREW_WORD_IMPOSITION_PDFS;
    if (directory) {
      mkdirSync(directory, { recursive: true });
      writeFileSync(join(directory, mode + '.pdf'), bytes);
    }
  };
  const portrait = [612, 792];
  const landscape = [792, 612];
  const left = [[null,1], [2,null], [6,3], [4,5]];
  const right = [[1,null], [null,2], [3,6], [5,4]];
  const one = [[1], [2], [3], [4], [5], [6]];
  const bookletLabels = ['1F', '1B', '2F', '2B'];
  await resize(1536, 960);
  const surface = '.office-page[data-document-page="6"]';
  await openOffice(name, surface);
  await savePaperSample(context, name, surface);
  await clickPrintPreview();
  await expectSides(one, folios, portrait);
  await until(() => evaluate(`Boolean(${ui(thumb + ' .word-print-thumbnail-paper .office-page')})`),
    'visible thumbnail contains the actual Word page');
  const raw = await plan();
  assert.equal(await thumbWidth(), 100);
  await valueOf(thumbSize, '64');
  await until(async () => await thumbWidth() === 64, 'small thumbnail width applied');
  await valueOf(thumbSize, '144');
  await until(async () => await thumbWidth() === 144, 'large thumbnail width applied');
  assert.deepEqual(await plan(), raw, 'thumbnail scale changes do not replace the print paper plan');
  await evaluate(`${ui(thumb + '[data-word-print-thumbnail="0"]')}.focus()`);
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'ArrowDown', code: 'ArrowDown', windowsVirtualKeyCode: 40 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'ArrowDown', code: 'ArrowDown', windowsVirtualKeyCode: 40 });
  assert.equal(await evaluate('document.activeElement.dataset.wordPrintThumbnail'), '1');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
  await until(() => evaluate(`${ui(thumb + '[data-word-print-thumbnail="1"]')}.getAttribute('aria-current') === 'page'
    && ${ui(preview + ' .word-print-sheets')}.scrollTop > 0`), 'keyboard activation scrolls to the chosen paper side');
  await valueOf(paperMode, 'booklet');
  await expectSides(left, bookletLabels, landscape, true);
  assert.equal(await evaluate(`${ui(preview + ' [data-word-print-duplex]')}?.value`), 'shortEdge');
  await valueOf(thumbSize, '100');
  await click(thumb + '[data-word-print-thumbnail="0"]');
  await shot('checklist-docx-31-left-booklet');
  await capture('booklet-left', bookletLabels, landscape);
  await valueOf(bookBinding, 'right');
  await expectSides(right, bookletLabels, landscape, true);
  await capture('booklet-right', bookletLabels, landscape);
  await valueOf(bookBinding, 'left');
  await setRange('2,4-6');
  await expectSides([[6,2],[4,5]], ['1F','1B'], landscape, true);
  await capture('booklet-subset', ['1F','1B'], landscape);
  await valueOf(preview + ' [data-word-print-scope]', 'all');
  await valueOf(paperMode, 'two');
  await expectSides([[1,2],[3,4],[5,6]], ['1','2','3'], landscape);
  await capture('two-per-side', ['1','2','3'], landscape);
  await valueOf(paperMode, 'four');
  await expectSides([[1,2,3,4],[5,6,null,null]], ['1','2'], portrait);
  await capture('four-per-side', ['1','2'], portrait);
  await resize(640, 720);
  await until(() => evaluate(`getComputedStyle(${ui(preview + ' .word-print-preview-body')}).flexDirection === 'column'`),
    'the thumbnail rail stays usable in the narrow layout');
  await valueOf(thumbSize, '64');
  await until(async () => await thumbWidth() === 64, 'small thumbnails remain usable in the narrow layout');
  await click(thumb + '[data-word-print-thumbnail="1"]');
  await until(() => evaluate(`${ui(thumb + '[data-word-print-thumbnail="1"]')}.getAttribute('aria-current') === 'page'`),
    'narrow thumbnail selection highlights the active print side');
  await shot('checklist-docx-31-four-up-thumbnails');
  await resize(1536, 960);
  await valueOf(paperMode, 'single');
  await expectSides(one, folios, portrait);
  assert.deepEqual(await plan(), raw, 'returning to one-page print reuses the original logical pagination');
  await click(preview + ' [aria-label="关闭"]');
  await toggleMax(false);
  await openOffice(reverse, '.office-page[data-document-page="6"]');
  await clickPrintPreview();
  await expectSides(right, bookletLabels, landscape, true);
  assert.equal(await evaluate(`${ui(paperMode)}.value`), 'booklet');
  assert.equal(await evaluate(`${ui(bookBinding)}.value`), 'right');
  await click(preview + ' [aria-label="关闭"]');
  passed('DOCX-R069', 'DOCX-R072');
  await toggleMax(false);
  await resize(1280, 900);
}

// Font and image availability belongs to each mounted paper.
export async function checkDocxPageAssets(context) {
  const { openOffice, evaluate, until, shot, passed, hit, click, pressEnter, valueOf, toggleMax, resize, ui } = context;
  const name = longRegister;
  await evaluate(`(() => {
    const delegate = window.__docx32Fetch = window.fetch.bind(window);
    window.__docx32Assets = [];
    window.fetch = (url,init) => {
      const request = typeof init?.body === 'string' && init.body.startsWith('{') ? JSON.parse(init.body) : undefined;
      if (request?.action === 'document.resource') {
        const name = request.args.resource;
        window.__docx32Assets.push(name);
        const hits = window.__docx32Assets.filter(item=>item===name).length;
        if ((name === 'word/media/image62.png' && hits === 1) || (name === 'word/fonts/facet-101.odttf' && hits === 2)) {
          return Promise.resolve(new Response(JSON.stringify({error:'Synthetic one-page image failure'}),{
            status:503,headers:{'Content-Type':'application/json'},
          }));
        }
      }
      return delegate(url,init);
    };
  })()`);
  await resize(1536, 960);
  const paper = page => '.office-page[data-document-page="' + page + '"]';
  const pageNumber = '.page-controls input[type="number"]';
  const body = '.document-body[role="document"]';
  const inspect = () => evaluate(`(() => {
    const body = document.querySelector(${JSON.stringify(body)});
    const papers = [...body.querySelectorAll('.office-page[data-document-page]')];
    const assets = window.__docx32Assets;
    const live = papers.filter(page => page.querySelector('p[data-paragraph]'));
    return {
      physical: papers.length,
      attached: live.map(page => Number(page.dataset.documentPage)),
      labels: [0,41,61,82,122].map(index => papers[index].dataset.pageLabel),
      sizes: [0,41,61,82,122].map(index => [papers[index].style.inlineSize,papers[index].style.minBlockSize]),
      visible: papers.filter(page => page.querySelector('img[src]')?.naturalWidth).map(page=>Number(page.dataset.documentPage)),
      state: papers.map(page => page.dataset.wordPageAssets ?? ''),
      images: assets.filter(path => path.includes('/media/')).map(path => Number(path.match(/image([0-9]+)\.png/u)[1])),
      fonts: assets.filter(path => path.includes('facet-')).length,
      paintFonts: assets.filter(path => path.includes('facet-')).slice(123).map(path => Number(path.match(/facet-([0-9]+)/u)[1])),
      actualFaces: [...document.fonts].filter(face => face.family.includes('mokrew Word Font')).length,
      text: Array.from(live, paper => paper.innerText.match(/End of register record RG-([0-9]+)/u)?.[1]),
      extent: body.scrollHeight,
    };
  })()`);
  const ready = page => until(() => evaluate(`Boolean(${ui(paper(page) + '[data-word-page-assets=ready] img[src]')}?.naturalWidth)`), 'Word image painted ' + page);
  await openOffice(name,paper(123));
  await valueOf('.word-zoom-controls input[data-zoom]','100%');
  await until(() => evaluate(`${ui(paper(1))}?.style.getPropertyValue('--word-page-zoom') === '1'`), 'Word long-document zoom has settled');
  await ready(1);
  await ready(2);
  const first = await inspect();
  assert.equal(first.physical,123);
  assert.equal(first.fonts,123 + first.paintFonts.length);
  assert.ok(first.paintFonts.includes(1) && first.paintFonts.includes(2) && first.paintFonts.every(page => page <= 4));
  assert.equal(first.actualFaces, first.attached.length);
  assert.ok(first.attached.length <= 4 && first.visible.includes(1) && first.visible.includes(2));

  assert.ok(first.images.includes(1) && first.images.includes(2) && first.images.every(page => page <= 4));
  assert.deepEqual(first.labels,['356','701','721','1201','1241']);
  await valueOf(pageNumber,'62');
  await until(() => evaluate(`Boolean(${ui(paper(62) + '[data-word-page-assets=failed] .word-page-retry')})`), 'one failed Word page offers retry');
  await ready(61);
  await ready(63);
  const failed = await inspect();

  assert.equal(failed.state[61], 'failed');
  assert.equal(failed.state.filter(state => state === 'failed').length, 1);
  assert.ok(!failed.attached.includes(1) && !failed.visible.includes(62));
  assert.equal(failed.actualFaces, failed.attached.length);
  assert.deepEqual(failed.images.filter(page => page >= 61 && page <= 63).sort(),[61,62,63]);
  assert.equal(failed.images.includes(123),false);
  assert.ok([61,62,63].every(page => failed.paintFonts.includes(page)) && !failed.paintFonts.includes(123));
  await shot('docx-32-retry');
  await click(paper(62) + ' .word-page-retry');
  await ready(62);
  const recovered = await inspect();
  assert.deepEqual(recovered.images.filter(page => page >= 61 && page <= 63).sort(),[61,62,62,63]);
  assert.ok(recovered.text.includes('062'));
  await valueOf(pageNumber,'101');
  await until(() => evaluate(`Boolean(${ui(paper(101) + '[data-word-page-assets=failed] .word-page-retry')} && ${ui(paper(101) + ' img[src]')}?.naturalWidth)`), 'failed embedded paint font leaves its page picture available');
  await ready(100);
  await ready(102);
  const fontFailure = await inspect();
  assert.equal(fontFailure.state.filter(state => state === 'failed').length,1);
  assert.equal(fontFailure.actualFaces,fontFailure.attached.length - 1);
  await click(paper(101) + ' .word-page-retry');
  await ready(101);
  const fontRecovery = await inspect();
  assert.deepEqual(fontRecovery.paintFonts.filter(page => page === 101),[101,101]);
  assert.deepEqual(fontRecovery.images.filter(page => page === 101),[101]);
  assert.equal(fontRecovery.actualFaces,fontRecovery.attached.length);
  await evaluate(`(() => { const body=${ui(body)}; body.scrollTop = body.scrollHeight })()`);
  await until(() => evaluate(`${ui(pageNumber)}.value === '123'`), 'Word continuous viewport ends on page 123');
  await ready(123);
  await ready(122);
  const end = await inspect();

  assert.equal(end.physical,123);
  assert.equal(end.extent,first.extent);
  assert.equal(end.actualFaces,end.attached.length);
  assert.ok(end.attached.length <= 4 && !end.attached.includes(1) && !end.attached.includes(62));
  assert.ok(end.visible.includes(123) && end.visible.includes(122));
  assert.ok(await evaluate(`!${ui(paper(62) + ' img')} && !${ui(paper(62) + ' [data-paragraph]')}`));
  await shot('docx-32-windowed-end');
  await click('.document-reading-controls button[aria-label="文档导航"]');
  await click('[data-word-bookmark="register_042"]');
  await ready(42);
  assert.equal(await evaluate(`${ui(pageNumber)}.value`),'42');
  const book = await inspect();
  assert.ok(book.attached.includes(42) && !book.attached.includes(123));
  const search = '.document-reading-controls input[type="search"]';
  await pressEnter(search,'End of register record RG-123');
  await until(() => evaluate(`${ui(pageNumber)}.value === '123' && window.getSelection().toString() === 'End of register record RG-123'`), 'Word full-document search jumps into reclaimed page and selects original text');
  await ready(123);
  await pressEnter(search,'End of register record');
  await until(() => evaluate(`${ui(pageNumber)}.value === '1' && window.getSelection().toString() === 'End of register record'`), 'Word find starts from the native first page');
  await valueOf(pageNumber,'83');
  await ready(83);
  await pressEnter(search,'End of register record');
  await until(() => evaluate(`${ui(pageNumber)}.value === '2' && window.getSelection().toString() === 'End of register record'`), 'Word find cursor survives evicting the previous match');
  await valueOf(pageNumber,'123');
  await ready(123);
  const preview = 'dialog.word-print-preview[open]';
  await hit('Word print range remains available after parking reader pages', '.document-reading-controls [aria-label="打印预览"]');
  await valueOf(preview + ' [data-word-print-scope]','range');
  await evaluate(`(() => {
    const range = ${ui(preview + ' [data-word-print-range]')};
    range.value = '42,123';
    range.dispatchEvent(new Event('input'));
  })()`);
  await until(() => evaluate(`!${ui(preview + ' [data-word-print-export-pdf]')}?.disabled
    && ${ui(preview + ' .word-print-status')}?.textContent === '2 / 123'`),'selected physical pages are prepared for native PDF output');
  assert.deepEqual(await evaluate(`[...${ui(preview + ' .word-print-sheets')}.querySelectorAll('[data-word-print-page]')].map(page =>
    [page.dataset.wordPrintPage,page.dataset.wordPrintLabel,Boolean(page.querySelector('img')?.naturalWidth)])`), [['42','701',true],['123','1241',true]]);
  await evaluate(`(() => {
    const original = URL.createObjectURL;
    const click = HTMLAnchorElement.prototype.click;
    const files = new Map();
    URL.createObjectURL = function(blob) {
      const url = original.call(this,blob);
      if (blob.type === 'application/pdf') files.set(url,blob);
      return url;
    };
    HTMLAnchorElement.prototype.click = function() {
      const blob = files.get(this.href);
      if (!blob || !this.download.endsWith('.pdf')) return click.call(this);
      URL.createObjectURL = original;
      HTMLAnchorElement.prototype.click = click;
      const reader = new FileReader();
      reader.onload = () => { window.__docx32Output = reader.result.split(',')[1] };
      reader.readAsDataURL(blob);
    };
  })()`);
  await click(preview + ' [data-word-print-export-pdf]');
  await until(() => evaluate('Boolean(window.__docx32Output)'),'native DOCX range PDF bytes');
  const pdf = Buffer.from(await evaluate('window.__docx32Output'),'base64');
  assert.ok(pdf.subarray(0,5).equals(Buffer.from('%PDF-')));
  const output = process.env.MOKREW_DOCX_LONG_PDF;
  if (output) writeFileSync(output,pdf);
  await evaluate(`${ui(preview)}.close()`);
  await until(async () => { const afterPrint=await inspect(); return afterPrint.actualFaces === afterPrint.attached.length },'closing print reclaims non-reader fonts');
  await evaluate('window.fetch=window.__docx32Fetch; delete window.__docx32Fetch');
  const compact = ({state, ...value}) => value;
  console.log(JSON.stringify({first:compact(first), failed:compact(failed), recovered:compact(recovered), failedFont:compact(fontFailure), recoveredFont:compact(fontRecovery), end:compact(end), bookmarked:compact(book)}));
  await savePaperSample(context, name, paper(123));
  passed('DOCX-R073', 'DOCX-R074', 'DOCX-R075', 'DOCX-V102');
  await toggleMax(false);
  await resize(1280, 900);
}

export async function checkDocxPaperNavigation(context) {
  const { openOffice, activeDocument, evaluate, until, shot, passed, hit, toggleMax, resize, ui, host } = context;
  const selectionView = '.document-body';
  const note = '.word-note-marker';
  const navigator = '.document-reading-controls button[aria-label="文档导航"]';
  const visible = expression => evaluate(`(() => {
    const target = ${expression};
    const body = ${ui(selectionView)};
    if (!target || !body) return false;
    const viewport = body.getBoundingClientRect(), bounds = target.getBoundingClientRect();
    return bounds.height > 0 && bounds.top >= viewport.top && bounds.bottom <= viewport.bottom;
  })()`);
  await resize(1536, 960);
  await openOffice(navSource, note);
  await savePaperSample(context, navSource, note);
  await evaluate(`${ui(note)}.closest('p').scrollIntoView({ block: 'center' })`);
  const width = await evaluate(ui(selectionView) + '.clientWidth');
  await resize(760, 900);
  await until(async () => await evaluate(ui(selectionView) + '.clientWidth') < width - 500
    && await visible(ui(note) + '?.closest("p")'), 'the same source paragraph remains in view after shrinking the Dock');
  await shot('docx-07-preserved-paragraph-in-narrow-dock');
  await resize(1536, 960);
  await hit('show the current Word document navigation pane', navigator);
  await hit('show the native QAChart bookmark', '.office-nav [data-word-bookmark="QAChart"]');
  await until(() => evaluate('getSelection().toString() === "校准趋势图"'), 'the bookmark selects its exact source characters');
  await shot('docx-07-native-bookmark-reopened');
  passed('DOCX-R013', 'DOCX-R018');
  await hit('hide Word document navigation', navigator);
  await toggleMax(false);

  const toc = 'a[data-word-bookmark-ref="_Toc359077852"]';
  await openOffice(navContentsFixture, '.office-page ' + toc);
  await savePaperSample(context, navContentsFixture, '.office-page ' + toc);
  const id = await activeDocument();
  const { content } = await host.runtime.dispatch('document.preview', { id });
  const destination = content.word.bookmarks.find(item => item.name === '_Toc359077852');
  assert.ok(destination?.startParagraphId);
  const heading = ui('.office-page [data-paragraph=' + JSON.stringify(destination.startParagraphId) + ']');
  await hit('follow the authored table-of-contents link', toc);
  await until(async () => await evaluate(heading + '?.textContent.trim() === "Text Formatting"') && await visible(heading),
    'the actual Word link scrolls the rendered destination heading into view');
  await shot('docx-contents-heading-reopened');
  passed('DOCX-R016');
  await toggleMax(false);
  await resize(1280, 900);
}
