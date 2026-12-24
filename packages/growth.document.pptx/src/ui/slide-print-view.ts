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
import { type PresentationPrintSettings as PrintSettings } from './pptx-publish.js';
import { mountSlideGuides } from './slide-canvas-geometry.js';
import { configureHandoutGrid } from './slide-handout-layout.js';
import { waitForSlideBackgrounds } from './slide-background.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { exportOfficePdf, printOfficePages, printWithDevice } from '@mokrew/document/ui/office-print';
import type { PrintablePage } from '@mokrew/workbench/ui/values';
import { slideComments } from './slide-comments.js';
import { slideTitle } from './slide-navigation.js';
import { createNoteDraftText, noteDraftParagraphs, sameNoteParagraphs, slideNoteIssue, slideNoteParagraphs, updateBreaks } from './slide-notes-pane.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const layouts: readonly [string, Caption][] = [
  ['slides', ['每页一张幻灯片', 'One slide per page']],
  ['notes', ['备注页', 'Notes pages']], ['outline', ['大纲', 'Outline']],
  ...[1, 2, 3, 4, 6, 9].map((count): [string, Caption] => [
    'handouts' + count, [`讲义 · 每页 ${count} 张`, `Handouts · ${count} slides per page`],
  ]),
];
const colors: readonly [string, Caption][] = [
  ['clr', ['彩色', 'Color']], ['gray', ['灰度', 'Grayscale']], ['bw', ['黑白', 'Black and white']],
];

type PrintSlide = { slide: Fields; index: number };
type PaperSize = { width: number; height: number };
type PrintOptions = {
  name: string;
  presentation: Fields;
  renderSlide: (slide: Fields) => HTMLElement;
  renderPrintImage: (slideId: string, signal: AbortSignal) => Promise<{ base64: string; hash: string; limitations: string[] }>;
  writeSettings?: (settings: PrintSettings) => Promise<void>;
};

function selectedPages(value: string, total: number): Set<number> | undefined {
  if (!value.trim()) return undefined;
  const indices = new Set<number>();
  for (const field of value.split(/[,，]/u)) {
    const match = /^\s*(\d+)(?:\s*[-–]\s*(\d+))?\s*$/u.exec(field);
    if (!match) throw new RangeError('invalid-slide-print-range');
    const start = Number(match[1]), end = Number(match[2] ?? match[1]);
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 1 || end < start || end > total) {
      throw new RangeError('invalid-slide-print-range');
    }
    for (let index = start; index <= end; index++) indices.add(index);
  }
  return indices;
}

function dimensions(size: Fields, fallback: [number, number]): PaperSize {
  return { width: numeric(size.width) || fallback[0], height: numeric(size.height) || fallback[1] };
}

function paintPage(paper: HTMLElement, index: number, color: string, size: PaperSize): PrintablePage {
  const width = size.width / 9525, height = size.height / 9525;
  paper.classList.add('office-slide-print-paper');
  paper.dataset.slidePrintPaper = String(index + 1);
  paper.dataset.slidePrintColor = color;
  // Re-parsing a serialized inline style on a hidden sheet can round
  // 1279.967979px to 1279.97px, changing text measured in container units.
  // Keep fractional lengths as raw CSS tokens through cloneNode for print.
  const length = (axis: string, value: number) => {
    if (Number.isInteger(value)) return value + 'px';
    paper.style.setProperty('--pptx-paper-' + axis, value + 'px');
    return 'var(--pptx-paper-' + axis + ')';
  };
  paper.style.inlineSize = length('width', width);
  paper.style.blockSize = length('height', height);
  paper.style.margin = '0 auto';
  if (!paper.style.background) paper.style.backgroundColor = 'white';
  if (color !== 'clr') paper.style.filter = color === 'gray' ? 'grayscale(1)' : 'grayscale(1) contrast(2)';
  return { node: paper, width, height };
}

function masterCanvas(master: Fields, size: { width: number; height: number }, render: PrintOptions['renderSlide'], paperNumber: number): HTMLElement {
  const scheme = object(master.headerFooter);
  const elements = records(master.elements).filter(shape => scheme[stringValue(object(shape.placeholder).type)] !== false);
  return render({ ...master, ...size, elements, paperNumber });
}

const placeholderRole = (shape: Fields) => stringValue(object(shape.placeholder).type);
const positioned = (bounds: Fields) => numeric(bounds.width) > 0 && numeric(bounds.height) > 0;

function notesCanvas(slide: Fields, master: Fields | undefined, size: { width: number; height: number },
  render: PrintOptions['renderSlide'], allowTextFallback = true): HTMLElement {
  const notes = object(slide.notes);
  const fields = ['dt', 'sldNum', 'hdr', 'ftr'];
  const active = object(master?.headerFooter);
  const hidden = new Set(records(master?.elements).filter(e => e.hidden === true).map(placeholderRole).filter(Boolean));
  const elements = records(notes.elements).filter(element => !hidden.has(placeholderRole(element)) && active[placeholderRole(element)] !== false);
  const missing = new Set(fields.filter(role => active[role] !== false && !elements.some(element => placeholderRole(element) === role)));
  const masterElements = records(master?.elements);
  const inherited = masterElements.filter(element => !element.hidden && missing.has(placeholderRole(element)));
  const numberTemplate = masterElements.find(element => placeholderRole(element) === 'sldNum');
  const numberParagraphs = records(object(numberTemplate?.textBody).paragraphs);
  const updatedParagraphs = records(notes.paragraphs);
  const editedBody = allowTextFallback && !hidden.has('body') && updatedParagraphs.length
    ? elements.find(shape => placeholderRole(shape) === 'body')
    : undefined;
  const needsBodyBounds = (shape: Fields) => placeholderRole(shape) === 'body'
    && shape.hidden !== true && !positioned(object(shape.bounds));
  const unplacedCount = elements.filter(needsBodyBounds).length;
  let fallbackSlot = 0;
  const projected = elements.map(element => {
    if (placeholderRole(element) === 'sldNum' && numberParagraphs.length && !records(object(element.textBody).paragraphs).length) {
      return { ...element, bounds: positioned(object(element.bounds)) ? element.bounds : numberTemplate?.bounds,
        textBody: { ...object(element.textBody), paragraphs: numberParagraphs } };
    }
    const shape = element === editedBody ? {
      ...element, text: notes.text,
      textBody: { ...object(element.textBody), text: notes.text, paragraphs: updatedParagraphs },
    } : element;
    if (!needsBodyBounds(shape)) return shape;
    const height = size.height * .40 / unplacedCount;
    return { ...shape, bounds: { x: size.width * .12, y: size.height * .54 + fallbackSlot++ * height, width: size.width * .76, height } };
  });
  const paper = render({ ...notes, ...size, notesForSlideId: slide.id, elements: [...projected, ...inherited] });
  paper.dataset.slidePrintLayout = 'notes';
  const picturePosition = object(elements.find(element => placeholderRole(element) === 'sldImg')?.bounds);
  const thumb = render({ ...slide, hidden: false, paperThumbnail: true });
  const left = numeric(picturePosition.x) / size.width * 100;
  const top = numeric(picturePosition.y) / size.height * 100;
  const width = numeric(picturePosition.width) / size.width * 100;
  thumb.style.cssText += `; position:absolute; margin:0; left:${width ? left : 12}%; top:${width ? top : 10}%; inline-size:${width || 76}%;`;
  if (!hidden.has('sldImg')) paper.prepend(thumb);
  const noteText = stringValue(notes.text);
  if (allowTextFallback && !hidden.has('body') && noteText && !projected.some(element => placeholderRole(element) === 'body' && stringValue(element.text))) {
    const fallback = element('p', 'office-slide-print-note-text', noteText);
    fallback.style.cssText = 'position:absolute; inset:54% 12% 6%; white-space:pre-wrap; margin:0;';
    paper.append(fallback);
  }
  return paper;
}

export function openSlideNotesPage(app: Workbench, slide: Fields, master: Fields | undefined,
  size: { width: number; height: number }, render: PrintOptions['renderSlide'],
  view: Fields, save: (text: { paragraphTexts: readonly string[]; expectedParagraphTexts: readonly string[] } | undefined,
    guidePatch: Fields | undefined) => Promise<void>): HTMLDialogElement {
  const local = (caption: Caption) => officeLabel(app, caption);
  const notes = object(slide.notes);
  const issue = slideNoteIssue(app, slide);
  const original = slideNoteParagraphs(slide);
  const draft = createNoteDraftText(original);
  const elements = records(notes.elements);
  const body = issue ? undefined : elements.find(shape => placeholderRole(shape) === 'body');
  const bounds = object(body?.bounds);
  const dialog = element('dialog', 'office-print-preview office-slide-notes-page');
  dialog.setAttribute('aria-label', local(['备注页', 'Notes page']));
  const toolbar = element('div', 'panel-toolbar');
  const viewport = element('div', 'office-print-sheets');
  const paper = notesCanvas({ ...slide, notes: { ...notes, elements: elements.filter(shape => shape !== body) } }, master, size, render, false);
  paintPage(paper, 0, 'clr', size);
  const editor = element('textarea', 'office-slide-notes-page-text');
  editor.setAttribute('aria-label', local(['讲者备注', 'Speaker notes']));
  editor.value = draft.text;
  let composing = false;
  editor.addEventListener('compositionstart', () => { composing = true });
  editor.addEventListener('compositionend', event => {
    composing = false;
    if (event.data) updateBreaks(draft, editor.value);
    else if (editor.value !== draft.text) editor.value = draft.text;
  });
  editor.addEventListener('input', event => {
    if (!composing && !(event instanceof InputEvent && event.isComposing)) updateBreaks(draft, editor.value);
  });
  const hasBodyBounds = positioned(bounds);
  const percent = (key: string, extent: number, fallback: number) => (hasBodyBounds ? numeric(bounds[key]) / extent * 100 : fallback) + '%';
  editor.style.cssText = 'left:' + percent('x', size.width, 12) + ';top:' + percent('y', size.height, 54)
    + ';width:' + percent('width', size.width, 76) + ';height:' + percent('height', size.height, 38);
  let guides = records(view.notesGuides);
  let visible = view.showNotesGuides === true;
  let drawing: AbortController | undefined;
  const controls = element('div', 'panel-toolbar');
  const toggle = button(local(['备注页参考线','Notes page guides']), () => {
    visible = !visible;
    repaint();
  });
  function repaint() {
    drawing?.abort();
    drawing = new AbortController();
    toggle.setAttribute('aria-pressed', String(visible));
    paper.querySelectorAll(':scope > .office-slide-guide').forEach(line => line.remove());
    mountSlideGuides(app, paper, { showGuides: visible, guides }, size, drawing.signal, edit => {
      guides = records(edit.guides);
      repaint();
    });
  }
  const add = (horizontal: boolean) => {
    const orientation = horizontal ? 'horizontal' : 'vertical';
    const limit = horizontal ? size.height : size.width;
    const step = 12_700 / 8;
    const occupied = new Set(guides.filter(g => g.orientation === orientation).map(g => Math.round(numeric(g.position) / step)));
    const extent = Math.floor(limit / step);
    let at = Math.floor(extent / 2);
    for (let i=0; i<=guides.length && occupied.has(at); i++) at = (at + 96) % (extent + 1);
    if (guides.length >= 1000 || occupied.has(at)) return;
    guides = [...guides, {orientation, position: at * step, userDrawn: true}];
    visible = true;
    repaint();
  };
  controls.append(toggle, button(local(['添加水平参考线','Add horizontal guide']), () => add(true)),
    button(local(['添加垂直参考线','Add vertical guide']), () => add(false)));
  repaint();
  dialog.addEventListener('close', () => drawing?.abort(), {once:true});
  const commit = button(local(['应用备注', 'Apply notes']), () => app.act(async () => {
    if (!composing) updateBreaks(draft, editor.value);
    const paragraphs = noteDraftParagraphs(draft);
    const text = sameNoteParagraphs(original, paragraphs) ? undefined : { paragraphTexts: paragraphs, expectedParagraphTexts: original };
    const changed = JSON.stringify(guides) !== JSON.stringify(records(view.notesGuides));
    const guidePatch = changed || visible !== (view.showNotesGuides === true)
      ? { showNotesGuides: visible, ...(changed ? { notesGuides: guides } : {}) } : undefined;
    if (!text && !guidePatch) { dialog.close(); return }
    controls.inert = true;
    paper.inert = true;
    editor.readOnly = true;
    commit.disabled = true;
    close.disabled = true;
    try {
      await save(text, guidePatch);
      dialog.close();
    } finally {
      editor.readOnly = false;
      controls.inert = false;
      paper.inert = false;
      commit.disabled = false;
      close.disabled = false;
    }
  }), 'check');
  const close = button(local(['关闭', 'Close']), () => dialog.close(), 'x');
  toolbar.append(element('span', '', issue || local(['备注页', 'Notes page'])), controls, commit, close);
  if (!issue && !records(master?.elements).some(item => placeholderRole(item) === 'body' && item.hidden)) paper.append(editor);
  else editor.readOnly = true;
  viewport.append(paper);
  dialog.append(toolbar, viewport);
  dialog.addEventListener('close', () => dialog.remove(), { once: true });
  document.body.append(dialog);
  dialog.showModal();
  return dialog;
}

function outlineText(slide: Fields, index: number): HTMLElement {
  const panel = element('section', 'office-slide-print-outline');
  panel.dataset.slidePrintLayout = 'outline';
  const title = slideTitle(slide);
  panel.append(element('h2', '', String(index + 1) + '  ' + title));
  const append = (shapes: Fields[]) => {
    for (const shape of shapes) {
      if (shape.decorative === true || shape.hidden === true) continue;
      const text = stringValue(shape.text);
      if (text && text !== title) panel.append(element('p', '', text));
      append(records(shape.children));
    }
  };
  append(records(slide.elements));
  return panel;
}

function slidesInPrintRange(deck: Fields, range: string, printHiddenSlides: boolean): PrintSlide[] {
  const slides = records(deck.slides);
  const selected = selectedPages(range, slides.length);
  return slides.map((slide, index) => ({ slide, index }))
    .filter(({ slide, index }) => (!selected || selected.has(index + 1)) && (printHiddenSlides || slide.hidden !== true));
}

export function presentationOutputPages(presentation: Fields, renderSlide: PrintOptions['renderSlide'],
  settings: PrintSettings, range: string) {
  const source=slidesInPrintRange(presentation,range,settings.printHiddenSlides);
  const size=settings.printWhat==='slides' ? dimensions(object(presentation.slideSize),[12_192_000,6_858_000])
    : dimensions(object(presentation.notesSize),[6_858_000,9_144_000]);
  return printPages({presentation,renderSlide},settings,source,size,true);
}

function printPages(options: Pick<PrintOptions,'presentation'|'renderSlide'>, settings: PrintSettings, source: readonly PrintSlide[], size: PaperSize,
  printBackground: boolean, previous?: ReadonlyMap<number, { slide: Fields; paper: PrintablePage }>): PrintablePage[] {
  const deck = options.presentation;
  const format = settings.printWhat;
  const render: PrintOptions['renderSlide'] = printBackground ? options.renderSlide : slide => {
    const canvas = options.renderSlide({ ...slide, background: undefined });
    canvas.style.background = 'white';
    return canvas;
  };
  const handout = /^handouts([1-9])$/u.exec(format);
  if (handout) {
    const master = records(deck.handoutMasters)[0] ?? {};
    const count = Number(handout[1]);
    const pages: PrintablePage[] = [];
    for (let start = 0; start < source.length; start += count) {
      const paper = masterCanvas(master, size, render, pages.length + 1);
      paper.dataset.slidePrintLayout = 'handout';
      const grid = element('div', 'office-handout-master-layout');
      const slideSize = object(deck.slideSize);
      configureHandoutGrid(grid, count, numeric(slideSize.width) || 12_192_000, numeric(slideSize.height) || 6_858_000,
        settings.handoutOrder);
      for (const { slide, index } of source.slice(start, start + count)) {
        const canvas = render({ ...slide, hidden: false, paperThumbnail: true });
        canvas.dataset.printSourceSlide = String(index + 1);
        grid.append(canvas);
      }
      paper.append(grid);
      if (count === 3) {
        const sidebar = element('div', 'office-handout-note-lines');
        sidebar.setAttribute('aria-hidden', 'true');
        for (let index = 0; index < grid.childElementCount; index++) {
          const slot = element('div');
          for (let line = 0; line < 6; line++) slot.append(element('div'));
          sidebar.append(slot);
        }
        paper.append(sidebar);
      }
      pages.push(paintPage(paper, pages.length, settings.colorMode, size));
    }
    return pages;
  }
  return source.map(({ slide, index }, page) => {
    const prior = previous?.get(index);
    if (prior?.slide === slide) {
      // Slide-number fields refer to the original deck. Only the position
      // in the filtered print job changes for a retained full-size slide.
      prior.paper.node.dataset.slidePrintPaper = String(page + 1);
      return prior.paper;
    }
    const masterPart = object(object(slide.notes).master).partPath;
    const master = records(deck.notesMasters).find(part => part.partPath === masterPart);
    const node = format === 'notes' ? notesCanvas(slide, master, size, render)
      : format === 'outline' ? outlineText(slide, index) : render({ ...slide, hidden: false });
    node.dataset.printSourceSlide = String(index + 1);
    return paintPage(node, page, settings.colorMode, size);
  });
}

function appendPrintComments(viewport: HTMLElement, pages: PrintablePage[], source: readonly PrintSlide[],
  size: PaperSize, color: string, local: (caption: Caption) => string): void {
  const author = (comment: Fields) => stringValue(comment.authorName) || local(['未知作者', 'Unknown author']);
  for (const { slide, index } of source) {
    const page = index + 1;
    const threads = slideComments(slide, page);
    if (!threads.length) continue;
    const text = threads.map(({ comment, ordinal }) => [
      `${ordinal}. ${author(comment)} · ${stringValue(comment.text)}`,
      ...records(comment.replies).map(reply => `    ${author(reply)} · ${stringValue(reply.text)}`),
    ].join('\n')).join('\n\n');
    const characters = Array.from(text);
    let start = 0;
    while (start < characters.length) {
      const node = element('section', 'office-slide-print-comments');
      node.dataset.slidePrintLayout = 'comments';
      node.dataset.printSourceSlide = String(page);
      const heading = local([`幻灯片 ${page} · 批注`, `Slide ${page} · Comments`]);
      const body = element('div', 'office-slide-print-comment-text');
      node.append(element('h2', '', heading), body);
      pages.push(paintPage(node, pages.length, color, size));
      viewport.append(node);
      const show = (end: number) => { body.textContent = characters.slice(start, end).join('') };
      let end = characters.length;
      show(end);
      if (body.scrollHeight > body.clientHeight) {
        // Measure the preview at the same paper width used for PDF and printing.
        let low = start + 1;
        while (low < end) {
          const middle = Math.ceil((low + end) / 2);
          show(middle);
          if (body.scrollHeight <= body.clientHeight) low = middle;
          else end = middle - 1;
        }
        show(end);
      }
      start = end;
    }
  }
}

export function openSlidePrintPreview(app: Workbench, options: PrintOptions): HTMLDialogElement {
  const local = (caption: Caption) => officeLabel(app, caption);
  const stored = object(options.presentation.printProperties);
  const caption = app.tr('printPreview');
  const dialog = element('dialog', 'office-print-preview office-slide-print-preview');
  const toolBar = element('div', 'panel-toolbar');
  const viewport = element('div', 'office-print-sheets');
  const status = element('span', '', '');
  status.setAttribute('role', 'status');
  dialog.setAttribute('aria-label', caption);
  const select = (caption: Caption, choices: readonly [string, Caption][], value: string) => {
    const control = element('select', 'office-select');
    control.setAttribute('aria-label', local(caption));
    control.append(...choices.map(([token, label]) => new Option(local(label), token)));
    control.value = choices.some(([token]) => token === value) ? value : itemAt(choices, 0)[0];
    return control;
  };
  const layout = select(['打印内容', 'Print content'], layouts, stringValue(stored.printWhat));
  const order = select(['讲义排列顺序', 'Handout order'], [
    ['row', ['先行后列', 'Rows first']], ['column', ['先列后行', 'Columns first']],
  ], stringValue(stored.handoutOrder));
  const sides = select(['手动双面打印','Manual duplex printing'],[
    ['all',['全部纸张','All sheets']],['front',['正面（奇数页）','Fronts (odd pages)']],
    ['back',['背面（偶数页逆序）','Backs (even pages in reverse order)']],
  ],'all');
  const color = select(['打印颜色', 'Print color'], colors, stringValue(stored.colorMode));
  const range = input(local(['选择要打印的幻灯片', 'Slide range']), '', 'text');
  range.placeholder = '1–3, 5';
  const checkbox = (label: Caption, caption: Caption, checked: boolean) => {
    const control = input(local(label), '', 'checkbox');
    control.checked = checked;
    const field = element('label', 'office-slide-print-checkbox');
    field.append(control, local(caption));
    return { control, field };
  };
  const hidden = checkbox(['打印隐藏幻灯片', 'Print hidden slides'], ['隐藏页', 'Hidden slides'], stored.printHiddenSlides === true);
  const background = checkbox(['打印幻灯片背景', 'Print slide backgrounds'], ['背景', 'Backgrounds'], true);
  const engine = checkbox(['使用引擎位图打印', 'Use engine bitmap for printing'], ['引擎位图', 'Engine bitmap'], false);
  engine.field.title = local(['每页一张并包含背景。文字和矢量将转为图像，链接不可点击。', 'One slide per sheet with backgrounds. Text and vectors are rasterized. Links are inactive.']);
  const warnings = element('span', 'office-slide-print-warnings');
  warnings.setAttribute('role', 'status');
  const comments = checkbox(['打印批注', 'Print comments'], ['批注', 'Comments'], false);
  const view = select(['纸面查看方式', 'Page display'], [
    ['continuous', ['连续查看', 'Continuous']], ['single', ['单页查看', 'Single page']],
  ], 'continuous');
  const controller = new AbortController();
  const printer = element('select', 'office-select');
  printer.setAttribute('aria-label', local(['打印机', 'Printer']));
  printer.add(new Option(local(['系统打印对话框', 'System print dialog']), ''));
  printer.hidden = true;
  void window.mokrew?.wordPrinters().then(devices => {
    if (!devices.length || controller.signal.aborted) return;
    for (const device of devices) printer.add(new Option(device.displayName || device.name, device.name));
    printer.hidden = false;
  }, () => { /* The system print dialog remains available. */ });
  let pages: PrintablePage[] = [];
  let rendering: AbortController | undefined;
  let current = 0;
  const settings = (): PrintSettings => ({
    printWhat: layout.value, colorMode: color.value, printHiddenSlides: hidden.control.checked,
    ...(!order.hidden && (stored.handoutOrder || order.value === 'column') ? { handoutOrder: order.value } : {}),
  });
  const pageRepaint = () => {
    pages.forEach(({ node }, index) => { node.hidden = view.value === 'single' && index !== current });
    status.textContent = pages.length ? (view.value === 'single' ? String(current + 1) + ' / ' : '') + pages.length : '';
    previous.disabled = view.value !== 'single' || current <= 0;
    next.disabled = view.value !== 'single' || current >= pages.length - 1;
  };
  const previous = button(local(['上一张纸', 'Previous sheet']), () => { current--; pageRepaint() }, 'chevron-left');
  const next = button(local(['下一张纸', 'Next sheet']), () => { current++; pageRepaint() }, 'chevron-right');
  const readyPages = async () => {
    const planned = pages;
    await Promise.allSettled(planned.flatMap(({ node }) => [
      waitForSlideBackgrounds(node), ...[...node.querySelectorAll('img')].map(image => image.decode()),
    ]));
    await document.fonts.ready;
    controller.signal.throwIfAborted();
    if (planned !== pages) throw new Error(local(['打印范围已变化', 'Print range changed']));
    return planned;
  };
  const print = button(local(['打印', 'Print']), () => app.act(async () => {
    const device = printer.value;
    const output = await readyPages();
    // An empty device requests the system panel with the plan's physical paper size.
    if (window.mokrew?.wordPrint) await printWithDevice('slide', options.name, output, controller.signal, device);
    else await printOfficePages(options.name, output, [], 'slide');
  }), 'printer');
  const pdf = button(local(['导出 PDF', 'Export PDF']), () => app.act(async () =>
    exportOfficePdf('slide', options.name, await readyPages(), controller.signal)), 'download');
  const { writeSettings } = options;
  const save = writeSettings && button(local(['保存打印设置', 'Save print settings']), () =>
    app.act(() => writeSettings(settings())), 'save');
  async function loadBitmaps(source: readonly PrintSlide[], planned: PrintablePage[], signal: AbortSignal) {
    const issues = new Set<string>();
    let total = 0;
    try {
      for (const [i, { slide }] of source.entries()) {
        signal.throwIfAborted();
        const result = await options.renderPrintImage(stringValue(slide.id), signal);
        signal.throwIfAborted();
        total += result.base64.length;
        if (total > 96 * 1024 * 1024) throw new Error(local(['位图总量过大，请缩小打印范围', 'Reduce the print range for bitmap output']));
        const image = new Image();
        image.style.cssText = 'display:block;width:100%;height:100%';
        image.dataset.slideLayoutHash = result.hash;
        image.src = 'data:image/png;base64,' + result.base64;
        await image.decode();
        signal.throwIfAborted();
        itemAt(planned, i).node.replaceChildren(image);
        for (const issue of result.limitations) issues.add(issue);
      }
      warnings.textContent = issues.size ? local(['部分效果简化', 'Simplified effects']) + ' (' + issues.size + ')' : '';
      warnings.title = [...issues].join(', ');
      print.disabled = pdf.disabled = false;
    } catch (error) {
      if (!signal.aborted) warnings.textContent = String(error);
    }
  }
  // Hold only the descriptors for the immediately preceding full-size
  // vector view. The dialog and its render function own one AST snapshot.
  let previousSlides: { deck: Fields; source: PrintSlide[]; size: PaperSize; color: string; background: boolean } | undefined;
  const update = (event?: Event) => {
    const prior = previousSlides;
    previousSlides = undefined;
    rendering?.abort();
    warnings.textContent = warnings.title = '';
    order.hidden = !layout.value.startsWith('handouts');
    engine.control.disabled = layout.value !== 'slides' || !background.control.checked;
    if (engine.control.disabled) engine.control.checked = false;
    try {
      const plan = settings();
      const deck = options.presentation;
      const source = slidesInPrintRange(deck, range.value, plan.printHiddenSlides);
      const size = plan.printWhat === 'slides' ? dimensions(object(deck.slideSize), [12_192_000, 6_858_000])
        : dimensions(object(deck.notesSize), [6_858_000, 9_144_000]);
      const plain = plan.printWhat === 'slides' && !engine.control.checked && !comments.control.checked && sides.value === 'all';
      let previous: Map<number, { slide: Fields; paper: PrintablePage }> | undefined;
      if (plain && (event?.target === range || event?.target === hidden.control) && prior?.deck === deck
        && prior.color === plan.colorMode && prior.background === background.control.checked
        && prior.size.width === size.width && prior.size.height === size.height) {
        previous = new Map<number, { slide: Fields; paper: PrintablePage; }>();
        for (const [i, { slide, index }] of prior.source.entries()) {
          const paper = pages[i];
          if (paper?.node.parentElement === viewport && paper.node.dataset.printSourceSlide === String(index + 1)) {
            previous.set(index, { slide, paper });
          }
        }
      }
      // Always publish a fresh array, even if the same sheets survive. This
      // invalidates a previous readyPages() still waiting for images or fonts.
      pages = engine.control.checked
        ? source.map(({ index }, page) => {
          const node = element('div');
          node.dataset.printSourceSlide = String(index + 1);
          return paintPage(node, page, plan.colorMode, size);
        })
        : printPages(options, plan, source, size, background.control.checked, previous);
      current = 0;
      if (previous) {
        // Filtering preserves deck order. Leave retained nodes attached so
        // continuous scrolling can keep its anchor and active image loads.
        const keep = new Set(pages.map(page => page.node));
        for (const old of [...viewport.children]) if (!keep.has(old as HTMLElement)) old.remove();
        let next = viewport.firstElementChild;
        for (const { node } of pages) {
          if (node === next) next = node.nextElementSibling;
          else viewport.insertBefore(node, next);
        }
      } else viewport.replaceChildren(...pages.map(({ node }) => node));
      if (comments.control.checked) appendPrintComments(viewport, pages, source, size, plan.colorMode, local);
      let bitmapSource=source;
      if (sides.value!=='all') {
        // Pair the final sheets after layout and comment pagination. Odd
        // slide numbers alone do not describe the fronts in a handout.
        const back=sides.value==='back';
        const indexes=pages.flatMap((_,index)=>index%2===(back?1:0)?[index]:[]);
        if (back) indexes.reverse();
        pages=indexes.map(index=>itemAt(pages, index));
        bitmapSource=indexes.flatMap(index=>source[index]?[source[index]]:[]);
        viewport.replaceChildren(...pages.map(({node})=>node));
        sides.title=back ? local(['翻转纸叠，移除无背面的末张纸，再按逆序打印背面。','Flip the stack, remove any unpaired last sheet and print backs in reverse.'])
          : local(['先打印正面，再翻转纸叠并选择背面。','Print the fronts, then flip the stack and select backs.']);
      } else sides.title='';
      range.setAttribute('aria-invalid', 'false');
      pageRepaint();
      if (plain && source.length) previousSlides = { deck, source, size, color: plan.colorMode, background: background.control.checked };
      if (engine.control.checked && bitmapSource.length) {
        print.disabled = pdf.disabled = true;
        warnings.textContent = local(['正在绘制位图…', 'Rendering bitmaps…']);
        rendering = new AbortController();
        void loadBitmaps(bitmapSource, pages.filter(({node})=>node.dataset.slidePrintLayout!=='comments'), rendering.signal);
        return;
      }
      if (!pages.length) status.textContent = local(['当前范围没有可打印页', 'No printable pages in this range']);
    } catch {
      pages = [];
      viewport.replaceChildren();
      pageRepaint();
      range.setAttribute('aria-invalid', 'true');
      status.textContent = local(['请输入有效的幻灯片范围', 'Enter a valid slide range']);
    }
    print.disabled = pdf.disabled = pages.length === 0;
  };
  for (const control of [layout, order, color, sides, range, hidden.control, background.control, engine.control, comments.control]) {
    control.addEventListener('change', update, { signal: controller.signal });
  }
  view.addEventListener('change', pageRepaint, { signal: controller.signal });
  toolBar.append(layout, order, color, sides, range, hidden.field, background.field, engine.field, comments.field, warnings, view, previous, next, status, printer,
    print, pdf, ...(save ? [save] : []), button(app.tr('close'), () => dialog.close(), 'x'));
  dialog.append(toolBar, viewport);
  dialog.addEventListener('close', () => {
    previousSlides = undefined;
    rendering?.abort();
    controller.abort();
    dialog.remove();
  }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  update();
  return dialog;
}
