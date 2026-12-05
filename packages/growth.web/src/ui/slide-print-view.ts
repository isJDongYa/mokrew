import { waitForSlideBackgrounds } from './slide-background.js';
import { button, element, input } from './dom.js';
import { numeric, object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import { exportSlidePrintPdf, printOfficePages, printableClone } from './office-print.js';
import type { PrintablePage } from './office-print.js';
import { slideTitle } from './slide-navigation.js';
import { createNoteDraftText, noteDraftParagraphs, sameNoteParagraphs, slideNoteParagraphs, updateBreaks } from './slide-notes-pane.js';
import type { Workbench } from './web.js';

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

type PrintSettings = { printWhat: string; colorMode: string; printHiddenSlides: boolean };
type PrintOptions = {
  name: string;
  presentation: Fields;
  renderSlide: (slide: Fields) => HTMLElement;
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

function dimensions(size: Fields, fallback: [number, number]): { width: number; height: number } {
  return { width: numeric(size.width) || fallback[0], height: numeric(size.height) || fallback[1] };
}

function paintPage(paper: HTMLElement, index: number, color: string, size: { width: number; height: number }): PrintablePage {
  const width = size.width / 9525, height = size.height / 9525;
  paper.classList.add('office-slide-print-paper');
  paper.dataset.slidePrintPaper = String(index + 1);
  paper.dataset.slidePrintColor = color;
  paper.style.inlineSize = width + 'px';
  paper.style.blockSize = height + 'px';
  paper.style.margin = '0 auto';
  if (!paper.style.background) paper.style.backgroundColor = 'white';
  if (color !== 'clr') paper.style.filter = color === 'gray' ? 'grayscale(1)' : 'grayscale(1) contrast(2)';
  return { node: paper, width, height };
}

function masterCanvas(master: Fields, size: { width: number; height: number }, render: PrintOptions['renderSlide']): HTMLElement {
  const scheme = object(master.headerFooter);
  const elements = records(master.elements).filter(shape => scheme[stringValue(object(shape.placeholder).type)] !== false);
  return render({ ...master, ...size, elements });
}

const placeholderRole = (shape: Fields) => stringValue(object(shape.placeholder).type);
const positioned = (bounds: Fields) => numeric(bounds.width) > 0 && numeric(bounds.height) > 0;

function notesCanvas(slide: Fields, master: Fields | undefined, size: { width: number; height: number },
  render: PrintOptions['renderSlide'], allowTextFallback = true): HTMLElement {
  const notes = object(slide.notes);
  const fields = ['dt', 'sldNum', 'hdr', 'ftr'];
  const active = object(master?.headerFooter);
  const elements = records(notes.elements).filter(element => active[placeholderRole(element)] !== false);
  const missing = new Set(fields.filter(role => active[role] !== false && !elements.some(element => placeholderRole(element) === role)));
  const inherited = records(master?.elements).filter(element => missing.has(placeholderRole(element)));
  const updatedParagraphs = records(notes.paragraphs);
  const editedBody = allowTextFallback && updatedParagraphs.length
    ? elements.find(shape => placeholderRole(shape) === 'body' && shape.textBody) ?? elements.find(shape => shape.textBody)
    : undefined;
  const needsBodyBounds = (shape: Fields) => placeholderRole(shape) === 'body'
    && shape.hidden !== true && !positioned(object(shape.bounds));
  const unplacedCount = elements.filter(needsBodyBounds).length;
  let fallbackSlot = 0;
  const projected = elements.map(element => {
    const shape = element === editedBody ? {
      ...element, text: notes.text,
      textBody: { ...object(element.textBody), text: notes.text, paragraphs: updatedParagraphs },
    } : element;
    if (!needsBodyBounds(shape)) return shape;
    const height = size.height * .40 / unplacedCount;
    return { ...shape, bounds: { x: size.width * .12, y: size.height * .54 + fallbackSlot++ * height, width: size.width * .76, height } };
  });
  const paper = render({ ...notes, ...size, elements: [...projected, ...inherited] });
  paper.dataset.slidePrintLayout = 'notes';
  const picturePosition = object(elements.find(element => placeholderRole(element) === 'sldImg')?.bounds);
  const thumb = render({ ...slide, hidden: false, paperThumbnail: true });
  const left = numeric(picturePosition.x) / size.width * 100;
  const top = numeric(picturePosition.y) / size.height * 100;
  const width = numeric(picturePosition.width) / size.width * 100;
  thumb.style.cssText += `; position:absolute; margin:0; left:${width ? left : 12}%; top:${width ? top : 10}%; inline-size:${width || 76}%;`;
  paper.prepend(thumb);
  const noteText = stringValue(notes.text);
  if (allowTextFallback && noteText && !projected.some(element => stringValue(element.text))) {
    const fallback = element('p', 'office-slide-print-note-text', noteText);
    fallback.style.cssText = 'position:absolute; inset:54% 12% 6%; white-space:pre-wrap; margin:0;';
    paper.append(fallback);
  }
  return paper;
}

export function openSlideNotesPage(app: Workbench, slide: Fields, master: Fields | undefined,
  size: { width: number; height: number }, render: PrintOptions['renderSlide'],
  saveText: (paragraphs: readonly string[], expectedParagraphs: readonly string[]) => Promise<void>): HTMLDialogElement {
  const local = (caption: Caption) => officeLabel(app, caption);
  const notes = object(slide.notes);
  const original = slideNoteParagraphs(slide);
  const draft = createNoteDraftText(original);
  const elements = records(notes.elements);
  const body = elements.find(shape => placeholderRole(shape) === 'body' && shape.textBody) ?? elements.find(shape => shape.textBody);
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
  editor.addEventListener('input', () => updateBreaks(draft, editor.value));
  const hasBodyBounds = positioned(bounds);
  const percent = (key: string, extent: number, fallback: number) => (hasBodyBounds ? numeric(bounds[key]) / extent * 100 : fallback) + '%';
  editor.style.cssText = 'left:' + percent('x', size.width, 12) + ';top:' + percent('y', size.height, 54)
    + ';width:' + percent('width', size.width, 76) + ';height:' + percent('height', size.height, 38);
  const commit = button(local(['应用备注', 'Apply notes']), () => app.act(async () => {
    updateBreaks(draft, editor.value);
    const paragraphs = noteDraftParagraphs(draft);
    if (sameNoteParagraphs(original, paragraphs)) { dialog.close(); return }
    editor.readOnly = true;
    commit.disabled = true;
    close.disabled = true;
    try {
      await saveText(paragraphs, original);
      dialog.close();
    } finally {
      editor.readOnly = false;
      commit.disabled = false;
      close.disabled = false;
    }
  }), 'check');
  const close = button(local(['关闭', 'Close']), () => dialog.close(), 'x');
  toolbar.append(element('span', '', local(['备注页', 'Notes page'])), commit, close);
  paper.append(editor);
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

function printPages(options: PrintOptions, settings: PrintSettings, range: string): PrintablePage[] {
  const deck = options.presentation;
  const format = settings.printWhat;
  const size = format === 'slides' ? dimensions(object(deck.slideSize), [12_192_000, 6_858_000])
    : dimensions(object(deck.notesSize), [6_858_000, 9_144_000]);
  const slides = records(deck.slides);
  const selected = selectedPages(range, slides.length);
  const source = slides.map((slide, index) => ({ slide, index }))
    .filter(({ slide, index }) => (!selected || selected.has(index + 1)) && (settings.printHiddenSlides || slide.hidden !== true));
  const handout = /^handouts([1-9])$/u.exec(format);
  if (handout) {
    const master = records(deck.handoutMasters)[0] ?? {};
    const count = Number(handout[1]);
    const pages: PrintablePage[] = [];
    for (let start = 0; start < source.length; start += count) {
      const paper = masterCanvas(master, size, options.renderSlide);
      paper.dataset.slidePrintLayout = 'handout';
      const grid = element('div', 'office-handout-master-layout');
      grid.dataset.handoutCount = String(count);
      grid.style.gridTemplateColumns = 'repeat(' + (count >= 9 ? 3 : count >= 4 ? 2 : 1) + ', minmax(0, 1fr))';
      for (const { slide, index } of source.slice(start, start + count)) {
        const canvas = options.renderSlide({ ...slide, hidden: false, paperThumbnail: true });
        canvas.dataset.printSourceSlide = String(index + 1);
        grid.append(canvas);
      }
      paper.append(grid);
      pages.push(paintPage(paper, pages.length, settings.colorMode, size));
    }
    return pages;
  }
  return source.map(({ slide, index }, page) => {
    const masterPart = object(object(slide.notes).master).partPath;
    const master = records(deck.notesMasters).find(part => part.partPath === masterPart);
    const node = format === 'notes' ? notesCanvas(slide, master, size, options.renderSlide)
      : format === 'outline' ? outlineText(slide, index) : options.renderSlide({ ...slide, hidden: false });
    node.dataset.printSourceSlide = String(index + 1);
    return paintPage(node, page, settings.colorMode, size);
  });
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
    control.value = choices.some(([token]) => token === value) ? value : choices[0]![0];
    return control;
  };
  const layout = select(['打印内容', 'Print content'], layouts, stringValue(stored.printWhat));
  const color = select(['打印颜色', 'Print color'], colors, stringValue(stored.colorMode));
  const range = input(local(['选择要打印的幻灯片', 'Slide range']), '', 'text');
  range.placeholder = '1–3, 5';
  const hidden = input(local(['打印隐藏幻灯片', 'Print hidden slides']), '', 'checkbox');
  hidden.checked = stored.printHiddenSlides === true;
  const hiddenControl = element('label', 'office-slide-print-hidden');
  hiddenControl.append(hidden, local(['隐藏页', 'Hidden slides']));
  const view = select(['纸面查看方式', 'Page display'], [
    ['continuous', ['连续查看', 'Continuous']], ['single', ['单页查看', 'Single page']],
  ], 'continuous');
  const controller = new AbortController();
  let pages: PrintablePage[] = [];
  let current = 0;
  const settings = (): PrintSettings => ({
    printWhat: layout.value, colorMode: color.value, printHiddenSlides: hidden.checked,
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
    controller.signal.throwIfAborted();
    return planned.map(page => ({ ...page, node: printableClone(page.node) }));
  };
  const print = button(local(['打印', 'Print']), () => app.act(async () => printOfficePages(options.name, await readyPages(), [], 'slide')), 'printer');
  const pdf = button(local(['导出 PDF', 'Export PDF']), () => app.act(async () =>
    exportSlidePrintPdf(options.name, await readyPages(), controller.signal)), 'download');
  const save = options.writeSettings && button(local(['保存打印设置', 'Save print settings']), () =>
    app.act(() => options.writeSettings!(settings())), 'save');
  const update = () => {
    try {
      pages = printPages(options, settings(), range.value);
      current = 0;
      viewport.replaceChildren(...pages.map(({ node }) => node));
      range.setAttribute('aria-invalid', 'false');
      pageRepaint();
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
  for (const control of [layout, color, range, hidden]) control.addEventListener('change', update, { signal: controller.signal });
  view.addEventListener('change', pageRepaint, { signal: controller.signal });
  toolBar.append(layout, color, range, hiddenControl, view, previous, next, status,
    print, pdf, ...(save ? [save] : []), button(app.tr('close'), () => dialog.close(), 'x'));
  dialog.append(toolBar, viewport);
  dialog.addEventListener('close', () => { controller.abort(); dialog.remove() }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  update();
  return dialog;
}
