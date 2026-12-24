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
import type { PrintDeviceSettings, PrintedPage } from '@mokrew/contracts/document-engine';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { optionalField, itemAt, stringValue, records as items, object } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { printOfficePages, printableClone, type PrintedImage } from '@mokrew/document/ui/office-print';
import { exportWordPrintImages, exportWordPrintPdf, prepareWordPrintPdf, printWordPagesWithSettings } from './word-print-output.js';
import { wordPrintSides } from './word-print-layout.js';
import type { WordPrintBinding, WordPrintLayout, WordPrintPaper, WordPrintSide } from './word-print-layout.js';
import { createPageControls } from '@mokrew/document/ui/document-pages';
import { wordPrintThumbnails } from './word-print-thumbnails.js';
import { wordCommentAnchor, wordCommentThreads } from './word-comments.js';
import { copyWordShapeGeometry, projectWordDrawingConnections } from './word-shape-connections.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import {wordPdfControls,type WordPdfSource} from './word-pdf-export.js';
import { wordImageControls, type WordImageTarget } from './word-print-images.js';
import { wordPdfProtection, type WordPdfProtection } from './word-pdf-protection.js';
import { wordPdfFolders } from './word-pdf-folders.js';

const paperSizes = new Map<string, readonly [number,number]>([
  ['A4', [210 * 72 / 25.4, 297 * 72 / 25.4]], ['A5', [148 * 72 / 25.4, 210 * 72 / 25.4]],
  ['A3', [297 * 72 / 25.4, 420 * 72 / 25.4]], ['Letter', [612,792]], ['Legal', [612,1008]],
]);

export function wordPrintPaper(word: Fields, size?: readonly [number,number]): Fields {
  if (!size) return word;
  const resize = (layout: Fields) => {
    const landscape = Number(layout.width) > Number(layout.height);
    return { ...layout, width:size[landscape ? 1 : 0], height:size[landscape ? 0 : 1] };
  };
  return { ...word, pageLayout:resize(object(word.pageLayout)),
    sections:items(word.sections).map(s => ({ ...s,pageLayout:resize(object(s.pageLayout)) })) };
}

type Projection = {paper?: readonly [number,number]; includeHidden:boolean; updateFields:boolean; selection:boolean};
type Endpoint = {paragraphId:string;offset:number};

// A selection is a new output story. Never leave excluded text, notes, comment
// anchors or drawings behind a clipping mask in a PDF.
export function wordPrintSelection(word:Fields,range?:{start:Endpoint;end:Endpoint;collected?:unknown[]}) {
  if(!range||range.collected?.length||items(word.revisions).length)return;
  const {start,end}=range,body=items(word.blocks);
  const from=body.findIndex(b=>b.id===start.paragraphId),to=body.findIndex(b=>b.id===end.paragraphId);
  if(from<0||to<from||to===from&&end.offset<=start.offset)return;
  const blocks:Fields[]=[];
  for(let i=from;i<=to;i++){
    const p=itemAt(body, i);
    if(p.type!=='paragraph'||p.parentContentControlId)return;
    const left=i===from?start.offset:0,right=i===to?end.offset:stringValue(p.text).length;
    const runs:Fields[]=[];
    let cursor=0;
    for(const run of items(p.runs)){
      if(run.image||run.math||run.fieldId||run.noteReference||run.revision||run.drawing||run.dynamicBlock)return;
      const text=stringValue(run.text);
      const piece=text.slice(Math.max(0,left-cursor),Math.max(0,right-cursor));
      if(piece)runs.push({...run,text:piece});
      cursor+=text.length;
    }
    if(right>cursor)return;
    blocks.push({...p,paragraphFormat:{...object(p.paragraphFormat),pageBreakBefore:i!==from&&object(p.paragraphFormat).pageBreakBefore},
      runs,text:runs.map(r=>r.text).join(''),images:[],reviewMarkers:[]});
  }
  const section=items(word.sections).find(s=>Number(s.startBlockIndex)<=from&&Number(s.endBlockIndex)>from);
  return {...word,blocks,sections:[],pageLayout:section?.pageLayout??word.pageLayout,comments:[],bookmarks:[],fields:[],footnotes:[],endnotes:[]};
}

function sectionRange(input:string,pages:readonly HTMLElement[],sectionIds:readonly string[]){
  const selected=new Set<number>();
  for(const segment of input.split(/[,，]/u)){
    const m=/^\s*(\d+)\s*[:：]\s*([^\s,，]+)\s*$/u.exec(segment);
    if(!m)return;
    const sid=sectionIds[Number(m[1])-1];
    if(sid===undefined)return;
    const matches=pages.flatMap((p,i)=>p.dataset.wordSection===sid && p.dataset.pageLabel===m[2]?[i+1]:[]);
    if(matches.length!==1)return;
    selected.add(itemAt(matches, 0));
  }
  return [...selected].sort((a,b)=>a-b);
}
type WordPrintSource = {
  pages: readonly HTMLElement[];
  comments: readonly Fields[];
  prepare?: (indices: readonly number[]) => Promise<void>;
};
export type WordPrintOptions = {
  folder?:{
    workspace?:string;path:string;
    save:(path:string,name:string,base64:string,plan:PrintedPage[],signal:AbortSignal,protection?:WordPdfProtection)=>Promise<string>;
  };
  files?:{name:string;path:string;load:(signal:AbortSignal)=>Promise<WordPrintOptions>}[];
  directPrint?:boolean;
  quickPrint?:boolean;
  manualDuplex?: boolean;
  exportPdf?: boolean;
  pdfSource?: WordPdfSource;
  imageTarget?: WordImageTarget;
  bookmarks?: readonly Fields[];
  name: string;
  current: number;
  hasRevisions: boolean;
  hasComments: boolean;
  markup: boolean;
  layout: WordPrintLayout;
  binding: WordPrintBinding;
  pagesPerBooklet: number;
  fonts: readonly FontFace[];
  selectionAvailable?:boolean;
  fieldsAvailable?:boolean;
  sectionIds?:string[];
  read: (markup: boolean, signal: AbortSignal, projection:Projection) => Promise<WordPrintSource>;
  finalize: (base64: string, plan: PrintedPage[], signal: AbortSignal, protection?:WordPdfProtection) => Promise<string>;
  images: (base64: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedImage[]>;
};
type PrintThread = { id: string; messages: Fields[]; paragraph: HTMLElement };

export function wordPrintRange(value: string, count: number): number[] | undefined {
  const pages = new Set<number>();
  for (const part of value.split(/[,，]/u)) {
    const range = /^\s*(\d+)\s*(?:[-–—]\s*(\d+)\s*)?$/u.exec(part);
    if (!range) return;
    const start = Number(range[1]);
    const end = Number(range[2] ?? range[1]);
    if (start < 1 || start > end || end > count) return;
    for (let index = start; index <= end; index++) pages.add(index);
  }
  return [...pages].sort((a, b) => a - b);
}

function commentsByPage(source: WordPrintSource) {
  const paragraphs = new Map<string, HTMLElement[]>();
  const owners = new Map<HTMLElement, number>();
  for (const [index, page] of source.pages.entries()) {
    for (const paragraph of page.querySelectorAll<HTMLElement>('[data-paragraph]')) {
      if (paragraph.closest('.word-page-story, .word-notes, tr[data-word-repeated-header]')) continue;
      const id = paragraph.dataset.paragraph;
      if (!id) continue;
      const fragments = paragraphs.get(id) ?? [];
      fragments.push(paragraph);
      paragraphs.set(id, fragments);
      owners.set(paragraph, index);
    }
  }
  const { roots, replies } = wordCommentThreads(source.comments);
  const assignments = new Map<number, PrintThread[]>();
  for (const comment of roots) {
    const paragraph = wordCommentAnchor(comment, paragraphs);
    if (!paragraph) continue;
    const index = owners.get(paragraph);
    if (index === undefined) continue;
    const id = stringValue(comment.id);
    const threads = assignments.get(index) ?? [];
    threads.push({ id, messages: [comment, ...(replies.get(id) ?? [])], paragraph });
    assignments.set(index, threads);
  }
  return assignments;
}

function previewPage(source: HTMLElement, index: number, background: boolean, markup: boolean,
  comments: readonly PrintThread[],
  unknownAuthor: string): WordPrintPaper {
  const width = parseFloat(source.style.inlineSize);
  const height = parseFloat(source.style.minBlockSize);
  const label = source.dataset.pageLabel ?? String(index);
  const sheet = element('div', 'word-print-paper');
  sheet.dataset.wordPrintPage = String(index);
  sheet.dataset.wordPrintLabel = label;
  sheet.style.inlineSize = width + 'px';
  sheet.style.blockSize = height + 'px';
  sheet.style.backgroundColor = background && source.style.backgroundColor || 'white';
  const content = printableClone(source);
  copyWordShapeGeometry(source, content);
  const original = comments.length ? [...source.querySelectorAll<HTMLElement>('[data-paragraph]')] : [];
  const printed = comments.length ? [...content.querySelectorAll<HTMLElement>('[data-paragraph]')] : [];
  content.removeAttribute('data-document-page');
  content.style.removeProperty('zoom');
  content.style.backgroundColor = 'transparent';
  if (!background) {
    content.style.backgroundImage='none';
    content.querySelector('.word-page-background-image')?.remove();
  }
  const editingControls = ['.word-comment-rail', '.word-picture-handles', '.word-picture-anchor-handle', '.word-picture-layout-handle',
    '.word-page-story[data-empty]', '.word-story-editor-controls', '.word-page-number-actions', '.word-path-points', '.word-shape-adjustments', '.word-connector-site', '.word-paper-heading-toggle'];
  for (const node of content.querySelectorAll(editingControls.join(','))) node.remove();
  const markers = ['tabindex', 'contenteditable', 'data-inline-editable', 'data-selected', 'data-word-cell-selected',
    'data-word-revision-located', 'data-word-anchor-target', 'data-word-paper-text', 'data-word-fill-control', 'data-word-text-control',
    'data-word-control-design', 'data-word-text-edit', 'data-word-story-active', 'data-word-group-selected', 'data-word-child-selected', 'data-word-borderless', 'data-word-grid-edges',
    'data-word-path-edit', 'data-word-path-drag', 'data-word-equation-ordinal', 'data-word-field-focused'];
  for (const node of content.querySelectorAll(markers.map(attribute => '[' + attribute + ']').join(','))) {
    for (const attribute of markers) node.removeAttribute(attribute);
  }
  for (const node of content.querySelectorAll('.office-active-object')) {
    node.classList.remove('office-active-object');
  }
  if (markup) for (const node of content.querySelectorAll<HTMLElement>('[data-word-revision]')) {
    node.dataset.wordRevisionVisible = 'true';
  }
  sheet.append(content);
  if (comments.length) {
    sheet.dataset.wordPrintComments = '';
    const margin = element('aside', 'word-print-comments');
    const numbersByAnchor = new Map<Element, string[]>();
    for (const [position, { id, messages, paragraph }] of comments.entries()) {
      const number = String(position + 1);
      const note = element('div', 'word-print-comment');
      note.dataset.wordPrintComment = id;
      for (const [messageIndex, message] of messages.entries()) {
        const line = element('div', 'word-print-comment-message');
        const author = stringValue(message.author) || unknownAuthor;
        line.append(element('strong', '', messageIndex ? author : '[' + number + '] ' + author),
          element('div', '', stringValue(message.text)));
        note.append(line);
      }
      const anchor = printed[original.indexOf(paragraph)];
      if (anchor) {
        const numbers = numbersByAnchor.get(anchor) ?? [];
        numbers.push(number);
        numbersByAnchor.set(anchor, numbers);
      }
      margin.append(note);
    }
    // Threads sharing a paragraph must not paint absolute markers on top of one another.
    for (const [anchor, numbers] of numbersByAnchor) {
      anchor.prepend(element('span', 'word-print-comment-marker', '[' + numbers.join(',') + ']'));
    }
    sheet.append(margin);
  }
  return { node: sheet, index, label, width, height };
}

function isolatePrintLinks(papers: readonly WordPrintPaper[], bookmarks: readonly Fields[]): void {
  // A Word bookmark names an AST paragraph, not an HTML fragment. Resolve
  // against the included logical pages, before imposition or reversal.
  const targets=new Map<string,string[]>();
  for(const mark of bookmarks){
    const id=stringValue(mark.startParagraphId),name=stringValue(mark.name);
    if(!id||!name)continue;
    const names=targets.get(id)??[];
    names.push(name);
    targets.set(id,names);
  }
  const links=new Map<string,string>();
  if(targets.size)for(const {node} of [...papers].sort((a,b)=>a.index-b.index)){
    for(const p of node.querySelectorAll<HTMLElement>('p[data-paragraph]')){
      const key=p.dataset.paragraph;
      if (!key) continue;
      const names=targets.get(key);
      if(!names)continue;
      const destination=p.id||('word-destination-'+links.size);
      p.id=destination;
      for(const name of names)links.set(name,destination);
      targets.delete(key);
    }
  }
  for(const {node} of papers)for(const a of node.querySelectorAll<HTMLAnchorElement>('a[data-word-bookmark-ref]')){
    const target=links.get(a.dataset.wordBookmarkRef ?? '');
    if(target)a.setAttribute('href','#'+target);
    else a.removeAttribute('href');
  }
  const ids = new Map<string, string>();
  for (const { node } of papers) for (const anchor of node.querySelectorAll<HTMLElement>('[id^="word-"]')) {
    const id = 'print-' + anchor.id;
    ids.set(anchor.id, id);
    anchor.id = id;
  }
  for (const { node } of papers) {
    for (const cell of node.querySelectorAll<HTMLTableCellElement>('td[headers]')) {
      cell.headers = cell.headers.split(/\s+/u).map(id => ids.get(id) ?? id).join(' ');
    }
    for (const link of node.querySelectorAll<HTMLAnchorElement>('a[href^="#word-"]')) {
      const id = ids.get(link.getAttribute('href')?.slice(1) ?? '');
      if (id) link.href = '#' + id;
      else link.removeAttribute('href');
    }
  }
}

export function openWordPrintPreview(app: Workbench, options: WordPrintOptions): HTMLDialogElement {
  const title = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const dialog = element('dialog', 'office-print-preview word-print-preview');
  const caption = options.quickPrint ? title('直接打印','Quick print') : options.imageTarget ? title('导出页面图片','Export page images') : options.exportPdf ? title('导出 PDF','Export PDF') : options.directPrint ? title('打印','Print') : app.tr('printPreview');
  dialog.setAttribute('aria-label', caption);
  const toolbar = element('div', 'panel-toolbar');
  const settings = element('div', 'word-print-settings');
  const sheets = element('div', 'office-print-sheets word-print-sheets');
  const body = element('div', 'word-print-preview-body');
  const thumbnails = wordPrintThumbnails(title('纸面缩略图', 'Paper thumbnails'), jump);
  body.append(thumbnails.rail, sheets);
  const status = element('output', 'word-print-status');
  status.setAttribute('aria-live', 'polite');
  const controller = new AbortController();
  const source = new Map<string, Promise<WordPrintSource>>();
  let papers: WordPrintSide[] = [];
  let active = 0;
  let firstRender = true;
  let scrollTarget: number | undefined;
  let zoom: number | 'page' | 'width' = 'page';
  let scale = 1;
  const navigation = element('div', 'panel-toolbar word-print-navigation');
  navigation.hidden = true;
  const pager = element('div');
  let pages: ReturnType<typeof createPageControls> | undefined;
  const orientation = element('span', 'word-print-orientation');
  const zoomTools = element('div', 'page-controls');
  const level = input(app.tr('zoomLevel'));
  level.dataset.wordPrintZoom = '';
  level.addEventListener('change', () => setZoom(Number(level.value.replace('%', ''))));
  level.addEventListener('keydown', event => {
    if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); level.blur() }
  });
  const slider = input(title('预览缩放滑杆', 'Preview zoom slider'), '100', 'range');
  slider.min = '10';
  slider.max = '400';
  slider.addEventListener('input', () => setZoom(slider.valueAsNumber));
  const smaller = button(app.tr('zoomOut'), () => setZoom(scale * 100 - 10), 'minus');
  const larger = button(app.tr('zoomIn'), () => setZoom(scale * 100 + 10), 'plus');
  const widthFit = button(app.tr('fitWidth'), () => setZoom('width'), 'move-horizontal');
  const pageFit = button(app.tr('fitPage'), () => setZoom('page'), 'maximize-2');
  const actual = button(app.tr('actualSize'), () => setZoom(100), 'ratio');
  zoomTools.append(smaller, slider, larger, level, actual, widthFit, pageFit);
  navigation.append(pager, orientation, element('span', 'spacer'), zoomTools);
  let generation = 0;
  let busy = false;
  const rangeMode = element('select');
  rangeMode.dataset.wordPrintScope = '';
  for (const [value, label] of [
    ['all', title('全部页', 'All pages')], ['current', title('当前页', 'Current page')], ['range', title('自定义范围', 'Custom range')],
    ['odd',title('奇数页','Odd pages')],['even',title('偶数页','Even pages')],
  ]) rangeMode.add(new Option(label, value));
  if(options.sectionIds?.length)rangeMode.add(new Option(title('节号与页码','Section and page label'),'section'));
  if(options.selectionAvailable)rangeMode.add(new Option(title('选中文字','Selected text'),'selection'));
  const range = input(title('页范围，例如 2,4-6', 'Page range, e.g. 2,4-6'));
  range.dataset.wordPrintRange = '';
  range.hidden = true;
  const toggle = (key: string, text: string, checked: boolean, disabled = false) => {
    const control = element('input');
    control.type = 'checkbox';
    control.dataset.wordPrintOption = key;
    control.checked = checked;
    control.disabled = disabled;
    settings.append(field(text, control));
    control.addEventListener('change', render);
    return control;
  };
  settings.append(field(title('页范围', 'Pages'), rangeMode), range);
  const outputPaper = element('select');
  outputPaper.dataset.wordPrintSize = '';
  outputPaper.add(new Option(title('文档原尺寸', 'Document size'), ''));
  for (const name of paperSizes.keys()) outputPaper.add(new Option(name, name));
  outputPaper.addEventListener('change', render);
  settings.append(field(title('输出纸张', 'Output paper'), outputPaper));
  const desktop = !options.exportPdf && !options.imageTarget && Boolean(window.mokrew?.wordPrinters && window.mokrew?.wordPrint);
  const printer = element('select');
  printer.dataset.wordPrintDevice = '';
  printer.add(new Option(title('系统打印对话框', 'System print dialog'), ''));
  const copies = input(title('份数', 'Copies'), '1', 'number');
  copies.dataset.wordPrintCopies = '';
  copies.min = '1';
  copies.max = '99';
  copies.step = '1';
  const duplexMode = element('select');
  duplexMode.dataset.wordPrintDuplex = '';
  for (const [value, label] of [
    ['simplex', title('单面', 'One-sided')], ['longEdge', title('双面沿长边', 'Two-sided, long edge')],
    ['shortEdge', title('双面沿短边', 'Two-sided, short edge')],
  ]) duplexMode.add(new Option(label, value));
  const manualSummary = element('output', 'word-print-status-manual');
  manualSummary.hidden = true;
  if (desktop) {
    duplexMode.add(new Option(title('手动双面打印', 'Manual duplex printing'), 'manual'));
    duplexMode.addEventListener('change', updateManualSummary);
    settings.append(field(title('打印机', 'Printer'), printer), field(title('份数', 'Copies'), copies),
      field(title('双面设置', 'Sides'), duplexMode), manualSummary);
    void window.mokrew?.wordPrinters().then(devices => {
      if (controller.signal.aborted) return;
      for (const device of devices) printer.add(new Option(device.displayName || device.name, device.name));
    }, () => { /* The system print dialog remains available. */ });
  }
  const collate = desktop && toggle('collate', title('逐份打印', 'Collate copies'), true);
  const reverse = toggle('reverse', title('倒序', 'Reverse order'), false);
  const revisions = toggle('revisions', title('包含修订', 'Include revisions'), options.markup && options.hasRevisions, !options.hasRevisions);
  const notes = toggle('comments', title('包含批注', 'Include comments'), false, !options.hasComments);
  const background = toggle('background', title('打印背景', 'Print background'), false);
  const hiddenText = toggle('hidden',title('包含隐藏文字','Include hidden text'),false);
  const updateFields = toggle('fields',title('仅在输出时更新域','Update fields for output only'),
    Boolean(options.exportPdf && options.fieldsAvailable),!options.fieldsAvailable);
  const layout = element('select');
  layout.dataset.wordPrintLayout = '';
  for (const [value, label] of [
    ['single', title('每面一页', 'One page per side')], ['two', title('每面两页', 'Two pages per side')],
    ['four', title('每面四页', 'Four pages per side')], ['booklet', title('册页', 'Booklet')],
  ]) layout.add(new Option(label, value));
  layout.value = options.layout;
  const binding = element('select');
  binding.dataset.wordPrintBinding = '';
  binding.add(new Option(title('左侧', 'Left'), 'left'));
  binding.add(new Option(title('右侧', 'Right'), 'right'));
  binding.value = options.binding;
  const bindingField = field(title('装订方向', 'Binding'), binding);
  bindingField.hidden = layout.value !== 'booklet';
  if (desktop && options.manualDuplex) duplexMode.value = 'manual';
  else if (layout.value === 'booklet') duplexMode.value = 'shortEdge';
  const thumbSize = element('select');
  thumbSize.dataset.wordPrintThumbSize = '';
  for (const [value, label] of [['64', title('小', 'Small')], ['100', title('中', 'Medium')], ['144', title('大', 'Large')]]) {
    thumbSize.add(new Option(label, value));
  }
  thumbSize.value = '100';
  thumbSize.addEventListener('change', () => thumbnails.resize(Number(thumbSize.value)));
  settings.append(field(title('纸面布局', 'Paper layout'), layout), bindingField, field(title('缩略图', 'Thumbnail size'), thumbSize));
  const print = textButton(title('打印', 'Print'), () => app.act(() => produce('print')), 'printer');
  print.dataset.wordPrint = '';
  const exportPdf = !options.directPrint && window.mokrew?.wordPrintPdf ? textButton(title('导出 PDF', 'Export PDF'), () =>
    app.act(() => produce('pdf')), 'file-down') : undefined;
  const exportImages = !options.directPrint && window.mokrew?.wordPrintPdf ? textButton(title('导出页面图片', 'Export page images'), () =>
    app.act(() => produce('image')), 'image-down') : undefined;
  if (exportPdf) exportPdf.dataset.wordPrintExportPdf = '';
  if (exportPdf && options.exportPdf) exportPdf.classList.add('primary-button');
  if (exportImages) exportImages.dataset.wordPrintExportImages = '';
  if (exportImages && options.imageTarget) exportImages.classList.add('primary-button');
  const controls = [print, exportPdf, exportImages].filter(control => control !== undefined);
  if (options.quickPrint && desktop) {
    settings.replaceChildren(field(title('打印机','Printer'),printer),
      element('span','muted',title('全部页面，1 份。确认后打印。','All pages, one copy. Confirm to print.')));
  }
  for (const control of controls) control.disabled = true;
  // Workbench hints sit behind native modal dialogs and could consume the first Escape.
  const close = button(app.tr('close'), () => dialog.close(), 'x');
  close.title = app.tr('close');
  delete close.dataset.hint;
  toolbar.append(element('strong', '', caption), element('span', 'spacer'), status, print, ...(exportPdf && exportImages ? [exportPdf, exportImages] : []),
    close);

  let task:AbortController|undefined;
  const images=options.imageTarget&&exportImages
    ? wordImageControls(app,options.imageTarget,settings,rangeMode,range,render) : undefined;
  if(images){
    dialog.dataset.wordImageExport='';
    print.remove();exportPdf?.remove();
  }
  const protection=options.exportPdf&&app.localRuntime?wordPdfProtection(title):undefined;
  const pdf=options.exportPdf&&exportPdf?wordPdfControls(title,options.name,rangeMode,range,settings,exportPdf,notes,revisions,
    render,()=>task?.abort(),options.pdfSource,
    options.folder?()=>wordPdfFolders(app,dialog,options,async(file,signal)=>{
      const content=await file.read(false,signal,{selection:false,updateFields:false,includeHidden:false});
      return {
        count:content.pages.length,
        select:value=>wordPrintRange(value,content.pages.length),
        save:async(indices,name,path,quality,signal)=>{
          await content.prepare?.(indices);
          signal.throwIfAborted();
          const logical=indices.map(index=>previewPage(itemAt(content.pages, index-1),index,true,false,[],''));
          isolatePrintLinks(logical,file.bookmarks??[]);
          const stage=element('div','document-body office-print-measure');
          stage.setAttribute('aria-hidden','true');
          stage.append(...logical.map(page=>page.node));
          dialog.append(stage);
          try{
            await projectWordDrawingConnections(stage,signal);
            const {base64,plan}=await prepareWordPrintPdf(name,logical,signal,undefined,quality,[]);
            if(!file.folder)throw new Error(title('未选择输出文件夹','Missing output folder'));
            return await file.folder.save(path,name,base64,plan,signal,protection?.read());
          }finally{stage.remove()}
        },
      };
    }):undefined,protection?.panel):undefined;
  if(pdf){
    dialog.dataset.wordPdfExport='';
    print.remove();exportImages?.remove();
    if(exportPdf?.lastChild)exportPdf.lastChild.textContent=title('开始输出','Export');
  }
  function printSettings(): PrintDeviceSettings | undefined {
    const number = copies.valueAsNumber;
    if (!Number.isInteger(number) || number < 1 || number > 99) return;
    const duplex = duplexMode.value === 'longEdge' || duplexMode.value === 'shortEdge' ? duplexMode.value : 'simplex';
    return { deviceName: printer.value, copies: number, collate: Boolean(collate && collate.checked), duplex, background: background.checked };
  }

  function updateManualSummary(): void {
    manualSummary.hidden = duplexMode.value !== 'manual' || !papers.length;
    const fronts = Math.ceil(papers.length / 2), backs = Math.floor(papers.length / 2);
    manualSummary.textContent = title('每份正面 ' + fronts + ' 页，背面 ' + backs + ' 页',
      'Per copy: ' + fronts + ' fronts, ' + backs + ' backs')
      + (fronts > backs ? title('，末张背面留白', ', last back blank') : '');
    if (!manualSummary.hidden && backs) {
      const passes=manualPasses(papers);
      const sequence=(sides:readonly WordPrintSide[])=>sides.slice(0,8).map(p=>p.index).join(', ')+(sides.length>8?' …':'');
      const blank=fronts>backs?title('空白, ','blank, '):'';
      manualSummary.append(' · '+title('先打印正面 ','Fronts ')+sequence(passes.fronts)
        +title('，按打印机要求翻面后打印背面 ','. Flip as indicated by your printer, then print backs ')+blank+sequence(passes.backs));
    }
  }

  function manualPasses(sides:readonly WordPrintSide[]) {
    return {fronts:sides.filter((_,i)=>i%2===0),backs:sides.filter((_,i)=>i%2===1).reverse()};
  }

  async function printManualDuplex(sides: readonly WordPrintSide[], job: PrintDeviceSettings): Promise<void> {
    // Pair the actual preview sides, after range, reversal and imposition.
    // Each pass is a simplex job. Never start the second pass on cancellation.
    const {fronts,backs}=manualPasses(sides);
    const { signal } = controller;
    status.textContent = title('正在打印正面…', 'Printing fronts…');
    const accepted = await printWordPagesWithSettings(options.name, fronts, signal, job);
    if (!accepted || !backs.length || signal.aborted || !dialog.open) return;
    if (fronts.length > backs.length) {
      const { width, height } = itemAt(fronts, fronts.length - 1);
      const node = element('div', 'word-print-paper');
      node.dataset.wordPrintBlank = '';
      node.style.inlineSize = width + 'px';
      node.style.blockSize = height + 'px';
      backs.unshift({ node, width, height, index: sides.length + 1, label: '' });
    }
    status.textContent = title('等待翻纸', 'Waiting for paper');
    const prompt = element('dialog', 'word-settings word-print-flip');
    const caption = title('手动双面打印', 'Manual duplex printing');
    prompt.setAttribute('aria-label', caption);
    const footer = element('div', 'word-settings-footer');
    const cancel = button(app.tr('cancel'), () => prompt.close(), undefined, 'flat-button');
    const resume = button(title('继续打印背面', 'Print backs'), () => prompt.close('print'), undefined, 'primary-button');
    footer.append(cancel, resume);
    prompt.append(element('h2', '', caption), element('p', '', manualSummary.textContent ?? ''), element('p', '',
      title('请等待正面打印完成，保持纸张顺序，按打印机进纸方向翻面后重新放入。背面将按倒序打印。请在系统打印窗口中保持单面打印。',
        'Wait for the fronts to finish. Keep the stack in order, flip it for your printer and reload it. Backs print in reverse order. Use one-sided printing in the system dialog.')), footer);
    const confirmed = await new Promise<boolean>(resolve => {
      const stop = () => prompt.close();
      signal.addEventListener('abort', stop, { once: true });
      prompt.onclose = () => {
        signal.removeEventListener('abort', stop);
        prompt.remove();
        resolve(prompt.returnValue === 'print');
      };
      document.body.append(prompt);
      prompt.showModal();
      cancel.focus();
    });
    if (!confirmed || signal.aborted || !dialog.open) return;
    status.textContent = title('正在打印背面…', 'Printing backs…');
    await printWordPagesWithSettings(options.name, backs, signal, job);
  }

  async function produce(kind: 'print' | 'pdf' | 'image') {
    if (busy || !papers.length) return;
    const settings = printSettings();
    if (kind === 'print' && desktop && !settings) return;
    busy = true;
    task=new AbortController();
    const signal=AbortSignal.any([controller.signal,task.signal]);
    pdf?.report('running',title('正在生成 PDF…','Creating PDF…'));
    for (const control of controls) control.disabled = true;
    status.textContent = kind === 'print' ? title('准备打印…', 'Preparing print…')
      : kind === 'pdf' ? title('正在生成 PDF…', 'Creating PDF…') : title('正在生成图片…', 'Creating images…');
    try {
      if (kind === 'image') {
        images?.lock(true);
        const result=await exportWordPrintImages(options.name,papers,signal,options.images,images?.output());
        if(result&&!signal.aborted)images?.complete(result);
      }
      else if (kind === 'pdf') {
        const name=pdf?.name()??options.name;
        await exportWordPrintPdf(name, papers, signal, (bytes,plan,abort)=>options.finalize(bytes,plan,abort,protection?.read()),
          pdf?.scanned()?options.images:undefined,pdf?.quality(),pdf?.metadata(papers));
        signal.throwIfAborted();
        pdf?.created(name);
        pdf?.report('complete',title('已生成 ','Created ')+name);
      }
      else if (desktop && settings && duplexMode.value === 'manual') await printManualDuplex(papers, settings);
      else if (desktop && settings) await printWordPagesWithSettings(options.name, papers, controller.signal, settings);
      else await printOfficePages(options.name, papers, options.fonts, 'word');
    } catch (error) {
      if(pdf&&!controller.signal.aborted){
        if(signal.aborted)pdf.report('cancelled',title('已取消输出','Export cancelled'));
        else pdf.report('failed',error instanceof Error?error.message:String(error));
      }else if (images&&!controller.signal.aborted) images.failed(error);
      else if (!controller.signal.aborted) throw error;
    } finally {
      task=undefined;
      images?.lock(false);
      busy = false;
      if (!controller.signal.aborted) render();
    }
  }
  copies.addEventListener('input', () => {
    if (printSettings()) copies.removeAttribute('aria-invalid');
    else copies.setAttribute('aria-invalid', 'true');
    if (collate) collate.disabled = copies.valueAsNumber === 1;
    print.disabled = busy || !papers.length || !printSettings();
  });
  if (collate) collate.disabled = true;
  dialog.append(toolbar, settings, body, navigation);
  rangeMode.addEventListener('change', render);
  range.addEventListener('input', render);
  layout.addEventListener('change', () => {
    if (layout.value === 'booklet' && duplexMode.value !== 'manual') duplexMode.value = 'shortEdge';
    render();
  });
  binding.addEventListener('change', render);
  sheets.addEventListener('scroll', trackPaper, { signal: controller.signal, passive: true });
  const size = new ResizeObserver(() => {
    resize();
    jump(active);
  });
  size.observe(sheets);
  dialog.addEventListener('close', () => {
    controller.abort();
    size.disconnect();
    protection?.dispose();
    thumbnails.dispose();
    dialog.remove();
  }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  if(options.directPrint){
    dialog.dataset.wordDirectPrint='';
    print.classList.add('primary-button');
    if(options.quickPrint)close.focus();
    else if(desktop)copies.focus();
  }
  render();
  return dialog;

  function paperCaption(paper: WordPrintSide): string {
    if (paper.sheet && paper.face) {
      const face = paper.face === 'front' ? title('正面', 'Front') : title('背面', 'Back');
      return title('纸张 ' + paper.sheet, 'Sheet ' + paper.sheet) + ' · ' + face;
    }
    if (paper.node.dataset.wordPrintOutputSide !== undefined) return title('第 ' + paper.index + ' 面', 'Side ' + paper.index);
    const page = title('第 ' + paper.index + ' 页', 'Page ' + paper.index);
    return page + (paper.label && paper.label !== String(paper.index) ? ' · ' + paper.label : '');
  }

  function changeActive(index: number, reveal = false): void {
    active = index;
    thumbnails.selected(active, reveal);
    pages?.update(index + 1);
    const paper = papers[index];
    if (paper) {
      const w=Math.round(paper.width*25.4/96),h=Math.round(paper.height*25.4/96);
      const size=[Math.min(w,h),Math.max(w,h)].join('x');
      const type=({ '210x297':'A4','148x210':'A5','297x420':'A3','216x279':'Letter','216x356':'Legal' })[size];
      orientation.textContent=(paper.width>paper.height?title('横向','Landscape'):title('纵向','Portrait'))+
        ' · '+(type?type+' ':'')+w+' × '+h+' mm';
    }
  }

  function jump(index: number): void {
    const figure = papers[index]?.node.parentElement;
    if (!figure) return;
    const inset = parseFloat(getComputedStyle(sheets).paddingTop) || 0;
    sheets.scrollTop += figure.getBoundingClientRect().top - sheets.getBoundingClientRect().top - inset;
    // Several small sheets may share the last scroll position. Keep the chosen
    // sheet selected until the user actually scrolls away from it.
    scrollTarget = sheets.scrollTop;
    changeActive(index, true);
  }

  function trackPaper(): void {
    if (!papers.length || scrollTarget !== undefined && Math.abs(scrollTarget - sheets.scrollTop) < 1) return;
    scrollTarget = undefined;
    const top = sheets.getBoundingClientRect().top + 28;
    if (sheets.scrollTop > 0 && sheets.scrollTop + sheets.clientHeight >= sheets.scrollHeight - 2) {
      changeActive(papers.length - 1, true);
      return;
    }
    let low = 0;
    let high = papers.length - 1;
    while (low < high) {
      const mid = Math.ceil((low + high) / 2);
      if (itemAt(papers, mid).node.getBoundingClientRect().top <= top) low = mid;
      else high = mid - 1;
    }
    if (low !== active) changeActive(low, true);
  }

  function setZoom(value: typeof zoom): void {
    if (typeof value !== 'number') zoom = value;
    else if (Number.isFinite(value) && value > 0) zoom = Math.min(400, Math.max(10, Math.round(value)));
    resize();
    jump(active);
  }

  function resize(): void {
    const width = sheets.clientWidth - 30;
    const height = sheets.clientHeight - 50;
    const widest = papers.reduce((maximum, paper) => Math.max(maximum, paper.width), 1);
    const tallest = papers.reduce((maximum, paper) => Math.max(maximum, paper.height), 1);
    if (!papers.length || width <= 0 || height <= 0) return;
    scale = zoom === 'page' ? Math.min(1, width / widest, height / tallest)
      : zoom === 'width' ? width / widest : zoom / 100;
    const percent = Math.round(scale * 100);
    level.value = percent + '%';
    slider.value = String(percent);
    smaller.disabled = percent <= 10;
    larger.disabled = percent >= 400;
    pageFit.setAttribute('aria-pressed', String(zoom === 'page'));
    widthFit.setAttribute('aria-pressed', String(zoom === 'width'));
    actual.setAttribute('aria-pressed', String(zoom === 100));
    for (const paper of papers) {
      const preview = paper.node.parentElement;
      if (preview) preview.style.zoom = String(scale);
      for (const margin of paper.node.querySelectorAll<HTMLElement>('.word-print-comments')) {
        margin.style.zoom = '1';
        if (!margin.parentElement) continue;
        const available = parseFloat(margin.parentElement.style.blockSize) - 48;
        if (margin.scrollHeight > available) margin.style.zoom = String(available / margin.scrollHeight);
      }
    }
  }

  function render(): void {
    const ticket = ++generation;
    const scope = rangeMode.value;
    const markup = revisions.checked;
    pdf?.ready(false);
    if(pdf&&!pdf.included()){
      papers=[];
      navigation.hidden=true;
      sheets.replaceChildren();
      thumbnails.mount([],paperCaption);
      status.textContent=title('没有待输出的文件','No file to export');
      return;
    }
    range.hidden = scope !== 'range' && scope !== 'section';
    range.placeholder=scope==='section'?title('节号:页码，如 1:iv,2:31','Section:page, e.g. 1:iv,2:31'):'2,4-6';
    updateFields.disabled=!options.fieldsAvailable||scope==='selection';
    const paperLayout = layout.value === 'two' || layout.value === 'four' || layout.value === 'booklet' ? layout.value : 'single';
    bindingField.hidden = paperLayout !== 'booklet';
    print.disabled = true;
    if (exportPdf) exportPdf.disabled = true;
    if (exportImages) exportImages.disabled = true;
    status.textContent = title('正在生成页面…', 'Rendering pages…');
    const projection={...optionalField('paper', paperSizes.get(outputPaper.value)),includeHidden:hiddenText.checked,updateFields:updateFields.checked&&!updateFields.disabled,selection:scope==='selection'};
    const key=JSON.stringify([markup,projection]);
    let pending = source.get(key);
    if (!pending) {
      pending = options.read(markup, controller.signal,projection);
      if(source.size>=3){
        const first=source.keys().next();
        if(!first.done)source.delete(first.value);
      }
      source.set(key, pending);
    }
    void pending.then(async content => {
      if (controller.signal.aborted || ticket !== generation) return;
      const count = content.pages.length;
      const interval=pdf?.range(count,options.current);
      const selected = scope==='between'?interval:scope === 'range' ? wordPrintRange(range.value, count)
        : scope === 'section' ? sectionRange(range.value,content.pages,options.sectionIds??[])
        : scope === 'current' ? [Math.min(count, options.current)] : content.pages.map((_, index) => index + 1)
          .filter(index=>scope==='odd'?index%2===1:scope==='even'?index%2===0:true);
      if (!selected?.length || !count) {
        if (!selected) range.setAttribute('aria-invalid', 'true');
        papers = [];
        updateManualSummary();
        navigation.hidden = true;
        sheets.replaceChildren();
        thumbnails.mount([], paperCaption);
        status.textContent = scope==='section'?title('请输入节号与原稿页码，例如 1:iv,2:31','Enter a section and page label, e.g. 1:iv,2:31'):
          scope === 'range' && count ? title('请输入 1 至 ' + count + ' 之间的有效页范围', 'Enter a valid range from 1 to ' + count)
          : title('没有可打印的页面', 'No printable pages');
        return;
      }
      range.removeAttribute('aria-invalid');
      await content.prepare?.(selected);
      if (controller.signal.aborted || ticket !== generation) return;
      const comments = notes.checked ? commentsByPage(content) : new Map<number, PrintThread[]>();
      const pageOrder = reverse.checked && paperLayout !== 'booklet' ? selected.toReversed() : selected;
      const logical = pageOrder.map(index => previewPage(itemAt(content.pages, index - 1), index, background.checked, markup,
        comments.get(index - 1) ?? [], title('未知作者', 'Unknown author')));
      isolatePrintLinks(logical,options.bookmarks??[]);
      pdf?.decorate(logical);
      images?.decorate(logical);
      papers = wordPrintSides(logical, paperLayout, binding.value === 'right' ? 'right' : 'left', options.pagesPerBooklet);
      if (reverse.checked && paperLayout === 'booklet') {
        const sheetOrder = new Map<number | undefined, WordPrintSide[]>();
        for (const paper of papers) {
          const order = sheetOrder.get(paper.sheet) ?? [];
          order.push(paper);
          sheetOrder.set(paper.sheet, order);
        }
        papers = [...sheetOrder.values()].reverse().flat();
      }
      sheets.replaceChildren(...papers.map(paper => {
        const preview = element('figure', 'word-print-sheet');
        preview.append(paper.node, element('figcaption', 'word-print-sheet-label', paperCaption(paper)));
        return preview;
      }));
      resize();
      await projectWordDrawingConnections(sheets, controller.signal);
      if (controller.signal.aborted || ticket !== generation) return;
      status.textContent = paperLayout === 'single' ? selected.length + ' / ' + count
        : title(papers.length + ' 面 · ' + selected.length + ' / ' + count + ' 页',
          papers.length + ' sides · ' + selected.length + ' / ' + count + ' pages');
      updateManualSummary();
      thumbnails.mount(papers, paperCaption);
      pages = createPageControls(app, papers.length, page => jump(page - 1), () => {},
        paperLayout === 'single' ? app.tr('page') : title('纸面', 'Side'));
      pages.modes.remove();
      if(pdf){
        const first=button(title('首页','First page'),()=>jump(0),'chevrons-left');
        const last=button(title('末页','Last page'),()=>jump(papers.length-1),'chevrons-right');
        pages.bar.prepend(first);pages.bar.append(last);
      }
      pager.replaceChildren(pages.bar);
      navigation.hidden = false;
      if (firstRender) {
        firstRender = false;
        const current = String(options.current);
        active = Math.max(0, papers.findIndex(({ node }) => node.dataset.wordPrintPage === current ||
          node.querySelector('[data-word-print-source="' + current + '"]')));
      }
      resize();
      jump(Math.min(active, papers.length - 1));
      print.disabled = busy || (desktop && !printSettings());
      if (exportPdf) exportPdf.disabled = busy;
      pdf?.ready(!busy);
      if (exportImages) exportImages.disabled = busy;
    }).catch((error: unknown) => {
      if (source.get(key) === pending) source.delete(key);
      if (controller.signal.aborted || ticket !== generation) return;
      papers = [];
      updateManualSummary();
      navigation.hidden = true;
      sheets.replaceChildren();
      thumbnails.mount([], paperCaption);
      status.textContent = error instanceof Error ? error.message : String(error);
    });
  }
}
