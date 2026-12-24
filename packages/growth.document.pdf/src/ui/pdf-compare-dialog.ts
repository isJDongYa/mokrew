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
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Box = [number, number, number, number];
type Word = { text: string; box: Box };
type Page = { name: string; page: number; total: number; image?: string; width: number; height: number };
type Change = { before: Word[]; after: Word[] };
export type PdfComparison = {
  original: Page;
  comparison: Page;
  difference: string;
  changedPixels: number;
  totalPixels: number;
  dimensionsChanged: boolean;
  hasText: boolean;
  changes: Change[];
  alignment?: {index:number;pair:{changes:string[]};pairs:unknown[]};
};
type Read = (left: number, right: number, signal: AbortSignal, align:boolean, pairIndex?:number) => Promise<PdfComparison>;

export function openPdfComparison(app: Workbench, start: number, read: Read) {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const dialog = element('dialog', 'pdf-compare-dialog');
  const title = local('比对 PDF', 'Compare PDFs');
  dialog.setAttribute('aria-label', title);
  const header = element('header', 'pdf-compare-title');
  header.append(element('strong', '', title), button(local('关闭比对', 'Close comparison'), () => dialog.close(), 'x'));
  const toolbar = element('div', 'pdf-compare-toolbar');
  const pageInput = (caption: string) => {
    const control = input(caption, String(start), 'number');
    control.min = '0';
    control.step = '1';
    return control;
  };
  const leftLabel = local('原稿页码', 'Original page');
  const rightLabel = local('对照页码', 'Comparison page');
  const left = pageInput(leftLabel), right = pageInput(rightLabel);
  const previous = button(local('上一组页面', 'Previous page pair'), () => step(-1), 'chevron-left');
  const next = button(local('下一组页面', 'Next page pair'), () => step(1), 'chevron-right');
  const compare = textButton(local('比对所选页面', 'Compare selected pages'), () => app.act(load), 'refresh-cw');
  const difference = textButton(local('像素差异', 'Pixel differences'), () => {
    showDifference = !showDifference;
    paintPages();
  }, 'blend');
  let aligned=false;
  const align=textButton(local('自动对齐','Align pages'),()=>app.act(async()=>{
    aligned=!aligned;
    await load();
  }),'list-ordered');
  toolbar.append(previous, field(leftLabel, left), field(rightLabel, right), next, compare, align, difference);
  const content = element('div', 'pdf-compare-content');
  const pages = element('div', 'pdf-compare-pages');
  const matches = element('aside', 'pdf-compare-changes');
  const status = element('footer', 'pdf-compare-status muted');
  status.setAttribute('role', 'status');
  content.append(pages, matches);
  dialog.append(header, toolbar, content, status);
  let controller: AbortController | undefined;
  let result: PdfComparison | undefined;
  let active = -1;
  let showDifference = false;

  function syncControls() {
    const busy = Boolean(controller);
    align.disabled=busy;
    align.setAttribute('aria-pressed',String(aligned));
    for (const control of [left, right, compare]) control.disabled = busy || aligned;
    previous.disabled = busy || !result || Number(left.value) <= 1 && Number(right.value) <= 1;
    const hasNext = (control: HTMLInputElement, total: number) => control.valueAsNumber > 0 && control.valueAsNumber < total;
    next.disabled = busy || !result || !hasNext(left, result.original.total) && !hasNext(right, result.comparison.total);
    if(aligned) {
      previous.disabled=busy||!result?.alignment||!result.alignment.index;
      next.disabled=busy||!result?.alignment||result.alignment.index+1>=result.alignment.pairs.length;
    }
    difference.disabled = busy || !result;
    difference.setAttribute('aria-pressed', String(showDifference));
    content.setAttribute('aria-busy', String(busy));
  }

  function step(delta: number) {
    if (!result) return;
    if(aligned&&result.alignment){
      const index=result.alignment.index+delta;
      app.act(()=>load(index));
      return;
    }
    const move = (control: HTMLInputElement, total: number) => {
      const number = control.valueAsNumber === 0 ? total + 1 : control.valueAsNumber;
      const page = Math.max(1, number + delta);
      control.value = String(page > total ? 0 : page);
    };
    move(left, result.original.total);
    move(right, result.comparison.total);
    app.act(load);
  }

  function pageCard(page: Page, words: Word[], side: 'before' | 'after') {
    const caption = side === 'before' ? local('原稿', 'Original') : local('对照稿', 'Comparison');
    const sheet = element('section', 'pdf-compare-sheet');
    sheet.dataset.side = side;
    sheet.dataset.page = String(page.page);
    sheet.append(element('div', 'pdf-compare-page-title', caption + ' · ' + page.name + (page.page ? ' · ' + page.page + '/' + page.total : '')));
    if (!page.image) {
      sheet.append(element('p', 'muted', local('此侧没有对应页面', 'No corresponding page on this side')));
      return sheet;
    }
    const surface = element('div', 'pdf-compare-surface');
    surface.style.aspectRatio = page.width + ' / ' + page.height;
    const raster = element('img');
    raster.alt = caption + ' ' + page.page;
    raster.src = 'data:image/png;base64,' + page.image;
    surface.append(raster);
    for (const { text, box } of words) {
      const mark = element('span', 'pdf-compare-mark');
      mark.title = text;
      mark.style.left = box[0] * 100 + '%';
      mark.style.top = box[1] * 100 + '%';
      mark.style.width = (box[2] - box[0]) * 100 + '%';
      mark.style.height = (box[3] - box[1]) * 100 + '%';
      surface.append(mark);
    }
    sheet.append(surface);
    return sheet;
  }

  function paintPages(locate = false) {
    if (!result) return;
    const focused = matches.contains(document.activeElement);
    const change = result.changes[active];
    pages.dataset.mode = showDifference ? 'pixels' : 'pages';
    if (showDifference) {
      const image = element('img', 'pdf-compare-difference');
      image.alt = local('两页的像素差异', 'Pixel differences between the two pages');
      image.src = 'data:image/png;base64,' + result.difference;
      pages.replaceChildren(image);
    } else {
      pages.replaceChildren(pageCard(result.original, change?.before ?? [], 'before'),
        pageCard(result.comparison, change?.after ?? [], 'after'));
      if (locate) pages.querySelector('.pdf-compare-mark')?.scrollIntoView({ block: 'center', inline: 'nearest' });
    }
    difference.setAttribute('aria-pressed', String(showDifference));
    for (const item of matches.querySelectorAll<HTMLElement>('[data-change]')) {
      item.setAttribute('aria-pressed', String(Number(item.dataset.change) === active));
    }
    if (focused) matches.querySelector<HTMLElement>('[aria-pressed="true"]')?.focus({ preventScroll: true });
  }

  const excerpt = (words: Word[]) => words.map(word => word.text).join(' ').slice(0, 160);
  function paintChanges() {
    if (!result) return;
    const heading = element('strong', '', local('文字变更', 'Text changes') + ' · ' + result.changes.length);
    matches.replaceChildren(heading);
    if (!result.changes.length) {
      matches.append(element('p', 'muted', result.hasText ? local('未发现文字变更', 'No text changes found')
        : local('所选页面没有可提取的文字', 'These pages have no extractable text')));
    }
    for (const [index, change] of result.changes.entries()) {
      const before = excerpt(change.before), after = excerpt(change.after);
      const title = [before && '− ' + before, after && '+ ' + after].filter(Boolean).join('  ');
      const item = button(title, () => { active = index; showDifference = false; paintPages(true); }, undefined, 'pdf-compare-change');
      item.dataset.change = String(index);
      const removals = before ? [element('span', 'pdf-compare-removed', '− ' + before)] : [];
      const additions = after ? [element('span', 'pdf-compare-added', '+ ' + after)] : [];
      item.replaceChildren(...removals, ...additions);
      matches.append(item);
    }
  }

  async function load(index?:number) {
    if (controller || !dialog.open) return;
    const l = left.valueAsNumber, r = right.valueAsNumber;
    if (![l, r].every(value => Number.isSafeInteger(value) && value >= 0) || l + r === 0
      || !left.checkValidity() || !right.checkValidity()) {
      status.textContent = local('请输入有效页码。0 表示此侧没有对应页。', 'Enter valid page numbers. Use 0 for a missing page.');
      return;
    }
    const current = new AbortController();
    controller = current;
    status.textContent = local('正在比对页面', 'Comparing pages');
    syncControls();
    try {
      result = await read(l, r, current.signal,aligned,index);
      if (current.signal.aborted) return;
      left.value = String(result.original.page);
      right.value = String(result.comparison.page);
      left.max = String(result.original.total);
      right.max = String(result.comparison.total);
      active = -1;
      paintChanges();
      paintPages();
      pages.scrollTop = 0;
      status.textContent = local('变化像素 ', 'Changed pixels ')
        + new Intl.NumberFormat(undefined, { style: 'percent', maximumFractionDigits: 2 }).format(result.changedPixels / result.totalPixels)
        + (result.dimensionsChanged ? ' · ' + local('页面尺寸不同', 'Page dimensions differ') : '');
      if(result.alignment){
        const {index,pair,pairs}=result.alignment;
        const captions:Record<string,string>={inserted:local('插入','Inserted'),deleted:local('删除','Deleted'),moved:local('调序','Moved'),
          text:local('文字变化','Text changed'),objects:local('图形或版式变化','Graphics or layout changed'),
          reencoded:local('重新编码','Re-encoded'),visual:local('画面差异','Visual difference'),
          'render-environment':local('渲染环境差异','Rendering environment differs')};
        status.textContent=(index+1)+' / '+pairs.length+' · '+
          (pair.changes.map(key=>captions[key]??key).join(' · ')||local('本页相同','Same page'))+' · '+status.textContent;
      }
    } catch (error) {
      if (!current.signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    } finally {
      if (controller === current) { controller = undefined; syncControls(); }
    }
  }

  for (const control of [left, right]) control.addEventListener('keydown', event => {
    if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); app.act(load); }
  });
  dialog.addEventListener('close', () => { controller?.abort(); dialog.remove(); }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  app.act(load);
  return { dispose() { controller?.abort(); dialog.close(); } };
}
