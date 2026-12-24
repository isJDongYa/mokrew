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
import { cloneWordElement } from './word-dom.js';
import { literalWordSearch, wordSearchRanges } from '@mokrew/docx-shared/search';
import { countWordText, hiddenFromWordCount, omittedFromWordCount, wordStatistics, type CountPart } from '@mokrew/docx-shared/word-statistics';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, type Fields, records, stringValue, object } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

export { countWordText, wordStatistics };

type TextCursor = Pick<Range, 'endContainer' | 'endOffset'>;
type PageRoot = HTMLElement | DocumentFragment;

// Read-only page stories have no editing handle. They still belong to
// their own story when a body selection crosses the physical page edge.
const auxiliary = '[data-word-story], .word-page-story, .word-page-notes';
const decoration = 'button, select, textarea, rt, [hidden], [aria-hidden="true"], [data-word-repeated-header]';

// The status bar includes pending deletions as separate words. Join adjacent
// runs of like kind so style boundaries never split a word.
export function countWordParagraph(block: Fields): number {
  const runs = records(block.runs);
  if (!runs.some(run => run.math || omittedFromWordCount(run))) return countWordText(stringValue(block.text));
  let total = 0, text = '', deleted = false;
  for (const run of runs) {
    if (hiddenFromWordCount(run)) continue;
    const removed = omittedFromWordCount(run);
    if (removed !== deleted || run.math) {
      total += countWordText(text);
      text = '';
      deleted = removed;
    }
    // The bar uses the visible equation symbols. The dialog additionally
    // counts equation structure such as numerator and denominator slots.
    if (run.math) total += Array.from(stringValue(run.text).replace(/\s/gu, '')).length;
    else text += stringValue(run.text);
  }
  return total + countWordText(text);
}

export function countWordBody(word: Fields): number {
  const notes = new Set<string>();
  let total = 0;
  function visit(blocks: Fields[]) {
    for (const block of blocks) {
      if (block.type === 'paragraph') {
        total += countWordParagraph(block);
        for (const run of records(block.runs)) {
          if (run.noteReference) {
            const ref = object(run.noteReference);
            notes.add(ref.noteType + ':' + ref.noteId);
          }
          if (run.image) visit(records(object(object(run.image).box).paragraphs));
        }
      } else if (block.type === 'table') {
        for (const row of records(block.rows)) for (const cell of records(row.cells)) {
          if (cell.verticalMerge !== 'continue') visit(records(cell.blocks));
        }
      } else if (block.type === 'alt-chunk') visit(records(block.blocks));
    }
  }
  visit(records(word.blocks));
  for (const kind of ['footnote', 'endnote']) for (const note of records(word[kind + 's'])) {
    if (notes.has(kind + ':' + note.id)) visit(records(note.blocks));
  }
  return total;
}

export function showWordCount(tools:OfficeTools, anchor:HTMLElement, selected:string, word:Fields, pages:number,
  ranges?:CountPart[],restore?:()=>void) {
  const title=tools.label(['字数统计','Word Count']);
  const panel=element('dialog','word-settings word-count-panel');
  panel.dataset.wordCountScope=selected?'selection':'document';
  panel.setAttribute('aria-label',title);
  const stats=element('dl');
  const check=input(tools.label(['包括文本框、脚注和尾注','Include text boxes, footnotes and endnotes']),'','checkbox');
  check.checked=true;
  const label=element('label');
  label.append(check,element('span','',check.placeholder));
  const format=new Intl.NumberFormat();
  const paint=()=>{
    const values={pages,...wordStatistics(word,selected,ranges,check.checked)};
    const labels=[
      ['pages',['页数','Pages']],['words',['字数','Words']],
      ['characters',['字符数（不计空格）','Characters excluding spaces']],
      ['characters-with-spaces',['字符数（计空格）','Characters including spaces']],
      ['paragraphs',['段落数','Paragraphs']],['western',['非中文单词','Non-Asian words']],['asian',['中文字符','Asian characters']],
    ] as const;
    stats.replaceChildren();
    for(const [kind,caption] of labels) {
      const result=element('dd','',values[kind] || kind!=='pages' ? format.format(values[kind]) : '—');
      result.dataset.wordCount=kind;
      stats.append(element('dt','',tools.label(caption)),result);
    }
  };
  check.onchange=paint;
  paint();
  const footer=element('div','word-settings-footer');
  footer.append(button(tools.label(['关闭','Close']),()=>panel.close(),undefined,'primary-button'));
  panel.append(element('h2','',title),element('strong','',tools.label(selected?['选区','Selection']:['全文','Document'])),stats,label,footer);
  panel.onclose=()=>{ panel.remove();restore?.() };
  tools.app.popups.closeAll();
  (anchor.closest('.document-pane')??document.body).append(panel);
  panel.showModal();
  check.focus();
}

function sourceText(paragraph: HTMLElement): Text[] {
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT, {
    acceptNode(node) {
      const owner = node.parentElement?.closest(decoration);
      return node.textContent && (!owner || !paragraph.contains(owner)) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT;
    },
  });
  const nodes: Text[] = [];
  while (walker.nextNode()) if (walker.currentNode instanceof Text) nodes.push(walker.currentNode);
  return nodes;
}

export function findWordText(roots: readonly PageRoot[], query: string, previous?: TextCursor,
  reveal?: (paragraph: HTMLElement) => void): Range | undefined {
  const expression = literalWordSearch(query);
  let waitingForCursor = Boolean(previous);
  let first: { start: Text; end: Text; from: number; to: number; source: HTMLElement } | undefined;
  for (const root of roots) for (const source of root.querySelectorAll<HTMLElement>('p')) {
    if (source.parentElement?.closest('[data-word-repeated-header]')) continue;
    let value = '';
    const chunks = sourceText(source).map(node => {
      const start = value.length;
      value += node.data;
      return { node, start };
    });
    const cursor = waitingForCursor && chunks.find(({ node }) => node === previous?.endContainer);
    const from = cursor && previous ? cursor.start + previous.endOffset : 0;
    if (cursor) waitingForCursor = false;
    let match: { start: number; end: number } | undefined;
    for (const hit of wordSearchRanges(value, expression, {exactWidth:true})) {
      if (hit.start >= from) { match = hit; break }
    }
    if (!match) continue;
    const start = chunks.findLast(chunk => chunk.start <= match.start);
    const end = chunks.findLast(chunk => chunk.start < match.end);
    if (!start || !end) continue;
      const found = { start: start.node, end: end.node, from: match.start - start.start, to: match.end - end.start, source };
    first ??= found;
    if (!waitingForCursor) return range(found);
  }
  if (!first && previous) return findWordText(roots, query, undefined, reveal);
  return first && range(first);

  function range(found: NonNullable<typeof first>): Range {
    reveal?.(found.source);
    const range = document.createRange();
    range.setStart(found.start, found.from);
    range.setEnd(found.end, found.to);
    return range;
  }
}

export function plainWordSelection(root: HTMLElement, selection: Selection | null, purpose?: 'count'): string {
  if (!selection?.rangeCount || selection.isCollapsed || !root.contains(selection.anchorNode) || !root.contains(selection.focusNode)) return '';
  return plainWordRange(root, selection.getRangeAt(0), purpose);
}

export function plainWordRange(root: HTMLElement, range: Range, purpose?: 'count'): string {
  const owner = (node: Node) => (node instanceof Element ? node : node.parentElement)?.closest(auxiliary);
  const bodyOnly = !owner(range.startContainer) && !owner(range.endContainer);
  const insideBox=(range.startContainer instanceof Element?range.startContainer:range.startContainer.parentElement)?.closest('.word-text-box-paragraph');
  const fragments: { id?: string; text: string; cell?:Element|null; separator:string }[] = [];
  for (const paragraph of root.querySelectorAll<HTMLElement>(insideBox?'.word-text-box-paragraph':'p')) {
    if (!range.intersectsNode(paragraph) || paragraph.closest('[hidden], [data-word-repeated-header]')
      || bodyOnly && paragraph.closest(auxiliary)) continue;
    const parts = sourceText(paragraph).filter(node => range.intersectsNode(node)
      && (purpose !== 'count' || !node.parentElement?.closest('[data-word-revision-type="delete"],[data-word-revision-type="move-from"]')));
    const value = parts.map(node => node.data.slice(
      node === range.startContainer ? range.startOffset : 0,
      node === range.endContainer ? range.endOffset : undefined,
    )).join('');
    const preceding = fragments.at(-1);
    const id = paragraph.dataset.paragraph;
    if (preceding && id && preceding.id === id && paragraph.dataset.wordFragmentStart) preceding.text += value;
    else if (parts.length || !paragraph.textContent) {
      const cell=paragraph.closest('td,th');
      const sameRow=cell&&preceding?.cell&&cell!==preceding.cell&&cell.parentElement===preceding.cell.parentElement;
      fragments.push({ ...optionalField('id', id), text: value,cell,separator:!preceding?'':sameRow?'\t':'\n' });
    }
  }
  return fragments.map(fragment => fragment.separator+fragment.text).join('');
}

function cloneWordThumbnail(source: HTMLElement, content: PageRoot): HTMLElement {
  const clone = cloneWordElement(source, HTMLElement);
  clone.removeAttribute('data-document-page');
  clone.removeAttribute('data-word-page-assets');
  clone.style.removeProperty('zoom');
  clone.style.removeProperty('block-size');
  clone.hidden = false;
  for (const part of content.childNodes) clone.append(part.cloneNode(true));
  for (const node of clone.querySelectorAll<HTMLElement>('[id], [data-paragraph], .word-page-retry')) {
    if (node.matches('.word-page-retry')) node.remove();
    else { node.removeAttribute('id'); node.removeAttribute('data-paragraph') }
  }
  return clone;
}

export function wordReaderThumbnails(papers: readonly HTMLElement[], roots: () => readonly PageRoot[],
  jump: (number: number) => void, title: (number: number, pageName: string) => string, signal: AbortSignal,
  imageURL: (resource: string) => Promise<string>) {
  const rail = element('div', 'word-reader-thumbnails');
  const frames = papers.map((paper, index) => {
    const width = Math.max(1, parseFloat(paper.style.inlineSize));
    const height = Math.max(1, parseFloat(paper.style.minBlockSize));
    const pageNumber = index + 1;
    const pageName = paper.dataset.pageLabel || String(pageNumber);
    const control = button(title(pageNumber, pageName), () => jump(pageNumber), undefined, 'word-print-thumbnail');
    control.dataset.wordReaderThumbnail = String(pageNumber);
    control.tabIndex = -1;
    const frame = element('span', 'word-print-thumbnail-frame');
    frame.inert = true;
    frame.setAttribute('aria-hidden', 'true');
    frame.style.aspectRatio = width + ' / ' + height;
    frame.style.setProperty('--word-thumb-scale', String(100 / width));
    control.replaceChildren(frame, element('span', 'word-print-thumbnail-label', pageName));
    return { control, frame };
  });

  function populate(entries: IntersectionObserverEntry[]): void {
    for (const entry of entries) {
      if (!entry.isIntersecting || signal.aborted) continue;
      const index = Number(entry.target.getAttribute("data-word-reader-thumbnail")) - 1;
      const frame = frames[index]?.frame;
      const source = papers[index];
      if (!frame || !source || frame.firstElementChild) continue;
      const content = roots()[index];
      if (!content) continue;
      const clone = cloneWordThumbnail(source, content);
      frame.append(clone);
      for (const image of clone.querySelectorAll<HTMLImageElement>('img[data-word-page-image]')) {
        if (image.dataset.wordPageImage && !image.getAttribute('src')?.startsWith('data:')) {
          image.removeAttribute('src');
          void imageURL(image.dataset.wordPageImage).then(url => { if (!signal.aborted && image.isConnected) image.src = url }).catch(() => {});
        }
      }
    }
  }

  const observer = new IntersectionObserver(populate, { rootMargin: '60px' });
  rail.addEventListener('keydown', event => {
    if (!(event.target instanceof HTMLButtonElement)) return;
    const index = Number(event.target.dataset.wordReaderThumbnail) - 1;
    if (!frames[index]) return;
    if (event.key === 'Enter') {
      event.preventDefault();
      event.stopPropagation();
      if (!event.repeat) jump(index + 1);
      return;
    }
    const next = { ArrowUp: index - 1, ArrowLeft: index - 1, ArrowDown: index + 1, ArrowRight: index + 1,
      Home: 0, End: frames.length - 1 }[event.key];
    const control = next === undefined ? undefined : frames[next]?.control;
    if (!control) return;
    event.preventDefault();
    event.target.tabIndex = -1;
    control.tabIndex = 0;
    control.focus({ preventScroll: true });
    control.scrollIntoView({ block: 'nearest' });
  }, { signal });
  rail.replaceChildren(...frames.map(frame => frame.control));
  for (const frame of frames) observer.observe(frame.control);
  signal.addEventListener('abort', () => observer.disconnect(), { once: true });
  return { rail, select(page: number) {
    rail.querySelector('[aria-current=page]')?.removeAttribute('aria-current');
    const current = frames[page - 1]?.control;
    current?.setAttribute('aria-current', 'page');
    const active = rail.contains(document.activeElement) ? document.activeElement : current;
    rail.querySelector<HTMLButtonElement>('[tabindex="0"]')?.setAttribute('tabindex', '-1');
    if (active instanceof HTMLButtonElement) active.tabIndex = 0;
  }, invalidate(page: number) {
    const item = frames[page - 1];
    if (!item?.frame.firstElementChild) return;
    item.frame.replaceChildren();
    observer.unobserve(item.control);
    observer.observe(item.control);
  } };
}

export function wordOutlineFlow(blocks: HTMLElement[], collapsed: Set<string>,
  selection?: { label:(level:number)=>string; select:(id:string,body:HTMLElement)=>void }) {
  const output = document.createDocumentFragment();
  const active: { level: number; body: HTMLElement }[] = [];
  for (const block of blocks) {
    const level = Number(block.dataset.wordOutlineLevel);
    const id = block.dataset.paragraph;
    if (!(level > 0 && id)) {
      (active.at(-1)?.body ?? output).append(block);
      continue;
    }
    while (active.length && itemAt(active, active.length-1).level >= level) active.pop();
    const group = element('details', 'word-outline-group');
    group.open = !collapsed.has(id);
    group.dataset.wordOutlineHeading = id;
    const heading = element('summary', 'word-outline-summary');
    // Keep the disclosure separate from the editable title and preserve the active text range.
    heading.addEventListener('mousedown',event=>{ if (event.target === heading) event.preventDefault() });
    heading.addEventListener('click',event=>{
      if (event.target instanceof Node && block.contains(event.target)) event.preventDefault();
    });
    const body = element('div', 'word-outline-body');
    if (selection) {
      // The disclosure arrow changes visibility. The level marker selects
      // the chapter without adding a character to the title or to a copy.
      const marker = button(selection.label(level), event=>{
        event.preventDefault();
        event.stopPropagation();
        group.open=true;
        selection.select(id,body);
      },undefined,'word-outline-select');
      marker.replaceChildren();
      marker.contentEditable='false';
      marker.dataset.level=String(level);
      marker.addEventListener('mousedown',event=>event.preventDefault());
      heading.append(marker);
    }
    heading.append(block);
    group.append(heading, body);
    group.addEventListener('toggle', () => {
      if (group.open) collapsed.delete(id);
      else collapsed.add(id);
    });
    (active.at(-1)?.body ?? output).append(group);
    active.push({ level, body });
  }
  return output;
}

export function revealWordOutline(node: HTMLElement, root: HTMLElement): void {
  for (let details = node.closest('details'); details && root.contains(details); details = details.parentElement?.closest('details') ?? null) {
    details.open = true;
  }
}
