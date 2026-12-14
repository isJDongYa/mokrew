import { button, element } from './dom.js';
import type { OfficeTools } from './office-ribbon.js';

type TextCursor = Pick<Range, 'endContainer' | 'endOffset'>;
type PageRoot = HTMLElement | DocumentFragment;

// Read-only page stories have no editing handle. They still belong to
// their own story when a body selection crosses the physical page edge.
const auxiliary = '[data-word-story], .word-page-story, .word-page-notes';
const decoration = 'button, select, textarea, rt, [hidden], [aria-hidden="true"], [data-word-repeated-header]';

let words: Intl.Segmenter | undefined;
let characters: Intl.Segmenter | undefined;

export function countWordText(text: string): number {
  words ??= new Intl.Segmenter(undefined, { granularity: 'word' });
  let count = 0;
  for (const { segment, isWordLike } of words.segment(text)) {
    // CJK punctuation and inline objects each occupy one position. Do not count
    // spaces, paragraph separators or the punctuation inside a Latin number twice.
    if (!isWordLike) {
      count += segment.match(/[\u3001-\u3003\u3008-\u301f\uff01-\uff0f\uff1a-\uff20\uff3b-\uff40\uff5b-\uff65\ufffc]/gu)?.length ?? 0;
    } else {
      count += segment.match(/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/gu)?.length || 1;
    }
  }
  return count;
}

export function showWordCount(tools: OfficeTools, anchor: HTMLElement, selection: string, bodyText: () => string): void {
  const value = selection || bodyText();
  characters ??= new Intl.Segmenter(undefined, { granularity: 'grapheme' });
  let withSpaces = 0;
  let withoutSpaces = 0;
  for (const { segment } of characters.segment(value)) {
    if (/^\p{White_Space}+$/u.test(segment)) {
      if (/^\p{Zs}+$/u.test(segment)) withSpaces += 1;
    } else {
      withSpaces += 1;
      withoutSpaces += 1;
    }
  }
  const title = tools.label(selection ? ['选区字数', 'Selection word count'] : ['正文词数统计', 'Body word count']);
  const panel = element('div', 'menu word-count-panel');
  panel.dataset.wordCountScope = selection ? 'selection' : 'document';
  panel.setAttribute('role', 'region');
  panel.setAttribute('aria-label', title);
  const stats = element('dl');
  const format = new Intl.NumberFormat();
  const rows = [
    ['words', tools.label(['词数', 'Words']), countWordText(value)],
    ['characters', tools.label(['字符数（不计空格）', 'Characters excluding spaces']), withoutSpaces],
    ['characters-with-spaces', tools.label(['字符数（计空格）', 'Characters including spaces']), withSpaces],
  ] as const;
  for (const [kind, label, count] of rows) {
    const result = element('dd', '', format.format(count));
    result.dataset.wordCount = kind;
    stats.append(element('dt', '', label), result);
  }
  panel.append(element('strong', '', title), stats);
  tools.app.popups.open(anchor.getBoundingClientRect(), panel);
}

function sourceText(paragraph: HTMLElement): Text[] {
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT, {
    acceptNode(node) {
      const owner = node.parentElement?.closest(decoration);
      return node.textContent && (!owner || !paragraph.contains(owner)) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT;
    },
  });
  const nodes: Text[] = [];
  while (walker.nextNode()) nodes.push(walker.currentNode as Text);
  return nodes;
}

export function findWordText(roots: readonly PageRoot[], query: string, previous?: TextCursor,
  reveal?: (paragraph: HTMLElement) => void): Range | undefined {
  const expression = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&'), 'giu');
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
    expression.lastIndex = 0;
    const cursor = waitingForCursor && chunks.find(({ node }) => node === previous?.endContainer);
    if (cursor) {
      waitingForCursor = false;
      expression.lastIndex = cursor.start + previous!.endOffset;
    }
    const match = expression.exec(value);
    if (!match) continue;
    const lastIndex = match.index + match[0].length;
    const start = chunks.findLast(chunk => chunk.start <= match.index)!;
    const end = chunks.findLast(chunk => chunk.start < lastIndex)!;
    const found = { start: start.node, end: end.node, from: match.index - start.start, to: lastIndex - end.start, source };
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

export function plainWordSelection(root: HTMLElement, selection: Selection | null): string {
  if (!selection?.rangeCount || selection.isCollapsed || !root.contains(selection.anchorNode) || !root.contains(selection.focusNode)) return '';
  return plainWordRange(root, selection.getRangeAt(0));
}

export function plainWordRange(root: HTMLElement, range: Range): string {
  const owner = (node: Node) => (node instanceof Element ? node : node.parentElement)?.closest(auxiliary);
  const bodyOnly = !owner(range.startContainer) && !owner(range.endContainer);
  const insideBox=(range.startContainer instanceof Element?range.startContainer:range.startContainer.parentElement)?.closest('.word-text-box-paragraph');
  const fragments: { id?: string; text: string; cell?:Element|null; separator:string }[] = [];
  for (const paragraph of root.querySelectorAll<HTMLElement>(insideBox?'.word-text-box-paragraph':'p')) {
    if (!range.intersectsNode(paragraph) || paragraph.closest('[hidden], [data-word-repeated-header]')
      || bodyOnly && paragraph.closest(auxiliary)) continue;
    const parts = sourceText(paragraph).filter(node => range.intersectsNode(node));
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
      fragments.push({ id, text: value,cell,separator:!preceding?'':sameRow?'\t':'\n' });
    }
  }
  return fragments.map(fragment => fragment.separator+fragment.text).join('');
}

function cloneWordThumbnail(source: HTMLElement, content: PageRoot): HTMLElement {
  const clone = source.cloneNode(false) as HTMLElement;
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
      const index = Number((entry.target as HTMLElement).dataset.wordReaderThumbnail) - 1;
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

export function wordOutlineFlow(blocks: HTMLElement[], collapsed: Set<string>) {
  const output = document.createDocumentFragment();
  const active: { level: number; body: HTMLElement }[] = [];
  for (const block of blocks) {
    const level = Number(block.dataset.wordOutlineLevel);
    const id = block.dataset.paragraph;
    if (!(level > 0 && id)) {
      (active.at(-1)?.body ?? output).append(block);
      continue;
    }
    while (active.length && active.at(-1)!.level >= level) active.pop();
    const group = element('details', 'word-outline-group');
    group.open = !collapsed.has(id);
    group.dataset.wordOutlineHeading = id;
    const heading = element('summary', 'word-outline-summary');
    // Keep the disclosure separate from the editable title and preserve the active text range.
    heading.addEventListener('mousedown',event=>{ if (event.target === heading) event.preventDefault() });
    heading.addEventListener('click',event=>{
      if (event.target instanceof Node && block.contains(event.target)) event.preventDefault();
    });
    heading.append(block);
    const body = element('div', 'word-outline-body');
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
