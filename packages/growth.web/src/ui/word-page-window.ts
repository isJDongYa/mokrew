import { button } from './dom.js';
import { copyWordShapeGeometry } from './word-shape-connections.js';
import { loadWordFace } from './word-typography.js';
import type { WordFontPart, WordTypography } from './word-typography.js';

type Asset = { mime: string; base64: string };
type ReadAsset = (resource: string, signal: AbortSignal) => Promise<Asset>;
type PageFont = { owners: Set<Paper>; request: AbortController; result: Promise<void>; face?: FontFace };
type Paper = {
  node: HTMLElement;
  parked: DocumentFragment;
  images: HTMLImageElement[];
  fonts: Set<WordFontPart>;
  urls: Map<HTMLImageElement, string>;
  placeholderHeight?: number;
  request?: AbortController;
  retry?: HTMLButtonElement;
};

const imagesIn = (root: ParentNode) => [...root.querySelectorAll<HTMLImageElement>('img[data-word-page-image]')];

async function loadImage(image: HTMLImageElement, signal: AbortSignal, read: ReadAsset, temporary: boolean): Promise<string> {
  try { return await readImage(image, image.dataset.wordPageImage!, signal, read, temporary) }
  catch (error) {
    signal.throwIfAborted();
    const fallback = image.dataset.wordPageImageFallback;
    if (!fallback) throw error;
    return readImage(image, fallback, signal, read, temporary);
  }
}

async function readImage(image: HTMLImageElement, resource: string, signal: AbortSignal, read: ReadAsset, temporary: boolean): Promise<string> {
  const { mime, base64 } = await read(resource, signal);
  signal.throwIfAborted();
  const url = temporary
    ? URL.createObjectURL(new Blob([Uint8Array.from(atob(base64), char => char.charCodeAt(0))], { type: mime }))
    : 'data:' + mime + ';base64,' + base64;
  image.src = url;
  try {
    await image.decode();
    signal.throwIfAborted();
    return url;
  } catch (error) {
    if (image.getAttribute('src') === url) image.removeAttribute('src');
    if (temporary) URL.revokeObjectURL(url);
    throw error;
  }
}

export function wordPageWindow(nodes: readonly HTMLElement[], viewport: HTMLElement, typography: WordTypography | undefined,
  read: ReadAsset, retryLabel: string, signal: AbortSignal) {
  const windowed = nodes.length > 100;
  // Whole-document flow was measured with exact embedded metrics. Reading now owns only the
  // image URLs and paint faces for pages in its current window.
  const faces = typography?.faces ?? [];
  const byFamily = new Map<string, WordFontPart[]>();
  if (windowed) for (const part of typography?.parts ?? []) {
    const matches = byFamily.get(part.family) ?? [];
    matches.push(part);
    byFamily.set(part.family, matches);
  }
  const papers: Paper[] = nodes.map(node => {
    const fonts = new Set<WordFontPart>();
    if (byFamily.size) for (const run of node.querySelectorAll<HTMLElement>('[style*="font-family"]')) {
      for (const family of run.style.fontFamily.split(',')) {
        for (const part of byFamily.get(family.trim().replace(/^["']|["']$/gu, '')) ?? []) fonts.add(part);
      }
    }
    const height = windowed ? node.offsetHeight : 0;
    return { node, parked: document.createDocumentFragment(), images: imagesIn(node), fonts, urls: new Map(),
      ...(height > Math.ceil(parseFloat(node.style.minBlockSize)) ? { placeholderHeight: height } : {}) };
  });
  const owners = new Map<ParentNode, number>();
  for (const [index, paper] of papers.entries()) {
    owners.set(paper.parked, index + 1);
    owners.set(paper.node, index + 1);
    if (windowed) park(paper);
  }
  const mounted = new Set<number>();
  let current = 1;
  let heldRange: readonly [number, number] | undefined;
  const printReaders = new Set<AbortSignal>();
  const pageFonts = new Map<WordFontPart, PageFont>();
  if (windowed) for (const face of faces) document.fonts.delete(face);

  function loadPageFont(part: WordFontPart, paper: Paper): Promise<void> {
    const cached = pageFonts.get(part);
    if (cached) {
      cached.owners.add(paper);
      return cached.result;
    }
    const request = new AbortController();
    const entry: PageFont = {
      owners: new Set([paper]), request,
      result: loadWordFace(part, path => read(path, request.signal)).then(face => {
        request.signal.throwIfAborted();
        entry.face = face;
        document.fonts.add(face);
      }).catch(error => {
        if (pageFonts.get(part) === entry) pageFonts.delete(part);
        throw error;
      }),
    };
    pageFonts.set(part, entry);
    return entry.result;
  }

  function releasePageFonts(paper: Paper): void {
    for (const part of paper.fonts) {
      const entry = pageFonts.get(part);
      if (!entry) continue;
      entry.owners.delete(paper);
      if (entry.owners.size) continue;
      entry.request.abort();
      if (entry.face) document.fonts.delete(entry.face);
      pageFonts.delete(part);
    }
  }

  function park(paper: Paper): void {
    if (paper.placeholderHeight) paper.node.style.blockSize = paper.placeholderHeight + 'px';
    paper.parked.append(...paper.node.childNodes);
  }

  function release(paper: Paper): void {
    paper.request?.abort();
    paper.request = undefined;
    paper.retry?.remove();
    paper.retry = undefined;
    for (const [image, url] of paper.urls) {
      image.removeAttribute('src');
      URL.revokeObjectURL(url);
    }
    paper.urls.clear();
    releasePageFonts(paper);
    for (const image of paper.images) image.removeAttribute('src');
    delete paper.node.dataset.wordPageAssets;
    if (windowed) park(paper);
  }

  function load(paper: Paper): void {
    if (signal.aborted || paper.request) return;
    if (paper.parked.childNodes.length) {
      paper.node.style.removeProperty('block-size');
      paper.node.append(paper.parked);
    }
    const request = new AbortController();
    paper.request = request;
    paper.retry?.remove();
    paper.retry = undefined;
    paper.node.dataset.wordPageAssets = 'loading';
    const pictures = paper.images.filter(image => !paper.urls.has(image)).map(async image => {
      const url = await loadImage(image, request.signal, read, true);
      if (request.signal.aborted) URL.revokeObjectURL(url);
      else paper.urls.set(image, url);
    });
    const fonts = [...paper.fonts].map(part => loadPageFont(part, paper));
    void Promise.allSettled([...pictures, ...fonts]).then(results => {
      if (request.signal.aborted || signal.aborted || paper.request !== request) return;
      paper.request = undefined;
      const failed = results.some(result => result.status === 'rejected');
      paper.node.dataset.wordPageAssets = failed ? 'failed' : 'ready';
      if (failed) {
        paper.retry = button(retryLabel, () => load(paper), undefined, 'word-page-retry');
        paper.node.append(paper.retry);
      }
    });
  }

  function select(page: number): void {
    if (signal.aborted) return;
    current = page;
    const visible = new Set<number>();
    if (windowed) {
      const bounds = viewport.getBoundingClientRect();
      visible.add(current);
      for (const direction of [-1, 1]) {
        for (let index = current + direction; index >= 1 && index <= papers.length; index += direction) {
          const node = papers[index - 1]!.node;
          if (node.hidden || node.parentElement?.hidden) break;
          const rect = node.getBoundingClientRect();
          if ((direction < 0 && rect.bottom <= bounds.top) || (direction > 0 && rect.top >= bounds.bottom)) break;
          if (rect.height && rect.bottom > bounds.top && rect.top < bounds.bottom) visible.add(index);
        }
      }
    } else for (let page = 1; page <= papers.length; page++) visible.add(page);
    const wanted = new Set<number>();
    for (const index of visible) {
      for (const page of [index - 1, index, index + 1]) if (page >= 1 && page <= papers.length) wanted.add(page);
    }
    if (heldRange) for (let index = heldRange[0]; index <= heldRange[1]; index++) wanted.add(index);
    for (const index of mounted) if (!wanted.has(index)) {
      release(papers[index - 1]!);
      mounted.delete(index);
    }
    for (const index of [...wanted].sort((a, b) => Math.abs(a - current) - Math.abs(b - current))) {
      if (mounted.has(index)) continue;
      mounted.add(index);
      load(papers[index - 1]!);
    }
  }

  function pageOf(node?: Node | null): number | undefined {
    for (let current = node; current; current = current.parentNode) {
      const owner = owners.get(current as ParentNode);
      if (owner !== undefined) return owner;
    }
  }

  const rootAt = (paper: Paper): HTMLElement | DocumentFragment => paper.parked.childNodes.length ? paper.parked : paper.node;
  function holdRange(first: number, last: number): void {
    if (!windowed) return;
    heldRange = [Math.min(first, last), Math.max(first, last)];
  }
  document.addEventListener('selectionchange', () => {
    if (!windowed) return;
    const selection = document.getSelection();
    const anchor = pageOf(selection?.anchorNode);
    const focus = pageOf(selection?.focusNode);
    const range = selection && !selection.isCollapsed && anchor !== undefined && focus !== undefined
      ? [Math.min(anchor, focus), Math.max(anchor, focus)] as const : undefined;
    if (heldRange?.[0] === range?.[0] && heldRange?.[1] === range?.[1]) return;
    heldRange = range;
    select(current);
  }, { signal });

  function preserveFonts(printSignal: AbortSignal): void {
    if (!windowed || printSignal.aborted) return;
    if (!printReaders.size) for (const face of faces) document.fonts.add(face);
    printReaders.add(printSignal);
    printSignal.addEventListener('abort', () => {
      printReaders.delete(printSignal);
      if (!printReaders.size && !signal.aborted) for (const face of faces) document.fonts.delete(face);
    }, { once: true });
  }

  function printSource(printSignal: AbortSignal) {
    preserveFonts(printSignal);
    const pages = papers.map(paper => {
      const clone = paper.node.cloneNode(false) as HTMLElement;
      const logical = rootAt(paper);
      clone.style.removeProperty('block-size');
      delete clone.dataset.wordPageAssets;
      for (const node of logical.childNodes) clone.append(node.cloneNode(true));
      copyWordShapeGeometry(logical, clone);
      clone.querySelector('.word-page-retry')?.remove();
      for (const image of imagesIn(clone)) image.removeAttribute('src');
      return clone;
    });
    const prepared = new Map<number, Promise<void>>();
    return {
      pages,
      async prepare(indices: readonly number[]): Promise<void> {
        printSignal.throwIfAborted();
        await Promise.all(indices.map(index => {
          let pending = prepared.get(index);
          if (!pending) {
            pending = Promise.all(imagesIn(pages[index - 1]!).map(image => loadImage(image, printSignal, read, false)))
              .then(() => undefined)
              .catch(error => { prepared.delete(index); throw error });
            prepared.set(index, pending);
          }
          return pending;
        }));
      },
    };
  }
  signal.addEventListener('abort', () => {
    for (const index of mounted) release(papers[index - 1]!);
    printReaders.clear();
    if (windowed) for (const face of faces) document.fonts.delete(face);
  }, { once: true });
  return { select, roots: () => papers.map(rootAt), pageOf, holdRange, windowed, preserveFonts, printSource };
}
