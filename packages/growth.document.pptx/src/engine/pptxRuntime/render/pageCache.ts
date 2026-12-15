import { selectPptxPage } from '../ast/agentView.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { localFont, localFontGeneration } from './localFonts.js';
import { pageImage } from './pageInspection.js';
import { hash, pptxPagePixels, type Source } from './pageRaster.js';
import type { Props } from './textLayout.js';

type Image = ReturnType<typeof pageImage>;
type Entry = { size:number; value:Image };
function copy(value:Image) {
  return { ...value, bytes:Buffer.from(value.bytes), metadata:structuredClone(value.metadata) };
}

// Cache only finished output. Canvas contexts and the AST are never retained by
// the LRU. A different document always owns a different cache, even at revision 0.
export function createPptxPageCache(limit = 16 * 1024 * 1024) {
  if (!Number.isSafeInteger(limit) || limit < 0 || limit > 128*1024*1024) throw new RangeError('Invalid PPTX page cache size');
  const entries = new Map<string,Entry>();
  const identities = new WeakMap<object,number>();
  let serial = 0, bytes = 0, hits = 0, misses = 0, evictions = 0;
  function id(value:object | undefined) {
    if (!value) return 0;
    if (!identities.has(value)) identities.set(value,++serial);
    return identities.get(value);
  }
  function currentDependencies(source: Source, image: Image) {
    for (const [path,digest] of Object.entries(image.metadata.resources)) {
      const data = readPptxResourceBytes(source.ast as Parameters<typeof readPptxResourceBytes>[0],source.entries,path);
      if (!data || hash(data) !== digest) return false;
    }
    for (const font of image.metadata.fonts) if (font.source === 'system') {
      const current = localFont(font.family,font.variant);
      if (!current || current.digest !== font.digest || current.face !== font.face) return false;
    }
    return true;
  }
  function render(source:Source,saved:Source,options:Props,signal?:AbortSignal) {
    signal?.throwIfAborted();
    if (!limit || options.compareSaved || options.expectedRegion || options.noCache) return pageImage(source,saved,options,signal);
    const deck=source.ast.presentation;
    const { slide,position }=selectPptxPage(deck,options);
    const { width,height }=pptxPagePixels(deck.slideSize,options);
    const key=JSON.stringify([id(slide),position,id(deck.embeddedFonts),id(deck.tableStyles),id(slide.theme),deck.slideSize.width,deck.slideSize.height,
      localFontGeneration(),width,height,options.tablePolicy ?? 'fixed',options.output ?? 'screen']);
    const existing = entries.get(key);
    if (existing) {
      entries.delete(key);
      if (currentDependencies(source,existing.value)) {
        entries.set(key,existing);
        signal?.throwIfAborted();
        hits++;
        return copy(existing.value);
      }
      bytes -= existing.size;
    }
    misses++;
    const image=pageImage(source,saved,options,signal);
    if (image.metadata.incomplete) return image;
    const size = image.bytes.length + Buffer.byteLength(JSON.stringify(image.metadata)) + Buffer.byteLength(key);
    if (size > limit) return image;
    while (bytes+size>limit || entries.size>=128) {
      const oldest=entries.keys().next().value!;
      bytes -= entries.get(oldest)!.size;
      entries.delete(oldest);
      evictions++;
    }
    entries.set(key,{ size, value:copy(image) });
    bytes += size;
    return image;
  }
  return {
    render,
    clear() { entries.clear(); bytes=0 },
    stats:()=>({bytes,limit,hits,misses,evictions,count:entries.size}),
  };
}
