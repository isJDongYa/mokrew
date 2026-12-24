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
import { selectSlideByIdOrPage } from '../ast/agentView.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { localFont, localFontGeneration } from './localFonts.js';
import { finishSteps, runCancellableSteps } from '../workSteps.js';
import { inspectPage, pageImage, pageImageSteps } from './pageInspection.js';
import { hash, pptxPagePixels, type Source } from './pageRaster.js';
import type { RenderOptions } from './pageRaster.js';
import type { DeliveryIssue } from './delivery.js';

type Image = ReturnType<typeof pageImage>;
type Layout = Extract<ReturnType<typeof inspectPage>,{boxes:unknown}>;
type Delivery = Pick<Image['metadata'],'resources'|'fonts'> & { issues:DeliveryIssue[] };
type Entry = { size:number; value:Image } | { size:number; layout:Layout } | { size:number; delivery:Delivery };
const layoutFields = new Set(['scope','page','slideId','shapeId','cellId','offset','limit','detail','snapshot',
  'tablePolicy','characterOffset','characterLimit','width','height','output','renderTarget','fitProfile','omitMasterDecoration']);
function layoutSelector(options:RenderOptions, fallbackPage?:number) {
  if (options.scope !== 'layout' || (fallbackPage !== undefined && !Number.isSafeInteger(fallbackPage)) ||
      ![null,Object.prototype].includes(Reflect.getPrototypeOf(options))) return;
  const fields:[string, number|boolean|string][]=[];
  for (const key of Reflect.ownKeys(options)) {
    if (typeof key !== 'string' || !layoutFields.has(key)) return;
    const descriptor=Object.getOwnPropertyDescriptor(options,key);
    if (!descriptor || !('value' in descriptor)) return;
    const v:unknown=descriptor.value;
    if (!(typeof v==='boolean' || typeof v==='string' && v.length<1024 || typeof v==='number' && Number.isSafeInteger(v))) return;
    fields.push([key,v]);
  }
  return fields.sort(([a],[b])=>a<b?-1:a>b?1:0);
}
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
  function id(value:object | undefined): number {
    if (!value) return 0;
    const existing = identities.get(value);
    if (existing !== undefined) return existing;
    identities.set(value, ++serial);
    return serial;
  }
  let layoutHits=0, layoutMisses=0, deliveryHits=0, deliveryMisses=0;
  function currentDependencies(source: Source, metadata: Pick<Image['metadata'],'resources'|'fonts'>) {
    for (const [path,digest] of Object.entries(metadata.resources)) {
      const data = readPptxResourceBytes(source.ast,source.entries,path);
      if (!data || hash(data) !== digest) return false;
    }
    for (const font of metadata.fonts) if (font.source === 'system') {
      const current = localFont(font.family,font.variant);
      if (!current || current.digest !== font.digest || current.face !== font.face) return false;
    }
    return true;
  }
  let lifetime = new AbortController();
  function render(source: Source, saved: Source, options: RenderOptions, signal?: AbortSignal) {
    return finishSteps(renderSteps(source, saved, options, signal));
  }
  function renderAsync(source: Source, saved: Source, options: RenderOptions, request: AbortSignal) {
    const signal = AbortSignal.any([request, lifetime.signal]);
    return runCancellableSteps(renderSteps(source, saved, options, signal), signal);
  }
  function* renderSteps(source: Source, saved: Source, options: RenderOptions, signal?: AbortSignal) {
    signal?.throwIfAborted();
    if (!limit || options.compareSaved || options.expectedRegion || options.noCache) return yield* pageImageSteps(source,saved,options,signal);
    const deck=source.ast.presentation;
    const { slide,position }=selectSlideByIdOrPage(deck,options);
    const { width,height }=pptxPagePixels(deck.slideSize,options);
    const key=JSON.stringify([id(slide),position,id(deck.embeddedFonts),id(slide.theme),deck.slideSize.width,deck.slideSize.height,
      localFontGeneration(),width,height,options.tablePolicy ?? 'fixed',options.output ?? 'screen',options.renderTarget,options.fitProfile,options.omitMasterDecoration]);
    // An unchanged slide without a table is independent of the style index.
    // Keep table variants distinct so undo/redo can hit both entries.
    const tableKey=key+'/'+id(deck.tableStyles);
    const lookup=entries.has(key)?key:tableKey;
    const existing = entries.get(lookup);
    if (existing && 'value' in existing) {
      entries.delete(lookup);
      if (currentDependencies(source,existing.value.metadata)) {
        entries.set(lookup,existing);
        signal?.throwIfAborted();
        hits++;
        return copy(existing.value);
      }
      bytes -= existing.size;
    }
    misses++;
    const dependencies={usesTableStyles:false};
    const image=yield* pageImageSteps(source,saved,options,signal,dependencies);
    signal?.throwIfAborted();
    if (image.metadata.incomplete) return image;
    const cacheKey=dependencies.usesTableStyles ? tableKey : key;
    const size = image.bytes.length + Buffer.byteLength(JSON.stringify(image.metadata)) + Buffer.byteLength(cacheKey);
    if (size > limit) return image;
    store(cacheKey,{size,value:copy(image)});
    return image;
  }
  function store(key:string, entry:Entry) {
    // Two requests may miss the same slide before either finishes painting.
    const previous = entries.get(key);
    if (previous) { entries.delete(key); bytes -= previous.size }
    while (bytes+entry.size>limit || entries.size>=128) {
      const first = entries.entries().next();
      if (first.done) break;
      const [oldest, previousEntry] = first.value;
      bytes -= previousEntry.size;
      entries.delete(oldest);
      evictions++;
    }
    entries.set(key,entry);
    bytes += entry.size;
  }
  function inspect(source:Source, saved:Source, options:RenderOptions, fallbackPage?:number, signal?:AbortSignal) {
    signal?.throwIfAborted();
    const fields=limit && layoutSelector(options,fallbackPage);
    if (!fields) return inspectPage(source,saved,options,fallbackPage,signal);
    // Store only exact projections of one live snapshot, never a canvas or
    // raw AST. A different revision, even after undo, has its own token.
    const key='layout/'+JSON.stringify([id(source.ast),source.snapshot,localFontGeneration(),fallbackPage,fields]);
    const prior=entries.get(key);
    if (prior && 'layout' in prior) {
      entries.delete(key);
      if (currentDependencies(source,prior.layout)) {
        entries.set(key,prior);
        signal?.throwIfAborted();
        layoutHits++;
        return structuredClone(prior.layout);
      }
      bytes-=prior.size;
    }
    layoutMisses++;
    const result=inspectPage(source,saved,options,fallbackPage,signal);
    if ('boxes' in result && !result.incomplete) {
      const size=Buffer.byteLength(key)+Buffer.byteLength(JSON.stringify(result));
      if (size<=limit/4) store(key,{size,layout:structuredClone(result)});
    }
    return result;
  }
  // These are only the per-page raster observations at delivery's fixed
  // sampling width. Package, geometry and policy checks still run each time.
  // Never keep pixels, intermediate canvases or incomplete diagnostics.
  function delivery(source:Source, index:number, signal?:AbortSignal) {
    if (!limit) return;
    signal?.throwIfAborted();
    const key='delivery/'+JSON.stringify([id(source.ast), source.snapshot, index, localFontGeneration()]);
    const prior=entries.get(key);
    if (prior && 'delivery' in prior) {
      entries.delete(key);
      if (currentDependencies(source,prior.delivery)) {
        entries.set(key,prior);
        signal?.throwIfAborted();
        deliveryHits++;
        return { issues:structuredClone(prior.delivery.issues) };
      }
      bytes-=prior.size;
    }
    deliveryMisses++;
    return { remember(issues:DeliveryIssue[],metadata:Pick<Image['metadata'],'resources'|'fonts'|'incomplete'>) {
      if (metadata.incomplete || entries.has(key) || issues.length>1024) return;
      const delivery={issues,resources:metadata.resources,fonts:metadata.fonts};
      const size=Buffer.byteLength(key)+Buffer.byteLength(JSON.stringify(delivery));
      if (size<=limit/4) store(key,{size,delivery:structuredClone(delivery)});
    } };
  }
  return {
    render, renderAsync, inspect, delivery,
    clear() {
      lifetime.abort();
      lifetime = new AbortController();
      entries.clear();
      bytes=0;
    },
    stats:()=>({bytes,limit,hits,misses,layoutHits,layoutMisses,deliveryHits,deliveryMisses,evictions,count:entries.size}),
  };
}
