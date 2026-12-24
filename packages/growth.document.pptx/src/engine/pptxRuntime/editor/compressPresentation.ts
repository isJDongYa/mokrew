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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { decodePptxStaticPicture, encodePptxPicture, pptxPictureCanvas } from '../presentation/pictureRaster.js';
import { applyPptxTransaction } from './transaction.js';

import type { PresentationDrawing, PresentationEdit } from '../presentationTypes.js';
type Draft = import('./transaction.js').TransactionSnapshot;
type Settings = { mode: 'quality' | 'target' | 'custom'; quality: number; ppi: number;
  target?: number; hiddenShapes?: boolean; unusedMasters?: boolean; discardImageEditData?: boolean };
type ReportImage = {slideId: string; shapeId:string; width:number; height:number; ppi:number; quality:number; bytes:number;
  discardOriginal:boolean; removeCrop:boolean};
type Task = { slideId: string; shape: PresentationDrawing; resource: string; mime: 'image/jpeg' | 'image/png'; width: number; height: number };

function compressionCandidates(ast: Draft['ast'], settings: Settings) {
  const deck = ast.presentation;
  const opaque = new Set<string>(ast.source.opaqueMarkup.map(item => item.partPath));
  const unsafePictures = new Set<string>(ast.source.opaqueMarkup
    .filter(item => !item.drawingCreationId).map(item => item.partPath));
  const deletions: PresentationEdit[] = [], tasks: Task[] = [];
  let skipped = 0;
  const protectedShapes = (shapes: readonly PresentationDrawing[]) => shapes.some(shape => !['shape','image'].includes(shape.type)
    || shape.children?.length || ('actions' in shape && isList(shape.actions) && shape.actions.length) || shape.meta?.extensionSlots?.length);
  for (const slide of deck.slides) {
    const protectedPage = slide.hidden || opaque.has(slide.partPath) || slide.timing || slide.activeTiming
      || slide.animations?.length || slide.comments?.length || slide.modernComments?.length || slide.customerData?.length
      || slide.tags?.length || protectedShapes(slide.elements);
    for (const shape of slide.elements) {
      if (shape.hidden) {
        if (settings.hiddenShapes && !protectedPage && shape.type === 'shape' && !shape.placeholder
          && !Object.values(shape.locks ?? {}).some(Boolean) && !(shape.textBody && 'fields' in shape.textBody && isList(shape.textBody.fields) && shape.textBody.fields.length)) {
          deletions.push({ kind: 'presentation.deleteShape', slideId: slide.id, shapeId: shape.id });
        } else skipped++;
        continue;
      }
      if (shape.type !== 'image') continue;
      const sources = shape.pictureSources, source = sources?.embedded;
      const { left = 0, right = 0, top = 0, bottom = 0 } = shape.crop ?? {};
      const w = shape.bounds.width / 914400 / (1 - (left + right) / 100);
      const h = shape.bounds.height / 914400 / (1 - (top + bottom) / 100);
      if (slide.hidden || unsafePictures.has(slide.partPath) || !(w > 0 && h > 0) || !Number.isFinite(w+h)
        || shape.fillMode === 'tile' || shape.locks?.noSelect || shape.locks?.noCrop
        || (sources?.original && (!sources.original.resourceId || sources.original.mimeType === 'image/vnd.ms-photo'))
        || sources?.link || sources?.vector || sources?.vectorLink || !source?.resourceId
        || source.mimeType !== 'image/jpeg' && source.mimeType !== 'image/png') { skipped++; continue }
      tasks.push({ slideId: slide.id, shape, resource: source.resourceId, mime: source.mimeType, width:w, height:h });
    }
  }
  if (settings.unusedMasters) {
    const used = new Set(deck.slides.flatMap(s => [s.master?.partPath,s.layout?.partPath]));
    let count = deck.masters.length;
    for (const master of deck.masters) {
      const parts = [master.partPath,...master.layoutPartPaths];
      if (count < 2 || !master.relationshipId || master.preserve || opaque.has(ast.source.presentationPart)
        || parts.some(p => opaque.has(p) || used.has(p))) continue;
      deletions.push({ kind:'presentation.deleteSlideMaster', masterPartPath:master.partPath });
      count--;
    }
  }
  return { tasks, deletions, skipped };
}

export function compressPresentation(draft: Draft, settings: Settings, original: Uint8Array, compile: (draft: Pick<Draft, 'ast' | 'sourceEntries'>) => Uint8Array,
  signal?: AbortSignal) {
  if (!settings || !['quality','target','custom'].includes(settings.mode) || ![96,150,220,300].includes(settings.ppi)
    || ![40,65,88].includes(settings.quality) || [settings.hiddenShapes,settings.unusedMasters,settings.discardImageEditData].some(v =>
      v !== undefined && typeof v !== 'boolean')) throw new TypeError('压缩参数无效。');
  const target = settings.mode === 'target' ? settings.target : undefined;
  if (settings.mode === 'target' && (!Number.isSafeInteger(target) || !target || target<1)) throw new RangeError('请输入有效的目标体积。');
  const { tasks, deletions, skipped } = compressionCandidates(draft.ast, settings);
  const discard = settings.discardImageEditData ?? draft.ast.presentation.properties?.discardImageEditData ?? false;
  const before = original.byteLength;
  const empty = { commands: Array<PresentationEdit>(), bytes:original, after:before, images:Array<ReportImage>(), skipped };
  function attempt(ppi: number, quality: number) {
    const commands = [...deletions], images: ReportImage[] = [];
    let retained = skipped, budget = 64 * 1024 * 1024;
    for (const task of tasks) {
      signal?.throwIfAborted();
      const { resource, mime, shape, slideId } = task;
      const source = readPptxResourceBytes(draft.ast, draft.sourceEntries, resource);
      if (!source) { retained++; continue }
      let bitmap: ReturnType<typeof decodePptxStaticPicture>;
      try { bitmap = decodePptxStaticPicture(source, mime) } catch { retained++; continue }
      const originalResource = shape.pictureSources?.original?.resourceId;
      const removeCrop = discard && Object.values(shape.crop ?? {}).some(Number);
      if (removeCrop && Object.values(shape.crop ?? {}).some(value => Number(value) < 0)) { retained++; continue }
      // Round toward the visible region, so even a fractional clipped
      // pixel cannot leak into a copy requesting removal of cropped data.
      const x = removeCrop && shape.crop ? Math.ceil(bitmap.width * shape.crop.left / 100) : 0;
      const y = removeCrop && shape.crop ? Math.ceil(bitmap.height * shape.crop.top / 100) : 0;
      const w = removeCrop && shape.crop ? Math.floor(bitmap.width * (1 - shape.crop.right / 100)) - x : bitmap.width;
      const h = removeCrop && shape.crop ? Math.floor(bitmap.height * (1 - shape.crop.bottom / 100)) - y : bitmap.height;
      if (w < 1 || h < 1) { retained++; continue }
      const inchesX = removeCrop ? shape.bounds.width / 914400 : task.width;
      const inchesY = removeCrop ? shape.bounds.height / 914400 : task.height;
      const ratio = Math.min(1, Math.max(inchesX*ppi/w, inchesY*ppi/h));
      const discardOriginal = !!originalResource && discard;
      if (ratio === 1 && mime === 'image/png' && !removeCrop && !discardOriginal) { retained++; continue }
      const width = Math.max(1,Math.round(w*ratio)), height = Math.max(1,Math.round(h*ratio));
      let bytes: Buffer = Buffer.from(source);
      if (removeCrop || ratio < 1 || mime !== 'image/png') {
        const surface = pptxPictureCanvas(width,height);
        surface.imageSmoothingQuality = 'high';
        surface.drawImage(bitmap,x,y,w,h,0,0,width,height);
        bytes = encodePptxPicture(surface,mime,quality);
      }
      if (bytes.length >= source.length && !discardOriginal && !removeCrop) { retained++; continue }
      budget -= bytes.length;
      if (budget < 0) throw new RangeError('本轮重采样图片超过 64 MB，请分批处理。');
      commands.push({ kind:'presentation.replaceImage', slideId, shapeId:shape.id, sourceResource:resource,
        ...(originalResource ? { compressionEditData:discard ? 'discard' : 'retain', originalResource } : {}),
        sourceHash:sha256Hex(source), mimeType:mime, dataBase64:bytes.toString('base64') });
      if (removeCrop) commands.push({ kind:'presentation.setImageCrop', slideId, shapeId:shape.id,
        crop:{ left:0, top:0, right:0, bottom:0 } });
      images.push({ slideId, shapeId:shape.id, width, height, ppi, quality, bytes:bytes.length,
        discardOriginal, removeCrop });
    }
    if (!commands.length) return { ...empty, skipped:retained };
    const candidate = applyPptxTransaction(draft,{ kind:'document.batch',commands },{ ...optionalField('signal', signal) },draft.revision);
    signal?.throwIfAborted();
    const bytes = compile(candidate);
    return { commands, images, bytes, after:bytes.byteLength, skipped:retained };
  }
  let plan = empty;
  if (target === undefined) plan = attempt(settings.ppi,settings.quality);
  else if (target < before) {
    // Each pass starts at the same immutable revision. Include relationships,
    // shared media, XML and archive overhead in every comparison.
    for (const [ppi, quality] of [[300,88],[220,80],[150,65],[96,55],[72,40],[48,35],[24,25]] as const) {
      const result = attempt(ppi,quality);
      if (result.after < plan.after) plan = result;
      if (plan.after <= target) break;
    }
  }
  const state = target !== undefined && target >= before ? 'already'
    : target !== undefined && plan.after > target ? 'unreachable' : plan.after >= before ? 'unchanged' : 'ready';
  return { ...plan, before, state, deletions, confirmation:sha256Hex(Buffer.from(JSON.stringify([draft.revision,settings,plan.commands]))) };
}
