import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { decodePptxStaticPicture, encodePptxPicture, pptxPictureCanvas } from '../presentation/pictureRaster.js';
import { applyPptxTransaction } from './transaction.js';

type Fields = Readonly<Record<string, any>>;
type Draft = { ast: Fields; sourceEntries: ReadonlyMap<string, Uint8Array>; revision: number };
type Settings = { mode: 'quality' | 'target' | 'custom'; quality: number; ppi: number;
  target?: number; hiddenShapes?: boolean; unusedMasters?: boolean };
type Task = { slideId: string; shape: Fields; resource: string; mime: string; width: number; height: number };

function compressionCandidates(ast: Fields, settings: Settings) {
  const deck = ast.presentation;
  const opaque = new Set<string>(ast.source.opaqueMarkup.map((item: Fields) => item.partPath));
  const deletions: Fields[] = [], tasks: Task[] = [];
  let skipped = 0;
  const protectedShapes = (shapes: Fields[]) => shapes.some(shape => !['shape','image'].includes(shape.type)
    || shape.children?.length || shape.actions?.length || shape.meta?.extensionSlots?.length);
  for (const slide of deck.slides) {
    const protectedPage = slide.hidden || opaque.has(slide.partPath) || slide.timing || slide.activeTiming
      || slide.animations?.length || slide.comments?.length || slide.modernComments?.length || slide.customerData?.length
      || slide.tags?.length || protectedShapes(slide.elements);
    for (const shape of slide.elements) {
      if (shape.hidden) {
        if (settings.hiddenShapes && !protectedPage && shape.type === 'shape' && !shape.placeholder
          && !Object.values(shape.locks ?? {}).some(Boolean) && !shape.textBody?.fields?.length) {
          deletions.push({ kind: 'presentation.deleteShape', slideId: slide.id, shapeId: shape.id });
        } else skipped++;
        continue;
      }
      if (shape.type !== 'image') continue;
      const sources = shape.pictureSources, source = sources?.embedded;
      const { left = 0, right = 0, top = 0, bottom = 0 } = shape.crop ?? {};
      const w = shape.bounds.width / 914400 / (1 - (left + right) / 100);
      const h = shape.bounds.height / 914400 / (1 - (top + bottom) / 100);
      if (slide.hidden || opaque.has(slide.partPath) || !(w > 0 && h > 0) || !Number.isFinite(w+h)
        || shape.fillMode === 'tile' || shape.locks?.noSelect || shape.locks?.noCrop || sources?.original
        || sources?.link || sources?.vector || sources?.vectorLink || !source?.resourceId
        || !['image/jpeg','image/png'].includes(source.mimeType)) { skipped++; continue }
      tasks.push({ slideId: slide.id, shape, resource: source.resourceId, mime: source.mimeType, width:w, height:h });
    }
  }
  if (settings.unusedMasters) {
    const used = new Set(deck.slides.flatMap((s: Fields) => [s.master?.partPath,s.layout?.partPath]));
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
    || ![40,65,88].includes(settings.quality) || [settings.hiddenShapes,settings.unusedMasters].some(v =>
      v !== undefined && typeof v !== 'boolean')) throw new TypeError('压缩参数无效。');
  const target = settings.mode === 'target' ? settings.target : undefined;
  if (settings.mode === 'target' && (!Number.isSafeInteger(target) || !target || target<1)) throw new RangeError('请输入有效的目标体积。');
  const { tasks, deletions, skipped } = compressionCandidates(draft.ast, settings);
  const before = original.byteLength;
  const empty = { commands: [] as Fields[], bytes:original, after:before, images:[] as Fields[], skipped };
  function attempt(ppi: number, quality: number) {
    const commands = [...deletions], images: Fields[] = [];
    let retained = skipped, budget = 64 * 1024 * 1024;
    for (const task of tasks) {
      signal?.throwIfAborted();
      const { resource, mime, shape, slideId } = task;
      const source = readPptxResourceBytes(draft.ast as Parameters<typeof readPptxResourceBytes>[0], draft.sourceEntries, resource);
      if (!source) { retained++; continue }
      let bitmap;
      try { bitmap = decodePptxStaticPicture(source, mime) } catch { retained++; continue }
      const ratio = Math.min(1, Math.max(task.width*ppi/bitmap.width, task.height*ppi/bitmap.height));
      if (ratio === 1 && mime === 'image/png') { retained++; continue }
      const width = Math.max(1,Math.round(bitmap.width*ratio)), height = Math.max(1,Math.round(bitmap.height*ratio));
      const surface = pptxPictureCanvas(width,height);
      surface.imageSmoothingQuality = 'high';
      surface.drawImage(bitmap,0,0,width,height);
      const bytes = encodePptxPicture(surface,mime as 'image/jpeg'|'image/png',quality);
      if (bytes.length >= source.length) { retained++; continue }
      budget -= bytes.length;
      if (budget < 0) throw new RangeError('本轮重采样图片超过 64 MB，请分批处理。');
      commands.push({ kind:'presentation.replaceImage', slideId, shapeId:shape.id, sourceResource:resource,
        sourceHash:sha256Hex(source), mimeType:mime, dataBase64:bytes.toString('base64') });
      images.push({ slideId, shapeId:shape.id, width, height, ppi, quality, bytes:bytes.length });
    }
    if (!commands.length) return { ...empty, skipped:retained };
    const candidate = applyPptxTransaction(draft,{ kind:'document.batch',commands },{ signal },draft.revision);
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
