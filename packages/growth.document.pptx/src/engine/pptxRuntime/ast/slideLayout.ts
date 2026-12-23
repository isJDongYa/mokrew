import type { PresentationSlide } from '../presentationTypes.js';
import { isDeepStrictEqual } from 'node:util';
import { resolvePptxSlidePlaceholders } from '../presentation/presentationModel.js';

const projectedFields = new Set(['children', 'meta', 'placeholderSources']);
const transformFields = ['bounds', 'rotation', 'flipHorizontal', 'flipVertical', 'transformExplicit'];

/** Recover committed authored values while ignoring the previous layout's unchanged projection. */
export function pptxAuthoredElementsForLayout(slide: PresentationSlide, layout: Record<string, any>, master: Record<string, any>, dirtyFields: Record<string, any>) {
  const previousDirect = slide.directElements ?? slide.elements;
  const previousEffective = resolvePptxSlidePlaceholders(previousDirect, layout?.elements ?? [], master?.elements ?? []);
  return authoredElements(slide.elements, previousDirect, previousEffective, slide.id, dirtyFields);
}

function authoredElements(current: readonly any[], direct: any[], effective: readonly any[], slideId: string, dirtyFields: Record<string, any>) {
  const directById = new Map(direct.map(shape => [shape.id, shape]));
  const previousById = new Map(effective.map(shape => [shape.id, shape]));
  return Object.freeze(current.map(shape => {
    const own = directById.get(shape.id);
    const previous = previousById.get(shape.id);
    const next = own && previous && shape.placeholder ? { ...own } : { ...shape };
    if (own && previous && shape.placeholder) {
      for (const key of new Set([...Object.keys(previous), ...Object.keys(shape)])) {
        if (projectedFields.has(key) || isDeepStrictEqual(shape[key], previous[key])) continue;
        if (Object.hasOwn(shape, key)) next[key] = shape[key];
        else delete next[key];
      }
      if (dirtyFields[`pptx:shape:${slideId}:${shape.id}`]?.includes('transform')) {
        for (const key of transformFields) next[key] = shape[key];
      }
    }
    delete next.placeholderSources;
    if (shape.children) next.children = authoredElements(shape.children, own?.children ?? [], previous?.children ?? [], slideId, dirtyFields);
    next.meta = shape.meta;
    return Object.freeze(next);
  }));
}
