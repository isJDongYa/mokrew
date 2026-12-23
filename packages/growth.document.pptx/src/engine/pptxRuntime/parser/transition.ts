import { capturePptxTransitionMarkup, projectPptxTransitionMarkup } from '../ast/transitionMarkup.js';
import { sourcePptxSlideMarkup } from './markup.js';

export function parsePptxSlideTransition(slide: Parameters<typeof sourcePptxSlideMarkup>[0],
  partPath: string, relationships: Parameters<typeof capturePptxTransitionMarkup>[2], addResource: (part: string) => string) {
  const transitionMarkup = capturePptxTransitionMarkup(sourcePptxSlideMarkup(slide) as Parameters<typeof capturePptxTransitionMarkup>[0], partPath, relationships);
  return {
    transitionMarkup,
    ...(transitionMarkup.containers.length ? projectPptxTransitionMarkup(transitionMarkup, addResource) : {}),
  };
}
