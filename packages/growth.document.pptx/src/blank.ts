import { createInitialPptxAst, type InitialSlideCount } from './engine/pptxRuntime/ast/initial.js';
import { compileInitialPptx } from './engine/pptxRuntime/compiler/initial.js';

export function createBlankPptx(initialSlides: InitialSlideCount = 1): Uint8Array {
  return compileInitialPptx(createInitialPptxAst(initialSlides));
}
