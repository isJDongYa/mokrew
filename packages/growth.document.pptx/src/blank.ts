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
import { createInitialPptxAst, type InitialSlideCount } from './engine/pptxRuntime/ast/initial.js';
import { compileInitialPptx } from './engine/pptxRuntime/compiler/initial.js';

export function createBlankPptx(initialSlides: InitialSlideCount = 1): Uint8Array {
  return compileInitialPptx(createInitialPptxAst(initialSlides));
}
