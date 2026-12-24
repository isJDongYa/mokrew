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
import { readFileSync } from 'node:fs';
import { authorizedPptxSample } from '../../pptx-core-evidence.mjs';

// Only explicitly copyable large presentations enter editing tests. The
// harness uses an anonymous name and never publishes the input or a saved file.
export function* largeInputs() {
  const manifest = process.env.MOKREW_PPTX_LOCAL_CORPUS;
  if (!manifest) return;
  const entries = JSON.parse(readFileSync(manifest,'utf8'));
  for (const [i,entry] of entries.entries()) {
    if (entry.allowCopy !== true || !entry.tags?.includes('large')) continue;
    yield {label:'Selected '+(i+1), load:() => authorizedPptxSample(entry).bytes};
  }
}
