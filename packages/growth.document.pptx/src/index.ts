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
import { DocumentDevice } from '@mokrew/document/native';
import { create } from './format.js';
import { recoverPptxDirectory } from './engine/pptxRuntime/parser/recoverDirectory.js';
import { createBlankPptx } from './blank.js';
import { canvasSand, file, processSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring) {
  const device = new DocumentDevice(wiring.optional(canvasSand), '幻灯片文字测量与绘制',
    request => ['pptx-agent-page', 'presentation-print-page', 'presentation-export-pictures'].includes(String(request.view)));
  return Object.assign(create(wiring.use({ ...file, operations: ['existsSync'] }),
    wiring.use({ ...processSand, operations: ['spawn'] }), device), { createBlankPptx, recoverPptxDirectory });
}
export function release(owner: ReturnType<typeof create>) { return owner.release() }
