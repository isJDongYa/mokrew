import { create } from './format.js';
import { recoverPptxDirectory } from './engine/pptxRuntime/parser/recoverDirectory.js';
import { createBlankPptx } from './blank.js';
import { file, processSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring) {
  return Object.assign(create(wiring.use({ ...file, operations: ['existsSync'] }),
    wiring.use({ ...processSand, operations: ['spawn'] })), { createBlankPptx, recoverPptxDirectory });
}
export function release(owner: ReturnType<typeof create>) { return owner.release() }
