import { calculateWorkbook } from './embedded.js';
import { create } from './format.js';
import { createBlankXlsx } from './blank.js';
import { canvasSand, file, processSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring) {
  return Object.assign(create(wiring.optional(canvasSand) ?? null, wiring.use({...file,operations:['existsSync']}),
    wiring.use({...processSand,operations:['spawn']})), { createBlankXlsx, calculateWorkbook });
}
export function release(owner: ReturnType<typeof create>) { return owner.release() }
