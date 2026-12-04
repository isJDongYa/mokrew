import { create } from './format.js';
import { createBlankXlsx } from './blank.js';
import { canvasSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring) { return Object.assign(create(wiring.use(canvasSand)), { createBlankXlsx }) }
export function release(owner: ReturnType<typeof create>) { return owner.release() }
