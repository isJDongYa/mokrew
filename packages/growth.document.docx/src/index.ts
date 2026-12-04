import { create } from './format.js';
import { createBlankDocx } from './blank.js';

export const start = () => Object.assign(create(), { createBlankDocx });
export function release(owner: ReturnType<typeof create>) { return owner.release() }
