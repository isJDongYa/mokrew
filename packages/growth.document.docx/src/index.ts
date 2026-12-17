import { canvasSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import { DocumentDevice } from '@mokrew/document/native';
import { create } from './format.js';
import { createBlankDocx } from './blank.js';

export function start(wiring: Wiring) {
  const device = new DocumentDevice(wiring.optional(canvasSand), '正文排版测量', request => {
    if (request.view === 'word-paper-positions') return true;
    const scope = (request.selector as {scope?: unknown} | undefined)?.scope;
    return request.view === 'word-agent-ast' && (scope === 'page' || scope === 'selection');
  });
  return Object.assign(create(device), { createBlankDocx });
}
export function release(owner: ReturnType<typeof create>) { return owner.release() }
