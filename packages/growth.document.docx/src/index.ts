import { canvasSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import { DocumentDevice } from '@mokrew/document/native';
import { create } from './format.js';
import { createBlankDocx } from './blank.js';
import { createDocxDraftSession } from './engine/docxRuntime/session.js';

export function start(wiring: Wiring) {
  const device = new DocumentDevice(wiring.optional(canvasSand), '正文排版测量', request => {
    if (request.view === 'word-paper-positions') return true;
    const scope = (request.selector as {scope?: unknown} | undefined)?.scope;
    return request.view === 'word-agent-ast' && (scope === 'page' || scope === 'selection');
  });
  return Object.assign(create(device), {
    createBlankDocx(template?:Uint8Array): Uint8Array {
      if(template===undefined)return createBlankDocx();
      // Template identity is changed on a separate AST. The source session
      // and its path are never attached to the newly created document.
      const draft=createDocxDraftSession('Untitled.docx',template);
      try { return draft.serialize() }
      finally { draft.close() }
    },
  });
}
export function release(owner: ReturnType<typeof create>) { return owner.release() }
