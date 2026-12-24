import { isObject } from '@mokrew/contracts/field-values';
import { imageRecognition } from '@mokrew/document/canvas/image-recognition';
import { canvasSand, file, processSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import { DocumentDevice } from '@mokrew/document/native';
import { create } from './format.js';
import { createBlankDocx } from './blank.js';
import { createDocxDraftSession } from './engine/docxRuntime/session.js';

export function start(wiring: Wiring) {
  const device = new DocumentDevice(wiring.optional(canvasSand), '正文排版测量', request => {
    if (request.view === 'word-paper-positions') return true;
    const scope = isObject(request.selector) ? request.selector.scope : undefined;
    return request.view === 'word-agent-ast' && (scope === 'page' || scope === 'selection');
  });
  const files=wiring.optional({...file,operations:['existsSync']});
  const processes=wiring.optional({...processSand,operations:['spawn']});
  const recognition=files&&processes?imageRecognition(processes.spawn,files.existsSync):undefined;
  return Object.assign(create(device,{},recognition), {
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
