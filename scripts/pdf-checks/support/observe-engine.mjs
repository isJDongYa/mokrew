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
import { registerHooks } from 'node:module';

// Observe the real entry point before the first import of the installed engine.
// Only fixed, side-effect-free arguments are recorded for the locality checks.
const measurements = {
  parsePdfDocumentModel:'buffer.byteLength', compilePdfDocumentAst:'ast.revision',
  interpretPdfPage:'page.pageNumber', decodeContentAst:'[nodeId,stream.data.byteLength]',
  createDocumentSnapshot:'1', decodePdfStreamDataWithDiagnostics:'data.byteLength',
};
const id = 'mokrew.test.pdf.engineEntry';
const slot = Symbol.for(id);
export async function observeEngine(names, record, check, measure = false) {
  if (globalThis[slot]) throw new Error('A PDF observer is already registered');
  if (names.some(name=>!/^[a-zA-Z]+$/.test(name) || measure && !Object.hasOwn(measurements,name)))
    throw new Error('Invalid PDF observation point');
  const matched = new Set();
  const pattern = new RegExp('^((?:export function |function | +async )('+names.join('|')+')\\(.*\\) \\{)$','gm');
  const hooks = registerHooks({
    load(url, context, next) {
      const result = next(url, context);
      if (result.format !== 'module' || !(url.includes('/growth.document.pdf/dist/engine/pdfRuntime/') ||
          url.includes('/document/dist/pdf/'))) return result;
      const source = Buffer.from(result.source).toString().replace(pattern, (line,_,name) => {
        matched.add(name);
        const extra = measure ? ','+measurements[name] : '';
        return line+' globalThis[Symbol.for("'+id+'")]?.("'+name+'"'+extra+');';
      });
      return { ...result, source };
    },
  });
  globalThis[slot] = record;
  try {
    return await check(matched);
  } finally {
    delete globalThis[slot];
    hooks.deregister();
  }
}
