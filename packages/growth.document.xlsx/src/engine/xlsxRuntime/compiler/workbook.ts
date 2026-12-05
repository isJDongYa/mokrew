// @ts-nocheck
import { xlsxXmlPartBytes } from '../opc/xmlPartBytes.js';
import { writeXlsxWorkbookChanges } from '../opc/workbookPartEdits.js';

export function materializeXlsxWorkbookAst(ast, sourceEntries, options = {}, keepMetadataIndexBase = false) {
  const entries = cloneEntries(sourceEntries);
  for (const part of ast.source?.xmlParts.values() ?? []) {
    if (part.modified || !entries.has(part.path)) entries.set(part.path, xlsxXmlPartBytes(part));
  }
  return writeXlsxWorkbookChanges(entries, ast, options, keepMetadataIndexBase);
}

function cloneEntries(entries) {
  return new Map([...entries].map(([partPath, bytes]) => [partPath, Buffer.from(bytes)]));
}
