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
import type { SpreadsheetSnapshot } from '../spreadsheet/spreadsheetTypes.js';
import { cloneOoxmlResources } from '@mokrew/document/opc/opc/package';
import { writeWorkbookRelocation } from './relocation.js';
import { compileGrid } from './rows.js';
import { xlsxXmlPartBytes } from '../opc/xmlPartBytes.js';
import { writeXlsxWorkbookChanges } from '../opc/workbookPartEdits.js';

export function materializeXlsxWorkbookAst(ast: SpreadsheetSnapshot, sourceEntries: ReadonlyMap<string, Uint8Array>, options: { signal?: AbortSignal } = {}, keepMetadataIndexBase = false) {
  // Writers replace whole parts. Immutable byte sources can be shared.
  const entries = cloneOoxmlResources(sourceEntries);
  for (const part of ast.source?.xmlParts.values() ?? []) {
    if (part.modified || !entries.has(part.path)) entries.set(part.path, xlsxXmlPartBytes(part));
  }
  if(ast.paged) for(const sheet of ast.worksheets.values()) {
    if(sheet.pages?.modified) entries.set(sheet.partPath,compileGrid(sheet.pages,options.signal));
  }
  const output=writeXlsxWorkbookChanges(entries, ast, options, keepMetadataIndexBase);
  if (ast.relocation?.length) writeWorkbookRelocation(output,ast.relocation);
  return output;
}
