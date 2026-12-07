// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/preview/index.mjs
import { createOpcDocumentPreview } from '@mokrew/document/opc/projection/documentPreview';
import { parseWorkbookPreview } from './spreadsheet.js';

export function parseXlsxPreviewArchive(filePath, entries, options = {}) {
  return createOpcDocumentPreview({
    entries,
    filePath,
    format: 'xlsx',
    officeKind: 'spreadsheet',
    resourceUrlBuilder: options.resourceUrlBuilder,
    parseContent: ({ addResource }) => ({
      workbook: parseWorkbookPreview(entries, addResource, options.parsed),
    }),
  });
}

export { parseWorkbookPreview } from './spreadsheet.js';
