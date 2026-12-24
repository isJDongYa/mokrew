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
import { optionalField } from '@mokrew/contracts/field-values';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { createOpcDocumentPreview } from '@mokrew/document/opc/projection/documentPreview';
import { freezeXlsxTree } from '../ast/workbookAst.js';
import { parseWorkbookPreview, type PreviewInputs, type PreviewWorksheet, type OpaqueSource } from './spreadsheet.js';
import { xlsxImageIssue } from '../spreadsheet/mediaResources.js';

type Source = {
  readXmlPart(path:string):import('../ast/xmlPart.js').XlsxXmlTree;
  contentType(path:string):string|undefined;
};
type Pages = import('../ast/rowPages.js').XlsxRowPages;
interface ArchiveOptions {
  source: Source;
  resourceUrlBuilder?: (source: string, part: string) => string;
  parsed?: PreviewInputs;
}

export function parseXlsxPreviewArchive(filePath: string, entries: OoxmlArchiveEntries, options: ArchiveOptions) {
  const { contentType } = options.source;
  const resourcesSeen=new Map<string, string | undefined>();
  const preview = createOpcDocumentPreview({
    entries,
    filePath,
    format: 'xlsx',
    officeKind: 'spreadsheet',
    ...optionalField('resourceUrlBuilder', options.resourceUrlBuilder),
    parseContent: ({ addResource }) => ({
      workbook: parseWorkbookPreview(entries, (path: string) => {
        // Header/footer VML and in-cell images also use the preview registry.
        // Never make a resource addressable based on its filename alone.
        if(resourcesSeen.has(path))return resourcesSeen.get(path);
        const mime=contentType(path);
        const value=xlsxImageIssue(entries.get(path),mime)?undefined:addResource(path);
        resourcesSeen.set(path,value);
        return value;
      }, {readXmlPart:options.source.readXmlPart, ...options.parsed}),
    }),
  });
  // OPC permits a picture Override on a part with no image filename extension.
  const resources = Object.values(preview.resources);
  if (resources.length) {
    for (const resource of resources) {
      const mime = contentType(resource.path)?.toLowerCase();
      if(mime)resource.mimeType=mime;
    }
  }
  return preview;
}

export { parseWorkbookPreview } from './spreadsheet.js';

// A session without the interactive grid can still request a print job.
// Use its private source trees, including unsaved AST edits. Indexed sheets
// keep their lazy rows, just as in the normal workbook preview.
interface PrintSource {
  workbook: NonNullable<PreviewInputs['workbookModel']>;
  worksheets: import('../spreadsheet/spreadsheetTypes.js').SpreadsheetSnapshot['worksheets'];
  sharedStrings: NonNullable<PreviewInputs['sharedStrings']>;
  textResources?: PreviewInputs['textResources'];
  gridEdits: { length: number };
  formulaCacheEdits: { length: number };
}

export function projectDeferredPrint(filePath: string, entries: OoxmlArchiveEntries, ast: PrintSource, source: Source) {
  const worksheets = new Map<string, OpaqueSource | PreviewWorksheet>();
  const indexed = new Map<string, Pages>();
  for (const [id, sheet] of ast.worksheets) {
    if (sheet.opaqueSource || !sheet.pages) {worksheets.set(id,sheet);continue;}
    indexed.set(sheet.partPath, sheet.pages);
    worksheets.set(id, {...sheet, cells: [], rows: []});
  }
  const preview = freezeXlsxTree(parseXlsxPreviewArchive(filePath, entries, {
    source,
    resourceUrlBuilder: () => '',
    parsed: {
      workbookModel: ast.workbook, worksheets, sharedStrings: ast.sharedStrings, ...optionalField('textResources', ast.textResources),
      refreshDisplay: ast.gridEdits.length>0 || ast.formulaCacheEdits.length>0,
      readXmlPart: (path: string) => indexed.get(path)?.source.header() ?? source.readXmlPart(path),
    },
  }));
  if (!indexed.size) return preview;
  const sheets = preview.workbook.sheets.map((sheet) => {
    const pages = indexed.get(sheet.partPath);
    return pages ? {...sheet,rows:pages.preview(),maxRow:pages.number(pages.rowCount-1),maxColumn:pages.last} : sheet;
  });
  return {...preview,workbook:{...preview.workbook,sheets}};
}
