import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { createOpcDocumentPreview } from '@mokrew/document/opc/projection/documentPreview';
import { freezeXlsxTree } from '../ast/workbookAst.js';
import { parseWorkbookPreview } from './spreadsheet.js';
import { xlsxImageIssue } from '../spreadsheet/mediaResources.js';

export function parseXlsxPreviewArchive(filePath: unknown, entries: OoxmlArchiveEntries, options: Record<string, any>) {
  const { contentType } = options.source;
  const resourcesSeen=new Map();
  const preview = createOpcDocumentPreview({
    entries,
    filePath,
    format: 'xlsx',
    officeKind: 'spreadsheet',
    resourceUrlBuilder: options.resourceUrlBuilder,
    parseContent: ({ addResource }: Record<string, any>) => ({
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
      const mime = contentType((resource as { path: any }).path)?.toLowerCase();
      if(mime)(resource as { mimeType: string }).mimeType=mime;
    }
  }
  return preview;
}

export { parseWorkbookPreview } from './spreadsheet.js';

// A session without the interactive grid can still request a print job.
// Use its private source trees, including unsaved AST edits. Indexed sheets
// keep their lazy rows, just as in the normal workbook preview.
export function projectDeferredPrint(filePath: string, entries: OoxmlArchiveEntries, ast: Record<string, any>, source: Record<string, any>) {
  const worksheets = new Map(ast.worksheets);
  const indexed = new Map();
  for (const [id, sheet] of worksheets) {
    if (!(sheet as { pages: any }).pages) continue;
    indexed.set((sheet as { partPath: string }).partPath, (sheet as { pages: any }).pages);
    worksheets.set(id, {...sheet as Record<string, any>, cells: [], rows: []});
  }
  const preview = freezeXlsxTree(parseXlsxPreviewArchive(filePath, entries, {
    source,
    resourceUrlBuilder: () => '',
    parsed: {
      workbookModel: ast.workbook, worksheets, sharedStrings: ast.sharedStrings, textResources: ast.textResources,
      refreshDisplay: ast.gridEdits.length>0 || ast.formulaCacheEdits.length>0,
      readXmlPart: (path: string) => indexed.get(path)?.source.header() ?? source.readXmlPart(path),
    },
  }));
  if (!indexed.size) return preview;
  const sheets = preview.workbook.sheets.map((sheet: Record<string, any>) => {
    const pages = indexed.get(sheet.partPath);
    return pages ? {...sheet,rows:pages.preview(),maxRow:pages.number(pages.rowCount-1),maxColumn:pages.last} : sheet;
  });
  return {...preview,workbook:{...preview.workbook,sheets}};
}
