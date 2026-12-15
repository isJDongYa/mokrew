// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/preview/index.mjs
import { createOpcDocumentPreview } from '@mokrew/document/opc/projection/documentPreview';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { freezeXlsxTree } from '../ast/workbookAst.js';
import { parseWorkbookPreview } from './spreadsheet.js';
import { xlsxImageIssue } from '../spreadsheet/mediaResources.js';

export function parseXlsxPreviewArchive(filePath, entries, options = {}) {
  let contentTypes;
  const resourcesSeen=new Map();
  const preview = createOpcDocumentPreview({
    entries,
    filePath,
    format: 'xlsx',
    officeKind: 'spreadsheet',
    resourceUrlBuilder: options.resourceUrlBuilder,
    parseContent: ({ addResource }) => ({
      workbook: parseWorkbookPreview(entries, path => {
        // Header/footer VML and in-cell images also use the preview registry.
        // Never make a resource addressable based on its filename alone.
        if(resourcesSeen.has(path))return resourcesSeen.get(path);
        contentTypes??=readXlsxPackageGraph(entries).contentTypes;
        const mime=ooxmlContentTypeForPart(contentTypes,path);
        const value=xlsxImageIssue(entries.get(path),mime)?undefined:addResource(path);
        resourcesSeen.set(path,value);
        return value;
      }, options.parsed),
    }),
  });
  // OPC permits a picture Override on a part with no image filename extension.
  const resources = Object.values(preview.resources);
  if (resources.length) {
    for (const resource of resources) {
      const mime = ooxmlContentTypeForPart(contentTypes, resource.path)?.toLowerCase();
      if(mime)resource.mimeType=mime;
    }
  }
  return preview;
}

export { parseWorkbookPreview } from './spreadsheet.js';

// A session without the interactive grid can still request a print job.
// Use its private source trees, including unsaved AST edits. Indexed sheets
// keep their lazy rows, just as in the normal workbook preview.
export function projectDeferredPrint(filePath, entries, ast) {
  const worksheets = new Map(ast.worksheets);
  const indexed = new Map();
  for (const [id, sheet] of worksheets) {
    if (!sheet.pages) continue;
    indexed.set(sheet.partPath, sheet.pages);
    worksheets.set(id, {...sheet, cells: [], rows: []});
  }
  const preview = freezeXlsxTree(parseXlsxPreviewArchive(filePath, entries, {
    resourceUrlBuilder: () => '',
    parsed: {
      workbookModel: ast.workbook, worksheets, sharedStrings: ast.sharedStrings, textResources: ast.textResources,
      refreshDisplay: ast.gridEdits.length>0 || ast.formulaCacheEdits.length>0,
      readXmlPart: path => indexed.get(path)?.source.header() ?? inspectXlsxPartTree(entries, path),
    },
  }));
  if (!indexed.size) return preview;
  const sheets = preview.workbook.sheets.map(sheet => {
    const pages = indexed.get(sheet.partPath);
    return pages ? {...sheet,rows:pages.preview(),maxRow:pages.number(pages.rowCount-1),maxColumn:pages.last} : sheet;
  });
  return {...preview,workbook:{...preview.workbook,sheets}};
}
