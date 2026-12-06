// @ts-nocheck
import { XLSX_WORKBOOK_AST_KIND, createXlsxNodeMeta, freezeXlsxTree } from '../ast/workbookAst.js';
import { xlsxArchiveView } from '../opc/archiveView.js';
import { readXlsxPackageSource } from './package.js';
import { readXlsxXmlPart } from './xmlPart.js';
import { deriveUncachedXlsxSpillErrors } from '../ast/calculation.js';
import { xlsxTextResources } from '../preview/spreadsheet.js';
import { parseXlsxPreviewArchive } from '../preview/index.js';
import { parseXlsxMetadataModel } from '../spreadsheet/metadata.js';
import { parseXlsxSharedStringTable } from '../spreadsheet/sharedStrings.js';
import { parseXlsxWorkbookModel } from '../spreadsheet/workbookModel.js';
import { parseXlsxWorksheetModel } from '../spreadsheet/worksheetModel.js';
import { parseXlsxStylesModel, resolveXlsxDifferentialFormat } from '../spreadsheet/styles.js';
import { parseXlsxThemeModel } from '../spreadsheet/theme.js';
import { measureXlsxColumnDigitWidth } from '../spreadsheet/layoutMetrics.js';

export function parseXlsxWorkbookAst(resources, filePath, options = {}, authoredParts = new Map()) {
  const xmlParts = new Map(authoredParts);
  const entries = xmlParts.size ? xlsxArchiveView(resources, xmlParts) : resources;
  const readXmlPart = path => {
    let part = xmlParts.get(path);
    if (!part) {
      part = readXlsxXmlPart(path, entries);
      xmlParts.set(path, part);
    }
    return part.tree;
  };
  const workbookModel = parseXlsxWorkbookModel(entries, { readXmlPart });
  const parseDiagnostics = [];
  let metadataCatalog;
  try {
    metadataCatalog = parseXlsxMetadataModel(entries);
  } catch (error) {
    parseDiagnostics.push(Object.freeze({ partPath: 'metadata', message: error.message }));
  }
  const worksheets = new Map(workbookModel.sheets
    .filter(({ kind }) => kind === 'worksheet')
    .map((sheet) => {
      let worksheet;
      try {
        worksheet = parseXlsxWorksheetModel(entries, sheet.id, metadataCatalog, { workbook: workbookModel, readXmlPart });
        for (const drawing of worksheet.drawings ?? []) {
          if (!drawing.resourceDiagnostic) continue;
          parseDiagnostics.push(Object.freeze({ ...drawing.resourceDiagnostic, sourceNodeId: drawing.id,
            partPath: drawing.resourceDiagnostic.partPath ?? drawing.drawingPartPath }));
        }
      } catch (error) {
        parseDiagnostics.push(Object.freeze({ partPath: sheet.partPath, message: error.message }));
        worksheet = Object.freeze({
          id: sheet.id,
          sheetId: sheet.sheetId,
          name: sheet.name,
          partPath: sheet.partPath,
          cells: Object.freeze([]),
          rows: Object.freeze([]),
          opaqueSource: true,
        });
      }
      return [sheet.id, Object.freeze({
        ...worksheet,
        meta: createXlsxNodeMeta(`xlsx:worksheet:${sheet.id}`, sheet.partPath),
      })];
    }));
  const workbook = Object.freeze({
    ...workbookModel,
    meta: createXlsxNodeMeta('xlsx:workbook', workbookModel.partPath),
  });
  let conditionalStyles = [];
  try {
    const styles = parseXlsxStylesModel(entries);
    if (styles?.differentialFormats.length) {
      const theme = parseXlsxThemeModel(entries);
      conditionalStyles = styles.differentialFormats.map((_, index) => resolveXlsxDifferentialFormat(styles, theme, index));
    }
  } catch { /* Unreadable worksheet styles are diagnosed by the worksheet parser. */ }
  let sharedStrings = [];
  try {
    sharedStrings = parseXlsxSharedStringTable(entries)?.items ?? [];
  } catch (error) {
    parseDiagnostics.push(Object.freeze({ partPath: 'sharedStrings', message: error.message }));
  }
  let preview;
  let textResources;
  try {
    textResources = xlsxTextResources(entries);
    preview = freezeXlsxTree(parseXlsxPreviewArchive(filePath, entries, {
      resourceUrlBuilder: () => '',
      parsed: { workbookModel, worksheets, sharedStrings, textResources, readXmlPart },
    }));
  } catch (error) {
    parseDiagnostics.push(Object.freeze({ partPath: 'preview', message: error.message }));
    preview = freezeXlsxTree(minimalPreview(filePath, workbookModel));
  }
  const ast = Object.freeze({
    kind: XLSX_WORKBOOK_AST_KIND,
    meta: workbook.meta,
    workbook,
    source: readXlsxPackageSource(entries, workbookModel, xmlParts),
    worksheets,
    metadataCatalog,
    columnDigitWidth: measureXlsxColumnDigitWidth(
      [...worksheets.values()].find(sheet => sheet.layout)?.layout.normalFont, options.layoutMetrics),
    sharedStrings: Object.freeze(sharedStrings),
    textResources,
    preview,
    resourcePaths: Object.freeze(Object.keys(preview.resources).sort()),
    dirtyNodeIds: Object.freeze([]),
    gridEdits: Object.freeze([]),
    formulaCacheEdits: Object.freeze([]),
    rowEdits: Object.freeze([]),
    filterEdits: Object.freeze([]),
    validationEdits: Object.freeze([]),
    conditionalStyles: Object.freeze(conditionalStyles),
    conditionalEdits: Object.freeze([]),
    differentialStyleEdits: Object.freeze([]),
    dirtyColumnSpans: Object.freeze([]),
    sheetOrderDirty: false,
    dirtySheetStateIds: Object.freeze([]),
    dirtyWorkbookPropertyFields: Object.freeze([]),
    dirtyWorkbookViewFields: Object.freeze({}),
    dirtyCalculationFields: Object.freeze([]),
    dirtyWorksheetPropertyFields: Object.freeze({}),
    dirtyWorksheetViewFields: Object.freeze({}),
    dirtyWorksheetFormatFields: Object.freeze({}),
    numberFormatRanges: Object.freeze([]),
    parseDiagnostics: Object.freeze(parseDiagnostics),
  });
  return deriveUncachedXlsxSpillErrors(ast);
}

function minimalPreview(filePath, workbook) {
  return {
    kind: 'office',
    path: filePath,
    format: 'xlsx',
    officeKind: 'spreadsheet',
    title: filePath.split(/[\\/]/u).at(-1) ?? filePath,
    warnings: ['Some workbook structures could not be projected and remain preserved in source backing.'],
    resources: {},
    workbook: {
      sheets: workbook.sheets.map((sheet) => ({
        id: sheet.id, sheetId: sheet.sheetId, name: sheet.name, position: sheet.position,
        state: sheet.state, partPath: sheet.partPath, maxRow: 0, maxColumn: 0, rows: [],
      })),
      formulaFunctions: [],
      advancedData: workbook.advancedData,
      connections: workbook.connections,
      pivotCaches: workbook.pivotCaches,
      externalReferences: workbook.externalReferences,
      extensions: workbook.extensions,
    },
  };
}
