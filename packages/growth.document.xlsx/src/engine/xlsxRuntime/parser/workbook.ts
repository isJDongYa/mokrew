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
import type { BoundWorksheet, OfficeSpreadsheetSheet, ParseDiagnostic, SpreadsheetSnapshot, XlsxSharedStringItemModel } from '../spreadsheet/spreadsheetTypes.js';
import { missingArrayDiagnostic, missingArrayProblem } from '../spreadsheet/missingArray.js';
import { XLSX_WORKBOOK_AST_KIND, createXlsxNodeMeta, freezeXlsxTree } from '../ast/workbookAst.js';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { cellImageRelationship, calculatedDisplayImage } from '../compatibility/displayImages.js';
import { indexedWorksheet } from '../spreadsheet/gridSource.js';
import { XlsxRowPages } from '../ast/rowPages.js';
import { xlsxArchiveView } from '../opc/archiveView.js';
import { readXlsxPackageSource } from './package.js';
import { bindSpecialSheets } from '../spreadsheet/specialSheets.js';
import { readXlsxXmlPart } from './xmlPart.js';
import { deriveUncachedXlsxSpillErrors } from '../ast/calculation.js';
import { bindXlsxControlState } from '../ast/formControlLinks.js';
import { reusableSheet, xlsxTextResources } from '../preview/spreadsheet.js';
import { xlsxPreviewSource } from '../opc/partTrees.js';
import { parseXlsxPreviewArchive } from '../preview/index.js';
import { parseXlsxMetadataModel } from '../spreadsheet/metadata.js';
import { parseXlsxSharedStringTable } from '../spreadsheet/sharedStrings.js';
import { parseXlsxWorkbookModel } from '../spreadsheet/workbookModel.js';
import { bindXlsxPreferredFormats, parseXlsxWorksheetModel } from '../spreadsheet/worksheetModel.js';
import { parseXlsxStylesModel, resolveXlsxDifferentialFormat } from '../spreadsheet/styles.js';
import { parseXlsxThemeModel } from '../spreadsheet/theme.js';
import { measureXlsxColumnDigitWidth } from '../spreadsheet/layoutMetrics.js';

type PackageSource = SpreadsheetSnapshot['source'];
type Draft = {
  xmlParts: ReadonlyMap<string,import('../ast/xmlPart.js').XlsxXmlPart>;
  entries: ReadonlyMap<string,Uint8Array>;
  changedParts: readonly string[];
};
type ParseOptions = {
  paged?: boolean;
  preview?: boolean;
  signal?: AbortSignal;
  layoutMetrics?: NonNullable<Parameters<typeof measureXlsxColumnDigitWidth>[1]>;
};
type ParsedWorkbook = ReturnType<typeof parseXlsxWorkbookModel>;
const messageOf = (error: unknown) => error instanceof Error ? error.message : String(error);
export function parseXlsxWorkbookAst(resources: ReadonlyMap<string, Uint8Array>, filePath: string, options: ParseOptions = {}, authoredParts: Draft['xmlParts'] = new Map<string, import('../ast/xmlPart.js').XlsxXmlPart>()) {
  return bindWorkbook(resources, filePath, options, authoredParts);
}

export function bindXlsxSourceChanges(previous: SpreadsheetSnapshot, draft: Draft, filePath: string, options: ParseOptions) {
  if (!draft.changedParts.length) return previous;
  return bindWorkbook(draft.entries, filePath, options, draft.xmlParts, previous, draft.changedParts);
}

// Follow both graphs: an edge removed by this transaction still invalidates
// its former owner. A workbook is not a dependency of every other sheet.
function affectedParts(previous: PackageSource, next: PackageSource, changedParts: readonly string[]) {
  const owners = new Map<string, Set<string>>();
  const affected = new Set(changedParts);
  let global = false;
  const shared = new Set<string>();
  for (const source of [previous, next]) {
    for (const link of source.relationships) {
      const target = link.mode === 'Internal' && link.resolved?.split('#')[0]?.replace(/^\//u, '');
      if (target && (link.type === cellImageRelationship || /\/(?:styles|theme|sheetMetadata|sharedStrings|person|persons|connections|pivotCacheDefinition|pivotCacheRecords)$/u.test(link.type)))
        shared.add(target);
      if (!link.source) continue;
      for (const part of [target, link.part]) {
        if (!part) continue;
        let dependents = owners.get(part);
        if (!dependents) owners.set(part, dependents = new Set<string>());
        dependents.add(link.source);
      }
    }
  }
  for (const part of affected) {
    if (shared.has(part)) global = true;
    for (const owner of owners.get(part) ?? []) affected.add(owner);
  }
  return { affected, global };
}

function bindWorkbook(resources: ReadonlyMap<string, Uint8Array>, filePath: string, options: ParseOptions, authoredParts: Draft['xmlParts'], previous?: SpreadsheetSnapshot, changedParts: readonly string[] = []): SpreadsheetSnapshot {
  const xmlParts = new Map(authoredParts);
  const entries = xmlParts.size ? xlsxArchiveView(resources, xmlParts) : resources;
  const grids = new Map<string, import('../spreadsheet/gridSource.js').PlainGridSource>();
  const readXmlPart = (path: string) => {
    const grid = grids.get(path);
    if (grid) return grid.header();
    let part = xmlParts.get(path);
    if (!part) {
      part = readXlsxXmlPart(path, entries);
      xmlParts.set(path, part);
    }
    return part.tree;
  };
  const impact = previous && affectedParts(previous.source, readXlsxPackageSource(entries, previous.workbook, xmlParts, previous.source), changedParts);
  const refreshBook = !previous || !impact || impact.affected.has(previous.workbook.partPath)
    || changedParts.some((path: string) => /^(?:_rels\/|docProps\/|\[Content_Types\])/u.test(path));
  const workbookModel = refreshBook ? parseXlsxWorkbookModel(entries, { readXmlPart }) : previous.workbook;
  for (const sheet of workbookModel.sheets) {
    if (sheet.kind !== 'worksheet' || xmlParts.has(sheet.partPath)) continue;
    if (options.paged === false || !options.paged && (resources.get(sheet.partPath)?.byteLength ?? Infinity) < 20*1024*1024) continue;
    const grid = indexedWorksheet(resources, sheet.partPath, options.signal);
    if (grid) grids.set(sheet.partPath,grid);
  }
  const reuse = new Map<string, OfficeSpreadsheetSheet>();
  const parseDiagnostics: ParseDiagnostic[] = [];
  if (previous && impact && !impact.global && workbookModel.properties.dateSystem === previous.workbook.properties.dateSystem) {
    const existing = new Map<string, OfficeSpreadsheetSheet>();
    for (const projected of previous.preview.workbook.sheets) if (reusableSheet(projected)) existing.set(projected.id, projected);
    for (const sheet of workbookModel.sheets) {
      const prior = existing.get(sheet.id);
      const bound = previous.worksheets.get(sheet.id);
      if (!prior || impact.affected.has(sheet.partPath) || !bound
        || (['name','position','state','partPath','sheetId'] as const).some(field => prior[field] !== sheet[field])) continue;
      reuse.set(sheet.id, prior);
      for (const diagnostic of previous.parseDiagnostics) {
        if (diagnostic.partPath === sheet.partPath || diagnostic.sourceNodeId &&
            (bound.background?.id === diagnostic.sourceNodeId ||
              bound.drawings?.some(d => d.id === diagnostic.sourceNodeId)))
          parseDiagnostics.push(diagnostic);
      }
    }
  }
  let metadataCatalog: ReturnType<typeof parseXlsxMetadataModel>;
  try {
    metadataCatalog = parseXlsxMetadataModel(entries);
  } catch (error) {
    parseDiagnostics.push(Object.freeze({ partPath: 'metadata', message: messageOf(error) }));
  }
  const worksheets = new Map<string, BoundWorksheet>(workbookModel.sheets
    .filter(({ kind }) => kind === 'worksheet')
    .map((sheet): [string, BoundWorksheet] => {
      const retained = reuse.has(sheet.id) && previous?.worksheets.get(sheet.id);
      if (retained) return [sheet.id, retained];
      let worksheet: ReturnType<typeof parseXlsxWorksheetModel> | import('../spreadsheet/spreadsheetTypes.js').EmptySheet;
      try {
        worksheet = parseXlsxWorksheetModel(entries, sheet.id, metadataCatalog, {
          workbook: workbookModel, readXmlPart, inspectMissingArray: !previous,
        });
        for (const address of worksheet.missingArrays ?? [])
          parseDiagnostics.push(missingArrayDiagnostic(sheet,address));
        if (worksheet.background?.resourceDiagnostic) {
          const issue = worksheet.background.resourceDiagnostic;
          parseDiagnostics.push(Object.freeze({ ...issue, sourceNodeId: worksheet.background.id,
            partPath: issue.partPath ?? sheet.partPath }));
        }
        for (const drawing of worksheet.drawings ?? []) {
          if (!drawing.resourceDiagnostic) continue;
          parseDiagnostics.push(Object.freeze({ ...drawing.resourceDiagnostic, sourceNodeId: drawing.id,
            partPath: drawing.resourceDiagnostic.partPath ?? drawing.drawingPartPath }));
        }
      } catch (error) {
        if (previous && !previous.worksheets.get(sheet.id)?.opaqueSource) {
          throw Object.assign(new Error('Invalid XLSX worksheet candidate ' + sheet.partPath + ' · ' + messageOf(error),
            { cause: error }), { code: 'XLSX_INVALID_CANDIDATE', partPath: sheet.partPath });
        }
        parseDiagnostics.push(Object.freeze({ partPath: sheet.partPath, message: messageOf(error) }));
        worksheet = Object.freeze({
          id: sheet.id,
          sheetId: sheet.sheetId,
          name: sheet.name,
          partPath: sheet.partPath,
          cells: Object.freeze([] as const),
          rows: Object.freeze([] as const),
          views: Object.freeze([]),
          columnRanges: Object.freeze([]),
          mergedRanges: Object.freeze([]),
          cellPresentations: new Map<string, never>(),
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
    sheets: bindSpecialSheets(entries, workbookModel, readXmlPart),
    meta: createXlsxNodeMeta('xlsx:workbook', workbookModel.partPath),
  });
  let conditionalStyles: ReturnType<typeof resolveXlsxDifferentialFormat>[] = [];
  try {
    const styles = parseXlsxStylesModel(entries);
    if (styles?.diagnostics) parseDiagnostics.push(...styles.diagnostics);
    if (styles?.differentialFormats.length) {
      const theme = parseXlsxThemeModel(entries);
      conditionalStyles = styles.differentialFormats.map((_, index) => resolveXlsxDifferentialFormat(styles, theme, index));
    }
  } catch { /* Unreadable worksheet styles are diagnosed by the worksheet parser. */ }
  let sharedStrings: readonly XlsxSharedStringItemModel[] = [];
  try {
    const table = parseXlsxSharedStringTable(entries);
    sharedStrings = table?.items ?? [];
    // Counters are optional as a pair. A stale producer hint must not hide
    // readable data or cause a reference to be rebound to a different si.
    if (table && (table.declaredCount !== undefined || table.declaredUniqueCount !== undefined)) {
      for (const [name, declared, actual] of [['count', table.declaredCount, table.referenceCount],
        ['uniqueCount', table.declaredUniqueCount, table.uniqueCount]]) {
        if (declared !== actual) parseDiagnostics.push(Object.freeze({
          partPath: table.partPath, code:'XLSX_SHARED_STRING_COUNT',
          message: 'sst/@' + name + ' = ' + (declared ?? 'missing') + ', expected ' + actual,
        }));
      }
    }
  } catch (error) {
    parseDiagnostics.push(Object.freeze({ partPath: 'sharedStrings', message: messageOf(error) }));
  }
  if (!grids.size) bindXlsxPreferredFormats(workbook, worksheets, sharedStrings, reuse);
  // Only derive indirect pictures when the actual formula evaluates to
  // the same display token. Never turn a stale cached string into a picture.
  if (workbook.displayImages?.partPath && !grids.size) {
    const references:[string,string][]=[];
    for (const [id,model] of worksheets) for (const cell of model.cells) {
      if (cell.formula && !cell.displayImage && cell.content?.kind==='formulaString' &&
        cell.content.value.startsWith('=DISPIMG(')) references.push([id,cell.reference]);
    }
    if (references.length) {
      const result=calculateXlsxModel(workbook,worksheets,sharedStrings,{
        references,skipDataTables:true,preserveUnavailable:true,snapshot:true,...optionalField('signal', options.signal),
      });
      for (const [id,model] of worksheets) {
        let changed=false;
        if (model.opaqueSource || model.pages) continue;
        const cells=model.cells.map(cell=>{
          if (!cell.formula || cell.displayImage || cell.content?.kind!=='formulaString') return cell;
          const key=id+'!'+cell.reference;
          const value=result.results.get(key);
          if (result.unavailableDetails.has(key) || cell.content.value!==value?.value) return cell;
          const binding=calculatedDisplayImage(workbook.displayImages,value);
          if (!binding) return cell;
          changed=true;
          return Object.freeze({...cell,displayImage:binding});
        });
        if (changed) {
          worksheets.set(id,Object.freeze({...model,cells:Object.freeze(cells)}));
          reuse.delete(id);
        }
      }
    }
  }
  bindXlsxControlState({workbook,worksheets,sharedStrings,conditionalStyles},worksheets);
  let preview: SpreadsheetSnapshot['preview'];
  let textResources: ReturnType<typeof xlsxTextResources> | undefined;
  try {
    textResources = xlsxTextResources(entries);
    preview = options.preview === false
      ? freezeXlsxTree({...minimalPreview(filePath,workbookModel),warnings:[],deferred:true})
      : freezeXlsxTree(parseXlsxPreviewArchive(filePath, entries, {
      resourceUrlBuilder: () => '',
      source: xlsxPreviewSource(entries, readXmlPart),
      parsed: { workbookModel:workbook, worksheets: previewWorksheets(worksheets), sharedStrings, textResources, reuse },
    }));
  } catch (error) {
    parseDiagnostics.push(Object.freeze({ partPath: 'preview', message: messageOf(error) }));
    preview = freezeXlsxTree(minimalPreview(filePath, workbookModel));
  }
  if (grids.size) {
    const sheets=preview.workbook.sheets.map(sheet=>{
      const source=grids.get(sheet.partPath);
      const model=worksheets.get(sheet.id);
      if(!source || !model || model.opaqueSource) return sheet;
      const prior = previous?.worksheets.get(sheet.id)?.pages;
      const pages = prior?.source===source ? prior : new XlsxRowPages(source,sheet.id);
      worksheets.set(sheet.id,Object.freeze({...model,pages,cells:pages.cells,rows:pages.rows,dimension:pages.dimension}));
      return Object.freeze({...sheet,rows:pages.preview(),maxRow:pages.number(pages.rowCount-1),maxColumn:pages.last});
    });
    preview=Object.freeze({...preview,workbook:Object.freeze({...preview.workbook,sheets:Object.freeze(sheets)})});
  }
  const normalFont = [...worksheets.values()].find(sheet => sheet.layout)?.layout?.normalFont;
  const ast: SpreadsheetSnapshot = Object.freeze({
    kind: XLSX_WORKBOOK_AST_KIND,
    modelVersion: 1,
    paged: grids.size>0,
    meta: workbook.meta,
    workbook,
    source: readXlsxPackageSource(entries, workbookModel, xmlParts,previous?.source),
    worksheets,
    ...optionalField('metadataCatalog', metadataCatalog),
    columnDigitWidth: normalFont ? measureXlsxColumnDigitWidth(normalFont, options.layoutMetrics) : 7,
    sharedStrings: Object.freeze(sharedStrings),
    ...optionalField('textResources', textResources),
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
  return missingArrayProblem(ast) ? ast : deriveUncachedXlsxSpillErrors(ast);
}

// Page vectors are lazy. Only the header belongs in the initial projection.
function previewWorksheets(worksheets: ReadonlyMap<string, BoundWorksheet>) {
  return new Map([...worksheets].map(([id, sheet]) =>
    [id, sheet.pages ? {...sheet, cells: [], rows: []} : sheet] as const));
}

function minimalPreview(filePath: string, workbook: ParsedWorkbook) {
  return {
    kind: 'office',
    path: filePath,
    format: 'xlsx',
    officeKind: 'spreadsheet',
    title: filePath.split(/[\\/]/u).at(-1) ?? filePath,
    warnings: ['Some workbook structures could not be projected and remain preserved in source backing.'],
    resources: {},
    workbook: {
      sheets: workbook.sheets.map(sheet => ({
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
