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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type { OfficeSpreadsheetSheet, OfficeWorkbookPreview, OpaqueSpreadsheetSheet, XlsxWorksheetDrawing, XlsxSharedStringItemModel } from '../spreadsheet/spreadsheetTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { officePackageFromArchive, readArchiveText } from '@mokrew/document/opc/opc/package';
import { inspectXlsxPackage } from '../spreadsheet/package.js';
import { parseXlsxSharedStringTable } from '../spreadsheet/sharedStrings.js';
import { parseXlsxWorkbookModel } from '../spreadsheet/workbookModel.js';
import { parseXlsxPageSetup, parseXlsxPageMargins, parseXlsxHeaderFooter } from '../spreadsheet/worksheetPrint.js';
import { parseXlsxWorksheetModel } from '../spreadsheet/worksheetModel.js';
import { parseXlsxStyleColor } from '../spreadsheet/styles.js';
import { XLSX_FORMULA_FUNCTION_CATALOG } from '../spreadsheet/formulaLanguage.js';
export { applyConditionalFormattingToCells, previewTextDetails, previewCellStyle, previewNumberFormatColor, previewDataType, fallbackText, projectWorksheetHyperlinks } from '../spreadsheet/cellPresentation.js';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { firstOoxmlElement, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxWorksheetDrawings, readXlsxWorksheetBackground } from '../spreadsheet/spreadsheetDrawing.js';
import { parsePositiveInteger } from '@mokrew/document/opc/projection/pathUtils';
import { findDescendant, getAttribute, getChildren, getRelationshipId, parseRelationships } from '@mokrew/document/opc/projection/xml';
import { parseWorksheet, xlsxTextResources, parseXlsxSemanticPart, type OpaqueSource, type PreviewWorksheet } from '../spreadsheet/worksheetProjection.js';
export { tableStyleSample, xlsxTextResources, type OpaqueSource, type PreviewWorksheet } from '../spreadsheet/worksheetProjection.js';

// Resource registrations belong to one projection, not to the package.
type ReadXml = (path: string) => ReturnType<typeof parseOoxmlXml>;
type RegisterImage = (path: string) => string | undefined;
type ParsedBook = ReturnType<typeof parseXlsxWorkbookModel>;
type SheetInfo = ParsedBook['sheets'][number] & {chartDrawings?: readonly XlsxWorksheetDrawing[]};
type Workbook = Omit<ParsedBook, 'sheets'> & {sheets: readonly SheetInfo[]};
type TextResources = ReturnType<typeof xlsxTextResources>;
export interface PreviewInputs {
    readXmlPart?: ReadXml;
    sharedStrings?: readonly XlsxSharedStringItemModel[];
    textResources?: TextResources;
    workbookModel?: Workbook;
    worksheets?: ReadonlyMap<string, PreviewWorksheet | OpaqueSource>;
    reuse?: ReadonlyMap<string, OfficeSpreadsheetSheet>;
    refreshDisplay?: boolean;
}

const sheetResources = new WeakMap<import('../spreadsheet/spreadsheetTypes.js').PreviewSheet, ReadonlySet<string>>();
export function reusableSheet(sheet: import('../spreadsheet/spreadsheetTypes.js').PreviewSheet): sheet is OfficeSpreadsheetSheet {
    // Only full projections made by parseWorkbookPreview are registered.
    return sheetResources.has(sheet);
}
export function parseWorkbookPreview(entries: OoxmlArchiveEntries, addResource: RegisterImage = () => '', parsed: PreviewInputs = {}): OfficeWorkbookPreview {
    const archive = officePackageFromArchive(entries);
    const pkg = parsed.readXmlPart ? { ...archive, readXmlPart: parsed.readXmlPart } : archive;
    const inspection = inspectXlsxPackage(entries);
    const workbookPart = inspection.parts.workbook;
    const workbookDocument = parseXlsxSemanticPart(pkg, workbookPart, parsed.readXmlPart);
    const workbookRelationships = parseRelationships(pkg, workbookPart);
    const sharedStrings = parsed.sharedStrings ?? parseXlsxSharedStringTable(entries)?.items ?? [];
    const textResources = parsed.textResources ?? xlsxTextResources(entries);
    const workbookModel: Workbook = parsed.workbookModel ?? parseXlsxWorkbookModel(entries, parsed);
    const sheetNodes = getChildren(findDescendant(workbookDocument, 'sheets'), 'sheet');
    const sheets = sheetNodes.flatMap<OfficeSpreadsheetSheet | OpaqueSpreadsheetSheet>((sheetNode, position) => {
        const relationshipId = getRelationshipId(sheetNode) ?? '';
        const relationship = workbookRelationships.get(relationshipId);
        if (!relationship?.target) {
            return [];
        }
        const workbookSheet = workbookModel.sheets.find(({ partPath }) => partPath === relationship.target);
        const existing = workbookSheet && parsed.reuse?.get(workbookSheet.id);
        const existingPaths = existing && sheetResources.get(existing);
        if (existing && existingPaths) {
            for (const path of existingPaths) addResource(path);
            return [existing];
        }
        const worksheetModel: PreviewWorksheet | OpaqueSource | undefined = workbookSheet?.kind === 'worksheet'
            ? parsed.worksheets?.get(workbookSheet.id) ?? parseXlsxWorksheetModel(entries, workbookSheet.id, undefined, {
                workbook: workbookModel, ...optionalField('readXmlPart', parsed.readXmlPart),
            })
            : undefined;
        if (worksheetModel?.opaqueSource) {
            if (!workbookSheet) throw new Error('Opaque worksheet has no workbook entry');
            return [{ ...workbookSheet, maxRow: 0, maxColumn: 0, rows: [],
                diagnostics: ['The worksheet source is preserved as opaque content.'] }];
        }
        const namespace = inspection.profile.spreadsheetml;
        const readSheet = () => parsed.readXmlPart?.(relationship.target)
            ?? parseOoxmlXml(readArchiveText(entries, relationship.target), relationship.target);
        const source = workbookSheet?.kind === 'macroSheet' || worksheetModel ? undefined
            : processMarkupCompatibility(readSheet(), SUPPORTED_XLSX_NAMESPACES).children.find(node => node.kind === 'element');
        const sheetProperties = source && firstOoxmlElement(source, namespace, 'sheetPr');
        const colorNode = sheetProperties && firstOoxmlElement(sheetProperties, namespace, 'tabColor');
        const tabColor = worksheetModel?.properties.tabColor ?? (colorNode ? parseXlsxStyleColor(colorNode, 'sheet tab color') : undefined);
        const drawingContext = workbookSheet && source && {
            stableSheetId: workbookSheet.id, worksheetPart: workbookSheet.partPath,
            spreadsheetNamespace: namespace, relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
            documentRelationshipNamespace: inspection.profile.documentRelationships,
        };
        const drawings = workbookSheet?.kind === 'chartSheet' && drawingContext
            ? workbookSheet.chartDrawings ?? parseXlsxWorksheetDrawings(entries, source, drawingContext) : worksheetModel?.drawings;
        const background = drawingContext ? readXlsxWorksheetBackground(entries, source, drawingContext) : worksheetModel?.background;
        const paths = new Set<string>();
        const projected = parseWorksheet(pkg, relationship.target, {
                strict: inspection.profile.conformance === 'strict',
                relationshipNamespace: inspection.profile.documentRelationships,
                id: workbookSheet?.id ?? relationshipId,
                sheetId: workbookSheet?.sheetId ?? parsePositiveInteger(getAttribute(sheetNode, 'sheetId')),
                name: getAttribute(sheetNode, 'name') ?? relationship.target,
                position: workbookSheet?.position ?? position,
                state: workbookSheet?.state ?? getAttribute(sheetNode, 'state') ?? 'visible',
                sharedStrings,
                textResources,
                ...optionalField('worksheetModel', worksheetModel),
                ...optionalField('background', background),
                ...optionalField('drawings', drawings),
                ...optionalField('kind', workbookSheet?.kind),
                ...optionalField('tabColor', tabColor),
                addResource(path: string) { paths.add(path); return addResource(path); },
                ...optionalField('readXmlPart', parsed.readXmlPart),
                conditionalDateSystem: xlsxCalendarSystem(workbookModel),
                ...optionalField('refreshDateSystem', parsed.refreshDisplay ? xlsxCalendarSystem(workbookModel) : undefined),
                advancedData: workbookModel.advancedData,
            });
        if (workbookSheet?.kind === 'chartSheet' && source) {
            const pageSetup = parseXlsxPageSetup(entries, firstOoxmlElement(source, namespace, 'pageSetup'), {
                chartSheet: true, worksheetPart: workbookSheet.partPath,
                relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
                documentRelationshipNamespace: inspection.profile.documentRelationships,
            });
            const margins = parseXlsxPageMargins(firstOoxmlElement(source, namespace, 'pageMargins'));
            const headerFooter = parseXlsxHeaderFooter(firstOoxmlElement(source, namespace, 'headerFooter'), namespace);
            if (pageSetup || margins || headerFooter)
                projected.printSettings = omitUndefined({ pageSetup, margins, headerFooter });
        }
        sheetResources.set(projected, paths);
        return [projected];
    });
    return {
        sheets,
        identity: workbookModel.identity,
        ...optionalField('documentProperties', workbookModel.documentProperties),
        views: workbookModel.views,
        customWorkbookViews: workbookModel.customWorkbookViews,
        formulaFunctions: XLSX_FORMULA_FUNCTION_CATALOG,
        advancedData: workbookModel.advancedData,
        connections: workbookModel.connections,
        pivotCaches: workbookModel.pivotCaches,
        externalReferences: workbookModel.externalReferences,
        extensions: workbookModel.extensions,
    };
}
