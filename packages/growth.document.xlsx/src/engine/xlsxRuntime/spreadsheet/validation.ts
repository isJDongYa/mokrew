import type { XlsxExtensionCatalogModel, XlsxWorkbookSheetModel } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlContentTypesModel, OoxmlPackageModel } from '@mokrew/document/opc/ooxml/index';
import { retainedAttachmentCycles } from '../opc/attachmentCycles.js';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { validatePivotDynamicAnchors } from './pivotDynamicSource.js';
import { validateXlsxPivotBindings } from './pivotBindings.js';
import { validateXlsxLegacyDrawingParts } from './legacyDrawingValidation.js';
import { validateFeaturePropertyBags } from './featurePropertyBags.js';
import { validateLinkedParts } from './linkedExtension.js';
import { validateSurveyBindings } from './surveyBindings.js';
import { validateXlsxCustomData } from './customData.js';
import { validateXlsxThumbnailRelationships } from './mediaResources.js';
import { validateXlsxXmlStores } from './xmlStorage.js';
import { validateXlsxDataSources } from './dataSourceBindings.js';
import { collectXlsxDrawingOwners, validateXlsxDrawingOwners } from './spreadsheetDrawing.js';
import { indexedWorksheet } from './gridSource.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { inspectOoxmlRelationshipGraph } from '@mokrew/document/opc/ooxml/relationships';
import { inspectXlsxPackage, XLSX_MACROSHEET_CONTENT_TYPES } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxStylesModel } from './styles.js';
import { parseXlsxMetadataModel, validateXlsxRichParts } from './metadata.js';
import { parseXlsxSharedStringTable } from './sharedStrings.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
const WORKSHEET_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const CHARTSHEET_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml';
const DIALOGSHEET_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml';
const SHARED_STRINGS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml';
const STYLES_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml';
const THEME_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.theme+xml';
const CALC_CHAIN_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml';
const EXTERNAL_LINK_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml';
const CONNECTIONS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml';
const PIVOT_CACHE_DEFINITION_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml';
export function validateXlsxPackageForSave(entries: Map<string, Uint8Array>, source?: ReadonlyMap<string, Uint8Array>) {
    try {
        const model = readXlsxPackageGraph(entries);
        const inspection = inspectXlsxPackage(entries, model);
        const workbook = parseXlsxWorkbookModel(entries);
        // Check the owner's declared type before looking for a second part with
        // that type. A mislabeled shared string table is not a spare stylesheet.
        if (inspection.parts.sharedStrings) {
            assertPartContentType(model.contentTypes, inspection.parts.sharedStrings, SHARED_STRINGS_CONTENT_TYPE, 'shared strings');
        }
        if (inspection.parts.styles) {
            assertPartContentType(model.contentTypes, inspection.parts.styles, STYLES_CONTENT_TYPE, 'styles');
        }
        validateWorkbookParts(model, inspection, entries);
        parseXlsxSharedStringTable(entries);
        const dangling = parseXlsxStylesModel(entries, {validateLayout:true})?.diagnostics?.find(item => item.code === 'XLSX_INVALID_STYLE_REFERENCE');
        if (dangling) throw new Error(dangling.partPath + ': ' + dangling.message);
        const drawingOwners = collectXlsxDrawingOwners(model, inspection, entries);
        const metadata = parseXlsxMetadataModel(entries);
        validateXlsxRichParts(entries, model, inspection, metadata);
        const boundTables = new Map();
        for (const sheet of workbook.sheets) {
            if (sheet.kind === 'worksheet') {
                const grid = indexedWorksheet(entries, sheet.partPath);
                // Check grid order and cardinality on the selected MCE branch in the worksheet parser.
                const worksheet: Record<string, any> = parseXlsxWorksheetModel(entries, sheet.id, metadata, {workbook,validateLayout:true,...(grid && {
                    readXmlPart: (path: string) => path===sheet.partPath ? grid.header() : inspectXlsxPartTree(entries,path),
                })});
                validatePivotDynamicAnchors(workbook.advancedData,sheet.name,worksheet.cells);
                validateXlsxDrawingOwners(drawingOwners, sheet.partPath, worksheet.drawingReferences ?? []);
                for (const table of worksheet.tables) {
                    if (boundTables.has(table.partPath))
                        throw new Error('Duplicate XLSX table binding: ' + table.partPath);
                    boundTables.set(table.partPath, { owner: sheet.partPath, id: table.relationshipId });
                }
            }
        }
        validateXlsxLegacyDrawingParts(entries, model, inspection);
        validateXlsxDataSources(entries, model, inspection, workbook, boundTables);
        validateXlsxXmlStores(entries,(workbook.extensions as XlsxExtensionCatalogModel & Record<string, any>).xmlStorage,inspection.profile);
        validateXlsxThumbnailRelationships((workbook.extensions as XlsxExtensionCatalogModel & Record<string, any>).media);
        validateXlsxCustomData((workbook.extensions as XlsxExtensionCatalogModel & Record<string, any>).customData);
        validateSurveyBindings((workbook.extensions as XlsxExtensionCatalogModel & Record<string, any>).surveys);
        validateLinkedParts((workbook.extensions as XlsxExtensionCatalogModel & Record<string, any>).sources,'source extension');
        validateLinkedParts((workbook.extensions as XlsxExtensionCatalogModel & Record<string, any>).filterBranches,'filter branches');
        validateLinkedParts((workbook.extensions as XlsxExtensionCatalogModel & Record<string, any>).richRefresh,'rich value refresh');
        validateLinkedParts((workbook.extensions as XlsxExtensionCatalogModel & Record<string, any>).pivotRich,'pivot rich data');
        validateLinkedParts((workbook.extensions as XlsxExtensionCatalogModel & Record<string, any>).namedViews,'namedSheetViews');
        validateLinkedParts((workbook.extensions as XlsxExtensionCatalogModel & Record<string, any>).python,'Python');
        validateFeaturePropertyBags(workbook.extensions.featureBags);
        validateXlsxPivotBindings(entries, model, inspection, workbook as Parameters<typeof validateXlsxPivotBindings>[3], boundTables);
        const relationshipGraph = inspectOoxmlRelationshipGraph(entries, model);
        if (relationshipGraph.issues.length > 0 &&
            !retainedAttachmentCycles(source, entries, model, inspection.parts.workbook, relationshipGraph.issues)) {
            const issues = relationshipGraph.issues.map((issue) => issue.kind === 'cycle'
                ? `cycle ${issue.cycle?.join(' -> ')}`
                : `${issue.kind} ${issue.sourcePart || '<package>'}#${issue.relationshipId || '<none>'} -> ${issue.target}`)
                .join('; ');
            throw new Error(issues);
        }
        for (const partName of Object.keys(model.contentTypes.overrides)) {
            const partPath = partName.slice(1);
            if (!entries.has(partPath))
                throw new Error(`orphan content type Override: ${partName}`);
        }
        for (const partPath of entries.keys()) {
            if (partPath === '[Content_Types].xml')
                continue;
            if (!ooxmlContentTypeForPart(model.contentTypes, partPath)) {
                throw new Error(`content type is missing for ${partPath}`);
            }
        }
        for (const sheet of inspection.parts.sheets) {
            const expected = sheet.kind === 'worksheet'
                ? WORKSHEET_CONTENT_TYPE
                : sheet.kind === 'chartSheet'
                    ? CHARTSHEET_CONTENT_TYPE
                    : sheet.kind === 'dialogSheet'
                        ? DIALOGSHEET_CONTENT_TYPE
                        : XLSX_MACROSHEET_CONTENT_TYPES[sheet.macroLocale as keyof typeof XLSX_MACROSHEET_CONTENT_TYPES];
            assertPartContentType(model.contentTypes, sheet.partPath, expected, `${sheet.kind} ${sheet.name}`);
        }
        if (inspection.parts.theme) {
            assertPartContentType(model.contentTypes, inspection.parts.theme, THEME_CONTENT_TYPE, 'theme');
        }
        if (inspection.parts.calcChain) {
            assertPartContentType(model.contentTypes, inspection.parts.calcChain, CALC_CHAIN_CONTENT_TYPE, 'calculation chain');
        }
        const workbookRelationships = model.relationshipSets.find(({ sourcePart }) => sourcePart === inspection.parts.workbook)?.relationships ?? [];
        for (const relationship of workbookRelationships) {
            if (relationship.targetMode !== 'Internal')
                continue;
            if (relationship.type === `${inspection.profile.documentRelationships}/externalLink`) {
                assertPartContentType(model.contentTypes, relationship.resolvedTarget, EXTERNAL_LINK_CONTENT_TYPE, 'external link');
            }
            else if (relationship.type === `${inspection.profile.documentRelationships}/connections`) {
                assertPartContentType(model.contentTypes, relationship.resolvedTarget, CONNECTIONS_CONTENT_TYPE, 'connections');
            }
            else if (relationship.type === `${inspection.profile.documentRelationships}/pivotCacheDefinition`) {
                assertPartContentType(model.contentTypes, relationship.resolvedTarget, PIVOT_CACHE_DEFINITION_CONTENT_TYPE, 'pivot cache definition');
            }
        }
        return Object.freeze({
            format: 'xlsx',
            mainPart: inspection.parts.workbook,
            partCount: entries.size - 1,
            relationshipCount: model.relationshipSets.reduce((count, set) => count + set.relationships.length, 0),
        });
    }
    catch (error) {
        const reason = error instanceof Error ? error.message : String(error);
        throw new Error(`XLSX save validation failed: ${reason}`, { cause: error });
    }
}
function assertPartContentType(contentTypes: OoxmlContentTypesModel, partPath: string, expected: string, label: string) {
    const actual = ooxmlContentTypeForPart(contentTypes, partPath);
    if (actual !== expected) {
        throw new Error(`XLSX ${label} content type is invalid: ${actual ?? '<missing>'}`);
    }
}

// ECMA-376 §12.3.1, .2, .7, .20, .23, .24. Resolving a named target alone
// does not detect a second workbook, an orphan sheet or a misplaced chain.
function validateWorkbookParts(model: OoxmlPackageModel, {parts, profile, contentType}: Record<string, any>, entries: OoxmlArchiveEntries) {
    const expected = new Map([[contentType, new Set([parts.workbook])],
        [STYLES_CONTENT_TYPE, new Set(parts.styles ? [parts.styles] : [])],
        [SHARED_STRINGS_CONTENT_TYPE, new Set(parts.sharedStrings ? [parts.sharedStrings] : [])],
        [CALC_CHAIN_CONTENT_TYPE, new Set(parts.calcChain ? [parts.calcChain] : [])]]);
    const sheetRoles = new Map([['worksheet', WORKSHEET_CONTENT_TYPE],
        ['chartsheet', CHARTSHEET_CONTENT_TYPE], ['dialogsheet', DIALOGSHEET_CONTENT_TYPE]]);
    const sheets = new Map(parts.sheets.map((sheet: XlsxWorkbookSheetModel) => [sheet.relationshipId, sheet]));
    for (const [role, mime] of sheetRoles)
        expected.set(mime, new Set(parts.sheets.filter((sheet: XlsxWorkbookSheetModel) => sheet.kind.toLowerCase() === role).map((sheet: Record<string, unknown>) => sheet.partPath)));
    for (const path of entries.keys()) {
        if (path === '[Content_Types].xml') continue;
        const type = ooxmlContentTypeForPart(model.contentTypes, path);
        if (expected.has(type) && !expected.get(type)!.has(path))
            throw new Error(`XLSX unreferenced or duplicate part with content type ${type}: ${path}`);
    }
    for (const {sourcePart, relationships} of model.relationshipSets) {
        for (const {type, id, resolvedTarget} of relationships) {
            const match = /^(?:http:\/\/purl\.oclc\.org\/ooxml\/officeDocument|http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006)\/relationships\/(.+)$/u.exec(type);
            if (!match) continue;
            const role = match[1]!;
            if (parts.styles && sourcePart === parts.styles)
                throw new Error(`XLSX styles must not reference another Office part: ${id}`);
            if (role === 'styles' && sourcePart !== parts.workbook)
                throw new Error(`XLSX styles relationship must originate at workbook: ${id}`);
            if (parts.sharedStrings && sourcePart === parts.sharedStrings)
                throw new Error(`XLSX shared strings must not reference another Office part: ${id}`);
            if (role === 'sharedStrings' && sourcePart !== parts.workbook)
                throw new Error(`XLSX sharedStrings relationship must originate at workbook: ${id}`);
            if (parts.calcChain && sourcePart === parts.calcChain)
                throw new Error(`XLSX calculation chain must not reference another Office part: ${id}`);
            if (role === 'officeDocument' && sourcePart)
                throw new Error(`XLSX officeDocument relationship must originate at package root: ${id}`);
            if (role === 'calcChain' && sourcePart !== parts.workbook)
                throw new Error(`XLSX calcChain relationship must originate at workbook: ${id}`);
            if (sheetRoles.has(role) && (sourcePart !== parts.workbook || (sheets.get(id) as Record<string, any>)?.partPath !== resolvedTarget))
                throw new Error(`XLSX ${role} relationship is not bound to a workbook sheet: ${sourcePart}#${id}`);
        }
    }
}
