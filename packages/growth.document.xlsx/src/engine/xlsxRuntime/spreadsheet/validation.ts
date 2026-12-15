// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/validation.mjs
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { indexedGrid } from './gridSource.js';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel, } from '@mokrew/document/opc/ooxml/packageModel';
import { inspectOoxmlRelationshipGraph } from '@mokrew/document/opc/ooxml/relationships';
import { inspectXlsxPackage, XLSX_MACROSHEET_CONTENT_TYPES } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxStylesModel } from './styles.js';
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
export function validateXlsxPackageForSave(entries) {
    try {
        const model = parseOoxmlPackageModel(entries);
        const inspection = inspectXlsxPackage(entries);
        const workbook = parseXlsxWorkbookModel(entries);
        validateWorkbookParts(model, inspection, entries);
        parseXlsxSharedStringTable(entries);
        const dangling = parseXlsxStylesModel(entries)?.diagnostics?.find(item => item.code === 'XLSX_INVALID_STYLE_REFERENCE');
        if (dangling) throw new Error(dangling.partPath + ': ' + dangling.message);
        for (const sheet of workbook.sheets) {
            if (sheet.kind === 'worksheet') {
                const grid=indexedGrid(entries.get(sheet.partPath));
                // Check grid order and cardinality on the selected MCE branch in the worksheet parser.
                parseXlsxWorksheetModel(entries, sheet.id, undefined, {workbook,...(grid && {
                    readXmlPart: path => path===sheet.partPath ? grid.header() : inspectXlsxPartTree(entries,path),
                })});
            }
        }
        const relationshipGraph = inspectOoxmlRelationshipGraph(entries);
        if (relationshipGraph.issues.length > 0) {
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
                        : XLSX_MACROSHEET_CONTENT_TYPES[sheet.macroLocale];
            assertPartContentType(model.contentTypes, sheet.partPath, expected, `${sheet.kind} ${sheet.name}`);
        }
        if (inspection.parts.sharedStrings) {
            assertPartContentType(model.contentTypes, inspection.parts.sharedStrings, SHARED_STRINGS_CONTENT_TYPE, 'shared strings');
        }
        if (inspection.parts.styles) {
            assertPartContentType(model.contentTypes, inspection.parts.styles, STYLES_CONTENT_TYPE, 'styles');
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
function assertPartContentType(contentTypes, partPath, expected, label) {
    const actual = ooxmlContentTypeForPart(contentTypes, partPath);
    if (actual !== expected) {
        throw new Error(`XLSX ${label} content type is invalid: ${actual ?? '<missing>'}`);
    }
}

// ECMA-376 §12.3.1, .2, .7, .23, .24. Resolving a named target alone
// does not detect a second workbook, an orphan sheet or a misplaced chain.
function validateWorkbookParts(model, {parts, profile, contentType}, entries) {
    const expected = new Map([[contentType, new Set([parts.workbook])],
        [SHARED_STRINGS_CONTENT_TYPE, new Set(parts.sharedStrings ? [parts.sharedStrings] : [])],
        [CALC_CHAIN_CONTENT_TYPE, new Set(parts.calcChain ? [parts.calcChain] : [])]]);
    const sheetRoles = new Map([['worksheet', WORKSHEET_CONTENT_TYPE],
        ['chartsheet', CHARTSHEET_CONTENT_TYPE], ['dialogsheet', DIALOGSHEET_CONTENT_TYPE]]);
    const sheets = new Map(parts.sheets.map(sheet => [sheet.relationshipId, sheet]));
    for (const [role, mime] of sheetRoles)
        expected.set(mime, new Set(parts.sheets.filter(sheet => sheet.kind.toLowerCase() === role).map(sheet => sheet.partPath)));
    for (const path of entries.keys()) {
        if (path === '[Content_Types].xml') continue;
        const type = ooxmlContentTypeForPart(model.contentTypes, path);
        if (expected.has(type) && !expected.get(type).has(path))
            throw new Error(`XLSX unreferenced or duplicate ${type} part: ${path}`);
    }
    for (const {sourcePart, relationships} of model.relationshipSets) {
        for (const {type, id, resolvedTarget} of relationships) {
            const match = /^(?:http:\/\/purl\.oclc\.org\/ooxml\/officeDocument|http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006)\/relationships\/(.+)$/u.exec(type);
            if (!match) continue;
            const role = match[1];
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
            if (sheetRoles.has(role) && (sourcePart !== parts.workbook || sheets.get(id)?.partPath !== resolvedTarget))
                throw new Error(`XLSX ${role} relationship is not bound to a workbook sheet: ${sourcePart}#${id}`);
        }
    }
}
