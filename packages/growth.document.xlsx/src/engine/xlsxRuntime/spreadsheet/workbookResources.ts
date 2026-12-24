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
import { itemAt } from '@mokrew/contracts/field-values';
import type {
  XlsxConnectionModel, XlsxCustomWorkbookViewModel, XlsxExternalReferenceModel, XlsxPackageInspection,
  XlsxPivotCacheModel, XlsxWebPublishingModel, XlsxWorkbookResourceCatalog, XlsxWorkbookSheetModel,
} from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlPackageRelationship, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { localQueryTitle, readLocalQuery } from './localQuery.js';
import { readTextSettings } from './textConnection.js';
import { parseVolatileDependencies } from './volatileDependencies.js';
import { sheetAddress, sheetLimits } from '@mokrew/document/sheet-layout';
import { missingWorkbookPath, readExternalLinkExtensions } from './externalLinkExtensions.js';
import { parseXlsxWebPublishItems } from './webPublish.js';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { parseXlsxLocalCubeDefinitions } from './localCubeModel.js';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
export function parseXlsxWorkbookResourceCatalog(entries: OoxmlArchiveEntries, inspection: XlsxPackageInspection, workbookRoot: OoxmlXmlElement, sheets: XlsxWorkbookSheetModel[]): XlsxWorkbookResourceCatalog {
    const packageModel = readXlsxPackageGraph(entries);
    const relationships = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === inspection.parts.workbook)?.relationships ?? [];
    const externalReferencesElement = firstOoxmlElement(workbookRoot, inspection.profile.spreadsheetml, 'externalReferences');
    const externalReferences = childOoxmlElements(externalReferencesElement ?? workbookRoot, inspection.profile.spreadsheetml, 'externalReference').map((element, index) => parseExternalReference(entries, inspection, packageModel, relationships, element, index));
    const connections = parseConnections(entries, inspection, relationships);
    const volatileLinks = relationships.filter(link=>link.type===inspection.profile.documentRelationships+'/volatileDependencies');
    if (volatileLinks.length>1) throw new Error('XLSX workbook has multiple volatileDependencies parts');
    const volatilePath = volatileLinks.length && requiredInternalTarget(entries,itemAt(volatileLinks, 0),'volatileDependencies');
    const volatileDependencies = volatilePath && parseVolatileDependencies(
        semanticPartRoot(entries,volatilePath,inspection,'volTypes'),volatilePath,itemAt(volatileLinks, 0).id,sheets);
    const pivotCachesElement = firstOoxmlElement(workbookRoot, inspection.profile.spreadsheetml, 'pivotCaches');
    const pivotCaches = childOoxmlElements(pivotCachesElement ?? workbookRoot, inspection.profile.spreadsheetml, 'pivotCache').map((element) => parsePivotCache(entries, inspection, relationships, element));
    const webPublishObjects = parseXlsxWebPublishItems(
        firstOoxmlElement(workbookRoot, inspection.profile.spreadsheetml, 'webPublishObjects'),
        inspection.profile.spreadsheetml);
    const webPublishingElement = firstOoxmlElement(workbookRoot, inspection.profile.spreadsheetml, 'webPublishing');
    const webPublishing = webPublishingElement ? parseWebPublishing(webPublishingElement) : undefined;
    const customViewsElement = firstOoxmlElement(workbookRoot, inspection.profile.spreadsheetml, 'customWorkbookViews');
    const customWorkbookViews = childOoxmlElements(customViewsElement ?? workbookRoot, inspection.profile.spreadsheetml, 'customWorkbookView').map(element => parseCustomWorkbookView(element, sheets));
    const viewGuids = new Set<string>();
    for (const view of customWorkbookViews) {
        const key = view.guid.toUpperCase();
        if (viewGuids.has(key)) throw new Error(`Duplicate XLSX custom workbook view GUID: ${view.guid}`);
        viewGuids.add(key);
    }
    return Object.freeze({
        externalReferences: Object.freeze(externalReferences),
        connections: Object.freeze(connections),
        ...(volatileDependencies ? {volatileDependencies} : {}),
        localCubes: Object.freeze(parseXlsxLocalCubeDefinitions(entries, packageModel, inspection.parts.workbook, connections)),
        pivotCaches: Object.freeze(pivotCaches),
        webPublishObjects,
        ...(webPublishing ? { webPublishing } : {}),
        customWorkbookViews: Object.freeze(customWorkbookViews),
    });
}
function parseExternalReference(entries: OoxmlArchiveEntries, inspection: XlsxPackageInspection, packageModel: ReturnType<typeof parseOoxmlPackageModel>, relationships: readonly OoxmlPackageRelationship[], element: OoxmlXmlElement, index: number): XlsxExternalReferenceModel {
    const relationshipId = requiredRelationshipId(element, inspection, 'external reference');
    const relationship = requiredRelationship(relationships, relationshipId, `${inspection.profile.documentRelationships}/externalLink`, 'external reference');
    const partPath = requiredInternalTarget(entries, relationship, 'external reference');
    const root = semanticPartRoot(entries, partPath, inspection, 'externalLink');
    const ns = inspection.profile.spreadsheetml;
    const links = childOoxmlElements(root, ns).filter(item => ['externalBook','ddeLink','oleLink'].includes(item.name.localName));
    if (links.length > 1) throw new Error(`XLSX conflicting external sources: ${partPath}`);
    const source = itemAt(links, 0);
    const kind = source?.name.localName ?? 'unknown';
    const externalBook = kind === 'externalBook' ? source : undefined;
    const sheetNamesElement = firstOoxmlElement(externalBook ?? root, ns, 'sheetNames');
    // The position, including an unnamed sheet, is the external zero-based sheetId.
    const sheetNames = childOoxmlElements(sheetNamesElement ?? root, ns, 'sheetName')
        .map(sheet => getOoxmlAttribute(sheet, undefined, 'val') ?? '');
    const externalRelationships = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === partPath)?.relationships ?? [];
    const pathType = inspection.profile.documentRelationships + '/externalLinkPath';
    const externalPaths = externalRelationships.filter(({ type }) => type === pathType || type === missingWorkbookPath);
    let externalPath: OoxmlPackageRelationship | undefined;
    if (externalBook || kind === 'oleLink') {
        const id = requiredRelationshipId(source, inspection, kind);
        const missing = externalBook && externalPaths.some(path => path.id === id && path.type === missingWorkbookPath);
        externalPath = requiredRelationship(externalPaths, id, missing ? missingWorkbookPath : pathType, partPath);
        if (externalPath.targetMode !== 'External' || !externalPath.target)
            throw new Error(`XLSX external link path must be external: ${partPath}#${id}`);
    }
    const {items:extensions,alternateIds} = readExternalLinkExtensions(entries,partPath,inspection.profile,externalRelationships,kind);
    if (externalPaths.some(path => path !== externalPath && !alternateIds.has(path.id)))
        throw new Error(`XLSX unbound external link path: ${partPath}`);
    if (kind === 'ddeLink') {
        const items = firstOoxmlElement(source, ns, 'ddeItems');
        for (const item of childOoxmlElements(items ?? source, ns, 'ddeItem')) {
            const values = firstOoxmlElement(item, ns, 'values');
            if (!values) continue;
            const rows = optionalUnsignedInteger(values, 'rows') ?? 1;
            const columns = optionalUnsignedInteger(values, 'cols') ?? 1;
            if (rows * columns !== childOoxmlElements(values, ns, 'value').length)
                throw new Error(`XLSX DDE value count does not match ${rows} x ${columns}: ${partPath}`);
        }
    }
    const cache = externalBook && externalBookCache(externalBook, ns, sheetNames, partPath);
    return Object.freeze({
        id: `workbook:external-reference:${index}`,
        relationshipId,
        partPath,
        kind,
        ...(externalPath?.type === missingWorkbookPath
            ? { pathMissing: true, pathRelationshipId: externalPath.id }
            : externalPath ? { externalTarget: externalPath.target, pathRelationshipId: externalPath.id } : {}),
        ...(cache ? { cache } : {}),
        ...(extensions.length ? { extensions:Object.freeze(extensions) } : {}),
        sheetNames: Object.freeze(sheetNames),
        policy: 'inert-no-auto-refresh',
    });
}
// P1 §18.14. The row number alone cannot recover a missing column in a sparse cache.
function externalBookCache(book: OoxmlXmlElement, ns: string, names: string[], part: string) {
    const scopedSheet = (item: OoxmlXmlElement) => {
        const id = requiredUnsignedInteger(item, 'sheetId');
        if (id >= names.length) throw new Error(`XLSX unresolved external sheetId ${id}: ${part}`);
        return id;
    };
    const definitions = firstOoxmlElement(book, ns, 'definedNames');
    const definedNames = childOoxmlElements(definitions ?? book, ns, 'definedName').map(item => Object.freeze({
        name: getOoxmlAttribute(item, undefined, 'name'),
        refersTo: getOoxmlAttribute(item, undefined, 'refersTo'),
        sheetId: getOoxmlAttribute(item, undefined, 'sheetId') === undefined ? undefined : scopedSheet(item),
    }));
    const sheets = firstOoxmlElement(book, ns, 'sheetDataSet');
    const ids = new Set<number>();
    let values = 0, unresolvedCells = 0;
    for (const data of childOoxmlElements(sheets ?? book, ns, 'sheetData')) {
        const id = scopedSheet(data);
        if (ids.has(id)) throw new Error(`XLSX duplicate external sheetId ${id}: ${part}`);
        ids.add(id);
        const rows = new Set<number>();
        for (const row of childOoxmlElements(data, ns, 'row')) {
            const r = requiredUnsignedInteger(row, 'r');
            if (r < 1 || r > sheetLimits.rows || rows.has(r)) throw new Error(`XLSX invalid external row ${r}: ${part}`);
            rows.add(r);
            const seen = new Set<number>();
            for (const cell of childOoxmlElements(row, ns, 'cell')) {
                if (getOoxmlAttribute(cell, undefined, 't') === 'inlineStr')
                    throw new Error(`XLSX inlineStr is forbidden in external cells: ${part}`);
                if (firstOoxmlElement(cell, ns, 'v')) values++;
                const address = getOoxmlAttribute(cell, undefined, 'r');
                if (address === undefined) { unresolvedCells++; continue; }
                const pos = sheetAddress(address);
                if (!pos || pos.row !== r || seen.has(pos.column))
                    throw new Error(`XLSX invalid or repeated external cell ${address} in row ${r}: ${part}`);
                seen.add(pos.column);
            }
        }
    }
    return Object.freeze({ definedNames: Object.freeze(definedNames), values, unresolvedCells });
}
function parseConnections(entries: OoxmlArchiveEntries, inspection: XlsxPackageInspection, relationships: readonly OoxmlPackageRelationship[]): XlsxConnectionModel[] {
    const matches = relationships.filter(({ type }) => type === `${inspection.profile.documentRelationships}/connections`);
    if (matches.length > 1)
        throw new Error('XLSX workbook has multiple connections parts');
    if (matches.length === 0)
        return [];
    const partPath = requiredInternalTarget(entries, itemAt(matches, 0), 'connections');
    const root = semanticPartRoot(entries, partPath, inspection, 'connections');
    const ids = new Set<number>();
    return childOoxmlElements(root, inspection.profile.spreadsheetml, 'connection').map((element) => {
        const connectionId = requiredUnsignedInteger(element, 'id');
        if (ids.has(connectionId))
            throw new Error(`Duplicate XLSX connection id: ${connectionId}`);
        ids.add(connectionId);
        const name = getOoxmlAttribute(element, undefined, 'name') ?? '';
        if (!name)
            throw new Error(`XLSX connection name is missing: ${connectionId}`);
        const database = firstOoxmlElement(element, inspection.profile.spreadsheetml, 'dbPr');
        const type = optionalUnsignedInteger(element, 'type');
        const refreshedVersion = optionalUnsignedInteger(element, 'refreshedVersion');
        const commandType = optionalUnsignedInteger(database, 'commandType') ?? 2;
        const connectionString = getOoxmlAttribute(database, undefined, 'connection');
        const command = getOoxmlAttribute(database, undefined, 'command');
        // P1 §18.13.12. Preserve ambiguous source encodings on older files and
        // report the conflict instead of picking a charset or contacting the file.
        const text = firstOoxmlElement(element, inspection.profile.spreadsheetml, 'textPr');
        const encodings = ['fileType','characterSet','codePage'].filter(key=>getOoxmlAttribute(text,'',key)!==undefined);
        return Object.freeze({
            id: `workbook:connection:${connectionId}`,
            connectionId,
            name:localQueryTitle(element) ?? name,
            ...(getOoxmlAttribute(element,'','description')!==undefined?{description:getOoxmlAttribute(element,'','description')}:{}),
            ...readLocalQuery(element),
            deleted: parseBoolean(element, 'deleted', false),
            ...(type !== undefined ? { type } : {}),
            ...(refreshedVersion !== undefined ? { refreshedVersion } : {}),
            background: parseBoolean(element, 'background', false),
            refreshOnLoad: parseBoolean(element, 'refreshOnLoad', false),
            saveData: parseBoolean(element, 'saveData', false),
            keepAlive: parseBoolean(element, 'keepAlive', false),
            ...(text && {textImport:readTextSettings(text)}),
            ...(encodings.length > 1 ? { conflictingTextEncodings: Object.freeze(encodings) } : {}),
            ...(database ? {
                source: Object.freeze({
                    kind: 'database',
                    ...(connectionString !== undefined ? { connectionString } : {}),
                    ...(command !== undefined ? { command } : {}),
                    commandType,
                }),
            } : {}),
            policy: 'inert-no-auto-refresh',
        });
    });
}
function parsePivotCache(entries: OoxmlArchiveEntries, inspection: XlsxPackageInspection, relationships: readonly OoxmlPackageRelationship[], element: OoxmlXmlElement): XlsxPivotCacheModel {
    const cacheId = requiredUnsignedInteger(element, 'cacheId');
    const relationshipId = requiredRelationshipId(element, inspection, `pivot cache ${cacheId}`);
    const relationship = requiredRelationship(relationships, relationshipId, `${inspection.profile.documentRelationships}/pivotCacheDefinition`, `pivot cache ${cacheId}`);
    const partPath = requiredInternalTarget(entries, relationship, `pivot cache ${cacheId}`);
    const root = semanticPartRoot(entries, partPath, inspection, 'pivotCacheDefinition');
    const cacheSource = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'cacheSource');
    const sourceType = getOoxmlAttribute(cacheSource, undefined, 'type');
    const worksheetSource = firstOoxmlElement(cacheSource ?? root, inspection.profile.spreadsheetml, 'worksheetSource');
    const recordCount = optionalUnsignedInteger(root, 'recordCount');
    return Object.freeze({
        id: `workbook:pivot-cache:${cacheId}`,
        cacheId,
        relationshipId,
        partPath,
        saveData: parseBoolean(root, 'saveData', true),
        refreshOnLoad: parseBoolean(root, 'refreshOnLoad', false),
        ...(recordCount !== undefined ? { recordCount } : {}),
        ...(sourceType === 'worksheet' && worksheetSource ? {
            source: Object.freeze({
                kind: 'worksheet',
                ...(getOoxmlAttribute(worksheetSource, undefined, 'sheet') !== undefined
                    ? { sheetName: getOoxmlAttribute(worksheetSource, undefined, 'sheet') }
                    : {}),
                ...(getOoxmlAttribute(worksheetSource, undefined, 'ref') !== undefined
                    ? { reference: getOoxmlAttribute(worksheetSource, undefined, 'ref') }
                    : {}),
                ...(getOoxmlAttribute(worksheetSource, undefined, 'name') !== undefined
                    ? { definedName: getOoxmlAttribute(worksheetSource, undefined, 'name') }
                    : {}),
            }),
        } : {}),
        policy: 'preserve-cache-no-auto-refresh',
    });
}
export function validateWebScreenSize(value: string | undefined) {
    if (value != null && !['544x376', '640x480', '720x512', '800x600', '1024x768',
        '1152x882', '1152x900', '1280x1024', '1600x1200', '1800x1440', '1920x1200'].includes(value))
        throw new TypeError('Invalid XLSX web publishing target screen size');
}
function parseWebPublishing(element: OoxmlXmlElement): XlsxWebPublishingModel {
    const targetScreenSize = getOoxmlAttribute(element, undefined, 'targetScreenSize');
    validateWebScreenSize(targetScreenSize);
    const dpi = optionalUnsignedInteger(element, 'dpi');
    const codePage = optionalUnsignedInteger(element, 'codePage');
    const characterSet = getOoxmlAttribute(element, undefined, 'characterSet');
    return Object.freeze({
        css: parseBoolean(element, 'css', true),
        thicket: parseBoolean(element, 'thicket', true),
        longFileNames: parseBoolean(element, 'longFileNames', true),
        vml: parseBoolean(element, 'vml', false),
        allowPng: parseBoolean(element, 'allowPng', false),
        targetScreenSize: targetScreenSize ?? '800x600',
        dpi: dpi ?? 96,
        ...(codePage !== undefined ? { codePage } : {}),
        ...(characterSet ? { characterSet } : {}),
    });
}
// Enumerations shared between the current workbook and saved windows (§18.2).
export function workbookViewOption(element: OoxmlXmlElement | undefined, name: string) {
    const values = {
        showComments: ['commIndicator', 'commNone', 'commIndAndComment'],
        showObjects: ['all', 'placeholders', 'none'],
        updateLinks: ['userSet', 'never', 'always'],
    }[name];
    if (!values) throw new Error('Unknown XLSX workbook option');
    const value = getOoxmlAttribute(element, undefined, name) ?? itemAt(values,0);
    if (!values.includes(value)) throw new Error(`Invalid XLSX ${element?.name.localName} ${name}: ${value}`);
    return value;
}

function windowPosition(element: OoxmlXmlElement, name: string) {
    const raw = getOoxmlAttribute(element, undefined, name)?.trim() ?? '0';
    if (!/^[+-]?\d+$/u.test(raw) || Number(raw) < -2147483648 || Number(raw) > 2147483647)
        throw new Error(`Invalid XLSX customWorkbookView ${name}: ${raw}`);
    return Number(raw);
}

function parseCustomWorkbookView(element: OoxmlXmlElement, sheets: XlsxWorkbookSheetModel[]): XlsxCustomWorkbookViewModel {
    const name = getOoxmlAttribute(element, undefined, 'name') ?? '';
    const guid = getOoxmlAttribute(element, undefined, 'guid') ?? '';
    if (!name || !/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/iu.test(guid)) {
        throw new Error(`XLSX custom workbook view name or GUID is invalid: ${name || '<unnamed>'}`);
    }
    // ECMA-376 18.2.3 uses a sheetId. The UI, like workbookView.activeTab,
    // selects by position. A legacy zero without a sheet 0 means the first tab.
    const id = optionalUnsignedInteger(element, 'activeSheetId');
    const target = sheets.find(sheet => sheet.sheetId === id) ?? (id === 0 ? sheets[0] : undefined);
    if (!target) throw new Error(`XLSX custom workbook view ${guid} has an unknown activeSheetId: ${id}`);
    return Object.freeze({
        id: `workbook:custom-view:${encodeURIComponent(guid.toUpperCase())}`,
        name,
        guid,
        activeSheet: target.position,
        width: optionalUnsignedInteger(element, 'windowWidth'),
        height: optionalUnsignedInteger(element, 'windowHeight'),
        x: windowPosition(element, 'xWindow'),
        y: windowPosition(element, 'yWindow'),
        tabRatio: optionalUnsignedInteger(element, 'tabRatio') ?? 600,
        mergeInterval: optionalUnsignedInteger(element, 'mergeInterval'),
        showObjects: workbookViewOption(element, 'showObjects'),
        showComments: workbookViewOption(element, 'showComments'),
        ...Object.fromEntries(['autoUpdate', 'changesSavedWin', 'onlySync', 'personalView', 'maximized', 'minimized']
            .map(key => [key, parseBoolean(element, key, false)])),
        ...Object.fromEntries(['includePrintSettings', 'includeHiddenRowCol', 'showHorizontalScroll',
            'showVerticalScroll', 'showSheetTabs', 'showFormulaBar', 'showStatusbar']
            .map(key => [key, parseBoolean(element, key, true)])),
    });
}
function semanticPartRoot(entries: OoxmlArchiveEntries, partPath: string, inspection: XlsxPackageInspection, localName: string): OoxmlXmlElement {
    const document = processMarkupCompatibility(inspectXlsxPartTree(entries, partPath), SUPPORTED_XLSX_NAMESPACES);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return root;
}
function requiredRelationshipId(element: OoxmlXmlElement, inspection: XlsxPackageInspection, label: string): string {
    const id = getOoxmlAttribute(element, inspection.profile.relationshipAttributes, 'id') ?? '';
    if (!id)
        throw new Error(`XLSX ${label} relationship id is missing`);
    return id;
}
function requiredRelationship(relationships: readonly OoxmlPackageRelationship[], id: string, type: string, label: string): OoxmlPackageRelationship {
    const matches = relationships.filter((relationship) => relationship.id === id && relationship.type === type);
    if (matches.length !== 1)
        throw new Error(`XLSX ${label} relationship is missing, duplicated, or has the wrong type: ${id}`);
    return itemAt(matches, 0);
}
function requiredInternalTarget(entries: OoxmlArchiveEntries, relationship: OoxmlPackageRelationship, label: string): string {
    if (relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget)) {
        throw new Error(`XLSX ${label} relationship target must be an existing internal part`);
    }
    return relationship.resolvedTarget;
}
function requiredUnsignedInteger(element: OoxmlXmlElement, name: string): number {
    const value = optionalUnsignedInteger(element, name);
    if (value === undefined)
        throw new Error(`XLSX ${name} is required`);
    return value;
}
function optionalUnsignedInteger(element: OoxmlXmlElement | undefined, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX ${name} is out of range: ${raw}`);
    return value;
}
function parseBoolean(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true' || raw === 'on')
        return true;
    if (raw === '0' || raw === 'false' || raw === 'off')
        return false;
    throw new Error(`XLSX ${name} boolean is invalid: ${raw}`);
}
