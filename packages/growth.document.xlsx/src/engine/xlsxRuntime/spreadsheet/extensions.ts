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
import type {
  XlsxActiveContentModel, XlsxWorkbookSheetModel, XlsxExtensionNamespaceDefinition,
  XlsxExtensionPolicy, XlsxPackageInspection,
} from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { inspectFilterAlternates, isExtendedFilterNode } from './filterAlternates.js';
import { revisionIdentifier, xr9 } from './revisionIdentifiers.js';
import { inspectPivotRichInfo, pivotRichNamespace } from './pivotRichInfo.js';
import { inspectRichRefresh, richRefreshNamespace } from './richRefresh.js';
import { XLSX_RICH_VALUE_TYPES_CONTENT_TYPE } from './metadata.js';
import { inspectFeaturePropertyBags } from './featurePropertyBags.js';
import { pivotDataSource } from './pivotDynamicSource.js';
import { pivot2023Calculation } from './pivotCalculationSettings.js';
import { pivotAutoRefresh, pivotDataSourceClean } from './pivotRefreshSettings.js';
import { codeService, codeServiceImages, compatibilityVersion } from './workbookSettings.js';
import { timeGroupingNamespace } from './workbookDataModel.js';
import { inspectSourceExtensions } from './sourceExtensions.js';
import { alternateNs,externalPr,revision10,x15ac } from './sourceExtensionHost.js';
import { inspectNamedSheetViews } from './namedSheetViews.js';
import { inspectPythonBindings,pythonCandidate } from './pythonBindings.js';
import { inspectSurveyBindings } from './surveyBindings.js';
import { inspectModelParts,dataModelType } from './modelArchive.js';
import { inspectXlsxCustomData } from './customData.js';
import { inspectXlsxMedia } from './mediaResources.js';
import { contentDrawingNamespace } from './drawingContent.js';
import { inspectXlsxXmlStores } from './xmlStorage.js';
import { inspectXmlMapBindings } from './xmlMappedFields.js';
import { indexedGrid } from './gridSource.js';
import { readXlsxPackageGraph, xlsxXmlPartReader } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { decodeOoxmlXmlSource, parseOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
export const XLSX_EXTENSION_NAMESPACE_REGISTRY: readonly XlsxExtensionNamespaceDefinition[] = Object.freeze([
    extension('http://schemas.microsoft.com/office/excel/2006/main', 2006, 'excel-legacy-extension'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', 2009, 'excel-2010'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac', 2009, 'additional-characteristics'),
    extension(contentDrawingNamespace,2010,'drawing-content'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2010/11/main', 2010, 'excel-2013'),
    extension(timeGroupingNamespace,2014,'model-time-groupings'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2014/revision', 2014, 'revision'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2015/revision2', 2015, 'revision-2'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2016/revision3', 2016, 'revision-3'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2016/revision6', 2016, 'revision-6'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray', 2017, 'dynamic-array'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2017/richdata', 2017, 'rich-data'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2', 2017, 'rich-data'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments', 2018, 'threaded-comments'),
    extension(x15ac,2013,'workbook-absolute-path'),
    extension(xr9,2016,'revision-9'),
    extension(revision10,2016,'revision-10'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures',2018,'calculation-features'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons',2023,'data-type-icons'),
    extension(richRefreshNamespace, 2020, 'rich-value-refresh'),
    extension(pivotDataSource, 2025, 'pivot-cache-data-source'),
    extension(pivot2023Calculation, 2023, 'pivot-calculation'),
    extension(pivotAutoRefresh, 2024, 'pivot-auto-refresh'),
    extension(pivotDataSourceClean, 2026, 'pivot-data-source-clean'),
    extension(pivotRichNamespace, 2022, 'pivot-rich-info'),
    extension(externalPr,2019,'external-links-properties'),
    extension(alternateNs,2021,'alternate-urls'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews', 2019, 'named-sheet-views'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage', 2020, 'rich-data-web-image'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag', 2022, 'feature-property-bag'),
    extension(codeService, 2023, 'external-code-service', 'blocked-never-execute'),
    extension(compatibilityVersion, 2024, 'workbook-compatibility-version'),
    extension(codeServiceImages, 2025, 'external-code-service-image', 'blocked-never-execute'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2023/python', 2023, 'python', 'blocked-never-execute'),
]);
// Source node snapshots are immutable. Avoid walking unmodified sheets on
// every unrelated note, chart or workbook metadata change.
type Revision = NonNullable<ReturnType<typeof revisionIdentifier>>;
type FilterBranches = ReturnType<typeof inspectFilterAlternates>;
type NamespaceScan = {
    names: Set<string>;
    ids: Revision[];
    hasFilters?: boolean;
    filterBranches?: FilterBranches;
};
type NamespaceSource = Uint8Array | ReturnType<typeof parseOoxmlXml>;
const usedNamespaces = new WeakMap<NamespaceSource, NamespaceScan>();
const pythonSources = new WeakSet<NamespaceSource>();
export function inspectXlsxExtensions(entries: OoxmlArchiveEntries, inspection: XlsxPackageInspection, sheets: readonly XlsxWorkbookSheetModel[],
    advancedData: import('./advancedData.js').PivotCatalog, workbookRoot: OoxmlXmlElement) {
    const packageModel = readXlsxPackageGraph(entries);
    const media = inspectXlsxMedia(entries,packageModel,inspection.profile);
    const namedViews = inspectNamedSheetViews(entries,packageModel,inspection.profile,sheets);
    const candidates = new Set(sheets.filter(sheet=>sheet.kind==='worksheet'&&!sheet.partPath.endsWith('.xml')).map(sheet=>sheet.partPath));
    const surveys = inspectSurveyBindings(entries,packageModel,inspection.profile,sheets);
    const models = inspectModelParts(entries,packageModel);
    const customData = inspectXlsxCustomData(entries,packageModel,inspection.parts.workbook,inspection.profile);
    const xmlBindings = inspectXmlMapBindings(entries,packageModel,inspection,sheets);
    const namespaces = new Set<string>();
    const revisionIdentifiers: (Revision & { partPath: string })[] = [];
    const branches: {items: FilterBranches['items'][number][]; issues: FilterBranches['issues'][number][]} = {items:[],issues:[]};
    const collect = (partPath: string, {names, ids,filterBranches}: NamespaceScan) => {
        if(filterBranches){
            for(const item of filterBranches.items) branches.items.push(Object.freeze({...item,partPath}));
            for(const issue of filterBranches.issues) branches.issues.push(Object.freeze({...issue,partPath}));
        }
        for (const namespace of names) namespaces.add(namespace);
        for (const item of ids) revisionIdentifiers.push(Object.freeze({...item, partPath}));
    };
    for (const partPath of [...entries.keys()].sort()) {
        if (!partPath.endsWith('.xml') || partPath === '[Content_Types].xml' ||
            ((customData||models) && ['application/binary',dataModelType].includes(ooxmlContentTypeForPart(packageModel.contentTypes,partPath)?.toLowerCase()??'')))
            continue;
        const tree = (entries as import('../opc/partTrees.js').PartArchive)[xlsxXmlPartReader]?.(partPath);
        const source = tree ?? entries.get(partPath);
        if (!source) continue;
        if (source instanceof Uint8Array && indexedGrid(source)) {
            namespaces.add('http://schemas.openxmlformats.org/spreadsheetml/2006/main');
            continue;
        }
        const prior = usedNamespaces.get(source);
        if (prior) {
            if (pythonSources.has(source)) candidates.add(partPath);
            collect(partPath, prior);
            continue;
        }
        const local: NamespaceScan = {names:new Set<string>(),ids:[]};
        const document = source instanceof Uint8Array ? parseOoxmlXml(decodeOoxmlXmlSource(source), partPath) : source;
        visitOoxmlElements(document, (element) => {
            if(isExtendedFilterNode(element)) local.hasFilters=true;
            if (element.name.localName==='f' && pythonCandidate(element)) {
                candidates.add(partPath);
                pythonSources.add(source);
            }
            if (element.name.namespaceUri)
                local.names.add(element.name.namespaceUri);
            for (const attribute of element.attributes) {
                if (attribute.name.namespaceUri && attribute.name.namespaceUri !== 'http://www.w3.org/2000/xmlns/') {
                    local.names.add(attribute.name.namespaceUri);
                    if (attribute.name.localName === 'uid') {
                        const id = revisionIdentifier(element, attribute.name.namespaceUri, attribute.value);
                        if (id) local.ids.push(id);
                    }
                }
            }
        });
        const root = document.children.find(node=>node.kind==='element');
            if(local.hasFilters && root) local.filterBranches=inspectFilterAlternates(partPath,root,inspection.profile.spreadsheetml);
        if (tree || (entries as import('../opc/partTrees.js').PartArchive)[xlsxXmlPartReader]) usedNamespaces.set(source, local);
        collect(partPath, local);
    }
    const xmlStorage = inspectXlsxXmlStores(entries,packageModel,inspection.parts.workbook,inspection.profile,
        namespaces.has(contentDrawingNamespace));
    const featureBags=inspectFeaturePropertyBags(entries,packageModel,inspection,namespaces);
    const sources = inspectSourceExtensions(entries,packageModel,inspection.profile,inspection.parts.workbook,advancedData,namespaces,workbookRoot);
    const python = inspectPythonBindings(entries,packageModel,inspection.parts.workbook,inspection.profile.spreadsheetml,sheets,candidates);
    const pivotRich = inspectPivotRichInfo(entries, packageModel, inspection.profile, advancedData.pivotCacheDefinitions, namespaces);
    const knownUris = new Set(XLSX_EXTENSION_NAMESPACE_REGISTRY.map(({ namespaceUri }) => namespaceUri));
    const features = XLSX_EXTENSION_NAMESPACE_REGISTRY.filter(({ namespaceUri }) => namespaces.has(namespaceUri));
    const unknownSpreadsheetNamespaces = [...namespaces]
        .filter((namespaceUri) => namespaceUri.includes('/spreadsheetml/')
        && !namespaceUri.includes('openxmlformats.org/spreadsheetml/')
        && !knownUris.has(namespaceUri))
        .sort();
    const typeParts: string[] = [];
    const activeByPart = new Map<string, XlsxActiveContentModel>();
    for (const partPath of entries.keys()) {
        const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, partPath);
        if (contentType?.toLowerCase() === XLSX_RICH_VALUE_TYPES_CONTENT_TYPE.toLowerCase()) typeParts.push(partPath);
        const relationship = packageModel.relationshipSets.flatMap(({ relationships }) => relationships)
            .find(({ targetMode, resolvedTarget }) => targetMode === 'Internal' && resolvedTarget === partPath);
        const kind = activeContentKind(contentType, relationship?.type);
        if (!kind)
            continue;
        activeByPart.set(partPath, Object.freeze({
            kind,
            partPath,
            ...(relationship ? { relationshipType: relationship.type } : {}),
            ...(contentType ? { contentType } : {}),
            policy: 'blocked-never-execute',
        }));
    }
    const richRefresh = inspectRichRefresh(entries, typeParts, inspection.profile.spreadsheetml);
    const futureMetadataParts = new Set<string>();
    for (const set of packageModel.relationshipSets) {
        for (const relationship of set.relationships) {
            if (relationship.targetMode === 'Internal'
                && relationship.type.endsWith('/sheetMetadata')
                && entries.has(relationship.resolvedTarget)) {
                futureMetadataParts.add(relationship.resolvedTarget);
            }
        }
    }
    return Object.freeze({
        ...(media ? {media} : {}),
        ...(featureBags ? {featureBags} : {}),
        ...(branches.items.length||branches.issues.length ? {filterBranches:Object.freeze({
            items:Object.freeze(branches.items),issues:Object.freeze(branches.issues)
        })}:{}),
        ...(richRefresh ? {richRefresh} : {}),
        ...(pivotRich ? {pivotRich} : {}),
        ...(customData ? {customData} : {}),
        ...(models ? {models} : {}),
        ...(surveys ? {surveys} : {}),
        ...(sources ? {sources} : {}),
        ...(namedViews ? {namedViews} : {}),
        ...(python ? {python} : {}),
        ...(xmlStorage ? {xmlStorage} : {}),
        ...(xmlBindings ? {xmlBindings} : {}),
        ...(revisionIdentifiers.length && {revisionIdentifiers: Object.freeze(revisionIdentifiers)}),
        features: Object.freeze(features),
        unknownSpreadsheetNamespaces: Object.freeze(unknownSpreadsheetNamespaces),
        activeContent: Object.freeze([...activeByPart.values()].sort((left, right) => left.partPath.localeCompare(right.partPath))),
        futureMetadataParts: Object.freeze([...futureMetadataParts].sort()),
    });
}
function extension(namespaceUri: string, generation: number, feature: string, policy: XlsxExtensionPolicy = 'catalogued-preserve'): XlsxExtensionNamespaceDefinition {
    return Object.freeze({ namespaceUri, generation, feature, policy });
}
function activeContentKind(contentType: string | undefined, relationshipType: string | undefined): XlsxActiveContentModel['kind'] | undefined {
    const content = contentType?.toLowerCase() ?? '';
    const relationship = relationshipType?.toLowerCase() ?? '';
    if (content.includes('vbaproject') || relationship.endsWith('/vbaproject'))
        return 'vba';
    if (content.includes('activex') || relationship.includes('activex'))
        return 'activeX';
    if (content.includes('python') || relationship.endsWith('/python'))
        return 'python';
    if (relationship.includes('webextension') || relationship.includes('customui') || content.includes('webextension'))
        return 'external-code';
    return undefined;
}
