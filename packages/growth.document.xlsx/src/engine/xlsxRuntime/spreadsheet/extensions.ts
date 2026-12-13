// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/extensions.mjs
import { indexedGrid } from './gridSource.js';
import { readXlsxPackageGraph, xlsxXmlPartReader } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { decodeOoxmlXmlSource, parseOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
export const XLSX_EXTENSION_NAMESPACE_REGISTRY = Object.freeze([
    extension('http://schemas.microsoft.com/office/excel/2006/main', 2006, 'excel-legacy-extension'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', 2009, 'excel-2010'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac', 2009, 'additional-characteristics'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2010/11/main', 2010, 'excel-2013'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2014/revision', 2014, 'revision'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2015/revision2', 2015, 'revision-2'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2016/revision3', 2016, 'revision-3'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2016/revision6', 2016, 'revision-6'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray', 2017, 'dynamic-array'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2017/richdata', 2017, 'rich-data'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2', 2017, 'rich-data'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments', 2018, 'threaded-comments'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews', 2019, 'named-sheet-views'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage', 2020, 'rich-data-web-image'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag', 2022, 'feature-property-bag'),
    extension('http://schemas.microsoft.com/office/spreadsheetml/2023/python', 2023, 'python', 'blocked-never-execute'),
]);
// Source node snapshots are immutable. Avoid walking unmodified sheets on
// every unrelated note, chart or workbook metadata change.
const usedNamespaces = new WeakMap();
export function inspectXlsxExtensions(entries) {
    const packageModel = readXlsxPackageGraph(entries);
    const namespaces = new Set();
    for (const partPath of [...entries.keys()].sort()) {
        if (!partPath.endsWith('.xml') || partPath === '[Content_Types].xml')
            continue;
        const tree = entries[xlsxXmlPartReader]?.(partPath);
        const source = tree ?? entries.get(partPath);
        if (!tree && indexedGrid(source)) {
            namespaces.add('http://schemas.openxmlformats.org/spreadsheetml/2006/main');
            continue;
        }
        const prior = usedNamespaces.get(source);
        if (prior) {
            for (const namespace of prior) namespaces.add(namespace);
            continue;
        }
        const local = new Set();
        const document = tree ?? parseOoxmlXml(decodeOoxmlXmlSource(source), partPath);
        visitOoxmlElements(document, (element) => {
            if (element.name.namespaceUri)
                local.add(element.name.namespaceUri);
            for (const attribute of element.attributes) {
                if (attribute.name.namespaceUri && attribute.name.namespaceUri !== 'http://www.w3.org/2000/xmlns/') {
                    local.add(attribute.name.namespaceUri);
                }
            }
        });
        if (tree || entries[xlsxXmlPartReader]) usedNamespaces.set(source, local);
        for (const namespace of local) namespaces.add(namespace);
    }
    const knownUris = new Set(XLSX_EXTENSION_NAMESPACE_REGISTRY.map(({ namespaceUri }) => namespaceUri));
    const features = XLSX_EXTENSION_NAMESPACE_REGISTRY.filter(({ namespaceUri }) => namespaces.has(namespaceUri));
    const unknownSpreadsheetNamespaces = [...namespaces]
        .filter((namespaceUri) => namespaceUri.includes('/spreadsheetml/')
        && !namespaceUri.includes('openxmlformats.org/spreadsheetml/')
        && !knownUris.has(namespaceUri))
        .sort();
    const activeByPart = new Map();
    for (const partPath of entries.keys()) {
        const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, partPath);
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
    const futureMetadataParts = new Set();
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
        features: Object.freeze(features),
        unknownSpreadsheetNamespaces: Object.freeze(unknownSpreadsheetNamespaces),
        activeContent: Object.freeze([...activeByPart.values()].sort((left, right) => left.partPath.localeCompare(right.partPath))),
        futureMetadataParts: Object.freeze([...futureMetadataParts].sort()),
    });
}
function extension(namespaceUri, generation, feature, policy = 'catalogued-preserve') {
    return Object.freeze({ namespaceUri, generation, feature, policy });
}
function activeContentKind(contentType, relationshipType) {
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
