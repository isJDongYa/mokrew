// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/advancedDataEditor.mjs
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxAdvancedDataCatalog } from './advancedData.js';

export function disableXlsxExternalRefresh(entries) {
    const before = new Map(entries);
    const inspection = inspectXlsxPackage(entries);
    const packageModel = parseOoxmlPackageModel(entries);
    for (const { relationships } of packageModel.relationshipSets) {
        for (const relationship of relationships) {
            if (relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget))
                continue;
            const kind = relationship.type.split('/').pop();
            if (!['connections', 'pivotCacheDefinition', 'queryTable'].includes(kind))
                continue;
            disablePart(entries, relationship.resolvedTarget, inspection.profile.spreadsheetml, kind);
        }
    }
    parseXlsxAdvancedDataCatalog(entries, inspection);
    return Object.freeze(changedParts(before, entries));
}

function disablePart(entries, partPath, namespaceUri, kind) {
    const source = readArchiveText(entries, partPath);
    const document = parseOoxmlXml(source, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri)
        throw new Error(`XLSX ${kind} root is invalid: ${partPath}`);
    const targets = kind === 'connections' ? childOoxmlElements(root, namespaceUri, 'connection') : [root];
    for (const element of targets) {
        setOoxmlAttribute(element, ooxmlName('', 'refreshOnLoad', ''), '0');
        if (kind === 'connections') {
            setOoxmlAttribute(element, ooxmlName('', 'background', ''), '0');
            setOoxmlAttribute(element, ooxmlName('', 'keepAlive', ''), '0');
        }
        if (kind === 'queryTable')
            setOoxmlAttribute(element, ooxmlName('', 'backgroundRefresh', ''), '0');
    }
    const serialized = serializeOoxmlXml(document);
    if (serialized !== source)
        writeArchiveText(entries, partPath, serialized);
}
function changedParts(before, after) { const paths = new Set([...before.keys(), ...after.keys()]); return [...paths].filter((part) => !same(before.get(part), after.get(part))).sort(); }
function same(left, right) { if (left === right) return true; if (!left || !right || left.length !== right.length) return false; return left.every((value, index) => value === right[index]); }
