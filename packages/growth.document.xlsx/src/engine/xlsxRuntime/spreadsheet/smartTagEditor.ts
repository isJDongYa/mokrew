// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/smartTagEditor.mjs
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { firstOoxmlElement, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
export function applyXlsxSetSmartTagRegistryEdit(entries, edit) {
    const registry = normalizeRegistry(edit.registry);
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const usedTypeIndexes = workbook.sheets.flatMap((sheet) => sheet.kind === 'worksheet'
        ? parseXlsxWorksheetModel(entries, sheet.id).smartTags.flatMap(({ tags }) => tags.map(({ typeIndex }) => ({
            sheet: sheet.name,
            typeIndex,
        })))
        : []);
    const dangling = usedTypeIndexes.find(({ typeIndex }) => typeIndex >= registry.types.length);
    if (dangling) {
        throw new Error(`XLSX smart tag type index ${dangling.typeIndex} is still referenced by worksheet ${dangling.sheet}`);
    }
    const source = readArchiveText(entries, inspection.parts.workbook);
    const document = parseOoxmlXml(source, inspection.parts.workbook);
    const root = requiredRoot(document, inspection.profile.spreadsheetml, 'workbook', inspection.parts.workbook);
    for (const localName of ['smartTagPr', 'smartTagTypes']) {
        const existing = firstOoxmlElement(root, inspection.profile.spreadsheetml, localName);
        if (existing)
            root.children.splice(root.children.indexOf(existing), 1);
    }
    if (edit.registry !== null) {
        if (registry.properties) {
            const element = ooxmlElement(ooxmlName(root.name.prefix, 'smartTagPr', inspection.profile.spreadsheetml));
            setOoxmlAttribute(element, ooxmlName('', 'embed', ''), registry.properties.embed ? '1' : '0');
            setOoxmlAttribute(element, ooxmlName('', 'show', ''), registry.properties.show);
            insertWorkbookChild(root, element, 13);
        }
        const container = ooxmlElement(ooxmlName(root.name.prefix, 'smartTagTypes', inspection.profile.spreadsheetml));
        container.children = registry.types.map((type) => {
            const element = ooxmlElement(ooxmlName(container.name.prefix, 'smartTagType', inspection.profile.spreadsheetml));
            if (type.namespaceUri !== undefined)
                setOoxmlAttribute(element, ooxmlName('', 'namespaceUri', ''), type.namespaceUri);
            if (type.name !== undefined)
                setOoxmlAttribute(element, ooxmlName('', 'name', ''), type.name);
            if (type.url !== undefined)
                setOoxmlAttribute(element, ooxmlName('', 'url', ''), type.url);
            return element;
        });
        insertWorkbookChild(root, container, 14);
    }
    const serialized = serializeOoxmlXml(document);
    if (serialized === source)
        return Object.freeze([]);
    writeArchiveText(entries, inspection.parts.workbook, serialized);
    parseXlsxWorkbookModel(entries);
    return Object.freeze([inspection.parts.workbook]);
}
export function applyXlsxSetWorksheetSmartTagsEdit(entries, edit) {
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose smart tags: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const cells = normalizeCellTags(edit.cells, workbook.smartTagTypes.length);
    const source = readArchiveText(entries, sheet.partPath);
    const document = parseOoxmlXml(source, sheet.partPath);
    const root = requiredRoot(document, inspection.profile.spreadsheetml, 'worksheet', sheet.partPath);
    const existing = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'smartTags');
    if (existing)
        root.children.splice(root.children.indexOf(existing), 1);
    if (cells.length > 0) {
        const container = ooxmlElement(ooxmlName(root.name.prefix, 'smartTags', inspection.profile.spreadsheetml));
        container.children = cells.map((cell) => {
            const collection = ooxmlElement(ooxmlName(container.name.prefix, 'cellSmartTags', inspection.profile.spreadsheetml), [{ name: ooxmlName('', 'r', ''), value: cell.reference }]);
            collection.children = cell.tags.map((tag) => {
                const element = ooxmlElement(ooxmlName(container.name.prefix, 'cellSmartTag', inspection.profile.spreadsheetml), [{ name: ooxmlName('', 'type', ''), value: String(tag.typeIndex) }]);
                if (tag.deleted !== undefined) {
                    setOoxmlAttribute(element, ooxmlName('', 'deleted', ''), tag.deleted ? '1' : '0');
                }
                if (tag.xmlBased !== undefined) {
                    setOoxmlAttribute(element, ooxmlName('', 'xmlBased', ''), tag.xmlBased ? '1' : '0');
                }
                element.children = (tag.properties ?? []).map((property) => ooxmlElement(ooxmlName(container.name.prefix, 'cellSmartTagPr', inspection.profile.spreadsheetml), [
                    { name: ooxmlName('', 'key', ''), value: property.key },
                    { name: ooxmlName('', 'val', ''), value: property.value },
                ]));
                return element;
            });
            return collection;
        });
        insertWorksheetChild(root, container);
    }
    const serialized = serializeOoxmlXml(document);
    if (serialized === source)
        return Object.freeze([]);
    writeArchiveText(entries, sheet.partPath, serialized);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze([sheet.partPath]);
}
function normalizeRegistry(registry) {
    if (registry === null)
        return Object.freeze({ types: Object.freeze([]) });
    if (!registry || typeof registry !== 'object' || !Array.isArray(registry.types)) {
        throw new TypeError('XLSX smart tag registry types must be an array');
    }
    let properties;
    if (registry.properties !== undefined) {
        if (!registry.properties || typeof registry.properties !== 'object') {
            throw new TypeError('XLSX smart tag registry properties must be an object');
        }
        if (registry.properties.embed !== undefined && typeof registry.properties.embed !== 'boolean') {
            throw new TypeError('XLSX smart tag embed must be a boolean');
        }
        const show = registry.properties.show ?? 'all';
        validateShow(show);
        properties = Object.freeze({ embed: registry.properties.embed ?? false, show });
    }
    const types = registry.types.map((type, index) => {
        if (!type || typeof type !== 'object')
            throw new TypeError(`XLSX smart tag type ${index} must be an object`);
        return Object.freeze({
            ...optionalText(type.namespaceUri, `type ${index} namespaceUri`),
            ...optionalText(type.name, `type ${index} name`, 'name'),
            ...optionalText(type.url, `type ${index} url`, 'url'),
        });
    });
    return Object.freeze({ ...(properties ? { properties } : {}), types: Object.freeze(types) });
}
function normalizeCellTags(cells, typeCount) {
    if (cells === null)
        return Object.freeze([]);
    if (!Array.isArray(cells) || cells.length === 0) {
        throw new TypeError('XLSX worksheet smart tags must be a non-empty array or null');
    }
    const references = new Set();
    return Object.freeze(cells.map((cell, cellIndex) => {
        if (!cell || typeof cell !== 'object')
            throw new TypeError(`XLSX cell smart tags ${cellIndex} must be an object`);
        const reference = formatXlsxCellReference(parseXlsxCellReference(cell.reference));
        if (references.has(reference))
            throw new TypeError(`Duplicate XLSX cell smart tag reference: ${reference}`);
        references.add(reference);
        if (!Array.isArray(cell.tags) || cell.tags.length === 0) {
            throw new TypeError(`XLSX cell smart tags ${reference} must contain a non-empty tags array`);
        }
        const tags = cell.tags.map((tag, tagIndex) => {
            if (!tag || typeof tag !== 'object')
                throw new TypeError(`XLSX smart tag ${reference}:${tagIndex} must be an object`);
            if (!Number.isSafeInteger(tag.typeIndex) || tag.typeIndex < 0 || tag.typeIndex >= typeCount) {
                throw new TypeError(`XLSX smart tag type index is absent from the registry: ${tag.typeIndex}`);
            }
            if (tag.deleted !== undefined && typeof tag.deleted !== 'boolean') {
                throw new TypeError('XLSX smart tag deleted must be a boolean');
            }
            if (tag.xmlBased !== undefined && typeof tag.xmlBased !== 'boolean') {
                throw new TypeError('XLSX smart tag xmlBased must be a boolean');
            }
            const keys = new Set();
            const properties = (tag.properties ?? []).map((property, propertyIndex) => {
                if (!property || typeof property !== 'object') {
                    throw new TypeError(`XLSX smart tag property ${propertyIndex} must be an object`);
                }
                validateText(property.key, 'property key');
                validateText(property.value, 'property value');
                if (keys.has(property.key))
                    throw new TypeError(`Duplicate XLSX smart tag property key: ${property.key}`);
                keys.add(property.key);
                return Object.freeze({ key: property.key, value: property.value });
            });
            return Object.freeze({
                typeIndex: tag.typeIndex,
                ...(tag.deleted !== undefined ? { deleted: tag.deleted } : {}),
                ...(tag.xmlBased !== undefined ? { xmlBased: tag.xmlBased } : {}),
                ...(properties.length > 0 ? { properties: Object.freeze(properties) } : {}),
            });
        });
        return Object.freeze({ reference, tags: Object.freeze(tags) });
    }));
}
function validateShow(show) {
    if (show !== 'all' && show !== 'none' && show !== 'noIndicator') {
        throw new TypeError(`XLSX smart tag show is invalid: ${show}`);
    }
}
function optionalText(value, label, field = 'namespaceUri') {
    if (value === undefined)
        return {};
    validateText(value, label);
    return { [field]: value };
}
function validateText(value, label) {
    if (typeof value !== 'string' || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(value)) {
        throw new TypeError(`XLSX smart tag ${label} is invalid`);
    }
}
function requiredRoot(document, namespaceUri, localName, partPath) {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || roots[0].name.namespaceUri !== namespaceUri || roots[0].name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return roots[0];
}
function insertWorkbookChild(root, element, desired) {
    const order = new Map([
        ['fileVersion', 0], ['fileSharing', 1], ['workbookPr', 2], ['workbookProtection', 3],
        ['bookViews', 4], ['sheets', 5], ['functionGroups', 6], ['externalReferences', 7],
        ['definedNames', 8], ['calcPr', 9], ['oleSize', 10], ['customWorkbookViews', 11],
        ['pivotCaches', 12], ['smartTagPr', 13], ['smartTagTypes', 14], ['webPublishing', 15],
        ['fileRecoveryPr', 16], ['webPublishObjects', 17], ['extLst', 18],
    ]);
    const index = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === root.name.namespaceUri
        && (order.get(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desired);
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
}
function insertWorksheetChild(root, element) {
    const desired = xlsxWorksheetChildOrder('smartTags');
    const index = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === root.name.namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desired);
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
}
