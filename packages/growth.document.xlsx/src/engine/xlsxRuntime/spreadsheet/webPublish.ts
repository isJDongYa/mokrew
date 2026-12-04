// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/webPublish.mjs
import { childOoxmlElements, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference } from './cellReference.js';
export const XLSX_WEB_SOURCE_TYPES = Object.freeze([
    'sheet', 'printArea', 'autoFilter', 'range', 'chart', 'pivotTable', 'query', 'label',
]);
const MAX_WEB_PUBLISH_ITEMS = 100_000;
export function parseXlsxWebPublishItems(container, namespaceUri, stableSheetId) {
    if (!container)
        return Object.freeze([]);
    const elements = childOoxmlElements(container);
    if (elements.length === 0)
        throw new Error('XLSX webPublishItems must contain at least one webPublishItem');
    if (elements.length > MAX_WEB_PUBLISH_ITEMS) {
        throw new RangeError(`XLSX web publish item count exceeds ${MAX_WEB_PUBLISH_ITEMS}`);
    }
    if (elements.some((element) => element.name.namespaceUri !== namespaceUri
        || element.name.localName !== 'webPublishItem')) {
        throw new Error('XLSX webPublishItems contains an unsupported child; only webPublishItem is allowed');
    }
    const declaredCount = optionalUnsignedAttribute(container, 'count');
    if (declaredCount !== undefined && declaredCount !== elements.length) {
        throw new Error(`XLSX web publish count ${declaredCount} does not match ${elements.length} items`);
    }
    const ids = new Set();
    const divIds = new Set();
    return Object.freeze(elements.map((element, index) => {
        assertEmpty(element, 'webPublishItem');
        const idNumber = requiredUnsignedAttribute(element, 'id');
        if (ids.has(idNumber))
            throw new Error(`Duplicate XLSX web publish item id: ${idNumber}`);
        ids.add(idNumber);
        const divId = requiredTextAttribute(element, 'divId', 'web publish div id');
        if (divIds.has(divId))
            throw new Error(`Duplicate XLSX web publish div id: ${divId}`);
        divIds.add(divId);
        const sourceType = enumAttribute(element, 'sourceType', XLSX_WEB_SOURCE_TYPES);
        const sourceRef = getOoxmlAttribute(element, undefined, 'sourceRef');
        const sourceReference = sourceRef === undefined
            ? undefined
            : parseXlsxCellRangeReference(sourceRef).reference;
        if (sourceType === 'range' && sourceReference === undefined) {
            throw new Error(`XLSX range web publish item ${idNumber} requires sourceRef`);
        }
        const sourceObject = getOoxmlAttribute(element, undefined, 'sourceObject');
        if ((sourceType === 'pivotTable' || sourceType === 'query' || sourceType === 'label')
            && (sourceObject === undefined || sourceObject.length === 0)) {
            throw new Error(`XLSX ${sourceType} web publish item ${idNumber} requires source object`);
        }
        const destinationFile = requiredTextAttribute(element, 'destinationFile', 'web publish destination file');
        const title = getOoxmlAttribute(element, undefined, 'title');
        return Object.freeze({
            id: `${stableSheetId}:web-publish-item:${idNumber}`,
            index,
            idNumber,
            divId,
            sourceType,
            ...(sourceReference !== undefined ? { sourceReference } : {}),
            ...(sourceObject !== undefined ? { sourceObject } : {}),
            destinationFile,
            ...(title !== undefined ? { title } : {}),
            autoRepublish: booleanAttribute(element, 'autoRepublish', false),
            publication: 'metadata-only-never-write',
        });
    }));
}
function requiredTextAttribute(element, name, label) {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined || value.length === 0)
        throw new Error(`XLSX ${label} is required`);
    return value;
}
function requiredUnsignedAttribute(element, name) {
    const value = optionalUnsignedAttribute(element, name);
    if (value === undefined)
        throw new Error(`XLSX web publish ${name} is required`);
    return value;
}
function optionalUnsignedAttribute(element, name) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^(?:0|[1-9]\d*)$/u.test(raw))
        throw new Error(`XLSX web publish ${name} must be an unsigned integer`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF) {
        throw new Error(`XLSX web publish ${name} exceeds unsignedInt`);
    }
    return value;
}
function enumAttribute(element, name, values) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        throw new Error(`XLSX web publish source type is required`);
    if (!values.includes(raw))
        throw new Error(`XLSX web publish source type is invalid: ${raw}`);
    return raw;
}
function booleanAttribute(element, name, fallback) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true')
        return true;
    if (raw === '0' || raw === 'false')
        return false;
    throw new Error(`XLSX web publish ${name} must be a boolean`);
}
function assertEmpty(element, label) {
    if (childOoxmlElements(element).length > 0 || element.children.some((child) => (child.kind === 'text' || child.kind === 'cdata') && child.value.trim().length > 0)) {
        throw new Error(`XLSX ${label} must be empty`);
    }
}
