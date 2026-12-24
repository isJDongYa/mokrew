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
  XlsxCellWatchModel, XlsxIgnoredErrorModel, XlsxPasswordVerifier, XlsxProtectedRangeModel,
  XlsxScenarioCollectionModel, XlsxWorksheetProtectionModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { layoutBoolean } from './layoutAttributes.js';
import { validateXlsxPasswordVerifier, } from './workbookModel.js';
import { formatXlsxCellReference, parseXlsxCellReference, parseXlsxSequenceOfReferences, } from './cellReference.js';
export const XLSX_IGNORED_ERROR_BOOLEAN_FIELDS = Object.freeze([
    'evalError', 'twoDigitTextYear', 'numberStoredAsText', 'formula', 'formulaRange',
    'unlockedFormula', 'emptyCellReference', 'listDataValidation', 'calculatedColumn',
] as const);
export function ignoredErrorFlags(read:(key:typeof XLSX_IGNORED_ERROR_BOOLEAN_FIELDS[number])=>boolean) {
    return {
        evalError:read('evalError'), twoDigitTextYear:read('twoDigitTextYear'),
        numberStoredAsText:read('numberStoredAsText'), formula:read('formula'), formulaRange:read('formulaRange'),
        unlockedFormula:read('unlockedFormula'), emptyCellReference:read('emptyCellReference'),
        listDataValidation:read('listDataValidation'), calculatedColumn:read('calculatedColumn'),
    };
}
export function parseXlsxWorksheetProtection(element: OoxmlXmlElement | undefined): XlsxWorksheetProtectionModel | undefined {
    if (!element)
        return undefined;
    if (childOoxmlElements(element).length > 0)
        throw new Error('XLSX sheetProtection must be empty');
    const verifier = protectionVerifier(element, 'worksheet protection');
    return Object.freeze({
        ...(verifier ? { verifier } : {}),
        sheet: booleanAttribute(element, 'sheet', false),
        objects: booleanAttribute(element, 'objects', false),
        scenarios: booleanAttribute(element, 'scenarios', false),
        formatCells: booleanAttribute(element, 'formatCells', true),
        formatColumns: booleanAttribute(element, 'formatColumns', true),
        formatRows: booleanAttribute(element, 'formatRows', true),
        insertColumns: booleanAttribute(element, 'insertColumns', true),
        insertRows: booleanAttribute(element, 'insertRows', true),
        insertHyperlinks: booleanAttribute(element, 'insertHyperlinks', true),
        deleteColumns: booleanAttribute(element, 'deleteColumns', true),
        deleteRows: booleanAttribute(element, 'deleteRows', true),
        selectLockedCells: booleanAttribute(element, 'selectLockedCells', false),
        sort: booleanAttribute(element, 'sort', true),
        autoFilter: booleanAttribute(element, 'autoFilter', true),
        pivotTables: booleanAttribute(element, 'pivotTables', true),
        selectUnlockedCells: booleanAttribute(element, 'selectUnlockedCells', false),
    });
}
export function parseXlsxProtectedRanges(container: OoxmlXmlElement | undefined, namespaceUri: string, stableSheetId: string): readonly XlsxProtectedRangeModel[] {
    if (!container)
        return Object.freeze([]);
    const elements = childOoxmlElements(container);
    if (elements.length === 0)
        throw new Error('XLSX protectedRanges must contain at least one protectedRange');
    if (elements.some((element) => element.name.namespaceUri !== namespaceUri || element.name.localName !== 'protectedRange')) {
        throw new Error('XLSX protectedRanges contains an unsupported child; only protectedRange is allowed');
    }
    const names = new Set<string>();
    return Object.freeze(elements.map((element, index) => {
        const name = getOoxmlAttribute(element, undefined, 'name');
        if (name === undefined || !name)
            throw new Error('XLSX protectedRange name is required');
        const normalizedName = name.toLocaleLowerCase('en-US');
        if (names.has(normalizedName))
            throw new Error(`Duplicate XLSX protectedRange name: ${name}`);
        names.add(normalizedName);
        const rawRanges = getOoxmlAttribute(element, undefined, 'sqref');
        if (!rawRanges)
            throw new Error(`XLSX protectedRange sqref is required: ${name}`);
        const descriptors = childOoxmlElements(element);
        if (descriptors.some((child) => child.name.namespaceUri !== namespaceUri || child.name.localName !== 'securityDescriptor')) {
            throw new Error(`XLSX protectedRange ${name} contains an unsupported child; only securityDescriptor is allowed`);
        }
        const verifier = protectionVerifier(element, `protected range ${name}`);
        const legacyDescriptor = getOoxmlAttribute(element, undefined, 'securityDescriptor');
        return Object.freeze({
            id: `${stableSheetId}:protected-range:${index}`,
            index,
            name,
            ranges: Object.freeze(parseXlsxSequenceOfReferences(rawRanges)),
            ...(verifier ? { verifier } : {}),
            securityDescriptors: Object.freeze([...(legacyDescriptor === undefined ? [] : [legacyDescriptor]), ...descriptors.map(elementText)]),
        });
    }));
}
export function parseXlsxScenarios(container: OoxmlXmlElement | undefined, namespaceUri: string, stableSheetId: string): XlsxScenarioCollectionModel | undefined {
    if (!container)
        return undefined;
    const elements = childOoxmlElements(container);
    if (elements.length === 0)
        throw new Error('XLSX scenarios must contain at least one scenario');
    if (elements.some((element) => element.name.namespaceUri !== namespaceUri || element.name.localName !== 'scenario')) {
        throw new Error('XLSX scenarios contains an unsupported child; only scenario is allowed');
    }
    const current = optionalUnsignedAttribute(container, 'current');
    const show = optionalUnsignedAttribute(container, 'show');
    if (current !== undefined && current >= elements.length)
        throw new Error(`XLSX scenarios current index is out of range: ${current}`);
    if (show !== undefined && show >= elements.length)
        throw new Error(`XLSX scenarios show index is out of range: ${show}`);
    const rawSummary = getOoxmlAttribute(container, undefined, 'sqref');
    const names = new Set<string>();
    const items = elements.map((element, index) => {
        const name = getOoxmlAttribute(element, undefined, 'name');
        if (!name)
            throw new Error('XLSX scenario name is required');
        const normalizedName = name.toLocaleLowerCase('en-US');
        if (names.has(normalizedName))
            throw new Error(`Duplicate XLSX scenario name: ${name}`);
        names.add(normalizedName);
        const inputElements = childOoxmlElements(element);
        if (inputElements.length === 0)
            throw new Error(`XLSX scenario ${name} must contain at least one inputCells`);
        if (inputElements.some((input) => input.name.namespaceUri !== namespaceUri || input.name.localName !== 'inputCells')) {
            throw new Error(`XLSX scenario ${name} contains an unsupported child; only inputCells is allowed`);
        }
        const declaredCount = optionalUnsignedAttribute(element, 'count');
        if (declaredCount !== undefined && declaredCount !== inputElements.length) {
            throw new Error(`XLSX scenario ${name} count ${declaredCount} does not match ${inputElements.length} inputs`);
        }
        const references = new Set<string>();
        const inputs = inputElements.map((input, inputIndex) => {
            if (childOoxmlElements(input).length > 0)
                throw new Error(`XLSX scenario ${name} inputCells must be empty`);
            const rawReference = getOoxmlAttribute(input, undefined, 'r');
            if (!rawReference)
                throw new Error(`XLSX scenario ${name} input cell reference is required`);
            const reference = formatXlsxCellReference(parseXlsxCellReference(rawReference));
            if (references.has(reference))
                throw new Error(`Duplicate XLSX scenario ${name} input reference: ${reference}`);
            references.add(reference);
            const value = getOoxmlAttribute(input, undefined, 'val');
            if (value === undefined)
                throw new Error(`XLSX scenario ${name} input cell value is required: ${reference}`);
            const numberFormatId = optionalUnsignedAttribute(input, 'numFmtId');
            return Object.freeze({
                id: `${stableSheetId}:scenario:${index}:input:${inputIndex}`,
                index: inputIndex,
                reference,
                value,
                deleted: booleanAttribute(input, 'deleted', false),
                undone: booleanAttribute(input, 'undone', false),
                ...(numberFormatId !== undefined ? { numberFormatId } : {}),
            });
        });
        const user = getOoxmlAttribute(element, undefined, 'user');
        const comment = getOoxmlAttribute(element, undefined, 'comment');
        return Object.freeze({
            id: `${stableSheetId}:scenario:${index}`,
            index,
            name,
            locked: booleanAttribute(element, 'locked', false),
            hidden: booleanAttribute(element, 'hidden', false),
            ...(user !== undefined ? { user } : {}),
            ...(comment !== undefined ? { comment } : {}),
            inputs: Object.freeze(inputs),
        });
    });
    return Object.freeze({
        ...(current !== undefined ? { current } : {}),
        ...(show !== undefined ? { show } : {}),
        summaryRanges: Object.freeze(rawSummary ? parseXlsxSequenceOfReferences(rawSummary) : []),
        items: Object.freeze(items),
    });
}
export function parseXlsxCellWatches(container: OoxmlXmlElement | undefined, namespaceUri: string, stableSheetId: string): readonly XlsxCellWatchModel[] {
    if (!container)
        return Object.freeze([]);
    const elements = childOoxmlElements(container);
    if (elements.length === 0)
        throw new Error('XLSX cellWatches must contain at least one cellWatch');
    if (elements.some((element) => element.name.namespaceUri !== namespaceUri || element.name.localName !== 'cellWatch')) {
        throw new Error('XLSX cellWatches contains an unsupported child; only cellWatch is allowed');
    }
    const references = new Set<string>();
    return Object.freeze(elements.map((element, index) => {
        if (childOoxmlElements(element).length > 0)
            throw new Error('XLSX cellWatch must be empty');
        const rawReference = getOoxmlAttribute(element, undefined, 'r');
        if (!rawReference)
            throw new Error('XLSX cellWatch reference is required');
        const reference = formatXlsxCellReference(parseXlsxCellReference(rawReference));
        if (references.has(reference))
            throw new Error(`Duplicate XLSX cellWatch reference: ${reference}`);
        references.add(reference);
        return Object.freeze({ id: `${stableSheetId}:cell-watch:${index}`, index, reference });
    }));
}
export function parseXlsxIgnoredErrors(container: OoxmlXmlElement | undefined, namespaceUri: string, stableSheetId: string): readonly XlsxIgnoredErrorModel[] {
    if (!container)
        return Object.freeze([]);
    const children = childOoxmlElements(container);
    const extensionIndexes = children.flatMap((child, index) => child.name.namespaceUri === namespaceUri && child.name.localName === 'extLst' ? [index] : []);
    if (extensionIndexes.length > 1)
        throw new Error('XLSX ignoredErrors may contain only one extLst');
    if (extensionIndexes.length === 1 && extensionIndexes[0] !== children.length - 1) {
        throw new Error('XLSX ignoredErrors extLst must be the last child');
    }
    const elements = extensionIndexes.length ? children.slice(0, -1) : children;
    if (elements.length === 0)
        throw new Error('XLSX ignoredErrors must contain at least one ignoredError');
    if (elements.some((element) => element.name.namespaceUri !== namespaceUri || element.name.localName !== 'ignoredError')) {
        throw new Error('XLSX ignoredErrors contains an unsupported child; only ignoredError and a final extLst are allowed');
    }
    return Object.freeze(elements.map((element, index) => {
        if (childOoxmlElements(element).length > 0)
            throw new Error('XLSX ignoredError must be empty');
        const rawRanges = getOoxmlAttribute(element, undefined, 'sqref');
        if (!rawRanges)
            throw new Error('XLSX ignoredError sqref is required');
        return Object.freeze({
            id: `${stableSheetId}:ignored-error:${index}`,
            ...layoutBoolean(element, 'misleadingFormat'),
            index,
            ranges: Object.freeze(parseXlsxSequenceOfReferences(rawRanges)),
            ...ignoredErrorFlags(field=>booleanAttribute(element, field, false, 'ignoredError')),
        });
    }));
}
export const XLSX_WORKSHEET_PROTECTION_BOOLEAN_FIELDS = Object.freeze([
    'sheet', 'objects', 'scenarios', 'formatCells', 'formatColumns', 'formatRows',
    'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows',
    'selectLockedCells', 'sort', 'autoFilter', 'pivotTables', 'selectUnlockedCells',
]);
function protectionVerifier(element: OoxmlXmlElement, label: string) {
    // External XML whitespace is collapsed before checking the two bytes.
    const legacy = getOoxmlAttribute(element, undefined, 'password');
    const modern = parseXlsxModernPasswordVerifier(element, label);
    if (legacy === undefined) return modern;
    if (modern) throw new Error(`XLSX ${label} password verifier is ambiguous`);
    if (!/^[\t\n\r ]*[0-9A-F]{4}[\t\n\r ]*$/iu.test(legacy)) throw new Error(`XLSX ${label} legacy password verifier is invalid`);
    return Object.freeze({ kind: 'legacy', hash: legacy.trim().toUpperCase() });
}
export function parseXlsxModernPasswordVerifier(element: OoxmlXmlElement, label: string): XlsxPasswordVerifier | undefined {
    const algorithm = getOoxmlAttribute(element, undefined, 'algorithmName');
    const hash = getOoxmlAttribute(element, undefined, 'hashValue');
    const salt = getOoxmlAttribute(element, undefined, 'saltValue');
    const spinRaw = getOoxmlAttribute(element, undefined, 'spinCount');
    const present = [algorithm, hash, salt, spinRaw].filter((value) => value !== undefined).length;
    if (present === 0)
        return undefined;
    if (present !== 4)
        throw new Error(`XLSX ${label} modern password verifier is incomplete`);
    if (!/^\d+$/u.test(spinRaw??''))
        throw new Error(`XLSX ${label} spinCount is invalid: ${spinRaw}`);
    const verifier = Object.freeze({
        kind: 'modern',
        algorithm: algorithm,
        hash: hash,
        salt: salt,
        spinCount: Number(spinRaw),
    });
    validateXlsxPasswordVerifier(verifier as XlsxPasswordVerifier | undefined, `${label} password verifier`);
    return verifier as XlsxPasswordVerifier;
}
function elementText(element: OoxmlXmlElement): string {
    return element.children.flatMap((node) => node.kind === 'text' || node.kind === 'cdata' ? [node.value] : []).join('');
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean, label = 'sheetProtection'): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true')
        return true;
    if (raw === '0' || raw === 'false')
        return false;
    throw new Error(`XLSX ${label} ${name} boolean is invalid: ${raw}`);
}
function optionalUnsignedAttribute(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^(?:\+?\d+|-0+)$/u.test(raw.trim()))
        throw new Error(`XLSX ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX ${name} is out of range: ${raw}`);
    return value || 0;
}
