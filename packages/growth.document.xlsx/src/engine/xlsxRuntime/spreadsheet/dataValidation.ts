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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type {
  XlsxDataValidationCollectionModel, XlsxDataValidationErrorStyle, XlsxDataValidationImeMode,
  XlsxDataValidationModel, XlsxDataValidationOperator, XlsxDataValidationReferenceState,
  XlsxDataValidationSource, XlsxDataValidationType, XlsxWorksheetDataValidationsModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { xlsxQuotedItems } from '@mokrew/xlsx-shared/validation-list';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import { worksheetRulePayloads } from './worksheetRuleExtensions.js';
import { childOoxmlElements, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxSequenceOfReferences } from './cellReference.js';
import { importedXlsxObjectIdentity } from './objectIdentity.js';
export const XLSX_DATA_VALIDATION_X14_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
export const XLSX_DATA_VALIDATION_XM_NAMESPACE = 'http://schemas.microsoft.com/office/excel/2006/main';
export const XLSX_DATA_VALIDATION_LIST_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac';
export const XLSX_DATA_VALIDATION_REVISION_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
export const XLSX_DATA_VALIDATION_EXTENSION_URI = '{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}';
const TYPES: readonly XlsxDataValidationType[] = ['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'];
const ERROR_STYLES: readonly XlsxDataValidationErrorStyle[] = ['stop', 'warning', 'information'];
const IME_MODES: readonly XlsxDataValidationImeMode[] = [
    'noControl', 'off', 'on', 'disabled', 'hiragana', 'fullKatakana', 'halfKatakana',
    'fullAlpha', 'halfAlpha', 'fullHangul', 'halfHangul',
];
const OPERATORS: readonly XlsxDataValidationOperator[] = [
    'between', 'notBetween', 'equal', 'notEqual', 'lessThan', 'lessThanOrEqual',
    'greaterThan', 'greaterThanOrEqual',
];
const MAX_VALIDATIONS = 65_534;
const MAX_SQREF_REFERENCES = 32_767;
export function parseXlsxWorksheetDataValidations(root: OoxmlXmlElement, stableSheetId: string, spreadsheetNamespace: string, sourceRoot: OoxmlXmlElement): XlsxWorksheetDataValidationsModel {
    // The legacy schema has no list child. A producer such as Excel places
    // the quoted list in a selected MCE branch and formula1 in the fallback.
    if (sourceRoot) {
        for (const container of childOoxmlElements(sourceRoot, spreadsheetNamespace, 'dataValidations')) {
            for (const rule of childOoxmlElements(container, spreadsheetNamespace, 'dataValidation')) {
                if (childOoxmlElements(rule, XLSX_DATA_VALIDATION_LIST_NAMESPACE, 'list').length)
                    throw new Error('XLSX base data validation requires AlternateContent for x12ac:list');
            }
        }
    }
    const baseContainers = childOoxmlElements(root, spreadsheetNamespace, 'dataValidations');
    if (baseContainers.length > 1)
        throw new Error('Duplicate XLSX dataValidations element');
    const x14Containers = worksheetRulePayloads(root, 'dataValidations');
    if (x14Containers.length > 1)
        throw new Error('Duplicate XLSX x14 dataValidations extension');
    const validations: XlsxDataValidationModel[] = [];
    const collections: { base?: XlsxDataValidationCollectionModel; x14?: XlsxDataValidationCollectionModel } = {};
    if (baseContainers[0]) {
        collections.base = parseCollection(baseContainers[0], 'base');
        validations.push(...parseValidationChildren(baseContainers[0], 'base', stableSheetId, spreadsheetNamespace));
    }
    if (x14Containers[0]) {
        collections.x14 = parseCollection(x14Containers[0], 'x14');
        validations.push(...parseValidationChildren(x14Containers[0], 'x14', stableSheetId, spreadsheetNamespace));
    }
    const uids = new Set<string>();
    for (const rule of validations) {
        // Base and extension rules have separate lookup tables. Never
        // alias two records addressed by the same source and identifier.
        if (uids.has(rule.id)) throw new Error('Duplicate XLSX data validation UID');
        uids.add(rule.id);
    }
    return Object.freeze({
        collections: Object.freeze(collections),
        validations: Object.freeze(validations),
    });
}
export function validateXlsxDataValidationRule(rule: {
  readonly source: XlsxDataValidationSource;
  readonly ranges: readonly string[];
  readonly type: XlsxDataValidationType;
  readonly errorStyle?: XlsxDataValidationErrorStyle;
  readonly imeMode?: XlsxDataValidationImeMode;
  readonly operator?: XlsxDataValidationOperator;
  readonly allowBlank?: boolean;
  readonly showDropDown?: boolean;
  readonly showInputMessage?: boolean;
  readonly showErrorMessage?: boolean;
  readonly errorTitle?: string | null;
  readonly error?: string | null;
  readonly promptTitle?: string | null;
  readonly prompt?: string | null;
  readonly formula1?: string | null;
  readonly formula2?: string | null;
  readonly listText?: string | null;
  readonly referenceState?: Partial<XlsxDataValidationReferenceState>;
}): void {
    if (rule.source !== 'base' && rule.source !== 'x14')
        throw new TypeError(`XLSX data validation source is invalid: ${rule.source}`);
    if (!TYPES.includes(rule.type))
        throw new TypeError(`XLSX data validation type is invalid: ${rule.type}`);
    if (rule.errorStyle !== undefined && !ERROR_STYLES.includes(rule.errorStyle)) {
        throw new TypeError(`XLSX data validation error style is invalid: ${rule.errorStyle}`);
    }
    if (rule.imeMode !== undefined && !IME_MODES.includes(rule.imeMode)) {
        throw new TypeError(`XLSX data validation IME mode is invalid: ${rule.imeMode}`);
    }
    if (rule.operator !== undefined && !OPERATORS.includes(rule.operator)) {
        throw new TypeError(`XLSX data validation operator is invalid: ${rule.operator}`);
    }
    if (!isList(rule.ranges) || rule.ranges.length < 1 || rule.ranges.length > MAX_SQREF_REFERENCES) {
        throw new RangeError(`XLSX data validation ranges must contain 1 to ${MAX_SQREF_REFERENCES} references`);
    }
    parseXlsxSequenceOfReferences(rule.ranges.join(' '));
    for (const field of ['allowBlank', 'showDropDown', 'showInputMessage', 'showErrorMessage'] as const) {
        if (rule[field] !== undefined && typeof rule[field] !== 'boolean') {
            throw new TypeError(`XLSX data validation ${field} must be boolean`);
        }
    }
    validateText(rule.errorTitle, 'error title', 32);
    validateText(rule.error, 'error message', 225);
    validateText(rule.promptTitle, 'prompt title', 32);
    validateText(rule.prompt, 'prompt message', 255);
    const formula1 = normalizedFormula(rule.formula1, 'formula1');
    const formula2 = normalizedFormula(rule.formula2, 'formula2');
    const listText = normalizedFormula(rule.listText, 'list');
    if (rule.source === 'base' && listText !== undefined && (rule.type !== 'list' || !listText.includes('"'))) {
        throw new Error('XLSX base x12ac:list requires quoted list items');
    }
    if (rule.type==='list' && listText?.includes('"') && !xlsxQuotedItems(listText))
        throw new Error('Invalid quoted XLSX validation list');
    validateFormulaArity(rule.type, rule.operator ?? 'between', formula1, formula2, listText);
    if (rule.referenceState)
        validateReferenceState(rule.referenceState);
}
function parseCollection(container: OoxmlXmlElement, source: XlsxDataValidationSource): XlsxDataValidationCollectionModel {
    const namespace = source === 'base' ? container.name.namespaceUri : XLSX_DATA_VALIDATION_X14_NAMESPACE;
    const children = childOoxmlElements(container, namespace, 'dataValidation');
    if (children.length < 1 || children.length > MAX_VALIDATIONS) {
        throw new RangeError(`XLSX ${source} dataValidations must contain 1 to ${MAX_VALIDATIONS} rules`);
    }
    const count = optionalUnsignedInteger(container, 'count');
    if (count !== undefined && count !== children.length) {
        throw new Error(`XLSX ${source} dataValidations count ${count} does not match ${children.length} rules`);
    }
    const xWindow = optionalUnsignedInteger(container, 'xWindow');
    const yWindow = optionalUnsignedInteger(container, 'yWindow');
    if ((xWindow ?? 0) > 65_535 || (yWindow ?? 0) > 65_535) {
        throw new Error(`XLSX ${source} data validation prompt window is outside 0:65535`);
    }
    return dataValidationCollection(source, booleanAttribute(container, 'disablePrompts', false),
        xWindow, yWindow, count, children.length);
}

// Keep the schema defaults separate from attribute presence. Missing count
// does not mean a legacy collection is empty, and editing a sibling should
// not materialise an omitted window coordinate.
export function dataValidationCollection(source: XlsxDataValidationSource, disablePrompts: boolean, xWindow: number | undefined, yWindow: number | undefined, count: number | undefined, actualCount: number) {
    return Object.freeze({
        source, disablePrompts, count: count ?? 0, actualCount,
        xWindow: xWindow ?? 0, yWindow: yWindow ?? 0,
        explicitXWindow: xWindow !== undefined, explicitYWindow: yWindow !== undefined,
    });
}
function parseValidationChildren(container: OoxmlXmlElement, source: XlsxDataValidationSource, stableSheetId: string, spreadsheetNamespace: string): XlsxDataValidationModel[] {
    const namespace = source === 'base' ? spreadsheetNamespace : XLSX_DATA_VALIDATION_X14_NAMESPACE;
    return childOoxmlElements(container, namespace, 'dataValidation').map((element, index) => {
        const type = enumAttribute(element, 'type', TYPES, 'none');
        const errorStyle = enumAttribute(element, 'errorStyle', ERROR_STYLES, 'stop');
        const imeMode = enumAttribute(element, 'imeMode', IME_MODES, 'noControl');
        const operator = enumAttribute(element, 'operator', OPERATORS, 'between');
        const formula1 = source === 'base'
            ? optionalSingleChildText(element, spreadsheetNamespace, 'formula1')
            : optionalX14Formula(element, 'formula1');
        const formula2 = source === 'base'
            ? optionalSingleChildText(element, spreadsheetNamespace, 'formula2')
            : optionalX14Formula(element, 'formula2');
        const rawList = optionalSingleChildText(element, XLSX_DATA_VALIDATION_LIST_NAMESPACE, 'list');
        const listText = rawList===undefined?undefined:decodeSpreadsheetText(rawList);
        const referenceState = source === 'x14' ? parseX14ReferenceState(element) : undefined;
        const ranges = source === 'base'
            ? parseSqref(getOoxmlAttribute(element, undefined, 'sqref'))
            : parseX14Sqref(element);
        const storedUid = getOoxmlAttribute(element, XLSX_DATA_VALIDATION_REVISION_NAMESPACE, 'uid');
        if (storedUid !== undefined && !isGuid(storedUid))
            throw new Error(`XLSX data validation UID is invalid: ${storedUid}`);
        const uid = storedUid?.toUpperCase()
            ?? importedXlsxObjectIdentity(`${stableSheetId}:data-validation:${source}:${index}:${ranges.join(' ')}`);
        const raw = {
            source,
            ranges,
            type,
            errorStyle,
            imeMode,
            operator,
            allowBlank: booleanAttribute(element, 'allowBlank', false),
            showDropDown: booleanAttribute(element, 'showDropDown', false),
            showInputMessage: booleanAttribute(element, 'showInputMessage', false),
            showErrorMessage: booleanAttribute(element, 'showErrorMessage', false),
            ...optionalField('errorTitle', getOoxmlAttribute(element, undefined, 'errorTitle')),
            ...optionalField('error', getOoxmlAttribute(element, undefined, 'error')),
            ...optionalField('promptTitle', getOoxmlAttribute(element, undefined, 'promptTitle')),
            ...optionalField('prompt', getOoxmlAttribute(element, undefined, 'prompt')),
            ...optionalField('formula1', formula1),
            ...optionalField('formula2', formula2),
            ...optionalField('listText', listText),
            ...optionalField('referenceState', referenceState),
        };
        validateXlsxDataValidationRule(raw);
        return Object.freeze({
            id: `${stableSheetId}:data-validation:${source}:${uid}`,
            source,
            index,
            ranges: Object.freeze(ranges),
            type,
            errorStyle,
            imeMode,
            operator,
            allowBlank: raw.allowBlank,
            showDropDown: raw.showDropDown,
            showInputMessage: raw.showInputMessage,
            showErrorMessage: raw.showErrorMessage,
            ...(raw.errorTitle !== undefined ? { errorTitle: raw.errorTitle } : {}),
            ...(raw.error !== undefined ? { error: raw.error } : {}),
            ...(raw.promptTitle !== undefined ? { promptTitle: raw.promptTitle } : {}),
            ...(raw.prompt !== undefined ? { prompt: raw.prompt } : {}),
            ...(formula1 !== undefined ? { formula1 } : {}),
            ...(formula2 !== undefined ? { formula2 } : {}),
            ...(listText !== undefined ? { listText } : {}),
            uid,
            ...(referenceState ? { referenceState } : {}),
        });
    });
}
function parseX14Sqref(element: OoxmlXmlElement): readonly string[] {
    const sqrefs = childOoxmlElements(element, XLSX_DATA_VALIDATION_XM_NAMESPACE, 'sqref');
    if (sqrefs.length !== 1)
        throw new Error('XLSX x14 data validation requires exactly one xm:sqref');
    return parseSqref(elementText(itemAt(sqrefs, 0)));
}
function parseX14ReferenceState(element: OoxmlXmlElement): XlsxDataValidationReferenceState {
    const sqref = childOoxmlElements(element, XLSX_DATA_VALIDATION_XM_NAMESPACE, 'sqref')[0];
    if (!sqref)
        throw new Error('XLSX x14 data validation sqref is missing');
    const state = Object.freeze({
        edited: booleanAttribute(sqref, 'edited', false),
        split: booleanAttribute(sqref, 'split', false),
        adjusted: booleanAttribute(sqref, 'adjusted', false),
        adjust: booleanAttribute(sqref, 'adjust', false),
    });
    validateReferenceState(state);
    return state;
}
function optionalX14Formula(element: OoxmlXmlElement, localName: 'formula1' | 'formula2'): string | undefined {
    const wrappers = childOoxmlElements(element, XLSX_DATA_VALIDATION_X14_NAMESPACE, localName);
    if (wrappers.length > 1)
        throw new Error(`Duplicate XLSX x14 data validation ${localName}`);
    if (!wrappers[0])
        return undefined;
    const formulas = childOoxmlElements(wrappers[0], XLSX_DATA_VALIDATION_XM_NAMESPACE, 'f');
    if (formulas.length !== 1)
        throw new Error(`XLSX x14 ${localName} requires exactly one xm:f`);
    return elementText(itemAt(formulas, 0));
}
function optionalSingleChildText(element: OoxmlXmlElement, namespaceUri: string, localName: string): string | undefined {
    const children = childOoxmlElements(element, namespaceUri, localName);
    if (children.length > 1)
        throw new Error(`Duplicate XLSX data validation ${localName}`);
    if (children[0] && namespaceUri === XLSX_DATA_VALIDATION_LIST_NAMESPACE && childOoxmlElements(children[0]).length)
        throw new Error('XLSX x12ac:list must contain only text');
    return children[0] ? elementText(children[0]) : undefined;
}
function parseSqref(raw: string | undefined): readonly string[] {
    if (raw === undefined || !raw.trim())
        throw new Error('XLSX data validation sqref is required');
    const ranges = parseXlsxSequenceOfReferences(raw);
    if (ranges.length > MAX_SQREF_REFERENCES) {
        throw new RangeError(`XLSX data validation sqref exceeds ${MAX_SQREF_REFERENCES} references`);
    }
    return ranges;
}
function validateFormulaArity(type: XlsxDataValidationType, operator: XlsxDataValidationOperator, formula1: string | undefined, formula2: string | undefined, listText: string | undefined): void {
    if (type === 'none') {
        if (formula1 !== undefined || formula2 !== undefined || listText !== undefined) {
            throw new Error('XLSX none data validation must not contain formulas or list text');
        }
        return;
    }
    if (type === 'list' || type === 'custom') {
        if (formula1 === undefined && listText === undefined) {
            throw new Error(`XLSX ${type} data validation requires formula1 or list text`);
        }
        if (formula1 !== undefined && listText !== undefined) {
            throw new Error(`XLSX ${type} data validation must use formula1 or list text, not both`);
        }
        if (formula2 !== undefined)
            throw new Error(`XLSX ${type} data validation must not contain formula2`);
        return;
    }
    if (formula1 === undefined)
        throw new Error(`XLSX ${type} data validation requires formula1`);
    const between = operator === 'between' || operator === 'notBetween';
    if (between && formula2 === undefined)
        throw new Error(`XLSX ${operator} data validation requires formula2`);
    if (!between && formula2 !== undefined)
        throw new Error(`XLSX ${operator} data validation must not contain formula2`);
    if (listText !== undefined)
        throw new Error(`XLSX ${type} data validation must not contain list text`);
}
function normalizedFormula(value: string | null | undefined, label: string): string | undefined {
    if (value === null || value === undefined)
        return undefined;
    if (typeof value !== 'string' || !value.trim())
        throw new TypeError(`XLSX data validation ${label} must not be empty`);
    if (/^[=]/u.test(value) || /[\u0000-\u001F\u007F]/u.test(value)) {
        throw new TypeError(`XLSX data validation ${label} is invalid`);
    }
    if (/[{}]/u.test(stripQuotedFormulaText(value)) || /\[[^\]]*\]/u.test(stripQuotedFormulaText(value))) {
        throw new TypeError(`XLSX data validation ${label} uses an unsupported array or structured reference`);
    }
    return value;
}
function stripQuotedFormulaText(value: string): string {
    let output = '';
    let quoted = false;
    for (let index = 0; index < value.length; index += 1) {
        const character = value[index];
        if (character === '"') {
            if (quoted && value[index + 1] === '"')
                index += 1;
            else
                quoted = !quoted;
            continue;
        }
        if (!quoted)
            output += character;
    }
    return output;
}
function validateText(value: string | null | undefined, label: string, maximum: number): void {
    if (value === null || value === undefined)
        return;
    if (typeof value !== 'string' || value.length > maximum
        || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(value)) {
        throw new TypeError(`XLSX data validation ${label} must contain at most ${maximum} valid XML characters`);
    }
}
function validateReferenceState(state: Partial<XlsxDataValidationReferenceState>): void {
    for (const field of ['edited', 'split', 'adjusted', 'adjust'] as const) {
        if (state[field] !== undefined && typeof state[field] !== 'boolean') {
            throw new TypeError(`XLSX data validation reference state ${field} must be boolean`);
        }
    }
    if (state.adjusted === true && state.adjust !== true) {
        throw new Error('XLSX data validation adjusted sqref requires adjust=true');
    }
}
function enumAttribute<Value extends string>(element: OoxmlXmlElement, name: string, values: readonly Value[], fallback: Value): Value {
    const raw = getOoxmlAttribute(element, undefined, name) ?? fallback;
    const match = values.find(value => value === raw);
    if (match === undefined)
        throw new Error(`XLSX data validation ${name} is invalid: ${raw}`);
    return match;
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true' || raw === 'on')
        return true;
    if (raw === '0' || raw === 'false' || raw === 'off')
        return false;
    throw new Error(`XLSX data validation ${name} boolean is invalid: ${raw}`);
}
function optionalUnsignedInteger(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw) || !Number.isSafeInteger(Number(raw))) {
        throw new Error(`XLSX data validation ${name} is invalid: ${raw}`);
    }
    return Number(raw);
}
function isGuid(value: string): boolean {
    return /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/iu.test(value);
}
function elementText(element: OoxmlXmlElement): string {
    return element.children.map((node) => {
        if (node.kind === 'text' || node.kind === 'cdata')
            return node.value;
        return node.kind === 'element' ? elementText(node) : '';
    }).join('');
}
