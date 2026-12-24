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
import type { Threshold, Visual, VisualColor } from './linkedDataBars.js';
import type {
  XlsxConditionalFormattingModel, XlsxConditionalFormattingOperator, XlsxConditionalFormattingRuleModel,
  XlsxConditionalFormattingTimePeriod, XlsxConditionalFormattingType,
  XlsxConditionalFormattingVisualRuleKind, XlsxWorksheetConditionalFormattingModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement, OoxmlXmlParent } from '@mokrew/document/opc/ooxml/index';
import { parseXlsxStyleColor } from './styleColor.js';
import { importedXlsxObjectIdentity, readXlsxConditionalRuleIdentity } from './objectIdentity.js';
import { childOoxmlElements, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxSequenceOfReferences } from './cellReference.js';
import { linkedDataBars, dataBarBinding, effectiveDataBar } from './linkedDataBars.js';
const TYPES: readonly XlsxConditionalFormattingType[] = [
    'expression', 'cellIs', 'colorScale', 'dataBar', 'iconSet', 'top10', 'uniqueValues',
    'duplicateValues', 'containsText', 'notContainsText', 'beginsWith', 'endsWith',
    'containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors',
    'timePeriod', 'aboveAverage',
];
const OPERATORS: readonly XlsxConditionalFormattingOperator[] = [
    'lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan',
    'between', 'notBetween', 'containsText', 'notContains', 'beginsWith', 'endsWith',
];
const TIME_PERIODS: readonly XlsxConditionalFormattingTimePeriod[] = [
    'today', 'yesterday', 'tomorrow', 'last7Days', 'thisMonth', 'lastMonth', 'nextMonth',
    'thisWeek', 'lastWeek', 'nextWeek',
];
const VISUAL_TYPES: readonly XlsxConditionalFormattingVisualRuleKind[] = ['colorScale', 'dataBar', 'iconSet'];
const THRESHOLD_TYPES = ['num', 'percent', 'max', 'min', 'formula', 'percentile'];
const ICON_SETS = [
    '3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs',
    '3Symbols', '3Symbols2', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating',
    '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters',
];
const TEXT_TYPES: ReadonlySet<XlsxConditionalFormattingType> = new Set([
    'containsText', 'notContainsText', 'beginsWith', 'endsWith',
]);
const UINT32_MAX = 4_294_967_295;
export function parseXlsxWorksheetConditionalFormatting(root: OoxmlXmlElement, stableSheetId: string, spreadsheetNamespace: string): XlsxWorksheetConditionalFormattingModel {
    const formattings: XlsxConditionalFormattingModel[] = [];
    const rules: XlsxConditionalFormattingRuleModel[] = [];
    const priorities = new Set<number>();
    const reserved = new Set<number>();
    const dataBars = linkedDataBars(root, reserved);
    for (const [formattingIndex, element] of childOoxmlElements(root, spreadsheetNamespace, 'conditionalFormatting').entries()) {
        const formattingId = `${stableSheetId}:conditional-formatting:${formattingIndex}`;
        const ranges = parseSqref(getOoxmlAttribute(element, undefined, 'sqref'));
        const pivot = booleanAttribute(element, 'pivot', false);
        const children = childOoxmlElements(element);
        const ruleElements = childOoxmlElements(element, spreadsheetNamespace, 'cfRule');
        const extensionLists = childOoxmlElements(element, spreadsheetNamespace, 'extLst');
        if (ruleElements.length < 1)
            throw new Error('XLSX conditional formatting requires at least one cfRule');
        if (extensionLists.length > 1 || children.some((child) => child.name.namespaceUri !== spreadsheetNamespace
            || (child.name.localName !== 'cfRule' && child.name.localName !== 'extLst'))) {
            throw new Error('XLSX conditional formatting contains an unsupported child');
        }
        if (extensionLists[0] && children.indexOf(extensionLists[0]) < children.indexOf(itemAt(ruleElements,ruleElements.length-1))) {
            throw new Error('XLSX conditional formatting extLst must follow every cfRule');
        }
        const formattingRuleIds: string[] = [];
        for (const [ruleIndex, ruleElement] of ruleElements.entries()) {
            const rule = parseRule(ruleElement, {
                stableSheetId, formattingId, formattingIndex, ruleIndex, ranges, pivot, spreadsheetNamespace,
            });
            if (priorities.has(rule.priority)) {
                throw new Error(`Duplicate XLSX conditional formatting priority: ${rule.priority}`);
            }
            priorities.add(rule.priority);
            const linked = rule.visual?.kind === 'dataBar' && dataBarBinding(ruleElement, dataBars);
            rules.push(linked && rule.visual ? Object.freeze({ ...rule, linkedDataBarId: linked.id,
                visual: effectiveDataBar(linked, rule.visual) }) : rule);
            formattingRuleIds.push(rule.id);
        }
        formattings.push(Object.freeze({
            id: formattingId,
            index: formattingIndex,
            ranges: Object.freeze([...ranges]),
            pivot,
            ruleIds: Object.freeze(formattingRuleIds),
        }));
    }
    return Object.freeze({
        formattings: Object.freeze(formattings),
        reservedPriorities: Object.freeze([...reserved]),
        rules: Object.freeze(rules.sort((left, right) => left.priority - right.priority)),
    });
}
// Older SpreadsheetML schemas allowed cfRule without a type. Keep the rule
// addressable for repair, but never infer a type from its rank or payload.
export function missingConditionalType(rule: XlsxConditionalFormattingRuleModel, sheet: {id:string;partPath?:string}) {
    return {
        code: 'XLSX_CF_RULE_TYPE_MISSING', sheetId: sheet.id, partPath: sheet.partPath,
        sourceNodeId: rule.id, priority: rule.priority, ranges: rule.ranges,
        message: `XLSX ${sheet.partPath ?? sheet.id} conditionalFormatting[${rule.formattingIndex + 1}]/cfRule[${rule.index + 1}]/@type is missing (priority ${rule.priority}, ${rule.ranges.join(' ')})`,
    };
}

export function validateXlsxConditionalFormattingRule(rule: {
  readonly ranges: readonly string[];
  readonly type: XlsxConditionalFormattingType;
  readonly priority: number;
  readonly dxfId?: number | null;
  readonly stopIfTrue?: boolean;
  readonly aboveAverage?: boolean;
  readonly percent?: boolean;
  readonly bottom?: boolean;
  readonly operator?: XlsxConditionalFormattingOperator | null;
  readonly text?: string | null;
  readonly timePeriod?: XlsxConditionalFormattingTimePeriod | null;
  readonly rank?: number | null;
  readonly stdDev?: number | null;
  readonly equalAverage?: boolean;
  readonly formulas?: readonly string[]; visual?:Visual }, retainedFormulas: readonly string[] | undefined = undefined): void {
    parseSqrefFromArray(rule.ranges);
    if (!TYPES.includes(rule.type))
        throw new TypeError(`XLSX conditional formatting type is invalid: ${rule.type}`);
    validatePositivePriority(rule.priority);
    optionalUint32(rule.dxfId, 'dxfId');
    optionalUint32(rule.rank, 'rank');
    if (rule.stdDev !== undefined && rule.stdDev !== null
        && (!Number.isSafeInteger(rule.stdDev) || rule.stdDev < 0 || rule.stdDev > 2_147_483_647)) {
        throw new RangeError('XLSX conditional formatting stdDev must be a non-negative 32-bit integer');
    }
    for (const field of ['stopIfTrue', 'aboveAverage', 'percent', 'bottom', 'equalAverage'] as const) {
        if (rule[field] !== undefined && typeof rule[field] !== 'boolean') {
            throw new TypeError(`XLSX conditional formatting ${field} must be boolean`);
        }
    }
    if (rule.operator !== undefined && rule.operator !== null && !OPERATORS.includes(rule.operator)) {
        throw new TypeError(`XLSX conditional formatting operator is invalid: ${rule.operator}`);
    }
    if (rule.timePeriod !== undefined && rule.timePeriod !== null && !TIME_PERIODS.includes(rule.timePeriod)) {
        throw new TypeError(`XLSX conditional formatting time period is invalid: ${rule.timePeriod}`);
    }
    validateOptionalText(rule.text, 'text');
    const formulas = [...(rule.formulas ?? [])];
    if (formulas.length > 3)
        throw new RangeError('XLSX conditional formatting permits at most three formulas');
    formulas.forEach((formula, index) => validateFormula(formula, index));
    validateRuleSemantics(rule.type, rule.operator ?? undefined, rule.text ?? undefined, rule.timePeriod ?? undefined, formulas);
    // Some imported visual rules retain helper formulas. They are not
    // thresholds and must not be authored as executable predicates.
    if (VISUAL_TYPES.some(t=>t===rule.type) && formulas.length &&
        (retainedFormulas?.length !== formulas.length || formulas.some((value, i) => value !== retainedFormulas[i]))) {
        throw new Error(`XLSX ${rule.type} conditional formatting must use its visual payload instead of formulas`);
    }
    validateVisualPayload(rule.type, rule.visual);
}
function parseRule(element: OoxmlXmlElement, context: {
    readonly formattingId: string;
    readonly formattingIndex: number;
    readonly ruleIndex: number;
    readonly ranges: readonly string[];
    readonly pivot: boolean;
    readonly spreadsheetNamespace: string; stableSheetId?:string }): XlsxConditionalFormattingRuleModel {
    const type = optionalEnumAttribute(element, 'type', TYPES);
    const priority = requiredIntegerAttribute(element, 'priority');
    validatePositivePriority(priority);
    const dxfId = optionalUnsignedIntegerAttribute(element, 'dxfId');
    const rank = optionalUnsignedIntegerAttribute(element, 'rank');
    const stdDev = optionalIntegerAttribute(element, 'stdDev');
    const operator = optionalEnumAttribute(element, 'operator', OPERATORS);
    const timePeriod = optionalEnumAttribute(element, 'timePeriod', TIME_PERIODS);
    const text = getOoxmlAttribute(element, undefined, 'text');
    const formulas = childOoxmlElements(element, context.spreadsheetNamespace, 'formula')
        .map((formula, index) => {
        const value = elementText(formula);
        validateFormula(value, index);
        return value;
    });
    if (formulas.length > 3)
        throw new RangeError('XLSX conditional formatting permits at most three formulas');
    const visualChildren = VISUAL_TYPES.flatMap((kind) => childOoxmlElements(element, context.spreadsheetNamespace, kind).map((child) => ({ kind, child })));
    if (visualChildren.length > 1)
        throw new Error('XLSX conditional formatting rule has multiple visual payloads');
    const extensionLists = childOoxmlElements(element, context.spreadsheetNamespace, 'extLst');
    if (extensionLists.length > 1)
        throw new Error('XLSX conditional formatting rule has duplicate extLst');
    const allowed = new Set(['formula', 'colorScale', 'dataBar', 'iconSet', 'extLst']);
    if (childOoxmlElements(element).some((child) => child.name.namespaceUri !== context.spreadsheetNamespace || !allowed.has(child.name.localName))) {
        throw new Error('XLSX conditional formatting rule contains an unsupported child');
    }
    // CT_CfRule permits zero to three formula children before the
    // visual payload. Preserve those children for round-trips and shifts.
    if (visualChildren.length && formulas.length &&
        childOoxmlElements(element)[formulas.length] !== itemAt(visualChildren, 0).child)
        throw new Error('XLSX conditional formatting formulas must precede the visual payload');
    const visualRuleKind = visualChildren[0]?.kind;
    const visual = visualChildren[0]
        ? parseVisualPayload(visualChildren[0].kind, visualChildren[0].child, context.spreadsheetNamespace)
        : undefined;
    if (type && VISUAL_TYPES.some(t=>t===type)) {
        if (visualRuleKind !== type)
            throw new Error(`XLSX conditional formatting ${type} rule has a mismatched visual payload`);
    }
    else if (type !== undefined && visualRuleKind !== undefined) {
        throw new Error('XLSX non-visual conditional formatting rule has a visual payload');
    }
    if (type)
        validateRuleSemantics(type, operator, text, timePeriod, formulas);
    optionalUint32(dxfId, 'dxfId');
    if (stdDev !== undefined && (stdDev < 0 || stdDev > 2_147_483_647)) {
        throw new RangeError('XLSX conditional formatting stdDev must be a non-negative 32-bit integer');
    }
    const uid = readXlsxConditionalRuleIdentity(element) ?? importedXlsxObjectIdentity(
        `${context.formattingId}:rule:${context.ruleIndex}:${context.ranges.join(' ')}`);
    const id = `${context.stableSheetId}:conditional-formatting:rule:${uid}`;
    return Object.freeze({
        id,
        uid,
        formattingId: context.formattingId,
        formattingIndex: context.formattingIndex,
        index: context.ruleIndex,
        ranges: Object.freeze([...context.ranges]),
        pivot: context.pivot,
        ...(type !== undefined ? { type } : {}),
        priority,
        ...(dxfId !== undefined ? { dxfId } : {}),
        stopIfTrue: booleanAttribute(element, 'stopIfTrue', false),
        aboveAverage: booleanAttribute(element, 'aboveAverage', true),
        percent: booleanAttribute(element, 'percent', false),
        bottom: booleanAttribute(element, 'bottom', false),
        ...(operator !== undefined ? { operator } : {}),
        ...(text !== undefined ? { text } : {}),
        ...(timePeriod !== undefined ? { timePeriod } : {}),
        ...(rank !== undefined ? { rank } : {}),
        ...(stdDev !== undefined ? { stdDev } : {}),
        equalAverage: booleanAttribute(element, 'equalAverage', false),
        formulas: Object.freeze(formulas),
        ...(visualRuleKind !== undefined ? { visualRuleKind } : {}),
        ...(visual !== undefined ? { visual } : {}),
    });
}

function parseVisualPayload(kind: XlsxConditionalFormattingVisualRuleKind, element: OoxmlXmlElement, namespaceUri: string) {
    if (kind === 'colorScale') {
        const thresholds = childOoxmlElements(element, namespaceUri, 'cfvo').map(parseThreshold);
        const colors = childOoxmlElements(element, namespaceUri, 'color').map(parseVisualColor);
        assertOnlyChildren(element, namespaceUri, new Set(['cfvo', 'color']), 'colorScale');
        const visual = { kind, thresholds, colors };
        validateVisualPayload(kind, visual);
        return Object.freeze({ kind, thresholds: Object.freeze(thresholds), colors: Object.freeze(colors) });
    }
    if (kind === 'dataBar') {
        const thresholds = childOoxmlElements(element, namespaceUri, 'cfvo').map(parseThreshold);
        const colors = childOoxmlElements(element, namespaceUri, 'color').map(parseVisualColor);
        assertOnlyChildren(element, namespaceUri, new Set(['cfvo', 'color']), 'dataBar');
        const visual = {
            kind,
            minLength: unsignedIntegerAttribute(element, 'minLength', 0, 100, 10),
            maxLength: unsignedIntegerAttribute(element, 'maxLength', 0, 100, 90),
            showValue: booleanAttribute(element, 'showValue', true),
            thresholds,
            ...optionalField('color', colors[0]),
        };
        validateVisualPayload(kind, visual);
        return Object.freeze({ ...visual, thresholds: Object.freeze(thresholds) });
    }
    const thresholds = childOoxmlElements(element, namespaceUri, 'cfvo').map(parseThreshold);
    assertOnlyChildren(element, namespaceUri, new Set(['cfvo']), 'iconSet');
    const visual = {
        kind,
        iconSet: enumAttribute(element, 'iconSet', ICON_SETS, '3TrafficLights1'),
        showValue: booleanAttribute(element, 'showValue', true),
        percent: booleanAttribute(element, 'percent', true),
        reverse: booleanAttribute(element, 'reverse', false),
        thresholds,
    };
    validateVisualPayload(kind, visual);
    return Object.freeze({ ...visual, thresholds: Object.freeze(thresholds) });
}

function parseThreshold(element: OoxmlXmlElement) {
    const type = enumAttribute(element, 'type', THRESHOLD_TYPES);
    const value = getOoxmlAttribute(element, undefined, 'val');
    const gteRaw = getOoxmlAttribute(element, undefined, 'gte');
    return Object.freeze({
        type,
        ...(value !== undefined ? { value } : {}),
        ...(gteRaw !== undefined ? { greaterThanOrEqual: booleanAttribute(element, 'gte', true) } : {}),
    });
}

function parseVisualColor(element: OoxmlXmlElement) {
    return parseXlsxStyleColor(element, 'conditional formatting color');
}

function validateVisualPayload(type: XlsxConditionalFormattingType, visual: Visual|undefined) {
    const visualType = VISUAL_TYPES.some(t=>t===type);
    if (!visualType) {
        if (visual !== undefined)
            throw new Error(`XLSX ${type} conditional formatting cannot contain a visual payload`);
        return;
    }
    if (!visual || visual.kind !== type)
        throw new Error(`XLSX ${type} conditional formatting requires a matching visual payload`);
    if (!isList(visual.thresholds))
        throw new TypeError(`XLSX ${type} conditional formatting thresholds must be an array`);
    const expected = type === 'colorScale' ? [2, 3] : type === 'dataBar' ? [2] : [2, 3, 4, 5];
    if (!expected.includes(visual.thresholds.length))
        throw new RangeError(`XLSX ${type} conditional formatting threshold count is invalid`);
    visual.thresholds.forEach((threshold, index: number) => validateThreshold(threshold, index));
    if (type === 'colorScale') {
        if (!isList(visual.colors) || visual.colors.length !== visual.thresholds.length)
            throw new RangeError('XLSX colorScale colors must match its threshold count');
        visual.colors.forEach((color, index: number) => validateVisualColor(color, `colorScale color ${index}`));
    }
    else if (type === 'dataBar') {
        validateIntegerRange(visual.minLength ?? 10, 0, 100, 'dataBar minLength');
        validateIntegerRange(visual.maxLength ?? 90, 0, 100, 'dataBar maxLength');
        if ((visual.minLength ?? 10) > (visual.maxLength ?? 90))
            throw new RangeError('XLSX dataBar minLength cannot exceed maxLength');
        validateOptionalBoolean(visual.showValue, 'dataBar showValue');
        validateOptionalBoolean(visual.gradient, 'dataBar gradient');
        validateVisualColor(visual.color, 'dataBar color');
    }
    else {
        if (!ICON_SETS.includes(visual.iconSet ?? '3TrafficLights1'))
            throw new TypeError(`XLSX iconSet value is invalid: ${visual.iconSet}`);
        validateOptionalBoolean(visual.showValue, 'iconSet showValue');
        validateOptionalBoolean(visual.percent, 'iconSet percent');
        validateOptionalBoolean(visual.reverse, 'iconSet reverse');
    }
}

function validateThreshold(threshold: Threshold, index: number) {
    if (!threshold || typeof threshold !== 'object' || !THRESHOLD_TYPES.includes(threshold.type))
        throw new TypeError(`XLSX conditional formatting threshold ${index} is invalid`);
    if (!['min', 'max'].includes(threshold.type) && (typeof threshold.value !== 'string' || threshold.value.length === 0))
        throw new TypeError(`XLSX conditional formatting threshold ${index} value is required`);
    validateOptionalBoolean(threshold.greaterThanOrEqual, `threshold ${index} greaterThanOrEqual`);
}

function validateVisualColor(color: VisualColor | undefined, label: string) {
    if (!color || typeof color !== 'object')
        throw new TypeError(`XLSX ${label} is required`);
    if (color.kind === 'rgb') {
        if (!/^[0-9A-Fa-f]{8}$/u.test(color.rgb ?? ''))
            throw new TypeError(`XLSX ${label} ARGB value is invalid`);
    }
    else if (color.kind === 'theme' || color.kind === 'indexed') {
        validateIntegerRange(color.index, 0, 0xFFFF_FFFF, `${label} index`);
    }
    else if (color.kind !== 'auto')
        throw new TypeError(`XLSX ${label} kind is invalid`);
    if (color.tint !== undefined && (!Number.isFinite(color.tint) || color.tint < -1 || color.tint > 1))
        throw new RangeError(`XLSX ${label} tint is outside -1:1`);
}

function assertOnlyChildren(element: OoxmlXmlParent, namespaceUri: string, allowed: Set<string>, label: string) {
    if (childOoxmlElements(element).some((child) => child.name.namespaceUri !== namespaceUri || !allowed.has(child.name.localName)))
        throw new Error(`XLSX conditional formatting ${label} contains an unsupported child`);
}

function enumAttribute<Value extends string>(element: OoxmlXmlElement, name: string, values: readonly Value[], fallback?: Value): Value {
    const value = getOoxmlAttribute(element, undefined, name) ?? fallback;
    const match=values.find(v=>v===value);
    if (match===undefined)
        throw new Error(`XLSX conditional formatting ${name} is invalid: ${value ?? '<missing>'}`);
    return match;
}

function unsignedIntegerAttribute(element: OoxmlXmlElement, name: string, minimum: number, maximum: number, fallback: number) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined && fallback !== undefined)
        return fallback;
    if (!/^\d+$/u.test(raw ?? ''))
        throw new Error(`XLSX conditional formatting ${name} must be an unsigned integer`);
    const value = Number(raw);
    validateIntegerRange(value, minimum, maximum, name);
    return value;
}

function validateIntegerRange(value: number, minimum: number, maximum: number, label: string) {
    if (!Number.isSafeInteger(value) || value < minimum || value > maximum)
        throw new RangeError(`XLSX conditional formatting ${label} is outside ${minimum}:${maximum}`);
}

function validateOptionalBoolean(value: boolean | undefined, label: string) {
    if (value !== undefined && typeof value !== 'boolean')
        throw new TypeError(`XLSX conditional formatting ${label} must be boolean`);
}
function validateRuleSemantics(type: XlsxConditionalFormattingType, operator: XlsxConditionalFormattingOperator | undefined, text: string | undefined, timePeriod: XlsxConditionalFormattingTimePeriod | undefined, formulas: readonly string[]): void {
    if (type === 'expression' && formulas.length !== 1) {
        throw new Error('XLSX expression conditional formatting requires exactly one formula');
    }
    if (type === 'cellIs') {
        if (!operator)
            throw new Error('XLSX cellIs conditional formatting requires an operator');
        const expected = operator === 'between' || operator === 'notBetween' ? 2 : 1;
        if (formulas.length !== expected) {
            throw new Error(`XLSX ${operator} conditional formatting requires ${expected} formula${expected === 1 ? '' : 's'}`);
        }
    }
    if (TEXT_TYPES.has(type) && (text === undefined || !text.length)) {
        throw new Error(`XLSX ${type} conditional formatting requires text`);
    }
    if (type === 'timePeriod' && timePeriod === undefined) {
        throw new Error('XLSX timePeriod conditional formatting requires a time period');
    }
}
function parseSqref(raw: string | undefined): readonly string[] {
    if (raw === undefined || !raw.trim())
        throw new Error('XLSX conditional formatting sqref is required');
    return parseXlsxSequenceOfReferences(raw);
}
function parseSqrefFromArray(ranges: readonly string[]): void {
    if (!isList(ranges) || ranges.length < 1) {
        throw new Error('XLSX conditional formatting ranges must not be empty');
    }
    parseXlsxSequenceOfReferences(ranges.join(' '));
}
function validatePositivePriority(value: number): void {
    if (!Number.isSafeInteger(value) || value < 1 || value > 2_147_483_647) {
        throw new RangeError('XLSX conditional formatting priority must be a positive 32-bit integer');
    }
}
function optionalUint32(value: number | null | undefined, label: string): void {
    if (value === undefined || value === null)
        return;
    if (!Number.isSafeInteger(value) || value < 0 || value > UINT32_MAX) {
        throw new RangeError(`XLSX conditional formatting ${label} is outside its unsigned integer range`);
    }
}
function validateOptionalText(value: string | null | undefined, label: string): void {
    if (value === undefined || value === null)
        return;
    if (typeof value !== 'string' || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(value)) {
        throw new TypeError(`XLSX conditional formatting ${label} is invalid`);
    }
}
function validateFormula(value: string, index: number): void {
    if (typeof value !== 'string' || !value.length || /^[=]/u.test(value)
        || /[\u0000-\u001F\u007F]/u.test(value)) {
        throw new TypeError(`XLSX conditional formatting formula ${index + 1} is invalid`);
    }
}
function optionalEnumAttribute<Value extends string>(element: OoxmlXmlElement, name: string, values: readonly Value[]): Value | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    const match=values.find(v=>v===raw);
    if (match===undefined)
        throw new Error(`XLSX conditional formatting ${name} is invalid: ${raw}`);
    return match;
}
function requiredIntegerAttribute(element: OoxmlXmlElement, name: string): number {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined || !/^-?\d+$/u.test(raw) || !Number.isSafeInteger(Number(raw))) {
        throw new Error(`XLSX conditional formatting ${name} is required and must be an integer`);
    }
    return Number(raw);
}
function optionalIntegerAttribute(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^-?\d+$/u.test(raw) || !Number.isSafeInteger(Number(raw))) {
        throw new Error(`XLSX conditional formatting ${name} must be an integer`);
    }
    return Number(raw);
}
function optionalUnsignedIntegerAttribute(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw) || !Number.isSafeInteger(Number(raw)) || Number(raw) > UINT32_MAX) {
        throw new Error(`XLSX conditional formatting ${name} must be an unsigned integer`);
    }
    return Number(raw);
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true' || raw === 'on')
        return true;
    if (raw === '0' || raw === 'false' || raw === 'off')
        return false;
    throw new Error(`XLSX conditional formatting ${name} boolean is invalid: ${raw}`);
}
function elementText(element: OoxmlXmlElement): string {
    return element.children.map((node) => {
        if (node.kind === 'text' || node.kind === 'cdata')
            return node.value;
        return node.kind === 'element' ? elementText(node) : '';
    }).join('');
}
