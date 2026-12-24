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
import { isList } from './array.js';
import type {
  XlsxSparklineAxisType, XlsxSparklineColor, XlsxSparklineColorRole, XlsxSparklineEmptyCells,
  XlsxSparklineGroupModel, XlsxSparklineModel, XlsxSparklineReferenceState, XlsxSparklineType,
  XlsxWorksheetSparklinesModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { parseXlsxFormula } from '@mokrew/document/xlsx/formula-language';
import { importedXlsxObjectIdentity } from './objectIdentity.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference, parseXlsxSequenceOfReferences } from './cellReference.js';
import { XLSX_DATA_VALIDATION_X14_NAMESPACE as XLSX_SPARKLINE_NAMESPACE, XLSX_DATA_VALIDATION_XM_NAMESPACE as XLSX_SPARKLINE_FORMULA_NAMESPACE, } from './dataValidation.js';
export { XLSX_SPARKLINE_NAMESPACE, XLSX_SPARKLINE_FORMULA_NAMESPACE };
export const XLSX_SPARKLINE_REVISION_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2';
export const XLSX_SPARKLINE_EXTENSION_URI = '{05C60535-1F16-4FD2-B633-F4F36F0B64E0}';
const TYPES: readonly XlsxSparklineType[] = ['line', 'column', 'stacked'];
const EMPTY_CELL_MODES: readonly XlsxSparklineEmptyCells[] = ['span', 'gap', 'zero'];
const AXIS_TYPES: readonly XlsxSparklineAxisType[] = ['individual', 'group', 'custom'];
const COLOR_ELEMENTS: Readonly<Record<string, XlsxSparklineColorRole>> = Object.freeze({
    colorSeries: 'series', colorNegative: 'negative', colorAxis: 'axis', colorMarkers: 'markers',
    colorFirst: 'first', colorLast: 'last', colorHigh: 'high', colorLow: 'low',
});
export function parseXlsxWorksheetSparklines(root: OoxmlXmlElement, stableSheetId: string, spreadsheetNamespace: string): XlsxWorksheetSparklinesModel {
    const extensionList = firstOoxmlElement(root, spreadsheetNamespace, 'extLst');
    const extensions = extensionList
        ? childOoxmlElements(extensionList, spreadsheetNamespace, 'ext').filter((extension) => getOoxmlAttribute(extension, undefined, 'uri')?.toUpperCase() === XLSX_SPARKLINE_EXTENSION_URI)
        : [];
    if (extensions.length > 1)
        throw new Error('Duplicate XLSX sparklineGroups extension');
    if (!extensions[0])
        return Object.freeze({ groups: Object.freeze([]), sparklines: Object.freeze([]) });
    const containers = childOoxmlElements(extensions[0], XLSX_SPARKLINE_NAMESPACE, 'sparklineGroups');
    if (containers.length !== 1 || childOoxmlElements(extensions[0]).length !== 1) {
        throw new Error('XLSX sparkline extension requires exactly one x14:sparklineGroups child');
    }
    const groupElements = childOoxmlElements(itemAt(containers, 0), XLSX_SPARKLINE_NAMESPACE, 'sparklineGroup');
    if (groupElements.length < 1 || childOoxmlElements(itemAt(containers, 0)).length !== groupElements.length) {
        throw new Error('XLSX sparklineGroups requires one or more sparklineGroup children');
    }
    const groups: XlsxSparklineGroupModel[] = [];
    const sparklines: XlsxSparklineModel[] = [];
    const targets = new Set<string>();
    const uids = new Set<string>();
    let uidCount = 0;
    for (const [groupIndex, element] of groupElements.entries()) {
        const uid = getOoxmlAttribute(element, XLSX_SPARKLINE_REVISION_NAMESPACE, 'uid');
        if (uid !== undefined) {
            if (!isGuid(uid))
                throw new Error(`XLSX sparkline group UID is invalid: ${uid}`);
            if (uids.has(uid.toUpperCase()))
                throw new Error(`Duplicate XLSX sparkline group UID: ${uid}`);
            uids.add(uid.toUpperCase());
            uidCount += 1;
        }
        const identity = uid?.toUpperCase() ?? importedXlsxObjectIdentity(`${stableSheetId}:sparkline-group:${groupIndex}`);
        const groupId = `${stableSheetId}:sparkline-group:${identity}`;
        const type = enumAttribute(element, 'type', TYPES, 'line');
        const displayEmptyCellsAs = enumAttribute(element, 'displayEmptyCellsAs', EMPTY_CELL_MODES, 'zero');
        const minAxisType = enumAttribute(element, 'minAxisType', AXIS_TYPES, 'individual');
        const maxAxisType = enumAttribute(element, 'maxAxisType', AXIS_TYPES, 'individual');
        const manualMin = optionalFiniteNumberAttribute(element, 'manualMin');
        const manualMax = optionalFiniteNumberAttribute(element, 'manualMax');
        const lineWeight = optionalFiniteNumberAttribute(element, 'lineWeight') ?? 0.75;
        validateAxes({ minAxisType, maxAxisType, manualMin, manualMax, lineWeight });
        const colors: Partial<Record<XlsxSparklineColorRole, XlsxSparklineColor>> = {};
        for (const [localName, role] of Object.entries(COLOR_ELEMENTS)) {
            const candidates = childOoxmlElements(element, XLSX_SPARKLINE_NAMESPACE, localName);
            if (candidates.length > 1)
                throw new Error(`Duplicate XLSX sparkline ${localName} color`);
            if (candidates[0])
                colors[role] = parseColor(candidates[0]);
        }
        const dateFormulas = childOoxmlElements(element, XLSX_SPARKLINE_FORMULA_NAMESPACE, 'f');
        if (dateFormulas.length > 1)
            throw new Error('XLSX sparkline group has duplicate date-axis formulas');
        const dateAxisFormula = dateFormulas[0] ? elementText(dateFormulas[0]) : undefined;
        if (dateAxisFormula !== undefined)
            validateFormula(dateAxisFormula, 'date-axis');
        const sparklineContainers = childOoxmlElements(element, XLSX_SPARKLINE_NAMESPACE, 'sparklines');
        if (sparklineContainers.length !== 1)
            throw new Error('XLSX sparkline group requires exactly one sparklines child');
        const sparklineElements = childOoxmlElements(itemAt(sparklineContainers, 0), XLSX_SPARKLINE_NAMESPACE, 'sparkline');
        if (sparklineElements.length < 1 || childOoxmlElements(itemAt(sparklineContainers, 0)).length !== sparklineElements.length) {
            throw new Error('XLSX sparklines requires one or more sparkline children');
        }
        const sparklineIds: string[] = [];
        for (const [index, sparklineElement] of sparklineElements.entries()) {
            const formulas = childOoxmlElements(sparklineElement, XLSX_SPARKLINE_FORMULA_NAMESPACE, 'f');
            const sqrefs = childOoxmlElements(sparklineElement, XLSX_SPARKLINE_FORMULA_NAMESPACE, 'sqref');
            if (formulas.length > 1 || sqrefs.length !== 1 || childOoxmlElements(sparklineElement).length !== formulas.length + 1) {
                throw new Error('XLSX sparkline requires at most one xm:f and exactly one xm:sqref');
            }
            const dataFormula = formulas[0] ? elementText(formulas[0]) : undefined;
            if (dataFormula !== undefined)
                validateFormula(dataFormula, 'data');
            const targetCell = parseSingleCellTarget(elementText(itemAt(sqrefs, 0)));
            if (targets.has(targetCell))
                throw new Error(`Duplicate XLSX sparkline target cell: ${targetCell}`);
            targets.add(targetCell);
            const referenceState = parseReferenceState(itemAt(sqrefs, 0));
            const id = `${groupId}:sparkline:${index}`;
            sparklineIds.push(id);
            sparklines.push(Object.freeze({
                id, groupId, groupIndex, index,
                ...(dataFormula !== undefined ? { dataFormula } : {}),
                targetCell,
                referenceState,
            }));
        }
        groups.push(Object.freeze({
            id: groupId,
            index: groupIndex,
            uid: identity,
            type,
            ...(manualMax !== undefined ? { manualMax } : {}),
            ...(manualMin !== undefined ? { manualMin } : {}),
            lineWeight,
            dateAxis: booleanAttribute(element, 'dateAxis', false),
            ...(dateAxisFormula !== undefined ? { dateAxisFormula } : {}),
            displayEmptyCellsAs,
            markers: booleanAttribute(element, 'markers', false),
            high: booleanAttribute(element, 'high', false),
            low: booleanAttribute(element, 'low', false),
            first: booleanAttribute(element, 'first', false),
            last: booleanAttribute(element, 'last', false),
            negative: booleanAttribute(element, 'negative', false),
            displayXAxis: booleanAttribute(element, 'displayXAxis', false),
            displayHidden: booleanAttribute(element, 'displayHidden', false),
            minAxisType,
            maxAxisType,
            rightToLeft: booleanAttribute(element, 'rightToLeft', false),
            colors: Object.freeze(colors),
            sparklineIds: Object.freeze(sparklineIds),
        }));
    }
    if (uidCount !== 0 && uidCount !== groupElements.length) {
        throw new Error('XLSX sparkline group UIDs must be specified for every group or no group');
    }
    return Object.freeze({ groups: Object.freeze(groups), sparklines: Object.freeze(sparklines) });
}
// Only validate newly authored formulas here. Imported formulas, including
// previously broken links, must survive unrelated workbook edits.
function validateVector(value: string, label: string) {
    validateFormula(value, label);
    const area = sheetRange(value);
    if (area) {
        if (area.start.row !== area.end.row && area.start.column !== area.end.column)
            throw new Error(`XLSX sparkline ${label} requires a single row or column`);
        return;
    }
    const expression = parseXlsxFormula(value);
    if (expression.kind !== 'name')
        throw new Error(`XLSX sparkline ${label} requires a single row, column or defined name`);
}
export function validateXlsxSparklineGroup(value: {
  readonly type?: XlsxSparklineType;
  readonly manualMax?: number | null;
  readonly manualMin?: number | null;
  readonly lineWeight?: number;
  readonly dateAxis?: boolean;
  readonly dateAxisFormula?: string | null;
  readonly displayEmptyCellsAs?: XlsxSparklineEmptyCells;
  readonly markers?: boolean;
  readonly high?: boolean;
  readonly low?: boolean;
  readonly first?: boolean;
  readonly last?: boolean;
  readonly negative?: boolean;
  readonly displayXAxis?: boolean;
  readonly displayHidden?: boolean;
  readonly minAxisType?: XlsxSparklineAxisType;
  readonly maxAxisType?: XlsxSparklineAxisType;
  readonly rightToLeft?: boolean;
  readonly colors?: Readonly<Partial<Record<XlsxSparklineColorRole, XlsxSparklineColor>>>;
  readonly sparklines: readonly {
    readonly dataFormula?: string | null;
    readonly targetCell: string;
    readonly referenceState?: Partial<XlsxSparklineReferenceState>;
  }[];
}): void {
    if (value.type !== undefined && !TYPES.includes(value.type))
        throw new TypeError(`XLSX sparkline type is invalid: ${value.type}`);
    if (value.displayEmptyCellsAs !== undefined && !EMPTY_CELL_MODES.includes(value.displayEmptyCellsAs)) {
        throw new TypeError(`XLSX sparkline empty-cell mode is invalid: ${value.displayEmptyCellsAs}`);
    }
    const minAxisType = value.minAxisType ?? 'individual';
    const maxAxisType = value.maxAxisType ?? 'individual';
    if (!AXIS_TYPES.includes(minAxisType) || !AXIS_TYPES.includes(maxAxisType))
        throw new TypeError('XLSX sparkline axis type is invalid');
    validateAxes({
        minAxisType, maxAxisType,
        manualMin: value.manualMin ?? undefined,
        manualMax: value.manualMax ?? undefined,
        lineWeight: value.lineWeight ?? 0.75,
    });
    for (const field of ['dateAxis', 'markers', 'high', 'low', 'first', 'last', 'negative', 'displayXAxis', 'displayHidden', 'rightToLeft']) {
        if (value[field as keyof typeof value] !== undefined && typeof value[field as keyof typeof value] !== 'boolean')
            throw new TypeError(`XLSX sparkline ${field} must be boolean`);
    }
    if (value.dateAxisFormula !== undefined && value.dateAxisFormula !== null)
        validateVector(value.dateAxisFormula, 'date-axis');
    for (const color of Object.values(value.colors ?? {}))
        if (color)
            validateColor(color);
    if (!isList(value.sparklines) || value.sparklines.length < 1)
        throw new Error('XLSX sparkline group requires one or more sparklines');
    const targets = new Set<string>();
    for (const sparkline of value.sparklines) {
        if (sparkline.dataFormula !== undefined && sparkline.dataFormula !== null)
            validateVector(sparkline.dataFormula, 'data');
        const target = parseSingleCellTarget(sparkline.targetCell);
        if (targets.has(target))
            throw new Error(`Duplicate XLSX sparkline target cell: ${target}`);
        targets.add(target);
        if (sparkline.referenceState)
            validateReferenceState(sparkline.referenceState);
    }
}
function validateAxes(value: {
  readonly minAxisType: XlsxSparklineAxisType;
  readonly maxAxisType: XlsxSparklineAxisType;
  readonly manualMin?: number;
  readonly manualMax?: number;
  readonly lineWeight: number;
}): void {
    if (!Number.isFinite(value.lineWeight) || value.lineWeight < 0 || value.lineWeight > 1584) {
        throw new RangeError('XLSX sparkline line weight must be from 0 through 1584 points');
    }
    if ((value.manualMin !== undefined) !== (value.minAxisType === 'custom')) {
        throw new Error('XLSX sparkline custom minimum axis requires manualMin and other axis modes forbid it');
    }
    if ((value.manualMax !== undefined) !== (value.maxAxisType === 'custom')) {
        throw new Error('XLSX sparkline custom maximum axis requires manualMax and other axis modes forbid it');
    }
    if (value.manualMin !== undefined && value.manualMax !== undefined && value.manualMin > value.manualMax) {
        throw new Error('XLSX sparkline manual minimum must not exceed manual maximum');
    }
}
function parseColor(element: OoxmlXmlElement): XlsxSparklineColor {
    if (getOoxmlAttribute(element, undefined, 'auto') !== undefined)
        throw new Error('XLSX sparkline colors must not use auto');
    const color: XlsxSparklineColor = {
        ...(getOoxmlAttribute(element, undefined, 'rgb') !== undefined ? { rgb: getOoxmlAttribute(element, undefined, 'rgb') } : {}),
        ...(optionalUnsignedIntegerAttribute(element, 'theme') !== undefined ? { theme: optionalUnsignedIntegerAttribute(element, 'theme') } : {}),
        ...(optionalUnsignedIntegerAttribute(element, 'indexed') !== undefined ? { indexed: optionalUnsignedIntegerAttribute(element, 'indexed') } : {}),
        ...(optionalFiniteNumberAttribute(element, 'tint') !== undefined ? { tint: optionalFiniteNumberAttribute(element, 'tint') } : {}),
    };
    validateColor(color);
    return Object.freeze(color);
}
function validateColor(color: XlsxSparklineColor): void {
    if (color.rgb !== undefined && !/^[0-9A-F]{8}$/iu.test(color.rgb))
        throw new Error(`XLSX sparkline RGB color is invalid: ${color.rgb}`);
    for (const name of ['theme', 'indexed']) {
        if (color[name as keyof typeof color] !== undefined && (!Number.isSafeInteger(color[name as keyof typeof color]) || (color[name as keyof typeof color] as number) < 0 || (color[name as keyof typeof color] as number) > 4_294_967_295)) {
            throw new RangeError(`XLSX sparkline ${name} color is invalid`);
        }
    }
    if (color.tint !== undefined && (!Number.isFinite(color.tint) || color.tint < -1 || color.tint > 1)) {
        throw new RangeError('XLSX sparkline color tint must be from -1 through 1');
    }
    if ([color.rgb, color.theme, color.indexed].filter((item) => item !== undefined).length > 1) {
        throw new Error('XLSX sparkline color must use only one RGB, theme, or indexed source');
    }
}
function parseSingleCellTarget(raw: string): string {
    const references = parseXlsxSequenceOfReferences(raw);
    if (references.length !== 1)
        throw new Error('XLSX sparkline target sqref must contain exactly one cell');
    const range = parseXlsxCellRangeReference(itemAt(references, 0));
    if (range.startCell !== range.endCell)
        throw new Error('XLSX sparkline target sqref must be a single cell');
    return range.startCell;
}
function parseReferenceState(element: OoxmlXmlElement): XlsxSparklineReferenceState {
    const state = Object.freeze({
        edited: booleanAttribute(element, 'edited', false), split: booleanAttribute(element, 'split', false),
        adjusted: booleanAttribute(element, 'adjusted', false), adjust: booleanAttribute(element, 'adjust', false),
    });
    validateReferenceState(state);
    return state;
}
function validateReferenceState(value: Partial<XlsxSparklineReferenceState>): void {
    for (const field of ['edited', 'split', 'adjusted', 'adjust']) {
        if (value[field as keyof typeof value] !== undefined && typeof value[field as keyof typeof value] !== 'boolean')
            throw new TypeError(`XLSX sparkline reference ${field} must be boolean`);
    }
    if (value.adjusted === true && value.adjust !== true)
        throw new Error('XLSX sparkline adjusted target requires adjust=true');
}
function validateFormula(value: string, label: string): void {
    if (typeof value !== 'string' || !value.length || value.startsWith('=') || /[\u0000-\u001F\u007F]/u.test(value)) {
        throw new TypeError(`XLSX sparkline ${label} formula is invalid`);
    }
}
function enumAttribute<Value extends string>(element: OoxmlXmlElement, name: string, values: readonly Value[], fallback: Value): Value {
    const raw = getOoxmlAttribute(element, undefined, name) ?? fallback;
    if (!values.includes(raw as Value))
        throw new Error(`XLSX sparkline ${name} is invalid: ${raw}`);
    return raw as Value;
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true' || raw === 'on')
        return true;
    if (raw === '0' || raw === 'false' || raw === 'off')
        return false;
    throw new Error(`XLSX sparkline ${name} boolean is invalid: ${raw}`);
}
function optionalFiniteNumberAttribute(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    const value = Number(raw);
    if (!Number.isFinite(value))
        throw new Error(`XLSX sparkline ${name} must be finite`);
    return value;
}
function optionalUnsignedIntegerAttribute(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw) || !Number.isSafeInteger(Number(raw)) || Number(raw) > 4_294_967_295) {
        throw new Error(`XLSX sparkline ${name} must be an unsigned integer`);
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
