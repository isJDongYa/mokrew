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
import type {
  XlsxPhoneticAlignment, XlsxPhoneticProperties, XlsxPhoneticRunModel, XlsxPhoneticType,
  XlsxRichTextRunEdit, XlsxRichStringEdit, XlsxRichStringModel, XlsxRichTextColor, XlsxRichTextRunModel,
  XlsxRichTextRunProperties, XlsxRichTextUnderline, XlsxRichTextVerticalAlignment, XlsxTextDirection,
  XlsxTextScript,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { isList } from './array.js';
import { parseXlsxStyleColor } from './styleColor.js';
import { encodeSpreadsheetText, decodeSpreadsheetText, validateSpreadsheetText } from './spreadsheetText.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, } from '@mokrew/document/opc/ooxml/xmlAst';
const MAX_EXCEL_CELL_CHARACTERS = 32_767;
const RICH_PROPERTY_NAMES = new Set([
    'b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u', 'vertAlign',
    'sz', 'color', 'rFont', 'family', 'charset', 'scheme',
]);
export function parseXlsxRichString(element: OoxmlXmlElement, namespaceUri: string, stableId: string): XlsxRichStringModel {
    const standardChildren = childOoxmlElements(element).filter(({ name }) => name.namespaceUri === namespaceUri);
    const plainTexts: OoxmlXmlElement[] = [];
    const richRuns: OoxmlXmlElement[] = [];
    const phoneticRuns: OoxmlXmlElement[] = [];
    const phoneticProperties: OoxmlXmlElement[] = [];
    let stage = 0;
    for (const child of standardChildren) {
        if (child.name.localName === 't') {
            if (stage > 0 || plainTexts.length > 0 || richRuns.length > 0)
                invalidRichStringOrder(child);
            plainTexts.push(child);
            stage = 1;
        }
        else if (child.name.localName === 'r') {
            if (stage > 1 || plainTexts.length > 0)
                invalidRichStringOrder(child);
            richRuns.push(child);
            stage = 1;
        }
        else if (child.name.localName === 'rPh') {
            if (phoneticProperties.length > 0)
                invalidRichStringOrder(child);
            phoneticRuns.push(child);
            stage = 2;
        }
        else if (child.name.localName === 'phoneticPr') {
            if (phoneticProperties.length > 0)
                throw new Error('Duplicate XLSX phoneticPr element');
            phoneticProperties.push(child);
            stage = 3;
        }
        else {
            throw new Error(`Unsupported XLSX rich string child: ${child.name.localName}`);
        }
    }
    const kind = richRuns.length > 0 ? 'rich' : 'plain';
    const plain = plainTexts[0];
    const runs = richRuns.map((run, index) => parseRichTextRun(run, namespaceUri, `${stableId}:run:${index}`, index));
    const text = kind === 'plain' ? (plain ? textElementValue(plain) : '') : runs.map((run) => run.text).join('');
    assertTextLength(text, 'shared string');
    const parsedPhoneticRuns = phoneticRuns.map((run, index) => parsePhoneticRun(run, namespaceUri, `${stableId}:phonetic:${index}`, index));
    validatePhoneticRuns(parsedPhoneticRuns, text.length);
    const parsedPhoneticProperties = phoneticProperties[0]
        ? parseXlsxPhoneticProperties(phoneticProperties[0])
        : undefined;
    return Object.freeze({
        kind,
        text,
        preserveSpace: plain ? textPreservesSpace(plain) : false,
        ...classifyXlsxText(text),
        runs: Object.freeze(runs),
        phoneticRuns: Object.freeze(parsedPhoneticRuns),
        ...(parsedPhoneticProperties ? { phoneticProperties: parsedPhoneticProperties } : {}),
    });
}

function splitRuns(runs: readonly XlsxRichTextRunEdit[], offset: number): [XlsxRichTextRunEdit[], XlsxRichTextRunEdit[]] {
    const before: XlsxRichTextRunEdit[] = [], after: XlsxRichTextRunEdit[] = [];
    let cursor = 0;
    for (const run of runs) {
        const end = cursor + run.text.length;
        if (end <= offset) before.push(run);
        else if (cursor >= offset) after.push(run);
        else {
            before.push({ ...run, text: run.text.slice(0,offset-cursor) });
            after.push({ ...run, text: run.text.slice(offset-cursor) });
        }
        cursor = end;
    }
    return [before,after];
}

function joinRuns(runs: XlsxRichTextRunEdit[]) {
    const joined: XlsxRichTextRunEdit[] = [];
    for (const run of runs) {
        if (!run.text) continue;
        const previous = joined.at(-1);
        if (previous && previous.properties === run.properties && previous.preserveSpace === run.preserveSpace) {
            joined[joined.length-1] = { ...previous, text: previous.text + run.text };
        } else joined.push(run);
    }
    return joined;
}

export function editXlsxRichString(source: import("./spreadsheetTypes.js").CellText | undefined, edits: readonly {start: number; end: number; text: string}[], desired: string) {
    if (!isList(edits) || !source || (source.kind !== 'rich' && !source.phoneticRuns?.length)) {
        throw new Error('找不到待编辑的富文本单元格 / The rich-text cell is unavailable');
    }
    let { text, phoneticRuns } = source;
    let runs: readonly XlsxRichTextRunEdit[] = source.runs ?? [];
    for (const edit of edits) {
        const { start, end, text: inserted } = edit ?? {};
        if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || start > end || end > text.length
            || typeof inserted !== 'string') throw new RangeError('Invalid XLSX rich-text edit');
        if (source.kind === 'rich') {
            const [before, rest] = splitRuns(runs,start);
            const [, after] = splitRuns(rest,end-start);
            const style = before.at(-1) ?? rest[0];
            runs = joinRuns([...before,...(inserted ? [{...style,text:inserted}] : []),...after]);
        }
        const shift = inserted.length - (end-start);
        phoneticRuns = (phoneticRuns ?? []).flatMap((run) => end <= run.start ? [{...run,start:run.start+shift,end:run.end+shift}]
            : start >= run.end ? [run] : []);
        text = text.slice(0,start)+inserted+text.slice(end);
    }
    if (text !== desired) throw new Error('富文本草稿与当前单元格不一致 / The rich-text draft no longer matches the cell');
    return { ...source, text, runs, ...optionalField('phoneticRuns', phoneticRuns) };
}

export function createXlsxRichStringElement(prefix: string, namespaceUri: string, localName: 'si' | 'is' | 'text', edit: XlsxRichStringEdit): OoxmlXmlElement {
    validateXlsxRichStringEdit(edit);
    const element = ooxmlElement(ooxmlName(prefix, localName, namespaceUri));
    if (edit.kind === 'plain') {
        element.children.push(createTextElement(prefix, namespaceUri, edit.text, edit.preserveSpace));
    }
    else {
        for (const runEdit of edit.runs) {
            const run = ooxmlElement(ooxmlName(prefix, 'r', namespaceUri));
            if (runEdit.properties && Object.keys(runEdit.properties).length > 0) {
                run.children.push(createRichTextProperties(prefix, namespaceUri, runEdit.properties));
            }
            run.children.push(createTextElement(prefix, namespaceUri, runEdit.text, runEdit.preserveSpace));
            element.children.push(run);
        }
    }
    for (const phoneticEdit of edit.phoneticRuns ?? []) {
        const run = ooxmlElement(ooxmlName(prefix, 'rPh', namespaceUri), [
            { name: ooxmlName('', 'sb', ''), value: String(phoneticEdit.start) },
            { name: ooxmlName('', 'eb', ''), value: String(phoneticEdit.end) },
        ], [createTextElement(prefix, namespaceUri, phoneticEdit.text, phoneticEdit.preserveSpace)]);
        element.children.push(run);
    }
    if (edit.phoneticProperties) {
        const properties = edit.phoneticProperties;
        element.children.push(ooxmlElement(ooxmlName(prefix, 'phoneticPr', namespaceUri), [
            { name: ooxmlName('', 'fontId', ''), value: String(properties.fontId) },
            ...(properties.type ? [{ name: ooxmlName('', 'type', ''), value: properties.type }] : []),
            ...(properties.alignment ? [{ name: ooxmlName('', 'alignment', ''), value: properties.alignment }] : []),
        ]));
    }
    return element;
}
export function validateXlsxRichStringEdit(edit: XlsxRichStringEdit): void {
    if (!edit || typeof edit !== 'object')
        throw new TypeError('XLSX shared string item must be an object');
    const { kind } = edit;
    let text: string;
    if (edit.kind === 'plain') {
        assertText(edit.text, 'shared string text');
        validatePreserveSpace(edit.preserveSpace);
        text = edit.text;
    }
    else if (edit.kind === 'rich') {
        if (!isList(edit.runs) || edit.runs.length < 1 || edit.runs.length > MAX_EXCEL_CELL_CHARACTERS) {
            throw new RangeError(`XLSX rich string must contain 1 to ${MAX_EXCEL_CELL_CHARACTERS} runs`);
        }
        for (const run of edit.runs) {
            if (!run || typeof run !== 'object')
                throw new TypeError('XLSX rich text run must be an object');
            assertText(run.text, 'rich text run');
            validatePreserveSpace(run.preserveSpace);
            if (run.properties)
                validateRichTextProperties(run.properties);
        }
        text = edit.runs.map(({ text: value }) => value).join('');
    }
    else {
        throw new TypeError(`XLSX rich string kind is invalid: ${kind}`);
    }
    assertTextLength(text, 'shared string');
    const phoneticRuns = edit.phoneticRuns ?? [];
    if (!isList(phoneticRuns) || phoneticRuns.length > MAX_EXCEL_CELL_CHARACTERS) {
        throw new RangeError(`XLSX shared string has too many phonetic runs: ${phoneticRuns.length}`);
    }
    const normalizedPhoneticRuns = phoneticRuns.map((run, index) => {
        if (!run || typeof run !== 'object')
            throw new TypeError('XLSX phonetic run must be an object');
        assertText(run.text, 'phonetic run text');
        validatePreserveSpace(run.preserveSpace);
        return Object.freeze({
            id: `edit:phonetic:${index}`,
            index,
            start: unsignedInteger(run.start, 'phonetic start'),
            end: unsignedInteger(run.end, 'phonetic end'),
            text: run.text,
            preserveSpace: run.preserveSpace ?? shouldPreserveSpace(run.text),
        });
    });
    validatePhoneticRuns(normalizedPhoneticRuns, text.length);
    if (edit.phoneticProperties)
        validateXlsxPhoneticProperties(edit.phoneticProperties);
}
export function xlsxRichStringSemanticKey(model: XlsxRichStringModel): string {
    return JSON.stringify({
        kind: model.kind,
        text: model.text,
        runs: model.runs.map(({ text, properties }) => ({ text, ...(properties ? { properties } : {}) })),
        phoneticRuns: model.phoneticRuns.map(({ start, end, text }) => ({ start, end, text })),
        ...(model.phoneticProperties ? { phoneticProperties: model.phoneticProperties } : {}),
    });
}
function parseRichTextRun(element: OoxmlXmlElement, namespaceUri: string, id: string, index: number): XlsxRichTextRunModel {
    const children = childOoxmlElements(element).filter(({ name }) => name.namespaceUri === namespaceUri);
    const properties = children.filter(({ name }) => name.localName === 'rPr');
    const texts = children.filter(({ name }) => name.localName === 't');
    if (children.some(({ name }) => name.localName !== 'rPr' && name.localName !== 't')
        || properties.length > 1 || texts.length !== 1
        || (properties[0] && children.indexOf(properties[0]) > children.indexOf(itemAt(texts, 0)))) {
        throw new Error('XLSX rich text run must contain optional rPr followed by exactly one t element');
    }
    const text = textElementValue(itemAt(texts, 0));
    return Object.freeze({
        id,
        index,
        text,
        preserveSpace: textPreservesSpace(itemAt(texts, 0)),
        ...classifyXlsxText(text),
        ...(properties[0] ? { properties: parseRichTextProperties(properties[0], namespaceUri) } : {}),
    });
}
/**
 * Derives presentation metadata without changing the OOXML payload. SpreadsheetML
 * stores font/script hints but does not persist a resolved bidi direction for a
 * string, so the renderer needs a deterministic Unicode-based classification.
 */
export function classifyXlsxText(value: string): Readonly<{
  direction: XlsxTextDirection;
  script: XlsxTextScript;
}> {
    let hasLeftToRight = false;
    let hasRightToLeft = false;
    let hasLatin = false;
    let hasEastAsian = false;
    let hasComplex = false;
    for (const character of value) {
        const codePoint = character.codePointAt(0);
        if (codePoint===undefined) continue;
        if (isRightToLeftCodePoint(codePoint)) {
            hasRightToLeft = true;
            hasComplex = true;
        }
        else if (isEastAsianCodePoint(codePoint)) {
            hasLeftToRight = true;
            hasEastAsian = true;
        }
        else if (/^[\p{L}\p{N}]$/u.test(character)) {
            hasLeftToRight = true;
            hasLatin = true;
        }
    }
    const direction: XlsxTextDirection = hasLeftToRight && hasRightToLeft
        ? 'mixed'
        : hasRightToLeft ? 'rtl' : hasLeftToRight ? 'ltr' : 'neutral';
    const scriptCount = Number(hasLatin) + Number(hasEastAsian) + Number(hasComplex);
    const script: XlsxTextScript = scriptCount > 1
        ? 'mixed'
        : hasEastAsian ? 'eastAsian' : hasComplex ? 'complex' : hasLatin ? 'latin' : 'neutral';
    return Object.freeze({ direction, script });
}
function parseRichTextProperties(element: OoxmlXmlElement, namespaceUri: string): XlsxRichTextRunProperties {
    const children = childOoxmlElements(element).filter(({ name }) => name.namespaceUri === namespaceUri);
    // CT_RPrElt is a repeated choice, not a sequence. Keep the source
    // elements intact and use the last occurrence for each displayed property.
    for (const child of children) {
        if (!RICH_PROPERTY_NAMES.has(child.name.localName))
            throw new Error(`Unsupported XLSX rich text run property: ${child.name.localName}`);
    }
    const byName = new Map(children.map((child) => [child.name.localName, child]));
    const color = byName.get('color');
    const value: XlsxRichTextRunProperties = {
        ...booleanProperty(byName, 'b', 'bold'),
        ...booleanProperty(byName, 'i', 'italic'),
        ...booleanProperty(byName, 'strike', 'strike'),
        ...booleanProperty(byName, 'condense', 'condense'),
        ...booleanProperty(byName, 'extend', 'extend'),
        ...booleanProperty(byName, 'outline', 'outline'),
        ...booleanProperty(byName, 'shadow', 'shadow'),
        ...enumProperty(byName, 'u', 'underline', isUnderline, 'single'),
        ...enumProperty(byName, 'vertAlign', 'verticalAlignment', isVerticalAlignment),
        ...numberProperty(byName, 'sz', 'fontSize', 1, 409),
        ...(color ? { color: parseColor(color) } : {}),
        ...stringProperty(byName, 'rFont', 'font'),
        ...numberProperty(byName, 'family', 'family', 0, 14),
        ...numberProperty(byName, 'charset', 'charset', 0, 255),
        ...enumProperty(byName, 'scheme', 'scheme', isFontScheme),
    };
    validateRichTextProperties(value);
    return Object.freeze(value);
}
function createRichTextProperties(prefix: string, namespaceUri: string, properties: XlsxRichTextRunProperties): OoxmlXmlElement {
    validateRichTextProperties(properties);
    const root = ooxmlElement(ooxmlName(prefix, 'rPr', namespaceUri));
    const booleanValues: readonly [keyof XlsxRichTextRunProperties, string][] = [
        ['bold', 'b'], ['italic', 'i'], ['strike', 'strike'], ['condense', 'condense'],
        ['extend', 'extend'], ['outline', 'outline'], ['shadow', 'shadow'],
    ];
    for (const [property, localName] of booleanValues) {
        const value = properties[property];
        if (typeof value === 'boolean')
            root.children.push(propertyElement(prefix, namespaceUri, localName, value ? undefined : '0'));
    }
    if (properties.underline !== undefined)
        root.children.push(propertyElement(prefix, namespaceUri, 'u', properties.underline));
    if (properties.verticalAlignment !== undefined)
        root.children.push(propertyElement(prefix, namespaceUri, 'vertAlign', properties.verticalAlignment));
    if (properties.fontSize !== undefined)
        root.children.push(propertyElement(prefix, namespaceUri, 'sz', String(properties.fontSize)));
    if (properties.color)
        root.children.push(createColor(prefix, namespaceUri, properties.color));
    if (properties.font !== undefined)
        root.children.push(propertyElement(prefix, namespaceUri, 'rFont', properties.font));
    if (properties.family !== undefined)
        root.children.push(propertyElement(prefix, namespaceUri, 'family', String(properties.family)));
    if (properties.charset !== undefined)
        root.children.push(propertyElement(prefix, namespaceUri, 'charset', String(properties.charset)));
    if (properties.scheme !== undefined)
        root.children.push(propertyElement(prefix, namespaceUri, 'scheme', properties.scheme));
    return root;
}
function validateRichTextProperties(properties: XlsxRichTextRunProperties): void {
    if (!properties || typeof properties !== 'object')
        throw new TypeError('XLSX rich text properties must be an object');
    for (const name of ['bold', 'italic', 'strike', 'condense', 'extend', 'outline', 'shadow'] as const) {
        const value = properties[name];
        if (value !== undefined && typeof value !== 'boolean')
            throw new TypeError(`XLSX rich text ${name} must be a boolean`);
    }
    if (properties.underline !== undefined && !isUnderline(properties.underline))
        throw new TypeError('XLSX rich text underline is invalid');
    if (properties.verticalAlignment !== undefined && !isVerticalAlignment(properties.verticalAlignment)) {
        throw new TypeError('XLSX rich text vertical alignment is invalid');
    }
    if (properties.fontSize !== undefined)
        finiteNumber(properties.fontSize, 1, 409, 'rich text font size');
    if (properties.color)
        validateColor(properties.color);
    if (properties.font !== undefined && (typeof properties.font !== 'string' || !properties.font || properties.font.length > 255)) {
        throw new TypeError('XLSX rich text font must contain 1 to 255 characters');
    }
    if (properties.family !== undefined)
        boundedInteger(properties.family, 0, 14, 'rich text font family');
    if (properties.charset !== undefined)
        boundedInteger(properties.charset, 0, 255, 'rich text charset');
    if (properties.scheme !== undefined && !isFontScheme(properties.scheme))
        throw new TypeError('XLSX rich text font scheme is invalid');
}
function parsePhoneticRun(element: OoxmlXmlElement, namespaceUri: string, id: string, index: number): XlsxPhoneticRunModel {
    const texts = childOoxmlElements(element, namespaceUri, 't');
    if (texts.length !== 1 || childOoxmlElements(element).some(({ name }) => name.namespaceUri === namespaceUri && name.localName !== 't')) {
        throw new Error('XLSX phonetic run must contain exactly one t element');
    }
    const text = textElementValue(itemAt(texts, 0));
    return Object.freeze({
        id,
        index,
        start: requiredUnsignedAttribute(element, 'sb', 'phonetic start'),
        end: requiredUnsignedAttribute(element, 'eb', 'phonetic end'),
        text,
        preserveSpace: textPreservesSpace(itemAt(texts, 0)),
    });
}
export function parseXlsxPhoneticProperties(element: OoxmlXmlElement): XlsxPhoneticProperties {
    if (childOoxmlElements(element).length > 0)
        throw new Error('XLSX phoneticPr must be empty');
    const rawType = getOoxmlAttribute(element, undefined, 'type') ?? 'fullwidthKatakana';
    const rawAlignment = getOoxmlAttribute(element, undefined, 'alignment') ?? 'left';
    if (!isPhoneticType(rawType))
        throw new Error(`XLSX phonetic type is invalid: ${rawType}`);
    if (!isPhoneticAlignment(rawAlignment))
        throw new Error(`XLSX phonetic alignment is invalid: ${rawAlignment}`);
    const value: XlsxPhoneticProperties = Object.freeze({
        fontId: requiredUnsignedAttribute(element, 'fontId', 'phonetic fontId'),
        type: rawType,
        alignment: rawAlignment,
    });
    validateXlsxPhoneticProperties(value);
    return value;
}
export function validateXlsxPhoneticProperties(value: Readonly<{
  fontId: number;
  type?: XlsxPhoneticType;
  alignment?: XlsxPhoneticAlignment;
}>): void {
    boundedInteger(value.fontId, 0, 0xFFFF_FFFF, 'phonetic fontId');
    if (value.type !== undefined && !isPhoneticType(value.type))
        throw new TypeError('XLSX phonetic type is invalid');
    if (value.alignment !== undefined && !isPhoneticAlignment(value.alignment)) {
        throw new TypeError('XLSX phonetic alignment is invalid');
    }
}
function validatePhoneticRuns(runs: readonly Pick<XlsxPhoneticRunModel, 'start' | 'end'>[], textLength: number): void {
    let previousEnd = 0;
    for (const run of runs) {
        if (run.start < previousEnd || run.start >= run.end || run.end > textLength) {
            throw new RangeError(`XLSX phonetic run index range is invalid: ${run.start}:${run.end} for ${textLength}`);
        }
        previousEnd = run.end;
    }
}
function parseColor(element: OoxmlXmlElement): XlsxRichTextColor {
    const color = parseXlsxStyleColor(element, 'rich text color');
    if (color.kind !== 'rgb') return color;
    const { rgb, ...source } = color;
    return Object.freeze({ ...source, argb: rgb });
}
function createColor(prefix: string, namespaceUri: string, color: XlsxRichTextColor): OoxmlXmlElement {
    validateColor(color);
    const value = color.kind === 'auto' ? '1' : color.kind === 'rgb' ? color.argb : String(color.index);
    return ooxmlElement(ooxmlName(prefix, 'color', namespaceUri), [
        { name: ooxmlName('', color.kind, ''), value },
        ...('tint' in color && color.tint !== undefined ? [{ name: ooxmlName('', 'tint', ''), value: String(color.tint) }] : []),
    ]);
}
function validateColor(color: XlsxRichTextColor): void {
    if (!color || typeof color !== 'object')
        throw new TypeError('XLSX rich text color must be an object');
    const { kind } = color;
    if ('tint' in color && color.tint !== undefined)
        finiteNumber(color.tint, -1, 1, 'rich text color tint');
    if (color.kind === 'auto')
        return;
    if (color.kind === 'rgb') {
        if (typeof color.argb !== 'string' || !/^[0-9A-Fa-f]{8}$/u.test(color.argb))
            throw new TypeError('XLSX rich text ARGB color is invalid');
        return;
    }
    if (color.kind === 'indexed') {
        boundedInteger(color.index, 0, 0xFFFF_FFFF, 'rich text indexed color');
        return;
    }
    if (color.kind === 'theme') {
        boundedInteger(color.index, 0, 0xFFFF_FFFF, 'rich text theme color');
        return;
    }
    throw new TypeError(`XLSX rich text color kind is invalid: ${kind}`);
}
function booleanProperty(elements: ReadonlyMap<string, OoxmlXmlElement>, elementName: string, propertyName: string): Record<string, boolean> {
    const element = elements.get(elementName);
    if (!element)
        return {};
    const raw = getOoxmlAttribute(element, undefined, 'val');
    return { [propertyName]: raw === undefined ? true : parseBoolean(raw, `rich text ${elementName}`) };
}
function enumProperty<T extends string>(elements: ReadonlyMap<string, OoxmlXmlElement>, elementName: string, propertyName: string, predicate: (value: string) => value is T, defaultValue?: T): Record<string, T> {
    const element = elements.get(elementName);
    if (!element)
        return {};
    const raw = getOoxmlAttribute(element, undefined, 'val') ?? defaultValue;
    if (!raw || !predicate(raw))
        throw new Error(`XLSX rich text ${elementName} value is invalid: ${raw ?? '<missing>'}`);
    return { [propertyName]: raw };
}
function numberProperty(elements: ReadonlyMap<string, OoxmlXmlElement>, elementName: string, propertyName: string, minimum: number, maximum: number): Record<string, number> {
    const element = elements.get(elementName);
    if (!element)
        return {};
    const raw = getOoxmlAttribute(element, undefined, 'val');
    if (raw === undefined)
        throw new Error(`XLSX rich text ${elementName} val is required`);
    return { [propertyName]: parseFinite(raw, minimum, maximum, `rich text ${elementName}`) };
}
function stringProperty(elements: ReadonlyMap<string, OoxmlXmlElement>, elementName: string, propertyName: string): Record<string, string> {
    const element = elements.get(elementName);
    if (!element)
        return {};
    const raw = getOoxmlAttribute(element, undefined, 'val');
    if (!raw)
        throw new Error(`XLSX rich text ${elementName} val is required`);
    return { [propertyName]: raw };
}
function createTextElement(prefix: string, namespaceUri: string, value: string, preserveSpace: boolean | undefined): OoxmlXmlElement {
    const preserve = preserveSpace === true || shouldPreserveSpace(value);
    const attributes = preserve
        ? [{ name: ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), value: 'preserve' }]
        : [];
    return ooxmlElement(ooxmlName(prefix, 't', namespaceUri), attributes, value ? [{ kind: 'text', value:encodeSpreadsheetText(value) }] : []);
}
function propertyElement(prefix: string, namespaceUri: string, localName: string, value?: string, attributeName = 'val'): OoxmlXmlElement {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), value === undefined ? [] : [
        { name: ooxmlName('', attributeName, ''), value },
    ]);
}
function textElementValue(element: OoxmlXmlElement): string {
    if (childOoxmlElements(element).length > 0)
        throw new Error('XLSX text element must not contain child elements');
    const space = getOoxmlAttribute(element, OOXML_NAMESPACE.xml, 'space');
    if (space !== undefined && space !== 'default' && space !== 'preserve') {
        throw new Error(`XLSX xml:space value is invalid: ${space}`);
    }
    return decodeSpreadsheetText(element.children.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join(''));
}
function textPreservesSpace(element: OoxmlXmlElement): boolean {
    return getOoxmlAttribute(element, OOXML_NAMESPACE.xml, 'space') === 'preserve';
}
function shouldPreserveSpace(value: string): boolean {
    return /^\s|\s$/u.test(value);
}
function validatePreserveSpace(value: boolean | undefined): void {
    if (value !== undefined && typeof value !== 'boolean')
        throw new TypeError('XLSX preserveSpace must be a boolean');
}
function assertText(value: string, label: string): void {
    if (typeof value === 'string') validateSpreadsheetText(value);
    if (typeof value !== 'string')
        throw new TypeError(`XLSX ${label} must be a string`);
}
function assertTextLength(value: string, label: string): void {
    if (value.length > MAX_EXCEL_CELL_CHARACTERS) {
        throw new RangeError(`XLSX ${label} exceeds ${MAX_EXCEL_CELL_CHARACTERS} characters`);
    }
}
function requiredUnsignedAttribute(element: OoxmlXmlElement, name: string, label: string): number {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        throw new Error(`XLSX ${label} is required`);
    return parseUnsigned(raw, label);
}
function parseUnsigned(value: string, label: string): number {
    if (!/^\d+$/u.test(value))
        throw new Error(`XLSX ${label} must be an unsigned integer: ${value}`);
    return boundedInteger(Number(value), 0, 0xFFFF_FFFF, label);
}
function unsignedInteger(value: number, label: string): number {
    return boundedInteger(value, 0, 0xFFFF_FFFF, label);
}
function boundedInteger(value: number, minimum: number, maximum: number, label: string): number {
    if (!Number.isSafeInteger(value) || value < minimum || value > maximum) {
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
    }
    return value;
}
function parseFinite(value: string, minimum: number, maximum: number, label: string): number {
    if (!value.trim())
        throw new Error(`XLSX ${label} must be a number`);
    return finiteNumber(Number(value), minimum, maximum, label);
}
function finiteNumber(value: number, minimum: number, maximum: number, label: string): number {
    if (!Number.isFinite(value) || value < minimum || value > maximum) {
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
    }
    return value;
}
function parseBoolean(value: string, label: string): boolean {
    if (value === '1' || value === 'true')
        return true;
    if (value === '0' || value === 'false')
        return false;
    throw new Error(`XLSX ${label} must be a boolean: ${value}`);
}
function invalidRichStringOrder(child: OoxmlXmlElement): never {
    throw new Error(`XLSX rich string child order or choice is invalid at ${child.name.localName}`);
}
function isRightToLeftCodePoint(codePoint: number): boolean {
    return (codePoint >= 0x0590 && codePoint <= 0x08FF)
        || (codePoint >= 0xFB1D && codePoint <= 0xFDFF)
        || (codePoint >= 0xFE70 && codePoint <= 0xFEFF)
        || (codePoint >= 0x1EE00 && codePoint <= 0x1EEFF);
}
function isEastAsianCodePoint(codePoint: number): boolean {
    return (codePoint >= 0x1100 && codePoint <= 0x11FF)
        || (codePoint >= 0x3040 && codePoint <= 0x30FF)
        || (codePoint >= 0x31F0 && codePoint <= 0x31FF)
        || (codePoint >= 0x3400 && codePoint <= 0x9FFF)
        || (codePoint >= 0xAC00 && codePoint <= 0xD7AF)
        || (codePoint >= 0xF900 && codePoint <= 0xFAFF)
        || (codePoint >= 0x20000 && codePoint <= 0x323AF);
}
function isUnderline(value: string): value is XlsxRichTextUnderline {
    return value === 'single' || value === 'double' || value === 'singleAccounting'
        || value === 'doubleAccounting' || value === 'none';
}
function isVerticalAlignment(value: string): value is XlsxRichTextVerticalAlignment {
    return value === 'baseline' || value === 'superscript' || value === 'subscript';
}
function isFontScheme(value: string): value is 'major' | 'minor' | 'none' {
    return value === 'major' || value === 'minor' || value === 'none';
}
function isPhoneticType(value: string): value is XlsxPhoneticType {
    return value === 'noConversion' || value === 'fullwidthKatakana'
        || value === 'halfwidthKatakana' || value === 'Hiragana';
}
function isPhoneticAlignment(value: string): value is XlsxPhoneticAlignment {
    return value === 'noControl' || value === 'left' || value === 'center' || value === 'distributed';
}

export function xlsxInlineText(value: XlsxRichStringModel | XlsxRichStringEdit): string {
    return 'text' in value ? value.text : value.runs.map(run=>run.text).join('');
}
