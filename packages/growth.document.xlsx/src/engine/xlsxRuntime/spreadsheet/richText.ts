// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/richText.mjs
import { encodeSpreadsheetText, decodeSpreadsheetText, validateSpreadsheetText } from './spreadsheetText.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, } from '@mokrew/document/opc/ooxml/xmlAst';
const MAX_EXCEL_CELL_CHARACTERS = 32_767;
const RICH_PROPERTY_ORDER = Object.freeze([
    'b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u', 'vertAlign',
    'sz', 'color', 'rFont', 'family', 'charset', 'scheme',
]);
const RICH_PROPERTY_ORDER_INDEX = new Map(RICH_PROPERTY_ORDER.map((name, index) => [name, index]));
export function parseXlsxRichString(element, namespaceUri, stableId) {
    const standardChildren = childOoxmlElements(element).filter(({ name }) => name.namespaceUri === namespaceUri);
    const plainTexts = [];
    const richRuns = [];
    const phoneticRuns = [];
    const phoneticProperties = [];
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

function splitRuns(runs, offset) {
    const before = [], after = [];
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

function joinRuns(runs) {
    const joined = [];
    for (const run of runs) {
        if (!run.text) continue;
        const previous = joined.at(-1);
        if (previous && previous.properties === run.properties && previous.preserveSpace === run.preserveSpace) {
            joined[joined.length-1] = { ...previous, text: previous.text + run.text };
        } else joined.push(run);
    }
    return joined;
}

export function editXlsxRichString(source, edits, desired) {
    if (!Array.isArray(edits) || !source || (source.kind !== 'rich' && !source.phoneticRuns?.length)) {
        throw new Error('找不到待编辑的富文本单元格 / The rich-text cell is unavailable');
    }
    let { text, runs, phoneticRuns } = source;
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
        phoneticRuns = (phoneticRuns ?? []).flatMap(run => end <= run.start ? [{...run,start:run.start+shift,end:run.end+shift}]
            : start >= run.end ? [run] : []);
        text = text.slice(0,start)+inserted+text.slice(end);
    }
    if (text !== desired) throw new Error('富文本草稿与当前单元格不一致 / The rich-text draft no longer matches the cell');
    return { ...source, text, runs, phoneticRuns };
}

export function createXlsxRichStringElement(prefix, namespaceUri, localName, edit) {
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
export function validateXlsxRichStringEdit(edit) {
    if (!edit || typeof edit !== 'object')
        throw new TypeError('XLSX shared string item must be an object');
    let text;
    if (edit.kind === 'plain') {
        assertText(edit.text, 'shared string text');
        validatePreserveSpace(edit.preserveSpace);
        text = edit.text;
    }
    else if (edit.kind === 'rich') {
        if (!Array.isArray(edit.runs) || edit.runs.length < 1 || edit.runs.length > MAX_EXCEL_CELL_CHARACTERS) {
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
        throw new TypeError(`XLSX rich string kind is invalid: ${edit.kind}`);
    }
    assertTextLength(text, 'shared string');
    const phoneticRuns = edit.phoneticRuns ?? [];
    if (!Array.isArray(phoneticRuns) || phoneticRuns.length > MAX_EXCEL_CELL_CHARACTERS) {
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
export function xlsxRichStringSemanticKey(model) {
    return JSON.stringify({
        kind: model.kind,
        text: model.text,
        runs: model.runs.map(({ text, properties }) => ({ text, ...(properties ? { properties } : {}) })),
        phoneticRuns: model.phoneticRuns.map(({ start, end, text }) => ({ start, end, text })),
        ...(model.phoneticProperties ? { phoneticProperties: model.phoneticProperties } : {}),
    });
}
function parseRichTextRun(element, namespaceUri, id, index) {
    const children = childOoxmlElements(element).filter(({ name }) => name.namespaceUri === namespaceUri);
    const properties = children.filter(({ name }) => name.localName === 'rPr');
    const texts = children.filter(({ name }) => name.localName === 't');
    if (children.some(({ name }) => name.localName !== 'rPr' && name.localName !== 't')
        || properties.length > 1 || texts.length !== 1
        || (properties[0] && children.indexOf(properties[0]) > children.indexOf(texts[0]))) {
        throw new Error('XLSX rich text run must contain optional rPr followed by exactly one t element');
    }
    const text = textElementValue(texts[0]);
    return Object.freeze({
        id,
        index,
        text,
        preserveSpace: textPreservesSpace(texts[0]),
        ...classifyXlsxText(text),
        ...(properties[0] ? { properties: parseRichTextProperties(properties[0], namespaceUri) } : {}),
    });
}
/**
 * Derives presentation metadata without changing the OOXML payload. SpreadsheetML
 * stores font/script hints but does not persist a resolved bidi direction for a
 * string, so the renderer needs a deterministic Unicode-based classification.
 */
export function classifyXlsxText(value) {
    let hasLeftToRight = false;
    let hasRightToLeft = false;
    let hasLatin = false;
    let hasEastAsian = false;
    let hasComplex = false;
    for (const character of value) {
        const codePoint = character.codePointAt(0);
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
    const direction = hasLeftToRight && hasRightToLeft
        ? 'mixed'
        : hasRightToLeft ? 'rtl' : hasLeftToRight ? 'ltr' : 'neutral';
    const scriptCount = Number(hasLatin) + Number(hasEastAsian) + Number(hasComplex);
    const script = scriptCount > 1
        ? 'mixed'
        : hasEastAsian ? 'eastAsian' : hasComplex ? 'complex' : hasLatin ? 'latin' : 'neutral';
    return Object.freeze({ direction, script });
}
function parseRichTextProperties(element, namespaceUri) {
    const children = childOoxmlElements(element).filter(({ name }) => name.namespaceUri === namespaceUri);
    const seen = new Set();
    let previousOrder = -1;
    for (const child of children) {
        const order = RICH_PROPERTY_ORDER_INDEX.get(child.name.localName);
        if (order === undefined)
            throw new Error(`Unsupported XLSX rich text run property: ${child.name.localName}`);
        if (order < previousOrder)
            throw new Error(`XLSX rich text run property order is invalid at ${child.name.localName}`);
        if (seen.has(child.name.localName))
            throw new Error(`Duplicate XLSX rich text run property: ${child.name.localName}`);
        previousOrder = order;
        seen.add(child.name.localName);
    }
    const byName = new Map(children.map((child) => [child.name.localName, child]));
    const value = {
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
        ...(byName.get('color') ? { color: parseColor(byName.get('color')) } : {}),
        ...stringProperty(byName, 'rFont', 'font'),
        ...numberProperty(byName, 'family', 'family', 0, 14),
        ...numberProperty(byName, 'charset', 'charset', 0, 255),
        ...enumProperty(byName, 'scheme', 'scheme', isFontScheme),
    };
    validateRichTextProperties(value);
    return Object.freeze(value);
}
function createRichTextProperties(prefix, namespaceUri, properties) {
    validateRichTextProperties(properties);
    const root = ooxmlElement(ooxmlName(prefix, 'rPr', namespaceUri));
    const booleanValues = [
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
function validateRichTextProperties(properties) {
    if (!properties || typeof properties !== 'object')
        throw new TypeError('XLSX rich text properties must be an object');
    for (const name of ['bold', 'italic', 'strike', 'condense', 'extend', 'outline', 'shadow']) {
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
function parsePhoneticRun(element, namespaceUri, id, index) {
    const texts = childOoxmlElements(element, namespaceUri, 't');
    if (texts.length !== 1 || childOoxmlElements(element).some(({ name }) => name.namespaceUri === namespaceUri && name.localName !== 't')) {
        throw new Error('XLSX phonetic run must contain exactly one t element');
    }
    const text = textElementValue(texts[0]);
    return Object.freeze({
        id,
        index,
        start: requiredUnsignedAttribute(element, 'sb', 'phonetic start'),
        end: requiredUnsignedAttribute(element, 'eb', 'phonetic end'),
        text,
        preserveSpace: textPreservesSpace(texts[0]),
    });
}
export function parseXlsxPhoneticProperties(element) {
    if (childOoxmlElements(element).length > 0)
        throw new Error('XLSX phoneticPr must be empty');
    const rawType = getOoxmlAttribute(element, undefined, 'type') ?? 'fullwidthKatakana';
    const rawAlignment = getOoxmlAttribute(element, undefined, 'alignment') ?? 'left';
    if (!isPhoneticType(rawType))
        throw new Error(`XLSX phonetic type is invalid: ${rawType}`);
    if (!isPhoneticAlignment(rawAlignment))
        throw new Error(`XLSX phonetic alignment is invalid: ${rawAlignment}`);
    const value = Object.freeze({
        fontId: requiredUnsignedAttribute(element, 'fontId', 'phonetic fontId'),
        type: rawType,
        alignment: rawAlignment,
    });
    validateXlsxPhoneticProperties(value);
    return value;
}
export function validateXlsxPhoneticProperties(value) {
    boundedInteger(value.fontId, 0, 0xFFFF_FFFF, 'phonetic fontId');
    if (value.type !== undefined && !isPhoneticType(value.type))
        throw new TypeError('XLSX phonetic type is invalid');
    if (value.alignment !== undefined && !isPhoneticAlignment(value.alignment)) {
        throw new TypeError('XLSX phonetic alignment is invalid');
    }
}
function validatePhoneticRuns(runs, textLength) {
    let previousEnd = 0;
    for (const run of runs) {
        if (run.start < previousEnd || run.start >= run.end || run.end > textLength) {
            throw new RangeError(`XLSX phonetic run index range is invalid: ${run.start}:${run.end} for ${textLength}`);
        }
        previousEnd = run.end;
    }
}
function parseColor(element) {
    const auto = getOoxmlAttribute(element, undefined, 'auto');
    const rgb = getOoxmlAttribute(element, undefined, 'rgb');
    const indexed = getOoxmlAttribute(element, undefined, 'indexed');
    const theme = getOoxmlAttribute(element, undefined, 'theme');
    const tint = getOoxmlAttribute(element, undefined, 'tint');
    const specified = [auto, rgb, indexed, theme].filter((value) => value !== undefined).length;
    if (specified !== 1)
        throw new Error('XLSX rich text color must specify exactly one color source');
    let value;
    if (auto !== undefined) {
        if (!parseBoolean(auto, 'rich text color auto'))
            throw new Error('XLSX rich text auto color must be true');
        value = Object.freeze({ kind: 'auto' });
    }
    else if (rgb !== undefined) {
        if (!/^[0-9A-Fa-f]{8}$/u.test(rgb))
            throw new Error(`XLSX rich text RGB color is invalid: ${rgb}`);
        value = Object.freeze({ kind: 'rgb', argb: rgb.toUpperCase() });
    }
    else if (indexed !== undefined) {
        value = Object.freeze({ kind: 'indexed', index: parseUnsigned(indexed, 'rich text indexed color') });
    }
    else {
        const index = parseUnsigned(theme, 'rich text theme color');
        const parsedTint = tint === undefined ? undefined : parseFinite(tint, -1, 1, 'rich text color tint');
        value = Object.freeze({ kind: 'theme', index, ...(parsedTint !== undefined ? { tint: parsedTint } : {}) });
    }
    if (tint !== undefined && value.kind !== 'theme')
        throw new Error('XLSX rich text color tint requires a theme color');
    return value;
}
function createColor(prefix, namespaceUri, color) {
    validateColor(color);
    if (color.kind === 'auto')
        return propertyElement(prefix, namespaceUri, 'color', '1', 'auto');
    if (color.kind === 'rgb')
        return propertyElement(prefix, namespaceUri, 'color', color.argb, 'rgb');
    if (color.kind === 'indexed')
        return propertyElement(prefix, namespaceUri, 'color', String(color.index), 'indexed');
    return ooxmlElement(ooxmlName(prefix, 'color', namespaceUri), [
        { name: ooxmlName('', 'theme', ''), value: String(color.index) },
        ...(color.tint !== undefined ? [{ name: ooxmlName('', 'tint', ''), value: String(color.tint) }] : []),
    ]);
}
function validateColor(color) {
    if (!color || typeof color !== 'object')
        throw new TypeError('XLSX rich text color must be an object');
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
        if (color.tint !== undefined)
            finiteNumber(color.tint, -1, 1, 'rich text color tint');
        return;
    }
    throw new TypeError(`XLSX rich text color kind is invalid: ${color.kind}`);
}
function booleanProperty(elements, elementName, propertyName) {
    const element = elements.get(elementName);
    if (!element)
        return {};
    const raw = getOoxmlAttribute(element, undefined, 'val');
    return { [propertyName]: raw === undefined ? true : parseBoolean(raw, `rich text ${elementName}`) };
}
function enumProperty(elements, elementName, propertyName, predicate, defaultValue) {
    const element = elements.get(elementName);
    if (!element)
        return {};
    const raw = getOoxmlAttribute(element, undefined, 'val') ?? defaultValue;
    if (!raw || !predicate(raw))
        throw new Error(`XLSX rich text ${elementName} value is invalid: ${raw ?? '<missing>'}`);
    return { [propertyName]: raw };
}
function numberProperty(elements, elementName, propertyName, minimum, maximum) {
    const element = elements.get(elementName);
    if (!element)
        return {};
    const raw = getOoxmlAttribute(element, undefined, 'val');
    if (raw === undefined)
        throw new Error(`XLSX rich text ${elementName} val is required`);
    return { [propertyName]: parseFinite(raw, minimum, maximum, `rich text ${elementName}`) };
}
function stringProperty(elements, elementName, propertyName) {
    const element = elements.get(elementName);
    if (!element)
        return {};
    const raw = getOoxmlAttribute(element, undefined, 'val');
    if (!raw)
        throw new Error(`XLSX rich text ${elementName} val is required`);
    return { [propertyName]: raw };
}
function createTextElement(prefix, namespaceUri, value, preserveSpace) {
    const preserve = preserveSpace === true || shouldPreserveSpace(value);
    const attributes = preserve
        ? [{ name: ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), value: 'preserve' }]
        : [];
    return ooxmlElement(ooxmlName(prefix, 't', namespaceUri), attributes, value ? [{ kind: 'text', value:encodeSpreadsheetText(value) }] : []);
}
function propertyElement(prefix, namespaceUri, localName, value, attributeName = 'val') {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), value === undefined ? [] : [
        { name: ooxmlName('', attributeName, ''), value },
    ]);
}
function textElementValue(element) {
    if (childOoxmlElements(element).length > 0)
        throw new Error('XLSX text element must not contain child elements');
    const space = getOoxmlAttribute(element, OOXML_NAMESPACE.xml, 'space');
    if (space !== undefined && space !== 'default' && space !== 'preserve') {
        throw new Error(`XLSX xml:space value is invalid: ${space}`);
    }
    return decodeSpreadsheetText(element.children.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join(''));
}
function textPreservesSpace(element) {
    return getOoxmlAttribute(element, OOXML_NAMESPACE.xml, 'space') === 'preserve';
}
function shouldPreserveSpace(value) {
    return /^\s|\s$/u.test(value);
}
function validatePreserveSpace(value) {
    if (value !== undefined && typeof value !== 'boolean')
        throw new TypeError('XLSX preserveSpace must be a boolean');
}
function assertText(value, label) {
    if (typeof value === 'string') validateSpreadsheetText(value);
    if (typeof value !== 'string')
        throw new TypeError(`XLSX ${label} must be a string`);
}
function assertTextLength(value, label) {
    if (value.length > MAX_EXCEL_CELL_CHARACTERS) {
        throw new RangeError(`XLSX ${label} exceeds ${MAX_EXCEL_CELL_CHARACTERS} characters`);
    }
}
function requiredUnsignedAttribute(element, name, label) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        throw new Error(`XLSX ${label} is required`);
    return parseUnsigned(raw, label);
}
function parseUnsigned(value, label) {
    if (!/^\d+$/u.test(value))
        throw new Error(`XLSX ${label} must be an unsigned integer: ${value}`);
    return boundedInteger(Number(value), 0, 0xFFFF_FFFF, label);
}
function unsignedInteger(value, label) {
    return boundedInteger(value, 0, 0xFFFF_FFFF, label);
}
function boundedInteger(value, minimum, maximum, label) {
    if (!Number.isSafeInteger(value) || value < minimum || value > maximum) {
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
    }
    return value;
}
function parseFinite(value, minimum, maximum, label) {
    if (!value.trim())
        throw new Error(`XLSX ${label} must be a number`);
    return finiteNumber(Number(value), minimum, maximum, label);
}
function finiteNumber(value, minimum, maximum, label) {
    if (!Number.isFinite(value) || value < minimum || value > maximum) {
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
    }
    return value;
}
function parseBoolean(value, label) {
    if (value === '1' || value === 'true')
        return true;
    if (value === '0' || value === 'false')
        return false;
    throw new Error(`XLSX ${label} must be a boolean: ${value}`);
}
function invalidRichStringOrder(child) {
    throw new Error(`XLSX rich string child order or choice is invalid at ${child.name.localName}`);
}
function isRightToLeftCodePoint(codePoint) {
    return (codePoint >= 0x0590 && codePoint <= 0x08FF)
        || (codePoint >= 0xFB1D && codePoint <= 0xFDFF)
        || (codePoint >= 0xFE70 && codePoint <= 0xFEFF)
        || (codePoint >= 0x1EE00 && codePoint <= 0x1EEFF);
}
function isEastAsianCodePoint(codePoint) {
    return (codePoint >= 0x1100 && codePoint <= 0x11FF)
        || (codePoint >= 0x3040 && codePoint <= 0x30FF)
        || (codePoint >= 0x31F0 && codePoint <= 0x31FF)
        || (codePoint >= 0x3400 && codePoint <= 0x9FFF)
        || (codePoint >= 0xAC00 && codePoint <= 0xD7AF)
        || (codePoint >= 0xF900 && codePoint <= 0xFAFF)
        || (codePoint >= 0x20000 && codePoint <= 0x323AF);
}
function isUnderline(value) {
    return value === 'single' || value === 'double' || value === 'singleAccounting'
        || value === 'doubleAccounting' || value === 'none';
}
function isVerticalAlignment(value) {
    return value === 'baseline' || value === 'superscript' || value === 'subscript';
}
function isFontScheme(value) {
    return value === 'major' || value === 'minor' || value === 'none';
}
function isPhoneticType(value) {
    return value === 'noConversion' || value === 'fullwidthKatakana'
        || value === 'halfwidthKatakana' || value === 'Hiragana';
}
function isPhoneticAlignment(value) {
    return value === 'noControl' || value === 'left' || value === 'center' || value === 'distributed';
}
