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
import { requireWorksheetChildOrder } from './worksheetSchema.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type {
  XlsxHeaderFooterContentEdit, XlsxHeaderFooterContentField, XlsxHeaderFooterContentModel,
  XlsxHeaderFooterEdit, XlsxHeaderFooterField, XlsxHeaderFooterFormatting, XlsxHeaderFooterModel,
  XlsxHeaderFooterPosition, XlsxHeaderFooterSectionModel, XlsxHeaderFooterToken, XlsxPageBreakAxis,
  XlsxPageBreakCollectionModel, XlsxPageBreakEdit, XlsxPageBreakModel, XlsxPageMarginsModel,
  XlsxPageSetupEdit, XlsxPageSetupModel, XlsxPositiveUniversalMeasure, XlsxPrintOptionsModel,
  XlsxWorksheetChildKind, XlsxWorksheetPrintSettingsEdit,
} from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { isSheetPaperSize, sheetPaperDimensions } from '@mokrew/document/sheet-layout';
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { readXlsxXmlSpace } from './xmlSpace.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
export function parseXlsxPrintOptions(element: OoxmlXmlElement | undefined): XlsxPrintOptionsModel | undefined {
    if (!element)
        return undefined;
    assertEmptyElement(element, 'printOptions');
    return Object.freeze({
        horizontalCentered: booleanAttribute(element, 'horizontalCentered', false),
        verticalCentered: booleanAttribute(element, 'verticalCentered', false),
        headings: booleanAttribute(element, 'headings', false),
        gridLines: booleanAttribute(element, 'gridLines', false),
        gridLinesSet: booleanAttribute(element, 'gridLinesSet', true),
    });
}
export function parseXlsxPageMargins(element: OoxmlXmlElement | undefined): XlsxPageMarginsModel | undefined {
    if (!element)
        return undefined;
    assertEmptyElement(element, 'pageMargins');
    return Object.freeze({
        left: requiredFiniteDouble(element, 'left'),
        right: requiredFiniteDouble(element, 'right'),
        top: requiredFiniteDouble(element, 'top'),
        bottom: requiredFiniteDouble(element, 'bottom'),
        header: requiredFiniteDouble(element, 'header'),
        footer: requiredFiniteDouble(element, 'footer'),
    });
}
export function parseXlsxPageSetup(entries: OoxmlArchiveEntries, element: OoxmlXmlElement | undefined, context: Readonly<{
    chartSheet?: boolean;
    worksheetPart: string;
    relationshipAttributeNamespace: string;
    documentRelationshipNamespace: string;
  }>): XlsxPageSetupModel | undefined {
    if (!element)
        return undefined;
    assertEmptyElement(element, 'pageSetup');
    const relationshipId = getOoxmlAttribute(element, context.relationshipAttributeNamespace, 'id');
    const printerRelationship = resolvePrinterSettingsRelationship(entries, context, relationshipId);
    return Object.freeze({
        ...parseXlsxPaperSetup(element),
        ...(!context.chartSheet && {
            scale: scaleAttribute(element),
            fitToWidth: unsignedAttribute(element, 'fitToWidth', 1),
            fitToHeight: unsignedAttribute(element, 'fitToHeight', 1),
            pageOrder: enumAttribute(element, 'pageOrder', PAGE_ORDERS, 'downThenOver'),
            cellComments: enumAttribute(element, 'cellComments', PRINTED_CELL_COMMENTS, 'none'),
            errors: enumAttribute(element, 'errors', PRINT_ERROR_HANDLING, 'displayed'),
        }),
        usePrinterDefaults: booleanAttribute(element, 'usePrinterDefaults', true),
        horizontalDpi: unsignedAttribute(element, 'horizontalDpi', 600),
        verticalDpi: unsignedAttribute(element, 'verticalDpi', 600),
        copies: unsignedAttribute(element, 'copies', 1),
        ...(printerRelationship && {
            printerSettingsRelationshipId: printerRelationship.id,
            printerSettingsPartPath: printerRelationship.resolvedTarget,
        }),
    });
}
// The stock, orientation and page-number fields are common to SML worksheets,
// chart sheets and DrawingML charts. Printer relationships belong to SML.
export function parseXlsxPaperSetup(element: OoxmlXmlElement) {
    const paper = {
        paperSize: unsignedAttribute(element, 'paperSize', 1),
        ...optionalMeasureProperty('paperHeight', element),
        ...optionalMeasureProperty('paperWidth', element),
    };
    const { paperSizeDiagnostic } = sheetPaperDimensions(paper);
    return Object.freeze({
        ...paper,
        ...(paperSizeDiagnostic && { paperSizeDiagnostic: Object.freeze(paperSizeDiagnostic) }),
        firstPageNumber: unsignedAttribute(element, 'firstPageNumber', 1),
        orientation: enumAttribute(element, 'orientation', PAGE_ORIENTATIONS, 'default'),
        blackAndWhite: booleanAttribute(element, 'blackAndWhite', false),
        draft: booleanAttribute(element, 'draft', false),
        useFirstPageNumber: booleanAttribute(element, 'useFirstPageNumber', false),
    });
}
export function parseXlsxHeaderFooter(element: OoxmlXmlElement | undefined, namespaceUri: string): XlsxHeaderFooterModel | undefined {
    if (!element)
        return undefined;
    const children = childOoxmlElements(element);
    let previousOrder = -1;
    const seen = new Set<string>();
    const contents: Partial<Record<XlsxHeaderFooterContentField, XlsxHeaderFooterContentModel>> = {};
    for (const child of children) {
        if (child.name.namespaceUri !== namespaceUri || !HEADER_FOOTER_CONTENT_FIELDS.includes(child.name.localName as XlsxHeaderFooterContentField)) {
            throw new Error(`XLSX headerFooter contains an unsupported child: ${child.name.qualifiedName}`);
        }
        const field = child.name.localName;
        const order = HEADER_FOOTER_CONTENT_FIELDS.indexOf(field as XlsxHeaderFooterContentField);
        if (order < previousOrder)
            throw new Error(`XLSX headerFooter child order is invalid at ${field}`);
        if (seen.has(field))
            throw new Error(`Duplicate XLSX headerFooter child: ${field}`);
        previousOrder = order;
        seen.add(field);
        if (childOoxmlElements(child).length > 0)
            throw new Error(`XLSX ${field} must contain text only`);
        const raw = child.children.flatMap((node) => node.kind === 'text' || node.kind === 'cdata' ? [node.value] : []).join('');
        const xmlSpace = readXlsxXmlSpace(child, 'header/footer');
        const parsed = parseXlsxHeaderFooterContent(raw);
        contents[field as keyof typeof contents] = xmlSpace === undefined ? parsed : Object.freeze({ ...parsed, xmlSpace });
    }
    return Object.freeze({
        differentOddEven: booleanAttribute(element, 'differentOddEven', false),
        differentFirst: booleanAttribute(element, 'differentFirst', false),
        scaleWithDocument: booleanAttribute(element, 'scaleWithDoc', true),
        alignWithMargins: booleanAttribute(element, 'alignWithMargins', true),
        ...contents,
    });
}
export function parseXlsxPageBreaks(element: OoxmlXmlElement | undefined, namespaceUri: string, stableSheetId: string, axis: XlsxPageBreakAxis): XlsxPageBreakCollectionModel | undefined {
    if (!element)
        return undefined;
    const children = childOoxmlElements(element);
    if (children.some((child) => child.name.namespaceUri !== namespaceUri || child.name.localName !== 'brk')) {
        throw new Error(`XLSX ${axis}Breaks contains an unsupported child; only brk is allowed`);
    }
    const count = unsignedAttribute(element, 'count', 0);
    if (count !== children.length) {
        throw new Error(`XLSX ${axis}Breaks count ${count} does not match ${children.length} breaks`);
    }
    const breaks = children.map((child, index) => parsePageBreak(child, stableSheetId, axis, index));
    const manualBreakCount = unsignedAttribute(element, 'manualBreakCount', 0);
    const actualManualCount = breaks.filter(({ manual }) => manual).length;
    if (manualBreakCount !== actualManualCount) {
        throw new Error(`XLSX ${axis}Breaks manualBreakCount ${manualBreakCount} does not match ${actualManualCount}`);
    }
    return Object.freeze({ count, manualBreakCount, breaks: Object.freeze(breaks) });
}
export function parseXlsxHeaderFooterContent(raw: string): XlsxHeaderFooterContentModel {
    if (!raw)
        return Object.freeze({ raw, sections: Object.freeze([]) });
    const sections: XlsxHeaderFooterSectionModel[] = [];
    let current: { position: XlsxHeaderFooterPosition; tokens: XlsxHeaderFooterToken[] } | undefined;
    let text = '';
    const flushText = () => {
        if (!text || !current)
            return;
        current.tokens.push(Object.freeze({ kind: 'text', text }));
        text = '';
    };
    const requireSection = () => {
        if (!current) {
            // Keep the exact source, including whitespace before the first
            // explicit code, and project unqualified text in the centre.
            current = { position: 'center', tokens: [] };
            sections.push(current);
        }
        return current;
    };
    for (let index = 0; index < raw.length;) {
        if (raw[index] !== '&') {
            requireSection();
            text += raw[index++];
            continue;
        }
        const code = raw[index + 1];
        if (code === undefined)
            throw new Error('XLSX header/footer formatting code is incomplete');
        if (code === '&') {
            requireSection();
            text += '&';
            index += 2;
            continue;
        }
        const position = HEADER_FOOTER_POSITION_BY_CODE[code];
        if (position) {
            flushText();
            current = { position, tokens: [] };
            sections.push(current);
            index += 2;
            continue;
        }
        const section = requireSection();
        flushText();
        if (code === '"') {
            const end = raw.indexOf('"', index + 2);
            if (end < 0)
                throw new Error('XLSX header/footer font code is unterminated');
            const descriptor = raw.slice(index + 2, end);
            const separator = descriptor.indexOf(',');
            section.tokens.push(Object.freeze({
                // LibreOffice 26.2 emits &"Calibri" without the ECMA font-style comma.
                // Accept that producer divergence as an empty style and normalize it to
                // the conforming &"Calibri," form whenever mokrew edits the content.
                kind: 'font',
                name: separator < 0 ? descriptor : descriptor.slice(0, separator),
                style: separator < 0 ? '' : descriptor.slice(separator + 1),
            }));
            index = end + 1;
            continue;
        }
        if (/\d/u.test(code)) {
            const match = /^\d+(?:\.\d+)?/u.exec(raw.slice(index + 1));
            if (!match) throw new Error('XLSX header/footer font size is invalid');
            const points = Number(match[0]);
            if (!Number.isFinite(points))
                throw new Error('XLSX header/footer font size is invalid');
            section.tokens.push(Object.freeze({ kind: 'fontSize', points }));
            index += 1 + match[0].length;
            continue;
        }
        if (code === 'K') {
            const payload = raw.slice(index + 2);
            const rgb = /^([0-9A-Fa-f]{6})/u.exec(payload);
            const theme = /^([0-9A-Fa-f]{2})([+-][0-9A-Fa-f]{3,4})/u.exec(payload);
            if (!rgb && !theme)
                throw new Error('XLSX header/footer color code is invalid');
            if (theme) {
                section.tokens.push(Object.freeze({
                    kind: 'color', color: Object.freeze({ kind: 'theme', theme: itemAt(theme,1).toUpperCase(), tint: itemAt(theme,2).toUpperCase() }),
                }));
                index += 2 + theme[0].length;
            }
            else if (rgb) {
                section.tokens.push(Object.freeze({
                    kind: 'color', color: Object.freeze({ kind: 'rgb', rgb: itemAt(rgb,1).toUpperCase() }),
                }));
                index += 2 + rgb[0].length;
            }
            continue;
        }
        if (code === 'P') {
            const suffix = /^([+-])(\d+)/u.exec(raw.slice(index + 2));
            const incompleteSuffix = /^[+-]/u.test(raw.slice(index + 2)) && !suffix;
            if (incompleteSuffix)
                throw new Error('XLSX header/footer page number offset is invalid');
            section.tokens.push(Object.freeze({
                kind: 'pageNumber', offset: suffix ? (suffix[1] === '-' ? -1 : 1) * Number(suffix[2]) : 0,
            }));
            index += 2 + (suffix?.[0].length ?? 0);
            continue;
        }
        const field = HEADER_FOOTER_FIELD_BY_CODE[code];
        if (field)
            section.tokens.push(Object.freeze({ kind: 'field', field }));
        else {
            const formatting = HEADER_FOOTER_FORMATTING_BY_CODE[code];
            section.tokens.push(formatting
                ? Object.freeze({ kind: 'toggle', formatting })
                : Object.freeze({ kind: 'unsupportedFormatting', code }));
        }
        index += 2;
    }
    flushText();
    return Object.freeze({
        raw,
        sections: Object.freeze(sections.map((section) => Object.freeze({
            position: section.position, tokens: Object.freeze(section.tokens),
        }))),
    });
}
export function buildXlsxPrintOptionsElement(prefix: string, namespaceUri: string, edit: Readonly<Partial<XlsxPrintOptionsModel>>): OoxmlXmlElement {
    const element = ooxmlElement(ooxmlName(prefix, 'printOptions', namespaceUri));
    for (const field of PRINT_OPTION_FIELDS) {
        const value = edit[field as keyof typeof edit];
        if (value !== undefined)
            setOoxmlAttribute(element, ooxmlName('', field, ''), value ? '1' : '0');
    }
    parseXlsxPrintOptions(element);
    return element;
}
export function buildXlsxPageMarginsElement(prefix: string, namespaceUri: string, edit: XlsxPageMarginsModel): OoxmlXmlElement {
    const element = ooxmlElement(ooxmlName(prefix, 'pageMargins', namespaceUri));
    for (const field of PAGE_MARGIN_FIELDS)
        setOoxmlAttribute(element, ooxmlName('', field, ''), String(edit[field as keyof typeof edit]));
    parseXlsxPageMargins(element);
    return element;
}
export function buildXlsxPageSetupElement(entries: OoxmlArchiveEntries, prefix: string, namespaceUri: string, edit: XlsxPageSetupEdit, context: Readonly<{
    worksheetPart: string;
    relationshipAttributeNamespace: string;
    documentRelationshipNamespace: string;
  }>): OoxmlXmlElement {
    validatePageSetupEdit(edit);
    const element = ooxmlElement(ooxmlName(prefix, 'pageSetup', namespaceUri));
    for (const field of PAGE_SETUP_UNSIGNED_FIELDS)
        setNullableAttribute(element, field, edit[field]);
    for (const field of PAGE_SETUP_ENUM_FIELDS)
        setNullableAttribute(element, field, edit[field]);
    for (const field of PAGE_SETUP_BOOLEAN_FIELDS) {
        const value = edit[field];
        if (value !== undefined && value !== null)
            setOoxmlAttribute(element, ooxmlName('', field, ''), value ? '1' : '0');
    }
    for (const field of PAGE_SETUP_MEASURE_FIELDS) {
        const value = edit[field];
        if (value !== undefined && value !== null)
            setOoxmlAttribute(element, ooxmlName('', field, ''), formatMeasure(value));
    }
    if (edit.printerSettingsRelationshipId !== undefined && edit.printerSettingsRelationshipId !== null) {
        resolvePrinterSettingsRelationship(entries, context, edit.printerSettingsRelationshipId);
        setOoxmlAttribute(element, ooxmlName('r', 'id', context.relationshipAttributeNamespace), edit.printerSettingsRelationshipId);
    }
    parseXlsxPageSetup(entries, element, context);
    return element;
}
export function buildXlsxHeaderFooterElement(prefix: string, namespaceUri: string, edit: XlsxHeaderFooterEdit): OoxmlXmlElement {
    const element = ooxmlElement(ooxmlName(prefix, 'headerFooter', namespaceUri));
    for (const [field, attribute] of [
        ['differentOddEven', 'differentOddEven'], ['differentFirst', 'differentFirst'],
        ['scaleWithDocument', 'scaleWithDoc'], ['alignWithMargins', 'alignWithMargins'],
    ] as const) {
        const value = edit[field];
        if (value !== undefined)
            setOoxmlAttribute(element, ooxmlName('', attribute, ''), value ? '1' : '0');
    }
    for (const field of HEADER_FOOTER_CONTENT_FIELDS) {
        const value = edit[field];
        if (value === undefined || value === null)
            continue;
        const raw = typeof value === 'string' ? value : serializeXlsxHeaderFooterContent(value);
        parseXlsxHeaderFooterContent(raw);
        element.children.push(ooxmlElement(ooxmlName(prefix, field, namespaceUri), [], raw ? [{ kind: 'text', value: raw }] : []));
    }
    parseXlsxHeaderFooter(element, namespaceUri);
    return element;
}
export function buildXlsxPageBreaksElement(prefix: string, namespaceUri: string, axis: XlsxPageBreakAxis, edits: readonly XlsxPageBreakEdit[], stableId = 'worksheet:print-build'): OoxmlXmlElement {
    const element = ooxmlElement(ooxmlName(prefix, axis === 'row' ? 'rowBreaks' : 'colBreaks', namespaceUri), [
        { name: ooxmlName('', 'count', ''), value: String(edits.length) },
        { name: ooxmlName('', 'manualBreakCount', ''), value: String(edits.filter(({ manual }) => manual === true).length) },
    ]);
    element.children = edits.map((edit) => ooxmlElement(ooxmlName(prefix, 'brk', namespaceUri), [
        { name: ooxmlName('', 'id', ''), value: String(edit.id) },
        { name: ooxmlName('', 'min', ''), value: String(edit.min ?? 0) },
        { name: ooxmlName('', 'max', ''), value: String(edit.max ?? 0) },
        { name: ooxmlName('', 'man', ''), value: edit.manual ? '1' : '0' },
        { name: ooxmlName('', 'pt', ''), value: edit.pivotCreated ? '1' : '0' },
    ]));
    parseXlsxPageBreaks(element, namespaceUri, stableId, axis);
    return element;
}
export function applyXlsxWorksheetPrintSettingsEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetPrintSettingsEdit): readonly string[] {
    validateEdit(edit);
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    const chartSheet = sheet.kind === 'chartSheet';
    if (!chartSheet && sheet.kind !== 'worksheet') {
        throw new Error(`XLSX ${sheet.kind} does not expose worksheet print settings: ${sheet.name}`);
    }
    if (chartSheet) {
        if (edit.rowBreaks !== undefined || edit.columnBreaks !== undefined || edit.printOptions !== undefined)
            throw new TypeError('XLSX chart sheets do not support worksheet breaks or print options');
        for (const name of ['scale', 'fitToWidth', 'fitToHeight', 'pageOrder', 'cellComments', 'errors']) {
            if (edit.pageSetup?.[name as keyof XlsxPageSetupEdit] != null)
                throw new TypeError('XLSX chart sheet pageSetup does not support ' + name);
        }
    } else parseXlsxWorksheetModel(entries, edit.sheetId);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== (chartSheet ? 'chartsheet' : 'worksheet')) {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    if (edit.printOptions !== undefined) {
        setPrintOptions(root, inspection.profile.spreadsheetml, edit.printOptions);
    }
    if (edit.pageMargins !== undefined) {
        setPageMargins(root, inspection.profile.spreadsheetml, edit.pageMargins);
    }
    if (edit.pageSetup !== undefined) {
        setPageSetup(entries, root, inspection.profile.spreadsheetml, edit.pageSetup, {
            worksheetPart: sheet.partPath,
            relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
            documentRelationshipNamespace: inspection.profile.documentRelationships,
        });
    }
    if (edit.headerFooter !== undefined) {
        setHeaderFooter(root, inspection.profile.spreadsheetml, edit.headerFooter);
    }
    if (edit.rowBreaks !== undefined) {
        setPageBreaks(root, inspection.profile.spreadsheetml, 'row', edit.rowBreaks);
    }
    if (edit.columnBreaks !== undefined) {
        setPageBreaks(root, inspection.profile.spreadsheetml, 'column', edit.columnBreaks);
    }
    if (!writeXlsxPartTree(entries, sheet.partPath, document))
        return Object.freeze([]);
    return Object.freeze([sheet.partPath]);
}
function setPrintOptions(root: OoxmlXmlElement, namespaceUri: string, edit: Readonly<Partial<XlsxPrintOptionsModel>> | null): void {
    const existing = firstOoxmlElement(root, namespaceUri, 'printOptions');
    if (edit === null) {
        if (existing)
            root.children.splice(root.children.indexOf(existing), 1);
        return;
    }
    const element = existing ?? insertWorksheetChild(root, namespaceUri, 'printOptions');
    for (const field of PRINT_OPTION_FIELDS) {
        const value = edit[field as keyof typeof edit];
        if (value !== undefined)
            setOoxmlAttribute(element, ooxmlName('', field, ''), value ? '1' : '0');
    }
}
function setPageMargins(root: OoxmlXmlElement, namespaceUri: string, edit: XlsxPageMarginsModel | null): void {
    const existing = firstOoxmlElement(root, namespaceUri, 'pageMargins');
    if (edit === null) {
        if (existing)
            root.children.splice(root.children.indexOf(existing), 1);
        return;
    }
    const element = existing ?? insertWorksheetChild(root, namespaceUri, 'pageMargins');
    for (const field of PAGE_MARGIN_FIELDS) {
        setOoxmlAttribute(element, ooxmlName('', field, ''), String(edit[field as keyof typeof edit]));
    }
}
function setPageSetup(entries: OoxmlArchiveEntries, root: OoxmlXmlElement, namespaceUri: string, edit: XlsxPageSetupEdit | null, context: Readonly<{
    worksheetPart: string;
    relationshipAttributeNamespace: string;
    documentRelationshipNamespace: string;
  }>): void {
    const existing = firstOoxmlElement(root, namespaceUri, 'pageSetup');
    if (edit === null) {
        if (existing)
            root.children.splice(root.children.indexOf(existing), 1);
        return;
    }
    const element = existing ?? insertWorksheetChild(root, namespaceUri, 'pageSetup');
    for (const field of PAGE_SETUP_UNSIGNED_FIELDS)
        setNullableAttribute(element, field, edit[field]);
    for (const field of PAGE_SETUP_ENUM_FIELDS)
        setNullableAttribute(element, field, edit[field]);
    for (const field of PAGE_SETUP_BOOLEAN_FIELDS) {
        const value = edit[field];
        if (value !== undefined) {
            setOoxmlAttribute(element, ooxmlName('', field, ''), value === null ? undefined : value ? '1' : '0');
        }
    }
    for (const field of PAGE_SETUP_MEASURE_FIELDS) {
        const value = edit[field];
        if (value !== undefined) {
            setOoxmlAttribute(element, ooxmlName('', field, ''), value === null ? undefined : formatMeasure(value));
        }
    }
    if (edit.printerSettingsRelationshipId !== undefined) {
        if (edit.printerSettingsRelationshipId !== null) {
            resolvePrinterSettingsRelationship(entries, context, edit.printerSettingsRelationshipId);
        }
        setOoxmlAttribute(element, ooxmlName('r', 'id', context.relationshipAttributeNamespace), edit.printerSettingsRelationshipId === null ? undefined : edit.printerSettingsRelationshipId);
    }
}
function setHeaderFooter(root: OoxmlXmlElement, namespaceUri: string, edit: XlsxHeaderFooterEdit | null): void {
    const existing = firstOoxmlElement(root, namespaceUri, 'headerFooter');
    if (edit === null) {
        if (existing)
            root.children.splice(root.children.indexOf(existing), 1);
        return;
    }
    const element = existing ?? insertWorksheetChild(root, namespaceUri, 'headerFooter');
    const booleanFields = [
        ['differentOddEven', 'differentOddEven'],
        ['differentFirst', 'differentFirst'],
        ['scaleWithDocument', 'scaleWithDoc'],
        ['alignWithMargins', 'alignWithMargins'],
    ] as const;
    for (const [field, attribute] of booleanFields) {
        const value = edit[field];
        if (value !== undefined)
            setOoxmlAttribute(element, ooxmlName('', attribute, ''), value ? '1' : '0');
    }
    for (const field of HEADER_FOOTER_CONTENT_FIELDS) {
        const value = edit[field];
        if (value === undefined)
            continue;
        const current = firstOoxmlElement(element, namespaceUri, field);
        if (value === null) {
            if (current)
                element.children.splice(element.children.indexOf(current), 1);
            continue;
        }
        const raw = typeof value === 'string' ? value : serializeXlsxHeaderFooterContent(value);
        parseXlsxHeaderFooterContent(raw);
        const child = current ?? insertHeaderFooterChild(element, namespaceUri, field);
        child.children = raw ? [{ kind: 'text', value: raw }] : [];
    }
}
function setPageBreaks(root: OoxmlXmlElement, namespaceUri: string, axis: XlsxPageBreakAxis, edits: readonly XlsxPageBreakEdit[] | null): void {
    const kind = axis === 'row' ? 'rowBreaks' : 'colBreaks';
    const existing = firstOoxmlElement(root, namespaceUri, kind);
    if (edits === null) {
        if (existing)
            root.children.splice(root.children.indexOf(existing), 1);
        return;
    }
    const container = existing ?? insertWorksheetChild(root, namespaceUri, kind);
    container.attributes = [
        { name: ooxmlName('', 'count', ''), value: String(edits.length) },
        { name: ooxmlName('', 'manualBreakCount', ''), value: String(edits.filter(({ manual }) => manual === true).length) },
    ];
    container.children = edits.map((edit) => ooxmlElement(ooxmlName(container.name.prefix, 'brk', namespaceUri), [
        { name: ooxmlName('', 'id', ''), value: String(edit.id) },
        { name: ooxmlName('', 'min', ''), value: String(edit.min ?? 0) },
        { name: ooxmlName('', 'max', ''), value: String(edit.max ?? 0) },
        { name: ooxmlName('', 'man', ''), value: edit.manual ? '1' : '0' },
        { name: ooxmlName('', 'pt', ''), value: edit.pivotCreated ? '1' : '0' },
    ]));
}
function insertHeaderFooterChild(container: OoxmlXmlElement, namespaceUri: string, field: XlsxHeaderFooterContentField): OoxmlXmlElement {
    const child = ooxmlElement(ooxmlName(container.name.prefix, field, namespaceUri));
    const order = HEADER_FOOTER_CONTENT_FIELDS.indexOf(field);
    const insertionIndex = container.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && HEADER_FOOTER_CONTENT_FIELDS.indexOf(node.name.localName as XlsxHeaderFooterContentField) > order);
    container.children.splice(insertionIndex >= 0 ? insertionIndex : container.children.length, 0, child);
    return child;
}
function serializeXlsxHeaderFooterContent(edit: XlsxHeaderFooterContentEdit): string {
    if (!edit)
        throw new TypeError('XLSX header/footer content is required');
    const sections: XlsxHeaderFooterContentEdit['sections'] = edit.sections;
    if (!isList(sections))
        throw new TypeError('XLSX header/footer sections must be an array');
    return sections.map((section) => {
        const prefix = HEADER_FOOTER_CODE_BY_POSITION[section.position];
        if (!prefix || !isList(section.tokens))
            throw new TypeError('XLSX header/footer section is invalid');
        return `&${prefix}${section.tokens.map(serializeHeaderFooterToken).join('')}`;
    }).join('');
}
function serializeHeaderFooterToken(token: XlsxHeaderFooterToken): string {
    if (token.kind === 'text')
        return token.text.replaceAll('&', '&&');
    if (token.kind === 'field') {
        const code = HEADER_FOOTER_CODE_BY_FIELD[token.field];
        if (!code)
            throw new TypeError(`XLSX header/footer field is invalid: ${token.field}`);
        return `&${code}`;
    }
    if (token.kind === 'pageNumber') {
        if (!Number.isSafeInteger(token.offset))
            throw new TypeError('XLSX header/footer page number offset must be an integer');
        return `&P${token.offset === 0 ? '' : token.offset > 0 ? `+${token.offset}` : String(token.offset)}`;
    }
    if (token.kind === 'font') {
        if (token.name.includes('"') || token.style.includes('"'))
            throw new TypeError('XLSX header/footer font cannot contain a quote');
        return `&"${token.name},${token.style}"`;
    }
    if (token.kind === 'fontSize') {
        if (!Number.isFinite(token.points) || token.points < 0 || !/^\d+(?:\.\d+)?$/u.test(String(token.points))) {
            throw new TypeError('XLSX header/footer font size must be a non-negative decimal');
        }
        return `&${token.points}`;
    }
    if (token.kind === 'color') {
        if (token.color.kind === 'rgb') {
            if (!/^[0-9A-Fa-f]{6}$/u.test(token.color.rgb))
                throw new TypeError('XLSX header/footer RGB color is invalid');
            return `&K${token.color.rgb.toUpperCase()}`;
        }
        if (!/^[0-9A-Fa-f]{2}$/u.test(token.color.theme) || !/^[+-][0-9A-Fa-f]{3,4}$/u.test(token.color.tint)) {
            throw new TypeError('XLSX header/footer theme color is invalid');
        }
        return `&K${token.color.theme.toUpperCase()}${token.color.tint.toUpperCase()}`;
    }
    if (token.kind === 'toggle') {
        const code = HEADER_FOOTER_CODE_BY_FORMATTING[token.formatting];
        if (!code)
            throw new TypeError(`XLSX header/footer formatting toggle is invalid: ${token.formatting}`);
        return `&${code}`;
    }
    if (!token.code || token.code.length !== 1 || token.code === '&') {
        throw new TypeError('XLSX unsupported header/footer formatting code is invalid');
    }
    return `&${token.code}`;
}
function insertWorksheetChild(root: OoxmlXmlElement, namespaceUri: string, kind: XlsxWorksheetChildKind): OoxmlXmlElement {
    const element = ooxmlElement(ooxmlName(root.name.prefix, kind, namespaceUri));
    const desiredOrder = requireWorksheetChildOrder(kind);
    const insertionIndex = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desiredOrder);
    root.children.splice(insertionIndex >= 0 ? insertionIndex : root.children.length, 0, element);
    return element;
}
function validateEdit(edit: XlsxWorksheetPrintSettingsEdit): void {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.printOptions !== undefined && edit.printOptions !== null) {
        for (const field of PRINT_OPTION_FIELDS) {
            const value = edit.printOptions[field as keyof typeof edit.printOptions];
            if (value !== undefined && typeof value !== 'boolean') {
                throw new TypeError(`XLSX print option ${field} must be a boolean`);
            }
        }
    }
    if (edit.pageMargins !== undefined && edit.pageMargins !== null) {
        for (const field of PAGE_MARGIN_FIELDS) {
            const value = edit.pageMargins[field as keyof typeof edit.pageMargins];
            if (!Number.isFinite(value))
                throw new TypeError(`XLSX page margin ${field} must be finite`);
        }
    }
    if (edit.pageSetup !== undefined && edit.pageSetup !== null)
        validatePageSetupEdit(edit.pageSetup);
    if (edit.headerFooter !== undefined && edit.headerFooter !== null)
        validateHeaderFooterEdit(edit.headerFooter);
    if (edit.rowBreaks !== undefined && edit.rowBreaks !== null)
        validatePageBreakEdits(edit.rowBreaks, 'row');
    if (edit.columnBreaks !== undefined && edit.columnBreaks !== null)
        validatePageBreakEdits(edit.columnBreaks, 'column');
}
function validatePageBreakEdits(edits: readonly XlsxPageBreakEdit[], axis: XlsxPageBreakAxis): void {
    if (!isList(edits))
        throw new TypeError(`XLSX ${axis} breaks must be an array`);
    for (const edit of edits) {
        validateUnsignedInteger(edit.id, `${axis} break position`);
        validateUnsignedInteger(edit.min ?? 0, `${axis} break min`);
        validateUnsignedInteger(edit.max ?? 0, `${axis} break max`);
        const positionMaximum = axis === 'row' ? 1_048_575 : 16_383;
        const extentMaximum = axis === 'row' ? 16_383 : 1_048_575;
        if (edit.id > positionMaximum)
            throw new RangeError(`XLSX ${axis} break position is out of range: ${edit.id}`);
        if ((edit.min ?? 0) > (edit.max ?? 0) || (edit.max ?? 0) > extentMaximum) {
            throw new RangeError(`XLSX ${axis} break min/max range is invalid: ${edit.min ?? 0}:${edit.max ?? 0}`);
        }
        if (edit.manual !== undefined && typeof edit.manual !== 'boolean') {
            throw new TypeError(`XLSX ${axis} break manual flag must be a boolean`);
        }
        if (edit.pivotCreated !== undefined && typeof edit.pivotCreated !== 'boolean') {
            throw new TypeError(`XLSX ${axis} break pivot-created flag must be a boolean`);
        }
    }
}
function validateHeaderFooterEdit(edit: XlsxHeaderFooterEdit): void {
    for (const field of ['differentOddEven', 'differentFirst', 'scaleWithDocument', 'alignWithMargins']) {
        const value = edit[field as keyof typeof edit];
        if (value !== undefined && typeof value !== 'boolean') {
            throw new TypeError(`XLSX headerFooter ${field} must be a boolean`);
        }
    }
    for (const field of HEADER_FOOTER_CONTENT_FIELDS) {
        const value = edit[field];
        if (value !== undefined && value !== null) {
            parseXlsxHeaderFooterContent(typeof value === 'string' ? value : serializeXlsxHeaderFooterContent(value));
        }
    }
}
function validatePageSetupEdit(edit: XlsxPageSetupEdit): void {
    for (const field of PAGE_SETUP_UNSIGNED_FIELDS) {
        const value = edit[field];
        if (value !== undefined && value !== null)
            validateUnsignedInteger(value, `page setup ${field}`);
    }
    if (edit.paperSize != null && !isSheetPaperSize(edit.paperSize)) {
        throw new RangeError('XLSX page setup paperSize must be 1–47 or 50–118');
    }
    if (edit.scale !== undefined && edit.scale !== null && (edit.scale < 10 || edit.scale > 400)) {
        throw new TypeError('XLSX page setup scale must be between 10 and 400');
    }
    for (const field of PAGE_SETUP_BOOLEAN_FIELDS) {
        const value = edit[field];
        if (value !== undefined && value !== null && typeof value !== 'boolean') {
            throw new TypeError(`XLSX page setup ${field} must be a boolean`);
        }
    }
    validateOptionalEnum(edit.pageOrder, PAGE_ORDERS, 'pageOrder');
    validateOptionalEnum(edit.orientation, PAGE_ORIENTATIONS, 'orientation');
    validateOptionalEnum(edit.cellComments, PRINTED_CELL_COMMENTS, 'cellComments');
    validateOptionalEnum(edit.errors, PRINT_ERROR_HANDLING, 'errors');
    for (const field of PAGE_SETUP_MEASURE_FIELDS) {
        const value = edit[field];
        if (value !== undefined && value !== null)
            formatMeasure(value);
    }
    if (edit.printerSettingsRelationshipId !== undefined && edit.printerSettingsRelationshipId !== null
        && !/^[A-Za-z_][A-Za-z0-9_.-]*$/u.test(edit.printerSettingsRelationshipId)) {
        throw new TypeError('XLSX printer settings relationship id is invalid');
    }
}
function assertEmptyElement(element: OoxmlXmlElement, name: string): void {
    if (childOoxmlElements(element).length > 0)
        throw new Error(`XLSX ${name} must be empty`);
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true')
        return true;
    if (raw === '0' || raw === 'false')
        return false;
    throw new Error(`XLSX ${name} boolean is invalid: ${raw}`);
}
function requiredFiniteDouble(element: OoxmlXmlElement, name: string): number {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        throw new Error(`XLSX page margin ${name} is required`);
    const value = Number(raw);
    if (!Number.isFinite(value) || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(raw.trim()))
        throw new Error(`XLSX page margin ${name} must be a finite number: ${raw}`);
    return value;
}
function resolvePrinterSettingsRelationship(entries: OoxmlArchiveEntries, context: Readonly<{
    worksheetPart: string;
    relationshipAttributeNamespace: string;
    documentRelationshipNamespace: string;
  }>, relationshipId: string | undefined) {
    const relationships = readXlsxPackageGraph(entries).relationshipSets
        .find(({ sourcePart }) => sourcePart === context.worksheetPart)?.relationships ?? [];
    const expectedType = `${context.documentRelationshipNamespace}/printerSettings`;
    const printerRelationships = relationships.filter(({ type }) => type === expectedType);
    if (printerRelationships.length > 1) {
        throw new Error(`XLSX worksheet contains multiple printer settings relationships: ${context.worksheetPart}`);
    }
    const relationship = relationshipId === undefined
        ? printerRelationships[0]
        : relationships.find(({ id }) => id === relationshipId);
    if (relationshipId !== undefined && !relationship) {
        throw new Error(`XLSX printer settings relationship is missing: ${context.worksheetPart}#${relationshipId}`);
    }
    if (!relationship)
        return undefined;
    if (relationship.type !== expectedType) {
        throw new Error(`XLSX printer settings relationship type is invalid: ${relationship.type}`);
    }
    if (relationship.targetMode !== 'Internal') {
        throw new Error(`XLSX printer settings relationship must be internal: ${relationship.id}`);
    }
    if (!entries.has(relationship.resolvedTarget)) {
        throw new Error(`XLSX printer settings relationship target is missing: ${relationship.resolvedTarget}`);
    }
    return relationship;
}
function parsePageBreak(element: OoxmlXmlElement, stableSheetId: string, axis: XlsxPageBreakAxis, index: number): XlsxPageBreakModel {
    assertEmptyElement(element, 'brk');
    const position = unsignedAttribute(element, 'id', 0);
    const min = unsignedAttribute(element, 'min', 0);
    const max = unsignedAttribute(element, 'max', 0);
    const positionMaximum = axis === 'row' ? 1_048_575 : 16_383;
    const extentMaximum = axis === 'row' ? 16_383 : 1_048_575;
    if (position > positionMaximum)
        throw new Error(`XLSX ${axis} break position is out of range: ${position}`);
    if (min > max || max > extentMaximum)
        throw new Error(`XLSX ${axis} break min/max range is invalid: ${min}:${max}`);
    return Object.freeze({
        id: `${stableSheetId}:${axis}-break:${index}`,
        index,
        position,
        min,
        max,
        manual: booleanAttribute(element, 'man', false),
        pivotCreated: booleanAttribute(element, 'pt', false),
    });
}
function optionalMeasureProperty<Key extends 'paperHeight' | 'paperWidth'>(key: Key, element: OoxmlXmlElement): { [K in Key]?: XlsxPositiveUniversalMeasure } {
    const raw = getOoxmlAttribute(element, undefined, key);
    return raw === undefined ? {} : { [key]: parseMeasure(raw, key) } as Partial<Record<Key, XlsxPositiveUniversalMeasure>>;
}
function parseMeasure(raw: string, name: string): XlsxPositiveUniversalMeasure {
    const match = /^([0-9]+(?:\.[0-9]+)?)(mm|cm|in|pt|pc|pi)$/u.exec(raw);
    if (!match)
        throw new Error(`XLSX page setup ${name} measure is invalid: ${raw}`);
    const value = Number(match[1]);
    if (!Number.isFinite(value))
        throw new Error(`XLSX page setup ${name} measure is out of range: ${raw}`);
    return Object.freeze({ value, unit: match[2] }) as XlsxPositiveUniversalMeasure;
}
function formatMeasure(measure: XlsxPositiveUniversalMeasure): string {
    if (!measure || typeof measure !== 'object' || !Number.isFinite(measure.value) || measure.value < 0) {
        throw new TypeError('XLSX positive universal measure value must be a finite non-negative number');
    }
    if (!MEASURE_UNITS.includes(measure.unit))
        throw new TypeError(`XLSX universal measure unit is invalid: ${measure.unit}`);
    const lexical = String(measure.value);
    if (!/^[0-9]+(?:\.[0-9]+)?$/u.test(lexical)) {
        throw new TypeError(`XLSX universal measure value cannot be represented as a decimal: ${lexical}`);
    }
    return `${lexical}${measure.unit}`;
}
function unsignedAttribute(element: OoxmlXmlElement, name: string, fallback: number): number {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX page setup ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    validateUnsignedInteger(value, `page setup ${name}`);
    return value;
}
function scaleAttribute(element: OoxmlXmlElement): number {
    const value = unsignedAttribute(element, 'scale', 100);
    if (value < 10 || value > 400)
        throw new Error(`XLSX page setup scale must be between 10 and 400: ${value}`);
    return value;
}
function enumAttribute<Value extends string>(element: OoxmlXmlElement, name: string, values: readonly Value[], fallback: Value): Value {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (!values.includes(raw as Value))
        throw new Error(`XLSX page setup ${name} is invalid: ${raw}`);
    return raw as Value;
}
function validateUnsignedInteger(value: number, label: string): void {
    if (!Number.isSafeInteger(value) || value < 0 || value > 0xFFFF_FFFF) {
        throw new TypeError(`XLSX ${label} must be an unsigned 32-bit integer`);
    }
}
function validateOptionalEnum<Value extends string>(value: Value | null | undefined, values: readonly Value[], name: string): void {
    if (value !== undefined && value !== null && !values.includes(value)) {
        throw new TypeError(`XLSX page setup ${name} is invalid: ${value}`);
    }
}
function setNullableAttribute(element: OoxmlXmlElement, name: string, value: string | number | null | undefined): void {
    if (value !== undefined)
        setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : String(value));
}
const PRINT_OPTION_FIELDS = Object.freeze([
    'horizontalCentered', 'verticalCentered', 'headings', 'gridLines', 'gridLinesSet',
]);
const PAGE_MARGIN_FIELDS = Object.freeze(['left', 'right', 'top', 'bottom', 'header', 'footer']);
const MEASURE_UNITS = Object.freeze(['mm', 'cm', 'in', 'pt', 'pc', 'pi']);
const PAGE_ORDERS = Object.freeze(['downThenOver', 'overThenDown'] as const);
const PAGE_ORIENTATIONS = Object.freeze(['default', 'portrait', 'landscape'] as const);
const PRINTED_CELL_COMMENTS = Object.freeze(['none', 'asDisplayed', 'atEnd'] as const);
const PRINT_ERROR_HANDLING = Object.freeze(['displayed', 'blank', 'dash', 'NA'] as const);
const PAGE_SETUP_UNSIGNED_FIELDS = Object.freeze([
    'paperSize', 'scale', 'firstPageNumber', 'fitToWidth', 'fitToHeight',
    'horizontalDpi', 'verticalDpi', 'copies',
] as const);
const PAGE_SETUP_BOOLEAN_FIELDS = Object.freeze([
    'usePrinterDefaults', 'blackAndWhite', 'draft', 'useFirstPageNumber',
] as const);
const PAGE_SETUP_ENUM_FIELDS = Object.freeze(['pageOrder', 'orientation', 'cellComments', 'errors'] as const);
const PAGE_SETUP_MEASURE_FIELDS = Object.freeze(['paperHeight', 'paperWidth'] as const);
const HEADER_FOOTER_CONTENT_FIELDS = Object.freeze([
    'oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter',
] as const);
const HEADER_FOOTER_POSITION_BY_CODE: Readonly<Record<string, XlsxHeaderFooterPosition | undefined>> = Object.freeze({
    L: 'left', C: 'center', R: 'right',
});
const HEADER_FOOTER_CODE_BY_POSITION: Readonly<Record<XlsxHeaderFooterPosition, string>> = Object.freeze({
    left: 'L', center: 'C', right: 'R',
});
const HEADER_FOOTER_FIELD_BY_CODE: Readonly<Record<string, XlsxHeaderFooterField | undefined>> = Object.freeze({
    A: 'sheetName', D: 'date', F: 'fileName', G: 'picture', N: 'totalPages', T: 'time', Z: 'filePath',
});
const HEADER_FOOTER_CODE_BY_FIELD: Readonly<Record<XlsxHeaderFooterField, string>> = Object.freeze({
    sheetName: 'A', date: 'D', fileName: 'F', picture: 'G', totalPages: 'N', time: 'T', filePath: 'Z',
});
const HEADER_FOOTER_FORMATTING_BY_CODE: Readonly<Record<string, XlsxHeaderFooterFormatting | undefined>> = Object.freeze({
    B: 'bold', E: 'doubleUnderline', H: 'shadow', I: 'italic', O: 'outline', S: 'strikethrough',
    U: 'singleUnderline', X: 'superscript', Y: 'subscript',
});
const HEADER_FOOTER_CODE_BY_FORMATTING: Readonly<Record<XlsxHeaderFooterFormatting, string>> = Object.freeze({
    bold: 'B', doubleUnderline: 'E', shadow: 'H', italic: 'I', outline: 'O', strikethrough: 'S',
    singleUnderline: 'U', superscript: 'X', subscript: 'Y',
});
