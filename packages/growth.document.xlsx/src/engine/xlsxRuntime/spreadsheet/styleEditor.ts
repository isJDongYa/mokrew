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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import type { XlsxPackageInspection } from './spreadsheetTypes.js';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { checkRangeStyleInput } from '../ast/rangeStyle.js';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { cloneOoxmlNode, childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { XLSX_BUILTIN_NUMBER_FORMATS, parseXlsxNumberFormat } from './numberFormat.js';
import {
    XLSX_BORDER_STYLE_VALUES,
    XLSX_FILL_PATTERN_VALUES,
    XLSX_FONT_SCHEME_VALUES,
    XLSX_FONT_UNDERLINE_VALUES,
    XLSX_FONT_VERTICAL_ALIGNMENT_VALUES,
    XLSX_GRADIENT_TYPE_VALUES,
    XLSX_HORIZONTAL_ALIGNMENT_VALUES,
    XLSX_VERTICAL_ALIGNMENT_VALUES,
    parseXlsxStylesModel,
    resolveXlsxCellFormat,
    validateXlsxTextRotation,
    xlsxPresetCellStyles,
} from './styles.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { selectedSheetData, ensureXlsxCell, ensureXlsxRow, updateXlsxWorksheetDimension } from './worksheetGridXml.js';

import type { Border, Color, Fill, Font, Format, StylesModel } from './styles.js';
import { isList } from './array.js';

type NullableFields<T> = {[K in keyof T]?:T[K]|null};
type Alignment = NonNullable<Format['alignment']>;
type Protection = NonNullable<Format['protection']>;
type RangeStyleEdit = {
    kind?:string;sheetId?:string;range?:string;additionalRanges?:readonly string[];
    source?:{cell:string;sheetId?:string;range?:string};style?:CellStyleEdit|null;replace?:boolean;
};
export type CellStyleEdit = {
    namedStyle?:string; font?:NullableFields<Font>; fill?:Partial<Fill>; border?:Partial<Border>;
    numberFormat?:string|null; alignment?:NullableFields<Alignment>;protection?:Partial<Protection>;
    quotePrefix?:boolean;pivotButton?:boolean;
};
type ConditionalStyle = {sourceId?:number;font?:Font;fill?:Fill};
const STYLES_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml';
const STYLE_ORDER = new Map([
    ['numFmts', 0], ['fonts', 1], ['fills', 2], ['borders', 3], ['cellStyleXfs', 4],
    ['cellXfs', 5], ['cellStyles', 6], ['dxfs', 7], ['tableStyles', 8], ['colors', 9], ['extLst', 10],
]);
const MAX_RANGE_STYLE_CELLS = 1_000_000;

// Create each theme-relative query preset once per workbook. Existing style
// definitions belong to the document and are never replaced by an import.
export function ensureLocalQueryTableStyle(entries: Map<string, Uint8Array>, variant='basic') {
    const inspection=inspectXlsxPackage(entries), ns=inspection.profile.spreadsheetml;
    const part=inspection.parts.styles ?? createStylesPart(entries,inspection);
    if (!inspection.parts.styles) ensureBaseline(entries,part,ns);
    const document=readXlsxPartTree(entries,part);
    const root=firstOoxmlElement(document,ns,'styleSheet');
    if (!root) throw new Error('Missing XLSX style sheet');
    const collection=ensureContainer(root,ns,'tableStyles');
    const pivot=variant==='pivot';
    const name=pivot?'PivotStylePreset2_Accent1':variant==='sorted'?'TableStylePreset4_Accent1':'TableStylePreset3_Accent1';
    const existing=childOoxmlElements(collection,ns,'tableStyle').find(node=>
        getOoxmlAttribute(node,'','name')?.toLowerCase()===name.toLowerCase());
    if(existing)return getOoxmlAttribute(existing,'','name');
    const dxfs=ensureContainer(root,ns,'dxfs');
    const start=childOoxmlElements(dxfs,ns,'dxf').length;
    const el=(key: string,attrs: Record<string, unknown>={},children: OoxmlXmlNode[]=[])=>ooxmlElement(ooxmlName(root.name.prefix,key,ns),
        Object.entries(attrs).map(([k,value])=>({name:ooxmlName('',k,''),value:String(value)})),children);
    const font=(theme: number,bold=false)=>el('font',{},[...(bold?[el('b',{val:1})]:[]),el('color',{theme})]);
    const fill=(tint?: number)=>el('fill',{},[el('patternFill',{patternType:'solid'},['fgColor','bgColor'].map(
        key=>el(key,{theme:4,...(tint?{tint}:{})})))]);
    const edge=(key: string,style='thin',tint?: number)=>el(key,{style},[el('color',{theme:4,...(tint?{tint}:{})})]);
    const strict=ns===OOXML_NAMESPACE.strictSpreadsheetml;
    const light=0.799981688894314,medium=0.599993896298105,line=0.399975585192419;
    const white=(key: string,style='thin')=>el(key,{style},[el('color',{theme:0})]);
    const border=(...edges: OoxmlXmlElement[])=>el('border',{},edges);
    const regions:[string,...OoxmlXmlElement[]][]=pivot?[
        ['headerRow',font(1,true),fill(light),border(edge('bottom','thin',line))],
        ['totalRow',font(1,true),fill(light),border(edge('top','thin',line),edge('bottom','thin',line))],
        ['firstRowStripe',fill(light)],['firstColumnStripe',fill(light)],
        ['firstSubtotalRow',font(1,true),border(edge('top'),edge('bottom'))],
        ['secondSubtotalRow',font(1,true)],
        ['firstRowSubheading',font(1),border(edge('bottom','thin',line))],
        ['secondRowSubheading',font(1)],
        ['pageFieldLabels',el('font',{},[el('b',{val:1})]),fill(light),border(edge('bottom','thin',line))],
        ['pageFieldValues',fill(light),border(edge('bottom','thin',line))],
    ]:variant==='sorted'?[
        ['wholeTable',font(1),fill(light),border(white('vertical'),white('horizontal'))],
        ['headerRow',font(0,true),fill(),border(white('bottom','thick'))],
        ['totalRow',font(1,true),fill(light),border(white('top','thick'),el('vertical'),el('horizontal'))],
        ['firstColumn',font(0,true),fill()],['lastColumn',font(0,true),fill()],
        ['firstRowStripe',fill(medium)],['firstColumnStripe',fill(medium)],
    ]:[
        ['wholeTable',font(1),el('border',{},[edge(strict?'start':'left'),edge(strict?'end':'right'),
            edge('top'),edge('bottom'),edge('horizontal','thin',0.399975585192419)])],
        ['headerRow',font(0,true),fill()],
        ['totalRow',font(1,true),el('border',{},[edge('top','double')])],
        ['firstColumn',font(1,true)],['lastColumn',font(1,true)],
        ['firstRowStripe',fill(0.799981688894314)],['firstColumnStripe',fill(0.799981688894314)],
    ];
    const style=el('tableStyle',{name,...(pivot?{table:0}:{pivot:0}),count:regions.length});
    for(const [index,[type,...properties]] of regions.entries()){
        dxfs.children.push(el('dxf',{},properties));
        style.children.push(el('tableStyleElement',{type,dxfId:start+index}));
    }
    collection.children.push(style);
    synchronizeCount(dxfs,ns,'dxf');
    synchronizeCount(collection,ns,'tableStyle');
    writeXlsxPartTree(entries,part,document);
    return name;
}

export function appendXlsxConditionalStyle(entries: Map<string, Uint8Array>, index: number | undefined | null, style: ConditionalStyle) {
    let inspection = inspectXlsxPackage(entries);
    const namespaceUri = inspection.profile.spreadsheetml;
    const partPath = inspection.parts.styles ?? createStylesPart(entries, inspection);
    if (!inspection.parts.styles) ensureBaseline(entries, partPath, namespaceUri);
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find(node => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'styleSheet') {
        throw new Error(`XLSX style sheet root is invalid: ${partPath}`);
    }
    const collection = ensureContainer(root, namespaceUri, 'dxfs');
    const formats = childOoxmlElements(collection, namespaceUri, 'dxf');
    if (formats.length !== index) {
        throw new Error('XLSX differential formatting style indices have changed');
    }
    const prefix = root.name.prefix;
    const original = style.sourceId === undefined ? undefined : formats[style.sourceId];
    if (!original && style.sourceId !== undefined) throw new Error('XLSX source differential style is missing');
    const dxf = original ? structuredClone(original) : ooxmlElement(ooxmlName(prefix, 'dxf', namespaceUri));
    if (style.font) {
        let font = firstOoxmlElement(dxf, namespaceUri, 'font');
        if (!font) {
            font = ooxmlElement(ooxmlName(prefix, 'font', namespaceUri));
            dxf.children.unshift(font);
        }
        const order = ['b','i','strike','condense','extend','outline','shadow','u','vertAlign','sz','color','name','family','charset','scheme'];
        for (const [property, childName] of [['bold','b'], ['italic','i'], ['strike','strike']] as const) {
            if (style.font[property] === undefined) continue;
            setOrderedChild(font, namespaceUri, ooxmlElement(ooxmlName(prefix, childName, namespaceUri),
                style.font[property] ? [] : [attribute('val', '0')]), order);
        }
        if (style.font.underline) setOrderedChild(font, namespaceUri, valueElement(prefix, namespaceUri, 'u', style.font.underline), order);
        if (style.font.color) setOrderedChild(font, namespaceUri, createColor(prefix, namespaceUri, 'color', style.font.color), order);
    }
    if (style.fill) setOrderedChild(dxf, namespaceUri, createFill(prefix, namespaceUri, style.fill),
        ['font','numFmt','fill','alignment','border','protection','extLst']);
    collection.children.push(dxf);
    synchronizeCount(collection, namespaceUri, 'dxf');
    writeXlsxPartTree(entries, partPath, document);
    parseXlsxStylesModel(entries);
}

export function insertXlsxDifferentialStyleXml(entries: Map<string, Uint8Array>, xml: string) {
    const inspection = inspectXlsxPackage(entries);
    const ns = inspection.profile.spreadsheetml;
    const partPath = inspection.parts.styles ?? createStylesPart(entries, inspection);
    if (!inspection.parts.styles) ensureBaseline(entries, partPath, ns);
    const document = readXlsxPartTree(entries, partPath);
    const root = firstOoxmlElement(document, ns, 'styleSheet');
    const copied = firstOoxmlElement(parseOoxmlXml(xml, 'differential style'), ns, 'dxf');
    if (!root || !copied) throw new Error('无法读取复制的差异样式。');
    const collection = ensureContainer(root, ns, 'dxfs');
    const index = childOoxmlElements(collection, ns, 'dxf').length;
    collection.children.push(copied);
    synchronizeCount(collection, ns, 'dxf');
    writeXlsxPartTree(entries, partPath, document);
    return index;
}

function setOrderedChild(parent: OoxmlXmlElement, namespaceUri: string, replacement: OoxmlXmlElement, order: string[]) {
    const localName = replacement.name.localName;
    const existing = firstOoxmlElement(parent, namespaceUri, localName);
    if (existing) {
        parent.children.splice(parent.children.indexOf(existing), 1, replacement);
        return;
    }
    const rank = order.indexOf(localName);
    const index = parent.children.findIndex(node => node.kind === 'element' && node.name.namespaceUri === namespaceUri
        && order.indexOf(node.name.localName) > rank);
    parent.children.splice(index < 0 ? parent.children.length : index, 0, replacement);
}

export function applyXlsxRangeStyleEdit(entries: Map<string, Uint8Array>, edit: RangeStyleEdit) {
    const ranges = validateEdit(edit);
    const size = ranges.reduce((total, { start, end }) =>
        total + (end.row - start.row + 1) * (end.column - start.column + 1), 0);
    if (size > MAX_RANGE_STYLE_CELLS)
        throw new RangeError(`XLSX range style edit exceeds ${MAX_RANGE_STYLE_CELLS} cells: ${edit.range}`);
    const before = snapshotXlsxPartState(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet' || sheet.capabilities.content !== 'grid-read-write')
        throw new Error(`XLSX ${sheet.kind} ${sheet.name} does not expose an editable cell grid`);
    const inspection = inspectXlsxPackage(entries);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet')
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    const sheetData = selectedSheetData(root, inspection.profile.spreadsheetml);
    if (!sheetData)
        throw new Error(`XLSX worksheet has no sheetData: ${sheet.partPath}`);
    const worksheet = parseXlsxWorksheetModel(entries, sheet.id);
    let copyStyle: ((rowOffset: number, columnOffset: number) => number | undefined) | undefined;
    if (edit.source) {
        const sourceSheetId = edit.source.sheetId ?? sheet.id;
        const sourceSheet = sourceSheetId === sheet.id ? worksheet : parseXlsxWorksheetModel(entries, sourceSheetId);
        const location = parseXlsxCellReference(edit.source.cell);
        const {start,end} = edit.source.range === undefined ? {start:location,end:location}
            : parseXlsxCellRangeReference(edit.source.range);
        const height = end.row-start.row+1, width = end.column-start.column+1;
        const formats = new Map<string,number>();
        copyStyle = (rowOffset: number,columnOffset: number) => {
            const row = start.row + rowOffset % height, column = start.column + columnOffset % width;
            const reference = formatXlsxCellReference({row,column});
            if (!formats.has(reference)) formats.set(reference,sourceSheet.cellPresentations.get(reference)?.effectiveStyleIndex
                ?? sourceSheet.rows.find(item => item.index === row && item.customFormat)?.styleIndex
                ?? sourceSheet.columnRanges.find(range => range.min <= column && column <= range.max)?.styleIndex
                ?? 0);
            return formats.get(reference);
        };
    }
    const formattedRows = new Map(worksheet.rows.filter(row => row.customFormat).map(row => [row.index, row.styleIndex]));
    const styleIndexes = new Map<string|number,number>();
    const clearFormats = edit.style === null ? parseXlsxStylesModel(entries) : undefined;
    const clearNamed = new Map(clearFormats?.namedStyles.filter(style => style.builtinId !== 0 && style.xfId !== 0)
        .map(style => [style.xfId, style.name]));
    for (const range of ranges) {
        for (let rowIndex = range.start.row; rowIndex <= range.end.row; rowIndex += 1) {
            let row: OoxmlXmlElement;
            for (let column = range.start.column; column <= range.end.column; column += 1) {
                const reference = formatXlsxCellReference({ row: rowIndex, column });
                const presentation = worksheet.cellPresentations.get(reference);
                if (edit.style === null && presentation?.styleSource.cell === undefined) continue;
                row ??= ensureXlsxRow(sheetData, inspection.profile.spreadsheetml, rowIndex);
                const cell = ensureXlsxCell(row, inspection.profile.spreadsheetml, { row: rowIndex, column });
                const baseStyleIndex = presentation?.effectiveStyleIndex
                    ?? formattedRows.get(rowIndex)
                    ?? worksheet.columnRanges.find(range => range.min <= column && column <= range.max)?.styleIndex
                    ?? 0;
                let styleIndex = copyStyle?.(rowIndex-range.start.row,column-range.start.column);
                const namedId = clearFormats?.cellFormats[baseStyleIndex]?.xfId;
                const retainedName = namedId===undefined ? undefined : clearNamed.get(namedId);
                if (retainedName) {
                    if (!styleIndexes.has(retainedName)) styleIndexes.set(retainedName, ensureXlsxCellStyle(entries, { namedStyle: retainedName }, baseStyleIndex));
                    styleIndex = styleIndexes.get(retainedName);
                }
                if (!edit.source && edit.style) {
                    const base = edit.replace === true ? 0 : baseStyleIndex;
                    if (!styleIndexes.has(base))
                        styleIndexes.set(base, ensureXlsxCellStyle(entries, edit.style, base));
                    styleIndex = styleIndexes.get(base);
                }
                setOoxmlAttribute(cell, ooxmlName('', 's', ''), styleIndex === undefined ? undefined : String(styleIndex));
            }
        }
    }
    updateXlsxWorksheetDimension(root, sheetData, inspection.profile.spreadsheetml);
    writeXlsxPartTree(entries, sheet.partPath, document);
    return Object.freeze(diffXlsxPartState(before, entries));
}

function readCellStyles(entries: Map<string, Uint8Array>) {
    const styles = parseXlsxStylesModel(entries);
    if (!styles) throw new Error('Missing XLSX style sheet');
    return styles;
}
export function ensureXlsxCellStyle(entries: Map<string, Uint8Array>, input: CellStyleEdit, baseStyleIndex = 0) {
    let inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.styles ?? createStylesPart(entries, inspection);
    inspection = inspectXlsxPackage(entries);
    ensureBaseline(entries, partPath, inspection.profile.spreadsheetml);
    let styles = readCellStyles(entries);
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    const namespaceUri = inspection.profile.spreadsheetml;
    if (!root) throw new Error('Missing XLSX style sheet');
    const prefix = root.name.prefix;
    const sourceBase = styles.cellFormats[baseStyleIndex] ?? styles.cellFormats[0];
    if(!sourceBase)throw new Error('XLSX cellXfs baseline is missing');
    const selectedNamedStyle = input.namedStyle === undefined
        ? undefined
        : resolveNamedStyle(styles, input.namedStyle) ?? importPresetCellStyle(root, namespaceUri, styles, input.namedStyle);
    if (selectedNamedStyle && 'presetBase' in selectedNamedStyle) {
        writeXlsxPartTree(entries, partPath, document);
        styles = readCellStyles(entries);
    }
    const namedBase = selectedNamedStyle
        ? styles.cellStyleFormats[selectedNamedStyle.xfId]
        : undefined;
    // Title and Total change the text or border. Keep each target's own
    // number format when the built-in style supplies no formatting code.
    const decorate = namedBase && (selectedNamedStyle?.builtinId===15||selectedNamedStyle?.builtinId===25)
        && !('customBuiltin' in selectedNamedStyle&&selectedNamedStyle.customBuiltin) && !namedBase.numFmtId && namedBase.applyNumberFormat !== true;
    const previous = decorate ? resolveXlsxCellFormat(styles, baseStyleIndex) : undefined;
    const base = namedBase && selectedNamedStyle ? {
        ...namedBase,
        xfId: selectedNamedStyle.xfId,
        numFmtId: previous?.numFmtId ?? namedBase.numFmtId,
        applyNumberFormat: previous !== undefined && previous.numFmtId !== namedBase.numFmtId,
        applyFont: false,
        ...(previous && namedBase.applyFill === false && {fillId: previous.fillId}),
        applyFill: !!previous && namedBase.applyFill === false && previous.fillId !== namedBase.fillId,
        applyBorder: false,
        applyAlignment: false,
        applyProtection: false,
    } : sourceBase;
    const effective = namedBase ?? resolveXlsxCellFormat(styles, baseStyleIndex);
    const font = input.font === undefined ? undefined : normalizedFont(mergeStylePatch<NullableFields<Font>>(styles.fonts[effective.fontId], input.font));
    const baseFill = styles.fills[effective.fillId];
    const fillKind = input.fill?.kind ?? (input.fill?.pattern ? 'pattern' : baseFill?.kind);
    const fill = input.fill === undefined ? undefined : normalizedFill(mergeStylePatch(
        fillKind === baseFill?.kind ? baseFill : undefined, omitUndefined({ ...input.fill, kind: fillKind }),
    ));
    const border = input.border === undefined ? undefined : patchedBorder(styles.borders[effective.borderId], input.border, namespaceUri);
    const fontId = font === undefined ? base.fontId : ensureResource(root, namespaceUri, 'fonts', 'font', styles.fonts, font, createFont);
    const fillId = fill === undefined ? base.fillId : ensureResource(root, namespaceUri, 'fills', 'fill', styles.fills, fill, createFill);
    const borderId = border === undefined ? base.borderId : ensureResource(root, namespaceUri, 'borders', 'border', styles.borders, border, createBorder);
    const numFmtId = input.numberFormat === undefined ? base.numFmtId : ensureNumberFormat(root, namespaceUri, styles, input.numberFormat);
    const alignment = input.alignment === undefined ? base.alignment : normalizedAlignment(mergeStylePatch<NullableFields<Alignment>>(effective.alignment, input.alignment));
    const protection = input.protection === undefined ? base.protection : normalizedProtection(mergeStylePatch(effective.protection, input.protection));
    const candidate = {
        numFmtId, fontId, fillId, borderId, xfId: base.xfId ?? 0,
        ...optionalProperty('applyNumberFormat', input.numberFormat !== undefined ? true : base.applyNumberFormat),
        ...optionalProperty('applyFont', input.font !== undefined ? true : base.applyFont),
        ...optionalProperty('applyFill', input.fill !== undefined ? true : base.applyFill),
        ...optionalProperty('applyBorder', input.border !== undefined ? true : base.applyBorder),
        ...optionalProperty('applyAlignment', input.alignment !== undefined ? true : base.applyAlignment),
        ...optionalProperty('applyProtection', input.protection !== undefined ? true : base.applyProtection),
        ...(sourceBase.cellControl?{cellControl:sourceBase.cellControl}:{}),
        quotePrefix: input.quotePrefix ?? base.quotePrefix, pivotButton: input.pivotButton ?? base.pivotButton,
        ...(alignment ? { alignment } : {}),
        ...(protection ? { protection } : {}),
    };
    if (writeXlsxPartTree(entries, partPath, document)) {
        styles = readCellStyles(entries);
    }
    const existing = styles.cellFormats.find((format) => canonicalKey(stripIndex(format)) === canonicalKey(candidate));
    if (existing && 'index' in existing && typeof existing.index==='number')
        return existing.index;
    const latestDocument = readXlsxPartTree(entries, partPath);
    const latestRoot = latestDocument.children.find((node) => node.kind === 'element');
    if (!latestRoot) throw new Error('Missing XLSX style sheet');
    const cellXfs = ensureContainer(latestRoot, namespaceUri, 'cellXfs');
    const xf=createFormat(prefix,namespaceUri,candidate);
    if (sourceBase.cellControl) {
        const original=itemAt(childOoxmlElements(cellXfs,namespaceUri,'xf'), baseStyleIndex);
        const list=firstOoxmlElement(original,namespaceUri,'extLst');
        if (list) xf.children.push(cloneOoxmlNode(list));
    }
    cellXfs.children.push(xf);
    synchronizeCount(cellXfs, namespaceUri, 'xf');
    writeXlsxPartTree(entries, partPath, latestDocument);
    return styles.cellFormats.length;
}

function resolveNamedStyle(styles: StylesModel, name: string) {
    if (typeof name !== 'string' || !name.trim() || name.length > 255)
        throw new TypeError('XLSX named style must contain 1 to 255 characters');
    const normalized = name.trim().toLocaleLowerCase('und');
    return styles.namedStyles.find((candidate) => candidate.name.toLocaleLowerCase('und') === normalized);
}

function importPresetCellStyle(root: OoxmlXmlElement, namespaceUri: string, target:StylesModel, name: string) {
    const preset = xlsxPresetCellStyles().get(name.trim().toLocaleLowerCase('und'));
    if (!preset) throw new Error(`XLSX named style was not found: ${name}`);
    const { parent, styles } = preset;
    const formatCode=styles.numberFormats.get(parent.numFmtId);
    const { xfId: _xfId, ...parentProperties } = parent;
    const resources = { ...parentProperties,
        fontId: ensureResource(root, namespaceUri, 'fonts', 'font', target.fonts, normalizedFont(stripIndex(itemAt(styles.fonts, parent.fontId))), createFont),
        fillId: ensureResource(root, namespaceUri, 'fills', 'fill', target.fills, normalizedFill(stripIndex(itemAt(styles.fills, parent.fillId))), createFill),
        borderId: ensureResource(root, namespaceUri, 'borders', 'border', target.borders, patchedBorder({}, stripIndex(itemAt(styles.borders, parent.borderId)), namespaceUri), createBorder),
        numFmtId: formatCode !== undefined
            ? ensureNumberFormat(root, namespaceUri, target, formatCode) : parent.numFmtId,

    };
    const xfId = target.cellStyleFormats.length;
    const baseFormats = ensureContainer(root, namespaceUri, 'cellStyleXfs');
    baseFormats.children.push(createFormat(root.name.prefix, namespaceUri, resources));
    synchronizeCount(baseFormats, namespaceUri, 'xf');
    const cellStyles = ensureContainer(root, namespaceUri, 'cellStyles');
    cellStyles.children.push(ooxmlElement(ooxmlName(root.name.prefix, 'cellStyle', namespaceUri), [
        attribute('name', preset.name), attribute('xfId', String(xfId)), attribute('builtinId', String(preset.builtinId)),
        ...optionalAttribute('iLevel', preset.outlineLevel),
    ]));
    synchronizeCount(cellStyles, namespaceUri, 'cellStyle');
    return { xfId, builtinId:preset.builtinId, presetBase: true };
}

function isStyleObject(value:unknown):value is Record<string,unknown> {
    return !!value && typeof value==='object' && !isList(value);
}

function mergeStylePatch<T extends object>(base:T|undefined, patch:Partial<T>) {
    const output = { ...stripIndex(base ?? {}), ...patch };
    if (isStyleObject(base) && isStyleObject(patch)) {
        for (const [key, value] of Object.entries(patch)) {
            if (!isStyleObject(value)) continue;
            // A color source and its tint belong together.
            if (['color','foreground','background'].includes(key) && value.kind) continue;
            const previous = base[key];
            if (isStyleObject(previous)) Object.assign(output,{[key]:{...previous,...value}});
        }
    }
    return output;
}

function ensureBaseline(entries: Map<string, Uint8Array>, partPath: string, namespaceUri: string) {
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'styleSheet')
        throw new Error(`XLSX style sheet root is invalid: ${partPath}`);
    const prefix = root.name.prefix;
    const fonts = ensureContainer(root, namespaceUri, 'fonts');
    if (childOoxmlElements(fonts, namespaceUri, 'font').length === 0)
        fonts.children.push(createFont(prefix, namespaceUri, normalizedFont(undefined)));
    synchronizeCount(fonts, namespaceUri, 'font');
    const fills = ensureContainer(root, namespaceUri, 'fills');
    const fillElements = childOoxmlElements(fills, namespaceUri, 'fill');
    if (fillElements.length === 0)
        fills.children.push(createFill(prefix, namespaceUri, normalizedFill(undefined)));
    if (childOoxmlElements(fills, namespaceUri, 'fill').length === 1)
        fills.children.push(createFill(prefix, namespaceUri, { kind: 'pattern', pattern: 'gray125' }));
    synchronizeCount(fills, namespaceUri, 'fill');
    const borders = ensureContainer(root, namespaceUri, 'borders');
    if (childOoxmlElements(borders, namespaceUri, 'border').length === 0)
        borders.children.push(createBorder(prefix, namespaceUri, normalizedBorder(undefined)));
    synchronizeCount(borders, namespaceUri, 'border');
    const baseFormat = { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0, applyNumberFormat: false,
        applyFont: false, applyFill: false, applyBorder: false, applyAlignment: false, applyProtection: false,
        quotePrefix: false, pivotButton: false };
    const cellStyleXfs = ensureContainer(root, namespaceUri, 'cellStyleXfs');
    if (childOoxmlElements(cellStyleXfs, namespaceUri, 'xf').length === 0)
        cellStyleXfs.children.push(createFormat(prefix, namespaceUri, omitUndefined({ ...baseFormat, xfId: undefined })));
    synchronizeCount(cellStyleXfs, namespaceUri, 'xf');
    const cellXfs = ensureContainer(root, namespaceUri, 'cellXfs');
    if (childOoxmlElements(cellXfs, namespaceUri, 'xf').length === 0)
        cellXfs.children.push(createFormat(prefix, namespaceUri, baseFormat));
    synchronizeCount(cellXfs, namespaceUri, 'xf');
    const cellStyles = ensureContainer(root, namespaceUri, 'cellStyles');
    if (childOoxmlElements(cellStyles, namespaceUri, 'cellStyle').length === 0) {
        cellStyles.children.push(ooxmlElement(ooxmlName(prefix, 'cellStyle', namespaceUri), [
            attribute('name', 'Normal'), attribute('xfId', '0'), attribute('builtinId', '0'),
        ]));
    }
    synchronizeCount(cellStyles, namespaceUri, 'cellStyle');
    writeXlsxPartTree(entries, partPath, document);
}

function ensureResource<T>(root: OoxmlXmlElement, namespaceUri: string, containerName: string, childName: string, resources: readonly object[], candidate:T, factory: (prefix:string,ns:string,model:T)=>OoxmlXmlElement) {
    const existing = resources.find((resource) => canonicalKey(stripIndex(resource)) === canonicalKey(candidate));
    if (existing && 'index' in existing && typeof existing.index==='number')
        return existing.index;
    const container = ensureContainer(root, namespaceUri, containerName);
    container.children.push(factory(root.name.prefix, namespaceUri, candidate));
    synchronizeCount(container, namespaceUri, childName);
    return resources.length;
}

function ensureNumberFormat(root: OoxmlXmlElement, namespaceUri: string, styles: StylesModel, formatCode: string|null) {
    if (formatCode === undefined || formatCode === null || formatCode === 'General')
        return 0;
    if (typeof formatCode !== 'string' || !formatCode || formatCode.length > 255)
        throw new TypeError('XLSX number format must contain 1 to 255 characters');
    parseXlsxNumberFormat(formatCode);
    for (const [id, code] of XLSX_BUILTIN_NUMBER_FORMATS) {
        if (code === formatCode)
            return id;
    }
    for (const [id, code] of styles.numberFormats) {
        if (code === formatCode)
            return id;
    }
    let id = 164;
    const used = new Set([...styles.numberFormats.keys(), ...XLSX_BUILTIN_NUMBER_FORMATS.keys()]);
    while (used.has(id))
        id += 1;
    const container = ensureContainer(root, namespaceUri, 'numFmts');
    container.children.push(ooxmlElement(ooxmlName(root.name.prefix, 'numFmt', namespaceUri), [attribute('numFmtId', String(id)), attribute('formatCode', formatCode)]));
    synchronizeCount(container, namespaceUri, 'numFmt');
    return id;
}

function createStylesPart(entries: Map<string, Uint8Array>, inspection: XlsxPackageInspection) {
    const directory = path.posix.dirname(inspection.parts.workbook);
    let index = 1;
    let partPath = path.posix.join(directory, 'styles.xml');
    while (entries.has(partPath)) {
        partPath = path.posix.join(directory, 'styles', `styles${index++}.xml`);
    }
    writeXlsxTemplatePart(entries, partPath, `<styleSheet xmlns="${inspection.profile.spreadsheetml}"/>`);
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: STYLES_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    const packageModel = readXlsxPackageGraph(entries);
    const relationships = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === inspection.parts.workbook)?.relationships ?? [];
    const ids = new Set(relationships.map(({ id }) => id));
    let relationshipId = 'rStyles';
    let suffix = 1;
    while (ids.has(relationshipId))
        relationshipId = `rStyles${suffix++}`;
    updateOoxmlRelationships(entries, inspection.parts.workbook, { upsert: [{
        id: relationshipId,
        type: `${inspection.profile.documentRelationships}/styles`,
        target: path.posix.relative(directory, partPath),
        targetMode: 'Internal',
    }] }, xlsxPartDrafts(entries));
    return partPath;
}

function ensureContainer(root: OoxmlXmlElement, namespaceUri: string, localName: string) {
    const existing = firstOoxmlElement(root, namespaceUri, localName);
    if (existing)
        return existing;
    const container = ooxmlElement(ooxmlName(root.name.prefix, localName, namespaceUri));
    const order = STYLE_ORDER.get(localName) ?? Number.MAX_SAFE_INTEGER;
    const insertion = root.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri
        && (STYLE_ORDER.get(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(insertion < 0 ? root.children.length : insertion, 0, container);
    return container;
}

function synchronizeCount(container: OoxmlXmlElement, namespaceUri: string, childName: string) {
    setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(childOoxmlElements(container, namespaceUri, childName).length));
}

function normalizedFont(font: NullableFields<Font> = {}):Font {
    validateObject(font, 'font');
    return {
        bold: font.bold ?? false, italic: font.italic ?? false, strike: font.strike ?? false,
        outline: font.outline ?? false, shadow: font.shadow ?? false, condense: font.condense ?? false, extend: font.extend ?? false,
        ...(font.size !== null ? { size: numberInRange(font.size ?? 11, 1, 409, 'font size') } : {}),
        ...(font.name !== null ? { name: stringValue(font.name ?? 'Calibri', 'font name') } : {}),
        ...(font.underline !== undefined && font.underline !== null ? { underline: enumValue(font.underline, XLSX_FONT_UNDERLINE_VALUES, 'font underline') } : {}),
        ...(font.verticalAlignment !== undefined && font.verticalAlignment !== null ? { verticalAlignment: enumValue(font.verticalAlignment, XLSX_FONT_VERTICAL_ALIGNMENT_VALUES, 'font vertical alignment') } : {}),
        ...(font.color ? { color: normalizedColor(font.color) } : {}),
        ...(font.family !== undefined && font.family !== null ? { family: integerInRange(font.family, 0, 14, 'font family') } : {}),
        ...(font.charset !== undefined && font.charset !== null ? { charset: integerInRange(font.charset, 0, 255, 'font charset') } : {}),
        ...(font.scheme !== undefined && font.scheme !== null ? { scheme: enumValue(font.scheme, XLSX_FONT_SCHEME_VALUES, 'font scheme') } : {}),
    };
}

function normalizedFill(fill: Partial<Fill> = {}):Fill {
    validateObject(fill, 'fill');
    if (fill.kind === 'gradient') {
        const type = enumValue(fill.type ?? 'linear', XLSX_GRADIENT_TYPE_VALUES, 'gradient fill type');
        if (!isList(fill.stops) || fill.stops.length < 2 || fill.stops.length > 256)
            throw new RangeError('XLSX gradient fill editing requires 2 to 256 color stops');
        let previousPosition = -1;
        const stops = fill.stops.map((stop, index) => {
            validateObject(stop, `gradient stop ${index}`);
            const position = numberInRange(stop.position, 0, 1, `gradient stop ${index} position`);
            if (position < previousPosition)
                throw new RangeError('XLSX gradient fill stops must be ordered by position');
            previousPosition = position;
            return { position, color: normalizedColor(stop.color) };
        });
        return {
            kind: 'gradient', type,
            ...(fill.degree !== undefined ? { degree: numberInRange(fill.degree, 0, 360, 'gradient degree') } : {}),
            ...(fill.left !== undefined ? { left: numberInRange(fill.left, 0, 1, 'gradient left') } : {}),
            ...(fill.right !== undefined ? { right: numberInRange(fill.right, 0, 1, 'gradient right') } : {}),
            ...(fill.top !== undefined ? { top: numberInRange(fill.top, 0, 1, 'gradient top') } : {}),
            ...(fill.bottom !== undefined ? { bottom: numberInRange(fill.bottom, 0, 1, 'gradient bottom') } : {}),
            stops,
        };
    }
    if (fill.kind !== undefined && fill.kind !== 'pattern')
        throw new TypeError(`XLSX fill kind is invalid: ${fill.kind}`);
    return { kind: 'pattern', pattern: enumValue(fill.pattern ?? 'none', XLSX_FILL_PATTERN_VALUES, 'fill pattern'),
        ...(fill.foreground ? { foreground: normalizedColor(fill.foreground) } : {}),
        ...(fill.background ? { background: normalizedColor(fill.background) } : {}),
    };
}

// P4 §15.5 defines left/right as aliases for start/end. Keep the
// incoming Transitional spelling on unrelated edits. When an edge changes,
// merge with its existing alias, including its colour, before writing it.
function patchedBorder(original: Partial<Border>|undefined, patch: Partial<Border>, namespaceUri: string) {
    validateObject(patch, 'border');
    const base = {...original}, update = {...patch};
    const strict = namespaceUri === OOXML_NAMESPACE.strictSpreadsheetml;
    for (const [logical, legacy] of [['start','left'], ['end','right']] as const) {
        const hasLogical = Object.hasOwn(update, logical), hasLegacy = Object.hasOwn(update, legacy);
        if (!strict && !hasLogical && !hasLegacy) continue;
        if (hasLogical && hasLegacy && canonicalKey(update[logical]) !== canonicalKey(update[legacy]))
            throw new TypeError(`XLSX border ${logical} and ${legacy} specify conflicting edges`);
        const side = strict || hasLogical ? logical : legacy;
        const other = side === logical ? legacy : logical;
        if (base[other] && !base[side]) base[side] = base[other];
        delete base[other];
        if (hasLogical || hasLegacy) {
            const edge = hasLogical ? update[logical] : update[legacy];
            if (edge === undefined) delete update[side]; else update[side] = edge;
        }
        delete update[other];
    }
    return normalizedBorder(mergeStylePatch(base, update));
}

function normalizedBorder(border: Partial<Border> = {}):Border {
    validateObject(border, 'border');
    const value:Border = { diagonalUp: border.diagonalUp ?? false, diagonalDown: border.diagonalDown ?? false, outline: border.outline ?? true };
    for (const side of ['start', 'end', 'left', 'right', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal'] as const) {
        if (!border[side])
            continue;
        validateObject(border[side], `border ${side}`);
        value[side] = { ...(border[side].style ? { style: enumValue(border[side].style, XLSX_BORDER_STYLE_VALUES, `border ${side} style`) } : {}),
            ...(border[side].color ? { color: normalizedColor(border[side].color) } : {}) };
    }
    return value;
}

function normalizedAlignment(alignment: NullableFields<Alignment>) {
    validateObject(alignment, 'alignment');
    return {
        ...(alignment.horizontal !== undefined && alignment.horizontal !== null ? { horizontal: enumValue(alignment.horizontal, XLSX_HORIZONTAL_ALIGNMENT_VALUES, 'alignment horizontal') } : {}),
        ...(alignment.vertical !== undefined && alignment.vertical !== null ? { vertical: enumValue(alignment.vertical, XLSX_VERTICAL_ALIGNMENT_VALUES, 'alignment vertical') } : {}),
        ...(alignment.textRotation !== undefined && alignment.textRotation !== null ? { textRotation: validateXlsxTextRotation(alignment.textRotation) } : {}),
        wrapText: alignment.wrapText ?? false, shrinkToFit: alignment.shrinkToFit ?? false,
        justifyLastLine: alignment.justifyLastLine ?? false,
        ...(alignment.indent !== undefined && alignment.indent !== null ? { indent: integerInRange(alignment.indent, 0, 250, 'alignment indent') } : {}),
        ...(alignment.relativeIndent !== undefined && alignment.relativeIndent !== null ? { relativeIndent: integerInRange(alignment.relativeIndent, -15, 15, 'alignment relative indent') } : {}),
        ...(alignment.readingOrder !== undefined && alignment.readingOrder !== null ? { readingOrder: integerInRange(alignment.readingOrder, 0, 2, 'alignment reading order') } : {}),
    };
}

function normalizedProtection(protection: Partial<Protection>) {
    validateObject(protection, 'protection');
    return { locked: protection.locked ?? true, hidden: protection.hidden ?? false };
}

function normalizedColor(color:Color):Color {
    validateObject(color, 'color');
    if (color.kind === 'rgb') {
        if (!/^[0-9A-Fa-f]{8}$/u.test(color.rgb ?? ''))
            throw new TypeError('XLSX style ARGB color is invalid');
        return { kind: 'rgb', rgb: color.rgb.toUpperCase(),
            ...(color.tint !== undefined ? { tint: numberInRange(color.tint, -1, 1, 'color tint') } : {}) };
    }
    if (color.kind === 'theme' || color.kind === 'indexed')
        return { kind: color.kind, index: integerInRange(color.index, 0, 0xFFFF_FFFF, `${color.kind} color index`),
            ...(color.tint !== undefined ? { tint: numberInRange(color.tint, -1, 1, 'color tint') } : {}) };
    if (color.kind === 'auto')
        return { kind: 'auto', ...(color.tint !== undefined ? { tint: numberInRange(color.tint, -1, 1, 'color tint') } : {}) };
    throw new TypeError(`XLSX style color kind is invalid: ${color.kind}`);
}

function createFont(prefix: string, namespaceUri: string, font:Font) {
    const children: OoxmlXmlElement[] = [];
    for (const [property, localName] of [['bold', 'b'], ['italic', 'i'], ['strike', 'strike'], ['condense', 'condense'], ['extend', 'extend'], ['outline', 'outline'], ['shadow', 'shadow']] as const) {
        if (font[property])
            children.push(ooxmlElement(ooxmlName(prefix, localName, namespaceUri)));
    }
    if (font.underline)
        children.push(valueElement(prefix, namespaceUri, 'u', font.underline));
    if (font.verticalAlignment)
        children.push(valueElement(prefix, namespaceUri, 'vertAlign', font.verticalAlignment));
    if (font.size !== undefined)
        children.push(valueElement(prefix, namespaceUri, 'sz', String(font.size)));
    if (font.color)
        children.push(createColor(prefix, namespaceUri, 'color', font.color));
    if (font.name !== undefined)
        children.push(valueElement(prefix, namespaceUri, 'name', font.name));
    if (font.family !== undefined)
        children.push(valueElement(prefix, namespaceUri, 'family', String(font.family)));
    if (font.charset !== undefined)
        children.push(valueElement(prefix, namespaceUri, 'charset', String(font.charset)));
    if (font.scheme)
        children.push(valueElement(prefix, namespaceUri, 'scheme', font.scheme));
    return ooxmlElement(ooxmlName(prefix, 'font', namespaceUri), [], children);
}

function createFill(prefix: string, namespaceUri: string, fill:Fill) {
    if (fill.kind === 'gradient') {
        if (!fill.stops) throw new Error('Missing XLSX gradient stops');
        const gradient = ooxmlElement(ooxmlName(prefix, 'gradientFill', namespaceUri), [
            ...(fill.type && fill.type !== 'linear' ? [attribute('type', fill.type)] : []),
            ...optionalAttribute('degree', fill.degree),
            ...optionalAttribute('left', fill.left),
            ...optionalAttribute('right', fill.right),
            ...optionalAttribute('top', fill.top),
            ...optionalAttribute('bottom', fill.bottom),
        ], fill.stops.map((stop) => ooxmlElement(ooxmlName(prefix, 'stop', namespaceUri), [
            attribute('position', String(stop.position)),
        ], [createColor(prefix, namespaceUri, 'color', stop.color)])));
        return ooxmlElement(ooxmlName(prefix, 'fill', namespaceUri), [], [gradient]);
    }
    const pattern = ooxmlElement(ooxmlName(prefix, 'patternFill', namespaceUri), [attribute('patternType', fill.pattern ?? 'none')]);
    if (fill.foreground)
        pattern.children.push(createColor(prefix, namespaceUri, 'fgColor', fill.foreground));
    if (fill.background)
        pattern.children.push(createColor(prefix, namespaceUri, 'bgColor', fill.background));
    return ooxmlElement(ooxmlName(prefix, 'fill', namespaceUri), [], [pattern]);
}

function createBorder(prefix: string, namespaceUri: string, border:Border) {
    const element = ooxmlElement(ooxmlName(prefix, 'border', namespaceUri), [
        ...(border.diagonalUp ? [attribute('diagonalUp', '1')] : []), ...(border.diagonalDown ? [attribute('diagonalDown', '1')] : []),
        ...(border.outline === false ? [attribute('outline', '0')] : []),
    ]);
    for (const side of ['start', 'end', 'left', 'right', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal'] as const) {
        const model = border[side];
        if (!model)
            continue;
        const child = ooxmlElement(ooxmlName(prefix, side, namespaceUri), model?.style ? [attribute('style', model.style)] : []);
        if (model?.color)
            child.children.push(createColor(prefix, namespaceUri, 'color', model.color));
        element.children.push(child);
    }
    return element;
}

function createFormat(prefix: string, namespaceUri: string, format:Format) {
    const attributes = [attribute('numFmtId', String(format.numFmtId)), attribute('fontId', String(format.fontId)),
        attribute('fillId', String(format.fillId)), attribute('borderId', String(format.borderId))];
    if (format.xfId !== undefined)
        attributes.push(attribute('xfId', String(format.xfId)));
    for (const [property, name] of [['applyNumberFormat', 'applyNumberFormat'], ['applyFont', 'applyFont'], ['applyFill', 'applyFill'], ['applyBorder', 'applyBorder'], ['applyAlignment', 'applyAlignment'], ['applyProtection', 'applyProtection'], ['quotePrefix', 'quotePrefix'], ['pivotButton', 'pivotButton']] as const) {
        if (format[property] !== undefined)
            attributes.push(attribute(name, format[property] ? '1' : '0'));
    }
    const children: OoxmlXmlElement[] = [];
    if (format.alignment)
        children.push(ooxmlElement(ooxmlName(prefix, 'alignment', namespaceUri), objectAttributes(format.alignment)));
    if (format.protection)
        children.push(ooxmlElement(ooxmlName(prefix, 'protection', namespaceUri), objectAttributes(format.protection)));
    return ooxmlElement(ooxmlName(prefix, 'xf', namespaceUri), attributes, children);
}

function createColor(prefix: string, namespaceUri: string, localName: string, color:Color) {
    const value = color.kind === 'auto' ? '1' : color.kind === 'rgb' ? color.rgb : String(color.index);
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [
        attribute(color.kind, value),
        ...(color.tint !== undefined ? [attribute('tint', String(color.tint))] : []),
    ]);
}

function valueElement(prefix: string, namespaceUri: string, localName: string, value: string) {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [attribute('val', value)]);
}

function objectAttributes(value: Record<string,number|string|boolean|undefined>) {
    return Object.entries(value).flatMap(([name, item]) => item === undefined ? [] : [attribute(name, typeof item === 'boolean' ? (item ? '1' : '0') : String(item))]);
}

function attribute(localName: string, value: string) {
    return { name: ooxmlName('', localName, ''), value };
}

function optionalProperty(name: string, value: unknown) {
    return value === undefined ? {} : { [name]: value };
}

function optionalAttribute(name: string, value: unknown) {
    return value === undefined ? [] : [attribute(name, String(value))];
}

function stripIndex<T extends object>(value:T) {
    const copy={...value};
    if ('index' in copy) delete copy.index;
    return copy;
}

function canonicalKey(value: unknown): string {
    if (isList(value))
        return `[${value.map(canonicalKey).join(',')}]`;
    if (isStyleObject(value))
        return `{${Object.keys(value).sort().map((key) => `${JSON.stringify(key)}:${canonicalKey(value[key])}`).join(',')}}`;
    return JSON.stringify(value);
}

function validateEdit(edit: RangeStyleEdit) {
    if (!edit.sheetId)
        throw new TypeError('XLSX range style sheetId must not be empty');
    const additionalRanges = edit.additionalRanges ?? [];
    if (!isList(additionalRanges) || additionalRanges.length > 16_383)
        throw new RangeError('XLSX range style contains too many areas');
    const ranges = [edit.range ?? '', ...additionalRanges].map(range => parseXlsxCellRangeReference(range));
    checkRangeStyleInput(edit, field => { throw new TypeError('Invalid XLSX format input ' + field); });
    if (edit.source !== undefined) {
        parseXlsxCellReference(edit.source.cell);
        if (edit.source.range !== undefined) parseXlsxCellRangeReference(edit.source.range);
    }
    return ranges;
}

function validateObject(value: unknown, label: string) {
    if (!value || typeof value !== 'object' || isList(value))
        throw new TypeError(`XLSX ${label} must be an object`);
}

function stringValue(value: unknown, label: string) {
    if (typeof value !== 'string' || !value || value.length > 255)
        throw new TypeError(`XLSX ${label} must contain 1 to 255 characters`);
    return value;
}

function enumValue(value: string, allowed: readonly string[], label: string) {
    if (typeof value !== 'string' || !allowed.includes(value))
        throw new TypeError(`XLSX ${label} is invalid: ${String(value)}`);
    return value;
}

function numberInRange(value: number | string, minimum: number, maximum: number, label: string) {
    if (typeof value!=='number' || !Number.isFinite(value) || value < minimum || value > maximum)
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
    return value;
}

function integerInRange(value: number | string, minimum: number, maximum: number, label: string) {
    if (typeof value!=='number' || !Number.isSafeInteger(value) || value < minimum || value > maximum)
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
    return value;
}
